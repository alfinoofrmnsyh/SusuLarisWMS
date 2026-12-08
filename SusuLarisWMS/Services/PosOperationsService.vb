Option Strict On
Option Explicit On

Imports SusuLarisWMS.Config
Imports SusuLarisWMS.DataAccess
Imports SusuLarisWMS.Models

Namespace Services
    ''' <summary>
    ''' Handles POS sales history lookup, FEFO-aware customer returns (POS03), and cashier shift closing (POS04).
    ''' </summary>
    Public Class PosOperationsService
        Private ReadOnly _posRepo As PosSaleRepository
        Private ReadOnly _returnShiftRepo As PosReturnAndShiftRepository
        Private ReadOnly _batchRepo As InventoryBatchRepository
        Private ReadOnly _movementRepo As StockMovementRepository
        Private ReadOnly _auditRepo As AuditTrailRepository

        Public Sub New()
            _posRepo = New PosSaleRepository()
            _returnShiftRepo = New PosReturnAndShiftRepository()
            _batchRepo = New InventoryBatchRepository()
            _movementRepo = New StockMovementRepository()
            _auditRepo = New AuditTrailRepository()
        End Sub

        Public Function GetSalesHistory(
            Optional fromDate As DateTime? = Nothing,
            Optional toDate As DateTime? = Nothing,
            Optional searchKeyword As String = Nothing
        ) As List(Of PosSaleModel)
            Return _posRepo.GetSales(fromDate, toDate, searchKeyword)
        End Function

        Public Function GetSaleDetailById(saleId As Integer) As PosSaleModel
            Return _posRepo.GetSaleWithDetailsById(saleId)
        End Function

        Public Function GetSaleDetailByInvoice(invoiceNo As String) As PosSaleModel
            Return _posRepo.GetSaleWithDetailsByInvoice(invoiceNo)
        End Function

        Public Function GetReceivables(Optional includeSettled As Boolean = False, Optional searchKeyword As String = Nothing) As List(Of PosSaleModel)
            Return _posRepo.GetReceivables(includeSettled, searchKeyword)
        End Function

        Public Function GetReceivablePayments(saleId As Integer) As List(Of ReceivablePaymentModel)
            Return _posRepo.GetReceivablePayments(saleId)
        End Function

        Public Function RecordReceivablePayment(
            saleId As Integer,
            amount As Decimal,
            paymentMethod As String,
            notes As String
        ) As ServiceResult(Of PosSaleModel)
            If Not AppSession.CanAccessPos() Then
                Return FailSaleResult("Akses ditolak: Anda tidak memiliki izin POS untuk menerima pelunasan piutang.")
            End If
            If saleId <= 0 Then Return FailSaleResult("Pilih transaksi piutang terlebih dahulu.")
            If amount <= 0D Then Return FailSaleResult("Nominal pembayaran harus lebih besar dari Rp 0.")

            Dim cleanMethod As String = If(paymentMethod, "CASH").Trim().ToUpperInvariant()
            If cleanMethod <> "CASH" AndAlso cleanMethod <> "TRANSFER" AndAlso cleanMethod <> "QRIS" AndAlso cleanMethod <> "DEBIT" Then
                Return FailSaleResult("Metode pembayaran piutang harus CASH atau TRANSFER.")
            End If

            Dim cleanNotes As String = If(notes, String.Empty).Trim()
            Dim now As DateTime = DateTime.Now

            Return TransactionRunner.Execute(Of PosSaleModel)(Function(conn, tx)
                Dim sale As PosSaleModel = _posRepo.GetSaleWithDetailsById(saleId, tx)
                If sale Is Nothing Then Return FailSaleResult("Transaksi penjualan tidak ditemukan.")
                If Not String.Equals(sale.PaymentMethod, "TEMPO", StringComparison.OrdinalIgnoreCase) Then
                    Return FailSaleResult("Transaksi ini bukan transaksi Tempo / Piutang.")
                End If
                If sale.RemainingBalance <= 0D OrElse String.Equals(sale.PaymentStatus, "LUNAS", StringComparison.OrdinalIgnoreCase) Then
                    Return FailSaleResult("Piutang untuk invoice ini sudah lunas.")
                End If
                If amount > sale.RemainingBalance Then
                    Return FailSaleResult($"Nominal pembayaran (Rp {amount:N0}) melebihi sisa piutang (Rp {sale.RemainingBalance:N0}).")
                End If

                Dim oldPaid As Decimal = sale.PaidAmount
                Dim oldRemaining As Decimal = sale.RemainingBalance
                Dim newPaid As Decimal = oldPaid + amount
                Dim newRemaining As Decimal = Math.Max(0D, oldRemaining - amount)
                Dim newStatus As String = If(newRemaining <= 0D, "LUNAS", "BELUM_LUNAS")

                _posRepo.InsertReceivablePayment(New ReceivablePaymentModel With {
                    .TransactionId = saleId,
                    .PaymentDate = now,
                    .Amount = amount,
                    .PaymentMethod = cleanMethod,
                    .Notes = If(String.IsNullOrWhiteSpace(cleanNotes), "Cicilan / Pelunasan Piutang", cleanNotes),
                    .ReceivedBy = AppSession.CurrentUserId
                }, tx)

                Dim updated As Boolean = _posRepo.UpdateSaleReceivableBalance(saleId, oldRemaining, newPaid, newRemaining, newStatus, tx)
                If Not updated Then
                    Throw New InvalidOperationException("Perubahan saldo piutang bersamaan terdeteksi. Silakan muat ulang daftar piutang.")
                End If

                _auditRepo.InsertAudit(New AuditTrailModel With {
                    .TableName = "tr_pos_sales",
                    .RecordId = saleId.ToString(),
                    .ActionType = "RECEIVABLE_PAYMENT",
                    .OldValue = $"INV={sale.InvoiceNo} | Paid={oldPaid:N0} | Remaining={oldRemaining:N0} | Status={sale.PaymentStatus}",
                    .NewValue = $"Pay={amount:N0} ({cleanMethod}) | Paid={newPaid:N0} | Remaining={newRemaining:N0} | Status={newStatus}",
                    .UserId = AppSession.CurrentUserId,
                    .WorkstationName = AppSession.WorkstationName,
                    .CreatedAt = now
                }, tx)

                Dim refreshed As PosSaleModel = _posRepo.GetSaleWithDetailsById(saleId, tx)
                Return New ServiceResult(Of PosSaleModel) With {
                    .Success = True,
                    .Message = If(newStatus = "LUNAS",
                                  $"Pembayaran Rp {amount:N0} tersimpan. Invoice {sale.InvoiceNo} sekarang LUNAS!",
                                  $"Pembayaran Rp {amount:N0} tersimpan. Sisa piutang {sale.InvoiceNo}: Rp {newRemaining:N0}."),
                    .Data = refreshed
                }
            End Function)
        End Function

        Public Function GetReturnableItemsForSale(saleId As Integer) As List(Of ReturnableSaleItemModel)
            Return _returnShiftRepo.GetReturnableAllocationsForSale(saleId)
        End Function

        Public Function ProcessCustomerReturn(
            saleId As Integer,
            selectedAllocation As ReturnableSaleItemModel,
            qtyReturn As Integer,
            notes As String
        ) As ServiceResult(Of PosReturnModel)
            If Not AppSession.CanAccessPos() Then
                Return FailReturn("Akses ditolak: Anda tidak memiliki izin POS untuk memproses retur pelanggan.")
            End If
            If saleId <= 0 OrElse selectedAllocation Is Nothing Then
                Return FailReturn("Pilih invoice dan item batch yang akan diretur terlebih dahulu.")
            End If
            If qtyReturn <= 0 Then
                Return FailReturn("Jumlah retur harus lebih besar dari 0.")
            End If

            Dim cleanNotes As String = If(notes, String.Empty).Trim()
            If String.IsNullOrWhiteSpace(cleanNotes) Then
                cleanNotes = "Retur pelanggan di kasir"
            End If

            Dim returnNo As String = TransactionRunner.GenerateRefNo("RET")
            Dim now As DateTime = DateTime.Now

            Return TransactionRunner.Execute(Of PosReturnModel)(Function(conn, tx)
                Dim sale As PosSaleModel = _posRepo.GetSaleWithDetailsById(saleId, tx)
                If sale Is Nothing Then
                    Return FailReturn("Transaksi penjualan tidak ditemukan.")
                End If

                Dim liveReturnables As List(Of ReturnableSaleItemModel) = _returnShiftRepo.GetReturnableAllocationsForSale(saleId, tx)
                Dim target As ReturnableSaleItemModel = liveReturnables.FirstOrDefault(Function(x) x.AllocationId = selectedAllocation.AllocationId)
                If target Is Nothing Then
                    Return FailReturn("Data alokasi batch untuk item ini tidak ditemukan.")
                End If

                If qtyReturn > target.QtyRemainingReturnable Then
                    Return FailReturn($"Jumlah retur ({qtyReturn}) melebihi sisa qty yang dapat diretur ({target.QtyRemainingReturnable}).")
                End If

                Dim disposition As String = If(target.ExpiryDate.Date >= DateTime.Today, "RESTOCK_DISPLAY", "DISPOSE_EXPIRED")
                Dim lineRefund As Decimal = Math.Round(target.UnitNetRefund * qtyReturn, 2, MidpointRounding.AwayFromZero)

                Dim retModel As New PosReturnModel With {
                    .ReturnNo = returnNo,
                    .SaleId = saleId,
                    .InvoiceNo = sale.InvoiceNo,
                    .ReturnedBy = AppSession.CurrentUserId,
                    .ReturnedByName = AppSession.CurrentFullName,
                    .ReturnedAt = now,
                    .RefundAmount = lineRefund,
                    .Notes = cleanNotes
                }
                retModel.ReturnId = _returnShiftRepo.InsertReturn(retModel, tx)

                Dim retItem As New PosReturnItemModel With {
                    .ReturnId = retModel.ReturnId,
                    .SaleItemId = target.SaleItemId,
                    .ProductId = target.ProductId,
                    .BatchNumber = target.BatchNumber,
                    .ExpiryDate = target.ExpiryDate.Date,
                    .QtyReturned = qtyReturn,
                    .Disposition = disposition,
                    .UnitRefund = target.UnitNetRefund,
                    .LineRefund = lineRefund
                }
                retItem.ReturnItemId = _returnShiftRepo.InsertReturnItem(retItem, tx)
                retModel.Items.Add(retItem)

                If disposition = "RESTOCK_DISPLAY" Then
                    Dim outcome As BatchUpsertOutcome = _batchRepo.UpsertBatchIncrease(
                        target.ProductId,
                        target.LocationId,
                        target.BatchNumber,
                        target.MfgDate.Date,
                        target.ExpiryDate.Date,
                        qtyReturn,
                        DateTime.Today,
                        tx)

                    _movementRepo.InsertMovement(New StockMovementModel With {
                        .BatchId = outcome.BatchId,
                        .ProductId = target.ProductId,
                        .LocationId = target.LocationId,
                        .MovementType = "ADJUSTMENT",
                        .QtyChange = qtyReturn,
                        .QtyBefore = outcome.QtyBefore,
                        .QtyAfter = outcome.QtyAfter,
                        .RefNo = returnNo,
                        .CreatedBy = AppSession.CurrentUserId,
                        .CreatedAt = now
                    }, tx)
                Else
                    Dim origBatch As InventoryBatchModel = _batchRepo.GetById(target.BatchId, tx)
                    Dim currentQty As Integer = If(origBatch IsNot Nothing, origBatch.QtyOnHand, 0)

                    _movementRepo.InsertMovement(New StockMovementModel With {
                        .BatchId = target.BatchId,
                        .ProductId = target.ProductId,
                        .LocationId = target.LocationId,
                        .MovementType = "EXPIRED_WRITEOFF",
                        .QtyChange = 0,
                        .QtyBefore = currentQty,
                        .QtyAfter = currentQty,
                        .RefNo = returnNo,
                        .CreatedBy = AppSession.CurrentUserId,
                        .CreatedAt = now
                    }, tx)
                End If

                _auditRepo.InsertAudit(New AuditTrailModel With {
                    .TableName = "tr_pos_returns",
                    .RecordId = retModel.ReturnId.ToString(),
                    .ActionType = "POS_RETURN",
                    .OldValue = $"Invoice={sale.InvoiceNo} | SKU={target.SkuCode} | Batch={target.BatchNumber} | Exp={target.ExpiryDate:yyyy-MM-dd}",
                    .NewValue = $"ReturnNo={returnNo} | Qty={qtyReturn} | Disposition={disposition} | Refund=Rp{lineRefund:N0} | Notes={cleanNotes}",
                    .UserId = AppSession.CurrentUserId,
                    .WorkstationName = AppSession.WorkstationName,
                    .CreatedAt = now
                }, tx)

                Dim dispText As String = If(disposition = "RESTOCK_DISPLAY", "dikembalikan ke Rak Display (RESTOCK_DISPLAY)", "dibuang/dimusnahkan karena kedaluwarsa (DISPOSE_EXPIRED)")
                Return New ServiceResult(Of PosReturnModel) With {
                    .Success = True,
                    .Message = $"Retur {returnNo} berhasil: {qtyReturn} {target.Unit} {target.ProductName} {dispText}. Refund: Rp {lineRefund:N0}.",
                    .Data = retModel
                }
            End Function)
        End Function

        Public Function GetShiftSummary(cashierId As Integer, shiftDate As DateTime) As ShiftAggregationSummary
            Return _returnShiftRepo.GetShiftAggregation(cashierId, shiftDate.Date)
        End Function

        Public Function GetRecentShifts(Optional cashierId As Integer = 0) As List(Of CashierShiftModel)
            Return _returnShiftRepo.GetRecentShifts(cashierId)
        End Function

        Public Function CloseShift(
            cashierId As Integer,
            shiftDate As DateTime,
            openingCash As Decimal,
            actualCashCounted As Decimal,
            closingNotes As String
        ) As ServiceResult(Of CashierShiftModel)
            If Not AppSession.CanAccessPos() Then
                Return FailShift("Akses ditolak: Anda tidak memiliki izin untuk menutup shift kasir.")
            End If
            If cashierId <= 0 Then
                cashierId = AppSession.CurrentUserId
            End If
            If openingCash < 0D OrElse actualCashCounted < 0D Then
                Return FailShift("Modal awal dan jumlah uang fisik tidak boleh bernilai negatif.")
            End If

            Dim shiftNo As String = TransactionRunner.GenerateRefNo("SHF")
            Dim now As DateTime = DateTime.Now
            Dim cleanNotes As String = If(closingNotes, String.Empty).Trim()

            Return TransactionRunner.Execute(Of CashierShiftModel)(Function(conn, tx)
                Dim agg As ShiftAggregationSummary = _returnShiftRepo.GetShiftAggregation(cashierId, shiftDate.Date, tx)
                Dim netExpectedCashSales As Decimal = agg.CashSalesTotal - agg.CashRefundsTotal
                Dim expectedDrawerTotal As Decimal = openingCash + netExpectedCashSales
                Dim variance As Decimal = actualCashCounted - expectedDrawerTotal

                Dim shift As New CashierShiftModel With {
                    .ShiftNo = shiftNo,
                    .CashierId = cashierId,
                    .CashierName = AppSession.CurrentFullName,
                    .ShiftDate = shiftDate.Date,
                    .OpenedAt = shiftDate.Date.AddHours(7),
                    .ClosedAt = now,
                    .OpeningCash = openingCash,
                    .ExpectedCashSales = netExpectedCashSales,
                    .QrisTotal = agg.QrisSalesTotal,
                    .DebitTotal = agg.DebitSalesTotal,
                    .ActualCashCounted = actualCashCounted,
                    .VarianceAmount = variance,
                    .ShiftStatus = "CLOSED",
                    .ClosingNotes = cleanNotes
                }
                shift.ShiftId = _returnShiftRepo.InsertShift(shift, tx)

                _auditRepo.InsertAudit(New AuditTrailModel With {
                    .TableName = "tr_cashier_shifts",
                    .RecordId = shift.ShiftId.ToString(),
                    .ActionType = "SHIFT_CLOSED",
                    .OldValue = $"ShiftDate={shiftDate:yyyy-MM-dd} | Modal=Rp{openingCash:N0} | CashSales=Rp{agg.CashSalesTotal:N0} | Refunds=Rp{agg.CashRefundsTotal:N0}",
                    .NewValue = $"ShiftNo={shiftNo} | ActualCash=Rp{actualCashCounted:N0} | Variance=Rp{variance:+#,##0;-#,##0;0} | QRIS=Rp{agg.QrisSalesTotal:N0} | DEBIT=Rp{agg.DebitSalesTotal:N0}",
                    .UserId = AppSession.CurrentUserId,
                    .WorkstationName = AppSession.WorkstationName,
                    .CreatedAt = now
                }, tx)

                Return New ServiceResult(Of CashierShiftModel) With {
                    .Success = True,
                    .Message = $"Tutup Shift {shiftNo} tersimpan. Selisih kasir: Rp {variance:+#,##0;-#,##0;0}.",
                    .Data = shift
                }
            End Function)
        End Function

        Private Shared Function FailReturn(message As String) As ServiceResult(Of PosReturnModel)
            Return New ServiceResult(Of PosReturnModel) With {.Success = False, .Message = message}
        End Function

        Private Shared Function FailShift(message As String) As ServiceResult(Of CashierShiftModel)
            Return New ServiceResult(Of CashierShiftModel) With {.Success = False, .Message = message}
        End Function

        Private Shared Function FailSaleResult(message As String) As ServiceResult(Of PosSaleModel)
            Return New ServiceResult(Of PosSaleModel) With {.Success = False, .Message = message}
        End Function
    End Class
End Namespace

