Option Strict On
Option Explicit On

Imports SusuLarisWMS.Config
Imports SusuLarisWMS.DataAccess
Imports SusuLarisWMS.Models

Namespace Services
    Public Class PosCheckoutLineRequest
        Public Property ProductId As Integer
        Public Property Qty As Integer
        Public Property IsCartonMode As Boolean
    End Class

    ''' <summary>
    ''' Handles POS barcode/batch scanning, Multi-UOM (PCS vs DUS), Direct Backroom FEFO fallback,
    ''' expired item hard-blocking, and atomic multi-batch sequential deduction at checkout.
    ''' </summary>
    Public Class PosService
        Private ReadOnly _masterRepo As MasterDataRepository
        Private ReadOnly _batchRepo As InventoryBatchRepository
        Private ReadOnly _saleRepo As PosSaleRepository
        Private ReadOnly _movementRepo As StockMovementRepository
        Private ReadOnly _auditRepo As AuditTrailRepository
        Private ReadOnly _fefoEngine As FefoEngineService

        Public Sub New()
            _masterRepo = New MasterDataRepository()
            _batchRepo = New InventoryBatchRepository()
            _saleRepo = New PosSaleRepository()
            _movementRepo = New StockMovementRepository()
            _auditRepo = New AuditTrailRepository()
            _fefoEngine = New FefoEngineService()
        End Sub

        Public Function GetSellableProducts() As List(Of ProductModel)
            Return _masterRepo.GetAllProducts(True)
        End Function

        ''' <summary>
        ''' Validates a scanned barcode_ean, sku_code, or batch_number for POS sale.
        ''' Hard-blocks expired batches/products and logs POS_EXPIRED_BLOCKED permanently.
        ''' </summary>
        Public Function ScanBarcodeForPos(code As String, Optional forceCartonMode As Boolean = False) As PosScanValidationResult
            Dim cleanCode As String = If(code, String.Empty).Trim()
            If String.IsNullOrWhiteSpace(cleanCode) Then
                Return New PosScanValidationResult With {
                    .IsAllowed = False,
                    .Message = "Silakan scan Barcode EAN / Barcode Dus / SKU / Nomor Batch."
                }
            End If

            Dim today As DateTime = DateTime.Today

            ' 1. Try matching SKU, Retail Barcode EAN, or Carton Barcode EAN
            Dim product As ProductModel = _masterRepo.GetProductByBarcodeOrSku(cleanCode)
            If product IsNot Nothing Then
                Dim isCartonBarcode As Boolean = Not String.IsNullOrWhiteSpace(product.CartonBarcodeEan) AndAlso
                                                 String.Equals(product.CartonBarcodeEan.Trim(), cleanCode, StringComparison.OrdinalIgnoreCase)
                Dim isCartonScan As Boolean = forceCartonMode OrElse isCartonBarcode

                Dim validDisplayBatches As List(Of InventoryBatchModel) = _batchRepo.GetAvailableFefoBatchesForUpdate(
                    product.ProductId,
                    "DISPLAY_SHELF",
                    today,
                    Nothing
                )
                Dim validBackroomBatches As List(Of InventoryBatchModel) = _batchRepo.GetAvailableFefoBatchesForUpdate(
                    product.ProductId,
                    "BACKROOM",
                    today,
                    Nothing
                )

                If isCartonScan Then
                    Dim minPackPcs As Integer = Math.Max(1, product.PcsPerCarton)
                    Dim dispTotal As Integer = validDisplayBatches.Sum(Function(b) b.QtyOnHand)
                    Dim backTotal As Integer = validBackroomBatches.Sum(Function(b) b.QtyOnHand)

                    If (dispTotal + backTotal) < minPackPcs Then
                        Dim anyAll As List(Of InventoryBatchModel) = _batchRepo.GetAllBatchesForProductAtLocationType(product.ProductId, "DISPLAY_SHELF")
                        anyAll.AddRange(_batchRepo.GetAllBatchesForProductAtLocationType(product.ProductId, "BACKROOM"))
                        Dim expiredBatch As InventoryBatchModel = anyAll.FirstOrDefault(Function(b) b.ExpiryDate.Date < today OrElse b.BatchStatus = "EXPIRED")

                        If expiredBatch IsNot Nothing AndAlso (dispTotal + backTotal) = 0 Then
                            LogPosExpiredBlocked("ms_products", product.ProductId.ToString(),
                                $"Scanned Carton={cleanCode} | SKU={product.SkuCode}",
                                $"BLOCKED: Only expired batch '{expiredBatch.BatchNumber}' (Exp {expiredBatch.ExpiryDate:yyyy-MM-dd}) exists.")
                            Return New PosScanValidationResult With {
                                .IsAllowed = False,
                                .IsExpiredBlocked = True,
                                .IsCartonScan = True,
                                .Product = product,
                                .Message = $"TRANSAKSI DIBLOKIR: Stok '{product.ProductName}' sudah kedaluwarsa (Batch {expiredBatch.BatchNumber}, Exp {expiredBatch.ExpiryDate:yyyy-MM-dd})!"
                            }
                        End If

                        Return New PosScanValidationResult With {
                            .IsAllowed = False,
                            .IsCartonScan = True,
                            .Product = product,
                            .Message = $"Stok '{product.ProductName}' tidak cukup untuk 1 Dus ({minPackPcs} {product.Unit}). Rak: {dispTotal} {product.Unit}, Gudang: {backTotal} {product.Unit}."
                        }
                    End If

                    Return New PosScanValidationResult With {
                        .IsAllowed = True,
                        .IsCartonScan = True,
                        .UsesBackroomFallback = (dispTotal < minPackPcs),
                        .Product = product,
                        .AvailableDisplayBatches = validDisplayBatches,
                        .AvailableBackroomBatches = validBackroomBatches,
                        .Message = $"Mode Dus ({minPackPcs} {product.Unit}): {product.ProductName}"
                    }
                End If

                If validDisplayBatches.Count = 0 Then
                    Dim anyDisplay As List(Of InventoryBatchModel) = _batchRepo.GetAllBatchesForProductAtLocationType(
                        product.ProductId,
                        "DISPLAY_SHELF"
                    )
                    Dim expiredBatch As InventoryBatchModel = anyDisplay.FirstOrDefault(Function(b) b.ExpiryDate.Date < today OrElse b.BatchStatus = "EXPIRED")
                    If expiredBatch IsNot Nothing Then
                        LogPosExpiredBlocked("ms_products", product.ProductId.ToString(),
                            $"Scanned Code={cleanCode} | SKU={product.SkuCode}",
                            $"BLOCKED: Only expired batch '{expiredBatch.BatchNumber}' (Exp {expiredBatch.ExpiryDate:yyyy-MM-dd}) exists on DISPLAY_SHELF.")

                        Return New PosScanValidationResult With {
                            .IsAllowed = False,
                            .IsExpiredBlocked = True,
                            .Product = product,
                            .Message = $"TRANSAKSI DIBLOKIR: Stok '{product.ProductName}' di Rak Pajang sudah kedaluwarsa (Batch {expiredBatch.BatchNumber}, Exp {expiredBatch.ExpiryDate:yyyy-MM-dd})!"
                        }
                    End If

                    Return New PosScanValidationResult With {
                        .IsAllowed = False,
                        .IsExpiredBlocked = False,
                        .Product = product,
                        .Message = $"Stok '{product.ProductName}' di Rak Pajang kosong (Gudang: {validBackroomBatches.Sum(Function(b) b.QtyOnHand)} {product.Unit}). Aktifkan Mode Dus atau lakukan Replenishment."
                    }
                End If

                Return New PosScanValidationResult With {
                    .IsAllowed = True,
                    .IsExpiredBlocked = False,
                    .IsCartonScan = False,
                    .Product = product,
                    .AvailableDisplayBatches = validDisplayBatches,
                    .AvailableBackroomBatches = validBackroomBatches,
                    .Message = $"Produk terverifikasi: {product.ProductName}"
                }
            End If

            ' 2. Try matching specific Batch Number
            Dim matchingBatches As List(Of InventoryBatchModel) = _batchRepo.GetByBatchNumber(cleanCode)
            If matchingBatches.Count = 0 Then
                Return New PosScanValidationResult With {
                    .IsAllowed = False,
                    .Message = $"Barcode / Nomor Batch '{cleanCode}' tidak ditemukan."
                }
            End If

            Dim displayMatch As InventoryBatchModel = matchingBatches.FirstOrDefault(Function(b) b.LocationType = "DISPLAY_SHELF")
            If displayMatch Is Nothing Then
                Dim backroomMatch As InventoryBatchModel = matchingBatches(0)
                If backroomMatch.ExpiryDate.Date < today OrElse backroomMatch.BatchStatus = "EXPIRED" Then
                    LogPosExpiredBlocked("tr_inventory_batches", backroomMatch.BatchId.ToString(),
                        $"Scanned Batch={backroomMatch.BatchNumber} | Loc={backroomMatch.LocationCode}",
                        $"BLOCKED: Expired batch (Exp {backroomMatch.ExpiryDate:yyyy-MM-dd}).")
                    Return New PosScanValidationResult With {
                        .IsAllowed = False,
                        .IsExpiredBlocked = True,
                        .Message = $"TRANSAKSI DIBLOKIR: Batch '{backroomMatch.BatchNumber}' sudah kedaluwarsa ({backroomMatch.ExpiryDate:yyyy-MM-dd})!"
                    }
                End If

                Return New PosScanValidationResult With {
                    .IsAllowed = False,
                    .Message = $"Batch '{backroomMatch.BatchNumber}' ({backroomMatch.ProductName}) masih berada di Gudang ({backroomMatch.LocationCode}), belum ditransfer ke Rak Pajang."
                }
            End If

            If displayMatch.ExpiryDate.Date < today OrElse String.Equals(displayMatch.BatchStatus, "EXPIRED", StringComparison.OrdinalIgnoreCase) Then
                LogPosExpiredBlocked("tr_inventory_batches", displayMatch.BatchId.ToString(),
                    $"Scanned Batch={displayMatch.BatchNumber} | SKU={displayMatch.SkuCode} | Loc={displayMatch.LocationCode}",
                    $"BLOCKED: Batch expired on {displayMatch.ExpiryDate:yyyy-MM-dd}.")

                Return New PosScanValidationResult With {
                    .IsAllowed = False,
                    .IsExpiredBlocked = True,
                    .Message = $"TRANSAKSI DIBLOKIR: Batch '{displayMatch.BatchNumber}' ({displayMatch.ProductName}) sudah kedaluwarsa ({displayMatch.ExpiryDate:yyyy-MM-dd})!"
                }
            End If

            If displayMatch.QtyOnHand <= 0 Then
                Return New PosScanValidationResult With {
                    .IsAllowed = False,
                    .Message = $"Stok Batch '{displayMatch.BatchNumber}' di Rak Pajang sudah habis."
                }
            End If

            Dim matchedProduct As ProductModel = _masterRepo.GetProductById(displayMatch.ProductId)
            Dim batchDisplayBatches As List(Of InventoryBatchModel) = _batchRepo.GetAvailableFefoBatchesForUpdate(
                displayMatch.ProductId,
                "DISPLAY_SHELF",
                today,
                Nothing
            )

            Return New PosScanValidationResult With {
                .IsAllowed = True,
                .IsExpiredBlocked = False,
                .Product = matchedProduct,
                .AvailableDisplayBatches = batchDisplayBatches,
                .Message = $"Batch '{displayMatch.BatchNumber}' terverifikasi ({displayMatch.ProductName})."
            }
        End Function

        Public Function BuildCartItem(
            productId As Integer,
            requestedQty As Integer,
            Optional isCartonMode As Boolean = False
        ) As ServiceResult(Of PosCartItemModel)
            Dim sim As FefoDisplaySimulationResult = _fefoEngine.SimulatePosFefoAllocation(
                productId,
                requestedQty,
                isCartonMode,
                isCartonMode
            )
            If Not sim.IsFulfillable Then
                Return New ServiceResult(Of PosCartItemModel) With {
                    .Success = False,
                    .Message = sim.Message
                }
            End If

            Dim pcsPerPack As Integer = If(isCartonMode, Math.Max(1, sim.Product.PcsPerCarton), 1)
            Dim displayUnit As String = If(isCartonMode, $"DUS ({pcsPerPack} {sim.Product.Unit})", sim.Product.Unit)
            Dim unitPrice As Decimal = If(isCartonMode, sim.Product.EffectiveCartonPrice, sim.Product.SellingPrice)

            Return New ServiceResult(Of PosCartItemModel) With {
                .Success = True,
                .Message = sim.Message,
                .Data = New PosCartItemModel With {
                    .ProductId = sim.Product.ProductId,
                    .SkuCode = sim.Product.SkuCode,
                    .BarcodeEan = sim.Product.BarcodeEan,
                    .ProductName = If(isCartonMode, $"{sim.Product.ProductName} [DUS]", sim.Product.ProductName),
                    .Unit = sim.Product.Unit,
                    .DisplayUnitLabel = displayUnit,
                    .IsCartonMode = isCartonMode,
                    .PcsPerCarton = pcsPerPack,
                    .UnitPrice = unitPrice,
                    .Qty = requestedQty,
                    .BasePcsQty = sim.RequestedBasePcs,
                    .MaxAvailableDisplayQty = sim.TotalAvailableDisplayQty,
                    .IsBackroomDirectSale = sim.UsesBackroomFallback,
                    .GrossTotal = sim.GrossTotal,
                    .DiscountAmount = sim.TotalDiscount,
                    .LineTotal = sim.NetTotal,
                    .PromoBadgeText = sim.PromoBadgeText,
                    .BatchSplitSummary = sim.BatchSplitSummary,
                    .PlannedAllocations = sim.Allocations
                }
            }
        End Function

        Public Function CheckoutSale(
            cartQuantitiesByProduct As IEnumerable(Of KeyValuePair(Of Integer, Integer)),
            paymentMethod As String,
            cashReceived As Decimal
        ) As ServiceResult(Of PosSaleModel)
            Dim lines As New List(Of PosCheckoutLineRequest)()
            If cartQuantitiesByProduct IsNot Nothing Then
                For Each kv As KeyValuePair(Of Integer, Integer) In cartQuantitiesByProduct
                    lines.Add(New PosCheckoutLineRequest With {.ProductId = kv.Key, .Qty = kv.Value, .IsCartonMode = False})
                Next
            End If
            Return CheckoutSaleLines(lines, paymentMethod, cashReceived)
        End Function

        ''' <summary>
        ''' Executes an atomic POS checkout with UPDLOCK/ROWLOCK sequential multi-batch deduction,
        ''' supporting both PCS (DISPLAY_SHELF) and Carton/Dus Direct Backroom FEFO fallback (DIRECT_BACKROOM_SALE).
        ''' </summary>
        Public Function CheckoutSaleLines(
            cartLines As IEnumerable(Of PosCheckoutLineRequest),
            paymentMethod As String,
            cashReceived As Decimal,
            Optional customerName As String = Nothing,
            Optional customerPhone As String = Nothing,
            Optional dueDate As DateTime? = Nothing
        ) As ServiceResult(Of PosSaleModel)
            If Not AppSession.CanAccessPos() Then
                Return FailSale("Akses ditolak: Hanya ADMIN atau CASHIER yang dapat memproses transaksi kasir.")
            End If

            If cartLines Is Nothing Then
                Return FailSale("Keranjang belanja masih kosong.")
            End If

            Dim aggregated As New List(Of PosCheckoutLineRequest)()
            Dim keyMap As New Dictionary(Of String, PosCheckoutLineRequest)()
            For Each ln As PosCheckoutLineRequest In cartLines
                If ln Is Nothing OrElse ln.ProductId <= 0 OrElse ln.Qty <= 0 Then Continue For
                Dim k As String = $"{ln.ProductId}|{If(ln.IsCartonMode, "C", "P")}"
                If keyMap.ContainsKey(k) Then
                    keyMap(k).Qty += ln.Qty
                Else
                    Dim copy As New PosCheckoutLineRequest With {
                        .ProductId = ln.ProductId,
                        .Qty = ln.Qty,
                        .IsCartonMode = ln.IsCartonMode
                    }
                    keyMap.Add(k, copy)
                    aggregated.Add(copy)
                End If
            Next

            If aggregated.Count = 0 Then
                Return FailSale("Keranjang belanja masih kosong.")
            End If

            Dim cleanPayment As String = If(paymentMethod, "CASH").Trim().ToUpperInvariant()
            If cleanPayment <> "CASH" AndAlso cleanPayment <> "QRIS" AndAlso cleanPayment <> "DEBIT" AndAlso cleanPayment <> "TEMPO" Then
                Return FailSale("Metode pembayaran harus CASH, QRIS, DEBIT, atau TEMPO.")
            End If

            Dim cleanCustName As String = If(customerName, String.Empty).Trim()
            Dim cleanCustPhone As String = If(customerPhone, String.Empty).Trim()
            Dim effectiveDueDate As DateTime? = Nothing

            If cleanPayment = "TEMPO" Then
                If String.IsNullOrWhiteSpace(cleanCustName) Then
                    Return FailSale("Nama pelanggan / warung wajib diisi untuk transaksi Tempo.")
                End If
                Dim targetDue As DateTime = If(dueDate.HasValue, dueDate.Value.Date, DateTime.Today.AddDays(14))
                If targetDue < DateTime.Today Then
                    Return FailSale("Tanggal jatuh tempo tidak boleh sebelum hari ini.")
                End If
                effectiveDueDate = targetDue
                If cashReceived < 0D Then
                    Return FailSale("DP / Bayar Awal tidak boleh bernilai negatif.")
                End If
            End If

            Dim invoiceNo As String = TransactionRunner.GenerateRefNo("INV")
            Dim now As DateTime = DateTime.Now
            Dim today As DateTime = DateTime.Today

            Return TransactionRunner.Execute(Of PosSaleModel)(Function(conn, tx)
                Dim subtotalAmount As Decimal = 0D
                Dim totalDiscountAmount As Decimal = 0D
                Dim totalGrossProfit As Decimal = 0D
                Dim saleItems As New List(Of PosSaleItemModel)()
                Dim pendingMovements As New List(Of StockMovementModel)()

                For Each entry As PosCheckoutLineRequest In aggregated
                    Dim productId As Integer = entry.ProductId
                    Dim requestedUnits As Integer = entry.Qty
                    Dim isCarton As Boolean = entry.IsCartonMode

                    Dim product As ProductModel = _masterRepo.GetProductById(productId, tx)
                    If product Is Nothing Then
                        Return FailSale($"Produk ID {productId} tidak ditemukan.")
                    End If

                    Dim pcsPerUnit As Integer = If(isCarton, Math.Max(1, product.PcsPerCarton), 1)
                    Dim requestedBasePcs As Integer = requestedUnits * pcsPerUnit
                    Dim effectiveUnitPrice As Decimal = If(isCarton, product.EffectiveCartonPrice, product.SellingPrice)
                    Dim pricePerBasePcs As Decimal = effectiveUnitPrice / CDec(pcsPerUnit)

                    Dim candidateBatches As List(Of InventoryBatchModel) = _batchRepo.GetAvailableFefoBatchesForUpdate(
                        productId,
                        "DISPLAY_SHELF",
                        today,
                        tx
                    )
                    Dim displayAvail As Integer = candidateBatches.Sum(Function(b) b.QtyOnHand)
                    Dim backroomAvail As Integer = 0

                    If isCarton AndAlso displayAvail < requestedBasePcs Then
                        Dim backroomBatches As List(Of InventoryBatchModel) = _batchRepo.GetAvailableFefoBatchesForUpdate(
                            productId,
                            "BACKROOM",
                            today,
                            tx
                        )
                        backroomAvail = backroomBatches.Sum(Function(b) b.QtyOnHand)
                        candidateBatches.AddRange(backroomBatches)
                    End If

                    Dim remainingToDeduct As Integer = requestedBasePcs
                    Dim itemGross As Decimal = effectiveUnitPrice * CDec(requestedUnits)
                    Dim itemDiscount As Decimal = 0D
                    Dim itemCostTotal As Decimal = 0D
                    Dim allocations As New List(Of PosSaleBatchAllocationModel)()

                    For Each batch As InventoryBatchModel In candidateBatches
                        If remainingToDeduct <= 0 Then Exit For
                        Dim takePcs As Integer = Math.Min(remainingToDeduct, batch.QtyOnHand)

                        Dim deducted As Boolean = _batchRepo.DeductBatchQuantity(batch.BatchId, batch.QtyOnHand, takePcs, tx)
                        If Not deducted Then
                            Throw New InvalidOperationException($"Perubahan stok bersamaan pada batch {batch.BatchNumber}. Silakan ulangi checkout.")
                        End If

                        Dim batchUnitCost As Decimal = If(batch.UnitCostPrice > 0D, batch.UnitCostPrice, product.DefaultPurchasePrice)
                        itemCostTotal += batchUnitCost * CDec(takePcs)

                        Dim discPct As Decimal = _fefoEngine.CalculateNearExpiryDiscount(batch.ExpiryDate, today)
                        Dim sliceGross As Decimal = pricePerBasePcs * CDec(takePcs)
                        Dim sliceDiscount As Decimal = Math.Round(sliceGross * (discPct / 100D), 2, MidpointRounding.AwayFromZero)
                        itemDiscount += sliceDiscount

                        allocations.Add(New PosSaleBatchAllocationModel With {
                            .BatchId = batch.BatchId,
                            .BatchNumber = batch.BatchNumber,
                            .ExpiryDate = batch.ExpiryDate.Date,
                            .QtyDeducted = takePcs,
                            .AppliedDiscountPercent = discPct,
                            .SourceLocationType = batch.LocationType,
                            .LocationCode = batch.LocationCode
                        })

                        Dim movType As String = If(String.Equals(batch.LocationType, "BACKROOM", StringComparison.OrdinalIgnoreCase),
                                                   "DIRECT_BACKROOM_SALE",
                                                   "POS_SALE")

                        pendingMovements.Add(New StockMovementModel With {
                            .BatchId = batch.BatchId,
                            .ProductId = product.ProductId,
                            .LocationId = batch.LocationId,
                            .MovementType = movType,
                            .QtyChange = -takePcs,
                            .QtyBefore = batch.QtyOnHand,
                            .QtyAfter = batch.QtyOnHand - takePcs,
                            .RefNo = invoiceNo,
                            .CreatedBy = AppSession.CurrentUserId,
                            .CreatedAt = now
                        })

                        remainingToDeduct -= takePcs
                    Next

                    If remainingToDeduct > 0 Then
                        If isCarton Then
                            Throw New InvalidOperationException($"Stok '{product.ProductName}' tidak cukup (Rak: {displayAvail} {product.Unit}, Gudang: {backroomAvail} {product.Unit}, kurang {remainingToDeduct} {product.Unit}).")
                        Else
                            Throw New InvalidOperationException($"Stok layak jual '{product.ProductName}' di Rak Pajang tidak mencukupi (kurang {remainingToDeduct} {product.Unit}).")
                        End If
                    End If

                    Dim lineTotal As Decimal = itemGross - itemDiscount
                    Dim blendedDiscPct As Decimal = If(itemGross > 0D, Math.Round((itemDiscount / itemGross) * 100D, 2, MidpointRounding.AwayFromZero), 0D)
                    Dim weightedUnitCost As Decimal = If(requestedBasePcs > 0, Math.Round(itemCostTotal / CDec(requestedBasePcs), 2, MidpointRounding.AwayFromZero), product.DefaultPurchasePrice)
                    Dim lineGrossProfit As Decimal = Math.Round(lineTotal - itemCostTotal, 2, MidpointRounding.AwayFromZero)

                    subtotalAmount += itemGross
                    totalDiscountAmount += itemDiscount
                    totalGrossProfit += lineGrossProfit

                    saleItems.Add(New PosSaleItemModel With {
                        .ProductId = product.ProductId,
                        .SkuCode = product.SkuCode,
                        .ProductName = If(isCarton, $"{product.ProductName} ({requestedUnits} DUS = {requestedBasePcs} {product.Unit})", product.ProductName),
                        .Unit = product.Unit,
                        .QtySold = requestedBasePcs,
                        .UnitPrice = Math.Round(pricePerBasePcs, 2, MidpointRounding.AwayFromZero),
                        .UnitCostPrice = weightedUnitCost,
                        .DiscountPercent = blendedDiscPct,
                        .DiscountAmount = itemDiscount,
                        .LineTotal = lineTotal,
                        .GrossProfit = lineGrossProfit,
                        .BatchAllocations = allocations
                    })
                Next

                Dim grandTotal As Decimal = subtotalAmount - totalDiscountAmount
                Dim effectiveCashReceived As Decimal
                Dim changeAmount As Decimal
                Dim paidAmount As Decimal
                Dim remainingBalance As Decimal
                Dim paymentStatus As String

                If cleanPayment = "TEMPO" Then
                    If cashReceived > grandTotal Then
                        Return FailSale($"DP / Bayar Awal (Rp {cashReceived:N0}) tidak boleh melebihi Total Bayar (Rp {grandTotal:N0}).")
                    End If
                    paidAmount = cashReceived
                    remainingBalance = grandTotal - paidAmount
                    paymentStatus = If(remainingBalance <= 0D, "LUNAS", "BELUM_LUNAS")
                    effectiveCashReceived = paidAmount
                    changeAmount = 0D
                Else
                    effectiveCashReceived = If(cleanPayment = "CASH", cashReceived, grandTotal)
                    If cleanPayment = "CASH" AndAlso effectiveCashReceived < grandTotal Then
                        Return FailSale($"Uang tunai kurang! Total belanja Rp {grandTotal:N0}, diterima Rp {effectiveCashReceived:N0}.")
                    End If
                    changeAmount = effectiveCashReceived - grandTotal
                    paidAmount = grandTotal
                    remainingBalance = 0D
                    paymentStatus = "LUNAS"
                End If

                Dim sale As New PosSaleModel With {
                    .InvoiceNo = invoiceNo,
                    .CashierId = AppSession.CurrentUserId,
                    .CashierName = AppSession.CurrentFullName,
                    .SaleDate = now,
                    .SubtotalAmount = subtotalAmount,
                    .TotalDiscountAmount = totalDiscountAmount,
                    .GrandTotalAmount = grandTotal,
                    .CashReceived = effectiveCashReceived,
                    .ChangeAmount = changeAmount,
                    .PaymentMethod = cleanPayment,
                    .CustomerName = cleanCustName,
                    .CustomerPhone = cleanCustPhone,
                    .DueDate = effectiveDueDate,
                    .PaidAmount = paidAmount,
                    .RemainingBalance = remainingBalance,
                    .PaymentStatus = paymentStatus,
                    .TotalGrossProfit = totalGrossProfit,
                    .Items = saleItems
                }

                Dim saleId As Integer = _saleRepo.InsertSale(sale, tx)
                sale.SaleId = saleId

                If cleanPayment = "TEMPO" AndAlso paidAmount > 0D Then
                    _saleRepo.InsertReceivablePayment(New ReceivablePaymentModel With {
                        .TransactionId = saleId,
                        .PaymentDate = now,
                        .Amount = paidAmount,
                        .PaymentMethod = "CASH",
                        .Notes = "DP / Bayar Awal saat transaksi",
                        .ReceivedBy = AppSession.CurrentUserId
                    }, tx)
                End If

                For Each sItem As PosSaleItemModel In saleItems
                    sItem.SaleId = saleId
                    Dim saleItemId As Integer = _saleRepo.InsertSaleItem(sItem, tx)
                    sItem.SaleItemId = saleItemId

                    For Each alloc As PosSaleBatchAllocationModel In sItem.BatchAllocations
                        alloc.SaleItemId = saleItemId
                        alloc.AllocationId = _saleRepo.InsertBatchAllocation(alloc, tx)
                    Next
                Next

                For Each mov As StockMovementModel In pendingMovements
                    _movementRepo.InsertMovement(mov, tx)
                Next

                Dim allocLog As String = String.Join("; ", saleItems.Select(Function(i) $"{i.SkuCode} x{i.QtySold} [{i.AllocationSummary}]"))
                _auditRepo.InsertAudit(New AuditTrailModel With {
                    .TableName = "tr_pos_sales",
                    .RecordId = saleId.ToString(),
                    .ActionType = "POS_CHECKOUT",
                    .OldValue = $"Items={saleItems.Count}",
                    .NewValue = $"INV={invoiceNo} | Total={grandTotal:N0} | Disc={totalDiscountAmount:N0} | Pay={cleanPayment} | {allocLog}",
                    .UserId = AppSession.CurrentUserId,
                    .WorkstationName = AppSession.WorkstationName,
                    .CreatedAt = now
                }, tx)

                Return New ServiceResult(Of PosSaleModel) With {
                    .Success = True,
                    .Message = $"Checkout berhasil! Invoice: {invoiceNo}",
                    .Data = sale
                }
            End Function)
        End Function

        Private Sub LogPosExpiredBlocked(tableName As String, recordId As String, oldVal As String, newVal As String)
            Dim userId As Integer = If(AppSession.CurrentUserId > 0, AppSession.CurrentUserId, 1)
            _auditRepo.InsertAudit(New AuditTrailModel With {
                .TableName = tableName,
                .RecordId = recordId,
                .ActionType = "POS_EXPIRED_BLOCKED",
                .OldValue = oldVal,
                .NewValue = newVal,
                .UserId = userId,
                .WorkstationName = AppSession.WorkstationName,
                .CreatedAt = DateTime.Now
            }, Nothing)
        End Sub

        Private Shared Function FailSale(message As String) As ServiceResult(Of PosSaleModel)
            Return New ServiceResult(Of PosSaleModel) With {
                .Success = False,
                .Message = message
            }
        End Function
    End Class
End Namespace

