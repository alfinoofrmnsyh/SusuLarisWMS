Option Strict On
Option Explicit On

Imports SusuLarisWMS.Models
Imports Microsoft.Data.SqlClient

Namespace DataAccess
    ''' <summary>
    ''' Repository for tr_pos_returns, tr_pos_return_items, and tr_cashier_shifts.
    ''' </summary>
    Public Class PosReturnAndShiftRepository
        Public Function GetReturnableAllocationsForSale(saleId As Integer, Optional tx As SqlTransaction = Nothing) As List(Of ReturnableSaleItemModel)
            Const sql As String = "
                SELECT
                    a.allocation_id, a.sale_item_id, si.product_id,
                    p.sku_code, p.product_name, p.unit,
                    a.batch_id, b.location_id, a.batch_number, b.mfg_date, a.expiry_date,
                    a.qty_deducted, si.unit_price, a.applied_discount_percent,
                    ISNULL((
                        SELECT SUM(ri.qty_returned)
                        FROM tr_pos_return_items ri
                        WHERE ri.sale_item_id = si.sale_item_id
                          AND ri.batch_number = a.batch_number
                          AND ri.expiry_date = a.expiry_date
                    ), 0) AS qty_already_returned
                FROM tr_pos_sale_batch_allocations a
                INNER JOIN tr_pos_sale_items si ON a.sale_item_id = si.sale_item_id
                INNER JOIN ms_products p ON si.product_id = p.product_id
                INNER JOIN tr_inventory_batches b ON a.batch_id = b.batch_id
                WHERE si.sale_id = @SaleId
                ORDER BY a.allocation_id ASC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of ReturnableSaleItemModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@SaleId", SqlDbType.Int).Value = saleId
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            Dim unitPrice As Decimal = SqlHelper.GetDecimal(reader, "unit_price")
                            Dim discPct As Decimal = SqlHelper.GetDecimal(reader, "applied_discount_percent")
                            Dim unitNet As Decimal = Math.Round(unitPrice * (1D - (discPct / 100D)), 2, MidpointRounding.AwayFromZero)

                            results.Add(New ReturnableSaleItemModel With {
                                .AllocationId = SqlHelper.GetInt32(reader, "allocation_id"),
                                .SaleItemId = SqlHelper.GetInt32(reader, "sale_item_id"),
                                .ProductId = SqlHelper.GetInt32(reader, "product_id"),
                                .SkuCode = SqlHelper.GetString(reader, "sku_code"),
                                .ProductName = SqlHelper.GetString(reader, "product_name"),
                                .Unit = SqlHelper.GetString(reader, "unit"),
                                .BatchId = SqlHelper.GetInt32(reader, "batch_id"),
                                .LocationId = SqlHelper.GetInt32(reader, "location_id"),
                                .BatchNumber = SqlHelper.GetString(reader, "batch_number"),
                                .MfgDate = SqlHelper.GetDateTime(reader, "mfg_date"),
                                .ExpiryDate = SqlHelper.GetDateTime(reader, "expiry_date"),
                                .QtySoldInBatch = SqlHelper.GetInt32(reader, "qty_deducted"),
                                .QtyAlreadyReturned = SqlHelper.GetInt32(reader, "qty_already_returned"),
                                .UnitNetRefund = unitNet
                            })
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function InsertReturn(ret As PosReturnModel, tx As SqlTransaction) As Integer
            If ret Is Nothing Then Throw New ArgumentNullException(NameOf(ret))
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx))

            Const sql As String = "
                INSERT INTO tr_pos_returns (return_no, sale_id, returned_by, returned_at, refund_amount, notes)
                VALUES (@ReturnNo, @SaleId, @ReturnedBy, @ReturnedAt, @RefundAmount, @Notes);
                SELECT CAST(SCOPE_IDENTITY() AS INT);"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@ReturnNo", SqlDbType.NVarChar, 40).Value = ret.ReturnNo
                    cmd.Parameters.Add("@SaleId", SqlDbType.Int).Value = ret.SaleId
                    cmd.Parameters.Add("@ReturnedBy", SqlDbType.Int).Value = ret.ReturnedBy
                    cmd.Parameters.Add("@ReturnedAt", SqlDbType.DateTime2).Value = ret.ReturnedAt
                    cmd.Parameters.Add("@RefundAmount", SqlDbType.Decimal).Value = ret.RefundAmount
                    cmd.Parameters.Add("@Notes", SqlDbType.NVarChar, 255).Value = SqlHelper.ToDbString(ret.Notes, True)
                    Return Convert.ToInt32(cmd.ExecuteScalar())
                End Using
            End Function)
        End Function

        Public Function InsertReturnItem(item As PosReturnItemModel, tx As SqlTransaction) As Integer
            If item Is Nothing Then Throw New ArgumentNullException(NameOf(item))
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx))

            Const sql As String = "
                INSERT INTO tr_pos_return_items (
                    return_id, sale_item_id, product_id, batch_number, expiry_date,
                    qty_returned, disposition, unit_refund, line_refund
                )
                VALUES (
                    @ReturnId, @SaleItemId, @ProductId, @BatchNumber, @ExpiryDate,
                    @QtyReturned, @Disposition, @UnitRefund, @LineRefund
                );
                SELECT CAST(SCOPE_IDENTITY() AS INT);"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@ReturnId", SqlDbType.Int).Value = item.ReturnId
                    cmd.Parameters.Add("@SaleItemId", SqlDbType.Int).Value = item.SaleItemId
                    cmd.Parameters.Add("@ProductId", SqlDbType.Int).Value = item.ProductId
                    cmd.Parameters.Add("@BatchNumber", SqlDbType.NVarChar, 50).Value = item.BatchNumber
                    cmd.Parameters.Add("@ExpiryDate", SqlDbType.Date).Value = item.ExpiryDate.Date
                    cmd.Parameters.Add("@QtyReturned", SqlDbType.Int).Value = item.QtyReturned
                    cmd.Parameters.Add("@Disposition", SqlDbType.NVarChar, 30).Value = item.Disposition
                    cmd.Parameters.Add("@UnitRefund", SqlDbType.Decimal).Value = item.UnitRefund
                    cmd.Parameters.Add("@LineRefund", SqlDbType.Decimal).Value = item.LineRefund
                    Return Convert.ToInt32(cmd.ExecuteScalar())
                End Using
            End Function)
        End Function

        Public Function GetShiftAggregation(cashierId As Integer, shiftDate As DateTime, Optional tx As SqlTransaction = Nothing) As ShiftAggregationSummary
            Const sqlSales As String = "
                SELECT
                    COUNT(1) AS tx_count,
                    ISNULL(SUM(CASE WHEN payment_method = 'CASH' THEN grand_total_amount ELSE 0 END), 0) AS cash_total,
                    ISNULL(SUM(CASE WHEN payment_method = 'QRIS' THEN grand_total_amount ELSE 0 END), 0) AS qris_total,
                    ISNULL(SUM(CASE WHEN payment_method = 'DEBIT' THEN grand_total_amount ELSE 0 END), 0) AS debit_total
                FROM tr_pos_sales
                WHERE (@CashierId <= 0 OR cashier_id = @CashierId)
                  AND CAST(sale_date AS DATE) = @ShiftDate;"

            Const sqlRefunds As String = "
                SELECT ISNULL(SUM(r.refund_amount), 0) AS cash_refunds
                FROM tr_pos_returns r
                WHERE (@CashierId <= 0 OR r.returned_by = @CashierId)
                  AND CAST(r.returned_at AS DATE) = @ShiftDate;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim summary As New ShiftAggregationSummary With {
                    .CashierId = cashierId,
                    .ShiftDate = shiftDate.Date
                }

                Using cmd As SqlCommand = SqlHelper.CreateCommand(sqlSales, conn, activeTx)
                    cmd.Parameters.Add("@CashierId", SqlDbType.Int).Value = cashierId
                    cmd.Parameters.Add("@ShiftDate", SqlDbType.Date).Value = shiftDate.Date
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        If reader.Read() Then
                            summary.TransactionCount = SqlHelper.GetInt32(reader, "tx_count")
                            summary.CashSalesTotal = SqlHelper.GetDecimal(reader, "cash_total")
                            summary.QrisSalesTotal = SqlHelper.GetDecimal(reader, "qris_total")
                            summary.DebitSalesTotal = SqlHelper.GetDecimal(reader, "debit_total")
                        End If
                    End Using
                End Using

                Using cmdRef As SqlCommand = SqlHelper.CreateCommand(sqlRefunds, conn, activeTx)
                    cmdRef.Parameters.Add("@CashierId", SqlDbType.Int).Value = cashierId
                    cmdRef.Parameters.Add("@ShiftDate", SqlDbType.Date).Value = shiftDate.Date
                    summary.CashRefundsTotal = Convert.ToDecimal(cmdRef.ExecuteScalar())
                End Using

                Return summary
            End Function)
        End Function

        Public Function GetRecentShifts(Optional cashierId As Integer = 0, Optional tx As SqlTransaction = Nothing) As List(Of CashierShiftModel)
            Const sql As String = "
                SELECT
                    cs.shift_id, cs.shift_no, cs.cashier_id, u.full_name AS cashier_name,
                    cs.shift_date, cs.opened_at, cs.closed_at,
                    cs.opening_cash, cs.expected_cash_sales, cs.qris_total, cs.debit_total,
                    cs.actual_cash_counted, cs.variance_amount, cs.shift_status, cs.closing_notes
                FROM tr_cashier_shifts cs
                INNER JOIN ms_users u ON cs.cashier_id = u.user_id
                WHERE (@CashierId <= 0 OR cs.cashier_id = @CashierId)
                ORDER BY cs.shift_date DESC, cs.shift_id DESC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of CashierShiftModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@CashierId", SqlDbType.Int).Value = cashierId
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(New CashierShiftModel With {
                                .ShiftId = SqlHelper.GetInt32(reader, "shift_id"),
                                .ShiftNo = SqlHelper.GetString(reader, "shift_no"),
                                .CashierId = SqlHelper.GetInt32(reader, "cashier_id"),
                                .CashierName = SqlHelper.GetString(reader, "cashier_name"),
                                .ShiftDate = SqlHelper.GetDateTime(reader, "shift_date"),
                                .OpenedAt = SqlHelper.GetDateTime(reader, "opened_at"),
                                .ClosedAt = SqlHelper.GetNullableDateTime(reader, "closed_at"),
                                .OpeningCash = SqlHelper.GetDecimal(reader, "opening_cash"),
                                .ExpectedCashSales = SqlHelper.GetDecimal(reader, "expected_cash_sales"),
                                .QrisTotal = SqlHelper.GetDecimal(reader, "qris_total"),
                                .DebitTotal = SqlHelper.GetDecimal(reader, "debit_total"),
                                .ActualCashCounted = SqlHelper.GetDecimal(reader, "actual_cash_counted"),
                                .VarianceAmount = SqlHelper.GetDecimal(reader, "variance_amount"),
                                .ShiftStatus = SqlHelper.GetString(reader, "shift_status"),
                                .ClosingNotes = SqlHelper.GetString(reader, "closing_notes")
                            })
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function InsertShift(shift As CashierShiftModel, tx As SqlTransaction) As Integer
            If shift Is Nothing Then Throw New ArgumentNullException(NameOf(shift))
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx))

            Const sql As String = "
                INSERT INTO tr_cashier_shifts (
                    shift_no, cashier_id, shift_date, opened_at, closed_at,
                    opening_cash, expected_cash_sales, qris_total, debit_total,
                    actual_cash_counted, variance_amount, shift_status, closing_notes
                )
                VALUES (
                    @ShiftNo, @CashierId, @ShiftDate, @OpenedAt, @ClosedAt,
                    @OpeningCash, @ExpectedCashSales, @QrisTotal, @DebitTotal,
                    @ActualCashCounted, @VarianceAmount, @ShiftStatus, @ClosingNotes
                );
                SELECT CAST(SCOPE_IDENTITY() AS INT);"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@ShiftNo", SqlDbType.NVarChar, 40).Value = shift.ShiftNo
                    cmd.Parameters.Add("@CashierId", SqlDbType.Int).Value = shift.CashierId
                    cmd.Parameters.Add("@ShiftDate", SqlDbType.Date).Value = shift.ShiftDate.Date
                    cmd.Parameters.Add("@OpenedAt", SqlDbType.DateTime2).Value = shift.OpenedAt
                    cmd.Parameters.Add("@ClosedAt", SqlDbType.DateTime2).Value = If(shift.ClosedAt.HasValue, CObj(shift.ClosedAt.Value), DBNull.Value)
                    cmd.Parameters.Add("@OpeningCash", SqlDbType.Decimal).Value = shift.OpeningCash
                    cmd.Parameters.Add("@ExpectedCashSales", SqlDbType.Decimal).Value = shift.ExpectedCashSales
                    cmd.Parameters.Add("@QrisTotal", SqlDbType.Decimal).Value = shift.QrisTotal
                    cmd.Parameters.Add("@DebitTotal", SqlDbType.Decimal).Value = shift.DebitTotal
                    cmd.Parameters.Add("@ActualCashCounted", SqlDbType.Decimal).Value = shift.ActualCashCounted
                    cmd.Parameters.Add("@VarianceAmount", SqlDbType.Decimal).Value = shift.VarianceAmount
                    cmd.Parameters.Add("@ShiftStatus", SqlDbType.NVarChar, 20).Value = shift.ShiftStatus
                    cmd.Parameters.Add("@ClosingNotes", SqlDbType.NVarChar, 255).Value = SqlHelper.ToDbString(shift.ClosingNotes, True)
                    Return Convert.ToInt32(cmd.ExecuteScalar())
                End Using
            End Function)
        End Function
    End Class
End Namespace

