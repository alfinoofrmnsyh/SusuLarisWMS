Option Strict On
Option Explicit On

Imports SusuLarisWMS.Models
Imports Microsoft.Data.SqlClient

Namespace DataAccess
    ''' <summary>
    ''' Repository for tr_pos_sales, tr_pos_sale_items, and tr_pos_sale_batch_allocations.
    ''' </summary>
    Public Class PosSaleRepository
        Public Function InsertSale(sale As PosSaleModel, tx As SqlTransaction) As Integer
            If sale Is Nothing Then Throw New ArgumentNullException(NameOf(sale))
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx), "InsertSale requires an active SqlTransaction.")

            Const sql As String = "
                INSERT INTO tr_pos_sales (
                    invoice_no, cashier_id, sale_date, subtotal_amount, total_discount_amount,
                    grand_total_amount, cash_received, change_amount, payment_method,
                    customer_name, customer_phone, due_date, paid_amount, remaining_balance, payment_status
                )
                VALUES (
                    @InvoiceNo, @CashierId, @SaleDate, @SubtotalAmount, @TotalDiscountAmount,
                    @GrandTotalAmount, @CashReceived, @ChangeAmount, @PaymentMethod,
                    @CustomerName, @CustomerPhone, @DueDate, @PaidAmount, @RemainingBalance, @PaymentStatus
                );
                SELECT CAST(SCOPE_IDENTITY() AS INT);"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@InvoiceNo", SqlDbType.NVarChar, 40).Value = sale.InvoiceNo
                    cmd.Parameters.Add("@CashierId", SqlDbType.Int).Value = sale.CashierId
                    cmd.Parameters.Add("@SaleDate", SqlDbType.DateTime2).Value = sale.SaleDate
                    cmd.Parameters.Add("@SubtotalAmount", SqlDbType.Decimal).Value = sale.SubtotalAmount
                    cmd.Parameters.Add("@TotalDiscountAmount", SqlDbType.Decimal).Value = sale.TotalDiscountAmount
                    cmd.Parameters.Add("@GrandTotalAmount", SqlDbType.Decimal).Value = sale.GrandTotalAmount
                    cmd.Parameters.Add("@CashReceived", SqlDbType.Decimal).Value = sale.CashReceived
                    cmd.Parameters.Add("@ChangeAmount", SqlDbType.Decimal).Value = sale.ChangeAmount
                    cmd.Parameters.Add("@PaymentMethod", SqlDbType.NVarChar, 20).Value = sale.PaymentMethod
                    cmd.Parameters.Add("@CustomerName", SqlDbType.NVarChar, 120).Value = SqlHelper.ToDbString(sale.CustomerName, True)
                    cmd.Parameters.Add("@CustomerPhone", SqlDbType.NVarChar, 30).Value = SqlHelper.ToDbString(sale.CustomerPhone, True)
                    cmd.Parameters.Add("@DueDate", SqlDbType.Date).Value = If(sale.DueDate.HasValue, CObj(sale.DueDate.Value.Date), DBNull.Value)
                    cmd.Parameters.Add("@PaidAmount", SqlDbType.Decimal).Value = sale.PaidAmount
                    cmd.Parameters.Add("@RemainingBalance", SqlDbType.Decimal).Value = sale.RemainingBalance
                    cmd.Parameters.Add("@PaymentStatus", SqlDbType.VarChar, 20).Value = If(String.IsNullOrWhiteSpace(sale.PaymentStatus), "LUNAS", sale.PaymentStatus)
                    Return Convert.ToInt32(cmd.ExecuteScalar())
                End Using
            End Function)
        End Function

        Public Function InsertSaleItem(item As PosSaleItemModel, tx As SqlTransaction) As Integer
            If item Is Nothing Then Throw New ArgumentNullException(NameOf(item))
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx), "InsertSaleItem requires an active SqlTransaction.")

            Const sql As String = "
                INSERT INTO tr_pos_sale_items (
                    sale_id, product_id, qty_sold, unit_price, unit_cost_price,
                    discount_percent, discount_amount, line_total, gross_profit
                )
                VALUES (
                    @SaleId, @ProductId, @QtySold, @UnitPrice, @UnitCostPrice,
                    @DiscountPercent, @DiscountAmount, @LineTotal, @GrossProfit
                );
                SELECT CAST(SCOPE_IDENTITY() AS INT);"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@SaleId", SqlDbType.Int).Value = item.SaleId
                    cmd.Parameters.Add("@ProductId", SqlDbType.Int).Value = item.ProductId
                    cmd.Parameters.Add("@QtySold", SqlDbType.Int).Value = item.QtySold
                    cmd.Parameters.Add("@UnitPrice", SqlDbType.Decimal).Value = item.UnitPrice
                    cmd.Parameters.Add("@UnitCostPrice", SqlDbType.Decimal).Value = item.UnitCostPrice
                    cmd.Parameters.Add("@DiscountPercent", SqlDbType.Decimal).Value = item.DiscountPercent
                    cmd.Parameters.Add("@DiscountAmount", SqlDbType.Decimal).Value = item.DiscountAmount
                    cmd.Parameters.Add("@LineTotal", SqlDbType.Decimal).Value = item.LineTotal
                    cmd.Parameters.Add("@GrossProfit", SqlDbType.Decimal).Value = item.GrossProfit
                    Return Convert.ToInt32(cmd.ExecuteScalar())
                End Using
            End Function)
        End Function

        Public Function InsertBatchAllocation(allocation As PosSaleBatchAllocationModel, tx As SqlTransaction) As Integer
            If allocation Is Nothing Then Throw New ArgumentNullException(NameOf(allocation))
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx), "InsertBatchAllocation requires an active SqlTransaction.")

            Const sql As String = "
                INSERT INTO tr_pos_sale_batch_allocations (
                    sale_item_id, batch_id, batch_number, expiry_date, qty_deducted, applied_discount_percent
                )
                VALUES (
                    @SaleItemId, @BatchId, @BatchNumber, @ExpiryDate, @QtyDeducted, @AppliedDiscountPercent
                );
                SELECT CAST(SCOPE_IDENTITY() AS INT);"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@SaleItemId", SqlDbType.Int).Value = allocation.SaleItemId
                    cmd.Parameters.Add("@BatchId", SqlDbType.Int).Value = allocation.BatchId
                    cmd.Parameters.Add("@BatchNumber", SqlDbType.NVarChar, 50).Value = allocation.BatchNumber
                    cmd.Parameters.Add("@ExpiryDate", SqlDbType.Date).Value = allocation.ExpiryDate.Date
                    cmd.Parameters.Add("@QtyDeducted", SqlDbType.Int).Value = allocation.QtyDeducted
                    cmd.Parameters.Add("@AppliedDiscountPercent", SqlDbType.Decimal).Value = allocation.AppliedDiscountPercent
                    Return Convert.ToInt32(cmd.ExecuteScalar())
                End Using
            End Function)
        End Function

        Public Function GetSales(
            Optional fromDate As DateTime? = Nothing,
            Optional toDate As DateTime? = Nothing,
            Optional searchKeyword As String = Nothing,
            Optional tx As SqlTransaction = Nothing
        ) As List(Of PosSaleModel)
            Const sql As String = "
                SELECT
                    s.sale_id, s.invoice_no, s.cashier_id, u.full_name AS cashier_name,
                    s.sale_date, s.subtotal_amount, s.total_discount_amount,
                    s.grand_total_amount, s.cash_received, s.change_amount, s.payment_method,
                    s.customer_name, s.customer_phone, s.due_date,
                    s.paid_amount, s.remaining_balance, s.payment_status,
                    ISNULL((SELECT SUM(psi.gross_profit) FROM tr_pos_sale_items psi WHERE psi.sale_id = s.sale_id), 0) AS total_gross_profit
                FROM tr_pos_sales s
                INNER JOIN ms_users u ON s.cashier_id = u.user_id
                WHERE (@FromDate IS NULL OR s.sale_date >= @FromDate)
                  AND (@ToDateExclusive IS NULL OR s.sale_date < @ToDateExclusive)
                  AND (@Keyword IS NULL
                       OR s.invoice_no LIKE @KeywordPattern
                       OR u.full_name LIKE @KeywordPattern
                       OR s.payment_method LIKE @KeywordPattern
                       OR ISNULL(s.customer_name, '') LIKE @KeywordPattern)
                ORDER BY s.sale_date DESC, s.sale_id DESC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of PosSaleModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    Dim cleanKw As String = If(String.IsNullOrWhiteSpace(searchKeyword), Nothing, searchKeyword.Trim())
                    Dim pattern As String = If(cleanKw Is Nothing, Nothing, $"%{cleanKw}%")
                    Dim fromVal As DateTime? = If(fromDate.HasValue, fromDate.Value.Date, CType(Nothing, DateTime?))
                    Dim toExcl As DateTime? = If(toDate.HasValue, toDate.Value.Date.AddDays(1), CType(Nothing, DateTime?))

                    cmd.Parameters.Add("@FromDate", SqlDbType.DateTime2).Value = If(fromVal.HasValue, CObj(fromVal.Value), DBNull.Value)
                    cmd.Parameters.Add("@ToDateExclusive", SqlDbType.DateTime2).Value = If(toExcl.HasValue, CObj(toExcl.Value), DBNull.Value)
                    cmd.Parameters.Add("@Keyword", SqlDbType.NVarChar, 100).Value = SqlHelper.ToDbValue(cleanKw)
                    cmd.Parameters.Add("@KeywordPattern", SqlDbType.NVarChar, 102).Value = SqlHelper.ToDbValue(pattern)

                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(MapSaleHeader(reader))
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function GetSaleWithDetailsById(saleId As Integer, Optional tx As SqlTransaction = Nothing) As PosSaleModel
            Const headerSql As String = "
                SELECT
                    s.sale_id, s.invoice_no, s.cashier_id, u.full_name AS cashier_name,
                    s.sale_date, s.subtotal_amount, s.total_discount_amount,
                    s.grand_total_amount, s.cash_received, s.change_amount, s.payment_method,
                    s.customer_name, s.customer_phone, s.due_date,
                    s.paid_amount, s.remaining_balance, s.payment_status,
                    ISNULL((SELECT SUM(psi.gross_profit) FROM tr_pos_sale_items psi WHERE psi.sale_id = s.sale_id), 0) AS total_gross_profit
                FROM tr_pos_sales s
                INNER JOIN ms_users u ON s.cashier_id = u.user_id
                WHERE s.sale_id = @SaleId;"

            Return LoadSaleDetailsInternal(headerSql, "@SaleId", SqlDbType.Int, saleId, tx)
        End Function

        Public Function GetSaleWithDetailsByInvoice(invoiceNo As String, Optional tx As SqlTransaction = Nothing) As PosSaleModel
            Const headerSql As String = "
                SELECT
                    s.sale_id, s.invoice_no, s.cashier_id, u.full_name AS cashier_name,
                    s.sale_date, s.subtotal_amount, s.total_discount_amount,
                    s.grand_total_amount, s.cash_received, s.change_amount, s.payment_method,
                    s.customer_name, s.customer_phone, s.due_date,
                    s.paid_amount, s.remaining_balance, s.payment_status,
                    ISNULL((SELECT SUM(psi.gross_profit) FROM tr_pos_sale_items psi WHERE psi.sale_id = s.sale_id), 0) AS total_gross_profit
                FROM tr_pos_sales s
                INNER JOIN ms_users u ON s.cashier_id = u.user_id
                WHERE s.invoice_no = @InvoiceNo;"

            Return LoadSaleDetailsInternal(headerSql, "@InvoiceNo", SqlDbType.NVarChar, invoiceNo, tx)
        End Function

        Private Function LoadSaleDetailsInternal(
            headerSql As String,
            paramName As String,
            paramType As SqlDbType,
            paramValue As Object,
            tx As SqlTransaction
        ) As PosSaleModel
            Const itemsSql As String = "
                SELECT
                    si.sale_item_id, si.sale_id, si.product_id,
                    p.sku_code, p.product_name, p.unit,
                    si.qty_sold, si.unit_price, si.unit_cost_price,
                    si.discount_percent, si.discount_amount, si.line_total, si.gross_profit
                FROM tr_pos_sale_items si
                INNER JOIN ms_products p ON si.product_id = p.product_id
                WHERE si.sale_id = @SaleId
                ORDER BY si.sale_item_id ASC;"

            Const allocSql As String = "
                SELECT
                    a.allocation_id, a.sale_item_id, a.batch_id, a.batch_number,
                    a.expiry_date, a.qty_deducted, a.applied_discount_percent,
                    ISNULL(l.location_type, 'DISPLAY_SHELF') AS source_location_type,
                    ISNULL(l.location_code, '') AS location_code
                FROM tr_pos_sale_batch_allocations a
                INNER JOIN tr_pos_sale_items si ON a.sale_item_id = si.sale_item_id
                LEFT JOIN tr_inventory_batches b ON a.batch_id = b.batch_id
                LEFT JOIN ms_locations l ON b.location_id = l.location_id
                WHERE si.sale_id = @SaleId
                ORDER BY a.allocation_id ASC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim sale As PosSaleModel = Nothing
                Using cmd As SqlCommand = SqlHelper.CreateCommand(headerSql, conn, activeTx)
                    cmd.Parameters.Add(paramName, paramType).Value = paramValue
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        If reader.Read() Then
                            sale = MapSaleHeader(reader)
                        End If
                    End Using
                End Using

                If sale Is Nothing Then Return Nothing

                Dim itemLookup As New Dictionary(Of Integer, PosSaleItemModel)()
                Using cmdItems As SqlCommand = SqlHelper.CreateCommand(itemsSql, conn, activeTx)
                    cmdItems.Parameters.Add("@SaleId", SqlDbType.Int).Value = sale.SaleId
                    Using reader As SqlDataReader = cmdItems.ExecuteReader()
                        While reader.Read()
                            Dim item As New PosSaleItemModel With {
                                .SaleItemId = SqlHelper.GetInt32(reader, "sale_item_id"),
                                .SaleId = SqlHelper.GetInt32(reader, "sale_id"),
                                .ProductId = SqlHelper.GetInt32(reader, "product_id"),
                                .SkuCode = SqlHelper.GetString(reader, "sku_code"),
                                .ProductName = SqlHelper.GetString(reader, "product_name"),
                                .Unit = SqlHelper.GetString(reader, "unit"),
                                .QtySold = SqlHelper.GetInt32(reader, "qty_sold"),
                                .UnitPrice = SqlHelper.GetDecimal(reader, "unit_price"),
                                .UnitCostPrice = SqlHelper.GetDecimal(reader, "unit_cost_price"),
                                .DiscountPercent = SqlHelper.GetDecimal(reader, "discount_percent"),
                                .DiscountAmount = SqlHelper.GetDecimal(reader, "discount_amount"),
                                .LineTotal = SqlHelper.GetDecimal(reader, "line_total"),
                                .GrossProfit = SqlHelper.GetDecimal(reader, "gross_profit")
                            }
                            sale.Items.Add(item)
                            itemLookup(item.SaleItemId) = item
                        End While
                    End Using
                End Using

                Using cmdAlloc As SqlCommand = SqlHelper.CreateCommand(allocSql, conn, activeTx)
                    cmdAlloc.Parameters.Add("@SaleId", SqlDbType.Int).Value = sale.SaleId
                    Using reader As SqlDataReader = cmdAlloc.ExecuteReader()
                        While reader.Read()
                            Dim saleItemId As Integer = SqlHelper.GetInt32(reader, "sale_item_id")
                            If itemLookup.ContainsKey(saleItemId) Then
                                itemLookup(saleItemId).BatchAllocations.Add(New PosSaleBatchAllocationModel With {
                                    .AllocationId = SqlHelper.GetInt32(reader, "allocation_id"),
                                    .SaleItemId = saleItemId,
                                    .BatchId = SqlHelper.GetInt32(reader, "batch_id"),
                                    .BatchNumber = SqlHelper.GetString(reader, "batch_number"),
                                    .ExpiryDate = SqlHelper.GetDateTime(reader, "expiry_date"),
                                    .QtyDeducted = SqlHelper.GetInt32(reader, "qty_deducted"),
                                    .AppliedDiscountPercent = SqlHelper.GetDecimal(reader, "applied_discount_percent"),
                                    .SourceLocationType = SqlHelper.GetString(reader, "source_location_type"),
                                    .LocationCode = SqlHelper.GetString(reader, "location_code")
                                })
                            End If
                        End While
                    End Using
                End Using

                Return sale
            End Function)
        End Function

        Public Function GetTodayPosSummary(Optional cashierId As Integer = 0, Optional asOfDate As DateTime? = Nothing, Optional tx As SqlTransaction = Nothing) As TodayPosSummaryModel
            Const sql As String = "
                SELECT
                    COUNT(1) AS tx_count,
                    ISNULL(SUM(grand_total_amount), 0) AS total_revenue,
                    ISNULL((
                        SELECT SUM(psi.gross_profit)
                        FROM tr_pos_sale_items psi
                        INNER JOIN tr_pos_sales s2 ON psi.sale_id = s2.sale_id
                        WHERE (@CashierId <= 0 OR s2.cashier_id = @CashierId)
                          AND s2.sale_date >= @StartDate
                          AND s2.sale_date < @EndDate
                    ), 0) AS total_gross_profit
                FROM tr_pos_sales
                WHERE (@CashierId <= 0 OR cashier_id = @CashierId)
                  AND sale_date >= @StartDate
                  AND sale_date < @EndDate;"

            Dim d As DateTime = If(asOfDate.HasValue, asOfDate.Value.Date, DateTime.Today)
            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim res As New TodayPosSummaryModel()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@CashierId", SqlDbType.Int).Value = cashierId
                    cmd.Parameters.Add("@StartDate", SqlDbType.DateTime2).Value = d
                    cmd.Parameters.Add("@EndDate", SqlDbType.DateTime2).Value = d.AddDays(1)
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        If reader.Read() Then
                            res.TransactionCount = SqlHelper.GetInt32(reader, "tx_count")
                            res.TotalRevenue = SqlHelper.GetDecimal(reader, "total_revenue")
                            res.TotalGrossProfit = SqlHelper.GetDecimal(reader, "total_gross_profit")
                        End If
                    End Using
                End Using
                Return res
            End Function)
        End Function

        Public Function GetRecentSalesByCashier(cashierId As Integer, topCount As Integer, Optional tx As SqlTransaction = Nothing) As List(Of PosSaleModel)
            Const sql As String = "
                SELECT TOP (@TopCount)
                    s.sale_id, s.invoice_no, s.cashier_id, u.full_name AS cashier_name,
                    s.sale_date, s.subtotal_amount, s.total_discount_amount,
                    s.grand_total_amount, s.cash_received, s.change_amount, s.payment_method,
                    s.customer_name, s.customer_phone, s.due_date,
                    s.paid_amount, s.remaining_balance, s.payment_status,
                    ISNULL((SELECT SUM(psi.gross_profit) FROM tr_pos_sale_items psi WHERE psi.sale_id = s.sale_id), 0) AS total_gross_profit
                FROM tr_pos_sales s
                INNER JOIN ms_users u ON s.cashier_id = u.user_id
                WHERE (@CashierId <= 0 OR s.cashier_id = @CashierId)
                ORDER BY s.sale_date DESC, s.sale_id DESC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of PosSaleModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@TopCount", SqlDbType.Int).Value = Math.Max(1, topCount)
                    cmd.Parameters.Add("@CashierId", SqlDbType.Int).Value = cashierId
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(MapSaleHeader(reader))
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function GetReceivables(
            Optional includeSettled As Boolean = False,
            Optional searchKeyword As String = Nothing,
            Optional tx As SqlTransaction = Nothing
        ) As List(Of PosSaleModel)
            Const sql As String = "
                SELECT
                    s.sale_id, s.invoice_no, s.cashier_id, u.full_name AS cashier_name,
                    s.sale_date, s.subtotal_amount, s.total_discount_amount,
                    s.grand_total_amount, s.cash_received, s.change_amount, s.payment_method,
                    s.customer_name, s.customer_phone, s.due_date,
                    s.paid_amount, s.remaining_balance, s.payment_status,
                    ISNULL((SELECT SUM(psi.gross_profit) FROM tr_pos_sale_items psi WHERE psi.sale_id = s.sale_id), 0) AS total_gross_profit
                FROM tr_pos_sales s
                INNER JOIN ms_users u ON s.cashier_id = u.user_id
                WHERE s.payment_method = 'TEMPO'
                  AND (@IncludeSettled = 1 OR s.payment_status = 'BELUM_LUNAS')
                  AND (@Keyword IS NULL
                       OR s.invoice_no LIKE @KeywordPattern
                       OR ISNULL(s.customer_name, '') LIKE @KeywordPattern
                       OR ISNULL(s.customer_phone, '') LIKE @KeywordPattern)
                ORDER BY
                    CASE WHEN s.payment_status = 'BELUM_LUNAS' THEN 0 ELSE 1 END ASC,
                    ISNULL(s.due_date, CAST(s.sale_date AS DATE)) ASC,
                    s.sale_id DESC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of PosSaleModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    Dim cleanKw As String = If(String.IsNullOrWhiteSpace(searchKeyword), Nothing, searchKeyword.Trim())
                    Dim pattern As String = If(cleanKw Is Nothing, Nothing, $"%{cleanKw}%")
                    cmd.Parameters.Add("@IncludeSettled", SqlDbType.Bit).Value = includeSettled
                    cmd.Parameters.Add("@Keyword", SqlDbType.NVarChar, 120).Value = SqlHelper.ToDbValue(cleanKw)
                    cmd.Parameters.Add("@KeywordPattern", SqlDbType.NVarChar, 122).Value = SqlHelper.ToDbValue(pattern)

                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(MapSaleHeader(reader))
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function GetReceivablePayments(saleId As Integer, Optional tx As SqlTransaction = Nothing) As List(Of ReceivablePaymentModel)
            Const sql As String = "
                SELECT
                    rp.payment_id, rp.transaction_id, rp.payment_date, rp.amount,
                    rp.payment_method, rp.notes, rp.received_by, u.full_name AS received_by_name
                FROM tr_receivable_payments rp
                INNER JOIN ms_users u ON rp.received_by = u.user_id
                WHERE rp.transaction_id = @SaleId
                ORDER BY rp.payment_date DESC, rp.payment_id DESC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of ReceivablePaymentModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@SaleId", SqlDbType.Int).Value = saleId
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(New ReceivablePaymentModel With {
                                .PaymentId = SqlHelper.GetInt32(reader, "payment_id"),
                                .TransactionId = SqlHelper.GetInt32(reader, "transaction_id"),
                                .PaymentDate = SqlHelper.GetDateTime(reader, "payment_date"),
                                .Amount = SqlHelper.GetDecimal(reader, "amount"),
                                .PaymentMethod = SqlHelper.GetString(reader, "payment_method"),
                                .Notes = SqlHelper.GetString(reader, "notes"),
                                .ReceivedBy = SqlHelper.GetInt32(reader, "received_by"),
                                .ReceivedByName = SqlHelper.GetString(reader, "received_by_name")
                            })
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function InsertReceivablePayment(payment As ReceivablePaymentModel, tx As SqlTransaction) As Integer
            If payment Is Nothing Then Throw New ArgumentNullException(NameOf(payment))
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx))

            Const sql As String = "
                INSERT INTO tr_receivable_payments (
                    transaction_id, payment_date, amount, payment_method, notes, received_by
                )
                VALUES (
                    @TransactionId, @PaymentDate, @Amount, @PaymentMethod, @Notes, @ReceivedBy
                );
                SELECT CAST(SCOPE_IDENTITY() AS INT);"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@TransactionId", SqlDbType.Int).Value = payment.TransactionId
                    cmd.Parameters.Add("@PaymentDate", SqlDbType.DateTime2).Value = payment.PaymentDate
                    cmd.Parameters.Add("@Amount", SqlDbType.Decimal).Value = payment.Amount
                    cmd.Parameters.Add("@PaymentMethod", SqlDbType.VarChar, 20).Value = payment.PaymentMethod
                    cmd.Parameters.Add("@Notes", SqlDbType.NVarChar, 200).Value = SqlHelper.ToDbString(payment.Notes, True)
                    cmd.Parameters.Add("@ReceivedBy", SqlDbType.Int).Value = payment.ReceivedBy
                    Return Convert.ToInt32(cmd.ExecuteScalar())
                End Using
            End Function)
        End Function

        Public Function UpdateSaleReceivableBalance(
            saleId As Integer,
            expectedRemaining As Decimal,
            newPaidAmount As Decimal,
            newRemainingBalance As Decimal,
            newStatus As String,
            tx As SqlTransaction
        ) As Boolean
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx))

            Const sql As String = "
                UPDATE tr_pos_sales
                SET paid_amount = @NewPaid,
                    remaining_balance = @NewRemaining,
                    payment_status = @NewStatus
                WHERE sale_id = @SaleId
                  AND remaining_balance = @ExpectedRemaining;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@NewPaid", SqlDbType.Decimal).Value = newPaidAmount
                    cmd.Parameters.Add("@NewRemaining", SqlDbType.Decimal).Value = newRemainingBalance
                    cmd.Parameters.Add("@NewStatus", SqlDbType.VarChar, 20).Value = newStatus
                    cmd.Parameters.Add("@SaleId", SqlDbType.Int).Value = saleId
                    cmd.Parameters.Add("@ExpectedRemaining", SqlDbType.Decimal).Value = expectedRemaining
                    Return cmd.ExecuteNonQuery() = 1
                End Using
            End Function)
        End Function

        Private Shared Function MapSaleHeader(reader As SqlDataReader) As PosSaleModel
            Return New PosSaleModel With {
                .SaleId = SqlHelper.GetInt32(reader, "sale_id"),
                .InvoiceNo = SqlHelper.GetString(reader, "invoice_no"),
                .CashierId = SqlHelper.GetInt32(reader, "cashier_id"),
                .CashierName = SqlHelper.GetString(reader, "cashier_name"),
                .SaleDate = SqlHelper.GetDateTime(reader, "sale_date"),
                .SubtotalAmount = SqlHelper.GetDecimal(reader, "subtotal_amount"),
                .TotalDiscountAmount = SqlHelper.GetDecimal(reader, "total_discount_amount"),
                .GrandTotalAmount = SqlHelper.GetDecimal(reader, "grand_total_amount"),
                .CashReceived = SqlHelper.GetDecimal(reader, "cash_received"),
                .ChangeAmount = SqlHelper.GetDecimal(reader, "change_amount"),
                .PaymentMethod = SqlHelper.GetString(reader, "payment_method"),
                .CustomerName = SqlHelper.GetString(reader, "customer_name"),
                .CustomerPhone = SqlHelper.GetString(reader, "customer_phone"),
                .DueDate = SqlHelper.GetNullableDateTime(reader, "due_date"),
                .PaidAmount = SqlHelper.GetDecimal(reader, "paid_amount"),
                .RemainingBalance = SqlHelper.GetDecimal(reader, "remaining_balance"),
                .PaymentStatus = SqlHelper.GetString(reader, "payment_status"),
                .TotalGrossProfit = SqlHelper.GetDecimal(reader, "total_gross_profit")
            }
        End Function
    End Class
End Namespace

