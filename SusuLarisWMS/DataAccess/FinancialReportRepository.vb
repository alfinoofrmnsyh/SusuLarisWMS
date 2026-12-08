Option Strict On
Option Explicit On

Imports SusuLarisWMS.Models
Imports Microsoft.Data.SqlClient

Namespace DataAccess
    ''' <summary>
    ''' Repository for ADMIN financial summary, HPP, gross profit, and receivable queries (FIN01).
    ''' </summary>
    Public Class FinancialReportRepository
        Public Function GetSummaryKpis(fromDate As DateTime, toDate As DateTime, Optional tx As SqlTransaction = Nothing) As FinancialSummaryKpiModel
            Const sql As String = "
                SELECT
                    (
                        SELECT COUNT(1)
                        FROM tr_pos_sales s
                        WHERE s.sale_date >= @StartDate AND s.sale_date < @EndDateExclusive
                    ) AS tx_count,
                    (
                        SELECT ISNULL(SUM(s.grand_total_amount), 0)
                        FROM tr_pos_sales s
                        WHERE s.sale_date >= @StartDate AND s.sale_date < @EndDateExclusive
                    ) AS total_revenue,
                    (
                        SELECT ISNULL(SUM(psi.unit_cost_price * CAST(psi.qty_sold AS DECIMAL(14, 2))), 0)
                        FROM tr_pos_sale_items psi
                        INNER JOIN tr_pos_sales s ON psi.sale_id = s.sale_id
                        WHERE s.sale_date >= @StartDate AND s.sale_date < @EndDateExclusive
                    ) AS total_cogs,
                    (
                        SELECT ISNULL(SUM(psi.gross_profit), 0)
                        FROM tr_pos_sale_items psi
                        INNER JOIN tr_pos_sales s ON psi.sale_id = s.sale_id
                        WHERE s.sale_date >= @StartDate AND s.sale_date < @EndDateExclusive
                    ) AS total_gross_profit,
                    (
                        SELECT ISNULL(SUM(s.remaining_balance), 0)
                        FROM tr_pos_sales s
                        WHERE s.payment_method = 'TEMPO'
                          AND s.payment_status = 'BELUM_LUNAS'
                          AND s.remaining_balance > 0
                    ) AS active_receivables;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim model As New FinancialSummaryKpiModel()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@StartDate", SqlDbType.DateTime2).Value = fromDate.Date
                    cmd.Parameters.Add("@EndDateExclusive", SqlDbType.DateTime2).Value = toDate.Date.AddDays(1)
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        If reader.Read() Then
                            model.TransactionCount = SqlHelper.GetInt32(reader, "tx_count")
                            model.TotalRevenue = SqlHelper.GetDecimal(reader, "total_revenue")
                            model.TotalCogs = SqlHelper.GetDecimal(reader, "total_cogs")
                            model.TotalGrossProfit = SqlHelper.GetDecimal(reader, "total_gross_profit")
                            model.TotalActiveReceivables = SqlHelper.GetDecimal(reader, "active_receivables")
                        End If
                    End Using
                End Using
                Return model
            End Function)
        End Function

        Public Function GetPaymentChannelBreakdown(fromDate As DateTime, toDate As DateTime, Optional tx As SqlTransaction = Nothing) As List(Of PaymentChannelBreakdownModel)
            Const sql As String = "
                SELECT
                    SUM(CASE WHEN payment_method = 'CASH' THEN 1 ELSE 0 END) AS cash_cnt,
                    ISNULL(SUM(CASE WHEN payment_method = 'CASH' THEN grand_total_amount ELSE 0 END), 0) AS cash_amt,
                    SUM(CASE WHEN payment_method = 'QRIS' THEN 1 ELSE 0 END) AS qris_cnt,
                    ISNULL(SUM(CASE WHEN payment_method = 'QRIS' THEN grand_total_amount ELSE 0 END), 0) AS qris_amt,
                    SUM(CASE WHEN payment_method = 'DEBIT' THEN 1 ELSE 0 END) AS debit_cnt,
                    ISNULL(SUM(CASE WHEN payment_method = 'DEBIT' THEN grand_total_amount ELSE 0 END), 0) AS debit_amt,
                    SUM(CASE WHEN payment_method = 'TEMPO' THEN 1 ELSE 0 END) AS tempo_cnt,
                    ISNULL(SUM(CASE WHEN payment_method = 'TEMPO' THEN cash_received ELSE 0 END), 0) AS tempo_dp_amt
                FROM tr_pos_sales
                WHERE sale_date >= @StartDate AND sale_date < @EndDateExclusive;

                SELECT
                    COUNT(1) AS settle_cnt,
                    ISNULL(SUM(rp.amount), 0) AS settle_amt
                FROM tr_receivable_payments rp
                WHERE rp.payment_date >= @StartDate
                  AND rp.payment_date < @EndDateExclusive
                  AND ISNULL(rp.notes, N'') <> N'DP / Bayar Awal saat transaksi';"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of PaymentChannelBreakdownModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@StartDate", SqlDbType.DateTime2).Value = fromDate.Date
                    cmd.Parameters.Add("@EndDateExclusive", SqlDbType.DateTime2).Value = toDate.Date.AddDays(1)
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        If reader.Read() Then
                            results.Add(New PaymentChannelBreakdownModel With {
                                .ChannelName = "CASH",
                                .TransactionCount = SqlHelper.GetInt32(reader, "cash_cnt"),
                                .TotalAmount = SqlHelper.GetDecimal(reader, "cash_amt")
                            })
                            results.Add(New PaymentChannelBreakdownModel With {
                                .ChannelName = "QRIS",
                                .TransactionCount = SqlHelper.GetInt32(reader, "qris_cnt"),
                                .TotalAmount = SqlHelper.GetDecimal(reader, "qris_amt")
                            })
                            results.Add(New PaymentChannelBreakdownModel With {
                                .ChannelName = "DEBIT",
                                .TransactionCount = SqlHelper.GetInt32(reader, "debit_cnt"),
                                .TotalAmount = SqlHelper.GetDecimal(reader, "debit_amt")
                            })
                            results.Add(New PaymentChannelBreakdownModel With {
                                .ChannelName = "TEMPO (DP Masuk)",
                                .TransactionCount = SqlHelper.GetInt32(reader, "tempo_cnt"),
                                .TotalAmount = SqlHelper.GetDecimal(reader, "tempo_dp_amt")
                            })
                        End If

                        If reader.NextResult() AndAlso reader.Read() Then
                            results.Add(New PaymentChannelBreakdownModel With {
                                .ChannelName = "Pelunasan Piutang",
                                .TransactionCount = SqlHelper.GetInt32(reader, "settle_cnt"),
                                .TotalAmount = SqlHelper.GetDecimal(reader, "settle_amt")
                            })
                        End If
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function GetDailyBreakdown(fromDate As DateTime, toDate As DateTime, Optional tx As SqlTransaction = Nothing) As List(Of DailyFinancialRowModel)
            Const sql As String = "
                SELECT
                    CAST(s.sale_date AS DATE) AS sale_day,
                    COUNT(DISTINCT s.sale_id) AS tx_count,
                    ISNULL(SUM(item_agg.revenue), 0) AS revenue,
                    ISNULL(SUM(item_agg.cogs), 0) AS cogs,
                    ISNULL(SUM(item_agg.profit), 0) AS profit
                FROM tr_pos_sales s
                LEFT JOIN (
                    SELECT
                        sale_id,
                        SUM(line_total) AS revenue,
                        SUM(unit_cost_price * CAST(qty_sold AS DECIMAL(14, 2))) AS cogs,
                        SUM(gross_profit) AS profit
                    FROM tr_pos_sale_items
                    GROUP BY sale_id
                ) item_agg ON s.sale_id = item_agg.sale_id
                WHERE s.sale_date >= @StartDate AND s.sale_date < @EndDateExclusive
                GROUP BY CAST(s.sale_date AS DATE)
                ORDER BY sale_day DESC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of DailyFinancialRowModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@StartDate", SqlDbType.DateTime2).Value = fromDate.Date
                    cmd.Parameters.Add("@EndDateExclusive", SqlDbType.DateTime2).Value = toDate.Date.AddDays(1)
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(New DailyFinancialRowModel With {
                                .SaleDate = SqlHelper.GetDateTime(reader, "sale_day"),
                                .TransactionCount = SqlHelper.GetInt32(reader, "tx_count"),
                                .Revenue = SqlHelper.GetDecimal(reader, "revenue"),
                                .CostOfGoods = SqlHelper.GetDecimal(reader, "cogs"),
                                .GrossProfit = SqlHelper.GetDecimal(reader, "profit")
                            })
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function GetTopProfitProducts(fromDate As DateTime, toDate As DateTime, Optional topCount As Integer = 25, Optional tx As SqlTransaction = Nothing) As List(Of TopProfitProductModel)
            Const sql As String = "
                SELECT TOP (@TopCount)
                    p.sku_code,
                    p.product_name,
                    ISNULL(SUM(psi.qty_sold), 0) AS qty_pcs,
                    ISNULL(SUM(psi.line_total), 0) AS revenue,
                    ISNULL(SUM(psi.gross_profit), 0) AS gross_profit
                FROM tr_pos_sale_items psi
                INNER JOIN tr_pos_sales s ON psi.sale_id = s.sale_id
                INNER JOIN ms_products p ON psi.product_id = p.product_id
                WHERE s.sale_date >= @StartDate AND s.sale_date < @EndDateExclusive
                GROUP BY p.product_id, p.sku_code, p.product_name
                ORDER BY gross_profit DESC, revenue DESC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of TopProfitProductModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@TopCount", SqlDbType.Int).Value = Math.Max(1, topCount)
                    cmd.Parameters.Add("@StartDate", SqlDbType.DateTime2).Value = fromDate.Date
                    cmd.Parameters.Add("@EndDateExclusive", SqlDbType.DateTime2).Value = toDate.Date.AddDays(1)
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(New TopProfitProductModel With {
                                .SkuCode = SqlHelper.GetString(reader, "sku_code"),
                                .ProductName = SqlHelper.GetString(reader, "product_name"),
                                .QtySoldPcs = SqlHelper.GetInt32(reader, "qty_pcs"),
                                .Revenue = SqlHelper.GetDecimal(reader, "revenue"),
                                .GrossProfit = SqlHelper.GetDecimal(reader, "gross_profit")
                            })
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function
    End Class
End Namespace

