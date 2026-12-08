Option Strict On
Option Explicit On

Namespace Models
    ''' <summary>
    ''' Executive financial KPIs for ADMIN Financial Report (FIN01).
    ''' </summary>
    Public Class FinancialSummaryKpiModel
        Public Property TotalRevenue As Decimal
        Public Property TotalCogs As Decimal
        Public Property TotalGrossProfit As Decimal
        Public Property TotalActiveReceivables As Decimal
        Public Property TransactionCount As Integer

        Public ReadOnly Property MarginPercentDisplay As String
            Get
                If TotalRevenue <= 0D Then Return "Margin: 0%"
                Dim pct As Decimal = Math.Round((TotalGrossProfit / TotalRevenue) * 100D, 1, MidpointRounding.AwayFromZero)
                Return $"Margin: {pct:0.#}%"
            End Get
        End Property
    End Class

    ''' <summary>
    ''' Revenue / cash-in breakdown across CASH, QRIS, DEBIT, TEMPO DP, and Receivable Settlements.
    ''' </summary>
    Public Class PaymentChannelBreakdownModel
        Public Property ChannelName As String = String.Empty
        Public Property TransactionCount As Integer
        Public Property TotalAmount As Decimal
    End Class

    ''' <summary>
    ''' Daily aggregated sales, HPP, and gross profit row.
    ''' </summary>
    Public Class DailyFinancialRowModel
        Public Property SaleDate As DateTime
        Public Property TransactionCount As Integer
        Public Property Revenue As Decimal
        Public Property CostOfGoods As Decimal
        Public Property GrossProfit As Decimal

        Public ReadOnly Property SaleDateDisplay As String
            Get
                Return SaleDate.ToString("dd MMM yyyy")
            End Get
        End Property
    End Class

    ''' <summary>
    ''' Top-selling dairy SKUs ranked by net gross profit.
    ''' </summary>
    Public Class TopProfitProductModel
        Public Property SkuCode As String = String.Empty
        Public Property ProductName As String = String.Empty
        Public Property QtySoldPcs As Integer
        Public Property Revenue As Decimal
        Public Property GrossProfit As Decimal
    End Class

    ''' <summary>
    ''' Complete data bundle for Financial Report view and export.
    ''' </summary>
    Public Class FinancialReportBundle
        Public Property Kpis As New FinancialSummaryKpiModel()
        Public Property PaymentChannels As New List(Of PaymentChannelBreakdownModel)()
        Public Property DailySummary As New List(Of DailyFinancialRowModel)()
        Public Property TopProducts As New List(Of TopProfitProductModel)()
    End Class
End Namespace

