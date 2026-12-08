Option Strict On
Option Explicit On

Namespace Models
    ''' <summary>
    ''' Cashier shift closing and drawer reconciliation record in tr_cashier_shifts.
    ''' </summary>
    Public Class CashierShiftModel
        Public Property ShiftId As Integer
        Public Property ShiftNo As String = String.Empty
        Public Property CashierId As Integer
        Public Property CashierName As String = String.Empty
        Public Property ShiftDate As DateTime
        Public Property OpenedAt As DateTime
        Public Property ClosedAt As DateTime?
        Public Property OpeningCash As Decimal
        Public Property ExpectedCashSales As Decimal
        Public Property QrisTotal As Decimal
        Public Property DebitTotal As Decimal
        Public Property ActualCashCounted As Decimal
        Public Property VarianceAmount As Decimal
        Public Property ShiftStatus As String = "CLOSED"
        Public Property ClosingNotes As String = String.Empty
    End Class

    ''' <summary>
    ''' Aggregated shift totals computed from tr_pos_sales and tr_pos_returns.
    ''' </summary>
    Public Class ShiftAggregationSummary
        Public Property ShiftDate As DateTime
        Public Property CashierId As Integer
        Public Property TransactionCount As Integer
        Public Property CashSalesTotal As Decimal
        Public Property QrisSalesTotal As Decimal
        Public Property DebitSalesTotal As Decimal
        Public Property CashRefundsTotal As Decimal

        Public ReadOnly Property TotalRevenue As Decimal
            Get
                Return CashSalesTotal + QrisSalesTotal + DebitSalesTotal
            End Get
        End Property
    End Class
End Namespace

