Option Strict On
Option Explicit On

Namespace Models
    ''' <summary>
    ''' POS Customer Return header in tr_pos_returns.
    ''' </summary>
    Public Class PosReturnModel
        Public Property ReturnId As Integer
        Public Property ReturnNo As String = String.Empty
        Public Property SaleId As Integer
        Public Property InvoiceNo As String = String.Empty
        Public Property ReturnedBy As Integer
        Public Property ReturnedByName As String = String.Empty
        Public Property ReturnedAt As DateTime
        Public Property RefundAmount As Decimal
        Public Property Notes As String = String.Empty
        Public Property Items As New List(Of PosReturnItemModel)()
    End Class

    ''' <summary>
    ''' POS Return line item with FEFO disposition in tr_pos_return_items.
    ''' </summary>
    Public Class PosReturnItemModel
        Public Property ReturnItemId As Integer
        Public Property ReturnId As Integer
        Public Property SaleItemId As Integer
        Public Property ProductId As Integer
        Public Property BatchNumber As String = String.Empty
        Public Property ExpiryDate As DateTime
        Public Property QtyReturned As Integer
        Public Property Disposition As String = "RESTOCK_DISPLAY"
        Public Property UnitRefund As Decimal
        Public Property LineRefund As Decimal
    End Class

    ''' <summary>
    ''' Returnable batch allocation row derived from tr_pos_sale_batch_allocations minus prior returns.
    ''' </summary>
    Public Class ReturnableSaleItemModel
        Public Property AllocationId As Integer
        Public Property SaleItemId As Integer
        Public Property ProductId As Integer
        Public Property SkuCode As String = String.Empty
        Public Property ProductName As String = String.Empty
        Public Property Unit As String = String.Empty
        Public Property BatchId As Integer
        Public Property LocationId As Integer
        Public Property BatchNumber As String = String.Empty
        Public Property MfgDate As DateTime
        Public Property ExpiryDate As DateTime
        Public Property QtySoldInBatch As Integer
        Public Property QtyAlreadyReturned As Integer
        Public Property UnitNetRefund As Decimal

        Public ReadOnly Property QtyRemainingReturnable As Integer
            Get
                Return Math.Max(0, QtySoldInBatch - QtyAlreadyReturned)
            End Get
        End Property

        Public ReadOnly Property IsBatchExpired As Boolean
            Get
                Return ExpiryDate.Date < DateTime.Today
            End Get
        End Property

        Public ReadOnly Property AutoFefoDisposition As String
            Get
                Return If(IsBatchExpired, "DISPOSE_EXPIRED", "RESTOCK_DISPLAY")
            End Get
        End Property

        Public ReadOnly Property DisplayLabel As String
            Get
                Dim expTag As String = If(IsBatchExpired, "EXPIRED -> DISPOSE", "AKTIF -> RESTOCK")
                Return $"{SkuCode} | {ProductName} | Batch {BatchNumber} (Sisa retur: {QtyRemainingReturnable}, {expTag})"
            End Get
        End Property
    End Class
End Namespace

