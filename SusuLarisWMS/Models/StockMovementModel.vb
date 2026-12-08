Option Strict On
Option Explicit On

Namespace Models
    ''' <summary>
    ''' Immutable stock ledger entry in tr_stock_movements.
    ''' </summary>
    Public Class StockMovementModel
        Public Property MovementId As Integer
        Public Property BatchId As Integer
        Public Property ProductId As Integer
        Public Property LocationId As Integer
        Public Property MovementType As String = String.Empty
        Public Property QtyChange As Integer
        Public Property QtyBefore As Integer
        Public Property QtyAfter As Integer
        Public Property RefNo As String = String.Empty
        Public Property CreatedBy As Integer
        Public Property CreatedAt As DateTime

        ' Joined display metadata
        Public Property BatchNumber As String = String.Empty
        Public Property ExpiryDate As DateTime
        Public Property SkuCode As String = String.Empty
        Public Property ProductName As String = String.Empty
        Public Property Unit As String = String.Empty
        Public Property LocationCode As String = String.Empty
        Public Property LocationType As String = String.Empty
        Public Property CreatedByName As String = String.Empty
    End Class
End Namespace
