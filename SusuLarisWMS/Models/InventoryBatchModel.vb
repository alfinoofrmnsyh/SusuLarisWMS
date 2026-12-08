Option Strict On
Option Explicit On

Namespace Models
    ''' <summary>
    ''' Core FEFO stock record per (product_id, location_id, batch_number, expiry_date) in tr_inventory_batches.
    ''' </summary>
    Public Class InventoryBatchModel
        Public Property BatchId As Integer
        Public Property ProductId As Integer
        Public Property LocationId As Integer
        Public Property BatchNumber As String = String.Empty
        Public Property MfgDate As DateTime
        Public Property ExpiryDate As DateTime
        Public Property QtyOnHand As Integer
        Public Property BatchStatus As String = "ACTIVE"

        ' Joined product & location metadata
        Public Property SkuCode As String = String.Empty
        Public Property BarcodeEan As String = String.Empty
        Public Property ProductName As String = String.Empty
        Public Property CategoryCode As String = String.Empty
        Public Property CategoryName As String = String.Empty
        Public Property Unit As String = String.Empty
        Public Property SellingPrice As Decimal
        Public Property UnitCostPrice As Decimal
        Public Property LocationCode As String = String.Empty
        Public Property LocationName As String = String.Empty
        Public Property LocationType As String = String.Empty

        Public ReadOnly Property MarginPerUnit As Decimal
            Get
                Return SellingPrice - UnitCostPrice
            End Get
        End Property

        Public ReadOnly Property MarginPercentDisplay As String
            Get
                If SellingPrice <= 0D OrElse UnitCostPrice <= 0D Then Return "0%"
                Dim pct As Decimal = ((SellingPrice - UnitCostPrice) / SellingPrice) * 100D
                Return $"{Math.Round(pct, 1):0.#}%"
            End Get
        End Property

        Public ReadOnly Property DaysRemaining As Integer
            Get
                Return (ExpiryDate.Date - DateTime.Today).Days
            End Get
        End Property

        Public ReadOnly Property EwsStatus As String
            Get
                Dim days As Integer = DaysRemaining
                If days < 0 OrElse String.Equals(BatchStatus, "EXPIRED", StringComparison.OrdinalIgnoreCase) Then
                    Return "EXPIRED"
                ElseIf days <= 7 Then
                    Return "H-7"
                ElseIf days <= 14 Then
                    Return "H-14"
                ElseIf days <= 30 Then
                    Return "H-30"
                Else
                    Return "AMAN"
                End If
            End Get
        End Property

        Public ReadOnly Property DiscountPercent As Decimal
            Get
                Dim days As Integer = DaysRemaining
                If days >= 0 AndAlso days <= 7 Then
                    Return 30D
                ElseIf days >= 8 AndAlso days <= 14 Then
                    Return 15D
                End If
                Return 0D
            End Get
        End Property

        Public ReadOnly Property PromoLabel As String
            Get
                Dim days As Integer = DaysRemaining
                If days < 0 Then
                    Return "EXPIRED"
                ElseIf days <= 7 Then
                    Return "PROMO H-7 (-30%)"
                ElseIf days <= 14 Then
                    Return "PROMO H-14 (-15%)"
                ElseIf days <= 30 Then
                    Return "PANTAUAN H-30"
                End If
                Return "AMAN"
            End Get
        End Property
    End Class
End Namespace

