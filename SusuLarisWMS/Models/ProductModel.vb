Option Strict On
Option Explicit On

Namespace Models
    ''' <summary>
    ''' Represents a retail SKU master record and shelf-life thresholds in ms_products.
    ''' </summary>
    Public Class ProductModel
        Public Property ProductId As Integer
        Public Property SkuCode As String = String.Empty
        Public Property BarcodeEan As String = String.Empty
        Public Property ProductName As String = String.Empty
        Public Property CategoryId As Integer
        Public Property Unit As String = String.Empty
        Public Property SellingPrice As Decimal
        Public Property DefaultPurchasePrice As Decimal
        Public Property MinShelfLifeDays As Integer
        Public Property MinDisplayStock As Integer
        Public Property MinBackroomStock As Integer
        Public Property IsActive As Boolean

        ' Multi-UOM / Carton metadata (Migration V3)
        Public Property CartonBarcodeEan As String = String.Empty
        Public Property PcsPerCarton As Integer = 1
        Public Property CartonSellingPrice As Decimal?

        ' Joined display metadata
        Public Property CategoryCode As String = String.Empty
        Public Property CategoryName As String = String.Empty

        Public ReadOnly Property EffectiveCartonPrice As Decimal
            Get
                If CartonSellingPrice.HasValue AndAlso CartonSellingPrice.Value > 0D Then
                    Return CartonSellingPrice.Value
                End If
                Return SellingPrice * CDec(Math.Max(1, PcsPerCarton))
            End Get
        End Property

        Public ReadOnly Property UomSummary As String
            Get
                If PcsPerCarton > 1 Then
                    Return $"1 Dus = {PcsPerCarton} {Unit} (Rp {EffectiveCartonPrice:N0})"
                End If
                Return $"1 {Unit}"
            End Get
        End Property

        Public ReadOnly Property MarginAmount As Decimal
            Get
                Return SellingPrice - DefaultPurchasePrice
            End Get
        End Property

        Public ReadOnly Property MarginPercentDisplay As String
            Get
                If SellingPrice <= 0D OrElse DefaultPurchasePrice <= 0D Then Return "0%"
                Dim pct As Decimal = ((SellingPrice - DefaultPurchasePrice) / SellingPrice) * 100D
                Return $"{Math.Round(pct, 1):0.#}%"
            End Get
        End Property

        Public ReadOnly Property DisplayLabel As String
            Get
                Return $"{SkuCode} | {ProductName}"
            End Get
        End Property
    End Class
End Namespace

