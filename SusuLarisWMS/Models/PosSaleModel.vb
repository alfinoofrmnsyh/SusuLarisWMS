Option Strict On
Option Explicit On

Namespace Models
    ''' <summary>
    ''' POS sale header in tr_pos_sales.
    ''' </summary>
    Public Class PosSaleModel
        Public Property SaleId As Integer
        Public Property InvoiceNo As String = String.Empty
        Public Property CashierId As Integer
        Public Property CashierName As String = String.Empty
        Public Property SaleDate As DateTime
        Public Property SubtotalAmount As Decimal
        Public Property TotalDiscountAmount As Decimal
        Public Property GrandTotalAmount As Decimal
        Public Property CashReceived As Decimal
        Public Property ChangeAmount As Decimal
        Public Property PaymentMethod As String = "CASH"
        Public Property CustomerName As String = String.Empty
        Public Property CustomerPhone As String = String.Empty
        Public Property DueDate As DateTime?
        Public Property PaidAmount As Decimal
        Public Property RemainingBalance As Decimal
        Public Property PaymentStatus As String = "LUNAS"
        Public Property TotalGrossProfit As Decimal
        Public Property Items As New List(Of PosSaleItemModel)()

        Public ReadOnly Property DueDateDisplay As String
            Get
                Return If(DueDate.HasValue, DueDate.Value.ToString("dd MMM yyyy"), "-")
            End Get
        End Property

        Public ReadOnly Property PaymentStatusDisplay As String
            Get
                If String.Equals(PaymentStatus, "LUNAS", StringComparison.OrdinalIgnoreCase) Then
                    Return "LUNAS"
                End If
                If DueDate.HasValue AndAlso DueDate.Value.Date < DateTime.Today Then
                    Return "JATUH TEMPO"
                End If
                Return "BELUM LUNAS"
            End Get
        End Property
    End Class

    ''' <summary>
    ''' POS sale item line in tr_pos_sale_items.
    ''' </summary>
    Public Class PosSaleItemModel
        Public Property SaleItemId As Integer
        Public Property SaleId As Integer
        Public Property ProductId As Integer
        Public Property SkuCode As String = String.Empty
        Public Property ProductName As String = String.Empty
        Public Property Unit As String = String.Empty
        Public Property QtySold As Integer
        Public Property UnitPrice As Decimal
        Public Property UnitCostPrice As Decimal
        Public Property DiscountPercent As Decimal
        Public Property DiscountAmount As Decimal
        Public Property LineTotal As Decimal
        Public Property GrossProfit As Decimal
        Public Property BatchAllocations As New List(Of PosSaleBatchAllocationModel)()

        Public ReadOnly Property AllocationSummary As String
            Get
                If BatchAllocations Is Nothing OrElse BatchAllocations.Count = 0 Then Return String.Empty
                Return String.Join(", ", BatchAllocations.Select(Function(a)
                                                                     Dim promoTag As String = If(a.AppliedDiscountPercent > 0D, $" -{a.AppliedDiscountPercent:0}%", String.Empty)
                                                                     Dim locTag As String = If(a.SourceLocationType = "BACKROOM", " [GUDANG]", String.Empty)
                                                                     Return $"{a.BatchNumber} ({a.QtyDeducted}x{promoTag}){locTag}"
                                                                 End Function))
            End Get
        End Property
    End Class

    ''' <summary>
    ''' Multi-batch deduction audit record in tr_pos_sale_batch_allocations.
    ''' </summary>
    Public Class PosSaleBatchAllocationModel
        Public Property AllocationId As Integer
        Public Property SaleItemId As Integer
        Public Property BatchId As Integer
        Public Property BatchNumber As String = String.Empty
        Public Property ExpiryDate As DateTime
        Public Property QtyDeducted As Integer
        Public Property AppliedDiscountPercent As Decimal
        Public Property SourceLocationType As String = "DISPLAY_SHELF"
        Public Property LocationCode As String = String.Empty
    End Class

    ''' <summary>
    ''' In-memory POS cart item with live FEFO batch split preview, Multi-UOM (PCS vs DUS), and Near-Expiry discount calculation.
    ''' </summary>
    Public Class PosCartItemModel
        Public Property ProductId As Integer
        Public Property SkuCode As String = String.Empty
        Public Property BarcodeEan As String = String.Empty
        Public Property ProductName As String = String.Empty
        Public Property Unit As String = String.Empty
        Public Property DisplayUnitLabel As String = "pcs"
        Public Property IsCartonMode As Boolean
        Public Property PcsPerCarton As Integer = 1
        Public Property UnitPrice As Decimal
        Public Property Qty As Integer
        Public Property BasePcsQty As Integer
        Public Property MaxAvailableDisplayQty As Integer
        Public Property IsBackroomDirectSale As Boolean
        Public Property GrossTotal As Decimal
        Public Property DiscountAmount As Decimal
        Public Property LineTotal As Decimal
        Public Property PromoBadgeText As String = "NORMAL"
        Public Property BatchSplitSummary As String = String.Empty
        Public Property PlannedAllocations As New List(Of PosSaleBatchAllocationModel)()

        Public ReadOnly Property StockSourceDisplay As String
            Get
                If IsBackroomDirectSale Then
                    Return "Gudang (Ambil Dus)"
                End If
                Return "Rak Toko"
            End Get
        End Property
    End Class

    ''' <summary>
    ''' Result of scanning a barcode or batch number at the POS terminal.
    ''' </summary>
    Public Class PosScanValidationResult
        Public Property IsAllowed As Boolean
        Public Property IsExpiredBlocked As Boolean
        Public Property IsCartonScan As Boolean
        Public Property UsesBackroomFallback As Boolean
        Public Property Message As String = String.Empty
        Public Property Product As ProductModel
        Public Property AvailableDisplayBatches As New List(Of InventoryBatchModel)()
        Public Property AvailableBackroomBatches As New List(Of InventoryBatchModel)()
    End Class

    ''' <summary>
    ''' Customer credit installment payment record in tr_receivable_payments.
    ''' </summary>
    Public Class ReceivablePaymentModel
        Public Property PaymentId As Integer
        Public Property TransactionId As Integer
        Public Property PaymentDate As DateTime
        Public Property Amount As Decimal
        Public Property PaymentMethod As String = "CASH"
        Public Property Notes As String = String.Empty
        Public Property ReceivedBy As Integer
        Public Property ReceivedByName As String = String.Empty
    End Class
End Namespace

