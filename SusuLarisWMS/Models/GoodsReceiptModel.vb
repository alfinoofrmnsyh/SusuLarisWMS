Option Strict On
Option Explicit On

Namespace Models
    ''' <summary>
    ''' Represents supplier delivery header in tr_goods_receipts.
    ''' </summary>
    Public Class GoodsReceiptModel
        Public Property ReceiptId As Integer
        Public Property ReceiptNo As String = String.Empty
        Public Property SupplierId As Integer
        Public Property DeliveryOrderNo As String = String.Empty
        Public Property TruckPlateNo As String = String.Empty
        Public Property ReceivedBy As Integer
        Public Property ReceivedAt As DateTime
        Public Property Notes As String = String.Empty
    End Class

    ''' <summary>
    ''' Represents batch inspection line item in tr_goods_receipt_items.
    ''' </summary>
    Public Class GoodsReceiptItemModel
        Public Property ReceiptItemId As Integer
        Public Property ReceiptId As Integer
        Public Property ProductId As Integer
        Public Property BatchNumber As String = String.Empty
        Public Property MfgDate As DateTime
        Public Property ExpiryDate As DateTime
        Public Property QtyReceived As Integer
        Public Property RemainingDaysAtReceipt As Integer
        Public Property UnitCostPrice As Decimal
        Public Property ReceiptStatus As String = "ACCEPTED"
        Public Property RejectReason As String = String.Empty
    End Class

    ''' <summary>
    ''' In-memory staging line item for Grouped Delivery Order Inbound Workflow (WMS02).
    ''' </summary>
    Public Class InboundStagingItemModel
        Public Property IsSelected As Boolean = True
        Public Property ProductId As Integer
        Public Property SkuCode As String = String.Empty
        Public Property ProductName As String = String.Empty
        Public Property Unit As String = "pcs"
        Public Property IsCartonMode As Boolean
        Public Property PcsPerCarton As Integer = 1
        Public Property QtyScan As Integer = 1
        Public Property PurchasePrice As Decimal
        Public Property MfgDate As DateTime = DateTime.Today
        Public Property ExpiryDate As DateTime? = Nothing
        Public Property TargetLocationId As Integer
        Public Property TargetLocationCode As String = String.Empty
        Public Property MinShelfLifeDays As Integer
        Public Property BatchNumber As String = String.Empty

        Public ReadOnly Property ModeDisplay As String
            Get
                If IsCartonMode Then
                    Return $"DUS (Isi {Math.Max(1, PcsPerCarton)})"
                End If
                Return $"PCS ({Unit})"
            End Get
        End Property

        Public ReadOnly Property NormalizedUnitCostPrice As Decimal
            Get
                Dim mult As Integer = If(IsCartonMode, Math.Max(1, PcsPerCarton), 1)
                Return Math.Round(Math.Max(0D, PurchasePrice) / CDec(mult), 2, MidpointRounding.AwayFromZero)
            End Get
        End Property

        Public ReadOnly Property TotalBaseUnits As Integer
            Get
                Dim mult As Integer = If(IsCartonMode, Math.Max(1, PcsPerCarton), 1)
                Return Math.Max(1, QtyScan) * mult
            End Get
        End Property

        Public ReadOnly Property MfgDateDisplay As String
            Get
                Return MfgDate.ToString("dd MMM yyyy")
            End Get
        End Property

        Public ReadOnly Property ExpiryDateDisplay As String
            Get
                If ExpiryDate.HasValue Then
                    Return ExpiryDate.Value.ToString("dd MMM yyyy")
                End If
                Return "Belum Diisi"
            End Get
        End Property

        Public ReadOnly Property RemainingDays As Integer
            Get
                If Not ExpiryDate.HasValue Then Return 0
                Return (ExpiryDate.Value.Date - DateTime.Today).Days
            End Get
        End Property

        Public ReadOnly Property IsFefoAcceptable As Boolean
            Get
                If Not ExpiryDate.HasValue Then Return False
                If ExpiryDate.Value.Date <= MfgDate.Date Then Return False
                Return RemainingDays >= MinShelfLifeDays
            End Get
        End Property

        Public ReadOnly Property FefoStatusDisplay As String
            Get
                If Not ExpiryDate.HasValue Then Return "LENGKAPI EXP"
                If ExpiryDate.Value.Date <= MfgDate.Date Then Return "DITOLAK (Exp <= Mfg)"
                If RemainingDays < MinShelfLifeDays Then Return $"DITOLAK (< Min {MinShelfLifeDays} hr)"
                Return $"LAYAK (Sisa {RemainingDays} hr)"
            End Get
        End Property
    End Class
End Namespace

