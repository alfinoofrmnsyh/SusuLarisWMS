Option Strict On
Option Explicit On

Namespace Models
    ''' <summary>
    ''' Represents header for warehouse-to-display-shelf transfer in tr_stock_transfers.
    ''' </summary>
    Public Class StockTransferModel
        Public Property TransferId As Integer
        Public Property TransferNo As String = String.Empty
        Public Property FromLocationId As Integer
        Public Property ToLocationId As Integer
        Public Property TransferredBy As Integer
        Public Property TransferredAt As DateTime
        Public Property Notes As String = String.Empty
    End Class

    ''' <summary>
    ''' Represents a transferred batch allocation line in tr_stock_transfer_items.
    ''' </summary>
    Public Class StockTransferItemModel
        Public Property TransferItemId As Integer
        Public Property TransferId As Integer
        Public Property SourceBatchId As Integer
        Public Property TargetBatchId As Integer
        Public Property ProductId As Integer
        Public Property BatchNumber As String = String.Empty
        Public Property ExpiryDate As DateTime
        Public Property QtyTransferred As Integer
    End Class

    ''' <summary>
    ''' Aggregated SKU display-shelf deficit vs available backroom stock for Replenishment Queue.
    ''' </summary>
    Public Class ReplenishmentNeedModel
        Public Property ProductId As Integer
        Public Property SkuCode As String = String.Empty
        Public Property ProductName As String = String.Empty
        Public Property CategoryName As String = String.Empty
        Public Property Unit As String = String.Empty
        Public Property MinDisplayStock As Integer
        Public Property DisplayStockAvailable As Integer
        Public Property BackroomStockAvailable As Integer
        Public Property EarliestBackroomExpiry As DateTime?

        Public ReadOnly Property DeficitQty As Integer
            Get
                Return Math.Max(0, MinDisplayStock - DisplayStockAvailable)
            End Get
        End Property
    End Class

    ''' <summary>
    ''' Preview line for FEFO Auto-Picking from BACKROOM batches.
    ''' </summary>
    Public Class BatchPickPlanItem
        Public Property SourceBatchId As Integer
        Public Property SourceLocationId As Integer
        Public Property SourceLocationCode As String = String.Empty
        Public Property BatchNumber As String = String.Empty
        Public Property MfgDate As DateTime
        Public Property ExpiryDate As DateTime
        Public Property AvailableQty As Integer
        Public Property PlannedQty As Integer
        Public Property DaysRemaining As Integer
    End Class
End Namespace

