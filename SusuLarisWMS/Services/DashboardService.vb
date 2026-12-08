Option Strict On
Option Explicit On

Imports SusuLarisWMS.DataAccess
Imports SusuLarisWMS.Models

Namespace Services
    ''' <summary>
    ''' Provides Early Warning System (EWS) KPIs, expiring batch lists,
    ''' category composition, and Backroom vs Display Shelf ratios for the Dashboard.
    ''' </summary>
    Public Class DashboardService
        Private ReadOnly _batchRepo As InventoryBatchRepository
        Private ReadOnly _movementRepo As StockMovementRepository
        Private ReadOnly _saleRepo As PosSaleRepository

        Public Sub New()
            _batchRepo = New InventoryBatchRepository()
            _movementRepo = New StockMovementRepository()
            _saleRepo = New PosSaleRepository()
        End Sub

        Public Function GetDashboardKpis() As DashboardKpiModel
            Dim today As DateTime = DateTime.Today
            Dim kpi As DashboardKpiModel = _batchRepo.GetDashboardKpis(today)
            kpi.ReplenishmentAlertCount = _batchRepo.GetReplenishmentNeeds(today).Count
            Return kpi
        End Function

        Public Function GetEwsBatches(Optional ewsFilter As String = "ALL") As List(Of InventoryBatchModel)
            Return _batchRepo.GetEwsBatches(DateTime.Today, ewsFilter)
        End Function

        Public Function GetReplenishmentNeeds() As List(Of ReplenishmentNeedModel)
            Return _batchRepo.GetReplenishmentNeeds(DateTime.Today)
        End Function

        Public Function GetTodayPosSummary(Optional cashierId As Integer = 0) As TodayPosSummaryModel
            Return _saleRepo.GetTodayPosSummary(cashierId, DateTime.Today)
        End Function

        Public Function GetRecentSalesByCashier(cashierId As Integer, Optional topCount As Integer = 5) As List(Of PosSaleModel)
            Return _saleRepo.GetRecentSalesByCashier(cashierId, topCount)
        End Function

        Public Function GetSaleDetailById(saleId As Integer) As PosSaleModel
            Return _saleRepo.GetSaleWithDetailsById(saleId)
        End Function

        Public Function GetNearExpiryPromoShelfItems() As List(Of NearExpiryPromoShelfModel)
            Dim today As DateTime = DateTime.Today
            Dim batches As List(Of InventoryBatchModel) = _batchRepo.GetEwsBatches(today, "ALL")
            Dim result As New List(Of NearExpiryPromoShelfModel)()

            For Each b As InventoryBatchModel In batches
                If Not String.Equals(b.LocationType, "DISPLAY_SHELF", StringComparison.OrdinalIgnoreCase) Then Continue For
                If b.DaysRemaining < 0 OrElse b.DaysRemaining > 14 Then Continue For

                Dim discPct As Decimal = If(b.DaysRemaining <= 7, 30D, 15D)
                Dim promoPrice As Decimal = Math.Round(b.SellingPrice * (1D - (discPct / 100D)), 0, MidpointRounding.AwayFromZero)
                result.Add(New NearExpiryPromoShelfModel With {
                    .BatchId = b.BatchId,
                    .SkuCode = b.SkuCode,
                    .ProductName = b.ProductName,
                    .BatchNumber = b.BatchNumber,
                    .LocationCode = b.LocationCode,
                    .DaysRemaining = b.DaysRemaining,
                    .QtyOnHand = b.QtyOnHand,
                    .Unit = b.Unit,
                    .NormalPrice = b.SellingPrice,
                    .DiscountPercent = discPct,
                    .PromoPrice = promoPrice,
                    .PromoLabel = If(discPct = 30D, "H-7 (-30%)", "H-14 (-15%)")
                })
            Next

            Return result
        End Function

        Public Function GetCategoryComposition() As List(Of CategoryStockSummaryModel)
            Return _batchRepo.GetCategoryStockComposition(DateTime.Today)
        End Function

        Public Function GetLastMovementTime() As DateTime?
            Dim movements As List(Of StockMovementModel) = _movementRepo.GetMovements()
            If movements.Count > 0 Then
                Return movements(0).CreatedAt
            End If
            Return Nothing
        End Function
    End Class
End Namespace

