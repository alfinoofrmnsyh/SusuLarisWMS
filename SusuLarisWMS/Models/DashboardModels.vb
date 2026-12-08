Option Strict On
Option Explicit On

Namespace Models
    ''' <summary>
    ''' Aggregated KPI counts for the Retail FEFO Early Warning Dashboard.
    ''' </summary>
    Public Class DashboardKpiModel
        Public Property TotalActiveUnits As Integer
        Public Property TotalActiveInventoryValue As Decimal
        Public Property ActiveCategoryCount As Integer
        Public Property CriticalH7Count As Integer
        Public Property WarningH14Count As Integer
        Public Property WatchH30Count As Integer
        Public Property ExpiredBatchCount As Integer
        Public Property BackroomUnits As Integer
        Public Property DisplayShelfUnits As Integer
        Public Property ReplenishmentAlertCount As Integer
    End Class

    ''' <summary>
    ''' Category stock composition summary for CategoryDonutChart.
    ''' </summary>
    Public Class CategoryStockSummaryModel
        Public Property CategoryCode As String = String.Empty
        Public Property CategoryName As String = String.Empty
        Public Property TotalUnits As Integer
        Public Property BatchCount As Integer
    End Class

    ''' <summary>
    ''' Today's POS sales summary for Admin KPI and Cashier shift dashboard.
    ''' </summary>
    Public Class TodayPosSummaryModel
        Public Property TransactionCount As Integer
        Public Property TotalRevenue As Decimal
        Public Property TotalGrossProfit As Decimal
    End Class

    ''' <summary>
    ''' Display-shelf Near-Expiry promo item for Cashier upselling board.
    ''' </summary>
    Public Class NearExpiryPromoShelfModel
        Public Property BatchId As Integer
        Public Property SkuCode As String = String.Empty
        Public Property ProductName As String = String.Empty
        Public Property BatchNumber As String = String.Empty
        Public Property LocationCode As String = String.Empty
        Public Property DaysRemaining As Integer
        Public Property QtyOnHand As Integer
        Public Property Unit As String = String.Empty
        Public Property NormalPrice As Decimal
        Public Property DiscountPercent As Decimal
        Public Property PromoPrice As Decimal
        Public Property PromoLabel As String = String.Empty
    End Class
End Namespace

