Option Strict On
Option Explicit On

Imports SusuLarisWMS.DataAccess
Imports SusuLarisWMS.Models
Imports Microsoft.Data.SqlClient

Namespace Services
    Public Class FefoDisplaySimulationResult
        Public Property IsFulfillable As Boolean
        Public Property Product As ProductModel
        Public Property RequestedQty As Integer
        Public Property RequestedBasePcs As Integer
        Public Property IsCartonMode As Boolean
        Public Property UsesBackroomFallback As Boolean
        Public Property TotalAvailableDisplayQty As Integer
        Public Property TotalAvailableBackroomQty As Integer
        Public Property GrossTotal As Decimal
        Public Property TotalDiscount As Decimal
        Public Property NetTotal As Decimal
        Public Property PromoBadgeText As String = "NORMAL"
        Public Property BatchSplitSummary As String = String.Empty
        Public Property Message As String = String.Empty
        Public Property Allocations As New List(Of PosSaleBatchAllocationModel)()
    End Class

    Public Class BackroomPickSimulationResult
        Public Property IsFulfillable As Boolean
        Public Property RequestedQty As Integer
        Public Property TotalAvailableBackroomQty As Integer
        Public Property Message As String = String.Empty
        Public Property PickPlan As New List(Of BatchPickPlanItem)()
    End Class

    ''' <summary>
    ''' Core FEFO calculation engine for Near-Expiry promotional pricing
    ''' and sequential multi-batch allocation previews (Display Shelf &amp; Backroom).
    ''' </summary>
    Public Class FefoEngineService
        Private ReadOnly _masterRepo As MasterDataRepository
        Private ReadOnly _batchRepo As InventoryBatchRepository

        Public Sub New()
            _masterRepo = New MasterDataRepository()
            _batchRepo = New InventoryBatchRepository()
        End Sub

        Public Function CalculateNearExpiryDiscount(
            expiryDate As DateTime,
            Optional asOfDate As DateTime? = Nothing
        ) As Decimal
            Dim baseDate As DateTime = If(asOfDate.HasValue, asOfDate.Value.Date, DateTime.Today)
            Dim daysLeft As Integer = (expiryDate.Date - baseDate).Days

            If daysLeft >= 0 AndAlso daysLeft <= 7 Then
                Return 30D
            ElseIf daysLeft >= 8 AndAlso daysLeft <= 14 Then
                Return 15D
            End If

            Return 0D
        End Function

        Public Function GetPromoTierLabel(
            expiryDate As DateTime,
            Optional asOfDate As DateTime? = Nothing
        ) As String
            Dim baseDate As DateTime = If(asOfDate.HasValue, asOfDate.Value.Date, DateTime.Today)
            Dim daysLeft As Integer = (expiryDate.Date - baseDate).Days

            If daysLeft < 0 Then
                Return "EXPIRED"
            ElseIf daysLeft <= 7 Then
                Return "PROMO H-7 (-30%)"
            ElseIf daysLeft <= 14 Then
                Return "PROMO H-14 (-15%)"
            ElseIf daysLeft <= 30 Then
                Return "PANTAUAN H-30"
            End If

            Return "NORMAL"
        End Function

        ''' <summary>
        ''' Simulates sequential multi-batch FEFO allocation across DISPLAY_SHELF batches
        ''' and computes per-batch Near-Expiry discounts before POS checkout.
        ''' </summary>
        Public Function SimulateDisplayFefoAllocation(
            productId As Integer,
            requestedQty As Integer,
            Optional tx As SqlTransaction = Nothing
        ) As FefoDisplaySimulationResult
            Return SimulatePosFefoAllocation(productId, requestedQty, False, False, tx)
        End Function

        ''' <summary>
        ''' Simulates sequential multi-batch FEFO allocation across DISPLAY_SHELF and (when Carton Mode)
        ''' automatic BACKROOM fallback with per-batch Near-Expiry discount preview.
        ''' </summary>
        Public Function SimulatePosFefoAllocation(
            productId As Integer,
            requestedQty As Integer,
            isCartonMode As Boolean,
            allowBackroomFallback As Boolean,
            Optional tx As SqlTransaction = Nothing
        ) As FefoDisplaySimulationResult
            Dim product As ProductModel = _masterRepo.GetProductById(productId, tx)
            If product Is Nothing Then
                Return New FefoDisplaySimulationResult With {
                    .IsFulfillable = False,
                    .RequestedQty = requestedQty,
                    .Message = "Produk tidak ditemukan."
                }
            End If

            If requestedQty <= 0 Then
                Return New FefoDisplaySimulationResult With {
                    .IsFulfillable = False,
                    .Product = product,
                    .RequestedQty = requestedQty,
                    .Message = "Kuantitas harus lebih besar dari 0."
                }
            End If

            Dim pcsPerUnit As Integer = If(isCartonMode, Math.Max(1, product.PcsPerCarton), 1)
            Dim totalBasePcs As Integer = requestedQty * pcsPerUnit
            Dim effectiveUnitPrice As Decimal = If(isCartonMode, product.EffectiveCartonPrice, product.SellingPrice)
            Dim pricePerBasePcs As Decimal = effectiveUnitPrice / CDec(pcsPerUnit)

            Dim today As DateTime = DateTime.Today
            Dim displayBatches As List(Of InventoryBatchModel) = _batchRepo.GetAvailableFefoBatchesForUpdate(
                productId,
                "DISPLAY_SHELF",
                today,
                tx
            )
            Dim totalDisplayAvail As Integer = displayBatches.Sum(Function(b) b.QtyOnHand)

            Dim candidateBatches As New List(Of InventoryBatchModel)(displayBatches)
            Dim totalBackroomAvail As Integer = 0

            If allowBackroomFallback AndAlso totalDisplayAvail < totalBasePcs Then
                Dim backroomBatches As List(Of InventoryBatchModel) = _batchRepo.GetAvailableFefoBatchesForUpdate(
                    productId,
                    "BACKROOM",
                    today,
                    tx
                )
                totalBackroomAvail = backroomBatches.Sum(Function(b) b.QtyOnHand)
                candidateBatches.AddRange(backroomBatches)
            End If

            Dim totalPoolAvail As Integer = totalDisplayAvail + totalBackroomAvail
            If (Not allowBackroomFallback AndAlso totalDisplayAvail < totalBasePcs) OrElse (allowBackroomFallback AndAlso totalPoolAvail < totalBasePcs) Then
                Dim msg As String = If(allowBackroomFallback,
                    $"Stok layak jual '{product.ProductName}' tidak cukup untuk {requestedQty} Dus ({totalBasePcs} {product.Unit}). Tersedia Rak: {totalDisplayAvail} {product.Unit}, Gudang: {totalBackroomAvail} {product.Unit}.",
                    $"Stok layak jual '{product.ProductName}' di Rak Pajang tidak mencukupi (Tersedia: {totalDisplayAvail} {product.Unit}, Diminta: {totalBasePcs} {product.Unit}).")
                Return New FefoDisplaySimulationResult With {
                    .IsFulfillable = False,
                    .Product = product,
                    .RequestedQty = requestedQty,
                    .RequestedBasePcs = totalBasePcs,
                    .IsCartonMode = isCartonMode,
                    .TotalAvailableDisplayQty = totalDisplayAvail,
                    .TotalAvailableBackroomQty = totalBackroomAvail,
                    .Message = msg
                }
            End If

            Dim allocations As New List(Of PosSaleBatchAllocationModel)()
            Dim remainingToDeduct As Integer = totalBasePcs
            Dim grossTotal As Decimal = effectiveUnitPrice * CDec(requestedQty)
            Dim totalDiscount As Decimal = 0D
            Dim hasH7 As Boolean = False
            Dim hasH14 As Boolean = False

            For Each batch As InventoryBatchModel In candidateBatches
                If remainingToDeduct <= 0 Then Exit For
                Dim takePcs As Integer = Math.Min(remainingToDeduct, batch.QtyOnHand)
                Dim discPct As Decimal = CalculateNearExpiryDiscount(batch.ExpiryDate, today)

                If discPct = 30D Then hasH7 = True
                If discPct = 15D Then hasH14 = True

                Dim sliceGross As Decimal = pricePerBasePcs * CDec(takePcs)
                Dim sliceDisc As Decimal = Math.Round(sliceGross * (discPct / 100D), 2, MidpointRounding.AwayFromZero)
                totalDiscount += sliceDisc

                allocations.Add(New PosSaleBatchAllocationModel With {
                    .BatchId = batch.BatchId,
                    .BatchNumber = batch.BatchNumber,
                    .ExpiryDate = batch.ExpiryDate.Date,
                    .QtyDeducted = takePcs,
                    .AppliedDiscountPercent = discPct,
                    .SourceLocationType = batch.LocationType,
                    .LocationCode = batch.LocationCode
                })

                remainingToDeduct -= takePcs
            Next

            Dim usesBackroom As Boolean = allocations.Any(Function(a) a.SourceLocationType = "BACKROOM")

            Dim promoText As String
            If hasH7 AndAlso hasH14 Then
                promoText = "PROMO H-7 (-30%) + H-14 (-15%)"
            ElseIf hasH7 Then
                promoText = "PROMO H-7 (-30%)"
            ElseIf hasH14 Then
                promoText = "PROMO H-14 (-15%)"
            ElseIf usesBackroom Then
                promoText = "AMBIL DARI GUDANG"
            Else
                promoText = "NORMAL"
            End If

            Dim splitSummary As String
            If usesBackroom Then
                Dim backroomTags As List(Of String) = allocations.
                    Where(Function(a) a.SourceLocationType = "BACKROOM").
                    Select(Function(a) $"{a.BatchNumber}: {a.QtyDeducted}{product.Unit}@{a.LocationCode}").
                    ToList()
                Dim displayTags As List(Of String) = allocations.
                    Where(Function(a) a.SourceLocationType <> "BACKROOM").
                    Select(Function(a) $"{a.BatchNumber}: {a.QtyDeducted}{product.Unit}@RAK").
                    ToList()
                Dim extraRak As String = If(displayTags.Count > 0, " + RAK(" & String.Join(", ", displayTags) & ")", String.Empty)
                splitSummary = $"AMBIL DUS DARI GUDANG (Batch: {String.Join(", ", backroomTags)}){extraRak}"
            Else
                splitSummary = String.Join(", ", allocations.Select(Function(a)
                    Dim tag As String = If(a.AppliedDiscountPercent > 0D, $" -{a.AppliedDiscountPercent:0}%", String.Empty)
                    Return $"{a.BatchNumber}: {a.QtyDeducted}x (Exp {a.ExpiryDate:dd/MM}{tag})"
                End Function))
            End If

            Return New FefoDisplaySimulationResult With {
                .IsFulfillable = True,
                .Product = product,
                .RequestedQty = requestedQty,
                .RequestedBasePcs = totalBasePcs,
                .IsCartonMode = isCartonMode,
                .UsesBackroomFallback = usesBackroom,
                .TotalAvailableDisplayQty = totalDisplayAvail,
                .TotalAvailableBackroomQty = totalBackroomAvail,
                .GrossTotal = grossTotal,
                .TotalDiscount = totalDiscount,
                .NetTotal = grossTotal - totalDiscount,
                .PromoBadgeText = promoText,
                .BatchSplitSummary = splitSummary,
                .Allocations = allocations,
                .Message = "Alokasi FEFO siap."
            }
        End Function

        ''' <summary>
        ''' Simulates Auto-Picking FEFO across BACKROOM batches ordered by earliest expiry_date.
        ''' </summary>
        Public Function SimulateBackroomFefoPick(
            productId As Integer,
            requestedQty As Integer,
            Optional tx As SqlTransaction = Nothing
        ) As BackroomPickSimulationResult
            If requestedQty <= 0 Then
                Return New BackroomPickSimulationResult With {
                    .IsFulfillable = False,
                    .RequestedQty = requestedQty,
                    .Message = "Jumlah transfer harus lebih besar dari 0."
                }
            End If

            Dim today As DateTime = DateTime.Today
            Dim backroomBatches As List(Of InventoryBatchModel) = _batchRepo.GetAvailableFefoBatchesForUpdate(
                productId,
                "BACKROOM",
                today,
                tx
            )

            Dim totalAvail As Integer = backroomBatches.Sum(Function(b) b.QtyOnHand)
            Dim plan As New List(Of BatchPickPlanItem)()
            Dim remaining As Integer = requestedQty

            For Each b As InventoryBatchModel In backroomBatches
                If remaining <= 0 Then Exit For
                Dim takeQty As Integer = Math.Min(remaining, b.QtyOnHand)
                plan.Add(New BatchPickPlanItem With {
                    .SourceBatchId = b.BatchId,
                    .SourceLocationId = b.LocationId,
                    .SourceLocationCode = b.LocationCode,
                    .BatchNumber = b.BatchNumber,
                    .MfgDate = b.MfgDate,
                    .ExpiryDate = b.ExpiryDate,
                    .AvailableQty = b.QtyOnHand,
                    .PlannedQty = takeQty,
                    .DaysRemaining = b.DaysRemaining
                })
                remaining -= takeQty
            Next

            Dim ok As Boolean = (remaining = 0)
            Return New BackroomPickSimulationResult With {
                .IsFulfillable = ok,
                .RequestedQty = requestedQty,
                .TotalAvailableBackroomQty = totalAvail,
                .PickPlan = plan,
                .Message = If(ok,
                    $"Auto-Pick FEFO siap mengambil dari {plan.Count} batch Gudang.",
                    $"Stok layak di Gudang tidak mencukupi (Tersedia: {totalAvail}, Diminta: {requestedQty}).")
            }
        End Function
    End Class
End Namespace

