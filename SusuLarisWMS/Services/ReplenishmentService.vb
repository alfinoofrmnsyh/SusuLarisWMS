Option Strict On
Option Explicit On

Imports SusuLarisWMS.Config
Imports SusuLarisWMS.DataAccess
Imports SusuLarisWMS.Models

Namespace Services
    ''' <summary>
    ''' Manages Auto-Replenishment Queue, mandatory FEFO Auto-Picking from BACKROOM,
    ''' and atomic transfer to DISPLAY_SHELF with violation blocking.
    ''' </summary>
    Public Class ReplenishmentService
        Private ReadOnly _masterRepo As MasterDataRepository
        Private ReadOnly _batchRepo As InventoryBatchRepository
        Private ReadOnly _transferRepo As StockTransferRepository
        Private ReadOnly _movementRepo As StockMovementRepository
        Private ReadOnly _auditRepo As AuditTrailRepository
        Private ReadOnly _fefoEngine As FefoEngineService

        Public Sub New()
            _masterRepo = New MasterDataRepository()
            _batchRepo = New InventoryBatchRepository()
            _transferRepo = New StockTransferRepository()
            _movementRepo = New StockMovementRepository()
            _auditRepo = New AuditTrailRepository()
            _fefoEngine = New FefoEngineService()
        End Sub

        Public Function GetReplenishmentNeeds() As List(Of ReplenishmentNeedModel)
            Return _batchRepo.GetReplenishmentNeeds(DateTime.Today)
        End Function

        Public Function GetAllProducts() As List(Of ProductModel)
            Return _masterRepo.GetAllProducts(True)
        End Function

        Public Function GetDisplayShelfLocations() As List(Of LocationModel)
            Return _masterRepo.GetAllLocations("DISPLAY_SHELF")
        End Function

        Public Function GetBackroomBatchesForProduct(productId As Integer) As List(Of InventoryBatchModel)
            Return _batchRepo.GetAvailableFefoBatchesForUpdate(productId, "BACKROOM", DateTime.Today, Nothing)
        End Function

        Public Function PreviewFefoPick(productId As Integer, requestedQty As Integer) As BackroomPickSimulationResult
            Return _fefoEngine.SimulateBackroomFefoPick(productId, requestedQty)
        End Function

        ''' <summary>
        ''' Hard-blocks manual selection of a newer BACKROOM batch when an earlier-expiry valid batch exists.
        ''' Persists FEFO_TRANSFER_BLOCKED on a standalone connection.
        ''' </summary>
        Public Function ValidateManualBatchSelection(productId As Integer, selectedBatchId As Integer) As ServiceResult
            Dim orderedBatches As List(Of InventoryBatchModel) = _batchRepo.GetAvailableFefoBatchesForUpdate(
                productId,
                "BACKROOM",
                DateTime.Today,
                Nothing
            )

            Dim selected As InventoryBatchModel = orderedBatches.FirstOrDefault(Function(b) b.BatchId = selectedBatchId)
            If selected Is Nothing Then
                Return New ServiceResult With {
                    .Success = False,
                    .Message = "Batch Gudang yang dipilih tidak ditemukan, kosong, atau sudah kedaluwarsa."
                }
            End If

            Dim earlier As InventoryBatchModel = orderedBatches.FirstOrDefault(Function(b) b.ExpiryDate.Date < selected.ExpiryDate.Date)
            If earlier IsNot Nothing Then
                Dim userId As Integer = If(AppSession.CurrentUserId > 0, AppSession.CurrentUserId, 1)
                _auditRepo.InsertAudit(New AuditTrailModel With {
                    .TableName = "tr_inventory_batches",
                    .RecordId = selected.BatchId.ToString(),
                    .ActionType = "FEFO_TRANSFER_BLOCKED",
                    .OldValue = $"Attempted Batch: {selected.BatchNumber} | Loc: {selected.LocationCode} | Exp: {selected.ExpiryDate:yyyy-MM-dd}",
                    .NewValue = $"Required FEFO Batch: {earlier.BatchNumber} | Loc: {earlier.LocationCode} | Exp: {earlier.ExpiryDate:yyyy-MM-dd} | Qty: {earlier.QtyOnHand}",
                    .UserId = userId,
                    .WorkstationName = AppSession.WorkstationName,
                    .CreatedAt = DateTime.Now
                }, Nothing)

                Return New ServiceResult With {
                    .Success = False,
                    .Message = $"FEFO TRANSFER DIBLOKIR: Batch '{earlier.BatchNumber}' di {earlier.LocationCode} (Exp {earlier.ExpiryDate:yyyy-MM-dd}) wajib diambil lebih dulu sebelum '{selected.BatchNumber}' (Exp {selected.ExpiryDate:yyyy-MM-dd})."
                }
            End If

            Return New ServiceResult With {.Success = True, .Message = "Validasi FEFO batch Gudang lolos."}
        End Function

        ''' <summary>
        ''' Executes an atomic BACKROOM -> DISPLAY_SHELF transfer in strict FEFO order
        ''' (supports multi-batch split when earliest batch has less than requestedQty).
        ''' </summary>
        Public Function ExecuteFefoTransfer(
            productId As Integer,
            targetDisplayLocationId As Integer,
            requestedQty As Integer,
            Optional preferredBatchId As Integer? = Nothing,
            Optional notes As String = Nothing
        ) As ServiceResult(Of List(Of InventoryBatchModel))
            If Not AppSession.CanAccessWarehouse() Then
                Return Fail("Akses ditolak: Hanya ADMIN atau WAREHOUSE_STAFF yang dapat melakukan transfer stok.")
            End If
            If productId <= 0 Then Return Fail("Pilih produk SKU terlebih dahulu.")
            If targetDisplayLocationId <= 0 Then Return Fail("Pilih lokasi Rak Pajang (DISPLAY_SHELF) tujuan.")
            If requestedQty <= 0 Then Return Fail("Jumlah transfer harus lebih besar dari 0.")

            Dim displayLocations As List(Of LocationModel) = _masterRepo.GetAllLocations("DISPLAY_SHELF")
            Dim targetLoc As LocationModel = displayLocations.FirstOrDefault(Function(l) l.LocationId = targetDisplayLocationId)
            If targetLoc Is Nothing Then
                Return Fail("Lokasi tujuan harus bertipe DISPLAY_SHELF (Rak Pajang).")
            End If

            If preferredBatchId.HasValue Then
                Dim manualCheck As ServiceResult = ValidateManualBatchSelection(productId, preferredBatchId.Value)
                If Not manualCheck.Success Then
                    Return Fail(manualCheck.Message)
                End If
            End If

            Dim transferNo As String = TransactionRunner.GenerateRefNo("TRF")
            Dim now As DateTime = DateTime.Now
            Dim today As DateTime = DateTime.Today
            Dim cleanNotes As String = If(notes, String.Empty).Trim()

            Return TransactionRunner.Execute(Of List(Of InventoryBatchModel))(Function(conn, tx)
                Dim product As ProductModel = _masterRepo.GetProductById(productId, tx)
                If product Is Nothing Then Return Fail("Produk tidak ditemukan.")

                Dim backroomBatches As List(Of InventoryBatchModel) = _batchRepo.GetAvailableFefoBatchesForUpdate(
                    productId,
                    "BACKROOM",
                    today,
                    tx
                )

                Dim totalBackroom As Integer = backroomBatches.Sum(Function(b) b.QtyOnHand)
                If totalBackroom < requestedQty Then
                    Return Fail($"Stok layak di Gudang (BACKROOM) tidak mencukupi (Tersedia: {totalBackroom} {product.Unit}, Diminta: {requestedQty}).")
                End If

                ' If preferredBatchId has tied earliest expiry, move it first
                If preferredBatchId.HasValue Then
                    Dim pref As InventoryBatchModel = backroomBatches.FirstOrDefault(Function(b) b.BatchId = preferredBatchId.Value)
                    If pref IsNot Nothing AndAlso pref.ExpiryDate.Date = backroomBatches(0).ExpiryDate.Date Then
                        backroomBatches.Remove(pref)
                        backroomBatches.Insert(0, pref)
                    End If
                End If

                Dim transferId As Integer = _transferRepo.InsertTransfer(New StockTransferModel With {
                    .TransferNo = transferNo,
                    .FromLocationId = backroomBatches(0).LocationId,
                    .ToLocationId = targetLoc.LocationId,
                    .TransferredBy = AppSession.CurrentUserId,
                    .TransferredAt = now,
                    .Notes = If(String.IsNullOrWhiteSpace(cleanNotes), $"FEFO Replenishment ke {targetLoc.LocationCode}", cleanNotes)
                }, tx)

                Dim remaining As Integer = requestedQty
                Dim transferredTargetBatches As New List(Of InventoryBatchModel)()
                Dim summaryParts As New List(Of String)()

                For Each src As InventoryBatchModel In backroomBatches
                    If remaining <= 0 Then Exit For
                    Dim takeQty As Integer = Math.Min(remaining, src.QtyOnHand)

                    Dim deducted As Boolean = _batchRepo.DeductBatchQuantity(src.BatchId, src.QtyOnHand, takeQty, tx)
                    If Not deducted Then
                        Throw New InvalidOperationException($"Perubahan stok bersamaan terdeteksi pada batch {src.BatchNumber}. Silakan coba lagi.")
                    End If

                    Dim targetOutcome As BatchUpsertOutcome = _batchRepo.UpsertBatchIncrease(
                        productId,
                        targetLoc.LocationId,
                        src.BatchNumber,
                        src.MfgDate,
                        src.ExpiryDate,
                        takeQty,
                        today,
                        If(src.UnitCostPrice > 0D, CType(src.UnitCostPrice, Decimal?), Nothing),
                        tx
                    )

                    _transferRepo.InsertTransferItem(New StockTransferItemModel With {
                        .TransferId = transferId,
                        .SourceBatchId = src.BatchId,
                        .TargetBatchId = targetOutcome.BatchId,
                        .ProductId = productId,
                        .BatchNumber = src.BatchNumber,
                        .ExpiryDate = src.ExpiryDate,
                        .QtyTransferred = takeQty
                    }, tx)

                    _movementRepo.InsertMovement(New StockMovementModel With {
                        .BatchId = src.BatchId,
                        .ProductId = productId,
                        .LocationId = src.LocationId,
                        .MovementType = "TRANSFER_OUT",
                        .QtyChange = -takeQty,
                        .QtyBefore = src.QtyOnHand,
                        .QtyAfter = src.QtyOnHand - takeQty,
                        .RefNo = transferNo,
                        .CreatedBy = AppSession.CurrentUserId,
                        .CreatedAt = now
                    }, tx)

                    _movementRepo.InsertMovement(New StockMovementModel With {
                        .BatchId = targetOutcome.BatchId,
                        .ProductId = productId,
                        .LocationId = targetLoc.LocationId,
                        .MovementType = "TRANSFER_IN",
                        .QtyChange = takeQty,
                        .QtyBefore = targetOutcome.QtyBefore,
                        .QtyAfter = targetOutcome.QtyAfter,
                        .RefNo = transferNo,
                        .CreatedBy = AppSession.CurrentUserId,
                        .CreatedAt = now
                    }, tx)

                    transferredTargetBatches.Add(_batchRepo.GetById(targetOutcome.BatchId, tx))
                    summaryParts.Add($"{src.BatchNumber} ({takeQty}x, Exp {src.ExpiryDate:yyyy-MM-dd})")
                    remaining -= takeQty
                Next

                _auditRepo.InsertAudit(New AuditTrailModel With {
                    .TableName = "tr_stock_transfers",
                    .RecordId = transferId.ToString(),
                    .ActionType = "FEFO_TRANSFER",
                    .OldValue = $"SKU={product.SkuCode} | Qty={requestedQty}",
                    .NewValue = $"TRF={transferNo} | To={targetLoc.LocationCode} | Batches={String.Join(", ", summaryParts)}",
                    .UserId = AppSession.CurrentUserId,
                    .WorkstationName = AppSession.WorkstationName,
                    .CreatedAt = now
                }, tx)

                Return New ServiceResult(Of List(Of InventoryBatchModel)) With {
                    .Success = True,
                    .Message = $"Transfer {transferNo} berhasil: {requestedQty} {product.Unit} '{product.ProductName}' dipindahkan ke {targetLoc.LocationCode} [{String.Join(", ", summaryParts)}].",
                    .Data = transferredTargetBatches
                }
            End Function)
        End Function

        Private Shared Function Fail(message As String) As ServiceResult(Of List(Of InventoryBatchModel))
            Return New ServiceResult(Of List(Of InventoryBatchModel)) With {
                .Success = False,
                .Message = message
            }
        End Function
    End Class
End Namespace

