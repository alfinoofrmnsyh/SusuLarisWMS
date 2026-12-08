Option Strict On
Option Explicit On

Imports SusuLarisWMS.Config
Imports SusuLarisWMS.DataAccess
Imports SusuLarisWMS.Models

Namespace Services
    ''' <summary>
    ''' Provides master/ledger query helpers for Views and Admin-only atomic stock adjustment / expired write-off.
    ''' </summary>
    Public Class InventoryAdminService
        Private ReadOnly _masterRepo As MasterDataRepository
        Private ReadOnly _batchRepo As InventoryBatchRepository
        Private ReadOnly _movementRepo As StockMovementRepository
        Private ReadOnly _auditRepo As AuditTrailRepository

        Public Sub New()
            _masterRepo = New MasterDataRepository()
            _batchRepo = New InventoryBatchRepository()
            _movementRepo = New StockMovementRepository()
            _auditRepo = New AuditTrailRepository()
        End Sub

        Public Function GetAllProducts() As List(Of ProductModel)
            Return _masterRepo.GetAllProducts(True)
        End Function

        Public Function GetAllSuppliers() As List(Of SupplierModel)
            Return _masterRepo.GetAllSuppliers(True)
        End Function

        Public Function GetAllLocations(Optional locationType As String = Nothing) As List(Of LocationModel)
            Return _masterRepo.GetAllLocations(locationType)
        End Function

        Public Function GetBatches(
            Optional locationType As String = Nothing,
            Optional categoryCode As String = Nothing,
            Optional searchKeyword As String = Nothing,
            Optional includeDepleted As Boolean = False,
            Optional batchStatusFilter As String = Nothing
        ) As List(Of InventoryBatchModel)
            Return _batchRepo.GetBatches(locationType, categoryCode, searchKeyword, includeDepleted, batchStatusFilter)
        End Function

        Public Function GetStockMovements(
            Optional fromDate As DateTime? = Nothing,
            Optional toDate As DateTime? = Nothing,
            Optional movementType As String = Nothing,
            Optional searchKeyword As String = Nothing
        ) As List(Of StockMovementModel)
            Return _movementRepo.GetMovements(fromDate, toDate, movementType, searchKeyword)
        End Function

        Public Function GetAuditLogs(
            Optional fromDate As DateTime? = Nothing,
            Optional toDate As DateTime? = Nothing,
            Optional actionType As String = Nothing,
            Optional searchKeyword As String = Nothing
        ) As List(Of AuditTrailModel)
            Return _auditRepo.GetAuditLogs(fromDate, toDate, actionType, searchKeyword)
        End Function

        Public Function AdjustBatchStock(batchId As Integer, newQtyOnHand As Integer, reasonNotes As String) As ServiceResult(Of InventoryBatchModel)
            If Not AppSession.IsAdmin() Then
                Return Fail("Akses ditolak: Hanya ADMIN yang dapat melakukan Stock Adjustment.")
            End If
            If newQtyOnHand < 0 Then Return Fail("Kuantitas baru tidak boleh negatif.")

            Dim cleanReason As String = If(reasonNotes, String.Empty).Trim()
            If String.IsNullOrWhiteSpace(cleanReason) Then
                Return Fail("Alasan penyesuaian stok wajib diisi untuk Audit Trail.")
            End If

            Dim refNo As String = TransactionRunner.GenerateRefNo("ADJ")
            Dim now As DateTime = DateTime.Now

            Return TransactionRunner.Execute(Of InventoryBatchModel)(Function(conn, tx)
                Dim batch As InventoryBatchModel = _batchRepo.GetById(batchId, tx)
                If batch Is Nothing Then Return Fail("Batch tidak ditemukan.")

                Dim qtyBefore As Integer = batch.QtyOnHand
                Dim delta As Integer = newQtyOnHand - qtyBefore
                If delta = 0 Then Return Fail("Kuantitas baru sama dengan stok saat ini.")

                Dim newStatus As String
                If newQtyOnHand = 0 Then
                    newStatus = If(batch.ExpiryDate.Date < DateTime.Today, "EXPIRED", "DEPLETED")
                Else
                    newStatus = If(batch.ExpiryDate.Date < DateTime.Today, "EXPIRED", "ACTIVE")
                End If

                Dim updated As Boolean = _batchRepo.UpdateBatchAfterAdjustment(batchId, qtyBefore, newQtyOnHand, newStatus, tx)
                If Not updated Then Return Fail("Perubahan stok bersamaan terdeteksi. Silakan refresh dan coba lagi.")

                _movementRepo.InsertMovement(New StockMovementModel With {
                    .BatchId = batchId,
                    .ProductId = batch.ProductId,
                    .LocationId = batch.LocationId,
                    .MovementType = "ADJUSTMENT",
                    .QtyChange = delta,
                    .QtyBefore = qtyBefore,
                    .QtyAfter = newQtyOnHand,
                    .RefNo = refNo,
                    .CreatedBy = AppSession.CurrentUserId,
                    .CreatedAt = now
                }, tx)

                _auditRepo.InsertAudit(New AuditTrailModel With {
                    .TableName = "tr_inventory_batches",
                    .RecordId = batchId.ToString(),
                    .ActionType = "ADJUSTMENT",
                    .OldValue = $"Batch={batch.BatchNumber} | Loc={batch.LocationCode} | Qty={qtyBefore} | Status={batch.BatchStatus}",
                    .NewValue = $"REF={refNo} | Qty={newQtyOnHand} | Delta={delta:+#;-#;0} | Status={newStatus} | Reason={cleanReason}",
                    .UserId = AppSession.CurrentUserId,
                    .WorkstationName = AppSession.WorkstationName,
                    .CreatedAt = now
                }, tx)

                Return New ServiceResult(Of InventoryBatchModel) With {
                    .Success = True,
                    .Message = $"Stok Batch '{batch.BatchNumber}' berhasil disesuaikan dari {qtyBefore} menjadi {newQtyOnHand} {batch.Unit}.",
                    .Data = _batchRepo.GetById(batchId, tx)
                }
            End Function)
        End Function

        Public Function WriteOffExpiredBatch(batchId As Integer, reasonNotes As String) As ServiceResult(Of InventoryBatchModel)
            If Not AppSession.IsAdmin() Then
                Return Fail("Akses ditolak: Hanya ADMIN yang dapat melakukan pemusnahan/write-off barang kedaluwarsa.")
            End If

            Dim cleanReason As String = If(reasonNotes, String.Empty).Trim()
            If String.IsNullOrWhiteSpace(cleanReason) Then
                cleanReason = "Pemusnahan batch kedaluwarsa (Expired Write-Off)"
            End If

            Dim refNo As String = TransactionRunner.GenerateRefNo("WO")
            Dim now As DateTime = DateTime.Now

            Return TransactionRunner.Execute(Of InventoryBatchModel)(Function(conn, tx)
                Dim batch As InventoryBatchModel = _batchRepo.GetById(batchId, tx)
                If batch Is Nothing Then Return Fail("Batch tidak ditemukan.")
                If batch.QtyOnHand <= 0 Then Return Fail("Stok batch ini sudah 0.")

                Dim qtyBefore As Integer = batch.QtyOnHand
                Dim updated As Boolean = _batchRepo.UpdateBatchAfterAdjustment(batchId, qtyBefore, 0, "EXPIRED", tx)
                If Not updated Then Return Fail("Perubahan stok bersamaan terdeteksi. Silakan refresh.")

                _movementRepo.InsertMovement(New StockMovementModel With {
                    .BatchId = batchId,
                    .ProductId = batch.ProductId,
                    .LocationId = batch.LocationId,
                    .MovementType = "EXPIRED_WRITEOFF",
                    .QtyChange = -qtyBefore,
                    .QtyBefore = qtyBefore,
                    .QtyAfter = 0,
                    .RefNo = refNo,
                    .CreatedBy = AppSession.CurrentUserId,
                    .CreatedAt = now
                }, tx)

                _auditRepo.InsertAudit(New AuditTrailModel With {
                    .TableName = "tr_inventory_batches",
                    .RecordId = batchId.ToString(),
                    .ActionType = "EXPIRED_WRITEOFF",
                    .OldValue = $"Batch={batch.BatchNumber} | Loc={batch.LocationCode} | Qty={qtyBefore} | Exp={batch.ExpiryDate:yyyy-MM-dd}",
                    .NewValue = $"REF={refNo} | Qty=0 | Status=EXPIRED | Reason={cleanReason}",
                    .UserId = AppSession.CurrentUserId,
                    .WorkstationName = AppSession.WorkstationName,
                    .CreatedAt = now
                }, tx)

                Return New ServiceResult(Of InventoryBatchModel) With {
                    .Success = True,
                    .Message = $"Write-Off selesai: {qtyBefore} {batch.Unit} Batch '{batch.BatchNumber}' dikeluarkan dari stok aktif.",
                    .Data = _batchRepo.GetById(batchId, tx)
                }
            End Function)
        End Function

        Private Shared Function Fail(message As String) As ServiceResult(Of InventoryBatchModel)
            Return New ServiceResult(Of InventoryBatchModel) With {
                .Success = False,
                .Message = message
            }
        End Function
    End Class
End Namespace

