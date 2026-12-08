Option Strict On
Option Explicit On

Imports SusuLarisWMS.Config
Imports SusuLarisWMS.DataAccess
Imports SusuLarisWMS.Models

Namespace Services
    Public Class ShelfLifeEvaluationResult
        Public Property IsAcceptable As Boolean
        Public Property RemainingDays As Integer
        Public Property MinRequiredDays As Integer
        Public Property StatusLabel As String = String.Empty
        Public Property Message As String = String.Empty
    End Class

    Public Class ReceivingScanMatch
        Public Property Product As ProductModel
        Public Property IsCartonBarcode As Boolean
    End Class

    Public Class BatchInboundRequest
        Public Property SupplierId As Integer
        Public Property BatchNumber As String = String.Empty
        Public Property DeliveryOrderNo As String = String.Empty
        Public Property TruckPlateNo As String = String.Empty
        Public Property Notes As String = String.Empty
        Public Property Items As New List(Of InboundStagingItemModel)()
    End Class

    ''' <summary>
    ''' Handles supplier inbound receiving with Minimum Remaining Shelf Life enforcement
    ''' and immutable rejection logging.
    ''' </summary>
    Public Class ReceivingService
        Private ReadOnly _masterRepo As MasterDataRepository
        Private ReadOnly _receiptRepo As GoodsReceiptRepository
        Private ReadOnly _batchRepo As InventoryBatchRepository
        Private ReadOnly _movementRepo As StockMovementRepository
        Private ReadOnly _auditRepo As AuditTrailRepository

        Public Sub New()
            _masterRepo = New MasterDataRepository()
            _receiptRepo = New GoodsReceiptRepository()
            _batchRepo = New InventoryBatchRepository()
            _movementRepo = New StockMovementRepository()
            _auditRepo = New AuditTrailRepository()
        End Sub

        Public Function GetSuppliers() As List(Of SupplierModel)
            Return _masterRepo.GetAllSuppliers(True)
        End Function

        Public Function GetProducts() As List(Of ProductModel)
            Return _masterRepo.GetAllProducts(True)
        End Function

        Public Function GetBackroomLocations() As List(Of LocationModel)
            Return _masterRepo.GetAllLocations("BACKROOM")
        End Function

        Public Function LookupProductByScanCode(scanCode As String) As ReceivingScanMatch
            Dim clean As String = If(scanCode, String.Empty).Trim()
            If String.IsNullOrWhiteSpace(clean) Then Return Nothing

            Dim product As ProductModel = _masterRepo.GetProductByBarcodeOrSku(clean)
            If product Is Nothing Then Return Nothing

            Dim isCarton As Boolean = Not String.IsNullOrWhiteSpace(product.CartonBarcodeEan) AndAlso
                                      String.Equals(product.CartonBarcodeEan.Trim(), clean, StringComparison.OrdinalIgnoreCase)

            Return New ReceivingScanMatch With {
                .Product = product,
                .IsCartonBarcode = isCarton
            }
        End Function

        Public Function EvaluateShelfLife(product As ProductModel, expiryDate As DateTime) As ShelfLifeEvaluationResult
            If product Is Nothing Then
                Return New ShelfLifeEvaluationResult With {
                    .IsAcceptable = False,
                    .StatusLabel = "PILIH PRODUK",
                    .Message = "Silakan pilih produk terlebih dahulu."
                }
            End If

            Dim remainingDays As Integer = (expiryDate.Date - DateTime.Today).Days
            Dim isAcceptable As Boolean = (remainingDays >= product.MinShelfLifeDays)

            Return New ShelfLifeEvaluationResult With {
                .IsAcceptable = isAcceptable,
                .RemainingDays = remainingDays,
                .MinRequiredDays = product.MinShelfLifeDays,
                .StatusLabel = If(isAcceptable, "LAYAK TERIMA", "TOLAK — DI BAWAH STANDAR"),
                .Message = If(isAcceptable,
                    $"Sisa umur simpan {remainingDays} hari memenuhi standar toko (minimal {product.MinShelfLifeDays} hari).",
                    $"DITOLAK: Sisa umur simpan {remainingDays} hari di bawah standar toko minimal {product.MinShelfLifeDays} hari.")
            }
        End Function

        Public Function ProcessGoodsReceipt(
            supplierId As Integer,
            deliveryOrderNo As String,
            truckPlateNo As String,
            productId As Integer,
            targetBackroomLocationId As Integer,
            batchNumber As String,
            mfgDate As DateTime,
            expiryDate As DateTime,
            qtyReceived As Integer,
            Optional notes As String = Nothing
        ) As ServiceResult(Of InventoryBatchModel)
            If Not AppSession.CanAccessWarehouse() Then
                Return Fail("Akses ditolak: Hanya ADMIN atau WAREHOUSE_STAFF yang dapat memproses penerimaan barang.")
            End If

            Dim cleanDo As String = If(deliveryOrderNo, String.Empty).Trim()
            Dim cleanPlate As String = If(truckPlateNo, String.Empty).Trim()
            Dim cleanBatch As String = If(batchNumber, String.Empty).Trim()
            Dim cleanNotes As String = If(notes, String.Empty).Trim()

            If supplierId <= 0 Then Return Fail("Pilih pemasok terlebih dahulu.")
            If String.IsNullOrWhiteSpace(cleanDo) Then Return Fail("Nomor Surat Jalan (Delivery Order) wajib diisi.")
            If productId <= 0 Then Return Fail("Pilih produk SKU terlebih dahulu.")
            If targetBackroomLocationId <= 0 Then Return Fail("Pilih lokasi gudang (BACKROOM) tujuan.")
            If String.IsNullOrWhiteSpace(cleanBatch) Then Return Fail("Nomor Batch wajib diisi.")
            If qtyReceived <= 0 Then Return Fail("Kuantitas terima harus lebih besar dari 0.")
            If expiryDate.Date <= mfgDate.Date Then Return Fail("Tanggal kedaluwarsa harus lebih besar dari tanggal produksi.")

            Dim product As ProductModel = _masterRepo.GetProductById(productId)
            If product Is Nothing Then Return Fail("Produk tidak ditemukan di master SKU.")

            Dim locations As List(Of LocationModel) = _masterRepo.GetAllLocations("BACKROOM")
            Dim targetLoc As LocationModel = locations.FirstOrDefault(Function(l) l.LocationId = targetBackroomLocationId)
            If targetLoc Is Nothing Then
                Return Fail("Lokasi tujuan harus bertipe BACKROOM (Gudang).")
            End If

            Dim eval As ShelfLifeEvaluationResult = EvaluateShelfLife(product, expiryDate)
            Dim receiptNo As String = TransactionRunner.GenerateRefNo("GR")
            Dim now As DateTime = DateTime.Now

            ' Rule: Reject automatically if remaining shelf-life < product.MinShelfLifeDays
            If Not eval.IsAcceptable Then
                Dim logResult As ServiceResult(Of Integer) = TransactionRunner.Execute(Of Integer)(Function(conn, tx)
                    Dim receiptId As Integer = _receiptRepo.InsertReceipt(New GoodsReceiptModel With {
                        .ReceiptNo = receiptNo,
                        .SupplierId = supplierId,
                        .DeliveryOrderNo = cleanDo,
                        .TruckPlateNo = cleanPlate,
                        .ReceivedBy = AppSession.CurrentUserId,
                        .ReceivedAt = now,
                        .Notes = If(String.IsNullOrWhiteSpace(cleanNotes), "REJECTED ON RECEIVING", cleanNotes)
                    }, tx)

                    Dim itemId As Integer = _receiptRepo.InsertReceiptItem(New GoodsReceiptItemModel With {
                        .ReceiptId = receiptId,
                        .ProductId = product.ProductId,
                        .BatchNumber = cleanBatch,
                        .MfgDate = mfgDate.Date,
                        .ExpiryDate = expiryDate.Date,
                        .QtyReceived = qtyReceived,
                        .RemainingDaysAtReceipt = eval.RemainingDays,
                        .ReceiptStatus = "REJECTED_SHELF_LIFE",
                        .RejectReason = eval.Message
                    }, tx)

                    _auditRepo.InsertAudit(New AuditTrailModel With {
                        .TableName = "tr_goods_receipt_items",
                        .RecordId = itemId.ToString(),
                        .ActionType = "INBOUND_REJECTED",
                        .OldValue = $"SKU={product.SkuCode} | Batch={cleanBatch} | Exp={expiryDate:yyyy-MM-dd} | Remaining={eval.RemainingDays}d",
                        .NewValue = $"REJECTED_SHELF_LIFE | MinRequired={product.MinShelfLifeDays}d | Qty={qtyReceived} | DO={cleanDo}",
                        .UserId = AppSession.CurrentUserId,
                        .WorkstationName = AppSession.WorkstationName,
                        .CreatedAt = now
                    }, tx)

                    Return New ServiceResult(Of Integer) With {.Success = True, .Data = itemId}
                End Function)

                Dim auditNote As String = If(logResult.Success,
                    " Bukti penolakan telah dicatat permanen ke log_audit_trail.",
                    $" (Catatan audit gagal: {logResult.Message})")
                Return Fail($"{eval.Message}{auditNote}")
            End If

            ' Accepted Inbound Transaction
            Return TransactionRunner.Execute(Of InventoryBatchModel)(Function(conn, tx)
                Dim receiptId As Integer = _receiptRepo.InsertReceipt(New GoodsReceiptModel With {
                    .ReceiptNo = receiptNo,
                    .SupplierId = supplierId,
                    .DeliveryOrderNo = cleanDo,
                    .TruckPlateNo = cleanPlate,
                    .ReceivedBy = AppSession.CurrentUserId,
                    .ReceivedAt = now,
                    .Notes = cleanNotes
                }, tx)

                _receiptRepo.InsertReceiptItem(New GoodsReceiptItemModel With {
                    .ReceiptId = receiptId,
                    .ProductId = product.ProductId,
                    .BatchNumber = cleanBatch,
                    .MfgDate = mfgDate.Date,
                    .ExpiryDate = expiryDate.Date,
                    .QtyReceived = qtyReceived,
                    .RemainingDaysAtReceipt = eval.RemainingDays,
                    .UnitCostPrice = product.DefaultPurchasePrice,
                    .ReceiptStatus = "ACCEPTED",
                    .RejectReason = String.Empty
                }, tx)

                Dim outcome As BatchUpsertOutcome = _batchRepo.UpsertBatchIncrease(
                    product.ProductId,
                    targetLoc.LocationId,
                    cleanBatch,
                    mfgDate.Date,
                    expiryDate.Date,
                    qtyReceived,
                    DateTime.Today,
                    If(product.DefaultPurchasePrice > 0D, CType(product.DefaultPurchasePrice, Decimal?), Nothing),
                    tx
                )

                _movementRepo.InsertMovement(New StockMovementModel With {
                    .BatchId = outcome.BatchId,
                    .ProductId = product.ProductId,
                    .LocationId = targetLoc.LocationId,
                    .MovementType = "INBOUND",
                    .QtyChange = qtyReceived,
                    .QtyBefore = outcome.QtyBefore,
                    .QtyAfter = outcome.QtyAfter,
                    .RefNo = receiptNo,
                    .CreatedBy = AppSession.CurrentUserId,
                    .CreatedAt = now
                }, tx)

                _auditRepo.InsertAudit(New AuditTrailModel With {
                    .TableName = "tr_inventory_batches",
                    .RecordId = outcome.BatchId.ToString(),
                    .ActionType = "INBOUND_ACCEPTED",
                    .OldValue = $"Qty={outcome.QtyBefore}",
                    .NewValue = $"GR={receiptNo} | SKU={product.SkuCode} | Batch={cleanBatch} | Loc={targetLoc.LocationCode} | QtyAfter={outcome.QtyAfter} | Exp={expiryDate:yyyy-MM-dd}",
                    .UserId = AppSession.CurrentUserId,
                    .WorkstationName = AppSession.WorkstationName,
                    .CreatedAt = now
                }, tx)

                Dim savedBatch As InventoryBatchModel = _batchRepo.GetById(outcome.BatchId, tx)
                Return New ServiceResult(Of InventoryBatchModel) With {
                    .Success = True,
                    .Message = $"Penerimaan {receiptNo} berhasil: {qtyReceived} {product.Unit} '{product.ProductName}' (Batch {cleanBatch}) masuk ke {targetLoc.LocationCode}.",
                    .Data = savedBatch
                }
            End Function)
        End Function

        Public Function ProcessBatchGoodsReceipt(req As BatchInboundRequest) As ServiceResult(Of List(Of InventoryBatchModel))
            If Not AppSession.CanAccessWarehouse() Then
                Return FailBatch("Akses ditolak: Hanya ADMIN atau WAREHOUSE_STAFF yang dapat memproses penerimaan barang.")
            End If
            If req Is Nothing OrElse req.Items Is Nothing OrElse req.Items.Count = 0 Then
                Return FailBatch("Daftar item penerimaan (staging) masih kosong. Silakan scan produk terlebih dahulu.")
            End If

            Dim cleanDo As String = If(req.DeliveryOrderNo, String.Empty).Trim()
            Dim cleanPlate As String = If(req.TruckPlateNo, String.Empty).Trim()
            Dim cleanBatch As String = If(req.BatchNumber, String.Empty).Trim()
            Dim cleanNotes As String = If(req.Notes, String.Empty).Trim()

            If req.SupplierId <= 0 Then Return FailBatch("Pilih Pemasok (Supplier) terlebih dahulu.")
            If String.IsNullOrWhiteSpace(cleanBatch) Then Return FailBatch("Nomor Batch Kedatangan wajib diisi.")
            If String.IsNullOrWhiteSpace(cleanDo) Then Return FailBatch("Nomor Surat Jalan (Delivery Order) wajib diisi.")
            If String.IsNullOrWhiteSpace(cleanPlate) Then Return FailBatch("Nomor Plat Truk wajib diisi.")

            Dim backroomLookup As Dictionary(Of Integer, LocationModel) = _masterRepo.GetAllLocations("BACKROOM").ToDictionary(Function(l) l.LocationId)
            Dim productLookup As Dictionary(Of Integer, ProductModel) = _masterRepo.GetAllProducts(True).ToDictionary(Function(p) p.ProductId)

            For Each item As InboundStagingItemModel In req.Items
                If item Is Nothing OrElse Not productLookup.ContainsKey(item.ProductId) Then
                    Return FailBatch("Terdapat produk tidak valid pada tabel staging.")
                End If
                Dim prod As ProductModel = productLookup(item.ProductId)
                If Not backroomLookup.ContainsKey(item.TargetLocationId) Then
                    Return FailBatch($"Lokasi tujuan untuk '{prod.SkuCode}' harus bertipe BACKROOM (Gudang).")
                End If
                If item.TotalBaseUnits <= 0 Then
                    Return FailBatch($"Kuantitas untuk '{prod.SkuCode}' harus lebih besar dari 0.")
                End If
                If Not item.ExpiryDate.HasValue Then
                    Return FailBatch($"Tanggal Kedaluwarsa untuk '{prod.SkuCode} - {prod.ProductName}' belum diisi.")
                End If
                If item.ExpiryDate.Value.Date <= item.MfgDate.Date Then
                    Return FailBatch($"Tanggal Kedaluwarsa '{prod.SkuCode}' harus lebih besar dari Tanggal Produksi.")
                End If
                If item.PurchasePrice < 0D Then
                    Return FailBatch($"Harga beli untuk '{prod.SkuCode}' tidak boleh negatif.")
                End If

                Dim eval As ShelfLifeEvaluationResult = EvaluateShelfLife(prod, item.ExpiryDate.Value)
                If Not eval.IsAcceptable Then
                    Return FailBatch($"FEFO DITOLAK untuk '{prod.SkuCode}': {eval.Message}")
                End If
            Next

            Dim receiptNo As String = TransactionRunner.GenerateRefNo("GR")
            Dim now As DateTime = DateTime.Now

            Return TransactionRunner.Execute(Of List(Of InventoryBatchModel))(Function(conn, tx)
                Dim receiptId As Integer = _receiptRepo.InsertReceipt(New GoodsReceiptModel With {
                    .ReceiptNo = receiptNo,
                    .SupplierId = req.SupplierId,
                    .DeliveryOrderNo = cleanDo,
                    .TruckPlateNo = cleanPlate,
                    .ReceivedBy = AppSession.CurrentUserId,
                    .ReceivedAt = now,
                    .Notes = cleanNotes
                }, tx)

                Dim createdBatches As New List(Of InventoryBatchModel)()
                Dim totalBaseSum As Integer = 0

                For Each item As InboundStagingItemModel In req.Items
                    Dim prod As ProductModel = productLookup(item.ProductId)
                    Dim targetLoc As LocationModel = backroomLookup(item.TargetLocationId)
                    Dim expDate As DateTime = item.ExpiryDate.Value.Date
                    Dim mfgDate As DateTime = item.MfgDate.Date
                    Dim baseQty As Integer = item.TotalBaseUnits
                    Dim eval As ShelfLifeEvaluationResult = EvaluateShelfLife(prod, expDate)
                    Dim itemBatchNo As String = If(String.IsNullOrWhiteSpace(item.BatchNumber), cleanBatch, item.BatchNumber.Trim())
                    Dim unitCost As Decimal = If(item.NormalizedUnitCostPrice > 0D, item.NormalizedUnitCostPrice, prod.DefaultPurchasePrice)

                    _receiptRepo.InsertReceiptItem(New GoodsReceiptItemModel With {
                        .ReceiptId = receiptId,
                        .ProductId = prod.ProductId,
                        .BatchNumber = itemBatchNo,
                        .MfgDate = mfgDate,
                        .ExpiryDate = expDate,
                        .QtyReceived = baseQty,
                        .RemainingDaysAtReceipt = eval.RemainingDays,
                        .UnitCostPrice = unitCost,
                        .ReceiptStatus = "ACCEPTED",
                        .RejectReason = String.Empty
                    }, tx)

                    If unitCost > 0D AndAlso unitCost <> prod.DefaultPurchasePrice Then
                        _masterRepo.UpdateDefaultPurchasePrice(prod.ProductId, unitCost, tx)
                        prod.DefaultPurchasePrice = unitCost
                    End If

                    Dim outcome As BatchUpsertOutcome = _batchRepo.UpsertBatchIncrease(
                        prod.ProductId,
                        targetLoc.LocationId,
                        itemBatchNo,
                        mfgDate,
                        expDate,
                        baseQty,
                        DateTime.Today,
                        If(unitCost > 0D, CType(unitCost, Decimal?), Nothing),
                        tx
                    )

                    _movementRepo.InsertMovement(New StockMovementModel With {
                        .BatchId = outcome.BatchId,
                        .ProductId = prod.ProductId,
                        .LocationId = targetLoc.LocationId,
                        .MovementType = "INBOUND",
                        .QtyChange = baseQty,
                        .QtyBefore = outcome.QtyBefore,
                        .QtyAfter = outcome.QtyAfter,
                        .RefNo = receiptNo,
                        .CreatedBy = AppSession.CurrentUserId,
                        .CreatedAt = now
                    }, tx)

                    _auditRepo.InsertAudit(New AuditTrailModel With {
                        .TableName = "tr_inventory_batches",
                        .RecordId = outcome.BatchId.ToString(),
                        .ActionType = "INBOUND_ACCEPTED",
                        .OldValue = $"Qty={outcome.QtyBefore}",
                        .NewValue = $"GR={receiptNo} | DO={cleanDo} | Plat={cleanPlate} | SKU={prod.SkuCode} | Batch={itemBatchNo} | Loc={targetLoc.LocationCode} | QtyAfter={outcome.QtyAfter} | Exp={expDate:yyyy-MM-dd}",
                        .UserId = AppSession.CurrentUserId,
                        .WorkstationName = AppSession.WorkstationName,
                        .CreatedAt = now
                    }, tx)

                    Dim savedBatch As InventoryBatchModel = _batchRepo.GetById(outcome.BatchId, tx)
                    If savedBatch IsNot Nothing Then createdBatches.Add(savedBatch)
                    totalBaseSum += baseQty
                Next

                Return New ServiceResult(Of List(Of InventoryBatchModel)) With {
                    .Success = True,
                    .Message = $"Inbound Batch {receiptNo} (Batch {cleanBatch}) berhasil disimpan: {req.Items.Count} SKU, total {totalBaseSum:N0} unit masuk gudang.",
                    .Data = createdBatches
                }
            End Function)
        End Function

        Public Function LogRejectedInboundItems(req As BatchInboundRequest, rejectedItems As IEnumerable(Of InboundStagingItemModel)) As ServiceResult(Of Integer)
            If Not AppSession.CanAccessWarehouse() Then
                Return New ServiceResult(Of Integer) With {.Success = False, .Message = "Akses ditolak."}
            End If
            Dim rejectList As List(Of InboundStagingItemModel) = If(rejectedItems, Enumerable.Empty(Of InboundStagingItemModel)()).ToList()
            If rejectList.Count = 0 Then
                Return New ServiceResult(Of Integer) With {.Success = False, .Message = "Tidak ada item yang ditolak."}
            End If

            Dim cleanDo As String = If(req.DeliveryOrderNo, String.Empty).Trim()
            Dim cleanPlate As String = If(req.TruckPlateNo, String.Empty).Trim()
            Dim cleanBatch As String = If(req.BatchNumber, String.Empty).Trim()
            Dim receiptNo As String = TransactionRunner.GenerateRefNo("GR-REJ")
            Dim now As DateTime = DateTime.Now
            Dim productLookup As Dictionary(Of Integer, ProductModel) = _masterRepo.GetAllProducts(True).ToDictionary(Function(p) p.ProductId)

            Return TransactionRunner.Execute(Of Integer)(Function(conn, tx)
                Dim receiptId As Integer = _receiptRepo.InsertReceipt(New GoodsReceiptModel With {
                    .ReceiptNo = receiptNo,
                    .SupplierId = req.SupplierId,
                    .DeliveryOrderNo = cleanDo,
                    .TruckPlateNo = cleanPlate,
                    .ReceivedBy = AppSession.CurrentUserId,
                    .ReceivedAt = now,
                    .Notes = If(String.IsNullOrWhiteSpace(req.Notes), "REJECTED SHELF-LIFE ON RECEIVING", req.Notes.Trim())
                }, tx)

                For Each item As InboundStagingItemModel In rejectList
                    If Not productLookup.ContainsKey(item.ProductId) Then Continue For
                    Dim prod As ProductModel = productLookup(item.ProductId)
                    Dim expDate As DateTime = If(item.ExpiryDate.HasValue, item.ExpiryDate.Value.Date, DateTime.Today)
                    Dim eval As ShelfLifeEvaluationResult = EvaluateShelfLife(prod, expDate)
                    Dim itemBatchNo As String = If(String.IsNullOrWhiteSpace(item.BatchNumber), cleanBatch, item.BatchNumber.Trim())

                    Dim itemId As Integer = _receiptRepo.InsertReceiptItem(New GoodsReceiptItemModel With {
                        .ReceiptId = receiptId,
                        .ProductId = prod.ProductId,
                        .BatchNumber = itemBatchNo,
                        .MfgDate = item.MfgDate.Date,
                        .ExpiryDate = expDate,
                        .QtyReceived = item.TotalBaseUnits,
                        .RemainingDaysAtReceipt = eval.RemainingDays,
                        .ReceiptStatus = "REJECTED_SHELF_LIFE",
                        .RejectReason = eval.Message
                    }, tx)

                    _auditRepo.InsertAudit(New AuditTrailModel With {
                        .TableName = "tr_goods_receipt_items",
                        .RecordId = itemId.ToString(),
                        .ActionType = "INBOUND_REJECTED",
                        .OldValue = $"SKU={prod.SkuCode} | Batch={itemBatchNo} | Exp={expDate:yyyy-MM-dd} | Remaining={eval.RemainingDays}d",
                        .NewValue = $"REJECTED_SHELF_LIFE | MinRequired={prod.MinShelfLifeDays}d | Qty={item.TotalBaseUnits} | DO={cleanDo}",
                        .UserId = AppSession.CurrentUserId,
                        .WorkstationName = AppSession.WorkstationName,
                        .CreatedAt = now
                    }, tx)
                Next

                Return New ServiceResult(Of Integer) With {
                    .Success = True,
                    .Message = $"{rejectList.Count} item di bawah standar umur simpan telah dicatat permanen sebagai INBOUND_REJECTED ({receiptNo}).",
                    .Data = rejectList.Count
                }
            End Function)
        End Function

        Private Shared Function Fail(message As String) As ServiceResult(Of InventoryBatchModel)
            Return New ServiceResult(Of InventoryBatchModel) With {
                .Success = False,
                .Message = message
            }
        End Function

        Private Shared Function FailBatch(message As String) As ServiceResult(Of List(Of InventoryBatchModel))
            Return New ServiceResult(Of List(Of InventoryBatchModel)) With {
                .Success = False,
                .Message = message
            }
        End Function
    End Class
End Namespace

