Option Strict On
Option Explicit On

Imports SusuLarisWMS.Models
Imports Microsoft.Data.SqlClient

Namespace DataAccess
    Public Class BatchUpsertOutcome
        Public Property BatchId As Integer
        Public Property QtyBefore As Integer
        Public Property QtyAfter As Integer
    End Class

    ''' <summary>
    ''' Repository for tr_inventory_batches FEFO lookups, UPDLOCK row locking,
    ''' EWS reporting, and atomic stock updates.
    ''' </summary>
    Public Class InventoryBatchRepository
        Public Function GetById(batchId As Integer, Optional tx As SqlTransaction = Nothing) As InventoryBatchModel
            Const sql As String = "
                SELECT
                    b.batch_id, b.product_id, b.location_id, b.batch_number,
                    b.mfg_date, b.expiry_date, b.qty_on_hand, b.batch_status, b.unit_cost_price,
                    p.sku_code, p.barcode_ean, p.product_name, p.unit, p.selling_price,
                    c.category_code, c.category_name,
                    l.location_code, l.location_name, l.location_type
                FROM tr_inventory_batches b
                INNER JOIN ms_products p ON b.product_id = p.product_id
                INNER JOIN ms_categories c ON p.category_id = c.category_id
                INNER JOIN ms_locations l ON b.location_id = l.location_id
                WHERE b.batch_id = @BatchId;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@BatchId", SqlDbType.Int).Value = batchId
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        If reader.Read() Then
                            Return MapBatch(reader)
                        End If
                    End Using
                End Using
                Return Nothing
            End Function)
        End Function

        Public Function GetByBatchNumber(
            batchNumber As String,
            Optional locationType As String = Nothing,
            Optional tx As SqlTransaction = Nothing
        ) As List(Of InventoryBatchModel)
            Const sql As String = "
                SELECT
                    b.batch_id, b.product_id, b.location_id, b.batch_number,
                    b.mfg_date, b.expiry_date, b.qty_on_hand, b.batch_status, b.unit_cost_price,
                    p.sku_code, p.barcode_ean, p.product_name, p.unit, p.selling_price,
                    c.category_code, c.category_name,
                    l.location_code, l.location_name, l.location_type
                FROM tr_inventory_batches b
                INNER JOIN ms_products p ON b.product_id = p.product_id
                INNER JOIN ms_categories c ON p.category_id = c.category_id
                INNER JOIN ms_locations l ON b.location_id = l.location_id
                WHERE b.batch_number = @BatchNumber
                  AND (@LocationType IS NULL OR l.location_type = @LocationType)
                ORDER BY b.expiry_date ASC, b.batch_id ASC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of InventoryBatchModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    Dim cleanType As String = If(String.IsNullOrWhiteSpace(locationType), Nothing, locationType.Trim())
                    cmd.Parameters.Add("@BatchNumber", SqlDbType.NVarChar, 50).Value = batchNumber
                    cmd.Parameters.Add("@LocationType", SqlDbType.NVarChar, 20).Value = SqlHelper.ToDbValue(cleanType)
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(MapBatch(reader))
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function GetBatches(
            Optional locationType As String = Nothing,
            Optional categoryCode As String = Nothing,
            Optional searchKeyword As String = Nothing,
            Optional includeDepleted As Boolean = False,
            Optional batchStatusFilter As String = Nothing,
            Optional tx As SqlTransaction = Nothing
        ) As List(Of InventoryBatchModel)
            Const sql As String = "
                SELECT
                    b.batch_id, b.product_id, b.location_id, b.batch_number,
                    b.mfg_date, b.expiry_date, b.qty_on_hand, b.batch_status, b.unit_cost_price,
                    p.sku_code, p.barcode_ean, p.product_name, p.unit, p.selling_price,
                    c.category_code, c.category_name,
                    l.location_code, l.location_name, l.location_type
                FROM tr_inventory_batches b
                INNER JOIN ms_products p ON b.product_id = p.product_id
                INNER JOIN ms_categories c ON p.category_id = c.category_id
                INNER JOIN ms_locations l ON b.location_id = l.location_id
                WHERE (@LocationType IS NULL OR l.location_type = @LocationType)
                  AND (@CategoryCode IS NULL OR c.category_code = @CategoryCode)
                  AND (@IncludeDepleted = 1 OR b.qty_on_hand > 0)
                  AND (@BatchStatus IS NULL
                       OR (@BatchStatus = 'EXPIRED' AND (b.expiry_date < @AsOfDate OR b.batch_status = 'EXPIRED'))
                       OR b.batch_status = @BatchStatus)
                  AND (@Keyword IS NULL
                       OR b.batch_number LIKE @KeywordPattern
                       OR p.sku_code LIKE @KeywordPattern
                       OR p.barcode_ean LIKE @KeywordPattern
                       OR p.product_name LIKE @KeywordPattern
                       OR l.location_code LIKE @KeywordPattern)
                ORDER BY b.expiry_date ASC, b.batch_id ASC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of InventoryBatchModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    Dim cleanLoc As String = If(String.IsNullOrWhiteSpace(locationType) OrElse locationType = "ALL", Nothing, locationType.Trim())
                    Dim cleanCat As String = If(String.IsNullOrWhiteSpace(categoryCode) OrElse categoryCode = "ALL", Nothing, categoryCode.Trim())
                    Dim cleanStatus As String = If(String.IsNullOrWhiteSpace(batchStatusFilter) OrElse batchStatusFilter = "ALL", Nothing, batchStatusFilter.Trim().ToUpperInvariant())
                    Dim cleanKw As String = If(String.IsNullOrWhiteSpace(searchKeyword), Nothing, searchKeyword.Trim())
                    Dim pattern As String = If(cleanKw Is Nothing, Nothing, $"%{cleanKw}%")

                    cmd.Parameters.Add("@LocationType", SqlDbType.NVarChar, 20).Value = SqlHelper.ToDbValue(cleanLoc)
                    cmd.Parameters.Add("@CategoryCode", SqlDbType.NVarChar, 30).Value = SqlHelper.ToDbValue(cleanCat)
                    cmd.Parameters.Add("@IncludeDepleted", SqlDbType.Bit).Value = includeDepleted
                    cmd.Parameters.Add("@BatchStatus", SqlDbType.NVarChar, 20).Value = SqlHelper.ToDbValue(cleanStatus)
                    cmd.Parameters.Add("@AsOfDate", SqlDbType.Date).Value = DateTime.Today
                    cmd.Parameters.Add("@Keyword", SqlDbType.NVarChar, 150).Value = SqlHelper.ToDbValue(cleanKw)
                    cmd.Parameters.Add("@KeywordPattern", SqlDbType.NVarChar, 152).Value = SqlHelper.ToDbValue(pattern)

                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(MapBatch(reader))
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        ''' <summary>
        ''' Retrieves valid (non-expired, qty > 0) batches in strict FEFO order (expiry_date ASC).
        ''' Uses WITH (UPDLOCK, ROWLOCK) when executed inside an active SqlTransaction.
        ''' </summary>
        Public Function GetAvailableFefoBatchesForUpdate(
            productId As Integer,
            locationType As String,
            asOfDate As DateTime,
            Optional tx As SqlTransaction = Nothing
        ) As List(Of InventoryBatchModel)
            Const sqlWithLock As String = "
                SELECT
                    b.batch_id, b.product_id, b.location_id, b.batch_number,
                    b.mfg_date, b.expiry_date, b.qty_on_hand, b.batch_status, b.unit_cost_price,
                    p.sku_code, p.barcode_ean, p.product_name, p.unit, p.selling_price,
                    c.category_code, c.category_name,
                    l.location_code, l.location_name, l.location_type
                FROM tr_inventory_batches b WITH (UPDLOCK, ROWLOCK)
                INNER JOIN ms_products p ON b.product_id = p.product_id
                INNER JOIN ms_categories c ON p.category_id = c.category_id
                INNER JOIN ms_locations l ON b.location_id = l.location_id
                WHERE b.product_id = @ProductId
                  AND l.location_type = @LocationType
                  AND b.qty_on_hand > 0
                  AND b.expiry_date >= @AsOfDate
                  AND b.batch_status = 'ACTIVE'
                ORDER BY b.expiry_date ASC, b.mfg_date ASC, b.batch_id ASC;"

            Const sqlReadOnly As String = "
                SELECT
                    b.batch_id, b.product_id, b.location_id, b.batch_number,
                    b.mfg_date, b.expiry_date, b.qty_on_hand, b.batch_status, b.unit_cost_price,
                    p.sku_code, p.barcode_ean, p.product_name, p.unit, p.selling_price,
                    c.category_code, c.category_name,
                    l.location_code, l.location_name, l.location_type
                FROM tr_inventory_batches b
                INNER JOIN ms_products p ON b.product_id = p.product_id
                INNER JOIN ms_categories c ON p.category_id = c.category_id
                INNER JOIN ms_locations l ON b.location_id = l.location_id
                WHERE b.product_id = @ProductId
                  AND l.location_type = @LocationType
                  AND b.qty_on_hand > 0
                  AND b.expiry_date >= @AsOfDate
                  AND b.batch_status = 'ACTIVE'
                ORDER BY b.expiry_date ASC, b.mfg_date ASC, b.batch_id ASC;"

            Dim activeSql As String = If(tx IsNot Nothing, sqlWithLock, sqlReadOnly)

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of InventoryBatchModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(activeSql, conn, activeTx)
                    cmd.Parameters.Add("@ProductId", SqlDbType.Int).Value = productId
                    cmd.Parameters.Add("@LocationType", SqlDbType.NVarChar, 20).Value = locationType
                    cmd.Parameters.Add("@AsOfDate", SqlDbType.Date).Value = asOfDate.Date
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(MapBatch(reader))
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function GetAllBatchesForProductAtLocationType(
            productId As Integer,
            locationType As String,
            Optional tx As SqlTransaction = Nothing
        ) As List(Of InventoryBatchModel)
            Const sql As String = "
                SELECT
                    b.batch_id, b.product_id, b.location_id, b.batch_number,
                    b.mfg_date, b.expiry_date, b.qty_on_hand, b.batch_status, b.unit_cost_price,
                    p.sku_code, p.barcode_ean, p.product_name, p.unit, p.selling_price,
                    c.category_code, c.category_name,
                    l.location_code, l.location_name, l.location_type
                FROM tr_inventory_batches b
                INNER JOIN ms_products p ON b.product_id = p.product_id
                INNER JOIN ms_categories c ON p.category_id = c.category_id
                INNER JOIN ms_locations l ON b.location_id = l.location_id
                WHERE b.product_id = @ProductId
                  AND l.location_type = @LocationType
                  AND b.qty_on_hand > 0
                ORDER BY b.expiry_date ASC, b.batch_id ASC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of InventoryBatchModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@ProductId", SqlDbType.Int).Value = productId
                    cmd.Parameters.Add("@LocationType", SqlDbType.NVarChar, 20).Value = locationType
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(MapBatch(reader))
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function UpsertBatchIncrease(
            productId As Integer,
            locationId As Integer,
            batchNumber As String,
            mfgDate As DateTime,
            expiryDate As DateTime,
            qtyToAdd As Integer,
            asOfDate As DateTime,
            tx As SqlTransaction
        ) As BatchUpsertOutcome
            Return UpsertBatchIncrease(productId, locationId, batchNumber, mfgDate, expiryDate, qtyToAdd, asOfDate, Nothing, tx)
        End Function

        Public Function UpsertBatchIncrease(
            productId As Integer,
            locationId As Integer,
            batchNumber As String,
            mfgDate As DateTime,
            expiryDate As DateTime,
            qtyToAdd As Integer,
            asOfDate As DateTime,
            unitCostPrice As Decimal?,
            tx As SqlTransaction
        ) As BatchUpsertOutcome
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx), "UpsertBatchIncrease requires an active SqlTransaction.")
            If qtyToAdd <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(qtyToAdd))

            Const selectSql As String = "
                SELECT b.batch_id, b.qty_on_hand, p.default_purchase_price
                FROM tr_inventory_batches b WITH (UPDLOCK, ROWLOCK)
                INNER JOIN ms_products p ON b.product_id = p.product_id
                WHERE b.product_id = @ProductId
                  AND b.location_id = @LocationId
                  AND b.batch_number = @BatchNumber
                  AND b.expiry_date = @ExpiryDate;"

            Const defaultCostSql As String = "
                SELECT ISNULL(default_purchase_price, 0) FROM ms_products WHERE product_id = @ProductId;"

            Const updateSql As String = "
                UPDATE tr_inventory_batches
                SET qty_on_hand = @NewQty,
                    batch_status = @NewStatus,
                    unit_cost_price = CASE WHEN @HasExplicitCost = 1 THEN @UnitCostPrice ELSE unit_cost_price END
                WHERE batch_id = @BatchId;"

            Const insertSql As String = "
                INSERT INTO tr_inventory_batches (
                    product_id, location_id, batch_number, mfg_date, expiry_date, qty_on_hand, batch_status, unit_cost_price
                )
                VALUES (
                    @ProductId, @LocationId, @BatchNumber, @MfgDate, @ExpiryDate, @QtyOnHand, @BatchStatus, @UnitCostPrice
                );
                SELECT CAST(SCOPE_IDENTITY() AS INT);"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim existingBatchId As Integer = 0
                Dim qtyBefore As Integer = 0
                Dim productDefaultCost As Decimal = 0D

                Using cmdSel As SqlCommand = SqlHelper.CreateCommand(selectSql, conn, activeTx)
                    cmdSel.Parameters.Add("@ProductId", SqlDbType.Int).Value = productId
                    cmdSel.Parameters.Add("@LocationId", SqlDbType.Int).Value = locationId
                    cmdSel.Parameters.Add("@BatchNumber", SqlDbType.NVarChar, 50).Value = batchNumber
                    cmdSel.Parameters.Add("@ExpiryDate", SqlDbType.Date).Value = expiryDate.Date
                    Using reader As SqlDataReader = cmdSel.ExecuteReader()
                        If reader.Read() Then
                            existingBatchId = SqlHelper.GetInt32(reader, "batch_id")
                            qtyBefore = SqlHelper.GetInt32(reader, "qty_on_hand")
                            productDefaultCost = SqlHelper.GetDecimal(reader, "default_purchase_price")
                        End If
                    End Using
                End Using

                Dim hasExplicitCost As Boolean = unitCostPrice.HasValue AndAlso unitCostPrice.Value > 0D
                Dim resolvedCost As Decimal
                If hasExplicitCost Then
                    resolvedCost = unitCostPrice.Value
                ElseIf existingBatchId > 0 Then
                    resolvedCost = productDefaultCost
                Else
                    Using cmdDef As SqlCommand = SqlHelper.CreateCommand(defaultCostSql, conn, activeTx)
                        cmdDef.Parameters.Add("@ProductId", SqlDbType.Int).Value = productId
                        Dim obj As Object = cmdDef.ExecuteScalar()
                        resolvedCost = If(obj IsNot Nothing AndAlso obj IsNot DBNull.Value, Convert.ToDecimal(obj), 0D)
                    End Using
                End If

                Dim targetStatus As String = If(expiryDate.Date < asOfDate.Date, "EXPIRED", "ACTIVE")

                If existingBatchId > 0 Then
                    Dim qtyAfter As Integer = qtyBefore + qtyToAdd
                    Using cmdUpd As SqlCommand = SqlHelper.CreateCommand(updateSql, conn, activeTx)
                        cmdUpd.Parameters.Add("@NewQty", SqlDbType.Int).Value = qtyAfter
                        cmdUpd.Parameters.Add("@NewStatus", SqlDbType.NVarChar, 20).Value = targetStatus
                        cmdUpd.Parameters.Add("@HasExplicitCost", SqlDbType.Bit).Value = hasExplicitCost
                        cmdUpd.Parameters.Add("@UnitCostPrice", SqlDbType.Decimal).Value = resolvedCost
                        cmdUpd.Parameters.Add("@BatchId", SqlDbType.Int).Value = existingBatchId
                        cmdUpd.ExecuteNonQuery()
                    End Using
                    Return New BatchUpsertOutcome With {
                        .BatchId = existingBatchId,
                        .QtyBefore = qtyBefore,
                        .QtyAfter = qtyAfter
                    }
                Else
                    Dim newId As Integer
                    Using cmdIns As SqlCommand = SqlHelper.CreateCommand(insertSql, conn, activeTx)
                        cmdIns.Parameters.Add("@ProductId", SqlDbType.Int).Value = productId
                        cmdIns.Parameters.Add("@LocationId", SqlDbType.Int).Value = locationId
                        cmdIns.Parameters.Add("@BatchNumber", SqlDbType.NVarChar, 50).Value = batchNumber
                        cmdIns.Parameters.Add("@MfgDate", SqlDbType.Date).Value = mfgDate.Date
                        cmdIns.Parameters.Add("@ExpiryDate", SqlDbType.Date).Value = expiryDate.Date
                        cmdIns.Parameters.Add("@QtyOnHand", SqlDbType.Int).Value = qtyToAdd
                        cmdIns.Parameters.Add("@BatchStatus", SqlDbType.NVarChar, 20).Value = targetStatus
                        cmdIns.Parameters.Add("@UnitCostPrice", SqlDbType.Decimal).Value = resolvedCost
                        newId = Convert.ToInt32(cmdIns.ExecuteScalar())
                    End Using
                    Return New BatchUpsertOutcome With {
                        .BatchId = newId,
                        .QtyBefore = 0,
                        .QtyAfter = qtyToAdd
                    }
                End If
            End Function)
        End Function

        Public Function DeductBatchQuantity(
            batchId As Integer,
            expectedQtyBefore As Integer,
            qtyToDeduct As Integer,
            tx As SqlTransaction
        ) As Boolean
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx), "DeductBatchQuantity requires an active SqlTransaction.")

            Const sql As String = "
                UPDATE tr_inventory_batches
                SET qty_on_hand = qty_on_hand - @QtyToDeduct,
                    batch_status = CASE WHEN qty_on_hand - @QtyToDeduct <= 0 THEN 'DEPLETED' ELSE batch_status END
                WHERE batch_id = @BatchId
                  AND qty_on_hand = @ExpectedQtyBefore
                  AND qty_on_hand >= @QtyToDeduct;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@QtyToDeduct", SqlDbType.Int).Value = qtyToDeduct
                    cmd.Parameters.Add("@BatchId", SqlDbType.Int).Value = batchId
                    cmd.Parameters.Add("@ExpectedQtyBefore", SqlDbType.Int).Value = expectedQtyBefore
                    Return cmd.ExecuteNonQuery() = 1
                End Using
            End Function)
        End Function

        Public Function UpdateBatchAfterAdjustment(
            batchId As Integer,
            expectedQtyBefore As Integer,
            newQtyOnHand As Integer,
            newBatchStatus As String,
            tx As SqlTransaction
        ) As Boolean
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx), "UpdateBatchAfterAdjustment requires an active SqlTransaction.")

            Const sql As String = "
                UPDATE tr_inventory_batches
                SET qty_on_hand = @NewQty,
                    batch_status = @NewStatus
                WHERE batch_id = @BatchId
                  AND qty_on_hand = @ExpectedQtyBefore;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@NewQty", SqlDbType.Int).Value = newQtyOnHand
                    cmd.Parameters.Add("@NewStatus", SqlDbType.NVarChar, 20).Value = newBatchStatus
                    cmd.Parameters.Add("@BatchId", SqlDbType.Int).Value = batchId
                    cmd.Parameters.Add("@ExpectedQtyBefore", SqlDbType.Int).Value = expectedQtyBefore
                    Return cmd.ExecuteNonQuery() = 1
                End Using
            End Function)
        End Function

        Public Function GetReplenishmentNeeds(asOfDate As DateTime, Optional tx As SqlTransaction = Nothing) As List(Of ReplenishmentNeedModel)
            Const sql As String = "
                SELECT
                    p.product_id, p.sku_code, p.product_name, c.category_name, p.unit, p.min_display_stock,
                    ISNULL(SUM(CASE WHEN l.location_type = 'DISPLAY_SHELF' AND b.expiry_date >= @AsOfDate AND b.batch_status = 'ACTIVE' THEN b.qty_on_hand ELSE 0 END), 0) AS display_stock,
                    ISNULL(SUM(CASE WHEN l.location_type = 'BACKROOM' AND b.expiry_date >= @AsOfDate AND b.batch_status = 'ACTIVE' THEN b.qty_on_hand ELSE 0 END), 0) AS backroom_stock,
                    MIN(CASE WHEN l.location_type = 'BACKROOM' AND b.qty_on_hand > 0 AND b.expiry_date >= @AsOfDate AND b.batch_status = 'ACTIVE' THEN b.expiry_date ELSE NULL END) AS earliest_backroom_expiry
                FROM ms_products p
                INNER JOIN ms_categories c ON p.category_id = c.category_id
                LEFT JOIN tr_inventory_batches b ON p.product_id = b.product_id AND b.qty_on_hand > 0
                LEFT JOIN ms_locations l ON b.location_id = l.location_id
                WHERE p.is_active = 1
                GROUP BY p.product_id, p.sku_code, p.product_name, c.category_name, p.unit, p.min_display_stock
                HAVING ISNULL(SUM(CASE WHEN l.location_type = 'DISPLAY_SHELF' AND b.expiry_date >= @AsOfDate AND b.batch_status = 'ACTIVE' THEN b.qty_on_hand ELSE 0 END), 0) < p.min_display_stock
                ORDER BY (p.min_display_stock - ISNULL(SUM(CASE WHEN l.location_type = 'DISPLAY_SHELF' AND b.expiry_date >= @AsOfDate AND b.batch_status = 'ACTIVE' THEN b.qty_on_hand ELSE 0 END), 0)) DESC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of ReplenishmentNeedModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@AsOfDate", SqlDbType.Date).Value = asOfDate.Date
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(New ReplenishmentNeedModel With {
                                .ProductId = SqlHelper.GetInt32(reader, "product_id"),
                                .SkuCode = SqlHelper.GetString(reader, "sku_code"),
                                .ProductName = SqlHelper.GetString(reader, "product_name"),
                                .CategoryName = SqlHelper.GetString(reader, "category_name"),
                                .Unit = SqlHelper.GetString(reader, "unit"),
                                .MinDisplayStock = SqlHelper.GetInt32(reader, "min_display_stock"),
                                .DisplayStockAvailable = SqlHelper.GetInt32(reader, "display_stock"),
                                .BackroomStockAvailable = SqlHelper.GetInt32(reader, "backroom_stock"),
                                .EarliestBackroomExpiry = SqlHelper.GetNullableDateTime(reader, "earliest_backroom_expiry")
                            })
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function GetDashboardKpis(asOfDate As DateTime, Optional tx As SqlTransaction = Nothing) As DashboardKpiModel
            Const sql As String = "
                SELECT
                    ISNULL(SUM(CASE WHEN b.qty_on_hand > 0 AND b.expiry_date >= @AsOfDate AND b.batch_status = 'ACTIVE' THEN b.qty_on_hand ELSE 0 END), 0) AS total_active_units,
                    ISNULL(SUM(CASE WHEN b.qty_on_hand > 0 AND b.expiry_date >= @AsOfDate AND b.batch_status = 'ACTIVE' THEN CAST(b.qty_on_hand AS DECIMAL(18,2)) * p.selling_price ELSE 0 END), 0) AS total_inventory_value,
                    ISNULL(COUNT(DISTINCT CASE WHEN b.qty_on_hand > 0 AND b.expiry_date >= @AsOfDate AND b.batch_status = 'ACTIVE' THEN p.category_id ELSE NULL END), 0) AS active_category_count,
                    ISNULL(SUM(CASE WHEN b.qty_on_hand > 0 AND DATEDIFF(DAY, @AsOfDate, b.expiry_date) BETWEEN 0 AND 7 THEN 1 ELSE 0 END), 0) AS h7_count,
                    ISNULL(SUM(CASE WHEN b.qty_on_hand > 0 AND DATEDIFF(DAY, @AsOfDate, b.expiry_date) BETWEEN 8 AND 14 THEN 1 ELSE 0 END), 0) AS h14_count,
                    ISNULL(SUM(CASE WHEN b.qty_on_hand > 0 AND DATEDIFF(DAY, @AsOfDate, b.expiry_date) BETWEEN 15 AND 30 THEN 1 ELSE 0 END), 0) AS h30_count,
                    ISNULL(SUM(CASE WHEN b.qty_on_hand > 0 AND b.expiry_date < @AsOfDate THEN 1 ELSE 0 END), 0) AS expired_count,
                    ISNULL(SUM(CASE WHEN b.qty_on_hand > 0 AND b.expiry_date >= @AsOfDate AND l.location_type = 'BACKROOM' THEN b.qty_on_hand ELSE 0 END), 0) AS backroom_units,
                    ISNULL(SUM(CASE WHEN b.qty_on_hand > 0 AND b.expiry_date >= @AsOfDate AND l.location_type = 'DISPLAY_SHELF' THEN b.qty_on_hand ELSE 0 END), 0) AS display_units
                FROM tr_inventory_batches b
                INNER JOIN ms_products p ON b.product_id = p.product_id
                INNER JOIN ms_locations l ON b.location_id = l.location_id;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim model As New DashboardKpiModel()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@AsOfDate", SqlDbType.Date).Value = asOfDate.Date
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        If reader.Read() Then
                            model.TotalActiveUnits = SqlHelper.GetInt32(reader, "total_active_units")
                            model.TotalActiveInventoryValue = SqlHelper.GetDecimal(reader, "total_inventory_value")
                            model.ActiveCategoryCount = SqlHelper.GetInt32(reader, "active_category_count")
                            model.CriticalH7Count = SqlHelper.GetInt32(reader, "h7_count")
                            model.WarningH14Count = SqlHelper.GetInt32(reader, "h14_count")
                            model.WatchH30Count = SqlHelper.GetInt32(reader, "h30_count")
                            model.ExpiredBatchCount = SqlHelper.GetInt32(reader, "expired_count")
                            model.BackroomUnits = SqlHelper.GetInt32(reader, "backroom_units")
                            model.DisplayShelfUnits = SqlHelper.GetInt32(reader, "display_units")
                        End If
                    End Using
                End Using
                Return model
            End Function)
        End Function

        Public Function GetEwsBatches(asOfDate As DateTime, Optional ewsFilter As String = "ALL", Optional tx As SqlTransaction = Nothing) As List(Of InventoryBatchModel)
            Const sql As String = "
                SELECT
                    b.batch_id, b.product_id, b.location_id, b.batch_number,
                    b.mfg_date, b.expiry_date, b.qty_on_hand, b.batch_status, b.unit_cost_price,
                    p.sku_code, p.barcode_ean, p.product_name, p.unit, p.selling_price,
                    c.category_code, c.category_name,
                    l.location_code, l.location_name, l.location_type
                FROM tr_inventory_batches b
                INNER JOIN ms_products p ON b.product_id = p.product_id
                INNER JOIN ms_categories c ON p.category_id = c.category_id
                INNER JOIN ms_locations l ON b.location_id = l.location_id
                WHERE b.qty_on_hand > 0
                  AND (
                        @EwsFilter = 'ALL'
                     OR (@EwsFilter = 'EXPIRED' AND b.expiry_date < @AsOfDate)
                     OR (@EwsFilter = 'H-7'     AND DATEDIFF(DAY, @AsOfDate, b.expiry_date) BETWEEN 0 AND 7)
                     OR (@EwsFilter = 'H-14'    AND DATEDIFF(DAY, @AsOfDate, b.expiry_date) BETWEEN 8 AND 14)
                     OR (@EwsFilter = 'H-30'    AND DATEDIFF(DAY, @AsOfDate, b.expiry_date) BETWEEN 15 AND 30)
                  )
                ORDER BY b.expiry_date ASC, l.location_type DESC, b.batch_id ASC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of InventoryBatchModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    Dim cleanFilter As String = If(String.IsNullOrWhiteSpace(ewsFilter), "ALL", ewsFilter.Trim().ToUpperInvariant())
                    cmd.Parameters.Add("@AsOfDate", SqlDbType.Date).Value = asOfDate.Date
                    cmd.Parameters.Add("@EwsFilter", SqlDbType.NVarChar, 20).Value = cleanFilter
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(MapBatch(reader))
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function GetCategoryStockComposition(asOfDate As DateTime, Optional tx As SqlTransaction = Nothing) As List(Of CategoryStockSummaryModel)
            Const sql As String = "
                SELECT
                    c.category_code,
                    c.category_name,
                    ISNULL(SUM(CASE WHEN b.qty_on_hand > 0 AND b.expiry_date >= @AsOfDate THEN b.qty_on_hand ELSE 0 END), 0) AS total_units,
                    ISNULL(SUM(CASE WHEN b.qty_on_hand > 0 AND b.expiry_date >= @AsOfDate THEN 1 ELSE 0 END), 0) AS batch_count
                FROM ms_categories c
                LEFT JOIN ms_products p ON c.category_id = p.category_id
                LEFT JOIN tr_inventory_batches b ON p.product_id = b.product_id
                GROUP BY c.category_id, c.category_code, c.category_name
                ORDER BY c.category_id ASC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of CategoryStockSummaryModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@AsOfDate", SqlDbType.Date).Value = asOfDate.Date
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(New CategoryStockSummaryModel With {
                                .CategoryCode = SqlHelper.GetString(reader, "category_code"),
                                .CategoryName = SqlHelper.GetString(reader, "category_name"),
                                .TotalUnits = SqlHelper.GetInt32(reader, "total_units"),
                                .BatchCount = SqlHelper.GetInt32(reader, "batch_count")
                            })
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Private Shared Function MapBatch(reader As SqlDataReader) As InventoryBatchModel
            Return New InventoryBatchModel With {
                .BatchId = SqlHelper.GetInt32(reader, "batch_id"),
                .ProductId = SqlHelper.GetInt32(reader, "product_id"),
                .LocationId = SqlHelper.GetInt32(reader, "location_id"),
                .BatchNumber = SqlHelper.GetString(reader, "batch_number"),
                .MfgDate = SqlHelper.GetDateTime(reader, "mfg_date"),
                .ExpiryDate = SqlHelper.GetDateTime(reader, "expiry_date"),
                .QtyOnHand = SqlHelper.GetInt32(reader, "qty_on_hand"),
                .BatchStatus = SqlHelper.GetString(reader, "batch_status"),
                .SkuCode = SqlHelper.GetString(reader, "sku_code"),
                .BarcodeEan = SqlHelper.GetString(reader, "barcode_ean"),
                .ProductName = SqlHelper.GetString(reader, "product_name"),
                .Unit = SqlHelper.GetString(reader, "unit"),
                .SellingPrice = SqlHelper.GetDecimal(reader, "selling_price"),
                .UnitCostPrice = SqlHelper.GetDecimal(reader, "unit_cost_price"),
                .CategoryCode = SqlHelper.GetString(reader, "category_code"),
                .CategoryName = SqlHelper.GetString(reader, "category_name"),
                .LocationCode = SqlHelper.GetString(reader, "location_code"),
                .LocationName = SqlHelper.GetString(reader, "location_name"),
                .LocationType = SqlHelper.GetString(reader, "location_type")
            }
        End Function
    End Class
End Namespace

