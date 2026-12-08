Option Strict On
Option Explicit On

Imports SusuLarisWMS.Models
Imports Microsoft.Data.SqlClient

Namespace DataAccess
    ''' <summary>
    ''' Repository for immutable tr_stock_movements ledger entries (Kartu Stok).
    ''' </summary>
    Public Class StockMovementRepository
        Public Function InsertMovement(movement As StockMovementModel, tx As SqlTransaction) As Integer
            If movement Is Nothing Then Throw New ArgumentNullException(NameOf(movement))
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx), "InsertMovement requires an active SqlTransaction.")

            Const sql As String = "
                INSERT INTO tr_stock_movements (
                    batch_id, product_id, location_id, movement_type,
                    qty_change, qty_before, qty_after, ref_no, created_by, created_at
                )
                VALUES (
                    @BatchId, @ProductId, @LocationId, @MovementType,
                    @QtyChange, @QtyBefore, @QtyAfter, @RefNo, @CreatedBy, @CreatedAt
                );
                SELECT CAST(SCOPE_IDENTITY() AS INT);"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@BatchId", SqlDbType.Int).Value = movement.BatchId
                    cmd.Parameters.Add("@ProductId", SqlDbType.Int).Value = movement.ProductId
                    cmd.Parameters.Add("@LocationId", SqlDbType.Int).Value = movement.LocationId
                    cmd.Parameters.Add("@MovementType", SqlDbType.NVarChar, 25).Value = movement.MovementType
                    cmd.Parameters.Add("@QtyChange", SqlDbType.Int).Value = movement.QtyChange
                    cmd.Parameters.Add("@QtyBefore", SqlDbType.Int).Value = movement.QtyBefore
                    cmd.Parameters.Add("@QtyAfter", SqlDbType.Int).Value = movement.QtyAfter
                    cmd.Parameters.Add("@RefNo", SqlDbType.NVarChar, 50).Value = SqlHelper.ToDbString(movement.RefNo, True)
                    cmd.Parameters.Add("@CreatedBy", SqlDbType.Int).Value = movement.CreatedBy
                    cmd.Parameters.Add("@CreatedAt", SqlDbType.DateTime2).Value = movement.CreatedAt
                    Return Convert.ToInt32(cmd.ExecuteScalar())
                End Using
            End Function)
        End Function

        Public Function GetMovements(
            Optional fromDate As DateTime? = Nothing,
            Optional toDate As DateTime? = Nothing,
            Optional movementType As String = Nothing,
            Optional searchKeyword As String = Nothing,
            Optional tx As SqlTransaction = Nothing
        ) As List(Of StockMovementModel)
            Const sql As String = "
                SELECT
                    sm.movement_id, sm.batch_id, sm.product_id, sm.location_id,
                    sm.movement_type, sm.qty_change, sm.qty_before, sm.qty_after,
                    sm.ref_no, sm.created_by, sm.created_at,
                    b.batch_number, b.expiry_date,
                    p.sku_code, p.product_name, p.unit,
                    l.location_code, l.location_type,
                    u.full_name AS created_by_name
                FROM tr_stock_movements sm
                INNER JOIN tr_inventory_batches b ON sm.batch_id = b.batch_id
                INNER JOIN ms_products p ON sm.product_id = p.product_id
                INNER JOIN ms_locations l ON sm.location_id = l.location_id
                INNER JOIN ms_users u ON sm.created_by = u.user_id
                WHERE (@FromDate IS NULL OR sm.created_at >= @FromDate)
                  AND (@ToDateExclusive IS NULL OR sm.created_at < @ToDateExclusive)
                  AND (@MovementType IS NULL OR sm.movement_type = @MovementType)
                  AND (@Keyword IS NULL
                       OR b.batch_number LIKE @KeywordPattern
                       OR p.sku_code LIKE @KeywordPattern
                       OR p.product_name LIKE @KeywordPattern
                       OR l.location_code LIKE @KeywordPattern
                       OR ISNULL(sm.ref_no, '') LIKE @KeywordPattern)
                ORDER BY sm.created_at DESC, sm.movement_id DESC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of StockMovementModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    Dim cleanType As String = If(String.IsNullOrWhiteSpace(movementType) OrElse movementType = "ALL", Nothing, movementType.Trim())
                    Dim cleanKeyword As String = If(String.IsNullOrWhiteSpace(searchKeyword), Nothing, searchKeyword.Trim())
                    Dim pattern As String = If(cleanKeyword Is Nothing, Nothing, $"%{cleanKeyword}%")
                    Dim fromVal As DateTime? = If(fromDate.HasValue, fromDate.Value.Date, CType(Nothing, DateTime?))
                    Dim toExclVal As DateTime? = If(toDate.HasValue, toDate.Value.Date.AddDays(1), CType(Nothing, DateTime?))

                    cmd.Parameters.Add("@FromDate", SqlDbType.DateTime2).Value = If(fromVal.HasValue, CObj(fromVal.Value), DBNull.Value)
                    cmd.Parameters.Add("@ToDateExclusive", SqlDbType.DateTime2).Value = If(toExclVal.HasValue, CObj(toExclVal.Value), DBNull.Value)
                    cmd.Parameters.Add("@MovementType", SqlDbType.NVarChar, 25).Value = SqlHelper.ToDbValue(cleanType)
                    cmd.Parameters.Add("@Keyword", SqlDbType.NVarChar, 150).Value = SqlHelper.ToDbValue(cleanKeyword)
                    cmd.Parameters.Add("@KeywordPattern", SqlDbType.NVarChar, 152).Value = SqlHelper.ToDbValue(pattern)

                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(New StockMovementModel With {
                                .MovementId = SqlHelper.GetInt32(reader, "movement_id"),
                                .BatchId = SqlHelper.GetInt32(reader, "batch_id"),
                                .ProductId = SqlHelper.GetInt32(reader, "product_id"),
                                .LocationId = SqlHelper.GetInt32(reader, "location_id"),
                                .MovementType = SqlHelper.GetString(reader, "movement_type"),
                                .QtyChange = SqlHelper.GetInt32(reader, "qty_change"),
                                .QtyBefore = SqlHelper.GetInt32(reader, "qty_before"),
                                .QtyAfter = SqlHelper.GetInt32(reader, "qty_after"),
                                .RefNo = SqlHelper.GetString(reader, "ref_no"),
                                .CreatedBy = SqlHelper.GetInt32(reader, "created_by"),
                                .CreatedAt = SqlHelper.GetDateTime(reader, "created_at"),
                                .BatchNumber = SqlHelper.GetString(reader, "batch_number"),
                                .ExpiryDate = SqlHelper.GetDateTime(reader, "expiry_date"),
                                .SkuCode = SqlHelper.GetString(reader, "sku_code"),
                                .ProductName = SqlHelper.GetString(reader, "product_name"),
                                .Unit = SqlHelper.GetString(reader, "unit"),
                                .LocationCode = SqlHelper.GetString(reader, "location_code"),
                                .LocationType = SqlHelper.GetString(reader, "location_type"),
                                .CreatedByName = SqlHelper.GetString(reader, "created_by_name")
                            })
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function
    End Class
End Namespace
