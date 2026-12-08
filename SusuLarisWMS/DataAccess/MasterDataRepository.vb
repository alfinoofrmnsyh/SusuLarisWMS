Option Strict On
Option Explicit On

Imports SusuLarisWMS.Models
Imports Microsoft.Data.SqlClient

Namespace DataAccess
    ''' <summary>
    ''' Repository for ms_suppliers, ms_categories, ms_locations, and ms_products master data.
    ''' </summary>
    Public Class MasterDataRepository
        Public Function GetAllSuppliers(Optional activeOnly As Boolean = True, Optional tx As SqlTransaction = Nothing) As List(Of SupplierModel)
            Const sql As String = "
                SELECT supplier_id, supplier_code, supplier_name, phone, address, is_active
                FROM ms_suppliers
                WHERE (@ActiveOnly = 0 OR is_active = 1)
                ORDER BY supplier_name ASC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of SupplierModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@ActiveOnly", SqlDbType.Bit).Value = activeOnly
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(New SupplierModel With {
                                .SupplierId = SqlHelper.GetInt32(reader, "supplier_id"),
                                .SupplierCode = SqlHelper.GetString(reader, "supplier_code"),
                                .SupplierName = SqlHelper.GetString(reader, "supplier_name"),
                                .Phone = SqlHelper.GetString(reader, "phone"),
                                .Address = SqlHelper.GetString(reader, "address"),
                                .IsActive = SqlHelper.GetBoolean(reader, "is_active")
                            })
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function GetAllCategories(Optional tx As SqlTransaction = Nothing) As List(Of CategoryModel)
            Const sql As String = "
                SELECT category_id, category_code, category_name
                FROM ms_categories
                ORDER BY category_id ASC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of CategoryModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(New CategoryModel With {
                                .CategoryId = SqlHelper.GetInt32(reader, "category_id"),
                                .CategoryCode = SqlHelper.GetString(reader, "category_code"),
                                .CategoryName = SqlHelper.GetString(reader, "category_name")
                            })
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function GetAllLocations(Optional locationType As String = Nothing, Optional tx As SqlTransaction = Nothing) As List(Of LocationModel)
            Const sql As String = "
                SELECT location_id, location_code, location_name, location_type
                FROM ms_locations
                WHERE (@LocationType IS NULL OR location_type = @LocationType)
                ORDER BY location_type ASC, location_code ASC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of LocationModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    Dim cleanType As String = If(String.IsNullOrWhiteSpace(locationType) OrElse locationType = "ALL", Nothing, locationType.Trim())
                    cmd.Parameters.Add("@LocationType", SqlDbType.NVarChar, 20).Value = SqlHelper.ToDbValue(cleanType)
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(New LocationModel With {
                                .LocationId = SqlHelper.GetInt32(reader, "location_id"),
                                .LocationCode = SqlHelper.GetString(reader, "location_code"),
                                .LocationName = SqlHelper.GetString(reader, "location_name"),
                                .LocationType = SqlHelper.GetString(reader, "location_type")
                            })
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function GetAllProducts(Optional activeOnly As Boolean = True, Optional tx As SqlTransaction = Nothing) As List(Of ProductModel)
            Const sql As String = "
                SELECT
                    p.product_id, p.sku_code, p.barcode_ean, p.product_name,
                    p.category_id, p.unit, p.selling_price, p.default_purchase_price, p.min_shelf_life_days,
                    p.min_display_stock, p.min_backroom_stock, p.is_active,
                    p.carton_barcode_ean, p.pcs_per_carton, p.carton_selling_price,
                    c.category_code, c.category_name
                FROM ms_products p
                INNER JOIN ms_categories c ON p.category_id = c.category_id
                WHERE (@ActiveOnly = 0 OR p.is_active = 1)
                ORDER BY p.product_name ASC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of ProductModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@ActiveOnly", SqlDbType.Bit).Value = activeOnly
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(MapProduct(reader))
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function GetProductById(productId As Integer, Optional tx As SqlTransaction = Nothing) As ProductModel
            Const sql As String = "
                SELECT
                    p.product_id, p.sku_code, p.barcode_ean, p.product_name,
                    p.category_id, p.unit, p.selling_price, p.default_purchase_price, p.min_shelf_life_days,
                    p.min_display_stock, p.min_backroom_stock, p.is_active,
                    p.carton_barcode_ean, p.pcs_per_carton, p.carton_selling_price,
                    c.category_code, c.category_name
                FROM ms_products p
                INNER JOIN ms_categories c ON p.category_id = c.category_id
                WHERE p.product_id = @ProductId;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@ProductId", SqlDbType.Int).Value = productId
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        If reader.Read() Then
                            Return MapProduct(reader)
                        End If
                    End Using
                End Using
                Return Nothing
            End Function)
        End Function

        Public Function GetProductByBarcodeOrSku(code As String, Optional tx As SqlTransaction = Nothing) As ProductModel
            Const sql As String = "
                SELECT
                    p.product_id, p.sku_code, p.barcode_ean, p.product_name,
                    p.category_id, p.unit, p.selling_price, p.default_purchase_price, p.min_shelf_life_days,
                    p.min_display_stock, p.min_backroom_stock, p.is_active,
                    p.carton_barcode_ean, p.pcs_per_carton, p.carton_selling_price,
                    c.category_code, c.category_name
                FROM ms_products p
                INNER JOIN ms_categories c ON p.category_id = c.category_id
                WHERE p.is_active = 1
                  AND (p.barcode_ean = @Code OR p.sku_code = @Code OR p.carton_barcode_ean = @Code);"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@Code", SqlDbType.NVarChar, 50).Value = code
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        If reader.Read() Then
                            Return MapProduct(reader)
                        End If
                    End Using
                End Using
                Return Nothing
            End Function)
        End Function

        Public Function ExistsSkuOrBarcode(skuCode As String, barcodeEan As String, Optional excludeProductId As Integer = 0, Optional tx As SqlTransaction = Nothing) As Boolean
            Const sql As String = "
                SELECT COUNT(1)
                FROM ms_products
                WHERE product_id <> @ExcludeId
                  AND (sku_code = @SkuCode OR barcode_ean = @BarcodeEan);"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@ExcludeId", SqlDbType.Int).Value = excludeProductId
                    cmd.Parameters.Add("@SkuCode", SqlDbType.NVarChar, 30).Value = skuCode
                    cmd.Parameters.Add("@BarcodeEan", SqlDbType.NVarChar, 30).Value = barcodeEan
                    Return Convert.ToInt32(cmd.ExecuteScalar()) > 0
                End Using
            End Function)
        End Function

        Public Function InsertProduct(product As ProductModel, tx As SqlTransaction) As Integer
            If product Is Nothing Then Throw New ArgumentNullException(NameOf(product))
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx))

            Const sql As String = "
                INSERT INTO ms_products (
                    sku_code, barcode_ean, product_name, category_id, unit,
                    selling_price, default_purchase_price, min_shelf_life_days, min_display_stock, min_backroom_stock, is_active,
                    carton_barcode_ean, pcs_per_carton, carton_selling_price
                )
                VALUES (
                    @SkuCode, @BarcodeEan, @ProductName, @CategoryId, @Unit,
                    @SellingPrice, @DefaultPurchasePrice, @MinShelfLifeDays, @MinDisplayStock, @MinBackroomStock, @IsActive,
                    @CartonBarcodeEan, @PcsPerCarton, @CartonSellingPrice
                );
                SELECT CAST(SCOPE_IDENTITY() AS INT);"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@SkuCode", SqlDbType.NVarChar, 30).Value = product.SkuCode
                    cmd.Parameters.Add("@BarcodeEan", SqlDbType.NVarChar, 30).Value = product.BarcodeEan
                    cmd.Parameters.Add("@ProductName", SqlDbType.NVarChar, 150).Value = product.ProductName
                    cmd.Parameters.Add("@CategoryId", SqlDbType.Int).Value = product.CategoryId
                    cmd.Parameters.Add("@Unit", SqlDbType.NVarChar, 20).Value = product.Unit
                    cmd.Parameters.Add("@SellingPrice", SqlDbType.Decimal).Value = product.SellingPrice
                    cmd.Parameters.Add("@DefaultPurchasePrice", SqlDbType.Decimal).Value = Math.Max(0D, product.DefaultPurchasePrice)
                    cmd.Parameters.Add("@MinShelfLifeDays", SqlDbType.Int).Value = product.MinShelfLifeDays
                    cmd.Parameters.Add("@MinDisplayStock", SqlDbType.Int).Value = product.MinDisplayStock
                    cmd.Parameters.Add("@MinBackroomStock", SqlDbType.Int).Value = product.MinBackroomStock
                    cmd.Parameters.Add("@IsActive", SqlDbType.Bit).Value = product.IsActive
                    cmd.Parameters.Add("@CartonBarcodeEan", SqlDbType.NVarChar, 50).Value = SqlHelper.ToDbString(product.CartonBarcodeEan, True)
                    cmd.Parameters.Add("@PcsPerCarton", SqlDbType.Int).Value = Math.Max(1, product.PcsPerCarton)
                    cmd.Parameters.Add("@CartonSellingPrice", SqlDbType.Decimal).Value = If(product.CartonSellingPrice.HasValue AndAlso product.CartonSellingPrice.Value > 0D, CObj(product.CartonSellingPrice.Value), DBNull.Value)
                    Return Convert.ToInt32(cmd.ExecuteScalar())
                End Using
            End Function)
        End Function

        Public Function UpdateProduct(product As ProductModel, tx As SqlTransaction) As Boolean
            If product Is Nothing Then Throw New ArgumentNullException(NameOf(product))
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx))

            Const sql As String = "
                UPDATE ms_products
                SET sku_code = @SkuCode,
                    barcode_ean = @BarcodeEan,
                    product_name = @ProductName,
                    category_id = @CategoryId,
                    unit = @Unit,
                    selling_price = @SellingPrice,
                    default_purchase_price = @DefaultPurchasePrice,
                    min_shelf_life_days = @MinShelfLifeDays,
                    min_display_stock = @MinDisplayStock,
                    min_backroom_stock = @MinBackroomStock,
                    is_active = @IsActive,
                    carton_barcode_ean = @CartonBarcodeEan,
                    pcs_per_carton = @PcsPerCarton,
                    carton_selling_price = @CartonSellingPrice
                WHERE product_id = @ProductId;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@SkuCode", SqlDbType.NVarChar, 30).Value = product.SkuCode
                    cmd.Parameters.Add("@BarcodeEan", SqlDbType.NVarChar, 30).Value = product.BarcodeEan
                    cmd.Parameters.Add("@ProductName", SqlDbType.NVarChar, 150).Value = product.ProductName
                    cmd.Parameters.Add("@CategoryId", SqlDbType.Int).Value = product.CategoryId
                    cmd.Parameters.Add("@Unit", SqlDbType.NVarChar, 20).Value = product.Unit
                    cmd.Parameters.Add("@SellingPrice", SqlDbType.Decimal).Value = product.SellingPrice
                    cmd.Parameters.Add("@DefaultPurchasePrice", SqlDbType.Decimal).Value = Math.Max(0D, product.DefaultPurchasePrice)
                    cmd.Parameters.Add("@MinShelfLifeDays", SqlDbType.Int).Value = product.MinShelfLifeDays
                    cmd.Parameters.Add("@MinDisplayStock", SqlDbType.Int).Value = product.MinDisplayStock
                    cmd.Parameters.Add("@MinBackroomStock", SqlDbType.Int).Value = product.MinBackroomStock
                    cmd.Parameters.Add("@IsActive", SqlDbType.Bit).Value = product.IsActive
                    cmd.Parameters.Add("@CartonBarcodeEan", SqlDbType.NVarChar, 50).Value = SqlHelper.ToDbString(product.CartonBarcodeEan, True)
                    cmd.Parameters.Add("@PcsPerCarton", SqlDbType.Int).Value = Math.Max(1, product.PcsPerCarton)
                    cmd.Parameters.Add("@CartonSellingPrice", SqlDbType.Decimal).Value = If(product.CartonSellingPrice.HasValue AndAlso product.CartonSellingPrice.Value > 0D, CObj(product.CartonSellingPrice.Value), DBNull.Value)
                    cmd.Parameters.Add("@ProductId", SqlDbType.Int).Value = product.ProductId
                    Return cmd.ExecuteNonQuery() = 1
                End Using
            End Function)
        End Function

        Public Function SetProductActive(productId As Integer, isActive As Boolean, tx As SqlTransaction) As Boolean
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx))
            Const sql As String = "UPDATE ms_products SET is_active = @IsActive WHERE product_id = @ProductId;"
            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@IsActive", SqlDbType.Bit).Value = isActive
                    cmd.Parameters.Add("@ProductId", SqlDbType.Int).Value = productId
                    Return cmd.ExecuteNonQuery() = 1
                End Using
            End Function)
        End Function

        Public Function GetSupplierSummaries(Optional tx As SqlTransaction = Nothing) As List(Of SupplierSummaryModel)
            Const sql As String = "
                SELECT
                    s.supplier_id, s.supplier_code, s.supplier_name, s.phone, s.address, s.is_active,
                    ISNULL(SUM(CASE WHEN gri.receipt_status = 'ACCEPTED' THEN 1 ELSE 0 END), 0) AS accepted_batches,
                    ISNULL(SUM(CASE WHEN gri.receipt_status = 'REJECTED_SHELF_LIFE' THEN 1 ELSE 0 END), 0) AS rejected_batches
                FROM ms_suppliers s
                LEFT JOIN tr_goods_receipts gr ON s.supplier_id = gr.supplier_id
                LEFT JOIN tr_goods_receipt_items gri ON gr.receipt_id = gri.receipt_id
                GROUP BY s.supplier_id, s.supplier_code, s.supplier_name, s.phone, s.address, s.is_active
                ORDER BY s.supplier_name ASC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of SupplierSummaryModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(New SupplierSummaryModel With {
                                .SupplierId = SqlHelper.GetInt32(reader, "supplier_id"),
                                .SupplierCode = SqlHelper.GetString(reader, "supplier_code"),
                                .SupplierName = SqlHelper.GetString(reader, "supplier_name"),
                                .Phone = SqlHelper.GetString(reader, "phone"),
                                .Address = SqlHelper.GetString(reader, "address"),
                                .IsActive = SqlHelper.GetBoolean(reader, "is_active"),
                                .AcceptedBatches = SqlHelper.GetInt32(reader, "accepted_batches"),
                                .RejectedBatches = SqlHelper.GetInt32(reader, "rejected_batches")
                            })
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function ExistsSupplierCode(supplierCode As String, Optional excludeSupplierId As Integer = 0, Optional tx As SqlTransaction = Nothing) As Boolean
            Const sql As String = "SELECT COUNT(1) FROM ms_suppliers WHERE supplier_code = @Code AND supplier_id <> @ExcludeId;"
            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@Code", SqlDbType.NVarChar, 30).Value = supplierCode
                    cmd.Parameters.Add("@ExcludeId", SqlDbType.Int).Value = excludeSupplierId
                    Return Convert.ToInt32(cmd.ExecuteScalar()) > 0
                End Using
            End Function)
        End Function

        Public Function InsertSupplier(sup As SupplierModel, tx As SqlTransaction) As Integer
            If sup Is Nothing Then Throw New ArgumentNullException(NameOf(sup))
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx))

            Const sql As String = "
                INSERT INTO ms_suppliers (supplier_code, supplier_name, phone, address, is_active)
                VALUES (@Code, @Name, @Phone, @Address, @IsActive);
                SELECT CAST(SCOPE_IDENTITY() AS INT);"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@Code", SqlDbType.NVarChar, 30).Value = sup.SupplierCode
                    cmd.Parameters.Add("@Name", SqlDbType.NVarChar, 120).Value = sup.SupplierName
                    cmd.Parameters.Add("@Phone", SqlDbType.NVarChar, 30).Value = SqlHelper.ToDbString(sup.Phone, True)
                    cmd.Parameters.Add("@Address", SqlDbType.NVarChar, 255).Value = SqlHelper.ToDbString(sup.Address, True)
                    cmd.Parameters.Add("@IsActive", SqlDbType.Bit).Value = sup.IsActive
                    Return Convert.ToInt32(cmd.ExecuteScalar())
                End Using
            End Function)
        End Function

        Public Function UpdateSupplier(sup As SupplierModel, tx As SqlTransaction) As Boolean
            If sup Is Nothing Then Throw New ArgumentNullException(NameOf(sup))
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx))

            Const sql As String = "
                UPDATE ms_suppliers
                SET supplier_code = @Code,
                    supplier_name = @Name,
                    phone = @Phone,
                    address = @Address,
                    is_active = @IsActive
                WHERE supplier_id = @SupplierId;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@Code", SqlDbType.NVarChar, 30).Value = sup.SupplierCode
                    cmd.Parameters.Add("@Name", SqlDbType.NVarChar, 120).Value = sup.SupplierName
                    cmd.Parameters.Add("@Phone", SqlDbType.NVarChar, 30).Value = SqlHelper.ToDbString(sup.Phone, True)
                    cmd.Parameters.Add("@Address", SqlDbType.NVarChar, 255).Value = SqlHelper.ToDbString(sup.Address, True)
                    cmd.Parameters.Add("@IsActive", SqlDbType.Bit).Value = sup.IsActive
                    cmd.Parameters.Add("@SupplierId", SqlDbType.Int).Value = sup.SupplierId
                    Return cmd.ExecuteNonQuery() = 1
                End Using
            End Function)
        End Function

        Public Function SetSupplierActive(supplierId As Integer, isActive As Boolean, tx As SqlTransaction) As Boolean
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx))
            Const sql As String = "UPDATE ms_suppliers SET is_active = @IsActive WHERE supplier_id = @SupplierId;"
            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@IsActive", SqlDbType.Bit).Value = isActive
                    cmd.Parameters.Add("@SupplierId", SqlDbType.Int).Value = supplierId
                    Return cmd.ExecuteNonQuery() = 1
                End Using
            End Function)
        End Function

        Public Function GetLocationSummaries(Optional tx As SqlTransaction = Nothing) As List(Of LocationSummaryModel)
            Const sql As String = "
                SELECT
                    l.location_id, l.location_code, l.location_name, l.location_type,
                    ISNULL(SUM(CASE WHEN b.qty_on_hand > 0 AND b.batch_status = 'ACTIVE' THEN 1 ELSE 0 END), 0) AS active_batch_count,
                    ISNULL(SUM(CASE WHEN b.qty_on_hand > 0 AND b.batch_status = 'ACTIVE' THEN b.qty_on_hand ELSE 0 END), 0) AS active_total_units
                FROM ms_locations l
                LEFT JOIN tr_inventory_batches b ON l.location_id = b.location_id
                GROUP BY l.location_id, l.location_code, l.location_name, l.location_type
                ORDER BY l.location_type ASC, l.location_code ASC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of LocationSummaryModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(New LocationSummaryModel With {
                                .LocationId = SqlHelper.GetInt32(reader, "location_id"),
                                .LocationCode = SqlHelper.GetString(reader, "location_code"),
                                .LocationName = SqlHelper.GetString(reader, "location_name"),
                                .LocationType = SqlHelper.GetString(reader, "location_type"),
                                .ActiveBatchCount = SqlHelper.GetInt32(reader, "active_batch_count"),
                                .ActiveTotalUnits = SqlHelper.GetInt32(reader, "active_total_units")
                            })
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function ExistsLocationCode(locationCode As String, Optional excludeLocationId As Integer = 0, Optional tx As SqlTransaction = Nothing) As Boolean
            Const sql As String = "SELECT COUNT(1) FROM ms_locations WHERE location_code = @Code AND location_id <> @ExcludeId;"
            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@Code", SqlDbType.NVarChar, 30).Value = locationCode
                    cmd.Parameters.Add("@ExcludeId", SqlDbType.Int).Value = excludeLocationId
                    Return Convert.ToInt32(cmd.ExecuteScalar()) > 0
                End Using
            End Function)
        End Function

        Public Function InsertLocation(loc As LocationModel, tx As SqlTransaction) As Integer
            If loc Is Nothing Then Throw New ArgumentNullException(NameOf(loc))
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx))

            Const sql As String = "
                INSERT INTO ms_locations (location_code, location_name, location_type)
                VALUES (@Code, @Name, @Type);
                SELECT CAST(SCOPE_IDENTITY() AS INT);"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@Code", SqlDbType.NVarChar, 30).Value = loc.LocationCode
                    cmd.Parameters.Add("@Name", SqlDbType.NVarChar, 100).Value = loc.LocationName
                    cmd.Parameters.Add("@Type", SqlDbType.NVarChar, 20).Value = loc.LocationType
                    Return Convert.ToInt32(cmd.ExecuteScalar())
                End Using
            End Function)
        End Function

        Public Function UpdateLocation(loc As LocationModel, tx As SqlTransaction) As Boolean
            If loc Is Nothing Then Throw New ArgumentNullException(NameOf(loc))
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx))

            Const sql As String = "
                UPDATE ms_locations
                SET location_code = @Code,
                    location_name = @Name,
                    location_type = @Type
                WHERE location_id = @LocationId;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@Code", SqlDbType.NVarChar, 30).Value = loc.LocationCode
                    cmd.Parameters.Add("@Name", SqlDbType.NVarChar, 100).Value = loc.LocationName
                    cmd.Parameters.Add("@Type", SqlDbType.NVarChar, 20).Value = loc.LocationType
                    cmd.Parameters.Add("@LocationId", SqlDbType.Int).Value = loc.LocationId
                    Return cmd.ExecuteNonQuery() = 1
                End Using
            End Function)
        End Function

        Public Function UpdateDefaultPurchasePrice(productId As Integer, defaultPurchasePrice As Decimal, tx As SqlTransaction) As Boolean
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx))
            Const sql As String = "UPDATE ms_products SET default_purchase_price = @Price WHERE product_id = @ProductId;"
            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@Price", SqlDbType.Decimal).Value = Math.Max(0D, defaultPurchasePrice)
                    cmd.Parameters.Add("@ProductId", SqlDbType.Int).Value = productId
                    Return cmd.ExecuteNonQuery() = 1
                End Using
            End Function)
        End Function

        Private Shared Function MapProduct(reader As SqlDataReader) As ProductModel
            Dim ordCartonPrice As Integer = reader.GetOrdinal("carton_selling_price")
            Dim cartonPrice As Decimal? = If(reader.IsDBNull(ordCartonPrice), CType(Nothing, Decimal?), reader.GetDecimal(ordCartonPrice))
            Dim pcsPerCarton As Integer = Math.Max(1, SqlHelper.GetInt32(reader, "pcs_per_carton"))

            Return New ProductModel With {
                .ProductId = SqlHelper.GetInt32(reader, "product_id"),
                .SkuCode = SqlHelper.GetString(reader, "sku_code"),
                .BarcodeEan = SqlHelper.GetString(reader, "barcode_ean"),
                .ProductName = SqlHelper.GetString(reader, "product_name"),
                .CategoryId = SqlHelper.GetInt32(reader, "category_id"),
                .Unit = SqlHelper.GetString(reader, "unit"),
                .SellingPrice = SqlHelper.GetDecimal(reader, "selling_price"),
                .DefaultPurchasePrice = SqlHelper.GetDecimal(reader, "default_purchase_price"),
                .MinShelfLifeDays = SqlHelper.GetInt32(reader, "min_shelf_life_days"),
                .MinDisplayStock = SqlHelper.GetInt32(reader, "min_display_stock"),
                .MinBackroomStock = SqlHelper.GetInt32(reader, "min_backroom_stock"),
                .IsActive = SqlHelper.GetBoolean(reader, "is_active"),
                .CartonBarcodeEan = SqlHelper.GetString(reader, "carton_barcode_ean"),
                .PcsPerCarton = pcsPerCarton,
                .CartonSellingPrice = cartonPrice,
                .CategoryCode = SqlHelper.GetString(reader, "category_code"),
                .CategoryName = SqlHelper.GetString(reader, "category_name")
            }
        End Function
    End Class
End Namespace

