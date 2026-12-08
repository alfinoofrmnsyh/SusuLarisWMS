Option Strict On
Option Explicit On

Imports SusuLarisWMS.Config
Imports SusuLarisWMS.DataAccess
Imports SusuLarisWMS.Models

Namespace Services
    ''' <summary>
    ''' Admin-only master data management (MST01 Products, MST02 Suppliers, MST03 Locations) and User/RBAC administration (SYS01).
    ''' </summary>
    Public Class MasterAdminService
        Private ReadOnly _masterRepo As MasterDataRepository
        Private ReadOnly _userRepo As UserRepository
        Private ReadOnly _auditRepo As AuditTrailRepository

        Public Sub New()
            _masterRepo = New MasterDataRepository()
            _userRepo = New UserRepository()
            _auditRepo = New AuditTrailRepository()
        End Sub

        Public Function GetAllCategories() As List(Of CategoryModel)
            Return _masterRepo.GetAllCategories()
        End Function

        Public Function GetAllProducts(Optional activeOnly As Boolean = False) As List(Of ProductModel)
            Return _masterRepo.GetAllProducts(activeOnly)
        End Function

        Public Function SaveProduct(model As ProductModel) As ServiceResult(Of ProductModel)
            If Not AppSession.IsAdmin() Then
                Return Fail(Of ProductModel)("Akses ditolak: Hanya ADMIN yang dapat mengubah master produk.")
            End If
            If model Is Nothing Then Return Fail(Of ProductModel)("Data produk tidak valid.")

            Dim sku As String = If(model.SkuCode, String.Empty).Trim().ToUpperInvariant()
            Dim ean As String = If(model.BarcodeEan, String.Empty).Trim()
            Dim name As String = If(model.ProductName, String.Empty).Trim()
            Dim unit As String = If(model.Unit, String.Empty).Trim()

            If String.IsNullOrWhiteSpace(sku) OrElse String.IsNullOrWhiteSpace(ean) OrElse String.IsNullOrWhiteSpace(name) Then
                Return Fail(Of ProductModel)("Kode SKU, Barcode EAN, dan Nama Produk wajib diisi.")
            End If
            If model.CategoryId <= 0 Then Return Fail(Of ProductModel)("Pilih kategori produk terlebih dahulu.")
            If String.IsNullOrWhiteSpace(unit) Then Return Fail(Of ProductModel)("Satuan unit wajib diisi (contoh: pcs, btl, kotak).")
            If model.SellingPrice <= 0D Then Return Fail(Of ProductModel)("Harga jual harus lebih besar dari Rp 0.")
            If model.DefaultPurchasePrice < 0D Then Return Fail(Of ProductModel)("Harga beli tidak boleh negatif.")
            If model.MinShelfLifeDays < 0 OrElse model.MinDisplayStock < 0 OrElse model.MinBackroomStock < 0 Then
                Return Fail(Of ProductModel)("Parameter shelf-life dan minimum stok tidak boleh negatif.")
            End If
            If model.PcsPerCarton < 1 Then
                Return Fail(Of ProductModel)("Isi per Dus (pcs_per_carton) minimal harus 1.")
            End If
            If model.CartonSellingPrice.HasValue AndAlso model.CartonSellingPrice.Value < 0D Then
                Return Fail(Of ProductModel)("Harga jual per Dus tidak boleh negatif.")
            End If

            model.SkuCode = sku
            model.BarcodeEan = ean
            model.ProductName = name
            model.Unit = unit
            model.CartonBarcodeEan = If(model.CartonBarcodeEan, String.Empty).Trim()

            Return TransactionRunner.Execute(Of ProductModel)(Function(conn, tx)
                If _masterRepo.ExistsSkuOrBarcode(sku, ean, model.ProductId, tx) Then
                    Return Fail(Of ProductModel)($"Kode SKU '{sku}' atau Barcode '{ean}' sudah digunakan oleh produk lain.")
                End If

                Dim isNew As Boolean = model.ProductId <= 0
                Dim beforeDesc As String = If(isNew, "(NEW)", $"ProductId={model.ProductId}")
                If Not isNew Then
                    Dim oldProd As ProductModel = _masterRepo.GetProductById(model.ProductId, tx)
                    If oldProd Is Nothing Then Return Fail(Of ProductModel)("Produk tidak ditemukan.")
                    beforeDesc = $"SKU={oldProd.SkuCode} | Name={oldProd.ProductName} | Price={oldProd.SellingPrice:N0} | Cost={oldProd.DefaultPurchasePrice:N0} | MinShelf={oldProd.MinShelfLifeDays}d"
                    _masterRepo.UpdateProduct(model, tx)
                Else
                    model.IsActive = True
                    model.ProductId = _masterRepo.InsertProduct(model, tx)
                End If

                _auditRepo.InsertAudit(New AuditTrailModel With {
                    .TableName = "ms_products",
                    .RecordId = model.ProductId.ToString(),
                    .ActionType = "MASTER_DATA_UPDATED",
                    .OldValue = beforeDesc,
                    .NewValue = $"SKU={model.SkuCode} | Name={model.ProductName} | Price={model.SellingPrice:N0} | Cost={model.DefaultPurchasePrice:N0} | MinShelf={model.MinShelfLifeDays}d | Active={model.IsActive}",
                    .UserId = AppSession.CurrentUserId,
                    .WorkstationName = AppSession.WorkstationName,
                    .CreatedAt = DateTime.Now
                }, tx)

                Dim saved As ProductModel = _masterRepo.GetProductById(model.ProductId, tx)
                Return New ServiceResult(Of ProductModel) With {
                    .Success = True,
                    .Message = If(isNew, $"Produk baru '{model.SkuCode} - {model.ProductName}' berhasil ditambahkan.", $"Perubahan produk '{model.SkuCode}' berhasil disimpan."),
                    .Data = saved
                }
            End Function)
        End Function

        Public Function ToggleProductActive(productId As Integer, isActive As Boolean) As ServiceResult(Of Boolean)
            If Not AppSession.IsAdmin() Then Return Fail(Of Boolean)("Akses ditolak: Hanya ADMIN yang dapat mengubah status produk.")

            Return TransactionRunner.Execute(Of Boolean)(Function(conn, tx)
                Dim existing As ProductModel = _masterRepo.GetProductById(productId, tx)
                If existing Is Nothing Then Return Fail(Of Boolean)("Produk tidak ditemukan.")

                _masterRepo.SetProductActive(productId, isActive, tx)
                _auditRepo.InsertAudit(New AuditTrailModel With {
                    .TableName = "ms_products",
                    .RecordId = productId.ToString(),
                    .ActionType = "MASTER_DATA_UPDATED",
                    .OldValue = $"SKU={existing.SkuCode} | IsActive={existing.IsActive}",
                    .NewValue = $"SKU={existing.SkuCode} | IsActive={isActive}",
                    .UserId = AppSession.CurrentUserId,
                    .WorkstationName = AppSession.WorkstationName,
                    .CreatedAt = DateTime.Now
                }, tx)

                Return New ServiceResult(Of Boolean) With {
                    .Success = True,
                    .Message = $"Status produk '{existing.SkuCode}' diubah menjadi {If(isActive, "AKTIF", "NONAKTIF")}.",
                    .Data = True
                }
            End Function)
        End Function

        Public Function GetSupplierSummaries() As List(Of SupplierSummaryModel)
            Return _masterRepo.GetSupplierSummaries()
        End Function

        Public Function SaveSupplier(model As SupplierModel) As ServiceResult(Of SupplierModel)
            If Not AppSession.IsAdmin() Then
                Return Fail(Of SupplierModel)("Akses ditolak: Hanya ADMIN yang dapat mengelola master supplier.")
            End If
            If model Is Nothing Then Return Fail(Of SupplierModel)("Data supplier tidak valid.")

            model.SupplierCode = If(model.SupplierCode, String.Empty).Trim().ToUpperInvariant()
            model.SupplierName = If(model.SupplierName, String.Empty).Trim()
            model.Phone = If(model.Phone, String.Empty).Trim()
            model.Address = If(model.Address, String.Empty).Trim()

            If String.IsNullOrWhiteSpace(model.SupplierCode) OrElse String.IsNullOrWhiteSpace(model.SupplierName) Then
                Return Fail(Of SupplierModel)("Kode Supplier dan Nama Supplier wajib diisi.")
            End If

            Return TransactionRunner.Execute(Of SupplierModel)(Function(conn, tx)
                If _masterRepo.ExistsSupplierCode(model.SupplierCode, model.SupplierId, tx) Then
                    Return Fail(Of SupplierModel)($"Kode supplier '{model.SupplierCode}' sudah terdaftar.")
                End If

                Dim isNew As Boolean = model.SupplierId <= 0
                If isNew Then
                    model.IsActive = True
                    model.SupplierId = _masterRepo.InsertSupplier(model, tx)
                Else
                    _masterRepo.UpdateSupplier(model, tx)
                End If

                _auditRepo.InsertAudit(New AuditTrailModel With {
                    .TableName = "ms_suppliers",
                    .RecordId = model.SupplierId.ToString(),
                    .ActionType = "MASTER_DATA_UPDATED",
                    .OldValue = If(isNew, "(NEW)", $"SupplierId={model.SupplierId}"),
                    .NewValue = $"Code={model.SupplierCode} | Name={model.SupplierName} | Active={model.IsActive}",
                    .UserId = AppSession.CurrentUserId,
                    .WorkstationName = AppSession.WorkstationName,
                    .CreatedAt = DateTime.Now
                }, tx)

                Return New ServiceResult(Of SupplierModel) With {
                    .Success = True,
                    .Message = If(isNew, $"Supplier '{model.SupplierName}' berhasil ditambahkan.", $"Supplier '{model.SupplierName}' berhasil diperbarui."),
                    .Data = model
                }
            End Function)
        End Function

        Public Function ToggleSupplierActive(supplierId As Integer, isActive As Boolean) As ServiceResult(Of Boolean)
            If Not AppSession.IsAdmin() Then Return Fail(Of Boolean)("Akses ditolak: Hanya ADMIN yang dapat mengubah status supplier.")

            Return TransactionRunner.Execute(Of Boolean)(Function(conn, tx)
                _masterRepo.SetSupplierActive(supplierId, isActive, tx)
                _auditRepo.InsertAudit(New AuditTrailModel With {
                    .TableName = "ms_suppliers",
                    .RecordId = supplierId.ToString(),
                    .ActionType = "MASTER_DATA_UPDATED",
                    .OldValue = $"SupplierId={supplierId}",
                    .NewValue = $"IsActive={isActive}",
                    .UserId = AppSession.CurrentUserId,
                    .WorkstationName = AppSession.WorkstationName,
                    .CreatedAt = DateTime.Now
                }, tx)

                Return New ServiceResult(Of Boolean) With {
                    .Success = True,
                    .Message = $"Status supplier berhasil diubah menjadi {If(isActive, "AKTIF", "NONAKTIF")}.",
                    .Data = True
                }
            End Function)
        End Function

        Public Function GetLocationSummaries() As List(Of LocationSummaryModel)
            Return _masterRepo.GetLocationSummaries()
        End Function

        Public Function SaveLocation(model As LocationModel) As ServiceResult(Of LocationModel)
            If Not AppSession.IsAdmin() Then
                Return Fail(Of LocationModel)("Akses ditolak: Hanya ADMIN yang dapat mengelola lokasi rak & gudang.")
            End If
            If model Is Nothing Then Return Fail(Of LocationModel)("Data lokasi tidak valid.")

            model.LocationCode = If(model.LocationCode, String.Empty).Trim().ToUpperInvariant()
            model.LocationName = If(model.LocationName, String.Empty).Trim()
            model.LocationType = If(model.LocationType, String.Empty).Trim().ToUpperInvariant()

            If String.IsNullOrWhiteSpace(model.LocationCode) OrElse String.IsNullOrWhiteSpace(model.LocationName) Then
                Return Fail(Of LocationModel)("Kode Lokasi dan Nama Lokasi wajib diisi.")
            End If
            If model.LocationType <> "BACKROOM" AndAlso model.LocationType <> "DISPLAY_SHELF" Then
                Return Fail(Of LocationModel)("Tipe lokasi harus BACKROOM atau DISPLAY_SHELF.")
            End If

            Return TransactionRunner.Execute(Of LocationModel)(Function(conn, tx)
                If _masterRepo.ExistsLocationCode(model.LocationCode, model.LocationId, tx) Then
                    Return Fail(Of LocationModel)($"Kode lokasi '{model.LocationCode}' sudah ada.")
                End If

                Dim isNew As Boolean = model.LocationId <= 0
                If isNew Then
                    model.LocationId = _masterRepo.InsertLocation(model, tx)
                Else
                    _masterRepo.UpdateLocation(model, tx)
                End If

                _auditRepo.InsertAudit(New AuditTrailModel With {
                    .TableName = "ms_locations",
                    .RecordId = model.LocationId.ToString(),
                    .ActionType = "MASTER_DATA_UPDATED",
                    .OldValue = If(isNew, "(NEW)", $"LocationId={model.LocationId}"),
                    .NewValue = $"Code={model.LocationCode} | Name={model.LocationName} | Type={model.LocationType}",
                    .UserId = AppSession.CurrentUserId,
                    .WorkstationName = AppSession.WorkstationName,
                    .CreatedAt = DateTime.Now
                }, tx)

                Return New ServiceResult(Of LocationModel) With {
                    .Success = True,
                    .Message = If(isNew, $"Lokasi '{model.LocationCode}' berhasil ditambahkan.", $"Lokasi '{model.LocationCode}' berhasil diperbarui."),
                    .Data = model
                }
            End Function)
        End Function

        Public Function GetAllUsers() As List(Of UserModel)
            Return _userRepo.GetAllUsers()
        End Function

        Public Function SaveUser(model As UserModel, rawPassword As String) As ServiceResult(Of UserModel)
            If Not AppSession.IsAdmin() Then
                Return Fail(Of UserModel)("Akses ditolak: Hanya ADMIN yang dapat mengelola pengguna & hak akses.")
            End If
            If model Is Nothing Then Return Fail(Of UserModel)("Data user tidak valid.")

            model.Username = If(model.Username, String.Empty).Trim().ToLowerInvariant()
            model.FullName = If(model.FullName, String.Empty).Trim()
            model.Role = If(model.Role, String.Empty).Trim().ToUpperInvariant()

            If String.IsNullOrWhiteSpace(model.Username) OrElse String.IsNullOrWhiteSpace(model.FullName) Then
                Return Fail(Of UserModel)("Username dan Nama Lengkap wajib diisi.")
            End If
            If model.Role <> "ADMIN" AndAlso model.Role <> "WAREHOUSE_STAFF" AndAlso model.Role <> "CASHIER" Then
                Return Fail(Of UserModel)("Role harus ADMIN, WAREHOUSE_STAFF, atau CASHIER.")
            End If

            Dim isNew As Boolean = model.UserId <= 0
            Dim cleanPwd As String = If(rawPassword, String.Empty)

            If isNew AndAlso cleanPwd.Length < 4 Then
                Return Fail(Of UserModel)("Password minimal 4 karakter untuk user baru.")
            End If
            If Not isNew AndAlso Not String.IsNullOrWhiteSpace(cleanPwd) AndAlso cleanPwd.Length < 4 Then
                Return Fail(Of UserModel)("Password baru minimal 4 karakter.")
            End If

            If Not isNew AndAlso model.UserId = AppSession.CurrentUserId Then
                If Not model.IsActive Then
                    Return Fail(Of UserModel)("Proteksi Sistem: Anda tidak dapat menonaktifkan akun ADMIN yang sedang login.")
                End If
                If model.Role <> "ADMIN" Then
                    Return Fail(Of UserModel)("Proteksi Sistem: Anda tidak dapat menurunkan role akun Anda sendiri dari ADMIN.")
                End If
            End If

            Return TransactionRunner.Execute(Of UserModel)(Function(conn, tx)
                If _userRepo.ExistsUsername(model.Username, model.UserId, tx) Then
                    Return Fail(Of UserModel)($"Username '{model.Username}' sudah digunakan.")
                End If

                Dim beforeDesc As String = If(isNew, "(NEW)", $"UserId={model.UserId}")
                If isNew Then
                    model.IsActive = True
                    model.PasswordHash = AuthService.ComputeSha256Hex(cleanPwd)
                    model.UserId = _userRepo.InsertUser(model, tx)
                Else
                    Dim oldUser As UserModel = _userRepo.GetById(model.UserId)
                    If oldUser Is Nothing Then Return Fail(Of UserModel)("User tidak ditemukan.")
                    beforeDesc = $"User={oldUser.Username} | Name={oldUser.FullName} | Role={oldUser.Role} | Active={oldUser.IsActive}"
                    _userRepo.UpdateUser(model, tx)
                    If Not String.IsNullOrWhiteSpace(cleanPwd) Then
                        _userRepo.UpdatePasswordHash(model.UserId, AuthService.ComputeSha256Hex(cleanPwd), tx)
                    End If
                End If

                _auditRepo.InsertAudit(New AuditTrailModel With {
                    .TableName = "ms_users",
                    .RecordId = model.UserId.ToString(),
                    .ActionType = "USER_MANAGEMENT",
                    .OldValue = beforeDesc,
                    .NewValue = $"User={model.Username} | Name={model.FullName} | Role={model.Role} | Active={model.IsActive}{If(Not String.IsNullOrWhiteSpace(cleanPwd), " | PwdReset=Yes", "")}",
                    .UserId = AppSession.CurrentUserId,
                    .WorkstationName = AppSession.WorkstationName,
                    .CreatedAt = DateTime.Now
                }, tx)

                Dim saved As UserModel = _userRepo.GetById(model.UserId)
                Return New ServiceResult(Of UserModel) With {
                    .Success = True,
                    .Message = If(isNew, $"User '{model.Username}' ({model.Role}) berhasil dibuat.", $"Data user '{model.Username}' berhasil diperbarui."),
                    .Data = saved
                }
            End Function)
        End Function

        Public Function ResetUserPassword(userId As Integer, newRawPassword As String) As ServiceResult(Of Boolean)
            If Not AppSession.IsAdmin() Then
                Return Fail(Of Boolean)("Akses ditolak: Hanya ADMIN yang dapat mereset password pengguna.")
            End If
            If String.IsNullOrWhiteSpace(newRawPassword) OrElse newRawPassword.Length < 4 Then
                Return Fail(Of Boolean)("Password baru minimal 4 karakter.")
            End If

            Return TransactionRunner.Execute(Of Boolean)(Function(conn, tx)
                Dim targetUser As UserModel = _userRepo.GetById(userId)
                If targetUser Is Nothing Then Return Fail(Of Boolean)("User tidak ditemukan.")

                Dim newHash As String = AuthService.ComputeSha256Hex(newRawPassword)
                _userRepo.UpdatePasswordHash(userId, newHash, tx)

                _auditRepo.InsertAudit(New AuditTrailModel With {
                    .TableName = "ms_users",
                    .RecordId = userId.ToString(),
                    .ActionType = "USER_MANAGEMENT",
                    .OldValue = $"User={targetUser.Username} | Action=ResetPassword",
                    .NewValue = $"User={targetUser.Username} | PasswordHashUpdated=True",
                    .UserId = AppSession.CurrentUserId,
                    .WorkstationName = AppSession.WorkstationName,
                    .CreatedAt = DateTime.Now
                }, tx)

                Return New ServiceResult(Of Boolean) With {
                    .Success = True,
                    .Message = $"Password untuk user '{targetUser.Username}' berhasil direset.",
                    .Data = True
                }
            End Function)
        End Function

        Private Shared Function Fail(Of T)(message As String) As ServiceResult(Of T)
            Return New ServiceResult(Of T) With {.Success = False, .Message = message}
        End Function
    End Class
End Namespace
