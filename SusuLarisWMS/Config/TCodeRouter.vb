Option Strict On
Option Explicit On

Namespace Config
    Public Class TCodeDefinition
        Public Property Code As String = String.Empty
        Public Property Title As String = String.Empty
        Public Property ViewKey As String = String.Empty
        Public Property SubTabIndex As Integer = 0
        Public Property SubFilter As String = String.Empty
        Public Property OpenAdjustment As Boolean = False
        Public Property AllowedRoles As String() = Array.Empty(Of String)()
    End Class

    Public Class TCodeResolutionResult
        Public Property Success As Boolean
        Public Property IsAccessDenied As Boolean
        Public Property Message As String = String.Empty
        Public Property Definition As TCodeDefinition
    End Class

    ''' <summary>
    ''' SAP-style enterprise T-Code registry and RBAC router for SusuLarisWMS.
    ''' </summary>
    Public NotInheritable Class TCodeRouter
        Private Sub New()
        End Sub

        Private Shared ReadOnly _definitions As New Dictionary(Of String, TCodeDefinition)(StringComparer.OrdinalIgnoreCase) From {
            {"WMS01", New TCodeDefinition With {.Code = "WMS01", .Title = "Dashboard EWS", .ViewKey = "DASHBOARD", .AllowedRoles = New String() {"ADMIN", "WAREHOUSE_STAFF", "CASHIER"}}},
            {"WMS02", New TCodeDefinition With {.Code = "WMS02", .Title = "Inbound Truk & Goods Receipt", .ViewKey = "RECEIVING", .AllowedRoles = New String() {"ADMIN", "WAREHOUSE_STAFF"}}},
            {"WMS03", New TCodeDefinition With {.Code = "WMS03", .Title = "Replenishment Rak Auto-Pick FEFO", .ViewKey = "REPLENISHMENT", .AllowedRoles = New String() {"ADMIN", "WAREHOUSE_STAFF"}}},
            {"WMS04", New TCodeDefinition With {.Code = "WMS04", .Title = "Stok Expired & Write-Off", .ViewKey = "AUDIT", .SubTabIndex = 0, .SubFilter = "EXPIRED", .AllowedRoles = New String() {"ADMIN", "WAREHOUSE_STAFF"}}},
            {"WMS05", New TCodeDefinition With {.Code = "WMS05", .Title = "Stock Adjustment (Opname)", .ViewKey = "AUDIT", .SubTabIndex = 0, .OpenAdjustment = True, .AllowedRoles = New String() {"ADMIN"}}},
            {"POS01", New TCodeDefinition With {.Code = "POS01", .Title = "Kasir Minimarket (POS)", .ViewKey = "POS", .AllowedRoles = New String() {"ADMIN", "CASHIER"}}},
            {"POS02", New TCodeDefinition With {.Code = "POS02", .Title = "Riwayat Transaksi & Struk", .ViewKey = "POS_HISTORY", .SubTabIndex = 0, .AllowedRoles = New String() {"ADMIN", "CASHIER"}}},
            {"POS03", New TCodeDefinition With {.Code = "POS03", .Title = "Retur Penjualan (FEFO Check)", .ViewKey = "POS_HISTORY", .SubTabIndex = 1, .AllowedRoles = New String() {"ADMIN", "CASHIER"}}},
            {"POS04", New TCodeDefinition With {.Code = "POS04", .Title = "Tutup Shift & Setoran Kasir", .ViewKey = "SHIFT_CLOSING", .AllowedRoles = New String() {"ADMIN", "CASHIER"}}},
            {"RPT01", New TCodeDefinition With {.Code = "RPT01", .Title = "Laporan Stok Per Batch & Lokasi", .ViewKey = "AUDIT", .SubTabIndex = 0, .AllowedRoles = New String() {"ADMIN", "WAREHOUSE_STAFF", "CASHIER"}}},
            {"RPT02", New TCodeDefinition With {.Code = "RPT02", .Title = "Kartu Mutasi Stok", .ViewKey = "AUDIT", .SubTabIndex = 1, .AllowedRoles = New String() {"ADMIN", "WAREHOUSE_STAFF"}}},
            {"RPT03", New TCodeDefinition With {.Code = "RPT03", .Title = "Immutable Audit Trail", .ViewKey = "AUDIT", .SubTabIndex = 2, .AllowedRoles = New String() {"ADMIN"}}},
            {"MST01", New TCodeDefinition With {.Code = "MST01", .Title = "Master Produk & Shelf-Life", .ViewKey = "MASTER", .SubTabIndex = 0, .AllowedRoles = New String() {"ADMIN"}}},
            {"MST02", New TCodeDefinition With {.Code = "MST02", .Title = "Master Pemasok", .ViewKey = "MASTER", .SubTabIndex = 1, .AllowedRoles = New String() {"ADMIN"}}},
            {"MST03", New TCodeDefinition With {.Code = "MST03", .Title = "Master Lokasi & Rak", .ViewKey = "MASTER", .SubTabIndex = 2, .AllowedRoles = New String() {"ADMIN"}}},
            {"FIN01", New TCodeDefinition With {.Code = "FIN01", .Title = "Laporan Keuangan & Laba Kotor", .ViewKey = "FINANCE", .AllowedRoles = New String() {"ADMIN"}}},
            {"SYS01", New TCodeDefinition With {.Code = "SYS01", .Title = "Manajemen Pengguna & RBAC", .ViewKey = "USERS", .AllowedRoles = New String() {"ADMIN"}}}
        }

        Public Shared Function Resolve(rawInput As String) As TCodeResolutionResult
            Dim raw As String = If(rawInput, String.Empty).Trim()
            If String.IsNullOrWhiteSpace(raw) Then
                Return New TCodeResolutionResult With {.Success = False, .Message = "Masukkan T-Code (contoh: POS01, WMS03, MST01)."}
            End If

            ' Support autocomplete strings like "POS01 - Kasir..."
            Dim spaceIdx As Integer = raw.IndexOf(" "c)
            Dim code As String = If(spaceIdx > 0, raw.Substring(0, spaceIdx), raw).Trim().ToUpperInvariant()

            Dim def As TCodeDefinition = Nothing
            If Not _definitions.TryGetValue(code, def) Then
                Return New TCodeResolutionResult With {
                    .Success = False,
                    .Message = $"T-Code '{code}' tidak dikenal. Tersedia: WMS01–05, POS01–04, RPT01–03, MST01–03, FIN01, SYS01."
                }
            End If

            If Not AppSession.HasRole(def.AllowedRoles) Then
                Return New TCodeResolutionResult With {
                    .Success = False,
                    .IsAccessDenied = True,
                    .Definition = def,
                    .Message = $"Akses ditolak: Role Anda tidak memiliki izin untuk T-Code [{def.Code}]"
                }
            End If

            Return New TCodeResolutionResult With {
                .Success = True,
                .Definition = def,
                .Message = $"Navigasi ke [{def.Code}] {def.Title}"
            }
        End Function

        Public Shared Function GetAllAutoCompleteSuggestions() As String()
            Return _definitions.Values.
                OrderBy(Function(d) d.Code).
                Select(Function(d) $"{d.Code} - {d.Title}").
                ToArray()
        End Function

        Public Shared Function GetAllCodesOnly() As String()
            Return _definitions.Values.OrderBy(Function(d) d.Code).Select(Function(d) d.Code).ToArray()
        End Function
    End Class
End Namespace

