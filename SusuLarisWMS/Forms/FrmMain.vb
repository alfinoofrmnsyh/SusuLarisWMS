Option Strict On
Option Explicit On

Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.Globalization
Imports System.Windows.Forms
Imports SusuLarisWMS.Config
Imports SusuLarisWMS.Services
Imports SusuLarisWMS.UI
Imports SusuLarisWMS.Views

Namespace Forms
    ''' <summary>
    ''' Main SusuLarisWMS shell with compact 228px floating #E3F0D4 sidebar,
    ''' seamless #F2F8EA top bar with Refresh button, and global F5 live data reload.
    ''' </summary>
    Public Class FrmMain
        Inherits Form

        Private ReadOnly _authService As AuthService
        Private ReadOnly _dashboardService As DashboardService
        Private ReadOnly _receivingService As ReceivingService
        Private ReadOnly _replenishmentService As ReplenishmentService
        Private ReadOnly _posService As PosService
        Private ReadOnly _posOpsService As PosOperationsService
        Private ReadOnly _adminService As InventoryAdminService
        Private ReadOnly _masterAdminService As MasterAdminService
        Private ReadOnly _financialReportService As FinancialReportService
        Private ReadOnly _exportService As ExportService

        Private _ucDashboard As UcDashboard
        Private _ucPos As UcPosCashier
        Private _ucPosHistory As UcPosHistoryAndReturn
        Private _ucShiftClosing As UcShiftClosing
        Private _ucReceiving As UcReceiving
        Private _ucReplenishment As UcReplenishment
        Private _ucStockAudit As UcStockAndAudit
        Private _ucFinancialReport As UcFinancialReport
        Private _ucMasterData As UcMasterData
        Private _ucUsers As UcUserManagement

        Private _activeViewKey As String = "DASHBOARD"
        Private _lblPageTitle As Label
        Private _txtTCode As BentoTextBox
        Private _sqlBadge As BentoBadge
        Private _btnRefresh As BentoButton
        Private _contentHost As Panel
        Private _navDashboard As BentoButton
        Private _navPos As BentoButton
        Private _navPosHistory As BentoButton
        Private _navShiftClosing As BentoButton
        Private _navReceiving As BentoButton
        Private _navReplenishment As BentoButton
        Private _navStockAudit As BentoButton
        Private _navFinancialReport As BentoButton
        Private _navMasterData As BentoButton
        Private _navUsers As BentoButton

        Public Sub New()
            _authService = New AuthService()
            _dashboardService = New DashboardService()
            _receivingService = New ReceivingService()
            _replenishmentService = New ReplenishmentService()
            _posService = New PosService()
            _posOpsService = New PosOperationsService()
            _adminService = New InventoryAdminService()
            _masterAdminService = New MasterAdminService()
            _financialReportService = New FinancialReportService()
            _exportService = New ExportService()

            InitializeUi()
            InitializeViews()
            SwitchToView("DASHBOARD", "[WMS01] Dashboard EWS", False)
        End Sub

        Protected Overrides Function ProcessCmdKey(ByRef msg As Message, keyData As Keys) As Boolean
            If keyData = Keys.F5 Then
                RefreshActiveView()
                Return True
            ElseIf keyData = (Keys.Control Or Keys.T) Then
                _txtTCode.InnerTextBox.Focus()
                _txtTCode.InnerTextBox.SelectAll()
                Return True
            End If
            Return MyBase.ProcessCmdKey(msg, keyData)
        End Function

        Private Sub InitializeUi()
            Text = "Susu Laris Karawang — Sistem Gudang & Kasir Terpadu"
            StartPosition = FormStartPosition.CenterScreen
            Size = New Size(1380, 860)
            MinimumSize = New Size(1160, 740)
            BackColor = BentoTheme.CanvasBg
            Font = BentoTheme.FontRegular(9.5F)
            BentoTheme.ApplyAppIcon(Me)

            ' Compact Floating Sidebar Wrapper (272px proportional width)
            Dim sidebarWrapper As New Panel() With {
                .Dock = DockStyle.Left,
                .Width = 272,
                .BackColor = BentoTheme.CanvasBg,
                .Padding = New Padding(10, 10, 4, 10)
            }

            Dim sidebar As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.CardSurface,
                .BorderColor = BentoTheme.CardBorder,
                .CornerRadius = 18,
                .BorderThickness = 1.0F,
                .Padding = New Padding(12, 14, 12, 12)
            }

            ' Brand Header
            Dim brandPanel As New Panel() With {.Dock = DockStyle.Top, .Height = 56, .BackColor = Color.Transparent}
            Dim brandIcon As New PictureBox() With {
                .Image = BentoTheme.GetAppLogoImage(),
                .SizeMode = PictureBoxSizeMode.Zoom,
                .BackColor = Color.Transparent,
                .Size = New Size(46, 46),
                .Location = New Point(0, 4)
            }
            Dim lblBrand As Label = BentoTheme.CreateLabel("Susu Laris", BentoTheme.FontBold(12.5F), BentoTheme.TextPrimary)
            lblBrand.Location = New Point(52, 4)
            lblBrand.Size = New Size(182, 24)

            Dim lblBrandSub As Label = BentoTheme.CreateLabel("KARAWANG • FEFO & POS", BentoTheme.FontSemiBold(7.5F), BentoTheme.IconBadgeGlyph)
            lblBrandSub.Location = New Point(53, 28)
            lblBrandSub.Size = New Size(180, 16)
            brandPanel.Controls.AddRange(New Control() {brandIcon, lblBrand, lblBrandSub})

            ' Grouped Navigation with RBAC (Scrollable so all 9 items fit cleanly at any DPI)
            Dim navPanel As New Panel() With {
                .Dock = DockStyle.Fill,
                .BackColor = Color.Transparent,
                .AutoScroll = True,
                .Padding = New Padding(0, 6, 0, 6)
            }
            Dim canPos As Boolean = AppSession.CanAccessPos()
            Dim canWh As Boolean = AppSession.CanAccessWarehouse()
            Dim isAdmin As Boolean = AppSession.IsAdmin()

            Dim currentY As Integer = 0
            Dim lblGroupStore As Label = CreateNavSectionLabel("OPERASIONAL TOKO", currentY)
            currentY += 22
            _navDashboard = CreateNavButton("Dashboard", "◫", currentY, "DASHBOARD")
            currentY += 40

            _navPos = CreateNavButton("Kasir (POS)", "🛒", currentY, "POS")
            _navPos.Visible = canPos
            If canPos Then currentY += 40

            _navPosHistory = CreateNavButton("Riwayat & Retur", "↺", currentY, "POS_HISTORY")
            _navPosHistory.Visible = canPos
            If canPos Then currentY += 40

            _navShiftClosing = CreateNavButton("Tutup Shift", "◷", currentY, "SHIFT_CLOSING")
            _navShiftClosing.Visible = canPos
            If canPos Then currentY += 40

            Dim lblGroupWh As Label = CreateNavSectionLabel("GUDANG & STOK", currentY + 10)
            lblGroupWh.Visible = canWh
            If canWh Then currentY += 32

            _navReceiving = CreateNavButton("Inbound Barang", "⬡", currentY, "RECEIVING")
            _navReceiving.Visible = canWh
            If canWh Then currentY += 40

            _navReplenishment = CreateNavButton("Isi Ulang Rak", "⇄", currentY, "REPLENISHMENT")
            _navReplenishment.Visible = canWh
            If canWh Then currentY += 40

            _navStockAudit = CreateNavButton("Stok & Audit", "▤", currentY, "AUDIT")
            _navStockAudit.Visible = canWh
            If canWh Then currentY += 40

            Dim lblGroupMaster As Label = CreateNavSectionLabel("MASTER & KEUANGAN", currentY + 10)
            lblGroupMaster.Visible = isAdmin
            If isAdmin Then currentY += 32

            _navFinancialReport = CreateNavButton("Laporan Keuangan", "📊", currentY, "FINANCE")
            _navFinancialReport.Visible = isAdmin
            If isAdmin Then currentY += 40

            _navMasterData = CreateNavButton("Master Data", "⚙", currentY, "MASTER")
            _navMasterData.Visible = isAdmin
            If isAdmin Then currentY += 40

            _navUsers = CreateNavButton("Manajemen User", "👥", currentY, "USERS")
            _navUsers.Visible = isAdmin

            navPanel.Controls.AddRange(New Control() {
                lblGroupStore, _navDashboard, _navPos, _navPosHistory, _navShiftClosing,
                lblGroupWh, _navReceiving, _navReplenishment, _navStockAudit,
                lblGroupMaster, _navFinancialReport, _navMasterData, _navUsers
            })

            ' Bottom Profile Mini-Card (Clean centered profile without technical PC name)
            Dim profileCard As New BentoCard() With {
                .Dock = DockStyle.Bottom,
                .Height = 128,
                .SurfaceColor = BentoTheme.SidebarProfileSurface,
                .BorderColor = BentoTheme.CardBorder,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(14, 14, 14, 14)
            }

            Dim cleanDisplayName As String = StripParentheticalRole(AppSession.CurrentFullName)
            Dim lblFullName As Label = BentoTheme.CreateLabel(cleanDisplayName, BentoTheme.FontSemiBold(9.5F), BentoTheme.TextPrimary)
            lblFullName.AutoSize = False
            lblFullName.Dock = DockStyle.Top
            lblFullName.Height = 24
            lblFullName.TextAlign = ContentAlignment.MiddleCenter
            lblFullName.AutoEllipsis = True

            Dim badgeRole As New BentoBadge() With {
                .Top = 44,
                .Size = New Size(140, 24),
                .BorderColor = Color.Transparent,
                .Font = BentoTheme.FontSemiBold(7.5F)
            }
            badgeRole.ApplySemanticStatus(AppSession.CurrentRole)

            Dim btnSignOut As New BentoButton() With {
                .Text = "Sign Out",
                .StyleVariant = BentoButtonVariant.Outline,
                .AutoFitText = False,
                .CornerRadius = 11,
                .Location = New Point(14, 78),
                .Size = New Size(206, 36),
                .Anchor = AnchorStyles.Bottom Or AnchorStyles.Left Or AnchorStyles.Right,
                .Font = BentoTheme.FontSemiBold(8.5F)
            }
            AddHandler btnSignOut.Click, AddressOf OnSignOutClick

            AddHandler profileCard.SizeChanged, Sub(s, e)
                                                    badgeRole.Left = Math.Max(8, (profileCard.ClientSize.Width - badgeRole.Width) \ 2)
                                                    btnSignOut.Width = Math.Max(40, profileCard.ClientSize.Width - 28)
                                                End Sub

            profileCard.Controls.AddRange(New Control() {lblFullName, badgeRole, btnSignOut})
            badgeRole.Left = Math.Max(8, (234 - badgeRole.Width) \ 2)

            sidebar.Controls.Add(navPanel)
            sidebar.Controls.Add(profileCard)
            sidebar.Controls.Add(brandPanel)
            sidebarWrapper.Controls.Add(sidebar)

            ' Right Container (Seamless Top Bar + Content)
            Dim mainArea As New Panel() With {.Dock = DockStyle.Fill, .BackColor = BentoTheme.CanvasBg}

            Dim topBar As New Panel() With {
                .Dock = DockStyle.Top,
                .Height = 56,
                .BackColor = BentoTheme.CanvasBg,
                .Padding = New Padding(18, 10, 20, 4)
            }

            _lblPageTitle = BentoTheme.CreateLabel("« Dashboard Utama", BentoTheme.FontSemiBold(11.5F), BentoTheme.TextPrimary)
            _lblPageTitle.Dock = DockStyle.Left
            _lblPageTitle.Width = 340
            _lblPageTitle.AutoEllipsis = True
            _lblPageTitle.TextAlign = ContentAlignment.MiddleLeft

            Dim topRightFlow As New FlowLayoutPanel() With {
                .Dock = DockStyle.Right,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .WrapContents = False,
                .FlowDirection = FlowDirection.RightToLeft,
                .BackColor = Color.Transparent,
                .Padding = New Padding(0, 2, 0, 0)
            }

            Dim avatar As New InitialsAvatar(GetInitials(cleanDisplayName)) With {
                .Size = New Size(32, 32),
                .Margin = New Padding(10, 1, 0, 0)
            }

            _sqlBadge = New BentoBadge() With {
                .Text = "● Online",
                .FillColor = BentoTheme.ReleasedBg,
                .BorderColor = Color.Transparent,
                .BadgeTextColor = BentoTheme.ReleasedText,
                .Font = BentoTheme.FontSemiBold(8.0F),
                .HorizontalPadding = 18,
                .Size = New Size(86, 28),
                .Margin = New Padding(8, 3, 0, 0)
            }

            _btnRefresh = New BentoButton() With {
                .Text = "↻ Refresh",
                .StyleVariant = BentoButtonVariant.SoftSage,
                .CornerRadius = 12,
                .HorizontalPadding = 22,
                .Size = New Size(96, 28),
                .Font = BentoTheme.FontSemiBold(8.0F),
                .Margin = New Padding(8, 3, 0, 0)
            }
            AddHandler _btnRefresh.Click, Sub(s, e) RefreshActiveView()

            Dim datePill As New BentoBadge() With {
                .Text = DateTime.Today.ToString("MMM yyyy", CultureInfo.GetCultureInfo("id-ID")),
                .FillColor = BentoTheme.CardSurface,
                .BorderColor = BentoTheme.CardBorder,
                .BadgeTextColor = BentoTheme.TextPrimary,
                .Font = BentoTheme.FontSemiBold(8.0F),
                .Size = New Size(104, 28),
                .Margin = New Padding(8, 3, 0, 0)
            }

            _txtTCode = New BentoTextBox() With {
                .PlaceholderText = "T-Code (Ctrl+T) mis. POS01...",
                .Size = New Size(204, 32),
                .InputFont = BentoTheme.FontSemiBold(8.5F),
                .Margin = New Padding(0, 1, 8, 0)
            }
            Dim acSource As New AutoCompleteStringCollection()
            acSource.AddRange(TCodeRouter.GetAllAutoCompleteSuggestions())
            _txtTCode.InnerTextBox.AutoCompleteMode = AutoCompleteMode.SuggestAppend
            _txtTCode.InnerTextBox.AutoCompleteSource = AutoCompleteSource.CustomSource
            _txtTCode.InnerTextBox.AutoCompleteCustomSource = acSource
            AddHandler _txtTCode.EnterPressed, Sub(s, e) ExecuteTCodeInput(_txtTCode.Text)

            topRightFlow.Controls.Add(avatar)
            topRightFlow.Controls.Add(_sqlBadge)
            topRightFlow.Controls.Add(_btnRefresh)
            topRightFlow.Controls.Add(datePill)
            topRightFlow.Controls.Add(_txtTCode)

            topBar.Controls.Add(_lblPageTitle)
            topBar.Controls.Add(topRightFlow)

            _contentHost = New Panel() With {.Dock = DockStyle.Fill, .BackColor = BentoTheme.CanvasBg}

            mainArea.Controls.Add(_contentHost)
            mainArea.Controls.Add(topBar)

            Controls.Add(mainArea)
            Controls.Add(sidebarWrapper)
        End Sub

        Private Sub InitializeViews()
            _ucDashboard = New UcDashboard(_dashboardService, _exportService)
            AddHandler _ucDashboard.NavigateToPosRequested, Sub(s, e) SwitchToView("POS", "Kasir Penjualan", False)
            AddHandler _ucDashboard.NavigateToShiftClosingRequested, Sub(s, e) SwitchToView("SHIFT_CLOSING", "Tutup Shift", False)
            AddHandler _ucDashboard.NavigateToReceivingRequested, Sub(s, e) SwitchToView("RECEIVING", "Inbound Barang Masuk", False)
            AddHandler _ucDashboard.NavigateToReplenishmentRequested, Sub(s, productId)
                                                                          If AppSession.CanAccessWarehouse() Then
                                                                              SwitchToView("REPLENISHMENT", "Isi Ulang Rak", False)
                                                                              If productId > 0 Then
                                                                                  _ucReplenishment.PreselectProduct(productId)
                                                                              End If
                                                                          Else
                                                                              MessageBox.Show("Akses Isi Ulang Rak hanya tersedia untuk ADMIN atau WAREHOUSE_STAFF.",
                                                                                              "Info Akses", MessageBoxButtons.OK, MessageBoxIcon.Information)
                                                                          End If
                                                                      End Sub

            _ucPos = New UcPosCashier(_posService)
            _ucPosHistory = New UcPosHistoryAndReturn(_posOpsService, _exportService)
            _ucShiftClosing = New UcShiftClosing(_posOpsService, _exportService)
            _ucReceiving = New UcReceiving(_receivingService)
            _ucReplenishment = New UcReplenishment(_replenishmentService)
            _ucStockAudit = New UcStockAndAudit(_adminService, _exportService)
            _ucFinancialReport = New UcFinancialReport(_financialReportService, _exportService)
            _ucMasterData = New UcMasterData(_masterAdminService, _exportService)
            _ucUsers = New UcUserManagement(_masterAdminService)

            For Each uc As UserControl In New UserControl() {
                _ucDashboard, _ucPos, _ucPosHistory, _ucShiftClosing,
                _ucReceiving, _ucReplenishment, _ucStockAudit, _ucFinancialReport, _ucMasterData, _ucUsers
            }
                uc.Dock = DockStyle.Fill
                uc.Visible = False
                _contentHost.Controls.Add(uc)
            Next
        End Sub

        Private Sub RefreshActiveView()
            Select Case _activeViewKey
                Case "DASHBOARD" : _ucDashboard.RefreshData()
                Case "POS" : _ucPos.RefreshData()
                Case "POS_HISTORY" : _ucPosHistory.RefreshData()
                Case "SHIFT_CLOSING" : _ucShiftClosing.RefreshData()
                Case "RECEIVING" : _ucReceiving.RefreshMasterData()
                Case "REPLENISHMENT" : _ucReplenishment.RefreshData()
                Case "AUDIT" : _ucStockAudit.RefreshData()
                Case "FINANCE" : _ucFinancialReport.RefreshData()
                Case "MASTER" : _ucMasterData.RefreshData()
                Case "USERS" : _ucUsers.RefreshData()
            End Select
            _sqlBadge.Text = "● Online"
        End Sub

        Private Sub ExecuteTCodeInput(rawInput As String)
            Dim res As TCodeResolutionResult = TCodeRouter.Resolve(rawInput)
            If Not res.Success Then
                MessageBox.Show(res.Message, If(res.IsAccessDenied, "Akses Ditolak", "Kode Menu Tidak Dikenal"),
                                MessageBoxButtons.OK, MessageBoxIcon.Warning)
                _txtTCode.InnerTextBox.Focus()
                _txtTCode.InnerTextBox.SelectAll()
                Return
            End If

            Dim def As TCodeDefinition = res.Definition
            _txtTCode.Text = String.Empty
            SwitchToView(def.ViewKey, Nothing, True)

            Select Case def.ViewKey
                Case "POS_HISTORY"
                    _ucPosHistory.OpenTab(def.SubTabIndex)
                Case "AUDIT"
                    _ucStockAudit.OpenTab(def.SubTabIndex, def.SubFilter, def.OpenAdjustment)
                Case "MASTER"
                    _ucMasterData.OpenTab(def.SubTabIndex)
            End Select
        End Sub

        Private Sub SwitchToView(key As String, Optional customTitle As String = Nothing, Optional fromTCode As Boolean = False)
            _activeViewKey = key
            _navDashboard.IsActive = (key = "DASHBOARD")
            _navPos.IsActive = (key = "POS")
            _navPosHistory.IsActive = (key = "POS_HISTORY")
            _navShiftClosing.IsActive = (key = "SHIFT_CLOSING")
            _navReceiving.IsActive = (key = "RECEIVING")
            _navReplenishment.IsActive = (key = "REPLENISHMENT")
            _navStockAudit.IsActive = (key = "AUDIT")
            _navFinancialReport.IsActive = (key = "FINANCE")
            _navMasterData.IsActive = (key = "MASTER")
            _navUsers.IsActive = (key = "USERS")

            _ucDashboard.Visible = False
            _ucPos.Visible = False
            _ucPosHistory.Visible = False
            _ucShiftClosing.Visible = False
            _ucReceiving.Visible = False
            _ucReplenishment.Visible = False
            _ucStockAudit.Visible = False
            _ucFinancialReport.Visible = False
            _ucMasterData.Visible = False
            _ucUsers.Visible = False

            Select Case key
                Case "DASHBOARD"
                    _lblPageTitle.Text = $"« {If(customTitle, "Dashboard Utama")}"
                    _ucDashboard.Visible = True
                    _ucDashboard.RefreshData()

                Case "POS"
                    If Not fromTCode AndAlso Not AppSession.CanAccessPos() Then
                        MessageBox.Show("Akses ditolak: Hanya ADMIN atau CASHIER yang dapat membuka Kasir Penjualan.",
                                        "Info Akses", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        SwitchToView("DASHBOARD", "Dashboard Utama", False)
                        Return
                    End If
                    _lblPageTitle.Text = $"« {If(customTitle, "Kasir Penjualan")}"
                    _ucPos.Visible = True
                    _ucPos.RefreshData()

                Case "POS_HISTORY"
                    If Not fromTCode AndAlso Not AppSession.CanAccessPos() Then
                        MessageBox.Show("Akses ditolak: Hanya ADMIN atau CASHIER yang dapat mengakses Riwayat & Retur.",
                                        "Info Akses", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        SwitchToView("DASHBOARD", "Dashboard Utama", False)
                        Return
                    End If
                    _lblPageTitle.Text = $"« {If(customTitle, "Riwayat & Retur")}"
                    _ucPosHistory.Visible = True
                    If Not fromTCode Then _ucPosHistory.RefreshData()

                Case "SHIFT_CLOSING"
                    If Not fromTCode AndAlso Not AppSession.CanAccessPos() Then
                        MessageBox.Show("Akses ditolak: Hanya ADMIN atau CASHIER yang dapat mengakses Tutup Shift.",
                                        "Info Akses", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        SwitchToView("DASHBOARD", "Dashboard Utama", False)
                        Return
                    End If
                    _lblPageTitle.Text = $"« {If(customTitle, "Tutup Shift")}"
                    _ucShiftClosing.Visible = True
                    _ucShiftClosing.RefreshData()

                Case "RECEIVING"
                    If Not fromTCode AndAlso Not AppSession.CanAccessWarehouse() Then
                        MessageBox.Show("Akses ditolak: Hanya ADMIN atau WAREHOUSE_STAFF yang dapat mengakses Inbound Barang.",
                                        "Info Akses", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        SwitchToView("DASHBOARD", "Dashboard Utama", False)
                        Return
                    End If
                    _lblPageTitle.Text = $"« {If(customTitle, "Inbound Barang Masuk")}"
                    _ucReceiving.Visible = True
                    _ucReceiving.RefreshMasterData()

                Case "REPLENISHMENT"
                    If Not fromTCode AndAlso Not AppSession.CanAccessWarehouse() Then
                        MessageBox.Show("Akses ditolak: Hanya ADMIN atau WAREHOUSE_STAFF yang dapat mengakses Isi Ulang Rak.",
                                        "Info Akses", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        SwitchToView("DASHBOARD", "Dashboard Utama", False)
                        Return
                    End If
                    _lblPageTitle.Text = $"« {If(customTitle, "Isi Ulang Rak")}"
                    _ucReplenishment.Visible = True
                    _ucReplenishment.RefreshData()

                Case "AUDIT"
                    If Not fromTCode AndAlso Not AppSession.CanAccessWarehouse() Then
                        MessageBox.Show("Akses ditolak: Hanya ADMIN atau WAREHOUSE_STAFF yang dapat mengakses Stok & Audit.",
                                        "Info Akses", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        SwitchToView("DASHBOARD", "Dashboard Utama", False)
                        Return
                    End If
                    _lblPageTitle.Text = $"« {If(customTitle, "Stok & Audit")}"
                    _ucStockAudit.Visible = True
                    If Not fromTCode Then _ucStockAudit.RefreshData()

                Case "FINANCE"
                    If Not fromTCode AndAlso Not AppSession.IsAdmin() Then
                        MessageBox.Show("Akses ditolak: Hanya ADMIN yang dapat mengakses Laporan Keuangan.",
                                        "Info Akses", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        SwitchToView("DASHBOARD", "Dashboard Utama", False)
                        Return
                    End If
                    _lblPageTitle.Text = $"« {If(customTitle, "Laporan Keuangan")}"
                    _ucFinancialReport.Visible = True
                    _ucFinancialReport.RefreshData()

                Case "MASTER"
                    If Not fromTCode AndAlso Not AppSession.IsAdmin() Then
                        MessageBox.Show("Akses ditolak: Hanya ADMIN yang dapat mengakses Master Data.",
                                        "Info Akses", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        SwitchToView("DASHBOARD", "Dashboard Utama", False)
                        Return
                    End If
                    _lblPageTitle.Text = $"« {If(customTitle, "Master Data")}"
                    _ucMasterData.Visible = True
                    If Not fromTCode Then _ucMasterData.RefreshData()

                Case "USERS"
                    If Not fromTCode AndAlso Not AppSession.IsAdmin() Then
                        MessageBox.Show("Akses ditolak: Hanya ADMIN yang dapat mengelola Pengguna.",
                                        "Info Akses", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        SwitchToView("DASHBOARD", "Dashboard Utama", False)
                        Return
                    End If
                    _lblPageTitle.Text = $"« {If(customTitle, "Manajemen User")}"
                    _ucUsers.Visible = True
                    _ucUsers.RefreshData()
            End Select
            _sqlBadge.Text = "● Online"
        End Sub

        Private Shared Function StripParentheticalRole(rawName As String) As String
            If String.IsNullOrWhiteSpace(rawName) Then Return "Operator"
            Dim idx As Integer = rawName.IndexOf("("c)
            If idx > 0 Then
                Return rawName.Substring(0, idx).Trim()
            End If
            Return rawName.Trim()
        End Function

        Private Shared Function CreateNavSectionLabel(text As String, topY As Integer) As Label
            Dim lbl As Label = BentoTheme.CreateLabel(text, BentoTheme.FontSemiBold(8.0F), BentoTheme.MicroHeaderText)
            lbl.Location = New Point(8, topY)
            lbl.Size = New Size(220, 18)
            Return lbl
        End Function

        Private Function CreateNavButton(text As String, glyph As String, topY As Integer, viewKey As String) As BentoButton
            Dim btn As New BentoButton() With {
                .Text = text,
                .LeadingGlyph = glyph,
                .StyleVariant = BentoButtonVariant.NavPill,
                .AutoFitText = False,
                .CornerRadius = 12,
                .TextAlignment = ContentAlignment.MiddleLeft,
                .Location = New Point(0, topY),
                .Size = New Size(234, 38),
                .Font = BentoTheme.FontSemiBold(9.0F)
            }
            AddHandler btn.Click, Sub(s, e) SwitchToView(viewKey)
            Return btn
        End Function

        Private Sub OnSignOutClick(sender As Object, e As EventArgs)
            _authService.Logout()
            Close()
        End Sub

        Private Shared Function GetInitials(fullName As String) As String
            If String.IsNullOrWhiteSpace(fullName) Then Return "FM"
            Dim parts As String() = fullName.Trim().Split(New Char() {" "c}, StringSplitOptions.RemoveEmptyEntries)
            If parts.Length = 1 Then
                Return parts(0).Substring(0, Math.Min(2, parts(0).Length)).ToUpperInvariant()
            End If
            Return (parts(0).Substring(0, 1) & parts(1).Substring(0, 1)).ToUpperInvariant()
        End Function

        Private Class InitialsAvatar
            Inherits Control

            Private ReadOnly _initials As String

            Public Sub New(initials As String)
                _initials = initials
                SetStyle(ControlStyles.UserPaint Or ControlStyles.AllPaintingInWmPaint Or
                         ControlStyles.OptimizedDoubleBuffer Or ControlStyles.SupportsTransparentBackColor, True)
                BackColor = Color.Transparent
            End Sub

            Protected Overrides Sub OnPaint(e As PaintEventArgs)
                Dim g As Graphics = e.Graphics
                g.SmoothingMode = SmoothingMode.AntiAlias
                Dim rect As New RectangleF(0.5F, 0.5F, Width - 1.5F, Height - 1.5F)
                Using brush As New LinearGradientBrush(rect, BentoTheme.HeroGradLeft, BentoTheme.HeroGradMid, LinearGradientMode.ForwardDiagonal)
                    g.FillEllipse(brush, rect)
                End Using
                TextRenderer.DrawText(
                    g,
                    _initials,
                    BentoTheme.FontSemiBold(8.5F),
                    ClientRectangle,
                    BentoTheme.PrimaryForest,
                    TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter Or TextFormatFlags.NoPrefix
                )
            End Sub
        End Class
    End Class
End Namespace
