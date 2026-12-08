Option Strict On
Option Explicit On

Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.Drawing.Text
Imports System.Globalization
Imports System.Windows.Forms
Imports SusuLarisWMS.Config
Imports SusuLarisWMS.Forms
Imports SusuLarisWMS.Models
Imports SusuLarisWMS.Services
Imports SusuLarisWMS.UI

Namespace Views
    ''' <summary>
    ''' Role-Based Dynamic Bento Dashboard adapting widgets, KPIs, and quick actions to ADMIN, WAREHOUSE_STAFF, or CASHIER.
    ''' </summary>
    Public Class UcDashboard
        Inherits UserControl

        Public Event NavigateToPosRequested As EventHandler
        Public Event NavigateToShiftClosingRequested As EventHandler
        Public Event NavigateToReceivingRequested As EventHandler
        Public Event NavigateToReplenishmentRequested As EventHandler(Of Integer)

        Private ReadOnly _dashboardService As DashboardService
        Private ReadOnly _exportService As ExportService
        Private ReadOnly _adminService As InventoryAdminService
        Private ReadOnly _toolTip As New ToolTip()

        Private _builtRole As String = String.Empty
        Private _currentBatches As New List(Of InventoryBatchModel)()
        Private _activeEwsFilter As String = "ALL"

        ' Shared Hero Controls
        Private _lblHeroGreeting As Label
        Private _lblHeroSubtitle As Label
        Private _btnHeroPrimary As BentoButton
        Private _btnHeroSecondary As BentoButton

        ' ADMIN Controls
        Private _badgeCalPill As BentoBadge
        Private _lblCalStats As Label
        Private _lblCalMonth As Label
        Private _calendarStrip As CalendarWeekStrip
        Private _lblMiniBackroom As Label
        Private _lblMiniDisplay As Label
        Private _lblMiniReplenish As Label
        Private _lblHighlightTotalUnits As Label
        Private _lblHighlightGrossProfit As Label
        Private _lblHighlightBottomLeft As Label
        Private _lblHighlightSubRight As Label

        Private _lblKpiTotalUnits As Label
        Private _lblKpiTotalCaption As Label
        Private _lblKpiTodayRevenue As Label
        Private _lblKpiTodayTxCaption As Label
        Private _lblKpiH7 As Label
        Private _lblKpiH14 As Label

        Private _btnFilterAll As BentoButton
        Private _btnFilterExpired As BentoButton
        Private _btnFilterH7 As BentoButton
        Private _btnFilterH14 As BentoButton
        Private _btnFilterH30 As BentoButton
        Private _btnViewBarcode As BentoButton
        Private _dgvEws As DataGridView
        Private _donutChart As CategoryDonutChart
        Private _badgeReplenishBottom As BentoBadge

        ' WAREHOUSE_STAFF Controls
        Private _lblWhBackroom As Label
        Private _lblWhDisplay As Label
        Private _lblWhQueueCount As Label
        Private _lblWhCritical As Label
        Private _lblWhCriticalCap As Label
        Private _dgvWhReplenish As DataGridView
        Private _dgvWhEwsAlerts As DataGridView
        Private _whDonutChart As CategoryDonutChart
        Private _btnWhTransferFefo As BentoButton

        ' CASHIER Controls
        Private _lblCsRevenue As Label
        Private _lblCsTxCount As Label
        Private _lblCsPromoH7 As Label
        Private _lblCsPromoH14 As Label
        Private _dgvCsPromoRack As DataGridView
        Private _dgvCsRecentSales As DataGridView
        Private _btnCsReprint As BentoButton

        Public Sub New(dashboardService As DashboardService, exportService As ExportService)
            _dashboardService = dashboardService
            _exportService = exportService
            _adminService = New InventoryAdminService()
            BuildRoleUi(ResolveCurrentRole())
        End Sub

        Private Shared Function ResolveCurrentRole() As String
            If AppSession.IsCashier() Then Return "CASHIER"
            If AppSession.IsWarehouseStaff() Then Return "WAREHOUSE_STAFF"
            Return "ADMIN"
        End Function

        Public Sub RefreshData()
            Dim targetRole As String = ResolveCurrentRole()
            If Not String.Equals(_builtRole, targetRole, StringComparison.OrdinalIgnoreCase) Then
                BuildRoleUi(targetRole)
            End If

            Try
                Select Case targetRole
                    Case "WAREHOUSE_STAFF"
                        RefreshWarehouseDashboard()
                    Case "CASHIER"
                        RefreshCashierDashboard()
                    Case Else
                        RefreshAdminDashboard()
                End Select
            Catch ex As Exception
                MessageBox.Show($"Gagal memuat dashboard: {ex.Message}", "Error Dashboard",
                                MessageBoxButtons.OK, MessageBoxIcon.Warning)
            End Try
        End Sub

        Private Sub BuildRoleUi(roleName As String)
            _builtRole = roleName
            Controls.Clear()

            BackColor = BentoTheme.CanvasBg
            Dock = DockStyle.Fill
            AutoScroll = True
            Padding = New Padding(16, 4, 20, 20)

            Select Case roleName
                Case "WAREHOUSE_STAFF"
                    BuildWarehouseLayout()
                Case "CASHIER"
                    BuildCashierLayout()
                Case Else
                    BuildAdminLayout()
            End Select
        End Sub

        Private Shared Function ExtractCleanFirstName(fullName As String) As String
            If String.IsNullOrWhiteSpace(fullName) Then Return "Pengguna"
            Dim parenIdx As Integer = fullName.IndexOf("("c)
            Dim clean As String = If(parenIdx > 0, fullName.Substring(0, parenIdx).Trim(), fullName.Trim())
            Dim parts As String() = clean.Split(New Char() {" "c}, StringSplitOptions.RemoveEmptyEntries)
            If parts.Length = 0 Then Return "Pengguna"
            Return parts(0)
        End Function

        Private Function CreateHeroBanner(
            microText As String,
            primaryBtnText As String,
            primaryGlyph As String,
            primaryHandler As EventHandler,
            secondaryBtnText As String,
            secondaryGlyph As String,
            secondaryHandler As EventHandler
        ) As Control
            Dim hero As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 0, 14),
                .UseGradient = True,
                .CornerRadius = 22,
                .BorderThickness = 0.0F,
                .ShowHeroOrnaments = True,
                .Padding = New Padding(22, 16, 22, 18)
            }

            Dim heroTable As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 2,
                .RowCount = 1,
                .BackColor = Color.Transparent
            }
            heroTable.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            heroTable.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
            heroTable.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            Dim leftStack As New FlowLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .FlowDirection = FlowDirection.TopDown,
                .WrapContents = False,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .BackColor = Color.Transparent,
                .Margin = New Padding(0)
            }

            Dim microRow As New Panel() With {
                .Size = New Size(440, 24),
                .BackColor = Color.Transparent,
                .Margin = New Padding(0, 0, 0, 4)
            }
            Dim badgeCircle As New BentoIconBadge() With {
                .IconKind = BentoIconKind.Box,
                .IsCircular = True,
                .BgColor = ColorTranslator.FromHtml("#1E3E11"),
                .GlyphColor = Color.White,
                .Size = New Size(22, 22),
                .Location = New Point(0, 1)
            }

            Dim lblMicro As Label = BentoTheme.CreateLabel(microText, BentoTheme.FontSemiBold(8.0F), ColorTranslator.FromHtml("#264C17"))
            lblMicro.Location = New Point(30, 3)
            lblMicro.AutoSize = True
            lblMicro.UseMnemonic = False
            microRow.Controls.Add(badgeCircle)
            microRow.Controls.Add(lblMicro)

            _lblHeroGreeting = BentoTheme.CreateLabel("Selamat pagi, Pengguna", BentoTheme.FontSemiBold(21.0F), BentoTheme.TextPrimary)
            _lblHeroGreeting.AutoSize = True
            _lblHeroGreeting.UseMnemonic = False
            _lblHeroGreeting.Margin = New Padding(0, 0, 0, 6)

            _lblHeroSubtitle = BentoTheme.CreateLabel(
                "Pantau kepatuhan FEFO dan stok toko",
                BentoTheme.FontRegular(9.0F), BentoTheme.NavActiveText)
            _lblHeroSubtitle.AutoSize = True
            _lblHeroSubtitle.UseMnemonic = False
            _lblHeroSubtitle.Margin = New Padding(2, 0, 0, 0)

            leftStack.Controls.AddRange(New Control() {microRow, _lblHeroGreeting, _lblHeroSubtitle})

            Dim btnFlow As New FlowLayoutPanel() With {
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .Anchor = AnchorStyles.Right,
                .FlowDirection = FlowDirection.LeftToRight,
                .WrapContents = False,
                .BackColor = Color.Transparent,
                .Padding = New Padding(0, 0, 18, 0),
                .Margin = New Padding(12, 0, 0, 0)
            }

            _btnHeroPrimary = New BentoButton() With {
                .Text = primaryBtnText,
                .LeadingGlyph = primaryGlyph,
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .AutoFitText = True,
                .CornerRadius = 18,
                .Padding = New Padding(16, 8, 16, 8),
                .HorizontalPadding = 28,
                .Size = New Size(180, 40),
                .Font = BentoTheme.FontSemiBold(8.8F),
                .Margin = New Padding(0, 0, 10, 0)
            }
            AddHandler _btnHeroPrimary.Click, primaryHandler

            _btnHeroSecondary = New BentoButton() With {
                .Text = secondaryBtnText,
                .LeadingGlyph = secondaryGlyph,
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .AutoFitText = True,
                .CornerRadius = 18,
                .Padding = New Padding(16, 8, 16, 8),
                .HorizontalPadding = 28,
                .Size = New Size(180, 40),
                .Font = BentoTheme.FontSemiBold(8.8F),
                .Margin = New Padding(0)
            }
            AddHandler _btnHeroSecondary.Click, secondaryHandler

            btnFlow.Controls.Add(_btnHeroPrimary)
            btnFlow.Controls.Add(_btnHeroSecondary)

            heroTable.Controls.Add(leftStack, 0, 0)
            heroTable.Controls.Add(btnFlow, 1, 0)
            hero.Controls.Add(heroTable)
            Return hero
        End Function

#Region "ADMIN Dashboard Layout & Data"
        Private Sub BuildAdminLayout()
            Dim root As New TableLayoutPanel() With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .ColumnCount = 1,
                .RowCount = 4,
                .BackColor = Color.Transparent,
                .Margin = New Padding(0)
            }
            root.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            root.RowStyles.Add(New RowStyle(SizeType.Absolute, 156.0F))
            root.RowStyles.Add(New RowStyle(SizeType.Absolute, 202.0F))
            root.RowStyles.Add(New RowStyle(SizeType.Absolute, 174.0F))
            root.RowStyles.Add(New RowStyle(SizeType.Absolute, 420.0F))

            root.Controls.Add(CreateHeroBanner(
                "SUSU LARIS KARAWANG • RINGKASAN TOKO",
                "Kasir POS", "⚡", Sub(s, e) RaiseEvent NavigateToPosRequested(Me, EventArgs.Empty),
                "Export Excel", "▤", AddressOf OnExportEwsExcel), 0, 0)
            root.Controls.Add(BuildAdminRow2Overview(), 0, 1)
            root.Controls.Add(BuildAdminRow3Kpis(), 0, 2)
            root.Controls.Add(BuildAdminRow4Bottom(), 0, 3)

            Controls.Add(root)
        End Sub

        Private Function BuildAdminRow2Overview() As Control
            Dim row2 As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 0, 14),
                .ColumnCount = 3,
                .RowCount = 1,
                .BackColor = Color.Transparent
            }
            row2.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 40.0F))
            row2.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 27.0F))
            row2.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 33.0F))
            row2.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            Dim calCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 14, 0),
                .SurfaceColor = BentoTheme.CardSurface,
                .BorderColor = BentoTheme.CardBorder,
                .CornerRadius = 20,
                .BorderThickness = 1.0F,
                .Padding = New Padding(16, 12, 16, 10)
            }

            Dim calTop As New Panel() With {.Dock = DockStyle.Top, .Height = 28, .BackColor = Color.Transparent}
            _badgeCalPill = New BentoBadge() With {
                .Text = "0 SKU Defisit",
                .FillColor = BentoTheme.IconBadgeBg,
                .BorderColor = BentoTheme.CardBorder,
                .BadgeTextColor = BentoTheme.NavActiveText,
                .Font = BentoTheme.FontSemiBold(7.5F),
                .Cursor = Cursors.Hand,
                .Location = New Point(0, 1),
                .Size = New Size(116, 24)
            }
            _toolTip.SetToolTip(_badgeCalPill, "Klik untuk buka Isi Ulang Rak")
            AddHandler _badgeCalPill.Click, Sub(s, e) RaiseEvent NavigateToReplenishmentRequested(Me, 0)

            _lblCalStats = BentoTheme.CreateLabel("0 batch • Update: Hari ini", BentoTheme.FontRegular(8.0F), BentoTheme.TextSecondary)
            _lblCalStats.Dock = DockStyle.Right
            _lblCalStats.Width = 220
            _lblCalStats.TextAlign = ContentAlignment.MiddleRight
            _lblCalStats.AutoEllipsis = True
            calTop.Controls.Add(_badgeCalPill)
            calTop.Controls.Add(_lblCalStats)

            _lblCalMonth = BentoTheme.CreateLabel("<   Jadwal 7 Hari   >", BentoTheme.FontSemiBold(9.5F), BentoTheme.TextPrimary)
            _lblCalMonth.Dock = DockStyle.Top
            _lblCalMonth.Height = 26
            _lblCalMonth.TextAlign = ContentAlignment.MiddleCenter

            _calendarStrip = New CalendarWeekStrip() With {.Dock = DockStyle.Fill}

            Dim calFooter As New Panel() With {.Dock = DockStyle.Bottom, .Height = 36, .BackColor = Color.Transparent}
            Dim lblLegend As Label = BentoTheme.CreateLabel("• Titik warna menandakan batch jatuh tempo", BentoTheme.FontRegular(7.5F), BentoTheme.TextSecondary)
            lblLegend.Dock = DockStyle.Top
            lblLegend.Height = 16
            lblLegend.TextAlign = ContentAlignment.MiddleCenter

            Dim lblCalLink As Label = BentoTheme.CreateLabel("Lihat jadwal kedaluwarsa", BentoTheme.FontSemiBold(8.0F), BentoTheme.IconBadgeGlyph)
            lblCalLink.Dock = DockStyle.Bottom
            lblCalLink.Height = 20
            lblCalLink.TextAlign = ContentAlignment.MiddleCenter
            lblCalLink.Cursor = Cursors.Hand
            AddHandler lblCalLink.Click, Sub(s, e)
                                             _activeEwsFilter = "H-7"
                                             SyncEwsFilterPills("H-7")
                                             LoadEwsGrid("H-7")
                                             _dgvEws.Focus()
                                         End Sub
            calFooter.Controls.Add(lblCalLink)
            calFooter.Controls.Add(lblLegend)

            calCard.Controls.Add(_calendarStrip)
            calCard.Controls.Add(calFooter)
            calCard.Controls.Add(_lblCalMonth)
            calCard.Controls.Add(calTop)

            Dim stackCol As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 14, 0),
                .ColumnCount = 1,
                .RowCount = 3,
                .BackColor = Color.Transparent
            }
            stackCol.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            stackCol.RowStyles.Add(New RowStyle(SizeType.Percent, 33.33F))
            stackCol.RowStyles.Add(New RowStyle(SizeType.Percent, 33.33F))
            stackCol.RowStyles.Add(New RowStyle(SizeType.Percent, 33.34F))

            stackCol.Controls.Add(CreateSeparateMiniCard("STOK GUDANG", BentoIconKind.Box, _lblMiniBackroom, New Padding(0, 0, 0, 8)), 0, 0)
            stackCol.Controls.Add(CreateSeparateMiniCard("STOK RAK TOKO", BentoIconKind.Check, _lblMiniDisplay, New Padding(0, 2, 0, 6)), 0, 1)
            stackCol.Controls.Add(CreateSeparateMiniCard("PERLU ISI ULANG RAK", BentoIconKind.Transfer, _lblMiniReplenish, New Padding(0, 4, 0, 0)), 0, 2)

            Dim col3Host As New Panel() With {.Dock = DockStyle.Fill, .Margin = New Padding(0), .BackColor = Color.Transparent}
            Dim highlightCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .UseHighlightGradient = True,
                .CornerRadius = 20,
                .BorderThickness = 0.0F,
                .ShowCardOrnaments = True,
                .Padding = New Padding(16, 12, 16, 12)
            }

            Dim hlTable As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 2,
                .RowCount = 3,
                .BackColor = Color.Transparent
            }
            hlTable.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 56.0F))
            hlTable.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 44.0F))
            hlTable.RowStyles.Add(New RowStyle(SizeType.Percent, 35.0F))
            hlTable.RowStyles.Add(New RowStyle(SizeType.Percent, 36.0F))
            hlTable.RowStyles.Add(New RowStyle(SizeType.Percent, 29.0F))

            Dim hlBrandWrap As New Panel() With {.Dock = DockStyle.Fill, .BackColor = Color.Transparent}
            Dim hlTopIcon As New BentoIconBadge() With {
                .IconKind = BentoIconKind.Box,
                .IsCircular = True,
                .BgColor = ColorTranslator.FromHtml("#1E3E11"),
                .GlyphColor = Color.White,
                .Size = New Size(22, 22),
                .Location = New Point(0, 2)
            }
            Dim lblHlBrand As Label = BentoTheme.CreateLabel("Susu Laris Karawang", BentoTheme.FontBold(10.0F), BentoTheme.TextPrimary)
            lblHlBrand.Location = New Point(28, 1)
            lblHlBrand.AutoSize = True

            Dim lblHlSubTop As Label = BentoTheme.CreateLabel("Nilai Persediaan Aktif", BentoTheme.FontRegular(8.0F), BentoTheme.NavActiveText)
            lblHlSubTop.Location = New Point(0, 24)
            lblHlSubTop.Size = New Size(240, 18)
            hlBrandWrap.Controls.AddRange(New Control() {hlTopIcon, lblHlBrand, lblHlSubTop})

            Dim gpWrap As New Panel() With {.Dock = DockStyle.Fill, .BackColor = Color.Transparent}
            Dim lblGpTitle As Label = BentoTheme.CreateLabel("LABA KOTOR HARI INI", BentoTheme.FontSemiBold(7.5F), BentoTheme.NavActiveText)
            lblGpTitle.Dock = DockStyle.Top
            lblGpTitle.Height = 16
            lblGpTitle.TextAlign = ContentAlignment.TopRight
            _lblHighlightGrossProfit = BentoTheme.CreateLabel("Rp 0", BentoTheme.FontBold(11.5F), BentoTheme.TextPrimary)
            _lblHighlightGrossProfit.Dock = DockStyle.Fill
            _lblHighlightGrossProfit.TextAlign = ContentAlignment.TopRight
            gpWrap.Controls.Add(_lblHighlightGrossProfit)
            gpWrap.Controls.Add(lblGpTitle)

            _lblHighlightTotalUnits = BentoTheme.CreateLabel("Rp 0", BentoTheme.FontSemiBold(18.0F), BentoTheme.TextPrimary)
            _lblHighlightTotalUnits.Dock = DockStyle.Fill
            _lblHighlightTotalUnits.TextAlign = ContentAlignment.MiddleRight
            _lblHighlightTotalUnits.Padding = New Padding(34, 0, 2, 0)

            _lblHighlightBottomLeft = BentoTheme.CreateLabel("0 SKU • 0 Kategori", BentoTheme.FontSemiBold(8.0F), BentoTheme.NavActiveText)
            _lblHighlightBottomLeft.Dock = DockStyle.Fill
            _lblHighlightBottomLeft.TextAlign = ContentAlignment.BottomLeft
            _lblHighlightBottomLeft.AutoEllipsis = True

            _lblHighlightSubRight = BentoTheme.CreateLabel("0 Batch Aktif • 0 Expired", BentoTheme.FontSemiBold(8.0F), BentoTheme.TextPrimary)
            _lblHighlightSubRight.Dock = DockStyle.Fill
            _lblHighlightSubRight.TextAlign = ContentAlignment.BottomRight
            _lblHighlightSubRight.AutoEllipsis = True

            hlTable.Controls.Add(hlBrandWrap, 0, 0)
            hlTable.Controls.Add(gpWrap, 1, 0)
            hlTable.Controls.Add(_lblHighlightTotalUnits, 0, 1)
            hlTable.SetColumnSpan(_lblHighlightTotalUnits, 2)
            hlTable.Controls.Add(_lblHighlightBottomLeft, 0, 2)
            hlTable.Controls.Add(_lblHighlightSubRight, 1, 2)

            highlightCard.Controls.Add(hlTable)
            Dim dotsStrip As New PaginationDotsStrip() With {.Dock = DockStyle.Bottom, .Height = 18}
            col3Host.Controls.Add(highlightCard)
            col3Host.Controls.Add(dotsStrip)

            row2.Controls.Add(calCard, 0, 0)
            row2.Controls.Add(stackCol, 1, 0)
            row2.Controls.Add(col3Host, 2, 0)
            Return row2
        End Function

        Private Function BuildAdminRow3Kpis() As Control
            Dim row3 As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 0, 14),
                .ColumnCount = 4,
                .RowCount = 1,
                .BackColor = Color.Transparent
            }
            For i As Integer = 0 To 3
                row3.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            Next
            row3.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            row3.Controls.Add(CreateKpiCard("TOTAL STOK AKTIF", "0 SKU aktif • Porsi Rak: 0%", BentoIconKind.Box, SparklineMode.Line, New Single() {8, 12, 10, 14, 13, 18, 16}, _lblKpiTotalUnits, _lblKpiTotalCaption, New Padding(0, 0, 14, 0)), 0, 0)
            row3.Controls.Add(CreateKpiCard("OMZET HARI INI", "0 transaksi hari ini", BentoIconKind.Cart, SparklineMode.Line, New Single() {5, 9, 8, 12, 14, 13, 17}, _lblKpiTodayRevenue, _lblKpiTodayTxCaption, New Padding(0, 0, 14, 0)), 1, 0)
            row3.Controls.Add(CreateKpiCard("KRITIS H-7 (PROMO 30%)", "Diskon otomatis 30% di POS", BentoIconKind.Alert, SparklineMode.Bars, New Single() {3, 6, 4, 8, 5, 9, 4, 7}, _lblKpiH7, Nothing, New Padding(0, 0, 14, 0)), 2, 0)
            row3.Controls.Add(CreateKpiCard("PERINGATAN H-14 (15%)", "Diskon otomatis 15% di POS", BentoIconKind.Clock, SparklineMode.Line, New Single() {4, 6, 5, 7, 6, 5, 8}, _lblKpiH14, Nothing, New Padding(0)), 3, 0)

            Return row3
        End Function

        Private Function BuildAdminRow4Bottom() As Control
            Dim split As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0),
                .ColumnCount = 2,
                .RowCount = 1,
                .BackColor = Color.Transparent
            }
            split.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 67.0F))
            split.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 33.0F))
            split.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            Dim ewsCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 14, 0),
                .SurfaceColor = BentoTheme.CardSurface,
                .BorderColor = BentoTheme.CardBorder,
                .CornerRadius = 20,
                .BorderThickness = 1.0F,
                .Padding = New Padding(18, 14, 18, 16)
            }

            Dim headerBar As New Panel() With {.Dock = DockStyle.Top, .Height = 48, .BackColor = Color.Transparent}
            Dim titleStack As New Panel() With {.Dock = DockStyle.Fill, .BackColor = Color.Transparent}
            Dim lblMicro As Label = BentoTheme.CreateLabel("PANTAUAN KEDALUWARSA", BentoTheme.FontSemiBold(8.0F), BentoTheme.MicroHeaderText)
            lblMicro.Dock = DockStyle.Top
            lblMicro.Height = 16
            Dim lblTitle As Label = BentoTheme.CreateLabel("Pantauan Kedaluwarsa Batch", BentoTheme.FontSemiBold(11.5F), BentoTheme.TextPrimary)
            lblTitle.Dock = DockStyle.Top
            lblTitle.Height = 26
            titleStack.Controls.Add(lblTitle)
            titleStack.Controls.Add(lblMicro)

            Dim rightTools As New FlowLayoutPanel() With {
                .Dock = DockStyle.Right,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .WrapContents = False,
                .FlowDirection = FlowDirection.RightToLeft,
                .BackColor = Color.Transparent,
                .Padding = New Padding(8, 6, 0, 0)
            }

            _btnViewBarcode = New BentoButton() With {
                .Text = "Barcode",
                .StyleVariant = BentoButtonVariant.Outline,
                .CornerRadius = 10,
                .HorizontalPadding = 20,
                .Size = New Size(86, 32),
                .Font = BentoTheme.FontSemiBold(8.0F),
                .Margin = New Padding(8, 1, 0, 0)
            }
            AddHandler _btnViewBarcode.Click, AddressOf OnViewBarcodeClick

            Dim segContainer As New BentoCard() With {
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .SurfaceColor = BentoTheme.IconBadgeBg,
                .CornerRadius = 12,
                .BorderThickness = 0.0F,
                .Padding = New Padding(4, 3, 4, 3),
                .Margin = New Padding(0)
            }
            Dim segFlow As New FlowLayoutPanel() With {
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .WrapContents = False,
                .Dock = DockStyle.Fill,
                .BackColor = Color.Transparent
            }
            _btnFilterAll = CreateEwsFilterPill("Semua", "ALL")
            _btnFilterAll.IsActive = True
            _btnFilterExpired = CreateEwsFilterPill("Expired", "EXPIRED")
            _btnFilterH7 = CreateEwsFilterPill("H-7", "H-7")
            _btnFilterH14 = CreateEwsFilterPill("H-14", "H-14")
            _btnFilterH30 = CreateEwsFilterPill("H-30", "H-30")
            segFlow.Controls.AddRange(New Control() {_btnFilterAll, _btnFilterExpired, _btnFilterH7, _btnFilterH14, _btnFilterH30})
            segContainer.Controls.Add(segFlow)

            rightTools.Controls.Add(_btnViewBarcode)
            rightTools.Controls.Add(segContainer)
            headerBar.Controls.Add(titleStack)
            headerBar.Controls.Add(rightTools)

            Dim gridInner As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(6)
            }
            _dgvEws = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgvEws)
            ConfigureEwsColumns(_dgvEws)
            AddHandler _dgvEws.CellFormatting, Sub(s, e) FormatBatchGridCell(_dgvEws, e)
            AddHandler _dgvEws.CellDoubleClick, Sub(s, e) If e.RowIndex >= 0 Then OnViewBarcodeClick(s, EventArgs.Empty)
            gridInner.Controls.Add(_dgvEws)

            ewsCard.Controls.Add(gridInner)
            ewsCard.Controls.Add(headerBar)

            Dim donutCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0),
                .SurfaceColor = BentoTheme.CardSurface,
                .BorderColor = BentoTheme.CardBorder,
                .CornerRadius = 20,
                .BorderThickness = 1.0F,
                .Padding = New Padding(18, 14, 18, 14)
            }
            Dim donutHeader As New Panel() With {.Dock = DockStyle.Top, .Height = 46, .BackColor = Color.Transparent}
            Dim donutTitleWrap As New Panel() With {.Dock = DockStyle.Fill, .BackColor = Color.Transparent}
            Dim lblDonutSub As Label = BentoTheme.CreateLabel("KOMPOSISI", BentoTheme.FontSemiBold(8.0F), BentoTheme.MicroHeaderText)
            lblDonutSub.Dock = DockStyle.Top
            lblDonutSub.Height = 16
            Dim lblDonutTitle As Label = BentoTheme.CreateLabel("Kategori", BentoTheme.FontSemiBold(11.5F), BentoTheme.TextPrimary)
            lblDonutTitle.Dock = DockStyle.Top
            lblDonutTitle.Height = 26
            donutTitleWrap.Controls.Add(lblDonutTitle)
            donutTitleWrap.Controls.Add(lblDonutSub)

            Dim pieIcon As New BentoIconBadge() With {
                .IconKind = BentoIconKind.Pie,
                .IsCircular = True,
                .BgColor = Color.Transparent,
                .GlyphColor = ColorTranslator.FromHtml("#4B6B3A"),
                .Dock = DockStyle.Right,
                .Width = 30
            }
            donutHeader.Controls.Add(donutTitleWrap)
            donutHeader.Controls.Add(pieIcon)

            _donutChart = New CategoryDonutChart() With {
                .Dock = DockStyle.Fill,
                .HoleColor = BentoTheme.CardSurface,
                .CenterSubtitle = "Total Unit"
            }

            Dim alertFooter As New Panel() With {.Dock = DockStyle.Bottom, .Height = 32, .BackColor = Color.Transparent, .Padding = New Padding(0, 4, 0, 0)}
            _badgeReplenishBottom = New BentoBadge() With {.Text = "Perlu Isi Ulang: 0 SKU", .Dock = DockStyle.Fill, .CornerRadius = 11, .Font = BentoTheme.FontSemiBold(8.0F)}
            alertFooter.Controls.Add(_badgeReplenishBottom)

            donutCard.Controls.Add(_donutChart)
            donutCard.Controls.Add(alertFooter)
            donutCard.Controls.Add(donutHeader)

            split.Controls.Add(ewsCard, 0, 0)
            split.Controls.Add(donutCard, 1, 0)
            Return split
        End Function

        Private Sub RefreshAdminDashboard()
            Dim kpi As DashboardKpiModel = _dashboardService.GetDashboardKpis()
            Dim posToday As TodayPosSummaryModel = _dashboardService.GetTodayPosSummary(0)
            Dim allActiveBatches As List(Of InventoryBatchModel) = _dashboardService.GetEwsBatches("ALL")
            Dim allProductsCount As Integer = Math.Max(1, _adminService.GetAllProducts().Count)
            Dim lastMov As DateTime? = _dashboardService.GetLastMovementTime()

            Dim firstName As String = ExtractCleanFirstName(AppSession.CurrentFullName)
            Dim monthText As String = DateTime.Today.ToString("MMMM yyyy", CultureInfo.GetCultureInfo("id-ID"))

            _lblHeroGreeting.Text = $"Selamat pagi, {firstName}"
            _lblHeroSubtitle.Text = $"Ringkasan Stok, Kedaluwarsa & Penjualan • {monthText}"

            _badgeCalPill.Text = If(kpi.ReplenishmentAlertCount > 0, $"{kpi.ReplenishmentAlertCount} SKU Defisit", "Stok Aman")
            Dim updateLabel As String = If(lastMov.HasValue AndAlso lastMov.Value.Date = DateTime.Today, "Hari ini",
                                           If(lastMov.HasValue, lastMov.Value.ToString("dd MMM"), "Belum ada"))
            _lblCalStats.Text = $"{allActiveBatches.Count} batch  •  Update: {updateLabel}"
            _lblCalMonth.Text = $"<   Jadwal 7 Hari • {monthText}   >"

            Dim markerColors As New Dictionary(Of DateTime, Color)()
            For Each b As InventoryBatchModel In allActiveBatches
                Dim expDate As DateTime = b.ExpiryDate.Date
                If b.DaysRemaining <= 7 Then
                    markerColors(expDate) = BentoTheme.DestructiveButton
                ElseIf b.DaysRemaining <= 30 AndAlso Not markerColors.ContainsKey(expDate) Then
                    markerColors(expDate) = ColorTranslator.FromHtml("#D97706")
                End If
            Next
            _calendarStrip.SetExpiryMarkers(markerColors)

            _lblMiniBackroom.Text = $"{kpi.BackroomUnits:N0} unit"
            _lblMiniDisplay.Text = $"{kpi.DisplayShelfUnits:N0} unit"
            _lblMiniReplenish.Text = $"{kpi.ReplenishmentAlertCount} / {allProductsCount} SKU"

            _lblHighlightTotalUnits.Text = $"Rp {kpi.TotalActiveInventoryValue:N0}"
            If _lblHighlightGrossProfit IsNot Nothing Then
                _lblHighlightGrossProfit.Text = $"Rp {posToday.TotalGrossProfit:N0}"
            End If
            _lblHighlightBottomLeft.Text = $"{allProductsCount} SKU • {kpi.ActiveCategoryCount} Kategori"
            _lblHighlightSubRight.Text = $"Aktif: {allActiveBatches.Count} Batch | Exp: {kpi.ExpiredBatchCount}"

            Dim displayRatioPct As Decimal = If(kpi.TotalActiveUnits > 0, Math.Round((CDec(kpi.DisplayShelfUnits) / CDec(kpi.TotalActiveUnits)) * 100D, 0), 0D)
            _lblKpiTotalUnits.Text = kpi.TotalActiveUnits.ToString("N0")
            _lblKpiTotalCaption.Text = $"{allProductsCount} SKU aktif  •  Porsi Rak: {displayRatioPct:0}%"
            _lblKpiTodayRevenue.Text = $"Rp {posToday.TotalRevenue:N0}"
            _lblKpiTodayTxCaption.Text = $"{posToday.TransactionCount:N0} transaksi • Laba: Rp {posToday.TotalGrossProfit:N0}"
            _lblKpiH7.Text = kpi.CriticalH7Count.ToString()
            _lblKpiH14.Text = kpi.WarningH14Count.ToString()

            If kpi.ReplenishmentAlertCount > 0 Then
                _badgeReplenishBottom.Text = $"Perlu Isi Ulang: {kpi.ReplenishmentAlertCount} SKU di bawah min. rak"
                _badgeReplenishBottom.FillColor = BentoTheme.QuarantineBg
                _badgeReplenishBottom.BorderColor = BentoTheme.QuarantineBorder
                _badgeReplenishBottom.BadgeTextColor = BentoTheme.QuarantineText
            Else
                _badgeReplenishBottom.Text = "Stok Rak Toko: Semua SKU Aman"
                _badgeReplenishBottom.FillColor = BentoTheme.ReleasedBg
                _badgeReplenishBottom.BorderColor = BentoTheme.ReleasedBorder
                _badgeReplenishBottom.BadgeTextColor = BentoTheme.ReleasedText
            End If

            LoadEwsGrid(_activeEwsFilter)
            UpdateDonutChart(_donutChart)
        End Sub
#End Region

#Region "WAREHOUSE_STAFF Dashboard Layout & Data"
        Private Sub BuildWarehouseLayout()
            Dim root As New TableLayoutPanel() With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .ColumnCount = 1,
                .RowCount = 3,
                .BackColor = Color.Transparent,
                .Margin = New Padding(0)
            }
            root.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            root.RowStyles.Add(New RowStyle(SizeType.Absolute, 156.0F))
            root.RowStyles.Add(New RowStyle(SizeType.Absolute, 174.0F))
            root.RowStyles.Add(New RowStyle(SizeType.Absolute, 520.0F))

            root.Controls.Add(CreateHeroBanner(
                "SUSU LARIS KARAWANG • KONTROL GUDANG",
                "Inbound Barang", "⬡", Sub(s, e) RaiseEvent NavigateToReceivingRequested(Me, EventArgs.Empty),
                "Isi Ulang Rak", "⇄", Sub(s, e) RaiseEvent NavigateToReplenishmentRequested(Me, 0)), 0, 0)

            Dim kpiRow As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 0, 14),
                .ColumnCount = 4,
                .RowCount = 1,
                .BackColor = Color.Transparent
            }
            For i As Integer = 0 To 3
                kpiRow.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            Next
            kpiRow.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            kpiRow.Controls.Add(CreateKpiCard("STOK GUDANG", "Siap dipindah ke rak toko", BentoIconKind.Box, SparklineMode.Line, New Single() {10, 13, 12, 15, 16, 14, 18}, _lblWhBackroom, Nothing, New Padding(0, 0, 14, 0)), 0, 0)
            kpiRow.Controls.Add(CreateKpiCard("STOK RAK TOKO", "Stok aktif siap jual", BentoIconKind.Check, SparklineMode.Line, New Single() {8, 10, 9, 11, 10, 12, 11}, _lblWhDisplay, Nothing, New Padding(0, 0, 14, 0)), 1, 0)
            kpiRow.Controls.Add(CreateKpiCard("PERLU ISI ULANG (SKU)", "SKU di bawah minimum rak", BentoIconKind.Transfer, SparklineMode.Bars, New Single() {2, 4, 3, 5, 4, 6, 3}, _lblWhQueueCount, Nothing, New Padding(0, 0, 14, 0)), 2, 0)
            kpiRow.Controls.Add(CreateKpiCard("KRITIS KEDALUWARSA", "H-7: 0 | Expired: 0", BentoIconKind.Alert, SparklineMode.Bars, New Single() {1, 3, 2, 5, 4, 6, 3}, _lblWhCritical, _lblWhCriticalCap, New Padding(0)), 3, 0)

            Dim mainSplit As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0),
                .ColumnCount = 2,
                .RowCount = 1,
                .BackColor = Color.Transparent
            }
            mainSplit.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 55.0F))
            mainSplit.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 45.0F))
            mainSplit.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            ' Left 55%: Priority Replenishment Queue
            Dim queueCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 14, 0),
                .SurfaceColor = BentoTheme.CardSurface,
                .BorderColor = BentoTheme.CardBorder,
                .CornerRadius = 20,
                .BorderThickness = 1.0F,
                .Padding = New Padding(18, 14, 18, 16)
            }
            Dim qHdr As New Panel() With {.Dock = DockStyle.Top, .Height = 46, .BackColor = Color.Transparent}
            Dim qTitle As Label = BentoTheme.CreateLabel("Antrean Isi Ulang Rak (Gudang → Rak Toko)", BentoTheme.FontSemiBold(11.0F), BentoTheme.TextPrimary)
            qTitle.Dock = DockStyle.Fill
            qTitle.TextAlign = ContentAlignment.MiddleLeft

            _btnWhTransferFefo = New BentoButton() With {
                .Text = "Isi Rak →",
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .CornerRadius = 10,
                .Dock = DockStyle.Right,
                .Size = New Size(156, 36)
            }
            AddHandler _btnWhTransferFefo.Click, AddressOf OnWarehouseQuickTransferClick
            qHdr.Controls.Add(_btnWhTransferFefo)
            qHdr.Controls.Add(qTitle)

            Dim qGridWrap As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(6)
            }
            _dgvWhReplenish = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgvWhReplenish)
            qGridWrap.Controls.Add(_dgvWhReplenish)
            queueCard.Controls.Add(qGridWrap)
            queueCard.Controls.Add(qHdr)

            ' Right 45%: Top EWS Alert List + Bottom Category Donut
            Dim rightSplit As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0),
                .ColumnCount = 1,
                .RowCount = 2,
                .BackColor = Color.Transparent
            }
            rightSplit.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            rightSplit.RowStyles.Add(New RowStyle(SizeType.Percent, 56.0F))
            rightSplit.RowStyles.Add(New RowStyle(SizeType.Percent, 44.0F))

            Dim ewsRightCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 0, 12),
                .SurfaceColor = BentoTheme.CardSurface,
                .BorderColor = BentoTheme.CardBorder,
                .CornerRadius = 20,
                .BorderThickness = 1.0F,
                .Padding = New Padding(16, 12, 16, 12)
            }
            Dim lblWhEwsTitle As Label = BentoTheme.CreateLabel("Barang Mendekati Kedaluwarsa (<= 14 Hari)", BentoTheme.FontSemiBold(10.0F), BentoTheme.TextPrimary)
            lblWhEwsTitle.Dock = DockStyle.Top
            lblWhEwsTitle.Height = 28

            Dim whEwsGridWrap As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(6)
            }
            _dgvWhEwsAlerts = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgvWhEwsAlerts)
            AddHandler _dgvWhEwsAlerts.CellFormatting, Sub(s, e) FormatBatchGridCell(_dgvWhEwsAlerts, e)
            whEwsGridWrap.Controls.Add(_dgvWhEwsAlerts)
            ewsRightCard.Controls.Add(whEwsGridWrap)
            ewsRightCard.Controls.Add(lblWhEwsTitle)

            Dim whDonutCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0),
                .SurfaceColor = BentoTheme.CardSurface,
                .BorderColor = BentoTheme.CardBorder,
                .CornerRadius = 20,
                .BorderThickness = 1.0F,
                .Padding = New Padding(16, 10, 16, 10)
            }
            Dim lblWhDonut As Label = BentoTheme.CreateLabel("Komposisi Stok Gudang & Rak", BentoTheme.FontSemiBold(10.0F), BentoTheme.TextPrimary)
            lblWhDonut.Dock = DockStyle.Top
            lblWhDonut.Height = 24
            _whDonutChart = New CategoryDonutChart() With {.Dock = DockStyle.Fill, .HoleColor = BentoTheme.CardSurface, .CenterSubtitle = "Unit Aktif"}
            whDonutCard.Controls.Add(_whDonutChart)
            whDonutCard.Controls.Add(lblWhDonut)

            rightSplit.Controls.Add(ewsRightCard, 0, 0)
            rightSplit.Controls.Add(whDonutCard, 0, 1)

            mainSplit.Controls.Add(queueCard, 0, 0)
            mainSplit.Controls.Add(rightSplit, 1, 0)

            root.Controls.Add(kpiRow, 0, 1)
            root.Controls.Add(mainSplit, 0, 2)
            Controls.Add(root)
        End Sub

        Private Sub RefreshWarehouseDashboard()
            Dim kpi As DashboardKpiModel = _dashboardService.GetDashboardKpis()
            Dim needs As List(Of ReplenishmentNeedModel) = _dashboardService.GetReplenishmentNeeds()
            Dim ewsAlerts As List(Of InventoryBatchModel) = _dashboardService.GetEwsBatches("ALL").
                Where(Function(b) b.DaysRemaining <= 14).ToList()

            Dim firstName As String = ExtractCleanFirstName(AppSession.CurrentFullName)
            Dim monthText As String = DateTime.Today.ToString("MMMM yyyy", CultureInfo.GetCultureInfo("id-ID"))

            _lblHeroGreeting.Text = $"Selamat pagi, {firstName}"
            _lblHeroSubtitle.Text = $"Kontrol Gudang, Antrean Isi Ulang Rak & Pengawasan Kedaluwarsa • {monthText}"

            _lblWhBackroom.Text = kpi.BackroomUnits.ToString("N0")
            _lblWhDisplay.Text = kpi.DisplayShelfUnits.ToString("N0")
            _lblWhQueueCount.Text = needs.Count.ToString()
            _lblWhCritical.Text = (kpi.CriticalH7Count + kpi.ExpiredBatchCount).ToString()
            _lblWhCriticalCap.Text = $"H-7: {kpi.CriticalH7Count}  |  Expired: {kpi.ExpiredBatchCount}"

            _dgvWhReplenish.DataSource = Nothing
            _dgvWhReplenish.AutoGenerateColumns = False
            _dgvWhReplenish.Columns.Clear()
            _dgvWhReplenish.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "SkuCode", .DataPropertyName = "SkuCode", .HeaderText = "SKU", .FillWeight = 16})
            _dgvWhReplenish.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ProductName", .DataPropertyName = "ProductName", .HeaderText = "PRODUK", .FillWeight = 30})
            _dgvWhReplenish.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "DisplayStockAvailable", .DataPropertyName = "DisplayStockAvailable", .HeaderText = "RAK", .FillWeight = 10})
            _dgvWhReplenish.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "MinDisplayStock", .DataPropertyName = "MinDisplayStock", .HeaderText = "MIN", .FillWeight = 10})
            _dgvWhReplenish.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "DeficitQty", .DataPropertyName = "DeficitQty", .HeaderText = "DEFISIT", .FillWeight = 11})
            _dgvWhReplenish.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "BackroomStockAvailable", .DataPropertyName = "BackroomStockAvailable", .HeaderText = "GUDANG", .FillWeight = 11})
            _dgvWhReplenish.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "EarliestBackroomExpiry", .DataPropertyName = "EarliestBackroomExpiry", .HeaderText = "FEFO EXP", .FillWeight = 12, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "yyyy-MM-dd"}})
            _dgvWhReplenish.DataSource = needs
            _btnWhTransferFefo.Enabled = (needs.Count > 0)

            _dgvWhEwsAlerts.DataSource = Nothing
            _dgvWhEwsAlerts.AutoGenerateColumns = False
            _dgvWhEwsAlerts.Columns.Clear()
            _dgvWhEwsAlerts.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "SkuCode", .DataPropertyName = "SkuCode", .HeaderText = "SKU", .FillWeight = 18})
            _dgvWhEwsAlerts.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "BatchNumber", .DataPropertyName = "BatchNumber", .HeaderText = "BATCH", .FillWeight = 22})
            _dgvWhEwsAlerts.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "LocationType", .DataPropertyName = "LocationType", .HeaderText = "AREA", .FillWeight = 16})
            _dgvWhEwsAlerts.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "DaysRemaining", .DataPropertyName = "DaysRemaining", .HeaderText = "HARI", .FillWeight = 12})
            _dgvWhEwsAlerts.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "QtyOnHand", .DataPropertyName = "QtyOnHand", .HeaderText = "QTY", .FillWeight = 12})
            _dgvWhEwsAlerts.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "PromoLabel", .DataPropertyName = "PromoLabel", .HeaderText = "STATUS", .FillWeight = 20})
            _dgvWhEwsAlerts.DataSource = ewsAlerts

            UpdateDonutChart(_whDonutChart)
        End Sub

        Private Sub OnWarehouseQuickTransferClick(sender As Object, e As EventArgs)
            Dim selectedProductId As Integer = 0
            If _dgvWhReplenish.SelectedRows.Count > 0 Then
                Dim row As ReplenishmentNeedModel = TryCast(_dgvWhReplenish.SelectedRows(0).DataBoundItem, ReplenishmentNeedModel)
                If row IsNot Nothing Then selectedProductId = row.ProductId
            End If
            RaiseEvent NavigateToReplenishmentRequested(Me, selectedProductId)
        End Sub
#End Region

#Region "CASHIER Dashboard Layout & Data"
        Private Sub BuildCashierLayout()
            Dim root As New TableLayoutPanel() With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .ColumnCount = 1,
                .RowCount = 3,
                .BackColor = Color.Transparent,
                .Margin = New Padding(0)
            }
            root.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            root.RowStyles.Add(New RowStyle(SizeType.Absolute, 156.0F))
            root.RowStyles.Add(New RowStyle(SizeType.Absolute, 174.0F))
            root.RowStyles.Add(New RowStyle(SizeType.Absolute, 500.0F))

            root.Controls.Add(CreateHeroBanner(
                "SUSU LARIS KARAWANG • OPERASIONAL KASIR",
                "Buka Kasir", "⚡", Sub(s, e) RaiseEvent NavigateToPosRequested(Me, EventArgs.Empty),
                "Tutup Shift", "◷", Sub(s, e) RaiseEvent NavigateToShiftClosingRequested(Me, EventArgs.Empty)), 0, 0)

            Dim kpiRow As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 0, 14),
                .ColumnCount = 4,
                .RowCount = 1,
                .BackColor = Color.Transparent
            }
            For i As Integer = 0 To 3
                kpiRow.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            Next
            kpiRow.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            kpiRow.Controls.Add(CreateKpiCard("OMZET SHIFT SAYA", "Penjualan shift hari ini", BentoIconKind.Cart, SparklineMode.Line, New Single() {6, 8, 11, 10, 14, 13, 17}, _lblCsRevenue, Nothing, New Padding(0, 0, 14, 0)), 0, 0)
            kpiRow.Controls.Add(CreateKpiCard("JUMLAH TRANSAKSI HARI INI", "Total struk selesai", BentoIconKind.Check, SparklineMode.Bars, New Single() {4, 6, 5, 7, 8, 6, 9}, _lblCsTxCount, Nothing, New Padding(0, 0, 14, 0)), 1, 0)
            kpiRow.Controls.Add(CreateKpiCard("ITEM PROMO H-7 (-30%) DI RAK", "Prioritas upselling diskon 30%", BentoIconKind.Alert, SparklineMode.Bars, New Single() {2, 5, 3, 6, 4, 5, 4}, _lblCsPromoH7, Nothing, New Padding(0, 0, 14, 0)), 2, 0)
            kpiRow.Controls.Add(CreateKpiCard("ITEM PROMO H-14 (-15%) DI RAK", "Prioritas upselling diskon 15%", BentoIconKind.Clock, SparklineMode.Line, New Single() {3, 4, 5, 4, 6, 5, 7}, _lblCsPromoH14, Nothing, New Padding(0)), 3, 0)

            Dim mainSplit As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0),
                .ColumnCount = 2,
                .RowCount = 1,
                .BackColor = Color.Transparent
            }
            mainSplit.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 58.0F))
            mainSplit.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 42.0F))
            mainSplit.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            ' Left 58%: Promo Near-Expiry Rack Items for Upselling
            Dim promoCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 14, 0),
                .SurfaceColor = BentoTheme.CardSurface,
                .BorderColor = BentoTheme.CardBorder,
                .CornerRadius = 20,
                .BorderThickness = 1.0F,
                .Padding = New Padding(18, 14, 18, 16)
            }
            Dim promoTitle As Label = BentoTheme.CreateLabel("Barang Promo Mendekati Kedaluwarsa (Prioritas Tawarkan ke Pembeli)", BentoTheme.FontSemiBold(10.5F), BentoTheme.TextPrimary)
            promoTitle.Dock = DockStyle.Top
            promoTitle.Height = 36

            Dim promoGridWrap As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(6)
            }
            _dgvCsPromoRack = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgvCsPromoRack)
            AddHandler _dgvCsPromoRack.CellFormatting, Sub(s, e) BentoGridHelper.FormatStatusCell(_dgvCsPromoRack, e, "PromoLabel")
            promoGridWrap.Controls.Add(_dgvCsPromoRack)
            promoCard.Controls.Add(promoGridWrap)
            promoCard.Controls.Add(promoTitle)

            ' Right 42%: 5 Last Cashier Transactions + Reprint Struk
            Dim recentCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0),
                .SurfaceColor = BentoTheme.CardSurface,
                .BorderColor = BentoTheme.CardBorder,
                .CornerRadius = 20,
                .BorderThickness = 1.0F,
                .Padding = New Padding(18, 14, 18, 16)
            }
            Dim recHdr As New Panel() With {.Dock = DockStyle.Top, .Height = 42, .BackColor = Color.Transparent}
            Dim recTitle As Label = BentoTheme.CreateLabel("5 Transaksi Terakhir Kasir Ini", BentoTheme.FontSemiBold(10.5F), BentoTheme.TextPrimary)
            recTitle.Dock = DockStyle.Fill
            recTitle.TextAlign = ContentAlignment.MiddleLeft

            _btnCsReprint = New BentoButton() With {
                .Text = "Reprint Struk",
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .CornerRadius = 10,
                .Dock = DockStyle.Right,
                .Size = New Size(134, 34)
            }
            AddHandler _btnCsReprint.Click, AddressOf OnCashierReprintClick
            recHdr.Controls.Add(_btnCsReprint)
            recHdr.Controls.Add(recTitle)

            Dim recGridWrap As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(6)
            }
            _dgvCsRecentSales = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgvCsRecentSales)
            recGridWrap.Controls.Add(_dgvCsRecentSales)
            recentCard.Controls.Add(recGridWrap)
            recentCard.Controls.Add(recHdr)

            mainSplit.Controls.Add(promoCard, 0, 0)
            mainSplit.Controls.Add(recentCard, 1, 0)

            root.Controls.Add(kpiRow, 0, 1)
            root.Controls.Add(mainSplit, 0, 2)
            Controls.Add(root)
        End Sub

        Private Sub RefreshCashierDashboard()
            Dim mySummary As TodayPosSummaryModel = _dashboardService.GetTodayPosSummary(AppSession.CurrentUserId)
            Dim promoItems As List(Of NearExpiryPromoShelfModel) = _dashboardService.GetNearExpiryPromoShelfItems()
            Dim recentSales As List(Of PosSaleModel) = _dashboardService.GetRecentSalesByCashier(AppSession.CurrentUserId, 5)

            Dim firstName As String = ExtractCleanFirstName(AppSession.CurrentFullName)
            Dim monthText As String = DateTime.Today.ToString("MMMM yyyy", CultureInfo.GetCultureInfo("id-ID"))

            _lblHeroGreeting.Text = $"Selamat pagi, {firstName}"
            _lblHeroSubtitle.Text = $"Operasional Kasir, Target Shift & Daftar Barang Promo • {monthText}"

            _lblCsRevenue.Text = $"Rp {mySummary.TotalRevenue:N0}"
            _lblCsTxCount.Text = mySummary.TransactionCount.ToString("N0")
            _lblCsPromoH7.Text = promoItems.Where(Function(p) p.DiscountPercent = 30D).Count().ToString()
            _lblCsPromoH14.Text = promoItems.Where(Function(p) p.DiscountPercent = 15D).Count().ToString()

            _dgvCsPromoRack.DataSource = Nothing
            _dgvCsPromoRack.AutoGenerateColumns = False
            _dgvCsPromoRack.Columns.Clear()
            _dgvCsPromoRack.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "SkuCode", .DataPropertyName = "SkuCode", .HeaderText = "SKU", .FillWeight = 14})
            _dgvCsPromoRack.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ProductName", .DataPropertyName = "ProductName", .HeaderText = "PRODUK", .FillWeight = 28})
            _dgvCsPromoRack.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "LocationCode", .DataPropertyName = "LocationCode", .HeaderText = "RAK", .FillWeight = 12})
            _dgvCsPromoRack.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "NormalPrice", .DataPropertyName = "NormalPrice", .HeaderText = "NORMAL", .FillWeight = 12, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "N0"}})
            _dgvCsPromoRack.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "PromoPrice", .DataPropertyName = "PromoPrice", .HeaderText = "PROMO", .FillWeight = 12, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "N0"}})
            _dgvCsPromoRack.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "QtyOnHand", .DataPropertyName = "QtyOnHand", .HeaderText = "QTY", .FillWeight = 8})
            _dgvCsPromoRack.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "PromoLabel", .DataPropertyName = "PromoLabel", .HeaderText = "DISKON", .FillWeight = 14})
            _dgvCsPromoRack.DataSource = promoItems

            _dgvCsRecentSales.DataSource = Nothing
            _dgvCsRecentSales.AutoGenerateColumns = False
            _dgvCsRecentSales.Columns.Clear()
            _dgvCsRecentSales.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "InvoiceNo", .DataPropertyName = "InvoiceNo", .HeaderText = "NO. INVOICE", .FillWeight = 32})
            _dgvCsRecentSales.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "SaleDate", .DataPropertyName = "SaleDate", .HeaderText = "JAM", .FillWeight = 24, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "HH:mm:ss"}})
            _dgvCsRecentSales.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "PaymentMethod", .DataPropertyName = "PaymentMethod", .HeaderText = "BAYAR", .FillWeight = 16})
            _dgvCsRecentSales.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "GrandTotalAmount", .DataPropertyName = "GrandTotalAmount", .HeaderText = "TOTAL", .FillWeight = 28, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "N0"}})
            _dgvCsRecentSales.DataSource = recentSales
            _btnCsReprint.Enabled = (recentSales.Count > 0)
        End Sub

        Private Sub OnCashierReprintClick(sender As Object, e As EventArgs)
            If _dgvCsRecentSales.SelectedRows.Count = 0 Then
                MessageBox.Show("Pilih salah satu transaksi terakhir untuk dicetak ulang.", "Reprint Struk", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If
            Dim hdr As PosSaleModel = TryCast(_dgvCsRecentSales.SelectedRows(0).DataBoundItem, PosSaleModel)
            If hdr Is Nothing Then Return
            Dim fullSale As PosSaleModel = _dashboardService.GetSaleDetailById(hdr.SaleId)
            If fullSale Is Nothing Then Return
            Using modal As New FrmReceiptModal(fullSale)
                modal.ShowDialog(FindForm())
            End Using
        End Sub
#End Region

#Region "Shared Helpers & Custom Controls"
        Private Shared Function CreateSeparateMiniCard(
            title As String,
            icon As BentoIconKind,
            ByRef valueLabel As Label,
            margin As Padding
        ) As Control
            Dim mini As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .Margin = margin,
                .SurfaceColor = BentoTheme.CardSurface,
                .BorderColor = BentoTheme.CardBorder,
                .CornerRadius = 16,
                .BorderThickness = 1.0F,
                .Padding = New Padding(14, 8, 14, 8)
            }

            Dim badge As New BentoIconBadge() With {
                .IconKind = icon,
                .IsCircular = True,
                .BgColor = BentoTheme.IconBadgeBg,
                .GlyphColor = BentoTheme.IconBadgeGlyph,
                .Size = New Size(32, 32),
                .Location = New Point(14, 12)
            }

            Dim lblTitle As Label = BentoTheme.CreateLabel(title, BentoTheme.FontSemiBold(7.5F), BentoTheme.MicroHeaderText)
            lblTitle.Location = New Point(56, 8)
            lblTitle.Size = New Size(210, 16)
            lblTitle.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right
            lblTitle.AutoEllipsis = True

            valueLabel = BentoTheme.CreateLabel("0", BentoTheme.FontSemiBold(12.5F), BentoTheme.TextPrimary)
            valueLabel.Location = New Point(56, 25)
            valueLabel.Size = New Size(210, 24)
            valueLabel.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right

            mini.Controls.Add(badge)
            mini.Controls.Add(lblTitle)
            mini.Controls.Add(valueLabel)
            Return mini
        End Function

        Private Shared Function CreateKpiCard(
            title As String,
            caption As String,
            icon As BentoIconKind,
            sparkMode As SparklineMode,
            sparkValues As Single(),
            ByRef valueLabel As Label,
            ByRef captionLabelRef As Label,
            margin As Padding
        ) As Control
            Dim card As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .Margin = margin,
                .SurfaceColor = BentoTheme.CardSurface,
                .BorderColor = BentoTheme.CardBorder,
                .CornerRadius = 20,
                .BorderThickness = 1.0F,
                .Padding = New Padding(16, 12, 16, 10)
            }

            Dim layout As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 1,
                .RowCount = 5,
                .BackColor = Color.Transparent
            }
            layout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            layout.RowStyles.Add(New RowStyle(SizeType.Absolute, 34.0F))
            layout.RowStyles.Add(New RowStyle(SizeType.Absolute, 18.0F))
            layout.RowStyles.Add(New RowStyle(SizeType.Absolute, 34.0F))
            layout.RowStyles.Add(New RowStyle(SizeType.Absolute, 32.0F))
            layout.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            Dim iconHost As New Panel() With {.Dock = DockStyle.Fill, .BackColor = Color.Transparent}
            Dim iconBadge As New BentoIconBadge() With {
                .IconKind = icon,
                .IsCircular = True,
                .BgColor = BentoTheme.IconBadgeBg,
                .GlyphColor = BentoTheme.IconBadgeGlyph,
                .Size = New Size(30, 30),
                .Location = New Point(0, 0)
            }
            iconHost.Controls.Add(iconBadge)

            Dim lblTitle As Label = BentoTheme.CreateLabel(title, BentoTheme.FontSemiBold(8.0F), BentoTheme.MicroHeaderText)
            lblTitle.Dock = DockStyle.Fill
            lblTitle.TextAlign = ContentAlignment.BottomLeft
            lblTitle.AutoEllipsis = True

            valueLabel = BentoTheme.CreateLabel("0", BentoTheme.FontSemiBold(17.5F), BentoTheme.TextPrimary)
            valueLabel.Dock = DockStyle.Fill
            valueLabel.TextAlign = ContentAlignment.MiddleLeft
            valueLabel.AutoEllipsis = True

            Dim spark As New MiniSparklineControl() With {
                .Mode = sparkMode,
                .AccentColor = BentoTheme.SparklineGreen,
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 4, 0, 4)
            }
            spark.SetValues(sparkValues)

            Dim lblCap As Label = BentoTheme.CreateLabel(caption, BentoTheme.FontRegular(8.5F), BentoTheme.TextSecondary)
            lblCap.Dock = DockStyle.Fill
            lblCap.TextAlign = ContentAlignment.MiddleLeft
            lblCap.AutoEllipsis = True
            captionLabelRef = lblCap

            layout.Controls.Add(iconHost, 0, 0)
            layout.Controls.Add(lblTitle, 0, 1)
            layout.Controls.Add(valueLabel, 0, 2)
            layout.Controls.Add(spark, 0, 3)
            layout.Controls.Add(lblCap, 0, 4)

            card.Controls.Add(layout)
            Return card
        End Function

        Private Function CreateEwsFilterPill(labelText As String, filterCode As String) As BentoButton
            Dim btn As New BentoButton() With {
                .Text = labelText,
                .StyleVariant = BentoButtonVariant.SegmentedTab,
                .CornerRadius = 9,
                .HorizontalPadding = 16,
                .Size = New Size(52, 26),
                .Font = BentoTheme.FontSemiBold(8.0F),
                .Margin = New Padding(2, 0, 2, 0)
            }
            AddHandler btn.Click, Sub(s, e)
                                      _activeEwsFilter = filterCode
                                      SyncEwsFilterPills(filterCode)
                                      LoadEwsGrid(filterCode)
                                  End Sub
            Return btn
        End Function

        Private Sub SyncEwsFilterPills(filterCode As String)
            _btnFilterAll.IsActive = (filterCode = "ALL")
            _btnFilterExpired.IsActive = (filterCode = "EXPIRED")
            _btnFilterH7.IsActive = (filterCode = "H-7")
            _btnFilterH14.IsActive = (filterCode = "H-14")
            _btnFilterH30.IsActive = (filterCode = "H-30")
        End Sub

        Private Shared Sub ConfigureEwsColumns(dgv As DataGridView)
            dgv.AutoGenerateColumns = False
            dgv.Columns.Clear()

            dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "SkuCode", .DataPropertyName = "SkuCode", .HeaderText = "SKU", .AutoSizeMode = DataGridViewAutoSizeColumnMode.None, .Width = 88})
            dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ProductName", .DataPropertyName = "ProductName", .HeaderText = "PRODUK", .AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, .MinimumWidth = 150})
            dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "BatchNumber", .DataPropertyName = "BatchNumber", .HeaderText = "BATCH", .AutoSizeMode = DataGridViewAutoSizeColumnMode.None, .Width = 104})
            dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "LocationType", .DataPropertyName = "LocationType", .HeaderText = "LOKASI", .AutoSizeMode = DataGridViewAutoSizeColumnMode.None, .Width = 92, .DefaultCellStyle = New DataGridViewCellStyle With {.Alignment = DataGridViewContentAlignment.MiddleCenter}, .HeaderCell = New DataGridViewColumnHeaderCell With {.Style = New DataGridViewCellStyle With {.Alignment = DataGridViewContentAlignment.MiddleCenter}}})
            dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "DaysRemaining", .DataPropertyName = "DaysRemaining", .HeaderText = "SISA HARI", .AutoSizeMode = DataGridViewAutoSizeColumnMode.None, .Width = 74, .DefaultCellStyle = New DataGridViewCellStyle With {.Alignment = DataGridViewContentAlignment.MiddleCenter}})
            dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "QtyOnHand", .DataPropertyName = "QtyOnHand", .HeaderText = "QTY", .AutoSizeMode = DataGridViewAutoSizeColumnMode.None, .Width = 58, .DefaultCellStyle = New DataGridViewCellStyle With {.Alignment = DataGridViewContentAlignment.MiddleCenter}})
            dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "PromoLabel", .DataPropertyName = "PromoLabel", .HeaderText = "STATUS", .AutoSizeMode = DataGridViewAutoSizeColumnMode.None, .Width = 92, .DefaultCellStyle = New DataGridViewCellStyle With {.Alignment = DataGridViewContentAlignment.MiddleCenter}})
        End Sub

        Private Shared Sub FormatBatchGridCell(dgv As DataGridView, e As DataGridViewCellFormattingEventArgs)
            If e.RowIndex < 0 OrElse e.ColumnIndex < 0 OrElse e.Value Is Nothing Then Return
            Dim colName As String = dgv.Columns(e.ColumnIndex).Name

            If colName = "LocationType" Then
                Dim rawArea As String = e.Value.ToString()
                If String.Equals(rawArea, "DISPLAY_SHELF", StringComparison.OrdinalIgnoreCase) Then
                    e.Value = "RAK TOKO"
                ElseIf String.Equals(rawArea, "BACKROOM", StringComparison.OrdinalIgnoreCase) Then
                    e.Value = "GUDANG"
                End If
                e.FormattingApplied = True
            ElseIf colName = "PromoLabel" Then
                Dim rawStatus As String = e.Value.ToString()
                Select Case rawStatus
                    Case "PROMO H-7 (-30%)" : e.Value = "H-7 (-30%)"
                    Case "PROMO H-14 (-15%)" : e.Value = "H-14 (-15%)"
                    Case "PANTAUAN H-30" : e.Value = "H-30"
                End Select
                e.FormattingApplied = True
            End If

            BentoGridHelper.FormatStatusCell(dgv, e, "LocationType", "PromoLabel")
        End Sub

        Private Sub LoadEwsGrid(filterCode As String)
            If _dgvEws Is Nothing Then Return
            _currentBatches = _dashboardService.GetEwsBatches(filterCode)
            _dgvEws.DataSource = _currentBatches
        End Sub

        Private Sub UpdateDonutChart(chart As CategoryDonutChart)
            If chart Is Nothing Then Return
            Dim comp As List(Of CategoryStockSummaryModel) = _dashboardService.GetCategoryComposition()
            Dim colorMap As New Dictionary(Of String, Color)(StringComparer.OrdinalIgnoreCase) From {
                {"UHT_KOTAK", BentoTheme.CatSlurry},
                {"PLANT_BASED", BentoTheme.CatAcid},
                {"SUSU_BOTOL", BentoTheme.CatSolvent},
                {"SUSU_KENTAL_STERIL", BentoTheme.CatConsumable},
                {"SUSU_UHT", ColorTranslator.FromHtml("#9CD966")},
                {"MI_INSTAN", ColorTranslator.FromHtml("#4A7D38")},
                {"SAUS_KEMASAN", ColorTranslator.FromHtml("#7392A3")},
                {"MAKANAN_RINGAN", ColorTranslator.FromHtml("#D4A446")}
            }

            Dim slices As New List(Of DonutSlice)()
            For Each c As CategoryStockSummaryModel In comp
                If c.TotalUnits <= 0 Then Continue For
                Dim col As Color = If(colorMap.ContainsKey(c.CategoryCode), colorMap(c.CategoryCode), BentoTheme.IconBadgeGlyph)
                slices.Add(New DonutSlice With {
                    .Label = c.CategoryName,
                    .Count = c.TotalUnits,
                    .SliceColor = col
                })
            Next
            chart.SetData(slices)
        End Sub

        Private Sub OnViewBarcodeClick(sender As Object, e As EventArgs)
            If _dgvEws Is Nothing OrElse _dgvEws.SelectedRows.Count = 0 Then
                MessageBox.Show("Pilih baris batch terlebih dahulu untuk melihat barcode.", "Pilih Batch",
                                MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If
            Dim batch As InventoryBatchModel = TryCast(_dgvEws.SelectedRows(0).DataBoundItem, InventoryBatchModel)
            If batch Is Nothing Then Return
            Using modal As New FrmBarcodeModal(batch)
                modal.ShowDialog(FindForm())
            End Using
        End Sub

        Private Sub OnExportEwsExcel(sender As Object, e As EventArgs)
            Using sfd As New SaveFileDialog() With {
                .Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                .FileName = $"SusuLarisKRW_EWS_{DateTime.Now:yyyyMMdd_HHmm}.xlsx",
                .Title = "Export Laporan EWS & Batch FEFO"
            }
                If sfd.ShowDialog(FindForm()) = DialogResult.OK Then
                    _exportService.ExportEwsBatchesToExcel(_currentBatches, sfd.FileName)
                    MessageBox.Show($"Laporan EWS berhasil diekspor ke:{Environment.NewLine}{sfd.FileName}",
                                    "Export Selesai", MessageBoxButtons.OK, MessageBoxIcon.Information)
                End If
            End Using
        End Sub

        Private Class CalendarWeekStrip
            Inherits Control

            Private _expiryMarkers As New Dictionary(Of DateTime, Color)()

            Public Sub New()
                SetStyle(ControlStyles.UserPaint Or ControlStyles.AllPaintingInWmPaint Or
                         ControlStyles.OptimizedDoubleBuffer Or ControlStyles.ResizeRedraw Or
                         ControlStyles.SupportsTransparentBackColor, True)
                BackColor = Color.Transparent
            End Sub

            Public Sub SetExpiryMarkers(markers As Dictionary(Of DateTime, Color))
                _expiryMarkers = If(markers, New Dictionary(Of DateTime, Color)())
                Invalidate()
            End Sub

            Protected Overrides Sub OnPaint(e As PaintEventArgs)
                Dim g As Graphics = e.Graphics
                g.SmoothingMode = SmoothingMode.AntiAlias
                g.PixelOffsetMode = PixelOffsetMode.HighQuality
                g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit

                Dim startDate As DateTime = DateTime.Today.AddDays(-3)
                Dim cellW As Single = Width / 7.0F
                Dim dayFont As Font = BentoTheme.FontSemiBold(7.0F)
                Dim numFont As Font = BentoTheme.FontSemiBold(9.5F)

                For i As Integer = 0 To 6
                    Dim d As DateTime = startDate.AddDays(i)
                    Dim cx As Single = i * cellW + cellW / 2.0F
                    Dim isToday As Boolean = (d.Date = DateTime.Today)

                    TextRenderer.DrawText(
                        g,
                        d.ToString("ddd", CultureInfo.GetCultureInfo("id-ID")).ToUpperInvariant(),
                        dayFont,
                        New Rectangle(CInt(i * cellW), 2, CInt(cellW), 16),
                        BentoTheme.TextSecondary,
                        TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter Or TextFormatFlags.NoPrefix
                    )

                    Dim circleSize As Single = 34.0F
                    Dim circleRect As New RectangleF(cx - circleSize / 2.0F, 21.0F, circleSize, circleSize)
                    Dim fillCol As Color = If(isToday, BentoTheme.CalendarTodayBg, BentoTheme.IconBadgeBg)
                    Using b As New SolidBrush(fillCol)
                        g.FillEllipse(b, circleRect)
                    End Using

                    TextRenderer.DrawText(
                        g,
                        d.Day.ToString(),
                        If(isToday, BentoTheme.FontBold(9.5F), numFont),
                        Rectangle.Round(circleRect),
                        If(isToday, ColorTranslator.FromHtml("#14260E"), BentoTheme.TextPrimary),
                        TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter Or TextFormatFlags.NoPrefix
                    )

                    Dim markerColor As Color
                    If _expiryMarkers.TryGetValue(d.Date, markerColor) Then
                        Using dotBrush As New SolidBrush(markerColor)
                            g.FillEllipse(dotBrush, cx - 3.0F, 58.0F, 6.0F, 6.0F)
                        End Using
                    End If
                Next
            End Sub
        End Class

        Private Class PaginationDotsStrip
            Inherits Control

            Public Sub New()
                SetStyle(ControlStyles.UserPaint Or ControlStyles.AllPaintingInWmPaint Or
                         ControlStyles.OptimizedDoubleBuffer Or ControlStyles.SupportsTransparentBackColor, True)
                BackColor = Color.Transparent
            End Sub

            Protected Overrides Sub OnPaint(e As PaintEventArgs)
                Dim g As Graphics = e.Graphics
                g.SmoothingMode = SmoothingMode.AntiAlias

                Dim totalW As Single = 16.0F + 6.0F + 5.0F + 6.0F + 5.0F
                Dim startX As Single = (Width - totalW) / 2.0F
                Dim y As Single = (Height - 5.0F) / 2.0F

                Using activePath As GraphicsPath = BentoTheme.CreateRoundedRectPath(New RectangleF(startX, y, 16.0F, 5.0F), 2.5F)
                    Using b As New SolidBrush(BentoTheme.PrimaryForest)
                        g.FillPath(b, activePath)
                    End Using
                End Using

                Using dotBrush As New SolidBrush(BentoTheme.SparklineBaseline)
                    g.FillEllipse(dotBrush, startX + 22.0F, y, 5.0F, 5.0F)
                    g.FillEllipse(dotBrush, startX + 33.0F, y, 5.0F, 5.0F)
                End Using
            End Sub
        End Class
#End Region
    End Class
End Namespace
