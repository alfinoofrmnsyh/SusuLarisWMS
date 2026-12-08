Option Strict On
Option Explicit On

Imports System.Drawing
Imports System.Windows.Forms
Imports SusuLarisWMS.Config
Imports SusuLarisWMS.Models
Imports SusuLarisWMS.Services
Imports SusuLarisWMS.UI

Namespace Views
    ''' <summary>
    ''' T-Code FIN01: Owner-only Financial &amp; Profit Report (Total Omzet, HPP, Laba Kotor, Piutang Aktif).
    ''' </summary>
    Public Class UcFinancialReport
        Inherits UserControl

        Private ReadOnly _financeService As FinancialReportService
        Private ReadOnly _exportService As ExportService
        Private _currentBundle As FinancialReportBundle

        Private _dtFrom As BentoDatePicker
        Private _dtTo As BentoDatePicker
        Private _btnPresetToday As BentoButton
        Private _btnPreset7Days As BentoButton
        Private _btnPresetMonth As BentoButton

        Private _lblValOmzet As Label
        Private _lblCapOmzet As Label
        Private _lblValHpp As Label
        Private _lblCapHpp As Label
        Private _lblValProfit As Label
        Private _lblCapMargin As Label
        Private _lblValPiutang As Label
        Private _lblCapPiutang As Label

        Private _dgvChannels As DataGridView
        Private _dgvDaily As DataGridView
        Private _dgvTopProducts As DataGridView

        Public Sub New(financeService As FinancialReportService, exportService As ExportService)
            _financeService = financeService
            _exportService = exportService
            InitializeUi()
        End Sub

        Public Sub RefreshData()
            If Not AppSession.IsAdmin() Then Return

            Dim res As ServiceResult(Of FinancialReportBundle) = _financeService.GetFinancialReport(_dtFrom.Value.Date, _dtTo.Value.Date)
            If Not res.Success OrElse res.Data Is Nothing Then
                MessageBox.Show(res.Message, "Laporan Keuangan", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            _currentBundle = res.Data
            Dim kpi As FinancialSummaryKpiModel = _currentBundle.Kpis

            _lblValOmzet.Text = $"Rp {kpi.TotalRevenue:N0}"
            _lblCapOmzet.Text = $"{kpi.TransactionCount:N0} transaksi"
            _lblValHpp.Text = $"Rp {kpi.TotalCogs:N0}"
            _lblCapHpp.Text = "Total modal barang terjual"
            _lblValProfit.Text = $"Rp {kpi.TotalGrossProfit:N0}"
            _lblCapMargin.Text = kpi.MarginPercentDisplay
            _lblValPiutang.Text = $"Rp {kpi.TotalActiveReceivables:N0}"
            _lblCapPiutang.Text = "Piutang Tempo berjalan"

            BindChannelsGrid(_currentBundle.PaymentChannels)
            BindDailyGrid(_currentBundle.DailySummary)
            BindTopProductsGrid(_currentBundle.TopProducts)
        End Sub

        Private Sub InitializeUi()
            BackColor = BentoTheme.CanvasBg
            Dock = DockStyle.Fill
            Padding = New Padding(20, 8, 20, 20)

            Dim root As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 1,
                .RowCount = 3,
                .BackColor = Color.Transparent
            }
            root.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            root.RowStyles.Add(New RowStyle(SizeType.Absolute, 66.0F))
            root.RowStyles.Add(New RowStyle(SizeType.Absolute, 144.0F))
            root.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            root.Controls.Add(BuildFilterToolbar(), 0, 0)
            root.Controls.Add(BuildKpiRow(), 0, 1)
            root.Controls.Add(BuildBottomAnalyticsRow(), 0, 2)

            Controls.Add(root)
        End Sub

        Private Function BuildFilterToolbar() As Control
            Dim barCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.CardSurface,
                .BorderColor = BentoTheme.CardBorder,
                .CornerRadius = 16,
                .BorderThickness = 1.0F,
                .Padding = New Padding(16, 10, 16, 10),
                .Margin = New Padding(0, 0, 0, 10)
            }

            Dim leftFlow As New FlowLayoutPanel() With {
                .Dock = DockStyle.Left,
                .AutoSize = True,
                .WrapContents = False,
                .BackColor = Color.Transparent
            }

            Dim lblDari As Label = BentoTheme.CreateLabel("Dari:", BentoTheme.FontSemiBold(8.5F), BentoTheme.TextSecondary)
            lblDari.Margin = New Padding(0, 9, 6, 0)
            _dtFrom = New BentoDatePicker() With {
                .Size = New Size(136, 36),
                .Value = New DateTime(DateTime.Today.Year, DateTime.Today.Month, 1),
                .Margin = New Padding(0, 0, 10, 0)
            }

            Dim lblSampai As Label = BentoTheme.CreateLabel("Sampai:", BentoTheme.FontSemiBold(8.5F), BentoTheme.TextSecondary)
            lblSampai.Margin = New Padding(0, 9, 6, 0)
            _dtTo = New BentoDatePicker() With {
                .Size = New Size(136, 36),
                .Value = DateTime.Today,
                .Margin = New Padding(0, 0, 12, 0)
            }

            _btnPresetToday = CreatePresetButton("Hari Ini", False)
            AddHandler _btnPresetToday.Click, Sub(s, e) ApplyPreset(DateTime.Today, DateTime.Today, _btnPresetToday)

            _btnPreset7Days = CreatePresetButton("7 Hari", False)
            AddHandler _btnPreset7Days.Click, Sub(s, e) ApplyPreset(DateTime.Today.AddDays(-6), DateTime.Today, _btnPreset7Days)

            _btnPresetMonth = CreatePresetButton("Bulan Ini", True)
            AddHandler _btnPresetMonth.Click, Sub(s, e) ApplyPreset(New DateTime(DateTime.Today.Year, DateTime.Today.Month, 1), DateTime.Today, _btnPresetMonth)

            Dim btnShow As New BentoButton() With {
                .Text = "Tampilkan",
                .StyleVariant = BentoButtonVariant.Outline,
                .CornerRadius = 10,
                .Size = New Size(106, 36),
                .Margin = New Padding(6, 0, 0, 0)
            }
            AddHandler btnShow.Click, Sub(s, e) RefreshData()

            leftFlow.Controls.AddRange(New Control() {
                lblDari, _dtFrom, lblSampai, _dtTo,
                _btnPresetToday, _btnPreset7Days, _btnPresetMonth, btnShow
            })

            Dim btnExport As New BentoButton() With {
                .Text = "Export Excel (CSV)",
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .CornerRadius = 10,
                .Dock = DockStyle.Right,
                .Size = New Size(168, 36)
            }
            AddHandler btnExport.Click, AddressOf OnExportClick

            barCard.Controls.Add(leftFlow)
            barCard.Controls.Add(btnExport)
            Return barCard
        End Function

        Private Shared Function CreatePresetButton(text As String, active As Boolean) As BentoButton
            Return New BentoButton() With {
                .Text = text,
                .StyleVariant = BentoButtonVariant.SegmentedTab,
                .CornerRadius = 9,
                .HorizontalPadding = 16,
                .Size = New Size(86, 36),
                .IsActive = active,
                .Font = BentoTheme.FontSemiBold(8.2F),
                .Margin = New Padding(0, 0, 6, 0)
            }
        End Function

        Private Sub ApplyPreset(fromDate As DateTime, toDate As DateTime, activeBtn As BentoButton)
            _dtFrom.Value = fromDate
            _dtTo.Value = toDate
            _btnPresetToday.IsActive = (activeBtn Is _btnPresetToday)
            _btnPreset7Days.IsActive = (activeBtn Is _btnPreset7Days)
            _btnPresetMonth.IsActive = (activeBtn Is _btnPresetMonth)
            RefreshData()
        End Sub

        Private Function BuildKpiRow() As Control
            Dim row As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 4,
                .RowCount = 1,
                .BackColor = Color.Transparent,
                .Margin = New Padding(0, 0, 0, 12)
            }
            For i As Integer = 0 To 3
                row.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            Next
            row.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            row.Controls.Add(CreateKpiCard("TOTAL OMZET", "0 transaksi", BentoIconKind.Cart, _lblValOmzet, _lblCapOmzet, False, New Padding(0, 0, 12, 0)), 0, 0)
            row.Controls.Add(CreateKpiCard("TOTAL MODAL (HPP)", "Total modal barang terjual", BentoIconKind.Box, _lblValHpp, _lblCapHpp, False, New Padding(0, 0, 12, 0)), 1, 0)
            row.Controls.Add(CreateKpiCard("LABA KOTOR BERSIH", "Margin: 0%", BentoIconKind.Check, _lblValProfit, _lblCapMargin, True, New Padding(0, 0, 12, 0)), 2, 0)
            row.Controls.Add(CreateKpiCard("TOTAL PIUTANG AKTIF", "Piutang Tempo berjalan", BentoIconKind.Clock, _lblValPiutang, _lblCapPiutang, False, New Padding(0)), 3, 0)

            Return row
        End Function

        Private Shared Function CreateKpiCard(
            title As String,
            caption As String,
            iconKind As BentoIconKind,
            ByRef valueLbl As Label,
            ByRef capLbl As Label,
            useHighlight As Boolean,
            margin As Padding
        ) As Control
            Dim card As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .Margin = margin,
                .SurfaceColor = BentoTheme.CardSurface,
                .BorderColor = BentoTheme.CardBorder,
                .UseHighlightGradient = useHighlight,
                .CornerRadius = 18,
                .BorderThickness = If(useHighlight, 0.0F, 1.0F),
                .Padding = New Padding(16, 12, 16, 12)
            }

            Dim topRow As New Panel() With {.Dock = DockStyle.Top, .Height = 28, .BackColor = Color.Transparent}
            Dim lblTitle As Label = BentoTheme.CreateLabel(title, BentoTheme.FontSemiBold(8.0F), If(useHighlight, BentoTheme.NavActiveText, BentoTheme.MicroHeaderText))
            lblTitle.Dock = DockStyle.Fill
            lblTitle.TextAlign = ContentAlignment.MiddleLeft

            Dim badge As New BentoIconBadge() With {
                .IconKind = iconKind,
                .IsCircular = True,
                .BgColor = If(useHighlight, ColorTranslator.FromHtml("#1E3E11"), BentoTheme.IconBadgeBg),
                .GlyphColor = If(useHighlight, Color.White, BentoTheme.IconBadgeGlyph),
                .Size = New Size(26, 26),
                .Dock = DockStyle.Right
            }
            topRow.Controls.Add(lblTitle)
            topRow.Controls.Add(badge)

            valueLbl = BentoTheme.CreateLabel("Rp 0", BentoTheme.FontBold(16.5F), BentoTheme.TextPrimary)
            valueLbl.Dock = DockStyle.Fill
            valueLbl.TextAlign = ContentAlignment.MiddleLeft

            capLbl = BentoTheme.CreateLabel(caption, BentoTheme.FontSemiBold(8.0F), If(useHighlight, BentoTheme.NavActiveText, BentoTheme.TextSecondary))
            capLbl.Dock = DockStyle.Bottom
            capLbl.Height = 20
            capLbl.TextAlign = ContentAlignment.BottomLeft
            capLbl.AutoEllipsis = True

            card.Controls.Add(valueLbl)
            card.Controls.Add(capLbl)
            card.Controls.Add(topRow)
            Return card
        End Function

        Private Function BuildBottomAnalyticsRow() As Control
            Dim split As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 2,
                .RowCount = 1,
                .BackColor = Color.Transparent
            }
            split.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 52.0F))
            split.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 48.0F))
            split.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            ' Left Card: Rincian Pendapatan & Metode Bayar + Ringkasan Harian
            Dim leftCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.CardSurface,
                .BorderColor = BentoTheme.CardBorder,
                .CornerRadius = 18,
                .BorderThickness = 1.0F,
                .Padding = New Padding(16, 14, 16, 14),
                .Margin = New Padding(0, 0, 12, 0)
            }
            Dim lblLeftTitle As Label = BentoTheme.CreateLabel("Rincian Pendapatan & Metode Bayar", BentoTheme.FontBold(11.0F), BentoTheme.TextPrimary)
            lblLeftTitle.Dock = DockStyle.Top
            lblLeftTitle.Height = 28

            Dim chanGridWrap As New BentoCard() With {
                .Dock = DockStyle.Top,
                .Height = 196,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 12,
                .BorderThickness = 0.0F,
                .Padding = New Padding(6),
                .Margin = New Padding(0, 4, 0, 10)
            }
            _dgvChannels = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgvChannels)
            chanGridWrap.Controls.Add(_dgvChannels)

            Dim lblDailyTitle As Label = BentoTheme.CreateLabel("Rekap Harian", BentoTheme.FontSemiBold(9.5F), BentoTheme.TextPrimary)
            lblDailyTitle.Dock = DockStyle.Top
            lblDailyTitle.Height = 26

            Dim dailyGridWrap As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 12,
                .BorderThickness = 0.0F,
                .Padding = New Padding(6)
            }
            _dgvDaily = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgvDaily)
            dailyGridWrap.Controls.Add(_dgvDaily)

            leftCard.Controls.Add(dailyGridWrap)
            leftCard.Controls.Add(lblDailyTitle)
            leftCard.Controls.Add(chanGridWrap)
            leftCard.Controls.Add(lblLeftTitle)

            ' Right Card: Produk Paling Menguntungkan
            Dim rightCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.CardSurface,
                .BorderColor = BentoTheme.CardBorder,
                .CornerRadius = 18,
                .BorderThickness = 1.0F,
                .Padding = New Padding(16, 14, 16, 14)
            }
            Dim lblRightTitle As Label = BentoTheme.CreateLabel("Produk Paling Menguntungkan", BentoTheme.FontBold(11.0F), BentoTheme.TextPrimary)
            lblRightTitle.Dock = DockStyle.Top
            lblRightTitle.Height = 28

            Dim topProdWrap As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 12,
                .BorderThickness = 0.0F,
                .Padding = New Padding(6)
            }
            _dgvTopProducts = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgvTopProducts)
            topProdWrap.Controls.Add(_dgvTopProducts)

            rightCard.Controls.Add(topProdWrap)
            rightCard.Controls.Add(lblRightTitle)

            split.Controls.Add(leftCard, 0, 0)
            split.Controls.Add(rightCard, 1, 0)
            Return split
        End Function

        Private Sub BindChannelsGrid(rows As List(Of PaymentChannelBreakdownModel))
            _dgvChannels.DataSource = Nothing
            _dgvChannels.AutoGenerateColumns = False
            _dgvChannels.Columns.Clear()
            _dgvChannels.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ChannelName", .DataPropertyName = "ChannelName", .HeaderText = "METODE BAYAR", .FillWeight = 46})
            _dgvChannels.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "TransactionCount", .DataPropertyName = "TransactionCount", .HeaderText = "TRANSAKSI", .FillWeight = 22, .DefaultCellStyle = New DataGridViewCellStyle With {.Alignment = DataGridViewContentAlignment.MiddleCenter, .Format = "N0"}})
            _dgvChannels.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "TotalAmount", .DataPropertyName = "TotalAmount", .HeaderText = "NOMINAL (Rp)", .FillWeight = 32, .DefaultCellStyle = New DataGridViewCellStyle With {.Alignment = DataGridViewContentAlignment.MiddleRight, .Format = "N0"}})
            _dgvChannels.DataSource = rows
        End Sub

        Private Sub BindDailyGrid(rows As List(Of DailyFinancialRowModel))
            _dgvDaily.DataSource = Nothing
            _dgvDaily.AutoGenerateColumns = False
            _dgvDaily.Columns.Clear()
            _dgvDaily.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "SaleDateDisplay", .DataPropertyName = "SaleDateDisplay", .HeaderText = "TANGGAL", .FillWeight = 22})
            _dgvDaily.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "TransactionCount", .DataPropertyName = "TransactionCount", .HeaderText = "TRX", .FillWeight = 12, .DefaultCellStyle = New DataGridViewCellStyle With {.Alignment = DataGridViewContentAlignment.MiddleCenter}})
            _dgvDaily.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "Revenue", .DataPropertyName = "Revenue", .HeaderText = "OMZET", .FillWeight = 22, .DefaultCellStyle = New DataGridViewCellStyle With {.Alignment = DataGridViewContentAlignment.MiddleRight, .Format = "N0"}})
            _dgvDaily.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "CostOfGoods", .DataPropertyName = "CostOfGoods", .HeaderText = "MODAL (HPP)", .FillWeight = 22, .DefaultCellStyle = New DataGridViewCellStyle With {.Alignment = DataGridViewContentAlignment.MiddleRight, .Format = "N0"}})
            _dgvDaily.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "GrossProfit", .DataPropertyName = "GrossProfit", .HeaderText = "LABA KOTOR", .FillWeight = 22, .DefaultCellStyle = New DataGridViewCellStyle With {.Alignment = DataGridViewContentAlignment.MiddleRight, .Format = "N0"}})
            _dgvDaily.DataSource = rows
        End Sub

        Private Sub BindTopProductsGrid(rows As List(Of TopProfitProductModel))
            _dgvTopProducts.DataSource = Nothing
            _dgvTopProducts.AutoGenerateColumns = False
            _dgvTopProducts.Columns.Clear()
            _dgvTopProducts.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "SkuCode", .DataPropertyName = "SkuCode", .HeaderText = "SKU", .FillWeight = 18})
            _dgvTopProducts.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ProductName", .DataPropertyName = "ProductName", .HeaderText = "NAMA PRODUK", .FillWeight = 36})
            _dgvTopProducts.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "QtySoldPcs", .DataPropertyName = "QtySoldPcs", .HeaderText = "TERJUAL", .FillWeight = 12, .DefaultCellStyle = New DataGridViewCellStyle With {.Alignment = DataGridViewContentAlignment.MiddleCenter, .Format = "N0"}})
            _dgvTopProducts.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "Revenue", .DataPropertyName = "Revenue", .HeaderText = "OMZET", .FillWeight = 17, .DefaultCellStyle = New DataGridViewCellStyle With {.Alignment = DataGridViewContentAlignment.MiddleRight, .Format = "N0"}})
            _dgvTopProducts.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "GrossProfit", .DataPropertyName = "GrossProfit", .HeaderText = "LABA KOTOR", .FillWeight = 17, .DefaultCellStyle = New DataGridViewCellStyle With {.Alignment = DataGridViewContentAlignment.MiddleRight, .Format = "N0"}})
            _dgvTopProducts.DataSource = rows
        End Sub

        Private Sub OnExportClick(sender As Object, e As EventArgs)
            If _currentBundle Is Nothing Then RefreshData()
            If _currentBundle Is Nothing Then Return

            Using sfd As New SaveFileDialog() With {
                .Filter = "CSV File (*.csv)|*.csv|Excel Workbook (*.xlsx)|*.xlsx",
                .FileName = $"Laporan_Keuangan_{_dtFrom.Value:yyyyMMdd}_{_dtTo.Value:yyyyMMdd}.csv",
                .Title = "Export Laporan Keuangan"
            }
                If sfd.ShowDialog(FindForm()) <> DialogResult.OK Then Return

                If sfd.FileName.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) Then
                    _exportService.ExportDataGridViewToExcel(_dgvTopProducts, "Produk Menguntungkan", sfd.FileName,
                        $"Susu Laris Karawang — Laporan Keuangan ({_dtFrom.Value:dd MMM yyyy} - {_dtTo.Value:dd MMM yyyy})")
                Else
                    _financeService.ExportFinancialReportCsv(_currentBundle, _dtFrom.Value.Date, _dtTo.Value.Date, sfd.FileName)
                End If
                MessageBox.Show($"Laporan keuangan berhasil diekspor ke:{Environment.NewLine}{sfd.FileName}",
                                "Export Selesai", MessageBoxButtons.OK, MessageBoxIcon.Information)
            End Using
        End Sub
    End Class
End Namespace

