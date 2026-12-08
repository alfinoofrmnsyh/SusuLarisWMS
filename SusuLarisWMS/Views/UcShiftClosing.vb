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
    ''' T-Code POS04: Cashier Shift Closing & Cash Drawer Reconciliation.
    ''' </summary>
    Public Class UcShiftClosing
        Inherits UserControl

        Private ReadOnly _posOpsService As PosOperationsService
        Private ReadOnly _exportService As ExportService

        Private _currentSummary As ShiftAggregationSummary
        Private _shifts As New List(Of CashierShiftModel)()

        Private _dtShiftDate As BentoDatePicker
        Private _lblOperatorInfo As Label

        Private _lblKpiTxCount As Label
        Private _lblKpiRevenue As Label
        Private _lblKpiCashNet As Label
        Private _lblKpiNonCash As Label
        Private _lblKpiRefunds As Label

        Private _numOpeningCash As BentoNumericBox
        Private _lblTargetDrawer As Label
        Private _numActualCash As BentoNumericBox
        Private _lblVarianceValue As Label
        Private _badgeVarianceStatus As BentoBadge
        Private _txtClosingNotes As BentoTextBox
        Private _btnCloseShift As BentoButton
        Private _dgvShifts As DataGridView

        Public Sub New(posOpsService As PosOperationsService, exportService As ExportService)
            _posOpsService = posOpsService
            _exportService = exportService
            InitializeUi()
        End Sub

        Public Sub RefreshData()
            Dim targetCashierId As Integer = If(AppSession.IsAdmin(), 0, AppSession.CurrentUserId)
            _currentSummary = _posOpsService.GetShiftSummary(targetCashierId, _dtShiftDate.Value.Date)
            _shifts = _posOpsService.GetRecentShifts(targetCashierId)

            Dim scopeName As String = If(AppSession.IsAdmin(), $"{AppSession.CurrentFullName} (Agregat Toko)", AppSession.CurrentFullName)
            _lblOperatorInfo.Text = $"Kasir / PIC: {scopeName}"

            _lblKpiTxCount.Text = $"{_currentSummary.TransactionCount:N0} Transaksi"
            _lblKpiRevenue.Text = $"Omzet: Rp {_currentSummary.TotalRevenue:N0}"

            Dim netCash As Decimal = _currentSummary.CashSalesTotal - _currentSummary.CashRefundsTotal
            _lblKpiCashNet.Text = $"Rp {netCash:N0}"
            _lblKpiNonCash.Text = $"Rp {(_currentSummary.QrisSalesTotal + _currentSummary.DebitSalesTotal):N0}"
            _lblKpiRefunds.Text = $"Rp {_currentSummary.CashRefundsTotal:N0}"

            UpdateDrawerVariance()

            _dgvShifts.DataSource = Nothing
            _dgvShifts.AutoGenerateColumns = False
            _dgvShifts.Columns.Clear()

            _dgvShifts.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ShiftNo", .DataPropertyName = "ShiftNo", .HeaderText = "NO. SHIFT", .FillWeight = 16})
            _dgvShifts.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ShiftDate", .DataPropertyName = "ShiftDate", .HeaderText = "TANGGAL", .FillWeight = 12, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "yyyy-MM-dd"}})
            _dgvShifts.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "CashierName", .DataPropertyName = "CashierName", .HeaderText = "KASIR", .FillWeight = 18})
            _dgvShifts.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "OpeningCash", .DataPropertyName = "OpeningCash", .HeaderText = "MODAL", .FillWeight = 13, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "N0"}})
            _dgvShifts.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ExpectedCashSales", .DataPropertyName = "ExpectedCashSales", .HeaderText = "TUNAI NET", .FillWeight = 14, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "N0"}})
            _dgvShifts.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ActualCashCounted", .DataPropertyName = "ActualCashCounted", .HeaderText = "FISIK LACI", .FillWeight = 14, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "N0"}})
            _dgvShifts.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "VarianceAmount", .DataPropertyName = "VarianceAmount", .HeaderText = "SELISIH", .FillWeight = 13, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "+#,##0;-#,##0;0"}})

            _dgvShifts.DataSource = _shifts
        End Sub

        Private Sub InitializeUi()
            BackColor = BentoTheme.CanvasBg
            Dock = DockStyle.Fill
            Padding = New Padding(20, 8, 20, 20)

            Dim headerBar As New BentoCard() With {
                .Dock = DockStyle.Top,
                .Height = 62,
                .SurfaceColor = BentoTheme.CardSurface,
                .CornerRadius = 18,
                .BorderThickness = 0.0F,
                .Padding = New Padding(16, 10, 16, 10),
                .Margin = New Padding(0, 0, 0, 12)
            }
            Dim headerFlow As New FlowLayoutPanel() With {
                .Dock = DockStyle.Left,
                .Width = 740,
                .WrapContents = False,
                .BackColor = Color.Transparent
            }
            Dim lblTitle As Label = BentoTheme.CreateLabel("Tutup Shift & Rekonsiliasi Laci Kasir (POS04)", BentoTheme.FontBold(11.5F), BentoTheme.TextPrimary)
            lblTitle.Margin = New Padding(0, 8, 16, 0)

            Dim lblTgl As Label = BentoTheme.CreateLabel("Tanggal Shift:", BentoTheme.FontSemiBold(8.5F), BentoTheme.TextSecondary)
            lblTgl.Margin = New Padding(0, 10, 6, 0)

            _dtShiftDate = New BentoDatePicker() With {.Size = New Size(140, 36), .Value = DateTime.Today, .Margin = New Padding(0, 2, 10, 0)}
            AddHandler _dtShiftDate.ValueChanged, Sub(s, e) RefreshData()

            Dim btnRecalc As New BentoButton() With {
                .Text = "Hitung Ulang",
                .StyleVariant = BentoButtonVariant.Outline,
                .CornerRadius = 10,
                .Size = New Size(124, 36),
                .Margin = New Padding(0, 2, 0, 0)
            }
            AddHandler btnRecalc.Click, Sub(s, e) RefreshData()

            headerFlow.Controls.AddRange(New Control() {lblTitle, lblTgl, _dtShiftDate, btnRecalc})

            _lblOperatorInfo = BentoTheme.CreateLabel("Kasir: -", BentoTheme.FontSemiBold(8.5F), BentoTheme.TextSecondary)
            _lblOperatorInfo.Dock = DockStyle.Right
            _lblOperatorInfo.TextAlign = ContentAlignment.MiddleRight
            _lblOperatorInfo.AutoSize = False
            _lblOperatorInfo.Width = 280

            headerBar.Controls.Add(headerFlow)
            headerBar.Controls.Add(_lblOperatorInfo)

            Dim kpiTable As New TableLayoutPanel() With {
                .Dock = DockStyle.Top,
                .Height = 114,
                .ColumnCount = 4,
                .RowCount = 1,
                .BackColor = Color.Transparent,
                .Padding = New Padding(0, 10, 0, 10)
            }
            For i As Integer = 0 To 3
                kpiTable.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            Next
            kpiTable.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            _lblKpiTxCount = BentoTheme.CreateLabel("0 Transaksi", BentoTheme.FontBold(14.5F), BentoTheme.TextPrimary)
            _lblKpiRevenue = BentoTheme.CreateLabel("Omzet: Rp 0", BentoTheme.FontRegular(8.5F), BentoTheme.TextSecondary)
            _lblKpiCashNet = BentoTheme.CreateLabel("Rp 0", BentoTheme.FontBold(14.5F), BentoTheme.PrimaryForest)
            _lblKpiNonCash = BentoTheme.CreateLabel("Rp 0", BentoTheme.FontBold(14.5F), BentoTheme.TextPrimary)
            _lblKpiRefunds = BentoTheme.CreateLabel("Rp 0", BentoTheme.FontBold(14.5F), BentoTheme.DangerText)

            kpiTable.Controls.Add(CreateKpiCard("TRANSAKSI & OMZET", _lblKpiTxCount, _lblKpiRevenue, New Padding(0, 0, 8, 0)), 0, 0)
            kpiTable.Controls.Add(CreateKpiCard("TUNAI BERSIH (CASH - RETUR)", _lblKpiCashNet, BentoTheme.CreateLabel("Harus ada di laci selain modal", BentoTheme.FontRegular(8.0F), BentoTheme.TextSecondary), New Padding(4, 0, 8, 0)), 1, 0)
            kpiTable.Controls.Add(CreateKpiCard("QRIS & KARTU DEBIT", _lblKpiNonCash, BentoTheme.CreateLabel("Setor non-tunai EDC / QRIS", BentoTheme.FontRegular(8.0F), BentoTheme.TextSecondary), New Padding(4, 0, 8, 0)), 2, 0)
            kpiTable.Controls.Add(CreateKpiCard("TOTAL RETUR PELANGGAN", _lblKpiRefunds, BentoTheme.CreateLabel("Refund tunai keluar hari ini", BentoTheme.FontRegular(8.0F), BentoTheme.TextSecondary), New Padding(4, 0, 0, 0)), 3, 0)

            Dim splitMain As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 2,
                .RowCount = 1,
                .BackColor = Color.Transparent
            }
            splitMain.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 42.0F))
            splitMain.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 58.0F))
            splitMain.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            Dim leftCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.CardSurface,
                .CornerRadius = 20,
                .BorderThickness = 0.0F,
                .Padding = New Padding(18),
                .Margin = New Padding(0, 4, 8, 0),
                .AutoScroll = True
            }
            Dim stack As New FlowLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .FlowDirection = FlowDirection.TopDown,
                .WrapContents = False,
                .AutoScroll = True,
                .BackColor = Color.Transparent
            }

            Dim formTitle As Label = BentoTheme.CreateLabel("Hitung Fisik Laci & Tutup Shift", BentoTheme.FontBold(11.0F), BentoTheme.TextPrimary)
            formTitle.Margin = New Padding(0, 0, 0, 10)

            Dim lblModal As Label = BentoTheme.CreateLabel("Modal Awal Laci / Opening Cash (Rp)", BentoTheme.FontSemiBold(8.5F), BentoTheme.TextSecondary)
            lblModal.Margin = New Padding(0, 2, 0, 4)
            _numOpeningCash = New BentoNumericBox() With {
                .Size = New Size(320, 38),
                .Minimum = 0D,
                .Maximum = 50000000D,
                .DecimalPlaces = 0,
                .Increment = 10000D,
                .Value = 500000D,
                .Margin = New Padding(0, 0, 0, 10)
            }
            AddHandler _numOpeningCash.ValueChanged, Sub(s, e) UpdateDrawerVariance()

            _lblTargetDrawer = BentoTheme.CreateLabel("Target Uang di Laci: Rp 500.000", BentoTheme.FontSemiBold(9.5F), BentoTheme.PrimaryForest)
            _lblTargetDrawer.Margin = New Padding(0, 0, 0, 10)

            Dim lblActual As Label = BentoTheme.CreateLabel("Uang Tunai Fisik Dihitung / Actual Cash (Rp)", BentoTheme.FontSemiBold(8.5F), BentoTheme.TextSecondary)
            lblActual.Margin = New Padding(0, 2, 0, 4)
            _numActualCash = New BentoNumericBox() With {
                .Size = New Size(320, 38),
                .Minimum = 0D,
                .Maximum = 200000000D,
                .DecimalPlaces = 0,
                .Increment = 10000D,
                .Value = 500000D,
                .Margin = New Padding(0, 0, 0, 10)
            }
            AddHandler _numActualCash.ValueChanged, Sub(s, e) UpdateDrawerVariance()

            Dim varPanel As New FlowLayoutPanel() With {
                .Width = 360,
                .Height = 36,
                .WrapContents = False,
                .BackColor = Color.Transparent,
                .Margin = New Padding(0, 0, 0, 10)
            }
            _lblVarianceValue = BentoTheme.CreateLabel("Selisih: Rp 0", BentoTheme.FontBold(11.0F), BentoTheme.ReleasedText)
            _lblVarianceValue.Margin = New Padding(0, 4, 12, 0)
            _badgeVarianceStatus = New BentoBadge() With {
                .Text = "PAS / BALANCED",
                .FillColor = BentoTheme.ReleasedBg,
                .BorderColor = BentoTheme.ReleasedBorder,
                .BadgeTextColor = BentoTheme.ReleasedText
            }
            varPanel.Controls.AddRange(New Control() {_lblVarianceValue, _badgeVarianceStatus})

            Dim lblNotes As Label = BentoTheme.CreateLabel("Catatan Penutupan Shift", BentoTheme.FontSemiBold(8.5F), BentoTheme.TextSecondary)
            lblNotes.Margin = New Padding(0, 2, 0, 4)
            _txtClosingNotes = New BentoTextBox() With {
                .PlaceholderText = "Catatan selisih uang / serah terima shift...",
                .Size = New Size(360, 38),
                .Margin = New Padding(0, 0, 0, 14)
            }

            _btnCloseShift = New BentoButton() With {
                .Text = "Simpan Tutup Shift (POS04)",
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .CornerRadius = 10,
                .Size = New Size(360, 42)
            }
            AddHandler _btnCloseShift.Click, AddressOf OnCloseShiftClick

            stack.Controls.AddRange(New Control() {
                formTitle, lblModal, _numOpeningCash, _lblTargetDrawer,
                lblActual, _numActualCash, varPanel, lblNotes, _txtClosingNotes, _btnCloseShift
            })
            leftCard.Controls.Add(stack)

            Dim rightCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.CardSurface,
                .CornerRadius = 20,
                .BorderThickness = 0.0F,
                .Padding = New Padding(16),
                .Margin = New Padding(6, 4, 0, 0)
            }
            Dim rightHdr As New Panel() With {.Dock = DockStyle.Top, .Height = 40, .BackColor = Color.Transparent}
            Dim lblHistTitle As Label = BentoTheme.CreateLabel("Riwayat Tutup Shift Kasir", BentoTheme.FontBold(10.5F), BentoTheme.TextPrimary)
            lblHistTitle.Dock = DockStyle.Left
            lblHistTitle.TextAlign = ContentAlignment.MiddleLeft
            Dim btnExport As New BentoButton() With {
                .Text = "Export Excel",
                .StyleVariant = BentoButtonVariant.Outline,
                .CornerRadius = 10,
                .Dock = DockStyle.Right,
                .Size = New Size(126, 34)
            }
            AddHandler btnExport.Click, AddressOf OnExportShiftsClick
            rightHdr.Controls.Add(btnExport)
            rightHdr.Controls.Add(lblHistTitle)

            Dim gridWrap As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(6)
            }
            _dgvShifts = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgvShifts)
            gridWrap.Controls.Add(_dgvShifts)

            rightCard.Controls.Add(gridWrap)
            rightCard.Controls.Add(rightHdr)

            splitMain.Controls.Add(leftCard, 0, 0)
            splitMain.Controls.Add(rightCard, 1, 0)

            Controls.Add(splitMain)
            Controls.Add(kpiTable)
            Controls.Add(headerBar)
        End Sub

        Private Function CreateKpiCard(title As String, mainLbl As Label, subLbl As Label, margin As Padding) As BentoCard
            Dim card As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.CardSurface,
                .CornerRadius = 18,
                .BorderThickness = 0.0F,
                .Padding = New Padding(14, 10, 14, 10),
                .Margin = margin
            }
            Dim lblHdr As Label = BentoTheme.CreateLabel(title, BentoTheme.FontBold(7.5F), BentoTheme.MicroHeaderText)
            lblHdr.Dock = DockStyle.Top
            mainLbl.Dock = DockStyle.Fill
            mainLbl.TextAlign = ContentAlignment.MiddleLeft
            subLbl.Dock = DockStyle.Bottom

            card.Controls.Add(mainLbl)
            card.Controls.Add(subLbl)
            card.Controls.Add(lblHdr)
            Return card
        End Function

        Private Sub UpdateDrawerVariance()
            Dim netCash As Decimal = If(_currentSummary IsNot Nothing, _currentSummary.CashSalesTotal - _currentSummary.CashRefundsTotal, 0D)
            Dim targetDrawer As Decimal = _numOpeningCash.Value + netCash
            Dim variance As Decimal = _numActualCash.Value - targetDrawer

            _lblTargetDrawer.Text = $"Target Uang di Laci: Rp {targetDrawer:N0}"
            _lblVarianceValue.Text = $"Selisih: Rp {variance:+#,##0;-#,##0;0}"

            If variance = 0D Then
                _lblVarianceValue.ForeColor = BentoTheme.ReleasedText
                _badgeVarianceStatus.Text = "PAS / BALANCED"
                _badgeVarianceStatus.FillColor = BentoTheme.ReleasedBg
                _badgeVarianceStatus.BorderColor = BentoTheme.ReleasedBorder
                _badgeVarianceStatus.BadgeTextColor = BentoTheme.ReleasedText
            ElseIf variance < 0D Then
                _lblVarianceValue.ForeColor = BentoTheme.DangerText
                _badgeVarianceStatus.Text = "KURANG (SHORT)"
                _badgeVarianceStatus.FillColor = BentoTheme.DangerBg
                _badgeVarianceStatus.BorderColor = BentoTheme.DangerBorder
                _badgeVarianceStatus.BadgeTextColor = BentoTheme.DangerText
            Else
                _lblVarianceValue.ForeColor = BentoTheme.QuarantineText
                _badgeVarianceStatus.Text = "LEBIH (OVER)"
                _badgeVarianceStatus.FillColor = BentoTheme.QuarantineBg
                _badgeVarianceStatus.BorderColor = BentoTheme.QuarantineBorder
                _badgeVarianceStatus.BadgeTextColor = BentoTheme.QuarantineText
            End If
        End Sub

        Private Sub OnCloseShiftClick(sender As Object, e As EventArgs)
            If MessageBox.Show(
                $"Simpan penutupan shift untuk tanggal {_dtShiftDate.Value:dd MMM yyyy} dengan uang fisik Rp {_numActualCash.Value:N0}?",
                "Konfirmasi Tutup Shift (POS04)",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question
            ) <> DialogResult.Yes Then
                Return
            End If

            Dim res As ServiceResult(Of CashierShiftModel) = _posOpsService.CloseShift(
                AppSession.CurrentUserId,
                _dtShiftDate.Value.Date,
                _numOpeningCash.Value,
                _numActualCash.Value,
                _txtClosingNotes.Text)

            If Not res.Success Then
                MessageBox.Show(res.Message, "Tutup Shift Gagal", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            MessageBox.Show(res.Message, "Tutup Shift Tersimpan", MessageBoxButtons.OK, MessageBoxIcon.Information)
            _txtClosingNotes.Text = String.Empty
            RefreshData()
        End Sub

        Private Sub OnExportShiftsClick(sender As Object, e As EventArgs)
            Using sfd As New SaveFileDialog() With {
                .Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                .FileName = $"SusuLarisKRW_ShiftClosing_{DateTime.Now:yyyyMMdd_HHmm}.xlsx",
                .Title = "Export Riwayat Shift Kasir"
            }
                If sfd.ShowDialog(FindForm()) = DialogResult.OK Then
                    _exportService.ExportDataGridViewToExcel(_dgvShifts, "Tutup Shift", sfd.FileName, "SusuLarisKRW — Rekap Tutup Shift Kasir")
                    MessageBox.Show($"Data shift berhasil diekspor ke:{Environment.NewLine}{sfd.FileName}",
                                    "Export Excel Selesai", MessageBoxButtons.OK, MessageBoxIcon.Information)
                End If
            End Using
        End Sub
    End Class
End Namespace

