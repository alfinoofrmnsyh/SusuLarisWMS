Option Strict On
Option Explicit On

Imports System.Drawing
Imports System.Windows.Forms
Imports SusuLarisWMS.Config
Imports SusuLarisWMS.Forms
Imports SusuLarisWMS.Models
Imports SusuLarisWMS.Services
Imports SusuLarisWMS.UI

Namespace Views
    ''' <summary>
    ''' T-Code POS02 (Sales History & Receipt Reprint) and POS03 (FEFO-Aware Customer Return).
    ''' </summary>
    Public Class UcPosHistoryAndReturn
        Inherits UserControl

        Private Enum ActiveTab
            History = 0
            CustomerReturn = 1
            Receivables = 2
        End Enum

        Private ReadOnly _posOpsService As PosOperationsService
        Private ReadOnly _exportService As ExportService

        Private _currentTab As ActiveTab = ActiveTab.History
        Private _salesList As New List(Of PosSaleModel)()
        Private _selectedSale As PosSaleModel
        Private _receivablesList As New List(Of PosSaleModel)()
        Private _selectedReceivable As PosSaleModel
        Private _includeSettledReceivables As Boolean = False
        Private _receivablePayMethod As String = "CASH"
        Private _returnSale As PosSaleModel
        Private _returnables As New List(Of ReturnableSaleItemModel)()
        Private _isBindingCombo As Boolean

        Private _tabHistory As BentoButton
        Private _tabReceivables As BentoButton
        Private _tabReturn As BentoButton
        Private _btnReprintReceipt As BentoButton
        Private _btnExportExcel As BentoButton

        Private _pnlHistory As Panel
        Private _dtFrom As BentoDatePicker
        Private _dtTo As BentoDatePicker
        Private _txtHistorySearch As BentoTextBox
        Private _dgvSales As DataGridView
        Private _lblDetailHeader As Label
        Private _dgvSaleItems As DataGridView
        Private _btnSendToReturn As BentoButton

        Private _pnlReceivables As Panel
        Private _txtReceivableSearch As BentoTextBox
        Private _btnToggleSettled As BentoButton
        Private _dgvReceivables As DataGridView
        Private _lblRecHeader As Label
        Private _lblRecRemaining As Label
        Private _numRecPayAmount As BentoNumericBox
        Private _btnRecPayCash As BentoButton
        Private _btnRecPayTransfer As BentoButton
        Private _txtRecPayNotes As BentoTextBox
        Private _btnSaveReceivablePayment As BentoButton
        Private _dgvRecPayments As DataGridView

        Private _pnlReturn As Panel
        Private _txtInvoiceLookup As BentoTextBox
        Private _lblReturnInvoiceInfo As Label
        Private _dgvReturnables As DataGridView
        Private _cboReturnItem As BentoComboBox
        Private _lblReturnBatchInfo As Label
        Private _badgeDisposition As BentoBadge
        Private _numReturnQty As BentoNumericBox
        Private _lblRefundEstimate As Label
        Private _txtReturnNotes As BentoTextBox
        Private _btnProcessReturn As BentoButton

        Public Sub New(posOpsService As PosOperationsService, exportService As ExportService)
            _posOpsService = posOpsService
            _exportService = exportService
            InitializeUi()
        End Sub

        Public Sub OpenTab(tabIndex As Integer)
            Select Case tabIndex
                Case 1
                    _currentTab = ActiveTab.CustomerReturn
                Case 2
                    _currentTab = ActiveTab.Receivables
                Case Else
                    _currentTab = ActiveTab.History
            End Select
            _tabHistory.IsActive = (_currentTab = ActiveTab.History)
            _tabReceivables.IsActive = (_currentTab = ActiveTab.Receivables)
            _tabReturn.IsActive = (_currentTab = ActiveTab.CustomerReturn)
            RefreshData()
        End Sub

        Public Sub RefreshData()
            Dim isHist As Boolean = (_currentTab = ActiveTab.History)
            Dim isRec As Boolean = (_currentTab = ActiveTab.Receivables)
            Dim isRet As Boolean = (_currentTab = ActiveTab.CustomerReturn)
            _pnlHistory.Visible = isHist
            _pnlReceivables.Visible = isRec
            _pnlReturn.Visible = isRet
            _btnReprintReceipt.Visible = isHist OrElse isRec
            _btnExportExcel.Visible = isHist OrElse isRec

            If isHist Then
                LoadSalesHistory()
            ElseIf isRec Then
                LoadReceivables()
            ElseIf _returnSale IsNot Nothing Then
                LoadReturnableInvoice(_returnSale.InvoiceNo)
            End If
        End Sub

        Private Sub InitializeUi()
            BackColor = BentoTheme.CanvasBg
            Dock = DockStyle.Fill
            Padding = New Padding(20, 8, 20, 20)

            Dim rootCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.CardSurface,
                .CornerRadius = 20,
                .BorderThickness = 0.0F,
                .Padding = New Padding(18)
            }

            Dim topBar As New Panel() With {.Dock = DockStyle.Top, .Height = 46, .BackColor = Color.Transparent}
            Dim tabFlow As New FlowLayoutPanel() With {
                .Dock = DockStyle.Left,
                .Width = 650,
                .WrapContents = False,
                .BackColor = Color.Transparent,
                .Padding = New Padding(0, 2, 0, 0)
            }
            _tabHistory = CreateTabButton("Riwayat Transaksi", ActiveTab.History, True)
            _tabReceivables = CreateTabButton("Piutang Warung", ActiveTab.Receivables, False)
            _tabReturn = CreateTabButton("Retur Pelanggan", ActiveTab.CustomerReturn, False)
            tabFlow.Controls.AddRange(New Control() {_tabHistory, _tabReceivables, _tabReturn})

            Dim rightActions As New FlowLayoutPanel() With {
                .Dock = DockStyle.Right,
                .Width = 360,
                .FlowDirection = FlowDirection.RightToLeft,
                .WrapContents = False,
                .BackColor = Color.Transparent,
                .Padding = New Padding(0, 2, 0, 0)
            }
            _btnExportExcel = New BentoButton() With {
                .Text = "Export Excel",
                .StyleVariant = BentoButtonVariant.Outline,
                .CornerRadius = 10,
                .Size = New Size(134, 38),
                .Margin = New Padding(8, 0, 0, 0)
            }
            AddHandler _btnExportExcel.Click, AddressOf OnExportClick

            _btnReprintReceipt = New BentoButton() With {
                .Text = "Cetak Ulang Struk",
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .CornerRadius = 10,
                .Size = New Size(164, 38),
                .Margin = New Padding(8, 0, 0, 0)
            }
            AddHandler _btnReprintReceipt.Click, AddressOf OnReprintReceiptClick

            rightActions.Controls.AddRange(New Control() {_btnExportExcel, _btnReprintReceipt})
            topBar.Controls.Add(tabFlow)
            topBar.Controls.Add(rightActions)

            Dim contentHost As New Panel() With {.Dock = DockStyle.Fill, .BackColor = Color.Transparent, .Padding = New Padding(0, 8, 0, 0)}
            BuildHistoryPanel()
            BuildReceivablesPanel()
            BuildReturnPanel()
            contentHost.Controls.Add(_pnlHistory)
            contentHost.Controls.Add(_pnlReceivables)
            contentHost.Controls.Add(_pnlReturn)

            rootCard.Controls.Add(contentHost)
            rootCard.Controls.Add(topBar)
            Controls.Add(rootCard)
        End Sub

        Private Function CreateTabButton(text As String, tab As ActiveTab, active As Boolean) As BentoButton
            Dim btn As New BentoButton() With {
                .Text = text,
                .StyleVariant = BentoButtonVariant.SegmentedTab,
                .CornerRadius = 10,
                .HorizontalPadding = 22,
                .Size = New Size(192, 38),
                .IsActive = active,
                .Margin = New Padding(0, 0, 8, 0)
            }
            AddHandler btn.Click, Sub(s, e) OpenTab(CInt(tab))
            Return btn
        End Function

        Private Sub BuildHistoryPanel()
            _pnlHistory = New Panel() With {.Dock = DockStyle.Fill, .BackColor = Color.Transparent}

            Dim filterBar As New Panel() With {.Dock = DockStyle.Top, .Height = 46, .BackColor = Color.Transparent}
            Dim filterFlow As New FlowLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .WrapContents = False,
                .BackColor = Color.Transparent,
                .Padding = New Padding(0, 4, 0, 0)
            }
            Dim lblDari As Label = BentoTheme.CreateLabel("Dari:", BentoTheme.FontSemiBold(8.5F), BentoTheme.TextSecondary)
            lblDari.Margin = New Padding(0, 8, 6, 0)
            _dtFrom = New BentoDatePicker() With {.Size = New Size(138, 36), .Value = DateTime.Today.AddDays(-14), .Margin = New Padding(0, 0, 10, 0)}

            Dim lblSampai As Label = BentoTheme.CreateLabel("Sampai:", BentoTheme.FontSemiBold(8.5F), BentoTheme.TextSecondary)
            lblSampai.Margin = New Padding(0, 8, 6, 0)
            _dtTo = New BentoDatePicker() With {.Size = New Size(138, 36), .Value = DateTime.Today, .Margin = New Padding(0, 0, 12, 0)}

            _txtHistorySearch = New BentoTextBox() With {
                .PlaceholderText = "Cari invoice, kasir, atau metode bayar...",
                .Size = New Size(270, 36),
                .Margin = New Padding(0, 0, 10, 0)
            }
            AddHandler _txtHistorySearch.EnterPressed, Sub(s, e) LoadSalesHistory()

            Dim btnFilter As New BentoButton() With {
                .Text = "Tampilkan",
                .StyleVariant = BentoButtonVariant.Outline,
                .CornerRadius = 10,
                .Size = New Size(116, 36)
            }
            AddHandler btnFilter.Click, Sub(s, e) LoadSalesHistory()

            filterFlow.Controls.AddRange(New Control() {lblDari, _dtFrom, lblSampai, _dtTo, _txtHistorySearch, btnFilter})
            filterBar.Controls.Add(filterFlow)

            Dim splitTable As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 2,
                .RowCount = 1,
                .BackColor = Color.Transparent,
                .Margin = New Padding(0)
            }
            splitTable.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 58.0F))
            splitTable.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 42.0F))
            splitTable.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            Dim leftCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(8),
                .Margin = New Padding(0, 6, 8, 0)
            }
            _dgvSales = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgvSales)
            AddHandler _dgvSales.SelectionChanged, AddressOf OnSelectedSaleChanged
            leftCard.Controls.Add(_dgvSales)

            Dim rightCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(12),
                .Margin = New Padding(6, 6, 0, 0)
            }
            _lblDetailHeader = BentoTheme.CreateLabel("Pilih invoice di sebelah kiri untuk melihat detail item & alokasi batch.", BentoTheme.FontSemiBold(9.0F), BentoTheme.TextPrimary)
            _lblDetailHeader.Dock = DockStyle.Top
            _lblDetailHeader.MaximumSize = New Size(480, 0)
            _lblDetailHeader.Padding = New Padding(0, 0, 0, 8)

            _dgvSaleItems = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgvSaleItems)

            Dim detailFooter As New Panel() With {.Dock = DockStyle.Bottom, .Height = 46, .BackColor = Color.Transparent, .Padding = New Padding(0, 8, 0, 0)}
            _btnSendToReturn = New BentoButton() With {
                .Text = "Proses Retur Invoice Ini ->",
                .StyleVariant = BentoButtonVariant.SoftSage,
                .CornerRadius = 10,
                .Dock = DockStyle.Right,
                .Size = New Size(220, 36),
                .Enabled = False
            }
            AddHandler _btnSendToReturn.Click, AddressOf OnSendSelectedToReturnClick
            detailFooter.Controls.Add(_btnSendToReturn)

            rightCard.Controls.Add(_dgvSaleItems)
            rightCard.Controls.Add(detailFooter)
            rightCard.Controls.Add(_lblDetailHeader)

            splitTable.Controls.Add(leftCard, 0, 0)
            splitTable.Controls.Add(rightCard, 1, 0)

            _pnlHistory.Controls.Add(splitTable)
            _pnlHistory.Controls.Add(filterBar)
        End Sub

        Private Sub BuildReceivablesPanel()
            _pnlReceivables = New Panel() With {.Dock = DockStyle.Fill, .BackColor = Color.Transparent, .Visible = False}

            Dim topFilter As New Panel() With {.Dock = DockStyle.Top, .Height = 46, .BackColor = Color.Transparent}
            Dim filterFlow As New FlowLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .WrapContents = False,
                .BackColor = Color.Transparent,
                .Padding = New Padding(0, 4, 0, 0)
            }
            _txtReceivableSearch = New BentoTextBox() With {
                .PlaceholderText = "Cari No. Invoice, Nama Pelanggan / Warung, atau No. HP...",
                .Size = New Size(340, 36),
                .Margin = New Padding(0, 0, 10, 0)
            }
            AddHandler _txtReceivableSearch.EnterPressed, Sub(s, e) LoadReceivables()

            Dim btnSearchRec As New BentoButton() With {
                .Text = "Cari",
                .StyleVariant = BentoButtonVariant.Outline,
                .CornerRadius = 10,
                .Size = New Size(90, 36),
                .Margin = New Padding(0, 0, 10, 0)
            }
            AddHandler btnSearchRec.Click, Sub(s, e) LoadReceivables()

            _btnToggleSettled = New BentoButton() With {
                .Text = "Tampilkan Sudah Lunas",
                .StyleVariant = BentoButtonVariant.SegmentedTab,
                .CornerRadius = 10,
                .HorizontalPadding = 18,
                .Size = New Size(192, 36),
                .IsActive = False
            }
            AddHandler _btnToggleSettled.Click, Sub(s, e)
                                                    _includeSettledReceivables = Not _includeSettledReceivables
                                                    _btnToggleSettled.IsActive = _includeSettledReceivables
                                                    LoadReceivables()
                                                End Sub

            filterFlow.Controls.AddRange(New Control() {_txtReceivableSearch, btnSearchRec, _btnToggleSettled})
            topFilter.Controls.Add(filterFlow)

            Dim splitRec As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 2,
                .RowCount = 1,
                .BackColor = Color.Transparent
            }
            splitRec.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 62.0F))
            splitRec.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 38.0F))
            splitRec.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            Dim leftRecCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(8),
                .Margin = New Padding(0, 6, 8, 0)
            }
            _dgvReceivables = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgvReceivables)
            AddHandler _dgvReceivables.SelectionChanged, AddressOf OnReceivableSelectionChanged
            AddHandler _dgvReceivables.CellFormatting, AddressOf OnReceivableCellFormatting
            leftRecCard.Controls.Add(_dgvReceivables)

            Dim rightRecCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(14),
                .Margin = New Padding(6, 6, 0, 0)
            }

            Dim payFormPanel As New Panel() With {.Dock = DockStyle.Top, .Height = 294, .BackColor = Color.Transparent}
            Dim lblFormTitle As Label = BentoTheme.CreateLabel("Terima Pembayaran", BentoTheme.FontBold(11.0F), BentoTheme.TextPrimary)
            lblFormTitle.Dock = DockStyle.Top
            lblFormTitle.Height = 24

            _lblRecHeader = BentoTheme.CreateLabel("Pilih nota piutang di sebelah kiri.", BentoTheme.FontSemiBold(8.5F), BentoTheme.TextSecondary)
            _lblRecHeader.Dock = DockStyle.Top
            _lblRecHeader.Height = 22
            _lblRecHeader.AutoEllipsis = True

            _lblRecRemaining = BentoTheme.CreateLabel("Sisa Piutang: Rp 0", BentoTheme.FontBold(12.5F), BentoTheme.QuarantineText)
            _lblRecRemaining.Dock = DockStyle.Top
            _lblRecRemaining.Height = 28

            Dim lblAmt As Label = BentoTheme.CreateLabel("Nominal Bayar (Rp)", BentoTheme.FontSemiBold(8.5F), BentoTheme.TextPrimary)
            lblAmt.Dock = DockStyle.Top
            lblAmt.Height = 22
            lblAmt.TextAlign = ContentAlignment.BottomLeft

            Dim amtRow As New TableLayoutPanel() With {.Dock = DockStyle.Top, .Height = 40, .ColumnCount = 2, .RowCount = 1, .BackColor = Color.Transparent}
            amtRow.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 66.0F))
            amtRow.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 34.0F))
            amtRow.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            _numRecPayAmount = New BentoNumericBox() With {.Dock = DockStyle.Fill, .DecimalPlaces = 0, .Increment = 5000D, .Minimum = 0D, .Maximum = 99999999D, .Margin = New Padding(0, 0, 6, 0)}
            Dim btnFullPay As New BentoButton() With {.Text = "Bayar Lunas", .StyleVariant = BentoButtonVariant.SoftSage, .CornerRadius = 9, .Dock = DockStyle.Fill, .Font = BentoTheme.FontSemiBold(8.0F)}
            AddHandler btnFullPay.Click, Sub(s, e) If _selectedReceivable IsNot Nothing Then _numRecPayAmount.Value = _selectedReceivable.RemainingBalance
            amtRow.Controls.Add(_numRecPayAmount, 0, 0)
            amtRow.Controls.Add(btnFullPay, 1, 0)

            Dim lblMeth As Label = BentoTheme.CreateLabel("Metode Pembayaran", BentoTheme.FontSemiBold(8.5F), BentoTheme.TextPrimary)
            lblMeth.Dock = DockStyle.Top
            lblMeth.Height = 24
            lblMeth.TextAlign = ContentAlignment.BottomLeft

            Dim methFlow As New TableLayoutPanel() With {.Dock = DockStyle.Top, .Height = 36, .ColumnCount = 2, .RowCount = 1, .BackColor = Color.Transparent}
            methFlow.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50.0F))
            methFlow.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50.0F))
            methFlow.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))
            _btnRecPayCash = New BentoButton() With {.Text = "CASH", .StyleVariant = BentoButtonVariant.SegmentedTab, .IsActive = True, .CornerRadius = 9, .Dock = DockStyle.Fill, .Margin = New Padding(0, 0, 4, 0)}
            _btnRecPayTransfer = New BentoButton() With {.Text = "TRANSFER", .StyleVariant = BentoButtonVariant.SegmentedTab, .IsActive = False, .CornerRadius = 9, .Dock = DockStyle.Fill, .Margin = New Padding(4, 0, 0, 0)}
            AddHandler _btnRecPayCash.Click, Sub(s, e)
                                                 _receivablePayMethod = "CASH"
                                                 _btnRecPayCash.IsActive = True
                                                 _btnRecPayTransfer.IsActive = False
                                             End Sub
            AddHandler _btnRecPayTransfer.Click, Sub(s, e)
                                                     _receivablePayMethod = "TRANSFER"
                                                     _btnRecPayCash.IsActive = False
                                                     _btnRecPayTransfer.IsActive = True
                                                 End Sub
            methFlow.Controls.Add(_btnRecPayCash, 0, 0)
            methFlow.Controls.Add(_btnRecPayTransfer, 1, 0)

            Dim lblNote As Label = BentoTheme.CreateLabel("Catatan (Opsional)", BentoTheme.FontSemiBold(8.0F), BentoTheme.TextSecondary)
            lblNote.Dock = DockStyle.Top
            lblNote.Height = 22
            lblNote.TextAlign = ContentAlignment.BottomLeft

            _txtRecPayNotes = New BentoTextBox() With {.Dock = DockStyle.Top, .Height = 36, .PlaceholderText = "Mis. Cicilan ke-1 / Lunas transfer BCA"}

            Dim saveWrap As New Panel() With {.Dock = DockStyle.Top, .Height = 46, .Padding = New Padding(0, 8, 0, 0), .BackColor = Color.Transparent}
            _btnSaveReceivablePayment = New BentoButton() With {
                .Text = "Simpan Pelunasan",
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .CornerRadius = 10,
                .Dock = DockStyle.Fill,
                .Enabled = False
            }
            AddHandler _btnSaveReceivablePayment.Click, AddressOf OnSaveReceivablePaymentClick
            saveWrap.Controls.Add(_btnSaveReceivablePayment)

            payFormPanel.Controls.Add(saveWrap)
            payFormPanel.Controls.Add(_txtRecPayNotes)
            payFormPanel.Controls.Add(lblNote)
            payFormPanel.Controls.Add(methFlow)
            payFormPanel.Controls.Add(lblMeth)
            payFormPanel.Controls.Add(amtRow)
            payFormPanel.Controls.Add(lblAmt)
            payFormPanel.Controls.Add(_lblRecRemaining)
            payFormPanel.Controls.Add(_lblRecHeader)
            payFormPanel.Controls.Add(lblFormTitle)

            Dim lblHistPay As Label = BentoTheme.CreateLabel("Riwayat Pembayaran", BentoTheme.FontSemiBold(9.0F), BentoTheme.TextPrimary)
            lblHistPay.Dock = DockStyle.Top
            lblHistPay.Height = 26
            lblHistPay.TextAlign = ContentAlignment.BottomLeft

            _dgvRecPayments = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgvRecPayments)

            rightRecCard.Controls.Add(_dgvRecPayments)
            rightRecCard.Controls.Add(lblHistPay)
            rightRecCard.Controls.Add(payFormPanel)

            splitRec.Controls.Add(leftRecCard, 0, 0)
            splitRec.Controls.Add(rightRecCard, 1, 0)

            _pnlReceivables.Controls.Add(splitRec)
            _pnlReceivables.Controls.Add(topFilter)
        End Sub

        Private Sub BuildReturnPanel()
            _pnlReturn = New Panel() With {.Dock = DockStyle.Fill, .BackColor = Color.Transparent, .Visible = False}

            Dim lookupBar As New Panel() With {.Dock = DockStyle.Top, .Height = 50, .BackColor = Color.Transparent}
            Dim lookupFlow As New FlowLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .WrapContents = False,
                .BackColor = Color.Transparent,
                .Padding = New Padding(0, 4, 0, 0)
            }
            _txtInvoiceLookup = New BentoTextBox() With {
                .PlaceholderText = "Scan / ketik No. Invoice (mis. INV-2026...)",
                .Size = New Size(290, 38),
                .Margin = New Padding(0, 0, 10, 0)
            }
            AddHandler _txtInvoiceLookup.EnterPressed, Sub(s, e) LoadReturnableInvoice(_txtInvoiceLookup.Text)

            Dim btnFindInv As New BentoButton() With {
                .Text = "Cari Invoice",
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .CornerRadius = 10,
                .Size = New Size(134, 38),
                .Margin = New Padding(0, 0, 14, 0)
            }
            AddHandler btnFindInv.Click, Sub(s, e) LoadReturnableInvoice(_txtInvoiceLookup.Text)

            _lblReturnInvoiceInfo = BentoTheme.CreateLabel("Masukkan nomor invoice untuk memuat barang terjual.", BentoTheme.FontSemiBold(8.5F), BentoTheme.TextSecondary)
            _lblReturnInvoiceInfo.Margin = New Padding(0, 9, 0, 0)

            lookupFlow.Controls.AddRange(New Control() {_txtInvoiceLookup, btnFindInv, _lblReturnInvoiceInfo})
            lookupBar.Controls.Add(lookupFlow)

            Dim splitReturn As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 2,
                .RowCount = 1,
                .BackColor = Color.Transparent
            }
            splitReturn.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 58.0F))
            splitReturn.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 42.0F))
            splitReturn.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            Dim leftGridCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(8),
                .Margin = New Padding(0, 6, 8, 0)
            }
            _dgvReturnables = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgvReturnables)
            AddHandler _dgvReturnables.CellFormatting, Sub(s, e)
                                                            BentoGridHelper.FormatStatusCell(_dgvReturnables, e, "AutoFefoDisposition")
                                                        End Sub
            AddHandler _dgvReturnables.SelectionChanged, AddressOf OnReturnGridSelectionChanged
            leftGridCard.Controls.Add(_dgvReturnables)

            Dim formCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(16),
                .Margin = New Padding(6, 6, 0, 0),
                .AutoScroll = True
            }

            Dim formStack As New FlowLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .FlowDirection = FlowDirection.TopDown,
                .WrapContents = False,
                .AutoScroll = True,
                .BackColor = Color.Transparent
            }

            Dim formTitle As Label = BentoTheme.CreateLabel("Form Retur Pelanggan", BentoTheme.FontBold(11.0F), BentoTheme.TextPrimary)
            formTitle.Margin = New Padding(0, 0, 0, 10)

            Dim lblItem As Label = BentoTheme.CreateLabel("Item Batch Terjual", BentoTheme.FontSemiBold(8.5F), BentoTheme.TextSecondary)
            lblItem.Margin = New Padding(0, 4, 0, 4)
            _cboReturnItem = New BentoComboBox() With {.Size = New Size(390, 38), .Margin = New Padding(0, 0, 0, 8)}
            AddHandler _cboReturnItem.SelectedIndexChanged, AddressOf OnReturnComboChanged

            _lblReturnBatchInfo = BentoTheme.CreateLabel("Batch: - | Expiry: - | Sisa retur: 0", BentoTheme.FontRegular(8.5F), BentoTheme.TextPrimary)
            _lblReturnBatchInfo.MaximumSize = New Size(390, 0)
            _lblReturnBatchInfo.Margin = New Padding(0, 0, 0, 8)

            _badgeDisposition = New BentoBadge() With {
                .Text = "DISPOSISI FEFO: -",
                .FillColor = BentoTheme.NeutralBg,
                .BorderColor = BentoTheme.NeutralBorder,
                .BadgeTextColor = BentoTheme.NeutralText,
                .Margin = New Padding(0, 0, 0, 12)
            }

            Dim lblQty As Label = BentoTheme.CreateLabel("Jumlah Retur (Qty)", BentoTheme.FontSemiBold(8.5F), BentoTheme.TextSecondary)
            lblQty.Margin = New Padding(0, 2, 0, 4)
            _numReturnQty = New BentoNumericBox() With {.Size = New Size(180, 38), .Minimum = 1D, .Maximum = 999D, .DecimalPlaces = 0, .Value = 1D, .Margin = New Padding(0, 0, 0, 8)}
            AddHandler _numReturnQty.ValueChanged, Sub(s, e) UpdateRefundPreview()

            _lblRefundEstimate = BentoTheme.CreateLabel("Estimasi Refund Kasir: Rp 0", BentoTheme.FontBold(10.5F), BentoTheme.PrimaryForest)
            _lblRefundEstimate.Margin = New Padding(0, 2, 0, 10)

            Dim lblNotes As Label = BentoTheme.CreateLabel("Alasan / Catatan Retur", BentoTheme.FontSemiBold(8.5F), BentoTheme.TextSecondary)
            lblNotes.Margin = New Padding(0, 2, 0, 4)
            _txtReturnNotes = New BentoTextBox() With {
                .PlaceholderText = "Mis. Kemasan bocor / salah beli / kedaluwarsa...",
                .Size = New Size(390, 38),
                .Margin = New Padding(0, 0, 0, 14)
            }

            _btnProcessReturn = New BentoButton() With {
                .Text = "Proses Retur",
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .CornerRadius = 10,
                .Size = New Size(390, 42),
                .Enabled = False
            }
            AddHandler _btnProcessReturn.Click, AddressOf OnProcessReturnClick

            formStack.Controls.AddRange(New Control() {
                formTitle, lblItem, _cboReturnItem, _lblReturnBatchInfo,
                _badgeDisposition, lblQty, _numReturnQty, _lblRefundEstimate,
                lblNotes, _txtReturnNotes, _btnProcessReturn
            })
            formCard.Controls.Add(formStack)

            splitReturn.Controls.Add(leftGridCard, 0, 0)
            splitReturn.Controls.Add(formCard, 1, 0)

            _pnlReturn.Controls.Add(splitReturn)
            _pnlReturn.Controls.Add(lookupBar)
        End Sub

        Private Sub LoadSalesHistory()
            _salesList = _posOpsService.GetSalesHistory(_dtFrom.Value.Date, _dtTo.Value.Date, _txtHistorySearch.Text)
            _dgvSales.DataSource = Nothing
            _dgvSales.AutoGenerateColumns = False
            _dgvSales.Columns.Clear()

            _dgvSales.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "InvoiceNo", .DataPropertyName = "InvoiceNo", .HeaderText = "NO. INVOICE", .FillWeight = 22})
            _dgvSales.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "SaleDate", .DataPropertyName = "SaleDate", .HeaderText = "WAKTU", .FillWeight = 20, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "yyyy-MM-dd HH:mm"}})
            _dgvSales.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "CashierName", .DataPropertyName = "CashierName", .HeaderText = "KASIR", .FillWeight = 18})
            _dgvSales.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "PaymentMethod", .DataPropertyName = "PaymentMethod", .HeaderText = "METODE", .FillWeight = 12})
            _dgvSales.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "TotalDiscountAmount", .DataPropertyName = "TotalDiscountAmount", .HeaderText = "DISKON", .FillWeight = 13, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "N0"}})
            _dgvSales.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "GrandTotalAmount", .DataPropertyName = "GrandTotalAmount", .HeaderText = "TOTAL (Rp)", .FillWeight = 15, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "N0"}})

            _dgvSales.DataSource = _salesList
            If _salesList.Count = 0 Then
                _selectedSale = Nothing
                _lblDetailHeader.Text = "Tidak ada transaksi pada periode / filter tersebut."
                _dgvSaleItems.DataSource = Nothing
                _btnSendToReturn.Enabled = False
            End If
        End Sub

        Private Sub OnSelectedSaleChanged(sender As Object, e As EventArgs)
            If _dgvSales.SelectedRows.Count = 0 Then Return
            Dim hdr As PosSaleModel = TryCast(_dgvSales.SelectedRows(0).DataBoundItem, PosSaleModel)
            If hdr Is Nothing Then Return

            _selectedSale = _posOpsService.GetSaleDetailById(hdr.SaleId)
            If _selectedSale Is Nothing Then Return

            Dim tempoInfo As String = If(String.Equals(_selectedSale.PaymentMethod, "TEMPO", StringComparison.OrdinalIgnoreCase),
                                         $"  |  {_selectedSale.CustomerName} ({_selectedSale.PaymentStatusDisplay}, Sisa: Rp {_selectedSale.RemainingBalance:N0})",
                                         String.Empty)
            _lblDetailHeader.Text = $"{_selectedSale.InvoiceNo}  |  {_selectedSale.SaleDate:dd MMM yyyy HH:mm}  |  Kasir: {_selectedSale.CashierName}  |  Total: Rp {_selectedSale.GrandTotalAmount:N0}{tempoInfo}"
            _btnSendToReturn.Enabled = True

            _dgvSaleItems.DataSource = Nothing
            _dgvSaleItems.AutoGenerateColumns = False
            _dgvSaleItems.Columns.Clear()
            _dgvSaleItems.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "SkuCode", .DataPropertyName = "SkuCode", .HeaderText = "SKU", .FillWeight = 16})
            _dgvSaleItems.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ProductName", .DataPropertyName = "ProductName", .HeaderText = "PRODUK", .FillWeight = 28})
            _dgvSaleItems.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "QtySold", .DataPropertyName = "QtySold", .HeaderText = "QTY", .FillWeight = 9})
            _dgvSaleItems.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "LineTotal", .DataPropertyName = "LineTotal", .HeaderText = "NETTO", .FillWeight = 17, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "N0"}})
            _dgvSaleItems.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "AllocationSummary", .DataPropertyName = "AllocationSummary", .HeaderText = "ALOKASI BATCH FEFO", .FillWeight = 30})
            _dgvSaleItems.DataSource = _selectedSale.Items
        End Sub

        Private Sub OnReprintReceiptClick(sender As Object, e As EventArgs)
            Dim targetSale As PosSaleModel = If(_currentTab = ActiveTab.Receivables, _selectedReceivable, _selectedSale)
            If targetSale Is Nothing Then
                MessageBox.Show("Pilih transaksi penjualan yang ingin dicetak ulang.", "Pilih Transaksi", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If
            Dim detailed As PosSaleModel = _posOpsService.GetSaleDetailById(targetSale.SaleId)
            If detailed Is Nothing Then detailed = targetSale
            Using modal As New FrmReceiptModal(detailed)
                modal.ShowDialog(FindForm())
            End Using
        End Sub

        Private Sub LoadReceivables()
            _receivablesList = _posOpsService.GetReceivables(_includeSettledReceivables, _txtReceivableSearch.Text)
            _dgvReceivables.DataSource = Nothing
            _dgvReceivables.AutoGenerateColumns = False
            _dgvReceivables.Columns.Clear()

            _dgvReceivables.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "InvoiceNo", .DataPropertyName = "InvoiceNo", .HeaderText = "NO. INVOICE", .FillWeight = 16})
            _dgvReceivables.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "CustomerName", .DataPropertyName = "CustomerName", .HeaderText = "PELANGGAN / WARUNG", .FillWeight = 18})
            _dgvReceivables.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "CustomerPhone", .DataPropertyName = "CustomerPhone", .HeaderText = "NO. HP", .FillWeight = 11})
            _dgvReceivables.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "SaleDate", .DataPropertyName = "SaleDate", .HeaderText = "TGL TRANSAKSI", .FillWeight = 12, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "dd MMM yyyy"}})
            _dgvReceivables.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "DueDateDisplay", .DataPropertyName = "DueDateDisplay", .HeaderText = "JATUH TEMPO", .FillWeight = 11})
            _dgvReceivables.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "GrandTotalAmount", .DataPropertyName = "GrandTotalAmount", .HeaderText = "TOTAL TAGIHAN", .FillWeight = 11, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "N0", .Alignment = DataGridViewContentAlignment.MiddleRight}})
            _dgvReceivables.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "PaidAmount", .DataPropertyName = "PaidAmount", .HeaderText = "SUDAH DIBAYAR", .FillWeight = 11, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "N0", .Alignment = DataGridViewContentAlignment.MiddleRight}})
            _dgvReceivables.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "RemainingBalance", .DataPropertyName = "RemainingBalance", .HeaderText = "SISA PIUTANG", .FillWeight = 11, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "N0", .Alignment = DataGridViewContentAlignment.MiddleRight}})
            _dgvReceivables.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "PaymentStatusDisplay", .DataPropertyName = "PaymentStatusDisplay", .HeaderText = "STATUS", .FillWeight = 11})

            _dgvReceivables.DataSource = _receivablesList
            If _receivablesList.Count = 0 Then
                _selectedReceivable = Nothing
                _lblRecHeader.Text = "Tidak ada data piutang."
                _lblRecRemaining.Text = "Sisa Piutang: Rp 0"
                _numRecPayAmount.Value = 0D
                _btnSaveReceivablePayment.Enabled = False
                _dgvRecPayments.DataSource = Nothing
            End If
        End Sub

        Private Sub OnReceivableCellFormatting(sender As Object, e As DataGridViewCellFormattingEventArgs)
            If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Return
            Dim rec As PosSaleModel = TryCast(_dgvReceivables.Rows(e.RowIndex).DataBoundItem, PosSaleModel)
            If rec IsNot Nothing AndAlso String.Equals(rec.PaymentStatusDisplay, "JATUH TEMPO", StringComparison.OrdinalIgnoreCase) Then
                e.CellStyle.BackColor = BentoTheme.DangerBg
                e.CellStyle.ForeColor = BentoTheme.DangerText
            End If
            BentoGridHelper.FormatStatusCell(_dgvReceivables, e, "PaymentStatusDisplay")
        End Sub

        Private Sub OnReceivableSelectionChanged(sender As Object, e As EventArgs)
            If _dgvReceivables.SelectedRows.Count = 0 Then Return
            Dim selected As PosSaleModel = TryCast(_dgvReceivables.SelectedRows(0).DataBoundItem, PosSaleModel)
            If selected Is Nothing Then Return

            _selectedReceivable = selected
            _lblRecHeader.Text = $"{selected.InvoiceNo}  •  {selected.CustomerName}  (Jatuh Tempo: {selected.DueDateDisplay})"
            _lblRecRemaining.Text = $"Sisa Piutang: Rp {selected.RemainingBalance:N0}"
            _lblRecRemaining.ForeColor = If(selected.RemainingBalance > 0D, BentoTheme.QuarantineText, BentoTheme.ReleasedText)

            _numRecPayAmount.Maximum = Math.Max(0D, selected.RemainingBalance)
            _numRecPayAmount.Value = Math.Max(0D, selected.RemainingBalance)
            _btnSaveReceivablePayment.Enabled = AppSession.CanAccessPos() AndAlso (selected.RemainingBalance > 0D)

            LoadReceivablePaymentsGrid(selected.SaleId)
        End Sub

        Private Sub LoadReceivablePaymentsGrid(saleId As Integer)
            Dim payments As List(Of ReceivablePaymentModel) = _posOpsService.GetReceivablePayments(saleId)
            _dgvRecPayments.DataSource = Nothing
            _dgvRecPayments.AutoGenerateColumns = False
            _dgvRecPayments.Columns.Clear()
            _dgvRecPayments.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "PaymentDate", .DataPropertyName = "PaymentDate", .HeaderText = "TANGGAL", .FillWeight = 24, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "dd/MM HH:mm"}})
            _dgvRecPayments.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "Amount", .DataPropertyName = "Amount", .HeaderText = "NOMINAL", .FillWeight = 24, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "N0", .Alignment = DataGridViewContentAlignment.MiddleRight}})
            _dgvRecPayments.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "PaymentMethod", .DataPropertyName = "PaymentMethod", .HeaderText = "METODE", .FillWeight = 20})
            _dgvRecPayments.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "Notes", .DataPropertyName = "Notes", .HeaderText = "CATATAN", .FillWeight = 32})
            _dgvRecPayments.DataSource = payments
        End Sub

        Private Sub OnSaveReceivablePaymentClick(sender As Object, e As EventArgs)
            If _selectedReceivable Is Nothing Then Return
            Dim amt As Decimal = _numRecPayAmount.Value
            If amt <= 0D Then
                MessageBox.Show("Nominal bayar harus lebih besar dari Rp 0.", "Terima Pembayaran", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            Dim res As ServiceResult(Of PosSaleModel) = _posOpsService.RecordReceivablePayment(
                _selectedReceivable.SaleId,
                amt,
                _receivablePayMethod,
                _txtRecPayNotes.Text)

            If Not res.Success Then
                MessageBox.Show(res.Message, "Pembayaran Gagal", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            MessageBox.Show(res.Message, "Pelunasan Tersimpan", MessageBoxButtons.OK, MessageBoxIcon.Information)
            _txtRecPayNotes.Text = String.Empty
            LoadReceivables()
        End Sub

        Private Sub OnSendSelectedToReturnClick(sender As Object, e As EventArgs)
            If _selectedSale Is Nothing Then Return
            _txtInvoiceLookup.Text = _selectedSale.InvoiceNo
            OpenTab(1)
            LoadReturnableInvoice(_selectedSale.InvoiceNo)
        End Sub

        Private Sub LoadReturnableInvoice(invoiceNo As String)
            Dim clean As String = If(invoiceNo, String.Empty).Trim()
            If String.IsNullOrWhiteSpace(clean) Then
                MessageBox.Show("Masukkan nomor invoice POS terlebih dahulu.", "Cari Invoice", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If

            _returnSale = _posOpsService.GetSaleDetailByInvoice(clean)
            If _returnSale Is Nothing Then
                _returnables.Clear()
                BindReturnablesGrid()
                _lblReturnInvoiceInfo.Text = $"Invoice '{clean}' tidak ditemukan."
                _lblReturnInvoiceInfo.ForeColor = BentoTheme.DangerText
                _btnProcessReturn.Enabled = False
                Return
            End If

            _lblReturnInvoiceInfo.Text = $"Invoice {_returnSale.InvoiceNo}  |  {_returnSale.SaleDate:dd MMM yyyy HH:mm}  |  Kasir: {_returnSale.CashierName}"
            _lblReturnInvoiceInfo.ForeColor = BentoTheme.PrimaryForest

            _returnables = _posOpsService.GetReturnableItemsForSale(_returnSale.SaleId)
            BindReturnablesGrid()
        End Sub

        Private Sub BindReturnablesGrid()
            _dgvReturnables.DataSource = Nothing
            _dgvReturnables.AutoGenerateColumns = False
            _dgvReturnables.Columns.Clear()

            _dgvReturnables.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "SkuCode", .DataPropertyName = "SkuCode", .HeaderText = "SKU", .FillWeight = 12})
            _dgvReturnables.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ProductName", .DataPropertyName = "ProductName", .HeaderText = "PRODUK", .FillWeight = 23})
            _dgvReturnables.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "BatchNumber", .DataPropertyName = "BatchNumber", .HeaderText = "BATCH", .FillWeight = 14})
            _dgvReturnables.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ExpiryDate", .DataPropertyName = "ExpiryDate", .HeaderText = "EXPIRY", .FillWeight = 12, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "yyyy-MM-dd"}})
            _dgvReturnables.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "QtySoldInBatch", .DataPropertyName = "QtySoldInBatch", .HeaderText = "TERJUAL", .FillWeight = 8})
            _dgvReturnables.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "QtyRemainingReturnable", .DataPropertyName = "QtyRemainingReturnable", .HeaderText = "SISA RETUR", .FillWeight = 10})
            _dgvReturnables.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "AutoFefoDisposition", .DataPropertyName = "AutoFefoDisposition", .HeaderText = "DISPOSISI", .FillWeight = 21})

            _dgvReturnables.DataSource = _returnables

            Dim eligible As List(Of ReturnableSaleItemModel) = _returnables.Where(Function(x) x.QtyRemainingReturnable > 0).ToList()
            _isBindingCombo = True
            _cboReturnItem.DataSource = Nothing
            If eligible.Count > 0 Then
                _cboReturnItem.DisplayMember = "DisplayLabel"
                _cboReturnItem.ValueMember = "AllocationId"
                _cboReturnItem.DataSource = eligible
                _cboReturnItem.SelectedIndex = 0
            End If
            _isBindingCombo = False

            UpdateReturnFormSelection()
        End Sub

        Private Sub OnReturnGridSelectionChanged(sender As Object, e As EventArgs)
            If _isBindingCombo OrElse _dgvReturnables.SelectedRows.Count = 0 Then Return
            Dim rowItem As ReturnableSaleItemModel = TryCast(_dgvReturnables.SelectedRows(0).DataBoundItem, ReturnableSaleItemModel)
            If rowItem Is Nothing OrElse rowItem.QtyRemainingReturnable <= 0 Then Return

            _isBindingCombo = True
            _cboReturnItem.SelectedValue = rowItem.AllocationId
            _isBindingCombo = False
            UpdateReturnFormSelection()
        End Sub

        Private Sub OnReturnComboChanged(sender As Object, e As EventArgs)
            If _isBindingCombo Then Return
            UpdateReturnFormSelection()
        End Sub

        Private Sub UpdateReturnFormSelection()
            Dim selected As ReturnableSaleItemModel = TryCast(_cboReturnItem.SelectedItem, ReturnableSaleItemModel)
            If selected Is Nothing OrElse selected.QtyRemainingReturnable <= 0 Then
                _lblReturnBatchInfo.Text = "Tidak ada item dengan sisa kuantitas retur > 0."
                _badgeDisposition.Text = "DISPOSISI FEFO: -"
                _badgeDisposition.FillColor = BentoTheme.NeutralBg
                _badgeDisposition.BorderColor = BentoTheme.NeutralBorder
                _badgeDisposition.BadgeTextColor = BentoTheme.NeutralText
                _lblRefundEstimate.Text = "Estimasi Refund Kasir: Rp 0"
                _btnProcessReturn.Enabled = False
                Return
            End If

            _lblReturnBatchInfo.Text = $"Batch: {selected.BatchNumber}  |  Exp: {selected.ExpiryDate:dd MMM yyyy}  |  Sisa retur: {selected.QtyRemainingReturnable} {selected.Unit}  |  Netto/unit: Rp {selected.UnitNetRefund:N0}"

            If selected.IsBatchExpired Then
                _badgeDisposition.Text = "KEDALUWARSA → Dimusnahkan"
                _badgeDisposition.FillColor = BentoTheme.DangerBg
                _badgeDisposition.BorderColor = BentoTheme.DangerBorder
                _badgeDisposition.BadgeTextColor = BentoTheme.DangerText
            Else
                _badgeDisposition.Text = "LAYAK JUAL → Kembali ke Rak"
                _badgeDisposition.FillColor = BentoTheme.ReleasedBg
                _badgeDisposition.BorderColor = BentoTheme.ReleasedBorder
                _badgeDisposition.BadgeTextColor = BentoTheme.ReleasedText
            End If

            _numReturnQty.Maximum = CDec(selected.QtyRemainingReturnable)
            If _numReturnQty.Value > _numReturnQty.Maximum Then
                _numReturnQty.Value = _numReturnQty.Maximum
            ElseIf _numReturnQty.Value < 1D Then
                _numReturnQty.Value = 1D
            End If

            _btnProcessReturn.Enabled = AppSession.CanAccessPos()
            UpdateRefundPreview()
        End Sub

        Private Sub UpdateRefundPreview()
            Dim selected As ReturnableSaleItemModel = TryCast(_cboReturnItem.SelectedItem, ReturnableSaleItemModel)
            If selected Is Nothing Then
                _lblRefundEstimate.Text = "Estimasi Refund Kasir: Rp 0"
                Return
            End If
            Dim qty As Integer = CInt(_numReturnQty.Value)
            Dim totalRefund As Decimal = Math.Round(selected.UnitNetRefund * qty, 2, MidpointRounding.AwayFromZero)
            _lblRefundEstimate.Text = $"Estimasi Refund Kasir: Rp {totalRefund:N0}"
        End Sub

        Private Sub OnProcessReturnClick(sender As Object, e As EventArgs)
            If _returnSale Is Nothing Then Return
            Dim selected As ReturnableSaleItemModel = TryCast(_cboReturnItem.SelectedItem, ReturnableSaleItemModel)
            If selected Is Nothing Then Return

            Dim qty As Integer = CInt(_numReturnQty.Value)
            If MessageBox.Show(
                $"Proses retur {qty} {selected.Unit} '{selected.ProductName}' (Batch {selected.BatchNumber}) dengan disposisi {selected.AutoFefoDisposition}?",
                "Konfirmasi Retur Pelanggan FEFO",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question
            ) <> DialogResult.Yes Then
                Return
            End If

            Dim res As ServiceResult(Of PosReturnModel) = _posOpsService.ProcessCustomerReturn(
                _returnSale.SaleId,
                selected,
                qty,
                _txtReturnNotes.Text)

            If Not res.Success Then
                MessageBox.Show(res.Message, "Retur Gagal", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            MessageBox.Show(res.Message, "Retur Berhasil", MessageBoxButtons.OK, MessageBoxIcon.Information)
            _txtReturnNotes.Text = String.Empty
            LoadReturnableInvoice(_returnSale.InvoiceNo)
        End Sub

        Private Sub OnExportClick(sender As Object, e As EventArgs)
            Dim targetGrid As DataGridView = If(_currentTab = ActiveTab.Receivables, _dgvReceivables, _dgvSales)
            Dim sheetTitle As String = If(_currentTab = ActiveTab.Receivables, "Piutang Warung", "Riwayat POS")
            Dim prefix As String = If(_currentTab = ActiveTab.Receivables, "Piutang_Warung", "POS_History")
            Using sfd As New SaveFileDialog() With {
                .Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                .FileName = $"SusuLarisKRW_{prefix}_{DateTime.Now:yyyyMMdd_HHmm}.xlsx",
                .Title = $"Export {sheetTitle}"
            }
                If sfd.ShowDialog(FindForm()) = DialogResult.OK Then
                    _exportService.ExportDataGridViewToExcel(targetGrid, sheetTitle, sfd.FileName, $"SusuLarisKRW — {sheetTitle}")
                    MessageBox.Show($"Data berhasil diekspor ke:{Environment.NewLine}{sfd.FileName}",
                                    "Export Excel Selesai", MessageBoxButtons.OK, MessageBoxIcon.Information)
                End If
            End Using
        End Sub
    End Class
End Namespace

