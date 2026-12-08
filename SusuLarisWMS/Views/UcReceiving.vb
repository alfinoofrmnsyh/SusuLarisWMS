Option Strict On
Option Explicit On

Imports System.ComponentModel
Imports System.Drawing
Imports System.Globalization
Imports System.Windows.Forms
Imports SusuLarisWMS.Forms
Imports SusuLarisWMS.Models
Imports SusuLarisWMS.Services
Imports SusuLarisWMS.UI

Namespace Views
    ''' <summary>
    ''' Grouped Batch / Delivery Order Staging Inbound Workflow:
    ''' 1. Data Surat Jalan (Auto-unlock gate)
    ''' 2. Daftar Barang Masuk (Express Scan Pcs/Dus, Bulk Edit Bar, Staging Table, Atomic Commit).
    ''' </summary>
    Public Class UcReceiving
        Inherits UserControl

        Private ReadOnly _receivingService As ReceivingService

        Private _suppliers As New List(Of SupplierModel)()
        Private _products As New List(Of ProductModel)()
        Private _backroomLocations As New List(Of LocationModel)()
        Private ReadOnly _stagingItems As New BindingList(Of InboundStagingItemModel)()

        Private _isCartonMode As Boolean = True
        Private _highlightedProductId As Integer = -1
        Private _highlightedCartonMode As Boolean = False

        ' Section 1: Data Surat Jalan
        Private _cboSupplier As BentoComboBox
        Private _txtBatchNumber As BentoTextBox
        Private _btnAutoGenBatch As BentoButton
        Private _txtDoNo As BentoTextBox
        Private _txtTruckPlate As BentoTextBox
        Private _txtNotes As BentoTextBox
        Private _badgeHeaderHint As BentoBadge

        ' Section 2: Daftar Barang Masuk
        Private _scanControlsHost As Panel
        Private _txtExpressScan As BentoTextBox
        Private _btnModeDus As BentoButton
        Private _btnModePcs As BentoButton
        Private _cboManualProduct As BentoComboBox
        Private _btnManualAdd As BentoButton

        ' Bulk Edit Bar & Table
        Private _bulkHost As Panel
        Private _btnSelectAll As BentoButton
        Private _dtBulkMfg As BentoDatePicker
        Private _dtBulkExpiry As BentoDatePicker
        Private _txtBulkQuickExp As BentoTextBox
        Private _numBulkPurchasePrice As BentoNumericBox
        Private _cboBulkLocation As BentoComboBox
        Private _btnApplyBulk As BentoButton
        Private _dgvStaging As DataGridView

        Private _lblSummaryBar As Label
        Private _btnClearStaging As BentoButton
        Private _btnSubmitBatch As BentoButton

        Public Sub New(receivingService As ReceivingService)
            _receivingService = receivingService
            InitializeUi()
        End Sub

        Public Sub RefreshMasterData()
            _suppliers = _receivingService.GetSuppliers()
            _products = _receivingService.GetProducts()
            _backroomLocations = _receivingService.GetBackroomLocations()

            Dim prevSupId As Object = _cboSupplier.SelectedValue
            _cboSupplier.DataSource = Nothing
            _cboSupplier.DisplayMember = "DisplayLabel"
            _cboSupplier.ValueMember = "SupplierId"
            _cboSupplier.DataSource = _suppliers
            If prevSupId IsNot Nothing Then _cboSupplier.SelectedValue = prevSupId

            _cboManualProduct.DataSource = Nothing
            _cboManualProduct.DisplayMember = "DisplayLabel"
            _cboManualProduct.ValueMember = "ProductId"
            _cboManualProduct.DataSource = _products

            Dim prevLocId As Object = _cboBulkLocation.SelectedValue
            _cboBulkLocation.DataSource = Nothing
            _cboBulkLocation.DisplayMember = "DisplayLabel"
            _cboBulkLocation.ValueMember = "LocationId"
            _cboBulkLocation.DataSource = _backroomLocations
            If prevLocId IsNot Nothing Then
                _cboBulkLocation.SelectedValue = prevLocId
            ElseIf _backroomLocations.Count > 0 Then
                _cboBulkLocation.SelectedIndex = 0
            End If

            If String.IsNullOrWhiteSpace(_txtBatchNumber.Text) Then
                GenerateBatchCode()
            End If

            EvaluateHeaderGate()
            RefreshStagingUi()
        End Sub

        Private Sub InitializeUi()
            BackColor = BentoTheme.CanvasBg
            Dock = DockStyle.Fill
            Padding = New Padding(20, 6, 20, 16)

            Dim rootLayout As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 1,
                .RowCount = 2,
                .BackColor = Color.Transparent
            }
            rootLayout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            rootLayout.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            rootLayout.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            rootLayout.Controls.Add(BuildSection1HeaderCard(), 0, 0)
            rootLayout.Controls.Add(BuildSection2And3StagingCard(), 0, 1)

            Controls.Add(rootLayout)
            SyncModeToggleButtons()
            EvaluateHeaderGate()
        End Sub

        Private Function BuildSection1HeaderCard() As Control
            Dim card As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .SurfaceColor = BentoTheme.CardSurface,
                .CornerRadius = 18,
                .BorderThickness = 0.0F,
                .Padding = New Padding(20, 14, 20, 14),
                .Margin = New Padding(0, 0, 0, 12)
            }

            Dim titleRow As New Panel() With {.Dock = DockStyle.Top, .Height = 32, .BackColor = Color.Transparent}
            Dim lblSec1 As Label = BentoTheme.CreateLabel("1. Data Surat Jalan", BentoTheme.FontBold(11.5F), BentoTheme.TextPrimary)
            lblSec1.Dock = DockStyle.Left
            lblSec1.AutoSize = True
            lblSec1.TextAlign = ContentAlignment.MiddleLeft

            _badgeHeaderHint = New BentoBadge() With {
                .Text = "Isi data surat jalan di atas untuk mulai scan",
                .Dock = DockStyle.Right,
                .FillColor = BentoTheme.QuarantineBg,
                .BorderColor = BentoTheme.QuarantineBorder,
                .BadgeTextColor = BentoTheme.QuarantineText,
                .Font = BentoTheme.FontSemiBold(8.0F),
                .HorizontalPadding = 16,
                .Margin = New Padding(0, 2, 0, 2)
            }
            titleRow.Controls.Add(lblSec1)
            titleRow.Controls.Add(_badgeHeaderHint)

            Dim grid As New TableLayoutPanel() With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .ColumnCount = 3,
                .RowCount = 6,
                .BackColor = Color.Transparent,
                .Padding = New Padding(0, 4, 0, 2)
            }
            grid.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 48.0F))
            grid.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 20.0F))
            grid.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 52.0F))

            grid.RowStyles.Add(New RowStyle(SizeType.Absolute, 20.0F)) ' 0 Lbl1
            grid.RowStyles.Add(New RowStyle(SizeType.Absolute, 42.0F)) ' 1 Inp1
            grid.RowStyles.Add(New RowStyle(SizeType.Absolute, 22.0F)) ' 2 Lbl2
            grid.RowStyles.Add(New RowStyle(SizeType.Absolute, 42.0F)) ' 3 Inp2
            grid.RowStyles.Add(New RowStyle(SizeType.Absolute, 22.0F)) ' 4 Lbl3
            grid.RowStyles.Add(New RowStyle(SizeType.Absolute, 42.0F)) ' 5 Inp3

            _cboSupplier = New BentoComboBox() With {.Dock = DockStyle.Fill, .Margin = New Padding(0)}
            AddHandler _cboSupplier.SelectedIndexChanged, Sub(s, e) EvaluateHeaderGate()

            _txtDoNo = New BentoTextBox() With {.Dock = DockStyle.Fill, .Margin = New Padding(0), .PlaceholderText = "cth: DO-2026-1206"}
            AddHandler _txtDoNo.TextChanged, Sub(s, e) EvaluateHeaderGate()

            _txtNotes = New BentoTextBox() With {.Dock = DockStyle.Fill, .Margin = New Padding(0), .PlaceholderText = "Opsional"}

            Dim batchWrap As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0),
                .ColumnCount = 2,
                .RowCount = 1,
                .BackColor = Color.Transparent
            }
            batchWrap.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            batchWrap.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 136.0F))
            batchWrap.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            _txtBatchNumber = New BentoTextBox() With {.Dock = DockStyle.Fill, .Margin = New Padding(0, 0, 8, 0), .PlaceholderText = "cth: GR-261206-001"}
            AddHandler _txtBatchNumber.TextChanged, Sub(s, e) EvaluateHeaderGate()

            _btnAutoGenBatch = New BentoButton() With {
                .Text = "Auto-Generate",
                .StyleVariant = BentoButtonVariant.Outline,
                .AutoFitText = False,
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0),
                .CornerRadius = 10,
                .Font = BentoTheme.FontSemiBold(8.2F)
            }
            AddHandler _btnAutoGenBatch.Click, Sub(s, e) GenerateBatchCode()
            batchWrap.Controls.Add(_txtBatchNumber, 0, 0)
            batchWrap.Controls.Add(_btnAutoGenBatch, 1, 0)

            _txtTruckPlate = New BentoTextBox() With {.Dock = DockStyle.Fill, .Margin = New Padding(0), .PlaceholderText = "cth: B 9412 KRT"}
            AddHandler _txtTruckPlate.TextChanged, Sub(s, e) EvaluateHeaderGate()

            grid.Controls.Add(MakeFieldLabel("Pemasok *"), 0, 0)
            grid.Controls.Add(_cboSupplier, 0, 1)
            grid.Controls.Add(MakeFieldLabel("No. Surat Jalan *"), 0, 2)
            grid.Controls.Add(_txtDoNo, 0, 3)
            grid.Controls.Add(MakeFieldLabel("Catatan"), 0, 4)
            grid.Controls.Add(_txtNotes, 0, 5)

            grid.Controls.Add(MakeFieldLabel("No. Batch *"), 2, 0)
            grid.Controls.Add(batchWrap, 2, 1)
            grid.Controls.Add(MakeFieldLabel("No. Polisi Truk *"), 2, 2)
            grid.Controls.Add(_txtTruckPlate, 2, 3)

            card.Controls.Add(grid)
            card.Controls.Add(titleRow)
            Return card
        End Function

        Private Function BuildSection2And3StagingCard() As Control
            Dim card As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.CardSurface,
                .CornerRadius = 18,
                .BorderThickness = 0.0F,
                .Padding = New Padding(20, 14, 20, 14)
            }

            Dim sec2TitleRow As New Panel() With {.Dock = DockStyle.Top, .Height = 28, .BackColor = Color.Transparent}
            Dim lblSec2 As Label = BentoTheme.CreateLabel("2. Daftar Barang Masuk", BentoTheme.FontBold(11.5F), BentoTheme.TextPrimary)
            lblSec2.Dock = DockStyle.Left
            lblSec2.AutoSize = True
            lblSec2.TextAlign = ContentAlignment.MiddleLeft
            sec2TitleRow.Controls.Add(lblSec2)

            _scanControlsHost = New Panel() With {.Dock = DockStyle.Top, .Height = 60, .Padding = New Padding(0, 6, 0, 6), .BackColor = Color.Transparent}
            Dim scanBarCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .BorderColor = BentoTheme.CardBorder,
                .CornerRadius = 12,
                .BorderThickness = 1.0F,
                .Padding = New Padding(10, 4, 10, 4)
            }
            Dim scanGrid As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 4,
                .RowCount = 1,
                .BackColor = Color.Transparent
            }
            scanGrid.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 46.0F))
            scanGrid.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
            scanGrid.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 54.0F))
            scanGrid.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 110.0F))
            scanGrid.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            _txtExpressScan = New BentoTextBox() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 10, 0),
                .PlaceholderText = "Scan barcode barang...",
                .InputFont = BentoTheme.FontSemiBold(9.5F)
            }
            AddHandler _txtExpressScan.EnterPressed, Sub(s, e) HandleBarcodeScan(_txtExpressScan.Text)

            Dim modePillHost As New BentoCard() With {
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .SurfaceColor = BentoTheme.IconBadgeBg,
                .CornerRadius = 10,
                .BorderThickness = 0.0F,
                .Padding = New Padding(3),
                .Margin = New Padding(0, 1, 10, 1)
            }
            Dim modeFlow As New FlowLayoutPanel() With {
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .WrapContents = False,
                .BackColor = Color.Transparent,
                .Dock = DockStyle.Fill
            }
            _btnModeDus = New BentoButton() With {
                .Text = "Mode: DUS",
                .StyleVariant = BentoButtonVariant.SegmentedTab,
                .CornerRadius = 8,
                .HorizontalPadding = 16,
                .Size = New Size(86, 28),
                .Font = BentoTheme.FontSemiBold(8.2F),
                .IsActive = True,
                .Margin = New Padding(0, 0, 4, 0)
            }
            AddHandler _btnModeDus.Click, Sub(s, e)
                                              _isCartonMode = True
                                              SyncModeToggleButtons()
                                              _txtExpressScan.FocusInput()
                                          End Sub

            _btnModePcs = New BentoButton() With {
                .Text = "Mode: PCS",
                .StyleVariant = BentoButtonVariant.SegmentedTab,
                .CornerRadius = 8,
                .HorizontalPadding = 16,
                .Size = New Size(86, 28),
                .Font = BentoTheme.FontSemiBold(8.2F),
                .IsActive = False,
                .Margin = New Padding(0)
            }
            AddHandler _btnModePcs.Click, Sub(s, e)
                                              _isCartonMode = False
                                              SyncModeToggleButtons()
                                              _txtExpressScan.FocusInput()
                                          End Sub
            modeFlow.Controls.AddRange(New Control() {_btnModeDus, _btnModePcs})
            modePillHost.Controls.Add(modeFlow)

            _cboManualProduct = New BentoComboBox() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 8, 0)
            }

            _btnManualAdd = New BentoButton() With {
                .Text = "+ Tambah",
                .StyleVariant = BentoButtonVariant.SoftSage,
                .AutoFitText = False,
                .CornerRadius = 9,
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0),
                .Font = BentoTheme.FontSemiBold(8.5F)
            }
            AddHandler _btnManualAdd.Click, AddressOf OnManualAddClick

            scanGrid.Controls.Add(_txtExpressScan, 0, 0)
            scanGrid.Controls.Add(modePillHost, 1, 0)
            scanGrid.Controls.Add(_cboManualProduct, 2, 0)
            scanGrid.Controls.Add(_btnManualAdd, 3, 0)
            scanBarCard.Controls.Add(scanGrid)
            _scanControlsHost.Controls.Add(scanBarCard)

            ' Bulk Edit Bar (136px BentoDatePicker widths so dates never clip)
            _bulkHost = New Panel() With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .Padding = New Padding(0, 2, 0, 8),
                .BackColor = Color.Transparent
            }
            Dim bulkCard As New BentoCard() With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .SurfaceColor = BentoTheme.SidebarProfileSurface,
                .CornerRadius = 11,
                .BorderThickness = 0.0F,
                .Padding = New Padding(10, 6, 10, 4)
            }
            Dim bulkFlow As New FlowLayoutPanel() With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .WrapContents = True,
                .BackColor = Color.Transparent
            }

            _btnSelectAll = New BentoButton() With {
                .Text = "Pilih Semua",
                .StyleVariant = BentoButtonVariant.Outline,
                .CornerRadius = 9,
                .HorizontalPadding = 14,
                .Size = New Size(102, 36),
                .Font = BentoTheme.FontSemiBold(8.0F),
                .Margin = New Padding(0, 2, 10, 4)
            }
            AddHandler _btnSelectAll.Click, AddressOf OnToggleSelectAllClick

            Dim lblMfg As Label = BentoTheme.CreateLabel("Tgl Prod:", BentoTheme.FontSemiBold(8.0F), BentoTheme.TextSecondary)
            lblMfg.Margin = New Padding(0, 10, 4, 4)
            _dtBulkMfg = New BentoDatePicker() With {.Size = New Size(136, 38), .Value = DateTime.Today, .Margin = New Padding(0, 1, 10, 4)}

            Dim lblExp As Label = BentoTheme.CreateLabel("Tgl Exp:", BentoTheme.FontSemiBold(8.0F), BentoTheme.TextSecondary)
            lblExp.Margin = New Padding(0, 10, 4, 4)
            _dtBulkExpiry = New BentoDatePicker() With {.Size = New Size(136, 38), .Value = DateTime.Today.AddDays(90), .Margin = New Padding(0, 1, 6, 4)}

            _txtBulkQuickExp = New BentoTextBox() With {
                .Size = New Size(98, 40),
                .PlaceholderText = "DDMMYY",
                .Margin = New Padding(0, 0, 10, 4)
            }
            AddHandler _txtBulkQuickExp.TextChanged, AddressOf OnBulkQuickExpiryChanged

            Dim lblGudang As Label = BentoTheme.CreateLabel("Gudang:", BentoTheme.FontSemiBold(8.0F), BentoTheme.TextSecondary)
            lblGudang.Margin = New Padding(0, 10, 4, 4)
            _cboBulkLocation = New BentoComboBox() With {.Size = New Size(164, 38), .Margin = New Padding(0, 1, 10, 4)}

            Dim lblBulkHarga As Label = BentoTheme.CreateLabel("Harga Beli:", BentoTheme.FontSemiBold(8.0F), BentoTheme.TextSecondary)
            lblBulkHarga.Margin = New Padding(0, 10, 4, 4)
            _numBulkPurchasePrice = New BentoNumericBox() With {
                .Size = New Size(124, 38),
                .Minimum = 0D,
                .Maximum = 99999999D,
                .DecimalPlaces = 0,
                .Increment = 500D,
                .Value = 0D,
                .Margin = New Padding(0, 1, 10, 4)
            }

            _btnApplyBulk = New BentoButton() With {
                .Text = "Terapkan ke Item Terpilih (0)",
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .CornerRadius = 9,
                .HorizontalPadding = 18,
                .Size = New Size(206, 38),
                .Font = BentoTheme.FontSemiBold(8.2F),
                .Margin = New Padding(0, 1, 0, 4)
            }
            AddHandler _btnApplyBulk.Click, AddressOf OnApplyBulkAttributesClick

            bulkFlow.Controls.AddRange(New Control() {
                _btnSelectAll, lblMfg, _dtBulkMfg, lblExp, _dtBulkExpiry, _txtBulkQuickExp, lblGudang, _cboBulkLocation, lblBulkHarga, _numBulkPurchasePrice, _btnApplyBulk
            })
            bulkCard.Controls.Add(bulkFlow)
            _bulkHost.Controls.Add(bulkCard)

            ' Staging Table
            Dim gridWrap As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(6)
            }
            _dgvStaging = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgvStaging)
            ConfigureStagingGridColumns()
            _dgvStaging.DataSource = _stagingItems

            AddHandler _dgvStaging.CurrentCellDirtyStateChanged, AddressOf OnGridDirtyStateChanged
            AddHandler _dgvStaging.CellValueChanged, AddressOf OnGridCellValueChanged
            AddHandler _dgvStaging.CellEndEdit, AddressOf OnGridCellEndEdit
            AddHandler _dgvStaging.CellContentClick, AddressOf OnGridCellContentClick
            AddHandler _dgvStaging.CellFormatting, AddressOf OnGridCellFormatting
            AddHandler _dgvStaging.DataError, Sub(s, e)
                                                  e.ThrowException = False
                                                  MessageBox.Show("Masukkan angka kuantitas bulat minimal 1.", "Input Qty", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                                              End Sub
            gridWrap.Controls.Add(_dgvStaging)

            ' Bottom Summary & Action Bar
            Dim bottomBar As New Panel() With {.Dock = DockStyle.Bottom, .Height = 48, .Padding = New Padding(0, 8, 0, 0), .BackColor = Color.Transparent}
            _lblSummaryBar = BentoTheme.CreateLabel(
                "Total SKU: 0  |  Total Dus: 0  |  Total Unit Masuk: 0  |  Status: Menunggu Scan",
                BentoTheme.FontSemiBold(9.0F), BentoTheme.TextPrimary)
            _lblSummaryBar.Dock = DockStyle.Left
            _lblSummaryBar.AutoSize = True
            _lblSummaryBar.TextAlign = ContentAlignment.MiddleLeft

            Dim bottomBtns As New FlowLayoutPanel() With {
                .Dock = DockStyle.Right,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .FlowDirection = FlowDirection.RightToLeft,
                .WrapContents = False,
                .BackColor = Color.Transparent
            }

            _btnSubmitBatch = New BentoButton() With {
                .Text = "Simpan & Cetak Label",
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .CornerRadius = 11,
                .HorizontalPadding = 24,
                .Size = New Size(210, 38),
                .Font = BentoTheme.FontSemiBold(8.8F),
                .Margin = New Padding(8, 0, 0, 0)
            }
            AddHandler _btnSubmitBatch.Click, AddressOf OnSubmitBatchClick

            _btnClearStaging = New BentoButton() With {
                .Text = "Reset",
                .StyleVariant = BentoButtonVariant.Outline,
                .CornerRadius = 11,
                .HorizontalPadding = 22,
                .Size = New Size(104, 38),
                .Font = BentoTheme.FontSemiBold(8.5F),
                .Margin = New Padding(0)
            }
            AddHandler _btnClearStaging.Click, Sub(s, e)
                                                   If _stagingItems.Count = 0 Then Return
                                                   If MessageBox.Show("Reset semua item di daftar barang masuk?", "Konfirmasi", MessageBoxButtons.YesNo, MessageBoxIcon.Question) = DialogResult.Yes Then
                                                       _stagingItems.Clear()
                                                       RefreshStagingUi()
                                                   End If
                                               End Sub

            bottomBtns.Controls.Add(_btnSubmitBatch)
            bottomBtns.Controls.Add(_btnClearStaging)
            bottomBar.Controls.Add(bottomBtns)
            bottomBar.Controls.Add(_lblSummaryBar)

            card.Controls.Add(gridWrap)
            card.Controls.Add(bottomBar)
            card.Controls.Add(_bulkHost)
            card.Controls.Add(_scanControlsHost)
            card.Controls.Add(sec2TitleRow)
            Return card
        End Function

        Private Shared Function MakeFieldLabel(text As String) As Label
            Dim lbl As Label = BentoTheme.CreateLabel(text, BentoTheme.FontSemiBold(8.0F), BentoTheme.TextPrimary)
            lbl.Dock = DockStyle.Fill
            lbl.TextAlign = ContentAlignment.BottomLeft
            lbl.Padding = New Padding(0, 0, 0, 2)
            Return lbl
        End Function

        Private Sub ConfigureStagingGridColumns()
            _dgvStaging.AutoGenerateColumns = False
            _dgvStaging.ReadOnly = False
            _dgvStaging.EditMode = DataGridViewEditMode.EditOnEnter
            _dgvStaging.Columns.Clear()

            _dgvStaging.Columns.Add(New DataGridViewCheckBoxColumn() With {.Name = "IsSelected", .DataPropertyName = "IsSelected", .HeaderText = "✓", .AutoSizeMode = DataGridViewAutoSizeColumnMode.None, .Width = 44, .ReadOnly = False})
            _dgvStaging.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "SkuCode", .DataPropertyName = "SkuCode", .HeaderText = "SKU", .FillWeight = 10, .ReadOnly = True})
            _dgvStaging.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ProductName", .DataPropertyName = "ProductName", .HeaderText = "NAMA PRODUK", .FillWeight = 22, .ReadOnly = True})
            _dgvStaging.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ModeDisplay", .DataPropertyName = "ModeDisplay", .HeaderText = "MODE", .FillWeight = 10, .ReadOnly = True})
            _dgvStaging.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "QtyScan", .DataPropertyName = "QtyScan", .HeaderText = "QTY", .FillWeight = 7, .ReadOnly = False, .DefaultCellStyle = New DataGridViewCellStyle With {.Alignment = DataGridViewContentAlignment.MiddleCenter}})
            _dgvStaging.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "TotalBaseUnits", .DataPropertyName = "TotalBaseUnits", .HeaderText = "TOTAL PCS", .FillWeight = 9, .ReadOnly = True, .DefaultCellStyle = New DataGridViewCellStyle With {.Alignment = DataGridViewContentAlignment.MiddleCenter, .Format = "N0"}})
            _dgvStaging.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "PurchasePrice", .DataPropertyName = "PurchasePrice", .HeaderText = "HARGA BELI", .FillWeight = 11, .ReadOnly = False, .DefaultCellStyle = New DataGridViewCellStyle With {.Alignment = DataGridViewContentAlignment.MiddleRight, .Format = "N0"}})
            _dgvStaging.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "MfgDateDisplay", .DataPropertyName = "MfgDateDisplay", .HeaderText = "TGL PRODUKSI", .FillWeight = 11, .ReadOnly = True})
            _dgvStaging.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ExpiryDateDisplay", .DataPropertyName = "ExpiryDateDisplay", .HeaderText = "TGL KEDALUWARSA", .FillWeight = 12, .ReadOnly = True})
            _dgvStaging.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "TargetLocationCode", .DataPropertyName = "TargetLocationCode", .HeaderText = "GUDANG", .FillWeight = 10, .ReadOnly = True})
            _dgvStaging.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "FefoStatusDisplay", .DataPropertyName = "FefoStatusDisplay", .HeaderText = "STATUS", .FillWeight = 14, .ReadOnly = True})
            _dgvStaging.Columns.Add(New DataGridViewButtonColumn() With {.Name = "DeleteAction", .HeaderText = "AKSI", .Text = "Hapus", .UseColumnTextForButtonValue = True, .AutoSizeMode = DataGridViewAutoSizeColumnMode.None, .Width = 66, .ReadOnly = True})
        End Sub

        Private Function IsHeaderValid() As Boolean
            Dim sup As SupplierModel = TryCast(_cboSupplier.SelectedItem, SupplierModel)
            Return sup IsNot Nothing AndAlso
                   Not String.IsNullOrWhiteSpace(_txtBatchNumber.Text) AndAlso
                   Not String.IsNullOrWhiteSpace(_txtDoNo.Text) AndAlso
                   Not String.IsNullOrWhiteSpace(_txtTruckPlate.Text)
        End Function

        Private Sub EvaluateHeaderGate()
            Dim ready As Boolean = IsHeaderValid()
            _scanControlsHost.Enabled = ready
            _bulkHost.Enabled = ready
            _btnSubmitBatch.Enabled = ready AndAlso (_stagingItems.Count > 0)
            _badgeHeaderHint.Visible = Not ready
        End Sub

        Private Sub GenerateBatchCode()
            Dim sup As SupplierModel = TryCast(_cboSupplier.SelectedItem, SupplierModel)
            Dim prefix As String = "GR"
            If sup IsNot Nothing AndAlso Not String.IsNullOrWhiteSpace(sup.SupplierCode) Then
                Dim parts As String() = sup.SupplierCode.Split("-"c)
                prefix = If(parts.Length > 1 AndAlso parts(1).Length >= 2, parts(1).ToUpperInvariant(), sup.SupplierCode.Substring(0, Math.Min(3, sup.SupplierCode.Length)))
            End If
            _txtBatchNumber.Text = $"{prefix}-{DateTime.Now:yyMMdd-HHmm}"
        End Sub

        Private Sub SyncModeToggleButtons()
            _btnModeDus.IsActive = _isCartonMode
            _btnModePcs.IsActive = Not _isCartonMode
        End Sub

        Private Sub HandleBarcodeScan(rawCode As String)
            If Not IsHeaderValid() Then
                EvaluateHeaderGate()
                MessageBox.Show("Isi data surat jalan di atas untuk mulai scan.", "Data Surat Jalan", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            Dim match As ReceivingScanMatch = _receivingService.LookupProductByScanCode(rawCode)
            If match Is Nothing OrElse match.Product Is Nothing Then
                MessageBox.Show($"Barcode / SKU '{rawCode}' tidak ditemukan pada master produk.",
                                "Scan Tidak Dikenal", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                _txtExpressScan.Text = String.Empty
                _txtExpressScan.FocusInput()
                Return
            End If

            Dim useCarton As Boolean = If(match.IsCartonBarcode, True, _isCartonMode)
            If match.IsCartonBarcode AndAlso Not _isCartonMode Then
                _isCartonMode = True
                SyncModeToggleButtons()
            End If

            AddOrIncrementStagingItem(match.Product, useCarton)
            _txtExpressScan.Text = String.Empty
            _txtExpressScan.FocusInput()
        End Sub

        Private Sub OnManualAddClick(sender As Object, e As EventArgs)
            If Not IsHeaderValid() Then Return
            Dim prod As ProductModel = TryCast(_cboManualProduct.SelectedItem, ProductModel)
            If prod Is Nothing Then Return
            AddOrIncrementStagingItem(prod, _isCartonMode)
            _txtExpressScan.FocusInput()
        End Sub

        Private Sub AddOrIncrementStagingItem(product As ProductModel, isCarton As Boolean)
            Dim existing As InboundStagingItemModel = _stagingItems.FirstOrDefault(
                Function(x) x.ProductId = product.ProductId AndAlso x.IsCartonMode = isCarton)

            Dim targetItem As InboundStagingItemModel
            If existing IsNot Nothing Then
                existing.QtyScan += 1
                targetItem = existing
            Else
                Dim defLoc As LocationModel = TryCast(_cboBulkLocation.SelectedItem, LocationModel)
                If defLoc Is Nothing AndAlso _backroomLocations.Count > 0 Then
                    defLoc = _backroomLocations(0)
                End If
                Dim defaultBuyPrice As Decimal = If(isCarton,
                                                    product.DefaultPurchasePrice * CDec(Math.Max(1, product.PcsPerCarton)),
                                                    product.DefaultPurchasePrice)
                targetItem = New InboundStagingItemModel With {
                    .IsSelected = True,
                    .ProductId = product.ProductId,
                    .SkuCode = product.SkuCode,
                    .ProductName = product.ProductName,
                    .Unit = product.Unit,
                    .IsCartonMode = isCarton,
                    .PcsPerCarton = Math.Max(1, product.PcsPerCarton),
                    .QtyScan = 1,
                    .PurchasePrice = defaultBuyPrice,
                    .MfgDate = DateTime.Today,
                    .ExpiryDate = Nothing,
                    .TargetLocationId = If(defLoc IsNot Nothing, defLoc.LocationId, 0),
                    .TargetLocationCode = If(defLoc IsNot Nothing, defLoc.LocationCode, "-"),
                    .MinShelfLifeDays = product.MinShelfLifeDays,
                    .BatchNumber = _txtBatchNumber.Text.Trim()
                }
                _stagingItems.Add(targetItem)
            End If

            _highlightedProductId = targetItem.ProductId
            _highlightedCartonMode = targetItem.IsCartonMode
            RefreshStagingUi()

            Dim rowIdx As Integer = _stagingItems.IndexOf(targetItem)
            If rowIdx >= 0 AndAlso rowIdx < _dgvStaging.Rows.Count Then
                _dgvStaging.ClearSelection()
                _dgvStaging.Rows(rowIdx).Selected = True
                _dgvStaging.FirstDisplayedScrollingRowIndex = rowIdx
            End If
        End Sub

        Private Sub OnBulkQuickExpiryChanged(sender As Object, e As EventArgs)
            Dim digits As String = _txtBulkQuickExp.Text.Trim()
            If digits.Length <> 6 Then Return

            Dim parsed As DateTime
            If DateTime.TryParseExact(digits, "ddMMyy", CultureInfo.InvariantCulture, DateTimeStyles.None, parsed) Then
                _dtBulkExpiry.Value = parsed
            End If
        End Sub

        Private Sub OnToggleSelectAllClick(sender As Object, e As EventArgs)
            If _stagingItems.Count = 0 Then Return
            Dim anyUnchecked As Boolean = _stagingItems.Any(Function(i) Not i.IsSelected)
            For Each item As InboundStagingItemModel In _stagingItems
                item.IsSelected = anyUnchecked
            Next
            RefreshStagingUi()
        End Sub

        Private Sub OnApplyBulkAttributesClick(sender As Object, e As EventArgs)
            Dim selectedRows As List(Of InboundStagingItemModel) = _stagingItems.Where(Function(x) x.IsSelected).ToList()
            If selectedRows.Count = 0 Then
                MessageBox.Show("Centang minimal 1 baris produk pada tabel terlebih dahulu.",
                                "Pilih Item", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If

            Dim expDate As DateTime = _dtBulkExpiry.Value.Date
            Dim quickDigits As String = _txtBulkQuickExp.Text.Trim()
            If Not String.IsNullOrWhiteSpace(quickDigits) Then
                If quickDigits.Length <> 6 OrElse Not DateTime.TryParseExact(quickDigits, "ddMMyy", CultureInfo.InvariantCulture, DateTimeStyles.None, expDate) Then
                    MessageBox.Show("Format shortcut Kedaluwarsa harus 6 digit DDMMYY (mis. 150627).",
                                    "Format Tanggal Cepat", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    _txtBulkQuickExp.FocusInput()
                    Return
                End If
                _dtBulkExpiry.Value = expDate
            End If

            Dim mfgDate As DateTime = _dtBulkMfg.Value.Date
            Dim targetLoc As LocationModel = TryCast(_cboBulkLocation.SelectedItem, LocationModel)
            If targetLoc Is Nothing Then
                MessageBox.Show("Pilih Gudang tujuan terlebih dahulu.", "Gudang Tujuan", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            For Each item As InboundStagingItemModel In selectedRows
                item.MfgDate = mfgDate
                item.ExpiryDate = expDate
                item.TargetLocationId = targetLoc.LocationId
                item.TargetLocationCode = targetLoc.LocationCode
                If _numBulkPurchasePrice.Value > 0D Then
                    item.PurchasePrice = _numBulkPurchasePrice.Value
                End If
            Next

            _txtBulkQuickExp.Text = String.Empty
            _numBulkPurchasePrice.Value = 0D
            RefreshStagingUi()
        End Sub

        Private Sub OnGridDirtyStateChanged(sender As Object, e As EventArgs)
            If _dgvStaging.IsCurrentCellDirty AndAlso _dgvStaging.CurrentCell IsNot Nothing AndAlso
               _dgvStaging.CurrentCell.OwningColumn.Name = "IsSelected" Then
                _dgvStaging.CommitEdit(DataGridViewDataErrorContexts.Commit)
            End If
        End Sub

        Private Sub OnGridCellValueChanged(sender As Object, e As DataGridViewCellEventArgs)
            If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Return
            If _dgvStaging.Columns(e.ColumnIndex).Name = "IsSelected" Then
                UpdateBulkAndSummaryCounters()
            End If
        End Sub

        Private Sub OnGridCellEndEdit(sender As Object, e As DataGridViewCellEventArgs)
            If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Return
            Dim colName As String = _dgvStaging.Columns(e.ColumnIndex).Name
            If colName = "QtyScan" Then
                Dim item As InboundStagingItemModel = TryCast(_dgvStaging.Rows(e.RowIndex).DataBoundItem, InboundStagingItemModel)
                If item IsNot Nothing AndAlso item.QtyScan < 1 Then
                    item.QtyScan = 1
                End If
                RefreshStagingUi()
            ElseIf colName = "PurchasePrice" Then
                Dim item As InboundStagingItemModel = TryCast(_dgvStaging.Rows(e.RowIndex).DataBoundItem, InboundStagingItemModel)
                If item IsNot Nothing AndAlso item.PurchasePrice < 0D Then
                    item.PurchasePrice = 0D
                End If
                RefreshStagingUi()
            End If
        End Sub

        Private Sub OnGridCellContentClick(sender As Object, e As DataGridViewCellEventArgs)
            If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Return
            If _dgvStaging.Columns(e.ColumnIndex).Name = "DeleteAction" Then
                Dim item As InboundStagingItemModel = TryCast(_dgvStaging.Rows(e.RowIndex).DataBoundItem, InboundStagingItemModel)
                If item IsNot Nothing Then
                    _stagingItems.Remove(item)
                    RefreshStagingUi()
                End If
            End If
        End Sub

        Private Sub OnGridCellFormatting(sender As Object, e As DataGridViewCellFormattingEventArgs)
            If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Return
            Dim colName As String = _dgvStaging.Columns(e.ColumnIndex).Name
            Dim item As InboundStagingItemModel = TryCast(_dgvStaging.Rows(e.RowIndex).DataBoundItem, InboundStagingItemModel)

            If item IsNot Nothing AndAlso item.ProductId = _highlightedProductId AndAlso item.IsCartonMode = _highlightedCartonMode Then
                e.CellStyle.BackColor = ColorTranslator.FromHtml("#EEF8E1")
            End If

            If e.Value Is Nothing Then Return
            Dim txt As String = e.Value.ToString()

            If colName = "FefoStatusDisplay" OrElse colName = "ExpiryDateDisplay" Then
                If txt.StartsWith("LAYAK", StringComparison.OrdinalIgnoreCase) Then
                    e.CellStyle.BackColor = BentoTheme.ReleasedBg
                    e.CellStyle.ForeColor = BentoTheme.ReleasedText
                    e.CellStyle.Font = BentoTheme.FontBold(8.2F)
                ElseIf txt.StartsWith("DITOLAK", StringComparison.OrdinalIgnoreCase) Then
                    e.CellStyle.BackColor = BentoTheme.DangerBg
                    e.CellStyle.ForeColor = BentoTheme.DangerText
                    e.CellStyle.Font = BentoTheme.FontBold(8.2F)
                ElseIf txt = "LENGKAPI EXP" OrElse txt = "Belum Diisi" Then
                    e.CellStyle.BackColor = BentoTheme.QuarantineBg
                    e.CellStyle.ForeColor = BentoTheme.QuarantineText
                    e.CellStyle.Font = BentoTheme.FontBold(8.2F)
                End If
            End If
        End Sub

        Private Sub RefreshStagingUi()
            _stagingItems.ResetBindings()
            _dgvStaging.Invalidate()
            UpdateBulkAndSummaryCounters()
        End Sub

        Private Sub UpdateBulkAndSummaryCounters()
            Dim checkedCount As Integer = _stagingItems.Where(Function(i) i.IsSelected).Count()
            _btnApplyBulk.Text = $"Terapkan ke Item Terpilih ({checkedCount})"

            Dim allChecked As Boolean = (_stagingItems.Count > 0 AndAlso checkedCount = _stagingItems.Count)
            _btnSelectAll.Text = If(allChecked, "Batal Pilih", "Pilih Semua")

            Dim skuCount As Integer = _stagingItems.Select(Function(i) i.ProductId).Distinct().Count()
            Dim totalDus As Integer = _stagingItems.Where(Function(i) i.IsCartonMode).Sum(Function(i) i.QtyScan)
            Dim totalUnits As Integer = _stagingItems.Sum(Function(i) i.TotalBaseUnits)

            Dim statusText As String
            If _stagingItems.Count = 0 Then
                statusText = "Menunggu Scan"
                _lblSummaryBar.ForeColor = BentoTheme.TextSecondary
            Else
                Dim missingExp As Integer = _stagingItems.Where(Function(i) Not i.ExpiryDate.HasValue).Count()
                Dim rejectedCount As Integer = _stagingItems.Where(Function(i) i.ExpiryDate.HasValue AndAlso Not i.IsFefoAcceptable).Count()
                If missingExp > 0 Then
                    statusText = $"{missingExp} item belum diisi Exp Date"
                    _lblSummaryBar.ForeColor = BentoTheme.QuarantineText
                ElseIf rejectedCount > 0 Then
                    statusText = $"{rejectedCount} item ditolak"
                    _lblSummaryBar.ForeColor = BentoTheme.DangerText
                Else
                    statusText = "Semua Item Layak"
                    _lblSummaryBar.ForeColor = BentoTheme.ReleasedText
                End If
            End If

            _lblSummaryBar.Text = $"Total SKU: {skuCount}  |  Total Dus: {totalDus:N0}  |  Total Unit Masuk: {totalUnits:N0}  |  Status: {statusText}"
            _btnSubmitBatch.Enabled = IsHeaderValid() AndAlso (_stagingItems.Count > 0)
        End Sub

        Private Sub OnSubmitBatchClick(sender As Object, e As EventArgs)
            If Not IsHeaderValid() Then
                MessageBox.Show("Isi data surat jalan di atas terlebih dahulu.",
                                "Data Surat Jalan", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If _stagingItems.Count = 0 Then
                MessageBox.Show("Daftar barang masuk masih kosong. Silakan scan produk terlebih dahulu.",
                                "Daftar Barang", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If

            Dim sup As SupplierModel = TryCast(_cboSupplier.SelectedItem, SupplierModel)
            Dim batchCode As String = _txtBatchNumber.Text.Trim()
            For Each item As InboundStagingItemModel In _stagingItems
                item.BatchNumber = batchCode
            Next

            Dim missingExpRows As List(Of InboundStagingItemModel) = _stagingItems.Where(Function(i) Not i.ExpiryDate.HasValue).ToList()
            If missingExpRows.Count > 0 Then
                Dim idx As Integer = _stagingItems.IndexOf(missingExpRows(0))
                If idx >= 0 AndAlso idx < _dgvStaging.Rows.Count Then
                    _dgvStaging.ClearSelection()
                    _dgvStaging.Rows(idx).Selected = True
                End If
                MessageBox.Show($"{missingExpRows.Count} baris belum memiliki Tanggal Kedaluwarsa. Centang baris tersebut lalu klik 'Terapkan ke Item Terpilih'.",
                                "Lengkapi Tanggal Kedaluwarsa", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            Dim req As New BatchInboundRequest With {
                .SupplierId = sup.SupplierId,
                .BatchNumber = batchCode,
                .DeliveryOrderNo = _txtDoNo.Text.Trim(),
                .TruckPlateNo = _txtTruckPlate.Text.Trim(),
                .Notes = _txtNotes.Text.Trim(),
                .Items = _stagingItems.ToList()
            }

            Dim failingItems As List(Of InboundStagingItemModel) = _stagingItems.Where(Function(i) Not i.IsFefoAcceptable).ToList()
            If failingItems.Count > 0 Then
                Dim firstFailIdx As Integer = _stagingItems.IndexOf(failingItems(0))
                If firstFailIdx >= 0 AndAlso firstFailIdx < _dgvStaging.Rows.Count Then
                    _dgvStaging.ClearSelection()
                    _dgvStaging.Rows(firstFailIdx).Selected = True
                End If

                Dim failNames As String = String.Join(Environment.NewLine, failingItems.Select(Function(x) $"• {x.SkuCode} ({x.ProductName}): {x.FefoStatusDisplay}"))
                Dim choice As DialogResult = MessageBox.Show(
                    $"Item berikut gagal lolos standar umur simpan toko:{Environment.NewLine}{Environment.NewLine}{failNames}{Environment.NewLine}{Environment.NewLine}Catat item yang ditolak ke Log Aktivitas dan keluarkan dari daftar barang masuk?",
                    "Peringatan Masa Simpan",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Warning)

                If choice = DialogResult.Yes Then
                    Dim rejRes As ServiceResult(Of Integer) = _receivingService.LogRejectedInboundItems(req, failingItems)
                    If Not rejRes.Success Then
                        MessageBox.Show(rejRes.Message, "Gagal Mencatat Penolakan", MessageBoxButtons.OK, MessageBoxIcon.Error)
                        Return
                    End If
                    For Each f As InboundStagingItemModel In failingItems
                        _stagingItems.Remove(f)
                    Next
                    RefreshStagingUi()
                    MessageBox.Show(rejRes.Message, "Penolakan Tercatat", MessageBoxButtons.OK, MessageBoxIcon.Information)
                End If
                Return
            End If

            Dim res As ServiceResult(Of List(Of InventoryBatchModel)) = _receivingService.ProcessBatchGoodsReceipt(req)
            If Not res.Success Then
                MessageBox.Show(res.Message, "Simpan Inbound Gagal", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Return
            End If

            MessageBox.Show(res.Message, "Inbound Berhasil", MessageBoxButtons.OK, MessageBoxIcon.Information)

            If res.Data IsNot Nothing AndAlso res.Data.Count > 0 Then
                Using modal As New FrmBarcodeModal(res.Data)
                    modal.ShowDialog(FindForm())
                End Using
            End If

            _stagingItems.Clear()
            _highlightedProductId = -1
            _txtDoNo.Text = String.Empty
            _txtTruckPlate.Text = String.Empty
            _txtNotes.Text = String.Empty
            GenerateBatchCode()
            EvaluateHeaderGate()
            RefreshStagingUi()
        End Sub
    End Class
End Namespace
