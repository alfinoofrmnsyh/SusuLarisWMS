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
    ''' Unified Master Data CRUD (MST01 Products &amp; FEFO thresholds, MST02 Suppliers, MST03 Locations &amp; Racks).
    ''' </summary>
    Public Class UcMasterData
        Inherits UserControl

        Private Enum MasterTab
            Products = 0
            Suppliers = 1
            Locations = 2
        End Enum

        Private ReadOnly _masterService As MasterAdminService
        Private ReadOnly _exportService As ExportService

        Private _currentTab As MasterTab = MasterTab.Products
        Private _allProducts As New List(Of ProductModel)()
        Private _allSuppliers As New List(Of SupplierSummaryModel)()
        Private _allLocations As New List(Of LocationSummaryModel)()

        Private _editingProductId As Integer = 0
        Private _editingProductActive As Boolean = True
        Private _editingSupplierId As Integer = 0
        Private _editingSupplierActive As Boolean = True
        Private _editingLocationId As Integer = 0

        Private _tabProducts As BentoButton
        Private _tabSuppliers As BentoButton
        Private _tabLocations As BentoButton
        Private _badgeReadOnlyNotice As BentoBadge

        Private _txtSearch As BentoTextBox
        Private _btnNewRecord As BentoButton
        Private _btnExportExcel As BentoButton
        Private _dgv As DataGridView

        Private _pnlFormProduct As FlowLayoutPanel
        Private _lblProdFormTitle As Label
        Private _txtSku As BentoTextBox
        Private _txtBarcode As BentoTextBox
        Private _txtCartonBarcode As BentoTextBox
        Private _txtProdName As BentoTextBox
        Private _cboCategory As BentoComboBox
        Private _txtUnit As BentoTextBox
        Private _numSellingPrice As BentoNumericBox
        Private _lblPurchasePrice As Label
        Private _numPurchasePrice As BentoNumericBox
        Private _numPcsPerCarton As BentoNumericBox
        Private _numCartonPrice As BentoNumericBox
        Private _numMinShelfLife As BentoNumericBox
        Private _numMinDisplay As BentoNumericBox
        Private _numMinBackroom As BentoNumericBox
        Private _btnSaveProduct As BentoButton
        Private _btnToggleProduct As BentoButton

        Private _pnlFormSupplier As FlowLayoutPanel
        Private _lblSupFormTitle As Label
        Private _txtSupCode As BentoTextBox
        Private _txtSupName As BentoTextBox
        Private _txtSupPhone As BentoTextBox
        Private _txtSupAddress As BentoTextBox
        Private _btnSaveSupplier As BentoButton
        Private _btnToggleSupplier As BentoButton

        Private _pnlFormLocation As FlowLayoutPanel
        Private _lblLocFormTitle As Label
        Private _txtLocCode As BentoTextBox
        Private _txtLocName As BentoTextBox
        Private _cboLocType As BentoComboBox
        Private _btnSaveLocation As BentoButton

        Public Sub New(masterService As MasterAdminService, exportService As ExportService)
            _masterService = masterService
            _exportService = exportService
            InitializeUi()
        End Sub

        Public Sub OpenTab(tabIndex As Integer)
            Select Case tabIndex
                Case 1
                    _currentTab = MasterTab.Suppliers
                Case 2
                    _currentTab = MasterTab.Locations
                Case Else
                    _currentTab = MasterTab.Products
            End Select

            _tabProducts.IsActive = (_currentTab = MasterTab.Products)
            _tabSuppliers.IsActive = (_currentTab = MasterTab.Suppliers)
            _tabLocations.IsActive = (_currentTab = MasterTab.Locations)
            RefreshData()
        End Sub

        Public Sub RefreshData()
            Dim isAdmin As Boolean = AppSession.IsAdmin()
            _badgeReadOnlyNotice.Visible = Not isAdmin

            _pnlFormProduct.Visible = (_currentTab = MasterTab.Products)
            _pnlFormSupplier.Visible = (_currentTab = MasterTab.Suppliers)
            _pnlFormLocation.Visible = (_currentTab = MasterTab.Locations)

            _btnNewRecord.Enabled = isAdmin
            _btnSaveProduct.Enabled = isAdmin
            _btnToggleProduct.Enabled = isAdmin AndAlso _editingProductId > 0
            If _lblPurchasePrice IsNot Nothing Then _lblPurchasePrice.Visible = isAdmin
            If _numPurchasePrice IsNot Nothing Then _numPurchasePrice.Visible = isAdmin
            _btnSaveSupplier.Enabled = isAdmin
            _btnToggleSupplier.Enabled = isAdmin AndAlso _editingSupplierId > 0
            _btnSaveLocation.Enabled = isAdmin

            Select Case _currentTab
                Case MasterTab.Products
                    LoadCategoriesCombo()
                    _allProducts = _masterService.GetAllProducts(False)
                    BindProductsGrid()
                Case MasterTab.Suppliers
                    _allSuppliers = _masterService.GetSupplierSummaries()
                    BindSuppliersGrid()
                Case MasterTab.Locations
                    _allLocations = _masterService.GetLocationSummaries()
                    BindLocationsGrid()
            End Select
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
                .Width = 660,
                .WrapContents = False,
                .BackColor = Color.Transparent,
                .Padding = New Padding(0, 2, 0, 0)
            }
            _tabProducts = CreateTabButton("Master Produk (MST01)", MasterTab.Products, True)
            _tabSuppliers = CreateTabButton("Master Supplier (MST02)", MasterTab.Suppliers, False)
            _tabLocations = CreateTabButton("Lokasi & Rak (MST03)", MasterTab.Locations, False)
            tabFlow.Controls.AddRange(New Control() {_tabProducts, _tabSuppliers, _tabLocations})

            Dim rightTop As New FlowLayoutPanel() With {
                .Dock = DockStyle.Right,
                .Width = 340,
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

            _badgeReadOnlyNotice = New BentoBadge() With {
                .Text = "LIHAT SAJA (ADMIN ONLY)",
                .FillColor = BentoTheme.QuarantineBg,
                .BorderColor = BentoTheme.QuarantineBorder,
                .BadgeTextColor = BentoTheme.QuarantineText,
                .Margin = New Padding(0, 4, 8, 0),
                .Visible = False
            }
            rightTop.Controls.AddRange(New Control() {_btnExportExcel, _badgeReadOnlyNotice})

            topBar.Controls.Add(tabFlow)
            topBar.Controls.Add(rightTop)

            Dim split As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 2,
                .RowCount = 1,
                .BackColor = Color.Transparent,
                .Padding = New Padding(0, 8, 0, 0)
            }
            split.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 62.0F))
            split.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 38.0F))
            split.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            Dim leftCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(10),
                .Margin = New Padding(0, 0, 10, 0)
            }
            Dim searchBar As New Panel() With {.Dock = DockStyle.Top, .Height = 44, .BackColor = Color.Transparent}
            _txtSearch = New BentoTextBox() With {
                .PlaceholderText = "Filter cepat kode / nama / barcode...",
                .Dock = DockStyle.Left,
                .Width = 340
            }
            AddHandler _txtSearch.TextChanged, Sub(s, e) BindActiveGridFilter()

            _btnNewRecord = New BentoButton() With {
                .Text = "+ Tambah Baru",
                .StyleVariant = BentoButtonVariant.SoftSage,
                .CornerRadius = 10,
                .Dock = DockStyle.Right,
                .Size = New Size(146, 36)
            }
            AddHandler _btnNewRecord.Click, Sub(s, e) ResetCurrentForm()

            searchBar.Controls.Add(_txtSearch)
            searchBar.Controls.Add(_btnNewRecord)

            Dim gridWrap As New Panel() With {.Dock = DockStyle.Fill, .Padding = New Padding(0, 8, 0, 0), .BackColor = Color.Transparent}
            _dgv = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgv)
            AddHandler _dgv.CellFormatting, Sub(s, e)
                                                BentoGridHelper.FormatStatusCell(_dgv, e, "LocationType")
                                            End Sub
            AddHandler _dgv.SelectionChanged, AddressOf OnGridSelectionChanged
            gridWrap.Controls.Add(_dgv)

            leftCard.Controls.Add(gridWrap)
            leftCard.Controls.Add(searchBar)

            Dim rightCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(14),
                .Margin = New Padding(4, 0, 0, 0)
            }

            BuildProductForm()
            BuildSupplierForm()
            BuildLocationForm()
            rightCard.Controls.Add(_pnlFormProduct)
            rightCard.Controls.Add(_pnlFormSupplier)
            rightCard.Controls.Add(_pnlFormLocation)

            split.Controls.Add(leftCard, 0, 0)
            split.Controls.Add(rightCard, 1, 0)

            rootCard.Controls.Add(split)
            rootCard.Controls.Add(topBar)
            Controls.Add(rootCard)
        End Sub

        Private Function CreateTabButton(text As String, tab As MasterTab, active As Boolean) As BentoButton
            Dim btn As New BentoButton() With {
                .Text = text,
                .StyleVariant = BentoButtonVariant.SegmentedTab,
                .CornerRadius = 10,
                .HorizontalPadding = 22,
                .Size = New Size(206, 38),
                .IsActive = active,
                .Margin = New Padding(0, 0, 8, 0)
            }
            AddHandler btn.Click, Sub(s, e) OpenTab(CInt(tab))
            Return btn
        End Function

        Private Sub BuildProductForm()
            _pnlFormProduct = New FlowLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .FlowDirection = FlowDirection.TopDown,
                .WrapContents = False,
                .AutoScroll = True,
                .BackColor = Color.Transparent
            }
            _lblProdFormTitle = BentoTheme.CreateLabel("Tambah Produk Baru (MST01)", BentoTheme.FontBold(10.5F), BentoTheme.TextPrimary)
            _lblProdFormTitle.Margin = New Padding(0, 0, 0, 8)

            _txtSku = New BentoTextBox() With {.PlaceholderText = "Kode SKU (mis. UHT-FC-1L)", .Size = New Size(330, 36), .Margin = New Padding(0, 0, 0, 8)}
            _txtBarcode = New BentoTextBox() With {.PlaceholderText = "Barcode EAN-13 (Pcs)", .Size = New Size(330, 36), .Margin = New Padding(0, 0, 0, 8)}
            _txtCartonBarcode = New BentoTextBox() With {.PlaceholderText = "Barcode Dus / Karton (Opsional)", .Size = New Size(330, 36), .Margin = New Padding(0, 0, 0, 8)}
            _txtProdName = New BentoTextBox() With {.PlaceholderText = "Nama Lengkap Produk", .Size = New Size(330, 36), .Margin = New Padding(0, 0, 0, 8)}

            _cboCategory = New BentoComboBox() With {.Size = New Size(330, 36), .Margin = New Padding(0, 0, 0, 8)}
            _txtUnit = New BentoTextBox() With {.PlaceholderText = "Satuan (pcs, btl, kotak)", .Size = New Size(330, 36), .Margin = New Padding(0, 0, 0, 8), .Text = "pcs"}

            _numSellingPrice = New BentoNumericBox() With {.Size = New Size(330, 36), .Minimum = 0D, .Maximum = 99999999D, .Increment = 500D, .DecimalPlaces = 0, .Margin = New Padding(0, 0, 0, 8)}
            _lblPurchasePrice = MakeFieldLbl("Harga Modal Pcs (Rp)")
            _numPurchasePrice = New BentoNumericBox() With {.Size = New Size(330, 36), .Minimum = 0D, .Maximum = 99999999D, .Increment = 500D, .DecimalPlaces = 0, .Margin = New Padding(0, 0, 0, 8)}
            _numPcsPerCarton = New BentoNumericBox() With {.Size = New Size(110, 36), .Minimum = 1D, .Maximum = 999D, .DecimalPlaces = 0, .Value = 1D, .Margin = New Padding(0, 0, 10, 0)}
            _numCartonPrice = New BentoNumericBox() With {.Size = New Size(210, 36), .Minimum = 0D, .Maximum = 99999999D, .Increment = 1000D, .DecimalPlaces = 0, .Value = 0D, .Margin = New Padding(0)}

            Dim cartonRow As New FlowLayoutPanel() With {.Size = New Size(335, 42), .WrapContents = False, .BackColor = Color.Transparent, .Margin = New Padding(0, 0, 0, 8)}
            cartonRow.Controls.AddRange(New Control() {_numPcsPerCarton, _numCartonPrice})

            _numMinShelfLife = New BentoNumericBox() With {.Size = New Size(330, 36), .Minimum = 0D, .Maximum = 3650D, .DecimalPlaces = 0, .Value = 30D, .Margin = New Padding(0, 0, 0, 8)}
            _numMinDisplay = New BentoNumericBox() With {.Size = New Size(160, 36), .Minimum = 0D, .Maximum = 9999D, .DecimalPlaces = 0, .Value = 12D, .Margin = New Padding(0, 0, 10, 0)}
            _numMinBackroom = New BentoNumericBox() With {.Size = New Size(160, 36), .Minimum = 0D, .Maximum = 9999D, .DecimalPlaces = 0, .Value = 24D, .Margin = New Padding(0)}

            Dim minStockRow As New FlowLayoutPanel() With {.Size = New Size(335, 42), .WrapContents = False, .BackColor = Color.Transparent, .Margin = New Padding(0, 0, 0, 10)}
            minStockRow.Controls.AddRange(New Control() {_numMinDisplay, _numMinBackroom})

            _btnSaveProduct = New BentoButton() With {.Text = "Simpan Produk", .StyleVariant = BentoButtonVariant.PrimaryForest, .CornerRadius = 10, .Size = New Size(330, 40), .Margin = New Padding(0, 0, 0, 8)}
            AddHandler _btnSaveProduct.Click, AddressOf OnSaveProductClick

            _btnToggleProduct = New BentoButton() With {.Text = "Nonaktifkan Produk", .StyleVariant = BentoButtonVariant.Outline, .CornerRadius = 10, .Size = New Size(330, 38), .Enabled = False}
            AddHandler _btnToggleProduct.Click, AddressOf OnToggleProductClick

            _pnlFormProduct.Controls.AddRange(New Control() {
                _lblProdFormTitle,
                MakeFieldLbl("Kode SKU"), _txtSku,
                MakeFieldLbl("Barcode EAN (Pcs)"), _txtBarcode,
                MakeFieldLbl("Barcode Dus / Karton (Opsional)"), _txtCartonBarcode,
                MakeFieldLbl("Nama Produk"), _txtProdName,
                MakeFieldLbl("Kategori"), _cboCategory,
                MakeFieldLbl("Satuan"), _txtUnit,
                MakeFieldLbl("Harga Jual Pcs (Rp)"), _numSellingPrice,
                _lblPurchasePrice, _numPurchasePrice,
                MakeFieldLbl("Isi/Dus (Pcs)  |  Harga Jual per Dus (0 = Otomatis)"), cartonRow,
                MakeFieldLbl("Min. Shelf-Life Terima Barang (Hari)"), _numMinShelfLife,
                MakeFieldLbl("Min. Display  |  Min. Backroom"), minStockRow,
                _btnSaveProduct, _btnToggleProduct
            })
        End Sub

        Private Sub BuildSupplierForm()
            _pnlFormSupplier = New FlowLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .FlowDirection = FlowDirection.TopDown,
                .WrapContents = False,
                .AutoScroll = True,
                .BackColor = Color.Transparent,
                .Visible = False
            }
            _lblSupFormTitle = BentoTheme.CreateLabel("Tambah Supplier Baru (MST02)", BentoTheme.FontBold(10.5F), BentoTheme.TextPrimary)
            _lblSupFormTitle.Margin = New Padding(0, 0, 0, 10)

            _txtSupCode = New BentoTextBox() With {.PlaceholderText = "Kode Supplier (mis. SUP-ULTRA)", .Size = New Size(330, 36), .Margin = New Padding(0, 0, 0, 8)}
            _txtSupName = New BentoTextBox() With {.PlaceholderText = "Nama PT / Distributor", .Size = New Size(330, 36), .Margin = New Padding(0, 0, 0, 8)}
            _txtSupPhone = New BentoTextBox() With {.PlaceholderText = "Nomor Telepon", .Size = New Size(330, 36), .Margin = New Padding(0, 0, 0, 8)}
            _txtSupAddress = New BentoTextBox() With {.PlaceholderText = "Alamat Lengkap", .Size = New Size(330, 36), .Margin = New Padding(0, 0, 0, 14)}

            _btnSaveSupplier = New BentoButton() With {.Text = "Simpan Supplier", .StyleVariant = BentoButtonVariant.PrimaryForest, .CornerRadius = 10, .Size = New Size(330, 40), .Margin = New Padding(0, 0, 0, 8)}
            AddHandler _btnSaveSupplier.Click, AddressOf OnSaveSupplierClick

            _btnToggleSupplier = New BentoButton() With {.Text = "Nonaktifkan Supplier", .StyleVariant = BentoButtonVariant.Outline, .CornerRadius = 10, .Size = New Size(330, 38), .Enabled = False}
            AddHandler _btnToggleSupplier.Click, AddressOf OnToggleSupplierClick

            _pnlFormSupplier.Controls.AddRange(New Control() {
                _lblSupFormTitle,
                MakeFieldLbl("Kode Supplier"), _txtSupCode,
                MakeFieldLbl("Nama Supplier"), _txtSupName,
                MakeFieldLbl("Telepon"), _txtSupPhone,
                MakeFieldLbl("Alamat"), _txtSupAddress,
                _btnSaveSupplier, _btnToggleSupplier
            })
        End Sub

        Private Sub BuildLocationForm()
            _pnlFormLocation = New FlowLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .FlowDirection = FlowDirection.TopDown,
                .WrapContents = False,
                .AutoScroll = True,
                .BackColor = Color.Transparent,
                .Visible = False
            }
            _lblLocFormTitle = BentoTheme.CreateLabel("Tambah Lokasi & Rak Baru (MST03)", BentoTheme.FontBold(10.5F), BentoTheme.TextPrimary)
            _lblLocFormTitle.Margin = New Padding(0, 0, 0, 10)

            _txtLocCode = New BentoTextBox() With {.PlaceholderText = "Kode Lokasi (mis. DISP-CHILLER-02)", .Size = New Size(330, 36), .Margin = New Padding(0, 0, 0, 8)}
            _txtLocName = New BentoTextBox() With {.PlaceholderText = "Nama Area / Rak", .Size = New Size(330, 36), .Margin = New Padding(0, 0, 0, 8)}
            _cboLocType = New BentoComboBox() With {.Size = New Size(330, 36), .Margin = New Padding(0, 0, 0, 14)}
            _cboLocType.Items.AddRange(New Object() {"BACKROOM", "DISPLAY_SHELF"})
            _cboLocType.SelectedIndex = 0

            _btnSaveLocation = New BentoButton() With {.Text = "Simpan Lokasi", .StyleVariant = BentoButtonVariant.PrimaryForest, .CornerRadius = 10, .Size = New Size(330, 40)}
            AddHandler _btnSaveLocation.Click, AddressOf OnSaveLocationClick

            _pnlFormLocation.Controls.AddRange(New Control() {
                _lblLocFormTitle,
                MakeFieldLbl("Kode Lokasi"), _txtLocCode,
                MakeFieldLbl("Nama Lokasi / Rak"), _txtLocName,
                MakeFieldLbl("Tipe Area Penyimpanan"), _cboLocType,
                _btnSaveLocation
            })
        End Sub

        Private Shared Function MakeFieldLbl(text As String) As Label
            Dim lbl As Label = BentoTheme.CreateLabel(text, BentoTheme.FontSemiBold(8.0F), BentoTheme.TextSecondary)
            lbl.Margin = New Padding(0, 2, 0, 3)
            Return lbl
        End Function

        Private Sub LoadCategoriesCombo()
            Dim cats As List(Of CategoryModel) = _masterService.GetAllCategories()
            _cboCategory.DataSource = Nothing
            _cboCategory.DisplayMember = "CategoryName"
            _cboCategory.ValueMember = "CategoryId"
            _cboCategory.DataSource = cats
        End Sub

        Private Sub BindActiveGridFilter()
            Select Case _currentTab
                Case MasterTab.Products : BindProductsGrid()
                Case MasterTab.Suppliers : BindSuppliersGrid()
                Case MasterTab.Locations : BindLocationsGrid()
            End Select
        End Sub

        Private Sub BindProductsGrid()
            Dim kw As String = _txtSearch.Text.Trim().ToLowerInvariant()
            Dim filtered As List(Of ProductModel) = _allProducts.Where(Function(p) String.IsNullOrEmpty(kw) OrElse p.SkuCode.ToLowerInvariant().Contains(kw) OrElse p.ProductName.ToLowerInvariant().Contains(kw) OrElse p.BarcodeEan.ToLowerInvariant().Contains(kw) OrElse p.CartonBarcodeEan.ToLowerInvariant().Contains(kw) OrElse p.CategoryName.ToLowerInvariant().Contains(kw)).ToList()

            _dgv.DataSource = Nothing
            _dgv.AutoGenerateColumns = False
            _dgv.Columns.Clear()
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "SkuCode", .DataPropertyName = "SkuCode", .HeaderText = "SKU", .FillWeight = 12})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "BarcodeEan", .DataPropertyName = "BarcodeEan", .HeaderText = "BARCODE PCS", .FillWeight = 14})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ProductName", .DataPropertyName = "ProductName", .HeaderText = "PRODUK", .FillWeight = 24})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "SellingPrice", .DataPropertyName = "SellingPrice", .HeaderText = "HRG JUAL", .FillWeight = 11, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "N0"}})
            If AppSession.IsAdmin() Then
                _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "DefaultPurchasePrice", .DataPropertyName = "DefaultPurchasePrice", .HeaderText = "HARGA MODAL", .FillWeight = 11, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "N0"}})
                _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "MarginPercentDisplay", .DataPropertyName = "MarginPercentDisplay", .HeaderText = "MARGIN", .FillWeight = 8})
            End If
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "PcsPerCarton", .DataPropertyName = "PcsPerCarton", .HeaderText = "ISI/DUS", .FillWeight = 8})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "EffectiveCartonPrice", .DataPropertyName = "EffectiveCartonPrice", .HeaderText = "HRG DUS", .FillWeight = 12, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "N0"}})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "MinShelfLifeDays", .DataPropertyName = "MinShelfLifeDays", .HeaderText = "MIN HARI", .FillWeight = 10})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "IsActive", .DataPropertyName = "IsActive", .HeaderText = "AKTIF", .FillWeight = 9})
            _dgv.DataSource = filtered
        End Sub

        Private Sub BindSuppliersGrid()
            Dim kw As String = _txtSearch.Text.Trim().ToLowerInvariant()
            Dim filtered As List(Of SupplierSummaryModel) = _allSuppliers.Where(Function(s) String.IsNullOrEmpty(kw) OrElse s.SupplierCode.ToLowerInvariant().Contains(kw) OrElse s.SupplierName.ToLowerInvariant().Contains(kw)).ToList()

            _dgv.DataSource = Nothing
            _dgv.AutoGenerateColumns = False
            _dgv.Columns.Clear()
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "SupplierCode", .DataPropertyName = "SupplierCode", .HeaderText = "KODE", .FillWeight = 14})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "SupplierName", .DataPropertyName = "SupplierName", .HeaderText = "NAMA SUPPLIER", .FillWeight = 28})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "Phone", .DataPropertyName = "Phone", .HeaderText = "TELEPON", .FillWeight = 16})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "AcceptedBatches", .DataPropertyName = "AcceptedBatches", .HeaderText = "DITERIMA", .FillWeight = 10})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "RejectedBatches", .DataPropertyName = "RejectedBatches", .HeaderText = "DITOLAK", .FillWeight = 10})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "RejectionRateDisplay", .DataPropertyName = "RejectionRateDisplay", .HeaderText = "RASIO TOLAK", .FillWeight = 14})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "IsActive", .DataPropertyName = "IsActive", .HeaderText = "AKTIF", .FillWeight = 8})
            _dgv.DataSource = filtered
        End Sub

        Private Sub BindLocationsGrid()
            Dim kw As String = _txtSearch.Text.Trim().ToLowerInvariant()
            Dim filtered As List(Of LocationSummaryModel) = _allLocations.Where(Function(l) String.IsNullOrEmpty(kw) OrElse l.LocationCode.ToLowerInvariant().Contains(kw) OrElse l.LocationName.ToLowerInvariant().Contains(kw) OrElse l.LocationType.ToLowerInvariant().Contains(kw)).ToList()

            _dgv.DataSource = Nothing
            _dgv.AutoGenerateColumns = False
            _dgv.Columns.Clear()
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "LocationCode", .DataPropertyName = "LocationCode", .HeaderText = "KODE RAK", .FillWeight = 20})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "LocationName", .DataPropertyName = "LocationName", .HeaderText = "NAMA LOKASI", .FillWeight = 32})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "LocationType", .DataPropertyName = "LocationType", .HeaderText = "TIPE AREA", .FillWeight = 20})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ActiveBatchCount", .DataPropertyName = "ActiveBatchCount", .HeaderText = "BATCH AKTIF", .FillWeight = 14})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ActiveTotalUnits", .DataPropertyName = "ActiveTotalUnits", .HeaderText = "TOTAL UNIT", .FillWeight = 14})
            _dgv.DataSource = filtered
        End Sub

        Private Sub OnGridSelectionChanged(sender As Object, e As EventArgs)
            If _dgv.SelectedRows.Count = 0 Then Return
            Dim isAdmin As Boolean = AppSession.IsAdmin()

            Select Case _currentTab
                Case MasterTab.Products
                    Dim p As ProductModel = TryCast(_dgv.SelectedRows(0).DataBoundItem, ProductModel)
                    If p Is Nothing Then Return
                    _editingProductId = p.ProductId
                    _editingProductActive = p.IsActive
                    _lblProdFormTitle.Text = $"Edit Produk: {p.SkuCode}"
                    _txtSku.Text = p.SkuCode
                    _txtBarcode.Text = p.BarcodeEan
                    _txtCartonBarcode.Text = p.CartonBarcodeEan
                    _txtProdName.Text = p.ProductName
                    _cboCategory.SelectedValue = p.CategoryId
                    _txtUnit.Text = p.Unit
                    _numSellingPrice.Value = p.SellingPrice
                    _numPurchasePrice.Value = p.DefaultPurchasePrice
                    _numPcsPerCarton.Value = CDec(Math.Max(1, p.PcsPerCarton))
                    _numCartonPrice.Value = If(p.CartonSellingPrice.HasValue, p.CartonSellingPrice.Value, 0D)
                    _numMinShelfLife.Value = CDec(p.MinShelfLifeDays)
                    _numMinDisplay.Value = CDec(p.MinDisplayStock)
                    _numMinBackroom.Value = CDec(p.MinBackroomStock)
                    _btnToggleProduct.Text = If(p.IsActive, "Nonaktifkan Produk", "Aktifkan Kembali Produk")
                    _btnToggleProduct.Enabled = isAdmin

                Case MasterTab.Suppliers
                    Dim s As SupplierSummaryModel = TryCast(_dgv.SelectedRows(0).DataBoundItem, SupplierSummaryModel)
                    If s Is Nothing Then Return
                    _editingSupplierId = s.SupplierId
                    _editingSupplierActive = s.IsActive
                    _lblSupFormTitle.Text = $"Edit Supplier: {s.SupplierCode}"
                    _txtSupCode.Text = s.SupplierCode
                    _txtSupName.Text = s.SupplierName
                    _txtSupPhone.Text = s.Phone
                    _txtSupAddress.Text = s.Address
                    _btnToggleSupplier.Text = If(s.IsActive, "Nonaktifkan Supplier", "Aktifkan Kembali Supplier")
                    _btnToggleSupplier.Enabled = isAdmin

                Case MasterTab.Locations
                    Dim l As LocationSummaryModel = TryCast(_dgv.SelectedRows(0).DataBoundItem, LocationSummaryModel)
                    If l Is Nothing Then Return
                    _editingLocationId = l.LocationId
                    _lblLocFormTitle.Text = $"Edit Lokasi: {l.LocationCode}"
                    _txtLocCode.Text = l.LocationCode
                    _txtLocName.Text = l.LocationName
                    _cboLocType.SelectedItem = l.LocationType
            End Select
        End Sub

        Private Sub ResetCurrentForm()
            Select Case _currentTab
                Case MasterTab.Products
                    _editingProductId = 0
                    _editingProductActive = True
                    _lblProdFormTitle.Text = "Tambah Produk Baru (MST01)"
                    _txtSku.Text = String.Empty
                    _txtBarcode.Text = String.Empty
                    _txtCartonBarcode.Text = String.Empty
                    _txtProdName.Text = String.Empty
                    _txtUnit.Text = "pcs"
                    _numSellingPrice.Value = 10000D
                    _numPurchasePrice.Value = 8500D
                    _numPcsPerCarton.Value = 1D
                    _numCartonPrice.Value = 0D
                    _numMinShelfLife.Value = 30D
                    _numMinDisplay.Value = 12D
                    _numMinBackroom.Value = 24D
                    _btnToggleProduct.Enabled = False
                Case MasterTab.Suppliers
                    _editingSupplierId = 0
                    _editingSupplierActive = True
                    _lblSupFormTitle.Text = "Tambah Supplier Baru (MST02)"
                    _txtSupCode.Text = String.Empty
                    _txtSupName.Text = String.Empty
                    _txtSupPhone.Text = String.Empty
                    _txtSupAddress.Text = String.Empty
                    _btnToggleSupplier.Enabled = False
                Case MasterTab.Locations
                    _editingLocationId = 0
                    _lblLocFormTitle.Text = "Tambah Lokasi & Rak Baru (MST03)"
                    _txtLocCode.Text = String.Empty
                    _txtLocName.Text = String.Empty
                    _cboLocType.SelectedIndex = 0
            End Select
        End Sub

        Private Sub OnSaveProductClick(sender As Object, e As EventArgs)
            Dim cat As CategoryModel = TryCast(_cboCategory.SelectedItem, CategoryModel)
            Dim model As New ProductModel With {
                .ProductId = _editingProductId,
                .SkuCode = _txtSku.Text,
                .BarcodeEan = _txtBarcode.Text,
                .CartonBarcodeEan = _txtCartonBarcode.Text,
                .ProductName = _txtProdName.Text,
                .CategoryId = If(cat IsNot Nothing, cat.CategoryId, 0),
                .Unit = _txtUnit.Text,
                .SellingPrice = _numSellingPrice.Value,
                .DefaultPurchasePrice = _numPurchasePrice.Value,
                .PcsPerCarton = CInt(_numPcsPerCarton.Value),
                .CartonSellingPrice = If(_numCartonPrice.Value > 0D, CType(_numCartonPrice.Value, Decimal?), CType(Nothing, Decimal?)),
                .MinShelfLifeDays = CInt(_numMinShelfLife.Value),
                .MinDisplayStock = CInt(_numMinDisplay.Value),
                .MinBackroomStock = CInt(_numMinBackroom.Value),
                .IsActive = _editingProductActive
            }
            Dim res As ServiceResult(Of ProductModel) = _masterService.SaveProduct(model)
            If Not res.Success Then
                MessageBox.Show(res.Message, "Simpan Produk Gagal", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            MessageBox.Show(res.Message, "Sukses", MessageBoxButtons.OK, MessageBoxIcon.Information)
            ResetCurrentForm()
            RefreshData()
        End Sub

        Private Sub OnToggleProductClick(sender As Object, e As EventArgs)
            If _editingProductId <= 0 Then Return
            Dim res As ServiceResult(Of Boolean) = _masterService.ToggleProductActive(_editingProductId, Not _editingProductActive)
            If Not res.Success Then
                MessageBox.Show(res.Message, "Gagal", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            MessageBox.Show(res.Message, "Status Diperbarui", MessageBoxButtons.OK, MessageBoxIcon.Information)
            RefreshData()
        End Sub

        Private Sub OnSaveSupplierClick(sender As Object, e As EventArgs)
            Dim model As New SupplierModel With {
                .SupplierId = _editingSupplierId,
                .SupplierCode = _txtSupCode.Text,
                .SupplierName = _txtSupName.Text,
                .Phone = _txtSupPhone.Text,
                .Address = _txtSupAddress.Text,
                .IsActive = _editingSupplierActive
            }
            Dim res As ServiceResult(Of SupplierModel) = _masterService.SaveSupplier(model)
            If Not res.Success Then
                MessageBox.Show(res.Message, "Simpan Supplier Gagal", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            MessageBox.Show(res.Message, "Sukses", MessageBoxButtons.OK, MessageBoxIcon.Information)
            ResetCurrentForm()
            RefreshData()
        End Sub

        Private Sub OnToggleSupplierClick(sender As Object, e As EventArgs)
            If _editingSupplierId <= 0 Then Return
            Dim res As ServiceResult(Of Boolean) = _masterService.ToggleSupplierActive(_editingSupplierId, Not _editingSupplierActive)
            If Not res.Success Then
                MessageBox.Show(res.Message, "Gagal", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            MessageBox.Show(res.Message, "Status Diperbarui", MessageBoxButtons.OK, MessageBoxIcon.Information)
            RefreshData()
        End Sub

        Private Sub OnSaveLocationClick(sender As Object, e As EventArgs)
            Dim locType As String = If(_cboLocType.SelectedItem IsNot Nothing, _cboLocType.SelectedItem.ToString(), "BACKROOM")
            Dim model As New LocationModel With {
                .LocationId = _editingLocationId,
                .LocationCode = _txtLocCode.Text,
                .LocationName = _txtLocName.Text,
                .LocationType = locType
            }
            Dim res As ServiceResult(Of LocationModel) = _masterService.SaveLocation(model)
            If Not res.Success Then
                MessageBox.Show(res.Message, "Simpan Lokasi Gagal", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            MessageBox.Show(res.Message, "Sukses", MessageBoxButtons.OK, MessageBoxIcon.Information)
            ResetCurrentForm()
            RefreshData()
        End Sub

        Private Sub OnExportClick(sender As Object, e As EventArgs)
            Dim label As String = If(_currentTab = MasterTab.Products, "MasterProduk", If(_currentTab = MasterTab.Suppliers, "MasterSupplier", "MasterLokasi"))
            Using sfd As New SaveFileDialog() With {
                .Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                .FileName = $"SusuLarisKRW_{label}_{DateTime.Now:yyyyMMdd_HHmm}.xlsx",
                .Title = $"Export {label}"
            }
                If sfd.ShowDialog(FindForm()) = DialogResult.OK Then
                    _exportService.ExportDataGridViewToExcel(_dgv, label, sfd.FileName, $"SusuLarisKRW — {label}")
                    MessageBox.Show($"Data {label} berhasil diekspor ke:{Environment.NewLine}{sfd.FileName}",
                                    "Export Excel Selesai", MessageBoxButtons.OK, MessageBoxIcon.Information)
                End If
            End Using
        End Sub
    End Class
End Namespace

