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
    ''' Unified Batch Monitoring (BACKROOM/DISPLAY_SHELF), Stock Card Ledger,
    ''' and Immutable Audit Trail with Excel export and Admin Stock Adjustment / Expired Write-Off.
    ''' </summary>
    Public Class UcStockAndAudit
        Inherits UserControl

        Private Enum ActiveTab
            Batches
            StockCard
            AuditTrail
        End Enum

        Private ReadOnly _adminService As InventoryAdminService
        Private ReadOnly _exportService As ExportService

        Private _currentTab As ActiveTab = ActiveTab.Batches
        Private _locationFilter As String = "ALL"
        Private _batchStatusFilter As String = Nothing

        Private _currentBatches As New List(Of InventoryBatchModel)()
        Private _currentMovements As New List(Of StockMovementModel)()
        Private _currentAudits As New List(Of AuditTrailModel)()

        Private _tabBatches As BentoButton
        Private _tabStockCard As BentoButton
        Private _tabAuditTrail As BentoButton

        Private _locPanel As FlowLayoutPanel
        Private _locAll As BentoButton
        Private _locBackroom As BentoButton
        Private _locDisplay As BentoButton
        Private _locExpiredOnly As BentoButton

        Private _txtSearch As BentoTextBox
        Private _btnAdjustStock As BentoButton
        Private _btnWriteOff As BentoButton
        Private _btnViewBarcode As BentoButton
        Private _btnExportExcel As BentoButton
        Private _dgv As DataGridView

        Public Sub New(adminService As InventoryAdminService, exportService As ExportService)
            _adminService = adminService
            _exportService = exportService
            InitializeUi()
        End Sub

        Public Sub OpenTab(tabIndex As Integer, Optional filterStatus As String = "", Optional openAdjustment As Boolean = False)
            _currentTab = CType(Math.Max(0, Math.Min(2, tabIndex)), ActiveTab)
            _tabBatches.IsActive = (_currentTab = ActiveTab.Batches)
            _tabStockCard.IsActive = (_currentTab = ActiveTab.StockCard)
            _tabAuditTrail.IsActive = (_currentTab = ActiveTab.AuditTrail)

            _batchStatusFilter = If(String.IsNullOrWhiteSpace(filterStatus), Nothing, filterStatus.Trim().ToUpperInvariant())
            If _locExpiredOnly IsNot Nothing Then
                _locExpiredOnly.IsActive = (_batchStatusFilter = "EXPIRED")
            End If

            RefreshData()

            If openAdjustment AndAlso _currentTab = ActiveTab.Batches AndAlso AppSession.IsAdmin() AndAlso _dgv.Rows.Count > 0 Then
                If _dgv.SelectedRows.Count = 0 Then
                    _dgv.Rows(0).Selected = True
                End If
                OnAdjustStockClick(Me, EventArgs.Empty)
            End If
        End Sub

        Public Sub RefreshData()
            Dim isBatchTab As Boolean = (_currentTab = ActiveTab.Batches)
            Dim isAdmin As Boolean = AppSession.IsAdmin()

            If _locPanel.Parent IsNot Nothing Then _locPanel.Parent.Visible = isBatchTab
            _locPanel.Visible = isBatchTab
            _btnViewBarcode.Visible = isBatchTab
            _btnAdjustStock.Visible = isBatchTab AndAlso isAdmin
            _btnWriteOff.Visible = isBatchTab AndAlso isAdmin

            Dim keyword As String = _txtSearch.Text
            Select Case _currentTab
                Case ActiveTab.Batches
                    _currentBatches = _adminService.GetBatches(_locationFilter, Nothing, keyword, False, _batchStatusFilter)
                    BindBatches()
                Case ActiveTab.StockCard
                    _currentMovements = _adminService.GetStockMovements(Nothing, Nothing, Nothing, keyword)
                    BindStockCard()
                Case ActiveTab.AuditTrail
                    _currentAudits = _adminService.GetAuditLogs(Nothing, Nothing, Nothing, keyword)
                    BindAuditTrail()
            End Select
        End Sub

        Private Sub InitializeUi()
            BackColor = BentoTheme.CanvasBg
            Dock = DockStyle.Fill
            Padding = New Padding(20, 8, 20, 20)

            Dim card As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.CardSurface,
                .CornerRadius = 20,
                .BorderThickness = 0.0F,
                .Padding = New Padding(18)
            }

            Dim toolbar As New Panel() With {.Dock = DockStyle.Top, .Height = 102, .BackColor = Color.Transparent}

            ' Row 1: Segmented Tabs + Action Buttons
            Dim tabsContainer As New BentoCard() With {
                .Dock = DockStyle.Left,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .SurfaceColor = BentoTheme.IconBadgeBg,
                .CornerRadius = 12,
                .BorderThickness = 0.0F,
                .Padding = New Padding(4, 3, 4, 3)
            }
            Dim tabsFlow As New FlowLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .WrapContents = False,
                .BackColor = Color.Transparent
            }
            _tabBatches = CreateTabButton("Stok per Batch & Lokasi", ActiveTab.Batches, True)
            _tabStockCard = CreateTabButton("Mutasi Stok", ActiveTab.StockCard, False)
            _tabAuditTrail = CreateTabButton("Log Aktivitas", ActiveTab.AuditTrail, False)
            tabsFlow.Controls.AddRange(New Control() {_tabBatches, _tabStockCard, _tabAuditTrail})
            tabsContainer.Controls.Add(tabsFlow)

            Dim rightActions As New FlowLayoutPanel() With {
                .Dock = DockStyle.Right,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .WrapContents = False,
                .FlowDirection = FlowDirection.RightToLeft,
                .BackColor = Color.Transparent
            }

            _btnExportExcel = New BentoButton() With {
                .Text = "Export Excel (.xlsx)",
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .CornerRadius = 10,
                .HorizontalPadding = 28,
                .Size = New Size(176, 38),
                .Margin = New Padding(8, 0, 0, 0)
            }
            AddHandler _btnExportExcel.Click, AddressOf OnExportExcelClick

            _btnWriteOff = New BentoButton() With {
                .Text = "Write-Off Expired",
                .StyleVariant = BentoButtonVariant.Destructive,
                .CornerRadius = 10,
                .HorizontalPadding = 24,
                .Size = New Size(148, 38),
                .Margin = New Padding(8, 0, 0, 0)
            }
            AddHandler _btnWriteOff.Click, AddressOf OnWriteOffExpiredClick

            _btnAdjustStock = New BentoButton() With {
                .Text = "Stock Adjustment",
                .StyleVariant = BentoButtonVariant.Outline,
                .CornerRadius = 10,
                .HorizontalPadding = 24,
                .Size = New Size(154, 38),
                .Margin = New Padding(8, 0, 0, 0)
            }
            AddHandler _btnAdjustStock.Click, AddressOf OnAdjustStockClick

            _btnViewBarcode = New BentoButton() With {
                .Text = "Barcode",
                .StyleVariant = BentoButtonVariant.Outline,
                .CornerRadius = 10,
                .HorizontalPadding = 22,
                .Size = New Size(98, 38),
                .Margin = New Padding(8, 0, 0, 0)
            }
            AddHandler _btnViewBarcode.Click, AddressOf OnViewBarcodeClick

            rightActions.Controls.Add(_btnExportExcel)
            rightActions.Controls.Add(_btnWriteOff)
            rightActions.Controls.Add(_btnAdjustStock)
            rightActions.Controls.Add(_btnViewBarcode)

            Dim row1 As New Panel() With {.Dock = DockStyle.Top, .Height = 44, .BackColor = Color.Transparent}
            row1.Controls.Add(tabsContainer)
            row1.Controls.Add(rightActions)

            ' Row 2: Search + Location Filter Pills
            Dim row2 As New Panel() With {.Dock = DockStyle.Top, .Height = 48, .Padding = New Padding(0, 6, 0, 0), .BackColor = Color.Transparent}

            Dim searchFlow As New FlowLayoutPanel() With {
                .Dock = DockStyle.Left,
                .AutoSize = True,
                .WrapContents = False,
                .BackColor = Color.Transparent
            }
            _txtSearch = New BentoTextBox() With {
                .Size = New Size(350, 40),
                .Margin = New Padding(0, 0, 8, 0),
                .PlaceholderText = "Cari SKU, Batch, Produk, Lokasi, atau Ref..."
            }
            AddHandler _txtSearch.EnterPressed, Sub(s, e) RefreshData()

            Dim btnSearch As New BentoButton() With {
                .Text = "Filter",
                .StyleVariant = BentoButtonVariant.Outline,
                .CornerRadius = 10,
                .HorizontalPadding = 24,
                .Size = New Size(88, 40),
                .Margin = New Padding(0)
            }
            AddHandler btnSearch.Click, Sub(s, e) RefreshData()
            searchFlow.Controls.AddRange(New Control() {_txtSearch, btnSearch})

            Dim locWrap As New BentoCard() With {
                .Dock = DockStyle.Right,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .SurfaceColor = BentoTheme.IconBadgeBg,
                .CornerRadius = 12,
                .BorderThickness = 0.0F,
                .Padding = New Padding(4, 3, 4, 3)
            }
            _locPanel = New FlowLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .WrapContents = False,
                .FlowDirection = FlowDirection.RightToLeft,
                .BackColor = Color.Transparent
            }
            _locExpiredOnly = New BentoButton() With {
                .Text = "Expired Only",
                .StyleVariant = BentoButtonVariant.SegmentedTab,
                .CornerRadius = 10,
                .HorizontalPadding = 20,
                .Size = New Size(112, 32),
                .Font = BentoTheme.FontSemiBold(8.0F),
                .Margin = New Padding(6, 0, 0, 0)
            }
            AddHandler _locExpiredOnly.Click, Sub(s, e)
                                                  _batchStatusFilter = If(_batchStatusFilter = "EXPIRED", Nothing, "EXPIRED")
                                                  _locExpiredOnly.IsActive = (_batchStatusFilter = "EXPIRED")
                                                  RefreshData()
                                              End Sub

            _locDisplay = CreateLocationPill("Rak Toko", "DISPLAY_SHELF")
            _locBackroom = CreateLocationPill("Gudang", "BACKROOM")
            _locAll = CreateLocationPill("Semua Area", "ALL")
            _locAll.IsActive = True
            _locPanel.Controls.AddRange(New Control() {_locExpiredOnly, _locDisplay, _locBackroom, _locAll})
            locWrap.Controls.Add(_locPanel)

            row2.Controls.Add(searchFlow)
            row2.Controls.Add(locWrap)

            toolbar.Controls.Add(row2)
            toolbar.Controls.Add(row1)

            Dim gridWrap As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(6)
            }
            _dgv = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgv)
            AddHandler _dgv.CellFormatting, Sub(s, e)
                                                BentoGridHelper.FormatStatusCell(_dgv, e, "EwsStatus", "LocationType", "MovementType", "ActionType")
                                            End Sub
            gridWrap.Controls.Add(_dgv)

            card.Controls.Add(gridWrap)
            card.Controls.Add(toolbar)
            Controls.Add(card)
        End Sub

        Private Function CreateTabButton(text As String, tab As ActiveTab, active As Boolean) As BentoButton
            Dim btn As New BentoButton() With {
                .Text = text,
                .StyleVariant = BentoButtonVariant.SegmentedTab,
                .CornerRadius = 10,
                .HorizontalPadding = 24,
                .Size = New Size(168, 38),
                .IsActive = active,
                .Margin = New Padding(0, 0, 8, 0)
            }
            AddHandler btn.Click, Sub(s, e)
                                      _currentTab = tab
                                      _tabBatches.IsActive = (tab = ActiveTab.Batches)
                                      _tabStockCard.IsActive = (tab = ActiveTab.StockCard)
                                      _tabAuditTrail.IsActive = (tab = ActiveTab.AuditTrail)
                                      RefreshData()
                                  End Sub
            Return btn
        End Function

        Private Function CreateLocationPill(labelText As String, locType As String) As BentoButton
            Dim btn As New BentoButton() With {
                .Text = labelText,
                .StyleVariant = BentoButtonVariant.SegmentedTab,
                .CornerRadius = 10,
                .HorizontalPadding = 20,
                .Size = New Size(96, 32),
                .Font = BentoTheme.FontSemiBold(8.0F),
                .Margin = New Padding(6, 0, 0, 0)
            }
            AddHandler btn.Click, Sub(s, e)
                                      _locationFilter = locType
                                      _locAll.IsActive = (locType = "ALL")
                                      _locBackroom.IsActive = (locType = "BACKROOM")
                                      _locDisplay.IsActive = (locType = "DISPLAY_SHELF")
                                      RefreshData()
                                  End Sub
            Return btn
        End Function

        Private Sub BindBatches()
            _dgv.DataSource = Nothing
            _dgv.AutoGenerateColumns = False
            _dgv.Columns.Clear()

            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "SkuCode", .DataPropertyName = "SkuCode", .HeaderText = "SKU", .FillWeight = 10})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ProductName", .DataPropertyName = "ProductName", .HeaderText = "PRODUK", .FillWeight = 21})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "BatchNumber", .DataPropertyName = "BatchNumber", .HeaderText = "BATCH", .FillWeight = 12})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "LocationCode", .DataPropertyName = "LocationCode", .HeaderText = "LOKASI", .FillWeight = 10})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "LocationType", .DataPropertyName = "LocationType", .HeaderText = "AREA", .FillWeight = 12})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ExpiryDate", .DataPropertyName = "ExpiryDate", .HeaderText = "TGL EXP", .FillWeight = 10, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "yyyy-MM-dd"}})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "DaysRemaining", .DataPropertyName = "DaysRemaining", .HeaderText = "SISA HARI", .FillWeight = 8})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "QtyOnHand", .DataPropertyName = "QtyOnHand", .HeaderText = "STOK", .FillWeight = 7})
            If AppSession.IsAdmin() Then
                _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "UnitCostPrice", .DataPropertyName = "UnitCostPrice", .HeaderText = "HARGA MODAL", .FillWeight = 10, .DefaultCellStyle = New DataGridViewCellStyle With {.Alignment = DataGridViewContentAlignment.MiddleRight, .Format = "N0"}})
                _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "MarginPercentDisplay", .DataPropertyName = "MarginPercentDisplay", .HeaderText = "MARGIN", .FillWeight = 7, .DefaultCellStyle = New DataGridViewCellStyle With {.Alignment = DataGridViewContentAlignment.MiddleCenter}})
            End If
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "EwsStatus", .DataPropertyName = "EwsStatus", .HeaderText = "STATUS", .FillWeight = 10})

            _dgv.DataSource = _currentBatches
        End Sub

        Private Sub BindStockCard()
            _dgv.DataSource = Nothing
            _dgv.AutoGenerateColumns = False
            _dgv.Columns.Clear()

            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "CreatedAt", .DataPropertyName = "CreatedAt", .HeaderText = "WAKTU", .FillWeight = 14, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "yyyy-MM-dd HH:mm"}})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "MovementType", .DataPropertyName = "MovementType", .HeaderText = "TIPE", .FillWeight = 13})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "BatchNumber", .DataPropertyName = "BatchNumber", .HeaderText = "BATCH", .FillWeight = 12})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ProductName", .DataPropertyName = "ProductName", .HeaderText = "PRODUK", .FillWeight = 20})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "LocationCode", .DataPropertyName = "LocationCode", .HeaderText = "LOKASI", .FillWeight = 10})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "QtyChange", .DataPropertyName = "QtyChange", .HeaderText = "DELTA", .FillWeight = 7, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "+0;-0;0"}})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "QtyAfter", .DataPropertyName = "QtyAfter", .HeaderText = "SALDO", .FillWeight = 7})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "RefNo", .DataPropertyName = "RefNo", .HeaderText = "REFERENSI", .FillWeight = 14})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "CreatedByName", .DataPropertyName = "CreatedByName", .HeaderText = "USER", .FillWeight = 13})

            _dgv.DataSource = _currentMovements
        End Sub

        Private Sub BindAuditTrail()
            _dgv.DataSource = Nothing
            _dgv.AutoGenerateColumns = False
            _dgv.Columns.Clear()

            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "CreatedAt", .DataPropertyName = "CreatedAt", .HeaderText = "WAKTU", .FillWeight = 14, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "yyyy-MM-dd HH:mm:ss"}})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ActionType", .DataPropertyName = "ActionType", .HeaderText = "ACTION TYPE", .FillWeight = 15})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "TableName", .DataPropertyName = "TableName", .HeaderText = "TABEL", .FillWeight = 12})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "OldValue", .DataPropertyName = "OldValue", .HeaderText = "OLD VALUE", .FillWeight = 22})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "NewValue", .DataPropertyName = "NewValue", .HeaderText = "NEW VALUE", .FillWeight = 25})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "Username", .DataPropertyName = "Username", .HeaderText = "USER", .FillWeight = 9})
            _dgv.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "WorkstationName", .DataPropertyName = "WorkstationName", .HeaderText = "PC", .FillWeight = 11})

            _dgv.DataSource = _currentAudits
        End Sub

        Private Sub OnAdjustStockClick(sender As Object, e As EventArgs)
            If _dgv.SelectedRows.Count = 0 Then
                MessageBox.Show("Pilih baris batch terlebih dahulu.", "Pilih Batch", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If
            Dim batch As InventoryBatchModel = TryCast(_dgv.SelectedRows(0).DataBoundItem, InventoryBatchModel)
            If batch Is Nothing Then Return
            Using modal As New FrmAdjustmentModal(batch, _adminService)
                If modal.ShowDialog(FindForm()) = DialogResult.OK Then
                    RefreshData()
                End If
            End Using
        End Sub

        Private Sub OnWriteOffExpiredClick(sender As Object, e As EventArgs)
            If _dgv.SelectedRows.Count = 0 Then
                MessageBox.Show("Pilih batch kedaluwarsa yang akan di-write-off.", "Pilih Batch", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If
            Dim batch As InventoryBatchModel = TryCast(_dgv.SelectedRows(0).DataBoundItem, InventoryBatchModel)
            If batch Is Nothing Then Return

            If MessageBox.Show(
                $"Keluarkan seluruh stok ({batch.QtyOnHand} {batch.Unit}) Batch '{batch.BatchNumber}' ({batch.ProductName}) sebagai EXPIRED_WRITEOFF?",
                "Konfirmasi Write-Off Expired",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning
            ) <> DialogResult.Yes Then
                Return
            End If

            Dim res As ServiceResult(Of InventoryBatchModel) = _adminService.WriteOffExpiredBatch(batch.BatchId, $"Write-off expired batch {batch.BatchNumber}")
            If Not res.Success Then
                MessageBox.Show(res.Message, "Write-Off Gagal", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            MessageBox.Show(res.Message, "Write-Off Berhasil", MessageBoxButtons.OK, MessageBoxIcon.Information)
            RefreshData()
        End Sub

        Private Sub OnViewBarcodeClick(sender As Object, e As EventArgs)
            If _dgv.SelectedRows.Count = 0 Then Return
            Dim batch As InventoryBatchModel = TryCast(_dgv.SelectedRows(0).DataBoundItem, InventoryBatchModel)
            If batch Is Nothing Then Return
            Using modal As New FrmBarcodeModal(batch)
                modal.ShowDialog(FindForm())
            End Using
        End Sub

        Private Sub OnExportExcelClick(sender As Object, e As EventArgs)
            Dim sheetName As String
            Dim defaultFile As String
            Select Case _currentTab
                Case ActiveTab.Batches
                    sheetName = "Stok Batch FEFO"
                    defaultFile = $"SusuLarisKRW_Batches_{DateTime.Now:yyyyMMdd_HHmm}.xlsx"
                Case ActiveTab.StockCard
                    sheetName = "Kartu Mutasi Stok"
                    defaultFile = $"SusuLarisKRW_StockCard_{DateTime.Now:yyyyMMdd_HHmm}.xlsx"
                Case Else
                    sheetName = "Audit Trail"
                    defaultFile = $"SusuLarisKRW_AuditTrail_{DateTime.Now:yyyyMMdd_HHmm}.xlsx"
            End Select

            Using sfd As New SaveFileDialog() With {
                .Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                .FileName = defaultFile,
                .Title = $"Export {sheetName}"
            }
                If sfd.ShowDialog(FindForm()) = DialogResult.OK Then
                    _exportService.ExportDataGridViewToExcel(_dgv, sheetName, sfd.FileName, $"SusuLarisKRW — {sheetName}")
                    MessageBox.Show($"Data {sheetName} berhasil diekspor ke:{Environment.NewLine}{sfd.FileName}",
                                    "Export Excel Selesai", MessageBoxButtons.OK, MessageBoxIcon.Information)
                End If
            End Using
        End Sub
    End Class
End Namespace

