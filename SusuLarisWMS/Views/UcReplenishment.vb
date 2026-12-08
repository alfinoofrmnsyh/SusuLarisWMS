Option Strict On
Option Explicit On

Imports System.Drawing
Imports System.Windows.Forms
Imports SusuLarisWMS.Models
Imports SusuLarisWMS.Services
Imports SusuLarisWMS.UI

Namespace Views
    Friend Class BatchOverrideOption
        Public Property BatchId As Integer?
        Public Property DisplayText As String = String.Empty
    End Class

    ''' <summary>
    ''' Backroom-to-Display-Shelf FEFO Replenishment view with Replenishment Queue,
    ''' Auto-Pick FEFO batch split preview, and hard-block enforcement on non-FEFO selections.
    ''' </summary>
    Public Class UcReplenishment
        Inherits UserControl

        Private ReadOnly _replenishmentService As ReplenishmentService

        Private _products As New List(Of ProductModel)()
        Private _displayLocations As New List(Of LocationModel)()
        Private _backroomBatches As New List(Of InventoryBatchModel)()
        Private _suppressSelectionEvents As Boolean = False

        Private _dgvNeeds As DataGridView
        Private _cboProduct As BentoComboBox
        Private _cboTargetShelf As BentoComboBox
        Private _numQty As BentoNumericBox
        Private _cboManualBatch As BentoComboBox
        Private _btnConfirmTransfer As BentoButton

        Private _alertCard As BentoCard
        Private _lblAlertMessage As Label
        Private _lblPickSummary As Label
        Private _dgvPickPlan As DataGridView

        Public Sub New(replenishmentService As ReplenishmentService)
            _replenishmentService = replenishmentService
            InitializeUi()
        End Sub

        Public Sub RefreshData()
            _suppressSelectionEvents = True
            Try
                _products = _replenishmentService.GetAllProducts()
                _displayLocations = _replenishmentService.GetDisplayShelfLocations()

                _cboProduct.DataSource = Nothing
                _cboProduct.DisplayMember = "DisplayLabel"
                _cboProduct.ValueMember = "ProductId"
                _cboProduct.DataSource = _products

                _cboTargetShelf.DataSource = Nothing
                _cboTargetShelf.DisplayMember = "DisplayLabel"
                _cboTargetShelf.ValueMember = "LocationId"
                _cboTargetShelf.DataSource = _displayLocations

                Dim needs As List(Of ReplenishmentNeedModel) = _replenishmentService.GetReplenishmentNeeds()
                _dgvNeeds.DataSource = needs
            Finally
                _suppressSelectionEvents = False
            End Try

            _alertCard.Visible = False
            OnProductOrQtyChanged()
        End Sub

        Public Sub PreselectProduct(productId As Integer)
            RefreshData()
            If productId <= 0 Then Return
            _cboProduct.SelectedValue = productId
            OnProductOrQtyChanged()
        End Sub

        Private Sub InitializeUi()
            BackColor = BentoTheme.CanvasBg
            Dock = DockStyle.Fill
            Padding = New Padding(20, 8, 20, 20)

            Dim layout As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 1,
                .RowCount = 2,
                .BackColor = Color.Transparent
            }
            layout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            layout.RowStyles.Add(New RowStyle(SizeType.Percent, 42.0F))
            layout.RowStyles.Add(New RowStyle(SizeType.Percent, 58.0F))

            ' Top Card: Replenishment Queue
            Dim topCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 0, 14),
                .SurfaceColor = BentoTheme.CardSurface,
                .CornerRadius = 20,
                .BorderThickness = 0.0F,
                .Padding = New Padding(18)
            }

            Dim topHeader As New Panel() With {.Dock = DockStyle.Top, .Height = 42, .BackColor = Color.Transparent}
            Dim lblNeedsTitle As Label = BentoTheme.CreateLabel(
                "Daftar Perlu Isi Ulang — Stok Rak di Bawah Minimum (Klik baris untuk pilih)",
                BentoTheme.FontSemiBold(11.5F), BentoTheme.TextPrimary)
            lblNeedsTitle.Dock = DockStyle.Fill
            lblNeedsTitle.TextAlign = ContentAlignment.MiddleLeft

            Dim btnRefresh As New BentoButton() With {
                .Text = "Refresh Antrian",
                .StyleVariant = BentoButtonVariant.Outline,
                .CornerRadius = 10,
                .Dock = DockStyle.Right,
                .Width = 150
            }
            AddHandler btnRefresh.Click, Sub(s, e) RefreshData()

            topHeader.Controls.Add(lblNeedsTitle)
            topHeader.Controls.Add(btnRefresh)

            Dim needsGridWrap As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(6)
            }
            _dgvNeeds = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgvNeeds)
            ConfigureNeedsColumns()
            AddHandler _dgvNeeds.SelectionChanged, AddressOf OnNeedRowSelected
            needsGridWrap.Controls.Add(_dgvNeeds)

            topCard.Controls.Add(needsGridWrap)
            topCard.Controls.Add(topHeader)

            ' Bottom Split (52% Left Form : 48% Right Auto-Pick Preview)
            Dim bottomSplit As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0),
                .ColumnCount = 2,
                .RowCount = 1,
                .BackColor = Color.Transparent
            }
            bottomSplit.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 52.0F))
            bottomSplit.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 48.0F))
            bottomSplit.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            bottomSplit.Controls.Add(BuildTransferFormCard(), 0, 0)
            bottomSplit.Controls.Add(BuildPreviewCard(), 1, 0)

            layout.Controls.Add(topCard, 0, 0)
            layout.Controls.Add(bottomSplit, 0, 1)
            Controls.Add(layout)
        End Sub

        Private Function BuildTransferFormCard() As Control
            Dim card As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 12, 0),
                .SurfaceColor = BentoTheme.CardSurface,
                .BorderColor = BentoTheme.CardBorder,
                .Padding = New Padding(20, 16, 20, 16),
                .AutoScroll = True
            }

            Dim lblTitle As Label = BentoTheme.CreateLabel("Pindah Stok Gudang → Rak Toko", BentoTheme.FontBold(11.5F), BentoTheme.TextPrimary)
            lblTitle.Dock = DockStyle.Top
            lblTitle.Height = 28

            Dim formTable As New TableLayoutPanel() With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .ColumnCount = 2,
                .RowCount = 4,
                .BackColor = Color.Transparent,
                .Padding = New Padding(0, 8, 0, 0)
            }
            formTable.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 54.0F))
            formTable.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 46.0F))
            formTable.RowStyles.Add(New RowStyle(SizeType.Absolute, 22.0F))
            formTable.RowStyles.Add(New RowStyle(SizeType.Absolute, 42.0F))
            formTable.RowStyles.Add(New RowStyle(SizeType.Absolute, 28.0F))
            formTable.RowStyles.Add(New RowStyle(SizeType.Absolute, 42.0F))

            _cboProduct = New BentoComboBox() With {.Dock = DockStyle.Fill, .Margin = New Padding(0, 0, 12, 0)}
            AddHandler _cboProduct.SelectedIndexChanged, Sub(s, e)
                                                             If Not _suppressSelectionEvents Then OnProductOrQtyChanged()
                                                         End Sub

            _cboTargetShelf = New BentoComboBox() With {.Dock = DockStyle.Fill, .Margin = New Padding(0)}

            _numQty = New BentoNumericBox() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 12, 0),
                .DecimalPlaces = 0,
                .Minimum = 1D,
                .Maximum = 999999D,
                .Value = 12D
            }
            AddHandler _numQty.ValueChanged, Sub(s, e) UpdatePickPreviewOnly()

            _cboManualBatch = New BentoComboBox() With {.Dock = DockStyle.Fill, .Margin = New Padding(0)}
            AddHandler _cboManualBatch.SelectedIndexChanged, Sub(s, e) OnManualBatchChanged()

            formTable.Controls.Add(CreateFieldLabel("Produk"), 0, 0)
            formTable.Controls.Add(CreateFieldLabel("Tujuan Rak Toko"), 1, 0)
            formTable.Controls.Add(_cboProduct, 0, 1)
            formTable.Controls.Add(_cboTargetShelf, 1, 1)
            formTable.Controls.Add(CreateFieldLabel("Qty Pindah"), 0, 2)
            formTable.Controls.Add(CreateFieldLabel("Pilih Batch Gudang (Otomatis FEFO)"), 1, 2)
            formTable.Controls.Add(_numQty, 0, 3)
            formTable.Controls.Add(_cboManualBatch, 1, 3)

            Dim alertWrap As New Panel() With {.Dock = DockStyle.Top, .AutoSize = True, .Padding = New Padding(0, 10, 0, 0), .BackColor = Color.Transparent}
            _alertCard = New BentoCard() With {
                .Dock = DockStyle.Top,
                .Height = 64,
                .SurfaceColor = BentoTheme.DestructiveBg,
                .BorderColor = BentoTheme.DestructiveBorder,
                .CornerRadius = 10,
                .Padding = New Padding(12, 8, 12, 8),
                .Visible = False
            }
            _lblAlertMessage = BentoTheme.CreateLabel(String.Empty, BentoTheme.FontSemiBold(8.5F), BentoTheme.DestructiveText)
            _lblAlertMessage.Dock = DockStyle.Fill
            _alertCard.Controls.Add(_lblAlertMessage)
            alertWrap.Controls.Add(_alertCard)

            Dim btnWrap As New Panel() With {.Dock = DockStyle.Top, .Height = 58, .Padding = New Padding(0, 14, 0, 0), .BackColor = Color.Transparent}
            _btnConfirmTransfer = New BentoButton() With {
                .Text = "Konfirmasi Pindah ke Rak",
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .CornerRadius = 12,
                .HorizontalPadding = 32,
                .Location = New Point(0, 14),
                .Size = New Size(300, 42)
            }
            AddHandler _btnConfirmTransfer.Click, AddressOf OnConfirmTransferClick
            btnWrap.Controls.Add(_btnConfirmTransfer)

            card.Controls.Add(btnWrap)
            card.Controls.Add(alertWrap)
            card.Controls.Add(formTable)
            card.Controls.Add(lblTitle)
            Return card
        End Function

        Private Function BuildPreviewCard() As Control
            Dim card As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0),
                .SurfaceColor = BentoTheme.CardSurface,
                .CornerRadius = 20,
                .BorderThickness = 0.0F,
                .Padding = New Padding(18, 16, 18, 16)
            }

            Dim lblTitle As Label = BentoTheme.CreateLabel("Rencana Ambil Barang (Urutan Kedaluwarsa Terdekat)", BentoTheme.FontSemiBold(11.0F), BentoTheme.TextPrimary)
            lblTitle.Dock = DockStyle.Top
            lblTitle.Height = 26

            _lblPickSummary = BentoTheme.CreateLabel("Pilih produk untuk melihat rencana alokasi batch Gudang.", BentoTheme.FontRegular(8.5F), BentoTheme.TextSecondary)
            _lblPickSummary.Dock = DockStyle.Top
            _lblPickSummary.Height = 26
            _lblPickSummary.AutoEllipsis = True

            Dim pickGridWrap As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(6)
            }
            _dgvPickPlan = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgvPickPlan)
            ConfigurePickPlanColumns()
            pickGridWrap.Controls.Add(_dgvPickPlan)

            card.Controls.Add(pickGridWrap)
            card.Controls.Add(_lblPickSummary)
            card.Controls.Add(lblTitle)
            Return card
        End Function

        Private Shared Function CreateFieldLabel(text As String) As Label
            Dim lbl As Label = BentoTheme.CreateLabel(text, BentoTheme.FontSemiBold(8.5F), BentoTheme.TextPrimary)
            lbl.Dock = DockStyle.Fill
            lbl.TextAlign = ContentAlignment.BottomLeft
            lbl.Padding = New Padding(0, 0, 0, 2)
            Return lbl
        End Function

        Private Sub ConfigureNeedsColumns()
            _dgvNeeds.AutoGenerateColumns = False
            _dgvNeeds.Columns.Clear()

            _dgvNeeds.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "SkuCode", .DataPropertyName = "SkuCode", .HeaderText = "SKU", .FillWeight = 13})
            _dgvNeeds.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ProductName", .DataPropertyName = "ProductName", .HeaderText = "PRODUK", .FillWeight = 28})
            _dgvNeeds.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "DisplayStockAvailable", .DataPropertyName = "DisplayStockAvailable", .HeaderText = "STOK RAK", .FillWeight = 11})
            _dgvNeeds.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "MinDisplayStock", .DataPropertyName = "MinDisplayStock", .HeaderText = "MIN. RAK", .FillWeight = 11})
            _dgvNeeds.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "DeficitQty", .DataPropertyName = "DeficitQty", .HeaderText = "KEKURANGAN", .FillWeight = 12})
            _dgvNeeds.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "BackroomStockAvailable", .DataPropertyName = "BackroomStockAvailable", .HeaderText = "STOK GUDANG", .FillWeight = 12})
            _dgvNeeds.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "EarliestBackroomExpiry", .DataPropertyName = "EarliestBackroomExpiry", .HeaderText = "FEFO TERDEKAT", .FillWeight = 13, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "yyyy-MM-dd"}})
        End Sub

        Private Sub ConfigurePickPlanColumns()
            _dgvPickPlan.AutoGenerateColumns = False
            _dgvPickPlan.Columns.Clear()

            _dgvPickPlan.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "BatchNumber", .DataPropertyName = "BatchNumber", .HeaderText = "BATCH GUDANG", .FillWeight = 22})
            _dgvPickPlan.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "SourceLocationCode", .DataPropertyName = "SourceLocationCode", .HeaderText = "LOKASI", .FillWeight = 16})
            _dgvPickPlan.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ExpiryDate", .DataPropertyName = "ExpiryDate", .HeaderText = "EXPIRY DATE", .FillWeight = 20, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "yyyy-MM-dd"}})
            _dgvPickPlan.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "DaysRemaining", .DataPropertyName = "DaysRemaining", .HeaderText = "SISA HARI", .FillWeight = 14})
            _dgvPickPlan.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "AvailableQty", .DataPropertyName = "AvailableQty", .HeaderText = "TERSEDIA", .FillWeight = 14})
            _dgvPickPlan.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "PlannedQty", .DataPropertyName = "PlannedQty", .HeaderText = "DIAMBIL", .FillWeight = 14})
        End Sub

        Private Sub OnNeedRowSelected(sender As Object, e As EventArgs)
            If _suppressSelectionEvents OrElse _dgvNeeds.SelectedRows.Count = 0 Then Return
            Dim need As ReplenishmentNeedModel = TryCast(_dgvNeeds.SelectedRows(0).DataBoundItem, ReplenishmentNeedModel)
            If need Is Nothing Then Return

            _suppressSelectionEvents = True
            _cboProduct.SelectedValue = need.ProductId
            _numQty.Value = Math.Max(1D, CDec(need.DeficitQty))
            _suppressSelectionEvents = False

            OnProductOrQtyChanged()
        End Sub

        Private Sub OnProductOrQtyChanged()
            Dim product As ProductModel = TryCast(_cboProduct.SelectedItem, ProductModel)
            If product Is Nothing Then Return

            _alertCard.Visible = False
            _backroomBatches = _replenishmentService.GetBackroomBatchesForProduct(product.ProductId)

            Dim options As New List(Of BatchOverrideOption) From {
                New BatchOverrideOption With {.BatchId = Nothing, .DisplayText = "Otomatis Kedaluwarsa Terdekat (Disarankan)"}
            }
            For Each b As InventoryBatchModel In _backroomBatches
                options.Add(New BatchOverrideOption With {
                    .BatchId = b.BatchId,
                    .DisplayText = $"{b.BatchNumber} (Exp {b.ExpiryDate:dd/MM/yy}, Stok {b.QtyOnHand})"
                })
            Next

            _suppressSelectionEvents = True
            _cboManualBatch.DataSource = Nothing
            _cboManualBatch.DisplayMember = "DisplayText"
            _cboManualBatch.ValueMember = "BatchId"
            _cboManualBatch.DataSource = options
            _cboManualBatch.SelectedIndex = 0
            _suppressSelectionEvents = False

            ' Auto-select matching display shelf by category
            SelectDefaultDisplayShelf(product.CategoryCode)
            UpdatePickPreviewOnly()
        End Sub

        Private Sub SelectDefaultDisplayShelf(categoryCode As String)
            Dim targetCode As String = "RAK-MINUMAN"
            Select Case categoryCode
                Case "MI_INSTAN" : targetCode = "RAK-MIE"
                Case "SAUS_KEMASAN" : targetCode = "RAK-BUMBU"
                Case "MAKANAN_RINGAN" : targetCode = "RAK-SNACK"
            End Select

            Dim match As LocationModel = _displayLocations.FirstOrDefault(Function(l) String.Equals(l.LocationCode, targetCode, StringComparison.OrdinalIgnoreCase))
            If match IsNot Nothing Then
                _cboTargetShelf.SelectedValue = match.LocationId
            End If
        End Sub

        Private Sub UpdatePickPreviewOnly()
            Dim product As ProductModel = TryCast(_cboProduct.SelectedItem, ProductModel)
            If product Is Nothing Then Return

            Dim sim As BackroomPickSimulationResult = _replenishmentService.PreviewFefoPick(product.ProductId, CInt(_numQty.Value))
            _dgvPickPlan.DataSource = sim.PickPlan
            _lblPickSummary.Text = sim.Message
            _lblPickSummary.ForeColor = If(sim.IsFulfillable, BentoTheme.ReleasedText, BentoTheme.DestructiveText)
        End Sub

        Private Sub OnManualBatchChanged()
            If _suppressSelectionEvents Then Return
            Dim product As ProductModel = TryCast(_cboProduct.SelectedItem, ProductModel)
            Dim opt As BatchOverrideOption = TryCast(_cboManualBatch.SelectedItem, BatchOverrideOption)
            If product Is Nothing OrElse opt Is Nothing Then Return

            _alertCard.Visible = False
            If opt.BatchId.HasValue Then
                Dim check As ServiceResult = _replenishmentService.ValidateManualBatchSelection(product.ProductId, opt.BatchId.Value)
                If Not check.Success Then
                    _alertCard.Visible = True
                    _lblAlertMessage.Text = check.Message
                End If
            End If
        End Sub

        Private Sub OnConfirmTransferClick(sender As Object, e As EventArgs)
            Dim product As ProductModel = TryCast(_cboProduct.SelectedItem, ProductModel)
            Dim targetLoc As LocationModel = TryCast(_cboTargetShelf.SelectedItem, LocationModel)
            Dim opt As BatchOverrideOption = TryCast(_cboManualBatch.SelectedItem, BatchOverrideOption)

            If product Is Nothing OrElse targetLoc Is Nothing Then
                MessageBox.Show("Pilih Produk dan Lokasi Rak Pajang tujuan.", "Validasi", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            _alertCard.Visible = False
            Dim preferredId As Integer? = If(opt IsNot Nothing, opt.BatchId, CType(Nothing, Integer?))
            Dim res As ServiceResult(Of List(Of InventoryBatchModel)) = _replenishmentService.ExecuteFefoTransfer(
                product.ProductId,
                targetLoc.LocationId,
                CInt(_numQty.Value),
                preferredId
            )

            If Not res.Success Then
                _alertCard.Visible = True
                _lblAlertMessage.Text = res.Message
                MessageBox.Show(res.Message, "Transfer Diblokir / Gagal", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            MessageBox.Show(res.Message, "Transfer FEFO Berhasil", MessageBoxButtons.OK, MessageBoxIcon.Information)
            RefreshData()
        End Sub
    End Class
End Namespace

