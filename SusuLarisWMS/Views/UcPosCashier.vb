Option Strict On
Option Explicit On

Imports System.ComponentModel
Imports System.Drawing
Imports System.Windows.Forms
Imports SusuLarisWMS.Forms
Imports SusuLarisWMS.Models
Imports SusuLarisWMS.Services
Imports SusuLarisWMS.UI

Namespace Views
    ''' <summary>
    ''' Flagship Minimarket POS screen (64% Left Scan &amp; Cart : 36% Right Checkout)
    ''' featuring expired item hard-blocking, live Near-Expiry multi-batch promo split,
    ''' and thermal 80mm receipt generation.
    ''' </summary>
    Public Class UcPosCashier
        Inherits UserControl

        Private ReadOnly _posService As PosService
        Private ReadOnly _cartItems As New BindingList(Of PosCartItemModel)()
        Private _paymentMethod As String = "CASH"

        ' Left controls
        Private _txtScan As BentoTextBox
        Private _btnScanAdd As BentoButton
        Private _cboQuickProduct As BentoComboBox
        Private _alertCard As BentoCard
        Private _lblAlertMsg As Label
        Private _btnToggleCartonMode As BentoButton
        Private _dgvCart As DataGridView

        ' Right checkout controls
        Private _lblSubtotal As Label
        Private _lblTotalDiscount As Label
        Private _lblGrandTotal As Label
        Private _btnPayCash As BentoButton
        Private _btnPayQris As BentoButton
        Private _btnPayDebit As BentoButton
        Private _btnPayTempo As BentoButton
        Private _pnlTempoFields As Panel
        Private _txtCustomerName As BentoTextBox
        Private _txtCustomerPhone As BentoTextBox
        Private _dtDueDate As BentoDatePicker
        Private _lblCashInput As Label
        Private _numCashReceived As BentoNumericBox
        Private _btnExactCash As BentoButton
        Private _btnCash20 As BentoButton
        Private _btnCash50 As BentoButton
        Private _btnCash100 As BentoButton
        Private _lblChangeTitle As Label
        Private _lblChange As Label
        Private _btnCheckout As BentoButton

        Public Sub New(posService As PosService)
            _posService = posService
            InitializeUi()
            LoadQuickCatalog()
            RecalculateTotals()
        End Sub

        Public Sub FocusScanner()
            _txtScan.FocusInput()
        End Sub

        Public Sub RefreshData()
            LoadQuickCatalog()
            FocusScanner()
        End Sub

        Private Sub LoadQuickCatalog()
            If _cboQuickProduct Is Nothing Then Return
            Dim products As List(Of ProductModel) = _posService.GetSellableProducts()
            _cboQuickProduct.DataSource = Nothing
            _cboQuickProduct.DisplayMember = "DisplayLabel"
            _cboQuickProduct.ValueMember = "ProductId"
            _cboQuickProduct.DataSource = products
        End Sub

        Protected Overrides Function ProcessCmdKey(ByRef msg As Message, keyData As Keys) As Boolean
            If keyData = Keys.F2 AndAlso Visible Then
                FocusScanner()
                _txtScan.InnerTextBox.SelectAll()
                Return True
            ElseIf keyData = Keys.F12 AndAlso Visible Then
                If _cartItems.Count > 0 Then
                    OnCheckoutClick(Me, EventArgs.Empty)
                End If
                Return True
            End If
            Return MyBase.ProcessCmdKey(msg, keyData)
        End Function

        Private Sub InitializeUi()
            BackColor = BentoTheme.CanvasBg
            Dock = DockStyle.Fill
            Padding = New Padding(20, 8, 20, 20)

            Dim split As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 2,
                .RowCount = 1,
                .BackColor = Color.Transparent
            }
            split.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 64.0F))
            split.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 36.0F))
            split.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            split.Controls.Add(BuildLeftPanel(), 0, 0)
            split.Controls.Add(BuildRightCheckoutCard(), 1, 0)

            Controls.Add(split)
        End Sub

        Private Function BuildLeftPanel() As Control
            Dim leftPanel As New Panel() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 14, 0),
                .BackColor = Color.Transparent
            }

            ' 1. Scan Card (Clean Input Barang without demo test pills)
            Dim scanCard As New BentoCard() With {
                .Dock = DockStyle.Top,
                .Height = 148,
                .SurfaceColor = BentoTheme.CardSurface,
                .CornerRadius = 20,
                .BorderThickness = 0.0F,
                .Padding = New Padding(18, 12, 18, 12)
            }

            Dim lblTitle As Label = BentoTheme.CreateLabel("Input Barang", BentoTheme.FontBold(12.0F), BentoTheme.TextPrimary)
            lblTitle.Dock = DockStyle.Top
            lblTitle.Height = 28

            Dim scanBar As New TableLayoutPanel() With {
                .Dock = DockStyle.Top,
                .Height = 46,
                .ColumnCount = 2,
                .RowCount = 1,
                .Padding = New Padding(0, 4, 0, 0),
                .BackColor = Color.Transparent
            }
            scanBar.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            scanBar.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 132.0F))
            scanBar.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            _txtScan = New BentoTextBox() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 10, 0),
                .PlaceholderText = "Scan barcode atau ketik nama produk...",
                .InputFont = BentoTheme.FontSemiBold(10.5F)
            }
            AddHandler _txtScan.EnterPressed, Sub(s, e) HandleScanInput(_txtScan.Text)

            _btnScanAdd = New BentoButton() With {
                .Text = "+ Tambah",
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .AutoFitText = False,
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0),
                .CornerRadius = 10
            }
            AddHandler _btnScanAdd.Click, Sub(s, e) HandleScanInput(_txtScan.Text)

            scanBar.Controls.Add(_txtScan, 0, 0)
            scanBar.Controls.Add(_btnScanAdd, 1, 0)

            ' Quick Searchable Product Picker
            Dim quickPickBar As New TableLayoutPanel() With {
                .Dock = DockStyle.Top,
                .Height = 46,
                .ColumnCount = 3,
                .RowCount = 1,
                .Padding = New Padding(0, 8, 0, 0),
                .BackColor = Color.Transparent
            }
            quickPickBar.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 114.0F))
            quickPickBar.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            quickPickBar.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 132.0F))
            quickPickBar.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            Dim lblQuickPick As Label = BentoTheme.CreateLabel("Pilih Produk", BentoTheme.FontSemiBold(9.0F), BentoTheme.TextSecondary)
            lblQuickPick.Dock = DockStyle.Fill
            lblQuickPick.TextAlign = ContentAlignment.MiddleLeft

            _cboQuickProduct = New BentoComboBox() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 10, 0)
            }

            Dim btnAddQuick As New BentoButton() With {
                .Text = "+ Tambah",
                .StyleVariant = BentoButtonVariant.SoftSage,
                .AutoFitText = False,
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0),
                .CornerRadius = 10,
                .Font = BentoTheme.FontSemiBold(8.5F)
            }
            AddHandler btnAddQuick.Click, Sub(s, e)
                                              Dim sel As ProductModel = TryCast(_cboQuickProduct.SelectedItem, ProductModel)
                                              If sel IsNot Nothing Then
                                                  HandleScanInput(sel.SkuCode)
                                              End If
                                          End Sub

            quickPickBar.Controls.Add(lblQuickPick, 0, 0)
            quickPickBar.Controls.Add(_cboQuickProduct, 1, 0)
            quickPickBar.Controls.Add(btnAddQuick, 2, 0)

            scanCard.Controls.Add(quickPickBar)
            scanCard.Controls.Add(scanBar)
            scanCard.Controls.Add(lblTitle)

            ' 2. Crimson Expired Alert Banner
            Dim alertWrap As New Panel() With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .BackColor = Color.Transparent,
                .Padding = New Padding(0, 10, 0, 0)
            }
            _alertCard = New BentoCard() With {
                .Dock = DockStyle.Top,
                .Height = 68,
                .SurfaceColor = BentoTheme.DestructiveBg,
                .BorderColor = BentoTheme.DestructiveBorder,
                .BorderThickness = 1.5F,
                .CornerRadius = 12,
                .Padding = New Padding(16, 10, 16, 10),
                .Visible = False
            }
            _lblAlertMsg = BentoTheme.CreateLabel(String.Empty, BentoTheme.FontBold(9.5F), BentoTheme.DestructiveText)
            _lblAlertMsg.Dock = DockStyle.Fill
            _lblAlertMsg.TextAlign = ContentAlignment.MiddleLeft
            _alertCard.Controls.Add(_lblAlertMsg)
            alertWrap.Controls.Add(_alertCard)

            ' 3. Cart Card
            Dim cartWrap As New Panel() With {
                .Dock = DockStyle.Fill,
                .BackColor = Color.Transparent,
                .Padding = New Padding(0, 10, 0, 0)
            }
            Dim cartCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.CardSurface,
                .CornerRadius = 20,
                .BorderThickness = 0.0F,
                .Padding = New Padding(16)
            }

            Dim cartToolbar As New Panel() With {.Dock = DockStyle.Top, .Height = 42, .BackColor = Color.Transparent}
            Dim lblCartTitle As Label = BentoTheme.CreateLabel("Daftar Belanja", BentoTheme.FontBold(11.0F), BentoTheme.TextPrimary)
            lblCartTitle.Dock = DockStyle.Fill
            lblCartTitle.TextAlign = ContentAlignment.MiddleLeft

            Dim cartBtns As New FlowLayoutPanel() With {
                .Dock = DockStyle.Right,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .WrapContents = False,
                .FlowDirection = FlowDirection.RightToLeft,
                .BackColor = Color.Transparent,
                .Padding = New Padding(0, 4, 0, 0)
            }

            Dim btnClear As BentoButton = CreateCartToolBtn("Batal / Reset", BentoButtonVariant.Outline)
            AddHandler btnClear.Click, Sub(s, e)
                                           _cartItems.Clear()
                                           RecalculateTotals()
                                       End Sub

            Dim btnRemove As BentoButton = CreateCartToolBtn("Hapus Item", BentoButtonVariant.Destructive)
            AddHandler btnRemove.Click, AddressOf OnRemoveCartItem

            Dim btnMinus As BentoButton = CreateCartToolBtn("-1 Qty", BentoButtonVariant.Outline)
            AddHandler btnMinus.Click, Sub(s, e) AdjustSelectedQty(-1)

            Dim btnPlus As BentoButton = CreateCartToolBtn("+1 Qty", BentoButtonVariant.Outline)
            AddHandler btnPlus.Click, Sub(s, e) AdjustSelectedQty(1)

            _btnToggleCartonMode = CreateCartToolBtn("Ubah Dus / Pcs", BentoButtonVariant.SoftSage)
            AddHandler _btnToggleCartonMode.Click, AddressOf OnToggleCartonModeClick

            cartBtns.Controls.Add(btnClear)
            cartBtns.Controls.Add(btnRemove)
            cartBtns.Controls.Add(btnMinus)
            cartBtns.Controls.Add(btnPlus)
            cartBtns.Controls.Add(_btnToggleCartonMode)

            cartToolbar.Controls.Add(lblCartTitle)
            cartToolbar.Controls.Add(cartBtns)

            Dim cartGridWrap As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(6)
            }
            _dgvCart = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgvCart)
            ConfigureCartColumns()
            _dgvCart.DataSource = _cartItems
            AddHandler _dgvCart.CellFormatting, Sub(s, e) BentoGridHelper.FormatStatusCell(_dgvCart, e, "PromoBadgeText")
            cartGridWrap.Controls.Add(_dgvCart)

            cartCard.Controls.Add(cartGridWrap)
            cartCard.Controls.Add(cartToolbar)
            cartWrap.Controls.Add(cartCard)

            leftPanel.Controls.Add(cartWrap)
            leftPanel.Controls.Add(alertWrap)
            leftPanel.Controls.Add(scanCard)
            Return leftPanel
        End Function

        Private Function BuildRightCheckoutCard() As Control
            Dim card As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0),
                .SurfaceColor = BentoTheme.CardSurface,
                .BorderColor = BentoTheme.CardBorder,
                .Padding = New Padding(22, 18, 22, 18),
                .AutoScroll = True
            }

            Dim lblTitle As Label = BentoTheme.CreateLabel("Ringkasan Pembayaran", BentoTheme.FontBold(12.5F), BentoTheme.TextPrimary)
            lblTitle.Dock = DockStyle.Top
            lblTitle.Height = 32

            ' Summary Card
            Dim summaryPanel As New BentoCard() With {
                .Dock = DockStyle.Top,
                .Height = 164,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .BorderColor = BentoTheme.CardBorder,
                .CornerRadius = 14,
                .Padding = New Padding(16, 12, 16, 12)
            }

            Dim sumGrid As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 2,
                .RowCount = 4,
                .BackColor = Color.Transparent
            }
            sumGrid.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50.0F))
            sumGrid.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50.0F))
            sumGrid.RowStyles.Add(New RowStyle(SizeType.Absolute, 26.0F))
            sumGrid.RowStyles.Add(New RowStyle(SizeType.Absolute, 28.0F))
            sumGrid.RowStyles.Add(New RowStyle(SizeType.Absolute, 12.0F))
            sumGrid.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            Dim l1 As Label = BentoTheme.CreateLabel("Subtotal", BentoTheme.FontRegular(9.5F), BentoTheme.TextSecondary)
            l1.Dock = DockStyle.Fill
            l1.TextAlign = ContentAlignment.MiddleLeft
            _lblSubtotal = BentoTheme.CreateLabel("Rp 0", BentoTheme.FontSemiBold(10.0F), BentoTheme.TextPrimary)
            _lblSubtotal.Dock = DockStyle.Fill
            _lblSubtotal.TextAlign = ContentAlignment.MiddleRight

            Dim l2 As Label = BentoTheme.CreateLabel("Diskon Promo", BentoTheme.FontSemiBold(9.5F), BentoTheme.ReleasedText)
            l2.Dock = DockStyle.Fill
            l2.TextAlign = ContentAlignment.MiddleLeft
            _lblTotalDiscount = BentoTheme.CreateLabel("-Rp 0", BentoTheme.FontBold(10.5F), BentoTheme.ReleasedText)
            _lblTotalDiscount.Dock = DockStyle.Fill
            _lblTotalDiscount.TextAlign = ContentAlignment.MiddleRight

            Dim divider As New Panel() With {.Dock = DockStyle.Fill, .BackColor = BentoTheme.CardSurface, .Margin = New Padding(0, 5, 0, 5)}
            sumGrid.SetColumnSpan(divider, 2)

            Dim l3 As Label = BentoTheme.CreateLabel("TOTAL BAYAR", BentoTheme.FontBold(10.5F), BentoTheme.TextPrimary)
            l3.Dock = DockStyle.Fill
            l3.TextAlign = ContentAlignment.MiddleLeft
            _lblGrandTotal = BentoTheme.CreateLabel("Rp 0", BentoTheme.FontBold(21.0F), BentoTheme.PrimaryForest)
            _lblGrandTotal.Dock = DockStyle.Fill
            _lblGrandTotal.TextAlign = ContentAlignment.MiddleRight

            sumGrid.Controls.Add(l1, 0, 0)
            sumGrid.Controls.Add(_lblSubtotal, 1, 0)
            sumGrid.Controls.Add(l2, 0, 1)
            sumGrid.Controls.Add(_lblTotalDiscount, 1, 1)
            sumGrid.Controls.Add(divider, 0, 2)
            sumGrid.Controls.Add(l3, 0, 3)
            sumGrid.Controls.Add(_lblGrandTotal, 1, 3)
            summaryPanel.Controls.Add(sumGrid)

            ' Payment Method
            Dim lblPayMethod As Label = BentoTheme.CreateLabel("Metode Pembayaran", BentoTheme.FontSemiBold(9.0F), BentoTheme.TextPrimary)
            lblPayMethod.Dock = DockStyle.Top
            lblPayMethod.Height = 32
            lblPayMethod.TextAlign = ContentAlignment.BottomLeft
            lblPayMethod.Padding = New Padding(0, 0, 0, 4)

            Dim payContainer As New BentoCard() With {
                .Dock = DockStyle.Top,
                .Height = 42,
                .SurfaceColor = BentoTheme.IconBadgeBg,
                .CornerRadius = 12,
                .BorderThickness = 0.0F,
                .Padding = New Padding(4)
            }
            Dim payFlow As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 4,
                .RowCount = 1,
                .BackColor = Color.Transparent
            }
            payFlow.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            payFlow.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            payFlow.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            payFlow.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            payFlow.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            _btnPayCash = CreatePaymentPill("CASH", True, New Padding(0, 0, 2, 0))
            _btnPayQris = CreatePaymentPill("QRIS", False, New Padding(2, 0, 2, 0))
            _btnPayDebit = CreatePaymentPill("DEBIT", False, New Padding(2, 0, 2, 0))
            _btnPayTempo = CreatePaymentPill("TEMPO", False, New Padding(2, 0, 0, 0))
            payFlow.Controls.Add(_btnPayCash, 0, 0)
            payFlow.Controls.Add(_btnPayQris, 1, 0)
            payFlow.Controls.Add(_btnPayDebit, 2, 0)
            payFlow.Controls.Add(_btnPayTempo, 3, 0)
            payContainer.Controls.Add(payFlow)

            ' Tempo Customer Credit Fields (Hidden unless TEMPO is selected)
            _pnlTempoFields = New Panel() With {
                .Dock = DockStyle.Top,
                .Height = 132,
                .Padding = New Padding(0, 8, 0, 2),
                .BackColor = Color.Transparent,
                .Visible = False
            }
            Dim tempoGrid As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 2,
                .RowCount = 4,
                .BackColor = Color.Transparent
            }
            tempoGrid.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 54.0F))
            tempoGrid.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 46.0F))
            tempoGrid.RowStyles.Add(New RowStyle(SizeType.Absolute, 20.0F))
            tempoGrid.RowStyles.Add(New RowStyle(SizeType.Absolute, 38.0F))
            tempoGrid.RowStyles.Add(New RowStyle(SizeType.Absolute, 22.0F))
            tempoGrid.RowStyles.Add(New RowStyle(SizeType.Absolute, 38.0F))

            Dim lblCustName As Label = BentoTheme.CreateLabel("Nama Pelanggan / Warung *", BentoTheme.FontSemiBold(8.0F), BentoTheme.TextPrimary)
            lblCustName.Dock = DockStyle.Fill
            lblCustName.TextAlign = ContentAlignment.BottomLeft
            _txtCustomerName = New BentoTextBox() With {
                .Dock = DockStyle.Fill,
                .PlaceholderText = "Mis. Warung Berkah / Bu Siti",
                .Margin = New Padding(0, 2, 0, 2)
            }

            Dim lblPhone As Label = BentoTheme.CreateLabel("No. HP / WA", BentoTheme.FontSemiBold(8.0F), BentoTheme.TextSecondary)
            lblPhone.Dock = DockStyle.Fill
            lblPhone.TextAlign = ContentAlignment.BottomLeft
            _txtCustomerPhone = New BentoTextBox() With {
                .Dock = DockStyle.Fill,
                .PlaceholderText = "0812...",
                .Margin = New Padding(0, 2, 8, 2)
            }

            Dim lblDue As Label = BentoTheme.CreateLabel("Jatuh Tempo *", BentoTheme.FontSemiBold(8.0F), BentoTheme.TextPrimary)
            lblDue.Dock = DockStyle.Fill
            lblDue.TextAlign = ContentAlignment.BottomLeft
            _dtDueDate = New BentoDatePicker() With {
                .Size = New Size(136, 36),
                .Dock = DockStyle.Fill,
                .Value = DateTime.Today.AddDays(14),
                .Margin = New Padding(0, 2, 0, 2)
            }

            tempoGrid.Controls.Add(lblCustName, 0, 0)
            tempoGrid.SetColumnSpan(lblCustName, 2)
            tempoGrid.Controls.Add(_txtCustomerName, 0, 1)
            tempoGrid.SetColumnSpan(_txtCustomerName, 2)
            tempoGrid.Controls.Add(lblPhone, 0, 2)
            tempoGrid.Controls.Add(lblDue, 1, 2)
            tempoGrid.Controls.Add(_txtCustomerPhone, 0, 3)
            tempoGrid.Controls.Add(_dtDueDate, 1, 3)
            _pnlTempoFields.Controls.Add(tempoGrid)

            ' Cash Received / DP Bayar Awal
            _lblCashInput = BentoTheme.CreateLabel("Uang Diterima (Rp)", BentoTheme.FontSemiBold(9.0F), BentoTheme.TextPrimary)
            _lblCashInput.Dock = DockStyle.Top
            _lblCashInput.Height = 32
            _lblCashInput.TextAlign = ContentAlignment.BottomLeft
            _lblCashInput.Padding = New Padding(0, 0, 0, 4)

            _numCashReceived = New BentoNumericBox() With {
                .Dock = DockStyle.Top,
                .Height = 40,
                .DecimalPlaces = 0,
                .Increment = 5000D,
                .Minimum = 0D,
                .Maximum = 99999999D,
                .Value = 0D
            }
            AddHandler _numCashReceived.ValueChanged, Sub(s, e) UpdateChangeDisplay()

            ' Quick Cash Pills (Uang Pas, 20.000, 50.000, 100.000)
            Dim quickCashTable As New TableLayoutPanel() With {
                .Dock = DockStyle.Top,
                .Height = 44,
                .Padding = New Padding(0, 8, 0, 0),
                .ColumnCount = 4,
                .RowCount = 1,
                .BackColor = Color.Transparent
            }
            quickCashTable.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            quickCashTable.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            quickCashTable.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            quickCashTable.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            quickCashTable.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            _btnExactCash = CreateQuickCashBtn("Uang Pas", New Padding(0, 0, 4, 0))
            AddHandler _btnExactCash.Click, Sub(s, e) _numCashReceived.Value = GetGrandTotal()

            _btnCash20 = CreateQuickCashBtn("20.000", New Padding(2, 0, 2, 0))
            AddHandler _btnCash20.Click, Sub(s, e) _numCashReceived.Value = 20000D

            _btnCash50 = CreateQuickCashBtn("50.000", New Padding(2, 0, 2, 0))
            AddHandler _btnCash50.Click, Sub(s, e) _numCashReceived.Value = 50000D

            _btnCash100 = CreateQuickCashBtn("100.000", New Padding(4, 0, 0, 0))
            AddHandler _btnCash100.Click, Sub(s, e) _numCashReceived.Value = 100000D

            quickCashTable.Controls.Add(_btnExactCash, 0, 0)
            quickCashTable.Controls.Add(_btnCash20, 1, 0)
            quickCashTable.Controls.Add(_btnCash50, 2, 0)
            quickCashTable.Controls.Add(_btnCash100, 3, 0)

            ' Change / Remaining Receivable Display
            Dim changePanel As New Panel() With {.Dock = DockStyle.Top, .Height = 46, .Padding = New Padding(0, 10, 0, 0), .BackColor = Color.Transparent}
            _lblChangeTitle = BentoTheme.CreateLabel("Kembalian", BentoTheme.FontSemiBold(10.0F), BentoTheme.TextSecondary)
            _lblChangeTitle.Dock = DockStyle.Left
            _lblChangeTitle.Width = 120
            _lblChangeTitle.TextAlign = ContentAlignment.MiddleLeft

            _lblChange = BentoTheme.CreateLabel("Rp 0", BentoTheme.FontBold(14.0F), BentoTheme.TextPrimary)
            _lblChange.Dock = DockStyle.Fill
            _lblChange.TextAlign = ContentAlignment.MiddleRight
            changePanel.Controls.Add(_lblChange)
            changePanel.Controls.Add(_lblChangeTitle)

            ' Checkout Button
            Dim btnWrap As New Panel() With {.Dock = DockStyle.Top, .Height = 66, .Padding = New Padding(0, 14, 0, 0), .BackColor = Color.Transparent}
            _btnCheckout = New BentoButton() With {
                .Text = "Bayar & Cetak Struk (F12)",
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .AutoFitText = False,
                .Dock = DockStyle.Fill,
                .CornerRadius = 14,
                .Font = BentoTheme.FontBold(10.5F)
            }
            AddHandler _btnCheckout.Click, AddressOf OnCheckoutClick
            btnWrap.Controls.Add(_btnCheckout)

            ' Add in reverse order for Dock.Top
            card.Controls.Add(btnWrap)
            card.Controls.Add(changePanel)
            card.Controls.Add(quickCashTable)
            card.Controls.Add(_numCashReceived)
            card.Controls.Add(_lblCashInput)
            card.Controls.Add(_pnlTempoFields)
            card.Controls.Add(payContainer)
            card.Controls.Add(lblPayMethod)
            card.Controls.Add(summaryPanel)
            card.Controls.Add(lblTitle)
            Return card
        End Function

        Private Shared Function CreateCartToolBtn(text As String, styleVariant As BentoButtonVariant) As BentoButton
            Return New BentoButton() With {
                .Text = text,
                .StyleVariant = styleVariant,
                .CornerRadius = 9,
                .HorizontalPadding = 18,
                .Size = New Size(82, 30),
                .Font = BentoTheme.FontSemiBold(8.0F),
                .Margin = New Padding(6, 0, 0, 0)
            }
        End Function

        Private Function CreatePaymentPill(method As String, active As Boolean, margin As Padding) As BentoButton
            Dim btn As New BentoButton() With {
                .Text = method,
                .StyleVariant = BentoButtonVariant.SegmentedTab,
                .AutoFitText = False,
                .Dock = DockStyle.Fill,
                .Margin = margin,
                .CornerRadius = 10,
                .IsActive = active,
                .Font = BentoTheme.FontBold(8.5F)
            }
            AddHandler btn.Click, Sub(s, e) ApplyPaymentMethodSelection(method)
            Return btn
        End Function

        Private Sub ApplyPaymentMethodSelection(method As String)
            _paymentMethod = method
            _btnPayCash.IsActive = (method = "CASH")
            _btnPayQris.IsActive = (method = "QRIS")
            _btnPayDebit.IsActive = (method = "DEBIT")
            _btnPayTempo.IsActive = (method = "TEMPO")

            Dim isCash As Boolean = (method = "CASH")
            Dim isTempo As Boolean = (method = "TEMPO")

            _pnlTempoFields.Visible = isTempo
            _lblCashInput.Text = If(isTempo, "DP / Bayar Awal (Rp)", "Uang Diterima (Rp)")
            _lblChangeTitle.Text = If(isTempo, "Sisa Piutang", "Kembalian")

            _numCashReceived.Enabled = isCash OrElse isTempo
            _btnExactCash.Enabled = isCash
            _btnCash20.Enabled = isCash
            _btnCash50.Enabled = isCash
            _btnCash100.Enabled = isCash

            If isTempo Then
                _numCashReceived.Value = 0D
            ElseIf Not isCash Then
                _numCashReceived.Value = GetGrandTotal()
            End If
            UpdateChangeDisplay()
        End Sub

        Private Shared Function CreateQuickCashBtn(text As String, margin As Padding) As BentoButton
            Return New BentoButton() With {
                .Text = text,
                .StyleVariant = BentoButtonVariant.Outline,
                .AutoFitText = False,
                .Dock = DockStyle.Fill,
                .Margin = margin,
                .CornerRadius = 10,
                .Font = BentoTheme.FontSemiBold(8.5F)
            }
        End Function

        Private Sub ConfigureCartColumns()
            _dgvCart.AutoGenerateColumns = False
            _dgvCart.Columns.Clear()

            _dgvCart.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "ProductName", .DataPropertyName = "ProductName", .HeaderText = "PRODUK", .FillWeight = 25})
            _dgvCart.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "Qty", .DataPropertyName = "Qty", .HeaderText = "QTY", .FillWeight = 6})
            _dgvCart.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "DisplayUnitLabel", .DataPropertyName = "DisplayUnitLabel", .HeaderText = "SATUAN", .FillWeight = 11})
            _dgvCart.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "UnitPrice", .DataPropertyName = "UnitPrice", .HeaderText = "HARGA", .FillWeight = 12, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "N0"}})
            _dgvCart.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "PromoBadgeText", .DataPropertyName = "PromoBadgeText", .HeaderText = "PROMO", .FillWeight = 15})
            _dgvCart.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "StockSourceDisplay", .DataPropertyName = "StockSourceDisplay", .HeaderText = "SUMBER STOK", .FillWeight = 18})
            _dgvCart.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "LineTotal", .DataPropertyName = "LineTotal", .HeaderText = "SUBTOTAL", .FillWeight = 13, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "N0"}})
        End Sub

        Private Sub ShowAlertBanner(message As String, isDanger As Boolean)
            If isDanger Then
                _alertCard.SurfaceColor = BentoTheme.DestructiveBg
                _alertCard.BorderColor = BentoTheme.DestructiveBorder
                _lblAlertMsg.ForeColor = BentoTheme.DestructiveText
            Else
                _alertCard.SurfaceColor = BentoTheme.QuarantineBg
                _alertCard.BorderColor = BentoTheme.QuarantineBorder
                _lblAlertMsg.ForeColor = BentoTheme.QuarantineText
            End If
            _lblAlertMsg.Text = message
            _alertCard.Visible = True
        End Sub

        Private Sub HandleScanInput(rawCode As String)
            _alertCard.Visible = False
            Dim scanRes As PosScanValidationResult = _posService.ScanBarcodeForPos(rawCode)

            If Not scanRes.IsAllowed Then
                If scanRes.IsExpiredBlocked Then
                    ShowAlertBanner($"{scanRes.Message}  (Tercatat ke log_audit_trail: POS_EXPIRED_BLOCKED)", True)
                Else
                    MessageBox.Show(scanRes.Message, "Scan Tidak Dapat Diproses", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                End If
                _txtScan.Text = String.Empty
                FocusScanner()
                Return
            End If

            Dim isCarton As Boolean = scanRes.IsCartonScan
            Dim existing As PosCartItemModel = _cartItems.FirstOrDefault(Function(c) c.ProductId = scanRes.Product.ProductId AndAlso c.IsCartonMode = isCarton)
            Dim targetQty As Integer = If(existing IsNot Nothing, existing.Qty + 1, 1)

            Dim built As ServiceResult(Of PosCartItemModel) = _posService.BuildCartItem(scanRes.Product.ProductId, targetQty, isCarton)
            If Not built.Success Then
                MessageBox.Show(built.Message, "Stok Tidak Cukup", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                _txtScan.Text = String.Empty
                FocusScanner()
                Return
            End If

            If built.Data.IsBackroomDirectSale Then
                ShowAlertBanner($"DIRECT BACKROOM SALE: {built.Data.BatchSplitSummary}", False)
            End If

            If existing IsNot Nothing Then
                Dim idx As Integer = _cartItems.IndexOf(existing)
                _cartItems(idx) = built.Data
            Else
                _cartItems.Add(built.Data)
            End If

            _txtScan.Text = String.Empty
            RecalculateTotals()
            FocusScanner()
        End Sub

        Private Sub OnToggleCartonModeClick(sender As Object, e As EventArgs)
            If _dgvCart.SelectedRows.Count = 0 Then
                MessageBox.Show("Pilih baris produk di keranjang untuk ubah mode PCS <-> DUS.", "Mode Beli Dus / Karton",
                                MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If
            Dim selected As PosCartItemModel = TryCast(_dgvCart.SelectedRows(0).DataBoundItem, PosCartItemModel)
            If selected Is Nothing Then Return

            Dim targetMode As Boolean = Not selected.IsCartonMode
            Dim built As ServiceResult(Of PosCartItemModel) = _posService.BuildCartItem(selected.ProductId, selected.Qty, targetMode)
            If Not built.Success Then
                MessageBox.Show(built.Message, "Stok Tidak Mencukupi", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            _alertCard.Visible = False
            If built.Data.IsBackroomDirectSale Then
                ShowAlertBanner($"DIRECT BACKROOM SALE: {built.Data.BatchSplitSummary}", False)
            End If

            Dim idx As Integer = _cartItems.IndexOf(selected)
            _cartItems(idx) = built.Data
            If idx >= 0 AndAlso idx < _dgvCart.Rows.Count Then
                _dgvCart.Rows(idx).Selected = True
            End If
            RecalculateTotals()
        End Sub

        Private Sub AdjustSelectedQty(delta As Integer)
            If _dgvCart.SelectedRows.Count = 0 Then Return
            Dim selected As PosCartItemModel = TryCast(_dgvCart.SelectedRows(0).DataBoundItem, PosCartItemModel)
            If selected Is Nothing Then Return

            Dim newQty As Integer = selected.Qty + delta
            If newQty <= 0 Then
                _cartItems.Remove(selected)
                RecalculateTotals()
                Return
            End If

            Dim built As ServiceResult(Of PosCartItemModel) = _posService.BuildCartItem(selected.ProductId, newQty, selected.IsCartonMode)
            If Not built.Success Then
                MessageBox.Show(built.Message, "Batas Stok", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            If built.Data.IsBackroomDirectSale Then
                ShowAlertBanner($"DIRECT BACKROOM SALE: {built.Data.BatchSplitSummary}", False)
            End If

            Dim idx As Integer = _cartItems.IndexOf(selected)
            _cartItems(idx) = built.Data
            If idx >= 0 AndAlso idx < _dgvCart.Rows.Count Then
                _dgvCart.Rows(idx).Selected = True
            End If
            RecalculateTotals()
        End Sub

        Private Sub OnRemoveCartItem(sender As Object, e As EventArgs)
            If _dgvCart.SelectedRows.Count = 0 Then Return
            Dim selected As PosCartItemModel = TryCast(_dgvCart.SelectedRows(0).DataBoundItem, PosCartItemModel)
            If selected IsNot Nothing Then
                _cartItems.Remove(selected)
                RecalculateTotals()
            End If
        End Sub

        Private Function GetGrandTotal() As Decimal
            Return _cartItems.Sum(Function(c) c.LineTotal)
        End Function

        Private Sub RecalculateTotals()
            Dim subtotal As Decimal = _cartItems.Sum(Function(c) c.GrossTotal)
            Dim discount As Decimal = _cartItems.Sum(Function(c) c.DiscountAmount)
            Dim grandTotal As Decimal = _cartItems.Sum(Function(c) c.LineTotal)

            _lblSubtotal.Text = $"Rp {subtotal:N0}"
            _lblTotalDiscount.Text = $"-Rp {discount:N0}"
            _lblGrandTotal.Text = $"Rp {grandTotal:N0}"

            If _paymentMethod <> "CASH" AndAlso _paymentMethod <> "TEMPO" Then
                _numCashReceived.Value = grandTotal
            End If
            UpdateChangeDisplay()
        End Sub

        Private Sub UpdateChangeDisplay()
            Dim grandTotal As Decimal = GetGrandTotal()
            If _paymentMethod = "TEMPO" Then
                Dim dp As Decimal = _numCashReceived.Value
                Dim remDebt As Decimal = grandTotal - dp
                _lblChange.Text = $"Rp {Math.Max(0D, remDebt):N0}"
                _lblChange.ForeColor = If(remDebt > 0D, BentoTheme.QuarantineText, BentoTheme.ReleasedText)
                Return
            End If

            Dim cash As Decimal = If(_paymentMethod = "CASH", _numCashReceived.Value, grandTotal)
            Dim change As Decimal = cash - grandTotal
            _lblChange.Text = $"Rp {change:N0}"
            _lblChange.ForeColor = If(change < 0D, BentoTheme.DestructiveButton, BentoTheme.TextPrimary)
        End Sub

        Private Sub OnCheckoutClick(sender As Object, e As EventArgs)
            If _cartItems.Count = 0 Then
                MessageBox.Show("Keranjang belanja masih kosong.", "Checkout", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If

            Dim requests As List(Of PosCheckoutLineRequest) =
                _cartItems.Select(Function(c) New PosCheckoutLineRequest With {
                    .ProductId = c.ProductId,
                    .Qty = c.Qty,
                    .IsCartonMode = c.IsCartonMode
                }).ToList()

            Dim custName As String = If(_paymentMethod = "TEMPO", _txtCustomerName.Text, Nothing)
            Dim custPhone As String = If(_paymentMethod = "TEMPO", _txtCustomerPhone.Text, Nothing)
            Dim dueDate As DateTime? = If(_paymentMethod = "TEMPO", CType(_dtDueDate.Value.Date, DateTime?), CType(Nothing, DateTime?))

            Dim res As ServiceResult(Of PosSaleModel) = _posService.CheckoutSaleLines(
                requests,
                _paymentMethod,
                _numCashReceived.Value,
                custName,
                custPhone,
                dueDate
            )

            If Not res.Success Then
                MessageBox.Show(res.Message, "Checkout Gagal", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            Using receiptModal As New FrmReceiptModal(res.Data)
                receiptModal.ShowDialog(FindForm())
            End Using

            _cartItems.Clear()
            _numCashReceived.Value = 0D
            _txtCustomerName.Text = String.Empty
            _txtCustomerPhone.Text = String.Empty
            _dtDueDate.Value = DateTime.Today.AddDays(14)
            ApplyPaymentMethodSelection("CASH")
            _alertCard.Visible = False
            RecalculateTotals()
            FocusScanner()
        End Sub
    End Class
End Namespace
