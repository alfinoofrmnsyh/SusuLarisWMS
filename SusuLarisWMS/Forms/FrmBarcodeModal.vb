Option Strict On
Option Explicit On

Imports System.Drawing
Imports System.Windows.Forms
Imports SusuLarisWMS.Models
Imports SusuLarisWMS.Services
Imports SusuLarisWMS.UI

Namespace Forms
    ''' <summary>
    ''' Clean Bento modal displaying the Code-128 barcode label for one or multiple inventory batches.
    ''' </summary>
    Public Class FrmBarcodeModal
        Inherits Form

        Private ReadOnly _batches As New List(Of InventoryBatchModel)()
        Private ReadOnly _barcodeService As BarcodeService
        Private _currentIndex As Integer = 0
        Private _barcodeBitmap As Bitmap

        Private _lblSub As Label
        Private _badgeStatus As BentoBadge
        Private _picBarcode As PictureBox
        Private _lblMeta1 As Label
        Private _lblMeta2 As Label
        Private _lblMeta3 As Label
        Private _lblPager As Label
        Private _btnPrev As BentoButton
        Private _btnNext As BentoButton
        Private _btnSavePng As BentoButton
        Private _btnClose As BentoButton

        Public Sub New(batch As InventoryBatchModel)
            If batch Is Nothing Then Throw New ArgumentNullException(NameOf(batch))
            _batches.Add(batch)
            _barcodeService = New BarcodeService()
            InitializeUi()
            BindCurrentBatch()
        End Sub

        Public Sub New(batches As IEnumerable(Of InventoryBatchModel))
            If batches Is Nothing Then Throw New ArgumentNullException(NameOf(batches))
            For Each b As InventoryBatchModel In batches
                If b IsNot Nothing Then _batches.Add(b)
            Next
            If _batches.Count = 0 Then Throw New ArgumentException("At least one batch is required.", NameOf(batches))
            _barcodeService = New BarcodeService()
            InitializeUi()
            BindCurrentBatch()
        End Sub

        Private ReadOnly Property CurrentBatch As InventoryBatchModel
            Get
                Return _batches(_currentIndex)
            End Get
        End Property

        Private Sub InitializeUi()
            Text = "Label Barcode Batch"
            StartPosition = FormStartPosition.CenterParent
            FormBorderStyle = FormBorderStyle.FixedDialog
            MaximizeBox = False
            MinimizeBox = False
            ClientSize = New Size(540, 454)
            BackColor = BentoTheme.CanvasBg
            Font = BentoTheme.FontRegular(9.5F)
            BentoTheme.ApplyAppIcon(Me)

            Dim headerCard As New BentoCard() With {
                .Location = New Point(20, 18),
                .Size = New Size(500, 82),
                .UseGradient = True,
                .GradientStart = BentoTheme.GradientStart,
                .GradientEnd = BentoTheme.GradientEnd,
                .BorderColor = BentoTheme.CardBorder,
                .ShowHeroOrnaments = True,
                .Padding = New Padding(16, 12, 16, 12)
            }

            Dim lblTitle As Label = BentoTheme.CreateLabel("LABEL BARCODE BATCH RITEL (FEFO)", BentoTheme.FontBold(11.0F), BentoTheme.TextPrimary)
            lblTitle.Location = New Point(16, 14)
            lblTitle.Size = New Size(330, 28)

            _lblSub = BentoTheme.CreateLabel(String.Empty, BentoTheme.FontRegular(8.5F), BentoTheme.NavActiveText)
            _lblSub.Location = New Point(16, 44)
            _lblSub.Size = New Size(330, 24)
            _lblSub.AutoEllipsis = True

            _badgeStatus = New BentoBadge() With {
                .Location = New Point(358, 26),
                .Size = New Size(126, 28)
            }

            headerCard.Controls.Add(lblTitle)
            headerCard.Controls.Add(_lblSub)
            headerCard.Controls.Add(_badgeStatus)

            Dim labelCard As New BentoCard() With {
                .Location = New Point(20, 114),
                .Size = New Size(500, 258),
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .BorderColor = BentoTheme.CardBorder,
                .Padding = New Padding(18)
            }

            _picBarcode = New PictureBox() With {
                .Location = New Point(30, 18),
                .Size = New Size(440, 130),
                .SizeMode = PictureBoxSizeMode.Zoom,
                .BackColor = Color.White
            }

            _lblMeta1 = BentoTheme.CreateLabel(String.Empty, BentoTheme.FontSemiBold(9.5F), BentoTheme.TextPrimary)
            _lblMeta1.Location = New Point(20, 160)
            _lblMeta1.Size = New Size(460, 26)
            _lblMeta1.TextAlign = ContentAlignment.MiddleCenter

            _lblMeta2 = BentoTheme.CreateLabel(String.Empty, BentoTheme.FontRegular(8.5F), BentoTheme.TextSecondary)
            _lblMeta2.Location = New Point(20, 188)
            _lblMeta2.Size = New Size(460, 26)
            _lblMeta2.TextAlign = ContentAlignment.MiddleCenter

            _lblMeta3 = BentoTheme.CreateLabel(String.Empty, BentoTheme.FontRegular(8.5F), BentoTheme.TextSecondary)
            _lblMeta3.Location = New Point(20, 214)
            _lblMeta3.Size = New Size(460, 24)
            _lblMeta3.TextAlign = ContentAlignment.MiddleCenter

            labelCard.Controls.Add(_picBarcode)
            labelCard.Controls.Add(_lblMeta1)
            labelCard.Controls.Add(_lblMeta2)
            labelCard.Controls.Add(_lblMeta3)

            Dim footerBar As New Panel() With {
                .Location = New Point(20, 386),
                .Size = New Size(500, 44),
                .BackColor = Color.Transparent
            }

            Dim pagerFlow As New FlowLayoutPanel() With {
                .Dock = DockStyle.Left,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .WrapContents = False,
                .BackColor = Color.Transparent,
                .Visible = (_batches.Count > 1)
            }
            _btnPrev = New BentoButton() With {
                .Text = "<",
                .StyleVariant = BentoButtonVariant.Outline,
                .AutoFitText = False,
                .CornerRadius = 10,
                .Size = New Size(38, 38),
                .Margin = New Padding(0, 2, 6, 0)
            }
            AddHandler _btnPrev.Click, Sub(s, e)
                                           If _currentIndex > 0 Then
                                               _currentIndex -= 1
                                               BindCurrentBatch()
                                           End If
                                       End Sub

            _lblPager = BentoTheme.CreateLabel("1 / 1", BentoTheme.FontSemiBold(8.5F), BentoTheme.TextPrimary)
            _lblPager.Size = New Size(58, 38)
            _lblPager.TextAlign = ContentAlignment.MiddleCenter
            _lblPager.Margin = New Padding(0, 2, 6, 0)

            _btnNext = New BentoButton() With {
                .Text = ">",
                .StyleVariant = BentoButtonVariant.Outline,
                .AutoFitText = False,
                .CornerRadius = 10,
                .Size = New Size(38, 38),
                .Margin = New Padding(0, 2, 0, 0)
            }
            AddHandler _btnNext.Click, Sub(s, e)
                                           If _currentIndex < _batches.Count - 1 Then
                                               _currentIndex += 1
                                               BindCurrentBatch()
                                           End If
                                       End Sub
            pagerFlow.Controls.AddRange(New Control() {_btnPrev, _lblPager, _btnNext})

            Dim btnFlow As New FlowLayoutPanel() With {
                .Dock = DockStyle.Right,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .FlowDirection = FlowDirection.RightToLeft,
                .WrapContents = False,
                .BackColor = Color.Transparent
            }

            _btnClose = New BentoButton() With {
                .Text = "Tutup",
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .CornerRadius = 12,
                .Size = New Size(112, 40),
                .Margin = New Padding(8, 0, 0, 0)
            }
            AddHandler _btnClose.Click, Sub(s, e) Close()

            _btnSavePng = New BentoButton() With {
                .Text = "Simpan PNG",
                .StyleVariant = BentoButtonVariant.Outline,
                .CornerRadius = 12,
                .Size = New Size(140, 40),
                .Margin = New Padding(0)
            }
            AddHandler _btnSavePng.Click, AddressOf OnSavePngClick

            btnFlow.Controls.Add(_btnClose)
            btnFlow.Controls.Add(_btnSavePng)

            footerBar.Controls.Add(pagerFlow)
            footerBar.Controls.Add(btnFlow)

            Controls.Add(headerCard)
            Controls.Add(labelCard)
            Controls.Add(footerBar)
            AcceptButton = _btnClose
        End Sub

        Private Sub BindCurrentBatch()
            Dim b As InventoryBatchModel = CurrentBatch
            Text = $"Label Barcode Batch — {b.BatchNumber} ({_currentIndex + 1}/{_batches.Count})"
            _lblSub.Text = $"{b.SkuCode} • {b.ProductName}"
            _badgeStatus.ApplySemanticStatus(b.EwsStatus)
            _lblMeta1.Text = $"Batch: {b.BatchNumber}   |   Lokasi: {b.LocationCode} ({b.LocationType})"
            _lblMeta2.Text = $"Stok: {b.QtyOnHand} {b.Unit}   |   Exp: {b.ExpiryDate:yyyy-MM-dd} ({b.DaysRemaining} hari)"
            _lblMeta3.Text = $"Harga Normal: Rp {b.SellingPrice:N0}   |   Status Promo: {b.PromoLabel}"

            If _batches.Count > 1 Then
                _lblPager.Text = $"{_currentIndex + 1} / {_batches.Count}"
                _btnPrev.Enabled = (_currentIndex > 0)
                _btnNext.Enabled = (_currentIndex < _batches.Count - 1)
            End If

            If _barcodeBitmap IsNot Nothing Then
                _barcodeBitmap.Dispose()
                _barcodeBitmap = Nothing
            End If
            _barcodeBitmap = _barcodeService.GenerateCode128Bitmap(b.BatchNumber, 440, 128, True)
            _picBarcode.Image = _barcodeBitmap
        End Sub

        Private Sub OnSavePngClick(sender As Object, e As EventArgs)
            If _barcodeBitmap Is Nothing Then Return
            Using sfd As New SaveFileDialog() With {
                .Filter = "PNG Image (*.png)|*.png",
                .FileName = $"Barcode_{CurrentBatch.BatchNumber}_{CurrentBatch.SkuCode}.png",
                .Title = "Simpan Gambar Barcode Code-128"
            }
                If sfd.ShowDialog(Me) = DialogResult.OK Then
                    _barcodeService.SaveBarcodeAsPng(_barcodeBitmap, sfd.FileName)
                    MessageBox.Show($"Barcode berhasil disimpan ke:{Environment.NewLine}{sfd.FileName}",
                                    "Tersimpan", MessageBoxButtons.OK, MessageBoxIcon.Information)
                End If
            End Using
        End Sub

        Protected Overrides Sub Dispose(disposing As Boolean)
            If disposing AndAlso _barcodeBitmap IsNot Nothing Then
                _barcodeBitmap.Dispose()
                _barcodeBitmap = Nothing
            End If
            MyBase.Dispose(disposing)
        End Sub
    End Class
End Namespace
