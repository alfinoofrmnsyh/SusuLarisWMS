Option Strict On
Option Explicit On

Imports System.Drawing
Imports System.Windows.Forms
Imports SusuLarisWMS.Services
Imports SusuLarisWMS.UI

Namespace Forms
    ''' <summary>
    ''' Split-screen Soft Sage &amp; Lime Bento login dialog for Susu Laris Karawang.
    ''' </summary>
    Public Class FrmLogin
        Inherits Form

        Private ReadOnly _authService As AuthService

        Private _txtUsername As BentoTextBox
        Private _txtPassword As BentoTextBox
        Private _lblError As Label
        Private _btnSignIn As BentoButton

        Public Sub New()
            _authService = New AuthService()
            InitializeUi()
        End Sub

        Private Sub InitializeUi()
            Text = "Susu Laris Karawang — Sistem Gudang & Kasir"
            StartPosition = FormStartPosition.CenterScreen
            FormBorderStyle = FormBorderStyle.FixedSingle
            MaximizeBox = False
            ClientSize = New Size(960, 580)
            BackColor = BentoTheme.CanvasBg
            Font = BentoTheme.FontRegular(9.5F)
            BentoTheme.ApplyAppIcon(Me)

            ' Left Brand Panel (44% = 424px)
            Dim leftPanel As New BentoCard() With {
                .Location = New Point(0, 0),
                .Size = New Size(424, 580),
                .CornerRadius = 0,
                .BorderThickness = 0.0F,
                .UseGradient = True,
                .GradientStart = BentoTheme.GradientStart,
                .GradientEnd = BentoTheme.GradientEnd,
                .ShowHeroOrnaments = True,
                .Padding = New Padding(34)
            }

            Dim brandIcon As New PictureBox() With {
                .Image = BentoTheme.GetAppLogoImage(),
                .SizeMode = PictureBoxSizeMode.Zoom,
                .BackColor = Color.Transparent,
                .Size = New Size(56, 56),
                .Location = New Point(30, 24)
            }

            Dim lblBrand As Label = BentoTheme.CreateLabel("Susu Laris Karawang", BentoTheme.FontBold(17.5F), BentoTheme.TextPrimary)
            lblBrand.Location = New Point(94, 34)
            lblBrand.Size = New Size(304, 40)

            Dim leftStack As New FlowLayoutPanel() With {
                .FlowDirection = FlowDirection.TopDown,
                .WrapContents = False,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .Location = New Point(34, 92),
                .BackColor = Color.Transparent
            }

            Dim badgeTop As New BentoBadge() With {
                .Text = "SISTEM GUDANG & KASIR SUSU KEMASAN",
                .FillColor = BentoTheme.PrimaryForest,
                .BorderColor = BentoTheme.PrimaryForest,
                .BadgeTextColor = Color.White,
                .Font = BentoTheme.FontBold(8.0F),
                .HorizontalPadding = 22,
                .Size = New Size(320, 28),
                .Margin = New Padding(0, 0, 0, 14)
            }

            Dim lblHeroCopy As Label = BentoTheme.CreateLabel(
                "Kelola Stok Susu Lebih Rapi, Cegah Barang Kedaluwarsa.",
                BentoTheme.FontSemiBold(20.0F), BentoTheme.TextPrimary)
            lblHeroCopy.AutoSize = True
            lblHeroCopy.MaximumSize = New Size(358, 0)
            lblHeroCopy.Margin = New Padding(0, 0, 0, 12)

            Dim lblHeroSub As Label = BentoTheme.CreateLabel(
                "Solusi terpadu untuk pencatatan stok gudang, rak toko, dan transaksi kasir eceran maupun dus di Susu Laris Karawang.",
                BentoTheme.FontRegular(10.5F), BentoTheme.NavActiveText)
            lblHeroSub.AutoSize = True
            lblHeroSub.MaximumSize = New Size(358, 0)
            lblHeroSub.Margin = New Padding(0, 0, 0, 18)

            Dim pill1 As BentoBadge = CreateFeaturePill("✓ Cek Otomatis Masa Simpan Barang Masuk", 0)
            pill1.Margin = New Padding(0, 0, 0, 10)
            Dim pill2 As BentoBadge = CreateFeaturePill("✓ Prioritas Keluar Barang Terdekat Expired", 0)
            pill2.Margin = New Padding(0, 0, 0, 10)
            Dim pill3 As BentoBadge = CreateFeaturePill("✓ Kasir Cepat Eceran & Dus + Promo Otomatis", 0)
            pill3.Margin = New Padding(0)

            leftStack.Controls.AddRange(New Control() {badgeTop, lblHeroCopy, lblHeroSub, pill1, pill2, pill3})

            Dim lblBottom As Label = BentoTheme.CreateLabel(
                "Susu Laris Karawang • Sistem Operasional Toko & Gudang",
                BentoTheme.FontSemiBold(9.0F), BentoTheme.NavActiveText)
            lblBottom.AutoSize = True
            lblBottom.Location = New Point(34, 524)

            leftPanel.Controls.AddRange(New Control() {
                brandIcon, lblBrand, leftStack, lblBottom
            })

            ' Right Panel (56% = 536px)
            Dim rightPanel As New Panel() With {
                .Location = New Point(424, 0),
                .Size = New Size(536, 580),
                .BackColor = BentoTheme.CanvasBg
            }

            Dim loginCard As New BentoCard() With {
                .Location = New Point(38, 34),
                .Size = New Size(460, 512),
                .SurfaceColor = BentoTheme.CardSurface,
                .CornerRadius = 20,
                .BorderThickness = 0.0F,
                .Padding = New Padding(32)
            }

            ' Vertically centered Login Form Container
            Dim formContainer As New Panel() With {
                .Location = New Point(32, 78),
                .Size = New Size(396, 356),
                .BackColor = Color.Transparent
            }

            Dim lblWelcome As Label = BentoTheme.CreateLabel("Selamat datang kembali", BentoTheme.FontBold(18.0F), BentoTheme.TextPrimary)
            lblWelcome.Location = New Point(0, 0)
            lblWelcome.Size = New Size(396, 40)

            Dim lblSubtitle As Label = BentoTheme.CreateLabel(
                "Masuk ke akun Anda untuk mengelola stok gudang, rak toko, dan transaksi kasir Susu Laris Karawang.",
                BentoTheme.FontRegular(9.5F), BentoTheme.TextSecondary)
            lblSubtitle.Location = New Point(0, 44)
            lblSubtitle.Size = New Size(396, 42)

            Dim lblUser As Label = BentoTheme.CreateLabel("Username", BentoTheme.FontSemiBold(9.0F), BentoTheme.TextPrimary)
            lblUser.Location = New Point(0, 102)
            lblUser.Size = New Size(396, 22)

            _txtUsername = New BentoTextBox() With {
                .Location = New Point(0, 126),
                .Size = New Size(396, 42),
                .PlaceholderText = "Masukkan username akun Anda"
            }
            AddHandler _txtUsername.EnterPressed, Sub(s, e) AttemptLogin()

            Dim lblPass As Label = BentoTheme.CreateLabel("Password", BentoTheme.FontSemiBold(9.0F), BentoTheme.TextPrimary)
            lblPass.Location = New Point(0, 182)
            lblPass.Size = New Size(396, 22)

            _txtPassword = New BentoTextBox() With {
                .Location = New Point(0, 206),
                .Size = New Size(396, 42),
                .PlaceholderText = "Masukkan password",
                .UseSystemPasswordChar = True
            }
            AddHandler _txtPassword.EnterPressed, Sub(s, e) AttemptLogin()

            _lblError = BentoTheme.CreateLabel(String.Empty, BentoTheme.FontSemiBold(8.5F), BentoTheme.DestructiveText)
            _lblError.BackColor = BentoTheme.DestructiveBg
            _lblError.Location = New Point(0, 256)
            _lblError.Size = New Size(396, 36)
            _lblError.TextAlign = ContentAlignment.MiddleLeft
            _lblError.Padding = New Padding(10, 0, 10, 0)
            _lblError.Visible = False

            _btnSignIn = New BentoButton() With {
                .Text = "Sign In",
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .AutoFitText = False,
                .CornerRadius = 14,
                .Location = New Point(0, 304),
                .Size = New Size(396, 46),
                .Font = BentoTheme.FontBold(10.0F)
            }
            AddHandler _btnSignIn.Click, Sub(s, e) AttemptLogin()

            formContainer.Controls.AddRange(New Control() {
                lblWelcome, lblSubtitle, lblUser, _txtUsername, lblPass, _txtPassword, _lblError, _btnSignIn
            })

            loginCard.Controls.Add(formContainer)
            rightPanel.Controls.Add(loginCard)
            Controls.Add(leftPanel)
            Controls.Add(rightPanel)

            AcceptButton = _btnSignIn
        End Sub

        Private Shared Function CreateFeaturePill(text As String, topY As Integer) As BentoBadge
            Return New BentoBadge() With {
                .Text = text,
                .FillColor = Color.FromArgb(205, 255, 255, 255),
                .BorderColor = Color.FromArgb(225, 255, 255, 255),
                .BadgeTextColor = BentoTheme.TextPrimary,
                .Font = BentoTheme.FontSemiBold(8.5F),
                .CornerRadius = 14,
                .HorizontalPadding = 20,
                .Location = New Point(34, topY),
                .Size = New Size(358, 34)
            }
        End Function

        Private Sub AttemptLogin()
            _lblError.Visible = False
            Try
                Dim res As AuthResult = _authService.Login(_txtUsername.Text, _txtPassword.Text)
                If Not res.Success Then
                    _lblError.Text = res.Message
                    _lblError.Visible = True
                    Return
                End If

                DialogResult = DialogResult.OK
                Close()
            Catch ex As Exception
                _lblError.Text = $"Connection error: {ex.Message}"
                _lblError.Visible = True
            End Try
        End Sub
    End Class
End Namespace
