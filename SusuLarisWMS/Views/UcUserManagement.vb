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
    ''' T-Code SYS01: Admin-only User Management, RBAC Role Assignment, and SHA-256 Password Reset.
    ''' </summary>
    Public Class UcUserManagement
        Inherits UserControl

        Private ReadOnly _masterService As MasterAdminService
        Private _users As New List(Of UserModel)()
        Private _editingUserId As Integer = 0

        Private _txtSearch As BentoTextBox
        Private _dgvUsers As DataGridView

        Private _lblFormTitle As Label
        Private _badgeSelfGuard As BentoBadge
        Private _txtUsername As BentoTextBox
        Private _txtFullName As BentoTextBox
        Private _cboRole As BentoComboBox
        Private _cboStatus As BentoComboBox
        Private _txtPassword As BentoTextBox
        Private _btnSaveUser As BentoButton

        Private _txtResetPwd As BentoTextBox
        Private _btnResetPwd As BentoButton

        Public Sub New(masterService As MasterAdminService)
            _masterService = masterService
            InitializeUi()
        End Sub

        Public Sub RefreshData()
            _users = _masterService.GetAllUsers()
            BindUsersGrid()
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

            Dim topHdr As New Panel() With {.Dock = DockStyle.Top, .Height = 44, .BackColor = Color.Transparent}
            Dim lblTitle As Label = BentoTheme.CreateLabel("Manajemen User & Hak Akses RBAC (SYS01)", BentoTheme.FontBold(11.5F), BentoTheme.TextPrimary)
            lblTitle.Dock = DockStyle.Left
            lblTitle.TextAlign = ContentAlignment.MiddleLeft

            Dim btnNew As New BentoButton() With {
                .Text = "+ Tambah User Baru",
                .StyleVariant = BentoButtonVariant.SoftSage,
                .CornerRadius = 10,
                .Dock = DockStyle.Right,
                .Size = New Size(176, 36)
            }
            AddHandler btnNew.Click, Sub(s, e) ResetForm()
            topHdr.Controls.Add(btnNew)
            topHdr.Controls.Add(lblTitle)

            Dim split As New TableLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 2,
                .RowCount = 1,
                .BackColor = Color.Transparent,
                .Padding = New Padding(0, 8, 0, 0)
            }
            split.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 60.0F))
            split.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 40.0F))
            split.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            Dim leftCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(10),
                .Margin = New Padding(0, 0, 10, 0)
            }
            _txtSearch = New BentoTextBox() With {
                .PlaceholderText = "Cari username, nama lengkap, atau role...",
                .Dock = DockStyle.Top
            }
            AddHandler _txtSearch.TextChanged, Sub(s, e) BindUsersGrid()

            Dim gridWrap As New Panel() With {.Dock = DockStyle.Fill, .Padding = New Padding(0, 8, 0, 0), .BackColor = Color.Transparent}
            _dgvUsers = New DataGridView() With {.Dock = DockStyle.Fill}
            BentoGridHelper.ApplyStyle(_dgvUsers)
            AddHandler _dgvUsers.SelectionChanged, AddressOf OnUserSelectionChanged
            gridWrap.Controls.Add(_dgvUsers)
            leftCard.Controls.Add(gridWrap)
            leftCard.Controls.Add(_txtSearch)

            Dim rightCard As New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .CornerRadius = 14,
                .BorderThickness = 0.0F,
                .Padding = New Padding(16),
                .Margin = New Padding(4, 0, 0, 0)
            }

            Dim formStack As New FlowLayoutPanel() With {
                .Dock = DockStyle.Fill,
                .FlowDirection = FlowDirection.TopDown,
                .WrapContents = False,
                .AutoScroll = True,
                .BackColor = Color.Transparent
            }

            _lblFormTitle = BentoTheme.CreateLabel("Tambah User Baru", BentoTheme.FontBold(10.5F), BentoTheme.TextPrimary)
            _lblFormTitle.Margin = New Padding(0, 0, 0, 6)

            _badgeSelfGuard = New BentoBadge() With {
                .Text = "AKUN ANDA (TIDAK DAPAT DINONAKTIFKAN)",
                .FillColor = BentoTheme.QuarantineBg,
                .BorderColor = BentoTheme.QuarantineBorder,
                .BadgeTextColor = BentoTheme.QuarantineText,
                .Margin = New Padding(0, 0, 0, 8),
                .Visible = False
            }

            _txtUsername = New BentoTextBox() With {.PlaceholderText = "username login (huruf kecil)", .Size = New Size(340, 36), .Margin = New Padding(0, 0, 0, 8)}
            _txtFullName = New BentoTextBox() With {.PlaceholderText = "Nama Lengkap Pengguna", .Size = New Size(340, 36), .Margin = New Padding(0, 0, 0, 8)}

            _cboRole = New BentoComboBox() With {.Size = New Size(340, 36), .Margin = New Padding(0, 0, 0, 8)}
            _cboRole.Items.AddRange(New Object() {"ADMIN", "WAREHOUSE_STAFF", "CASHIER"})
            _cboRole.SelectedIndex = 2

            _cboStatus = New BentoComboBox() With {.Size = New Size(340, 36), .Margin = New Padding(0, 0, 0, 8)}
            _cboStatus.Items.AddRange(New Object() {"AKTIF", "NONAKTIF"})
            _cboStatus.SelectedIndex = 0

            _txtPassword = New BentoTextBox() With {.PlaceholderText = "Password (wajib >= 4 karakter untuk user baru)", .Size = New Size(340, 36), .UseSystemPasswordChar = True, .Margin = New Padding(0, 0, 0, 12)}

            _btnSaveUser = New BentoButton() With {
                .Text = "Simpan User & Role",
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .CornerRadius = 10,
                .Size = New Size(340, 40),
                .Margin = New Padding(0, 0, 0, 16)
            }
            AddHandler _btnSaveUser.Click, AddressOf OnSaveUserClick

            Dim sepTitle As Label = BentoTheme.CreateLabel("Reset Password Cepat (User Terpilih)", BentoTheme.FontBold(9.5F), BentoTheme.TextPrimary)
            sepTitle.Margin = New Padding(0, 4, 0, 6)

            _txtResetPwd = New BentoTextBox() With {.PlaceholderText = "Masukkan password baru (>= 4 karakter)", .Size = New Size(340, 36), .UseSystemPasswordChar = True, .Margin = New Padding(0, 0, 0, 8)}
            _btnResetPwd = New BentoButton() With {
                .Text = "Reset Password User Terpilih",
                .StyleVariant = BentoButtonVariant.Outline,
                .CornerRadius = 10,
                .Size = New Size(340, 38),
                .Enabled = False
            }
            AddHandler _btnResetPwd.Click, AddressOf OnResetPasswordClick

            formStack.Controls.AddRange(New Control() {
                _lblFormTitle, _badgeSelfGuard,
                MakeLbl("Username"), _txtUsername,
                MakeLbl("Nama Lengkap"), _txtFullName,
                MakeLbl("Role RBAC"), _cboRole,
                MakeLbl("Status Akun"), _cboStatus,
                MakeLbl("Password Awal"), _txtPassword,
                _btnSaveUser,
                sepTitle, _txtResetPwd, _btnResetPwd
            })
            rightCard.Controls.Add(formStack)

            split.Controls.Add(leftCard, 0, 0)
            split.Controls.Add(rightCard, 1, 0)

            rootCard.Controls.Add(split)
            rootCard.Controls.Add(topHdr)
            Controls.Add(rootCard)
        End Sub

        Private Shared Function MakeLbl(text As String) As Label
            Dim lbl As Label = BentoTheme.CreateLabel(text, BentoTheme.FontSemiBold(8.0F), BentoTheme.TextSecondary)
            lbl.Margin = New Padding(0, 2, 0, 3)
            Return lbl
        End Function

        Private Sub BindUsersGrid()
            Dim kw As String = _txtSearch.Text.Trim().ToLowerInvariant()
            Dim filtered As List(Of UserModel) = _users.Where(Function(u) String.IsNullOrEmpty(kw) OrElse u.Username.ToLowerInvariant().Contains(kw) OrElse u.FullName.ToLowerInvariant().Contains(kw) OrElse u.Role.ToLowerInvariant().Contains(kw)).ToList()

            _dgvUsers.DataSource = Nothing
            _dgvUsers.AutoGenerateColumns = False
            _dgvUsers.Columns.Clear()
            _dgvUsers.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "Username", .DataPropertyName = "Username", .HeaderText = "USERNAME", .FillWeight = 18})
            _dgvUsers.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "FullName", .DataPropertyName = "FullName", .HeaderText = "NAMA LENGKAP", .FillWeight = 32})
            _dgvUsers.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "Role", .DataPropertyName = "Role", .HeaderText = "ROLE", .FillWeight = 16})
            _dgvUsers.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "IsActive", .DataPropertyName = "IsActive", .HeaderText = "AKTIF", .FillWeight = 12})
            _dgvUsers.Columns.Add(New DataGridViewTextBoxColumn() With {.Name = "CreatedAt", .DataPropertyName = "CreatedAt", .HeaderText = "TERDAFTAR", .FillWeight = 22, .DefaultCellStyle = New DataGridViewCellStyle With {.Format = "yyyy-MM-dd HH:mm"}})
            _dgvUsers.DataSource = filtered
        End Sub

        Private Sub OnUserSelectionChanged(sender As Object, e As EventArgs)
            If _dgvUsers.SelectedRows.Count = 0 Then Return
            Dim u As UserModel = TryCast(_dgvUsers.SelectedRows(0).DataBoundItem, UserModel)
            If u Is Nothing Then Return

            _editingUserId = u.UserId
            _lblFormTitle.Text = $"Edit User: {u.Username}"
            _badgeSelfGuard.Visible = (u.UserId = AppSession.CurrentUserId)

            _txtUsername.Text = u.Username
            _txtUsername.ReadOnly = True
            _txtFullName.Text = u.FullName
            _cboRole.SelectedItem = u.Role
            _cboStatus.SelectedIndex = If(u.IsActive, 0, 1)
            _txtPassword.Text = String.Empty
            _btnResetPwd.Enabled = True
        End Sub

        Private Sub ResetForm()
            _editingUserId = 0
            _lblFormTitle.Text = "Tambah User Baru"
            _badgeSelfGuard.Visible = False
            _txtUsername.ReadOnly = False
            _txtUsername.Text = String.Empty
            _txtFullName.Text = String.Empty
            _cboRole.SelectedItem = "CASHIER"
            _cboStatus.SelectedIndex = 0
            _txtPassword.Text = String.Empty
            _txtResetPwd.Text = String.Empty
            _btnResetPwd.Enabled = False
        End Sub

        Private Sub OnSaveUserClick(sender As Object, e As EventArgs)
            Dim role As String = If(_cboRole.SelectedItem IsNot Nothing, _cboRole.SelectedItem.ToString(), "CASHIER")
            Dim active As Boolean = (_cboStatus.SelectedIndex = 0)

            Dim model As New UserModel With {
                .UserId = _editingUserId,
                .Username = _txtUsername.Text,
                .FullName = _txtFullName.Text,
                .Role = role,
                .IsActive = active
            }
            Dim res As ServiceResult(Of UserModel) = _masterService.SaveUser(model, _txtPassword.Text)
            If Not res.Success Then
                MessageBox.Show(res.Message, "Simpan User Gagal", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            MessageBox.Show(res.Message, "Sukses", MessageBoxButtons.OK, MessageBoxIcon.Information)
            ResetForm()
            RefreshData()
        End Sub

        Private Sub OnResetPasswordClick(sender As Object, e As EventArgs)
            If _editingUserId <= 0 Then Return
            Dim res As ServiceResult(Of Boolean) = _masterService.ResetUserPassword(_editingUserId, _txtResetPwd.Text)
            If Not res.Success Then
                MessageBox.Show(res.Message, "Reset Password Gagal", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            MessageBox.Show(res.Message, "Password Direset", MessageBoxButtons.OK, MessageBoxIcon.Information)
            _txtResetPwd.Text = String.Empty
        End Sub
    End Class
End Namespace
