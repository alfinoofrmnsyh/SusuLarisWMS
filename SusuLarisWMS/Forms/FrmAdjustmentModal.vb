Option Strict On
Option Explicit On

Imports System.Drawing
Imports System.Windows.Forms
Imports SusuLarisWMS.Models
Imports SusuLarisWMS.Services
Imports SusuLarisWMS.UI

Namespace Forms
    ''' <summary>
    ''' Admin-only modal dialog for atomic batch stock adjustment using unified BentoNumericBox.
    ''' </summary>
    Public Class FrmAdjustmentModal
        Inherits Form

        Private ReadOnly _batch As InventoryBatchModel
        Private ReadOnly _adminService As InventoryAdminService

        Private _numNewQty As BentoNumericBox
        Private _txtReason As BentoTextBox
        Private _lblError As Label
        Private _btnSave As BentoButton
        Private _btnCancel As BentoButton

        Public Sub New(batch As InventoryBatchModel, adminService As InventoryAdminService)
            If batch Is Nothing Then Throw New ArgumentNullException(NameOf(batch))
            If adminService Is Nothing Then Throw New ArgumentNullException(NameOf(adminService))
            _batch = batch
            _adminService = adminService
            InitializeUi()
        End Sub

        Private Sub InitializeUi()
            Text = $"Stock Adjustment — {_batch.BatchNumber}"
            StartPosition = FormStartPosition.CenterParent
            FormBorderStyle = FormBorderStyle.FixedDialog
            MaximizeBox = False
            MinimizeBox = False
            ClientSize = New Size(500, 390)
            BackColor = BentoTheme.CanvasBg
            Font = BentoTheme.FontRegular(9.5F)
            BentoTheme.ApplyAppIcon(Me)

            Dim card As New BentoCard() With {
                .Location = New Point(20, 18),
                .Size = New Size(460, 294),
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .BorderColor = BentoTheme.CardBorder
            }

            Dim lblTitle As Label = BentoTheme.CreateLabel("Stock Opname & Penyesuaian Stok", BentoTheme.FontBold(12.0F), BentoTheme.TextPrimary)
            lblTitle.Location = New Point(20, 16)
            lblTitle.Size = New Size(315, 28)

            Dim badgeStatus As New BentoBadge() With {
                .Location = New Point(342, 16),
                .Size = New Size(98, 26)
            }
            badgeStatus.ApplySemanticStatus(_batch.EwsStatus)

            Dim lblInfo As Label = BentoTheme.CreateLabel(
                $"Batch: {_batch.BatchNumber}   |   Lokasi: {_batch.LocationCode}{Environment.NewLine}{_batch.ProductName} (Stok saat ini: {_batch.QtyOnHand} {_batch.Unit})",
                BentoTheme.FontRegular(9.0F), BentoTheme.TextSecondary)
            lblInfo.Location = New Point(20, 50)
            lblInfo.Size = New Size(420, 44)

            Dim lblQty As Label = BentoTheme.CreateLabel($"Kuantitas Baru ({_batch.Unit})", BentoTheme.FontSemiBold(9.0F), BentoTheme.TextPrimary)
            lblQty.Location = New Point(20, 104)
            lblQty.Size = New Size(420, 22)

            _numNewQty = New BentoNumericBox() With {
                .Location = New Point(20, 128),
                .Size = New Size(420, 40),
                .DecimalPlaces = 0,
                .Minimum = 0D,
                .Maximum = 999999D,
                .Value = Math.Max(0D, CDec(_batch.QtyOnHand))
            }

            Dim lblReason As Label = BentoTheme.CreateLabel("Alasan Penyesuaian (Wajib untuk Audit Trail)", BentoTheme.FontSemiBold(9.0F), BentoTheme.TextPrimary)
            lblReason.Location = New Point(20, 180)
            lblReason.Size = New Size(420, 22)

            _txtReason = New BentoTextBox() With {
                .Location = New Point(20, 204),
                .Size = New Size(420, 40),
                .PlaceholderText = "cth: Selisih stock opname fisik atau kemasan rusak"
            }

            _lblError = BentoTheme.CreateLabel(String.Empty, BentoTheme.FontSemiBold(8.5F), BentoTheme.DestructiveText)
            _lblError.Location = New Point(20, 250)
            _lblError.Size = New Size(420, 34)
            _lblError.Visible = False

            card.Controls.AddRange(New Control() {
                lblTitle, badgeStatus, lblInfo, lblQty, _numNewQty, lblReason, _txtReason, _lblError
            })

            Dim btnFlow As New FlowLayoutPanel() With {
                .Location = New Point(20, 328),
                .Size = New Size(460, 44),
                .FlowDirection = FlowDirection.RightToLeft,
                .WrapContents = False,
                .BackColor = Color.Transparent
            }

            _btnSave = New BentoButton() With {
                .Text = "Simpan Penyesuaian",
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .CornerRadius = 12,
                .Size = New Size(176, 40),
                .Margin = New Padding(8, 0, 0, 0)
            }
            AddHandler _btnSave.Click, AddressOf OnSaveClick

            _btnCancel = New BentoButton() With {
                .Text = "Batal",
                .StyleVariant = BentoButtonVariant.Outline,
                .CornerRadius = 12,
                .Size = New Size(106, 40),
                .Margin = New Padding(0)
            }
            AddHandler _btnCancel.Click, Sub(s, e)
                                             DialogResult = DialogResult.Cancel
                                             Close()
                                         End Sub

            btnFlow.Controls.Add(_btnSave)
            btnFlow.Controls.Add(_btnCancel)

            Controls.Add(card)
            Controls.Add(btnFlow)
            AcceptButton = _btnSave
        End Sub

        Private Sub OnSaveClick(sender As Object, e As EventArgs)
            _lblError.Visible = False
            Dim res As ServiceResult(Of InventoryBatchModel) = _adminService.AdjustBatchStock(
                _batch.BatchId,
                CInt(_numNewQty.Value),
                _txtReason.Text
            )

            If Not res.Success Then
                _lblError.Text = res.Message
                _lblError.Visible = True
                Return
            End If

            MessageBox.Show(res.Message, "Penyesuaian Stok Berhasil", MessageBoxButtons.OK, MessageBoxIcon.Information)
            DialogResult = DialogResult.OK
            Close()
        End Sub
    End Class
End Namespace

