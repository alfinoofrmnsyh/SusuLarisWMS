Option Strict On
Option Explicit On

Imports System.Drawing
Imports System.Drawing.Imaging
Imports System.Drawing.Printing
Imports System.Drawing.Text
Imports System.Text
Imports System.Windows.Forms
Imports SusuLarisWMS.Models
Imports SusuLarisWMS.UI

Namespace Forms
    ''' <summary>
    ''' 80mm thermal minimarket receipt preview with PrintDocument and PNG export support.
    ''' </summary>
    Public Class FrmReceiptModal
        Inherits Form

        Private ReadOnly _sale As PosSaleModel
        Private ReadOnly _receiptText As String
        Private _txtReceipt As TextBox

        Public Sub New(sale As PosSaleModel)
            If sale Is Nothing Then Throw New ArgumentNullException(NameOf(sale))
            _sale = sale
            _receiptText = BuildThermalReceiptText(sale)
            InitializeUi()
        End Sub

        Private Sub InitializeUi()
            Text = $"Struk Kasir — {_sale.InvoiceNo}"
            StartPosition = FormStartPosition.CenterParent
            FormBorderStyle = FormBorderStyle.FixedDialog
            MaximizeBox = False
            MinimizeBox = False
            ClientSize = New Size(470, 620)
            BackColor = BentoTheme.CanvasBg
            Font = BentoTheme.FontRegular(9.5F)
            BentoTheme.ApplyAppIcon(Me)

            Dim headerCard As New BentoCard() With {
                .Location = New Point(20, 16),
                .Size = New Size(430, 66),
                .UseGradient = True,
                .GradientStart = BentoTheme.GradientStart,
                .GradientEnd = BentoTheme.GradientEnd,
                .BorderColor = BentoTheme.CardBorder,
                .ShowHeroOrnaments = True,
                .Padding = New Padding(16, 12, 16, 12)
            }

            Dim lblHeader As Label = BentoTheme.CreateLabel("STRUK PEMBAYARAN MINIMARKET (80mm)", BentoTheme.FontBold(10.5F), BentoTheme.TextPrimary)
            lblHeader.Location = New Point(16, 12)
            lblHeader.Size = New Size(396, 24)

            Dim lblInv As Label = BentoTheme.CreateLabel($"Invoice: {_sale.InvoiceNo}  •  {_sale.PaymentMethod}", BentoTheme.FontSemiBold(8.5F), BentoTheme.NavActiveText)
            lblInv.Location = New Point(16, 36)
            lblInv.Size = New Size(396, 20)

            headerCard.Controls.Add(lblHeader)
            headerCard.Controls.Add(lblInv)

            Dim paperCard As New BentoCard() With {
                .Location = New Point(20, 94),
                .Size = New Size(430, 452),
                .SurfaceColor = BentoTheme.ElevatedSurface,
                .BorderColor = BentoTheme.CardBorder,
                .Padding = New Padding(16)
            }

            _txtReceipt = New TextBox() With {
                .Dock = DockStyle.Fill,
                .Multiline = True,
                .ReadOnly = True,
                .WordWrap = False,
                .ScrollBars = ScrollBars.Vertical,
                .BorderStyle = BorderStyle.None,
                .BackColor = Color.White,
                .ForeColor = BentoTheme.TextPrimary,
                .Font = New Font("Consolas", 9.5F, FontStyle.Regular, GraphicsUnit.Point),
                .Text = _receiptText
            }
            _txtReceipt.Select(0, 0)
            paperCard.Controls.Add(_txtReceipt)

            Dim btnFlow As New FlowLayoutPanel() With {
                .Location = New Point(20, 560),
                .Size = New Size(430, 44),
                .FlowDirection = FlowDirection.RightToLeft,
                .WrapContents = False,
                .BackColor = Color.Transparent
            }

            Dim btnClose As New BentoButton() With {
                .Text = "Selesai",
                .StyleVariant = BentoButtonVariant.PrimaryForest,
                .CornerRadius = 12,
                .Size = New Size(114, 40),
                .Margin = New Padding(8, 0, 0, 0)
            }
            AddHandler btnClose.Click, Sub(s, e) Close()

            Dim btnPrint As New BentoButton() With {
                .Text = "Print Struk",
                .StyleVariant = BentoButtonVariant.Outline,
                .CornerRadius = 12,
                .Size = New Size(126, 40),
                .Margin = New Padding(8, 0, 0, 0)
            }
            AddHandler btnPrint.Click, AddressOf OnPrintClick

            Dim btnSavePng As New BentoButton() With {
                .Text = "Simpan PNG",
                .StyleVariant = BentoButtonVariant.Outline,
                .CornerRadius = 12,
                .Size = New Size(126, 40),
                .Margin = New Padding(0)
            }
            AddHandler btnSavePng.Click, AddressOf OnSavePngClick

            btnFlow.Controls.Add(btnClose)
            btnFlow.Controls.Add(btnPrint)
            btnFlow.Controls.Add(btnSavePng)

            Controls.Add(headerCard)
            Controls.Add(paperCard)
            Controls.Add(btnFlow)
            AcceptButton = btnClose
        End Sub

        Private Shared Function BuildThermalReceiptText(sale As PosSaleModel) As String
            Const lineW As Integer = 42
            Dim sep As String = New String("-"c, lineW)
            Dim dSep As String = New String("="c, lineW)
            Dim sb As New StringBuilder()

            sb.AppendLine("       SUSULARISKRW KARAWANG")
            sb.AppendLine("    Retail Ritel Modern • Strict FEFO")
            sb.AppendLine(dSep)
            sb.AppendLine($"No. Struk : {sale.InvoiceNo}")
            sb.AppendLine($"Tanggal   : {sale.SaleDate:dd/MM/yyyy HH:mm:ss}")
            sb.AppendLine($"Kasir     : {sale.CashierName}")
            sb.AppendLine(sep)

            For Each item As PosSaleItemModel In sale.Items
                Dim nameLine As String = If(item.ProductName.Length > lineW, item.ProductName.Substring(0, lineW), item.ProductName)
                sb.AppendLine(nameLine)

                Dim grossLine As Decimal = item.UnitPrice * CDec(item.QtySold)
                Dim leftPart As String = $"  {item.QtySold} x Rp {item.UnitPrice:N0}"
                Dim rightPart As String = $"Rp {grossLine:N0}"
                sb.AppendLine(PadColumns(leftPart, rightPart, lineW))

                If item.BatchAllocations IsNot Nothing Then
                    For Each alloc As PosSaleBatchAllocationModel In item.BatchAllocations
                        Dim promoNote As String = If(alloc.AppliedDiscountPercent > 0D,
                            $" [Hemat -{alloc.AppliedDiscountPercent:0}%]",
                            String.Empty)
                        If String.Equals(alloc.SourceLocationType, "BACKROOM", StringComparison.OrdinalIgnoreCase) Then
                            Dim locPart As String = If(String.IsNullOrWhiteSpace(alloc.LocationCode), "GUDANG", alloc.LocationCode)
                            sb.AppendLine($"  >> AMBIL DUS DARI GUDANG ({locPart})")
                            sb.AppendLine($"     Batch: {alloc.BatchNumber} ({alloc.QtyDeducted} pcs){promoNote}")
                        Else
                            sb.AppendLine($"  * Batch {alloc.BatchNumber} ({alloc.QtyDeducted}x){promoNote}")
                        End If
                    Next
                End If

                If item.DiscountAmount > 0D Then
                    sb.AppendLine(PadColumns("  Diskon Near-Expiry", $"-Rp {item.DiscountAmount:N0}", lineW))
                End If
            Next

            sb.AppendLine(sep)
            sb.AppendLine(PadColumns("Subtotal Normal", $"Rp {sale.SubtotalAmount:N0}", lineW))
            sb.AppendLine(PadColumns("Total Hemat Promo", $"-Rp {sale.TotalDiscountAmount:N0}", lineW))
            sb.AppendLine(dSep)
            sb.AppendLine(PadColumns("GRAND TOTAL", $"Rp {sale.GrandTotalAmount:N0}", lineW))
            If String.Equals(sale.PaymentMethod, "TEMPO", StringComparison.OrdinalIgnoreCase) Then
                Dim statusTxt As String = If(String.Equals(sale.PaymentStatus, "LUNAS", StringComparison.OrdinalIgnoreCase), "LUNAS", "BELUM LUNAS")
                sb.AppendLine(PadColumns("Status", $"{statusTxt} (TEMPO)", lineW))
                If Not String.IsNullOrWhiteSpace(sale.CustomerName) Then
                    sb.AppendLine($"Pelanggan : {sale.CustomerName}")
                End If
                If Not String.IsNullOrWhiteSpace(sale.CustomerPhone) Then
                    sb.AppendLine($"No. HP/WA : {sale.CustomerPhone}")
                End If
                sb.AppendLine(PadColumns("Jatuh Tempo", sale.DueDateDisplay, lineW))
                sb.AppendLine(PadColumns("DP / Terbayar", $"Rp {sale.PaidAmount:N0}", lineW))
                sb.AppendLine(PadColumns("Sisa Tagihan", $"Rp {sale.RemainingBalance:N0}", lineW))
            Else
                sb.AppendLine(PadColumns($"Bayar ({sale.PaymentMethod})", $"Rp {sale.CashReceived:N0}", lineW))
                sb.AppendLine(PadColumns("Kembalian", $"Rp {sale.ChangeAmount:N0}", lineW))
            End If
            sb.AppendLine(dSep)
            sb.AppendLine("   Terima kasih telah berbelanja!")
            sb.AppendLine(" Produk terjamin segar & lolos FEFO.")

            Return sb.ToString()
        End Function

        Private Shared Function PadColumns(leftText As String, rightText As String, width As Integer) As String
            Dim spaces As Integer = Math.Max(1, width - leftText.Length - rightText.Length)
            Return leftText & New String(" "c, spaces) & rightText
        End Function

        Private Sub OnPrintClick(sender As Object, e As EventArgs)
            Using doc As New PrintDocument()
                doc.DocumentName = $"Receipt_{_sale.InvoiceNo}"
                AddHandler doc.PrintPage, Sub(ps, pe)
                                              Using font As New Font("Consolas", 9.0F, FontStyle.Regular, GraphicsUnit.Point)
                                                  Using brush As New SolidBrush(Color.Black)
                                                      pe.Graphics.DrawString(_receiptText, font, brush, New PointF(16.0F, 16.0F))
                                                  End Using
                                              End Using
                                          End Sub
                Using preview As New PrintPreviewDialog() With {
                    .Document = doc,
                    .Width = 620,
                    .Height = 720,
                    .StartPosition = FormStartPosition.CenterParent
                }
                    preview.ShowDialog(Me)
                End Using
            End Using
        End Sub

        Private Sub OnSavePngClick(sender As Object, e As EventArgs)
            Using sfd As New SaveFileDialog() With {
                .Filter = "PNG Image (*.png)|*.png",
                .FileName = $"Struk_{_sale.InvoiceNo}.png",
                .Title = "Simpan Struk sebagai Gambar PNG"
            }
                If sfd.ShowDialog(Me) <> DialogResult.OK Then Return

                Dim lines As String() = _receiptText.Replace(vbCrLf, vbLf).Split(CChar(vbLf))
                Dim imgW As Integer = 440
                Dim imgH As Integer = Math.Max(320, (lines.Length * 18) + 44)

                Using bmp As New Bitmap(imgW, imgH)
                    Using g As Graphics = Graphics.FromImage(bmp)
                        g.Clear(Color.White)
                        g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit
                        Using f As New Font("Consolas", 10.0F, FontStyle.Regular, GraphicsUnit.Point)
                            Using br As New SolidBrush(Color.Black)
                                g.DrawString(_receiptText, f, br, New RectangleF(20.0F, 20.0F, imgW - 40.0F, imgH - 40.0F))
                            End Using
                        End Using
                    End Using
                    bmp.Save(sfd.FileName, ImageFormat.Png)
                End Using

                MessageBox.Show($"Struk berhasil disimpan ke:{Environment.NewLine}{sfd.FileName}",
                                "Tersimpan", MessageBoxButtons.OK, MessageBoxIcon.Information)
            End Using
        End Sub
    End Class
End Namespace

