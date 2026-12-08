Option Strict On
Option Explicit On

Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.IO
Imports System.Reflection
Imports System.Windows.Forms

Namespace UI
    ''' <summary>
    ''' High-Fidelity Soft Sage &amp; Fresh Lime Bento color palette, typography, and geometry helpers.
    ''' </summary>
    Public NotInheritable Class BentoTheme
        Private Sub New()
        End Sub

        ' Organic Surfaces & Canvas (Fresh Pastel Sage)
        Public Shared ReadOnly CanvasBg As Color = ColorTranslator.FromHtml("#F2F8EA")
        Public Shared ReadOnly CardSurface As Color = ColorTranslator.FromHtml("#E3F0D4")
        Public Shared ReadOnly SidebarProfileSurface As Color = ColorTranslator.FromHtml("#D3E7BC")
        Public Shared ReadOnly ElevatedSurface As Color = ColorTranslator.FromHtml("#FFFFFF")
        Public Shared ReadOnly CardBorder As Color = ColorTranslator.FromHtml("#D1E4BC")

        ' Hero & Highlight Gradients
        Public Shared ReadOnly HeroGradLeft As Color = ColorTranslator.FromHtml("#BCEE7E")
        Public Shared ReadOnly HeroGradMid As Color = ColorTranslator.FromHtml("#A1E35B")
        Public Shared ReadOnly HeroGradRight As Color = ColorTranslator.FromHtml("#C0F086")

        Public Shared ReadOnly HighlightGradStart As Color = ColorTranslator.FromHtml("#C5F18A")
        Public Shared ReadOnly HighlightGradMid As Color = ColorTranslator.FromHtml("#9BE257")
        Public Shared ReadOnly HighlightGradEnd As Color = ColorTranslator.FromHtml("#5BB72B")

        Public Shared ReadOnly GradientStart As Color = HeroGradLeft
        Public Shared ReadOnly GradientEnd As Color = HeroGradMid
        Public Shared ReadOnly CalendarTodayBg As Color = ColorTranslator.FromHtml("#A4E560")

        ' Navigation & Interactive Buttons
        Public Shared ReadOnly NavActiveBg As Color = ColorTranslator.FromHtml("#C7E2AA")
        Public Shared ReadOnly NavActiveText As Color = ColorTranslator.FromHtml("#16330C")
        Public Shared ReadOnly NavInactiveText As Color = ColorTranslator.FromHtml("#2F3E28")
        Public Shared ReadOnly NavHoverBg As Color = ColorTranslator.FromHtml("#D7E9C2")

        Public Shared ReadOnly PrimaryForest As Color = ColorTranslator.FromHtml("#214A11")
        Public Shared ReadOnly PrimaryForestHover As Color = ColorTranslator.FromHtml("#2B5E17")
        Public Shared ReadOnly OutlineBorder As Color = ColorTranslator.FromHtml("#D1E4BC")
        Public Shared ReadOnly OutlineHoverBg As Color = ColorTranslator.FromHtml("#CFE4B8")
        Public Shared ReadOnly SoftSageHoverBg As Color = ColorTranslator.FromHtml("#CFE4B8")

        ' Destructive / Block Alerts
        Public Shared ReadOnly DestructiveBg As Color = ColorTranslator.FromHtml("#FEF2F2")
        Public Shared ReadOnly DestructiveBorder As Color = ColorTranslator.FromHtml("#FECACA")
        Public Shared ReadOnly DestructiveText As Color = ColorTranslator.FromHtml("#991B1B")
        Public Shared ReadOnly DestructiveButton As Color = ColorTranslator.FromHtml("#DC2626")
        Public Shared ReadOnly DestructiveButtonHover As Color = ColorTranslator.FromHtml("#B91C1C")

        ' Typography & Accents
        Public Shared ReadOnly TextPrimary As Color = ColorTranslator.FromHtml("#162611")
        Public Shared ReadOnly TextSecondary As Color = ColorTranslator.FromHtml("#5C6F52")
        Public Shared ReadOnly MicroHeaderText As Color = ColorTranslator.FromHtml("#5D7054")
        Public Shared ReadOnly IconBadgeBg As Color = ColorTranslator.FromHtml("#D3E7BC")
        Public Shared ReadOnly IconBadgeGlyph As Color = ColorTranslator.FromHtml("#2B5E16")
        Public Shared ReadOnly SparklineGreen As Color = ColorTranslator.FromHtml("#4B8B24")
        Public Shared ReadOnly SparklineBaseline As Color = ColorTranslator.FromHtml("#BDD4A5")

        ' Grid Colors
        Public Shared ReadOnly GridHeaderBg As Color = ColorTranslator.FromHtml("#D8EBC3")
        Public Shared ReadOnly GridHeaderText As Color = ColorTranslator.FromHtml("#2E4A22")
        Public Shared ReadOnly GridSelectionBg As Color = ColorTranslator.FromHtml("#E3F0D4")

        ' Semantic Status Pill Colors
        Public Shared ReadOnly ReleasedBg As Color = ColorTranslator.FromHtml("#DCFCE7")
        Public Shared ReadOnly ReleasedBorder As Color = ColorTranslator.FromHtml("#86EFAC")
        Public Shared ReadOnly ReleasedText As Color = ColorTranslator.FromHtml("#166534")

        Public Shared ReadOnly QuarantineBg As Color = ColorTranslator.FromHtml("#FEF3C7")
        Public Shared ReadOnly QuarantineBorder As Color = ColorTranslator.FromHtml("#FDE68A")
        Public Shared ReadOnly QuarantineText As Color = ColorTranslator.FromHtml("#92400E")

        Public Shared ReadOnly DangerBg As Color = ColorTranslator.FromHtml("#FEE2E2")
        Public Shared ReadOnly DangerBorder As Color = ColorTranslator.FromHtml("#FCA5A5")
        Public Shared ReadOnly DangerText As Color = ColorTranslator.FromHtml("#991B1B")

        Public Shared ReadOnly NeutralBg As Color = ColorTranslator.FromHtml("#DCE7CE")
        Public Shared ReadOnly NeutralBorder As Color = ColorTranslator.FromHtml("#C5D5B4")
        Public Shared ReadOnly NeutralText As Color = ColorTranslator.FromHtml("#2F3E28")

        ' Category Donut Palette (Harmonious Organic)
        Public Shared ReadOnly CatSlurry As Color = ColorTranslator.FromHtml("#7AD432")
        Public Shared ReadOnly CatAcid As Color = ColorTranslator.FromHtml("#2F6B1E")
        Public Shared ReadOnly CatSolvent As Color = ColorTranslator.FromHtml("#5E788A")
        Public Shared ReadOnly CatConsumable As Color = ColorTranslator.FromHtml("#E59A24")

        Public Shared Function FontRegular(size As Single) As Font
            Return New Font("Segoe UI", size, FontStyle.Regular, GraphicsUnit.Point)
        End Function

        Public Shared Function FontSemiBold(size As Single) As Font
            Return New Font("Segoe UI Semibold", size, FontStyle.Regular, GraphicsUnit.Point)
        End Function

        Public Shared Function FontBold(size As Single) As Font
            Return New Font("Segoe UI", size, FontStyle.Bold, GraphicsUnit.Point)
        End Function

        Public Shared Function CreateLabel(
            text As String,
            font As Font,
            foreColor As Color,
            Optional autoSize As Boolean = False
        ) As Label
            Return New Label() With {
                .Text = text,
                .Font = font,
                .ForeColor = foreColor,
                .BackColor = Color.Transparent,
                .UseMnemonic = False,
                .AutoSize = autoSize
            }
        End Function

        Public Shared Function CreateRoundedRectPath(rect As RectangleF, radius As Single) As GraphicsPath
            Dim path As New GraphicsPath()
            If radius <= 0.5F Then
                path.AddRectangle(rect)
                Return path
            End If

            Dim diameter As Single = Math.Min(radius * 2.0F, Math.Min(rect.Width, rect.Height))
            If diameter <= 0.5F Then
                path.AddRectangle(rect)
                Return path
            End If

            Dim arc As New RectangleF(rect.X, rect.Y, diameter, diameter)
            path.AddArc(arc, 180.0F, 90.0F)
            arc.X = rect.Right - diameter
            path.AddArc(arc, 270.0F, 90.0F)
            arc.Y = rect.Bottom - diameter
            path.AddArc(arc, 0.0F, 90.0F)
            arc.X = rect.Left
            path.AddArc(arc, 90.0F, 90.0F)
            path.CloseFigure()
            Return path
        End Function

        Public Shared Sub GetStatusColors(
            status As String,
            ByRef bg As Color,
            ByRef border As Color,
            ByRef text As Color
        )
            Dim upper As String = If(status, String.Empty).Trim().ToUpperInvariant()
            Select Case upper
                Case "ACTIVE", "ACCEPTED", "AMAN", "OK", "ADMIN", "INBOUND", "INBOUND_ACCEPTED", "TRANSFER_IN", "POS_CHECKOUT", "DISPLAY_SHELF", "DISPLAY", "RAK", "RAK TOKO", "LAYAK TERIMA", "LUNAS"
                    bg = ReleasedBg
                    border = ReleasedBorder
                    text = ReleasedText
                Case "H-14", "H-14 (-15%)", "PROMO H-14", "PROMO H-14 (-15%)", "H-30", "PANTAU H-30", "PANTAUAN H-30", "NEAR_EXPIRY", "WAREHOUSE_STAFF", "CASHIER", "TRANSFER_OUT", "FEFO_TRANSFER", "ADJUSTMENT", "BACKROOM", "GUDANG", "POS_SALE", "USER_LOGIN", "AMBIL DUS DARI GUDANG", "AMBIL DARI GUDANG", "DIRECT_BACKROOM_SALE", "BELUM LUNAS", "BELUM_LUNAS", "TEMPO", "RECEIVABLE_PAYMENT"
                    bg = QuarantineBg
                    border = QuarantineBorder
                    text = QuarantineText
                Case "EXPIRED", "H-7", "H-7 (-30%)", "PROMO H-7", "PROMO H-7 (-30%)", "REJECTED_SHELF_LIFE", "INBOUND_REJECTED", "FEFO_TRANSFER_BLOCKED", "POS_EXPIRED_BLOCKED", "EXPIRED_WRITEOFF", "JATUH TEMPO"
                    bg = DangerBg
                    border = DangerBorder
                    text = DangerText
                Case Else
                    bg = NeutralBg
                    border = NeutralBorder
                    text = NeutralText
            End Select
        End Sub

        Private Shared _cachedLogoImage As Image
        Private Shared _cachedAppIcon As Icon

        Public Shared Function GetAppLogoImage() As Image
            If _cachedLogoImage IsNot Nothing Then Return _cachedLogoImage
            Try
                Dim asm As Assembly = Assembly.GetExecutingAssembly()
                Using stream As Stream = asm.GetManifestResourceStream("SusuLarisWMS.SusuLarisLogo.png")
                    If stream IsNot Nothing Then
                        Using raw As Image = Image.FromStream(stream)
                            _cachedLogoImage = New Bitmap(raw)
                            Return _cachedLogoImage
                        End Using
                    End If
                End Using
            Catch
            End Try
            Return Nothing
        End Function

        Public Shared Function GetAppIcon() As Icon
            If _cachedAppIcon IsNot Nothing Then Return _cachedAppIcon
            Try
                Dim asm As Assembly = Assembly.GetExecutingAssembly()
                Using stream As Stream = asm.GetManifestResourceStream("SusuLarisWMS.SusuLarisLogo.ico")
                    If stream IsNot Nothing Then
                        Using ms As New MemoryStream()
                            stream.CopyTo(ms)
                            ms.Position = 0
                            _cachedAppIcon = New Icon(ms)
                            Return _cachedAppIcon
                        End Using
                    End If
                End Using
                _cachedAppIcon = Icon.ExtractAssociatedIcon(Application.ExecutablePath)
                Return _cachedAppIcon
            Catch
                Return Nothing
            End Try
        End Function

        Public Shared Sub ApplyAppIcon(targetForm As Form)
            If targetForm Is Nothing Then Return
            Dim ico As Icon = GetAppIcon()
            If ico IsNot Nothing Then
                targetForm.Icon = CType(ico.Clone(), Icon)
            End If
        End Sub
    End Class
End Namespace
