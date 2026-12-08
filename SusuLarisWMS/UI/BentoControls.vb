Option Strict On
Option Explicit On

Imports System.ComponentModel
Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.Drawing.Text
Imports System.Globalization
Imports System.Windows.Forms

Namespace UI
    Public Enum BentoButtonVariant
        PrimaryForest
        Outline
        Destructive
        NavPill
        SegmentedTab
        SoftSage
    End Enum

    Public Enum BentoIconKind
        Shield
        Flask
        Clock
        Alert
        Box
        Check
        Barcode
        Ledger
        Logout
        Pie
        Transfer
        Cart
    End Enum

    Public Enum SparklineMode
        Line
        Bars
        Baseline
    End Enum

    ''' <summary>
    ''' Double-buffered rounded organic Bento container supporting flat sage surfaces,
    ''' 3-stop lime Hero &amp; Highlight gradients, and custom GDI+ vector illustrations.
    ''' </summary>
    Public Class BentoCard
        Inherits Panel

        Private _cornerRadius As Integer = 20
        Private _surfaceColor As Color = BentoTheme.CardSurface
        Private _borderColor As Color = BentoTheme.CardBorder
        Private _borderThickness As Single = 1.0F
        Private _useGradient As Boolean = False
        Private _useHighlightGradient As Boolean = False
        Private _gradientStart As Color = BentoTheme.HeroGradLeft
        Private _gradientEnd As Color = BentoTheme.HeroGradRight
        Private _showHeroOrnaments As Boolean = False
        Private _showCardOrnaments As Boolean = False

        Public Sub New()
            SetStyle(ControlStyles.UserPaint Or ControlStyles.AllPaintingInWmPaint Or
                     ControlStyles.OptimizedDoubleBuffer Or ControlStyles.ResizeRedraw Or
                     ControlStyles.SupportsTransparentBackColor, True)
            BackColor = Color.Transparent
            Padding = New Padding(16)
        End Sub

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property CornerRadius As Integer
            Get
                Return _cornerRadius
            End Get
            Set(value As Integer)
                _cornerRadius = Math.Max(0, value)
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property SurfaceColor As Color
            Get
                Return _surfaceColor
            End Get
            Set(value As Color)
                _surfaceColor = value
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property BorderColor As Color
            Get
                Return _borderColor
            End Get
            Set(value As Color)
                _borderColor = value
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property BorderThickness As Single
            Get
                Return _borderThickness
            End Get
            Set(value As Single)
                _borderThickness = Math.Max(0.0F, value)
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property UseGradient As Boolean
            Get
                Return _useGradient
            End Get
            Set(value As Boolean)
                _useGradient = value
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property UseHighlightGradient As Boolean
            Get
                Return _useHighlightGradient
            End Get
            Set(value As Boolean)
                _useHighlightGradient = value
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property GradientStart As Color
            Get
                Return _gradientStart
            End Get
            Set(value As Color)
                _gradientStart = value
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property GradientEnd As Color
            Get
                Return _gradientEnd
            End Get
            Set(value As Color)
                _gradientEnd = value
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property ShowHeroOrnaments As Boolean
            Get
                Return _showHeroOrnaments
            End Get
            Set(value As Boolean)
                _showHeroOrnaments = value
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property ShowCardOrnaments As Boolean
            Get
                Return _showCardOrnaments
            End Get
            Set(value As Boolean)
                _showCardOrnaments = value
                Invalidate()
            End Set
        End Property

        Protected Overrides Sub OnPaintBackground(e As PaintEventArgs)
            MyBase.OnPaintBackground(e)
            Dim g As Graphics = e.Graphics
            g.SmoothingMode = SmoothingMode.AntiAlias
            g.PixelOffsetMode = PixelOffsetMode.HighQuality
            g.CompositingQuality = CompositingQuality.HighQuality

            Dim rect As New RectangleF(0.5F, 0.5F, Math.Max(1.0F, Width - 1.5F), Math.Max(1.0F, Height - 1.5F))
            Using path As GraphicsPath = BentoTheme.CreateRoundedRectPath(rect, _cornerRadius)
                If _useHighlightGradient Then
                    Using brush As New LinearGradientBrush(rect, BentoTheme.HighlightGradStart, BentoTheme.HighlightGradEnd, 35.0F)
                        brush.InterpolationColors = New ColorBlend(3) With {
                            .Colors = New Color() {BentoTheme.HighlightGradStart, BentoTheme.HighlightGradMid, BentoTheme.HighlightGradEnd},
                            .Positions = New Single() {0.0F, 0.52F, 1.0F}
                        }
                        g.FillPath(brush, path)
                    End Using
                ElseIf _useGradient Then
                    Using brush As New LinearGradientBrush(rect, _gradientStart, _gradientEnd, 12.0F)
                        brush.InterpolationColors = New ColorBlend(3) With {
                            .Colors = New Color() {BentoTheme.HeroGradLeft, BentoTheme.HeroGradMid, BentoTheme.HeroGradRight},
                            .Positions = New Single() {0.0F, 0.55F, 1.0F}
                        }
                        g.FillPath(brush, path)
                    End Using
                Else
                    Using brush As New SolidBrush(_surfaceColor)
                        g.FillPath(brush, path)
                    End Using
                End If

                If _showHeroOrnaments OrElse _showCardOrnaments Then
                    Dim prevClip As Region = g.Clip
                    g.SetClip(path)
                    If _showHeroOrnaments Then
                        DrawHeroOrnaments(g, rect)
                    ElseIf _showCardOrnaments Then
                        DrawHighlightCardOrnaments(g, rect)
                    End If
                    g.Clip = prevClip
                End If

                If _borderThickness > 0.0F AndAlso Not _useGradient AndAlso Not _useHighlightGradient Then
                    Using pen As New Pen(_borderColor, _borderThickness)
                        g.DrawPath(pen, path)
                    End Using
                End If
            End Using
        End Sub

        Private Shared Sub DrawHeroOrnaments(g As Graphics, rect As RectangleF)
            ' Translucent lime organic blobs
            Using softLime As New SolidBrush(Color.FromArgb(42, 255, 255, 255))
                g.FillEllipse(softLime, rect.Width * 0.62F, -24.0F, 150.0F, 120.0F)
                g.FillEllipse(softLime, rect.Width * 0.78F, rect.Height * 0.25F, 130.0F, 130.0F)
            End Using

            ' Subtle vertical pill blob at bottom-left
            Using leftPill As GraphicsPath = BentoTheme.CreateRoundedRectPath(
                New RectangleF(rect.Width * 0.34F, rect.Height * 0.58F, 24.0F, 64.0F), 12.0F)
                Using softGreen As New SolidBrush(Color.FromArgb(35, 30, 70, 18))
                    g.FillPath(softGreen, leftPill)
                End Using
            End Using

            ' Crisp translucent-white horizontal rounded pill outline (Stroke 2.5px, Alpha 170)
            Using whitePen As New Pen(Color.FromArgb(170, 255, 255, 255), 2.5F)
                Dim pillRect As New RectangleF(rect.Width * 0.44F, rect.Height * 0.16F, 148.0F, 56.0F)
                Using pillPath As GraphicsPath = BentoTheme.CreateRoundedRectPath(pillRect, 28.0F)
                    g.DrawPath(whitePen, pillPath)
                End Using

                ' Small white circle outline near top-right
                g.DrawEllipse(whitePen, rect.Width * 0.72F, rect.Height * 0.14F, 48.0F, 48.0F)
            End Using

            ' Deep forest-green thin curved arc (#1E4612, Stroke 2.5px)
            Using forestPen As New Pen(ColorTranslator.FromHtml("#1E4612"), 2.5F) With {
                .StartCap = LineCap.Round,
                .EndCap = LineCap.Round
            }
                g.DrawArc(forestPen, rect.Width * 0.49F, rect.Height * 0.36F, 110.0F, 72.0F, 195.0F, 115.0F)
            End Using
        End Sub

        Private Shared Sub DrawHighlightCardOrnaments(g As Graphics, rect As RectangleF)
            ' Translucent diagonal wave highlight
            Using waveBrush As New SolidBrush(Color.FromArgb(38, 255, 255, 255))
                g.FillEllipse(waveBrush, rect.Width * 0.35F, -45.0F, rect.Width * 0.9F, rect.Height * 1.15F)
                g.FillEllipse(waveBrush, -35.0F, rect.Height * 0.55F, 130.0F, 110.0F)
            End Using

            ' Contactless / signal wave glyph top-right (#1E4612)
            Dim wx As Single = rect.Width - 26.0F
            Dim wy As Single = 22.0F
            Using sigPen As New Pen(ColorTranslator.FromHtml("#1E4612"), 1.8F) With {
                .StartCap = LineCap.Round,
                .EndCap = LineCap.Round
            }
                g.DrawArc(sigPen, wx - 6.0F, wy - 6.0F, 12.0F, 12.0F, -45.0F, 90.0F)
                g.DrawArc(sigPen, wx - 10.0F, wy - 10.0F, 20.0F, 20.0F, -45.0F, 90.0F)
                g.DrawArc(sigPen, wx - 14.0F, wy - 14.0F, 28.0F, 28.0F, -45.0F, 90.0F)
            End Using

            ' Clean rounded light-mint chip graphic (34x24px, #E7F7D3) middle-left
            Dim chipRect As New RectangleF(16.0F, rect.Height * 0.4F, 34.0F, 24.0F)
            Using chipPath As GraphicsPath = BentoTheme.CreateRoundedRectPath(chipRect, 6.0F)
                Using chipBrush As New SolidBrush(ColorTranslator.FromHtml("#E7F7D3"))
                    g.FillPath(chipBrush, chipPath)
                End Using
                Using chipLinePen As New Pen(Color.FromArgb(90, 30, 70, 18), 1.0F)
                    g.DrawPath(chipLinePen, chipPath)
                    g.DrawLine(chipLinePen, chipRect.X + 11.0F, chipRect.Y, chipRect.X + 11.0F, chipRect.Bottom)
                    g.DrawLine(chipLinePen, chipRect.X + 23.0F, chipRect.Y, chipRect.X + 23.0F, chipRect.Bottom)
                    g.DrawLine(chipLinePen, chipRect.X, chipRect.Y + 12.0F, chipRect.X + 11.0F, chipRect.Y + 12.0F)
                    g.DrawLine(chipLinePen, chipRect.X + 23.0F, chipRect.Y + 12.0F, chipRect.Right, chipRect.Y + 12.0F)
                End Using
            End Using
        End Sub
    End Class

    ''' <summary>
    ''' Custom GDI+ rounded pill / soft-rectangle button with DPI-safe automatic width measurement.
    ''' </summary>
    Public Class BentoButton
        Inherits Control
        Implements IButtonControl

        Private _styleVariant As BentoButtonVariant = BentoButtonVariant.PrimaryForest
        Private _cornerRadius As Integer = 12
        Private _isHovered As Boolean = False
        Private _isPressed As Boolean = False
        Private _isActive As Boolean = False
        Private _isDefault As Boolean = False
        Private _dialogResult As DialogResult = DialogResult.None
        Private _leadingGlyph As String = String.Empty
        Private _textAlignment As ContentAlignment = ContentAlignment.MiddleCenter
        Private _autoFitText As Boolean = True
        Private _horizontalPadding As Integer = 28

        Public Sub New()
            SetStyle(ControlStyles.UserPaint Or ControlStyles.AllPaintingInWmPaint Or
                     ControlStyles.OptimizedDoubleBuffer Or ControlStyles.ResizeRedraw Or
                     ControlStyles.SupportsTransparentBackColor Or ControlStyles.Selectable, True)
            BackColor = Color.Transparent
            Cursor = Cursors.Hand
            Font = BentoTheme.FontSemiBold(9.5F)
            Size = New Size(140, 38)
        End Sub

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property StyleVariant As BentoButtonVariant
            Get
                Return _styleVariant
            End Get
            Set(value As BentoButtonVariant)
                _styleVariant = value
                UpdateAutoFitWidth()
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property CornerRadius As Integer
            Get
                Return _cornerRadius
            End Get
            Set(value As Integer)
                _cornerRadius = Math.Max(4, value)
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property IsActive As Boolean
            Get
                Return _isActive
            End Get
            Set(value As Boolean)
                _isActive = value
                UpdateAutoFitWidth()
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property LeadingGlyph As String
            Get
                Return _leadingGlyph
            End Get
            Set(value As String)
                _leadingGlyph = If(value, String.Empty)
                UpdateAutoFitWidth()
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property TextAlignment As ContentAlignment
            Get
                Return _textAlignment
            End Get
            Set(value As ContentAlignment)
                _textAlignment = value
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property AutoFitText As Boolean
            Get
                Return _autoFitText
            End Get
            Set(value As Boolean)
                _autoFitText = value
                UpdateAutoFitWidth()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property HorizontalPadding As Integer
            Get
                Return _horizontalPadding
            End Get
            Set(value As Integer)
                _horizontalPadding = Math.Max(14, value)
                UpdateAutoFitWidth()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property DialogResult As DialogResult Implements IButtonControl.DialogResult
            Get
                Return _dialogResult
            End Get
            Set(value As DialogResult)
                _dialogResult = value
            End Set
        End Property

        Public Sub NotifyDefault(value As Boolean) Implements IButtonControl.NotifyDefault
            _isDefault = value
            Invalidate()
        End Sub

        Public Sub PerformClick() Implements IButtonControl.PerformClick
            If CanSelect AndAlso Enabled Then
                OnClick(EventArgs.Empty)
            End If
        End Sub

        Public Overrides Function GetPreferredSize(proposedSize As Size) As Size
            Dim measured As Size = MeasureDisplayTextSize()
            Dim minH As Integer = If(_styleVariant = BentoButtonVariant.SegmentedTab, 28, 36)
            Return New Size(measured.Width + _horizontalPadding, Math.Max(minH, Height))
        End Function

        Private Function MeasureDisplayTextSize() As Size
            Dim displayText As String = If(String.IsNullOrEmpty(_leadingGlyph), Text, $"{_leadingGlyph}  {Text}")
            Dim measureFont As Font = If((_styleVariant = BentoButtonVariant.NavPill OrElse _styleVariant = BentoButtonVariant.SegmentedTab) AndAlso _isActive,
                                         BentoTheme.FontSemiBold(Font.Size),
                                         Font)
            Return TextRenderer.MeasureText(
                displayText,
                measureFont,
                New Size(Integer.MaxValue, Integer.MaxValue),
                TextFormatFlags.NoPrefix Or TextFormatFlags.SingleLine
            )
        End Function

        Private Sub UpdateAutoFitWidth()
            If Not _autoFitText OrElse Dock <> DockStyle.None Then Return
            If String.IsNullOrEmpty(Text) Then Return
            Dim measured As Size = MeasureDisplayTextSize()
            Dim neededWidth As Integer = measured.Width + _horizontalPadding
            If neededWidth > Width Then
                Width = neededWidth
            End If
        End Sub

        Protected Overrides Sub OnCreateControl()
            MyBase.OnCreateControl()
            UpdateAutoFitWidth()
        End Sub

        Protected Overrides Sub OnTextChanged(e As EventArgs)
            MyBase.OnTextChanged(e)
            UpdateAutoFitWidth()
            Invalidate()
        End Sub

        Protected Overrides Sub OnFontChanged(e As EventArgs)
            MyBase.OnFontChanged(e)
            UpdateAutoFitWidth()
            Invalidate()
        End Sub

        Protected Overrides Sub OnEnabledChanged(e As EventArgs)
            MyBase.OnEnabledChanged(e)
            Cursor = If(Enabled, Cursors.Hand, Cursors.Default)
            Invalidate()
        End Sub

        Protected Overrides Sub OnMouseEnter(e As EventArgs)
            MyBase.OnMouseEnter(e)
            _isHovered = True
            Invalidate()
        End Sub

        Protected Overrides Sub OnMouseLeave(e As EventArgs)
            MyBase.OnMouseLeave(e)
            _isHovered = False
            _isPressed = False
            Invalidate()
        End Sub

        Protected Overrides Sub OnMouseDown(e As MouseEventArgs)
            MyBase.OnMouseDown(e)
            If e.Button = MouseButtons.Left Then
                _isPressed = True
                Focus()
                Invalidate()
            End If
        End Sub

        Protected Overrides Sub OnMouseUp(e As MouseEventArgs)
            MyBase.OnMouseUp(e)
            _isPressed = False
            Invalidate()
        End Sub

        Protected Overrides Sub OnKeyDown(e As KeyEventArgs)
            MyBase.OnKeyDown(e)
            If (e.KeyCode = Keys.Enter OrElse e.KeyCode = Keys.Space) AndAlso Enabled Then
                e.Handled = True
                PerformClick()
            End If
        End Sub

        Protected Overrides Sub OnPaint(e As PaintEventArgs)
            Dim g As Graphics = e.Graphics
            g.SmoothingMode = SmoothingMode.AntiAlias
            g.PixelOffsetMode = PixelOffsetMode.HighQuality
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit

            Dim bgColor As Color
            Dim borderColor As Color
            Dim fgColor As Color
            Dim drawBorder As Boolean = False

            ResolveColors(bgColor, borderColor, fgColor, drawBorder)

            Dim rect As New RectangleF(0.5F, 0.5F, Math.Max(1.0F, Width - 1.5F), Math.Max(1.0F, Height - 1.5F))
            Using path As GraphicsPath = BentoTheme.CreateRoundedRectPath(rect, _cornerRadius)
                If bgColor <> Color.Transparent Then
                    Using brush As New SolidBrush(bgColor)
                        g.FillPath(brush, path)
                    End Using
                End If
                If drawBorder Then
                    Using pen As New Pen(borderColor, 1.0F)
                        g.DrawPath(pen, path)
                    End Using
                End If
            End Using

            Dim displayText As String = If(String.IsNullOrEmpty(_leadingGlyph), Text, $"{_leadingGlyph}  {Text}")
            Dim textFont As Font = If((_styleVariant = BentoButtonVariant.NavPill OrElse _styleVariant = BentoButtonVariant.SegmentedTab) AndAlso _isActive,
                                      BentoTheme.FontSemiBold(Font.Size),
                                      Font)

            Dim sidePad As Integer = If(_textAlignment = ContentAlignment.MiddleLeft, 12, 8)
            Dim textRect As New Rectangle(sidePad, 0, Math.Max(1, Width - (sidePad * 2)), Height)
            Dim flags As TextFormatFlags = TextFormatFlags.VerticalCenter Or TextFormatFlags.NoPrefix Or TextFormatFlags.SingleLine
            If _textAlignment = ContentAlignment.MiddleLeft Then
                flags = flags Or TextFormatFlags.Left
            Else
                flags = flags Or TextFormatFlags.HorizontalCenter
            End If

            TextRenderer.DrawText(g, displayText, textFont, textRect, fgColor, flags)
        End Sub

        Private Sub ResolveColors(
            ByRef bg As Color,
            ByRef border As Color,
            ByRef fg As Color,
            ByRef drawBorder As Boolean
        )
            If Not Enabled Then
                bg = ColorTranslator.FromHtml("#E2E8F0")
                border = ColorTranslator.FromHtml("#CBD5E1")
                fg = ColorTranslator.FromHtml("#94A3B8")
                drawBorder = True
                Return
            End If

            Select Case _styleVariant
                Case BentoButtonVariant.PrimaryForest
                    bg = If(_isPressed, ColorTranslator.FromHtml("#18380C"),
                            If(_isHovered, BentoTheme.PrimaryForestHover, BentoTheme.PrimaryForest))
                    border = bg
                    fg = Color.White
                    drawBorder = False

                Case BentoButtonVariant.Outline
                    bg = If(_isHovered, BentoTheme.OutlineHoverBg, BentoTheme.ElevatedSurface)
                    border = BentoTheme.OutlineBorder
                    fg = BentoTheme.PrimaryForest
                    drawBorder = True

                Case BentoButtonVariant.Destructive
                    bg = If(_isHovered, BentoTheme.DestructiveButtonHover, BentoTheme.DestructiveButton)
                    border = bg
                    fg = Color.White
                    drawBorder = False

                Case BentoButtonVariant.NavPill
                    If _isActive Then
                        bg = BentoTheme.NavActiveBg
                        fg = BentoTheme.NavActiveText
                    ElseIf _isHovered Then
                        bg = BentoTheme.NavHoverBg
                        fg = BentoTheme.TextPrimary
                    Else
                        bg = Color.Transparent
                        fg = BentoTheme.NavInactiveText
                    End If
                    border = Color.Transparent
                    drawBorder = False

                Case BentoButtonVariant.SegmentedTab
                    If _isActive Then
                        bg = BentoTheme.ElevatedSurface
                        fg = BentoTheme.TextPrimary
                        border = BentoTheme.OutlineBorder
                        drawBorder = False
                    Else
                        bg = If(_isHovered, Color.FromArgb(140, 255, 255, 255), Color.Transparent)
                        fg = BentoTheme.TextSecondary
                        border = Color.Transparent
                        drawBorder = False
                    End If

                Case BentoButtonVariant.SoftSage
                    bg = If(_isHovered, BentoTheme.SoftSageHoverBg, BentoTheme.CardSurface)
                    border = BentoTheme.CardBorder
                    fg = ColorTranslator.FromHtml("#1E3F12")
                    drawBorder = True
            End Select
        End Sub
    End Class

    ''' <summary>
    ''' Rounded white input container wrapping a borderless TextBox with focus ring and placeholder text.
    ''' </summary>
    Public Class BentoTextBox
        Inherits UserControl

        Private ReadOnly _innerBox As TextBox
        Private _isFocused As Boolean = False
        Private _cornerRadius As Integer = 10

        Public Event EnterPressed As EventHandler

        Public Sub New()
            SetStyle(ControlStyles.UserPaint Or ControlStyles.AllPaintingInWmPaint Or
                     ControlStyles.OptimizedDoubleBuffer Or ControlStyles.ResizeRedraw, True)
            BackColor = Color.Transparent
            Size = New Size(260, 40)
            MinimumSize = New Size(80, 40)
            Padding = New Padding(12, 9, 12, 8)

            _innerBox = New TextBox() With {
                .BorderStyle = BorderStyle.None,
                .BackColor = BentoTheme.ElevatedSurface,
                .ForeColor = BentoTheme.TextPrimary,
                .Font = BentoTheme.FontRegular(10.0F),
                .Dock = DockStyle.Fill
            }

            AddHandler _innerBox.GotFocus, Sub(s, e)
                                               _isFocused = True
                                               Invalidate()
                                           End Sub
            AddHandler _innerBox.LostFocus, Sub(s, e)
                                                _isFocused = False
                                                Invalidate()
                                            End Sub
            AddHandler _innerBox.TextChanged, Sub(s, e) OnTextChanged(e)
            AddHandler _innerBox.KeyDown, Sub(s, e)
                                              If e.KeyCode = Keys.Enter Then
                                                  e.SuppressKeyPress = True
                                                  RaiseEvent EnterPressed(Me, EventArgs.Empty)
                                              End If
                                          End Sub

            Controls.Add(_innerBox)
        End Sub

        <Browsable(False)>
        Public ReadOnly Property InnerTextBox As TextBox
            Get
                Return _innerBox
            End Get
        End Property

        <Browsable(True)>
        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Overrides Property Text As String
            Get
                Return _innerBox.Text
            End Get
            Set(value As String)
                _innerBox.Text = If(value, String.Empty)
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property PlaceholderText As String
            Get
                Return _innerBox.PlaceholderText
            End Get
            Set(value As String)
                _innerBox.PlaceholderText = If(value, String.Empty)
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property UseSystemPasswordChar As Boolean
            Get
                Return _innerBox.UseSystemPasswordChar
            End Get
            Set(value As Boolean)
                _innerBox.UseSystemPasswordChar = value
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property [ReadOnly] As Boolean
            Get
                Return _innerBox.ReadOnly
            End Get
            Set(value As Boolean)
                _innerBox.ReadOnly = value
                _innerBox.BackColor = If(value, BentoTheme.CardSurface, BentoTheme.ElevatedSurface)
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property InputFont As Font
            Get
                Return _innerBox.Font
            End Get
            Set(value As Font)
                If value IsNot Nothing Then
                    _innerBox.Font = value
                End If
            End Set
        End Property

        Public Sub FocusInput()
            _innerBox.Focus()
            _innerBox.SelectAll()
        End Sub

        Protected Overrides Sub OnPaint(e As PaintEventArgs)
            Dim g As Graphics = e.Graphics
            g.SmoothingMode = SmoothingMode.AntiAlias
            g.PixelOffsetMode = PixelOffsetMode.HighQuality

            Dim fillCol As Color = If(_innerBox.ReadOnly, BentoTheme.CardSurface, BentoTheme.ElevatedSurface)
            Dim borderCol As Color = If(_isFocused, BentoTheme.IconBadgeGlyph, BentoTheme.OutlineBorder)
            Dim borderWidth As Single = If(_isFocused, 1.5F, 1.0F)

            Dim rect As New RectangleF(0.5F, 0.5F, Math.Max(1.0F, Width - 1.5F), Math.Max(1.0F, Height - 1.5F))
            Using path As GraphicsPath = BentoTheme.CreateRoundedRectPath(rect, _cornerRadius)
                Using brush As New SolidBrush(fillCol)
                    g.FillPath(brush, path)
                End Using
                Using pen As New Pen(borderCol, borderWidth)
                    g.DrawPath(pen, path)
                End Using
            End Using
        End Sub
    End Class

    ''' <summary>
    ''' Unified web-style rounded dropdown control (40px, #FFFFFF, 10px radius, #D1E4BC border)
    ''' with built-in real-time substring search inside the dropdown popup.
    ''' </summary>
    Public Class BentoComboBox
        Inherits UserControl

        Private Class EmptySearchSentinel
            Public Overrides Function ToString() As String
                Return "Tidak ada data cocok"
            End Function
        End Class

        Private Shared ReadOnly _emptyItem As New EmptySearchSentinel()

        ' Hidden backing ListBox holds full Items / DataSource / DisplayMember / ValueMember / SelectedValue
        Private ReadOnly _sourceListBox As ListBox
        ' Visible popup container with rounded search TextBox + filtered owner-drawn ListBox
        Private ReadOnly _popupPanel As Panel
        Private ReadOnly _searchWrap As BentoCard
        Private ReadOnly _searchBox As TextBox
        Private ReadOnly _dropListBox As ListBox
        Private ReadOnly _host As ToolStripControlHost
        Private ReadOnly _dropDown As ToolStripDropDown

        Private _isFocused As Boolean = False
        Private _isHovered As Boolean = False
        Private _hoverIndex As Integer = -1
        Private _cornerRadius As Integer = 10

        Public Event SelectedIndexChanged As EventHandler

        Public Sub New()
            SetStyle(ControlStyles.UserPaint Or ControlStyles.AllPaintingInWmPaint Or
                     ControlStyles.OptimizedDoubleBuffer Or ControlStyles.ResizeRedraw Or
                     ControlStyles.Selectable, True)
            BackColor = Color.Transparent
            Cursor = Cursors.Hand
            Size = New Size(260, 40)
            MinimumSize = New Size(80, 40)
            Font = BentoTheme.FontRegular(10.0F)

            _sourceListBox = New ListBox() With {
                .BindingContext = New BindingContext()
            }
            AddHandler _sourceListBox.SelectedIndexChanged, AddressOf OnSourceSelectedIndexChanged

            _popupPanel = New Panel() With {
                .BackColor = BentoTheme.ElevatedSurface,
                .Padding = New Padding(6, 6, 6, 4)
            }

            Dim searchTopHost As New Panel() With {
                .Dock = DockStyle.Top,
                .Height = 38,
                .Padding = New Padding(0, 0, 0, 6),
                .BackColor = BentoTheme.ElevatedSurface
            }

            _searchWrap = New BentoCard() With {
                .Dock = DockStyle.Fill,
                .SurfaceColor = BentoTheme.CanvasBg,
                .BorderColor = BentoTheme.CardBorder,
                .CornerRadius = 8,
                .BorderThickness = 1.0F,
                .Padding = New Padding(10, 5, 10, 5)
            }

            _searchBox = New TextBox() With {
                .BorderStyle = BorderStyle.None,
                .BackColor = BentoTheme.CanvasBg,
                .ForeColor = BentoTheme.TextPrimary,
                .Font = BentoTheme.FontRegular(9.5F),
                .PlaceholderText = "Cari...",
                .Dock = DockStyle.Fill
            }
            AddHandler _searchBox.TextChanged, Sub(s, e) PopulateFilteredItems(_searchBox.Text)
            AddHandler _searchBox.KeyDown, AddressOf OnSearchBoxKeyDown

            _searchWrap.Controls.Add(_searchBox)
            searchTopHost.Controls.Add(_searchWrap)

            _dropListBox = New ListBox() With {
                .Dock = DockStyle.Fill,
                .BorderStyle = BorderStyle.None,
                .BackColor = BentoTheme.ElevatedSurface,
                .ForeColor = BentoTheme.TextPrimary,
                .Font = BentoTheme.FontRegular(9.5F),
                .DrawMode = DrawMode.OwnerDrawFixed,
                .ItemHeight = 32,
                .IntegralHeight = False
            }
            AddHandler _dropListBox.DrawItem, AddressOf OnDropListDrawItem
            AddHandler _dropListBox.MouseMove, AddressOf OnDropListMouseMove
            AddHandler _dropListBox.MouseClick, AddressOf OnDropListMouseClick
            AddHandler _dropListBox.KeyDown, AddressOf OnDropListKeyDown

            _popupPanel.Controls.Add(_dropListBox)
            _popupPanel.Controls.Add(searchTopHost)

            _host = New ToolStripControlHost(_popupPanel) With {
                .Margin = Padding.Empty,
                .Padding = Padding.Empty,
                .AutoSize = False
            }

            _dropDown = New ToolStripDropDown() With {
                .Margin = Padding.Empty,
                .Padding = New Padding(1),
                .BackColor = BentoTheme.CardBorder
            }
            _dropDown.Items.Add(_host)
            AddHandler _dropDown.Opened, Sub(s, e)
                                             If IsHandleCreated Then
                                                 BeginInvoke(Sub() _searchBox.Focus())
                                             End If
                                         End Sub
            AddHandler _dropDown.Closed, Sub(s, e)
                                             _hoverIndex = -1
                                             Invalidate()
                                         End Sub
        End Sub

        <Browsable(False)>
        Public ReadOnly Property Items As ListBox.ObjectCollection
            Get
                Return _sourceListBox.Items
            End Get
        End Property

        <Browsable(False)>
        <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
        Public Property DataSource As Object
            Get
                Return _sourceListBox.DataSource
            End Get
            Set(value As Object)
                _sourceListBox.DataSource = value
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property DisplayMember As String
            Get
                Return _sourceListBox.DisplayMember
            End Get
            Set(value As String)
                _sourceListBox.DisplayMember = If(value, String.Empty)
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property ValueMember As String
            Get
                Return _sourceListBox.ValueMember
            End Get
            Set(value As String)
                _sourceListBox.ValueMember = If(value, String.Empty)
            End Set
        End Property

        <Browsable(False)>
        <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
        Public Property SelectedIndex As Integer
            Get
                Return _sourceListBox.SelectedIndex
            End Get
            Set(value As Integer)
                If value >= -1 AndAlso value < _sourceListBox.Items.Count Then
                    _sourceListBox.SelectedIndex = value
                    Invalidate()
                End If
            End Set
        End Property

        <Browsable(False)>
        <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
        Public Property SelectedItem As Object
            Get
                Return _sourceListBox.SelectedItem
            End Get
            Set(value As Object)
                _sourceListBox.SelectedItem = value
                Invalidate()
            End Set
        End Property

        <Browsable(False)>
        <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
        Public Property SelectedValue As Object
            Get
                Return _sourceListBox.SelectedValue
            End Get
            Set(value As Object)
                If _sourceListBox.DataSource IsNot Nothing AndAlso value IsNot Nothing Then
                    _sourceListBox.SelectedValue = value
                    Invalidate()
                End If
            End Set
        End Property

        Protected Overrides Sub OnGotFocus(e As EventArgs)
            MyBase.OnGotFocus(e)
            _isFocused = True
            Invalidate()
        End Sub

        Protected Overrides Sub OnLostFocus(e As EventArgs)
            MyBase.OnLostFocus(e)
            _isFocused = False
            Invalidate()
        End Sub

        Protected Overrides Sub OnMouseEnter(e As EventArgs)
            MyBase.OnMouseEnter(e)
            _isHovered = True
            Invalidate()
        End Sub

        Protected Overrides Sub OnMouseLeave(e As EventArgs)
            MyBase.OnMouseLeave(e)
            _isHovered = False
            Invalidate()
        End Sub

        Protected Overrides Sub OnMouseDown(e As MouseEventArgs)
            MyBase.OnMouseDown(e)
            If e.Button = MouseButtons.Left AndAlso Enabled Then
                Focus()
                ToggleDropDown()
            End If
        End Sub

        Protected Overrides Sub OnKeyDown(e As KeyEventArgs)
            MyBase.OnKeyDown(e)
            If Not Enabled Then Return
            If e.KeyCode = Keys.Space OrElse e.KeyCode = Keys.Enter OrElse (e.Alt AndAlso e.KeyCode = Keys.Down) Then
                e.Handled = True
                ToggleDropDown()
            ElseIf e.KeyCode = Keys.Down AndAlso _sourceListBox.SelectedIndex < _sourceListBox.Items.Count - 1 Then
                e.Handled = True
                _sourceListBox.SelectedIndex += 1
            ElseIf e.KeyCode = Keys.Up AndAlso _sourceListBox.SelectedIndex > 0 Then
                e.Handled = True
                _sourceListBox.SelectedIndex -= 1
            End If
        End Sub

        Private Sub ToggleDropDown()
            If _dropDown.Visible Then
                _dropDown.Close()
                Return
            End If

            _searchBox.Text = String.Empty
            PopulateFilteredItems(String.Empty)

            Dim itemCount As Integer = Math.Max(1, Math.Min(8, _dropListBox.Items.Count))
            Dim listHeight As Integer = (itemCount * _dropListBox.ItemHeight) + 6
            Dim popupHeight As Integer = 44 + listHeight
            Dim popupWidth As Integer = Math.Max(Width, 240)

            _popupPanel.Size = New Size(popupWidth - 2, popupHeight)
            _host.Size = New Size(popupWidth - 2, popupHeight)
            _dropDown.Show(Me, New Point(0, Height + 3))
        End Sub

        Private Sub PopulateFilteredItems(query As String)
            Dim cleanQuery As String = If(query, String.Empty).Trim()
            _dropListBox.BeginUpdate()
            Try
                _dropListBox.Items.Clear()
                Dim sourceItems As List(Of Object) = GetAllSourceObjects()

                For Each obj As Object In sourceItems
                    Dim displayText As String = _sourceListBox.GetItemText(obj)
                    If String.IsNullOrEmpty(cleanQuery) OrElse
                       displayText.IndexOf(cleanQuery, StringComparison.OrdinalIgnoreCase) >= 0 Then
                        _dropListBox.Items.Add(obj)
                    End If
                Next

                If _dropListBox.Items.Count = 0 Then
                    _dropListBox.Items.Add(_emptyItem)
                    _dropListBox.SelectedIndex = -1
                ElseIf Not String.IsNullOrEmpty(cleanQuery) Then
                    _dropListBox.SelectedIndex = 0
                ElseIf _sourceListBox.SelectedItem IsNot Nothing AndAlso _dropListBox.Items.Contains(_sourceListBox.SelectedItem) Then
                    _dropListBox.SelectedItem = _sourceListBox.SelectedItem
                Else
                    _dropListBox.SelectedIndex = 0
                End If
            Finally
                _dropListBox.EndUpdate()
            End Try
        End Sub

        Private Function GetAllSourceObjects() As List(Of Object)
            Dim list As New List(Of Object)()
            If _sourceListBox.Items.Count > 0 Then
                For Each item As Object In _sourceListBox.Items
                    list.Add(item)
                Next
            ElseIf TypeOf _sourceListBox.DataSource Is IEnumerable Then
                For Each item As Object In DirectCast(_sourceListBox.DataSource, IEnumerable)
                    list.Add(item)
                Next
            End If
            Return list
        End Function

        Private Sub CommitSelection(chosenItem As Object)
            If chosenItem Is Nothing OrElse TypeOf chosenItem Is EmptySearchSentinel Then
                Return
            End If
            _sourceListBox.SelectedItem = chosenItem
            _dropDown.Close()
            Invalidate()
        End Sub

        Private Sub OnSearchBoxKeyDown(sender As Object, e As KeyEventArgs)
            If e.KeyCode = Keys.Down Then
                e.Handled = True
                If _dropListBox.Items.Count > 0 AndAlso Not (TypeOf _dropListBox.Items(0) Is EmptySearchSentinel) Then
                    _dropListBox.Focus()
                    If _dropListBox.SelectedIndex < 0 Then
                        _dropListBox.SelectedIndex = 0
                    ElseIf _dropListBox.SelectedIndex < _dropListBox.Items.Count - 1 Then
                        _dropListBox.SelectedIndex += 1
                    End If
                End If
            ElseIf e.KeyCode = Keys.Enter Then
                e.Handled = True
                e.SuppressKeyPress = True
                If _dropListBox.SelectedItem IsNot Nothing Then
                    CommitSelection(_dropListBox.SelectedItem)
                ElseIf _dropListBox.Items.Count > 0 AndAlso Not (TypeOf _dropListBox.Items(0) Is EmptySearchSentinel) Then
                    CommitSelection(_dropListBox.Items(0))
                End If
            ElseIf e.KeyCode = Keys.Escape Then
                e.Handled = True
                e.SuppressKeyPress = True
                _dropDown.Close()
            End If
        End Sub

        Private Sub OnDropListDrawItem(sender As Object, e As DrawItemEventArgs)
            If e.Index < 0 OrElse e.Index >= _dropListBox.Items.Count Then Return

            Dim g As Graphics = e.Graphics
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit

            Dim rawObj As Object = _dropListBox.Items(e.Index)
            If TypeOf rawObj Is EmptySearchSentinel Then
                Using b As New SolidBrush(BentoTheme.ElevatedSurface)
                    g.FillRectangle(b, e.Bounds)
                End Using
                TextRenderer.DrawText(
                    g,
                    rawObj.ToString(),
                    BentoTheme.FontRegular(9.0F),
                    New Rectangle(e.Bounds.X + 10, e.Bounds.Y, Math.Max(1, e.Bounds.Width - 16), e.Bounds.Height),
                    BentoTheme.TextSecondary,
                    TextFormatFlags.Left Or TextFormatFlags.VerticalCenter Or TextFormatFlags.NoPrefix
                )
                Return
            End If

            Dim isSelected As Boolean = (e.Index = _dropListBox.SelectedIndex)
            Dim isHot As Boolean = (e.Index = _hoverIndex)
            Dim bg As Color = If(isSelected, BentoTheme.NavActiveBg, If(isHot, BentoTheme.OutlineHoverBg, BentoTheme.ElevatedSurface))
            Dim fg As Color = If(isSelected, BentoTheme.NavActiveText, BentoTheme.TextPrimary)

            Using b As New SolidBrush(bg)
                g.FillRectangle(b, e.Bounds)
            End Using

            Dim itemText As String = _sourceListBox.GetItemText(rawObj)
            Dim textFont As Font = If(isSelected, BentoTheme.FontSemiBold(9.5F), BentoTheme.FontRegular(9.5F))
            Dim textBounds As New Rectangle(e.Bounds.X + 10, e.Bounds.Y, Math.Max(1, e.Bounds.Width - 18), e.Bounds.Height)
            TextRenderer.DrawText(
                g,
                itemText,
                textFont,
                textBounds,
                fg,
                TextFormatFlags.Left Or TextFormatFlags.VerticalCenter Or TextFormatFlags.EndEllipsis Or TextFormatFlags.NoPrefix
            )
        End Sub

        Private Sub OnDropListMouseMove(sender As Object, e As MouseEventArgs)
            Dim idx As Integer = _dropListBox.IndexFromPoint(e.Location)
            If idx <> _hoverIndex Then
                _hoverIndex = idx
                _dropListBox.Invalidate()
            End If
        End Sub

        Private Sub OnDropListMouseClick(sender As Object, e As MouseEventArgs)
            Dim idx As Integer = _dropListBox.IndexFromPoint(e.Location)
            If idx >= 0 AndAlso idx < _dropListBox.Items.Count Then
                CommitSelection(_dropListBox.Items(idx))
            End If
        End Sub

        Private Sub OnDropListKeyDown(sender As Object, e As KeyEventArgs)
            If e.KeyCode = Keys.Enter Then
                e.Handled = True
                CommitSelection(_dropListBox.SelectedItem)
            ElseIf e.KeyCode = Keys.Escape Then
                e.Handled = True
                _dropDown.Close()
            ElseIf e.KeyCode = Keys.Up AndAlso _dropListBox.SelectedIndex <= 0 Then
                e.Handled = True
                _searchBox.Focus()
            End If
        End Sub

        Private Sub OnSourceSelectedIndexChanged(sender As Object, e As EventArgs)
            Invalidate()
            RaiseEvent SelectedIndexChanged(Me, EventArgs.Empty)
        End Sub

        Protected Overrides Sub OnPaint(e As PaintEventArgs)
            Dim g As Graphics = e.Graphics
            g.SmoothingMode = SmoothingMode.AntiAlias
            g.PixelOffsetMode = PixelOffsetMode.HighQuality
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit

            Dim borderCol As Color = If(_isFocused OrElse _dropDown.Visible, BentoTheme.IconBadgeGlyph,
                                        If(_isHovered, BentoTheme.TextSecondary, BentoTheme.OutlineBorder))
            Dim borderWidth As Single = If(_isFocused OrElse _dropDown.Visible, 1.5F, 1.0F)

            Dim rect As New RectangleF(0.5F, 0.5F, Math.Max(1.0F, Width - 1.5F), Math.Max(1.0F, Height - 1.5F))
            Using path As GraphicsPath = BentoTheme.CreateRoundedRectPath(rect, _cornerRadius)
                Using brush As New SolidBrush(BentoTheme.ElevatedSurface)
                    g.FillPath(brush, path)
                End Using
                Using pen As New Pen(borderCol, borderWidth)
                    g.DrawPath(pen, path)
                End Using
            End Using

            Dim displayText As String = If(_sourceListBox.SelectedItem IsNot Nothing, _sourceListBox.GetItemText(_sourceListBox.SelectedItem), String.Empty)
            Dim textColor As Color = If(String.IsNullOrEmpty(displayText), BentoTheme.TextSecondary, BentoTheme.TextPrimary)
            Dim textRect As New Rectangle(12, 0, Math.Max(1, Width - 44), Height)
            TextRenderer.DrawText(
                g,
                If(String.IsNullOrEmpty(displayText), "Select option...", displayText),
                Font,
                textRect,
                textColor,
                TextFormatFlags.Left Or TextFormatFlags.VerticalCenter Or TextFormatFlags.EndEllipsis Or TextFormatFlags.NoPrefix
            )

            Dim cx As Single = Width - 18.0F
            Dim cy As Single = Height / 2.0F
            Using chevPen As New Pen(BentoTheme.TextSecondary, 1.8F) With {
                .StartCap = LineCap.Round,
                .EndCap = LineCap.Round,
                .LineJoin = LineJoin.Round
            }
                g.DrawLines(chevPen, New PointF() {
                    New PointF(cx - 4.5F, cy - 2.0F),
                    New PointF(cx, cy + 2.5F),
                    New PointF(cx + 4.5F, cy - 2.0F)
                })
            End Using
        End Sub

        Protected Overrides Sub Dispose(disposing As Boolean)
            If disposing Then
                _dropDown.Dispose()
                _sourceListBox.Dispose()
            End If
            MyBase.Dispose(disposing)
        End Sub
    End Class

    ''' <summary>
    ''' Unified web-style rounded Date Picker (40px, #FFFFFF, 10px radius, #CFE0BE border).
    ''' </summary>
    Public Class BentoDatePicker
        Inherits UserControl

        Private ReadOnly _calendar As MonthCalendar
        Private ReadOnly _dropDown As ToolStripDropDown
        Private _value As DateTime = DateTime.Today
        Private _formatString As String = "dd MMM yyyy"
        Private _isFocused As Boolean = False
        Private _isHovered As Boolean = False
        Private _cornerRadius As Integer = 10

        Public Event ValueChanged As EventHandler

        Public Sub New()
            SetStyle(ControlStyles.UserPaint Or ControlStyles.AllPaintingInWmPaint Or
                     ControlStyles.OptimizedDoubleBuffer Or ControlStyles.ResizeRedraw Or
                     ControlStyles.Selectable, True)
            BackColor = Color.Transparent
            Cursor = Cursors.Hand
            Size = New Size(220, 40)
            MinimumSize = New Size(110, 40)
            Font = BentoTheme.FontRegular(10.0F)

            _calendar = New MonthCalendar() With {
                .MaxSelectionCount = 1,
                .ShowTodayCircle = True
            }
            AddHandler _calendar.DateSelected, Sub(s, e)
                                                   Value = e.Start.Date
                                                   _dropDown.Close()
                                               End Sub

            Dim host As New ToolStripControlHost(_calendar) With {
                .Margin = Padding.Empty,
                .Padding = Padding.Empty
            }
            _dropDown = New ToolStripDropDown() With {
                .Margin = Padding.Empty,
                .Padding = New Padding(2),
                .BackColor = BentoTheme.OutlineBorder
            }
            _dropDown.Items.Add(host)
            AddHandler _dropDown.Closed, Sub(s, e) Invalidate()
        End Sub

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property Value As DateTime
            Get
                Return _value
            End Get
            Set(val As DateTime)
                Dim clean As DateTime = val.Date
                If clean < _calendar.MinDate Then clean = _calendar.MinDate
                If clean > _calendar.MaxDate Then clean = _calendar.MaxDate
                If _value <> clean Then
                    _value = clean
                    _calendar.SetDate(_value)
                    Invalidate()
                    RaiseEvent ValueChanged(Me, EventArgs.Empty)
                Else
                    _calendar.SetDate(_value)
                    Invalidate()
                End If
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property FormatString As String
            Get
                Return _formatString
            End Get
            Set(value As String)
                _formatString = If(String.IsNullOrWhiteSpace(value), "dd MMM yyyy", value)
                Invalidate()
            End Set
        End Property

        Protected Overrides Sub OnGotFocus(e As EventArgs)
            MyBase.OnGotFocus(e)
            _isFocused = True
            Invalidate()
        End Sub

        Protected Overrides Sub OnLostFocus(e As EventArgs)
            MyBase.OnLostFocus(e)
            _isFocused = False
            Invalidate()
        End Sub

        Protected Overrides Sub OnMouseEnter(e As EventArgs)
            MyBase.OnMouseEnter(e)
            _isHovered = True
            Invalidate()
        End Sub

        Protected Overrides Sub OnMouseLeave(e As EventArgs)
            MyBase.OnMouseLeave(e)
            _isHovered = False
            Invalidate()
        End Sub

        Protected Overrides Sub OnMouseDown(e As MouseEventArgs)
            MyBase.OnMouseDown(e)
            If e.Button = MouseButtons.Left AndAlso Enabled Then
                Focus()
                ShowCalendarDropDown()
            End If
        End Sub

        Protected Overrides Sub OnKeyDown(e As KeyEventArgs)
            MyBase.OnKeyDown(e)
            If Not Enabled Then Return
            If e.KeyCode = Keys.Space OrElse e.KeyCode = Keys.Enter OrElse e.KeyCode = Keys.Down Then
                e.Handled = True
                ShowCalendarDropDown()
            End If
        End Sub

        Private Sub ShowCalendarDropDown()
            If _dropDown.Visible Then
                _dropDown.Close()
                Return
            End If
            _calendar.SetDate(_value)
            _dropDown.Show(Me, New Point(0, Height + 3))
        End Sub

        Protected Overrides Sub OnPaint(e As PaintEventArgs)
            Dim g As Graphics = e.Graphics
            g.SmoothingMode = SmoothingMode.AntiAlias
            g.PixelOffsetMode = PixelOffsetMode.HighQuality
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit

            Dim borderCol As Color = If(_isFocused OrElse _dropDown.Visible, BentoTheme.IconBadgeGlyph,
                                        If(_isHovered, BentoTheme.TextSecondary, BentoTheme.OutlineBorder))
            Dim borderWidth As Single = If(_isFocused OrElse _dropDown.Visible, 1.5F, 1.0F)

            Dim rect As New RectangleF(0.5F, 0.5F, Math.Max(1.0F, Width - 1.5F), Math.Max(1.0F, Height - 1.5F))
            Using path As GraphicsPath = BentoTheme.CreateRoundedRectPath(rect, _cornerRadius)
                Using brush As New SolidBrush(BentoTheme.ElevatedSurface)
                    g.FillPath(brush, path)
                End Using
                Using pen As New Pen(borderCol, borderWidth)
                    g.DrawPath(pen, path)
                End Using
            End Using

            Dim dateText As String = _value.ToString(_formatString, CultureInfo.InvariantCulture)
            Dim textRect As New Rectangle(12, 0, Math.Max(1, Width - 48), Height)
            TextRenderer.DrawText(
                g,
                dateText,
                Font,
                textRect,
                BentoTheme.TextPrimary,
                TextFormatFlags.Left Or TextFormatFlags.VerticalCenter Or TextFormatFlags.NoPrefix
            )

            Dim ix As Single = Width - 26.0F
            Dim iy As Single = (Height - 14.0F) / 2.0F
            Using calPen As New Pen(BentoTheme.IconBadgeGlyph, 1.4F)
                g.DrawRectangle(calPen, ix, iy + 2.0F, 14.0F, 12.0F)
                g.DrawLine(calPen, ix, iy + 6.0F, ix + 14.0F, iy + 6.0F)
                g.DrawLine(calPen, ix + 4.0F, iy, ix + 4.0F, iy + 3.0F)
                g.DrawLine(calPen, ix + 10.0F, iy, ix + 10.0F, iy + 3.0F)
            End Using
        End Sub

        Protected Overrides Sub Dispose(disposing As Boolean)
            If disposing Then
                _dropDown.Dispose()
                _calendar.Dispose()
            End If
            MyBase.Dispose(disposing)
        End Sub
    End Class

    ''' <summary>
    ''' Unified web-style rounded numeric stepper box (40px, #FFFFFF, 10px radius, #CFE0BE border).
    ''' </summary>
    Public Class BentoNumericBox
        Inherits UserControl

        Private ReadOnly _innerBox As TextBox
        Private _value As Decimal = 1D
        Private _minimum As Decimal = 0D
        Private _maximum As Decimal = 999999D
        Private _decimalPlaces As Integer = 2
        Private _increment As Decimal = 1D
        Private _isFocused As Boolean = False
        Private _hoverMinus As Boolean = False
        Private _hoverPlus As Boolean = False
        Private _cornerRadius As Integer = 10
        Private _updatingText As Boolean = False

        Public Event ValueChanged As EventHandler

        Public Sub New()
            SetStyle(ControlStyles.UserPaint Or ControlStyles.AllPaintingInWmPaint Or
                     ControlStyles.OptimizedDoubleBuffer Or ControlStyles.ResizeRedraw, True)
            BackColor = Color.Transparent
            Size = New Size(200, 40)
            MinimumSize = New Size(110, 40)
            Padding = New Padding(12, 9, 64, 8)

            _innerBox = New TextBox() With {
                .BorderStyle = BorderStyle.None,
                .BackColor = BentoTheme.ElevatedSurface,
                .ForeColor = BentoTheme.TextPrimary,
                .Font = BentoTheme.FontSemiBold(10.0F),
                .Dock = DockStyle.Fill,
                .TextAlign = HorizontalAlignment.Left
            }

            AddHandler _innerBox.GotFocus, Sub(s, e)
                                               _isFocused = True
                                               Invalidate()
                                           End Sub
            AddHandler _innerBox.LostFocus, Sub(s, e)
                                                _isFocused = False
                                                CommitTextValue()
                                                Invalidate()
                                            End Sub
            AddHandler _innerBox.KeyDown, Sub(s, e)
                                              If e.KeyCode = Keys.Enter Then
                                                  e.SuppressKeyPress = True
                                                  CommitTextValue()
                                              ElseIf e.KeyCode = Keys.Up Then
                                                  e.SuppressKeyPress = True
                                                  StepBy(_increment)
                                              ElseIf e.KeyCode = Keys.Down Then
                                                  e.SuppressKeyPress = True
                                                  StepBy(-_increment)
                                              End If
                                          End Sub

            Controls.Add(_innerBox)
            SyncTextFromValue()
        End Sub

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property Value As Decimal
            Get
                CommitTextValue()
                Return _value
            End Get
            Set(val As Decimal)
                SetClampedValue(val, True)
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property Minimum As Decimal
            Get
                Return _minimum
            End Get
            Set(val As Decimal)
                _minimum = val
                If _maximum < _minimum Then _maximum = _minimum
                SetClampedValue(_value, False)
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property Maximum As Decimal
            Get
                Return _maximum
            End Get
            Set(val As Decimal)
                _maximum = val
                If _minimum > _maximum Then _minimum = _maximum
                SetClampedValue(_value, False)
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property DecimalPlaces As Integer
            Get
                Return _decimalPlaces
            End Get
            Set(val As Integer)
                _decimalPlaces = Math.Max(0, Math.Min(6, val))
                SyncTextFromValue()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property Increment As Decimal
            Get
                Return _increment
            End Get
            Set(val As Decimal)
                _increment = Math.Max(0.01D, val)
            End Set
        End Property

        Private Function MinusRect() As Rectangle
            Return New Rectangle(Width - 58, 4, 26, Height - 8)
        End Function

        Private Function PlusRect() As Rectangle
            Return New Rectangle(Width - 30, 4, 26, Height - 8)
        End Function

        Private Sub StepBy(delta As Decimal)
            CommitTextValue()
            SetClampedValue(_value + delta, True)
        End Sub

        Private Sub CommitTextValue()
            If _updatingText Then Return
            Dim parsed As Decimal
            If Decimal.TryParse(_innerBox.Text, NumberStyles.Number, CultureInfo.CurrentCulture, parsed) OrElse
               Decimal.TryParse(_innerBox.Text, NumberStyles.Number, CultureInfo.InvariantCulture, parsed) Then
                SetClampedValue(parsed, True)
            Else
                SyncTextFromValue()
            End If
        End Sub

        Private Sub SetClampedValue(raw As Decimal, raiseChanged As Boolean)
            Dim clamped As Decimal = Math.Round(Math.Max(_minimum, Math.Min(_maximum, raw)), _decimalPlaces)
            Dim changed As Boolean = (clamped <> _value)
            _value = clamped
            SyncTextFromValue()
            If changed AndAlso raiseChanged Then
                RaiseEvent ValueChanged(Me, EventArgs.Empty)
            End If
        End Sub

        Private Sub SyncTextFromValue()
            _updatingText = True
            _innerBox.Text = _value.ToString($"F{_decimalPlaces}", CultureInfo.CurrentCulture)
            _updatingText = False
        End Sub

        Protected Overrides Sub OnMouseMove(e As MouseEventArgs)
            MyBase.OnMouseMove(e)
            Dim overM As Boolean = MinusRect().Contains(e.Location)
            Dim overP As Boolean = PlusRect().Contains(e.Location)
            If overM <> _hoverMinus OrElse overP <> _hoverPlus Then
                _hoverMinus = overM
                _hoverPlus = overP
                Cursor = If(overM OrElse overP, Cursors.Hand, Cursors.IBeam)
                Invalidate()
            End If
        End Sub

        Protected Overrides Sub OnMouseLeave(e As EventArgs)
            MyBase.OnMouseLeave(e)
            _hoverMinus = False
            _hoverPlus = False
            Cursor = Cursors.Default
            Invalidate()
        End Sub

        Protected Overrides Sub OnMouseDown(e As MouseEventArgs)
            MyBase.OnMouseDown(e)
            If e.Button <> MouseButtons.Left OrElse Not Enabled Then Return
            If MinusRect().Contains(e.Location) Then
                StepBy(-_increment)
            ElseIf PlusRect().Contains(e.Location) Then
                StepBy(_increment)
            Else
                _innerBox.Focus()
            End If
        End Sub

        Protected Overrides Sub OnPaint(e As PaintEventArgs)
            Dim g As Graphics = e.Graphics
            g.SmoothingMode = SmoothingMode.AntiAlias
            g.PixelOffsetMode = PixelOffsetMode.HighQuality
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit

            Dim borderCol As Color = If(_isFocused, BentoTheme.IconBadgeGlyph, BentoTheme.OutlineBorder)
            Dim borderWidth As Single = If(_isFocused, 1.5F, 1.0F)

            Dim rect As New RectangleF(0.5F, 0.5F, Math.Max(1.0F, Width - 1.5F), Math.Max(1.0F, Height - 1.5F))
            Using path As GraphicsPath = BentoTheme.CreateRoundedRectPath(rect, _cornerRadius)
                Using brush As New SolidBrush(BentoTheme.ElevatedSurface)
                    g.FillPath(brush, path)
                End Using
                Using pen As New Pen(borderCol, borderWidth)
                    g.DrawPath(pen, path)
                End Using
            End Using

            Using divPen As New Pen(BentoTheme.CardSurface, 1.0F)
                g.DrawLine(divPen, Width - 60, 7, Width - 60, Height - 7)
            End Using

            DrawStepperButton(g, MinusRect(), "−", _hoverMinus)
            DrawStepperButton(g, PlusRect(), "+", _hoverPlus)
        End Sub

        Private Shared Sub DrawStepperButton(g As Graphics, r As Rectangle, glyph As String, hovered As Boolean)
            If hovered Then
                Using p As GraphicsPath = BentoTheme.CreateRoundedRectPath(New RectangleF(r.X, r.Y, r.Width, r.Height), 6.0F)
                    Using b As New SolidBrush(BentoTheme.OutlineHoverBg)
                        g.FillPath(b, p)
                    End Using
                End Using
            End If

            TextRenderer.DrawText(
                g,
                glyph,
                BentoTheme.FontBold(10.5F),
                r,
                BentoTheme.PrimaryForest,
                TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter Or TextFormatFlags.NoPrefix
            )
        End Sub
    End Class

    ''' <summary>
    ''' Semantic soft pill badge with DPI-safe text measurement and zero '&amp;' mnemonic clipping.
    ''' </summary>
    Public Class BentoBadge
        Inherits Control

        Private _fillColor As Color = BentoTheme.ReleasedBg
        Private _borderColor As Color = BentoTheme.ReleasedBorder
        Private _badgeTextColor As Color = BentoTheme.ReleasedText
        Private _cornerRadius As Integer = 12
        Private _autoFitText As Boolean = True
        Private _horizontalPadding As Integer = 20

        Public Sub New()
            SetStyle(ControlStyles.UserPaint Or ControlStyles.AllPaintingInWmPaint Or
                     ControlStyles.OptimizedDoubleBuffer Or ControlStyles.ResizeRedraw Or
                     ControlStyles.SupportsTransparentBackColor, True)
            BackColor = Color.Transparent
            Font = BentoTheme.FontSemiBold(8.0F)
            Size = New Size(110, 26)
        End Sub

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property FillColor As Color
            Get
                Return _fillColor
            End Get
            Set(value As Color)
                _fillColor = value
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property BorderColor As Color
            Get
                Return _borderColor
            End Get
            Set(value As Color)
                _borderColor = value
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property BadgeTextColor As Color
            Get
                Return _badgeTextColor
            End Get
            Set(value As Color)
                _badgeTextColor = value
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property CornerRadius As Integer
            Get
                Return _cornerRadius
            End Get
            Set(value As Integer)
                _cornerRadius = Math.Max(4, value)
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property AutoFitText As Boolean
            Get
                Return _autoFitText
            End Get
            Set(value As Boolean)
                _autoFitText = value
                UpdateAutoFitWidth()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property HorizontalPadding As Integer
            Get
                Return _horizontalPadding
            End Get
            Set(value As Integer)
                _horizontalPadding = Math.Max(12, value)
                UpdateAutoFitWidth()
            End Set
        End Property

        Public Sub ApplySemanticStatus(status As String)
            Text = status
            BentoTheme.GetStatusColors(status, _fillColor, _borderColor, _badgeTextColor)
            UpdateAutoFitWidth()
            Invalidate()
        End Sub

        Private Sub UpdateAutoFitWidth()
            If Not _autoFitText OrElse Dock <> DockStyle.None OrElse String.IsNullOrEmpty(Text) Then Return
            Dim measured As Size = TextRenderer.MeasureText(
                Text,
                Font,
                New Size(Integer.MaxValue, Integer.MaxValue),
                TextFormatFlags.NoPrefix Or TextFormatFlags.SingleLine
            )
            Dim neededWidth As Integer = measured.Width + _horizontalPadding
            If neededWidth > Width Then
                Width = neededWidth
            End If
        End Sub

        Protected Overrides Sub OnCreateControl()
            MyBase.OnCreateControl()
            UpdateAutoFitWidth()
        End Sub

        Protected Overrides Sub OnTextChanged(e As EventArgs)
            MyBase.OnTextChanged(e)
            UpdateAutoFitWidth()
            Invalidate()
        End Sub

        Protected Overrides Sub OnFontChanged(e As EventArgs)
            MyBase.OnFontChanged(e)
            UpdateAutoFitWidth()
            Invalidate()
        End Sub

        Protected Overrides Sub OnPaint(e As PaintEventArgs)
            Dim g As Graphics = e.Graphics
            g.SmoothingMode = SmoothingMode.AntiAlias
            g.PixelOffsetMode = PixelOffsetMode.HighQuality
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit

            Dim rect As New RectangleF(0.5F, 0.5F, Math.Max(1.0F, Width - 1.5F), Math.Max(1.0F, Height - 1.5F))
            Using path As GraphicsPath = BentoTheme.CreateRoundedRectPath(rect, _cornerRadius)
                Using brush As New SolidBrush(_fillColor)
                    g.FillPath(brush, path)
                End Using
                If _borderColor <> Color.Transparent Then
                    Using pen As New Pen(_borderColor, 1.0F)
                        g.DrawPath(pen, path)
                    End Using
                End If
            End Using

            TextRenderer.DrawText(
                g,
                Text,
                Font,
                ClientRectangle,
                _badgeTextColor,
                TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter Or TextFormatFlags.NoPrefix Or TextFormatFlags.SingleLine
            )
        End Sub
    End Class

    ''' <summary>
    ''' Circular or soft-square icon container (#DCE7CE) with crisp GDI+ vector line icon (#3D6B22).
    ''' </summary>
    Public Class BentoIconBadge
        Inherits Control

        Private _iconKind As BentoIconKind = BentoIconKind.Shield
        Private _bgColor As Color = BentoTheme.IconBadgeBg
        Private _glyphColor As Color = BentoTheme.IconBadgeGlyph
        Private _isCircular As Boolean = True

        Public Sub New()
            SetStyle(ControlStyles.UserPaint Or ControlStyles.AllPaintingInWmPaint Or
                     ControlStyles.OptimizedDoubleBuffer Or ControlStyles.ResizeRedraw Or
                     ControlStyles.SupportsTransparentBackColor, True)
            BackColor = Color.Transparent
            Size = New Size(30, 30)
        End Sub

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property IconKind As BentoIconKind
            Get
                Return _iconKind
            End Get
            Set(value As BentoIconKind)
                _iconKind = value
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property BgColor As Color
            Get
                Return _bgColor
            End Get
            Set(value As Color)
                _bgColor = value
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property GlyphColor As Color
            Get
                Return _glyphColor
            End Get
            Set(value As Color)
                _glyphColor = value
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property IsCircular As Boolean
            Get
                Return _isCircular
            End Get
            Set(value As Boolean)
                _isCircular = value
                Invalidate()
            End Set
        End Property

        Protected Overrides Sub OnPaint(e As PaintEventArgs)
            Dim g As Graphics = e.Graphics
            g.SmoothingMode = SmoothingMode.AntiAlias
            g.PixelOffsetMode = PixelOffsetMode.HighQuality

            Dim rect As New RectangleF(0.5F, 0.5F, Math.Max(1.0F, Width - 1.5F), Math.Max(1.0F, Height - 1.5F))
            If _bgColor <> Color.Transparent Then
                Using brush As New SolidBrush(_bgColor)
                    If _isCircular Then
                        g.FillEllipse(brush, rect)
                    Else
                        Using path As GraphicsPath = BentoTheme.CreateRoundedRectPath(rect, 8.0F)
                            g.FillPath(brush, path)
                        End Using
                    End If
                End Using
            End If

            Dim cx As Single = Width / 2.0F
            Dim cy As Single = Height / 2.0F
            Dim r As Single = Math.Min(Width, Height) * 0.27F

            Using pen As New Pen(_glyphColor, 1.6F) With {
                .StartCap = LineCap.Round,
                .EndCap = LineCap.Round,
                .LineJoin = LineJoin.Round
            }
                Select Case _iconKind
                    Case BentoIconKind.Check
                        g.DrawEllipse(pen, cx - r, cy - r, r * 2.0F, r * 2.0F)
                        g.DrawLines(pen, New PointF() {
                            New PointF(cx - r * 0.45F, cy),
                            New PointF(cx - r * 0.1F, cy + r * 0.35F),
                            New PointF(cx + r * 0.5F, cy - r * 0.35F)
                        })

                    Case BentoIconKind.Clock
                        g.DrawEllipse(pen, cx - r, cy - r, r * 2.0F, r * 2.0F)
                        g.DrawLine(pen, cx, cy, cx, cy - r * 0.55F)
                        g.DrawLine(pen, cx, cy, cx + r * 0.45F, cy + r * 0.15F)

                    Case BentoIconKind.Alert
                        Dim tri As PointF() = {
                            New PointF(cx, cy - r),
                            New PointF(cx + r, cy + r * 0.85F),
                            New PointF(cx - r, cy + r * 0.85F)
                        }
                        g.DrawPolygon(pen, tri)
                        g.DrawLine(pen, cx, cy - r * 0.25F, cx, cy + r * 0.25F)
                        g.DrawLine(pen, cx, cy + r * 0.52F, cx, cy + r * 0.56F)

                    Case BentoIconKind.Shield
                        Dim shield As PointF() = {
                            New PointF(cx, cy - r),
                            New PointF(cx + r * 0.85F, cy - r * 0.6F),
                            New PointF(cx + r * 0.75F, cy + r * 0.25F),
                            New PointF(cx, cy + r),
                            New PointF(cx - r * 0.75F, cy + r * 0.25F),
                            New PointF(cx - r * 0.85F, cy - r * 0.6F)
                        }
                        g.DrawPolygon(pen, shield)

                    Case BentoIconKind.Pie
                        g.DrawEllipse(pen, cx - r, cy - r, r * 2.0F, r * 2.0F)
                        g.DrawLine(pen, cx, cy, cx, cy - r)
                        g.DrawLine(pen, cx, cy, cx + r * 0.85F, cy + r * 0.45F)

                    Case BentoIconKind.Transfer
                        g.DrawLine(pen, cx - r * 0.85F, cy - r * 0.35F, cx + r * 0.75F, cy - r * 0.35F)
                        g.DrawLine(pen, cx + r * 0.35F, cy - r * 0.75F, cx + r * 0.75F, cy - r * 0.35F)
                        g.DrawLine(pen, cx + r * 0.75F, cy + r * 0.35F, cx - r * 0.75F, cy + r * 0.35F)
                        g.DrawLine(pen, cx - r * 0.35F, cy + r * 0.75F, cx - r * 0.75F, cy + r * 0.35F)

                    Case BentoIconKind.Barcode
                        g.DrawLine(pen, cx - r * 0.8F, cy - r * 0.65F, cx - r * 0.8F, cy + r * 0.65F)
                        g.DrawLine(pen, cx - r * 0.35F, cy - r * 0.65F, cx - r * 0.35F, cy + r * 0.65F)
                        g.DrawLine(pen, cx + r * 0.05F, cy - r * 0.65F, cx + r * 0.05F, cy + r * 0.65F)
                        g.DrawLine(pen, cx + r * 0.45F, cy - r * 0.65F, cx + r * 0.45F, cy + r * 0.65F)
                        g.DrawLine(pen, cx + r * 0.85F, cy - r * 0.65F, cx + r * 0.85F, cy + r * 0.65F)

                    Case Else
                        g.DrawRectangle(pen, cx - r * 0.85F, cy - r * 0.75F, r * 1.7F, r * 1.5F)
                        g.DrawLine(pen, cx - r * 0.85F, cy - r * 0.2F, cx + r * 0.85F, cy - r * 0.2F)
                End Select
            End Using
        End Sub
    End Class

    ''' <summary>
    ''' Delicate organic leaf-green mini sparklines (Line, Slim Bars, Baseline) matching the reference KPI cards.
    ''' </summary>
    Public Class MiniSparklineControl
        Inherits Control

        Private _mode As SparklineMode = SparklineMode.Line
        Private _values As Single() = New Single() {3.0F, 5.0F, 4.0F, 7.0F, 6.0F, 9.0F, 8.0F}
        Private _accentColor As Color = BentoTheme.SparklineGreen

        Public Sub New()
            SetStyle(ControlStyles.UserPaint Or ControlStyles.AllPaintingInWmPaint Or
                     ControlStyles.OptimizedDoubleBuffer Or ControlStyles.ResizeRedraw Or
                     ControlStyles.SupportsTransparentBackColor, True)
            BackColor = Color.Transparent
            Size = New Size(150, 22)
        End Sub

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property Mode As SparklineMode
            Get
                Return _mode
            End Get
            Set(value As SparklineMode)
                _mode = value
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property AccentColor As Color
            Get
                Return _accentColor
            End Get
            Set(value As Color)
                _accentColor = value
                Invalidate()
            End Set
        End Property

        Public Sub SetValues(ParamArray points() As Single)
            If points IsNot Nothing AndAlso points.Length >= 2 Then
                _values = points
                Invalidate()
            End If
        End Sub

        Protected Overrides Sub OnPaint(e As PaintEventArgs)
            If Width < 12 OrElse Height < 6 Then Return

            Dim g As Graphics = e.Graphics
            g.SmoothingMode = SmoothingMode.AntiAlias
            g.PixelOffsetMode = PixelOffsetMode.HighQuality

            Dim baselineY As Single = Height - 2.0F
            Using basePen As New Pen(BentoTheme.SparklineBaseline, 1.2F)
                g.DrawLine(basePen, 0.0F, baselineY, Width, baselineY)
            End Using

            If _mode = SparklineMode.Baseline Then
                Dim segW As Single = Math.Min(42.0F, Width * 0.28F)
                Using accPen As New Pen(_accentColor, 2.0F) With {.StartCap = LineCap.Round, .EndCap = LineCap.Round}
                    g.DrawLine(accPen, Width - segW, baselineY, Width - 2.0F, baselineY)
                End Using
                Return
            End If

            If _values Is Nothing OrElse _values.Length < 2 Then Return
            Dim maxVal As Single = _values.Max()
            Dim minVal As Single = _values.Min()
            Dim span As Single = Math.Max(1.0F, maxVal - minVal)

            If _mode = SparklineMode.Bars Then
                Dim barW As Single = 3.0F
                Dim gap As Single = 3.0F
                Dim stepX As Single = barW + gap
                Dim maxBars As Integer = Math.Max(4, Math.Min(_values.Length * 2, CInt(Math.Floor((Width - 4.0F) / stepX))))
                For i As Integer = 0 To maxBars - 1
                    Dim v As Single = _values(i Mod _values.Length)
                    Dim norm As Single = (v - minVal) / span
                    Dim barH As Single = Math.Max(4.0F, norm * (Height - 5.0F) + 2.0F)
                    Dim x As Single = 2.0F + i * stepX
                    Dim y As Single = baselineY - barH
                    Dim col As Color = If(i Mod 3 = 0, Color.FromArgb(145, _accentColor), _accentColor)
                    Using barPath As GraphicsPath = BentoTheme.CreateRoundedRectPath(New RectangleF(x, y, barW, barH), 1.5F)
                        Using brush As New SolidBrush(col)
                            g.FillPath(brush, barPath)
                        End Using
                    End Using
                Next
            Else
                Dim pts(_values.Length - 1) As PointF
                Dim padX As Single = 2.0F
                Dim padY As Single = 3.0F
                Dim usableW As Single = Math.Max(1.0F, Width - padX * 2.0F)
                Dim usableH As Single = Math.Max(1.0F, baselineY - padY)

                For i As Integer = 0 To _values.Length - 1
                    Dim x As Single = padX + (i / CSng(_values.Length - 1)) * usableW
                    Dim norm As Single = (_values(i) - minVal) / span
                    Dim y As Single = baselineY - (norm * usableH)
                    pts(i) = New PointF(x, y)
                Next

                Using areaPath As New GraphicsPath()
                    areaPath.AddLine(pts(0).X, baselineY, pts(0).X, pts(0).Y)
                    areaPath.AddCurve(pts, 0.38F)
                    areaPath.AddLine(pts(pts.Length - 1).X, pts(pts.Length - 1).Y, pts(pts.Length - 1).X, baselineY)
                    areaPath.CloseFigure()

                    Using areaBrush As New SolidBrush(Color.FromArgb(35, _accentColor))
                        g.FillPath(areaBrush, areaPath)
                    End Using
                End Using

                Using linePen As New Pen(_accentColor, 1.8F) With {.LineJoin = LineJoin.Round}
                    g.DrawCurve(linePen, pts, 0.38F)
                End Using
            End If
        End Sub
    End Class

    Public Class DonutSlice
        Public Property Label As String = String.Empty
        Public Property Count As Integer
        Public Property SliceColor As Color
    End Class

    ''' <summary>
    ''' Seamless concentric Donut Chart blending into the #EAF0E2 Bento card surface.
    ''' </summary>
    Public Class CategoryDonutChart
        Inherits Control

        Private _slices As New List(Of DonutSlice)()
        Private _holeColor As Color = BentoTheme.CardSurface
        Private _centerSubtitle As String = "Total Unit"

        Public Sub New()
            SetStyle(ControlStyles.UserPaint Or ControlStyles.AllPaintingInWmPaint Or
                     ControlStyles.OptimizedDoubleBuffer Or ControlStyles.ResizeRedraw Or
                     ControlStyles.SupportsTransparentBackColor, True)
            BackColor = Color.Transparent
            Size = New Size(340, 220)
        End Sub

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property HoleColor As Color
            Get
                Return _holeColor
            End Get
            Set(value As Color)
                _holeColor = value
                Invalidate()
            End Set
        End Property

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
        Public Property CenterSubtitle As String
            Get
                Return _centerSubtitle
            End Get
            Set(value As String)
                _centerSubtitle = If(String.IsNullOrWhiteSpace(value), "Total Unit", value)
                Invalidate()
            End Set
        End Property

        Public Sub SetData(slices As IEnumerable(Of DonutSlice))
            _slices = If(slices, Enumerable.Empty(Of DonutSlice)()).ToList()
            Invalidate()
        End Sub

        Protected Overrides Sub OnPaint(e As PaintEventArgs)
            Dim g As Graphics = e.Graphics
            g.SmoothingMode = SmoothingMode.AntiAlias
            g.PixelOffsetMode = PixelOffsetMode.HighQuality
            g.CompositingQuality = CompositingQuality.HighQuality
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit

            Dim total As Integer = _slices.Sum(Function(s) s.Count)
            Dim size As Integer = Math.Max(96, Math.Min(Height - 36, CInt(Width * 0.46R)))
            Dim outerR As Single = size / 2.0F
            Dim cx As Single = 12.0F + outerR
            Dim cy As Single = Height / 2.0F

            Dim outerRect As New RectangleF(cx - outerR, cy - outerR, outerR * 2.0F, outerR * 2.0F)
            Dim innerR As Single = outerR * 0.58F
            Dim innerRect As New RectangleF(cx - innerR, cy - innerR, innerR * 2.0F, innerR * 2.0F)

            Dim nonZeroSlices As List(Of DonutSlice) = _slices.Where(Function(s) s.Count > 0).ToList()

            If total <= 0 OrElse nonZeroSlices.Count = 0 Then
                Using emptyBrush As New SolidBrush(BentoTheme.SparklineBaseline)
                    g.FillEllipse(emptyBrush, outerRect)
                End Using
            Else
                Dim startAngle As Single = -90.0F
                Dim boundaryAngles As New List(Of Single)()

                For Each slice As DonutSlice In nonZeroSlices
                    Dim sweep As Single = CSng(slice.Count) / CSng(total) * 360.0F
                    Using sliceBrush As New SolidBrush(slice.SliceColor)
                        g.FillPie(sliceBrush, outerRect, startAngle, sweep)
                    End Using
                    boundaryAngles.Add(startAngle)
                    startAngle += sweep
                Next

                If nonZeroSlices.Count > 1 Then
                    Using sepPen As New Pen(_holeColor, 2.5F) With {
                        .StartCap = LineCap.Flat,
                        .EndCap = LineCap.Flat
                    }
                        For Each angleDeg As Single In boundaryAngles
                            Dim rad As Double = angleDeg * Math.PI / 180.0R
                            Dim edgeX As Single = cx + CSng(Math.Cos(rad)) * (outerR + 1.0F)
                            Dim edgeY As Single = cy + CSng(Math.Sin(rad)) * (outerR + 1.0F)
                            g.DrawLine(sepPen, cx, cy, edgeX, edgeY)
                        Next
                    End Using
                End If
            End If

            ' Seamless concentric inner cutout matching #EAF0E2 card surface
            Using holeBrush As New SolidBrush(_holeColor)
                g.FillEllipse(holeBrush, innerRect)
            End Using

            Using sf As New StringFormat() With {
                .Alignment = StringAlignment.Center,
                .LineAlignment = StringAlignment.Center,
                .FormatFlags = StringFormatFlags.NoWrap
            }
                Dim countRect As New RectangleF(innerRect.X, innerRect.Y + innerRect.Height * 0.16F, innerRect.Width, innerRect.Height * 0.44F)
                Dim subRect As New RectangleF(innerRect.X, innerRect.Y + innerRect.Height * 0.56F, innerRect.Width, innerRect.Height * 0.26F)

                Using countFont As Font = BentoTheme.FontSemiBold(15.5F)
                    Using countBrush As New SolidBrush(BentoTheme.TextPrimary)
                        g.DrawString(total.ToString(), countFont, countBrush, countRect, sf)
                    End Using
                End Using

                Using subFont As Font = BentoTheme.FontRegular(8.0F)
                    Using subBrush As New SolidBrush(BentoTheme.TextSecondary)
                        g.DrawString(_centerSubtitle, subFont, subBrush, subRect, sf)
                    End Using
                End Using
            End Using

            ' Right-side Legend cleanly aligned
            Dim legendX As Integer = CInt(Math.Ceiling(cx + outerR + 22.0F))
            Dim legendW As Integer = Math.Max(60, Width - legendX - 4)
            Dim rowHeight As Integer = 30
            Dim rowY As Integer = Math.Max(8, (Height - (_slices.Count * rowHeight)) \ 2)

            For Each slice As DonutSlice In _slices
                Using dotBrush As New SolidBrush(slice.SliceColor)
                    g.FillEllipse(dotBrush, legendX, rowY + 9, 10, 10)
                End Using

                Dim pct As Integer = If(total > 0, CInt(Math.Round((slice.Count * 100.0R) / total)), 0)
                Dim statText As String = $"{slice.Count} ({pct}%)"
                Dim statW As Integer = TextRenderer.MeasureText(statText, BentoTheme.FontRegular(8.5F), New Size(200, 30), TextFormatFlags.NoPrefix).Width + 6
                Dim nameW As Integer = Math.Max(30, legendW - 18 - statW)

                TextRenderer.DrawText(
                    g,
                    slice.Label,
                    BentoTheme.FontSemiBold(8.5F),
                    New Rectangle(legendX + 16, rowY, nameW, rowHeight),
                    BentoTheme.TextPrimary,
                    TextFormatFlags.Left Or TextFormatFlags.VerticalCenter Or TextFormatFlags.EndEllipsis Or TextFormatFlags.NoPrefix
                )
                TextRenderer.DrawText(
                    g,
                    statText,
                    BentoTheme.FontRegular(8.5F),
                    New Rectangle(legendX + 16 + nameW, rowY, statW, rowHeight),
                    BentoTheme.TextSecondary,
                    TextFormatFlags.Right Or TextFormatFlags.VerticalCenter Or TextFormatFlags.NoPrefix
                )
                rowY += rowHeight
            Next
        End Sub
    End Class

    ''' <summary>
    ''' Applies clean Soft Sage &amp; Forest Green Bento table styling to DataGridViews.
    ''' </summary>
    Public NotInheritable Class BentoGridHelper
        Private Sub New()
        End Sub

        Public Shared Sub ApplyStyle(dgv As DataGridView)
            If dgv Is Nothing Then Return

            dgv.BackgroundColor = BentoTheme.ElevatedSurface
            dgv.BorderStyle = BorderStyle.None
            dgv.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal
            dgv.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None
            dgv.GridColor = BentoTheme.CardSurface
            dgv.RowHeadersVisible = False
            dgv.EnableHeadersVisualStyles = False
            dgv.AllowUserToAddRows = False
            dgv.AllowUserToDeleteRows = False
            dgv.AllowUserToResizeRows = False
            dgv.ReadOnly = True
            dgv.MultiSelect = False
            dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect
            dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill

            dgv.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing
            dgv.ColumnHeadersHeight = 38
            dgv.RowTemplate.Height = 36

            dgv.ColumnHeadersDefaultCellStyle = New DataGridViewCellStyle With {
                .BackColor = BentoTheme.GridHeaderBg,
                .ForeColor = BentoTheme.GridHeaderText,
                .Font = BentoTheme.FontSemiBold(8.5F),
                .Alignment = DataGridViewContentAlignment.MiddleLeft,
                .Padding = New Padding(5, 0, 5, 0),
                .SelectionBackColor = BentoTheme.GridHeaderBg,
                .SelectionForeColor = BentoTheme.GridHeaderText
            }

            dgv.DefaultCellStyle = New DataGridViewCellStyle With {
                .BackColor = BentoTheme.ElevatedSurface,
                .ForeColor = BentoTheme.TextPrimary,
                .Font = BentoTheme.FontRegular(9.0F),
                .SelectionBackColor = BentoTheme.GridSelectionBg,
                .SelectionForeColor = BentoTheme.TextPrimary,
                .Padding = New Padding(5, 0, 5, 0)
            }

            dgv.AlternatingRowsDefaultCellStyle = New DataGridViewCellStyle With {
                .BackColor = ColorTranslator.FromHtml("#FAFDF7"),
                .ForeColor = BentoTheme.TextPrimary,
                .SelectionBackColor = BentoTheme.GridSelectionBg,
                .SelectionForeColor = BentoTheme.TextPrimary
            }
        End Sub

        Public Shared Sub FormatStatusCell(
            dgv As DataGridView,
            e As DataGridViewCellFormattingEventArgs,
            ParamArray targetColumnNames() As String
        )
            If e.RowIndex < 0 OrElse e.ColumnIndex < 0 OrElse e.Value Is Nothing Then Return
            Dim colName As String = dgv.Columns(e.ColumnIndex).Name
            If targetColumnNames Is Nothing OrElse Not targetColumnNames.Contains(colName, StringComparer.OrdinalIgnoreCase) Then
                Return
            End If

            Dim textVal As String = e.Value.ToString()
            Dim bg As Color
            Dim border As Color
            Dim fg As Color
            BentoTheme.GetStatusColors(textVal, bg, border, fg)

            e.CellStyle.BackColor = bg
            e.CellStyle.ForeColor = fg
            e.CellStyle.SelectionBackColor = bg
            e.CellStyle.SelectionForeColor = fg
            e.CellStyle.Font = BentoTheme.FontSemiBold(8.0F)
        End Sub
    End Class
End Namespace
