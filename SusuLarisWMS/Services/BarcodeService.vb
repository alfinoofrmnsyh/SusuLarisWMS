Option Strict On
Option Explicit On

Imports System.Drawing
Imports System.Drawing.Imaging
Imports ZXing
Imports ZXing.Common
Imports ZXing.Windows.Compatibility

Namespace Services
    ''' <summary>
    ''' Generates Code-128 barcode bitmaps for retail batch labels using ZXing.Net.
    ''' </summary>
    Public Class BarcodeService
        Public Function GenerateCode128Bitmap(
            batchCode As String,
            Optional width As Integer = 440,
            Optional height As Integer = 130,
            Optional includeText As Boolean = True
        ) As Bitmap
            Dim cleanCode As String = If(batchCode, String.Empty).Trim()
            If String.IsNullOrWhiteSpace(cleanCode) Then
                Throw New ArgumentException("Kode barcode/batch tidak boleh kosong.", NameOf(batchCode))
            End If

            Dim writer As New BarcodeWriter() With {
                .Format = BarcodeFormat.CODE_128,
                .Options = New EncodingOptions With {
                    .Width = width,
                    .Height = height,
                    .Margin = 10,
                    .PureBarcode = Not includeText
                }
            }

            Return writer.Write(cleanCode)
        End Function

        Public Sub SaveBarcodeAsPng(barcodeBitmap As Bitmap, filePath As String)
            If barcodeBitmap Is Nothing Then
                Throw New ArgumentNullException(NameOf(barcodeBitmap))
            End If
            If String.IsNullOrWhiteSpace(filePath) Then
                Throw New ArgumentException("Path file tujuan wajib diisi.", NameOf(filePath))
            End If

            barcodeBitmap.Save(filePath, ImageFormat.Png)
        End Sub
    End Class
End Namespace
