Option Strict On
Option Explicit On

Imports System.Windows.Forms
Imports ClosedXML.Excel
Imports SusuLarisWMS.Models

Namespace Services
    ''' <summary>
    ''' Exports EWS Alerts, Batch Inventory, Stock Card Ledger, Audit Trail,
    ''' and DataGridView views to formatted Excel (.xlsx) workbooks via ClosedXML.
    ''' </summary>
    Public Class ExportService
        Public Sub ExportDataGridViewToExcel(
            grid As DataGridView,
            sheetName As String,
            filePath As String,
            Optional reportTitle As String = Nothing
        )
            If grid Is Nothing Then Throw New ArgumentNullException(NameOf(grid))
            If String.IsNullOrWhiteSpace(filePath) Then Throw New ArgumentException("File path wajib diisi.", NameOf(filePath))

            Dim visibleColumns As List(Of DataGridViewColumn) =
                grid.Columns.Cast(Of DataGridViewColumn)().
                    Where(Function(c) c.Visible).
                    OrderBy(Function(c) c.DisplayIndex).
                    ToList()

            Dim headers As List(Of String) = visibleColumns.Select(Function(c) c.HeaderText).ToList()
            Dim rows As New List(Of Object())()

            For Each gridRow As DataGridViewRow In grid.Rows
                If gridRow.IsNewRow Then Continue For
                Dim values(visibleColumns.Count - 1) As Object
                For i As Integer = 0 To visibleColumns.Count - 1
                    values(i) = gridRow.Cells(visibleColumns(i).Index).Value
                Next
                rows.Add(values)
            Next

            WriteWorkbook(sheetName, reportTitle, headers, rows, filePath)
        End Sub

        Public Sub ExportEwsBatchesToExcel(
            batches As IEnumerable(Of InventoryBatchModel),
            filePath As String,
            Optional reportTitle As String = "SusuLarisKRW — Early Warning System (EWS) & Batch FEFO"
        )
            If batches Is Nothing Then Throw New ArgumentNullException(NameOf(batches))

            Dim headers As New List(Of String) From {
                "SKU", "Nama Produk", "Kategori", "Batch Number",
                "Lokasi", "Tipe Lokasi", "Tgl Produksi", "Tgl Kedaluwarsa",
                "Sisa Hari", "Qty Stok", "Satuan", "Status EWS", "Promo Kasir"
            }

            Dim rows As New List(Of Object())()
            For Each b As InventoryBatchModel In batches
                rows.Add(New Object() {
                    b.SkuCode,
                    b.ProductName,
                    b.CategoryName,
                    b.BatchNumber,
                    b.LocationCode,
                    b.LocationType,
                    b.MfgDate.Date,
                    b.ExpiryDate.Date,
                    b.DaysRemaining,
                    b.QtyOnHand,
                    b.Unit,
                    b.EwsStatus,
                    b.PromoLabel
                })
            Next

            WriteWorkbook("EWS Report", reportTitle, headers, rows, filePath)
        End Sub

        Public Sub ExportStockMovementsToExcel(
            movements As IEnumerable(Of StockMovementModel),
            filePath As String
        )
            If movements Is Nothing Then Throw New ArgumentNullException(NameOf(movements))

            Dim headers As New List(Of String) From {
                "Movement ID", "Waktu", "Tipe Mutasi", "SKU", "Produk",
                "Batch Number", "Expiry Date", "Lokasi", "Perubahan",
                "Stok Awal", "Stok Akhir", "Satuan", "No. Referensi", "Operator"
            }

            Dim rows As New List(Of Object())()
            For Each m As StockMovementModel In movements
                rows.Add(New Object() {
                    m.MovementId,
                    m.CreatedAt,
                    m.MovementType,
                    m.SkuCode,
                    m.ProductName,
                    m.BatchNumber,
                    m.ExpiryDate.Date,
                    $"{m.LocationCode} ({m.LocationType})",
                    m.QtyChange,
                    m.QtyBefore,
                    m.QtyAfter,
                    m.Unit,
                    m.RefNo,
                    m.CreatedByName
                })
            Next

            WriteWorkbook("Kartu Stok", "SusuLarisKRW — Kartu Mutasi Stok FEFO", headers, rows, filePath)
        End Sub

        Public Sub ExportAuditTrailToExcel(
            audits As IEnumerable(Of AuditTrailModel),
            filePath As String
        )
            If audits Is Nothing Then Throw New ArgumentNullException(NameOf(audits))

            Dim headers As New List(Of String) From {
                "Audit ID", "Waktu", "Action Type", "Tabel",
                "Record ID", "Old Value", "New Value", "User", "Workstation"
            }

            Dim rows As New List(Of Object())()
            For Each a As AuditTrailModel In audits
                rows.Add(New Object() {
                    a.AuditId,
                    a.CreatedAt,
                    a.ActionType,
                    a.TableName,
                    a.RecordId,
                    a.OldValue,
                    a.NewValue,
                    $"{a.FullName} ({a.Username})",
                    a.WorkstationName
                })
            Next

            WriteWorkbook("Audit Trail", "SusuLarisKRW — Immutable Audit Trail", headers, rows, filePath)
        End Sub

        Private Shared Sub WriteWorkbook(
            sheetName As String,
            reportTitle As String,
            headers As IList(Of String),
            rows As IList(Of Object()),
            filePath As String
        )
            Dim safeSheetName As String = SanitizeSheetName(sheetName)
            Dim colCount As Integer = Math.Max(1, headers.Count)

            Using workbook As New XLWorkbook()
                Dim ws As IXLWorksheet = workbook.Worksheets.Add(safeSheetName)
                Dim currentRow As Integer = 1

                If Not String.IsNullOrWhiteSpace(reportTitle) Then
                    ws.Cell(currentRow, 1).Value = reportTitle
                    Dim titleRange As IXLRange = ws.Range(currentRow, 1, currentRow, colCount)
                    titleRange.Merge()
                    titleRange.Style.Font.Bold = True
                    titleRange.Style.Font.FontSize = 13
                    titleRange.Style.Font.FontColor = XLColor.FromHtml("#1E3F12")
                    currentRow += 1

                    ws.Cell(currentRow, 1).Value = $"Generated: {DateTime.Now:yyyy-MM-dd HH:mm:ss} | Workstation: {Environment.MachineName}"
                    Dim subRange As IXLRange = ws.Range(currentRow, 1, currentRow, colCount)
                    subRange.Merge()
                    subRange.Style.Font.FontSize = 9
                    subRange.Style.Font.FontColor = XLColor.FromHtml("#5F7058")
                    currentRow += 2
                End If

                Dim headerRowIndex As Integer = currentRow
                For c As Integer = 0 To headers.Count - 1
                    ws.Cell(headerRowIndex, c + 1).Value = headers(c)
                Next

                Dim headerRange As IXLRange = ws.Range(headerRowIndex, 1, headerRowIndex, colCount)
                headerRange.Style.Font.Bold = True
                headerRange.Style.Font.FontColor = XLColor.White
                headerRange.Style.Fill.BackgroundColor = XLColor.FromHtml("#1E3F12")
                headerRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center
                headerRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin
                headerRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin
                ws.Row(headerRowIndex).Height = 24

                currentRow += 1
                For r As Integer = 0 To rows.Count - 1
                    Dim rowValues As Object() = rows(r)
                    For c As Integer = 0 To Math.Min(rowValues.Length, headers.Count) - 1
                        SetTypedCellValue(ws.Cell(currentRow, c + 1), rowValues(c))
                    Next

                    If r Mod 2 = 1 Then
                        ws.Range(currentRow, 1, currentRow, colCount).Style.Fill.BackgroundColor = XLColor.FromHtml("#F5F8F1")
                    End If
                    currentRow += 1
                Next

                If rows.Count > 0 Then
                    Dim dataRange As IXLRange = ws.Range(headerRowIndex, 1, currentRow - 1, colCount)
                    dataRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin
                    dataRange.Style.Border.InsideBorder = XLBorderStyleValues.Hair
                End If

                ws.SheetView.FreezeRows(headerRowIndex)
                ws.Columns().AdjustToContents(8.0R, 60.0R)
                workbook.SaveAs(filePath)
            End Using
        End Sub

        Private Shared Sub SetTypedCellValue(cell As IXLCell, value As Object)
            If value Is Nothing OrElse Convert.IsDBNull(value) Then
                cell.Value = Blank.Value
                Return
            End If

            If TypeOf value Is DateTime Then
                Dim dt As DateTime = DirectCast(value, DateTime)
                cell.Value = dt
                cell.Style.DateFormat.Format = If(dt.TimeOfDay = TimeSpan.Zero, "yyyy-MM-dd", "yyyy-MM-dd HH:mm:ss")
            ElseIf TypeOf value Is Decimal Then
                cell.Value = DirectCast(value, Decimal)
                cell.Style.NumberFormat.Format = "#,##0.00"
            ElseIf TypeOf value Is Double Then
                cell.Value = DirectCast(value, Double)
            ElseIf TypeOf value Is Integer Then
                cell.Value = DirectCast(value, Integer)
            ElseIf TypeOf value Is Long Then
                cell.Value = DirectCast(value, Long)
            ElseIf TypeOf value Is Boolean Then
                cell.Value = DirectCast(value, Boolean)
            Else
                cell.Value = value.ToString()
            End If
        End Sub

        Private Shared Function SanitizeSheetName(rawName As String) As String
            Dim cleaned As String = If(rawName, "Export").Trim()
            For Each badChar As Char In New Char() {"\"c, "/"c, "?"c, "*"c, "["c, "]"c, ":"c}
                cleaned = cleaned.Replace(badChar, "_"c)
            Next
            If String.IsNullOrWhiteSpace(cleaned) Then cleaned = "Export"
            If cleaned.Length > 31 Then cleaned = cleaned.Substring(0, 31)
            Return cleaned
        End Function
    End Class
End Namespace

