Option Strict On
Option Explicit On

Imports System.IO
Imports System.Text
Imports SusuLarisWMS.Config
Imports SusuLarisWMS.DataAccess
Imports SusuLarisWMS.Models

Namespace Services
    ''' <summary>
    ''' Provides ADMIN-only financial summary, COGS/HPP, gross profit, and CSV/Excel report export (FIN01).
    ''' </summary>
    Public Class FinancialReportService
        Private ReadOnly _repo As FinancialReportRepository

        Public Sub New()
            _repo = New FinancialReportRepository()
        End Sub

        Public Function GetFinancialReport(fromDate As DateTime, toDate As DateTime) As ServiceResult(Of FinancialReportBundle)
            If Not AppSession.IsAdmin() Then
                Return New ServiceResult(Of FinancialReportBundle) With {
                    .Success = False,
                    .Message = "Akses ditolak: Hanya ADMIN (Owner) yang dapat melihat Laporan Keuangan."
                }
            End If

            Dim cleanFrom As DateTime = fromDate.Date
            Dim cleanTo As DateTime = toDate.Date
            If cleanTo < cleanFrom Then
                Dim tmp As DateTime = cleanFrom
                cleanFrom = cleanTo
                cleanTo = tmp
            End If

            Try
                Dim bundle As New FinancialReportBundle With {
                    .Kpis = _repo.GetSummaryKpis(cleanFrom, cleanTo),
                    .PaymentChannels = _repo.GetPaymentChannelBreakdown(cleanFrom, cleanTo),
                    .DailySummary = _repo.GetDailyBreakdown(cleanFrom, cleanTo),
                    .TopProducts = _repo.GetTopProfitProducts(cleanFrom, cleanTo, 30)
                }

                Return New ServiceResult(Of FinancialReportBundle) With {
                    .Success = True,
                    .Data = bundle
                }
            Catch ex As Exception
                Return New ServiceResult(Of FinancialReportBundle) With {
                    .Success = False,
                    .Message = $"Gagal memuat laporan keuangan: {ex.Message}"
                }
            End Try
        End Function

        Public Sub ExportFinancialReportCsv(bundle As FinancialReportBundle, fromDate As DateTime, toDate As DateTime, filePath As String)
            If bundle Is Nothing Then Throw New ArgumentNullException(NameOf(bundle))
            If String.IsNullOrWhiteSpace(filePath) Then Throw New ArgumentException("Path file tidak valid.", NameOf(filePath))

            Dim sb As New StringBuilder()
            sb.AppendLine("LAPORAN KEUANGAN SUSU LARIS KARAWANG")
            sb.AppendLine($"Periode,{fromDate:yyyy-MM-dd} s/d {toDate:yyyy-MM-dd}")
            sb.AppendLine()

            sb.AppendLine("RINGKASAN KEUANGAN")
            sb.AppendLine($"Total Omzet,{bundle.Kpis.TotalRevenue:0.00}")
            sb.AppendLine($"Total Modal (HPP),{bundle.Kpis.TotalCogs:0.00}")
            sb.AppendLine($"Laba Kotor Bersih,{bundle.Kpis.TotalGrossProfit:0.00}")
            sb.AppendLine($"Total Piutang Aktif,{bundle.Kpis.TotalActiveReceivables:0.00}")
            sb.AppendLine()

            sb.AppendLine("RINCIAN METODE BAYAR")
            sb.AppendLine("Metode Bayar,Transaksi,Nominal")
            For Each ch As PaymentChannelBreakdownModel In bundle.PaymentChannels
                sb.AppendLine($"""{EscapeCsv(ch.ChannelName)}"",{ch.TransactionCount},{ch.TotalAmount:0.00}")
            Next
            sb.AppendLine()

            sb.AppendLine("RINGKASAN HARIAN")
            sb.AppendLine("Tanggal,Transaksi,Omzet,Modal (HPP),Laba Kotor")
            For Each d As DailyFinancialRowModel In bundle.DailySummary
                sb.AppendLine($"{d.SaleDate:yyyy-MM-dd},{d.TransactionCount},{d.Revenue:0.00},{d.CostOfGoods:0.00},{d.GrossProfit:0.00}")
            Next
            sb.AppendLine()

            sb.AppendLine("PRODUK PALING MENGUNTUNGKAN")
            sb.AppendLine("SKU,Nama Produk,Terjual (Pcs),Omzet,Laba Kotor")
            For Each p As TopProfitProductModel In bundle.TopProducts
                sb.AppendLine($"""{EscapeCsv(p.SkuCode)}"",""{EscapeCsv(p.ProductName)}"",{p.QtySoldPcs},{p.Revenue:0.00},{p.GrossProfit:0.00}")
            Next

            File.WriteAllText(filePath, sb.ToString(), New UTF8Encoding(True))
        End Sub

        Private Shared Function EscapeCsv(val As String) As String
            Return If(val, String.Empty).Replace("""", """""")
        End Function
    End Class
End Namespace

