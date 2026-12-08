Option Strict On
Option Explicit On

Namespace Models
    ''' <summary>
    ''' Supplier master view model including inbound shelf-life rejection metrics.
    ''' </summary>
    Public Class SupplierSummaryModel
        Public Property SupplierId As Integer
        Public Property SupplierCode As String = String.Empty
        Public Property SupplierName As String = String.Empty
        Public Property Phone As String = String.Empty
        Public Property Address As String = String.Empty
        Public Property IsActive As Boolean
        Public Property AcceptedBatches As Integer
        Public Property RejectedBatches As Integer

        Public ReadOnly Property RejectionRateDisplay As String
            Get
                Dim total As Integer = AcceptedBatches + RejectedBatches
                If total = 0 Then Return "0% (0/0)"
                Dim pct As Decimal = Math.Round((CDec(RejectedBatches) / CDec(total)) * 100D, 1)
                Return $"{pct:0.#}% ({RejectedBatches}/{total})"
            End Get
        End Property
    End Class

    ''' <summary>
    ''' Location master view model including current active batch and unit counts.
    ''' </summary>
    Public Class LocationSummaryModel
        Public Property LocationId As Integer
        Public Property LocationCode As String = String.Empty
        Public Property LocationName As String = String.Empty
        Public Property LocationType As String = String.Empty
        Public Property ActiveBatchCount As Integer
        Public Property ActiveTotalUnits As Integer
    End Class
End Namespace

