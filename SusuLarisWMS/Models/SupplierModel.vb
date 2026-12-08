Option Strict On
Option Explicit On

Namespace Models
    ''' <summary>
    ''' Represents an FMCG retail supplier in ms_suppliers.
    ''' </summary>
    Public Class SupplierModel
        Public Property SupplierId As Integer
        Public Property SupplierCode As String = String.Empty
        Public Property SupplierName As String = String.Empty
        Public Property Phone As String = String.Empty
        Public Property Address As String = String.Empty
        Public Property IsActive As Boolean

        Public ReadOnly Property DisplayLabel As String
            Get
                Return $"{SupplierCode} - {SupplierName}"
            End Get
        End Property
    End Class
End Namespace

