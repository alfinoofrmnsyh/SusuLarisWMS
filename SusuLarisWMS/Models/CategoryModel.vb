Option Strict On
Option Explicit On

Namespace Models
    ''' <summary>
    ''' Represents a minimarket FMCG product category in ms_categories.
    ''' </summary>
    Public Class CategoryModel
        Public Property CategoryId As Integer
        Public Property CategoryCode As String = String.Empty
        Public Property CategoryName As String = String.Empty
    End Class
End Namespace

