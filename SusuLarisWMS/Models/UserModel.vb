Option Strict On
Option Explicit On

Namespace Models
    ''' <summary>
    ''' Represents an operator, QC inspector, or administrator in ms_users.
    ''' </summary>
    Public Class UserModel
        Public Property UserId As Integer
        Public Property Username As String = String.Empty
        Public Property PasswordHash As String = String.Empty
        Public Property FullName As String = String.Empty
        Public Property Role As String = String.Empty
        Public Property IsActive As Boolean
        Public Property CreatedAt As DateTime
    End Class
End Namespace

