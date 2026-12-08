Option Strict On
Option Explicit On

Namespace Models
    ''' <summary>
    ''' Represents an immutable compliance and FEFO audit record in log_audit_trail.
    ''' </summary>
    Public Class AuditTrailModel
        Public Property AuditId As Integer
        Public Property TableName As String = String.Empty
        Public Property RecordId As String = String.Empty
        Public Property ActionType As String = String.Empty
        Public Property OldValue As String = String.Empty
        Public Property NewValue As String = String.Empty
        Public Property UserId As Integer
        Public Property WorkstationName As String = String.Empty
        Public Property CreatedAt As DateTime

        ' Joined display metadata
        Public Property Username As String = String.Empty
        Public Property FullName As String = String.Empty
    End Class
End Namespace

