Option Strict On
Option Explicit On

Imports SusuLarisWMS.Models

Namespace Config
    ''' <summary>
    ''' Holds the active authenticated user session, RBAC role checks, and workstation metadata.
    ''' </summary>
    Public NotInheritable Class AppSession
        Private Sub New()
        End Sub

        Public Shared Property CurrentUser As UserModel
        Public Shared Property LoginTime As DateTime?

        Public Shared ReadOnly Property IsAuthenticated As Boolean
            Get
                Return CurrentUser IsNot Nothing AndAlso CurrentUser.UserId > 0 AndAlso CurrentUser.IsActive
            End Get
        End Property

        Public Shared ReadOnly Property CurrentUserId As Integer
            Get
                If CurrentUser Is Nothing Then Return 0
                Return CurrentUser.UserId
            End Get
        End Property

        Public Shared ReadOnly Property CurrentUsername As String
            Get
                If CurrentUser Is Nothing Then Return String.Empty
                Return CurrentUser.Username
            End Get
        End Property

        Public Shared ReadOnly Property CurrentFullName As String
            Get
                If CurrentUser Is Nothing Then Return String.Empty
                Return CurrentUser.FullName
            End Get
        End Property

        Public Shared ReadOnly Property CurrentRole As String
            Get
                If CurrentUser Is Nothing Then Return String.Empty
                Return CurrentUser.Role
            End Get
        End Property

        Public Shared ReadOnly Property WorkstationName As String
            Get
                Return Environment.MachineName
            End Get
        End Property

        Public Shared Sub StartSession(user As UserModel)
            If user Is Nothing Then
                Throw New ArgumentNullException(NameOf(user))
            End If
            CurrentUser = user
            LoginTime = DateTime.Now
        End Sub

        Public Shared Sub ClearSession()
            CurrentUser = Nothing
            LoginTime = Nothing
        End Sub

        Public Shared Function HasRole(ParamArray allowedRoles() As String) As Boolean
            If Not IsAuthenticated OrElse allowedRoles Is Nothing Then
                Return False
            End If

            For Each roleName As String In allowedRoles
                If String.Equals(CurrentUser.Role, roleName, StringComparison.OrdinalIgnoreCase) Then
                    Return True
                End If
            Next

            Return False
        End Function

        Public Shared Function IsAdmin() As Boolean
            Return HasRole("ADMIN")
        End Function

        Public Shared Function IsWarehouseStaff() As Boolean
            Return HasRole("WAREHOUSE_STAFF")
        End Function

        Public Shared Function IsCashier() As Boolean
            Return HasRole("CASHIER")
        End Function

        Public Shared Function CanAccessWarehouse() As Boolean
            Return HasRole("ADMIN", "WAREHOUSE_STAFF")
        End Function

        Public Shared Function CanAccessPos() As Boolean
            Return HasRole("ADMIN", "CASHIER")
        End Function
    End Class
End Namespace
