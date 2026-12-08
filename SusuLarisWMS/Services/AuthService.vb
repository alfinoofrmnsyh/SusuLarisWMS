Option Strict On
Option Explicit On

Imports System.Security.Cryptography
Imports System.Text
Imports SusuLarisWMS.Config
Imports SusuLarisWMS.DataAccess
Imports SusuLarisWMS.Models

Namespace Services
    Public Class AuthResult
        Public Property Success As Boolean
        Public Property Message As String = String.Empty
        Public Property User As UserModel
    End Class

    ''' <summary>
    ''' Handles SHA-256 credential verification, session initialization, and login/logout audit logging.
    ''' </summary>
    Public Class AuthService
        Private ReadOnly _userRepo As UserRepository
        Private ReadOnly _auditRepo As AuditTrailRepository

        Public Sub New()
            _userRepo = New UserRepository()
            _auditRepo = New AuditTrailRepository()
        End Sub

        Public Function Login(username As String, password As String) As AuthResult
            Dim cleanUsername As String = If(username, String.Empty).Trim()
            Dim rawPassword As String = If(password, String.Empty)

            If String.IsNullOrWhiteSpace(cleanUsername) OrElse String.IsNullOrEmpty(rawPassword) Then
                Return New AuthResult With {
                    .Success = False,
                    .Message = "Username and password are required."
                }
            End If

            Dim user As UserModel = _userRepo.GetByUsername(cleanUsername)
            If user Is Nothing Then
                Return New AuthResult With {
                    .Success = False,
                    .Message = "Invalid username or password."
                }
            End If

            If Not user.IsActive Then
                Return New AuthResult With {
                    .Success = False,
                    .Message = "User account is inactive. Please contact an administrator."
                }
            End If

            Dim inputHash As String = ComputeSha256Hex(rawPassword)
            If Not String.Equals(inputHash, user.PasswordHash, StringComparison.OrdinalIgnoreCase) Then
                Return New AuthResult With {
                    .Success = False,
                    .Message = "Invalid username or password."
                }
            End If

            AppSession.StartSession(user)

            _auditRepo.InsertAudit(New AuditTrailModel With {
                .TableName = "ms_users",
                .RecordId = user.UserId.ToString(),
                .ActionType = "USER_LOGIN",
                .OldValue = String.Empty,
                .NewValue = $"Authenticated user '{user.Username}' with role '{user.Role}'",
                .UserId = user.UserId,
                .WorkstationName = AppSession.WorkstationName,
                .CreatedAt = DateTime.Now
            })

            Return New AuthResult With {
                .Success = True,
                .Message = $"Welcome, {user.FullName}.",
                .User = user
            }
        End Function

        Public Sub Logout()
            If AppSession.IsAuthenticated Then
                Dim userId As Integer = AppSession.CurrentUserId
                Dim username As String = AppSession.CurrentUsername
                AppSession.ClearSession()

                _auditRepo.InsertAudit(New AuditTrailModel With {
                    .TableName = "ms_users",
                    .RecordId = userId.ToString(),
                    .ActionType = "USER_LOGOUT",
                    .OldValue = $"Active session for '{username}'",
                    .NewValue = "Session closed",
                    .UserId = userId,
                    .WorkstationName = Environment.MachineName,
                    .CreatedAt = DateTime.Now
                })
            Else
                AppSession.ClearSession()
            End If
        End Sub

        Public Shared Function ComputeSha256Hex(input As String) As String
            Dim bytes As Byte() = Encoding.UTF8.GetBytes(If(input, String.Empty))
            Dim hashBytes As Byte() = SHA256.HashData(bytes)
            Return Convert.ToHexString(hashBytes).ToLowerInvariant()
        End Function
    End Class
End Namespace

