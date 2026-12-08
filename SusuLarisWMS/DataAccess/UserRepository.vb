Option Strict On
Option Explicit On

Imports SusuLarisWMS.Models
Imports Microsoft.Data.SqlClient

Namespace DataAccess
    ''' <summary>
    ''' Repository for ms_users authentication and operator lookup.
    ''' </summary>
    Public Class UserRepository
        Public Function GetByUsername(username As String, Optional tx As SqlTransaction = Nothing) As UserModel
            Const sql As String = "
                SELECT user_id, username, password_hash, full_name, role, is_active, created_at
                FROM ms_users
                WHERE username = @Username;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@Username", SqlDbType.NVarChar, 50).Value = username
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        If reader.Read() Then
                            Return MapUser(reader)
                        End If
                    End Using
                End Using
                Return Nothing
            End Function)
        End Function

        Public Function GetById(userId As Integer, Optional tx As SqlTransaction = Nothing) As UserModel
            Const sql As String = "
                SELECT user_id, username, password_hash, full_name, role, is_active, created_at
                FROM ms_users
                WHERE user_id = @UserId;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@UserId", SqlDbType.Int).Value = userId
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        If reader.Read() Then
                            Return MapUser(reader)
                        End If
                    End Using
                End Using
                Return Nothing
            End Function)
        End Function

        Public Function GetAllActive(Optional tx As SqlTransaction = Nothing) As List(Of UserModel)
            Const sql As String = "
                SELECT user_id, username, password_hash, full_name, role, is_active, created_at
                FROM ms_users
                WHERE is_active = 1
                ORDER BY full_name ASC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of UserModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(MapUser(reader))
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function GetAllUsers(Optional tx As SqlTransaction = Nothing) As List(Of UserModel)
            Const sql As String = "
                SELECT user_id, username, password_hash, full_name, role, is_active, created_at
                FROM ms_users
                ORDER BY user_id ASC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of UserModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(MapUser(reader))
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function

        Public Function ExistsUsername(username As String, Optional excludeUserId As Integer = 0, Optional tx As SqlTransaction = Nothing) As Boolean
            Const sql As String = "SELECT COUNT(1) FROM ms_users WHERE username = @Username AND user_id <> @ExcludeUserId;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@Username", SqlDbType.NVarChar, 50).Value = username
                    cmd.Parameters.Add("@ExcludeUserId", SqlDbType.Int).Value = excludeUserId
                    Return Convert.ToInt32(cmd.ExecuteScalar()) > 0
                End Using
            End Function)
        End Function

        Public Function InsertUser(user As UserModel, tx As SqlTransaction) As Integer
            If user Is Nothing Then Throw New ArgumentNullException(NameOf(user))
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx))

            Const sql As String = "
                INSERT INTO ms_users (username, password_hash, full_name, role, is_active)
                VALUES (@Username, @PasswordHash, @FullName, @Role, @IsActive);
                SELECT CAST(SCOPE_IDENTITY() AS INT);"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@Username", SqlDbType.NVarChar, 50).Value = user.Username
                    cmd.Parameters.Add("@PasswordHash", SqlDbType.NVarChar, 64).Value = user.PasswordHash
                    cmd.Parameters.Add("@FullName", SqlDbType.NVarChar, 100).Value = user.FullName
                    cmd.Parameters.Add("@Role", SqlDbType.NVarChar, 20).Value = user.Role
                    cmd.Parameters.Add("@IsActive", SqlDbType.Bit).Value = user.IsActive
                    Return Convert.ToInt32(cmd.ExecuteScalar())
                End Using
            End Function)
        End Function

        Public Function UpdateUser(user As UserModel, tx As SqlTransaction) As Boolean
            If user Is Nothing Then Throw New ArgumentNullException(NameOf(user))
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx))

            Const sql As String = "
                UPDATE ms_users
                SET full_name = @FullName,
                    role = @Role,
                    is_active = @IsActive
                WHERE user_id = @UserId;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@FullName", SqlDbType.NVarChar, 100).Value = user.FullName
                    cmd.Parameters.Add("@Role", SqlDbType.NVarChar, 20).Value = user.Role
                    cmd.Parameters.Add("@IsActive", SqlDbType.Bit).Value = user.IsActive
                    cmd.Parameters.Add("@UserId", SqlDbType.Int).Value = user.UserId
                    Return cmd.ExecuteNonQuery() = 1
                End Using
            End Function)
        End Function

        Public Function UpdatePasswordHash(userId As Integer, newPasswordHash As String, tx As SqlTransaction) As Boolean
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx))

            Const sql As String = "UPDATE ms_users SET password_hash = @Hash WHERE user_id = @UserId;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@Hash", SqlDbType.NVarChar, 64).Value = newPasswordHash
                    cmd.Parameters.Add("@UserId", SqlDbType.Int).Value = userId
                    Return cmd.ExecuteNonQuery() = 1
                End Using
            End Function)
        End Function

        Private Shared Function MapUser(reader As SqlDataReader) As UserModel
            Return New UserModel With {
                .UserId = SqlHelper.GetInt32(reader, "user_id"),
                .Username = SqlHelper.GetString(reader, "username"),
                .PasswordHash = SqlHelper.GetString(reader, "password_hash"),
                .FullName = SqlHelper.GetString(reader, "full_name"),
                .Role = SqlHelper.GetString(reader, "role"),
                .IsActive = SqlHelper.GetBoolean(reader, "is_active"),
                .CreatedAt = SqlHelper.GetDateTime(reader, "created_at")
            }
        End Function
    End Class
End Namespace

