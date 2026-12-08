Option Strict On
Option Explicit On

Imports SusuLarisWMS.Models
Imports Microsoft.Data.SqlClient

Namespace DataAccess
    ''' <summary>
    ''' Repository for immutable log_audit_trail entries (supports both transactional and standalone writes).
    ''' </summary>
    Public Class AuditTrailRepository
        Public Function InsertAudit(audit As AuditTrailModel, Optional tx As SqlTransaction = Nothing) As Integer
            If audit Is Nothing Then Throw New ArgumentNullException(NameOf(audit))

            Const sql As String = "
                INSERT INTO log_audit_trail (
                    table_name, record_id, action_type, old_value, new_value,
                    user_id, workstation_name, created_at
                )
                VALUES (
                    @TableName, @RecordId, @ActionType, @OldValue, @NewValue,
                    @UserId, @WorkstationName, @CreatedAt
                );
                SELECT CAST(SCOPE_IDENTITY() AS INT);"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@TableName", SqlDbType.NVarChar, 50).Value = audit.TableName
                    cmd.Parameters.Add("@RecordId", SqlDbType.NVarChar, 50).Value = audit.RecordId
                    cmd.Parameters.Add("@ActionType", SqlDbType.NVarChar, 30).Value = audit.ActionType
                    cmd.Parameters.Add("@OldValue", SqlDbType.NVarChar, -1).Value = SqlHelper.ToDbString(audit.OldValue, True)
                    cmd.Parameters.Add("@NewValue", SqlDbType.NVarChar, -1).Value = SqlHelper.ToDbString(audit.NewValue, True)
                    cmd.Parameters.Add("@UserId", SqlDbType.Int).Value = audit.UserId
                    cmd.Parameters.Add("@WorkstationName", SqlDbType.NVarChar, 100).Value = audit.WorkstationName
                    cmd.Parameters.Add("@CreatedAt", SqlDbType.DateTime2).Value = audit.CreatedAt
                    Return Convert.ToInt32(cmd.ExecuteScalar())
                End Using
            End Function)
        End Function

        Public Function GetAuditLogs(
            Optional fromDate As DateTime? = Nothing,
            Optional toDate As DateTime? = Nothing,
            Optional actionType As String = Nothing,
            Optional searchKeyword As String = Nothing,
            Optional tx As SqlTransaction = Nothing
        ) As List(Of AuditTrailModel)
            Const sql As String = "
                SELECT
                    a.audit_id, a.table_name, a.record_id, a.action_type,
                    a.old_value, a.new_value, a.user_id, a.workstation_name, a.created_at,
                    u.username, u.full_name
                FROM log_audit_trail a
                INNER JOIN ms_users u ON a.user_id = u.user_id
                WHERE (@FromDate IS NULL OR a.created_at >= @FromDate)
                  AND (@ToDateExclusive IS NULL OR a.created_at < @ToDateExclusive)
                  AND (@ActionType IS NULL OR a.action_type = @ActionType)
                  AND (@Keyword IS NULL
                       OR a.table_name LIKE @KeywordPattern
                       OR a.record_id LIKE @KeywordPattern
                       OR a.action_type LIKE @KeywordPattern
                       OR ISNULL(a.old_value, '') LIKE @KeywordPattern
                       OR ISNULL(a.new_value, '') LIKE @KeywordPattern
                       OR a.workstation_name LIKE @KeywordPattern
                       OR u.username LIKE @KeywordPattern)
                ORDER BY a.created_at DESC, a.audit_id DESC;"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Dim results As New List(Of AuditTrailModel)()
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    Dim cleanAction As String = If(String.IsNullOrWhiteSpace(actionType) OrElse actionType = "ALL", Nothing, actionType.Trim())
                    Dim cleanKeyword As String = If(String.IsNullOrWhiteSpace(searchKeyword), Nothing, searchKeyword.Trim())
                    Dim pattern As String = If(cleanKeyword Is Nothing, Nothing, $"%{cleanKeyword}%")
                    Dim fromVal As DateTime? = If(fromDate.HasValue, fromDate.Value.Date, CType(Nothing, DateTime?))
                    Dim toExclVal As DateTime? = If(toDate.HasValue, toDate.Value.Date.AddDays(1), CType(Nothing, DateTime?))

                    cmd.Parameters.Add("@FromDate", SqlDbType.DateTime2).Value = If(fromVal.HasValue, CObj(fromVal.Value), DBNull.Value)
                    cmd.Parameters.Add("@ToDateExclusive", SqlDbType.DateTime2).Value = If(toExclVal.HasValue, CObj(toExclVal.Value), DBNull.Value)
                    cmd.Parameters.Add("@ActionType", SqlDbType.NVarChar, 30).Value = SqlHelper.ToDbValue(cleanAction)
                    cmd.Parameters.Add("@Keyword", SqlDbType.NVarChar, 150).Value = SqlHelper.ToDbValue(cleanKeyword)
                    cmd.Parameters.Add("@KeywordPattern", SqlDbType.NVarChar, 152).Value = SqlHelper.ToDbValue(pattern)

                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        While reader.Read()
                            results.Add(New AuditTrailModel With {
                                .AuditId = SqlHelper.GetInt32(reader, "audit_id"),
                                .TableName = SqlHelper.GetString(reader, "table_name"),
                                .RecordId = SqlHelper.GetString(reader, "record_id"),
                                .ActionType = SqlHelper.GetString(reader, "action_type"),
                                .OldValue = SqlHelper.GetString(reader, "old_value"),
                                .NewValue = SqlHelper.GetString(reader, "new_value"),
                                .UserId = SqlHelper.GetInt32(reader, "user_id"),
                                .WorkstationName = SqlHelper.GetString(reader, "workstation_name"),
                                .CreatedAt = SqlHelper.GetDateTime(reader, "created_at"),
                                .Username = SqlHelper.GetString(reader, "username"),
                                .FullName = SqlHelper.GetString(reader, "full_name")
                            })
                        End While
                    End Using
                End Using
                Return results
            End Function)
        End Function
    End Class
End Namespace

