Option Strict On
Option Explicit On

Imports SusuLarisWMS.Config
Imports Microsoft.Data.SqlClient

Namespace DataAccess
    ''' <summary>
    ''' Shared ADO.NET helper for null-safe reading, parameterized commands, and transaction pass-through.
    ''' </summary>
    Public NotInheritable Class SqlHelper
        Private Sub New()
        End Sub

        Public Shared Function ExecuteWithConnection(Of T)(
            tx As SqlTransaction,
            work As Func(Of SqlConnection, SqlTransaction, T)
        ) As T
            If work Is Nothing Then
                Throw New ArgumentNullException(NameOf(work))
            End If

            If tx IsNot Nothing Then
                If tx.Connection Is Nothing Then
                    Throw New InvalidOperationException("The provided SqlTransaction has no active SqlConnection.")
                End If
                Return work(tx.Connection, tx)
            End If

            Using conn As SqlConnection = DatabaseConfig.CreateConnection()
                conn.Open()
                Return work(conn, Nothing)
            End Using
        End Function

        Public Shared Function CreateCommand(
            sql As String,
            conn As SqlConnection,
            Optional tx As SqlTransaction = Nothing
        ) As SqlCommand
            Dim cmd As New SqlCommand(sql, conn)
            If tx IsNot Nothing Then
                cmd.Transaction = tx
            End If
            Return cmd
        End Function

        Public Shared Function ToDbValue(value As Object) As Object
            If value Is Nothing Then
                Return DBNull.Value
            End If
            Return value
        End Function

        Public Shared Function ToDbString(value As String, Optional treatEmptyAsNull As Boolean = False) As Object
            If value Is Nothing Then
                Return DBNull.Value
            End If
            If treatEmptyAsNull AndAlso String.IsNullOrWhiteSpace(value) Then
                Return DBNull.Value
            End If
            Return value
        End Function

        Public Shared Function GetInt32(reader As SqlDataReader, columnName As String) As Integer
            Dim ordinal As Integer = reader.GetOrdinal(columnName)
            If reader.IsDBNull(ordinal) Then
                Return 0
            End If
            Return reader.GetInt32(ordinal)
        End Function

        Public Shared Function GetNullableInt32(reader As SqlDataReader, columnName As String) As Integer?
            Dim ordinal As Integer = reader.GetOrdinal(columnName)
            If reader.IsDBNull(ordinal) Then
                Return Nothing
            End If
            Return reader.GetInt32(ordinal)
        End Function

        Public Shared Function GetDecimal(reader As SqlDataReader, columnName As String) As Decimal
            Dim ordinal As Integer = reader.GetOrdinal(columnName)
            If reader.IsDBNull(ordinal) Then
                Return 0D
            End If
            Return reader.GetDecimal(ordinal)
        End Function

        Public Shared Function GetBoolean(reader As SqlDataReader, columnName As String) As Boolean
            Dim ordinal As Integer = reader.GetOrdinal(columnName)
            If reader.IsDBNull(ordinal) Then
                Return False
            End If
            Return reader.GetBoolean(ordinal)
        End Function

        Public Shared Function GetDateTime(reader As SqlDataReader, columnName As String) As DateTime
            Dim ordinal As Integer = reader.GetOrdinal(columnName)
            If reader.IsDBNull(ordinal) Then
                Return DateTime.MinValue
            End If
            Return reader.GetDateTime(ordinal)
        End Function

        Public Shared Function GetNullableDateTime(reader As SqlDataReader, columnName As String) As DateTime?
            Dim ordinal As Integer = reader.GetOrdinal(columnName)
            If reader.IsDBNull(ordinal) Then
                Return Nothing
            End If
            Return reader.GetDateTime(ordinal)
        End Function

        Public Shared Function GetString(reader As SqlDataReader, columnName As String) As String
            Dim ordinal As Integer = reader.GetOrdinal(columnName)
            If reader.IsDBNull(ordinal) Then
                Return String.Empty
            End If
            Return reader.GetString(ordinal)
        End Function
    End Class
End Namespace

