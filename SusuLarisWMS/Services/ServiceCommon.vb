Option Strict On
Option Explicit On

Imports SusuLarisWMS.Config
Imports Microsoft.Data.SqlClient

Namespace Services
    Public Class ServiceResult
        Public Property Success As Boolean
        Public Property Message As String = String.Empty
    End Class

    Public Class ServiceResult(Of T)
        Inherits ServiceResult
        Public Property Data As T
    End Class

    ''' <summary>
    ''' Shared SqlTransaction execution wrapper and reference number generator for all Services.
    ''' </summary>
    Public NotInheritable Class TransactionRunner
        Private Sub New()
        End Sub

        Public Shared Function Execute(Of T)(
            work As Func(Of SqlConnection, SqlTransaction, ServiceResult(Of T))
        ) As ServiceResult(Of T)
            If work Is Nothing Then Throw New ArgumentNullException(NameOf(work))

            Using conn As SqlConnection = DatabaseConfig.CreateConnection()
                conn.Open()
                Using tx As SqlTransaction = conn.BeginTransaction(IsolationLevel.ReadCommitted)
                    Try
                        Dim result As ServiceResult(Of T) = work(conn, tx)
                        If result.Success Then
                            tx.Commit()
                        Else
                            tx.Rollback()
                        End If
                        Return result
                    Catch ex As Exception
                        Try
                            tx.Rollback()
                        Catch
                            ' Ignore secondary rollback exception
                        End Try
                        Return New ServiceResult(Of T) With {
                            .Success = False,
                            .Message = $"Transaksi gagal dan dibatalkan (Rollback): {ex.Message}"
                        }
                    End Try
                End Using
            End Using
        End Function

        Public Shared Function GenerateRefNo(prefix As String) As String
            Dim randomSuffix As Integer = Random.Shared.Next(100, 999)
            Return $"{prefix}-{DateTime.Now:yyyyMMdd-HHmmss}-{randomSuffix}"
        End Function
    End Class
End Namespace

