Option Strict On
Option Explicit On

Imports System.IO
Imports System.Text.Json
Imports Microsoft.Data.SqlClient

Namespace Config
    ''' <summary>
    ''' Central SQL Server connection configuration for SusuLarisWMS (db_minimarket_fefo).
    ''' Reads external appsettings.json from application base directory so client PCs can configure SQL Server without recompiling.
    ''' </summary>
    Public NotInheritable Class DatabaseConfig
        Private Sub New()
        End Sub

        Public Const DefaultConnectionString As String =
            "Server=localhost;Database=db_minimarket_fefo;Trusted_Connection=True;TrustServerCertificate=True;"

        Public Shared ReadOnly Property ConfigFilePath As String
            Get
                Return Path.Combine(AppContext.BaseDirectory, "appsettings.json")
            End Get
        End Property

        Public Shared ReadOnly Property ConnectionString As String
            Get
                Dim envOverride As String = Environment.GetEnvironmentVariable("SUSULARISWMS_CONNECTION_STRING")
                If Not String.IsNullOrWhiteSpace(envOverride) Then
                    Return envOverride.Trim()
                End If

                Dim fileConn As String = TryBuildFromAppSettings(ConfigFilePath)
                If Not String.IsNullOrWhiteSpace(fileConn) Then
                    Return fileConn
                End If

                Return DefaultConnectionString
            End Get
        End Property

        Private Shared Function TryBuildFromAppSettings(filePath As String) As String
            Try
                If Not File.Exists(filePath) Then Return String.Empty
                Dim rawJson As String = File.ReadAllText(filePath)
                If String.IsNullOrWhiteSpace(rawJson) Then Return String.Empty

                Using doc As JsonDocument = JsonDocument.Parse(rawJson)
                    Dim dbElem As JsonElement
                    If Not doc.RootElement.TryGetProperty("Database", dbElem) Then
                        Return String.Empty
                    End If

                    Dim overrideStr As String = GetJsonString(dbElem, "ConnectionStringOverride")
                    If Not String.IsNullOrWhiteSpace(overrideStr) Then
                        Return overrideStr.Trim()
                    End If

                    Dim server As String = GetJsonString(dbElem, "Server")
                    If String.IsNullOrWhiteSpace(server) Then server = "localhost"

                    Dim dbName As String = GetJsonString(dbElem, "DatabaseName")
                    If String.IsNullOrWhiteSpace(dbName) Then dbName = "db_minimarket_fefo"

                    Dim useWinAuth As Boolean = GetJsonBool(dbElem, "UseWindowsAuth", True)
                    Dim timeoutSec As Integer = Math.Max(5, GetJsonInt(dbElem, "ConnectionTimeoutSeconds", 15))

                    Dim builder As New SqlConnectionStringBuilder() With {
                        .DataSource = server.Trim(),
                        .InitialCatalog = dbName.Trim(),
                        .IntegratedSecurity = useWinAuth,
                        .TrustServerCertificate = True,
                        .ConnectTimeout = timeoutSec
                    }

                    If Not useWinAuth Then
                        builder.UserID = GetJsonString(dbElem, "Username")
                        builder.Password = GetJsonString(dbElem, "Password")
                    End If

                    Return builder.ConnectionString
                End Using
            Catch
                Return String.Empty
            End Try
        End Function

        Private Shared Function GetJsonString(parent As JsonElement, propName As String) As String
            Dim el As JsonElement
            If parent.TryGetProperty(propName, el) AndAlso el.ValueKind = JsonValueKind.String Then
                Return If(el.GetString(), String.Empty)
            End If
            Return String.Empty
        End Function

        Private Shared Function GetJsonBool(parent As JsonElement, propName As String, fallback As Boolean) As Boolean
            Dim el As JsonElement
            If parent.TryGetProperty(propName, el) Then
                If el.ValueKind = JsonValueKind.True Then Return True
                If el.ValueKind = JsonValueKind.False Then Return False
            End If
            Return fallback
        End Function

        Private Shared Function GetJsonInt(parent As JsonElement, propName As String, fallback As Integer) As Integer
            Dim el As JsonElement
            Dim v As Integer
            If parent.TryGetProperty(propName, el) AndAlso el.ValueKind = JsonValueKind.Number AndAlso el.TryGetInt32(v) Then
                Return v
            End If
            Return fallback
        End Function

        ''' <summary>
        ''' Creates a new unopened SqlConnection configured for db_minimarket_fefo.
        ''' </summary>
        Public Shared Function CreateConnection() As SqlConnection
            Return New SqlConnection(ConnectionString)
        End Function
    End Class
End Namespace
