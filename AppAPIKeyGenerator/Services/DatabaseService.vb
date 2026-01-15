Imports Microsoft.Data.SqlClient
Imports System.Configuration

Namespace Services

    ''' <summary>
    ''' Service for database operations using the shard pattern
    ''' </summary>
    Public Class DatabaseService

        ''' <summary>
        ''' Gets connection string for a specific biller database shard
        ''' </summary>
        ''' <param name="billerId">The biller ID to determine database shard</param>
        ''' <returns>Connection string for the biller's shard database</returns>
        Public Function GetConnectionString(billerId As Integer) As String
            Try
                ' Construct database name based on biller ID (shard pattern)
                Dim databaseName As String = $"shard{billerId}"

                ' Get base connection string from config
                Dim baseConnectionString As String = ConfigurationManager.ConnectionStrings("DefaultConnection").ConnectionString

                ' Replace the database name in the connection string
                Dim builder As New SqlConnectionStringBuilder(baseConnectionString)
                builder.InitialCatalog = databaseName

                Return builder.ConnectionString

            Catch ex As Exception
                Throw New InvalidOperationException($"Failed to build connection string for Biller {billerId}", ex)
            End Try
        End Function

        ''' <summary>
        ''' Inserts API key into the biller's database using the same stored procedure as the original
        ''' </summary>
        ''' <param name="billerId">The biller ID</param>
        ''' <param name="applicationName">The application name</param>
        ''' <param name="apiKey">The generated API key</param>
        ''' <param name="isActive">Whether the key is active</param>
        Public Sub InsertApiKey(billerId As Integer, applicationName As String, apiKey As String, Optional isActive As Boolean = True)
            Try
                Dim connectionString As String = GetConnectionString(billerId)

                ' Use the same SQL format as the original code
                Dim sql As String = "exec insBillerAPIKeys @BillerID=" & billerId &
                                   ", @AppName='" & SqlSafe(applicationName) &
                                   "', @APIKey='" & SqlSafe(apiKey) &
                                   "', @Active=" & Convert.ToInt16(isActive)

                Using connection As New SqlConnection(connectionString)
                    connection.Open()

                    Using command As New SqlCommand(sql, connection)
                        command.ExecuteNonQuery()
                    End Using
                End Using

                Console.WriteLine($"✓ API key inserted for Biller {billerId}")

            Catch ex As Exception
                Console.WriteLine($"✗ Failed to insert API key for Biller {billerId}: {ex.Message}")
                Throw New InvalidOperationException($"Failed to insert API key for Biller {billerId}", ex)
            End Try
        End Sub

        ''' <summary>
        ''' Updates an existing API key using the same stored procedure as the original
        ''' </summary>
        ''' <param name="billerId">The biller ID</param>
        ''' <param name="apiKeyId">The API key ID to update</param>
        ''' <param name="applicationName">The application name</param>
        ''' <param name="apiKey">The API key</param>
        ''' <param name="isActive">Whether the key is active</param>
        Public Sub UpdateApiKey(billerId As Integer, apiKeyId As String, applicationName As String, apiKey As String, isActive As Boolean)
            Try
                Dim connectionString As String = GetConnectionString(billerId)

                ' Use the same SQL format as the original code
                Dim sql As String = "exec updBillerAPIKeys @ChangeRequestorID=1, @BillerID=" & billerId &
                                   ", @BillerAPIKey='" & SqlSafe(apiKey) &
                                   "', @Active=" & Convert.ToInt16(isActive) &
                                   ", @AppName='" & SqlSafe(applicationName) & "'"

                Using connection As New SqlConnection(connectionString)
                    connection.Open()

                    Using command As New SqlCommand(sql, connection)
                        command.ExecuteNonQuery()
                    End Using
                End Using

                Console.WriteLine($"✓ API key updated for Biller {billerId}")

            Catch ex As Exception
                Console.WriteLine($"✗ Failed to update API key for Biller {billerId}: {ex.Message}")
                Throw New InvalidOperationException($"Failed to update API key for Biller {billerId}", ex)
            End Try
        End Sub

        ''' <summary>
        ''' Checks if an API key already exists for the biller with the given application name
        ''' </summary>
        ''' <param name="billerId">The biller ID</param>
        ''' <param name="applicationName">The application name</param>
        ''' <returns>API Key ID if exists, empty string if not</returns>
        Public Function GetExistingApiKeyId(billerId As Integer, applicationName As String) As String
            Try
                Dim connectionString As String = GetConnectionString(billerId)

                ' Use the same query pattern as the original selBillerAPIKeys
                Dim sql As String = "SELECT BillerAPIKeyID FROM BillerAPIKeys WHERE BillerID = " & billerId &
                                   " AND AppName = '" & SqlSafe(applicationName) & "'"

                Using connection As New SqlConnection(connectionString)
                    connection.Open()

                    Using command As New SqlCommand(sql, connection)
                        Dim result = command.ExecuteScalar()
                        Return If(result IsNot Nothing, result.ToString(), String.Empty)
                    End Using
                End Using

            Catch ex As Exception
                Console.WriteLine($"Warning: Could not check existing API keys for Biller {billerId}: {ex.Message}")
                Return String.Empty
            End Try
        End Function

        ''' <summary>
        ''' Get Biller GUID 
        ''' </summary>
        ''' <param name="billerId"></param>
        ''' <returns>BillerGuid</returns>
        Public Function GetBillerGUID(billerId As Integer) As String
            Try
                Dim connectionString As String = GetConnectionString(billerId)
                Dim sql As String = "Select BillerGUID from Billers where BillerID = " & billerId

                Using connection As New SqlConnection(connectionString)
                    connection.Open()

                    Using command As New SqlCommand(sql, connection)
                        Dim result = command.ExecuteScalar()
                        Return If(result IsNot Nothing, result.ToString(), String.Empty)
                    End Using
                End Using

            Catch ex As Exception

            End Try
        End Function

        ''' <summary>
        ''' Tests database connectivity for a biller shard
        ''' </summary>
        ''' <param name="billerId">The biller ID</param>
        ''' <returns>True if connection successful</returns>
        Public Function TestConnection(billerId As Integer) As Boolean
            Try
                Dim connectionString As String = GetConnectionString(billerId)

                Using connection As New SqlConnection(connectionString)
                    connection.Open()

                    ' Test with a simple query
                    Using command As New SqlCommand("SELECT 1", connection)
                        command.ExecuteScalar()
                    End Using

                    Return True
                End Using

            Catch ex As Exception
                Console.WriteLine($"✗ Database connection failed for shard{billerId}: {ex.Message}")
                Return False
            End Try
        End Function

        ''' <summary>
        ''' SQL-safe string formatting (same as original code pattern)
        ''' </summary>
        Private Function SqlSafe(input As String) As String
            If String.IsNullOrEmpty(input) Then
                Return String.Empty
            End If

            ' Simple SQL injection prevention
            Return input.Replace("'", "''")
        End Function

    End Class

End Namespace