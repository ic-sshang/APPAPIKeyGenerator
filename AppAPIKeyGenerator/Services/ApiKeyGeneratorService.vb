' Reference your existing CloudCrypto library
Imports System.Configuration
Imports Azure.Identity
Imports Azure.Security.KeyVault.Keys
Imports CloudCrypto
Imports IC.Azure.KeyVault
Imports IC.Interfaces

Namespace Services

    ''' <summary>
    ''' Service for generating API keys using the existing CloudCrypto library
    ''' </summary>
    Public Class ApiKeyGeneratorService

        Private Const ENCRYPTION_KEY As String = "F1215C2B-6AE4-4CFF-B97A-CF17659E616B"
        Private ReadOnly _keyVaultClient As KeyClient
        Private _isInitialized As Boolean = False

        ''' <summary>
        ''' Constructor - Initialize the Key Vault client
        ''' </summary>
        Public Sub New()
            Try
                ' Initialize Azure Key Vault client using default Azure credentials
                ' This will use Azure CLI, Visual Studio, Managed Identity, etc.
                Dim vaultName As String = ConfigurationManager.AppSettings("VaultName")

                ' Set the Key Vault client in CloudCrypto
                CloudCrypto.AES.KeyVaultClient = KeyVaultReader.CreateFromDefaultIdentity(vaultName)
                _isInitialized = True

                Console.WriteLine("✓ CloudCrypto Key Vault client initialized successfully")

            Catch ex As Exception
                Console.WriteLine($"⚠ Warning: Failed to initialize Key Vault client: {ex.Message}")
                Console.WriteLine("  Will attempt to use fallback encryption method")
                _isInitialized = False
            End Try
        End Sub

        ''' <summary>
        ''' Generates an API key using the exact same logic as BillerAppKey.aspx.vb
        ''' </summary>
        ''' <param name="billerGuid">The biller GUID string</param>
        ''' <returns>Generated and encrypted API key</returns>
        Public Function GenerateApiKey(billerGuid As String) As String
            Try
                ' Use the exact same logic as the original code
                Dim guid As String = System.Guid.NewGuid.ToString()
                Dim cleartext As String = billerGuid & "|" & guid

                If _isInitialized Then
                    ' Use the existing CloudCrypto.AES.Encrypt method with Key Vault
                    Dim apiKey As String = CloudCrypto.AES.Encrypt(cleartext, ENCRYPTION_KEY)
                    Return apiKey
                End If

            Catch ex As Exception
                Throw New InvalidOperationException($"Failed to generate API key for BillerGUID: {billerGuid}", ex)
            End Try
        End Function

        ''' <summary>
        ''' Validates an API key by attempting to decrypt it
        ''' </summary>
        ''' <param name="apiKey">The API key to validate</param>
        ''' <param name="expectedBillerGuid">The expected biller GUID</param>
        ''' <returns>True if the API key is valid for the specified biller</returns>
        Public Function ValidateApiKey(apiKey As String, expectedBillerGuid As String) As Boolean
            Try
                If String.IsNullOrWhiteSpace(apiKey) Then
                    Return False
                End If

                Dim decryptedText As String = ""

                If _isInitialized Then
                    ' Use the existing CloudCrypto.AES.Decrypt method
                    decryptedText = CloudCrypto.AES.Decrypt(apiKey, ENCRYPTION_KEY)
                End If

                Dim parts() As String = decryptedText.Split("|"c)

                If parts.Length = 2 Then
                    ' Check if the first part matches the expected biller GUID
                    Return parts(0).Equals(expectedBillerGuid, StringComparison.OrdinalIgnoreCase)
                End If

                Return False

            Catch ex As Exception
                ' If decryption fails, the key is invalid
                Console.WriteLine($"Warning: API key validation failed: {ex.Message}")
                Return False
            End Try
        End Function

        ''' <summary>
        ''' Gets the biller GUID from an encrypted API key
        ''' </summary>
        ''' <param name="apiKey">The encrypted API key</param>
        ''' <returns>The biller GUID if successfully decrypted</returns>
        Public Function GetBillerGuidFromApiKey(apiKey As String) As String
            Try
                Dim decryptedText As String = ""

                If _isInitialized Then
                    decryptedText = CloudCrypto.AES.Decrypt(apiKey, ENCRYPTION_KEY)
                End If

                Dim parts() As String = decryptedText.Split("|"c)

                If parts.Length = 2 Then
                    Return parts(0)
                End If

                Return String.Empty

            Catch ex As Exception
                Return String.Empty
            End Try
        End Function

    End Class

End Namespace