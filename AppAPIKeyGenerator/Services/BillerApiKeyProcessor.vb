Imports AppAPIKeyGenerator.Services

''' <summary>
''' Main processor for generating and inserting API keys for billers
''' </summary>
Public Class BillerApiKeyProcessor

    Private ReadOnly excelReader As New ExcelReaderService()
    Private ReadOnly apiKeyGenerator As New ApiKeyGeneratorService()
    Private ReadOnly databaseService As New DatabaseService()


    Public Sub CheckBillerGUID(excelFilePath)
        Try
            ' Read biller data from Excel
            Dim billerData As List(Of ExcelReaderService.BillerData) = excelReader.ReadBillerData(excelFilePath)

            If billerData.Count = 0 Then
                Console.WriteLine("No valid biller data found in Excel file!")
                Return
            End If
            For i As Integer = 0 To billerData.Count - 1
                Dim biller = billerData(i)
                ' check if Biller GUID is correct comparing to DB 
                Dim billerGUIDDB As String = databaseService.GetBillerGUID(biller.BillerId)
                If billerGUIDDB <> biller.BillerGuid Then
                    Console.WriteLine($"Biller ID: {biller.BillerId} has wrong Biller GUID in excel, it should be {billerGUIDDB}")
                End If
            Next

        Catch ex As Exception
            Console.WriteLine(ex.Message)
        End Try
    End Sub


    ''' <summary>
    ''' Processes Excel file and generates API keys for all billers
    ''' </summary>
    ''' <param name="excelFilePath">Path to Excel file containing biller data</param>
    ''' <param name="appNamePrefix">Prefix for application names</param>
    ''' <param name="overwriteExisting">Whether to overwrite existing API keys</param>
    ''' <param name="writeToExcel">Whether to write API keys back to Excel file</param>
    ''' <param name="outputExcelPath">Output Excel file path (optional)</param>
    Public Sub ProcessExcelFile(excelFilePath As String, appNamePrefix As String, overwriteExisting As Boolean,
                               Optional writeToExcel As Boolean = True, Optional outputExcelPath As String = Nothing)
        Try
            ' Read biller data from Excel
            Dim billerData As List(Of ExcelReaderService.BillerData) = excelReader.ReadBillerData(excelFilePath)

            If billerData.Count = 0 Then
                Console.WriteLine("No valid biller data found in Excel file!")
                Return
            End If

            Console.WriteLine($"Processing {billerData.Count} billers...")
            Console.WriteLine($"Application name prefix: '{appNamePrefix}'")
            Console.WriteLine($"Overwrite existing keys: {overwriteExisting}")
            Console.WriteLine($"Write to Excel: {writeToExcel}")
            Console.WriteLine()

            Dim successCount As Integer = 0
            Dim skipCount As Integer = 0
            Dim errorCount As Integer = 0
            Dim updateCount As Integer = 0

            ' Process each biller and store API keys
            For i As Integer = 0 To billerData.Count - 1
                Dim biller = billerData(i)
                Try
                    Console.WriteLine($"Processing Biller {biller.BillerId} ({biller.DisplayName})...")

                    ' Test database connection first
                    Console.Write("  Testing database connection... ")
                    If Not databaseService.TestConnection(biller.BillerId) Then
                        Console.WriteLine("FAILED")
                        Console.WriteLine($"  ✗ Skipping: Database shard{biller.BillerId} not accessible")
                        errorCount += 1
                        Console.WriteLine()
                        Continue For
                    End If
                    Console.WriteLine("OK")

                    ' Prepare application name
                    Dim applicationName As String = $"{appNamePrefix}"

                    '' check if Biller GUID is correct comparing to DB 
                    Dim billerGUIDDB As String = databaseService.GetBillerGUID(biller.BillerId)
                    If billerGUIDDB <> biller.BillerGuid Then
                        Console.WriteLine($"Biller ID: {biller.BillerId} has wrong Biller GUID in excel, it should be {billerGUIDDB}")
                    End If
                    If billerGUIDDB.Length = 0 Then
                        Continue For
                    End If
                    ' Check if API key already exists
                    Console.Write("  Checking existing API keys... ")
                    Dim existingKeyId As String = databaseService.GetExistingApiKeyId(biller.BillerId, applicationName)

                    If Not String.IsNullOrEmpty(existingKeyId) Then
                        Console.WriteLine("FOUND")
                        If Not overwriteExisting Then
                            Console.WriteLine($"  ⚠ Skipping: API key already exists (ID: {existingKeyId})")
                            skipCount += 1
                            Console.WriteLine()
                            Continue For
                        Else
                            Console.WriteLine($"  📝 Will update existing key (ID: {existingKeyId})")
                        End If
                    Else
                        Console.WriteLine("NOT FOUND")
                    End If

                    ' Generate API key using existing CloudCrypto
                    Console.Write("  Generating API key... ")
                    Dim apiKey As String = apiKeyGenerator.GenerateApiKey(billerGUIDDB)
                    Console.WriteLine("OK")

                    ' Validate the generated key
                    Console.Write("  Validating generated key... ")
                    If Not apiKeyGenerator.ValidateApiKey(apiKey, billerGUIDDB) Then
                        Console.WriteLine("FAILED")
                        Console.WriteLine($"  ✗ Generated API key validation failed")
                        errorCount += 1
                        Console.WriteLine()
                        Continue For
                    End If
                    Console.WriteLine("OK")

                    ' Insert or update in database
                    If String.IsNullOrEmpty(existingKeyId) Then
                        Console.Write("  Inserting into database... ")
                        databaseService.InsertApiKey(biller.BillerId, applicationName, apiKey, True)
                        Console.WriteLine("OK")
                        successCount += 1
                    Else
                        Console.Write("  Updating in database... ")
                        databaseService.UpdateApiKey(biller.BillerId, existingKeyId, applicationName, apiKey, True)
                        Console.WriteLine("OK")
                        updateCount += 1
                    End If

                    ' Store the API key in the biller data for Excel writing
                    Dim updatedBiller = biller
                    updatedBiller.ApiKey = apiKey
                    billerData(i) = updatedBiller

                    Console.WriteLine($"  ✓ Success: API key = {apiKey.Substring(0, Math.Min(30, apiKey.Length))}...")

                Catch ex As Exception
                    Console.WriteLine()
                    Console.WriteLine($"  ✗ Error processing Biller {biller.BillerId}: {ex.Message}")
                    errorCount += 1
                End Try

                Console.WriteLine()
            Next

            ' Write API keys back to Excel if requested
            If writeToExcel Then
                Try
                    Console.WriteLine("Writing API keys to Excel file...")
                    excelReader.WriteApiKeysToExcel(billerData, excelFilePath, outputExcelPath)
                    Console.WriteLine("✓ Successfully updated Excel file with API keys")
                    Console.WriteLine()
                Catch ex As Exception
                    Console.WriteLine($"✗ Failed to write API keys to Excel: {ex.Message}")
                End Try
            End If

            ' Print summary
            Console.WriteLine("========================================")
            Console.WriteLine("PROCESSING SUMMARY")
            Console.WriteLine("========================================")
            Console.WriteLine($"Total Billers Processed: {billerData.Count}")
            Console.WriteLine($"Successfully Created: {successCount}")
            Console.WriteLine($"Successfully Updated: {updateCount}")
            Console.WriteLine($"Skipped (Already Exists): {skipCount}")
            Console.WriteLine($"Errors: {errorCount}")
            Console.WriteLine($"Total Success Rate: {((successCount + updateCount) / CDbl(billerData.Count) * 100):F1}%")

        Catch ex As Exception
            Console.WriteLine($"Fatal error during processing: {ex.Message}")
            Throw
        End Try
    End Sub

End Class