Imports System.Data
Imports System.IO
Imports ExcelDataReader
Imports OfficeOpenXml

Namespace Services

    ''' <summary>
    ''' Service for reading biller data from Excel files
    ''' </summary>
    Public Class ExcelReaderService

        Public Structure BillerData
            Public BillerId As Integer
            Public BillerGuid As String
            Public BillerName As String
            Public CompanyName As String
            Public ApiKey As String ' Added API Key field

            Public ReadOnly Property DisplayName As String
                Get
                    Return If(Not String.IsNullOrWhiteSpace(BillerName), BillerName,
                             If(Not String.IsNullOrWhiteSpace(CompanyName), CompanyName, $"Biller {BillerId}"))
                End Get
            End Property
        End Structure

        ''' <summary>
        ''' Reads biller data from Excel file with flexible column mapping
        ''' </summary>
        ''' <param name="excelFilePath">Path to Excel file</param>
        ''' <returns>List of biller data</returns>
        Public Function ReadBillerData(excelFilePath As String) As List(Of BillerData)
            Dim billerList As New List(Of BillerData)

            Try
                ' Register encoding provider for Excel Data Reader
                System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance)

                Console.WriteLine($"Reading Excel file: {Path.GetFileName(excelFilePath)}")

                Using stream As FileStream = File.Open(excelFilePath, FileMode.Open, FileAccess.Read)
                    Using reader As IExcelDataReader = ExcelReaderFactory.CreateReader(stream)

                        Dim dataSet As DataSet = reader.AsDataSet(New ExcelDataSetConfiguration() With {
                            .ConfigureDataTable = Function(tableReader) New ExcelDataTableConfiguration() With {
                                .UseHeaderRow = True
                            }
                        })

                        If dataSet.Tables.Count > 0 Then
                            Dim dataTable As DataTable = dataSet.Tables(0)

                            Console.WriteLine($"Found {dataTable.Rows.Count} rows in Excel file")
                            Console.WriteLine("Available columns: " & String.Join(", ", dataTable.Columns.Cast(Of DataColumn).Select(Function(c) c.ColumnName)))
                            Console.WriteLine()

                            For Each row As DataRow In dataTable.Rows
                                Try
                                    Dim billerData As New BillerData()

                                    ' Flexible column mapping for different Excel formats
                                    billerData.BillerId = GetIntegerFromRow(row, {"BID"})
                                    billerData.BillerGuid = GetStringFromRow(row, {"GUID"})
                                    billerData.BillerName = GetStringFromRow(row, {"Name"})
                                    billerData.ApiKey = String.Empty ' Initialize as empty

                                    ' Validate required fields
                                    If billerData.BillerId > 0 AndAlso Not String.IsNullOrWhiteSpace(billerData.BillerGuid) Then
                                        ' Validate GUID format
                                        Dim testGuid As Guid
                                        If Guid.TryParse(billerData.BillerGuid, testGuid) Then
                                            billerList.Add(billerData)
                                            Console.WriteLine($"✓ Loaded: ID={billerData.BillerId}, GUID={billerData.BillerGuid}, Name={billerData.DisplayName}")
                                        Else
                                            Console.WriteLine($"✗ Skipped row: Invalid GUID format - {billerData.BillerGuid}")
                                        End If
                                    Else
                                        Console.WriteLine($"✗ Skipped row: Missing required data - ID={billerData.BillerId}, GUID={billerData.BillerGuid}")
                                    End If

                                Catch ex As Exception
                                    Console.WriteLine($"✗ Error processing row: {ex.Message}")
                                End Try
                            Next
                        Else
                            Throw New InvalidOperationException("No worksheets found in Excel file")
                        End If
                    End Using
                End Using

            Catch ex As Exception
                Throw New InvalidOperationException($"Failed to read Excel file: {ex.Message}", ex)
            End Try

            Console.WriteLine()
            Console.WriteLine($"Successfully loaded {billerList.Count} valid biller records")
            Return billerList
        End Function

        ''' <summary>
        ''' Writes updated biller data with API keys back to Excel file
        ''' </summary>
        ''' <param name="billerData">List of biller data with API keys</param>
        ''' <param name="originalFilePath">Original Excel file path</param>
        ''' <param name="outputFilePath">Output Excel file path (optional, defaults to appending "_with_apikeys" to original)</param>
        Public Sub WriteApiKeysToExcel(billerData As List(Of BillerData), originalFilePath As String, Optional outputFilePath As String = Nothing)
            Try

                ' Determine output file path
                If String.IsNullOrEmpty(outputFilePath) Then
                    Dim fileInfo As New FileInfo(originalFilePath)
                    outputFilePath = Path.Combine(fileInfo.DirectoryName,
                                                 Path.GetFileNameWithoutExtension(fileInfo.Name) & "_with_apikeys" & fileInfo.Extension)
                End If

                Console.WriteLine($"Writing API keys to Excel file: {Path.GetFileName(outputFilePath)}")

                ' Read the original file to preserve formatting and structure
                Using originalPackage As New ExcelPackage(New FileInfo(originalFilePath))
                    Dim worksheet = originalPackage.Workbook.Worksheets(0)

                    ' Find the APIKey column or create it
                    Dim apiKeyColumnIndex As Integer = 0
                    For col As Integer = 1 To worksheet.Dimension.Columns
                        If worksheet.Cells(1, col).Text.Trim().ToUpper() = "APIKEY" Then
                            apiKeyColumnIndex = col
                            Exit For
                        End If
                    Next

                    ' If APIKey column doesn't exist, create it
                    If apiKeyColumnIndex = 0 Then
                        apiKeyColumnIndex = worksheet.Dimension.Columns + 1
                        worksheet.Cells(1, apiKeyColumnIndex).Value = "APIKey"
                        Console.WriteLine($"Added new APIKey column at position {apiKeyColumnIndex}")
                    Else
                        Console.WriteLine($"Found existing APIKey column at position {apiKeyColumnIndex}")
                    End If

                    ' Update API keys for each biller
                    Dim updatedCount As Integer = 0
                    For row As Integer = 2 To worksheet.Dimension.Rows ' Start from row 2 (skip header)
                        Dim billerId As Integer = 0

                        ' Find BID column and get the biller ID for this row
                        For col As Integer = 1 To worksheet.Dimension.Columns
                            If worksheet.Cells(1, col).Text.Trim().ToUpper() = "BID" Then
                                Integer.TryParse(worksheet.Cells(row, col).Text, billerId)
                                Exit For
                            End If
                        Next

                        ' Find matching biller data and update API key
                        If billerId > 0 Then
                            Dim matchingBiller = billerData.FirstOrDefault(Function(b) b.BillerId = billerId)
                            If matchingBiller.BillerId > 0 AndAlso Not String.IsNullOrEmpty(matchingBiller.ApiKey) Then
                                worksheet.Cells(row, apiKeyColumnIndex).Value = matchingBiller.ApiKey
                                updatedCount += 1
                                Console.WriteLine($"✓ Updated API key for Biller {billerId}")
                            End If
                        End If
                    Next

                    ' Save the updated file
                    originalPackage.SaveAs(New FileInfo(outputFilePath))

                    Console.WriteLine()
                    Console.WriteLine($"Successfully updated {updatedCount} API keys in Excel file")
                    Console.WriteLine($"Output file: {outputFilePath}")

                End Using

            Catch ex As Exception
                Throw New InvalidOperationException($"Failed to write API keys to Excel: {ex.Message}", ex)
            End Try
        End Sub

        Private Function GetIntegerFromRow(row As DataRow, columnNames As String()) As Integer
            For Each columnName In columnNames
                If row.Table.Columns.Contains(columnName) AndAlso Not IsDBNull(row(columnName)) Then
                    Dim value As Integer
                    If Integer.TryParse(row(columnName).ToString().Trim(), value) Then
                        Return value
                    End If
                End If
            Next
            Return 0
        End Function

        Private Function GetStringFromRow(row As DataRow, columnNames As String()) As String
            For Each columnName In columnNames
                If row.Table.Columns.Contains(columnName) AndAlso Not IsDBNull(row(columnName)) Then
                    Return row(columnName).ToString().Trim()
                End If
            Next
            Return String.Empty
        End Function

    End Class

End Namespace
