Imports System.IO
Imports OfficeOpenXml

Module Program
    Sub Main()
        Try
            ' Set EPPlus license for non-commercial use (EPPlus 8+)
            ExcelPackage.License.SetNonCommercialPersonal("Lily Shang")

            Console.WriteLine("Biller API Key Generator")
            Console.WriteLine("======================")
            Console.WriteLine()

            ' Get Excel file path from user
            'Console.Write("Enter the path to the Excel file containing biller data: ")
            Dim excelPath As String = "C:\Users\LilyShang\Downloads\Biller74.xlsx"

            If Not File.Exists(excelPath) Then
                Console.WriteLine("Error: Excel file not found!")
                Console.ReadKey()
                Return
            End If

            ' Ask for application name prefix
            'Console.Write("Enter application name prefix (default: 'Generated Key'): ")
            Dim appNamePrefix As String = "systemAPIkey"

            ' Ask if user wants to overwrite existing keys
            'Console.Write("Overwrite existing API keys? (y/N): ")
            'Dim overwriteResponse As String = Console.ReadLine().ToLower()
            Dim overwriteExisting As Boolean = True

            ' Ask if user wants to write API keys back to Excel
            'Console.Write("Write generated API keys back to Excel file? (Y/n): ")
            'Dim writeToExcelResponse As String = Console.ReadLine().ToLower()
            Dim writeToExcel As Boolean = True

            Dim outputPath As String = Nothing
            'If writeToExcel Then
            '    Console.Write("Enter output Excel file path (leave empty for auto-generated name): ")
            '    outputPath = Console.ReadLine().Trim(""""c)
            '    If String.IsNullOrWhiteSpace(outputPath) Then
            '        outputPath = Nothing ' Will use auto-generated name
            '    End If
            'End If

            Console.WriteLine()
            Console.WriteLine("Starting processing...")
            Console.WriteLine()

            ' Process the Excel file
            Dim processor As New BillerApiKeyProcessor()
            processor.ProcessExcelFile(excelPath, appNamePrefix, overwriteExisting, writeToExcel, outputPath)
            'processor.CheckBillerGUID(excelPath)

            Console.WriteLine()
            Console.WriteLine("Processing completed. Press any key to exit...")
            Console.ReadKey()

        Catch ex As Exception
            Console.WriteLine($"Fatal Error: {ex.Message}")
            Console.WriteLine("Stack Trace:")
            Console.WriteLine(ex.StackTrace)
            Console.WriteLine()
            Console.WriteLine("Press any key to exit...")
            Console.ReadKey()
        End Try
    End Sub
End Module