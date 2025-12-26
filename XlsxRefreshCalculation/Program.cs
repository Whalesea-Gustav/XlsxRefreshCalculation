using System.CommandLine;
using Excel = Microsoft.Office.Interop.Excel;
using System.Runtime.InteropServices;

class Program
{
    static async Task<int> Main(string[] args)
    {
        // Create root command
        var rootCommand = new RootCommand("Excel Formula Recalculator - Refresh formula cache in Excel files using Microsoft.Office.Interop");
        
        // Define --input option
        var inputOption = new Option<FileInfo?>(
            name: "--input",
            description: "Specify the Excel file to process (.xlsx)")
        {
            IsRequired = true
        };
        inputOption.AddAlias("-i");  // Add short parameter alias
        
        // Define --output option (optional, for save as)
        var outputOption = new Option<FileInfo?>(
            name: "--output",
            description: "Specify output file path (optional, overwrites original file if not specified)");
        outputOption.AddAlias("-o");
        
        // Add options to root command
        rootCommand.AddOption(inputOption);
        rootCommand.AddOption(outputOption);
        
        // Set command handler
        rootCommand.SetHandler((inputFile, outputFile) =>
        {
            ProcessExcelFile(inputFile!, outputFile);
        }, inputOption, outputOption);
        
        // Execute command
        return await rootCommand.InvokeAsync(args);
    }
    
    /// <summary>
    /// Process Excel file
    /// </summary>
    static void ProcessExcelFile(FileInfo inputFile, FileInfo? outputFile)
    {
        Console.WriteLine("Excel Formula Refresh Calculation C#");
        Console.WriteLine();
        
        string inputPath = inputFile.FullName;
        
        if (!inputFile.Exists)
        {
            Console.WriteLine($"Error: File {inputPath} does not exist!");
            return;
        }
        
        Console.WriteLine($"Input file: {inputPath}");
        
        if (outputFile != null)
        {
            Console.WriteLine($"Output file: {outputFile.FullName}");
            RefreshAndSaveAs(inputPath, outputFile.FullName);
        }
        else
        {
            RefreshAndRecalculateExcel(inputPath);
        }
        
        Console.WriteLine();
        Console.WriteLine("Processing completed!");
    }
    
    /// <summary>
    /// Open file using Excel Interop, recalculate all formulas, then save
    /// </summary>
    /// <param name="filePath">Full path to Excel file</param>
    static void RefreshAndRecalculateExcel(string filePath)
    {
        Excel.Application? excelApp = null;
        Excel.Workbook? workbook = null;
        
        try
        {
            // Create Excel application instance
            excelApp = new Excel.Application();
            
            // Set Excel application properties
            excelApp.Visible = false;           // Don't show Excel window
            excelApp.DisplayAlerts = false;     // Don't show alert dialogs
            excelApp.ScreenUpdating = false;    // Disable screen updating for performance
            
            Console.WriteLine("Opening Excel file...");
            
            // Open workbook
            workbook = excelApp.Workbooks.Open(
                Filename: filePath,
                UpdateLinks: 3,                 // Update external links
                ReadOnly: false
            );
            
            Console.WriteLine($"Workbook opened, contains {workbook.Worksheets.Count} worksheet(s)");
            
            // Set calculation mode to automatic (ensure formulas will be recalculated)
            excelApp.Calculation = Excel.XlCalculation.xlCalculationAutomatic;
            
            // Force recalculation of all formulas
            Console.WriteLine("Recalculating all formulas...");
            excelApp.CalculateFull();
            
            // Iterate through all worksheets and display info
            foreach (Excel.Worksheet worksheet in workbook.Worksheets)
            {
                Console.WriteLine($"  - Worksheet: {worksheet.Name}");
                
                // Optional: Force recalculate specific worksheet
                worksheet.Calculate();
            }
            
            // Save workbook
            Console.WriteLine("Saving file...");
            workbook.Save();
            
            Console.WriteLine("Formulas recalculated and saved successfully!");
        }
        catch (COMException comEx)
        {
            Console.WriteLine($"COM Error: {comEx.Message}");
            Console.WriteLine("Please ensure Microsoft Excel is installed and properly configured.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
        finally
        {
            // Cleanup resources - very important!
            CleanupExcelResources(workbook, excelApp);
        }
    }
    
    /// <summary>
    /// Refresh all data connections (optional feature)
    /// </summary>
    static void RefreshAllDataConnections(Excel.Workbook workbook)
    {
        try
        {
            Console.WriteLine("Refreshing data connections...");
            workbook.RefreshAll();
            
            // Wait for refresh to complete
            System.Threading.Thread.Sleep(2000);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error refreshing data connections: {ex.Message}");
        }
    }
    
    /// <summary>
    /// Cleanup Excel COM object resources
    /// </summary>
    static void CleanupExcelResources(Excel.Workbook? workbook, Excel.Application? excelApp)
    {
        try
        {
            // Close workbook
            if (workbook != null)
            {
                workbook.Close(SaveChanges: false);
                Marshal.ReleaseComObject(workbook);
            }
            
            // Quit Excel application
            if (excelApp != null)
            {
                excelApp.Quit();
                Marshal.ReleaseComObject(excelApp);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error cleaning up resources: {ex.Message}");
        }
        finally
        {
            // Force garbage collection to ensure Excel process is released
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
        
        Console.WriteLine("Excel resources released.");
    }
    
    /// <summary>
    /// Open Excel file, recalculate and save as new file
    /// </summary>
    static void RefreshAndSaveAs(string sourcePath, string destPath)
    {
        Excel.Application? excelApp = null;
        Excel.Workbook? workbook = null;
        
        try
        {
            excelApp = new Excel.Application();
            excelApp.Visible = false;
            excelApp.DisplayAlerts = false;
            excelApp.ScreenUpdating = false;
            
            Console.WriteLine("Opening Excel file...");
            workbook = excelApp.Workbooks.Open(sourcePath);
            
            Console.WriteLine($"Workbook opened, contains {workbook.Worksheets.Count} worksheet(s)");
            
            // Set calculation mode to automatic
            excelApp.Calculation = Excel.XlCalculation.xlCalculationAutomatic;
            
            // Recalculate
            Console.WriteLine("Recalculating all formulas...");
            excelApp.CalculateFull();
            
            // Iterate through all worksheets
            foreach (Excel.Worksheet worksheet in workbook.Worksheets)
            {
                Console.WriteLine($"  - Worksheet: {worksheet.Name}");
                worksheet.Calculate();
            }
            
            // Save as new file
            Console.WriteLine($"Saving as: {destPath}");
            workbook.SaveAs(
                Filename: destPath,
                FileFormat: Excel.XlFileFormat.xlOpenXMLWorkbook  // .xlsx format
            );
            
            Console.WriteLine("File saved successfully!");
        }
        catch (COMException comEx)
        {
            Console.WriteLine($"COM Error: {comEx.Message}");
            Console.WriteLine("Please ensure Microsoft Excel is installed and properly configured.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
        finally
        {
            CleanupExcelResources(workbook, excelApp);
        }
    }
}