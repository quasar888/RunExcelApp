# RunExcelApp.ps1 – Added explicit casts for Range objects

# 1. Locate required assemblies
$excelInteropPath = [System.Reflection.Assembly]::Load(
    "Microsoft.Office.Interop.Excel, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c"
).Location
Write-Host "Using Excel interop: $excelInteropPath"

$officeInteropPath = [System.Reflection.Assembly]::Load(
    "office, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c"
).Location
Write-Host "Using Office interop: $officeInteropPath"

$drawingPath = [System.Reflection.Assembly]::Load("System.Drawing, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b03f5f7f11d50a3a").Location
Write-Host "Using System.Drawing: $drawingPath"

# 2. Generate unique class name
$randomSuffix = Get-Random -Minimum 100000 -Maximum 999999
$className = "ExcelHelper_$randomSuffix"
Write-Host "Compiling class: $className"

# 3. C# code with explicit casts for Range objects
$cSharpCode = @"
using System;
using Microsoft.Office.Interop.Excel;
using Microsoft.Office.Core;

public static class $className
{
    public static void CreateWorkbook()
    {
        Application excelApp = new Application();
        excelApp.Visible = true;

        Workbook workbook = excelApp.Workbooks.Add(XlWBATemplate.xlWBATWorksheet);

        // --- Sheet 1: Sales Data ---
        Worksheet sheet1 = (Worksheet)workbook.Worksheets[1];
        sheet1.Name = "Sales Data";

        // Add headers
        sheet1.Cells[1, 1] = "Product";
        sheet1.Cells[1, 2] = "Region";
        sheet1.Cells[1, 3] = "Q1 Sales";
        sheet1.Cells[1, 4] = "Q2 Sales";
        sheet1.Cells[1, 5] = "Q3 Sales";
        sheet1.Cells[1, 6] = "Q4 Sales";
        sheet1.Cells[1, 7] = "Total";

        // Format headers
        Range headerRange = sheet1.Range["A1:G1"];
        headerRange.Font.Bold = true;
        headerRange.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightBlue);
        headerRange.HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;

        // Sample data
        object[,] data = new object[,] {
            { "Laptop", "North", 12000, 13500, 14200, 15800, null },
            { "Laptop", "South", 9800, 10200, 11500, 12100, null },
            { "Tablet", "North", 5300, 6100, 5900, 7200, null },
            { "Tablet", "South", 4100, 4300, 4800, 5100, null },
            { "Phone", "North", 8200, 9100, 9900, 10700, null },
            { "Phone", "South", 6300, 6900, 7200, 8100, null }
        };

        int startRow = 2;
        for (int i = 0; i < data.GetLength(0); i++)
        {
            for (int j = 0; j < data.GetLength(1); j++)
            {
                sheet1.Cells[startRow + i, j + 1] = data[i, j];
            }
        }

        // Calculate totals – explicit cast needed for Cells to Range
        for (int i = 0; i < 6; i++)
        {
            Range cell = (Range)sheet1.Cells[startRow + i, 7];
            int rowNum = startRow + i;
            cell.Formula = string.Format("=SUM(C{0}:F{0})", rowNum);
            cell.Font.Bold = true;
            cell.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightYellow);
        }

        // Apply number format as currency
        Range dataRange = sheet1.Range["C2:G7"];
        dataRange.NumberFormat = "$#,##0";

        sheet1.Columns.AutoFit();

        // --- Sheet 2: Summary ---
        Worksheet sheet2 = (Worksheet)workbook.Worksheets.Add(After: workbook.Worksheets[workbook.Worksheets.Count]);
        sheet2.Name = "Summary";

        sheet2.Cells[1, 1] = "Product";
        sheet2.Cells[1, 2] = "Total Sales";
        Range summaryHeader = sheet2.Range["A1:B1"];
        summaryHeader.Font.Bold = true;
        summaryHeader.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGreen);

        string[] products = { "Laptop", "Tablet", "Phone" };
        for (int i = 0; i < products.Length; i++)
        {
            sheet2.Cells[i + 2, 1] = products[i];
            Range cell = (Range)sheet2.Cells[i + 2, 2];
            cell.Formula = string.Format("=SUMIF('Sales Data'!A:A, \"{0}\", 'Sales Data'!G:G)", products[i]);
            cell.NumberFormat = "$#,##0";
        }

        // --- Sheet 3: Chart ---
        Worksheet sheet3 = (Worksheet)workbook.Worksheets.Add(After: workbook.Worksheets[workbook.Worksheets.Count]);
        sheet3.Name = "Chart";

        ChartObjects chartObjects = (ChartObjects)sheet3.ChartObjects();
        ChartObject chartObject = chartObjects.Add(100, 50, 500, 300);
        Chart chart = chartObject.Chart;
        chart.SetSourceData(sheet2.Range["A1:B4"]);
        chart.ChartType = Microsoft.Office.Interop.Excel.XlChartType.xl3DColumn;
        chart.ChartTitle.Text = "Total Sales by Product";
        chart.ChartTitle.Font.Size = 14;
        chart.ChartTitle.Font.Bold = true;
        chart.HasLegend = true;

        // Save to desktop
        string desktop = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
        string fileName = System.IO.Path.Combine(desktop, "RunExcelApp.xlsx");
        if (System.IO.File.Exists(fileName))
        {
            try { System.IO.File.Delete(fileName); }
            catch { }
        }
        workbook.SaveAs(fileName, XlFileFormat.xlOpenXMLWorkbook);

        workbook.Close(false);
        excelApp.Quit();

        Console.WriteLine(string.Format("Workbook saved to {0}", fileName));
    }
}
"@

# 4. Compile
try {
    Add-Type -TypeDefinition $cSharpCode -ReferencedAssemblies $excelInteropPath, $officeInteropPath, $drawingPath -ErrorAction Stop
    Write-Host "Compilation successful."
} catch {
    Write-Error "Compilation failed: $_"
    exit 1
}

# 5. Run
$methodCall = "[$className]::CreateWorkbook()"
try {
    Invoke-Expression $methodCall
} catch {
    Write-Error "Runtime error: $_"
}