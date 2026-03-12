# RunPowerPointApp.ps1 – Unique class name to avoid stale code

# 1. Locate required assemblies
$pptInteropPath = [System.Reflection.Assembly]::Load(
    "Microsoft.Office.Interop.PowerPoint, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c"
).Location
Write-Host "Using PowerPoint interop: $pptInteropPath"

$officeInteropPath = [System.Reflection.Assembly]::Load(
    "office, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c"
).Location
Write-Host "Using Office interop: $officeInteropPath"

$drawingPath = [System.Reflection.Assembly]::Load("System.Drawing, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b03f5f7f11d50a3a").Location
Write-Host "Using System.Drawing: $drawingPath"

# 2. Generate a unique class name (e.g., PowerPointHelper_123456)
$randomSuffix = Get-Random -Minimum 100000 -Maximum 999999
$className = "PowerPointHelper_$randomSuffix"
Write-Host "Compiling class: $className"

# 3. C# code with dynamic class name
$cSharpCode = @"
using System;
using Microsoft.Office.Interop.PowerPoint;
using Microsoft.Office.Core;

public static class $className
{
    public static void CreatePresentation()
    {
        Application pptApp = new Application();
        pptApp.Visible = MsoTriState.msoTrue;

        Presentation presentation = pptApp.Presentations.Add(MsoTriState.msoTrue);

        // Slide 1: Title
        Slide titleSlide = presentation.Slides.Add(1, PpSlideLayout.ppLayoutTitle);
        titleSlide.Shapes[1].TextFrame.TextRange.Text = "PowerPoint Automation Demo";
        titleSlide.Shapes[2].TextFrame.TextRange.Text = "Created from PowerShell";

        TextRange titleText = titleSlide.Shapes[1].TextFrame.TextRange;
        titleText.Font.Bold = MsoTriState.msoTrue;
        titleText.Font.Size = 44;
        titleText.Font.Color.RGB = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.DarkBlue);

        // Slide 2: Bulleted list
        Slide bulletSlide = presentation.Slides.Add(2, PpSlideLayout.ppLayoutText);
        bulletSlide.Shapes[1].TextFrame.TextRange.Text = "Key Features";
        TextRange bulletText = bulletSlide.Shapes[2].TextFrame.TextRange;
        bulletText.Text = "Fully automated\nUses Interop assemblies\nCustom formatting\nTables and shapes included";
        bulletText.ParagraphFormat.Bullet.Type = PpBulletType.ppBulletUnnumbered;

        // Slide 3: Formatted shape
        Slide shapeSlide = presentation.Slides.Add(3, PpSlideLayout.ppLayoutBlank);
        float left = 50, top = 50, width = 600, height = 300;
        Microsoft.Office.Interop.PowerPoint.Shape rect = shapeSlide.Shapes.AddShape(
            MsoAutoShapeType.msoShapeRoundedRectangle, left, top, width, height);
        rect.Fill.ForeColor.RGB = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightSteelBlue);
        rect.Fill.Transparency = 0.3f;
        rect.Line.ForeColor.RGB = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Navy);
        rect.Line.Weight = 3;
        rect.TextFrame.TextRange.Text = "Rich formatting example\r\nGradient and transparency";
        rect.TextFrame.TextRange.Font.Color.RGB = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.White);
        rect.TextFrame.TextRange.Font.Bold = MsoTriState.msoTrue;
        rect.TextFrame.TextRange.Font.Size = 28;

        // Slide 4: Table
        Slide tableSlide = presentation.Slides.Add(4, PpSlideLayout.ppLayoutBlank);
        Table table = tableSlide.Shapes.AddTable(3, 3, 100, 100, 500, 150).Table;
        table.Cell(1, 1).Shape.TextFrame.TextRange.Text = "Feature";
        table.Cell(1, 2).Shape.TextFrame.TextRange.Text = "Status";
        table.Cell(1, 3).Shape.TextFrame.TextRange.Text = "Notes";
        table.Cell(2, 1).Shape.TextFrame.TextRange.Text = "Slide Creation";
        table.Cell(2, 2).Shape.TextFrame.TextRange.Text = "OK";
        table.Cell(2, 3).Shape.TextFrame.TextRange.Text = "Multiple layouts";
        table.Cell(3, 1).Shape.TextFrame.TextRange.Text = "Formatting";
        table.Cell(3, 2).Shape.TextFrame.TextRange.Text = "OK";
        table.Cell(3, 3).Shape.TextFrame.TextRange.Text = "Colors, fonts, shapes";

        for (int col = 1; col <= 3; col++)
        {
            Cell headerCell = table.Cell(1, col);
            headerCell.Shape.TextFrame.TextRange.Font.Bold = MsoTriState.msoTrue;
            headerCell.Shape.Fill.ForeColor.RGB = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGray);
        }

        // Save to desktop – using a unique filename to avoid "in use" errors
        string desktop = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
        string fileName = System.IO.Path.Combine(desktop, "RunPowerPointApp.pptx");
        // If file exists, try to delete it (if not locked)
        if (System.IO.File.Exists(fileName))
        {
            try { System.IO.File.Delete(fileName); }
            catch { /* Ignore, SaveAs will prompt or fail gracefully */ }
        }
        presentation.SaveAs(fileName, PpSaveAsFileType.ppSaveAsOpenXMLPresentation, MsoTriState.msoFalse);

        presentation.Close();
        pptApp.Quit();

        Console.WriteLine(string.Format("Presentation saved to {0}", fileName));
    }
}
"@

# 4. Compile (always compile – unique class name prevents conflicts)
try {
    Add-Type -TypeDefinition $cSharpCode -ReferencedAssemblies $pptInteropPath, $officeInteropPath, $drawingPath -ErrorAction Stop
    Write-Host "Compilation successful."
} catch {
    Write-Error "Compilation failed: $_"
    exit 1
}

# 5. Invoke the method using the dynamically generated class name
$methodCall = "[$className]::CreatePresentation()"
try {
    Invoke-Expression $methodCall
} catch {
    Write-Error "Runtime error: $_"
}