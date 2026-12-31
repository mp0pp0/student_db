<#
.SYNOPSIS
  Create Excel import files of made-up demo data: a demo class DEMO1 of 5 students and their 6 tests.

.DESCRIPTION
  Writes, into the import folders named in config\config.json:
    StudentSISData\Import\FromMarkbook\Demo_Markbook_DEMO1.xlsx   one sheet DEMO1, laid out like a markbook
                                                                 export, with a placeholder photo per student
    StudentTestData\Import\FromCustom\Demo_Test_Unit<N>.xlsx      one custom test file per unit, dated a
                                                                 fortnight apart over the last 3 months, with
                                                                 each student's made-up answer to every question
  -TestsOnly writes just the test files.
  Then import them with "Process all imports" (or each import menu). A file whose name starts with
  "Demo" is always imported for the teacher DEMO, whoever is the active teacher, so the demo never
  touches a real teacher's students. Choose DEMO as the teacher in the app to see it.
  Observations have no import file: add them afterwards with  python demo_student.py
  Every value is invented. Needs Microsoft Excel.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File make_demo_imports.ps1
#>
[CmdletBinding()]
param(
    [string]$Root,  # the app folder, holding config\config.json (default: this script's folder)
    [switch]$TestsOnly  # only the test files, e.g. to re-import them; the markbook is left alone
)
$ErrorActionPreference = 'Stop'
if (-not $Root) { $Root = Split-Path -Parent $MyInvocation.MyCommand.Path }
Add-Type -AssemblyName System.Drawing

$ClassName = 'DEMO1'
$Days = 91  # about 3 months
$Start = (Get-Date).Date.AddDays(-$Days)

# Each student: test level at the start and end of the term (0-1), so the reports tell different stories.
$Students = @(
    @{ Id = 'DEMO0000000001'; Forename = 'Demo';  Surname = 'Student';     Colour = '#4d8df0'; From = 0.55; To = 0.85; Reading = 98;  House = 'Demo House';   Send = $null }
    @{ Id = 'DEMO0000000002'; Forename = 'Alex';  Surname = 'Example';     Colour = '#00a37a'; From = 0.80; To = 0.90; Reading = 115; House = 'Demo House';   Send = $null }
    @{ Id = 'DEMO0000000003'; Forename = 'Priya'; Surname = 'Sample';      Colour = '#e0703a'; From = 0.45; To = 0.75; Reading = 95;  House = 'Sample House'; Send = 'Yes' }
    @{ Id = 'DEMO0000000004'; Forename = 'Tom';   Surname = 'Testcase';    Colour = '#8a5cd6'; From = 0.65; To = 0.60; Reading = 99;  House = 'Sample House'; Send = $null }
    @{ Id = 'DEMO0000000005'; Forename = 'Zoe';   Surname = 'Placeholder'; Colour = '#d64d7a'; From = 0.70; To = 0.78; Reading = 108; House = 'Demo House';   Send = $null }
)
# Titles start "DEMO " so demo_student.py --remove can find them. Marks available per question, and
# for each question the point a good answer makes; a student's made-up answer is fuller the higher the mark.
$Tests = @(
    @{ Title = 'DEMO Unit 1: Scarcity and choice'; Max = @(4, 4, 6, 6); Points = @(
        'Scarcity: unlimited wants but limited resources', 'Opportunity cost is the next best alternative given up',
        'A PPF shows the combinations an economy can produce', 'Specialisation raises output but increases dependence') }
    @{ Title = 'DEMO Unit 2: Demand and supply'; Max = @(5, 5, 5, 10); Points = @(
        'Demand falls as price rises (law of demand)', 'Supply rises as price rises: more profitable to produce',
        'Equilibrium is where demand equals supply', 'A rise in income shifts demand right, raising price and quantity') }
    @{ Title = 'DEMO Unit 3: Elasticity'; Max = @(4, 6, 6, 8, 6); Points = @(
        'PED = % change in quantity / % change in price', 'Inelastic: necessities with few substitutes',
        'Cutting price on elastic goods raises revenue', 'YED is negative for inferior goods', 'Firms use PED to set prices and taxes') }
    @{ Title = 'DEMO Unit 4: Market failure'; Max = @(6, 6, 8, 10); Points = @(
        'Negative externality: a cost to third parties', 'Public goods are non-rival and non-excludable',
        'Merit goods are under-consumed in a free market', 'Information gaps lead to a misallocation of resources') }
    @{ Title = 'DEMO Unit 5: Government intervention'; Max = @(5, 5, 10, 10); Points = @(
        'An indirect tax shifts supply left', 'A subsidy lowers costs and the price to consumers',
        'A maximum price below equilibrium causes a shortage', 'Government failure: the cost of intervention exceeds the benefit') }
    @{ Title = 'DEMO Unit 6: Term review'; Max = @(10, 10, 10, 10, 10); Points = @(
        'The basic economic problem is scarcity', 'Price is set where demand meets supply',
        'Elasticity measures how responsive demand is', 'Externalities mean market prices miss social costs',
        'Taxes, subsidies and regulation can correct market failure') }
)
# The made-up answer to a question, from the point it should make and the share of the marks it got.
function Get-DemoAnswer([string]$Point, [double]$Share) {
    if ($Share -ge 0.85) { return "$Point, explained with a clear real-world example." }
    if ($Share -ge 0.6) { return "$Point, with some explanation." }
    if ($Share -ge 0.35) { return "$Point (stated but not explained)." }
    return 'Not sure - wrote a definition from another topic.'
}
$MostQuestions = ($Tests | ForEach-Object { $_.Max.Count } | Measure-Object -Maximum).Maximum

# ---- import folders, as the app finds them ----------------------------------
function Get-ImportFolder([string]$Code, [string]$Default) {
    $configPath = Join-Path $Root 'config\config.json'
    $folder = $Default
    if (Test-Path $configPath) {
        $config = Get-Content $configPath -Raw | ConvertFrom-Json
        if ($config.folders -and $config.folders.$Code) { $folder = $config.folders.$Code }
    }
    if (-not [IO.Path]::IsPathRooted($folder)) { $folder = Join-Path $Root $folder }
    New-Item -ItemType Directory -Force $folder | Out-Null
    return $folder
}
$MarkbookFolder = Get-ImportFolder 'studentsisdata.import.markbook' 'StudentSISData/Import/FromMarkbook'
$CustomFolder = Get-ImportFolder 'studenttestdata.import.custom' 'StudentTestData/Import/FromCustom'

# ---- placeholder photos -----------------------------------------------------
function New-DemoPhoto([string]$Path, [string]$Initials, [string]$Colour) {
    $fill = [Drawing.ColorTranslator]::FromHtml($Colour)  # (PowerShell names ignore case: not $colour)
    $bitmap = New-Object Drawing.Bitmap 300, 400
    $g = [Drawing.Graphics]::FromImage($bitmap)
    try {
        $g.SmoothingMode = 'AntiAlias'
        $g.Clear($fill)
        $pale = New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(238, 242, 248))
        $g.FillEllipse($pale, 90, 70, 120, 120)    # head
        $g.FillEllipse($pale, 45, 215, 210, 400)   # shoulders, running off the bottom
        $font = New-Object Drawing.Font 'Segoe UI', 40, ([Drawing.FontStyle]::Bold)
        $centre = New-Object Drawing.StringFormat
        $centre.Alignment = 'Center'; $centre.LineAlignment = 'Center'
        $g.DrawString($Initials, $font, (New-Object Drawing.SolidBrush $fill), (New-Object Drawing.RectangleF 0, 250, 300, 100), $centre)
        $bitmap.Save($Path, [Drawing.Imaging.ImageFormat]::Jpeg)
    } finally { $g.Dispose(); $bitmap.Dispose() }
}

# ---- Excel helpers ----------------------------------------------------------
function Set-Row($Sheet, [int]$Row, [int]$Column, [object[]]$Values) {
    $cells = New-Object 'object[,]' 1, $Values.Count
    for ($i = 0; $i -lt $Values.Count; $i++) { $cells[0, $i] = $Values[$i] }
    $Sheet.Range($Sheet.Cells($Row, $Column), $Sheet.Cells($Row, $Column + $Values.Count - 1)).Value2 = $cells
}
function Save-Workbook($Workbook, [string]$Path) {
    $Workbook.SaveAs($Path, 51)  # 51 = .xlsx
    $Workbook.Close($false)
    Write-Host "Created $Path"
}

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false  # overwrite earlier demo files without asking
$photoFolder = Join-Path ([IO.Path]::GetTempPath()) ("demo_photos_" + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory $photoFolder | Out-Null
try {
    # ---- markbook: laid out like the school's export (title row 1, headings row 4, photo in column B)
    if (-not $TestsOnly) {
    $book = $excel.Workbooks.Add()
    while ($book.Worksheets.Count -gt 1) { $book.Worksheets.Item($book.Worksheets.Count).Delete() }
    $sheet = $book.Worksheets.Item(1)
    $sheet.Name = $ClassName
    $sheet.Cells(1, 3).Value2 = "Markbook for Demo Teacher - Demo Economics ($ClassName)"
    $sheet.Cells(3, 14).Value2 = 'Individual Needs'
    $sheet.Cells(3, 23).Value2 = 'Literacy Data (Lucid)'
    $sheet.Cells(3, 26).Value2 = ' CEM Bands (MidYIS / ALIS)'
    $headings = @('Photo', $null, 'SchoolID', 'Surname', 'Forename', 'Form', 'Form Tutor Initials', 'House',
        'Head of House Initials', 'Academic Scholar', 'Music Scholar', 'Medical Condition (Treatment)', 'SEND Star',
        'Register Summary', 'Category Of Needs', 'Area of Concern/Difficulty', 'Access Arrangement',
        'Reasonable Adjustments', 'Individual Needs Profile Flag', 'EAL', 'EAL Strategy (if required)',
        'Reading Accuracy', 'Reading Speed', 'Spelling', 'Vocabulary', 'Maths', 'Non-Verbal', 'Skills',
        'Proof Reading', 'PSA', 'Overall')
    Set-Row $sheet 4 2 $headings
    $sheet.Rows(4).Font.Bold = $true
    $sheet.Columns(2).ColumnWidth = 12
    $sheet.Columns(4).NumberFormat = '@'  # school ids are text
    $row = 5
    foreach ($s in $Students) {
        $send = [bool]$s.Send
        Set-Row $sheet $row 4 @($s.Id, $s.Surname, $s.Forename, '10D', 'DEMO_B', $s.House, 'XYZ_B', 'No', 'No',
            'No conditions recorded', $s.Send, 'Demo record: all details are made up.', $null,
            $(if ($send) { 'Processing speed' } else { $null }), $(if ($send) { '25% extra time' } else { $null }),
            $null, $(if ($send) { 'Y' } else { 'N' }), $null, $null, 105, $s.Reading, 110, 'B', 'B', 'C', 'B', 'C', 'B', 'B')
        $sheet.Rows($row).RowHeight = 93.6
        $photo = Join-Path $photoFolder "$($s.Id).jpg"
        New-DemoPhoto $photo ($s.Forename[0] + $s.Surname[0]) $s.Colour
        $cell = $sheet.Cells($row, 2)
        # inside its own row, so the import links the photo to this student
        $null = $sheet.Shapes.AddPicture($photo, 0, -1, $cell.Left + 2, $cell.Top + 3, 66, 88)
        $row++
    }
    Save-Workbook $book (Join-Path $MarkbookFolder "Demo_Markbook_$ClassName.xlsx")
    }

    # ---- tests: one custom-template file per test; the same seed gives the same marks every time
    $random = New-Object System.Random 7
    $columns = @('Name', 'school_id', 'classname', 'Test title', 'Date')
    foreach ($q in 1..$MostQuestions) { $columns += "Question $q label", "Question $q mark", "Question $q max mark", "Question $q answer" }
    for ($t = 0; $t -lt $Tests.Count; $t++) {
        $test = $Tests[$t]
        $taken = $Start.AddDays(7 + 14 * $t)
        $book = $excel.Workbooks.Add()
        while ($book.Worksheets.Count -gt 1) { $book.Worksheets.Item($book.Worksheets.Count).Delete() }
        $sheet = $book.Worksheets.Item(1)
        $sheet.Name = 'Marks'
        Set-Row $sheet 1 1 $columns
        $sheet.Rows(1).Font.Bold = $true
        $row = 2
        foreach ($s in $Students) {
            $level = $s.From + ($s.To - $s.From) * $t / ($Tests.Count - 1)
            $values = @("$($s.Forename) $($s.Surname)", $s.Id, $ClassName, $test.Title, $taken.ToOADate())
            for ($q = 0; $q -lt $MostQuestions; $q++) {
                if ($q -lt $test.Max.Count) {
                    $top = $test.Max[$q]
                    $mark = [math]::Max(0, [math]::Min($top, [math]::Round($top * ($level + ($random.NextDouble() * 0.3 - 0.15)))))
                    $values += "Q$($q + 1)", $mark, $top, (Get-DemoAnswer $test.Points[$q] ($mark / $top))
                } else {
                    $values += $null, $null, $null, $null  # this test has fewer questions
                }
            }
            Set-Row $sheet $row 1 $values
            $row++
        }
        $sheet.Columns(2).NumberFormat = '@'
        $sheet.Range($sheet.Cells(2, 5), $sheet.Cells($row - 1, 5)).NumberFormat = 'dd/mm/yyyy'
        $null = $sheet.UsedRange.Columns.AutoFit()
        foreach ($column in $sheet.UsedRange.Columns) { if ($column.ColumnWidth -gt 60) { $column.ColumnWidth = 60 } }  # long answers
        Save-Workbook $book (Join-Path $CustomFolder "Demo_Test_Unit$($t + 1).xlsx")
    }
} finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Remove-Item -Recurse -Force $photoFolder -ErrorAction SilentlyContinue
}
Write-Host ''
Write-Host 'Next: run "Process all imports" in the app (it imports the markbook first, then the tests),'
Write-Host 'then add observations with:  python demo_student.py'
