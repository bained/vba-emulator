# ============================================================================
# excel-run.ps1 — пуска LiveTest.bas в РЕАЛЕН Excel през COM.
#
# Изисква Excel + "Trust access to the VBA project object model".
#
# Дизайн: НЕ трансформираме кода на теста. `LiveTest.bas` декларира
# `Public LiveOut As Collection` и `P()` пише и в `Debug.Print`, и в нея.
# Тук само я инициализираме и след RunAll я изхвърляме във файл.
#
# Употреба:
#   powershell -NoProfile -ExecutionPolicy Bypass -File scripts/excel-run.ps1
# ============================================================================

$ErrorActionPreference = 'Stop'

$repo = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$basFile = Join-Path $repo 'tests\excel_live\LiveTest.bas'
$outDir = Join-Path $repo 'tests\excel_live\actual'
$outFile = Join-Path $outDir 'excel.txt'
$xlsm = Join-Path $outDir 'LiveTest.xlsm'
$logFile = Join-Path $outDir '_run.log'

if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }
if (-not (Test-Path $basFile)) { throw "липсва $basFile" }
if (Test-Path $outFile) { Remove-Item $outFile -Force }

function Log([string]$m) {
    Add-Content -Path $logFile -Value $m -Encoding UTF8
    Write-Output $m
}
if (Test-Path $logFile) { Remove-Item $logFile -Force }

Log "=== excel-run.ps1 ==="

$excel = $null
$wb = $null
$ok = $false
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    # Без това VBA грешка отваря дебъгера и блокира COM извикването
    $excel.AutomationSecurity = 3

    Log "Excel: $($excel.Version)"

    $wb = $excel.Workbooks.Add()
    if (Test-Path $xlsm) { Remove-Item $xlsm -Force }
    $wb.SaveAs($xlsm, 52)   # xlOpenXMLWorkbookMacroEnabled

    try { $null = $wb.VBProject.Name }
    catch {
        Log "!!! НЯМА достъп до VBA проекта — включи:"
        Log "    File -> Options -> Trust Center -> Trust Center Settings"
        Log "    -> Macro Settings -> [x] Trust access to the VBA project object model"
        throw
    }

    # 1) Импорт на самия тест (без модификация!)
    $mod = $wb.VBProject.VBComponents.Import($basFile)
    Log "импортиран: $($mod.Name) ($($mod.CodeModule.CountOfLines) реда)"

    # 2) Помощен модул: само инициализация и dump
    $helperPath = Join-Path $outDir '__helper.bas'
    $outEsc = $outFile.Replace('\', '\\')
    $helper = @"
Attribute VB_Name = "LiveHelper"
Option Explicit

Public Sub LiveSetup()
    Set LiveOut = New Collection
End Sub

Public Sub LiveDump()
    Dim f As Integer
    Dim i As Long
    f = FreeFile
    Open "$outEsc" For Output As #f
    For i = 1 To LiveOut.Count
        Print #f, LiveOut(i)
    Next i
    Close #f
End Sub
"@
    Set-Content -Path $helperPath -Value $helper -Encoding ASCII
    $h = $wb.VBProject.VBComponents.Import($helperPath)
    Log "импортиран: $($h.Name)"

    # 3) Принудително компилиране — хваща compile грешките ТУК, преди RunAll
    #    (иначе Excel отваря дебъгер и COM извикването блокира завинаги)
    try {
        $wb.VBProject.VBComponents.Item(1)
        $excel.VBE.CommandBars.FindControl(1, 578).Execute()  # Debug > Compile
        Log "компилация: OK"
    } catch {
        Log "!!! COMPILE ERROR: $($_.Exception.Message)"
        throw
    }

    Log "стартирам LiveSetup ..."
    try { $excel.Run("LiveSetup") } catch { Log "LiveSetup FAIL: $($_.Exception.Message)"; throw }

    # Диагностика: пускаме секциите една по една, за да видим коя гърми
    foreach ($s in @("Booleans","Integers","BankersRounding","Strings","Arrays",
                     "Dates","Format","Variants","Control","Errors","UdtEnum")) {
        try {
            $excel.Run("RunSection", $s)
            Log "  RunSection($s): ok"
        } catch {
            Log "  RunSection($s): FAIL $($_.Exception.Message)"
        }
    }

    Log "стартирам LiveDump ..."
    try { $excel.Run("LiveDump") } catch { Log "LiveDump FAIL: $($_.Exception.Message)"; throw }

    Remove-Item $helperPath -Force -ErrorAction SilentlyContinue

    if (Test-Path $outFile) {
        $n = @(Get-Content $outFile -Encoding Default).Count
        Log "ГОТОВО: $outFile ($n реда)"
        $ok = $true
    } else {
        Log "!!! LiveDump не създаде $outFile"
    }
} catch {
    Log "!!! ГРЕШКА: $($_.Exception.Message)"
} finally {
    if ($wb) { try { $wb.Close($false) } catch {} }
    if ($excel) {
        try { $excel.Quit() } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
if (-not $ok) { exit 1 }
