# ============================================================================
# excel-func.ps1 — пуска .bas в Excel и ЧЕТЕ върнатата стойност на Function.
#
# Употреба:
#   excel-func.ps1 -BasFile <f> -Func <name> -OutFile <txt>
#
# За разлика от excel-probe.ps1 (който dump-ва Collection), тук Function
# връща низа директно през COM - без file I/O, което емулаторът не поддържа.
# ============================================================================
param(
    [Parameter(Mandatory=$true)][string]$BasFile,
    [Parameter(Mandatory=$true)][string]$Func,
    [Parameter(Mandatory=$true)][string]$OutFile
)

$ErrorActionPreference = 'Continue'
$repo = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$outDir = Join-Path $repo 'tests\excel_live\actual'
if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }
$log = Join-Path $outDir '_func.log'
if (Test-Path $log) { Remove-Item $log -Force }
function Log([string]$m) { Add-Content -Path $log -Value $m -Encoding UTF8; Write-Output $m }

$excel = $null; $wb = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $wb = $excel.Workbooks.Add()
    $xlsm = Join-Path $outDir 'func.xlsm'
    if (Test-Path $xlsm) { Remove-Item $xlsm -Force }
    $wb.SaveAs($xlsm, 52)

    $mod = $wb.VBProject.VBComponents.Import($BasFile)
    Log "импортиран: $($mod.Name) ($($mod.CodeModule.CountOfLines) реда)"

    # ВАЖНО: НЕ ползваме `$excel.VBE.CommandBars.FindControl(...).Execute()`
    # за компилация — той изисква видим VBE прозорец и при Visible=false
    # чупи COM връзката ("RPC server is unavailable" при следващия Run).
    # Вместо това разчитаме на `$excel.Run()`: той компилира модула и при
    # compile error връща ясно изключение.

    $mn = $mod.Name
    $result = $null
    try {
        $result = $excel.Run("$mn.$Func")
        Log "Run($Func) OK"
    } catch {
        try {
            $result = $excel.Run($Func)
            Log "Run($Func) OK (без префикс)"
        } catch {
            Log "Run FAIL: $($_.Exception.Message)"
            throw
        }
    }

    # Записваме резултата (масив от редове или низ)
    if ($null -eq $result) {
        Log "резултатът е NULL"
        Set-Content -Path $OutFile -Value "" -Encoding ASCII
    } else {
        $text = [string]$result
        Set-Content -Path $OutFile -Value $text -Encoding UTF8
        $n = @($text -split "`n").Count
        Log "ГОТОВО: $OutFile ($n реда)"
    }
} catch {
    Log "!!! $($_.Exception.Message)"
} finally {
    if ($wb) { try { $wb.Close($false) } catch {} }
    if ($excel) { try { $excel.Quit() } catch {}; try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {} }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
