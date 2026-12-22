# ============================================================================
# excel-probe.ps1 — пуска произволен .bas в Excel и dump-ва колекцията.
# Употреба: excel-probe.ps1 <bas-file> <setup-proc> <run-proc> <dump-proc> <out.txt>
# ============================================================================
param(
    [Parameter(Mandatory=$true)][string]$BasFile,
    [Parameter(Mandatory=$true)][string]$SetupProc,
    [Parameter(Mandatory=$true)][string]$RunProc,
    [Parameter(Mandatory=$true)][string]$DumpProc,
    [Parameter(Mandatory=$true)][string]$OutFile
)

$ErrorActionPreference = 'Continue'
$repo = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$outDir = Join-Path $repo 'tests\excel_live\actual'
if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }
$log = Join-Path $outDir '_probe.log'
if (Test-Path $log) { Remove-Item $log -Force }
function Log([string]$m) { Add-Content -Path $log -Value $m -Encoding UTF8; Write-Output $m }

$excel = $null; $wb = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $wb = $excel.Workbooks.Add()
    $xlsm = Join-Path $outDir 'probe.xlsm'
    if (Test-Path $xlsm) { Remove-Item $xlsm -Force }
    $wb.SaveAs($xlsm, 52)

    $mod = $wb.VBProject.VBComponents.Import($BasFile)
    Log "импортиран: $($mod.Name)"

    try {
        $excel.VBE.CommandBars.FindControl(1, 578).Execute()
        Log "компилация: OK"
    } catch { Log "COMPILE ERROR: $($_.Exception.Message)"; throw }

    # ВАЖНО: Excel търси макроса по име, но ако модулът е Module1, трябва
    # "Module1.Setup". Пробваме с префикс първо.
    $mn = $mod.Name
    function TryRun([string]$proc) {
        try { $excel.Run("$mn.$proc"); return $true }
        catch {
            try { $excel.Run($proc); return $true }
            catch { throw $_.Exception.Message }
        }
    }

    try { $null = TryRun $SetupProc; Log "Setup OK" } catch { Log "Setup FAIL: $_"; throw }
    try { $null = TryRun $RunProc; Log "Run OK" } catch { Log "Run FAIL: $_"; throw }
    try { $null = TryRun $DumpProc; Log "Dump OK" } catch { Log "Dump FAIL: $_"; throw }

    if (Test-Path $OutFile) { Log "ГОТОВО: $OutFile" } else { Log "няма $OutFile" }
} catch {
    Log "!!! $($_.Exception.Message)"
} finally {
    if ($wb) { try { $wb.Close($false) } catch {} }
    if ($excel) { try { $excel.Quit() } catch {}; try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {} }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
