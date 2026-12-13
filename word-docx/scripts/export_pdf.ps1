<#
.SYNOPSIS
  Safe, timeout-guarded DOCX -> PDF preview exporter (LibreOffice or Microsoft Word COM).
  Prevents WINWORD.EXE COM automation hangs on <w:updateFields/> / Normal.dotm save prompts.
.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File scripts/export_pdf.ps1 -InputPath out.docx -OutputPath preview.pdf
#>
[CmdletBinding()]
param(
  [Parameter(Mandatory = $true)]
  [string]$InputPath,

  [Parameter(Mandatory = $true)]
  [string]$OutputPath,

  [int]$TimeoutSeconds = 45
)

$ErrorActionPreference = "Stop"

$resolvedIn = (Resolve-Path -LiteralPath $InputPath).Path
$outDir = Split-Path -Parent $OutputPath
if ($outDir -and -not (Test-Path -LiteralPath $outDir)) {
  New-Item -ItemType Directory -Force -Path $outDir | Out-Null
}
$resolvedOut = [System.IO.Path]::GetFullPath($OutputPath)

# 1. Prefer LibreOffice headless if installed (never blocks on COM dialogs)
$soffice = Get-Command soffice -ErrorAction SilentlyContinue
if (-not $soffice) { $soffice = Get-Command libreoffice -ErrorAction SilentlyContinue }
if ($soffice) {
  $tmpOutDir = Split-Path -Parent $resolvedOut
  $proc = Start-Process -FilePath $soffice.Source -ArgumentList @(
    "--headless", "--norestore", "--convert-to", "pdf", "--outdir", $tmpOutDir, $resolvedIn
  ) -PassThru -NoNewWindow
  if (-not $proc.WaitForExit($TimeoutSeconds * 1000)) {
    try { $proc.Kill() } catch {}
    throw "LibreOffice PDF conversion timed out after ${TimeoutSeconds}s."
  }
  if ($proc.ExitCode -ne 0) {
    throw "LibreOffice PDF conversion failed with exit code $($proc.ExitCode)."
  }
  $generated = Join-Path $tmpOutDir (([System.IO.Path]::GetFileNameWithoutExtension($resolvedIn)) + ".pdf")
  if ($generated -ne $resolvedOut -and (Test-Path -LiteralPath $generated)) {
    Move-Item -Force -LiteralPath $generated -Destination $resolvedOut
  }
  Write-Output "Exported PDF via LibreOffice: $resolvedOut"
  exit 0
}

# 2. Fallback: Microsoft Word COM inside an isolated STA child process with strict timeout & cleanup
$beforePids = @(Get-Process WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)

$workerCode = @'
param([string]$InFile, [string]$OutFile)
$ErrorActionPreference = "Stop"
$word = $null
$doc = $null
try {
  $word = New-Object -ComObject Word.Application
  $word.Visible = $false
  $word.DisplayAlerts = 0            # wdAlertsNone
  $word.AutomationSecurity = 3       # msoAutomationSecurityForceDisable
  try { $word.Options.ConfirmConversions = $false } catch {}

  # Open(FileName, ConfirmConversions=false, ReadOnly=true, AddToRecentFiles=false)
  $doc = $word.Documents.Open($InFile, $false, $true, $false)
  $pages = $doc.ComputeStatistics(2) # wdStatisticPages
  # ExportAsFixedFormat(OutputFileName, ExportFormat=17 wdExportFormatPDF)
  $doc.ExportAsFixedFormat($OutFile, 17)
  Write-Output "Exported PDF cleanly via Word COM. Pages: $pages -> $OutFile"
} finally {
  if ($doc) {
    try { $doc.Saved = $true } catch {}
    try { $doc.Close(0) } catch {}  # wdDoNotSaveChanges = 0
    try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($doc) } catch {}
  }
  if ($word) {
    try { $word.NormalTemplate.Saved = $true } catch {}
    try { $word.Quit(0) } catch {}   # wdDoNotSaveChanges = 0
    try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($word) } catch {}
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
'@

$tmpWorker = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), "word_export_$([Guid]::NewGuid().ToString('N')).ps1")
Set-Content -LiteralPath $tmpWorker -Value $workerCode -Encoding UTF8

try {
  $encodedIn = $resolvedIn.Replace('"', '`"')
  $encodedOut = $resolvedOut.Replace('"', '`"')
  $psi = New-Object System.Diagnostics.ProcessStartInfo
  $psi.FileName = "powershell.exe"
  $psi.Arguments = "-NoProfile -ExecutionPolicy Bypass -STA -File `"$tmpWorker`" `"$encodedIn`" `"$encodedOut`""
  $psi.UseShellExecute = $false
  $psi.RedirectStandardOutput = $true
  $psi.RedirectStandardError = $true
  $psi.CreateNoWindow = $true

  $child = [System.Diagnostics.Process]::Start($psi)
  $stdoutTask = $child.StandardOutput.ReadToEndAsync()
  $stderrTask = $child.StandardError.ReadToEndAsync()

  if (-not $child.WaitForExit($TimeoutSeconds * 1000)) {
    try { $child.Kill() } catch {}
    $afterPids = @(Get-Process WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    foreach ($p in $afterPids) {
      if ($beforePids -notcontains $p) {
        Stop-Process -Id $p -Force -ErrorAction SilentlyContinue
      }
    }
    throw "Word COM PDF export timed out after ${TimeoutSeconds}s and its WINWORD process was terminated."
  }

  [void]$stdoutTask.Wait(2000)
  [void]$stderrTask.Wait(2000)
  $outText = $stdoutTask.Result.Trim()
  $errText = $stderrTask.Result.Trim()

  # Clean up any lingering COM WINWORD process spawned by this invocation only
  Start-Sleep -Milliseconds 300
  $afterPids = @(Get-Process WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
  foreach ($p in $afterPids) {
    if ($beforePids -notcontains $p) {
      $cmd = (Get-CimInstance Win32_Process -Filter "ProcessId = $p" -ErrorAction SilentlyContinue).CommandLine
      if ($cmd -and $cmd -match "-Embedding") {
        Stop-Process -Id $p -Force -ErrorAction SilentlyContinue
      }
    }
  }

  if ($outText) { Write-Output $outText }
  if ($child.ExitCode -ne 0) {
    throw "Word COM export failed (exit $($child.ExitCode)): $errText"
  }
} finally {
  Remove-Item -LiteralPath $tmpWorker -Force -ErrorAction SilentlyContinue
}
