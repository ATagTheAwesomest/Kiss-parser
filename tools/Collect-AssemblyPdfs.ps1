<#
Collects assembly PDFs from a big job folder into one folder.

Searches the folder you pick (and every folder under it) for PDFs whose file name contains an 8-digit assembly number
(e.g. 52312003 in "52312003 Rev A.pdf"), and COPIES them into one output folder. Originals are never moved or changed.

  - Two pickers open: first the folder to search, then the folder to put the PDFs in.
  - A file that is the exact same PDF as one already collected is skipped. A different PDF with the same file name gets
    " (2)", " (3)" ... added so nothing is overwritten.
  - Prints a summary at the end: how many PDFs, which assembly numbers, and any number found more than once.
  - Optional: -Numbers 52312003,52312004 collects only those assemblies and reports which ones were not found.

Usage:  powershell -ExecutionPolicy Bypass -File Collect-AssemblyPdfs.ps1
        powershell -ExecutionPolicy Bypass -File Collect-AssemblyPdfs.ps1 -Numbers 52312003,52312004
#>
param(
    [string[]]$Numbers = @(),
    [string]$Source,
    [string]$Output
)

$ErrorActionPreference = 'Stop'

function Select-Folder ($description) {
    Add-Type -AssemblyName System.Windows.Forms
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = $description
    $dlg.ShowNewFolderButton = $true
    if ($dlg.ShowDialog() -ne 'OK') { return $null }
    return $dlg.SelectedPath
}

if (-not $Source) { Write-Host 'Pick the job folder to search...' -ForegroundColor Cyan; $Source = Select-Folder 'Folder to search (all subfolders are included)' }
if (-not $Source) { Write-Host 'No folder picked. Nothing done.' -ForegroundColor Yellow; return }
if (-not $Output) { Write-Host 'Pick the folder to put the PDFs in...' -ForegroundColor Cyan; $Output = Select-Folder 'Folder to copy the assembly PDFs into' }
if (-not $Output) { Write-Host 'No output folder picked. Nothing done.' -ForegroundColor Yellow; return }

$Source = (Resolve-Path -LiteralPath $Source).Path.TrimEnd('\')
New-Item -ItemType Directory -Force -Path $Output | Out-Null
$Output = (Resolve-Path -LiteralPath $Output).Path.TrimEnd('\')

$wanted = @($Numbers | ForEach-Object { $_ -split '[,\s;]+' } | Where-Object { $_ })
foreach ($n in $wanted) { if ($n -notmatch '^\d{8}$') { throw "'$n' is not an 8-digit assembly number." } }

Write-Host "Searching: $Source" -ForegroundColor Cyan
Write-Host "Copying to: $Output" -ForegroundColor Cyan
if ($wanted.Count) { Write-Host ("Only these assemblies: " + ($wanted -join ', ')) -ForegroundColor Cyan }

# the output folder is skipped when it sits inside the search folder, so a second run does not collect its own copies
$files = Get-ChildItem -LiteralPath $Source -Recurse -File -Filter *.pdf -ErrorAction SilentlyContinue |
    Where-Object { -not $_.FullName.StartsWith($Output + '\', [StringComparison]::OrdinalIgnoreCase) }

$copied = 0; $dupes = 0; $renamed = 0; $failed = 0
$byNumber = @{}      # number -> list of files copied
$hashes = @{}        # content hash -> true (identical PDFs collected once)
$log = New-Object System.Collections.Generic.List[string]

foreach ($f in $files) {
    $m = [regex]::Matches($f.BaseName, '(?<!\d)\d{8}(?!\d)')
    if ($m.Count -eq 0) { continue }
    $nums = @($m | ForEach-Object { $_.Value } | Select-Object -Unique)
    if ($wanted.Count -and -not ($nums | Where-Object { $wanted -contains $_ })) { continue }
    try {
        $hash = (Get-FileHash -LiteralPath $f.FullName -Algorithm SHA1).Hash
        if ($hashes.ContainsKey($hash)) {
            $dupes++; Write-Host "  same file already collected, skipped: $($f.Name)" -ForegroundColor DarkGray
            $log.Add("SKIPPED (identical)`t$($f.FullName)"); continue
        }
        $dest = Join-Path $Output $f.Name; $i = 2
        while (Test-Path -LiteralPath $dest) {
            $dest = Join-Path $Output ("{0} ({1}){2}" -f $f.BaseName, $i, $f.Extension); $i++
        }
        if ((Split-Path $dest -Leaf) -ne $f.Name) { $renamed++ }
        Copy-Item -LiteralPath $f.FullName -Destination $dest
        $hashes[$hash] = $true; $copied++
        foreach ($n in $nums) { if (-not $byNumber.ContainsKey($n)) { $byNumber[$n] = @() }; $byNumber[$n] += (Split-Path $dest -Leaf) }
        Write-Host "  $($f.Name)" -ForegroundColor Green
        $log.Add("COPIED`t$($f.FullName)`t$dest")
    } catch {
        $failed++; Write-Host "  FAILED: $($f.FullName) ($($_.Exception.Message))" -ForegroundColor Red
        $log.Add("FAILED`t$($f.FullName)`t$($_.Exception.Message)")
    }
}

if ($log.Count) {
    $logPath = Join-Path $Output ("_collect log {0:yyyyMMdd-HHmmss}.txt" -f (Get-Date))
    $log | Set-Content -LiteralPath $logPath -Encoding UTF8
}

Write-Host ''
Write-Host '---- Summary ----' -ForegroundColor Cyan
Write-Host "PDFs searched:            $($files.Count)"
Write-Host "PDFs copied:              $copied" -ForegroundColor Green
Write-Host "Identical copies skipped: $dupes"
Write-Host "Renamed (same name, different PDF): $renamed"
if ($failed) { Write-Host "Failed:                   $failed" -ForegroundColor Red }
Write-Host "Assembly numbers found:   $($byNumber.Count)"
$multi = @($byNumber.GetEnumerator() | Where-Object { $_.Value.Count -gt 1 } | Sort-Object Name)
if ($multi.Count) {
    Write-Host 'Numbers with more than one PDF:' -ForegroundColor Yellow
    foreach ($e in $multi) { Write-Host "  $($e.Name): $($e.Value.Count) files" -ForegroundColor Yellow }
}
if ($wanted.Count) {
    $missing = @($wanted | Where-Object { -not $byNumber.ContainsKey($_) })
    if ($missing.Count) { Write-Host ("NOT FOUND: " + ($missing -join ', ')) -ForegroundColor Red }
    else { Write-Host 'All requested assemblies were found.' -ForegroundColor Green }
}
