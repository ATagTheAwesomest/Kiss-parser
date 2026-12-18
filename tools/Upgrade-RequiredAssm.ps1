<#
Brings an existing "... REQUIRED ASSM.xlsx" up to the current layout, in place:

  1. Sheet1 gets room for more transmittals. The first workbooks held exactly 20 TL columns; once all 20 were named there was
     no orange "Column#" header left to type into. This widens Table1 to -TlColumns columns (default 350) and extends the
     orange / teal colouring to the new columns. A workbook that already has that many columns is left alone.
  2. A "Revision Train" tab is added after "Sequences by TL" when it is missing: every assembly, how many TLs it was issued on,
     and the chain of TLs (TL263 > TLR297). Rows issued more than once are amber. Built by formula from Table1, so it follows
     whatever is typed on Sheet1.

Your data, TL Notes and Exceptions are not touched. A copy of the file as it was goes into an "_old versions" folder next to it.
Close the workbook in Excel first. Needs Microsoft 365 Excel (LET / LAMBDA / FILTER).

Usage:  powershell -ExecutionPolicy Bypass -File Upgrade-RequiredAssm.ps1 -Path "C:\...\12345 REQUIRED ASSM.xlsx"
#>
param(
    [Parameter(Mandatory)][string]$Path,
    [int]$TlColumns = 350
)

$ErrorActionPreference = 'Stop'
$Path = (Resolve-Path -LiteralPath $Path).Path

# Same formula the Revision Train tab uses in every job: one row per distinct assembly (an R prefix is ignored), the TLs holding it in column order.
$revisionTrainFormula = @'
=IFERROR(LET(h,Table1[#Headers],d,Table1[#Data],use,(LEFT(h,2)="TL")*(BYCOL(d,LAMBDA(c,COUNTA(c)))>0),fh,FILTER(h,use),fd,FILTER(d,use),nd,MAP(fd,LAMBDA(v,IF(v="","",IF(UPPER(LEFT(v&"",1))="R",MID(v&"",2,20),v&"")))),all,TOCOL(nd),a,SORT(UNIQUE(FILTER(all,all<>""))),flag,MAKEARRAY(ROWS(a),COLUMNS(nd),LAMBDA(r,c,--ISNUMBER(XMATCH(INDEX(a,r),INDEX(nd,0,c))))),cnt,BYROW(flag,LAMBDA(z,SUM(z))),mx,MAX(1,MAX(cnt)),train,MAKEARRAY(ROWS(a),mx,LAMBDA(r,k,IFERROR(INDEX(FILTER(fh,INDEX(flag,r,0)=1),k),""))),VSTACK(HSTACK("Assembly","Times issued","Revisions","Latest TL","Revision train",IF(SEQUENCE(1,mx)=1,"Original","Rev "&(SEQUENCE(1,mx)-1))),HSTACK(a,cnt,cnt-1,BYROW(train,LAMBDA(z,LOOKUP(2,1/(z<>""),z))),BYROW(train,LAMBDA(z,TEXTJOIN(" > ",TRUE,z))),train))),"")
'@.Trim()

# the file as it is now, kept (only when something changes) before Excel touches it
$backupDir = Join-Path (Split-Path $Path) '_old versions'
New-Item -ItemType Directory -Force -Path $backupDir | Out-Null
$backup = Join-Path $backupDir ("{0} (before upgrade {1:yyyyMMdd-HHmmss}){2}" -f [IO.Path]::GetFileNameWithoutExtension($Path), (Get-Date), [IO.Path]::GetExtension($Path))
Copy-Item -LiteralPath $Path -Destination $backup

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$wb = $null
try {
    $wb = $xl.Workbooks.Open($Path)
    if ($wb.ReadOnly) { throw "The workbook opened read-only. Close it in Excel (or wait for OneDrive to finish syncing) and run this again." }
    $changed = $false; $saved = $false

    # --- 1. more TL columns on Sheet1 ---
    $ws = $wb.Worksheets.Item('Sheet1')
    $tbl = $ws.ListObjects.Item('Table1')
    $have = $tbl.ListColumns.Count
    if ($have -lt $TlColumns) {
        $first = $tbl.Range.Column
        $hdrRow = $tbl.HeaderRowRange.Row
        $lastRow = $tbl.Range.Row + $tbl.Range.Rows.Count - 1
        $oldLast = $first + $have - 1
        $newLast = $first + $TlColumns - 1
        $tbl.Resize($ws.Range($ws.Cells.Item($hdrRow, $first), $ws.Cells.Item($lastRow, $newLast)))
        for ($n = $have + 1; $n -le $TlColumns; $n++) { $ws.Cells.Item($hdrRow, $first + $n - 1).Value2 = "Column$n" }

        # look of the last old column carried across: header and data formats, the orange (unused) / teal (filled) colouring and the repeat-assembly highlight
        $ws.Range($ws.Cells.Item($hdrRow, $oldLast), $ws.Cells.Item($lastRow, $oldLast)).Copy() | Out-Null
        $ws.Range($ws.Cells.Item($hdrRow, $oldLast + 1), $ws.Cells.Item($lastRow, $newLast)).PasteSpecial(-4122) | Out-Null   # xlPasteFormats
        $w = $ws.Columns.Item($oldLast).ColumnWidth
        for ($c = $oldLast + 1; $c -le $newLast; $c++) { $ws.Columns.Item($c).ColumnWidth = $w }

        Write-Host "Sheet1: $have TL columns -> $TlColumns."
        $changed = $true
    }
    else { Write-Host "Sheet1: already has $have TL columns." }

    # --- 2. Revision Train tab ---
    $hasTrain = $false
    foreach ($s in $wb.Worksheets) { if ($s.Name -eq 'Revision Train') { $hasTrain = $true } }
    if (-not $hasTrain) {
        $after = $wb.Worksheets.Item('Sequences by TL')
        $rt = $wb.Worksheets.Add([Type]::Missing, $after)
        $rt.Name = 'Revision Train'
        $rt.Range('A1').Value2 = 'Revision Train'
        $rt.Range('A1').Font.Size = 16
        $rt.Range('A1').Font.Bold = $true
        $rt.Range('A2').Value2 = 'Every assembly and the TLs it was issued on, in TL column order (a REV TL is matched on its assembly number). Built automatically from Table1. Amber rows were issued more than once, which is a revision.'
        $rt.Range('A4').Formula2 = $revisionTrainFormula
        $rt.Range('A4:Z4').Font.Bold = $true
        $widths = 14, 12, 11, 11, 44
        for ($c = 0; $c -lt $widths.Count; $c++) { $rt.Columns.Item($c + 1).ColumnWidth = [double]$widths[$c] }
        $head = $rt.Range('A4:Z4').FormatConditions.Add(2, 0, '=A4<>""')
        $head.Interior.Color = 2500134
        $head.Font.Color = 16777215
        $rev = $rt.Range('A5:Z5000').FormatConditions.Add(2, 0, '=AND($A5<>"",$C5>0)')
        $rev.Interior.Color = 6740479
        $rev.Font.Color = 22428
        $rev.Font.Bold = $true
        $rt.Activate()
        $xl.ActiveWindow.SplitRow = 4
        $xl.ActiveWindow.SplitColumn = 1
        $xl.ActiveWindow.FreezePanes = $true
        $ws.Activate()
        Write-Host "Revision Train tab added."
        $changed = $true
    }
    else { Write-Host "Revision Train tab already there." }

    if ($changed) {
        $xl.CalculateFull()
        $wb.Save()
        $saved = $true
        Write-Host "Saved. The file as it was is in: $backup"
    }
    else { Write-Host "Nothing to change." }
}
finally {
    if ($wb) { $wb.Close($false) }
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    if (-not $saved) { Remove-Item -LiteralPath $backup -ErrorAction SilentlyContinue }   # nothing changed or the run failed: no point keeping a copy of the untouched file
}











