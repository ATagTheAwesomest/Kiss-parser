<#
.SYNOPSIS
    Professional KSS to Excel Nesting, Hardware Takeoff & Shop Management Engine.
    Includes Master BOM, PL/SHT/BPL Nesting, Profiles, Hardware & Fasteners, 
    Shop Assembly Views, Labor & Weld Aggregations, DXF Sorting Batch Generator,
    and A-Z Ordered Auto-Type Quantities Batch Generator.
#>

param(
    # Legacy behavior: write the transmittal over Finish/coating (D field 10) in the filtered .kss.
    # Default: Finish stays as received and the transmittal goes in the cost code / pay category slot (D field 13).
    [switch]$TransmittalInFinish,
    # Read part weight from KISS fields 14 (gross) / 15 (net) instead of the last numeric field on the line.
    [switch]$StandardWeight
)

$ErrorActionPreference = "Stop"

# Any unexpected error ends up here: one plain message instead of a red wall of text, and a hidden Excel is not left running.
trap {
    Microsoft.PowerShell.Utility\Write-Host ""
    Microsoft.PowerShell.Utility\Write-Host "  Something went wrong and the run stopped." -ForegroundColor Red
    Microsoft.PowerShell.Utility\Write-Host "  $($_.Exception.Message)" -ForegroundColor Red
    Microsoft.PowerShell.Utility\Write-Host "  (script line $($_.InvocationInfo.ScriptLineNumber))" -ForegroundColor DarkGray
    Microsoft.PowerShell.Utility\Write-Host "  Your .kss files were not changed. Take a screenshot of this window and send it to whoever maintains KISS." -ForegroundColor Yellow
    foreach ($xl in @($excel, $xlApp)) { if ($xl) { try { $xl.DisplayAlerts = $false; $xl.Quit() } catch { } } }
    Microsoft.PowerShell.Utility\Write-Host ""
    Microsoft.PowerShell.Utility\Read-Host "  Press Enter to close" | Out-Null
    exit 1
}

# --- EXCEL "BUSY" RETRY ---
# Excel answers any call that arrives while it is loading a file (a OneDrive file that is still downloading, a workbook that is
# recalculating) with "Call was rejected by callee" (RPC_E_CALL_REJECTED). Without this filter the script gives up on the first
# such answer; with it, COM waits a quarter second and asks again, for up to two minutes. Registered once for this window.
try {
    if (-not ('KissOleFilter' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
[ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IKissMessageFilter {
    [PreserveSig] int HandleInComingCall(int dwCallType, IntPtr hTaskCaller, int dwTickCount, IntPtr lpInterfaceInfo);
    [PreserveSig] int RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType);
    [PreserveSig] int MessagePending(IntPtr hTaskCallee, int dwTickCount, int dwPendingType);
}
public class KissOleFilter : IKissMessageFilter {
    [DllImport("Ole32.dll")] static extern int CoRegisterMessageFilter(IKissMessageFilter newFilter, out IKissMessageFilter oldFilter);
    public static void Register() { IKissMessageFilter old; CoRegisterMessageFilter(new KissOleFilter(), out old); }
    int IKissMessageFilter.HandleInComingCall(int t, IntPtr h, int tick, IntPtr info) { return 0; }
    int IKissMessageFilter.RetryRejectedCall(IntPtr h, int tick, int type) { return (type == 2 && tick < 120000) ? 250 : -1; }
    int IKissMessageFilter.MessagePending(IntPtr h, int tick, int type) { return 2; }
}
'@
    }
    [KissOleFilter]::Register()
}
catch { }

# Opens a workbook read-only and waits until Excel has really finished loading it. A file kept in OneDrive "on demand" is read
# once first so it is downloaded before Excel asks for it (Excel otherwise hands back a half-loaded workbook).
function Open-WorkbookReady {
    param($Excel, [string]$Path, [bool]$ReadOnly = $true)
    try { $buf = New-Object byte[] 65536; $fs = [System.IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite'); try { while ($fs.Read($buf, 0, $buf.Length) -gt 0) { } } finally { $fs.Dispose() } } catch { }
    $wb = $Excel.Workbooks.Open($Path, 0, $ReadOnly)
    $deadline = (Get-Date).AddSeconds(60)
    while ($true) {
        $loaded = $false
        try { $loaded = ($wb.Worksheets.Count -gt 0 -and "$($wb.Name)") } catch { }
        if ($loaded -or (Get-Date) -gt $deadline) { break }
        Start-Sleep -Milliseconds 300
    }
    return $wb
}

# --- COLORED CONSOLE OUTPUT ---
# Menus and prompts are colored so a new operator can scan them: cyan frames, yellow titles,
# green [X] choices and prompts, gray examples. Calls that pass their own color are left alone.
$script:FrameState = 0   # 0 = none, 1 = just printed an opening ==== line, 2 = just printed the title
function Write-Host {
    [CmdletBinding()]
    param(
        [Parameter(Position = 0, ValueFromRemainingArguments = $true)]$Object,
        [switch]$NoNewline,
        $Separator = ' ',
        [System.ConsoleColor]$ForegroundColor,
        [System.ConsoleColor]$BackgroundColor
    )
    if ($PSBoundParameters.ContainsKey('ForegroundColor') -or $PSBoundParameters.ContainsKey('BackgroundColor') -or $NoNewline) {
        Microsoft.PowerShell.Utility\Write-Host @PSBoundParameters
        return
    }
    $text = ($Object | ForEach-Object { "$_" }) -join $Separator
    $state = $script:FrameState
    $script:FrameState = 0
    if ($text -match '^=+$') {
        if ($state -eq 0) { $script:FrameState = 1 }
        Microsoft.PowerShell.Utility\Write-Host $text -ForegroundColor Cyan
    }
    elseif ($state -eq 1 -and $text.Trim()) {
        $script:FrameState = 2
        Microsoft.PowerShell.Utility\Write-Host $text -ForegroundColor Yellow
    }
    elseif ($text -match '^(\s*)(\[[^\]]+\]\w*)(.*)$') {
        Microsoft.PowerShell.Utility\Write-Host $Matches[1] -NoNewline
        Microsoft.PowerShell.Utility\Write-Host $Matches[2] -ForegroundColor Green -NoNewline
        $rest = $Matches[3]
        if ($rest -match '^(.*?)(\(default[^)]*\))(.*)$') {
            Microsoft.PowerShell.Utility\Write-Host $Matches[1] -NoNewline
            Microsoft.PowerShell.Utility\Write-Host $Matches[2] -ForegroundColor Yellow -NoNewline
            Microsoft.PowerShell.Utility\Write-Host $Matches[3]
        }
        else { Microsoft.PowerShell.Utility\Write-Host $rest }
    }
    elseif ($text -match '^\s*(Example|Files|Sheets|Note)\b') {
        Microsoft.PowerShell.Utility\Write-Host $text -ForegroundColor DarkGray
    }
    elseif ($text -match '^\s*(Use for|-\s)') {
        Microsoft.PowerShell.Utility\Write-Host $text -ForegroundColor Gray
    }
    elseif ($text -match '^\s*(WITH |Simple list)') {
        Microsoft.PowerShell.Utility\Write-Host $text -ForegroundColor Yellow
    }
    else {
        Microsoft.PowerShell.Utility\Write-Host $text
    }
}

function Read-Host {
    param([Parameter(Position = 0)][string]$Prompt)
    if ($Prompt) { Microsoft.PowerShell.Utility\Write-Host "${Prompt}: " -ForegroundColor Green -NoNewline }
    Microsoft.PowerShell.Utility\Read-Host
}

# --- SCREEN HELPERS ---
$script:OutputFiles = [System.Collections.Generic.List[string]]::new()
function Add-OutputFile ([string]$Path) {
    if ($Path -and -not $script:OutputFiles.Contains($Path)) { $script:OutputFiles.Add($Path) }
}

function Write-Section ([string]$Title) {
    Write-Host ""
    Write-Host ("=" * 56)
    Write-Host "  $Title"
    Write-Host ("=" * 56)
}

# --- MAIN MENU (centered, bold / italic / colors; falls back to plain colors where the console has no ANSI support) ---
$script:UseAnsi = $false
function Enable-AnsiConsole {
    try {
        if ($Host.Name -ne 'ConsoleHost') { return $false }
        if ($env:WT_SESSION) { return $true }
        if (-not ('Kiss.Con' -as [type])) {
            Add-Type -Namespace Kiss -Name Con -MemberDefinition '[DllImport("kernel32.dll")] public static extern IntPtr GetStdHandle(int n); [DllImport("kernel32.dll")] public static extern bool GetConsoleMode(IntPtr h, out int m); [DllImport("kernel32.dll")] public static extern bool SetConsoleMode(IntPtr h, int m);'
        }
        $h = [Kiss.Con]::GetStdHandle(-11); $mode = 0
        if (-not [Kiss.Con]::GetConsoleMode($h, [ref]$mode)) { return $false }
        return [Kiss.Con]::SetConsoleMode($h, ($mode -bor 4))
    }
    catch { return $false }
}

# One styled piece of a line: @(text, color, 'b' bold / 'i' italic / 'bi' both)
function Write-Styled ($Segments) {
    $ansi = @{ Black = 30; DarkBlue = 34; DarkGreen = 32; DarkCyan = 36; DarkRed = 31; DarkMagenta = 35; DarkYellow = 33; Gray = 37; DarkGray = 90; Blue = 94; Green = 92; Cyan = 96; Red = 91; Magenta = 95; Yellow = 93; White = 97 }
    $esc = [string][char]27
    foreach ($seg in $Segments) {
        $text = [string]$seg[0]; $color = if ($seg.Count -gt 1 -and $seg[1]) { [string]$seg[1] } else { 'Gray' }
        $style = if ($seg.Count -gt 2) { [string]$seg[2] } else { '' }
        if ($script:UseAnsi) {
            $codes = @($ansi[$color]); if ($style -match 'b') { $codes += 1 }; if ($style -match 'i') { $codes += 3 }
            Microsoft.PowerShell.Utility\Write-Host ("$esc[" + ($codes -join ';') + "m$text$esc[0m") -NoNewline
        }
        else { Microsoft.PowerShell.Utility\Write-Host $text -ForegroundColor $color -NoNewline }
    }
    Microsoft.PowerShell.Utility\Write-Host ""
}

# Centers a line (made of styled segments) on a screen $Width wide
function Write-CenteredStyled ($Segments, [int]$Width) {
    $len = 0; foreach ($seg in $Segments) { $len += ([string]$seg[0]).Length }
    $pad = [Math]::Max(0, [int][Math]::Floor(($Width - $len) / 2))
    Write-Styled (@(, @((' ' * $pad), 'Gray')) + @($Segments))
}

function Get-ScreenWidth {
    try { return [Math]::Max(60, [int]$Host.UI.RawUI.WindowSize.Width) } catch { return 100 }
}

# Draws the main menu and returns '1', '2', '3' or 'Q'. Menu text is a block (62 wide) centered on the screen; every
# entry has a colored key, a bold title, an italic explanation underneath and a colored tag on the right.
function Show-MainMenu ([string]$Status) {
    $script:UseAnsi = Enable-AnsiConsole
    $items = @(
        @{ Key = '1'; Title = 'Build the job paperwork'; Tag = 'MOST USED'; TagColor = 'Green';
           Lines = @('Reads the .kss files from Tekla and builds the BOM workbook,', 'folder labels, work orders, QPR sheets and the ProNest scripts.') },
        @{ Key = 'U'; Title = 'Update a job already built'; Tag = 'NEW TL / REV'; TagColor = 'Magenta';
           Lines = @('A TL or revision came in: shows what is new, changed or', 'removed and keeps your edits. Folders, work orders etc. follow.') },
        @{ Key = '2'; Title = 'Soundwall post schedule'; Tag = 'CSV'; TagColor = 'Cyan';
           Lines = @('Turns a post-schedule CSV into a KSS file and the same', 'workbook, so soundwall jobs follow the same path.') },
        @{ Key = '3'; Title = 'New blank Required Assm workbook'; Tag = 'TEMPLATE'; TagColor = 'Yellow';
           Lines = @('Writes the empty Required Assm file (TL entry, TL Notes,', 'Exceptions) to fill in for a new job. No .kss needed.') },
        @{ Key = 'H'; Title = 'Getting started guide'; Tag = 'HELP'; TagColor = 'Magenta';
           Lines = @('Opens the step-by-step guide for first-time users.') },
        @{ Key = 'Q'; Title = 'Quit'; Tag = ''; TagColor = 'DarkGray'; Lines = @() }
    )
    while ($true) {
        try { Clear-Host } catch { }
        $w = Get-ScreenWidth; $block = 62; $left = [Math]::Max(0, [int][Math]::Floor(($w - $block) / 2)); $ind = ' ' * $left
        Write-Host ""
        Write-CenteredStyled @(, @(('=' * $block), 'DarkCyan')) $w
        Write-Host ""
        Write-CenteredStyled @(, @('K   I   S   S', 'Cyan', 'b')) $w
        Write-CenteredStyled @(, @('KSS nesting, hardware and shop management', 'Gray', 'i')) $w
        Write-Host ""
        Write-CenteredStyled @(, @(('=' * $block), 'DarkCyan')) $w
        Write-Host ""
        Write-CenteredStyled @(, @('What would you like to do?', 'Yellow', 'b')) $w
        Write-Host ""
        foreach ($it in $items) {
            $titleText = "[$($it.Key)]  $($it.Title)"
            $gap = [Math]::Max(1, $block - 2 - $titleText.Length - $it.Tag.Length)
            $keyColor = if ($it.Key -eq 'Q') { 'DarkGray' } else { 'Green' }
            Write-Styled @(@(($ind + '  '), 'Gray'), @("[$($it.Key)]", $keyColor, 'b'), @('  ', 'Gray'), @($it.Title, 'White', 'b'), @((' ' * $gap), 'Gray'), @($it.Tag, $it.TagColor, 'b'))
            foreach ($ln in $it.Lines) { Write-Styled @(, @("$ind        $ln", 'DarkGray', 'i')) }
            Write-Host ""
        }
        Write-CenteredStyled @(, @(('-' * $block), 'DarkGray')) $w
        Write-CenteredStyled @(@('Type a letter or number, then press ', 'DarkGray', 'i'), @('Enter', 'Yellow', 'b'), @('.  Just Enter = 1', 'DarkGray', 'i')) $w
        Write-CenteredStyled @(, @("Folder: $((Get-Location).Path)", 'DarkGray')) $w
        if ($Status) { Write-CenteredStyled @(, @($Status, 'DarkGreen')) $w }
        Write-Host ""
        Microsoft.PowerShell.Utility\Write-Host (' ' * ([Math]::Max(0, $left + 2)) + '> ') -ForegroundColor Green -NoNewline
        $answer = (Microsoft.PowerShell.Utility\Read-Host).Trim().ToUpper()
        if ($answer -eq '') { return '1' }
        if ($answer -in @('1', '2', '3', 'U', 'Q')) { return $answer }
        if ($answer -eq 'H') {
            $guide = Join-Path (Split-Path -Parent $PSScriptRoot) 'docs\GETTING-STARTED.md'
            try { Start-Process -FilePath $guide } catch { $Status = "Could not open the guide: $guide" }
            continue
        }
        $Status = "'$answer' is not on the list. Pick 1, 2, 3, U, H or Q."
    }
}

# --- FIRST-RUN / EVERY-RUN CHECK ---
# Looks at what the script needs and fixes what it can by itself (unblocking downloaded files, folder write test).
# Excel cannot be installed from here, so that case stops with plain instructions instead of a stack trace.
function Test-KissEnvironment {
    $problems = [System.Collections.Generic.List[string]]::new()
    Write-Section "KISS - checking this computer"

    # Windows + PowerShell
    if ($env:OS -ne 'Windows_NT') { $problems.Add("This tool only runs on Windows (it drives Microsoft Excel).") }
    $psv = $PSVersionTable.PSVersion
    if ($psv.Major -lt 5 -or ($psv.Major -eq 5 -and $psv.Minor -lt 1)) {
        $problems.Add("Windows PowerShell 5.1 or newer is needed (this is $psv). Run Windows Update, then try again.")
    }
    else { Write-Host "  [OK] PowerShell $psv" }

    # Script permission: Start-KISS.bat runs this for this window only; nothing on the PC is changed
    Write-Host "  [OK] Script permission: $(Get-ExecutionPolicy) (no change made to the PC)"

    # Files downloaded from the internet or a zip are 'blocked' by Windows; unblock the tools quietly
    $toolsDir = $PSScriptRoot
    if ($toolsDir) {
        $unblocked = 0
        foreach ($f in @(Get-ChildItem -LiteralPath $toolsDir -Filter *.ps1 -File -ErrorAction SilentlyContinue)) {
            if (Get-Item -LiteralPath $f.FullName -Stream Zone.Identifier -ErrorAction SilentlyContinue) {
                try { Unblock-File -LiteralPath $f.FullName -ErrorAction Stop; $unblocked++ } catch { }
            }
        }
        if ($unblocked -gt 0) { Write-Host "  [OK] Unblocked $unblocked downloaded script file(s)" }
    }

    # Can we write the results here?
    $here = (Get-Location).Path
    $probe = Join-Path $here ".kiss-write-test.tmp"
    try {
        [System.IO.File]::WriteAllText($probe, "x")
        Remove-Item -LiteralPath $probe -Force -ErrorAction SilentlyContinue
        Write-Host "  [OK] Can save files in: $here"
    }
    catch { $problems.Add("KISS cannot save files in this folder: $here`n       Run it from a normal folder (for example the jobs folder), not from Program Files or a read-only drive.") }

    # Excel (the engine builds every workbook through Excel)
    $xlType = $null
    try { $xlType = [type]::GetTypeFromProgID('Excel.Application') } catch { }
    if (-not $xlType) {
        $problems.Add("Microsoft Excel (the desktop app) was not found. Install Microsoft 365 / Office with Excel, sign in once, then run KISS again. Excel on the web or the Microsoft Store 'Excel' viewer will not work.")
    }
    else {
        $xl = $null
        try {
            $xl = New-Object -ComObject Excel.Application
            Write-Host "  [OK] Microsoft Excel $($xl.Version)"
        }
        catch { $problems.Add("Excel is installed but would not start ($($_.Exception.Message)).`n       Open Excel once by hand, sign in or accept the license prompt, close it, then run KISS again.") }
        finally {
            if ($xl) {
                try { $xl.Quit() } catch { }
                try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null } catch { }
            }
        }
    }

    if ($problems.Count -gt 0) {
        Write-Host ""
        foreach ($p in $problems) { Write-Host "  [X] $p" -ForegroundColor Red }
        Write-Host ""
        Write-Host "  Fix the above and run KISS again. Nothing else needs to be installed." -ForegroundColor Yellow
        Microsoft.PowerShell.Utility\Read-Host "  Press Enter to close" | Out-Null
        exit 1
    }
    Write-Host ""
    Write-Host "  Everything KISS needs is in place. No extra modules or installs are required." -ForegroundColor Green
}

# --- HELPER FUNCTIONS ---
function Write-Log ($Message, $Color = "Cyan") {
    $timestamp = Get-Date -Format "HH:mm:ss.fff"
    Write-Host "[$timestamp] $Message" -ForegroundColor $Color
}

function Get-OleColor ($r, $g, $b) {
    return $r + ($g * 256) + ($b * 65536)
}

function Get-ExcelColumnLetter ($columnNumber) {
    $letters = ""
    $value = [int]$columnNumber

    while ($value -gt 0) {
        $value--
        $remainder = $value % 26
        $letters = [char][int](65 + $remainder) + $letters
        $value = [Math]::Floor($value / 26)
    }

    return $letters
}

function Get-DecimalThickness ($sizeStr) {
    if (-not $sizeStr) { return 0.0 }
    $cleanSize = $sizeStr.Trim().ToUpper()

    # Check for Gauge format (e.g., 10GA, 14GA)
    if ($cleanSize -match '^(\d+)\s*GA') {
        $gaNum = $Matches[1]
        switch ($gaNum) {
            '3'  { return 0.2391 }
            '4'  { return 0.2242 }
            '5'  { return 0.2092 }
            '6'  { return 0.1943 }
            '7'  { return 0.1793 }
            '8'  { return 0.1644 }
            '9'  { return 0.1495 }
            '10' { return 0.1345 }
            '11' { return 0.1196 }
            '12' { return 0.1046 }
            '13' { return 0.0897 }
            '14' { return 0.0747 }
            '15' { return 0.0673 }
            '16' { return 0.0598 }
            '18' { return 0.0478 }
            '20' { return 0.0359 }
            '22' { return 0.0299 }
            '24' { return 0.0239 }
            '26' { return 0.0179 }
            default { return 0.0 }
        }
    }

    $token = if ($cleanSize -match '^[xX]') { $cleanSize } else { ($cleanSize -split '[xX]')[0].Trim() }
    $token = $token.Trim()
    if (-not $token) { return 0.0 }

    $val = 0.0
    if ([decimal]::TryParse($token, [ref]$val)) {
        return $val
    }

    if ($token -match '^(\d+)\s*(?:-|\s+)\s*(\d+)/(\d+)$') {
        $whole = [decimal]$Matches[1]
        $num = [decimal]$Matches[2]
        $den = [decimal]$Matches[3]
        if ($den -ne 0) { return $whole + ($num / $den) }
    }
    elseif ($token -match '^(\d+)\s+(\d+)/(\d+)$') {
        $whole = [decimal]$Matches[1]
        $num = [decimal]$Matches[2]
        $den = [decimal]$Matches[3]
        if ($den -ne 0) { return $whole + ($num / $den) }
    }
    elseif ($token -match '^(\d+)/(\d+)$') {
        $num = [decimal]$Matches[1]
        $den = [decimal]$Matches[2]
        if ($den -ne 0) { return $num / $den }
    }

    return 0.0
}

function Format-DecimalThickness ($dec) {
    if ($dec -eq 0) { return "0" }
    $str = $dec.ToString("0.###")
    if ($str.StartsWith("0.")) {
        $str = $str.Substring(1)
    }
    return $str
}

function Format-ThicknessFolder ($dec) {
    if ($dec -eq 0) { return "0" }
    return $dec.ToString("0.###")
}

function Escape-BatchText ($text) {
    if ($null -eq $text) { return "" }
    $value = [string]$text
    return ($value -replace '([&|<>\^%])', '^$1')
}

function ConvertTo-SendKeysText ($text) {
    if ($null -eq $text) { return "" }
    $value = [string]$text
    $result = [System.Text.StringBuilder]::new()

    foreach ($ch in $value.ToCharArray()) {
        switch ($ch) {
            '+' { [void]$result.Append('{+}') }
            '^' { [void]$result.Append('{^}') }
            '%' { [void]$result.Append('{%}') }
            '~' { [void]$result.Append('{~}') }
            '(' { [void]$result.Append('{(}') }
            ')' { [void]$result.Append('{)}') }
            '{' { [void]$result.Append('{{}') }
            '}' { [void]$result.Append('{}}') }
            default { [void]$result.Append($ch) }
        }
    }

    return $result.ToString().Replace("'", "''")
}

function Get-MaterialCategory ($shape, $partMark, $description, $size) {
    $s = if ($shape) { $shape.Trim().ToUpper() } else { "" }
    $d = if ($description) { $description.Trim().ToUpper() } else { "" }
    $m = if ($partMark) { $partMark.Trim().ToLower() } else { "" }
    $sz = if ($size) { $size.Trim().ToUpper() } else { "" }

    # 1. Hardware & Fasteners Detection
    if ($s -match '^(HS|MB|AB|WA|WS|NUT|WASHER|BOLT)$' -or 
        $d -match '(NUT|WASHER|BOLT|ANCHOR|ROD|STUD|FIELD|SHOP)' -or
        $m -match '^(nut|washer|bolt|anchor)' -or
        $sz -match '(NUT|WASHER|HEAVY_HEX)' -or
        ($s -eq "" -and $sz -match '^HSB\b')) {          # loose bolt rows with no shape field (sample job: "HSB 3/4x1-3/4 A325")
        return "Hardware"
    }

    # 2. Plate & Sheetmetal Detection
    if ($s -match '^(PL|SHT|BPL|PLATE|SHEET|CP|AR|UM|T1)$') {
        return "Plate"
    }

    # 3. Rolled Structural Profiles
    return "Profile"
}


# --- SOUNDWALL CSV IMPORT HELPERS ---
function ConvertTo-DecimalFeet ($str) {
    if (-not $str) { return 0.0 }
    $s = $str.Trim().Replace('"', '')
    if ($s -match "^(\d+)'-(\d+(?:\s+\d+/\d+)?)$") {
        $feet = [decimal]$Matches[1]
        $inchPart = $Matches[2]
        $inches = 0.0
        if ($inchPart -match '^(\d+)\s+(\d+)/(\d+)$') {
            $inches = [decimal]$Matches[1] + ([decimal]$Matches[2] / [decimal]$Matches[3])
        }
        else {
            [decimal]::TryParse($inchPart, [ref]$inches) | Out-Null
        }
        return $feet + ($inches / 12)
    }

    $val = 0.0
    if ([decimal]::TryParse($s, [ref]$val)) {
        if ($val -gt 100) {
            # KISS exports most raw structural lengths in millimeters, not feet.
            return $val / 304.8
        }
        return $val / 12.0
    }

    return 0.0
}

function Get-ShapePrefix ($sizeStr) {
    if ($sizeStr -match '^([A-Za-z]+)') { return $Matches[1].ToUpper() }
    return "PROFILE"
}

function Get-WShapeUnitWeight ($sizeStr, $lengthStr) {
    # AISC designations encode nominal weight/ft after the "X" (e.g. W8X24 = 24 lbs/ft)
    $wtPerFt = 0.0
    if ($sizeStr -match '[Xx](\d+(?:\.\d+)?)\s*$') {
        $wtPerFt = [decimal]$Matches[1]
    }
    $lengthFt = ConvertTo-DecimalFeet $lengthStr
    return [Math]::Round($wtPerFt * $lengthFt, 2)
}

function Get-QtyAndSize ($str) {
    $s = $str.Trim()
    $qty = 1
    if ($s -match '^\((\d+)\)\s*(.+)$') {
        $qty = [int]$Matches[1]
        $s = $Matches[2].Trim()
    }
    return [PSCustomObject]@{ Qty = $qty; Size = $s }
}

function Get-FlatPlateUnitWeight ($sizeStr, $lengthStr) {
    $clean = $sizeStr -replace '"', ''
    $tokens = $clean -split '[xX]' | ForEach-Object { $_.Trim() } | Where-Object { $_ }
    if ($tokens.Count -lt 2) { return 0.0 }
    $thick = Get-DecimalThickness $tokens[0]
    $width = Get-DecimalThickness $tokens[1]
    $lengthIn = if ($tokens.Count -ge 3) { Get-DecimalThickness $tokens[2] } else { (ConvertTo-DecimalFeet $lengthStr) * 12 }
    $steelDensity = 0.2836 # lbs per cubic inch
    return [Math]::Round($thick * $width * $lengthIn * $steelDensity, 2)
}

$script:PartMarkRegistry = @{}
function Get-OrCreatePartMark ($prefix, $key) {
    if (-not $script:PartMarkRegistry.ContainsKey($prefix)) {
        $script:PartMarkRegistry[$prefix] = @{ Counter = 0; Map = @{} }
    }
    $reg = $script:PartMarkRegistry[$prefix]
    if ($reg.Map.ContainsKey($key)) { return $reg.Map[$key] }
    $reg.Counter++
    $mark = "$prefix$($reg.Counter)"
    $reg.Map[$key] = $mark
    return $mark
}

function Select-CsvFile {
    $csvFiles = @(Get-ChildItem -Filter "*.csv" -File | Sort-Object Name)
    Write-Host ""
    Write-Host "========================================================"
    Write-Host "  Select a Soundwall CSV File"
    Write-Host "========================================================"
    $i = 1
    foreach ($f in $csvFiles) {
        Write-Host " [$i] $($f.Name)"
        $i++
    }
    $browseOption = $i
    Write-Host " [$browseOption] Browse for a CSV file..."
    Write-Host ""

    $choice = Read-Host "Enter selection"
    $choiceNum = 0
    if (-not [int]::TryParse($choice, [ref]$choiceNum)) { return $null }

    if ($choiceNum -eq $browseOption) {
        Add-Type -AssemblyName System.Windows.Forms | Out-Null
        $dialog = New-Object System.Windows.Forms.OpenFileDialog
        $dialog.Filter = "CSV Files (*.csv)|*.csv|All Files (*.*)|*.*"
        $dialog.InitialDirectory = (Get-Location).Path
        $dialog.Title = "Select Soundwall CSV File"
        if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            return $dialog.FileName
        }
        return $null
    }
    elseif ($choiceNum -ge 1 -and $choiceNum -le $csvFiles.Count) {
        return $csvFiles[$choiceNum - 1].FullName
    }
    return $null
}

# --- TRANSMITTAL (TL) HELPERS & KSS FILE PICKER ---
function Get-TransmittalFromName ($name) {
    if ($name -match '(?i)(?<![A-Za-z])TL[\s_-]?(\d+)') { return "TL$($Matches[1])" }
    return ""
}

function ConvertTo-TransmittalTag ($text) {
    if (-not $text) { return "" }
    $t = $text.Trim().ToUpper()
    if ($t -match '^TL[\s_-]?(\d+)$') { return "TL$($Matches[1])" }
    if ($t -match '^\d+$') { return "TL$t" }
    return ($t -replace '\s', '')
}

# --- REQUIRED ASSM WORKBOOK (the run filter, the TL / sequence info, the Exceptions and the folder labels) ---
# Looks for a "... REQUIRED ASSM.xlsx" in the current folder. Its Sheet1 has one column per transmittal:
# TL name in the "TL Name" row, the AFCO assembly numbers underneath, and optional "Paint / TL Details" and
# "Due Date" rows above. A REV transmittal is named TLR####. Each transmittal + sequence (folder) becomes one 3.5" x 1.125" label.
function Select-RequiredAssmFile {
    param(
        [string[]]$ExtraFolders = @(),
        [string]$NamePattern = '(?i)required[\s_-]*assm',
        [string]$ExcludePattern = '',
        [string]$Heading = 'Required Assm workbook',
        [string]$Noun = 'Required Assm workbooks',
        [string]$SkipText = 'Skip (no workbook: all assemblies, or type your own list)'
    )

    # Where to look: working folder, its jobs folder, the folders of the chosen .kss files, the KISS jobs folder, then common spots.
    $roots = @()
    $roots += (Get-Location).Path
    $roots += (Join-Path (Get-Location).Path 'jobs')
    $roots += $ExtraFolders
    if ($PSScriptRoot) { $roots += (Join-Path (Split-Path -Parent $PSScriptRoot) 'jobs') }
    foreach ($sub in 'Downloads', 'Desktop', 'Documents') {
        if ($env:USERPROFILE) { $roots += (Join-Path $env:USERPROFILE $sub) }
    }
    $roots = @($roots | Where-Object { $_ -and (Test-Path -LiteralPath $_ -PathType Container) } |
        ForEach-Object { (Resolve-Path -LiteralPath $_).Path } | Select-Object -Unique)

    $root = (Get-Location).Path
    $found = @()
    foreach ($r in $roots) {
        $depth = if ($env:USERPROFILE -and $r.StartsWith($env:USERPROFILE, [StringComparison]::OrdinalIgnoreCase) -and -not $r.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { 0 } else { 2 }
        $found += @(Get-ChildItem -LiteralPath $r -Filter *.xlsx -File -Recurse -Depth $depth -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -notlike '~$*' -and $_.DirectoryName -notmatch '\\_old versions(\\|$)' -and $_.Name -match $NamePattern -and (-not $ExcludePattern -or $_.Name -notmatch $ExcludePattern) })
    }
    $files = @($found | Sort-Object FullName -Unique | Sort-Object LastWriteTime -Descending | Select-Object -First 9)
    Write-Section $Heading
    if ($files.Count -gt 0) {
        Write-Host "Found these $Noun (newest first):"
        for ($i = 0; $i -lt $files.Count; $i++) {
            $f = $files[$i]
            $where = $f.DirectoryName
            if ($where.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { $where = '.' + $where.Substring($root.Length) }
            Write-Host ("  [{0}] {1}   ({2:M/d/yy h:mm tt}, {3})" -f ($i + 1), $f.Name, $f.LastWriteTime, $where)
        }
    }
    else {
        Write-Host "No $Noun found nearby."
    }
    Write-Host "  [B] Browse for a file..."
    Write-Host "  [0] $SkipText"
    $dflt = if ($files.Count -gt 0) { "1" } else { "0" }

    while ($true) {
        $pick = (Read-Host "Which file? (default: $dflt)").Trim()
        if ($pick -eq '') { $pick = $dflt }
        if ($pick -match '^(0|n|no|s|skip)$') { return $null }
        if ($pick -match '^(b|browse)$') {
            try {
                Add-Type -AssemblyName System.Windows.Forms | Out-Null
                $dialog = New-Object System.Windows.Forms.OpenFileDialog
                $dialog.Filter = "Excel workbooks (*.xlsx)|*.xlsx|All Files (*.*)|*.*"
                $dialog.InitialDirectory = $root
                $dialog.Title = "Select the $Heading"
                if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { return $dialog.FileName }
                Write-Host "  Nothing picked." -ForegroundColor Yellow
            }
            catch { Write-Host "  The file picker could not open: $($_.Exception.Message)" -ForegroundColor Yellow }
            continue
        }
        if ($pick -match '^\d+$' -and [int]$pick -ge 1 -and [int]$pick -le $files.Count) { return $files[[int]$pick - 1].FullName }
        Write-Host "  Pick a number from the list, B to browse, or 0 to skip." -ForegroundColor Yellow
    }
}

# Reads the workbook in a short-lived Excel of its own so the assembly filter can be built before the main run's Excel starts.
function Read-RequiredAssmStandalone ([string]$Path) {
    $xl = $null
    try {
        $xl = New-Object -ComObject Excel.Application
        $xl.Visible = $false
        $xl.DisplayAlerts = $false
        return @(Read-RequiredAssm -Excel $xl -Path $Path | Where-Object { $_ })
    }
    finally {
        if ($xl) {
            try { $xl.Quit() } catch { }
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
        }
    }
}

# The Required Assm workbook IS the assembly filter: turns each transmittal column of Sheet1 into one line of the
# whitelist text that Parse-AssemblyWhitelist understands ("TL1296 51311000 51311001 ..."). Only transmittals whose .kss
# is in this run are used. A REV transmittal (TLR####) is written with the R prefix and goes last, so its assemblies
# replace the same assemblies from earlier transmittals.
# Returns Text, per-TL counts (Used), workbook TLs that are not in this run (NotInRun) and run TLs that are not in the workbook (NotInWorkbook).
function Get-WorkbookAssemblyFilter {
    param($WorkbookTLs, [string[]]$RunTLs = @())

    $runNums = @($RunTLs | Where-Object { $_ } | ForEach-Object { [int]($_ -replace '\D', '0') })
    $inRun = @($WorkbookTLs | Where-Object { $runNums.Count -eq 0 -or $runNums -contains [int]$_.Number })
    $lines = [System.Collections.Generic.List[string]]::new()
    $used = [System.Collections.Generic.List[object]]::new()
    foreach ($tl in @($inRun | Sort-Object @{ Expression = { [bool]$_.IsRev } }, Number)) {
        $prefix = if ($tl.IsRev) { 'R' } else { '' }
        $names = [System.Collections.Generic.List[string]]::new()
        foreach ($seq in @($tl.Sequences)) {
            foreach ($a in @($tl.SeqAssemblies[$seq] | Sort-Object)) { $names.Add("$prefix$a") }
        }
        if ($names.Count -eq 0) { continue }
        $lines.Add("TL$($tl.Number) " + ($names -join ' '))
        $used.Add([PSCustomObject]@{ TL = $tl.TL; IsRev = [bool]$tl.IsRev; Count = $names.Count })
    }
    $workbookNums = @($WorkbookTLs | ForEach-Object { [int]$_.Number })
    return [PSCustomObject]@{
        Text          = ($lines -join "`n")
        Used          = @($used)
        AssemblyCount = [int](($used | Measure-Object -Property Count -Sum).Sum)
        NotInRun      = @($WorkbookTLs | Where-Object { $runNums.Count -gt 0 -and $runNums -notcontains [int]$_.Number } | ForEach-Object { $_.TL })
        NotInWorkbook = @($RunTLs | Where-Object { $_ -and $workbookNums -notcontains [int]($_ -replace '\D', '0') })
    }
}

# Date cells come back from Excel as OLE doubles; typed text is kept as typed.
function ConvertTo-DueText ($d) {
    if ($d -is [double]) { return [DateTime]::FromOADate($d).ToString('M/d/yy') }
    return ("$d").Trim()
}

# "Exceptions" tab of the Required Assm workbook: ASSM-specific overrides of the sequence's Paint / Details, Explanation
# and Due Date. $Vals is the tab's cells as a 2-D array (Excel Value2). Only the three Override columns are read
# (the Default / Effective columns are formulas); an ASSM with no override filled in "uses default" and is ignored.
# Returns @{ Map = digits -> { Assembly; Paint; Explanation; DueDate }; Duplicates = digits listed more than once }.
function Read-ExceptionsFromArray ($Vals) {
    $map = @{}
    $dups = [System.Collections.Generic.List[string]]::new()
    if ($Vals -isnot [System.Array] -or $Vals.Rank -ne 2) { return [PSCustomObject]@{ Map = $map; Duplicates = @() } }
    $r0 = $Vals.GetLowerBound(0); $r1 = $Vals.GetUpperBound(0)
    $c0 = $Vals.GetLowerBound(1); $c1 = $Vals.GetUpperBound(1)
    $hr = -1; $asmCol = -1
    for ($r = $r0; $r -le $r1 -and $hr -lt 0; $r++) {
        for ($c = $c0; $c -le $c1; $c++) {
            if (("$($Vals[$r, $c])").Trim() -match '^(?i)ASSM(\s*Number)?$') { $hr = $r; $asmCol = $c; break }
        }
    }
    if ($hr -lt 0) { return [PSCustomObject]@{ Map = $map; Duplicates = @() } }
    $paintCol = -1; $explCol = -1; $dueCol = -1
    for ($c = $c0; $c -le $c1; $c++) {
        $h = ("$($Vals[$hr, $c])").Trim()
        if ($h -match '(?i)^override\s*paint|^override\s*coating') { $paintCol = $c }
        elseif ($h -match '(?i)^override\s*expl') { $explCol = $c }
        elseif ($h -match '(?i)^override\s*due') { $dueCol = $c }
    }
    for ($r = $hr + 1; $r -le $r1; $r++) {
        $digits = ("$($Vals[$r, $asmCol])").Trim() -replace '\D', ''     # drops an R (REV) prefix and anything else
        if ($digits.Length -lt 4) { continue }
        $paint = ""; $expl = ""; $due = ""
        if ($paintCol -ge 0 -and $null -ne $Vals[$r, $paintCol]) { $paint = ("$($Vals[$r, $paintCol])").Trim() }
        if ($explCol -ge 0 -and $null -ne $Vals[$r, $explCol]) { $expl = ("$($Vals[$r, $explCol])").Trim() }
        if ($dueCol -ge 0 -and $null -ne $Vals[$r, $dueCol]) { $due = ConvertTo-DueText $Vals[$r, $dueCol] }
        if (-not $paint -and -not $expl -and -not $due) { continue }       # "Uses default"
        if ($map.ContainsKey($digits)) { $dups.Add($digits) }               # last entry wins
        $map[$digits] = [PSCustomObject]@{ Assembly = $digits; Paint = $paint; Explanation = $expl; DueDate = $due }
    }
    return [PSCustomObject]@{ Map = $map; Duplicates = @($dups) }
}

# Writes a blank Required Assm workbook (no data): the TL entry sheet, the three summary sheets, TL Notes and Exceptions,
# with all formulas, tables and formatting. The workbook itself is embedded at the bottom of this file ($script:RequiredAssmTemplateBase64); this needs
# no Excel to write it, only to open it. Returns the path written, or $null.
function New-RequiredAssmTemplate {
    Write-Section "New Required Assm workbook (blank template)"
    Write-Host "  The file name starts with our job number, e.g.  12345 REQUIRED ASSM.xlsx  (KISS reads that number from the name)."
    Write-Host ""
    $jobIn = (Read-Host "Our job number for the file name (Enter = TEMPLATE, rename it later)").Trim()
    if (-not $jobIn) { $jobIn = "TEMPLATE" }
    $jobIn = $jobIn -replace '[\\/:*?"<>|]', '_'
    $path = Join-Path (Get-Location).Path "$jobIn REQUIRED ASSM.xlsx"
    if (Test-Path -LiteralPath $path) {
        $path = Join-Path (Get-Location).Path ("$jobIn REQUIRED ASSM {0}.xlsx" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
        Write-Log "That file already exists; writing a new copy instead so nothing is overwritten." "Yellow"
    }
    [System.IO.File]::WriteAllBytes($path, [Convert]::FromBase64String($script:RequiredAssmTemplateBase64))
    Write-Log "Wrote $path" "Green"
    Write-Host ""
    Write-Host "  How to fill it in:" -ForegroundColor Yellow
    Write-Host "    Sheet1 ........ replace an orange Column# header with the TL name (TL1296, REV = TLR1301), then paste its AFCO numbers below it."
    Write-Host "    TL Notes ...... sequences appear on the left by themselves; type paint / explanation / due date in the yellow table on the right."
    Write-Host "    Exceptions .... paste only the ASSM numbers whose paint, explanation or due date differ from their sequence; fill the yellow Override columns."
    Write-Host "  Needs Microsoft 365 Excel (the tabs use LET / LAMBDA / FILTER). Leave this file in the job folder; KISS finds it by its name."
    Write-Host ""
    $open = (Read-Host "Open it in Excel now? [Y]es / [N]o (default: Yes)").Trim()
    if ($open -notmatch '^(n|no)$') { try { Start-Process -FilePath $path } catch { Write-Log "Could not open it: $($_.Exception.Message)" "Yellow" } }
    return $path
}

function Read-RequiredAssm {
    param($Excel, [string]$Path)

    $result = [System.Collections.Generic.List[PSCustomObject]]::new()
    $wb = Open-WorkbookReady -Excel $Excel -Path $Path
    try {
        foreach ($ws in $wb.Worksheets) {
            $last = $ws.Cells.SpecialCells(11)   # xlCellTypeLastCell
            $vals = $ws.Range($ws.Cells.Item(1, 1), $last).Value2
            if ($vals -isnot [System.Array] -or $vals.Rank -ne 2) { continue }
            $nRows = $vals.GetLength(0)
            $nCols = $vals.GetLength(1)

            # Header row: "TL Name" in column A
            $hdr = 0
            for ($r = 1; $r -le $nRows; $r++) {
                if (("$($vals[$r, 1])").Trim() -match '^(?i)TL\s*Name$') { $hdr = $r; break }
            }
            if ($hdr -eq 0) { continue }

            # Older workbooks have exactly 20 TL columns and no Revision Train tab; point at the upgrade script instead of failing quietly.
            $freeCols = 0
            for ($c = 2; $c -le $nCols; $c++) { if (("$($vals[$hdr, $c])").Trim() -match '^(?i)Column\d+$') { $freeCols++ } }
            if ($freeCols -eq 0) { Write-Log "The Required Assm workbook has no free TL column left on Sheet1 (no orange 'Column#' header). Run Upgrade-RequiredAssm.ps1 (it sits next to Parse-KSS.ps1) on it to add more." "Yellow" }
            if (-not (@($wb.Worksheets | ForEach-Object { $_.Name }) -contains 'Revision Train')) { Write-Log "The Required Assm workbook has no 'Revision Train' tab. Run Upgrade-RequiredAssm.ps1 (it sits next to Parse-KSS.ps1) on it to add it." "Yellow" }

            # Labeled rows above the header
            $paintRow = 0; $dueRow = 0
            for ($r = 1; $r -lt $hdr; $r++) {
                $label = ("$($vals[$r, 1])").Trim()
                if ($label -match '(?i)^paint|coating') { $paintRow = $r }
                elseif ($label -match '(?i)^due') { $dueRow = $r }
            }

            for ($c = 2; $c -le $nCols; $c++) {
                $name = ("$($vals[$hdr, $c])").Trim().ToUpper() -replace '\s', ''
                if ($name -notmatch '^TLR?\d+$') { continue }

                $seqs = [System.Collections.Generic.SortedSet[string]]::new()
                $seqAssm = @{}                                    # sequence -> assembly numbers (digits only) in this column
                $count = 0
                for ($r = $hdr + 1; $r -le $nRows; $r++) {
                    $v = $vals[$r, $c]
                    if ($null -eq $v) { continue }
                    $digits = ("$v").Trim() -replace '\D', ''     # drops an R (REV) prefix and anything else
                    if ($digits.Length -lt 4) { continue }
                    $count++
                    [void]$seqs.Add($digits.Substring(0, 4))
                    if (-not $seqAssm.ContainsKey($digits.Substring(0, 4))) { $seqAssm[$digits.Substring(0, 4)] = [System.Collections.Generic.HashSet[string]]::new() }
                    [void]$seqAssm[$digits.Substring(0, 4)].Add($digits)
                }
                if ($count -eq 0) { continue }                    # unused column

                $coating = ""
                if ($paintRow -gt 0 -and $null -ne $vals[$paintRow, $c]) { $coating = ("$($vals[$paintRow, $c])").Trim() }
                $due = ""
                if ($dueRow -gt 0 -and $null -ne $vals[$dueRow, $c]) {
                    $d = $vals[$dueRow, $c]
                    if ($d -is [double]) { $due = [DateTime]::FromOADate($d).ToString('M/d/yy') }
                    else { $due = ("$d").Trim() }
                }

                $result.Add([PSCustomObject]@{
                    TL        = $name
                    Number    = [int](($name -replace '\D', ''))
                    IsRev     = ($name -like 'TLR*')
                    Coating   = $coating
                    DueDate   = $due
                    Sequences = @($seqs)
                    SeqAssemblies = $seqAssm
                    Count     = $count
                })
            }
            break   # first sheet that has a "TL Name" row
        }
    }
    finally {
        $wb.Close($false)
    }
    # Per-sequence details from the "TL Notes" tab (register keyed by 4-digit sequence). Used first; the
    # Sheet1 rows above the TL header are only a fallback. The tab holds a formula-spilled copy of the same
    # table next to the yellow input table, so the first non-blank value per sequence wins.
    $seqNotes = @{}
    $wb = $Excel.Workbooks.Open($Path, 0, $true)
    try {
        foreach ($ws in $wb.Worksheets) {
            if ($ws.Name -notmatch '(?i)^\s*TL\s*Notes\s*$') { continue }
            $last = $ws.Cells.SpecialCells(11)
            $vals = $ws.Range($ws.Cells.Item(1, 1), $last).Value2
            if ($vals -isnot [System.Array] -or $vals.Rank -ne 2) { break }
            $nRows = $vals.GetLength(0)
            $nCols = $vals.GetLength(1)
            for ($hr = 1; $hr -le $nRows; $hr++) {
                for ($hc = 1; $hc -le $nCols; $hc++) {
                    if (("$($vals[$hr, $hc])").Trim() -notmatch '^(?i)sequence$') { continue }
                    $paintCol = 0; $dueCol = 0; $explCol = 0
                    for ($k = $hc + 1; $k -le [Math]::Min($nCols, $hc + 6); $k++) {
                        $h = ("$($vals[$hr, $k])").Trim()
                        if ($h -match '(?i)^paint|coating') { $paintCol = $k }
                        elseif ($h -match '(?i)^expl') { $explCol = $k }
                        elseif ($h -match '(?i)^due') { $dueCol = $k }
                    }
                    if ($paintCol -eq 0 -and $dueCol -eq 0) { continue }
                    for ($r = $hr + 1; $r -le $nRows; $r++) {
                        $seq = ("$($vals[$r, $hc])").Trim()
                        if ($seq -notmatch '^\d{4}$') { continue }
                        if (-not $seqNotes.ContainsKey($seq)) { $seqNotes[$seq] = @{ Coating = ""; DueDate = ""; Explanation = "" } }
                        if ($paintCol -gt 0 -and -not $seqNotes[$seq].Coating -and $null -ne $vals[$r, $paintCol]) {
                            $seqNotes[$seq].Coating = ("$($vals[$r, $paintCol])").Trim()
                        }
                        if ($explCol -gt 0 -and -not $seqNotes[$seq].Explanation -and $null -ne $vals[$r, $explCol]) {
                            $seqNotes[$seq].Explanation = ("$($vals[$r, $explCol])").Trim()
                        }
                        if ($dueCol -gt 0 -and -not $seqNotes[$seq].DueDate -and $null -ne $vals[$r, $dueCol]) {
                            $d = $vals[$r, $dueCol]
                            $seqNotes[$seq].DueDate = if ($d -is [double]) { [DateTime]::FromOADate($d).ToString('M/d/yy') } else { ("$d").Trim() }
                        }
                    }
                }
            }
            break
        }
    }
    finally {
        $wb.Close($false)
    }
    # ASSM-specific overrides from the "Exceptions" tab (same for every transmittal; read once)
    $exceptions = [PSCustomObject]@{ Map = @{}; Duplicates = @() }
    $wb = $Excel.Workbooks.Open($Path, 0, $true)
    try {
        foreach ($ws in $wb.Worksheets) {
            if ($ws.Name -notmatch '(?i)^\s*Exceptions\s*$') { continue }
            $last = $ws.Cells.SpecialCells(11)
            $vals = $ws.Range($ws.Cells.Item(1, 1), $last).Value2
            $exceptions = Read-ExceptionsFromArray $vals
            break
        }
    }
    finally {
        $wb.Close($false)
    }
    foreach ($tlEntry in $result) {
        $tlEntry | Add-Member -NotePropertyName SeqNotes -NotePropertyValue $seqNotes
        $tlEntry | Add-Member -NotePropertyName Exceptions -NotePropertyValue $exceptions.Map
        $tlEntry | Add-Member -NotePropertyName ExceptionDuplicates -NotePropertyValue $exceptions.Duplicates
    }
    return @($result | Sort-Object Number)
}

# Physical label: Dymo address label, 3.5" x 1.125" = 252 pt x 81 pt. Rows 40.5 + 15 + 24.75 + 0.75 (spacer so the bottom border prints) = 81 pt.
# Margins are 0 and the page is set to fit all columns on one page, so the text stays inside the printable area.
function Add-FolderLabelSheet {
    param($Workbook, $Labels)

    # Job, title, customer job and initials come from the Settings tab (named cells Set_*)

    $sheet = $Workbook.Sheets.Add([Type]::Missing, $Workbook.Sheets.Item($Workbook.Sheets.Count))
    $sheet.Name = "Folder Labels"
    $sheet.Cells.NumberFormat = "@"
    $sheet.Cells.Font.Name = "Arial"
    $sheet.Cells.Font.Bold = $true

    $setWidth = {
        param($col, [double]$pts)
        $w = $pts / 5.4
        for ($k = 0; $k -lt 8; $k++) {
            $col.ColumnWidth = $w
            $cur = [double]$col.Width
            if ([Math]::Abs($cur - $pts) -lt 0.8) { break }
            $w = $w * ($pts / $cur)
        }
    }
    & $setWidth $sheet.Columns.Item(1) 120
    & $setWidth $sheet.Columns.Item(2) 132

    # Alignment constants: xlLeft = -4131, xlRight = -4152, xlCenter = -4108
    $i = 0
    foreach ($label in $Labels) {
        $r1 = 4 * $i + 1; $r2 = $r1 + 1; $r3 = $r1 + 2; $r4 = $r1 + 3

        $sheet.Rows.Item($r1).RowHeight = 40.5
        $sheet.Rows.Item($r2).RowHeight = 15
        $sheet.Rows.Item($r3).RowHeight = 24.75
        $sheet.Rows.Item($r4).RowHeight = 0.75      # spacer: the page ends below the last border, so the bottom line is not clipped

        # Line 1: our job - transmittal - sequence (big)
        $cell1 = $sheet.Range($sheet.Cells.Item($r1, 1), $sheet.Cells.Item($r1, 2))
        $cell1.Merge()
        Set-CellFormulaText $cell1 "=TEXTJOIN("" - "",TRUE,Set_OurJob,""$($label.TL)"",""$($label.Sequence)"")"
        $cell1.Font.Size = 26
        if ($label.IsRev) { $cell1.Font.Italic = $true }   # a formula cell cannot italicize just the R of TLR####, so a REV label is italic throughout
        $cell1.HorizontalAlignment = -4108
        $cell1.VerticalAlignment = -4108
        $cell1.ShrinkToFit = $true
        Set-LabelCellBorder $cell1

        # Line 2 (small): project title - customer job on the left, "ISU'D: initials" on the right
        $cellL = $sheet.Cells.Item($r2, 1)
        Set-CellFormulaText $cellL "=TEXTJOIN("" - "",TRUE,Set_Title,Set_CustomerJob)"
        $cellL.Font.Size = 10
        $cellL.HorizontalAlignment = -4131
        $cellL.VerticalAlignment = -4108
        $cellL.ShrinkToFit = $true
        Set-LabelCellBorder $cellL
        $cellR = $sheet.Cells.Item($r2, 2)
        # REVISES (REV labels only) sits on this line, left of the "ISU'D: initials" text
        $revRef = Get-SeqNoteRef "E" "`"$($label.TL)|$($label.Sequence)`""
        Set-CellFormulaText $cellR "=TRIM(IF($revRef<>"""",""REVISES ""&$revRef&""   "","""")&TRIM(Set_IssuedLabel&"" ""&Set_Initials))"
        $cellR.Font.Size = 10
        $cellR.HorizontalAlignment = -4152
        $cellR.VerticalAlignment = -4108
        $cellR.ShrinkToFit = $true
        Set-LabelCellBorder $cellR

        # Line 3: comments / paint info on the left, due date on the right (blank date = slashes to fill in later)
        $cellC = $sheet.Cells.Item($r3, 1)
        $cellC.NumberFormat = "General"
        $cellC.Formula = "=" + (Get-SeqNoteRef "M" "`"$($label.TL)|$($label.Sequence)`"")   # paint / exception text from the Sequence Notes tab (REVISES is on line 2)
        $cellC.Font.Size = 10
        $cellC.HorizontalAlignment = -4131
        $cellC.VerticalAlignment = -4108
        $cellC.WrapText = $true          # long notes wrap onto a second line instead of shrinking to tiny text
        $cellC.ShrinkToFit = $false
        Set-LabelCellBorder $cellC
        $cellD = $sheet.Cells.Item($r3, 2)
        $cellD.NumberFormat = "General"
        $cellD.Formula = "=" + (Get-SeqNoteRef "I" "`"$($label.TL)|$($label.Sequence)`"")   # "DUE m/d/yy", or slashes to fill in
        $cellD.Font.Size = 17
        $cellD.HorizontalAlignment = -4152
        $cellD.VerticalAlignment = -4108
        $cellD.ShrinkToFit = $true
        Set-LabelCellBorder $cellD

        $i++
    }

    $lastRow = 4 * $Labels.Count
    $sheet.Range("D1").Value2 = "Print this tab on the Dymo (3.5 x 1.125 in address label). One label per page."
    $sheet.Range("D1").Font.Bold = $false
    $sheet.Range("D1").Font.Italic = $true

    Set-LabelPrintSetup -Sheet $sheet -LastCol "B" -RowsPerLabel 4 -LabelCount $Labels.Count
    return $sheet
}

# Thin black border on all four edges of a label cell (applied to the whole range, so merged cells get a full outline).
function Set-LabelCellBorder ($Range) {
    foreach ($edge in 7, 8, 9, 10) {            # xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight
        $b = $Range.Borders.Item($edge)
        $b.LineStyle = 1                          # xlContinuous
        $b.Weight = 2                             # xlThin
        $b.Color = 0
    }
}

# Label printer defaults: DYMO LabelWriter 450, paper "30277 File Folder (2 up)" (1.13 x 3.43 in).
$script:LabelPrinterName = "DYMO LabelWriter 450"
$script:LabelPaperName   = "30277*"

# Selects the Dymo as Excel's active printer (Excel wants "<name> on NeXX:", where NeXX varies per PC, so try them).
# Returns $true when the Dymo is active. Best effort: a missing Dymo only produces a warning.
function Set-LabelPrinter {
    param($Excel)
    try {
        if ($Excel.ActivePrinter -like "$($script:LabelPrinterName)*") { return $true }
        $names = @(Get-CimInstance Win32_Printer -ErrorAction Stop | Where-Object { $_.Name -like "$($script:LabelPrinterName)*" } | ForEach-Object { $_.Name })
        foreach ($n in $names) {
            foreach ($i in 0..99) {
                try { $Excel.ActivePrinter = ("{0} on Ne{1:00}:" -f $n, $i); return $true } catch { }
            }
        }
    } catch { }
    return $false
}

# Finds the driver's "30277 File Folder (2 up)" paper size and returns its paper id (0 when not found).
function Get-LabelPaperId {
    try {
        Add-Type -AssemblyName System.Drawing
        $pd = New-Object System.Drawing.Printing.PrinterSettings
        $pd.PrinterName = $script:LabelPrinterName
        if (-not $pd.IsValid) { return 0 }
        $hit = $pd.PaperSizes | Where-Object { $_.PaperName -like $script:LabelPaperName } | Select-Object -First 1
        if ($hit) { return [int]$hit.RawKind }
    } catch { }
    return 0
}

# Print setup shared by the label tabs: DYMO LabelWriter 450, 30277 File Folder (2 up) paper, landscape,
# margins 0, fit all columns on one page. The print area limits printing to the labels only.
function Set-LabelPrintSetup {
    param($Sheet, [string]$LastCol, [int]$RowsPerLabel, [int]$LabelCount)
    try {
        $dymoOk = Set-LabelPrinter -Excel $Sheet.Application
        if (-not $dymoOk) { Write-Log "$($Sheet.Name): DYMO LabelWriter 450 not found; select it as the printer yourself." "Yellow" }
        try { $Sheet.Application.PrintCommunication = $false } catch { }     # batch the printer-driver round trips
        $ps = $Sheet.PageSetup
        if ($dymoOk) {
            $paperId = Get-LabelPaperId
            if ($paperId -gt 0) { try { $ps.PaperSize = $paperId } catch { Write-Log "$($Sheet.Name): could not select paper '30277 File Folder (2 up)' ($($_.Exception.Message))." "Yellow" } }
            else { Write-Log "$($Sheet.Name): paper '30277 File Folder (2 up)' not offered by the Dymo driver; choose it in Page Setup." "Yellow" }
        }
        $ps.PrintArea = "`$A`$1:`$$LastCol`$$($RowsPerLabel * $LabelCount)"
        $ps.Orientation = 2                      # landscape: the long side (3.5 in) is the width
        $ps.LeftMargin = 0; $ps.RightMargin = 0
        $ps.TopMargin = 0; $ps.BottomMargin = 0
        $ps.HeaderMargin = 0; $ps.FooterMargin = 0
        $ps.CenterHorizontally = $true
        $ps.CenterVertically = $true
        try { $Sheet.Application.PrintCommunication = $true } catch { }
        $Sheet.ResetAllPageBreaks()
        for ($b = 1; $b -lt $LabelCount; $b++) {
            [void]$Sheet.HPageBreaks.Add($Sheet.Cells.Item($RowsPerLabel * $b + 1, 1))
        }
        try { $Sheet.Application.PrintCommunication = $false } catch { }
        $ps.Zoom = $false                        # after ResetAllPageBreaks (it resets the scaling): fit all columns on one page
        $ps.FitToPagesWide = 1
        $ps.FitToPagesTall = $false
        try { $Sheet.Application.PrintCommunication = $true } catch { }
    }
    catch {
        Write-Log "$($Sheet.Name) tab built, but page setup failed (is a printer installed? select the DYMO LabelWriter 450 and paper 30277 File Folder (2 up)): $($_.Exception.Message)" "Yellow"
    }
}

# Transmittals (other than the REV itself) that hold any of the REV's assembly numbers in the given sequences.
# Non-REV transmittals are preferred; other REVs are returned only when no non-REV one matches.
function Get-RevisedTransmittals {
    param($Tl, $AllTLs, [string[]]$Sequences)
    $hits = @($AllTLs | Where-Object {
        $other = $_
        $other.TL -ne $Tl.TL -and @($Sequences | Where-Object { $Tl.SeqAssemblies.ContainsKey($_) -and $other.SeqAssemblies.ContainsKey($_) -and $Tl.SeqAssemblies[$_].Overlaps($other.SeqAssemblies[$_]) }).Count -gt 0
    } | Sort-Object Number)
    $plain = @($hits | Where-Object { -not $_.IsRev })
    if ($plain.Count -gt 0) { return $plain }
    return $hits
}

# "TL Labels" tab: one 3.5 x 1.125 in label per transmittal. Row 1 (33 pt): the TL big (italic R on a REV, with a small
# right-aligned "REVISES ..."); row 2 (30 pt): its sequences big, side by side; row 3 (18 pt): each sequence's due date small.
# Built on a 12-column grid of 21 pt so any number of sequences spreads evenly.
function Add-TlLabelSheet {
    param($Workbook, $TLs, $AllTLs)

    $sheet = $Workbook.Sheets.Add([Type]::Missing, $Workbook.Sheets.Item($Workbook.Sheets.Count))
    $sheet.Name = "TL Labels"
    $sheet.Cells.NumberFormat = "@"
    $sheet.Cells.Font.Name = "Arial"
    $sheet.Cells.Font.Bold = $true
    for ($c = 1; $c -le 12; $c++) {
        $col = $sheet.Columns.Item($c)
        $w = 21 / 5.4
        for ($k = 0; $k -lt 8; $k++) {
            $col.ColumnWidth = $w
            $cur = [double]$col.Width
            if ([Math]::Abs($cur - 21) -lt 0.4) { break }
            $w = $w * (21 / $cur)
        }
    }

    # Column spans (12-column grid) per sequence count; beyond 6 sequences each gets 2 columns or less and shrinks to fit
    $spanPlans = @{ 1 = @(12); 2 = @(6, 6); 3 = @(4, 4, 4); 4 = @(3, 3, 3, 3); 5 = @(2, 2, 3, 2, 3); 6 = @(2, 2, 2, 2, 2, 2) }

    $i = 0
    foreach ($tl in $TLs) {
        $r1 = 4 * $i + 1; $r2 = $r1 + 1; $r3 = $r1 + 2; $r4 = $r1 + 3
        $sheet.Rows.Item($r1).RowHeight = 33
        $sheet.Rows.Item($r2).RowHeight = 30
        $sheet.Rows.Item($r3).RowHeight = 17.25
        $sheet.Rows.Item($r4).RowHeight = 0.75      # spacer: the page ends below the last border, so the bottom line is not clipped

        # Row 1: the transmittal (a REV gets the left 8 columns plus a small "REVISES ..." on the right 4)
        $revises = if ($tl.IsRev) { @(Get-RevisedTransmittals -Tl $tl -AllTLs $AllTLs -Sequences $tl.Sequences | ForEach-Object { $_.TL }) } else { @() }
        $tlSpan = if ($revises.Count -gt 0) { 8 } else { 12 }
        $tlCell = $sheet.Range($sheet.Cells.Item($r1, 1), $sheet.Cells.Item($r1, $tlSpan))
        $tlCell.Merge()
        $tlCell.Value2 = $tl.TL
        $tlCell.Font.Size = 26
        $tlCell.HorizontalAlignment = -4108
        $tlCell.VerticalAlignment = -4108
        $tlCell.ShrinkToFit = $true
        Set-LabelCellBorder $tlCell
        if ($tl.IsRev) { $tlCell.Characters(3, 1).Font.Italic = $true }   # the R of TLR####
        if ($revises.Count -gt 0) {
            $revCell = $sheet.Range($sheet.Cells.Item($r1, 9), $sheet.Cells.Item($r1, 12))
            $revCell.Merge()
            $revCell.Value2 = "REVISES $($revises -join ', ')"
            $revCell.Font.Size = 10
            $revCell.HorizontalAlignment = -4152
            $revCell.VerticalAlignment = -4108
            $revCell.ShrinkToFit = $true
            Set-LabelCellBorder $revCell
        }

        # Rows 2 and 3: each sequence big, its due date small underneath
        $seqs = @($tl.Sequences)
        $spans = if ($spanPlans.ContainsKey($seqs.Count)) { $spanPlans[$seqs.Count] } else { @(for ($n = 0; $n -lt $seqs.Count; $n++) { 12 / $seqs.Count }) }
        $col = 1
        for ($n = 0; $n -lt $seqs.Count; $n++) {
            $last = [Math]::Min(12, $col + [int][Math]::Ceiling($spans[$n]) - 1)
            $note = $tl.SeqNotes[$seqs[$n]]
            $due = if ($note -and $note.DueDate) { $note.DueDate } else { $tl.DueDate }

            $seqCell = $sheet.Range($sheet.Cells.Item($r2, $col), $sheet.Cells.Item($r2, $last))
            $seqCell.Merge()
            $seqCell.Value2 = $seqs[$n]
            $seqCell.Font.Size = 24
            $seqCell.HorizontalAlignment = -4108
            $seqCell.VerticalAlignment = -4108
            $seqCell.ShrinkToFit = $true
            Set-LabelCellBorder $seqCell

            $dueCell = $sheet.Range($sheet.Cells.Item($r3, $col), $sheet.Cells.Item($r3, $last))
            $dueCell.Merge()
            $dueCell.NumberFormat = "General"
            $dueCell.Formula = "=" + (Get-SeqNoteRef "I" "`"$($tl.TL)|$($seqs[$n])`"")   # follows the Sequence Notes tab
            $dueCell.Font.Size = 10
            $dueCell.HorizontalAlignment = -4108
            $dueCell.VerticalAlignment = -4108
            $dueCell.ShrinkToFit = $true
            Set-LabelCellBorder $dueCell
            $col = $last + 1
        }
        $i++
    }

    Set-LabelPrintSetup -Sheet $sheet -LastCol "L" -RowsPerLabel 4 -LabelCount $TLs.Count
    return $sheet
}

# --- SETTINGS TAB: values the setup prompts used to bake into cells now live here as named cells (Set_*) that the labels, work orders and Statistics follow ---
# Name, label, value, number format ("@" = text), where it is used. Shared by the Settings tab and the update (which compares the old tab with these).
function Get-SettingsList {
    param([string]$Title, [string]$CustomerJob, [string]$OurJob, [string]$Initials, [string]$ProjectManagers)
    $issued = [double][DateTime]::Today.ToOADate()
    return @(
        @("Set_Title", "Project title (label line 2)", $Title, "@", "Folder Labels, Statistics"),
        @("Set_CustomerJob", "Customer job #", $CustomerJob, "@", "Folder Labels, TERRA Work Order, Statistics"),
        @("Set_OurJob", "Our job #", $OurJob, "@", "Folder Labels (line 1), TERRA Work Order (ATF JOB / WO #)"),
        @("Set_IssuedLabel", "Issued prefix", "IS:", "@", "Folder Labels (printed before the initials)"),
        @("Set_Initials", "Initials (who made the folders)", $Initials, "@", "Folder Labels (line 2, right)"),
        @("Set_ProjectManagers", "Project managers (PM box)", $ProjectManagers, "@", "TERRA Work Order"),
        @("Set_IssuedDate", "Issued to shop date", $issued, "m/d/yy", "TERRA Work Order"),
        @("Set_DefaultDue", "Due date text when a sequence has none", "3 WKS AFTER MATERIAL ARRIVES", "@", "TERRA Work Order"),
        @("Set_DefaultNotes", "Default paint / notes (none listed for the sequence)", "-", "@", "TERRA Work Order (NOTES column)"),
        @("Set_CWI", "CWI required", "N/A", "@", "TERRA Work Order"),
        @("Set_WarnDays", "Flag a due date as DUE SOON within (days)", 7, "0", "Statistics (schedule)")
    )
}

function Add-SettingsSheet {
    param($Workbook, [string]$Title, [string]$CustomerJob, [string]$OurJob, [string]$Initials, [string]$ProjectManagers)

    $sheet = $Workbook.Sheets.Add([Type]::Missing, $Workbook.Sheets.Item($Workbook.Sheets.Count))
    $sheet.Name = "Settings"
    $sheet.Cells.Font.Name = "Arial"
    $sheet.Cells.Font.Size = 10

    $sheet.Range("A1:C1").Merge()
    $sheet.Cells.Item(1, 1).Value2 = "SETTINGS - change the yellow cells; labels, work orders and Statistics follow"
    $sheet.Range("A1:C1").Font.Bold = $true
    $sheet.Range("A1:C1").Font.Size = 13
    $sheet.Range("A1:C1").Font.Color = Get-OleColor 255 255 255
    $sheet.Range("A1:C1").Interior.Color = Get-OleColor 27 54 93
    $sheet.Range("A1:C1").VerticalAlignment = -4108
    $sheet.Rows.Item(1).RowHeight = 26

    $sheet.Cells.Item(3, 1).Value2 = "Setting"
    $sheet.Cells.Item(3, 2).Value2 = "Value"
    $sheet.Cells.Item(3, 3).Value2 = "Used on"
    $sheet.Range("A3:C3").Font.Bold = $true
    $sheet.Range("A3:C3").Interior.Color = Get-OleColor 216 228 188

    $settings = Get-SettingsList -Title $Title -CustomerJob $CustomerJob -OurJob $OurJob -Initials $Initials -ProjectManagers $ProjectManagers
    $row = 4
    foreach ($s in $settings) {
        $sheet.Cells.Item($row, 1).Value2 = $s[1]
        $valueCell = $sheet.Cells.Item($row, 2)
        $valueCell.NumberFormat = $s[3]
        $valueCell.Value2 = $s[2]
        $valueCell.Interior.Color = Get-OleColor 255 242 204
        $valueCell.HorizontalAlignment = -4131
        $sheet.Cells.Item($row, 3).Value2 = $s[4]
        $sheet.Cells.Item($row, 3).Font.Color = Get-OleColor 110 110 110
        [void]$Workbook.Names.Add($s[0], "=Settings!`$B`$$row")
        $row++
    }
    $sheet.Range("A3:C$($row - 1)").Borders.LineStyle = 1
    $sheet.Range("A3:C$($row - 1)").Borders.Color = Get-OleColor 200 200 200
    $sheet.Columns.Item(1).ColumnWidth = 48
    $sheet.Columns.Item(2).ColumnWidth = 34
    $sheet.Columns.Item(3).ColumnWidth = 58
    $sheet.Cells.Item($row + 1, 1).Value2 = "Setup still asks for these once and fills them in here as the starting values."
    $sheet.Cells.Item($row + 1, 1).Font.Italic = $true
    return $sheet
}

# Writes a formula into a cell/merged range on a sheet whose cells are formatted as text (a "@" cell would show the formula as text)
function Set-CellFormulaText ($Range, [string]$Formula, [string]$NumberFormat = "General") {
    $Range.NumberFormat = $NumberFormat
    $Range.Cells.Item(1, 1).Formula = $Formula
}
# --- STATISTICS EXTRAS: schedule, sequence and plate-vs-profile tables plus headline ratios, all live formulas on the Master BOM table ---
# Folders = one row per (TL, sequence) from the Required Assm workbook ($Folders: TL, Sequence, DueDate); Due dates are cells you can edit.
function Add-DashboardExtras {
    param($Dashboard, $MasterData, $Folders)

    $wt = "MasterBOMTable[Total Wt (lbs)]"
    $qty = "MasterBOMTable[Qty]"
    $tlCol = "MasterBOMTable[TL '#]"   # # is a special character in structured references
    $asmCol = "MasterBOMTable[Assembly]"
    $catCol = "MasterBOMTable[Category]"
    $top = $Dashboard.UsedRange.Rows.Count + 3

    $header = {
        param($r, $c1, $c2, $title, $cols)
        $Dashboard.Range($Dashboard.Cells.Item($r, $c1), $Dashboard.Cells.Item($r, $c2)).Merge()
        $Dashboard.Cells.Item($r, $c1).Value2 = $title
        $bar = $Dashboard.Range($Dashboard.Cells.Item($r, $c1), $Dashboard.Cells.Item($r, $c2))
        $bar.Font.Bold = $true; $bar.Font.Size = 10; $bar.Font.Color = Get-OleColor 255 255 255
        $bar.Interior.Color = Get-OleColor 31 78 120; $bar.HorizontalAlignment = -4108
        for ($i = 0; $i -lt $cols.Count; $i++) { $Dashboard.Cells.Item($r + 1, $c1 + $i).Value2 = $cols[$i] }
        $sub = $Dashboard.Range($Dashboard.Cells.Item($r + 1, $c1), $Dashboard.Cells.Item($r + 1, $c2))
        $sub.Font.Bold = $true; $sub.Font.Size = 9; $sub.Interior.Color = Get-OleColor 216 228 188
        $sub.Borders.LineStyle = 1; $sub.Borders.Weight = 2; $sub.Borders.Color = Get-OleColor 166 166 166
    }
    $grid = {
        param($r1, $r2, $c1, $c2)
        $g = $Dashboard.Range($Dashboard.Cells.Item($r1, $c1), $Dashboard.Cells.Item($r2, $c2))
        $g.Borders.LineStyle = 1; $g.Borders.Weight = 2; $g.Borders.Color = Get-OleColor 220 225 230
        $g.HorizontalAlignment = -4131
    }

    # Distinct keys from the BOM, sorted; sequence = first 4 characters of the assembly
    $rows = @($MasterData | ForEach-Object { [PSCustomObject]@{ TL = "$($_.TL)"; Seq = if ("$($_.Assembly)".Length -ge 4) { "$($_.Assembly)".Substring(0, 4) } else { "$($_.Assembly)" } } } | Sort-Object TL, Seq -Unique)
    $tls = @($rows | ForEach-Object { $_.TL } | Sort-Object -Unique)
    $seqs = @($rows | ForEach-Object { $_.Seq } | Sort-Object -Unique)

    # --- TL / sequence detail (J:M) ---
    & $header $top 10 13 "TL / SEQUENCE DETAIL" @("TL #", "Sequence", "Assemblies", "Total Wt (lbs)")
    $r = $top + 2; $detailFirst = $r
    foreach ($k in $rows) {
        $Dashboard.Cells.Item($r, 10).NumberFormat = "@"; $Dashboard.Cells.Item($r, 10).Value2 = $k.TL
        $Dashboard.Cells.Item($r, 11).NumberFormat = "@"; $Dashboard.Cells.Item($r, 11).Value2 = $k.Seq
        $Dashboard.Cells.Item($r, 12).Formula2 = "=IFERROR(ROWS(UNIQUE(FILTER($asmCol,($tlCol=J$r)*(LEFT($asmCol,4)=K$r)))),0)"
        $Dashboard.Cells.Item($r, 13).Formula = "=SUMPRODUCT(($tlCol=J$r)*(LEFT($asmCol,4)=K$r)*$wt)"
        $Dashboard.Cells.Item($r, 13).NumberFormat = "#,##0.00"
        $r++
    }
    $detailLast = $r - 1
    & $grid $detailFirst $detailLast 10 13

    # --- sequence summary across TLs (E:H) ---
    & $header $top 5 8 "SEQUENCE SUMMARY (ALL TLs)" @("Sequence", "Assemblies", "Part Pieces", "Total Wt (lbs)")
    $r = $top + 2; $seqFirst = $r
    foreach ($s in $seqs) {
        $Dashboard.Cells.Item($r, 5).NumberFormat = "@"; $Dashboard.Cells.Item($r, 5).Value2 = $s
        $Dashboard.Cells.Item($r, 6).Formula2 = "=IFERROR(ROWS(UNIQUE(FILTER($asmCol,LEFT($asmCol,4)=E$r))),0)"
        $Dashboard.Cells.Item($r, 7).Formula = "=SUMPRODUCT((LEFT($asmCol,4)=E$r)*$qty)"
        $Dashboard.Cells.Item($r, 8).Formula = "=SUMPRODUCT((LEFT($asmCol,4)=E$r)*$wt)"
        $Dashboard.Cells.Item($r, 7).NumberFormat = "#,##0"
        $Dashboard.Cells.Item($r, 8).NumberFormat = "#,##0.00"
        $r++
    }
    $seqLast = $r - 1
    & $grid $seqFirst $seqLast 5 8

    # --- plate vs profile by TL (T:W) ---
    & $header $top 20 23 "PLATE vs PROFILE BY TL" @("TL #", "Plate (lbs)", "Profile (lbs)", "Plate % of both")
    $r = $top + 2; $ppFirst = $r
    foreach ($tl in $tls) {
        $Dashboard.Cells.Item($r, 20).NumberFormat = "@"; $Dashboard.Cells.Item($r, 20).Value2 = $tl
        $Dashboard.Cells.Item($r, 21).Formula = "=SUMIFS($wt,$tlCol,T$r,$catCol,`"Plate`")"
        $Dashboard.Cells.Item($r, 22).Formula = "=SUMIFS($wt,$tlCol,T$r,$catCol,`"Profile`")"
        $Dashboard.Cells.Item($r, 23).Formula = "=IFERROR(U$r/(U$r+V$r),0)"
        $Dashboard.Cells.Item($r, 21).NumberFormat = "#,##0"; $Dashboard.Cells.Item($r, 22).NumberFormat = "#,##0"; $Dashboard.Cells.Item($r, 23).NumberFormat = "0.0%"
        $r++
    }
    $ppLast = $r - 1
    $Dashboard.Cells.Item($r, 20).Value2 = "TOTAL"
    $Dashboard.Cells.Item($r, 21).Formula = "=SUM(U${ppFirst}:U$ppLast)"
    $Dashboard.Cells.Item($r, 22).Formula = "=SUM(V${ppFirst}:V$ppLast)"
    $Dashboard.Cells.Item($r, 23).Formula = "=IFERROR(U$r/(U$r+V$r),0)"
    $Dashboard.Cells.Item($r, 21).NumberFormat = "#,##0"; $Dashboard.Cells.Item($r, 22).NumberFormat = "#,##0"; $Dashboard.Cells.Item($r, 23).NumberFormat = "0.0%"
    $Dashboard.Range($Dashboard.Cells.Item($r, 20), $Dashboard.Cells.Item($r, 23)).Font.Bold = $true
    & $grid $ppFirst $r 20 23

    # --- delivery schedule (O:R): one row per folder (TL + sequence) with an editable due date ---
    $schedFirst = $null; $schedLast = $null
    & $header $top 15 18 "FOLDER SCHEDULE (edit the due dates)" @("TL / Sequence", "Due", "Days Left", "Status")
    $r = $top + 2; $schedFirst = $r
    foreach ($fo in @($Folders)) {
        if (-not $fo) { continue }
        $Dashboard.Cells.Item($r, 15).NumberFormat = "@"; $Dashboard.Cells.Item($r, 15).Value2 = "$($fo.TL) / $($fo.Sequence)"
        $d = [DateTime]::MinValue
        $Dashboard.Cells.Item($r, 16).NumberFormat = "m/d/yy"
        if ($fo.DueDate -and [DateTime]::TryParse("$($fo.DueDate)", [System.Globalization.CultureInfo]::GetCultureInfo("en-US"), [System.Globalization.DateTimeStyles]::None, [ref]$d)) { $Dashboard.Cells.Item($r, 16).Value2 = [double]$d.ToOADate() }
        $Dashboard.Cells.Item($r, 16).Interior.Color = Get-OleColor 255 242 204
        $Dashboard.Cells.Item($r, 17).Formula = "=IF(P$r=`"`",`"`",P$r-TODAY())"
        $Dashboard.Cells.Item($r, 17).NumberFormat = "0"
        $Dashboard.Cells.Item($r, 18).Formula = "=IF(P$r=`"`",`"NO DATE`",IF(P$r<TODAY(),`"OVERDUE`",IF(P$r-TODAY()<=Set_WarnDays,`"DUE SOON`",`"ON TRACK`")))"
        $r++
    }
    if ($r -gt $top + 2) {
        $schedLast = $r - 1
        & $grid $schedFirst $schedLast 15 18
        $status = $Dashboard.Range("R${schedFirst}:R$schedLast")
        foreach ($rule in @(@("OVERDUE", 192, 0, 0), @("DUE SOON", 191, 120, 0), @("ON TRACK", 0, 128, 0))) {
            $fc = $status.FormatConditions.Add(1, 3, "=`"$($rule[0])`"")
            $fc.Font.Bold = $true
            $fc.Font.Color = Get-OleColor $rule[1] $rule[2] $rule[3]
        }
    }
    else {
        $Dashboard.Cells.Item($r, 15).Value2 = "No Required Assm workbook this run"
        $Dashboard.Cells.Item($r, 15).Font.Italic = $true
    }

    # --- headline ratios (A:C) ---
    & $header $top 1 3 "HEADLINES & RATIOS" @("Metric", "Value", "Source / Scope")
    $dRange = "J${detailFirst}:J$detailLast"; $dSeq = "K${detailFirst}:K$detailLast"; $dWt = "M${detailFirst}:M$detailLast"
    $headlines = @(
        @("TL + sequence combinations", "=ROWS($dRange)", "#,##0", "TL / Sequence Detail"),
        @("Plate share of weight", "=IFERROR(SUMIFS($wt,$catCol,`"Plate`")/SUM($wt),0)", "0.0%", "Master BOM [Category]"),
        @("Profile share of weight", "=IFERROR(SUMIFS($wt,$catCol,`"Profile`")/SUM($wt),0)", "0.0%", "Master BOM [Category]"),
        @("Hardware share of weight", "=IFERROR(SUMIFS($wt,$catCol,`"Hardware`")/SUM($wt),0)", "0.0%", "Master BOM [Category]"),
        @("Heaviest TL / sequence", "=IFERROR(INDEX($dRange,MATCH(MAX($dWt),$dWt,0))&`" / `"&INDEX($dSeq,MATCH(MAX($dWt),$dWt,0)),`"`")", "General", "TL / Sequence Detail"),
        @("Heaviest TL / sequence (tons)", "=MAX($dWt)/2000", "#,##0.0", "TL / Sequence Detail"),
        @("Average tons per TL / sequence", "=IFERROR(SUM($dWt)/ROWS($dWt)/2000,0)", "#,##0.0", "TL / Sequence Detail"),
        @("Plate pieces", "=SUMIFS($qty,$catCol,`"Plate`")", "#,##0", "Master BOM [Category]"),
        @("Profile pieces", "=SUMIFS($qty,$catCol,`"Profile`")", "#,##0", "Master BOM [Category]")
    )
    if ($schedLast) {
        $sR = "R${schedFirst}:R$schedLast"; $sP = "P${schedFirst}:P$schedLast"; $sL = "O${schedFirst}:O$schedLast"
        $headlines += @(
            @("Folders (TL + sequence)", "=ROWS($sL)", "#,##0", "Folder Schedule"),
            @("REV folders", "=COUNTIF($sL,`"TLR*`")", "#,##0", "Folder Schedule"),
            @("Next due date", "=IFERROR(1/(1/MINIFS($sP,$sP,`">=`"&TODAY())),`"none upcoming`")", "m/d/yy", "Folder Schedule"),
            @("Days to next due", "=IFERROR({NEXT}-TODAY(),`"-`")", "0", "Folder Schedule"),
            @("Overdue folders", "=COUNTIF($sR,`"OVERDUE`")", "#,##0", "Folder Schedule"),
            @("Due soon (Settings: warn days)", "=COUNTIF($sR,`"DUE SOON`")", "#,##0", "Folder Schedule"),
            @("Folders with no date", "=COUNTIF($sR,`"NO DATE`")", "#,##0", "Folder Schedule")
        )
    }
    if ($script:ExceptionRows.Count -gt 0 -or $script:ExceptionNotInRun.Count -gt 0) {
        $headlines += @(
            @("Assemblies with exceptions", "=COUNTIF(Exc_Status,`"Exception set`")", "#,##0", "Assembly Exceptions"),
            @("Exception ASSMs not in this run", "=COUNTIF(Exc_Status,`"Not in this run*`")", "#,##0", "Assembly Exceptions")
        )
    }
    $r = $top + 2; $hFirst = $r
    foreach ($h in $headlines) {
        $Dashboard.Cells.Item($r, 1).Value2 = $h[0]
        $Dashboard.Cells.Item($r, 2).NumberFormat = $h[2]
        $Dashboard.Cells.Item($r, 2).Formula = ($h[1] -replace '\{NEXT\}', "B$($r - 1)")
        $Dashboard.Cells.Item($r, 3).Value2 = $h[3]
        $r++
    }
    & $grid $hFirst ($r - 1) 1 3
    $Dashboard.Range("B${hFirst}:B$($r - 1)").HorizontalAlignment = -4152
    $Dashboard.Cells.Item($top - 1, 1).Value2 = "SCHEDULE, SEQUENCE & MATERIAL MIX (live formulas; due dates and warn days are editable cells)"
    $Dashboard.Cells.Item($top - 1, 1).Font.Bold = $true
}
# --- TERRA WORK ORDER (one letter page per transmittal + sequence, laid out like the Tekla UDR_TERRA_Work_Order report) ---
# Assembly weight comes from the KSS parts (Tekla exports carry no weights): rolled shapes by lb/ft x length, plates and bars by volume.
function Get-KssPartWeight ($shape, $size, $lengthStr, $qty) {
    $lengthIn = 0.0
    $lenNum = 0.0
    if ([double]::TryParse(("$lengthStr").Trim(), [ref]$lenNum)) { $lengthIn = $lenNum / 25.4 }   # KISS lengths are millimeters
    $lengthFt = $lengthIn / 12
    $s = "$shape".Trim().ToUpper()
    $tok = @(("$size" -replace '"', '') -split '[xX]' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $steel = 0.2836   # lb per cubic inch
    $each = 0.0
    switch -Regex ($s) {
        '^(PL|BPL|SHT|FB|BAR)$' {
            if ($tok.Count -ge 2) { $each = [double](Get-DecimalThickness $tok[0]) * [double](Get-DecimalThickness $tok[1]) * $lengthIn * $steel }
        }
        '^(HSS|TS|TUBE)$' {
            if ($tok.Count -ge 3) {
                $b = [double](Get-DecimalThickness $tok[0]); $h = [double](Get-DecimalThickness $tok[1]); $t = [double](Get-DecimalThickness $tok[2])
                $area = 2 * $t * ($b + $h - 2 * $t) - 3 * (4 - [Math]::PI) * $t * $t      # outside radius 2t, inside radius t
                $each = $area * 3.4026 * $lengthFt      # lb/ft per in2 that reproduces the AISC tube weights (HSS16X8X1/2 = 76.07 lb/ft)
            }
            elseif ($tok.Count -eq 2) {
                $d = [double](Get-DecimalThickness $tok[0]); $t = [double](Get-DecimalThickness $tok[1])
                $each = [Math]::PI / 4 * ($d * $d - [Math]::Pow($d - 2 * $t, 2)) * $steel * 12 * $lengthFt
            }
        }
        '^L$' {
            if ($tok.Count -ge 3) {
                $a = [double](Get-DecimalThickness $tok[0]); $b = [double](Get-DecimalThickness $tok[1]); $t = [double](Get-DecimalThickness $tok[2])
                $each = $t * ($a + $b - $t) * $steel * 12 * $lengthFt
            }
        }
        '^(W|M|S|HP|C|MC|WT|MT|ST)$' {
            if ($size -match '[Xx](\d+(?:\.\d+)?)\s*$') { $each = [double]$Matches[1] * $lengthFt }   # AISC designation ends in lb/ft
        }
    }
    return $each * $qty
}


# Formula text (no leading "=") that returns a column of the "Sequence Notes" tab for the row whose key is KeyExpr
# (key = "<TL>|<sequence>"); blank when there is no such row or the cell is empty. Goes through workbook names
# (Seq_*, defined by Add-SequenceNotesSheet): a direct 'Sequence Notes'!F:F reference inside the Master BOM table was saved as a broken external link.
function Get-SeqNoteRef ($Column, $KeyExpr) {
    $name = @{ E = "Seq_Revises"; F = "Seq_Due"; G = "Seq_Paint"; H = "Seq_LabelNotes"; I = "Seq_LabelDue"; J = "Seq_Expl"; M = "Seq_LabelPaint" }[$Column]
    'IFERROR(INDEX({0},MATCH({1},Seq_Key,0))&"","")' -f $name, $KeyExpr
}

# Same idea for the "Assembly Exceptions" tab (names Exc_*, defined by Add-AssemblyExceptionsSheet): the EFFECTIVE value
# (override if one is set, else the sequence default) for the assembly whose number is KeyExpr; blank when the assembly
# has no row there. Column: Paint | Expl | Due | Status.
function Get-ExcRef ($Column, $KeyExpr) {
    $name = @{ Paint = "Exc_Paint"; Expl = "Exc_Expl"; Due = "Exc_Due"; Status = "Exc_Status" }[$Column]
    'IFERROR(INDEX({0},MATCH({1},Exc_Key,0))&"","")' -f $name, $KeyExpr
}

# NOTES cell of one work-order item: the folder's paint / notes (Sequence Notes), or for an assembly with an exception its
# effective paint, plus " - <explanation>" and " - DUE <date>" when the exception carries them (the due only when it differs
# from the folder's due date, which is what the work order header shows).
function Get-WorkOrderNoteFormula ($Tl, $Sequence, $Assembly) {
    $key = "`"$Tl|$Sequence`""
    $paintRef = Get-SeqNoteRef "G" $key
    $base = "IF($paintRef=`"`",IFERROR(Set_DefaultNotes,`"-`"),$paintRef)"
    $digits = "$Assembly" -replace '\D', ''
    if (-not $script:AsmExceptions -or -not $script:AsmExceptions.ContainsKey($digits)) { return "=$base" }
    $a = "`"$digits`""
    $p = Get-ExcRef "Paint" $a; $d = Get-ExcRef "Due" $a
    $dueSeq = Get-SeqNoteRef "F" $key
    $text = "=IF($p<>`"`",$p,$base)"
    # the explanation is shown only when this ASSM's exception carries its own (not the sequence's general one)
    if ($script:AsmExceptions[$digits].Explanation) { $e = Get-ExcRef "Expl" $a; $text += "&IF($e<>`"`",`" - `"&$e,`"`")" }
    return $text + "&IF(AND($d<>`"`",$d<>$dueSeq),`" - DUE `"&$d,`"`")"
}

# "Sequence Notes" tab: the one place to edit due date and paint/notes. One row per transmittal + sequence (after the REV move).
# The Master BOM, Folder Labels, TL Labels and TERRA Work Order read these cells by formula (key in column A = "<TL>|<sequence>").
function Add-SequenceNotesSheet {
    param($Workbook, $Rows)

    $sheet = $Workbook.Sheets.Add([Type]::Missing, $Workbook.Sheets.Item($Workbook.Sheets.Count))
    $sheet.Name = "Sequence Notes"
    $sheet.Cells.Font.Name = "Arial"
    $n = @($Rows).Count
    $sheet.Range("B2:G$($n + 2)").NumberFormat = "@"       # typed dates stay text, so the labels print them as typed
    $sheet.Range("H2:M$($n + 2)").NumberFormat = "General"  # formula columns (label notes, due, paint) are never Text
    # Everything goes down in ONE array write (header row, data, formulas, note): in Windows PowerShell a single-cell Value2
    # write followed by an array write on the same sheet throws InvalidCastException.
    # A:I as before; J = the sequence's Explanation (TL Notes tab); K:L are filled in by Add-SequenceNotesExceptionColumns when ASSM exceptions exist
    $data = New-Object "object[,]" ($n + 1), 14
    $headers = @("Key", "Transmittal", "Sequence", "Rev", "Revises", "Due Date", "Paint / Notes", "Label Notes", "Label Due", "Explanation")
    for ($c = 0; $c -lt $headers.Count; $c++) { $data[0, $c] = $headers[$c] }
    $data[0, 12] = "Label Paint"
    $data[0, 13] = "Edit the yellow cells (Due Date, Paint / Notes, Explanation). Master BOM, Folder Labels, TL Labels and TERRA Work Order follow. Blank paint prints the Settings default on work orders. ASSM-specific paint / due / explanation go on the Assembly Exceptions tab."
    for ($i = 0; $i -lt $n; $i++) {
        $r = $Rows[$i]; $x = $i + 2
        $data[($i + 1), 0] = "=B$x&`"|`"&C$x"
        $data[($i + 1), 1] = $r.TL
        $data[($i + 1), 2] = $r.Sequence
        $data[($i + 1), 3] = if ($r.IsRev) { "REV" } else { "" }
        $data[($i + 1), 4] = $r.Revises
        $data[($i + 1), 5] = $r.DueDate
        $data[($i + 1), 6] = $r.Paint
        $data[($i + 1), 7] = "=IF(E$x<>`"`",`"REVISES `"&E$x&IF(M$x<>`"`",`" - `"&M$x,`"`"),M$x)"
        $data[($i + 1), 12] = "=G$x"       # M: the paint / exception text WITHOUT the REVISES part (the folder label shows REVISES on its own line)
        $data[($i + 1), 8] = "=IF(F$x=`"`",`"DUE    /    /`",`"DUE `"&F$x)"
        $data[($i + 1), 9] = $r.Explanation
    }
    $sheet.Range("A1").Resize($n + 1, 14).Value2 = $data
    foreach ($nm in @(@("Seq_Key", "A"), @("Seq_Due", "F"), @("Seq_Paint", "G"), @("Seq_LabelNotes", "H"), @("Seq_LabelDue", "I"), @("Seq_Expl", "J"), @("Seq_Revises", "E"), @("Seq_LabelPaint", "M"))) {
        [void]$Workbook.Names.Add($nm[0], "='Sequence Notes'!`$$($nm[1]):`$$($nm[1])")
    }
    if ($n -gt 0) {
        $sheet.Range("F2:G$($n + 1)").Interior.Color = Get-OleColor 255 242 204     # inputs
        $sheet.Range("J2:J$($n + 1)").Interior.Color = Get-OleColor 255 242 204
        $sheet.Range("A2:A$($n + 1)").Font.Color = Get-OleColor 128 128 128
        $sheet.Range("H2:I$($n + 1)").Font.Color = Get-OleColor 128 128 128
    }
    $hdr = $sheet.Range("A1:J1")
    $hdr.Font.Bold = $true
    $hdr.Font.Color = Get-OleColor 255 255 255
    $hdr.Interior.Color = Get-OleColor 27 54 93
    $hdr = $sheet.Range("M1")
    $hdr.Font.Bold = $true
    $hdr.Font.Color = Get-OleColor 255 255 255
    $hdr.Interior.Color = Get-OleColor 27 54 93
    $sheet.Range("M2:M$($n + 1)").Font.Color = Get-OleColor 128 128 128
    $sheet.Columns.Item(13).ColumnWidth = [double]22
    $sheet.Range("N1").Font.Italic = $true
    $widths = [double[]]@(16, 14, 10, 7, 22, 14, 44, 44, 16, 30)   # doubles: the COM binder caches the first ColumnWidth argument type and later double writes would fail
    for ($c = 0; $c -lt $widths.Count; $c++) { $sheet.Columns.Item($c + 1).ColumnWidth = $widths[$c] }
    [void]$sheet.Range("A1:J$($n + 1)").AutoFilter()
    $sheet.Activate()
    $Workbook.Application.ActiveWindow.SplitRow = 1
    $Workbook.Application.ActiveWindow.FreezePanes = $true
    return $sheet
}

# Writes a 2-D array to a sheet starting at A1 in one go. If Excel refuses the bulk write (it has thrown "Insufficient memory"
# for formula arrays), falls back to cell by cell so a single bad cell is named in the log and skipped instead of stopping the run.
function Write-SheetArray {
    param($Sheet, $Data, [int]$RowCount, [int]$ColCount)
    try {
        $Sheet.Range("A1").Resize($RowCount, $ColCount).Value2 = $Data
        return
    }
    catch {
        Write-Log "Bulk write to '$($Sheet.Name)' failed ($($_.Exception.Message)); writing cell by cell." "Yellow"
    }
    $bad = 0
    for ($r = 0; $r -lt $RowCount; $r++) {
        for ($c = 0; $c -lt $ColCount; $c++) {
            $v = $Data[$r, $c]
            if ($null -eq $v -or "$v" -eq "") { continue }
            try {
                $cell = $Sheet.Cells.Item($r + 1, $c + 1)
                if ("$v".StartsWith("=")) { $cell.Formula = "$v" } else { $cell.Value2 = "$v" }
            }
            catch {
                $bad++
                if ($bad -le 5) { Write-Log "  Could not write row $($r + 1), column $($c + 1) ('$("$v".Substring(0, [Math]::Min(60, "$v".Length)))'): $($_.Exception.Message)" "Yellow" }
            }
        }
    }
    if ($bad -gt 0) { Write-Log "  $bad cell(s) on '$($Sheet.Name)' could not be written." "Yellow" }
}

# "Assembly Exceptions" tab: ASSM-specific overrides of the sequence's paint / explanation / due date, read from the Required
# Assm workbook's Exceptions tab. One row per exception ASSM that is in this run (Rows: Assembly, TL, Sequence, Paint,
# Explanation, DueDate = the overrides), then the ones that are not (NotInRun: Assembly, Paint, Explanation, DueDate, Why).
# Defaults and effective values are formulas (sequence default from Sequence Notes; override else default), so editing an
# override (yellow) updates the Master BOM, work orders, labels and statistics. Defines Exc_Key / Exc_FolderKey / Exc_Paint /
# Exc_Expl / Exc_Due / Exc_Status. Must be built after the Sequence Notes tab.
function Add-AssemblyExceptionsSheet {
    param($Workbook, $Rows, $NotInRun)

    $sheet = $Workbook.Sheets.Add([Type]::Missing, $Workbook.Sheets.Item($Workbook.Sheets.Count))
    $sheet.Name = "Assembly Exceptions"
    $sheet.Cells.Font.Name = "Arial"
    $rows = @($Rows); $nIn = $rows.Count
    $outs = @($NotInRun); $nOut = $outs.Count
    $total = $nIn + $nOut
    $sheet.Range("A2:C$($total + 2)").NumberFormat = "@"       # not D: the Folder Key column holds a formula, which a Text cell would keep as text
    $sheet.Range("H2:J$($total + 2)").NumberFormat = "@"      # typed dates stay text, same as Sequence Notes
    # One array write for everything (see Add-SequenceNotesSheet)
    $data = New-Object "object[,]" ($total + 1), 16
    $headers = @("Assembly", "Transmittal", "Sequence", "Folder Key", "Default Paint / Notes", "Default Explanation", "Default Due Date",
                 "Override Paint / Notes", "Override Explanation", "Override Due Date", "Effective Paint / Notes", "Effective Explanation", "Effective Due Date", "Status")
    for ($c = 0; $c -lt $headers.Count; $c++) { $data[0, $c] = $headers[$c] }
    $data[0, 15] = "Overrides come from the Required Assm Exceptions tab (edit the yellow cells here to change them). A blank override uses the sequence default from the Sequence Notes tab. Master BOM, TERRA Work Order and Folder Labels follow."
    for ($i = 0; $i -lt $nIn; $i++) {
        $r = $rows[$i]; $x = $i + 2
        $data[($i + 1), 0] = $r.Assembly
        $data[($i + 1), 1] = $r.TL
        $data[($i + 1), 2] = $r.Sequence
        $data[($i + 1), 3] = "=B$x&`"|`"&C$x"
        $data[($i + 1), 4] = "=" + (Get-SeqNoteRef "G" "D$x")
        $data[($i + 1), 5] = "=" + (Get-SeqNoteRef "J" "D$x")
        $data[($i + 1), 6] = "=" + (Get-SeqNoteRef "F" "D$x")
        if ($r.Paint) { $data[($i + 1), 7] = $r.Paint }
        if ($r.Explanation) { $data[($i + 1), 8] = $r.Explanation }
        if ($r.DueDate) { $data[($i + 1), 9] = $r.DueDate }
        $data[($i + 1), 10] = "=IF(H$x<>`"`",H$x,E$x)"
        $data[($i + 1), 11] = "=IF(I$x<>`"`",I$x,F$x)"
        $data[($i + 1), 12] = "=IF(J$x<>`"`",J$x,G$x)"
        $data[($i + 1), 13] = "=IF(COUNTIF(H${x}:J$x,`"?*`")>0,`"Exception set`",`"Uses default`")"
    }
    for ($j = 0; $j -lt $nOut; $j++) {
        $o = $outs[$j]; $row = $nIn + 1 + $j
        $data[$row, 0] = $o.Assembly
        if ($o.Paint) { $data[$row, 7] = $o.Paint }
        if ($o.Explanation) { $data[$row, 8] = $o.Explanation }
        if ($o.DueDate) { $data[$row, 9] = $o.DueDate }
        $data[$row, 13] = "Not in this run: $($o.Why)"
    }
    Write-SheetArray -Sheet $sheet -Data $data -RowCount ($total + 1) -ColCount 16
    foreach ($nm in @(@("Exc_Key", "A"), @("Exc_FolderKey", "D"), @("Exc_Paint", "K"), @("Exc_Expl", "L"), @("Exc_Due", "M"), @("Exc_Status", "N"))) {
        [void]$Workbook.Names.Add($nm[0], "='Assembly Exceptions'!`$$($nm[1]):`$$($nm[1])")
    }
    if ($total -gt 0) {
        $sheet.Range("H2:J$($total + 1)").Interior.Color = Get-OleColor 255 242 204      # inputs
        $sheet.Range("D2:G$($total + 1)").Font.Color = Get-OleColor 128 128 128
        $sheet.Range("K2:M$($total + 1)").Font.Bold = $true
    }
    $hdr = $sheet.Range("A1:N1")
    $hdr.Font.Bold = $true
    $hdr.Font.Color = Get-OleColor 255 255 255
    $hdr.Interior.Color = Get-OleColor 27 54 93
    $sheet.Range("P1").Font.Italic = $true
    $widths = [double[]]@(12, 12, 10, 16, 22, 22, 14, 22, 22, 14, 22, 22, 14, 30)
    for ($c = 0; $c -lt $widths.Count; $c++) { $sheet.Columns.Item($c + 1).ColumnWidth = $widths[$c] }
    [void]$sheet.Range("A1:N$($total + 1)").AutoFilter()
    $sheet.Activate()
    $Workbook.Application.ActiveWindow.SplitRow = 1
    $Workbook.Application.ActiveWindow.FreezePanes = $true
    return $sheet
}

# Sequence Notes columns K:L and the label notes (H) once the Assembly Exceptions tab exists: how many exception ASSMs sit in the
# folder and what the first one's effective paint says, appended to the Label Notes ("GREY PAINT - 12 ASSM NO PAINT").
function Add-SequenceNotesExceptionColumns {
    param($Workbook, [int]$RowCount)

    $sheet = $Workbook.Sheets.Item("Sequence Notes")
    $last = $RowCount + 1
    if ($RowCount -lt 1) { return }
    $f = New-Object "object[,]" $RowCount, 4
    for ($i = 0; $i -lt $RowCount; $i++) {
        $x = $i + 2
        # M = paint plus the exception text; H = label notes = REVISES (if any) plus M
        $paintText = "G$x&IF(K$x>0,IF(G$x<>`"`",`" - `",`"`")&K$x&`" ASSM `"&IF(L$x<>`"`",L$x,`"EXCEPTION`"),`"`")"
        $f[$i, 0] = "=IF(E$x<>`"`",`"REVISES `"&E$x&IF(M$x<>`"`",`" - `"&M$x,`"`"),M$x)"
        $f[$i, 3] = "=$paintText"
        $f[$i, 1] = "=COUNTIFS(Exc_FolderKey,A$x,Exc_Status,`"Exception set`")"
        $f[$i, 2] = "=IFERROR(INDEX(Exc_Paint,MATCH(A$x,Exc_FolderKey,0))&`"`",`"`")"
    }
    # These columns must be General: a Text-formatted cell keeps a formula as plain text, and the folder label would then print the formula itself
    $sheet.Range("H2:M$last").NumberFormat = "General"
    # H is the label notes (rewritten with the exception text), K:L are new
    for ($i = 0; $i -lt $RowCount; $i++) { $sheet.Cells.Item($i + 2, 8).Formula = $f[$i, 0] }
    $sheet.Cells.Item(1, 11).Value2 = "Exception ASSMs"
    $sheet.Cells.Item(1, 12).Value2 = "Exception Paint"
    for ($i = 0; $i -lt $RowCount; $i++) {
        $sheet.Cells.Item($i + 2, 11).Formula = $f[$i, 1]
        $sheet.Cells.Item($i + 2, 12).Formula = $f[$i, 2]
        $sheet.Cells.Item($i + 2, 13).Formula = $f[$i, 3]
    }
    # Check: any cell that still holds a formula as text is written again as a real formula
    $fix = @(@(8, 0), @(11, 1), @(12, 2), @(13, 3))
    for ($i = 0; $i -lt $RowCount; $i++) {
        foreach ($c in $fix) {
            $cell = $sheet.Cells.Item($i + 2, $c[0])
            if (-not $cell.HasFormula) { $cell.NumberFormat = "General"; $cell.Formula = $f[$i, $c[1]] }
        }
    }
    $hdr = $sheet.Range("K1:L1")
    $hdr.Font.Bold = $true
    $hdr.Font.Color = Get-OleColor 255 255 255
    $hdr.Interior.Color = Get-OleColor 27 54 93
    $sheet.Range("K2:L$last").Font.Color = Get-OleColor 128 128 128
    $sheet.Columns.Item(11).ColumnWidth = [double]16
    $sheet.Columns.Item(12).ColumnWidth = [double]22
}

# "37'-7 13/16" from a KISS length in millimeters (nearest 1/16")
function Format-FeetInches16 ($lengthStr) {
    $mm = 0.0
    if (-not [double]::TryParse(("$lengthStr").Trim(), [ref]$mm)) { return "$lengthStr" }
    $sixteenths = [int][Math]::Round($mm / 25.4 * 16, [MidpointRounding]::AwayFromZero)
    $feet = [Math]::Floor($sixteenths / 192)
    $rem = $sixteenths - $feet * 192
    $inches = [Math]::Floor($rem / 16)
    $frac = $rem - $inches * 16
    $out = "$feet'-$inches"
    if ($frac -gt 0) {
        $g = $frac; $d = 16
        while ($g % 2 -eq 0 -and $d % 2 -eq 0 -and $g -gt 0) { $g /= 2; $d /= 2 }
        $out += " $g/$d"
    }
    return $out
}

# One row per (source TL, assembly): the assembly-level facts shared by the work orders and the Master BOM columns.
# Part qtys in a KISS D block are totals for the assembly qty. An assembly listed in a REV transmittal (Required Assm)
# is placed on that REV (TlNumber) instead of its original TL.
function Get-AssemblyRows {
    param($MasterData, $RevAssemblies = $null)

    $rows = foreach ($g in ($MasterData | Group-Object -Property TL, Assembly)) {
        $parts = @($g.Group)
        $main = @($parts | Where-Object { $_.PartMark -eq $_.MainMark -and $_.Assembly -eq $_.MainMark })[0]
        if (-not $main) { $main = $parts[0] }
        $asmQty = [int]$main.Qty; if ($asmQty -lt 1) { $asmQty = 1 }
        $wt = 0.0
        foreach ($p in $parts) { $wt += Get-KssPartWeight $p.Shape $p.Size $p.Length $p.Qty }
        $size = "$($main.Size)"
        $desc = if ($size -match '^[A-Za-z]') { $size } else { "$($main.Shape)$size" }
        # "HSS16X8X1/2" -> "HSS16 x 8 x 1/2", "SHT10GAX5-1/2" -> "SHT10ga x 5 1/2"
        $desc = $desc -replace '(?<=[\d/]|GA)[xX](?=[\d.])', ' x '
        $desc = ($desc -replace '(\d)-(\d+/\d+)', '$1 $2') -creplace '(?<=\d)GA', 'ga'
        $assm = "$($main.Assembly)"
        $seq = if ($assm.Length -ge 4) { $assm.Substring(0, 4) } else { $assm }
        $tl = "$($main.TL)"
        [PSCustomObject]@{
            TL = $tl; Sequence = $seq; Assembly = $assm; Qty = $asmQty
            Description = $desc; Remark = "$($main.Description)"; Length = Format-FeetInches16 $main.Length
            WeightTotal = $wt; WeightEach = $wt / $asmQty
        }
    }
    foreach ($row in $rows) {
        $own = [int]($row.TL -replace '\D', '0')
        $tlNumber = if ($RevAssemblies -and $RevAssemblies.ContainsKey($row.Assembly)) { [int]$RevAssemblies[$row.Assembly] } else { $own }
        $row | Add-Member -NotePropertyName TlNumber -NotePropertyValue $tlNumber -PassThru -Force
    }
}

# One work order per transmittal + sequence (a folder per TL, a folder per sequence inside it).
# Revises = "TlNumber|Sequence" -> text of the transmittals a REV replaces (blank for non-REV).
function Get-WorkOrderPages {
    param($AssemblyRows, $SeqNotes, $TlNames = $null, $DueDates = $null, $Revises = $null)

    foreach ($g in ($AssemblyRows | Group-Object -Property TlNumber, Sequence)) {
        $first = $g.Group[0]
        $key = "$($first.TlNumber)|$($first.Sequence)"
        $items = @($g.Group | Group-Object -Property Assembly | ForEach-Object { $_.Group | Select-Object -Last 1 } | Sort-Object Assembly)
        $note = if ($SeqNotes) { $SeqNotes[$first.Sequence] } else { $null }
        $tlName = if ($TlNames -and $TlNames.ContainsKey($first.TlNumber)) { $TlNames[$first.TlNumber] } else { "TL$($first.TlNumber)" }
        [PSCustomObject]@{
            Sequence = $first.Sequence
            TL = $tlName
            TlNumber = $first.TlNumber
            IsRev = ($tlName -like 'TLR*')
            Revises = if ($Revises -and $Revises.ContainsKey($key)) { $Revises[$key] } else { "" }
            DueDate = if ($DueDates -and $DueDates.ContainsKey($key)) { $DueDates[$key] } else { "" }
            Paint = if ($note -and $note.Coating) { $note.Coating } else { "" }
            Explanation = if ($note -and $note.Explanation) { $note.Explanation } else { "" }
            Items = $items
        }
    }
}
# Splits the Exceptions-tab overrides into the ASSMs that are in this run (with the transmittal they are placed on and their
# sequence) and those that are not (with the reason). One row per ASSM number.
function Get-ExceptionRows {
    param($ExceptionMap, $AsmRows, $TlNames, $WorkbookTLs)

    $inRun = [System.Collections.Generic.List[object]]::new()
    $notInRun = [System.Collections.Generic.List[object]]::new()
    $seen = @{}
    foreach ($row in @($AsmRows | Sort-Object { [int]$_.TlNumber }, Sequence, Assembly)) {
        $digits = "$($row.Assembly)" -replace '\D', ''
        if (-not $ExceptionMap -or -not $ExceptionMap.ContainsKey($digits) -or $seen.ContainsKey($digits)) { continue }
        $seen[$digits] = $true
        $ex = $ExceptionMap[$digits]
        $tlName = if ($TlNames -and $TlNames.ContainsKey([int]$row.TlNumber)) { $TlNames[[int]$row.TlNumber] } else { "TL$($row.TlNumber)" }
        $inRun.Add([PSCustomObject]@{ Assembly = $digits; TL = $tlName; Sequence = $row.Sequence; Paint = $ex.Paint; Explanation = $ex.Explanation; DueDate = $ex.DueDate })
    }
    if ($ExceptionMap) {
        foreach ($k in @($ExceptionMap.Keys | Sort-Object)) {
            if ($seen.ContainsKey($k)) { continue }
            $ex = $ExceptionMap[$k]
            $inSheet = @($WorkbookTLs | Where-Object { $_.SeqAssemblies.Values | Where-Object { $_.Contains($k) } }).Count -gt 0
            $why = if ($inSheet) { "its transmittal's .kss is not in the selected files" } else { "not listed in Sheet1 of the Required Assm workbook" }
            $notInRun.Add([PSCustomObject]@{ Assembly = $k; Paint = $ex.Paint; Explanation = $ex.Explanation; DueDate = $ex.DueDate; Why = $why })
        }
    }
    return [PSCustomObject]@{ InRun = @($inRun); NotInRun = @($notInRun) }
}

function Add-WorkOrderSheet {
    param($Workbook, $Pages, [string]$LogoBase64)   # job, customer job, PMs, issued date and CWI come from the Settings tab (Set_*)

    $sheet = $Workbook.Sheets.Add([Type]::Missing, $Workbook.Sheets.Item($Workbook.Sheets.Count))
    $sheet.Name = "TERRA Work Order"
    $sheet.Cells.NumberFormat = "@"
    $sheet.Cells.Font.Name = "Arial"
    $sheet.Cells.Font.Size = 9.5

    # 17 columns cut at every x position used by the report's two header grids and the item grid (points, left margin = 0)
    $edges = @(0, 28.8, 50.4, 100.8, 108, 118.4, 194.4, 201.6, 234, 280.8, 327.6, 345.6, 378, 381.6, 429.8, 453.6, 481.9, 554.4)
    $edges = @(0, 28.8, 50.4, 100.8, 108, 118.4, 194.4, 201.6, 234, 280.8, 327.6, 345.6, 378, 381.6, 429.8, 453.6, 482, 554.4)
    for ($c = 1; $c -le 17; $c++) {
        $target = $edges[$c] - $edges[$c - 1]
        $col = $sheet.Columns.Item($c)
        $w = $target / 5.4
        for ($k = 0; $k -lt 10; $k++) {
            $col.ColumnWidth = $w
            $cur = [double]$col.Width
            if ([Math]::Abs($cur - $target) -lt 0.4) { break }
            $w = $w * ($target / $cur)
        }
    }

    $dark = 38 + 38 * 256 + 38 * 65536    # RGB(38,38,38)
    $white = 16777215
    # Alignment: xlCenter -4108, xlLeft -4131, xlRight -4152. Borders: xlThick 4, xlMedium -4138, xlContinuous 1, xlDash -4115.
    $box = {
        param($rng, $thickness)
        foreach ($edge in 7, 8, 9, 10) { $bd = $rng.Borders.Item($edge); $bd.LineStyle = 1; $bd.Weight = $thickness; $bd.Color = 0 }
    }
    $labelCell = {
        param($r, $c1, $c2, $text)
        $rng = $sheet.Range($sheet.Cells.Item($r, $c1), $sheet.Cells.Item($r, $c2))
        $rng.Merge()
        $rng.Value2 = $text
        $rng.Interior.Color = $dark
        $rng.Font.Color = $white
        $rng.Font.Underline = 2
        $rng.HorizontalAlignment = -4108
        $rng.VerticalAlignment = -4108
        & $box $rng 4
    }
    $valueCell = {
        param($r, $c1, $c2, $text, $fmt = "General")
        $rng = $sheet.Range($sheet.Cells.Item($r, $c1), $sheet.Cells.Item($r, $c2))
        $rng.Merge()
        if ("$text".StartsWith("=")) { Set-CellFormulaText $rng $text $fmt } else { $rng.Value2 = $text }
        $rng.HorizontalAlignment = -4108
        $rng.VerticalAlignment = -4108
        $rng.WrapText = $true
        & $box $rng 4
    }

    $logoPath = $null
    if ($LogoBase64) {
        $logoPath = Join-Path ([System.IO.Path]::GetTempPath()) "terra_wo_logo.jpg"
        [System.IO.File]::WriteAllBytes($logoPath, [Convert]::FromBase64String($LogoBase64))
    }

    $createdText = "Report Created: $((Get-Date).ToString('MM/dd/yyyy h:mm tt', [System.Globalization.CultureInfo]::InvariantCulture))"
    $firstCap = 16    # items that fit under the full header; continuation pages (table header only) fit 23
    $contCap = 23
    $grey = 242 + 242 * 256 + 242 * 65536
    $row = 1
    $pageStarts = @()

    foreach ($wo in $Pages) {
        # Split the work order's items into pages
        $chunkList = [System.Collections.Generic.List[object]]::new()
        $queue = @($wo.Items)
        $cap = $firstCap
        do {
            $take = [Math]::Min($cap, $queue.Count)
            $chunkList.Add(@($queue | Select-Object -First $take))
            $queue = @($queue | Select-Object -Skip $take)
            $cap = $contCap
        } while ($queue.Count -gt 0)
        $chunks = $chunkList.Count
        $itemNo = 0
        $sumRanges = @()

        for ($pg = 1; $pg -le $chunks; $pg++) {
            $start = $row
            $pageStarts += $start
            $pageItems = @($chunkList[$pg - 1])
            $isFirst = ($pg -eq 1)
            $isLast = ($pg -eq $chunks)

            # Row heights follow the report: 79.2 address, 14.4 / 28.8 header grids, 21.6 gap, then 14.4 table header, 7.2 gap
            $h = if ($isFirst) { @(79.2, 14.4, 28.8, 14.4, 28.8, 21.6, 14.4, 7.2) } else { @(14.4, 7.2) }
            for ($i = 0; $i -lt $h.Count; $i++) { $sheet.Rows.Item($start + $i).RowHeight = $h[$i] }

            if ($isFirst) {
                $addr = $sheet.Range($sheet.Cells.Item($start, 1), $sheet.Cells.Item($start, 10))
                $addr.Merge()
                $addr.Value2 = "ADVANTAGE TERRAFAB`n400 S. 45TH STREET EAST`nMUSKOGEE, OK 74403`nPHONE: (918) 681-4496"
                $addr.Font.Bold = $true
                $addr.Font.Size = 11.5
                $addr.WrapText = $true
                $addr.HorizontalAlignment = -4131
                $addr.VerticalAlignment = -4108
                $addr.IndentLevel = 1
                if ($logoPath) {
                    $top = $sheet.Cells.Item($start, 1).Top
                    [void]$sheet.Shapes.AddPicture($logoPath, 0, -1, 338.4, $top, 217.44, 72)
                }

                $r1 = $start + 1; $r2 = $start + 2; $r3 = $start + 3; $r4 = $start + 4
                & $labelCell $r1 1 4 "PM"
                & $labelCell $r1 5 7 "ATF JOB / WO #"
                & $labelCell $r1 8 11 "ISSUED TO SHOP DATE"
                & $labelCell $r1 12 15 "DATE DUE"
                & $labelCell $r1 16 17 "CWI REQ'D"
                & $valueCell $r2 1 4 "=Set_ProjectManagers"
                & $valueCell $r2 5 7 "=TEXTJOIN("" / "",TRUE,Set_OurJob,""$($wo.Sequence)"")"
                & $valueCell $r2 8 11 "=Set_IssuedDate" "m/d/yy"
                & $valueCell $r2 12 15 ""
                $dueCellWo = $sheet.Cells.Item($r2, 12)
                $dueCellWo.NumberFormat = "General"
                $dueRef = Get-SeqNoteRef "F" "`"$($wo.TL)|$($wo.Sequence)`""
                $dueCellWo.Formula = "=IF($dueRef=`"`",IFERROR(Set_DefaultDue,`"3 WKS AFTER MATERIAL ARRIVES`"),$dueRef)"
                & $valueCell $r2 16 17 "=Set_CWI"
                & $labelCell $r3 1 3 "DWGS APPROVED"
                & $labelCell $r3 4 6 "CUSTOMER JOB#"
                & $labelCell $r3 7 9 "SEQUENCE"
                & $labelCell $r3 10 13 "NOTES / REMARKS"
                & $labelCell $r3 14 16 "DATE COMPLETED"
                & $labelCell $r3 17 17 "QC DATE"
                & $valueCell $r4 1 3 ""
                & $valueCell $r4 4 6 "=Set_CustomerJob"
                & $valueCell $r4 7 9 $wo.Sequence
                & $valueCell $r4 10 13 $wo.TL
                & $valueCell $r4 14 16 ""
                & $valueCell $r4 17 17 ""
            }

            # Item table header
            $hr = $start + $h.Count - 2
            & $labelCell $hr 1 1 "ITEM"
            & $labelCell $hr 2 2 "Qty"
            & $labelCell $hr 3 5 "PART #"
            & $labelCell $hr 6 8 "DESCRIPTION"
            & $labelCell $hr 9 10 "REMARK"
            & $labelCell $hr 11 12 "LENGTH"
            & $labelCell $hr 13 14 "W# EA."
            & $labelCell $hr 15 16 "TOTAL W#"
            & $labelCell $hr 17 17 "NOTES"

            # Items: even rows bold on light grey, odd rows plain
            $first = $start + $h.Count
            $n = 0
            foreach ($it in $pageItems) {
                $r = $first + $n
                $itemNo++
                $sheet.Rows.Item($r).RowHeight = 28.8
                $spans = @(@(1, 1), @(2, 2), @(3, 5), @(6, 8), @(9, 10), @(11, 12), @(13, 14), @(15, 16), @(17, 17))
                foreach ($sp in $spans) {
                    $rng = $sheet.Range($sheet.Cells.Item($r, $sp[0]), $sheet.Cells.Item($r, $sp[1]))
                    $rng.Merge()
                    $rng.HorizontalAlignment = -4108
                    $rng.VerticalAlignment = -4108
                }
                $sheet.Cells.Item($r, 1).NumberFormat = "0"; $sheet.Cells.Item($r, 1).Value2 = $itemNo
                $sheet.Cells.Item($r, 2).NumberFormat = "0"; $sheet.Cells.Item($r, 2).Value2 = [int]$it.Qty
                $sheet.Cells.Item($r, 3).Value2 = $it.Assembly
                $sheet.Cells.Item($r, 6).Value2 = $it.Description
                $sheet.Cells.Item($r, 9).Value2 = $it.Remark
                $sheet.Cells.Item($r, 11).Value2 = $it.Length
                $sheet.Cells.Item($r, 15).NumberFormat = "#,##0"; $sheet.Cells.Item($r, 15).Value2 = [double]$it.WeightTotal
                $sheet.Cells.Item($r, 13).NumberFormat = "#,##0"; $sheet.Cells.Item($r, 13).Formula = "=O$r/B$r"
                $sheet.Cells.Item($r, 17).NumberFormat = "General"
                # paint/notes live on the Sequence Notes; an assembly with an exception shows its own paint (Assembly Exceptions tab)
                $sheet.Cells.Item($r, 17).Formula = Get-WorkOrderNoteFormula $wo.TL $wo.Sequence $it.Assembly
                $sheet.Cells.Item($r, 17).WrapText = $true
                if ($itemNo % 2 -eq 0) {
                    $line = $sheet.Range($sheet.Cells.Item($r, 1), $sheet.Cells.Item($r, 17))
                    $line.Interior.Color = $grey
                    $line.Font.Bold = $true
                }
                # dotted divider between W# EA. and TOTAL W#
                $bd = $sheet.Cells.Item($r, 15).Borders.Item(7)
                $bd.LineStyle = -4118; $bd.Weight = 2; $bd.Color = 0
                $n++
            }
            if ($pageItems.Count -gt 0) { $sumRanges += "O$($first):O$($first + $pageItems.Count - 1)" }

            # Total row (after the last item of the work order), then the closing rule
            $tr = $first + $pageItems.Count
            $sheet.Rows.Item($tr).RowHeight = 21.6
            if ($isLast) {
                $tl = $sheet.Range($sheet.Cells.Item($tr, 11), $sheet.Cells.Item($tr, 12))
                $tl.Merge(); $tl.Value2 = "Total:"; $tl.Font.Bold = $true
                $tl.HorizontalAlignment = -4152; $tl.VerticalAlignment = -4107
                $tv = $sheet.Range($sheet.Cells.Item($tr, 15), $sheet.Cells.Item($tr, 16))
                $tv.Merge(); $tv.NumberFormat = "#,##0"
                $tv.HorizontalAlignment = -4108; $tv.VerticalAlignment = -4107
                $sheet.Cells.Item($tr, 15).Formula = "=SUM($($sumRanges -join ','))"
            }
            if ($isLast) {
                $rule = $sheet.Range($sheet.Cells.Item($tr, 1), $sheet.Cells.Item($tr, 17)).Borders.Item(9)
                $rule.LineStyle = 1; $rule.Weight = -4138; $rule.Color = 0
            }

            # Filler so the footer lands at the bottom of the page, then the footer (rule above and below)
            $used = ($h | Measure-Object -Sum).Sum + 28.8 * $pageItems.Count + 21.6
            $ft = $tr + 1
            $remaining = [double](714.2 - $used)
            while ($remaining -gt 0.5) {               # Excel caps a row at 409.5 pt
                $sheet.Rows.Item($ft).RowHeight = [Math]::Min(400.0, $remaining)
                $remaining -= 400.0
                $ft++
            }
            $sheet.Rows.Item($ft).RowHeight = 14.4
            $fl = $sheet.Range($sheet.Cells.Item($ft, 1), $sheet.Cells.Item($ft, 8))
            $fl.Merge(); $fl.Value2 = "Page $pg of $chunks"
            $fr2 = $sheet.Range($sheet.Cells.Item($ft, 9), $sheet.Cells.Item($ft, 17))
            $fr2.Merge(); $fr2.Value2 = $createdText
            $foot = $sheet.Range($sheet.Cells.Item($ft, 1), $sheet.Cells.Item($ft, 17))
            $foot.Font.Name = "Microsoft Sans Serif"; $foot.Font.Size = 7
            $fl.HorizontalAlignment = -4131; $fr2.HorizontalAlignment = -4152
            $foot.VerticalAlignment = -4108
            foreach ($seg in $fl, $fr2) {
                foreach ($edge in 8, 9) { $bd = $seg.Borders.Item($edge); $bd.LineStyle = 1; $bd.Weight = -4138; $bd.Color = 0 }
            }

            $row = $ft + 1
        }
    }

    try {
        try { $sheet.Application.PrintCommunication = $false } catch { }     # batch the printer-driver round trips
        $ps = $sheet.PageSetup
        $ps.PrintArea = "`$A`$1:`$Q`$$($row - 1)"
        $ps.Orientation = 1
        $ps.PaperSize = 1                         # Letter
        $ps.LeftMargin = 28.08; $ps.RightMargin = 28.08
        $ps.TopMargin = 28.08; $ps.BottomMargin = 28.08
        $ps.HeaderMargin = 0; $ps.FooterMargin = 0
        $ps.CenterHorizontally = $true
        try { $sheet.Application.PrintCommunication = $true } catch { }
        $sheet.ResetAllPageBreaks()
        foreach ($ps0 in ($pageStarts | Select-Object -Skip 1)) { [void]$sheet.HPageBreaks.Add($sheet.Cells.Item($ps0, 1)) }
        try { $sheet.Application.PrintCommunication = $false } catch { }
        $ps.Zoom = $false
        $ps.FitToPagesWide = 1
        $ps.FitToPagesTall = $false
        try { $sheet.Application.PrintCommunication = $true } catch { }
    }
    catch {
        Write-Log "TERRA Work Order tab built, but page setup failed (is a printer installed?): $($_.Exception.Message)" "Yellow"
    }
    return $sheet
}

$script:TerraLogoBase64 = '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'

# Blank Required Assm workbook (Sheet1, Table1 Transposed, Sequences in Each TL, Sequences by TL, TL Notes, Exceptions): all formulas,
# tables and formatting, no data. Written out by menu choice 3. To change it: write a copy, edit it in Excel, re-embed the saved .xlsx as base64.
$script:RequiredAssmTemplateBase64 = (@'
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
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAC8lctOwzAQRfdI/EPkPXHTRwqoaRcgpC7YQPmAkTNNoiZ25Bke+XusAAmRKsMiynKu5TtH1/Z4s/uoyuAN
LRVGJyIKZyJArUxa6CwRL4eHq2sREINOoTQaE9Egid328mLzhCWw20R5UVPgXDQlImeub6UklWMFFJoatVs5GlsBu9JmsgZ1ggzlfDaLpf3tIbYDz2CfJsLuU9f/0NSu89/e5ngsFN4b
9Vqh5jMtJDsudIZgM+REtOWXGIUOVMjzDIsxGd6NPVGOyD1HJ5FsVxY+mPXEMGsfTDQfk0ZBqe5yKHQfTSf5KEaF+Mf5zL2RTHw+3psbTwwTe5OJxqRpX8ojMqTA0F+Y6lvxgawmTmXl
TcWN3PEmHOVgMX1m6wY49akMZB/NcuJolj6Ym1GT4aZ0n1c3/Kmtf9rLwX+2/QQAAP//AwBQSwMEFAAGAAgAAAAhAAwkxFlLmwAA4KIEABgAAAB4bC93b3Jrc2hlZXRzL3NoZWV0MS54
bWys3VuT3OaR5vH7jdjvwOC9RTZPTSkkTYAFoIDC+VSnO5pqWQyTooakfNiN/e6b1YWszhf/nBmVwxMey/4pX6C6nn6IZnfK/P4//vHxw6O/3X3+8v7Trz88vvnm6eNHd7+++/TT+1//
8sPjaUz/9Prxoy9f3/7609sPn369++HxP+++PP6PH//3//r+758+//XLL3d3Xx/JFX798sPjX75+/e27J0++vPvl7uPbL998+u3uV/k7P3/6/PHtV/mvn//y5Mtvn+/e/nR/6OOHJ8+e
Pn315OPb978+Pl/hu89/5Bqffv75/bu7+NO73z/e/fr1fJHPdx/efpXX/+WX97990at9fPdHLvfx7ee//v7bn959+vibXOLP7z+8//rP+4s+fvTx3Xf5X3799Pntnz/Ix/2Pmxdv3z36
x2f51zP5/+d6m3vHnT6+f/f505dPP3/9Rq785Pya+eF/++TbJ2/fXa7Ej/8PXebmxZPPd397fwrw4VLP/rWXdPPycq1nDxd7/i9e7NXlYqe36/N3v7//6YfH//fp/H9/kr/enP7t6cO/
6d/7f49//P6n95Lw6aN69Pnu5x8eRzffRbvnz189fvLj9/efQtv3d3//Yv7zo69v/zzcfbh79/VObnPz+NH/+fTp4/Du7Sm9W/m0vvzX+vQp+eGMp8/iP3/69NfTxXI59lRu/OX+Iqcb
v3339f3f7lZ3H2R6eytF+M/7l7K9/S5q5pfy5PJafvz+4T/r60rvP/vbz49+uvv57e8fvvaf/p7dvf/LL1/lBb6U9+T0SfXdT/+M7768k89muf03z16ePsB3nz7IJeTfH318f6qlfDa+
/cf9X//+/qevv/zw+NmLb25vnn77/Fau8u73L18/fdyd/8bNfPx8UEK8Pyjv/3zw5uU3L2+fPr+R+/x3B1/MB+Wvesfn3zx7/fLm5av/4aRc9/6W8le95as/dvKV3lM+3D/0ap+c36b7
BOK3X9/++P3nT39/JDWSC3z57e3pF6Wb7158+/jR6f1+/uwb4fN7dcngv4pA3vvTdaLThX54/EpemVzhi3xu/O3Hl98/+ZtE/W4eeXMZOcV2OrSCxJAEkkLWkAySQzaQAlJCKkgNaSAt
pIP0kAEyQiYrTyTVS7TyGY1on9188+3l0/kPZ3u60iLbV4tsLyOXbCExJIGkkDUkg+SQDaSAlJAKUkMaSAvpID1kgIyQyUqQrfwq9W/K9nSlRba3i2wvI5dsITEkgaSQNSSD5JANpICU
kApSQxpIC+kgPWSAjJDJSpCtPEj+TdmerrTI9uZmEe5l5hIuJIYkkBSyhmSQHLKBFJASUkFqSANpIR2khwyQETJZCcKVX3z/TeGerrQI9/Ui28vIJVtIDEkgKWQNySA5ZAMpICWkgtSQ
BtJCOkgPGSAjZLISZCtf+/ybsj1daVncF4twLzOXcCExJIGkkDUkg+SQDaSAlJAKUkMaSAvpID1kgIyQyUoQ7un3NMsvlP+1r6ZOV5Lflsiv/5evlG+eLcKdZ8zI80X+q/OIvcrzxRfc
sTOy+LotcUYWj//UGVn8QrN2Rr4NP6KMIy+ehiP5eUR+6by8Ly8WT6vNeUQa+DCyeOsKZ+R5eKPSGVm8u5Uzsnh3a2dk8e42zsji3W2dkcW72zkji3e358jLxbs7OCOLd3d0Rhbv7uSM
LN7d+9/9//DYZvRy8UHvnKssPui9M7L4oA8cebX4oI/OyOKDjiJnZvFRR2+cmcWHHc2FtB/3q8VnVTQ3MphZfFpFcyWDmcXnVTR3MphZvMfRXMpgZvEmR3Mrg5nFuxzNtbQzt4u3OXJ6
ebt8n51i3i7fZ6eZt8v32anm7fJ9drp5u3yfnXLeLt/nuZ3n7xTdf5tjLqORuXtG5qoZmZtlZC6Skbk3Ruaa3EvwLDp9oxnPoqff3Oj3BO//Kt8XuPJbOKfLLh9Mi3f/zXnm/luL52/h
nOH2/ntpp3coXkKyhHQJ6yVkS8jP8Ppyl80SijN8e5kol1AtoV5Cs4R2Cd0S+iUMSxiXMC1hu4TdEvZLOCzhuIQogszZPbxF0Qozc3pmZo7PyJyfkTlAI3OCRuYIjcwZGkGIEVKMEGOE
HCMEGc1J2iKfP3ZbZMgcpi0yZuY4bZExMwfKIss3XIMi+9/l1u+fnqbldwWXT/HVGUz3lpAsIV3CegnZEvIzmO4tJ4ollEuollAvoVlCu4RuCf0ShiWMS5iWsF3Cbgn7JRyWcFxCFEHe
QBBeFGMG8UXIL0KAERKM5ggfPlGiDe6FECOkGCHGCDlGCDKak7TdO9/ddg8yh2m7h5k5Tts9zMyBsns38oOuK8p3Px60bxZTP0gCSSFrSAbJZzElxEwBKSEVpIY0kBbSQXrIABkhE2QL
2UH2kAPkCIki0hvSihSTGGzEZCNGGzHbSMO19eQdGW/EfCMGHDHhiBFHmrFt6fwibE1JGrMtKqc0aFtVTmnUTllPP+WyX/L+90/Km/mHYg+PyllsWc8zD5JgJoWsIRkkn8WWdXmvAqdK
SAWpIQ2khXSQHjJARsgE2UJ2kD3kADlCpKzLtyx6Q1qRYhKDlbLi8oxWyoopDTcoK6YYr5QVUwxYyoopRixlPU8FZQVpymZKYw7KioMadFBWTGnUTllPP7a8oqzzTzlNWc9iy7qU5GYp
KWQNySD5LLasyysXOFVCKkgNaSAtpIP0kAEyQibIFrKD7CEHyBEiZV2+ZVJW0IoUkxislBXXYrRSVkxpuEFZMcV4payYYsBSVkwxYinreSooK0hTDsqKKc3ZTGnQQVlxUKN2ynr6OfQV
ZZ1/bG3KehZb1qUkN0tJIWtIBslnsWVdXrnAqRJSQWpIA2khHaSHDJARMkG2kB1kDzlAjhAp6/Itk7KCVqSYxGClrLgWo5WyYkrDDcqKKcYrZcUUA5ayYooRS1nPU0FZQZpyUFZMac5B
WTGlSZspjdop62mv4IqyzmsIpqxnsWVdSnKzlBSyhmSQfBZb1uWVC5wqIRWkhjSQFtJBesgAGSETZAvZQfaQA+QIkbIu3zIpK2hFikkMVsqKazFaKSumNNygrJhivFJWTDFgKSumGLGU
9TwVlBWkKQdlxZTmHJQVU5p0UFYzFfyU5rS2fE1Z570SU9az2LIuJbm/iSxoX06lkDUkg+Sz2LIu71XgVAmpIDWkgbSQDtJDBsgImSBbyA6yhxwgR4iUdfmWSVlBK1JMYrBSVlyL0UpZ
MaXhBmXFFOOVsmKKAUtZMcWIpaznqaCsIE05KCumNOegrJjSpIOymqmwrKfFnyuerPOekCnrWWxZl5LcLCWFrCEZJJ/FlnV55QKnSkgFqSENpIV0kB4yQEbIBNlCdpA95AA5QqSsy7dM
ygpakWISg5Wy4lqMVsqKKQ03KCumGK+UFVMMWMqKKUYsZT1PBWUFacpBWTGlOQdlxZQmHZTVTIVlPa3jnMv67P6fWvkfvht83t4xPzi9OYst61ISzKSQNSSD5LPYsi7vVeBUCakgNaSB
tJAO0kMGyAiZIFvIDrKHHCBHiJR1+ZZJWUErUkxisFJWXIvRSlkxpeEGZcUU45WyYooBS1kxxYilrOepoKwgTTkoK6Y056CsmNKkg7KaqbCsp3WIK8p63p6wZT2LLetSkpulpJA1JIPk
s9iyLq9c4FQJqSA1pIG0kA7SQwbICJkgW8gOsoccIEeIlHX5lklZQStSTGKwUlZci9FKWTGl4QZlxRTjlbJiigFLWTHFiKWs2A7SkE2bNOWgrDioOQdlxZQmHZTVTIVlPe1PXFHW87qF
LetysSS+WUoCSSFrSAbJZ7FlXd6rwKkSUkFqSANpIR2khwyQETJBtpAdZA85QI4QKSt3lUgrEnONGKyUFZdntFJWTGm4QVm5tMSDzFeWInCQCctSBKY04+DJyt2l+WBQVkxpzkFZMaVJ
B2U1U+E/4PuwwfRHvgx+dhoPNphmMU9WSAJJIWtIBslnMWXFTAEpIRWkhjSQFtJBesgAGSETZAvZQfaQA+QIiSLSG9KKFJMYbMRkI0YbMdtIw7Vl5R0Zb8R8IwYcMeGIEUeasS3r/CLs
k5WkMZspzdmWlQc1aVtWOxWW9WGD6Q+VFRtMz5abITEkgaSQNSSD5LPYsmKDCadKSAWpIQ2khXSQHjJARsgE2UJ2kD3kADlCpKzcYCKtSMw1YrBSVm4wkZitlBUHN6SCxHylrLgWE5ay
YkozDsrKDab5oH2ykjTnoKy4liYdlNVMhWU9LVD88S+Dn533LcyXwbPYJys2mDCTQtaQDJLPYsuKDSacKiEVpIY0kBbSQXrIABkhE2QL2UH2kAPkCJGycoOJtCLFpITEZOXJijsyWykr
pjakgsR8pay4FhOWsmJKMw7Kyg2m+WBQVm4wcUqDNgc16aCs5lphWU87FVeU9byCYcu63AyJT/9wtnyp/FDfBJJC1pAMks9iy4oNJpwqIRWkhjSQFtJBesgAGSETZAvZQfaQA+QIkbJy
g4m0IjFXebLiWkxWyoopZitlxdSGVJCYr5QV12LCUlZMacZBWbnBNB8MysoNJk5p0EFZcVCjvp8Ky3ralriirOflClvW5WZI/GwpCSSFrCEZJJ/FlnV5rwKnSkgFqSENpIV0kB4yQEbI
BNlCdpA95AA5QqSsWOV5Q1qRmKuUFddislJWTDFbKSumNiTGK79n5QYTiQlLWXFQMw7Kyg2m+WBQVm4wcUqDDsqKgxq1U9bTtsQVZT0vV9iyLjdD4tP/JOLiybqUFDNrSAbJZ7FlXV65
wKkSUkFqSANpIR2khwyQETJBtpAdZA85QI4QKStWed6QViTmKmXFtZislBVTzFbKiqkNifFKWXGQAcs3mDDFiOUbTFgx0pBNwTTloKzcYOK1NOigrDioUTtlPW1LXFHW83KFLetyMyR+
tpQEkkLWkAySz2LLurxXgVMlpILUkAbSQjpIDxkgI2SCbCE7yB5ygBwhUlas8rwhrUjMVcqKazFZKSummK2UFVMbEuOVsnKDicSE5cmKg5px8GTlBtN8MCgrN5g4pUEHZcVBjdop62lb
4oqynpcrbFmXmyHxs6UkkBSyhmSQfBZb1uW9CpwqIRWkhjSQFtJBesgAGSETZAvZQfaQA+QIkbJilecNaUVirlJWXIvJSlkxxWylrJjakBivlJUbTCQmLGXFQc04KCs3mOaDQVm5wcQp
DTooKw5q1E5ZT9sSV5T1vFxhy7rcDImfLSWBpJA1JIPks9iyYoMJp0pIBakhDaSFdJAeMkBGyATZQnaQPeQAOUKkrNxgIq1IzFXKimsxWSkrppitlBVTG1JBYr7yDSZciwlLWTGlGQdl
xdaRphyUlRtM8+XNlAYdlBUHNWqnrNdtMD3DBtMs9kc32GDCTApZQzJIPostKzaYcKqEVJAa0kBaSAfpIQNkhEyQLWQH2UMOkCNEysoNJtKKFJMSEpOVsuKOzFbKiqkNqSAxXykrN5hI
jFh+z4oVIw3ZFExTDsrKDSZeS4MOyoqDGjXL+vy6Dab78WCDaRZTVkgCSSFrSAbJZzFlxUwBKSEVpIY0kBbSQXrIABkhE2QL2UH2kAPkCIki0hvSihSTGGzEZCNGGzHbSMO1G0y8I+ON
mG/EgCMmLH8qznkdz9xRM7ZP1nnKlpWkMZspzdk+WXlQkzZTGrVT1us2mJ5jg2kWW9blYkiCmRSyhmSQfBZbVmww4VQJqSA1pIG0kA7SQwbICJkgW8gOsoccIEeIlJUbTKQVKSYxWCkr
N5hIzFbKyg0mUkFivlJWbjCRGHGkGQdl5QbTfC37ZCVpzkFZucHEgxq1U9brNpieY4NpFltWbDBhJoWsIRkkn8WWFRtMOFVCKkgNaSAtpIP0kAEyQibIFrKD7CEHyBEiZeUGE2lFikkJ
icnKk5UbTCQNN3iy4mDBg8xXysoNJhIjlrJiEUlDDp6smNKYgycrpjRo+2Uw76hRO2W9boPpOTaYZrFlxQYTZlLIGpJB8llsWbHBhFMlpILUEPmTAxc/LW4hHaSHDJARMkG2EPlDFRev
Zw85QI4QKSs3mEgrUkxKSExWysoNJpKGG5QVBwseZL5SVm4wkRixlBX7RBpyUFZMacxBWTGlQQdl5QaTfRHhH7123QbTc2wwzWLLig0mzKSQNSSD5LPYsmKDCadKSAWpIQ2khXSQHjJA
RsgE2UJ2kD3kADlCpKzcYCKtSDEpITFZKSs3mEgablBWHCx4kPlKWXGQCcvvWbnBNFPwZTA3mDilMQdlxUENOigrN5js5cOyXrfB9BwbTLPYsmKDCTMpZA3JIPkstqzYYMKpElJBakgD
aSEdpIcMkBEyQbaQHWQPOUCOECkrN5hIK1JMSkhMVsrKDSaShhuUFQcLHmS+UlYcZMJSVkxpxkFZsWKkKQe/Z+UG03z54PesmNKkzZRG7XwZfN0Gk/wB14t/nnUWW1ZsMGEmhawhGSSf
xZYVG0w4VUIqSA1pIC2kg/SQATJCJsgWsoPsIQfIESJl5QYTaUWKSQmJyUpZucFE0nCDsuJgwYPMV8qKg0xYysoNppmCsnKDiVMac/BkxUENOniycoPJXj58sl63wfQcG0yz2LJigwkz
KWQNySD5LLas2GDCqRJSQWpIA2khHaSHDJARMkG2kB1kDzlAjhApKzeYSCtSTEpITFbKyg0mkoYblBUHCx5kvlJWHGTCUlZuMM0UlJUbTJzSmIOy4qAGHZSVG0z28mFZr9tgeo4Nplls
WbHBhJkUsoZkkHwWW1ZsMOFUCakgNaSBtJAO0kMGyAiZIFvIDrKHHCBHiJSVG0ykFSkmJSQmK2XlBhNJww3KioMFDzJfKSs3mEiMWL7BhH0iDdkUTFMOvgzmBhOvpUEHZeUGkz0YlvW6
Dabn877F04f/LVKlh1cQkxJSSlqTMlKu9OzhT2jkVEEqSRWpJjWkltSRetJAGkkTaUvakfakA+lIkhbP2ZpPpTeOrRxzEo+cyOWnsLyHE7osTXDuErt5fRtnzgleFid4PSd6WZ3gnBO+
lJqbTqRL+pfP0+iS/gNd0n+gS/oPdEn/gS7pnygo9YvrNp3ux+XPYn35UGqlh73iWOnhV9OElJLWpIyUK5knMacKUkmqSDWpIbWkjtSTBtJImkhb0o60Jx1IR1IUOfbGsZVjTuKRE3nk
ZB45oUdO6tEldvuMdl6LE3zkJB850UdO9pETfqTp2y+r55din9QkTd9+Wc0pTd8+qTml6d9PhaW+biPqxXmlIyj1TLbUM9lSg1K91sPUmpSRciVbaly+4MGSVJFqUkNqSR2pJw2kkTSR
tqQdaU86kI4kKTXew+iNYyvHYscSx5zMpdS8r5O6lJpzG8ec4KXUPOtEL6XmnBO+lBqrTZp+UGpMafpBqTGl6QelxpSm75T6us2pF+dtkKDUM9lSz2RLDUr1WrbUmMo4lSvZUuNgwYMl
qSLVpIbUkjpSTxpII2kibUk70p50IB1JUmq8h1Jq2sqx2LHEMSdzKTXv4aQupebcxjEneCk1zzrRS6k554QvpeaGFUnTt7+n5pSmb6Y0/aDUuKOm75T6ug2rF+d9kKDUM9lSz2RLDUr1
WrbUmMo4lSvZUuNgwYMlqSLVpIbUkjpSTxpII2kibUk70p50IB1JUmq8h1Jq2sqx2LHEMSdzKTXv4aQupebcxjEneCk1zzrRS6k554QvpcZelKYfPKkxpekHT2pMafpBqTGl6Tulvm4T
68V5byQo9Uy21DPZUoNSvZYtNaYyTuVKttQ4WPBgSapINakhtaSO1JMG0kiaSFvSjrQnHUhHkpQa76GUmrZyLHYscczJXErNezipS6k5t3HMCV5KzbNO9FJqzjnhS6mxP6XpB6XGlKYf
lBpTmn5Qakxp+k6pr9vYenFeOQlKPZMt9Uy21KBUr2VLjamMU7mSLTUOFjxYkipSTWpILakj9aSBNJIm0pa0I+1JB9KRJKXGeyilpq0cix1LHHMyl1LzHk7qUmrObRxzgpdS86wTvZSa
c074UmqsXmn6QakxpekHpcaUph+UGlOavlPq6za7Xpz3UIJSz2RLPZMtNSjVa9lSYyrjVK5kS42DBQ+WpIpUkxpSS+pIPWkgjaSJtCXtSHvSgXQkSanxHkqpaSvHYscSx5zMpdS8h5O6
lJpzG8ec4KXUPOtEL6XmnBO+lBr7WJp+UGpMafpBqTGl6QelxpSm75T6ug2wF+d9laDUM9lSz2RLDUr1WrbUmMo4lSvZUuNgwYMlqSLVpIbUkjpSTxpII2kibUk70p50IB1JUmq8h1Jq
2sqx2LHEMSdzKTXv4aQupebcxjEneCk1zzrRS6k554QvpcbelqYflBpTmn5Qakxp+kGpMaXpO6W+blPsxXmvJSj1TLbUM9lSg1K9li01pjJO5Uq21DhY8GBJqkg1qSG1pI7UkwbSSJpI
W9KOtCcdSEeSlBrvoZSatnIsdixxzMlcSs17OKlLqTm3ccwJXkrNs070UmrOOeFLqblRRtL0TTc1/aDUuJamH5SaG2X2juHPqa/bKHtx3qQJSj2TLfVMttSgVK9lS42pjFO5ki01DhY8
WJIqUk1qSC2pI/WkgTSSJtKWtCPtSQfSkSSlxnsopaatHIsdSxxzMpdS8x5O6lJqzm0cc4KXUvOsE72UmnNO+FJqbpSRNP2g1Dio6ZspTT8oNQ5q+nxSv7xuo+x+PNwoUzKlVjKlJqWk
NSkj5Uqm1JwqSCWpItWkhtSSOlJPGkgjaSJtSTvSnnQgHUlR5Ngbx1aOxY4ljjmZR07okZN6dIn94bMq2jj3cIKPnOQjJ/rIyT5ywo80fdM6Td9++T2/OltqkqZvS80pTd9MafpOqa/b
KHvJjTIlW2pulOnUQyIpaU3KSLmSLTU3yniwJFWkmtSQWlJH6kkDaSRNpC1pR9qTDqQjSUrtbJQ5tnIsdixxzMlcSu1slDl2iT0oNc8WzlkneSk1zzrZS6k5p+kHpcbKl6YflBpTmn5Q
akxp+kGpzVTw5ffL6zbK7scXT2pulOmUfVJzo4xTa1JGypVsqblRxoMlqSLVpIbUkjpSTxpII2kibUk70p50IB1JUmpno8yxlWOxY4ljqWNO6PKk5mu5xB6UmnOFc9ZJXkrNs072UmrO
afpBqbHypekHpcaUph+UGlOaflBqMxWW+rSo8sf/R+Ffzhs35h/oULJPam6U6ZR9UmNqzamMlCvZUnOjjAdLUkWqSQ2pJXWknjSQRtJE2pJ2pD3pQDqSpNTORpljK8dixxLHUsec0KXU
fC2X2INSc65wzjrJS6l51sleSs05TT8oNVa+NP2g1JjS9INSY0rTD0ptpsJSnxZVrij1vHFjSz2TLTX2cpKXoJS0JmWkXMmWmhtlPFiSKlJNakgtqSP1pIE0kibSlrQj7UkH0pEkpXY2
yhxbORY75kQeOZnLl9/ORpljl9iDUvNs4Zx1kpdS86yTvZSac5p+UGqsfGn6QakxpekHpcaUph+U2kyFpT4tqlxR6nnjxpZ6Jltq7OUkL0EpaU3KSLmSLTU3yniwJFWkmtSQWlJH6kkD
aSRNpC1pR9qTDqQjSUrtbJQ5tnIsdsyJXErNezihy5Oac5fYg1JzrnDOOslLqXnWyV5KzTlNPyg1Vr40/aDUmNL0g1JjStMPSm2mwlKfFlWuKPW8cWNLPZMtNfZykpeglLQmZaRcyZaa
G2U8WJIqUk1qSC2pI/WkgTSSJtKWtCPtSQfSkSSldjbKHFs5FjvmRC6l5j2c0KXUnLvEHpSac4Vz1kleSs2zTvZSas5p+kGpsfKl6QelxpSmH5QaU5p+UGozFZb6tKhyRannjRtb6pls
qbGXk7wEpaQ1KSPlSrbU3CjjwZJUkWpSQ2pJHaknDaSRNJG2pB1pTzqQjiQptbNR5tjKsdgxJ3IpNe/hhC6l5twl9qDUnCucs07yUmqedbKXUnNO0w9KjZUvTT8oNaY0/aDUmNL0g1Kb
qbDU122UveRGmZItNTfKdMp+owxTa05lpFzJlpobZTxYkipSTWpILakj9aSBNJIm0pa0I+1JB9KRJKV2NsocWzkWO5Y4ljrmhC6l5mu5xB6UmnOFc9ZJXkrNs072UmrOafpBqbHypekH
pcaUph+UGlOaflBqMxWW+rqNspfcKFOypeZGmU7ZUmNqzamMlCvZUnOjjAdLUkWqSQ2pJXWknjSQRtJE2pJ2pD3pQDqSpNTORpljK8dixxLHUsec0KXUfC2X2INSc65wzjrJS6l51sle
Ss05TT8oNVa+NP2g1Nwom68flBpTmn5QajMVlPrVdRtl9+Phz6mVTKmVzM+pSSlpTcpIuZIpNacKUkmqSDWpIbWkjtSTBtJImkhb0o60Jx1IR1IUOfbGsZVjsWOJY07mkRN65KQeXWK3
pXbu4QQfOclHTvSRk33khB9p+rbU80sxpOnbUnNK07el5pSmb0ttp8JSX7dR9oobZUq21Nwo0ynzpCatSRkpV7Kl5kYZD5akilSTGlJL6kg9aSCNpIm0Je1Ie9KBdCRJqZ2NMsdWjsWO
JY6ljjmhS6n5Wi6xB6V2Nsqcs07yUmpno8wxJ3wpNVa+NP2g1JjS9M2Uph+UmhtlvKOmf38wLPV1G2Wv5u0a840yJVtq7OAkOmVLjak1pzJSrmRLzY0yHixJFakmNaSW1JF60kAaSRNp
S9qR9qQD6UiSUjsbZY6tHIsdcyKPUmfOCV1K7WyUObZxrHDMSV5K7WyUOeaEL6XGypemH5QaU5p+UGpMafpmStMPntT/1UbZq+s2yu7HF19+zws3ttTcKNODttTcKONURsqVbKm5UcaD
Jaki1aSG1JI6Uk8aSCNpIm1JO9KedCAdSVJqZ6PMsZVjsWOJY6lja8ec1OXLb76+jWOFY07yUmpno8wxJ3wpNVa+NP2g1JjS9INSY0rTD0qNKU3feVJft1H2ihtlSrbU3CjTKVtqTK05
lZFyJVtqbpTxYEmqSDWpIbWkjtSTBtJImkhb0o60Jx1IR5KU2tkoc2zlWOxY4ljqmBO6PKn5Wi6xB19+OxtlzlkneSm1s1HmmBO+lBorX5p+UGpMafpBqTGl6QelxpSm75T6uo2yV9wo
U7Kl5kaZTtlSY2rNqYyUK9lSc6OMB0tSRapJDakldaSeNJBG0kTaknakPelAOpKk1M5GmWMrx2LHEsdSx5zQpdTORpljG8cKx5zkpdTORpljTvhSaqx8afpBqTGl6QelxpSmH5QaU5q+
U+rrNspecaNMyZaaG2U6ZUuNqTWnMlKuZEvNjTIeLEkVqSY1pJbUkXrSQBpJE2lL2pH2pAPpSJJSOxtljq0cix1LHEsdc0KXUjsbZY5tHCscc5KXUjsbZY454UupsfKl6QelxpSmH5Qa
U5p+UGpMafpOqa/bKHvFjTIlW2pulOmULTWm1pzKSLmSLTU3yniwJFWkmtSQWlJH6kkDaSRNpC1pR9qTDqQjSUrtbJQ5tnIsdixxLHXMCV1K7WyUObZxrHDMSV5K7WyUOeaEL6XGypem
H5QaU5p+UGpMafpBqTGl6Tulvm6j7BU3ypRsqblRplO21Nwo41RGypVsqblRxoMlqSLVpIbUkjpSTxpII2kibUk70p50IB1JUmpno8yxlWOxY4ljqWNrx5zU5RtlfH0bxwrHnOSl1M5G
mWNO+FJqrHxp+kGpMaXpB6XGlKYflBpTmr5T6us2yl5xo0zJlpobZTplS82NMk5lpFzJlpobZTxYkipSTWpILakj9aSBNJIm0pa0I+1JB9KRJKV2NsocWzkWO5Y4ljq2dsxJXUrN17dx
rHDMSV5K7WyUOeaEL6XGypemH5QaU5p+UGpMafpBqTGl6bPUt9dtlN2Phz/SUjKlVjIbZaSUtCZlpFzJlJpTBakkVaSa1JBaUkfqSQNpJE2kLWlH2pMOpCMpihx749jKsdixxDEn88gJ
PXJSjy6x2+9+O/dwgo+c5CMn+sjJPnLCjzR90zpN35Z6fnWGNH1bak5p+rbUnNL0nVJft1F2y40yJVtqbpTplHlSk9akjJQr2VJzo4wHS1JFqkkNqSV1pJ40kEbSRNqSdqQ96UA6kqTU
zkaZYyvHYscSx1LHnNCl1M5GmWMbxwrHnOSl1M5GmWNO+FJqbpSRNP2g1Dio6ZspTT8oNQ5q+k6pr9sou+VGmZItNTfKdMqWmhtlnMpIuZItNTfKeLAkVaSa1JBaUkfqSQNpJE2kLWlH
2pMOpCNJSu1slDm2cix2LHEsdWztmJO6PKn5+jaOFY45yUupnY0yx5zwpdTcKCNp+kGpcVDTD0qNKU3fTGn6Tqmv2yi7nbdwzJqoki01N8p0ypaaG2Wcyki5ki01N8p4sCRVpJrUkFpS
R+pJA2kkTaQtaUfakw6kI0lK7WyUObZyLHYscSx1bO2Yk7qU2tkoc6xwzEleSu1slDnmhC+l5kYZSdMPSo2Dmn5Qakxp+kGpzVSw+3173UbZ/fji99TzYo4tNTfK9KAtNTfKOJWRciVb
am6U8WBJqkg1qSG1pI7UkwbSSJpIW9KOtCcdSEeSlNrZKHNs5VjsWOJY6tjaMSd1KTVf38axwjEneSm1s1HmmBO+lJobZSRNPyg1Dmr6QakxpekHpTZTYamv2yi75UaZki01N8p0ypaa
G2Wcyki5ki01N8p4sCRVpJrUkFpSR+pJA2kkTaQtaUfakw6kI0lK7WyUObZyLHYscSx1bO2Yk7qUmq9v41jhmJO8lNrZKHPMCV9KzY0ykqYflBoHNf2g1JjS9INSm6mw1NdtlN1yo0zJ
lpobZTplS82NMk5lpFzJlpobZTxYkipSTWpILakj9aSBNJIm0pa0I+1JB9KRJKV2NsocWzkWO5Y4ljq2dsxJXUrN17dxrHDMSV5K7WyUOeaEL6XmRhlJ0w9KjYOaflBqTGn6QanNVFjq
6zbKbrlRpmRLzY0ynbKl5kYZpzJSrmRLzY0yHixJFakmNaSW1JF60kAaSRNpS9qR9qQD6UiSUjsbZY6tHIsdSxxLHVs75qQupebr2zhWOOYkL6V2Nsocc8KXUnOjjKTpB6XGQU0/KDWm
NP2g1GYqLPV1G2W33ChTsqXmRplO2VJzo4xTGSlXsqXmRhkPlqSKVJMaUkvqSD1pII2kibQl7Uh70oF0JEmpnY0yx1aOxY4ljqWOrR1zUpdSOxtljhWOOclLqZ2NMsec8KXU3CgjafpB
qXFQ0w9KjSlNPyi1mQpLfd1G2S03ypRsqblRplO21Nwo41RGypVsqblRxoMlqSLVpIbUkjpSTxpII2kibUk70p50IB1JUmpno8yxlWOxY4ljqWNrx5zUpdTORpljhWNO8lJqZ6PMMSd8
KTU3ykiaflBqHNT0g1JjStMPSm2mglK/vm6j7H48/O63kim1ktkoI6WkNSkj5Uqm1JwqSCWpItWkhtSSOlJPGkgjaSJtSTvSnnQgHUlR5Ngbx1aOxY4ljjmZR07okZN6dIndbpQ593CC
j5zkIyf6yMk+csKPNH1TMU3fkKZvSz2/YEOavi01pzR9W2o7FZb6uo2y19woU7Kl5kaZTpknNWlNyki5ki01N8p4sCRVpJrUkFpSR+pJA2kkTaQtaUfakw6kI0lK7WyUObZyLHYscSx1
zAldSu1slDm2caxwzEleSu1slDnmhC+l5kYZSdMPSs2NMh7U9M1BTT8otblWWOrrNspec6NMyZaaG2U6ZUvNjTJOZaRcyZaaG2U8WJIqUk1qSC2pI/WkgTSSJtKWtCPtSQfSkSSldjbK
HFs5FjuWOJY6tnbMSV2e1M5GmWOFY07yUmpno8wxJ3wpNTfKSJp+UGpulPGgph+UGgc1/fupsNTXbZS95kaZki01N8p0ypaaG2Wcyki5ki01N8p4sCRVpJrUkFpSR+pJA2kkTaQtaUfa
kw6kI0lK7WyUObZyLHYscSx1bO2Yk7qU2tkoc6xwzEleSu1slDnmhC+l5kYZSdMPSs2NMh7U9INS46Cm75T6uo2y1/MWjlkTVbKl5kaZTtlSc6OMUxkpV7Kl5kYZD5akilSTGlJL6kg9
aSCNpIm0Je1Ie9KBdCRJqZ2NMsdWjsWOJY6ljq0dc1KXUjsbZY4VjjnJS6mdjTLHnPCl1NwoI2n6Qam5UcaDmn5QahzU9J1SX7dR9pobZUq21Nwo0ylbam6UcSoj5Uq21Nwo48GSVJFq
UkNqSR2pJw2kkTSRtqQdaU86kI4kKbWzUebYyrHYscSx1LG1Y07qUmpno8yxwjEneSm1s1HmmBO+lJobZSRNPyg1N8p4UNMPSo2Dmr5T6us2yl5zo0zJlpobZTplS82NMk5lpFzJlpob
ZTxYkipSTWpILakj9aSBNJIm0pa0I+1JB9KRJKV2NsocWzkWO5Y4ljq2dsxJXUrtbJQ5VjjmJC+ldjbKHHPCl1Jzo4yk6Qel5kYZD2r6QalxUNN3Sn3dRtlrbpQp2VJzo0ynbKm5Ucap
jJQr2VJzo4wHS1JFqkkNqSV1pJ40kEbSRNqSdqQ96UA6kqTUzkaZYyvHYscSx1LH1o45qUupnY0yxwrHnOSl1M5GmWNO+FJqbpSRNP2g1Nwo40FNPyg1Dmr6Tqmv2yh7zY0yJVtqbpTp
lC01N8o4lZFyJVtqbpTxYEmqSDWpIbWkjtSTBtJImkhb0o60Jx1IR5KU2tkoc2zlWOxY4ljq2NoxJ3UptbNR5ljhmJO8lNrZKHPMCV9KzY0ykqYflJobZTyo6QelxkFN3yn1dRtlr7lR
pmRLzY0ynbKl5kYZpzJSrmRLzY0yHixJFakmNaSW1JF60kAaSRNpS9qR9qQD6UiSUjsbZY6t/j8ld7IjSXacUfhVBD6AUEk1hyJEAcmcK+d52BEUt4QgaiG9vY4Vr4e73fMDhG8/WHQ3
LOxESnKHgp0GOwt2HuwiWPjWiTq8URbsOlj45ok6vFEWLHz5RO03ykzLt9+i9htl/uDy7beo9cHl23fU3/e9UfZzvL9RttAm6oU2b5SZzk0XpkvT1UKbqD11bbox3ZruTPemB9Oj6cn0
bHoxvZreTO+mD9On6ct0fBzsT8FOgp0GOwsWvvPj8KUfh2/9+PC1b98oC/+O8MUfh2/+OHz1x+G7Pw5f/vHy7W+qW779DS3f/jbq8R+8oeXb39Dy7W+j9geXbz9Eve+Nsu9+o2yhbdR+
o2yZ2vylNl2YLk1XC22j9htl/uCN6dZ0Z7o3PZgeTU+mZ9OL6dX0Zno3fZg+TV8mog5vlAU7CXYa7CzYebDwpRN1eKMs2I9g18HCN0/U4Y2yYOHLJ2q/UWZavv0Wtd8o8weXb79FrQ8u
336Iet8bZd/9RtlC26j9RtkytY3ab5R56tJ0tdA2ar9R5g/emG5Nd6Z704Pp0fRkeja9mF5Nb6Z304fp0/RlIurwRlmwk2Cnwc6CnQe7CBa+df5ShzfKgl0HC988UYc3yoKFL5+o/UaZ
afn2W9R+o8wfXL79FrXfKNt+sL1R9n3fG2U/x6f/8Xu8mLON2m+ULR/cRu03yjx1abpaaBu13yjzB29Mt6Y7073pwfRoejI9m15Mr6Y307vpw/Rp+jIRdXijLNhJsNNgZ8HOg10EC986
UYc3yoJdBwvfPFGHN8qChS+fqP1GmWn59lvUfqPMH1y+/Ra13yjbfrBHve+Nsu9+o2yhbdR+o2yZ2kbtN8o8dWm6Wmgbtd8o8wdvTLemO9O96cH0aHoyPZteTK+mN9O76cP0afoyEXV4
oyzYSbDTYGfBzoNdBAvfOlGHN8qCXQcL3zxRhzfKgoUvn6j9Rplp+fZb1H6jzB9cvv0Wtd8o236wR73vjbLvfqNsoW3UfqNsmdpG7TfKPHVpulpoG7XfKPMHb0y3pjvTvenB9Gh6Mj2b
XkyvpjfTu+nD9Gn6MhF1eKMs2Emw02Bnwc6DXQQL3zpRhzfKgl0HC988UYc3yoKFL5+o/UaZafn2W9R+o8wfXL79FrXfKNt+sEe9742y736jbKFt1H6jbJnaRu03yjx1abpaaBu13yjz
B29Mt6Y7073pwfRoejI9m15Mr6Y307vpw/Rp+jIRdXijLNhJsNNgZ8HOg10EC986UYc3yoJdBwvfPFGHN8qChS+fqP1GmWn59lvUfqPMH1y+/Ra13yjbfrBHve+Nsu9+o2yhbdR+o2yZ
2kbtN8o8dWm6Wmgbtd8o8wdvTLemO9O96cH0aHoyPZteTK+mN9O76cP0afoyEXV4oyzYSbDTYGfBzoNdBAvfOlGHN8qCXQcL3zxRhzfKgoUvn6j9Rplp+fZb1H6jzB9cvv0Wtd8o236w
R73vjbLvfqNsoW3UfqNsmdpG7TfKPHVpulpoG7XfKPMHb0y3pjvTvenB9Gh6Mj2bXkyvpjfTu+nD9Gn6MhF1eKMs2Emw02Bnwc6DXQQL3zpRhzfKgl0HC988UYc3yoKFL5+o/UaZafn2
W9R+o8wfXL79FrXfKNt+sEe9742y736jbKFt1H6jbJnaRu03yjx1abpaaBu13yjzB29Mt6Y7073pwfRoejI9m15Mr6Y307vpw/Rp+jIRdXijLNhJsNNgZ8HOg10EC986UYc3yoJdBwvf
PFGHN8qChS+fqP1GmWn59lvUfqPMH1y+/Ra13yjbfrBFffRt3ytl/5jvD7UOtun6YJu3yoKdB7sIdhns6mCbusPcdbCbYLfB7oLdB3sI9hjsKdhzsJdgr8Hegr0H+wj2Gewr2PFxwj8l
PEl4mvAsYbqG43QOx+kejteD2L50lv5F6SSO000cp6M4TldxnM7i+HAXmz4Pd7Gxw11sfwCW//KNHe5iY4e72P4GhM8e7uLn3PQrsO8dtKNvfgntYO1XwK+hHeY2f9+D8bXrs3zrMr70
Ye1XwC+jhc/yjWuOL1zG9y3j65bxbcv4tmV82zJ+BWR82zK+bRm/AjK+bRm/AjJ+BWT8CsjqV8DIr4CRXwEjvwJGfgWM/AoY0znUr4An14PovwKe5FfAmG6ifgU8ma6ifgU8ebiL/ivw
j8H+KyA73EX/FdDc4S76r4DmDneRfgX2vbR29M1vrR2s/Qr4vbXDXPsV8JtrYY5vXXN86cPar4DfXguf5RvXHF+4jO9bxtct49uW8Ssg41dAxrct41dAxrct41dAxrct41dAxq+AjF8B
Wf0KGPkVMPIrYORXwMivgJFfASO/AsZ0D/U/C3jyR0J+BTyZbqJ+BTyZrqJ+BTx5uIv+K/CPwf4rIDvcRf8V0NzhLvqvgOYOd5F+Bfa95Xb0bbwatPn/sXSw9ivgF90Oc+1XwK+6hTm+
dc3xpQ9rvwJ+3S18lm9cc3zhMr5vGV+3jG9bxq+AjF8BGd+2jF8BGd+2jF8BGd+2jF8BGb8CMn4FZPUrYORXwMivgJFfASO/AkZ+BYz8ChjTPdSvgCf5FTDyK2BMN1G/Ap5MV1G/Ap48
3EX/FfjHYP8VkB3uov8KaO5wF/1XQHOHu0i/Avteizv65vfiDtZ+Bfxm3GGu/Qr43bgwx7euOb70Ye1XwO/Hhc/yjWuOL1zG9y3j65bxbcv4FZDxKyDj25bxKyDj25bxKyDj25bxKyDj
V0DGr4CsfgWM/AoY+RUw8itg5FfAyK+AkV8BY7qH+hXwJL8CRn4FjOkm6lfAk+kq6ldgOzn979373lM7+uYX1Q7WKvOraoe5VplfVgtzbFVzLHVYq8wvrIXPslHNsVAZ+5SxThmVyahM
RmUyKpNRmYzKZFQmozIZlcmoTEZlsqrMSGVGKjNSmZHKjFRmpDJjuoeqzJNUZqQyY7qJqsyT6Sqqsu3kVNm+F8eOvvnNsYO1yvzu2GGuVea3x8IcW9UcSx3WKvMbZOGzbFRzLFTGPmWs
U0ZlMiqTUZmMymRUJqMyGZXJqExGZTIqk1GZrCozUpmRyoxUZqQyI5UZqcyY7qEq8ySVGanMmG6iKvNkuoqqbDs5VbbvTa6jb36V62CtMr/MdZhrlfl1rjDHVjXHUoe1yvxKV/gsG9Uc
C5WxTxnrlFGZjMpkVCajMhmVyahMRmUyKpNRmYzKZFQmq8qMVGakMiOVGanMSGVGKjOme6jKPEllRiozppuoyjyZrqIq205Ole17terom9+tOlirzG9XHeZaZX6/KsyxVc2x1GGtMr9j
FT7LRjXHQmXsU8Y6ZVQmozIZlcmoTEZlMiqTUZmMymRUJqMyGZXJqjIjlRmpzEhlRiozUpmRyozpHqoyT1KZkcqM6SaqMk+mq6jKtpNTZfvedTr65pedDtYq8+tOh7lWmV94CnNsVXMs
dVirzC89hc+yUc2xUBn7lLFOGZXJqExGZTIqk1GZjMpkVCajMhmVyahMRmWyqsxIZUYqM1KZkcqMVGakMmO6h6rMk1RmpDJjuomqzJPpKqqy7WSv7Gjnu0c/56d3jxbbVrbY9t0j2/mR
7SLYZbCrg20r8z/vOnz2JthtsLtg98Eegj0Gewr2HOwl2Guwt2DvwT6CfQb7CkZlXurxnxKeJDxNeJYwXQPvHoV/e7oHKguTPxKmk+Ddo/DxdBS8exQmp7OYKqt3AP7rz3/7O+X84Rdq
/N+jX/78lz/85/+d/vXvf/nr3/7nj7/69q+//s2v/uPf//Iv//3HX7Hb8QLD9nneYq0yvejAYmXsVcZaZWxVxlKHtco0x0plbFTGQmXsU8Y6ZVQmozIZlcmoTEZlMiqTUZmMymRUJqMy
GZXJqjLjegmbF2mozJNUZkzHcJyuoSrzx9M9VGWepDJjOomqzJPpKKoyT05nMVVWz9j3VDZeEGiVDWuV6UUCFitjrzLWKmOrMpY6rFWmOVYqY6MyFipjnzLWKaMy2WMwKtMclcmoTEZl
MiqTUZmMymRUJqMyWVVmpDIjlRmpzJiOoSrzZDoH3qALk+tBtDfowmQ6iarM//Z0FFWZJ6ezmCqrZ9iHykj0n/0tGw/gW2XDWmV6UM9iZexVxlplbFXGUoe1yjTHSmVsVMZCZexTxjpl
VCajMhmVyahMRmUyKpNRmYzKZFQmozIZlcmqMiOVGanMSGXGdAxVmSfTOVRlnlwPolfmyXQSVZkn01FUZZ6czmKqrB5Y76lsPOBulQ1rlemROYuVsVcZa5WxVRlLHdYq0xwrlbFRGQuV
sU8Z65RRmYzKZFQmozIZlcmoTEZlMiqTUZmMymRUJqvKjFRmpDIjlRnTMVRlnkznUJV5cj2IXpkn00lUZZ5MR1GVeXI6i6myemC9p7LxgLtVNqxVpkfmLFbGXmWsVcZWZSx1WKtMc6xU
xkZlLFTGPmWsU0ZlMiqTUZmMymRUJqMyGZXJqExGZTIqk1GZrCozUpmRyoxUZkzHUJV5Mp1DVebJ9SB6ZZ5MJ1GVeTIdRVXmyekspsrqgfWeysYD7lbZsFaZHpmzWBl7lbFWGVuVsdRh
rTLNsVIZG5WxUBn7lLFOGZXJqExGZTIqk1GZjMpkVCajMhmVyahMRmWyqsxIZUYqM1KZMR1DVebJdA5VmSfXg+iVeTKdRFXmyXQUVZknp7OYKqsH1nsqGw+4W2XDWmV6ZM5iZexVxlpl
bFXGUoe1yjTHSmVsVMZCZexTxjplVCajMhmVyahMRmUyKpNRmYzKZFQmozIZlcmqMiOVGanMSGXGdAxVmSfTOVRlnlwPolfmyXQSVZkn01FUZZ6czmKqrB5Y76lsPOBulQ1rlemROYuV
sVcZa5WxVRlLHdYq0xwrlbFRGQuVsU8Z65RRmYzKZFQmozIZlcmoTEZlMiqTUZmMymRUJqvKjFRmpDIjlRnTMVRlnkznUJV5cj2IXpkn00lUZZ5MR1GVeXI6i6myemC9p7LxgLtVNqxV
pkfmLFbGXmWsVcZWZSx1WKtMc6xUxkZlLFTGPmWsU0ZlMiqTUZmMymRUJqMyGZXJqExGZTIqk1GZrCozUpmRyoxUZkzHUJV5Mp1DVebJ9SB6ZZ5MJ1GVeTIdRVXmyeksemW/bu9+/PP/
S/7P+endj8W2lS22fffDdn5kuwh2GezqYNvK/M+7Dp+9CXYb7C7YfbCHYI/BnoI9B3sJ9hrsLdh7sI9gn8G+glGZl8q7HwFPEp4mPEuYroGn0uFflO6Bp9Jh8kfCdBJUFj6ejoLKwuR0
FlNl9RR7x9+yX4+n3tu/ZYu1yvR0nMXK2KuMtcrYqoylDmuVaY6VytiojIXK2KeMdcqoTEZlMiqTUZmMymRUJqMyGZXJqExGZTIqk1VlRiozUpmRyozpGPhbFibTOfC3LEyuB9H+loXJ
dBJVmf8701FUZZ6czmKqrJ5i76lsPPVulQ1rlenpOIuVsVcZa5WxVRlLHdYq0xwrlbFRGQuVsU8Z65RRmYzKZFQmozIZlcmoTEZlMiqTUZmMymRUJqvKjFRmpDIjlRnTMVRlnkznUJV5
cj2IXpkn00lUZZ5MR1GVeXI6i6myeoq9p7Lx1LtVNqxVpqfjLFbGXmWsVcZWZSx1WKtMc6xUxkZlLFTGPmWsU0ZlMiqTUZmMymRUJqMyGZXJqExGZTIqk1GZrCozUpmRyoxUZkzHUJV5
Mp1DVebJ9SB6ZZ5MJ1GVeTIdRVXmyekspsrqKfaeysZT71bZsFaZno6zWBl7lbFWGVuVsdRhrTLNsVIZG5WxUBn7lLFOGZXJqExGZTIqk1GZjMpkVCajMhmVyahMRmWyqsxIZUYqM1KZ
MR1DVebJdA5VmSfXg+iVeTKdRFXmyXQUVZknp7OYKqun2HsqG0+9W2XDWmV6Os5iZexVxlplbFXGUoe1yjTHSmVsVMZCZexTxjplVCajMhmVyahMRmUyKpNRmYzKZFQmozIZlcmqMiOV
GanMSGXGdAxVmSfTOVRlnlwPolfmyXQSVZkn01FUZZ6czmKqrJ5i76lsPPVulQ1rlenpOIuVsVcZa5WxVRlLHdYq0xwrlbFRGQuVsU8Z65RRmYzKZFQmozIZlcmoTEZlMiqTUZmMymRU
JqvKjFRmpDIjlRnTMVRlnkznUJV5cj2IXpkn00lUZZ5MR1GVeXI6i6myeoq9p7Lx1LtVNqxVpqfjLFbGXmWsVcZWZSx1WKtMc6xUxkZlLFTGPmWsU0ZlMiqTUZmMymRUJqMyGZXJqExG
ZTIqk1GZrCozUpmRyoxUZkzHUJV5Mp1DVebJ9SB6ZZ5MJ1GVeTIdRVXmyekspsrqKfaeysZT71bZsFaZno6zWBl7lbFWGVuVsdRhrTLNsVIZG5WxUBn7lLFOGZXJqExGZTIqk1GZjMpk
VCajMhmVyahMRmWyqsxIZUYqM1KZMR1DVebJdA5VmSfXg+iVeTKdRFXmyXQUVZknp7OYKqun2HsqG0+9W2XDWmV6Os5iZexVxlplbFXGUoe1yjTHSmVsVMZCZexTxjplVCajMhmVyahM
RmUyKpNRmYzKZFQmozIZlcmqMiOVGanMSGXGdAxVmSfTOVRlnlwPolfmyXQSVZkn01FUZZ6czqJX9m873/34OT+9+7HYtrLFtu9+2M6PbBfBLoNdHWxbmf951+GzN8Fug90Fuw/2EOwx
2FOw52AvwV6DvQV7D/YR7DPYVzAq81J59yPgScLThGcJ0zXw7kf4F6V74N2PMPkjYToJKgsfT0dBZWFyOoupsnqKveNv2b+Np97bv2WLtcr0dJzFytirjLXK2KqMpQ5rlWmOlcrYqIyF
ytinjHXKqExGZTIqk1GZjMpkVCajMhmVyahMRmUyKpNVZUYqM1KZkcqM6Rj4WxYm0znwtyxMrgfR/paFyXQSVZn/O9NRVGWenM5iqqyeYu+pbDz1bpUNa5Xp6TiLlbFXGWuVsVUZSx3W
KtMcK5WxURkLlbFPGeuUUZmMymRUJqMyGZXJqExGZTIqk1GZjMpkVCaryoxUZqQyI5UZ0zFUZZ5M51CVeXI9iF6ZJ9NJVGWeTEdRlXlyOoupsnqKvaey8dS7VTasVaan4yxWxl5lrFXG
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
z7sOn70JdhvsLth9sIdgj8Gegj0Hewn2Guwt2Huwj2Cfwb6CUZmXyrsfAU8SniY8S5iugXc/wr8o3QPvfoTJHwnTSVBZ+Hg6CioLk9NZTJXVU+wdf8t+M556b/+WLdYq09NxFitjrzLW
KmOrMpY6rFWmOVYqY6MyFipjnzLWKaMyGZXJqExGZTIqk1GZjMpkVCajMhmVyahMVpUZqcxIZUYqM6Zj4G9ZmEznwN+yMLkeRPtbFibTSVRl/u9MR1GVeXI6i6myeoq9p7Lx1LtVNqxV
pqfjLFbGXmWsVcZWZSx1WKtMc6xUxkZlLFTGPmWsU0ZlMiqTUZmMymRUJqMyGZXJqExGZTIqk1GZrCozUpmRyoxUZkzHUJV5Mp1DVebJ9SB6ZZ5MJ1GVeTIdRVXmyekspsrqKfaeysZT
71bZsFaZno6zWBl7lbFWGVuVsdRhrTLNsVIZG5WxUBn7lLFOGZXJqExGZTIqk1GZjMpkVCajMhmVyahMRmWyqsxIZUYqM1KZMR1DVebJdA5VmSfXg+iVeTKdRFXmyXQUVZknp7OYKqun
2HsqG0+9W2XDWmV6Os5iZexVxlplbFXGUoe1yjTHSmVsVMZCZexTxjplVCajMhmVyahMRmUyKpNRmYzKZFQmozIZlcmqMiOVGanMSGXGdAxVmSfTOVRlnlwPolfmyXQSVZkn01FUZZ6c
zmKqrJ5i76lsPPVulQ1rlenpOIuVsVcZa5WxVRlLHdYq0xwrlbFRGQuVsU8Z65RRmYzKZFQmozIZlcmoTEZlMiqTUZmMymRUJqvKjFRmpDIjlRnTMVRlnkznUJV5cj2IXpkn00lUZZ5M
R1GVeXI6i6myeoq9p7Lx1LtVNqxVpqfjLFbGXmWsVcZWZSx1WKtMc6xUxkZlLFTGPmWsU0ZlMiqTUZmMymRUJqMyGZXJqExGZTIqk1GZrCozUpmRyoxUZkzHUJV5Mp1DVebJ9SB6ZZ5M
J1GVeTIdRVXmyekspsrqKfaeysZT71bZsFaZno6zWBl7lbFWGVuVsdRhrTLNsVIZG5WxUBn7lLFOGZXJqExGZTIqk1GZjMpkVCajMhmVyahMRmWyqsxIZUYqM1KZMR1DVebJdA5VmSfX
g+iVeTKdRFXmyXQUVZknp7OYKqun2HsqG0+9W2XDWmV6Os5iZexVxlplbFXGUoe1yjTHSmVsVMZCZexTxjplVCajMhmVyahMRmUyKpNRmYzKZFQmozIZlcmqMiOVGanMSGXGdAxVmSfT
OVRlnlwPolfmyXQSVZkn01FUZZ6czmKqrJ5i76lsPPVulQ1rlenpOIuVsVcZa5WxVRlLHdYq0xwrlbFRGQuVsU8Z65RRmYzKZFQmozIZlcmoTEZlMiqTUZmMymRUJqvKjFRmpDIjlRnT
MVRlnkznUJV5cj2IXpkn00lUZZ5MR1GVeXI6i17Zb3e++/Fzfnr3Y7FtZYtt3/2wnR/ZLoJdBrs62LYy//Ouw2dvgt0Guwt2H+wh2GOwp2DPwV6CvQZ7C/Ye7CPYZ7CvYFTmpfLuR8CT
hKcJzxKma+Ddj/AvSvfAux9h8kfCdBJUFj6ejoLKwuR0FlNl9RR7x9+y346n3tu/ZYu1yvR0nMXK2KuMtcrYqoylDmuVaY6VytiojIXK2KeMdcqoTEZlMiqTUZmMymRUJqMyGZXJqExG
ZTIqk1VlRiozUpmRyozpGPhbFibTOfC3LEyuB9H+loXJdBJVmf8701FUZZ6czmKqrJ5i76lsPPVulQ1rlenpOIuVsVcZa5WxVRlLHdYq0xwrlbFRGQuVsU8Z65RRmYzKZFQmozIZlcmo
TEZlMiqTUZmMymRUJqvKjFRmpDIjlRnTMVRlnkznUJV5cj2IXpkn00lUZZ5MR1GVeXI6i6myeoq9p7Lx1LtVNqxVpqfjLFbGXmWsVcZWZSx1WKtMc6xUxkZlLFTGPmWsU0ZlMiqTUZmM
ymRUJqMyGZXJqExGZTIqk1GZrCozUpmRyoxUZkzHUJV5Mp1DVebJ9SB6ZZ5MJ1GVeTIdRVXmyekspsrqKfaeysZT71bZsFaZno6zWBl7lbFWGVuVsdRhrTLNsVIZG5WxUBn7lLFOGZXJ
qExGZTIqk1GZjMpkVCajMhmVyahMRmWyqsxIZUYqM1KZMR1DVebJdA5VmSfXg+iVeTKdRFXmyXQUVZknp7OYKqun2HsqG0+9W2XDWmV6Os5iZexVxlplbFXGUoe1yjTHSmVsVMZCZexT
xjplVCajMhmVyahMRmUyKpNRmYzKZFQmozIZlcmqMiOVGanMSGXGdAxVmSfTOVRlnlwPolfmyXQSVZkn01FUZZ6czmKqrJ5i76lsPPVulQ1rlenpOIuVsVcZa5WxVRlLHdYq0xwrlbFR
GQuVsU8Z65RRmYzKZFQmozIZlcmoTEZlMiqTUZmMymRUJqvKjFRmpDIjlRnTMVRlnkznUJV5cj2IXpkn00lUZZ5MR1GVeXI6i6myeoq9p7Lx1LtVNqxVpqfjLFbGXmWsVcZWZSx1WKtM
c6xUxkZlLFTGPmWsU0ZlMiqTUZmMymRUJqMyGZXJqExGZTIqk1GZrCozUpmRyoxUZkzHUJV5Mp1DVebJ9SB6ZZ5MJ1GVeTIdRVXmyekspsrqKfaeysZT71bZsFaZno6zWBl7lbFWGVuV
sdRhrTLNsVIZG5WxUBn7lLFOGZXJqExGZTIqk1GZjMpkVCajMhmVyahMRmWyqsxIZUYqM1KZMR1DVebJdA5VmSfXg+iVeTKdRFXmyXQUVZknp7OYKqun2HsqG0+9W2XDWmV6Os5iZexV
xlplbFXGUoe1yjTHSmVsVMZCZexTxjplVCajMhmVyahMRmUyKpNRmYzKZFQmozIZlcmqMiOVGanMSGXGdAxVmSfTOVRlnlwPolfmyXQSVZkn01FUZZ6czqJX9rud7378nJ/e/VhsW9li
23c/bOdHtotgl8GuDratzP+86/DZm2C3we6C3Qd7CPYY7CnYc7CXYK/B3oK9B/sI9hnsKxiVeam8+xHwJOFpwrOE6Rp49yP8i9I98O5HmPyRMJ0ElYWPp6OgsjA5ncVUWT3F3vG37Hfj
qff2b9lirTI9HWexMvYqY60ytipjqcNaZZpjpTI2KmOhMvYpY50yKpNRmYzKZFQmozIZlcmoTEZlMiqTUZmMymRVmZHKjFRmpDJjOgb+loXJdA78LQuT60G0v2VhMp1EVeb/znQUVZkn
p7OYKqun2HsqG0+9W2XDWmV6Os5iZexVxlplbFXGUoe1yjTHSmVsVMZCZexTxjplVCajMhmVyahMRmUyKpNRmYzKZFQmozIZlcmqMiOVGanMSGXGdAxVmSfTOVRlnlwPolfmyXQSVZkn
01FUZZ6czmKqrJ5i76lsPPVulQ1rlenpOIuVsVcZa5WxVRlLHdYq0xwrlbFRGQuVsU8Z65RRmYzKZFQmozIZlcmoTEZlMiqTUZmMymRUJqvKjFRmpDIjlRnTMVRlnkznUJV5cj2IXpkn
00lUZZ5MR1GVeXI6i6myeoq9p7Lx1LtVNqxVpqfjLFbGXmWsVcZWZSx1WKtMc6xUxkZlLFTGPmWsU0ZlMiqTUZmMymRUJqMyGZXJqExGZTIqk1GZrCozUpmRyoxUZkzHUJV5Mp1DVebJ
9SB6ZZ5MJ1GVeTIdRVXmyekspsrqKfaeysZT71bZsFaZno6zWBl7lbFWGVuVsdRhrTLNsVIZG5WxUBn7lLFOGZXJqExGZTIqk1GZjMpkVCajMhmVyahMRmWyqsxIZUYqM1KZMR1DVebJ
dA5VmSfXg+iVeTKdRFXmyXQUVZknp7OYKqun2HsqG0+9W2XDWmV6Os5iZexVxlplbFXGUoe1yjTHSmVsVMZCZexTxjplVCajMhmVyahMRmUyKpNRmYzKZFQmozIZlcmqMiOVGanMSGXG
dAxVmSfTOVRlnlwPolfmyXQSVZkn01FUZZ6czmKqrJ5i76lsPPVulQ1rlenpOIuVsVcZa5WxVRlLHdYq0xwrlbFRGQuVsU8Z65RRmYzKZFQmozIZlcmoTEZlMiqTUZmMymRUJqvKjFRm
pDIjlRnTMVRlnkznUJV5cj2IXpkn00lUZZ5MR1GVeXI6i6myeoq9p7Lx1LtVNqxVpqfjLFbGXmWsVcZWZSx1WKtMc6xUxkZlLFTGPmWsU0ZlMiqTUZmMymRUJqMyGZXJqExGZTIqk1GZ
rCozUpmRyoxUZkzHUJV5Mp1DVebJ9SB6ZZ5MJ1GVeTIdRVXmyekspsrqKfaeysZT71bZsFaZno6zWBl7lbFWGVuVsdRhrTLNsVIZG5WxUBn7lLFOGZXJqExGZTIqk1GZjMpkVCajMhmV
yahMRmWyqsxIZUYqM1KZMR1DVebJdA5VmSfXg+iVeTKdRFXmyXQUVZknp7Polf1+57sfP+endz8W21a22PbdD9v5ke0i2GWwq4NtK/M/7zp89ibYbbC7YPfBHoI9BnsK9hzsJdhrsLdg
78E+gn0G+wpGZV4q734EPEl4mvAsYboG3v0I/6J0D7z7ESZ/JEwnQWXh4+koqCxMTmcxVVZPsXf8Lfv9eOq9/Vu2WKtMT8dZrIy9ylirjK3KWOqwVpnmWKmMjcpYqIx9ylinjMpkVCaj
MhmVyahMRmUyKpNRmYzKZFQmozJZVWakMiOVGanMmI6Bv2VhMp0Df8vC5HoQ7W9ZmEwnUZX5vzMdRVXmyekspsrqKfaeysZT71bZsFaZno6zWBl7lbFWGVuVsdRhrTLNsVIZG5WxUBn7
lLFOGZXJqExGZTIqk1GZjMpkVCajMhmVyahMRmWyqsxIZUYqM1KZMR1DVebJdA5VmSfXg+iVeTKdRFXmyXQUVZknp7OYKqun2HsqG0+9W2XDWmV6Os5iZexVxlplbFXGUoe1yjTHSmVs
VMZCZexTxjplVCajMhmVyahMRmUyKpNRmYzKZFQmozIZlcmqMiOVGanMSGXGdAxVmSfTOVRlnlwPolfmyXQSVZkn01FUZZ6czmKqrJ5i76lsPPVulQ1rlenpOIuVsVcZa5WxVRlLHdYq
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
9e7NZDK/ezQ/un3z7WT2erI3OT19t/Zy+v5sfmv9s/UVujabHN9a3/1052Ch1kW68c92DhZ69fzKzsGV9S1/nqs7B1crvr1zsF3xazsH14JvDV/m7Zvnb6Znk/nJy6eztePp2Xz/FceF
9bX5r+eTW+tn073p2T8ms3cn07N44Mvp2auTOR8cnd6fzt4ezecnZ6/X3v28+LbuXN85uM53+/L42fvTSfsMk1/OZ5N3i8evvfrlOD77Nf6r0vnsZDo7mf96az0eccznen96dPvJs8sP
791/cfnOpeubn23cWt+bnr5/e7a+uffk4PGLXfCNnTuXtj/fuPXJxs2t5YNubn14wj/wxJxahie+sfLEu4/vxpN+dDr/4qPX8y/W1zdXvo4L+ltfTjyk/oq2ysJ+r8cb/PgY3+9/Q9vc
moZvKB6xLGXxDd1Y+X7+/svp8dnHD++9uMw/nb/9+KfN/fuXD54+vbes/MZHR2/P4zu/skHzz9Y3H+3TyQW9unn1k43Ni483PvxM+ByXdvmp7F66wle82T71xt8WP7DuX/I5F0+xDH1o
7T/6QW5zyR6+78//ugVt80aV4Yn5n493jf+/TOjw+s7ukz/iYrxXe/iGrhZNHtYuHvJTP/wvXIy/ijE88XZXJE/au/jh6/gtFy++nD/ZxUO2vfhD//dljL/CtbKN/jsaI+NhKeNAP8h4
8XEn48G/k7H9yz9RxvgLosP3fe0vnFD64/zT/+GEzo9eTx4dzV6fnL1bO50c86r/ycf8STE7ef1m+c/z6fmC8pv7j9P5fPp2+dGbydGrySw+wojj6XS+/ICX2/i8zyfz9+drvFhOzuZH
8dJ7a/18OpvPjk7mPMPOCS+os/1Xi18P5kc/nk6eHs3mF798XKGUCzqkF780bA1xfiP453T20+L3mNv/AgAA//8DAFBLAwQUAAYACAAAACEAb68ORUI4AAD+pwEAGAAAAHhsL3dvcmtz
aGVldHMvc2hlZXQyLnhtbKzda48bV7rd8fcB8h2EDhAcB7bkbrWksWP5YHexirciiywWr0EQaKSWLYwuPpJ8GQT57lls7pJ21X9lIhoG5pzj+ekptqS1uU4V+5H8w7//8eb1vd9u3394
9e7t04vL+99e3Lt9+/zdi1dvf3p6sW6Kb/52ce/Dx2dvXzx7/e7t7dOLf95+uPj3H//zf/rh93fv//Hh59vbj/f0Cm8/PL34+ePHX75/8ODD859v3zz7cP/dL7dv9SMv371/8+yj/uv7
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
9uL2/t/yl/2X19d3u3+5v5h/X9/+9nCHr/8DAAD//wMAUEsDBBQABgAIAAAAIQC3wIa/UTcAAC2qAQAYAAAAeGwvd29ya3NoZWV0cy9zaGVldDMueG1srN15bxv3muXx/wfo92BogEbc
cOxI3m7ScRo/1cIqshayFm6DwcDXlmPjeklLznJ7MO99DiVSrtL3dBAGaXTfzv3kKWo5P58UySfS9//x24f39365uLx69+nji5PTh9+c3Lv4+OrT63cff3xx0nfp1387uXf1+eXH1y/f
f/p48eLknxdXJ//xw7/8j+9//XT5j6u3Fxef7+kRPl69OHn7+fNP3z16dPXq7cWHl1cPP/108VF/582nyw8vP+u/Xv746Oqny4uXr68v+vD+0dk33zx79OHlu48nN4/w3eUfeYxPb968
e3URf3r184eLj59vHuTy4v3Lz/r8r96+++nq8GgfXv2Rh/vw8vIfP//09atPH37SQ/z93ft3n/95/aAn9z68+i7/8eOny5d/f6+v+7fTJy9f3fvtUv97pv97fPgw146P9OHdq8tPV5/e
fH6oR3508znzy//20bePXr66fSR+/X/oYU6fPLq8+OXdLsAvD3X25z6l06e3j3X25cEe/8kHe3b7YLtv1+V3P797/eLk/56enT07e/rN2dePw/PHXz95Hqdfn5+mz7/+Jjz+9unjp/Hf
np2d/7+TH75//U4J776qe5cXb16chNPvwvb0m29OHv3w/fURWr67+PVq8Nf3dify758+/WP3N3J9pG/0IFcX7y9e7c7GvZf6f79cRBfv3784SU6/1an+z+vH3f21HvLR7WMO//rw+On1
KZ5f3nt98eblz+8/N59+zS7e/fj2s/7IPNXXtjsc373+Z3xx9UqnUh/64dnT3aO++vReD6H/vPfh3e6Pl07Vy99enOiSX9+9/vxW8uThk7Onz/92qvl7r36++vzpw2r/d/bX31z57HCl
Yjlc+vjh89Nvvn383F756OZDX39V8cvPL3/4/vLTr/d0xPQ5XP30cvcH9vS7p3q03dfw+Oyh+ObD335d9st6ou/pq93DhN3jvDh59vzknh7gSvzLD6ffP/pF371X+5Hz25Hdd2J3UQSJ
IQkk3ct1TtePM4FkkBwyvZHTJ9ff2d3nM4MUkBJSQWrIHLKANJAW0kF6yBKygqwhG8gWEvYpD75lYZ/qkPaxDmmf65D2wQ5pn+yQ9tEOaZ/tkPbhDonpBsYbmG9gwIEJB0YcmHFgyIEp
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
AAB3AAIAeGwvcHJpbnRlclNldHRpbmdzL3ByaW50ZXJTZXR0aW5nczEuYmluUEsBAhQAFAAGAAgAAAAhAMcD9WQfBwAAKRMAABQAAAAAAAAAAAAAAAAArQcCAHhsL3RhYmxlcy90YWJs
ZTEueG1sUEsBAhQAFAAGAAgAAAAhAIdIXVNaAgAAswQAABQAAAAAAAAAAAAAAAAA/g4CAHhsL3RhYmxlcy90YWJsZTIueG1sUEsBAhQAFAAGAAgAAAAhALs0rqG0BQAAPBMAABQAAAAA
AAAAAAAAAAAAihECAHhsL3RhYmxlcy90YWJsZTMueG1sUEsBAhQAFAAGAAgAAAAhAC/yc59YHwAAWPgAABAAAAAAAAAAAAAAAAAAcBcCAHhsL2NhbGNDaGFpbi54bWxQSwECFAAUAAYA
CAAAACEAId3kJsoBAADjAwAAEAAAAAAAAAAAAAAAAAD2NgIAZG9jUHJvcHMvYXBwLnhtbFBLAQIUABQAAAAIABhPkl39ahKzPQMAANgIAAAPAAAAAAAAAAAAAAAAAPY5AgB4bC93b3Jr
Ym9vay54bWxQSwECFAAUAAAACAAYT5JdO9aojjwBAABZAgAAEQAAAAAAAAAAAAAAAABgPQIAZG9jUHJvcHMvY29yZS54bWxQSwUGAAAAABkAGQCtBgAAyz4CAAAA
'@) -replace '\s', ''

function Read-KssSelectionInteractive ($Entries) {
    $cursor = 0
    $offset = 0
    $message = ""
    $pageSize = [Math]::Max(5, [Console]::WindowHeight - 9)
    $cursorWasVisible = $true
    try { $cursorWasVisible = [Console]::CursorVisible; [Console]::CursorVisible = $false } catch { }

    try {
        while ($true) {
            if ($cursor -lt $offset) { $offset = $cursor }
            if ($cursor -ge $offset + $pageSize) { $offset = $cursor - $pageSize + 1 }
            $last = [Math]::Min($Entries.Count, $offset + $pageSize) - 1
            $checkedCount = @($Entries | Where-Object { $_.Checked }).Count

            Clear-Host
            Write-Host "========================================================"
            Write-Host "  Select KSS Files (this folder)"
            Write-Host "========================================================"
            Write-Host "  Up/Down: move   Space: check   A: all   N: none   Enter: confirm   Esc: cancel" -ForegroundColor DarkGray
            Write-Host ""
            for ($i = $offset; $i -le $last; $i++) {
                $e = $Entries[$i]
                $box = if ($e.Checked) { "[x]" } else { "[ ]" }
                $pointer = if ($i -eq $cursor) { ">" } else { " " }
                $tlText = if ($e.TL) { $e.TL } else { "(no TL found)" }
                $text = " $pointer $box $($e.Name)   ->  $tlText$(if ($e.Note) { "   [$($e.Note)]" })"
                if ($i -eq $cursor) { Write-Host $text -ForegroundColor Black -BackgroundColor Gray }
                elseif ($e.Checked) { Write-Host $text -ForegroundColor Green }
                else { Write-Host $text }
            }
            Write-Host ""
            Write-Host "  Checked: $checkedCount of $($Entries.Count)   (showing $($offset + 1)-$($last + 1))"
            if ($message) { Write-Host "  $message" -ForegroundColor Yellow; $message = "" }

            $key = [Console]::ReadKey($true)
            switch ($key.Key) {
                'UpArrow'   { $cursor = if ($cursor -gt 0) { $cursor - 1 } else { $Entries.Count - 1 } }
                'DownArrow' { $cursor = if ($cursor -lt $Entries.Count - 1) { $cursor + 1 } else { 0 } }
                'Home'      { $cursor = 0 }
                'End'       { $cursor = $Entries.Count - 1 }
                'Spacebar'  { $Entries[$cursor].Checked = -not $Entries[$cursor].Checked }
                'A'         { foreach ($e in $Entries) { $e.Checked = $true } }
                'N'         { foreach ($e in $Entries) { $e.Checked = $false } }
                'Escape'    { return @() }
                'Enter'     {
                    if ($checkedCount -gt 0) { return @($Entries | Where-Object { $_.Checked }) }
                    $message = "Check at least one file (Space), then press Enter."
                }
            }
        }
    }
    finally {
        try { [Console]::CursorVisible = $cursorWasVisible } catch { }
        Clear-Host
    }
}

function Read-KssSelectionNumbered ($Entries) {
    Write-Host ""
    Write-Host "========================================================"
    Write-Host "  Select KSS Files (this folder)"
    Write-Host "========================================================"
    for ($i = 0; $i -lt $Entries.Count; $i++) {
        $tlText = if ($Entries[$i].TL) { $Entries[$i].TL } else { "(no TL found)" }
        Write-Host (" [{0}] {1}   ->  {2}{3}" -f ($i + 1), $Entries[$i].Name, $tlText, $(if ($Entries[$i].Note) { "   [$($Entries[$i].Note)]" } else { '' }))
    }
    Write-Host ""
    $ticked = @($Entries | Where-Object { $_.Checked })
    $tickedNumbers = @(for ($i = 0; $i -lt $Entries.Count; $i++) { if ($Entries[$i].Checked) { $i + 1 } })
    $dflt = if ($ticked.Count -gt 0) { " (Enter = $($tickedNumbers -join ','))" } else { "" }
    $choice = Read-Host "Numbers separated by commas (e.g. 1,3), or A for all$dflt"
    if (-not $choice -and $ticked.Count -gt 0) { return $ticked }
    if (-not $choice) { return @() }
    $trimmed = $choice.Trim()
    if ($trimmed -match '^(A|ALL)$') { return @($Entries) }

    $picked = [System.Collections.Generic.List[object]]::new()
    foreach ($tok in ($trimmed -split '[,\s]+')) {
        $num = 0
        if ([int]::TryParse($tok, [ref]$num) -and $num -ge 1 -and $num -le $Entries.Count -and -not $picked.Contains($Entries[$num - 1])) {
            $picked.Add($Entries[$num - 1])
        }
    }
    return @($picked)
}

function Select-KssFiles {
    param([hashtable]$Notes = @{}, [string[]]$PreTick = @())
    $files = @(Get-ChildItem -Filter "*.kss" -File |
        Where-Object {
            $_.Name -notmatch ' - Filtered Assemblies' -and
            $_.Name -notmatch ' \(Generated\)' -and
            $_.Name -notmatch ' - Filtered Assemblies - VALID'
        } |
        Sort-Object Name)
    if ($files.Count -eq 0) { return @() }

    $entries = @(foreach ($f in $files) {
        [PSCustomObject]@{ FullName = $f.FullName; Name = $f.Name; TL = (Get-TransmittalFromName $f.Name); Checked = ($PreTick -contains $f.Name); Note = $(if ($Notes.ContainsKey($f.Name)) { $Notes[$f.Name] } else { '' }) }
    })

    $interactive = $false
    try { $interactive = -not ([Console]::IsInputRedirected -or [Console]::IsOutputRedirected) -and [Console]::WindowHeight -gt 12 } catch { $interactive = $false }

    $picked = if ($interactive) { @(Read-KssSelectionInteractive $entries) } else { @(Read-KssSelectionNumbered $entries) }
    if ($picked.Count -eq 0) { return @() }

    foreach ($e in $picked) {
        if (-not $e.TL) {
            $typed = Read-Host "No TL found in '$($e.Name)'. Enter TL (e.g. TL012 or 12), or press Enter to leave blank"
            $e.TL = ConvertTo-TransmittalTag $typed
        }
    }

    Write-Host ""
    foreach ($e in $picked) { Write-Log "  $("$($e.TL)".PadRight(8)) $($e.Name)" "Green" }
    return $picked
}

function Parse-AssemblyWhitelist {
    param([string]$InputText)

    if ([string]::IsNullOrWhiteSpace($InputText)) {
        return [PSCustomObject]@{
            Names   = @()
            TlMap   = @{}
            QtyMap  = @{}
            RevMap  = @{}
            HasTlMap = $false
        }
    }

    $raw = $InputText.Trim()
    if ($raw.StartsWith('@')) {
        $path = $raw.Substring(1).Trim()
        if (-not [System.IO.Path]::IsPathRooted($path)) { $path = Join-Path (Get-Location) $path }
        if (Test-Path $path) {
            $raw = [System.IO.File]::ReadAllText($path)
        }
        else {
            Write-Log "Assembly whitelist file not found: $path" "Red"
            return [PSCustomObject]@{
                Names   = @()
                TlMap   = @{}
                QtyMap  = @{}
                RevMap  = @{}
                HasTlMap = $false
            }
        }
    }

    $names = [System.Collections.Generic.List[string]]::new()
    $tlMap = @{}
    $qtyMap = @{}
    $revMap = @{}
    $hasTlMap = $false

    # Split into lines to inspect whether TL prefixes exist per line
    $lines = $raw -split "(?:\r?\n)+"
    $currentLineTl = ""

    foreach ($line in $lines) {
        # Glue "NAME --- QTY" so the NAME---QTY pair survives the whitespace split below
        $trimmedLine = ($line -replace '\s*-{3}\s*', '---').Trim()
        if (-not $trimmedLine) { continue }

        # Split line by tab/comma/semicolon/pipe/whitespace
        $tokens = @($trimmedLine -split '(?:[,;|]|\s+)' | Where-Object { $_ -and $_.Trim() })
        if ($tokens.Count -eq 0) { continue }

        $lineTl = ""
        $firstToken = ($tokens[0].Trim() -replace '^[\s"''\[\]\(\)\{\}]+|[\s"''\[\]\(\)\{\}]+$', '').Trim()
        $firstTokenTl = ConvertTo-TransmittalTag $firstToken

        # If the first token on this line looks like a TL tag (e.g. TL012, TL17, TL-033) or prefixed order (e.g. 1_TL012, 2_TL3)
        if ($firstToken -match '^(?i)(?:\d+_)?TL[\s_-]?\d+$') {
            $lineTl = $firstTokenTl
            $tokens = @($tokens | Select-Object -Skip 1)
            $hasTlMap = $true
        }

        foreach ($token in $tokens) {
            $trimmed = ($token.Trim() -replace '^[\s"''\[\]\(\)\{\}]+|[\s"''\[\]\(\)\{\}]+$', '').Trim()
            if (-not $trimmed) { continue }

            # Check if this token itself is a TL marker starting a new section
            if ($trimmed -match '^(?i)(?:\d+_)?TL[\s_-]?\d+$') {
                $lineTl = ConvertTo-TransmittalTag ($trimmed -replace '^\d+_', '')
                $hasTlMap = $true
                continue
            }

            # Check for REV marker (R prefix on assembly name)
            $isRev = $false
            if ($trimmed -match '^R(.+)$') {
                $isRev = $true
                $trimmed = $Matches[1].Trim()
            }

            # NAME---QTY: quantity of this assembly wanted
            if ($trimmed -match '^(.+?)---(\d+)$') {
                $trimmed = $Matches[1].Trim()
                $qtyMap[$trimmed] = [int]$Matches[2]
            }

            if (-not $names.Contains($trimmed)) {
                $names.Add($trimmed)
            }

            if ($lineTl) {
                $tlMap[$trimmed] = $lineTl
            }

            if ($isRev) {
                $revMap[$trimmed] = $true
            }
        }
    }

    return [PSCustomObject]@{
        Names   = @($names)
        TlMap   = $tlMap
        QtyMap  = $qtyMap
        RevMap  = $revMap
        HasTlMap = $hasTlMap
    }
}

function Apply-AssemblyWhitelist {
    param(
        [System.Collections.Generic.List[PSCustomObject]]$MasterData,
        [System.Collections.Generic.List[PSCustomObject]]$LaborData,
        [hashtable]$AssemblyDrawings,
        [string]$AssemblyListText
    )

    $parsed = Parse-AssemblyWhitelist -InputText $AssemblyListText
    $names = @($parsed.Names)
    $tlMap = $parsed.TlMap
    $qtyMap = $parsed.QtyMap
    $revMap = $parsed.RevMap
    $hasTlMap = $parsed.HasTlMap

    if ($names.Count -eq 0) {
        return [PSCustomObject]@{
            Applied = $false
            MasterData = $MasterData
            LaborData = $LaborData
            AssemblyDrawings = $AssemblyDrawings
            Included = @()
            Missing = @()
            TlMap = @{}
            RevMap = @{}
        }
    }

    $allowed = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($name in $names) { $allowed.Add($name.Trim()) | Out-Null }

    $available = @($MasterData | ForEach-Object { $_.Assembly } | Where-Object { $_ } | ForEach-Object { $_.Trim() } | Select-Object -Unique)
    $missing = @()
    foreach ($name in $names) {
        $match = @($available | Where-Object { $_ -ieq $name })
        if ($match.Count -eq 0) { $missing += $name }
    }

    # Scale factor per assembly+file = requested qty / qty of the assembly's main part (the D row whose part mark is the main mark)
    $qtyFactor = @{}
    if ($qtyMap.Count -gt 0) {
        $reqQty = @{}
        foreach ($k in $qtyMap.Keys) { $reqQty[$k.Trim().ToLowerInvariant()] = $qtyMap[$k] }
        foreach ($g in ($MasterData | Group-Object { "$($_.Assembly.Trim())|$($_.SourceFile)".ToLowerInvariant() })) {
            $assmKey = $g.Group[0].Assembly.Trim().ToLowerInvariant()
            if (-not $reqQty.ContainsKey($assmKey)) { continue }
            $mainQty = ($g.Group | Where-Object { $_.RawPartMark -and $_.RawPartMark -eq $_.MainMark } | Select-Object -First 1).Qty
            if ($mainQty -gt 0) {
                $qtyFactor[$g.Name] = $reqQty[$assmKey] / $mainQty
            }
            else {
                Write-Log "Assembly '$($g.Group[0].Assembly)': no main part row found, requested qty $($reqQty[$assmKey]) not applied." "Yellow"
            }
        }
    }

    $filteredMaster = [System.Collections.Generic.List[PSCustomObject]]::new()
    foreach ($item in $MasterData) {
        $assmKey = $item.Assembly.Trim()
        if ($allowed.Contains($assmKey)) {
            $fKey = "$assmKey|$($item.SourceFile)".ToLowerInvariant()
            if ($qtyFactor.ContainsKey($fKey)) { $item.Qty = [int][Math]::Round($item.Qty * $qtyFactor[$fKey]) }
            if ($hasTlMap) {
                if ($tlMap.ContainsKey($assmKey)) {
                    $item.TL = $tlMap[$assmKey]
                    if ($TransmittalInFinish) { $item.Finish = $tlMap[$assmKey] }
                } else {
                    $item.TL = ""
                    if ($TransmittalInFinish) { $item.Finish = "" }
                }
            }
            $filteredMaster.Add($item)
        }
    }

    $filteredLabor = [System.Collections.Generic.List[PSCustomObject]]::new()
    foreach ($item in $LaborData) {
        $assmKey = $item.Assembly.Trim()
        if ($allowed.Contains($assmKey)) {
            $fKey = "$assmKey|$($item.SourceFile)".ToLowerInvariant()
            if ($qtyFactor.ContainsKey($fKey)) { $item.Qty = [int][Math]::Round($item.Qty * $qtyFactor[$fKey]) }
            if ($hasTlMap) {
                if ($tlMap.ContainsKey($assmKey)) {
                    $item.TL = $tlMap[$assmKey]
                } else {
                    $item.TL = ""
                }
            }
            $filteredLabor.Add($item)
        }
    }

    $filteredDrawings = @{}
    foreach ($key in $AssemblyDrawings.Keys) {
        if ($allowed.Contains($key.Trim())) { $filteredDrawings[$key] = $AssemblyDrawings[$key] }
    }

    Write-Log "Assembly whitelist active: $($filteredMaster.Count) detail records across $($filteredDrawings.Count) assemblies kept from $($available.Count) available." "Green"
    if ($missing.Count -gt 0) {
        Write-Log "Assembly whitelist ignored $($missing.Count) name(s) not found in the parsed data: $($missing -join ', ')" "Yellow"
    }

    if ($filteredMaster.Count -eq 0) {
        Write-Log "No records matched the assembly whitelist; the BOM will be empty." "Yellow"
    }
    elseif ($missing.Count -gt 0) {
        Write-Log "Assembly whitelist matched some names but ignored $($missing.Count) unknown entry(s); review the filter before importing." "Yellow"
    }

    return [PSCustomObject]@{
        Applied = $true
        MasterData = $filteredMaster
        LaborData = $filteredLabor
        AssemblyDrawings = $filteredDrawings
        Included = @($names)
        Missing = @($missing)
        TlMap = $tlMap
        RevMap = $revMap
    }
}

function Test-KissAssemblyIntegrity {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        throw "KISS validation failed: file does not exist: $Path"
    }

    $errors = [System.Collections.Generic.List[string]]::new()
    $lines = @(Get-Content -LiteralPath $Path)
    $currentAssembly = $null
    $currentAssemblyQty = 0
    $currentDetailCount = 0

    for ($idx = 0; $idx -lt $lines.Count; $idx++) {
        $line = $lines[$idx]
        if ([string]::IsNullOrWhiteSpace($line)) { continue }

        $parts = @($line.Split(','))
        $kind = $parts[0].Trim().ToUpper()

        switch ($kind) {
            'KISS' {
                if ($parts.Length -lt 3) { $errors.Add("Line $($idx + 1): KISS header is incomplete.") }
            }
            'H' {
                if ($parts.Length -lt 3) { $errors.Add("Line $($idx + 1): H header is incomplete.") }
            }
            'D' {
                if ($parts.Length -lt 12) { $errors.Add("Line $($idx + 1): D record is missing required fields."); continue }

                $assembly = $parts[1].Trim()
                if (-not $assembly) { $errors.Add("Line $($idx + 1): D record has a blank assembly ID."); continue }

                if ($null -ne $currentAssembly -and $assembly -ne $currentAssembly -and $currentDetailCount -gt 0) {
                    $errors.Add("Line $($idx + 1): assembly changed from '$currentAssembly' to '$assembly' before the summary line was written.")
                }

                $qty = 0
                if (-not [int]::TryParse($parts[5].Trim(), [ref]$qty)) {
                    $errors.Add("Line $($idx + 1): D quantity is not numeric for assembly '$assembly'.")
                }

                $mainMark = if ($parts.Length -ge 4) { $parts[3].Trim() } else { '' }
                $rawPartMark = if ($parts.Length -ge 5) { $parts[4].Trim() } else { '' }
                if ($rawPartMark -and $rawPartMark -eq $assembly) {
                    $currentAssemblyQty += $qty
                }

                $currentAssembly = $assembly
                $currentDetailCount++
            }
            'S' {
                if ($parts.Length -lt 3) { $errors.Add("Line $($idx + 1): S summary is incomplete."); continue }
                if (-not $currentAssembly) {
                    $errors.Add("Line $($idx + 1): S summary appears without a preceding D block.")
                    continue
                }

                $summaryQty = 0
                if (-not [int]::TryParse($parts[2].Trim(), [ref]$summaryQty)) {
                    $errors.Add("Line $($idx + 1): summary quantity is not numeric for assembly '$currentAssembly'.")
                    continue
                }

                if ($currentAssemblyQty -gt 0 -and $summaryQty -ne $currentAssemblyQty) {
                    $errors.Add("Line $($idx + 1): assembly '$currentAssembly' S quantity is $summaryQty but the assembly main quantity is $currentAssemblyQty.")
                }

                $currentAssembly = $null
                $currentAssemblyQty = 0
                $currentDetailCount = 0
            }
            'A' {
                if ($parts.Length -lt 2) { $errors.Add("Line $($idx + 1): A record is missing a drawing value.") }
            }
            '*' {
                if ($currentDetailCount -gt 0 -and $currentAssembly) {
                    $errors.Add("Line $($idx + 1): assembly '$currentAssembly' ended with D rows but no matching S summary line.")
                }
                $currentAssembly = $null
                $currentAssemblyQty = 0
                $currentDetailCount = 0
            }
            default {
                if ($kind -ne 'END') {
                    $errors.Add("Line $($idx + 1): unsupported record type '$kind'.")
                }
            }
        }
    }

    if ($currentDetailCount -gt 0 -and $currentAssembly) {
        $errors.Add("File ended while assembly '$currentAssembly' was still open without a closing S line.")
    }

    if ($errors.Count -gt 0) {
        throw "KISS validation failed for ${Path}:`n - $($errors -join "`n - ")"
    }

    return $true
}

# --- PER-FILE SHOP SCRIPTS & MASTER LAUNCHER ---
function Save-BatFile ($Name, $Lines) {
    $path = Join-Path (Get-Location).Path $Name
    [System.IO.File]::WriteAllLines($path, $Lines, [System.Text.Encoding]::ASCII)
    Write-Log "Successfully generated: $Name" "Green"
    Add-OutputFile $path
}

# --- SELECT-AWARE SHOP SCRIPTS ---
# One set of two scripts per run (Sort-PlatesByThickness, Type-Plates). When a script starts it lists every
# transmittal + sequence found in the data and asks which ones are being nested NOW. Only plates in those are
# sorted / typed, and a plate's quantity counts only the selected transmittals + sequences. It then shows a
# preview (first 5, last 5 and the 5 highest quantities) to check against other documents before anything happens.
# $Keys: Index, TL, Seq, Parts, Qty, Text.  $Plates: Mark, Folder, Grade, Dets (KeyIndex, Qty per transmittal + sequence).
function New-ShopSelectionLines ($Title, $ProjectName, $JobNumber, $Keys, $Plates, $SelFile, [bool]$IsSort) {
    $n = @($Keys).Count
    $badChars = '[%!"]'
    $safeProjectHeader = Escape-BatchText $ProjectName
    $safeProject = Escape-BatchText ($ProjectName -replace '[&|<>^%]', '')
    $L = [System.Collections.Generic.List[string]]::new()
    $L.Add('@echo off')
    $L.Add(':: ========================================================')
    $L.Add(":: $Title")
    $L.Add(":: Project: $safeProjectHeader (Job $JobNumber)")
    $L.Add(':: Asks which transmittals / sequences are being nested now, previews the result, then only handles those.')
    $L.Add(':: ========================================================')
    $L.Add('setlocal enabledelayedexpansion')
    $L.Add('cd /d "%~dp0"')
    $L.Add(('set "SELFILE=%~dp0{0}"' -f ($SelFile -replace $badChars, '')))
    $L.Add('for /f %%a in (''echo prompt $E^| cmd'') do set "ESC=%%a"')
    $L.Add('set "CY=%ESC%[96m"')
    $L.Add('set "GR=%ESC%[92m"')
    $L.Add('set "YE=%ESC%[93m"')
    $L.Add('set "DG=%ESC%[90m"')
    $L.Add('set "RS=%ESC%[0m"')
    if ($IsSort) {
        $L.Add(":: --- Use the 'dxf' subfolder next to this script when there is one ---")
        $L.Add('set "WORK_DIR=%~dp0"')
        $L.Add('if exist "%~dp0dxf\" set "WORK_DIR=%~dp0dxf\"')
        $L.Add('cd /d "!WORK_DIR!"')
        $L.Add('set "SUFFIX=.dxf"')
    }
    else { $L.Add('set "SUFFIX="') }
    $L.Add('')
    $L.Add(":: --- Every transmittal + sequence in this run: name, sequence, plate marks, plate quantity ---")
    $L.Add("set ""KEY_COUNT=$n""")
    $L.Add("set ""TOTAL_MARKS=$(@($Plates).Count)""")
    # Transmittal groups (one row per TL in the "by TL" view); the keys arrive sorted by TL number
    $grpOf = @{}
    $grpList = [System.Collections.Generic.List[PSCustomObject]]::new()
    foreach ($k in $Keys) {
        $tlKey = "$($k.TL)"
        if (-not $grpOf.ContainsKey($tlKey)) {
            $grpList.Add([PSCustomObject]@{ Index = $grpList.Count + 1; TL = $k.TL; Seqs = 0; Qty = 0; KeyIdx = [System.Collections.Generic.List[int]]::new() })
            $grpOf[$tlKey] = $grpList.Count
        }
        $g = $grpList[$grpOf[$tlKey] - 1]
        $g.Seqs++
        $g.Qty += [int]$k.Qty
        $g.KeyIdx.Add([int]$k.Index)
    }
    foreach ($k in $Keys) {
        $i = $k.Index
        $kTl = $k.TL -replace $badChars, ''
        $kSeq = $k.Seq -replace $badChars, ''
        $kText = $k.Text -replace $badChars, ''
        $tlDigits = ("$($k.TL)" -replace '\D', '').TrimStart('0')
        if (-not $tlDigits) { $tlDigits = '-1' }
        if ($tlDigits.Length -gt 9) { $tlDigits = '-1' }
        $L.Add("set ""KEY_${i}_TL=$kTl""")
        $L.Add("set ""KEY_${i}_TLN=$tlDigits""")
        $L.Add("set ""KEY_${i}_GRP=$($grpOf["$($k.TL)"])""")
        $L.Add("set ""KEY_${i}_SEQ=$kSeq""")
        $L.Add("set ""KEY_${i}_QTY=$($k.Qty)""")
        $L.Add("set ""KEY_${i}_TEXT=$kText""")
    }
    $L.Add("set ""GRP_COUNT=$($grpList.Count)""")
    foreach ($g in $grpList) {
        $marks = @($Plates | Where-Object { $pl = $_; @($pl.Dets | Where-Object { $g.KeyIdx -contains $_.KeyIndex }).Count -gt 0 }).Count
        $gText = ("{0,-9} {1,3} sequence(s)  {2,4} plate mark(s)   qty {3}" -f $g.TL, $g.Seqs, $marks, $g.Qty) -replace $badChars, ''
        $L.Add("set ""GRP_$($g.Index)_TEXT=$gText""")
    }
    $L.Add('set "MODE=S"')
    $L.Add('set "PAGE=25"')
    $L.Add('')
    $L.Add(':select')
    $L.Add('echo.')
    $L.Add('echo %CY%========================================================%RS%')
    $L.Add("echo   %YE%$(Escape-BatchText $Title)%RS%")
    $L.Add("echo   Project: $safeProject (Job $JobNumber)")
    $L.Add('echo %CY%========================================================%RS%')
    $L.Add('echo.')
    $L.Add('echo   Which transmittals / sequences are you nesting NOW?')
    $L.Add('echo   Only these are handled, and a part''s quantity counts only these.')
    $L.Add('echo.')
    $L.Add('call :list')
    $L.Add('echo   %GR%[A]%RS% All of them        %GR%[G]%RS% Switch the list: by TL  /  by sequence + TL')
    $L.Add('echo.')
    $L.Add('echo   Pick by number, TL name or sequence. Separate with spaces or commas.')
    $L.Add('echo   Ranges work too: %GR%23-40%RS% (list numbers)  or  %GR%TL12-TL44%RS% (by TL number).')
    $L.Add('echo   %DG%Example: 1 3     or     TL1296     or     5131     or     2-5 TL60-TL70%RS%')
    $L.Add('set "LAST="')
    $L.Add('set "LASTMODE="')
    $L.Add('set "LASTANS="')
    $L.Add('if exist "%SELFILE%" set /p LAST=<"%SELFILE%"')
    $L.Add('if defined LAST for /f "tokens=1*" %%a in ("!LAST!") do (')
    $L.Add('    if "%%a"=="S" (set "LASTMODE=S" & set "LASTANS=%%b")')
    $L.Add('    if "%%a"=="T" (set "LASTMODE=T" & set "LASTANS=%%b")')
    $L.Add('    if not defined LASTMODE (set "LASTMODE=S" & set "LASTANS=!LAST!")')
    $L.Add(')')
    $L.Add('if defined LASTANS echo   %DG%Last time: !LASTANS!  - press Enter to use it again%RS%')
    $L.Add('set "ANS="')
    $L.Add('set /p "ANS=%GR%Selection:%RS% "')
    $L.Add('if not defined ANS if defined LASTANS (set "ANS=!LASTANS!" & set "MODE=!LASTMODE!")')
    $L.Add('if not defined ANS goto :select')
    $L.Add('if /i "!ANS!"=="G" (')
    $L.Add('    if "!MODE!"=="S" (set "MODE=T") else (set "MODE=S")')
    $L.Add('    goto :select')
    $L.Add(')')
    $L.Add('set "ANS=!ANS:,= !"')
    $L.Add("for /l %%k in (1,1,$n) do set ""SEL_%%k=""")
    $L.Add('for %%t in (!ANS!) do call :pick "%%~t"')
    $L.Add('set "NSEL=0"')
    $L.Add('set "QSEL=0"')
    $L.Add("for /l %%k in (1,1,$n) do if defined SEL_%%k set /a NSEL+=1 & set /a QSEL+=!KEY_%%k_QTY!")
    $L.Add('if !NSEL!==0 (')
    $L.Add('    echo   %YE%Nothing matched. Try again.%RS%')
    $L.Add('    goto :select')
    $L.Add(')')
    $L.Add('>"%SELFILE%" echo !MODE! !ANS!')
    $L.Add('echo.')
    $L.Add('echo   %YE%Nesting now:%RS%')
    $L.Add("for /l %%k in (1,1,$n) do if defined SEL_%%k echo     - !KEY_%%k_TEXT!")

    # Collect the plates that fall in the selection (A-Z), each with its quantity from the selected keys only
    $L.Add('set "PARTS=0"')
    foreach ($p in $Plates) {
        $mark = $p.Mark -replace $badChars, ''
        $grade = $p.Grade -replace $badChars, ''
        $keysText = ((ConvertTo-SendKeysText $p.Grade) -replace '!', '' -replace '"', '') -replace '%', '%%'
        $L.Add('set "HIT="')
        $L.Add('set /a Q=0')
        $L.Add('set "DETAIL="')
        foreach ($d in $p.Dets) {
            $L.Add("if defined SEL_$($d.KeyIndex) (")
            $L.Add('    set "HIT=1"')
            $L.Add("    set /a Q+=$($d.Qty)")
            $L.Add("    set ""DETAIL=!DETAIL! !KEY_$($d.KeyIndex)_TL!/!KEY_$($d.KeyIndex)_SEQ!:$($d.Qty)""")
            $L.Add(')')
        }
        $L.Add('if defined HIT (')
        $L.Add('    set /a PARTS+=1')
        $L.Add("    set ""P_!PARTS!_MARK=$mark""")
        $L.Add("    set ""P_!PARTS!_THK=$($p.Folder)""")
        $L.Add("    set ""P_!PARTS!_GRD=$grade""")
        $L.Add("    set ""P_!PARTS!_KEYS=$keysText""")
        $L.Add('    set "P_!PARTS!_QTY=!Q!"')
        $L.Add('    set "P_!PARTS!_DET=!DETAIL!"')
        $L.Add(')')
    }
    $L.Add('set /a OTHERS=TOTAL_MARKS-PARTS')
    $L.Add('echo.')
    $L.Add('echo   Plate marks in this selection: !PARTS!      Plate quantity: !QSEL!      Left alone: !OTHERS!')
    $L.Add('call :preview')
    $L.Add('echo.')
    $L.Add('set "OK="')
    $L.Add('set /p "OK=%GR%[Enter]%RS% continue   %GR%[R]%RS% pick again: "')
    $L.Add('if /i "!OK!"=="R" goto :select')
    $L.Add('')
    return $L
}

# Subroutines shared by both scripts. Placed after the main flow.
function New-ShopRoutineLines ($KeyCount, [bool]$IsSort) {
    $L = [System.Collections.Generic.List[string]]::new()
    $L.Add('exit /b 0')
    $L.Add('')
    $L.Add(':: --- The whole list, one page at a time (Enter = next page). View: S = sequence + TL, T = TL only ---')
    $L.Add(':list')
    $L.Add('set "LC=0"')
    $L.Add('if "!MODE!"=="T" (')
    $L.Add('    echo   %YE%View: by TL%RS%  %DG%- a number picks every sequence of that TL%RS%')
    $L.Add('    set "LMAX=!GRP_COUNT!"')
    $L.Add(') else (')
    $L.Add('    echo   %YE%View: by sequence + TL%RS%')
    $L.Add('    set "LMAX=!KEY_COUNT!"')
    $L.Add(')')
    $L.Add('for /l %%k in (1,1,!LMAX!) do (')
    $L.Add('    set "NUM=    %%k"')
    $L.Add('    if "!MODE!"=="T" (echo   %GR%[!NUM:~-4!]%RS% !GRP_%%k_TEXT!) else (echo   %GR%[!NUM:~-4!]%RS% !KEY_%%k_TEXT!)')
    $L.Add('    set /a LC+=1')
    $L.Add('    if !LC! GEQ !PAGE! if %%k LSS !LMAX! (')
    $L.Add('        set "MORE="')
    $L.Add('        set /p "MORE=%DG%  -- more: Enter for the next page, or S to skip paging -- %RS%"')
    $L.Add('        if /i "!MORE!"=="S" (set "PAGE=100000")')
    $L.Add('        set "LC=0"')
    $L.Add('    )')
    $L.Add(')')
    $L.Add('exit /b 0')
    $L.Add('')
    $L.Add(':: --- Marks one answer (number, range, TL name, sequence or A) as selected ---')
    $L.Add(':pick')
    $L.Add('set "TOK=%~1"')
    $L.Add('if /i "!TOK!"=="A" (')
    $L.Add("    for /l %%k in (1,1,$KeyCount) do set ""SEL_%%k=1""")
    $L.Add('    exit /b 0')
    $L.Add(')')
    $L.Add('set "FOUND="')
    $L.Add("for /l %%k in (1,1,$KeyCount) do (")
    $L.Add('    if /i "!TOK!"=="!KEY_%%k_TL!" (')
    $L.Add('        set "SEL_%%k=1"')
    $L.Add('        set "FOUND=1"')
    $L.Add('    )')
    $L.Add('    if "!TOK!"=="!KEY_%%k_SEQ!" (')
    $L.Add('        set "SEL_%%k=1"')
    $L.Add('        set "FOUND=1"')
    $L.Add('    )')
    $L.Add(')')
    $L.Add('if defined FOUND exit /b 0')
    $L.Add(':: A plain number is a list number in the current view')
    $L.Add('set "RA=!TOK!"')
    $L.Add('call :isnum RA')
    $L.Add('if defined ISNUM (')
    $L.Add('    call :stripz RA')
    $L.Add('    set "RB=!RA!"')
    $L.Add('    call :markrange 0')
    $L.Add('    if defined FOUND exit /b 0')
    $L.Add(')')
    $L.Add(':: TL12 (also TL012) is a single transmittal by number')
    $L.Add('if /i "!TOK:~0,2!"=="TL" (')
    $L.Add('    set "RA=!TOK:~2!"')
    $L.Add('    call :isnum RA')
    $L.Add('    if defined ISNUM (')
    $L.Add('        call :stripz RA')
    $L.Add('        set "RB=!RA!"')
    $L.Add('        call :markrange 1')
    $L.Add('        if defined FOUND exit /b 0')
    $L.Add('    )')
    $L.Add(')')
    $L.Add(':: A range: 23-40 (list numbers) or TL12-TL44 / TL12-44 (transmittal numbers)')
    $L.Add('if not "!TOK:-=!"=="!TOK!" (')
    $L.Add('    set "RA=" & set "RB="')
    $L.Add('    for /f "tokens=1,2 delims=-" %%a in ("!TOK!") do (set "RA=%%a" & set "RB=%%b")')
    $L.Add('    set "TLR=0"')
    $L.Add('    if /i "!RA:~0,2!"=="TL" (set "TLR=1" & set "RA=!RA:~2!")')
    $L.Add('    if /i "!RB:~0,2!"=="TL" (set "TLR=1" & set "RB=!RB:~2!")')
    $L.Add('    call :isnum RA')
    $L.Add('    if defined ISNUM (')
    $L.Add('        call :isnum RB')
    $L.Add('        if defined ISNUM (')
    $L.Add('            call :stripz RA')
    $L.Add('            call :stripz RB')
    $L.Add('            call :markrange !TLR!')
    $L.Add('            if defined FOUND exit /b 0')
    $L.Add('        )')
    $L.Add('    )')
    $L.Add(')')
    $L.Add('echo   %YE%Not recognised, skipped: !TOK!%RS%')
    $L.Add('exit /b 0')
    $L.Add('')
    $L.Add(':: ISNUM is set when the variable named in %1 holds only digits')
    $L.Add(':isnum')
    $L.Add('set "ISNUM=1"')
    $L.Add('if not defined %1 (set "ISNUM=" & exit /b 0)')
    $L.Add('for /f "delims=0123456789" %%x in ("!%1!") do set "ISNUM="')
    $L.Add('exit /b 0')
    $L.Add('')
    $L.Add(':: Drops leading zeros of the variable named in %1 (so 012 is not read as octal)')
    $L.Add(':stripz')
    $L.Add('if "!%1:~0,1!"=="0" if not "!%1!"=="0" (')
    $L.Add('    set "%1=!%1:~1!"')
    $L.Add('    goto :stripz')
    $L.Add(')')
    $L.Add('exit /b 0')
    $L.Add('')
    $L.Add(':: Marks RA..RB. %1 = 1: transmittal numbers (TL12-TL44); 0: list numbers of the current view')
    $L.Add(':markrange')
    $L.Add('set "LO=!RA!"')
    $L.Add('set "HI=!RB!"')
    $L.Add('if !LO! GTR !HI! (set "LO=!RB!" & set "HI=!RA!")')
    $L.Add('if "%~1"=="1" (')
    $L.Add("    for /l %%k in (1,1,$KeyCount) do (")
    $L.Add('        if !KEY_%%k_TLN! GEQ !LO! if !KEY_%%k_TLN! LEQ !HI! (')
    $L.Add('            set "SEL_%%k=1"')
    $L.Add('            set "FOUND=1"')
    $L.Add('        )')
    $L.Add('    )')
    $L.Add('    exit /b 0')
    $L.Add(')')
    $L.Add('if "!MODE!"=="T" (')
    $L.Add('    for /l %%g in (!LO!,1,!HI!) do if %%g GEQ 1 if %%g LEQ !GRP_COUNT! (')
    $L.Add("        for /l %%k in (1,1,$KeyCount) do if ""!KEY_%%k_GRP!""==""%%g"" set ""SEL_%%k=1""")
    $L.Add('        set "FOUND=1"')
    $L.Add('    )')
    $L.Add(') else (')
    $L.Add('    for /l %%k in (!LO!,1,!HI!) do if %%k GEQ 1 if %%k LEQ !KEY_COUNT! (')
    $L.Add('        set "SEL_%%k=1"')
    $L.Add('        set "FOUND=1"')
    $L.Add('    )')
    $L.Add(')')
    $L.Add('exit /b 0')
    $L.Add('')
    $L.Add(':: --- Preview: first 5, last 5 and the 5 highest quantities of the selection ---')
    $L.Add(':preview')
    $L.Add('echo.')
    $L.Add('echo   %YE%Preview - check these against your other documents%RS%')
    $L.Add('echo.')
    $L.Add('echo   %YE%First 5%RS%')
    $L.Add('call :rowhead')
    $L.Add('set /a E=5')
    $L.Add('if !PARTS! LSS 5 set /a E=PARTS')
    $L.Add('for /l %%i in (1,1,!E!) do call :row %%i')
    $L.Add('if !PARTS! GTR 5 (')
    $L.Add('    echo.')
    $L.Add('    echo   %YE%Last 5%RS%')
    $L.Add('    call :rowhead')
    $L.Add('    set /a S=PARTS-4')
    $L.Add('    if !S! LSS 6 set /a S=6')
    $L.Add('    for /l %%i in (!S!,1,!PARTS!) do call :row %%i')
    $L.Add(')')
    $L.Add('echo.')
    $L.Add('echo   %YE%5 highest quantities%RS%')
    $L.Add('call :rowhead')
    $L.Add('for /l %%i in (1,1,!PARTS!) do set "U_%%i="')
    $L.Add('set "N=0"')
    $L.Add(':topnext')
    $L.Add('set "BEST=0"')
    $L.Add('set "BQ=-1"')
    $L.Add('for /l %%i in (1,1,!PARTS!) do if not defined U_%%i if !P_%%i_QTY! GTR !BQ! (set "BQ=!P_%%i_QTY!" & set "BEST=%%i")')
    $L.Add('if !BEST!==0 exit /b 0')
    $L.Add('set "U_!BEST!=1"')
    $L.Add('call :row !BEST!')
    $L.Add('set /a N+=1')
    $L.Add('if !N! LSS 5 goto :topnext')
    $L.Add('exit /b 0')
    $L.Add('')
    $L.Add(':rowhead')
    $L.Add('echo   %DG%Mark                 Thick.        Qty  Grade%RS%')
    $L.Add('exit /b 0')
    $L.Add('')
    $L.Add(':row')
    $L.Add('set "R1=!P_%~1_MARK!!SUFFIX!                         "')
    $L.Add('set "R2=!P_%~1_THK!          "')
    $L.Add('set "R3=         !P_%~1_QTY!"')
    $L.Add('set "R5="')
    if ($IsSort) {
        $L.Add('if exist "!P_%~1_MARK!.dxf" (set "R5=%GR%found%RS%") else (set "R5=%YE%NOT FOUND%RS%")')
    }
    $L.Add('echo   !R1:~0,20! !R2:~0,8! !R3:~-8!  !P_%~1_GRD!  !R5!')
    $L.Add('exit /b 0')
    return $L
}

function New-TypeMacroLines ($Keys, $Plates, $ProjectName, $JobNumber, $SelFile) {
    $safeProject = Escape-BatchText ($ProjectName -replace '[&|<>^%]', '')
    $lines = [System.Collections.Generic.List[string]]@(New-ShopSelectionLines "Auto-Type Plate Quantities / Grades" $ProjectName $JobNumber $Keys $Plates $SelFile $false)
    $lines.Add(':choose')
    $lines.Add('echo.')
    $lines.Add('echo   What do you want to type?')
    $lines.Add('echo   %GR%[Q]%RS% Quantities')
    $lines.Add('echo   %GR%[G]%RS% Grades')
    $lines.Add('echo   %GR%[X]%RS% Exit')
    $lines.Add('set "WHAT="')
    $lines.Add('set /p "WHAT=%GR%Choice:%RS% "')
    $lines.Add('if /i "!WHAT!"=="X" exit /b 0')
    $lines.Add('if /i "!WHAT!"=="Q" (')
    $lines.Add('    set "KIND=Quantities"')
    $lines.Add('    set "NOUN=quantity"')
    $lines.Add('    goto :go')
    $lines.Add(')')
    $lines.Add('if /i "!WHAT!"=="G" (')
    $lines.Add('    set "KIND=Grades"')
    $lines.Add('    set "NOUN=grade"')
    $lines.Add('    goto :go')
    $lines.Add(')')
    $lines.Add('goto :choose')
    $lines.Add('')
    $lines.Add(':go')
    $lines.Add(":: ========================================================")
    $lines.Add(":: Instructions:")
    $lines.Add("::   1. Open your target software window.")
    $lines.Add("::   2. Click and select the FIRST cell at the top.")
    $lines.Add("::   3. Press any key here to start the 5-second countdown.")
    $lines.Add(":: ========================================================")
    $lines.Add('echo.')
    $lines.Add("echo ========================================================")
    $lines.Add('echo   Auto-Type !KIND! (A-Z order, selected only)')
    $lines.Add("echo   Project: $safeProject (Job $JobNumber)")
    $lines.Add('echo   Total items to type: !PARTS!')
    $lines.Add("echo ========================================================")
    $lines.Add("echo.")
    $lines.Add('echo WARNING: Position your cursor on the first !NOUN! cell NOW.')
    $lines.Add("pause")
    $lines.Add("")
    $lines.Add("echo Starting countdown...")
    $lines.Add("for /l %%i in (5,-1,1) do (")
    $lines.Add("    echo   %%i seconds remaining...")
    $lines.Add("    timeout /t 1 >nul")
    $lines.Add(")")
    $lines.Add('echo GO - typing !NOUN!s...')
    $lines.Add("powershell -NoProfile -Command `"`$wshell = New-Object -ComObject WScript.Shell; Start-Sleep -Milliseconds 300`"")
    $lines.Add('if "!KIND!"=="Quantities" (')
    $lines.Add('    for /l %%i in (1,1,!PARTS!) do call :typeqty %%i')
    $lines.Add(') else (')
    $lines.Add('    for /l %%i in (1,1,!PARTS!) do call :typegrade %%i')
    $lines.Add(')')
    $lines.Add('echo.')
    $lines.Add('echo ========================================================')
    $lines.Add('echo   Auto-Type !KIND! Complete!')
    $lines.Add('echo ========================================================')
    $lines.Add('pause')
    $lines.Add('goto :choose')
    $lines.Add('')
    foreach ($l in (New-ShopRoutineLines @($Keys).Count $false)) { $lines.Add($l) }
    $lines.Add('')
    $lines.Add(':typeqty')
    $lines.Add('echo %GR%[TYPING]%RS% Part !P_%~1_MARK! -^> Qty !P_%~1_QTY!   %DG%!P_%~1_DET!%RS%')
    $lines.Add("powershell -NoProfile -Command `"`$wshell = New-Object -ComObject WScript.Shell; `$wshell.SendKeys('!P_%~1_QTY!'); Start-Sleep -Milliseconds 250; `$wshell.SendKeys('{DOWN}'); Start-Sleep -Milliseconds 200`"")
    $lines.Add('exit /b 0')
    $lines.Add('')
    $lines.Add(':typegrade')
    $lines.Add('echo %GR%[TYPING]%RS% Part !P_%~1_MARK! -^> Grade !P_%~1_GRD!')
    $lines.Add("powershell -NoProfile -Command `"`$wshell = New-Object -ComObject WScript.Shell; `$wshell.SendKeys('!P_%~1_KEYS!'); Start-Sleep -Milliseconds 250; `$wshell.SendKeys('{DOWN}'); Start-Sleep -Milliseconds 200`"")
    $lines.Add('exit /b 0')
    return $lines
}

function New-SortScriptLines ($Keys, $Plates, $ProjectName, $JobNumber, $SelFile) {
    $lines = [System.Collections.Generic.List[string]]@(New-ShopSelectionLines "DXF Plate & Sheet Sorting Utility" $ProjectName $JobNumber $Keys $Plates $SelFile $true)
    $lines.Add('echo.')
    $lines.Add('echo   Working in: !WORK_DIR!')
    $lines.Add('echo.')
    $lines.Add('set "MOVED_COUNT=0"')
    $lines.Add('set "MISSING_COUNT=0"')
    $lines.Add('for /l %%i in (1,1,!PARTS!) do call :moveone %%i')
    $lines.Add('echo.')
    $lines.Add('echo ========================================================')
    $lines.Add('echo   Sorting Complete!')
    $lines.Add('echo   Successfully Moved: !MOVED_COUNT! file(s)')
    $lines.Add('echo   Missing / Not Found: !MISSING_COUNT! file(s)')
    $lines.Add('echo   Left alone (not in this selection): !OTHERS! mark(s)')
    $lines.Add('echo ========================================================')
    $lines.Add('echo.')
    $lines.Add('pause')
    foreach ($l in (New-ShopRoutineLines @($Keys).Count $true)) { $lines.Add($l) }
    $lines.Add('')
    $lines.Add(':moveone')
    $lines.Add('set "M=!P_%~1_MARK!"')
    $lines.Add('set "T=!P_%~1_THK!"')
    $lines.Add('if not exist "!T!\" mkdir "!T!" >nul 2>&1')
    $lines.Add('if exist "!M!.dxf" (')
    $lines.Add('    move /y "!M!.dxf" "!T!\" >nul 2>&1')
    $lines.Add('    echo %GR%[SUCCESS]%RS% !M!.dxf -^> !T!')
    $lines.Add('    set /a MOVED_COUNT+=1')
    $lines.Add(') else (')
    $lines.Add('    echo %YE%[NOT FOUND]%RS% !M!.dxf')
    $lines.Add('    set /a MISSING_COUNT+=1')
    $lines.Add(')')
    $lines.Add('exit /b 0')
    return $lines
}

# $PlateRows: Mark, Size, Grade, TL, Seq, Qty (one per plate line, TL = the transmittal it is placed under)
function Write-ShopScripts ($PlateRows, $ProjectName, $JobNumber, $Label) {
    if (@($PlateRows).Count -eq 0) { return $null }

    $keyGroups = @($PlateRows | Group-Object { "$($_.TL)|$($_.Seq)" } |
        Sort-Object { [double]('0' + ($_.Group[0].TL -replace '\D', '')) }, { $_.Group[0].TL }, { $_.Group[0].Seq })
    $keys = [System.Collections.Generic.List[PSCustomObject]]::new()
    $keyIndex = @{}
    $i = 0
    foreach ($g in $keyGroups) {
        $i++
        $first = $g.Group[0]
        $qty = [int](($g.Group | Measure-Object -Property Qty -Sum).Sum)
        $parts = @($g.Group | Select-Object -ExpandProperty Mark -Unique).Count
        $text = "{0,-9} seq {1,-6} {2,4} plate mark(s)   qty {3}" -f $first.TL, $first.Seq, $parts, $qty
        $keys.Add([PSCustomObject]@{ Index = $i; TL = $first.TL; Seq = $first.Seq; Parts = $parts; Qty = $qty; Text = $text })
        $keyIndex[$g.Name] = $i
    }

    $plates = [System.Collections.Generic.List[PSCustomObject]]::new()
    foreach ($g in ($PlateRows | Group-Object Mark | Sort-Object Name)) {
        $first = $g.Group[0]
        $grades = @($g.Group | ForEach-Object { "$($_.Grade)".Trim() } | Sort-Object -Unique)
        $sizes = @($g.Group | ForEach-Object { "$($_.Size)".Trim() } | Sort-Object -Unique)
        if ($grades.Count -gt 1 -or $sizes.Count -gt 1) {
            Write-Log "WARNING: plate $($first.Mark) has different sizes/grades in different transmittals ($($sizes -join ' / ') ; $($grades -join ' / ')); the first one is used for thickness and grade." "Yellow"
        }
        $dets = @($g.Group | Group-Object { "$($_.TL)|$($_.Seq)" } | ForEach-Object {
            [PSCustomObject]@{ KeyIndex = $keyIndex[$_.Name]; Qty = [int](($_.Group | Measure-Object -Property Qty -Sum).Sum) }
        } | Sort-Object KeyIndex)
        $plates.Add([PSCustomObject]@{ Mark = $first.Mark; Folder = (Format-ThicknessFolder (Get-DecimalThickness $first.Size)); Grade = $first.Grade; Dets = $dets })
    }

    Write-Host ""
    Write-Host "Plates per transmittal + sequence (the shop scripts ask which of these you are nesting):"
    foreach ($k in $keys) { Write-Host ("  [{0}] {1}" -f $k.Index, $k.Text) }

    $sortName  = "Sort-PlatesByThickness - $Label.bat"
    $typeName  = "Type-Plates - $Label.bat"
    $selFile   = "Shop-Selection - $Label.txt"
    Save-BatFile $sortName (New-SortScriptLines $keys $plates $ProjectName $JobNumber $selFile)
    Save-BatFile $typeName (New-TypeMacroLines $keys $plates $ProjectName $JobNumber $selFile)

    return [PSCustomObject]@{ Label = $Label; Sort = $sortName; Type = $typeName; Keys = $keys.Count }
}

function ConvertFrom-SoundwallCsv ($CsvPath, $AnchorsPerPost) {
    $rows = @(Import-Csv -Path $CsvPath)
    $items = [System.Collections.Generic.List[PSCustomObject]]::new()
    $labor = [System.Collections.Generic.List[PSCustomObject]]::new()
    $drawings = @{}
    $sourceFile = [System.IO.Path]::GetFileName($CsvPath)

    $drawingColumn = $null
    if ($rows.Count -gt 0) {
        $colNames = $rows[0].PSObject.Properties.Name
        $drawingColumn = $colNames | Where-Object { $_ -match '^(Drawing|Dwg( No)?)$' } | Select-Object -First 1
    }

    foreach ($row in $rows) {
        $postId = $row.'Post ID'
        if (-not $postId) { continue }
        $assm = $postId.Trim()

        if ($drawingColumn -and $row.$drawingColumn) {
            $drawings[$assm] = $row.$drawingColumn.Trim()
        }

        # POST (Profile)
        $postSize = $row.'Post Size'
        $postType = $row.'Post Type'
        $postLength = $row.'Post Length'
        if ($postSize -and $postType) {
            $items.Add([PSCustomObject]@{
                Assembly    = $assm
                MainMark    = $assm
                PartMark    = $postType.Trim()
                RawPartMark = $postType.Trim()
                Qty         = 1
                Shape       = Get-ShapePrefix $postSize
                Size        = $postSize
                Grade       = ""
                Length      = $postLength
                Finish      = ""
                Description = "Soundwall Post"
                Weight      = Get-WShapeUnitWeight $postSize $postLength
                Category    = "Profile"
                SourceFile  = $sourceFile
            })
        }

        # BASE PLATE
        $bpType = $row.'Base Plate Type'
        if ($bpType) {
            $items.Add([PSCustomObject]@{
                Assembly    = $assm
                MainMark    = $assm
                PartMark    = $bpType.Trim()
                RawPartMark = $bpType.Trim()
                Qty         = 1
                Shape       = "BPL"
                Size        = "-"
                Grade       = ""
                Length      = "-"
                Finish      = ""
                Description = "Base Plate"
                Weight      = 0.0
                Category    = "Plate"
                SourceFile  = $sourceFile
            })
        }

        # ANCHOR RODS
        $arType = $row.'Anchor Rod Type'
        if ($arType) {
            $items.Add([PSCustomObject]@{
                Assembly    = $assm
                MainMark    = $assm
                PartMark    = $arType.Trim()
                RawPartMark = $arType.Trim()
                Qty         = $AnchorsPerPost
                Shape       = "AB"
                Size        = "-"
                Grade       = ""
                Length      = "-"
                Finish      = ""
                Description = "Anchor Rod"
                Weight      = 0.0
                Category    = "Hardware"
                SourceFile  = $sourceFile
            })
        }

        # FLAT BARS
        foreach ($side in @('Left', 'Right')) {
            $sizeProp = "Flat Bar $side Size"
            $lenProp  = "Flat Bar $side Length"
            $sizeField = $row.$sizeProp
            $lenField  = $row.$lenProp
            if ($sizeField) {
                $parsed = Get-QtyAndSize $sizeField
                $mark = Get-OrCreatePartMark "FB" "$($parsed.Size)|$lenField"
                $items.Add([PSCustomObject]@{
                    Assembly    = $assm
                    MainMark    = $assm
                    PartMark    = $mark
                    RawPartMark = $mark
                    Qty         = $parsed.Qty
                    Shape       = "PL"
                    Size        = $parsed.Size
                    Grade       = ""
                    Length      = $lenField
                    Finish      = ""
                    Description = "Flat Bar ($side)"
                    Weight      = Get-FlatPlateUnitWeight $parsed.Size $lenField
                    Category    = "Plate"
                    SourceFile  = $sourceFile
                })
            }
        }

        # SEAT PLATES
        foreach ($side in @('Left', 'Right')) {
            $sizeProp   = "Seat Plate $side Size"
            $heightProp = "Seat Plate $side Height"
            $sizeField   = $row.$sizeProp
            $heightField = $row.$heightProp
            if ($sizeField) {
                $mark = Get-OrCreatePartMark "SPL" "$sizeField|$heightField"
                $items.Add([PSCustomObject]@{
                    Assembly    = $assm
                    MainMark    = $assm
                    PartMark    = $mark
                    RawPartMark = $mark
                    Qty         = 1
                    Shape       = "PL"
                    Size        = $sizeField
                    Grade       = ""
                    Length      = $heightField
                    Finish      = ""
                    Description = "Seat Plate ($side) @ Elev $heightField"
                    Weight      = Get-FlatPlateUnitWeight $sizeField $heightField
                    Category    = "Plate"
                    SourceFile  = $sourceFile
                })
            }
        }
    }

    return [PSCustomObject]@{
        MasterData       = $items
        LaborData        = $labor
        AssemblyDrawings = $drawings
    }
}

function Write-GeneratedKssFile ($MasterData, $LaborData, $AssemblyDrawings, $ProjectName, $JobNumber, $SourceCsv, $TL = "") {
    $laborMap = @{}
    foreach ($l in $LaborData) {
        $key = "$($l.Assembly)|$($l.PartMark)"
        if (-not $laborMap.ContainsKey($key)) { $laborMap[$key] = [System.Collections.Generic.List[object]]::new() }
        $laborMap[$key].Add($l)
    }

    $lines = [System.Collections.Generic.List[string]]::new()
    $lines.Add("* Generated from $([System.IO.Path]::GetFileName($SourceCsv)) on $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')")
    $lines.Add("H,$JobNumber,$ProjectName")

    $grouped = $MasterData | Group-Object Assembly
    foreach ($g in $grouped) {
        $mainAssemblyQty = ($g.Group | Where-Object { $_.PartMark -eq $_.Assembly -or $_.RawPartMark -eq $_.Assembly } | Measure-Object -Property Qty -Sum).Sum
        if (-not $mainAssemblyQty) { $mainAssemblyQty = ($g.Group | Measure-Object -Property Qty -Sum).Sum }
        if (-not $mainAssemblyQty) { $mainAssemblyQty = 1 }
        $prefixDigits = if ($g.Name -match '^(\d+)') { $Matches[1] } else { $g.Name }
        $prefix = if ($prefixDigits.Length -gt 4) { $prefixDigits.Substring(0, 4) } else { $prefixDigits }

        foreach ($item in $g.Group) {
            $safeDesc = ($item.Description -replace ',', ';')
            $fields = @(
                "D", $item.Assembly, "0", $item.MainMark, $item.RawPartMark, $item.Qty,
                $item.Shape, $item.Size, $item.Grade, $item.Length, $item.Finish,
                $safeDesc, "", $item.Weight
            )
            $lines.Add(($fields -join ','))

            $laborKey = "$($item.Assembly)|$($item.PartMark)"
            if ($laborMap.ContainsKey($laborKey)) {
                foreach ($l in $laborMap[$laborKey]) {
                    $lFields = @("L", $l.LaborType, $l.Qty, $l.Size1, $l.Size2, $l.Notes)
                    $lines.Add(($lFields -join ','))
                }
            }
        }

        $lines.Add("S,$prefix,$mainAssemblyQty")
        if ($AssemblyDrawings.ContainsKey($g.Name)) {
            $lines.Add("A,$($AssemblyDrawings[$g.Name])")
        }
        $lines.Add("*")
    }

    $safeProjectName = $ProjectName -replace '[\\/:*?"<>|]', '_'
    $tlPart = if ($TL) { " - $TL" } else { "" }
    $outPath = Join-Path (Get-Location) "$safeProjectName - Job $JobNumber$tlPart (Generated).kss"
    [System.IO.File]::WriteAllLines($outPath, $lines, [System.Text.Encoding]::ASCII)

    try {
        Test-KissAssemblyIntegrity -Path $outPath
        Write-Log "Validated generated KISS export: $outPath" "Green"
    }
    catch {
        Write-Log "Generated KISS export failed validation and was removed: $($_.Exception.Message)" "Red"
        Remove-Item -LiteralPath $outPath -ErrorAction SilentlyContinue
        throw
    }

    return $outPath
}

function Write-FilteredAssemblyKssFile ($MasterData, $AssemblyDrawings, $ProjectName, $JobNumber, $SourceFiles, $TLs, $SelectedAssemblies = $null) {
    $assemblies = if ($null -ne $SelectedAssemblies) { @($SelectedAssemblies | Select-Object -Unique) } else { @($MasterData | ForEach-Object { $_.Assembly } | Select-Object -Unique) }
    if ($assemblies.Count -eq 0) { return $null }

    $grouped = @($MasterData | Where-Object { $_.Assembly -in $assemblies } | Group-Object Assembly | Sort-Object Name)
    if ($grouped.Count -eq 0) { return $null }

    $headerLine = "H,$JobNumber,$ProjectName"
    foreach ($file in @($SourceFiles)) {
        $content = Get-Content -LiteralPath $file.FullName -ErrorAction SilentlyContinue
        foreach ($line in $content) {
            if ($line -and $line.Trim().StartsWith("H,")) {
                $headerLine = $line.Trim()
                break
            }
        }
        if ($headerLine -and $headerLine -ne "H,$JobNumber,$ProjectName") { break }
    }

    $lines = [System.Collections.Generic.List[string]]::new()
    $lines.Add("KISS,1.1,Tekla Structures")
    $lines.Add($headerLine)

    foreach ($g in $grouped) {
        $assmName = $g.Name
        $sourceGroups = @($g.Group | Group-Object SourceFile)
        $canonicalGroup = @($g.Group)
        if ($sourceGroups.Count -gt 1) {
            $sourceOrder = @{}
            for ($i = 0; $i -lt @($SourceFiles).Count; $i++) {
                $sourceOrder[(@($SourceFiles)[$i]).Name] = $i
            }
            $canonicalSource = $sourceGroups | Sort-Object {
                if ($sourceOrder.ContainsKey($_.Name)) { $sourceOrder[$_.Name] } else { 9999 }
            } | Select-Object -First 1
            $canonicalGroup = @($canonicalSource.Group)
        }

        $uniqueItems = @(
            $canonicalGroup |
            Group-Object -Property {
                "$($_.Assembly)|$($_.PartMark)|$($_.Shape)|$($_.Size)|$($_.Grade)|$($_.Length)|$($_.Finish)|$($_.Description)|$($_.MainMark)"
            } |
            ForEach-Object {
                $first = $_.Group[0]
                $totalQty = ($_.Group | Measure-Object -Property Qty -Sum).Sum
                [PSCustomObject]@{
                    Assembly    = $first.Assembly
                    MainMark    = $first.MainMark
                    PartMark    = $first.PartMark
                    RawPartMark = $first.RawPartMark
                    Qty         = $totalQty
                    Shape       = $first.Shape
                    Size        = $first.Size
                    Grade       = $first.Grade
                    Length      = $first.Length
                    Finish      = $first.Finish
                    Description = $first.Description
                    Weight      = $first.Weight
                    Rev         = $first.Rev
                    Tail        = $first.Tail
                    TL          = $first.TL
                }
            } |
            Sort-Object PartMark
        )

        foreach ($item in $uniqueItems) {
            $safeDesc = ($item.Description -replace ',', ';')
            if (-not $TransmittalInFinish) {
                # Finish (field 10) is untouched; the TL goes in the cost code slot (field 13); revision and fields 12+ pass through.
                $rev  = if ($item.Rev) { $item.Rev } else { "0" }
                $tail = if ($null -ne $item.Tail -and @($item.Tail).Count -ge 2) { @($item.Tail) } else { @("", "", $item.Weight) }
                if ($item.TL) { $tail[1] = $item.TL }
                $fields = @(
                    "D", $item.Assembly, $rev, $item.MainMark, $item.RawPartMark, $item.Qty,
                    $item.Shape, $item.Size, $item.Grade, $item.Length, $item.Finish,
                    $safeDesc
                ) + $tail
            }
            else {
                $fields = @(
                    "D", $item.Assembly, "0", $item.MainMark, $item.RawPartMark, $item.Qty,
                    $item.Shape, $item.Size, $item.Grade, $item.Length, $item.Finish,
                    $safeDesc, "", $item.Weight
                )
            }
            $lines.Add(($fields -join ','))
        }

        $prefixDigits = if ($assmName -match '^(\d+)') { $Matches[1] } else { $assmName }
        $prefix = if ($prefixDigits.Length -gt 4) { $prefixDigits.Substring(0, 4) } else { $prefixDigits }
        $assemblyQty = ($uniqueItems | Where-Object { $_.PartMark -eq $_.Assembly -or $_.RawPartMark -eq $_.Assembly } | Measure-Object -Property Qty -Sum).Sum
        if (-not $assemblyQty) { $assemblyQty = ($uniqueItems | Measure-Object -Property Qty -Sum).Sum }
        if (-not $assemblyQty) { $assemblyQty = 1 }
        $lines.Add("S,$prefix,$assemblyQty")

        if ($AssemblyDrawings.ContainsKey($assmName) -and $AssemblyDrawings[$assmName]) {
            $lines.Add("A,$($AssemblyDrawings[$assmName])")
        }
        $lines.Add("*")
    }

    $safeProjectName = $ProjectName -replace '[\\/:*?"<>|]', '_'
    $tlNamePart = ""
    if (@($TLs).Count -gt 0) {
        $tlNamePart = " - " + (@($TLs) -join "_")
        if (($safeProjectName.Length + $jobNumber.Length + $tlNamePart.Length + 35) -gt 220) {
            $tlNamePart = " - $(@($TLs)[0])-$(@($TLs)[-1])"
        }
    }
    $outPath = Join-Path (Get-Location) "$safeProjectName - Job $JobNumber$tlNamePart - Filtered Assemblies.kss"
    [System.IO.File]::WriteAllLines($outPath, $lines, [System.Text.Encoding]::ASCII)

    try {
        Test-KissAssemblyIntegrity -Path $outPath
        Write-Log "Validated filtered KISS export: $outPath" "Green"
    }
    catch {
        Write-Log "Filtered KISS export failed validation and was removed: $($_.Exception.Message)" "Red"
        Remove-Item -LiteralPath $outPath -ErrorAction SilentlyContinue
        throw
    }

    return $outPath
}


# =========================================================================
# UPDATE A JOB THAT WAS ALREADY BUILT
# Reads the previous BOM workbook (and the small "last build" record saved next to it), compares it with what this run
# produces from the .kss files and the Required Assm workbook, shows what is new / changed / removed, and keeps or
# replaces the values that were edited by hand in the old workbook. Everything downstream (folder labels, work orders,
# QPR, Exceptions, Statistics, shop scripts) is then rebuilt by the normal run from the merged values.
# =========================================================================

# Text used to compare two cell values: trimmed, one space between words, no case, numbers written the same way.
function ConvertTo-CmpText ($v) {
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    if ($null -eq $v) { return "" }
    if ($v -is [double] -or $v -is [decimal] -or $v -is [int] -or $v -is [long]) { return ([double]$v).ToString("0.######", $inv) }
    $t = (("$v").Trim()) -replace '\s+', ' '
    $d = 0.0
    if ($t -and [double]::TryParse($t, [System.Globalization.NumberStyles]::Float, $inv, [ref]$d)) { return $d.ToString("0.######", $inv) }
    return $t.ToLowerInvariant()
}

# A cell's value as plain text (numbers written the same way on every PC; a date number is NOT converted).
function Get-CellText ($v) {
    if ($null -eq $v) { return "" }
    if ($v -is [double]) { return $v.ToString("0.######", [System.Globalization.CultureInfo]::InvariantCulture) }
    return ("$v").Trim()
}

# Which of the three states an editable value is in, given the value in the OLD workbook ($Old), the value the inputs
# (Required Assm) give now ($New) and, when the "last build" record exists, the value the inputs gave then ($Seed).
#   Same      nothing to decide
#   TakeNew   the inputs changed and nobody edited the old workbook here -> use the new value
#   KeepOld   somebody edited the old workbook and the inputs did not change -> keep the edit
#   Conflict  both changed, or there is no record to tell which one changed -> ask
function Get-EditState {
    param($Old, $New, $Seed, [bool]$HasSeed)
    $o = ConvertTo-CmpText $Old; $n = ConvertTo-CmpText $New
    if ($o -eq $n) { return 'Same' }
    if ($HasSeed) {
        $s = ConvertTo-CmpText $Seed
        if ($o -eq $s) { return 'TakeNew' }
        if ($n -eq $s) { return 'KeepOld' }
        return 'Conflict'
    }
    if ($o -eq '') { return 'TakeNew' }      # the old workbook had nothing there, so there is no edit to lose
    return 'Conflict'
}

# Saved as a hidden file with its own extension, so it is never mistaken for the KISS (.kss) file.
function Get-KissStatePath ([string]$WorkbookPath) { return [System.IO.Path]::ChangeExtension($WorkbookPath, '.kiss-state') }

# The "last build" record saved next to every workbook: which .kss files were used and what the inputs said then.
function Read-KissState ([string]$WorkbookPath) {
    $p = Get-KissStatePath $WorkbookPath
    if (-not (Test-Path -LiteralPath $p -ErrorAction SilentlyContinue)) {
        $p = [System.IO.Path]::ChangeExtension($WorkbookPath, '.kiss.json')      # the first version of the record used this name
        if (-not (Test-Path -LiteralPath $p)) { return $null }
    }
    try { $j = [System.IO.File]::ReadAllText($p) | ConvertFrom-Json } catch { return $null }
    if (-not $j -or -not $j.Version) { return $null }
    $seq = @{}; $exc = @{}; $set = @{}; $sched = @{}; $files = @{}
    foreach ($s in @($j.Seq)) { if ($s) { $seq[[string]$s.K] = @{ Due = [string]$s.Due; Paint = [string]$s.Paint; Expl = [string]$s.Expl } } }
    foreach ($s in @($j.Exc)) { if ($s) { $exc[[string]$s.K] = @{ Due = [string]$s.Due; Paint = [string]$s.Paint; Expl = [string]$s.Expl } } }
    foreach ($s in @($j.Settings)) { if ($s) { $set[[string]$s.K] = [string]$s.V } }
    foreach ($s in @($j.Sched)) { if ($s) { $sched[[string]$s.K] = [string]$s.V } }
    foreach ($s in @($j.Files)) { if ($s) { $files[[string]$s.N] = [string]$s.H } }
    return [PSCustomObject]@{
        Built = [string]$j.Built; Merge = $j.MergeDuplicates; Qpr = [bool]$j.Qpr; QprBy = [string]$j.QprBy
        Seq = $seq; Exc = $exc; Settings = $set; Sched = $sched; Files = $files
    }
}

# Writes the record next to the workbook. $Fresh = what the inputs said this run (before any value from an old workbook was kept).
function Save-KissState {
    param([string]$WorkbookPath, $Fresh, $KssFiles, [bool]$Merge, [bool]$Qpr, [string]$QprBy)
    $files = @(foreach ($f in @($KssFiles)) {
        $h = ""
        try { $h = (Get-FileHash -LiteralPath $f.FullName -Algorithm SHA256).Hash } catch { }
        @{ N = "$($f.Name)"; H = $h }
    })
    $state = [ordered]@{
        Version = 1
        Built = (Get-Date).ToString('s')
        Workbook = [System.IO.Path]::GetFileName($WorkbookPath)
        MergeDuplicates = $Merge
        Qpr = $Qpr
        QprBy = $QprBy
        Files = $files
        Settings = @(foreach ($k in $Fresh.Settings.Keys) { @{ K = $k; V = "$($Fresh.Settings[$k])" } })
        Seq = @(foreach ($k in $Fresh.Seq.Keys) { @{ K = $k; Due = $Fresh.Seq[$k].Due; Paint = $Fresh.Seq[$k].Paint; Expl = $Fresh.Seq[$k].Expl } })
        Exc = @(foreach ($k in $Fresh.Exc.Keys) { @{ K = $k; Due = $Fresh.Exc[$k].Due; Paint = $Fresh.Exc[$k].Paint; Expl = $Fresh.Exc[$k].Expl } })
        Sched = @(foreach ($k in $Fresh.Sched.Keys) { @{ K = $k; V = "$($Fresh.Sched[$k])" } })
    }
    $json = $state | ConvertTo-Json -Depth 5
    $statePath = Get-KissStatePath $WorkbookPath
    if (Test-Path -LiteralPath $statePath) { (Get-Item -LiteralPath $statePath -Force).Attributes = 'Normal' }
    [System.IO.File]::WriteAllText($statePath, $json, (New-Object System.Text.UTF8Encoding($false)))
    try { (Get-Item -LiteralPath $statePath -Force).Attributes = 'Hidden' } catch { }
    $legacy = [System.IO.Path]::ChangeExtension($WorkbookPath, '.kiss.json')
    if (Test-Path -LiteralPath $legacy) { Remove-Item -LiteralPath $legacy -Force -ErrorAction SilentlyContinue }
}

# What the inputs say right now for every value that can be edited by hand in the workbook.
function Get-FreshSeeds {
    param($SettingsList, $SequenceRows, $ExceptionRows)
    $seq = [ordered]@{}; $exc = [ordered]@{}; $set = [ordered]@{}; $sched = [ordered]@{}
    foreach ($s in @($SettingsList)) { $set[$s[0]] = Get-CellText $s[2] }
    foreach ($r in @($SequenceRows)) {
        $seq["$($r.TL)|$($r.Sequence)"] = @{ Due = "$($r.DueDate)"; Paint = "$($r.Paint)"; Expl = "$($r.Explanation)" }
        $sched["$($r.TL) / $($r.Sequence)"] = "$($r.DueDate)"
    }
    foreach ($e in @($ExceptionRows)) { $exc["$($e.Assembly)"] = @{ Due = "$($e.DueDate)"; Paint = "$($e.Paint)"; Expl = "$($e.Explanation)" } }
    return @{ Settings = $set; Seq = $seq; Exc = $exc; Sched = $sched }
}

function Get-SheetValues ($Sheet) {
    try { $last = $Sheet.Cells.SpecialCells(11) } catch { return $null }
    $v = $Sheet.Range($Sheet.Cells.Item(1, 1), $last).Value2
    if ($v -is [System.Array] -and $v.Rank -eq 2) { return $v }
    return $null
}

function Get-HeaderColumns ($Vals) {
    $map = @{}
    $r0 = $Vals.GetLowerBound(0)
    for ($c = $Vals.GetLowerBound(1); $c -le $Vals.GetUpperBound(1); $c++) {
        $h = ("$($Vals[$r0, $c])").Trim().ToLowerInvariant()
        if ($h -and -not $map.ContainsKey($h)) { $map[$h] = $c }
    }
    return $map
}

# Opens the previous BOM workbook read-only in an Excel of its own and returns what the update needs from it:
# the part rows of the Master BOM, the values typed on Settings / Sequence Notes / Assembly Exceptions / the Statistics schedule.
function Read-PreviousBom {
    param([string]$Path, $SettingNames)

    $res = [PSCustomObject]@{
        Path = $Path; Built = (Get-Item -LiteralPath $Path).LastWriteTime
        Settings = @{}; SeqNotes = @{}; Exceptions = @{}; Schedule = @{}
        Bom = [System.Collections.Generic.List[object]]::new(); SourceFiles = @(); Sheets = @()
    }
    $xl = $null; $wb = $null
    try {
        $xl = New-Object -ComObject Excel.Application
        $xl.Visible = $false
        $xl.DisplayAlerts = $false
        $wb = Open-WorkbookReady -Excel $xl -Path $Path
        $res.Sheets = @(foreach ($ws in $wb.Worksheets) { $ws.Name })

        foreach ($n in @($SettingNames)) {
            try { $res.Settings[$n] = $wb.Names.Item($n).RefersToRange.Value2 } catch { }
        }

        if ($res.Sheets -contains 'Master BOM') {
            $v = Get-SheetValues $wb.Worksheets.Item('Master BOM')
            if ($v) {
                $h = Get-HeaderColumns $v
                $cA = $h['assembly']; $cP = $h['partmark']
                if ($cA -and $cP) {
                    $get = { param($r, $name) if ($h.ContainsKey($name)) { Get-CellText ($v[$r, $h[$name]]) } else { "" } }
                    $src = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                    for ($r = $v.GetLowerBound(0) + 1; $r -le $v.GetUpperBound(0); $r++) {
                        $asm = Get-CellText ($v[$r, $cA])
                        if (-not $asm) { continue }          # blank row or the totals row
                        $q = 0.0
                        [void][double]::TryParse((& $get $r 'qty'), [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$q)
                        $tl = & $get $r 'transmittal'; if (-not $tl) { $tl = & $get $r 'tl #' }
                        $res.Bom.Add([PSCustomObject]@{
                            Asm = $asm; Part = (Get-CellText ($v[$r, $cP])); Qty = $q
                            Shape = (& $get $r 'shape'); Size = (& $get $r 'size'); Len = (& $get $r 'length'); Grade = (& $get $r 'grade')
                            Tl = $tl; Seq = (& $get $r 'sequence'); Status = (& $get $r 'status')
                        })
                        $s = & $get $r 'sourcefile'
                        if ($s) { [void]$src.Add($s) }
                    }
                    $res.SourceFiles = @($src)
                }
            }
        }

        if ($res.Sheets -contains 'Sequence Notes') {
            $v = Get-SheetValues $wb.Worksheets.Item('Sequence Notes')
            if ($v) {
                $h = Get-HeaderColumns $v
                if ($h['transmittal'] -and $h['sequence']) {
                    for ($r = $v.GetLowerBound(0) + 1; $r -le $v.GetUpperBound(0); $r++) {
                        $tl = Get-CellText ($v[$r, $h['transmittal']]); $sq = Get-CellText ($v[$r, $h['sequence']])
                        if (-not $tl -or -not $sq) { continue }
                        $res.SeqNotes["$tl|$sq"] = @{
                            Due = $(if ($h['due date']) { ConvertTo-DueText ($v[$r, $h['due date']]) } else { "" })
                            Paint = $(if ($h['paint / notes']) { Get-CellText ($v[$r, $h['paint / notes']]) } else { "" })
                            Expl = $(if ($h['explanation']) { Get-CellText ($v[$r, $h['explanation']]) } else { "" })
                        }
                    }
                }
            }
        }

        if ($res.Sheets -contains 'Assembly Exceptions') {
            $v = Get-SheetValues $wb.Worksheets.Item('Assembly Exceptions')
            if ($v) {
                $h = Get-HeaderColumns $v
                if ($h['assembly']) {
                    for ($r = $v.GetLowerBound(0) + 1; $r -le $v.GetUpperBound(0); $r++) {
                        $asm = (Get-CellText ($v[$r, $h['assembly']])) -replace '\D', ''
                        if ($asm.Length -lt 4) { continue }
                        $res.Exceptions[$asm] = @{
                            Due = $(if ($h['override due date']) { ConvertTo-DueText ($v[$r, $h['override due date']]) } else { "" })
                            Paint = $(if ($h['override paint / notes']) { Get-CellText ($v[$r, $h['override paint / notes']]) } else { "" })
                            Expl = $(if ($h['override explanation']) { Get-CellText ($v[$r, $h['override explanation']]) } else { "" })
                        }
                    }
                }
            }
        }

        if ($res.Sheets -contains 'Statistics') {
            $v = Get-SheetValues $wb.Worksheets.Item('Statistics')
            if ($v -and $v.GetUpperBound(1) -ge 16) {
                for ($r = $v.GetLowerBound(0); $r -le $v.GetUpperBound(0); $r++) {
                    $label = (Get-CellText ($v[$r, 15]))
                    if ($label -match '^(TLR?\d+)\s*/\s*(\d{4})$') { $res.Schedule["$($Matches[1]) / $($Matches[2])"] = ConvertTo-DueText ($v[$r, 16]) }
                }
            }
        }
    }
    finally {
        if ($wb) { try { $wb.Close($false) } catch { } }
        if ($xl) {
            try { $xl.Quit() } catch { }
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
        }
    }
    return $res
}

# One row per part of the new Master BOM, in the same shape Read-PreviousBom gives for the old one.
function Get-NewBomRows {
    param($MasterData, $AsmByKey, $TlNames)
    foreach ($item in @($MasterData)) {
        $a = $AsmByKey["$($item.TL)|$($item.Assembly)"]
        $tl = if ($a -and $TlNames.ContainsKey($a.TlNumber)) { $TlNames[$a.TlNumber] } elseif ($a) { "TL$($a.TlNumber)" } else { "$($item.TL)" }
        $seq = if ($a) { $a.Sequence } else { "$($item.Assembly)".Substring(0, [Math]::Min(4, "$($item.Assembly)".Length)) }
        [PSCustomObject]@{
            Asm = "$($item.Assembly)".Trim(); Part = "$($item.PartMark)"; Qty = [double]$item.Qty
            Shape = "$($item.Shape)"; Size = "$($item.Size)"; Len = "$($item.Length)"; Grade = "$($item.Grade)"
            Tl = $tl; Seq = "$seq"; Status = ""
        }
    }
}

# Compares the old Master BOM rows with the new ones, assembly by assembly.
# $StillRequired = assemblies the Required Assm workbook still lists (an old assembly missing from the new data but still listed
# there means its .kss was not selected, not that it was dropped).
function Get-BomChanges {
    param($OldRows, $NewRows, $StillRequired)

    $group = {
        param($rows)
        $d = [ordered]@{}
        foreach ($r in $rows) {
            $k = "$($r.Asm)".Trim()
            if (-not $d.Contains($k)) { $d[$k] = @{ Tl = "$($r.Tl)"; Seq = "$($r.Seq)"; Parts = [ordered]@{} } }
            $pk = ConvertTo-CmpText $r.Part
            $p = $d[$k].Parts
            if (-not $p.Contains($pk)) { $p[$pk] = @{ Name = "$($r.Part)"; Qty = 0.0; Spec = (@($r.Shape, $r.Size, $r.Len, $r.Grade | ForEach-Object { ConvertTo-CmpText $_ }) -join '|'); Show = "$($r.Shape) $($r.Size) x $($r.Len) $($r.Grade)".Trim() } }
            $p[$pk].Qty += [double]$r.Qty
        }
        return $d
    }
    $old = & $group @($OldRows)
    $new = & $group @($NewRows)

    $added = [System.Collections.Generic.List[object]]::new()
    $removed = [System.Collections.Generic.List[object]]::new()
    $moved = [System.Collections.Generic.List[object]]::new()
    $changed = [System.Collections.Generic.List[object]]::new()
    $changedParts = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $unchanged = 0
    $fmt = { param($q) ([double]$q).ToString("0.##", [System.Globalization.CultureInfo]::InvariantCulture) }

    foreach ($k in $new.Keys) {
        $n = $new[$k]
        if (-not $old.Contains($k)) { $added.Add([PSCustomObject]@{ Asm = $k; Tl = $n.Tl; Seq = $n.Seq; Parts = $n.Parts.Count }); continue }
        $o = $old[$k]
        $isMoved = (ConvertTo-CmpText $o.Tl) -ne (ConvertTo-CmpText $n.Tl)
        if ($isMoved) { $moved.Add([PSCustomObject]@{ Asm = $k; FromTl = $o.Tl; FromSeq = $o.Seq; Tl = $n.Tl; Seq = $n.Seq }) }
        $details = [System.Collections.Generic.List[string]]::new()
        foreach ($pk in $n.Parts.Keys) {
            $np = $n.Parts[$pk]
            if (-not $o.Parts.Contains($pk)) { $details.Add("part $($np.Name) added (qty $(& $fmt $np.Qty), $($np.Show))"); continue }
            $op = $o.Parts[$pk]
            $bits = @()
            if ([Math]::Abs($op.Qty - $np.Qty) -gt 0.0001) { $bits += "qty $(& $fmt $op.Qty) -> $(& $fmt $np.Qty)" }
            if ($op.Spec -ne $np.Spec) { $bits += "$($op.Show) -> $($np.Show)" }
            if ($bits.Count -gt 0) { $details.Add("part $($np.Name): $($bits -join '; ')"); [void]$changedParts.Add("$k|$($np.Name)") }
        }
        foreach ($pk in $o.Parts.Keys) { if (-not $n.Parts.Contains($pk)) { $details.Add("part $($o.Parts[$pk].Name) removed (was qty $(& $fmt $o.Parts[$pk].Qty))") } }
        if ($details.Count -gt 0) { $changed.Add([PSCustomObject]@{ Asm = $k; Tl = $n.Tl; Seq = $n.Seq; Details = @($details) }) }
        elseif (-not $isMoved) { $unchanged++ }
    }
    foreach ($k in $old.Keys) {
        if ($new.Contains($k)) { continue }
        $o = $old[$k]
        $why = if ($StillRequired -and $StillRequired.Contains($k)) { 'NoData' } else { 'Dropped' }
        $removed.Add([PSCustomObject]@{ Asm = $k; Tl = $o.Tl; Seq = $o.Seq; Why = $why })
    }

    # Folders (one per TL + sequence) that need new or reprinted paperwork
    $oldFolders = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $newFolders = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($k in $old.Keys) { [void]$oldFolders.Add("$($old[$k].Tl) / $($old[$k].Seq)") }
    foreach ($k in $new.Keys) { [void]$newFolders.Add("$($new[$k].Tl) / $($new[$k].Seq)") }
    $folders = [ordered]@{}
    $mark = {
        param($f, $isNew)
        if (-not $folders.Contains($f)) { $folders[$f] = if ($isNew) { 'NEW' } else { 'CHANGED' } }
    }
    foreach ($a in $added) { $f = "$($a.Tl) / $($a.Seq)"; & $mark $f (-not $oldFolders.Contains($f)) }
    foreach ($a in $changed) { $f = "$($a.Tl) / $($a.Seq)"; & $mark $f (-not $oldFolders.Contains($f)) }
    foreach ($a in $moved) {
        $f = "$($a.Tl) / $($a.Seq)"; & $mark $f (-not $oldFolders.Contains($f))
        $from = "$($a.FromTl) / $($a.FromSeq)"
        if ($newFolders.Contains($from)) { & $mark $from $false } elseif (-not $folders.Contains($from)) { $folders[$from] = 'GONE' }
    }
    foreach ($a in $removed) {
        $from = "$($a.Tl) / $($a.Seq)"
        if ($newFolders.Contains($from)) { & $mark $from $false } elseif (-not $folders.Contains($from)) { $folders[$from] = 'GONE' }
    }
    $oldTls = @($old.Keys | ForEach-Object { $old[$_].Tl } | Select-Object -Unique)
    $newTls = @($new.Keys | ForEach-Object { $new[$_].Tl } | Select-Object -Unique)

    return [PSCustomObject]@{
        Added = @($added); Removed = @($removed); Moved = @($moved); Changed = @($changed); Unchanged = $unchanged
        ChangedParts = $changedParts; Folders = $folders
        NewTls = @($newTls | Where-Object { $oldTls -notcontains $_ }); GoneTls = @($oldTls | Where-Object { $newTls -notcontains $_ })
        OldAssemblies = $old.Count; NewAssemblies = $new.Count
    }
}

# Every editable value, old vs new, with its state (see Get-EditState). Settings, Sequence Notes, Assembly Exceptions, Statistics schedule.
function Get-EditItems {
    param($Prev, $PrevState, $SettingsList, $SequenceRows, $ExceptionRows, $AsmDigits)

    $items = [System.Collections.Generic.List[object]]::new()
    $hasState = [bool]$PrevState
    $add = {
        param($Group, $Key, $Field, $Label, $Old, $New, $Seed, $HasSeed, $Force)
        $state = Get-EditState -Old $Old -New $New -Seed $Seed -HasSeed $HasSeed
        if ($Force -and $state -ne 'Same') { $state = 'Conflict' }
        $items.Add([PSCustomObject]@{ Group = $Group; Key = $Key; Field = $Field; Label = $Label; Old = $Old; New = $New; State = $state; Use = $(if ($state -eq 'TakeNew') { 'New' } else { 'Old' }) })
    }

    foreach ($s in @($SettingsList)) {
        $n = $s[0]
        if (-not $Prev.Settings.ContainsKey($n)) { continue }
        $seed = if ($hasState -and $PrevState.Settings.ContainsKey($n)) { $PrevState.Settings[$n] } else { $null }
        $hasSeed = $hasState -and $PrevState.Settings.ContainsKey($n)
        # The issue date always moves with the day the update is made, so it is always the user's call
        & $add 'Settings' $n $n $s[1] $Prev.Settings[$n] $s[2] $seed $hasSeed ($n -eq 'Set_IssuedDate')
    }
    foreach ($r in @($SequenceRows)) {
        $key = "$($r.TL)|$($r.Sequence)"
        if (-not $Prev.SeqNotes.ContainsKey($key)) { continue }      # a new folder: nothing to keep
        $o = $Prev.SeqNotes[$key]
        $sd = if ($hasState -and $PrevState.Seq.ContainsKey($key)) { $PrevState.Seq[$key] } else { $null }
        $hs = [bool]$sd
        $where = "$($r.TL) / $($r.Sequence)"
        & $add 'Sequence Notes' $key 'Due' "$where  Due date" $o.Due $r.DueDate $(if ($hs) { $sd.Due } else { $null }) $hs $false
        & $add 'Sequence Notes' $key 'Paint' "$where  Paint / Notes" $o.Paint $r.Paint $(if ($hs) { $sd.Paint } else { $null }) $hs $false
        & $add 'Sequence Notes' $key 'Expl' "$where  Explanation" $o.Expl $r.Explanation $(if ($hs) { $sd.Expl } else { $null }) $hs $false
        $sk = "$($r.TL) / $($r.Sequence)"
        # The Statistics schedule due date is asked about on its own only when it was edited apart from the Sequence Notes one
        if ($Prev.Schedule.ContainsKey($sk) -and (ConvertTo-CmpText $Prev.Schedule[$sk]) -ne (ConvertTo-CmpText $o.Due)) {
            $ss = if ($hasState -and $PrevState.Sched.ContainsKey($sk)) { $PrevState.Sched[$sk] } else { $null }
            & $add 'Statistics schedule' $sk 'Due' "$where  Due date (Statistics schedule)" $Prev.Schedule[$sk] $r.DueDate $ss ($hasState -and $PrevState.Sched.ContainsKey($sk)) $false
        }
    }
    # Exceptions: the new ones plus any ASSM the old workbook gave an override that the Exceptions tab no longer lists (still in this run)
    $freshByAsm = @{}
    foreach ($e in @($ExceptionRows)) { $freshByAsm["$($e.Assembly)"] = $e }
    $keys = [System.Collections.Generic.List[string]]::new()
    foreach ($k in $freshByAsm.Keys) { $keys.Add($k) }
    foreach ($k in $Prev.Exceptions.Keys) { if (-not $freshByAsm.ContainsKey($k) -and $AsmDigits.Contains($k)) { $keys.Add($k) } }
    foreach ($k in ($keys | Sort-Object)) {
        $o = if ($Prev.Exceptions.ContainsKey($k)) { $Prev.Exceptions[$k] } else { @{ Due = ""; Paint = ""; Expl = "" } }
        $e = $freshByAsm[$k]
        $nv = if ($e) { @{ Due = "$($e.DueDate)"; Paint = "$($e.Paint)"; Expl = "$($e.Explanation)" } } else { @{ Due = ""; Paint = ""; Expl = "" } }
        $sd = if ($hasState -and $PrevState.Exc.ContainsKey($k)) { $PrevState.Exc[$k] } elseif ($hasState) { @{ Due = ""; Paint = ""; Expl = "" } } else { $null }
        $hs = [bool]$sd
        & $add 'Assembly Exceptions' $k 'Due' "ASSM $k  Override due date" $o.Due $nv.Due $(if ($hs) { $sd.Due } else { $null }) $hs $false
        & $add 'Assembly Exceptions' $k 'Paint' "ASSM $k  Override paint / notes" $o.Paint $nv.Paint $(if ($hs) { $sd.Paint } else { $null }) $hs $false
        & $add 'Assembly Exceptions' $k 'Expl' "ASSM $k  Override explanation" $o.Expl $nv.Expl $(if ($hs) { $sd.Expl } else { $null }) $hs $false
    }
    return $items
}

# A value as shown to the user (the issue date is stored as a date number)
function Format-EditValue ($Item, $Value) {
    if ($Item.Key -eq 'Set_IssuedDate' -and "$Value" -match '^\d+(\.\d+)?$') { return [DateTime]::FromOADate([double]$Value).ToString('M/d/yy') }
    return (Get-CellText $Value)
}

function Show-UpdateLines ($Lines, [int]$Max = 12, [string]$Color = 'Gray') {
    $n = 0
    foreach ($l in $Lines) {
        if ($n -ge $Max) { Write-Host "      ... and $(@($Lines).Count - $Max) more (all of them are in the report)" -ForegroundColor DarkGray; break }
        Write-Host "      $l" -ForegroundColor $Color
        $n++
    }
}

# Shows what changed, asks about every value that changed on both sides, applies the answers to the rows the run is about to
# write, and saves a plain-text report. Returns Proceed, the Master BOM status text to carry over, the Settings values and
# schedule due dates to keep, the (possibly extended) exception rows, and the rows for the "Update Log" tab.
function Invoke-UpdateReview {
    param($Prev, $PrevState, $NewRows, $StillRequired, $SettingsList, $SequenceRows, $ExceptionRows, $AsmRows, $TlNames,
          $KssFiles, $KssNotes, $MissingAssemblies, [string]$ReportFolder, [string]$JobLabel)

    $log = [System.Collections.Generic.List[object]]::new()        # Change, Folder, Assembly, Detail
    $rep = [System.Collections.Generic.List[string]]::new()
    $say = { param($t) $rep.Add($t) }
    $when = Get-Date

    $ch = Get-BomChanges -OldRows $Prev.Bom -NewRows $NewRows -StillRequired $StillRequired

    Write-Section "What changed since the previous workbook"
    Write-Host "  Previous: $([System.IO.Path]::GetFileName($Prev.Path))  (saved $($Prev.Built.ToString('M/d/yy h:mm tt')))" -ForegroundColor DarkGray
    if (-not $PrevState) { Write-Host "  No 'last build' record next to it (first update of this job): values that differ are shown for you to choose." -ForegroundColor DarkGray }
    & $say "UPDATE REPORT  $JobLabel"
    & $say "Made $($when.ToString('M/d/yyyy h:mm tt'))   Previous workbook: $([System.IO.Path]::GetFileName($Prev.Path))"
    & $say ""

    # --- source files ---
    Write-Host "  KISS files" -ForegroundColor Yellow
    & $say "KISS FILES"
    foreach ($f in @($KssFiles)) {
        $note = if ($KssNotes.ContainsKey($f.Name)) { $KssNotes[$f.Name] } else { '' }
        $line = "{0,-12} {1}" -f $(if ($note) { "[$note]" } else { '' }), $f.Name
        Write-Host "    $line" -ForegroundColor $(if ($note -match 'NEW|CHANGED') { 'Yellow' } else { 'Gray' })
        & $say "  $line"
    }
    $unusedBefore = @($Prev.SourceFiles | Where-Object { $n = $_; -not (@($KssFiles | Where-Object { $_.Name -ieq $n })) })
    foreach ($u in $unusedBefore) {
        Write-Host "    [NOT SELECTED] $u  (used by the previous workbook)" -ForegroundColor Yellow
        & $say "  [NOT SELECTED] $u (used by the previous workbook)"
    }
    & $say ""

    # --- assemblies ---
    Write-Host ""
    Write-Host "  Assemblies: $($ch.OldAssemblies) before, $($ch.NewAssemblies) now" -ForegroundColor Yellow
    & $say "ASSEMBLIES: $($ch.OldAssemblies) before, $($ch.NewAssemblies) now, $($ch.Unchanged) unchanged"
    if ($ch.NewTls.Count -gt 0) { Write-Host "    New transmittal(s): $($ch.NewTls -join ', ')" -ForegroundColor Green; & $say "  New transmittal(s): $($ch.NewTls -join ', ')" }
    if ($ch.GoneTls.Count -gt 0) { Write-Host "    Transmittal(s) no longer in the BOM: $($ch.GoneTls -join ', ')" -ForegroundColor Red; & $say "  Transmittal(s) no longer in the BOM: $($ch.GoneTls -join ', ')" }

    $groupLine = {
        param($title, $color, $count, $lines)
        Write-Host ("    {0,-34}{1}" -f $title, $count) -ForegroundColor $color
        Show-UpdateLines $lines 10 $color
    }
    $addLines = @($ch.Added | ForEach-Object { "$($_.Asm)   $($_.Tl) / $($_.Seq)   $($_.Parts) part(s)" })
    $movLines = @($ch.Moved | ForEach-Object { "$($_.Asm)   $($_.FromTl) / $($_.FromSeq)  ->  $($_.Tl) / $($_.Seq)" })
    $chgLines = @($ch.Changed | ForEach-Object { "$($_.Asm)   $($_.Tl) / $($_.Seq)   $($_.Details.Count) difference(s): $($_.Details[0])" })
    $remDrop = @($ch.Removed | Where-Object { $_.Why -eq 'Dropped' })
    $remNoData = @($ch.Removed | Where-Object { $_.Why -eq 'NoData' })
    $remDropLines = @($remDrop | ForEach-Object { "$($_.Asm)   was $($_.Tl) / $($_.Seq)" })
    $remNoDataLines = @($remNoData | ForEach-Object { "$($_.Asm)   was $($_.Tl) / $($_.Seq)" })
    if ($ch.Added.Count) { & $groupLine "New assemblies" 'Green' $ch.Added.Count $addLines }
    if ($ch.Moved.Count) { & $groupLine "Moved to another TL (REV)" 'Cyan' $ch.Moved.Count $movLines }
    if ($ch.Changed.Count) { & $groupLine "Changed (qty / size / parts)" 'Yellow' $ch.Changed.Count $chgLines }
    if ($remDrop.Count) { & $groupLine "Dropped from the Required Assm" 'Red' $remDrop.Count $remDropLines }
    if ($remNoData.Count) { & $groupLine "STILL REQUIRED, NO .KSS DATA" 'Red' $remNoData.Count $remNoDataLines }
    if (-not ($ch.Added.Count + $ch.Moved.Count + $ch.Changed.Count + $remDrop.Count + $remNoData.Count)) { Write-Host "    No part differences found." -ForegroundColor Green }

    foreach ($a in $ch.Added) { $log.Add([PSCustomObject]@{ Change = 'NEW assembly'; Folder = "$($a.Tl) / $($a.Seq)"; Assembly = $a.Asm; Detail = "$($a.Parts) part(s)" }) }
    foreach ($a in $ch.Moved) { $log.Add([PSCustomObject]@{ Change = 'MOVED (REV)'; Folder = "$($a.Tl) / $($a.Seq)"; Assembly = $a.Asm; Detail = "was $($a.FromTl) / $($a.FromSeq)" }) }
    foreach ($a in $ch.Changed) { foreach ($d in $a.Details) { $log.Add([PSCustomObject]@{ Change = 'CHANGED'; Folder = "$($a.Tl) / $($a.Seq)"; Assembly = $a.Asm; Detail = $d }) } }
    foreach ($a in $remDrop) { $log.Add([PSCustomObject]@{ Change = 'DROPPED'; Folder = "$($a.Tl) / $($a.Seq)"; Assembly = $a.Asm; Detail = 'no longer listed in the Required Assm' }) }
    foreach ($a in $remNoData) { $log.Add([PSCustomObject]@{ Change = 'NO KSS DATA'; Folder = "$($a.Tl) / $($a.Seq)"; Assembly = $a.Asm; Detail = 'still listed in the Required Assm but not found in the selected .kss files' }) }

    if ($ch.Added.Count) { & $say "NEW ASSEMBLIES ($($ch.Added.Count))"; foreach ($l in $addLines) { & $say "  $l" }; & $say "" }
    if ($ch.Moved.Count) { & $say "MOVED TO ANOTHER TL ($($ch.Moved.Count))"; foreach ($l in $movLines) { & $say "  $l" }; & $say "" }
    if ($ch.Changed.Count) { & $say "CHANGED ($($ch.Changed.Count))"; foreach ($a in $ch.Changed) { & $say "  $($a.Asm)   $($a.Tl) / $($a.Seq)"; foreach ($d in $a.Details) { & $say "      $d" } }; & $say "" }
    if ($remDrop.Count) { & $say "DROPPED FROM THE REQUIRED ASSM ($($remDrop.Count))"; foreach ($l in $remDropLines) { & $say "  $l" }; & $say "" }
    if ($remNoData.Count) { & $say "STILL REQUIRED BUT NO .KSS DATA ($($remNoData.Count)): add the .kss file that holds them"; foreach ($l in $remNoDataLines) { & $say "  $l" }; & $say "" }

    $missing = @($MissingAssemblies | Where-Object { $_ })
    $newMissing = @($missing | Where-Object { $m = $_; -not (@($Prev.Bom | Where-Object { $_.Asm -eq $m })) })
    if ($newMissing.Count -gt 0) {
        Write-Host ""
        Write-Host "  Listed in the Required Assm but found in none of the selected .kss files: $($newMissing.Count)" -ForegroundColor Red
        Show-UpdateLines $newMissing 12 'Red'
        Write-Host "    They are not in the workbook. A new TL's .kss file is needed for them (select it, or run the update again once it arrives)." -ForegroundColor Yellow
        & $say "LISTED IN THE REQUIRED ASSM BUT IN NONE OF THE SELECTED .KSS FILES ($($newMissing.Count)): $($newMissing -join ', ')"
        & $say ""
        foreach ($m in $newMissing) { $log.Add([PSCustomObject]@{ Change = 'NO KSS DATA'; Folder = ''; Assembly = $m; Detail = 'new in the Required Assm; no .kss file selected holds it' }) }
    }

    # --- folders to reprint ---
    Write-Host ""
    Write-Host "  Folders (TL / sequence) that need new or reprinted paperwork" -ForegroundColor Yellow
    & $say "FOLDERS THAT NEED NEW OR REPRINTED PAPERWORK (folder label + work order)"
    if ($ch.Folders.Count -eq 0) { Write-Host "    None: every folder is the same as before." -ForegroundColor Green; & $say "  None: every folder is the same as before." }
    foreach ($f in $ch.Folders.Keys) {
        $st = $ch.Folders[$f]
        $color = switch ($st) { 'NEW' { 'Green' } 'CHANGED' { 'Yellow' } default { 'Red' } }
        $txt = switch ($st) { 'NEW' { 'new folder: make it and print its label and work order' } 'CHANGED' { 'reprint the work order, check the folder contents' } default { 'no assemblies left: pull the folder' } }
        Write-Host ("    {0,-8} {1,-18} {2}" -f $st, $f, $txt) -ForegroundColor $color
        & $say ("  {0,-8} {1,-18} {2}" -f $st, $f, $txt)
        $log.Add([PSCustomObject]@{ Change = "FOLDER $st"; Folder = $f; Assembly = ''; Detail = $txt })
    }
    & $say ""

    # --- hand edits: merge ---
    $asmDigits = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($r in @($AsmRows)) { [void]$asmDigits.Add(("$($r.Assembly)" -replace '\D', '')) }
    $items = Get-EditItems -Prev $Prev -PrevState $PrevState -SettingsList $SettingsList -SequenceRows $SequenceRows -ExceptionRows $ExceptionRows -AsmDigits $asmDigits
    $take = @($items | Where-Object { $_.State -eq 'TakeNew' })
    $keep = @($items | Where-Object { $_.State -eq 'KeepOld' })
    $conf = @($items | Where-Object { $_.State -eq 'Conflict' })

    Write-Host ""
    Write-Host "  Values you can edit in the workbook (due dates, paint, explanations, settings, exceptions)" -ForegroundColor Yellow
    Write-Host ("    Updated from the new data (you had not edited them): {0}" -f $take.Count) -ForegroundColor Green
    Write-Host ("    Your edits kept (the new data did not change them):   {0}" -f $keep.Count) -ForegroundColor Green
    Write-Host ("    Need your decision:                                   {0}" -f $conf.Count) -ForegroundColor $(if ($conf.Count) { 'Yellow' } else { 'Green' })
    & $say "HAND-EDITED VALUES: $($take.Count) updated from the new data, $($keep.Count) of your edits kept, $($conf.Count) needed a decision"
    foreach ($i in $take) {
        & $say "  UPDATED  $($i.Group): $($i.Label): '$(Format-EditValue $i $i.Old)' -> '$(Format-EditValue $i $i.New)'"
        $log.Add([PSCustomObject]@{ Change = 'VALUE UPDATED'; Folder = ''; Assembly = ''; Detail = "$($i.Group): $($i.Label): '$(Format-EditValue $i $i.Old)' -> '$(Format-EditValue $i $i.New)'" })
    }
    foreach ($i in $keep) {
        & $say "  KEPT     $($i.Group): $($i.Label): your '$(Format-EditValue $i $i.Old)' (new data says '$(Format-EditValue $i $i.New)')"
        $log.Add([PSCustomObject]@{ Change = 'YOUR EDIT KEPT'; Folder = ''; Assembly = ''; Detail = "$($i.Group): $($i.Label): '$(Format-EditValue $i $i.Old)'" })
    }

    if ($conf.Count -gt 0) {
        Write-Host ""
        Write-Host "  These differ between your old workbook and the new data:" -ForegroundColor Yellow
        $n = 0
        foreach ($i in $conf) {
            $n++
            Write-Host ("    [{0}] {1}: {2}" -f $n, $i.Group, $i.Label) -ForegroundColor White
            Write-Host ("        yours (old workbook): '{0}'" -f (Format-EditValue $i $i.Old)) -ForegroundColor Gray
            Write-Host ("        new (Required Assm / today): '{0}'" -f (Format-EditValue $i $i.New)) -ForegroundColor Gray
        }
        Write-Host ""
        Write-Host "  [K] Keep yours (default)    [U] Use the new values    [R] Review one by one" -ForegroundColor Gray
        $ans = (Read-Host "Which for these $($conf.Count)? [K]eep / [U]se new / [R]eview").Trim().ToUpper()
        if ($ans -match '^U') { foreach ($i in $conf) { $i.Use = 'New' } }
        elseif ($ans -match '^R') {
            $n = 0
            foreach ($i in $conf) {
                $n++
                Write-Host ""
                Write-Host ("  [{0}/{1}] {2}: {3}" -f $n, $conf.Count, $i.Group, $i.Label) -ForegroundColor White
                Write-Host ("      [K] yours: '{0}'" -f (Format-EditValue $i $i.Old)) -ForegroundColor Gray
                Write-Host ("      [U] new:   '{0}'" -f (Format-EditValue $i $i.New)) -ForegroundColor Gray
                $one = (Read-Host "Keep yours or use new? [K]eep (default) / [U]se new").Trim().ToUpper()
                if ($one -match '^U') { $i.Use = 'New' }
            }
        }
        & $say "DECISIONS"
        foreach ($i in $conf) {
            $kept = if ($i.Use -eq 'Old') { "kept yours '$(Format-EditValue $i $i.Old)'" } else { "used new '$(Format-EditValue $i $i.New)'" }
            & $say "  $($i.Group): $($i.Label): $kept"
            $log.Add([PSCustomObject]@{ Change = 'YOU DECIDED'; Folder = ''; Assembly = ''; Detail = "$($i.Group): $($i.Label): $kept" })
        }
    }
    & $say ""

    # --- apply the merged values to the rows the run is about to write ---
    $use = { param($i) if ($i.Use -eq 'Old') { $i.Old } else { $i.New } }
    $settingKeep = @{}
    $schedDue = @{}
    foreach ($i in $items) {
        if ($i.State -eq 'Same') { continue }
        $val = & $use $i
        switch ($i.Group) {
            'Settings' { if ($i.Use -eq 'Old') { $settingKeep[$i.Key] = $i.Old } }
            'Statistics schedule' { if ($i.Use -eq 'Old') { $schedDue[$i.Key] = "$($i.Old)" } }
            'Sequence Notes' {
                $row = @($SequenceRows | Where-Object { "$($_.TL)|$($_.Sequence)" -eq $i.Key })[0]
                if ($row) {
                    switch ($i.Field) { 'Due' { $row.DueDate = "$val" } 'Paint' { $row.Paint = "$val" } 'Expl' { $row.Explanation = "$val" } }
                }
            }
        }
    }
    foreach ($r in @($SequenceRows)) {
        $sk = "$($r.TL) / $($r.Sequence)"
        if ($Prev.Schedule.ContainsKey($sk) -and -not $schedDue.ContainsKey($sk) -and -not (@($items | Where-Object { $_.Group -eq 'Statistics schedule' -and $_.Key -eq $sk }))) { $schedDue[$sk] = "$($r.DueDate)" }
    }
    # Exceptions: apply per ASSM, creating a row for an ASSM that only the old workbook had an override for
    $finalExc = [System.Collections.Generic.List[object]]::new()
    foreach ($e in @($ExceptionRows)) { $finalExc.Add($e) }
    foreach ($g in ($items | Where-Object { $_.Group -eq 'Assembly Exceptions' } | Group-Object Key)) {
        $row = @($finalExc | Where-Object { "$($_.Assembly)" -eq $g.Name })[0]
        $vals = @{ Due = ''; Paint = ''; Expl = '' }
        foreach ($i in $g.Group) { $vals[$i.Field] = "$(& $use $i)" }
        if (-not $row) {
            if (-not ($vals.Due -or $vals.Paint -or $vals.Expl)) { continue }
            $a = @($AsmRows | Where-Object { ("$($_.Assembly)" -replace '\D', '') -eq $g.Name } | Sort-Object { [int]$_.TlNumber })[0]
            if (-not $a) { continue }
            $tlName = if ($TlNames.ContainsKey([int]$a.TlNumber)) { $TlNames[[int]$a.TlNumber] } else { "TL$($a.TlNumber)" }
            $row = [PSCustomObject]@{ Assembly = $g.Name; TL = $tlName; Sequence = $a.Sequence; Paint = ''; Explanation = ''; DueDate = '' }
            $finalExc.Add($row)
        }
        $row.Paint = $vals.Paint; $row.Explanation = $vals.Expl; $row.DueDate = $vals.Due
    }

    # --- Master BOM status column: carried over for parts that did not change; a changed part says so ---
    $statusMap = @{}
    $carried = 0; $flagged = 0
    foreach ($r in $Prev.Bom) {
        $st = "$($r.Status)".Trim()
        if (-not $st -or $st -ieq 'PENDING') { continue }
        $k = "$($r.Asm)|$($r.Part)"
        if ($ch.ChangedParts.Contains($k)) {
            if ($st -notmatch '^REVISED') { $statusMap[$k] = "REVISED (was $st)"; $flagged++ } else { $statusMap[$k] = $st }
        }
        else { $statusMap[$k] = $st; $carried++ }
    }
    if ($carried + $flagged -gt 0) {
        Write-Host ""
        Write-Host "  Status column: $carried carried over unchanged; $flagged on parts that changed are marked REVISED (was ...)." -ForegroundColor Gray
        & $say "STATUS COLUMN: $carried carried over; $flagged marked REVISED because the part changed"
        & $say ""
    }

    # --- stuff outside what the update can carry over ---
    Write-Host ""
    Write-Host "  The previous workbook is kept as it is; this builds a new one. Anything you typed outside the cells listed above" -ForegroundColor DarkGray
    Write-Host "  (for example on the Master BOM, plates or Shop Assemblies tabs) is not carried over." -ForegroundColor DarkGray

    $reportPath = Join-Path $ReportFolder ("Update Report - {0} {1}.txt" -f (($JobLabel -replace '[\\/:*?"<>|]', '_').Trim()), $when.ToString('yyyyMMdd-HHmmss'))
    try { [System.IO.File]::WriteAllLines($reportPath, $rep, (New-Object System.Text.UTF8Encoding($false))) } catch { $reportPath = $null }
    if ($reportPath) { Write-Host "  Full report: $([System.IO.Path]::GetFileName($reportPath))" -ForegroundColor Gray }

    Write-Host ""
    $go = (Read-Host "Build the updated workbook now? [Y]es (default) / [N]o, stop here").Trim()
    return [PSCustomObject]@{
        Proceed = ($go -notmatch '^(n|no)$')
        Status = $statusMap
        SettingKeep = $settingKeep
        SchedDue = $schedDue
        ExceptionRows = @($finalExc)
        Log = @($log)
        ReportPath = $reportPath
        FolderCount = $ch.Folders.Count
    }
}

# "Update Log" tab: the same list as the report, inside the new workbook.
function Add-UpdateLogSheet {
    param($Workbook, $Rows, [string]$PreviousName)
    $sheet = $Workbook.Sheets.Add([Type]::Missing, $Workbook.Sheets.Item($Workbook.Sheets.Count))
    $sheet.Name = "Update Log"
    $sheet.Cells.Font.Name = "Arial"
    $n = @($Rows).Count
    $data = New-Object "object[,]" ($n + 1), 5
    $headers = @("Change", "Folder", "Assembly", "Detail")
    for ($c = 0; $c -lt 4; $c++) { $data[0, $c] = $headers[$c] }
    $data[0, 4] = "What changed compared with '$PreviousName' when this workbook was built. Folders marked NEW / CHANGED need new or reprinted labels and work orders."
    for ($i = 0; $i -lt $n; $i++) {
        $r = $Rows[$i]
        $data[($i + 1), 0] = "$($r.Change)"; $data[($i + 1), 1] = "$($r.Folder)"; $data[($i + 1), 2] = "$($r.Assembly)"; $data[($i + 1), 3] = "$($r.Detail)"
    }
    $sheet.Range("A2:D$($n + 2)").NumberFormat = "@"
    Write-SheetArray -Sheet $sheet -Data $data -RowCount ($n + 1) -ColCount 5
    $hdr = $sheet.Range("A1:D1")
    $hdr.Font.Bold = $true
    $hdr.Font.Color = Get-OleColor 255 255 255
    $hdr.Interior.Color = Get-OleColor 27 54 93
    $sheet.Range("E1").Font.Italic = $true
    $widths = [double[]]@(18, 20, 14, 90)
    for ($c = 0; $c -lt $widths.Count; $c++) { $sheet.Columns.Item($c + 1).ColumnWidth = $widths[$c] }
    if ($n -gt 0) { [void]$sheet.Range("A1:D$($n + 1)").AutoFilter() }
    return $sheet
}

# Notes shown next to each .kss file on the selection screen of an update: used by the previous workbook, NEW, or CHANGED since.
function Get-KssUpdateNotes {
    param($Prev, $PrevState, [string]$Folder)
    $notes = @{}
    $used = @($Prev.SourceFiles)
    foreach ($f in @(Get-ChildItem -LiteralPath $Folder -Filter *.kss -File -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -notmatch ' - Filtered Assemblies' -and $_.Name -notmatch ' \(Generated\)' })) {
        $wasUsed = ($used | Where-Object { $_ -ieq $f.Name }).Count -gt 0
        if ($PrevState -and $PrevState.Files.Count -gt 0) {
            if ($PrevState.Files.ContainsKey($f.Name)) {
                $h = ""
                try { $h = (Get-FileHash -LiteralPath $f.FullName -Algorithm SHA256).Hash } catch { }
                $notes[$f.Name] = if ($h -and $PrevState.Files[$f.Name] -and $h -ne $PrevState.Files[$f.Name]) { 'CHANGED' } else { 'same as before' }
            }
            else { $notes[$f.Name] = 'NEW' }
        }
        elseif ($wasUsed) { $notes[$f.Name] = if ($f.LastWriteTime -gt $Prev.Built) { 'CHANGED' } else { 'same as before' } }
        elseif ($f.LastWriteTime -gt $Prev.Built) { $notes[$f.Name] = 'NEW' }
    }
    return $notes
}


# 1. CHECK THE COMPUTER, THEN THE MAIN MENU
try { Clear-Host } catch { }
Write-Host ""
Write-Host ("=" * 56)
Write-Host "  KISS  -  KSS Nesting, Hardware & Shop Management"
Write-Host ("=" * 56)
Test-KissEnvironment
Start-Sleep -Milliseconds 900

$menuStatus = "Computer check passed"
while ($true) {
    $menuChoice = Show-MainMenu $menuStatus
    if ($menuChoice -eq 'Q') { return }
    if ($menuChoice -eq '3') {
        try { Clear-Host } catch { }
        $made = New-RequiredAssmTemplate
        Write-Host ""
        Microsoft.PowerShell.Utility\Read-Host "  Press Enter to go back to the menu" | Out-Null
        $menuStatus = if ($made) { "Created: $([System.IO.Path]::GetFileName($made))" } else { "" }
        continue
    }
    break
}
$updateMode = ($menuChoice -eq 'U')
$script:UpdateMode = $false
$script:UpdateStatus = $null; $script:UpdateSettingKeep = $null; $script:UpdateSchedDue = $null; $script:UpdateLogRows = @()
$script:FreshSeeds = $null
$prevBom = $null; $prevState = $null; $prevFolder = $null
try { Clear-Host } catch { }
Write-Host ""
Write-Host "  Working folder: $((Get-Location).Path)" -ForegroundColor DarkGray
Write-Host "  Answers in [brackets]; press Enter to take the (default)." -ForegroundColor DarkGray
$modeChoice = if ($menuChoice -eq '2') { "2" } else { "1" }

# 2. PARSE DATA & METADATA
$masterData = [System.Collections.Generic.List[PSCustomObject]]::new()
$laborData  = [System.Collections.Generic.List[PSCustomObject]]::new()
$assemblyDrawings = @{}
$projectName = "STEEL FABRICATION PROJECT"
$jobNumber = "000"
$allTLs = @()

if ($modeChoice -eq "2") {
    # --- SOUNDWALL CSV MODE ---
    $csvPath = Select-CsvFile
    if (-not $csvPath) {
        Write-Log "No CSV file selected. Exiting." "Red"
        return
    }
    Write-Log "Selected CSV: $csvPath" "Green"

    $csvBaseName = [System.IO.Path]::GetFileNameWithoutExtension($csvPath)
    $projectInput = Read-Host "Enter Project Name (default: $($csvBaseName.ToUpper()))"
    $projectName = if ($projectInput) { $projectInput } else { $csvBaseName.ToUpper() }

    $jobInput = Read-Host "Enter Job Number (default: 000)"
    if ($jobInput) { $jobNumber = $jobInput }

    $csvTL = ConvertTo-TransmittalTag (Read-Host "Enter TL # (e.g. TL012, blank for none)")
    $allTLs = @($csvTL | Where-Object { $_ })

    $anchorsPerPost = 4
    $arQtyInput = Read-Host "Anchor rods per post (default: 4)"
    if ($arQtyInput) { [int]::TryParse($arQtyInput, [ref]$anchorsPerPost) | Out-Null }

    $csvResult = ConvertFrom-SoundwallCsv -CsvPath $csvPath -AnchorsPerPost $anchorsPerPost
    foreach ($item in $csvResult.MasterData) {
        $item | Add-Member -NotePropertyName TL -NotePropertyValue $csvTL -Force
        $masterData.Add($item)
    }
    foreach ($item in $csvResult.LaborData) {
        $item | Add-Member -NotePropertyName TL -NotePropertyValue $csvTL -Force
        $laborData.Add($item)
    }
    foreach ($key in $csvResult.AssemblyDrawings.Keys) { $assemblyDrawings[$key] = $csvResult.AssemblyDrawings[$key] }

    if ($masterData.Count -eq 0) {
        Write-Log "No valid post data found in the CSV." "Red"
        return
    }

    $generatedKssPath = Write-GeneratedKssFile -MasterData $masterData -LaborData $laborData -AssemblyDrawings $assemblyDrawings -ProjectName $projectName -JobNumber $jobNumber -SourceCsv $csvPath -TL $csvTL
    Write-Log "Generated companion KSS file: $generatedKssPath" "Green"

    $continueInput = Read-Host "Continue and generate the full BOM spreadsheet now (tabs, DXF sorting script, etc.)? (Y/n)"
    if ($continueInput -match '^(n|no)$') {
        Write-Log "Skipping spreadsheet generation. The KSS file has been saved." "Yellow"
        return
    }
}
else {
    # --- KSS FILE MODE ---
    $kssNotes = @{}
    $preTick = @()
    if ($updateMode) {
        $prevPath = Select-RequiredAssmFile -NamePattern '(?i)\sBOM(\s\d{8}-\d{6})?\.xlsx$' -ExcludePattern '(?i)before update' `
            -Heading 'Previous BOM workbook' -Noun 'BOM workbooks' -SkipText 'Cancel (run a normal build instead)'
        if ($prevPath) {
            try {
                Write-Log "Reading the previous workbook (Excel runs hidden)..."
                $prevBom = Read-PreviousBom -Path $prevPath -SettingNames @(Get-SettingsList | ForEach-Object { $_[0] })
                $prevState = Read-KissState $prevPath
                $prevFolder = Split-Path -Parent $prevPath
                $prevAsm = @($prevBom.Bom | ForEach-Object { $_.Asm } | Select-Object -Unique).Count
                $prevTls = @($prevBom.Bom | ForEach-Object { $_.Tl } | Where-Object { $_ } | Select-Object -Unique)
                Write-Log "Previous workbook: $prevAsm assemblies, $($prevBom.Bom.Count) part rows, transmittals $($prevTls -join ', ')" "Green"
                if (-not $prevState) { Write-Log "No 'last build' record next to it (it was made before updates existed). Values that differ will be shown for you to choose." "Yellow" }
                $kssNotes = Get-KssUpdateNotes -Prev $prevBom -PrevState $prevState -Folder (Get-Location).Path
                $preTick = @(@($kssNotes.Keys | Where-Object { $kssNotes[$_] }) + @($prevBom.SourceFiles))
                $newFiles = @($kssNotes.Keys | Where-Object { $kssNotes[$_] -eq 'NEW' } | Sort-Object)
                $changedFiles = @($kssNotes.Keys | Where-Object { $kssNotes[$_] -eq 'CHANGED' } | Sort-Object)
                if ($newFiles.Count -gt 0) { Write-Log "New .kss file(s) since then: $($newFiles -join ', ')" "Yellow" }
                if ($changedFiles.Count -gt 0) { Write-Log "Changed .kss file(s) since then: $($changedFiles -join ', ')" "Yellow" }
                Write-Log "The files the previous workbook used and any new / changed ones are ticked for you. A new TL that came without a .kss needs no file: its assemblies are found in the ticked ones." "Gray"
                Start-Sleep -Milliseconds 600
            }
            catch {
                Write-Log "Could not read the previous workbook: $($_.Exception.Message)" "Red"
                Write-Log "Running a normal build instead." "Yellow"
                $updateMode = $false; $prevBom = $null; $prevState = $null
            }
        }
        else { Write-Log "No previous workbook picked; running a normal build instead." "Yellow"; $updateMode = $false }
    }
    $script:UpdateMode = $updateMode
    $kssFiles = @(Select-KssFiles -Notes $kssNotes -PreTick $preTick)
    if ($kssFiles.Count -eq 0) {
        Write-Log "No KSS files selected. Put the job's .kss files in this folder ($((Get-Location).Path)) and run again." "Red"
        return
    }
    $allTLs = @($kssFiles | ForEach-Object { $_.TL } | Where-Object { $_ } | Select-Object -Unique)
    Write-Log "Processing $($kssFiles.Count) KSS file(s)..."
    $headerLocked = $false
    $script:ShapeRepairs = 0; $script:BlankShapes = 0

    foreach ($file in $kssFiles) {
        $currentAssembly = ""
        $currentDetailItem = $null
        $lines = Get-Content -LiteralPath $file.FullName
        foreach ($line in $lines) {
            if (-not $line -or $line.StartsWith("*")) { continue }

            $parts = $line.Split(',')
            $lineType = $parts[0].Trim().ToUpper()

            # Header Line
            if ($lineType -eq "H") {
                if ($parts.Length -ge 3) {
                    $fileJob = $parts[1].Trim()
                    $fileProject = $parts[2].Trim()
                    if (-not $headerLocked) {
                        if ($fileJob) { $jobNumber = $fileJob }
                        if ($fileProject) { $projectName = $fileProject }
                        $headerLocked = $true
                    }
                    elseif (($fileJob -and $fileJob -ne $jobNumber) -or ($fileProject -and $fileProject -ne $projectName)) {
                        Write-Log "Header in $($file.Name) ($fileJob / $fileProject) differs from the first file; keeping $jobNumber / $projectName." "Yellow"
                    }
                }
            }

            # Address / Assembly-Drawing Mapping
            elseif ($lineType -eq "A") {
                if ($parts.Length -ge 2 -and $currentAssembly) {
                    $dwgVal = $parts[1].Trim()
                    if ($dwgVal -and -not $dwgVal.StartsWith("A,")) {
                        $assemblyDrawings[$currentAssembly] = $dwgVal
                    }
                }
            }

            # Detail Line
            elseif ($lineType -eq "D") {
                if ($parts.Length -ge 10) {
                    $qty = 0
                    if (-not [int]::TryParse($parts[5].Trim(), [ref]$qty)) { continue }

                    $weight = 0.00
                    if ($StandardWeight) {
                        # KISS v1.1: field 14 = gross part weight, field 15 = net. Blank/absent = 0 (Tekla exports carry none).
                        $weight = [decimal]0
                        foreach ($wIdx in 14, 15) {
                            if ($parts.Length -gt $wIdx) {
                                $candidate = $parts[$wIdx].Trim()
                                $parsedWeight = [decimal]0
                                if ($candidate -and [decimal]::TryParse($candidate, [ref]$parsedWeight) -and $parsedWeight -gt 0) {
                                    $weight = $parsedWeight
                                    break
                                }
                            }
                        }
                    }
                    else {
                        for ($idx = $parts.Length - 1; $idx -ge 0; $idx--) {
                            $candidate = $parts[$idx].Trim()
                            if ($candidate -and [decimal]::TryParse($candidate, [ref]$weight)) {
                                break
                            }
                        }
                    }

                    $assm = $parts[1].Trim()
                    $currentAssembly = $assm

                    $rawPartMark = $parts[4].Trim()
                    $shape = $parts[6].Trim().ToUpper()
                    $size = $parts[7].Trim()
                    $grade = $parts[8].Trim()
                    $length = $parts[9].Trim()
                    $finish = if ($parts.Length -ge 11) { $parts[10].Trim() } else { "" }
                    $desc = if ($parts.Length -ge 12) { $parts[11].Trim() } else { "" }

                    # Some exports write a bolt with no shape and the whole description in the size field ("HSB 3/4x1-3/4 A325", mark
                    # "HSB_3/4X1-3/4_A3", length 0). KISS / ProNest reject that ("Invalid Shape ()"), so it is written like the other bolts:
                    # shape HSB, size 3/4X1-3/4, grade A325, length from the bolt size, no part mark.
                    if (-not $shape) {
                        $fix = $null
                        foreach ($probe in @($size, $desc, $rawPartMark)) {
                            if ("$probe" -match '^\s*([A-Za-z]{2,5})[ _]+(\d[\dA-Za-z/.\-]*)(?:[ _]+([A-Za-z]{1,3}\d{2,4}\w*))?\s*$') { $fix = $Matches; break }
                        }
                        if ($fix) {
                            $shape = $fix[1].ToUpper()
                            $size = $fix[2].ToUpper()
                            if (-not $grade -and $fix[3]) { $grade = $fix[3].ToUpper() }
                            $lenNum = 0.0
                            if (-not [double]::TryParse($length, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$lenNum) -or $lenNum -le 0) {
                                $lastDim = ($size -split 'X')[-1]
                                $inches = 0.0
                                foreach ($piece in ($lastDim -split '-')) {
                                    if ($piece -match '^(\d+)/(\d+)$') { $inches += [double]$Matches[1] / [double]$Matches[2] }
                                    elseif ($piece -match '^\d+(\.\d+)?$') { $inches += [double]::Parse($piece, [System.Globalization.CultureInfo]::InvariantCulture) }
                                }
                                if ($inches -gt 0) { $length = ($inches * 25.4).ToString("0.##", [System.Globalization.CultureInfo]::InvariantCulture) }
                            }
                            $rawPartMark = ""
                            $script:ShapeRepairs++
                            if ($script:ShapeRepairs -le 3) { Write-Log "Blank shape repaired in $($file.Name): assembly $assm now $shape $size $grade (length $length)." "Yellow" }
                        }
                        else {
                            $script:BlankShapes++
                            if ($script:BlankShapes -le 5) { Write-Log "WARNING: $($file.Name) assembly $assm part '$rawPartMark' has no shape; KISS import will reject it." "Red" }
                        }
                    }

                    # Format part mark for loose hardware items with blank mark fields
                    $effectiveMark = $rawPartMark
                    if (-not $effectiveMark) {
                        if ($desc) { $effectiveMark = "$shape-$desc" }
                        else { $effectiveMark = "$shape-$size" }
                    }

                    $category = Get-MaterialCategory -shape $shape -partMark $effectiveMark -description $desc -size $size

                    $currentDetailItem = [PSCustomObject]@{
                        Assembly    = $assm
                        MainMark    = $parts[3].Trim()
                        PartMark    = $effectiveMark
                        RawPartMark = $rawPartMark
                        Qty         = $qty
                        Shape       = $shape
                        Size        = $size
                        Grade       = $grade
                        Length      = $length
                        Finish      = $finish
                        Description = $desc
                        Weight      = $weight
                        Rev         = $parts[2].Trim()
                        Tail        = @($parts | Select-Object -Skip 12 | ForEach-Object { $_.Trim() })
                        Category    = $category
                        SourceFile  = $file.Name
                        TL          = $file.TL
                    }

                    $masterData.Add($currentDetailItem)
                }
            }

            # Labor / Operations Line (Holes, Welds, Cuts, Copes)
            elseif ($lineType -eq "L") {
                if ($currentDetailItem -and $parts.Length -ge 3) {
                    $lType = $parts[1].Trim()
                    $lQty = 0
                    [int]::TryParse($parts[2].Trim(), [ref]$lQty) | Out-Null
                    $lSize1 = if ($parts.Length -ge 4) { $parts[3].Trim() } else { "" }
                    $lSize2 = if ($parts.Length -ge 5) { $parts[4].Trim() } else { "" }
                    $lNotes = if ($parts.Length -ge 6) { $parts[5].Trim() } else { "" }

                    $laborData.Add([PSCustomObject]@{
                        Assembly    = $currentDetailItem.Assembly
                        PartMark    = $currentDetailItem.PartMark
                        LaborType   = $lType
                        Qty         = $lQty
                        Size1       = $lSize1
                        Size2       = $lSize2
                        Notes       = $lNotes
                        SourceFile  = $file.Name
                        TL          = $file.TL
                    })
                }
            }
        }
    }

    if ($script:ShapeRepairs -gt 3) { Write-Log "Blank shape repaired on $($script:ShapeRepairs) record(s) in total." "Yellow" }
    if ($script:BlankShapes -gt 0) { Write-Log "$($script:BlankShapes) record(s) have no shape and could not be repaired; they will fail to import." "Red" }
    if ($masterData.Count -eq 0) {
        Write-Log "No valid part data found in the KSS files." "Red"
        return
    }
}

Write-Log "Extracted Project: $projectName (Job $jobNumber)" "Green"
Write-Log "Total Detail Records Parsed: $($masterData.Count)" "Cyan"
if ($allTLs.Count -gt 0) { Write-Log "Transmittals: $($allTLs -join ', ')" "Cyan" }

# Folder labels: optional Required Assm workbook (asked once, built later inside the BOM workbook)
$requiredAssmPath = $null
$workbookTLs = @()
$ourJobNumber = ""
$issuedBy = ""
if ($modeChoice -ne "2") {
    $requiredAssmPath = Select-RequiredAssmFile -ExtraFolders @(@($kssFiles | ForEach-Object { Split-Path -Parent $_.FullName }) + @($prevFolder))
    $guessJob = ""
    if ($requiredAssmPath -and [System.IO.Path]::GetFileName($requiredAssmPath) -match '^\s*(\d{4,6})') { $guessJob = $Matches[1] }
    $prevInitials = ""
    if ($updateMode) {
        $pj = if ($prevBom.Settings.ContainsKey('Set_OurJob')) { Get-CellText $prevBom.Settings['Set_OurJob'] } else { "" }
        if ($pj) { $guessJob = $pj }
        if ($prevBom.Settings.ContainsKey('Set_Initials')) { $prevInitials = Get-CellText $prevBom.Settings['Set_Initials'] }
    }
    $jobPrompt = if ($guessJob) { "Our job number (default: $guessJob)" } else { "Our job number (shown on the labels and work orders)" }
    $ourJobInput = (Read-Host $jobPrompt).Trim()
    $ourJobNumber = if ($ourJobInput) { $ourJobInput } else { $guessJob }
    if ($requiredAssmPath) {
        $initialsPrompt = if ($prevInitials) { "Initials of who is making the folders (Enter = $prevInitials)" } else { "Initials of who is making the folders (Enter to leave blank)" }
        $issuedBy = (Read-Host $initialsPrompt).Trim().ToUpper()
        if (-not $issuedBy -and $prevInitials) { $issuedBy = $prevInitials.ToUpper() }
        # The workbook is read now because it decides which assemblies are in this run (see "Assembly filter" below).
        try {
            Write-Log "Reading the Required Assm workbook..."
            $workbookTLs = @(Read-RequiredAssmStandalone -Path $requiredAssmPath)
        }
        catch { Write-Log "Could not read the Required Assm workbook: $($_.Exception.Message)" "Red" }
    }
}

$whitelistResult = $null
$usedWorkbookFilter = $false
if ($workbookTLs.Count -gt 0 -and $modeChoice -ne "2") {
    # A Required Assm workbook is the filter: its assemblies, per transmittal (REV columns included), are the run.
    Write-Section "Assembly filter (from the Required Assm workbook)"
    $extraTLs = @()
    # A transmittal that is in the workbook but has no .kss file (a rev that came without one) is part of the run: it is placed by its
    # assembly numbers from the selected files. A transmittal whose .kss exists in the folder but was not ticked stays out (an update
    # takes every transmittal of the workbook).
    $haveNums = @($allTLs | ForEach-Object { [int]($_ -replace '\D', '0') })
    $folderNums = @()
    if (-not $updateMode) {
        $kssDirs = @($kssFiles | ForEach-Object { Split-Path -Parent $_.FullName } | Select-Object -Unique)
        if ($kssDirs.Count -eq 0) { $kssDirs = @((Get-Location).Path) }
        $folderNums = @($kssDirs | ForEach-Object { Get-ChildItem -LiteralPath $_ -Filter *.kss -File -ErrorAction SilentlyContinue } |
            ForEach-Object { Get-TransmittalFromName $_.Name } | Where-Object { $_ } | ForEach-Object { [int]($_ -replace '\D', '0') })
    }
    $extraTLs = @($workbookTLs | Where-Object { $haveNums -notcontains [int]$_.Number -and $folderNums -notcontains [int]$_.Number } | Sort-Object Number)
    if ($true) {
        if ($extraTLs.Count -gt 0) {
            $allTLs = @($allTLs) + @($extraTLs | ForEach-Object { $_.TL })
            Write-Log "In the Required Assm workbook with no .kss file of their own: $(($extraTLs | ForEach-Object { $_.TL }) -join ', '). Their assemblies are taken from the selected .kss files." "Cyan"
        }
    }
    $wf = Get-WorkbookAssemblyFilter -WorkbookTLs $workbookTLs -RunTLs $allTLs
    if ($wf.AssemblyCount -eq 0) {
        Write-Log "None of the selected transmittals ($($allTLs -join ', ')) has assemblies in the workbook, so it cannot filter this run." "Yellow"
        Write-Log "Check the TL names in Sheet1 of the workbook. Falling back to the manual assembly list." "Yellow"
    }
    else {
        foreach ($u in $wf.Used) {
            $kind = if ($u.IsRev) { "  (REV: replaces the same assemblies from earlier TLs)" } else { "" }
            Write-Host ("  {0,-8} {1,4} assemblies{2}" -f $u.TL, $u.Count, $kind)
        }
        if ($wf.NotInWorkbook.Count -gt 0) {
            Write-Log "Selected but NOT in the workbook, so none of their assemblies are included: $($wf.NotInWorkbook -join ', ')" "Yellow"
            foreach ($missingTl in $wf.NotInWorkbook) {
                # A workbook transmittal that was not selected but holds most of this file's assemblies is probably the same TL with a typo in its name.
                $fileAsm = @($masterData | Where-Object { $_.TL -eq $missingTl } | ForEach-Object { "$($_.Assembly)".Trim() } | Select-Object -Unique)
                foreach ($other in @($workbookTLs | Where-Object { $wf.NotInRun -contains $_.TL })) {
                    $hit = 0
                    foreach ($a in $fileAsm) { foreach ($set in $other.SeqAssemblies.Values) { if ($set.Contains($a)) { $hit++; break } } }
                    if ($fileAsm.Count -gt 0 -and $hit -ge ($fileAsm.Count / 2)) {
                        Write-Log "  $hit of $($fileAsm.Count) assemblies in $missingTl are listed under $($other.TL) in the workbook. Fix the TL name in the workbook (Sheet1 header) and run again." "Yellow"
                    }
                }
            }
        }
        if ($wf.NotInRun.Count -gt 0) {
            Write-Log "In the workbook but not selected for this run (ignored): $($wf.NotInRun -join ', ')" "DarkGray"
        }
        $inFiles = @($masterData | ForEach-Object { "$($_.Assembly)".Trim() } | Where-Object { $_ } | Select-Object -Unique)
        $wanted = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($u in $workbookTLs) { foreach ($set in $u.SeqAssemblies.Values) { foreach ($a in $set) { [void]$wanted.Add($a) } } }
        $leftOut = @($inFiles | Where-Object { -not $wanted.Contains($_) })
        if ($leftOut.Count -gt 0) {
            Write-Log "$($leftOut.Count) assembly(ies) in the selected files are not in the workbook and are left out." "Yellow"
        }

        $whitelistResult = Apply-AssemblyWhitelist -MasterData $masterData -LaborData $laborData -AssemblyDrawings $assemblyDrawings -AssemblyListText $wf.Text
        if ($whitelistResult.Applied) {
            if ($whitelistResult.MasterData.Count -eq 0) {
                throw "None of the workbook's assemblies were found in the selected .kss files. Check that the right files are selected and the TL names in the workbook match."
            }
            $masterData = $whitelistResult.MasterData
            $laborData = $whitelistResult.LaborData
            $assemblyDrawings = $whitelistResult.AssemblyDrawings
            $usedWorkbookFilter = $true
            foreach ($x in $extraTLs) {
                $xAsm = @($x.SeqAssemblies.Values | ForEach-Object { $_ } | Sort-Object -Unique)
                $xMissing = @($xAsm | Where-Object { $whitelistResult.Missing -contains $_ })
                Write-Log "$($x.TL) (no .kss): $($xAsm.Count - $xMissing.Count) of $($xAsm.Count) assemblies found in the selected files." "Cyan"
                if ($xMissing.Count -gt 0) {
                    Write-Log "$($x.TL): NO .kss DATA for $($xMissing.Count) assembly(ies), so they are NOT in the output: $(($xMissing | Select-Object -First 15) -join ', ')$(if ($xMissing.Count -gt 15) { ' ...' }). Select the .kss that holds them." "Red"
                }
            }
        }
    }
}

if (-not $usedWorkbookFilter) {
    Write-Section "Assembly filter"
    Write-Host "  [N] No (default): include ALL assemblies from the selected files"
    Write-Host "  [Y] Yes: only the assemblies you list (REV runs, partial builds)"
    Write-Host ""
    $whitelistChoice = Read-Host "Limit the run to a specific assembly list? [Y]es / [N]o (default: No)"
    if ($whitelistChoice -match '^(y|yes)$') {
        Write-Host ""
        Write-Host "  How to write the list (commas, spaces or new lines all work):"
        Write-Host "    Plain list ........ 51328511 51318512"
        Write-Host "    With a TL ......... TL1296  51328511 51318512"
        Write-Host "    REV (R prefix) .... R51328511   replaces that part from earlier TLs"
        Write-Host "    TL order .......... 1_TL1301  2_TL1282  3_TL1296   (number sets the order)"
        Write-Host ""
        $whitelistText = Read-Host "Paste the list, or type @path.txt to load a file (Enter = use what is on the clipboard)"
        if ([string]::IsNullOrWhiteSpace($whitelistText)) {
            try {
                $whitelistText = Get-Clipboard -ErrorAction Stop
            }
            catch {
                $whitelistText = ""
            }
        }

        if (-not [string]::IsNullOrWhiteSpace($whitelistText)) {
            $whitelistResult = Apply-AssemblyWhitelist -MasterData $masterData -LaborData $laborData -AssemblyDrawings $assemblyDrawings -AssemblyListText $whitelistText
            if ($whitelistResult.Applied) {
                if ($whitelistResult.Missing.Count -gt 0 -and $whitelistResult.MasterData.Count -eq 0) {
                    throw "Assembly whitelist produced zero matching records. Check the filter values in '$whitelistText' or the source data."
                }
                $masterData = $whitelistResult.MasterData
                $laborData = $whitelistResult.LaborData
                $assemblyDrawings = $whitelistResult.AssemblyDrawings
            }
        }
        else {
            Write-Log "No assembly list entered; keeping all assemblies." "Yellow"
        }
    }
}

Write-Log "Filtered Detail Records: $($masterData.Count)" "Cyan"

# Check if REV assemblies exist and offer override option
$revAssemblies = @{}
$applyRevOverride = $true
if ($null -ne $whitelistResult -and $whitelistResult.Applied) {
    $revAssemblies = $whitelistResult.RevMap
}

if ($revAssemblies.Count -gt 0 -and $usedWorkbookFilter) {
    # REV columns (TLR####) in the workbook always replace the same assembly from earlier TLs; nothing to ask.
    Write-Log "REV assemblies from the workbook: $($revAssemblies.Count) (each replaces the same assembly from earlier TLs)." "Cyan"
}
elseif ($revAssemblies.Count -gt 0) {
    Write-Section "REV assemblies"
    Write-Host "  Found $($revAssemblies.Count) REV-marked assembly(ies): $($revAssemblies.Keys -join ', ')"
    Write-Host "  [Y] Yes (default): a REV assembly replaces the same part from earlier TLs"
    Write-Host "  [N] No: keep every version (the part shows once per TL)"
    Write-Host ""
    $revChoice = Read-Host "Apply REV overrides? [Y]es (default) / [N]o"
    $applyRevOverride = if ($revChoice -match '^(n|no)$') { $false } else { $true }
}

# Duplicate handling: merge identical marks across files, or keep each file's lines separate
$mergeDuplicates = $true
$sourceNames = @($masterData | ForEach-Object { $_.SourceFile } | Select-Object -Unique)
if ($sourceNames.Count -gt 1) {
    $spansFiles = { param($group) @($group.Group | ForEach-Object { $_.SourceFile } | Select-Object -Unique).Count -gt 1 }
    $sharedAssemblies = @($masterData | Group-Object Assembly | Where-Object { & $spansFiles $_ })
    $sharedMarks = @($masterData | Group-Object PartMark | Where-Object { & $spansFiles $_ })
    Write-Section "Duplicate parts across TLs"
    Write-Host "  Assemblies in more than one file: $($sharedAssemblies.Count)    Part marks in more than one file: $($sharedMarks.Count)"
    Write-Host "  [M] Merge (default): one row per part, quantities added (purchasing, full BOM)"
    Write-Host "  [S] Separate: one row per part per TL (comparing TLs, REV tracking)"
    Write-Host ""
    if ($updateMode -and $prevState -and $null -ne $prevState.Merge) {
        $mergeDuplicates = [bool]$prevState.Merge
        Write-Log "Same choice as the last build: $(if ($mergeDuplicates) { 'Merge' } else { 'Separate' })." "Gray"
    }
    else {
        $dupChoice = Read-Host "Duplicates across files: [M]erge (default) or [S]eparate?"
        if ($dupChoice -match '^\s*s') { $mergeDuplicates = $false }
    }

    if ($mergeDuplicates) {
        $conflicts = @($sharedMarks | Where-Object { @($_.Group | ForEach-Object { "$($_.Shape)|$($_.Size)|$($_.Grade)|$($_.Length)".ToLowerInvariant() } | Select-Object -Unique).Count -gt 1 })
        if ($conflicts.Count -gt 0) {
            $sample = ($conflicts | Select-Object -First 5 | ForEach-Object { $_.Name }) -join ', '
            Write-Log "WARNING: $($conflicts.Count) part mark(s) have different size/grade/length in different files but will be merged (e.g. $sample). Rerun with [S]eparate to keep them apart." "Yellow"
        }
    }
}

# Apply REV overrides to masterData (works in BOTH Merge and Separate modes)
if ($applyRevOverride -and $revAssemblies.Count -gt 0 -and $sourceNames.Count -gt 1) {
    $tlPattern = { param($name) if ($name -match '(?i)(?:(\d+)_)?TL[\s_-]?(\d+)') {
        [int]$Matches[2]
    } else { -1 } }

    $tlOrder = @{}
    foreach ($file in @($masterData | ForEach-Object { $_.SourceFile } | Select-Object -Unique)) {
        $tlNum = & $tlPattern $file
        $tlOrder[$file] = $tlNum
    }

    # A REV assembly keeps only the rows from the newest file that holds it; the older files' rows of that same assembly are dropped.
    # Every other assembly (and every row of a REV assembly in its newest file) is kept as is.
    $newestFile = @{}
    foreach ($g in ($masterData | Where-Object { $revAssemblies.ContainsKey($_.Assembly) } | Group-Object Assembly)) {
        $newestFile[$g.Name] = @($g.Group | ForEach-Object { [string]$_.SourceFile } | Select-Object -Unique |
            Sort-Object { $tlOrder[$_] } -Descending)[0]
    }
    $filteredData = [System.Collections.Generic.List[PSCustomObject]]::new()
    foreach ($item in $masterData) {
        if ($newestFile.ContainsKey($item.Assembly) -and [string]$item.SourceFile -ne $newestFile[$item.Assembly]) { continue }
        $filteredData.Add($item)
    }

    if ($filteredData.Count -lt $masterData.Count) {
        $removed = $masterData.Count - $filteredData.Count
        Write-Log "REV override: removed $removed record(s) of $($newestFile.Count) REV assembly(ies) from older TLs, keeping the newest version." "Green"
        $masterData = $filteredData
    }
}

$partGroupKeys = @(if ($mergeDuplicates) { 'PartMark' } else { 'SourceFile'; 'PartMark' })
$assemblyGroupKeys = @(if ($mergeDuplicates) { 'Assembly' } else { 'SourceFile'; 'Assembly' })

# REV deduplication: when parts appear in multiple TLs with "Separate" mode selected,
# keep only the highest-numbered (newest) TL version, with REV-marked assemblies taking priority
if (-not $mergeDuplicates -and $sourceNames.Count -gt 1) {
    # Get RevMap from whitelist result (if any)
    $revAssemblies = @{}
    if ($null -ne $whitelistResult -and $whitelistResult.Applied) {
        $revAssemblies = $whitelistResult.RevMap
    }

    # Extract TL number and manual sort order (e.g., "1_TL3" -> order=1, tlNum=3)
    $tlPattern = { param($name) if ($name -match '(?i)(?:(\d+)_)?TL[\s_-]?(\d+)') {
        $order = if ($Matches[1]) { [int]$Matches[1] } else { 999 }
        $tlNum = [int]$Matches[2]
        [PSCustomObject]@{ Order = $order; TlNum = $tlNum }
    } else { [PSCustomObject]@{ Order = 999; TlNum = -1 } } }

    $tlOrder = @{}
    foreach ($file in @($masterData | ForEach-Object { $_.SourceFile } | Select-Object -Unique)) {
        $result = & $tlPattern $file
        $tlOrder[$file] = $result
    }

    $dedupData = [System.Collections.Generic.List[PSCustomObject]]::new()
    $seenParts = @{}

    # Sort by: 1) manual order number, 2) TL number descending (newer first), 3) REV-marked assemblies last (override)
    $sortedItems = @($masterData | Sort-Object -Property @(
        @{ Expression = { $tlOrder[[string]$_.SourceFile].Order }; Ascending = $true },
        @{ Expression = { $tlOrder[[string]$_.SourceFile].TlNum }; Ascending = $false },
        @{ Expression = { if ($revAssemblies.ContainsKey($_.Assembly)) { 0 } else { 1 } }; Ascending = $true }
    ))

    foreach ($item in $sortedItems) {
        $partKey = "$($item.Assembly)|$($item.PartMark)"
        $isRevAssembly = $revAssemblies.ContainsKey($item.Assembly)

        if ($seenParts.ContainsKey($partKey)) {
            # If this item is marked as REV, replace the earlier version
            if ($isRevAssembly) {
                $idx = $dedupData.FindIndex({ param($x) "$($x.Assembly)|$($x.PartMark)" -eq $partKey })
                if ($idx -ge 0) {
                    $dedupData[$idx] = $item
                    $seenParts[$partKey] = $item.SourceFile
                }
            }
        } else {
            $seenParts[$partKey] = $item.SourceFile
            $dedupData.Add($item)
        }
    }

    if ($dedupData.Count -lt $masterData.Count) {
        $removed = $masterData.Count - $dedupData.Count
        Write-Log "REV deduplication: removed $removed duplicate part(s), keeping newest versions (REV-marked assemblies override earlier TL versions)." "Green"
        $masterData = $dedupData
    }
}

# Repackage the filtered combined pool into a clean KISS file with only selected assemblies.
$kssFilesInScope = $ExecutionContext.SessionState.PSVariable.GetValue('kssFiles', $null)
if ($null -ne $kssFilesInScope -and $kssFilesInScope.Count -gt 0) {
    $filteredKssOutput = Write-FilteredAssemblyKssFile -MasterData $masterData -AssemblyDrawings $assemblyDrawings -ProjectName $projectName -JobNumber $jobNumber -SourceFiles $kssFilesInScope -TLs $allTLs
    if ($filteredKssOutput) {
        Write-Log "Generated filtered KISS package: $filteredKssOutput" "Green"
        Add-OutputFile $filteredKssOutput
    }
}


# 3. EXCEL COM SETUP
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$excel.ScreenUpdating = $false
$excel.EnableEvents = $false
$workbook = $excel.Workbooks.Add()
# Speed: with automatic calculation every cell written re-runs the formulas that read it, which made a full job take over 20
# minutes. Calculation stays manual while the tabs are built and is run once just before the file is saved.
try { $excel.Calculation = -4135 } catch { }


# --- Per-assembly facts shared by the Master BOM columns, the Sequence Notes tab, the labels and the work orders ---
$allWorkbookTLs = @()
$script:ExceptionRows = @()
$script:ExceptionNotInRun = @()
$script:AsmExceptions = @{}
$asmRows = @()
$workOrderPages = @()
$sequenceNoteRows = @()
$asmByKey = @{}
if ($modeChoice -ne "2") {
    if ($requiredAssmPath) {
        $allWorkbookTLs = @($workbookTLs)        # already read before the assembly filter
    }
    $revAssemblies = @{}; $tlNames = @{}; $workOrderDue = @{}; $revisesByKey = @{}; $workOrderNotes = @{}
    foreach ($tlEntry in @($allWorkbookTLs | Sort-Object Number)) {
        $tlNames[[int]$tlEntry.Number] = $tlEntry.TL
        foreach ($seq in $tlEntry.Sequences) {
            $note = $tlEntry.SeqNotes[$seq]
            $due = if ($note -and $note.DueDate) { $note.DueDate } else { $tlEntry.DueDate }
            if ($due) { $workOrderDue["$([int]$tlEntry.Number)|$seq"] = $due }
            $coat = if ($note -and $note.Coating) { $note.Coating } else { $tlEntry.Coating }
            $expl = if ($note -and $note.Explanation) { $note.Explanation } else { "" }
            if (($coat -or $expl) -and -not $workOrderNotes.ContainsKey($seq)) { $workOrderNotes[$seq] = @{ Coating = $coat; Explanation = $expl } }
            if ($tlEntry.IsRev) {
                $hits = @(Get-RevisedTransmittals -Tl $tlEntry -AllTLs $allWorkbookTLs -Sequences @($seq) | ForEach-Object { $_.TL })
                if ($hits.Count -gt 0) { $revisesByKey["$([int]$tlEntry.Number)|$seq"] = $hits -join ", " }
            }
        }
        if ($tlEntry.IsRev) { foreach ($set in $tlEntry.SeqAssemblies.Values) { foreach ($asm in $set) { $revAssemblies[$asm] = [int]$tlEntry.Number } } }
    }
    $asmRows = @(Get-AssemblyRows -MasterData $masterData -RevAssemblies $revAssemblies)
    foreach ($r in $asmRows) { $asmByKey["$($r.TL)|$($r.Assembly)"] = $r }
    $workOrderPages = @(Get-WorkOrderPages -AssemblyRows $asmRows -SeqNotes $workOrderNotes -TlNames $tlNames -DueDates $workOrderDue -Revises $revisesByKey | Sort-Object TlNumber, Sequence)

    # One Sequence Notes row per placed transmittal + sequence: every work order, plus every Required Assm folder of this run.
    # Due date and paint/notes start from Required Assm (TL Notes tab); blank where there is nothing.
    $runNumbers = @($allTLs | ForEach-Object { [int]($_ -replace '\D', '0') })
    $seedByKey = [ordered]@{}
    foreach ($wo in $workOrderPages) {
        $seedByKey["$($wo.TL)|$($wo.Sequence)"] = [PSCustomObject]@{ TL = $wo.TL; TlNumber = $wo.TlNumber; Sequence = $wo.Sequence; IsRev = $wo.IsRev; Revises = $wo.Revises; DueDate = $wo.DueDate; Paint = $wo.Paint; Explanation = $wo.Explanation }
    }
    foreach ($tlEntry in $allWorkbookTLs) {
        if ($runNumbers.Count -gt 0 -and $runNumbers -notcontains $tlEntry.Number) { continue }
        foreach ($seq in $tlEntry.Sequences) {
            $note = $tlEntry.SeqNotes[$seq]
            $due = if ($note -and $note.DueDate) { $note.DueDate } else { $tlEntry.DueDate }
            $coat = if ($note -and $note.Coating) { $note.Coating } else { $tlEntry.Coating }
            $expl = if ($note -and $note.Explanation) { $note.Explanation } else { "" }
            $key = "$($tlEntry.TL)|$seq"
            $rev = if ($revisesByKey.ContainsKey("$([int]$tlEntry.Number)|$seq")) { $revisesByKey["$([int]$tlEntry.Number)|$seq"] } else { "" }
            $seedByKey[$key] = [PSCustomObject]@{ TL = $tlEntry.TL; TlNumber = $tlEntry.Number; Sequence = $seq; IsRev = $tlEntry.IsRev; Revises = $rev; DueDate = $due; Paint = $coat; Explanation = $expl }
        }
    }
    $sequenceNoteRows = @($seedByKey.Values | Sort-Object TlNumber, Sequence)

    # ASSM-specific exceptions (Required Assm "Exceptions" tab): split into those in this run and those not
    $exceptionMap = @{}
    if ($allWorkbookTLs.Count -gt 0 -and $allWorkbookTLs[0].Exceptions) { $exceptionMap = $allWorkbookTLs[0].Exceptions }
    $exceptionResult = Get-ExceptionRows -ExceptionMap $exceptionMap -AsmRows $asmRows -TlNames $tlNames -WorkbookTLs $allWorkbookTLs
    $script:ExceptionRows = @($exceptionResult.InRun)
    $script:ExceptionNotInRun = @($exceptionResult.NotInRun)
    $script:AsmExceptions = @{}
    foreach ($e in $script:ExceptionRows) { $script:AsmExceptions[$e.Assembly] = $e }
    if ($exceptionMap.Count -gt 0) {
        $byTl = @($script:ExceptionRows | Group-Object TL | Sort-Object Name | ForEach-Object { "$($_.Name) x$($_.Count)" })
        Write-Log "Exceptions tab: $($exceptionMap.Count) ASSM override(s); $($script:ExceptionRows.Count) in this run$(if ($byTl.Count) { ' (' + ($byTl -join ', ') + ')' })." "Green"
        if ($script:ExceptionNotInRun.Count -gt 0) {
            Write-Log "$($script:ExceptionNotInRun.Count) exception ASSM(s) are not in this run and were not applied: $((@($script:ExceptionNotInRun | ForEach-Object { "$($_.Assembly) ($($_.Why))" }) | Select-Object -First 8) -join '; ')$(if ($script:ExceptionNotInRun.Count -gt 8) { ' ...' })" "Yellow"
        }
        if ($allWorkbookTLs[0].ExceptionDuplicates.Count -gt 0) {
            Write-Log "Exceptions tab lists these ASSM more than once (the last row wins): $(($allWorkbookTLs[0].ExceptionDuplicates | Select-Object -Unique) -join ', ')" "Yellow"
        }
    }
}


# --- WHAT THE INPUTS SAY NOW (saved next to the workbook for the next update), and the update review ---
$settingsPm = "Tyler / Matt / Rob"
if ($modeChoice -ne "2") {
    $settingsNow = @(Get-SettingsList -Title $projectName.ToUpper() -CustomerJob $jobNumber -OurJob $ourJobNumber -Initials $issuedBy -ProjectManagers $settingsPm)
    $script:FreshSeeds = Get-FreshSeeds -SettingsList $settingsNow -SequenceRows $sequenceNoteRows -ExceptionRows $script:ExceptionRows
    if ($updateMode) {
        $stillRequired = [System.Collections.Generic.HashSet[string]]::new()
        foreach ($tlEntry in @($allWorkbookTLs)) { foreach ($set in $tlEntry.SeqAssemblies.Values) { foreach ($a in $set) { [void]$stillRequired.Add($a) } } }
        $missingAsm = if ($whitelistResult -and $whitelistResult.Applied) { @($whitelistResult.Missing) } else { @() }
        $newBomRows = @(Get-NewBomRows -MasterData $masterData -AsmByKey $asmByKey -TlNames $tlNames)
        $reviewLabel = (@($projectName, $(if ($ourJobNumber) { $ourJobNumber } else { $jobNumber })) | Where-Object { $_ }) -join " - "
        $review = Invoke-UpdateReview -Prev $prevBom -PrevState $prevState -NewRows $newBomRows -StillRequired $stillRequired -SettingsList $settingsNow `
            -SequenceRows $sequenceNoteRows -ExceptionRows $script:ExceptionRows -AsmRows $asmRows -TlNames $tlNames -KssFiles $kssFiles -KssNotes $kssNotes `
            -MissingAssemblies $missingAsm -ReportFolder (Get-Location).Path -JobLabel $reviewLabel
        if (-not $review.Proceed) {
            Write-Log "Stopped before building. Nothing was changed; the previous workbook is as it was." "Yellow"
            try { $workbook.Close($false); $excel.Quit() } catch { }
            return
        }
        $script:ExceptionRows = @($review.ExceptionRows)
        $script:AsmExceptions = @{}
        foreach ($e in $script:ExceptionRows) { $script:AsmExceptions[$e.Assembly] = $e }
        $script:UpdateStatus = $review.Status
        $script:UpdateSettingKeep = $review.SettingKeep
        $script:UpdateSchedDue = $review.SchedDue
        $script:UpdateLogRows = @($review.Log)
        if ($review.ReportPath) { Add-OutputFile $review.ReportPath }
    }
}


# --- TAB 1: MASTER BOM ---
Write-Log "Building Tab 1: Master BOM..."
$sheet1 = $workbook.Sheets.Item(1)
$sheet1.Name = "Master BOM"

$mHeaders = @("TL #", "Assembly", "Drawing", "MainMark", "PartMark", "Qty", "Category", "Shape", "Size", "Length", "Grade", "Description", "Unit Wt (lbs)", "Total Wt (lbs)", "Status", "SourceFile")
# Columns Q onward are appended so the fixed letters A-P that Statistics and the plate/profile tabs read never move.
# Assembly columns repeat on every part row of the assembly (filter on Assembly; do not SUM them over parts).
# Due Date and Paint / Notes are formulas into the Sequence Notes tab, where they are edited once per transmittal + sequence.
if ($modeChoice -ne "2") {
    $mHeaders += @("Sequence", "Transmittal", "Rev", "Revises", "Due Date", "Paint / Notes", "Asm Qty", "Asm Wt Ea (lbs)", "Asm Wt Total (lbs)", "Asm Length", "Asm Description", "Part Wt Ea (calc)", "Part Wt Total (calc)")
    # AD / AE: the assembly's explanation (exception override, else the sequence's) and an EXCEPTION flag; only when the run has exceptions
    if ($script:ExceptionRows.Count -gt 0) { $mHeaders += @("Explanation", "Exception") }
}
for ($c = 0; $c -lt $mHeaders.Count; $c++) { $sheet1.Cells.Item(1, $c + 1) = $mHeaders[$c] }

$mRows = $masterData.Count
$mData = New-Object "object[,]" $mRows, $mHeaders.Count

for ($i = 0; $i -lt $mRows; $i++) {
    $item = $masterData[$i]
    $dwg = if ($assemblyDrawings.ContainsKey($item.Assembly)) { $assemblyDrawings[$item.Assembly] } else { "-" }
    
    $mData[$i, 0]  = $item.TL
    $mData[$i, 1]  = $item.Assembly
    $mData[$i, 2]  = $dwg
    $mData[$i, 3]  = $item.MainMark
    $mData[$i, 4]  = $item.PartMark
    $mData[$i, 5]  = $item.Qty
    $mData[$i, 6]  = $item.Category
    $mData[$i, 7]  = $item.Shape
    $mData[$i, 8]  = $item.Size
    $mData[$i, 9]  = $item.Length
    $mData[$i, 10] = $item.Grade
    $mData[$i, 11] = $item.Description
    $mData[$i, 12] = $item.Weight
    $mData[$i, 13] = "=F$(2+$i)*M$(2+$i)"
    $mData[$i, 14] = "PENDING"
    if ($script:UpdateStatus) {
        $statusKey = "$($item.Assembly)|$($item.PartMark)"
        if ($script:UpdateStatus.ContainsKey($statusKey)) { $mData[$i, 14] = $script:UpdateStatus[$statusKey] }
    }
    $mData[$i, 15] = $item.SourceFile
    if ($modeChoice -ne "2") {
        $a = $asmByKey["$($item.TL)|$($item.Assembly)"]
        $r = 2 + $i
        $tlPlaced = if ($a -and $tlNames.ContainsKey($a.TlNumber)) { $tlNames[$a.TlNumber] } elseif ($a) { "TL$($a.TlNumber)" } else { "$($item.TL)" }
        $seq = if ($a) { $a.Sequence } else { "$($item.Assembly)".Substring(0, [Math]::Min(4, "$($item.Assembly)".Length)) }
        $mData[$i, 16] = $seq
        $mData[$i, 17] = $tlPlaced
        $mData[$i, 18] = if ($tlPlaced -like 'TLR*') { "REV" } else { "" }
        $mData[$i, 19] = if ($revisesByKey.ContainsKey("$($a.TlNumber)|$seq")) { $revisesByKey["$($a.TlNumber)|$seq"] } else { "" }
        if ($a) {
            $mData[$i, 22] = $a.Qty
            $mData[$i, 23] = [Math]::Round($a.WeightEach, 2)
            $mData[$i, 24] = [Math]::Round($a.WeightTotal, 2)
            $mData[$i, 25] = $a.Length
            $mData[$i, 26] = $a.Description
        }
        $partWt = Get-KssPartWeight $item.Shape $item.Size $item.Length $item.Qty
        $partQty = [double]$item.Qty
        $mData[$i, 27] = if ($partQty -gt 0) { [Math]::Round($partWt / $partQty, 2) } else { 0 }
        $mData[$i, 28] = [Math]::Round($partWt, 2)
    }
}

if ($modeChoice -ne "2") { $sheet1.Range("Q2:T$($mRows + 1)").NumberFormat = "@" }   # before the write, so sequence 1234 stays text like the lookup keys
$sheet1.Range("A2").Resize($mRows, $mHeaders.Count).Value2 = $mData
$sheet1.Range("M2:N$($mRows + 1)").NumberFormat = "#,##0.00"
if ($modeChoice -ne "2") {
    $sheet1.Range("X2:Y$($mRows + 1)").NumberFormat = "#,##0.00"
    $sheet1.Range("AB2:AC$($mRows + 1)").NumberFormat = "#,##0.00"
}

if ($modeChoice -ne "2") {
    Write-Log "Building Sequence Notes tab (due date and paint/notes per transmittal and sequence)..."
    [void](Add-SequenceNotesSheet -Workbook $workbook -Rows $sequenceNoteRows)
    if ($script:ExceptionRows.Count -gt 0 -or $script:ExceptionNotInRun.Count -gt 0) {
        Write-Log "Building Assembly Exceptions tab ($($script:ExceptionRows.Count) ASSM in this run)..."
        [void](Add-AssemblyExceptionsSheet -Workbook $workbook -Rows $script:ExceptionRows -NotInRun $script:ExceptionNotInRun)
        Add-SequenceNotesExceptionColumns -Workbook $workbook -RowCount @($sequenceNoteRows).Count
    }
    # Due Date / Paint / Notes read the Sequence Notes tab. Written after the tab exists but before the BOM table is created:
    # a formula typed into an existing table column is stored as an external link to a missing workbook.
    $seqKeyExpr = '$R2&"|"&$Q2'
    if ($script:ExceptionRows.Count -gt 0) {
        # an assembly with an exception takes its effective paint / due / explanation (Assembly Exceptions tab); every other assembly follows its folder
        $asmKeyExpr = '$B2&""'
        $sheet1.Range("U2:U$($mRows + 1)").Formula = "=IFERROR(INDEX(Exc_Due,MATCH($asmKeyExpr,Exc_Key,0))&`"`"," + (Get-SeqNoteRef "F" $seqKeyExpr) + ")"
        $sheet1.Range("V2:V$($mRows + 1)").Formula = "=IFERROR(INDEX(Exc_Paint,MATCH($asmKeyExpr,Exc_Key,0))&`"`"," + (Get-SeqNoteRef "G" $seqKeyExpr) + ")"
        $sheet1.Range("AD2:AD$($mRows + 1)").Formula = "=IFERROR(INDEX(Exc_Expl,MATCH($asmKeyExpr,Exc_Key,0))&`"`"," + (Get-SeqNoteRef "J" $seqKeyExpr) + ")"
        $sheet1.Range("AE2:AE$($mRows + 1)").Formula = "=IF(" + (Get-ExcRef "Status" $asmKeyExpr) + "=`"Exception set`",`"EXCEPTION`",`"`")"
    }
    else {
        $sheet1.Range("U2:U$($mRows + 1)").Formula = "=" + (Get-SeqNoteRef "F" $seqKeyExpr)
        $sheet1.Range("V2:V$($mRows + 1)").Formula = "=" + (Get-SeqNoteRef "G" $seqKeyExpr)
    }
}

$mRange = $sheet1.Range($sheet1.Cells.Item(1, 1), $sheet1.Cells.Item($mRows + 1, $mHeaders.Count))
$mTable = $sheet1.ListObjects.Add(1, $mRange, $null, 1)
$mTable.Name = "MasterBOMTable"
$mTable.TableStyle = "TableStyleMedium2"
$mTable.ShowTotals = $true
$mRange.EntireColumn.AutoFit()
$sheet1.Activate()
if ($modeChoice -ne "2" -and $mRows -gt 0) {
    # Revision highlight: the TL # / Assembly / Transmittal cells of a row turn amber when the assembly is a REV (TLR column) or
    # already appears on a row of an earlier transmittal. Live conditional format, so it follows edits to the table.
    try {
        $lastR = $mRows + 1
        $sheet1.Range("A2").Select() | Out-Null     # relative references in a conditional format are read from the active cell
        $trk = 'IFERROR(--MID(SUBSTITUTE(UPPER({0}),"TLR","TL"),3,9),0)'
        $revFormula = '=OR($S2="REV",SUMPRODUCT(($B$2:$B${0}=$B2)*(' -f $lastR
        $revFormula += ($trk -f ('$R$2:$R$' + $lastR)) + '<' + ($trk -f '$R2') + '))>0)'
        $revRange = $sheet1.Range("A2:B$lastR,R2:R$lastR")
        $revCf = $revRange.FormatConditions.Add(2, 0, $revFormula)
        $revCf.Interior.Color = Get-OleColor 255 217 102
        $revCf.Font.Color = Get-OleColor 156 87 0
        $revCf.Font.Bold = $true
    }
    catch { Write-Log "Could not add the revision highlight to the Master BOM: $($_.Exception.Message)" "Yellow" }
}
$excel.ActiveWindow.SplitRow = 1
$excel.ActiveWindow.FreezePanes = $true


# --- TAB 2: PLATES, SHEETMETAL & BENT PLATES ---
$sheet2 = $workbook.Sheets.Add([Type]::Missing, $workbook.Sheets.Item($workbook.Sheets.Count))
$plateGroups = $masterData | Where-Object { $_.Category -eq "Plate" } | Group-Object -Property $partGroupKeys

if ($plateGroups.Count -gt 0) {
    Write-Log "Building Tab 2: Plates & Sheets Nesting..."
    $sheet2.Name = "Plates & Sheets (PL-SHT-BPL)"

    $pHeaders = @("TL #", "Shape", "PartMark", "Thickness - Part", "Total Qty", "Size", "Length", "Grade", "Description", "Unit Wt (lbs)", "Total Wt (lbs)", "SourceFile", "Used In Assemblies")
    for ($c = 0; $c -lt $pHeaders.Count; $c++) { $sheet2.Cells.Item(1, $c + 1) = $pHeaders[$c] }

    $rolledPlates = @($(foreach ($g in $plateGroups) {
        $first = $g.Group[0]
        [PSCustomObject]@{
            Shape       = $first.Shape
            PartMark    = $first.PartMark
            TotalQty    = ($g.Group | Measure-Object -Property Qty -Sum).Sum
            Size        = $first.Size
            Length      = $first.Length
            Grade       = $first.Grade
            Description = $first.Description
            Weight      = $first.Weight
            SourceFile  = ($g.Group | ForEach-Object { $_.SourceFile } | Select-Object -Unique) -join ', '
            Assemblies  = ($g.Group.Assembly | Select-Object -Unique) -join ', '
            TL          = ($g.Group | ForEach-Object { $_.TL } | Where-Object { $_ } | Select-Object -Unique) -join ', '
        }
    }) | Sort-Object Shape, Size, Grade, Length)

    $pCount = $rolledPlates.Count
    $pData = New-Object "object[,]" $pCount, $pHeaders.Count

    for ($i = 0; $i -lt $pCount; $i++) {
        $r = $rolledPlates[$i]
        $rowNum = $i + 2
        $decThick = Get-DecimalThickness $r.Size
        $thickPartStr = "$(Format-DecimalThickness $decThick) - $($r.PartMark)"

        $pData[$i, 0]  = $r.TL
        $pData[$i, 1]  = $r.Shape
        $pData[$i, 2]  = $r.PartMark
        $pData[$i, 3]  = $thickPartStr
        $pData[$i, 4]  = $r.TotalQty
        $pData[$i, 5]  = $r.Size
        $pData[$i, 6]  = $r.Length
        $pData[$i, 7]  = $r.Grade
        $pData[$i, 8]  = $r.Description
        $pData[$i, 9]  = $r.Weight
        $pData[$i, 10] = "=E$rowNum*J$rowNum"
        $pData[$i, 11] = $r.SourceFile
        $pData[$i, 12] = $r.Assemblies
    }

    $sheet2.Range("A2").Resize($pCount, $pHeaders.Count).Value2 = $pData
    $sheet2.Range("J2:K$($pCount + 1)").NumberFormat = "#,##0.00"

    $pRange = $sheet2.Range($sheet2.Cells.Item(1, 1), $sheet2.Cells.Item($pCount + 1, $pHeaders.Count))
    $pTable = $sheet2.ListObjects.Add(1, $pRange, $null, 1)
    $pTable.Name = "PlatesNestingTable"
    $pTable.TableStyle = "TableStyleMedium2"
    $pTable.ShowTotals = $true
    
    $pTable.ListColumns.Item("Total Qty").TotalsCalculation = 1
    $pTable.ListColumns.Item("Total Wt (lbs)").TotalsCalculation = 1
    $pRange.EntireColumn.AutoFit()
    $sheet2.Columns.Item(13).WrapText = $false
    $sheet2.Columns.Item(13).ColumnWidth = 35

    $sheet2.Activate()
    $excel.ActiveWindow.SplitRow = 1
    $excel.ActiveWindow.FreezePanes = $true
} else {
    $sheet2.Name = "Plates & Sheets"
    $sheet2.Cells.Item(1,1) = "No Plate Data Found"
}


# --- TAB 3: STRUCTURAL PROFILES ---
$sheet3 = $workbook.Sheets.Add([Type]::Missing, $workbook.Sheets.Item($workbook.Sheets.Count))
$profileGroups = $masterData | Where-Object { $_.Category -eq "Profile" } | Group-Object -Property $partGroupKeys

if ($profileGroups.Count -gt 0) {
    Write-Log "Building Tab 3: Structural Profiles Nesting..."
    $sheet3.Name = "Profiles (W-HSS-L)"

    $prHeaders = @("TL #", "Shape", "PartMark", "Total Qty", "Size", "Length", "Grade", "Description", "Unit Wt (lbs)", "Total Wt (lbs)", "SourceFile", "Used In Assemblies")
    for ($c = 0; $c -lt $prHeaders.Count; $c++) { $sheet3.Cells.Item(1, $c + 1) = $prHeaders[$c] }

    $rolledProfiles = @($(foreach ($g in $profileGroups) {
        $first = $g.Group[0]
        [PSCustomObject]@{
            Shape       = $first.Shape
            PartMark    = $first.PartMark
            TotalQty    = ($g.Group | Measure-Object -Property Qty -Sum).Sum
            Size        = $first.Size
            Length      = $first.Length
            Grade       = $first.Grade
            Description = $first.Description
            Weight      = $first.Weight
            SourceFile  = ($g.Group | ForEach-Object { $_.SourceFile } | Select-Object -Unique) -join ', '
            Assemblies  = ($g.Group.Assembly | Select-Object -Unique) -join ', '
            TL          = ($g.Group | ForEach-Object { $_.TL } | Where-Object { $_ } | Select-Object -Unique) -join ', '
        }
    }) | Sort-Object Shape, Size, Length)

    $prCount = $rolledProfiles.Count
    $prData = New-Object "object[,]" $prCount, $prHeaders.Count

    for ($i = 0; $i -lt $prCount; $i++) {
        $r = $rolledProfiles[$i]
        $rowNum = $i + 2

        $prData[$i, 0]  = $r.TL
        $prData[$i, 1]  = $r.Shape
        $prData[$i, 2]  = $r.PartMark
        $prData[$i, 3]  = $r.TotalQty
        $prData[$i, 4]  = $r.Size
        $prData[$i, 5]  = $r.Length
        $prData[$i, 6]  = $r.Grade
        $prData[$i, 7]  = $r.Description
        $prData[$i, 8]  = $r.Weight
        $prData[$i, 9]  = "=D$rowNum*I$rowNum"
        $prData[$i, 10] = $r.SourceFile
        $prData[$i, 11] = $r.Assemblies
    }

    $sheet3.Range("A2").Resize($prCount, $prHeaders.Count).Value2 = $prData
    $sheet3.Range("I2:J$($prCount + 1)").NumberFormat = "#,##0.00"

    $prRange = $sheet3.Range($sheet3.Cells.Item(1, 1), $sheet3.Cells.Item($prCount + 1, $prHeaders.Count))
    $prTable = $sheet3.ListObjects.Add(1, $prRange, $null, 1)
    $prTable.Name = "ProfilesNestingTable"
    $prTable.TableStyle = "TableStyleMedium2"
    $prTable.ShowTotals = $true
    
    $prTable.ListColumns.Item("Total Qty").TotalsCalculation = 1
    $prTable.ListColumns.Item("Total Wt (lbs)").TotalsCalculation = 1
    $prRange.EntireColumn.AutoFit()
    $sheet3.Columns.Item(12).WrapText = $false
    $sheet3.Columns.Item(12).ColumnWidth = 35

    $sheet3.Activate()
    $excel.ActiveWindow.SplitRow = 1
    $excel.ActiveWindow.FreezePanes = $true
} else {
    $sheet3.Name = "Profiles"
    $sheet3.Cells.Item(1,1) = "No Structural Profile Data Found"
}


# --- TAB 4: HARDWARE & FASTENERS (BOLTS, NUTS, WASHERS, ANCHORS) ---
$sheet4 = $workbook.Sheets.Add([Type]::Missing, $workbook.Sheets.Item($workbook.Sheets.Count))
$hardwareGroups = $masterData | Where-Object { $_.Category -eq "Hardware" } | Group-Object -Property ($partGroupKeys + @('Size', 'Description'))

if ($hardwareGroups.Count -gt 0) {
    Write-Log "Building Tab 4: Hardware & Fastener Takeoff..."
    $sheet4.Name = "Hardware & Fasteners"

    $hHeaders = @("TL #", "Fastener / Item Mark", "Type / Shape", "Size / Spec", "Grade", "Total Qty", "Location / Notes", "Description", "Unit Wt (lbs)", "Total Wt (lbs)", "SourceFile", "Used In Assemblies")
    for ($c = 0; $c -lt $hHeaders.Count; $c++) { $sheet4.Cells.Item(1, $c + 1) = $hHeaders[$c] }

    $rolledHardware = @($(foreach ($g in $hardwareGroups) {
        $first = $g.Group[0]
        [PSCustomObject]@{
            PartMark    = $first.PartMark
            Shape       = $first.Shape
            Size        = $first.Size
            Grade       = $first.Grade
            TotalQty    = ($g.Group | Measure-Object -Property Qty -Sum).Sum
            Description = $first.Description
            Finish      = $first.Finish
            Weight      = $first.Weight
            SourceFile  = ($g.Group | ForEach-Object { $_.SourceFile } | Select-Object -Unique) -join ', '
            Assemblies  = ($g.Group.Assembly | Select-Object -Unique) -join ', '
            TL          = ($g.Group | ForEach-Object { $_.TL } | Where-Object { $_ } | Select-Object -Unique) -join ', '
        }
    }) | Sort-Object Shape, Size, PartMark)

    $hCount = $rolledHardware.Count
    $hData = New-Object "object[,]" $hCount, $hHeaders.Count

    for ($i = 0; $i -lt $hCount; $i++) {
        $r = $rolledHardware[$i]
        $rowNum = $i + 2

        $hData[$i, 0]  = $r.TL
        $hData[$i, 1]  = $r.PartMark
        $hData[$i, 2]  = $r.Shape
        $hData[$i, 3]  = $r.Size
        $hData[$i, 4]  = $r.Grade
        $hData[$i, 5]  = $r.TotalQty
        $hData[$i, 6]  = if ($r.Description) { $r.Description } else { $r.Finish }
        $hData[$i, 7]  = "$($r.Shape) $($r.Size)"
        $hData[$i, 8]  = $r.Weight
        $hData[$i, 9]  = "=F$rowNum*I$rowNum"
        $hData[$i, 10] = $r.SourceFile
        $hData[$i, 11] = $r.Assemblies
    }

    $sheet4.Range("A2").Resize($hCount, $hHeaders.Count).Value2 = $hData
    $sheet4.Range("I2:J$($hCount + 1)").NumberFormat = "#,##0.00"

    $hRange = $sheet4.Range($sheet4.Cells.Item(1, 1), $sheet4.Cells.Item($hCount + 1, $hHeaders.Count))
    $hTable = $sheet4.ListObjects.Add(1, $hRange, $null, 1)
    $hTable.Name = "HardwareTakeoffTable"
    $hTable.TableStyle = "TableStyleMedium2"
    $hTable.ShowTotals = $true
    
    $hTable.ListColumns.Item("Total Qty").TotalsCalculation = 1
    $hTable.ListColumns.Item("Total Wt (lbs)").TotalsCalculation = 1
    $hRange.EntireColumn.AutoFit()
    $sheet4.Columns.Item(12).WrapText = $false
    $sheet4.Columns.Item(12).ColumnWidth = 35

    $sheet4.Activate()
    $excel.ActiveWindow.SplitRow = 1
    $excel.ActiveWindow.FreezePanes = $true
} else {
    $sheet4.Name = "Hardware & Fasteners"
    $sheet4.Cells.Item(1,1) = "No Hardware or Fastener Data Found"
}


# --- TAB 5: SHOP ASSEMBLY BREAKDOWN ---
Write-Log "Building Tab 5: Shop Assembly Breakdown..."
$sheet5 = $workbook.Sheets.Add([Type]::Missing, $workbook.Sheets.Item($workbook.Sheets.Count))
$sheet5.Name = "Shop Assemblies"

$aRow = 1
$groupedAssms = $masterData | Group-Object -Property $assemblyGroupKeys | Sort-Object { $_.Group[0].Assembly }

foreach ($g in $groupedAssms) {
    $assmName = $g.Group[0].Assembly
    $dwgNo = if ($assemblyDrawings.ContainsKey($assmName)) { $assemblyDrawings[$assmName] } else { "-" }
    $sourceFiles = @($g.Group | ForEach-Object { $_.SourceFile } | Select-Object -Unique)
    $sourceText = if ($sourceFiles.Count -gt 0) { ($sourceFiles -join ', ') } else { "-" }
    $tlText = (($g.Group | ForEach-Object { $_.TL } | Where-Object { $_ } | Select-Object -Unique) -join ', ')
    if ($revAssemblies -and $revAssemblies.ContainsKey("$assmName")) { $tlText += " (REV TLR$($revAssemblies["$assmName"]))" }
    $varianceNote = ""
    $hasVariance = $false
    $distinctSpecRows = @()
    $variantSources = @()
    if ($sourceFiles.Count -gt 1) {
        $partMarkVarianceGroups = @($g.Group | Group-Object -Property PartMark | Where-Object {
            $markFiles = @($_.Group | ForEach-Object { $_.SourceFile } | Select-Object -Unique)
            $markFiles.Count -gt 1 -and (@($_.Group | ForEach-Object { "$($_.Shape)|$($_.Size)|$($_.Grade)|$($_.Length)|$($_.Description)|$($_.Qty)".ToLowerInvariant() } | Select-Object -Unique).Count -gt 1)
        })
        $hasVariance = ($partMarkVarianceGroups.Count -gt 0)

        if ($hasVariance) {
            $distinctSpecRows = @($partMarkVarianceGroups | ForEach-Object { $_.Group | ForEach-Object { "$($_.Shape)|$($_.Size)|$($_.Grade)|$($_.Length)|$($_.Description)" } } | Select-Object -Unique)
            $varianceNote = "VARIANCE: part definition differs across KSS files. " + (($distinctSpecRows | Select-Object -First 3) -join '; ')
            Write-Log "Assembly $assmName appears in multiple KSS files with different definitions: $sourceText | $varianceNote" "Yellow"
            $canonicalSource = @($sourceFiles | Sort-Object) | Select-Object -First 1
            if ($canonicalSource) {
                $variantSources = @($sourceFiles | Sort-Object | Select-Object -Unique | Where-Object { $_ -ne $canonicalSource })
            }
        }
        else {
            $varianceNote = "KSS sources match across files: $sourceText"
        }
    }
    
    $sheet5.Cells.Item($aRow, 1) = "ASSEMBLY: $assmName"
    $sheet5.Cells.Item($aRow, 2) = "DRAWING: $dwgNo"
    $sheet5.Cells.Item($aRow, 3) = "TOTAL PARTS: $($g.Group.Count)"
    $sheet5.Cells.Item($aRow, 4) = "TL #: $tlText"
    $sheet5.Cells.Item($aRow, 5) = "KSS FILES: $sourceText"
    $sheet5.Cells.Item($aRow, 8) = if ($varianceNote) { $varianceNote } else { "KSS FILES MATCH ACROSS FILES" }
    
    $bannerRange = $sheet5.Range("A$aRow", "I$aRow")
    $bannerRange.Interior.Color = Get-OleColor 31 78 120
    $bannerRange.Font.Color = Get-OleColor 255 255 255
    $bannerRange.Font.Bold = $true

    if ($variantSources.Count -gt 0) {
        $variantBlockIndex = 0
        foreach ($variantSource in $variantSources) {
            $variantBlockIndex++
            $variantBannerStartCol = 11 + (($variantBlockIndex - 1) * 10)
            $variantBannerEndCol = $variantBannerStartCol + 8
            $variantBannerRange = $sheet5.Range($sheet5.Cells.Item($aRow, $variantBannerStartCol), $sheet5.Cells.Item($aRow, $variantBannerEndCol))
            $sheet5.Cells.Item($aRow, $variantBannerStartCol) = "ASSEMBLY: $assmName"
            $sheet5.Cells.Item($aRow, $variantBannerStartCol + 1) = "DRAWING: $dwgNo"
            $sheet5.Cells.Item($aRow, $variantBannerStartCol + 2) = "TOTAL PARTS: $($g.Group.Count)"
            $sheet5.Cells.Item($aRow, $variantBannerStartCol + 3) = "TL #: $tlText"
            $sheet5.Cells.Item($aRow, $variantBannerStartCol + 4) = "KSS FILES: $sourceText"
            $sheet5.Cells.Item($aRow, $variantBannerStartCol + 7) = if ($varianceNote) { $varianceNote } else { "KSS FILES MATCH ACROSS FILES" }
            $variantBannerRange.Interior.Color = Get-OleColor 31 78 120
            $variantBannerRange.Font.Color = Get-OleColor 255 255 255
            $variantBannerRange.Font.Bold = $true
        }
    }
    $aRow++

    $subHeaders = @("TL #", "PartMark", "Qty", "Category", "Shape", "Size", "Length", "Grade", "Description")
    for ($sc = 0; $sc -lt $subHeaders.Count; $sc++) {
        $sheet5.Cells.Item($aRow, $sc + 1) = $subHeaders[$sc]
    }
    $sheet5.Range("A$aRow", "I$aRow").Font.Bold = $true
    $sheet5.Range("A$aRow", "I$aRow").Interior.Color = Get-OleColor 220 225 230

    if ($variantSources.Count -gt 0) {
        $variantBlockIndex = 0
        foreach ($variantSource in $variantSources) {
            $variantBlockIndex++
            $variantHeaderStartCol = 11 + (($variantBlockIndex - 1) * 10)
            $variantHeaderEndCol = $variantHeaderStartCol + 8
            $variantHeaderRange = $sheet5.Range($sheet5.Cells.Item($aRow, $variantHeaderStartCol), $sheet5.Cells.Item($aRow, $variantHeaderEndCol))
            for ($sc = 0; $sc -lt $subHeaders.Count; $sc++) {
                $sheet5.Cells.Item($aRow, $variantHeaderStartCol + $sc) = $subHeaders[$sc]
            }
            $variantHeaderRange.Font.Bold = $true
            $variantHeaderRange.Interior.Color = Get-OleColor 220 225 230
        }
    }
    $aRow++

    $displayGroup = @($g.Group)
    $canonicalSource = $null
    if ($sourceFiles.Count -gt 1) {
        $canonicalSource = @($sourceFiles | Sort-Object) | Select-Object -First 1
        if ($canonicalSource) {
            $displayGroup = @($g.Group | Where-Object { $_.SourceFile -eq $canonicalSource })
        }
    }
    if ($displayGroup.Count -eq 0) { $displayGroup = @($g.Group) }

    if ($variantSources.Count -eq 0 -and $displayGroup.Count -gt 0) {
        # No variant columns: write the whole block in one call instead of nine calls per part
        $blk = New-Object 'object[,]' $displayGroup.Count, 9
        for ($bi = 0; $bi -lt $displayGroup.Count; $bi++) {
            $bp = $displayGroup[$bi]
            $blk[$bi, 0] = $bp.TL; $blk[$bi, 1] = $bp.PartMark; $blk[$bi, 2] = $bp.Qty; $blk[$bi, 3] = $bp.Category; $blk[$bi, 4] = $bp.Shape
            $blk[$bi, 5] = $bp.Size; $blk[$bi, 6] = $bp.Length; $blk[$bi, 7] = $bp.Grade; $blk[$bi, 8] = $bp.Description
        }
        $sheet5.Range($sheet5.Cells.Item($aRow, 1), $sheet5.Cells.Item($aRow + $displayGroup.Count - 1, 9)).Value2 = $blk
        $aRow += $displayGroup.Count
        $displayGroup = @()
    }
    foreach ($p in $displayGroup) {
        $sheet5.Cells.Item($aRow, 1) = $p.TL
        $sheet5.Cells.Item($aRow, 2) = $p.PartMark
        $sheet5.Cells.Item($aRow, 3) = $p.Qty
        $sheet5.Cells.Item($aRow, 4) = $p.Category
        $sheet5.Cells.Item($aRow, 5) = $p.Shape
        $sheet5.Cells.Item($aRow, 6) = $p.Size
        $sheet5.Cells.Item($aRow, 7) = $p.Length
        $sheet5.Cells.Item($aRow, 8) = $p.Grade
        $sheet5.Cells.Item($aRow, 9) = $p.Description

        if ($variantSources.Count -gt 0) {
            $variantCounter = 0
            foreach ($variantSource in $variantSources) {
                $variantCounter++
                $variantRows = @($g.Group | Where-Object { $_.SourceFile -eq $variantSource } | Sort-Object PartMark)
                $variantMatch = $variantRows | Where-Object { $_.PartMark -eq $p.PartMark } | Select-Object -First 1
                if (-not $variantMatch) { $variantMatch = $variantRows | Select-Object -First 1 }

                $compareStartCol = 11 + (($variantCounter - 1) * 10)
                $compareEndCol = $compareStartCol + 8
                $leftCols = @("B", "C", "D", "E", "F", "G", "H", "I")
                $compareCols = @()
                for ($cc = $compareStartCol; $cc -le $compareEndCol; $cc++) {
                    $compareCols += Get-ExcelColumnLetter($cc)
                }
                $compareValueCols = @($compareCols[1..8])

                $sheet5.Cells.Item($aRow, $compareStartCol) = if ($variantMatch) { $variantMatch.TL } else { "NO MATCH" }
                $sheet5.Cells.Item($aRow, $compareStartCol + 1) = if ($variantMatch) { $variantMatch.PartMark } else { "-" }
                $sheet5.Cells.Item($aRow, $compareStartCol + 2) = if ($variantMatch) { $variantMatch.Qty } else { "-" }
                $sheet5.Cells.Item($aRow, $compareStartCol + 3) = if ($variantMatch) { $variantMatch.Category } else { "-" }
                $sheet5.Cells.Item($aRow, $compareStartCol + 4) = if ($variantMatch) { $variantMatch.Shape } else { "-" }
                $sheet5.Cells.Item($aRow, $compareStartCol + 5) = if ($variantMatch) { $variantMatch.Size } else { "-" }
                $sheet5.Cells.Item($aRow, $compareStartCol + 6) = if ($variantMatch) { $variantMatch.Length } else { "-" }
                $sheet5.Cells.Item($aRow, $compareStartCol + 7) = if ($variantMatch) { $variantMatch.Grade } else { "-" }
                $sheet5.Cells.Item($aRow, $compareStartCol + 8) = if ($variantMatch) { $variantMatch.Description } else { "-" }

                $compareRange = $sheet5.Range($sheet5.Cells.Item($aRow, $compareStartCol), $sheet5.Cells.Item($aRow, $compareEndCol))
                $compareRange.Interior.Color = Get-OleColor 255 255 255
                $compareRange.Font.Color = Get-OleColor 44 62 80
                $compareRange.Borders.LineStyle = 1
                $compareRange.Borders.Weight = 2
                $compareRange.Borders.Color = Get-OleColor 200 200 200

                $formulaParts = @()
                for ($idx = 0; $idx -lt $leftCols.Count; $idx++) {
                    $formulaParts += '$' + $leftCols[$idx] + '$' + $aRow + '=$' + $compareValueCols[$idx] + '$' + $aRow
                }

                $matchCondition = "AND(" + ($formulaParts -join ',') + ")"
                $matchFormula = "=" + $matchCondition
                $matchFormat = $compareRange.FormatConditions.Add(2, 0, $matchFormula)
                $matchFormat.Interior.Color = Get-OleColor 198 239 206
                $matchFormat.Font.Color = Get-OleColor 0 97 0
                $matchFormat.Font.Bold = $true

                $diffFormula = "=NOT(" + $matchCondition + ")"
                $diffFormat = $compareRange.FormatConditions.Add(2, 0, $diffFormula)
                $diffFormat.Interior.Color = Get-OleColor 255 199 206
                $diffFormat.Font.Color = Get-OleColor 128 0 0
                $diffFormat.Font.Bold = $true
            }
        }

        $aRow++
    }
    $aRow++
}
$sheet5.Columns.AutoFit()
if ($aRow -gt 2) {
    # Revision highlight: an assembly banner whose "TL #:" list names more than one transmittal, or ends "(REV TLR....)", turns amber
    try {
        $sheet5.Activate()
        $sheet5.Range("A1").Select() | Out-Null
        $shopCf = $sheet5.Range("D1:D$aRow").FormatConditions.Add(2, 0, '=AND(LEFT($A1,9)="ASSEMBLY:",OR(ISNUMBER(SEARCH(",",$D1)),ISNUMBER(SEARCH("(REV",$D1))))')
        $shopCf.Interior.Color = Get-OleColor 255 217 102
        $shopCf.Font.Color = Get-OleColor 156 87 0
        $shopCf.Font.Bold = $true
    }
    catch { Write-Log "Could not add the revision highlight to Shop Assemblies: $($_.Exception.Message)" "Yellow" }
}


# --- TAB 6: LABOR & WELD BREAKDOWN (HOLES, CUTS, WELDS) ---
$sheet6 = $workbook.Sheets.Add([Type]::Missing, $workbook.Sheets.Item($workbook.Sheets.Count))
$sheet6.Name = "Labor & Weld Operations"

if ($laborData.Count -gt 0) {
    Write-Log "Building Tab 6: Labor & Weld Operations Breakdown..."
    $lHeaders = @("TL #", "Assembly", "PartMark", "Labor Type", "Qty", "Size 1 / Diameter", "Size 2 / Thickness", "Notes / Profile", "Source File")
    for ($c = 0; $c -lt $lHeaders.Count; $c++) { $sheet6.Cells.Item(1, $c + 1) = $lHeaders[$c] }

    $lRows = $laborData.Count
    $lDataArr = New-Object "object[,]" $lRows, $lHeaders.Count

    for ($i = 0; $i -lt $lRows; $i++) {
        $item = $laborData[$i]
        $lDataArr[$i, 0] = $item.TL
        $lDataArr[$i, 1] = $item.Assembly
        $lDataArr[$i, 2] = $item.PartMark
        $lDataArr[$i, 3] = $item.LaborType
        $lDataArr[$i, 4] = $item.Qty
        $lDataArr[$i, 5] = $item.Size1
        $lDataArr[$i, 6] = $item.Size2
        $lDataArr[$i, 7] = $item.Notes
        $lDataArr[$i, 8] = $item.SourceFile
    }

    $sheet6.Range("A2").Resize($lRows, $lHeaders.Count).Value2 = $lDataArr
    $lRange = $sheet6.Range($sheet6.Cells.Item(1, 1), $sheet6.Cells.Item($lRows + 1, $lHeaders.Count))
    $lTable = $sheet6.ListObjects.Add(1, $lRange, $null, 1)
    $lTable.Name = "LaborOperationsTable"
    $lTable.TableStyle = "TableStyleMedium2"
    $lTable.ShowTotals = $true
    $lTable.ListColumns.Item("Qty").TotalsCalculation = 1
    $lRange.EntireColumn.AutoFit()

    $sheet6.Activate()
    $excel.ActiveWindow.SplitRow = 1
    $excel.ActiveWindow.FreezePanes = $true
} else {
    $sheet6.Cells.Item(1, 1) = "No Labor Record Data Found in KSS Input"
}


# --- SETTINGS TAB: the named cells the labels, work orders and Statistics read ---
[void](Add-SettingsSheet -Workbook $workbook -Title $projectName.ToUpper() -CustomerJob $jobNumber -OurJob $ourJobNumber -Initials $issuedBy -ProjectManagers $settingsPm)
if ($script:UpdateSettingKeep) {
    # Update: the settings you changed by hand in the previous workbook stay as you had them
    foreach ($settingName in @($script:UpdateSettingKeep.Keys)) {
        try { $workbook.Names.Item($settingName).RefersToRange.Value2 = $script:UpdateSettingKeep[$settingName] }
        catch { Write-Log "Could not keep your $settingName setting: $($_.Exception.Message)" "Yellow" }
    }
}

# --- TAB 0: PROJECT STATISTICS (Excel formulas only) ---
Write-Log "Building front statistics dashboard..."
$dashboard = $workbook.Sheets.Add([Type]::Missing, $workbook.Sheets.Item($workbook.Sheets.Count))
$dashboard.Name = "Statistics"

# Determine last data rows across sheets for clean formula ranges
$lastMbRow = 2
if ($mRows -gt 0) { $lastMbRow = $mRows + 1 }

$lastPlRow = 2
if ($pCount -gt 0) { $lastPlRow = $pCount + 1 }

$lastPrRow = 2
if ($prCount -gt 0) { $lastPrRow = $prCount + 1 }

$lastHwRow = 2
if ($hCount -gt 0) { $lastHwRow = $hCount + 1 }

$lastLbRow = 2
if ($lRows -gt 0) { $lastLbRow = $lRows + 1 }

# =========================================================================
# TITLE BANNER & EXECUTIVE HEADER (Rows 1 - 5)
# =========================================================================
$dashboard.Range("A1:W1").Merge()
$dashboard.Cells.Item(1, 1) = "PROJECT FABRICATION, ESTIMATING & PRODUCTION DASHBOARD"
$dashboard.Range("A1:W1").Font.Size = 16
$dashboard.Range("A1:W1").Font.Bold = $true
$dashboard.Range("A1:W1").Font.Color = Get-OleColor 255 255 255
$dashboard.Range("A1:W1").Interior.Color = Get-OleColor 27 54 93
$dashboard.Range("A1:W1").HorizontalAlignment = -4108
$dashboard.Range("A1:W1").VerticalAlignment = -4108
$dashboard.Range("A1:W1").RowHeight = 32

$dashboard.Range("A2:W2").Merge()
$dashboard.Cells.Item(2, 1) = "100% Live Excel Equations | Real-time Rollups, Category Takeoffs, TL Sequencing, Steel Grades, Nesting Audits & KPI Ratios"
$dashboard.Range("A2:W2").Font.Size = 9
$dashboard.Range("A2:W2").Font.Italic = $true
$dashboard.Range("A2:W2").Font.Color = Get-OleColor 230 235 245
$dashboard.Range("A2:W2").Interior.Color = Get-OleColor 44 82 130
$dashboard.Range("A2:W2").HorizontalAlignment = -4108
$dashboard.Range("A2:W2").VerticalAlignment = -4108
$dashboard.Range("A2:W2").RowHeight = 18

# Executive Information Cards (Row 4 - 5)
$dashboard.Cells.Item(4, 1) = "PROJECT NAME"
$dashboard.Cells.Item(5, 1).Formula = "=Set_Title"
$dashboard.Range("A4:B4").Merge()
$dashboard.Range("A5:B5").Merge()

$dashboard.Cells.Item(4, 3) = "JOB NUMBER"
$dashboard.Cells.Item(5, 3).Formula = "=TEXTJOIN("" / "",TRUE,Set_CustomerJob,Set_OurJob)"
$dashboard.Range("C4:D4").Merge()
$dashboard.Range("C5:D5").Merge()

$dashboard.Cells.Item(4, 5) = "TRANSMITTALS (TL)"
$dashboard.Cells.Item(5, 5) = if ($allTLs.Count -gt 0) { ($allTLs -join ', ') } else { "ALL" }
$dashboard.Range("E4:H4").Merge()
$dashboard.Range("E5:H5").Merge()

$dashboard.Cells.Item(4, 9) = "TIMESTAMP GENERATED"
$dashboard.Cells.Item(5, 9) = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
$dashboard.Range("I4:K4").Merge()
$dashboard.Range("I5:K5").Merge()

$dashboard.Cells.Item(4, 12) = "CALCULATION ENGINE"
$dashboard.Cells.Item(5, 12) = "EXCEL FORMULA DRIVEN"
$dashboard.Range("L4:N4").Merge()
$dashboard.Range("L5:N5").Merge()

$dashboard.Range("A4:N4").Font.Bold = $true
$dashboard.Range("A4:N4").Font.Size = 9
$dashboard.Range("A4:N4").Font.Color = Get-OleColor 100 110 120
$dashboard.Range("A4:N4").Interior.Color = Get-OleColor 240 243 246
$dashboard.Range("A4:N4").HorizontalAlignment = -4108
$dashboard.Range("A4:N4").Borders.LineStyle = 1
$dashboard.Range("A4:N4").Borders.Weight = 2
$dashboard.Range("A4:N4").Borders.Color = Get-OleColor 210 215 220

$dashboard.Range("A5:N5").Font.Bold = $true
$dashboard.Range("A5:N5").Font.Size = 10
$dashboard.Range("A5:N5").Font.Color = Get-OleColor 20 40 70
$dashboard.Range("A5:N5").Interior.Color = Get-OleColor 255 255 255
$dashboard.Range("A5:N5").HorizontalAlignment = -4108
$dashboard.Range("A5:N5").Borders.LineStyle = 1
$dashboard.Range("A5:N5").Borders.Weight = 2
$dashboard.Range("A5:N5").Borders.Color = Get-OleColor 210 215 220
$dashboard.Range("A5:N5").RowHeight = 22

# =========================================================================
# SECTION 1: MASTER BOM TOTALS & STATS (Cols A-C, Rows 7-26)
# =========================================================================
$dashboard.Range("A7:C7").Merge()
$dashboard.Cells.Item(7, 1) = "MASTER BOM METRICS & TOTALS"
$dashboard.Range("A7:C7").Font.Bold = $true
$dashboard.Range("A7:C7").Font.Size = 10
$dashboard.Range("A7:C7").Font.Color = Get-OleColor 255 255 255
$dashboard.Range("A7:C7").Interior.Color = Get-OleColor 31 78 120
$dashboard.Range("A7:C7").HorizontalAlignment = -4108

$dashboard.Cells.Item(8, 1) = "Metric Description"
$dashboard.Cells.Item(8, 2) = "Formula Value"
$dashboard.Cells.Item(8, 3) = "Source / Scope"
$dashboard.Range("A8:C8").Font.Bold = $true
$dashboard.Range("A8:C8").Font.Size = 9
$dashboard.Range("A8:C8").Interior.Color = Get-OleColor 216 228 188
$dashboard.Range("A8:C8").Borders.LineStyle = 1
$dashboard.Range("A8:C8").Borders.Weight = 2
$dashboard.Range("A8:C8").Borders.Color = Get-OleColor 166 166 166

$masterStats = @(
    @{ Name = "Total Detail Line Items"; Formula = "=COUNTA('Master BOM'!`$B`$2:`$B`$$lastMbRow)"; Tab = "Master BOM (D rows)"; Fmt = "#,##0" },
    @{ Name = "Total Part Piece Count"; Formula = "=SUM('Master BOM'!`$F`$2:`$F`$$lastMbRow)"; Tab = "Master BOM [Qty]"; Fmt = "#,##0" },
    @{ Name = "Total Material Weight (lbs)"; Formula = "=SUM('Master BOM'!`$N`$2:`$N`$$lastMbRow)"; Tab = "Master BOM [Total Wt]"; Fmt = "#,##0.00" },
    @{ Name = "Total Material Weight (Tons)"; Formula = "=B11/2000"; Tab = "Total lbs / 2000"; Fmt = "#,##0.000" },
    @{ Name = "Distinct Assemblies Count"; Formula = "=COUNTA(UNIQUE('Master BOM'!`$B`$2:`$B`$$lastMbRow))"; Tab = "Master BOM [Assembly]"; Fmt = "#,##0" },
    @{ Name = "Distinct Part Marks Count"; Formula = "=COUNTA(UNIQUE('Master BOM'!`$E`$2:`$E`$$lastMbRow))"; Tab = "Master BOM [PartMark]"; Fmt = "#,##0" },
    @{ Name = "Distinct Material Shapes"; Formula = "=COUNTA(UNIQUE('Master BOM'!`$H`$2:`$H`$$lastMbRow))"; Tab = "Master BOM [Shape]"; Fmt = "#,##0" },
    @{ Name = "Distinct Steel Grades"; Formula = "=COUNTA(UNIQUE('Master BOM'!`$K`$2:`$K`$$lastMbRow))"; Tab = "Master BOM [Grade]"; Fmt = "#,##0" },
    @{ Name = "Distinct Transmittals (TL #)"; Formula = "=COUNTA(UNIQUE('Master BOM'!`$A`$2:`$A`$$lastMbRow))"; Tab = "Master BOM [TL #]"; Fmt = "#,##0" },
    @{ Name = "Distinct Source KSS Files"; Formula = "=COUNTA(UNIQUE('Master BOM'!`$P`$2:`$P`$$lastMbRow))"; Tab = "Master BOM [Source]"; Fmt = "#,##0" },
    @{ Name = "Average Part Quantity / Line"; Formula = "=AVERAGE('Master BOM'!`$F`$2:`$F`$$lastMbRow)"; Tab = "Master BOM [Qty]"; Fmt = "#,##0.0" },
    @{ Name = "Maximum Quantity on Single Line"; Formula = "=MAX('Master BOM'!`$F`$2:`$F`$$lastMbRow)"; Tab = "Master BOM [Qty]"; Fmt = "#,##0" },
    @{ Name = "Minimum Quantity on Single Line"; Formula = "=MIN('Master BOM'!`$F`$2:`$F`$$lastMbRow)"; Tab = "Master BOM [Qty]"; Fmt = "#,##0" },
    @{ Name = "Average Unit Weight (lbs)"; Formula = "=AVERAGE('Master BOM'!`$M`$2:`$M`$$lastMbRow)"; Tab = "Master BOM [Unit Wt]"; Fmt = "#,##0.00" },
    @{ Name = "Maximum Unit Weight (lbs)"; Formula = "=MAX('Master BOM'!`$M`$2:`$M`$$lastMbRow)"; Tab = "Master BOM [Unit Wt]"; Fmt = "#,##0.00" },
    @{ Name = "Maximum Extended Weight (lbs)"; Formula = "=MAX('Master BOM'!`$N`$2:`$N`$$lastMbRow)"; Tab = "Master BOM [Total Wt]"; Fmt = "#,##0.00" },
    @{ Name = "Avg Weight per Assembly (lbs)"; Formula = "=B11/B13"; Tab = "Total lbs / Assms"; Fmt = "#,##0.00" },
    @{ Name = "Avg Parts per Assembly"; Formula = "=B10/B13"; Tab = "Total Pcs / Assms"; Fmt = "#,##0.0" }
)

$rIdx = 9
foreach ($ms in $masterStats) {
    $dashboard.Cells.Item($rIdx, 1) = $ms.Name
    $dashboard.Cells.Item($rIdx, 2).Formula = $ms.Formula
    $dashboard.Cells.Item($rIdx, 3) = $ms.Tab
    $dashboard.Cells.Item($rIdx, 2).NumberFormat = $ms.Fmt
    $dashboard.Range("A$rIdx:C$rIdx").Borders.LineStyle = 1
    $dashboard.Range("A$rIdx:C$rIdx").Borders.Weight = 2
    $dashboard.Range("A$rIdx:C$rIdx").Borders.Color = Get-OleColor 220 225 230
    $dashboard.Cells.Item($rIdx, 1).Interior.Color = Get-OleColor 248 249 251
    $rIdx++
}

# =========================================================================
# SECTION 2: WORKBOOK SHEET ROLLUP & AUDIT (Cols E-H, Rows 7-15)
# =========================================================================
$dashboard.Range("E7:H7").Merge()
$dashboard.Cells.Item(7, 5) = "WORKBOOK SHEET ROLLUP & CROSS-AUDIT"
$dashboard.Range("E7:H7").Font.Bold = $true
$dashboard.Range("E7:H7").Font.Size = 10
$dashboard.Range("E7:H7").Font.Color = Get-OleColor 255 255 255
$dashboard.Range("E7:H7").Interior.Color = Get-OleColor 31 78 120
$dashboard.Range("E7:H7").HorizontalAlignment = -4108

$dashboard.Cells.Item(8, 5) = "Sheet / Department"
$dashboard.Cells.Item(8, 6) = "Line Items"
$dashboard.Cells.Item(8, 7) = "Total Qty"
$dashboard.Cells.Item(8, 8) = "Total Wt (lbs)"
$dashboard.Range("E8:H8").Font.Bold = $true
$dashboard.Range("E8:H8").Font.Size = 9
$dashboard.Range("E8:H8").Interior.Color = Get-OleColor 216 228 188
$dashboard.Range("E8:H8").Borders.LineStyle = 1
$dashboard.Range("E8:H8").Borders.Weight = 2
$dashboard.Range("E8:H8").Borders.Color = Get-OleColor 166 166 166

$sheetRollups = @(
    @{ Name = "Plates & Sheets Nesting"; RowFml = "=COUNTA('Plates & Sheets (PL-SHT-BPL)'!`$C`$2:`$C`$$lastPlRow)"; QtyFml = "=SUM('Plates & Sheets (PL-SHT-BPL)'!`$E`$2:`$E`$$lastPlRow)"; WtFml = "=SUM('Plates & Sheets (PL-SHT-BPL)'!`$K`$2:`$K`$$lastPlRow)" },
    @{ Name = "Structural Profiles"; RowFml = "=COUNTA('Profiles (W-HSS-L)'!`$C`$2:`$C`$$lastPrRow)"; QtyFml = "=SUM('Profiles (W-HSS-L)'!`$D`$2:`$D`$$lastPrRow)"; WtFml = "=SUM('Profiles (W-HSS-L)'!`$J`$2:`$J`$$lastPrRow)" },
    @{ Name = "Hardware & Fasteners"; RowFml = "=COUNTA('Hardware & Fasteners'!`$B`$2:`$B`$$lastHwRow)"; QtyFml = "=SUM('Hardware & Fasteners'!`$F`$2:`$F`$$lastHwRow)"; WtFml = "=SUM('Hardware & Fasteners'!`$J`$2:`$J`$$lastHwRow)" },
    @{ Name = "Labor & Operations"; RowFml = "=COUNTA('Labor & Weld Operations'!`$C`$2:`$C`$$lastLbRow)"; QtyFml = "=SUM('Labor & Weld Operations'!`$E`$2:`$E`$$lastLbRow)"; WtFml = 'NA' }
)

$srRow = 9
foreach ($sr in $sheetRollups) {
    $dashboard.Cells.Item($srRow, 5) = $sr.Name
    $dashboard.Cells.Item($srRow, 6).Formula = $sr.RowFml
    $dashboard.Cells.Item($srRow, 7).Formula = $sr.QtyFml
    if ($sr.WtFml -eq 'NA') {
        $dashboard.Cells.Item($srRow, 8) = "-"
    } else {
        $dashboard.Cells.Item($srRow, 8).Formula = $sr.WtFml
        $dashboard.Cells.Item($srRow, 8).NumberFormat = "#,##0.00"
    }
    $dashboard.Cells.Item($srRow, 6).NumberFormat = "#,##0"
    $dashboard.Cells.Item($srRow, 7).NumberFormat = "#,##0"
    $dashboard.Range("E$srRow:H$srRow").Borders.LineStyle = 1
    $dashboard.Range("E$srRow:H$srRow").Borders.Weight = 2
    $dashboard.Range("E$srRow:H$srRow").Borders.Color = Get-OleColor 220 225 230
    $dashboard.Cells.Item($srRow, 5).Interior.Color = Get-OleColor 248 249 251
    $srRow++
}

# Total Audit Row
$dashboard.Cells.Item($srRow, 5) = "TOTAL AUDITED SUM"
$dashboard.Cells.Item($srRow, 6).Formula = "=SUM(F9:F12)"
$dashboard.Cells.Item($srRow, 7).Formula = "=SUM(G9:G11)"
$dashboard.Cells.Item($srRow, 8).Formula = "=SUM(H9:H11)"
$dashboard.Range("E$srRow:H$srRow").Font.Bold = $true
$dashboard.Range("E$srRow:H$srRow").Interior.Color = Get-OleColor 235 241 222
$dashboard.Cells.Item($srRow, 6).NumberFormat = "#,##0"
$dashboard.Cells.Item($srRow, 7).NumberFormat = "#,##0"
$dashboard.Cells.Item($srRow, 8).NumberFormat = "#,##0.00"
$dashboard.Range("E$srRow:H$srRow").Borders.LineStyle = 1
$dashboard.Range("E$srRow:H$srRow").Borders.Weight = 2
$dashboard.Range("E$srRow:H$srRow").Borders.Color = Get-OleColor 166 166 166

# Variance Check Row
$auditRow = $srRow + 1
$dashboard.Cells.Item($auditRow, 5) = "Variance vs Master BOM"
$dashboard.Cells.Item($auditRow, 6) = "-"
$dashboard.Cells.Item($auditRow, 7).Formula = "=G$srRow-B10"
$dashboard.Cells.Item($auditRow, 8).Formula = "=H$srRow-B11"
$dashboard.Range("E$auditRow:H$auditRow").Font.Italic = $true
$dashboard.Cells.Item($auditRow, 7).NumberFormat = "#,##0"
$dashboard.Cells.Item($auditRow, 8).NumberFormat = "#,##0.00"
$dashboard.Range("E$auditRow:H$auditRow").Borders.LineStyle = 1
$dashboard.Range("E$auditRow:H$auditRow").Borders.Weight = 2
$dashboard.Range("E$auditRow:H$auditRow").Borders.Color = Get-OleColor 220 225 230

# =========================================================================
# SECTION 3: MATERIAL CATEGORY TAKEOFF & SHARES (Cols E-H, Rows 16-24)
# =========================================================================
$dashboard.Range("E16:H16").Merge()
$dashboard.Cells.Item(16, 5) = "MATERIAL CATEGORY TAKEOFF & WEIGHT SHARES"
$dashboard.Range("E16:H16").Font.Bold = $true
$dashboard.Range("E16:H16").Font.Size = 10
$dashboard.Range("E16:H16").Font.Color = Get-OleColor 255 255 255
$dashboard.Range("E16:H16").Interior.Color = Get-OleColor 31 78 120
$dashboard.Range("E16:H16").HorizontalAlignment = -4108

$dashboard.Cells.Item(17, 5) = "Category"
$dashboard.Cells.Item(17, 6) = "Line Items"
$dashboard.Cells.Item(17, 7) = "Piece Qty"
$dashboard.Cells.Item(17, 8) = "Total Wt (lbs)"
$dashboard.Range("E17:H17").Font.Bold = $true
$dashboard.Range("E17:H17").Font.Size = 9
$dashboard.Range("E17:H17").Interior.Color = Get-OleColor 216 228 188
$dashboard.Range("E17:H17").Borders.LineStyle = 1
$dashboard.Range("E17:H17").Borders.Weight = 2
$dashboard.Range("E17:H17").Borders.Color = Get-OleColor 166 166 166

$catList = @("Plate", "Profile", "Hardware")
$cRow = 18
foreach ($cName in $catList) {
    $dashboard.Cells.Item($cRow, 5) = $cName
    $dashboard.Cells.Item($cRow, 6).Formula = "=COUNTIF('Master BOM'!`$G`$2:`$G`$$lastMbRow, E$cRow)"
    $dashboard.Cells.Item($cRow, 7).Formula = "=SUMIF('Master BOM'!`$G`$2:`$G`$$lastMbRow, E$cRow, 'Master BOM'!`$F`$2:`$F`$$lastMbRow)"
    $dashboard.Cells.Item($cRow, 8).Formula = "=SUMIF('Master BOM'!`$G`$2:`$G`$$lastMbRow, E$cRow, 'Master BOM'!`$N`$2:`$N`$$lastMbRow)"
    $dashboard.Cells.Item($cRow, 6).NumberFormat = "#,##0"
    $dashboard.Cells.Item($cRow, 7).NumberFormat = "#,##0"
    $dashboard.Cells.Item($cRow, 8).NumberFormat = "#,##0.00"
    $dashboard.Range("E$cRow:H$cRow").Borders.LineStyle = 1
    $dashboard.Range("E$cRow:H$cRow").Borders.Weight = 2
    $dashboard.Range("E$cRow:H$cRow").Borders.Color = Get-OleColor 220 225 230
    $dashboard.Cells.Item($cRow, 5).Interior.Color = Get-OleColor 248 249 251
    $cRow++
}

# Category Total Row
$dashboard.Cells.Item($cRow, 5) = "TOTAL MATERIAL"
$dashboard.Cells.Item($cRow, 6).Formula = "=SUM(F18:F20)"
$dashboard.Cells.Item($cRow, 7).Formula = "=SUM(G18:G20)"
$dashboard.Cells.Item($cRow, 8).Formula = "=SUM(H18:H20)"
$dashboard.Range("E$cRow:H$cRow").Font.Bold = $true
$dashboard.Range("E$cRow:H$cRow").Interior.Color = Get-OleColor 235 241 222
$dashboard.Cells.Item($cRow, 6).NumberFormat = "#,##0"
$dashboard.Cells.Item($cRow, 7).NumberFormat = "#,##0"
$dashboard.Cells.Item($cRow, 8).NumberFormat = "#,##0.00"
$dashboard.Range("E$cRow:H$cRow").Borders.LineStyle = 1
$dashboard.Range("E$cRow:H$cRow").Borders.Weight = 2
$dashboard.Range("E$cRow:H$cRow").Borders.Color = Get-OleColor 166 166 166

# Category Share Rows (Weight % and Pcs %)
$cShareRow = $cRow + 1
$dashboard.Cells.Item($cShareRow, 5) = "Weight Distribution %"
$dashboard.Cells.Item($cShareRow, 6) = "-"
$dashboard.Cells.Item($cShareRow, 7) = "-"
$dashboard.Cells.Item($cShareRow, 8).Formula = "=IF(B11>0, H$cRow/B11, 0)"
$dashboard.Cells.Item($cShareRow, 8).NumberFormat = "0.0%"
$dashboard.Range("E$cShareRow:H$cShareRow").Font.Italic = $true
$dashboard.Range("E$cShareRow:H$cShareRow").Borders.LineStyle = 1
$dashboard.Range("E$cShareRow:H$cShareRow").Borders.Weight = 2
$dashboard.Range("E$cShareRow:H$cShareRow").Borders.Color = Get-OleColor 220 225 230

$cPcsShareRow = $cShareRow + 1
$dashboard.Cells.Item($cPcsShareRow, 5) = "Piece Count Distribution %"
$dashboard.Cells.Item($cPcsShareRow, 6) = "-"
$dashboard.Cells.Item($cPcsShareRow, 7).Formula = "=IF(B10>0, G$cRow/B10, 0)"
$dashboard.Cells.Item($cPcsShareRow, 8) = "-"
$dashboard.Cells.Item($cPcsShareRow, 7).NumberFormat = "0.0%"
$dashboard.Range("E$cPcsShareRow:H$cPcsShareRow").Font.Italic = $true
$dashboard.Range("E$cPcsShareRow:H$cPcsShareRow").Borders.LineStyle = 1
$dashboard.Range("E$cPcsShareRow:H$cPcsShareRow").Borders.Weight = 2
$dashboard.Range("E$cPcsShareRow:H$cPcsShareRow").Borders.Color = Get-OleColor 220 225 230

# =========================================================================
# SECTION 4: TRANSMITTAL (TL #) BREAKDOWN (Cols J-M, Rows 7-26)
# =========================================================================
$dashboard.Range("J7:M7").Merge()
$dashboard.Cells.Item(7, 10) = "TRANSMITTAL (TL #) SEQUENCING & TOTALS"
$dashboard.Range("J7:M7").Font.Bold = $true
$dashboard.Range("J7:M7").Font.Size = 10
$dashboard.Range("J7:M7").Font.Color = Get-OleColor 255 255 255
$dashboard.Range("J7:M7").Interior.Color = Get-OleColor 31 78 120
$dashboard.Range("J7:M7").HorizontalAlignment = -4108

$dashboard.Cells.Item(8, 10) = "TL #"
$dashboard.Cells.Item(8, 11) = "Line Items"
$dashboard.Cells.Item(8, 12) = "Total Qty"
$dashboard.Cells.Item(8, 13) = "Total Wt (lbs)"
$dashboard.Range("J8:M8").Font.Bold = $true
$dashboard.Range("J8:M8").Font.Size = 9
$dashboard.Range("J8:M8").Interior.Color = Get-OleColor 216 228 188
$dashboard.Range("J8:M8").Borders.LineStyle = 1
$dashboard.Range("J8:M8").Borders.Weight = 2
$dashboard.Range("J8:M8").Borders.Color = Get-OleColor 166 166 166

$displayTLs = if ($allTLs.Count -gt 0) { @($allTLs) } else { @("TL000") }
$tlIdx = 9
foreach ($tlVal in $displayTLs) {
    $dashboard.Cells.Item($tlIdx, 10) = $tlVal
    $dashboard.Cells.Item($tlIdx, 11).Formula = "=COUNTIF('Master BOM'!`$A`$2:`$A`$$lastMbRow, J$tlIdx)"
    $dashboard.Cells.Item($tlIdx, 12).Formula = "=SUMIF('Master BOM'!`$A`$2:`$A`$$lastMbRow, J$tlIdx, 'Master BOM'!`$F`$2:`$F`$$lastMbRow)"
    $dashboard.Cells.Item($tlIdx, 13).Formula = "=SUMIF('Master BOM'!`$A`$2:`$A`$$lastMbRow, J$tlIdx, 'Master BOM'!`$N`$2:`$N`$$lastMbRow)"
    $dashboard.Cells.Item($tlIdx, 11).NumberFormat = "#,##0"
    $dashboard.Cells.Item($tlIdx, 12).NumberFormat = "#,##0"
    $dashboard.Cells.Item($tlIdx, 13).NumberFormat = "#,##0.00"
    $dashboard.Range("J$tlIdx:M$tlIdx").Borders.LineStyle = 1
    $dashboard.Range("J$tlIdx:M$tlIdx").Borders.Weight = 2
    $dashboard.Range("J$tlIdx:M$tlIdx").Borders.Color = Get-OleColor 220 225 230
    $dashboard.Cells.Item($tlIdx, 10).Interior.Color = Get-OleColor 248 249 251
    $tlIdx++
}

# TL Total Row
$dashboard.Cells.Item($tlIdx, 10) = "TOTAL TRANSMITTALS"
$dashboard.Cells.Item($tlIdx, 11).Formula = "=SUM(K9:K$($tlIdx - 1))"
$dashboard.Cells.Item($tlIdx, 12).Formula = "=SUM(L9:L$($tlIdx - 1))"
$dashboard.Cells.Item($tlIdx, 13).Formula = "=SUM(M9:M$($tlIdx - 1))"
$dashboard.Range("J$tlIdx:M$tlIdx").Font.Bold = $true
$dashboard.Range("J$tlIdx:M$tlIdx").Interior.Color = Get-OleColor 235 241 222
$dashboard.Cells.Item($tlIdx, 11).NumberFormat = "#,##0"
$dashboard.Cells.Item($tlIdx, 12).NumberFormat = "#,##0"
$dashboard.Cells.Item($tlIdx, 13).NumberFormat = "#,##0.00"
$dashboard.Range("J$tlIdx:M$tlIdx").Borders.LineStyle = 1
$dashboard.Range("J$tlIdx:M$tlIdx").Borders.Weight = 2
$dashboard.Range("J$tlIdx:M$tlIdx").Borders.Color = Get-OleColor 166 166 166

# =========================================================================
# SECTION 5: SOURCE KSS FILES BREAKDOWN (Cols O-R, Rows 7-26)
# =========================================================================
$dashboard.Range("O7:R7").Merge()
$dashboard.Cells.Item(7, 15) = "ORIGINATING KSS SOURCE FILES"
$dashboard.Range("O7:R7").Font.Bold = $true
$dashboard.Range("O7:R7").Font.Size = 10
$dashboard.Range("O7:R7").Font.Color = Get-OleColor 255 255 255
$dashboard.Range("O7:R7").Interior.Color = Get-OleColor 31 78 120
$dashboard.Range("O7:R7").HorizontalAlignment = -4108

$dashboard.Cells.Item(8, 15) = "KSS File Name"
$dashboard.Cells.Item(8, 16) = "Line Items"
$dashboard.Cells.Item(8, 17) = "Total Qty"
$dashboard.Cells.Item(8, 18) = "Total Wt (lbs)"
$dashboard.Range("O8:R8").Font.Bold = $true
$dashboard.Range("O8:R8").Font.Size = 9
$dashboard.Range("O8:R8").Interior.Color = Get-OleColor 216 228 188
$dashboard.Range("O8:R8").Borders.LineStyle = 1
$dashboard.Range("O8:R8").Borders.Weight = 2
$dashboard.Range("O8:R8").Borders.Color = Get-OleColor 166 166 166

$srcFiles = @($masterData | ForEach-Object { $_.SourceFile } | Where-Object { $_ } | Select-Object -Unique)
if ($srcFiles.Count -eq 0) { $srcFiles = @("Source.kss") }
$sfIdx = 9
foreach ($sf in $srcFiles) {
    $dashboard.Cells.Item($sfIdx, 15) = $sf
    $dashboard.Cells.Item($sfIdx, 16).Formula = "=COUNTIF('Master BOM'!`$P`$2:`$P`$$lastMbRow, O$sfIdx)"
    $dashboard.Cells.Item($sfIdx, 17).Formula = "=SUMIF('Master BOM'!`$P`$2:`$P`$$lastMbRow, O$sfIdx, 'Master BOM'!`$F`$2:`$F`$$lastMbRow)"
    $dashboard.Cells.Item($sfIdx, 18).Formula = "=SUMIF('Master BOM'!`$P`$2:`$P`$$lastMbRow, O$sfIdx, 'Master BOM'!`$N`$2:`$N`$$lastMbRow)"
    $dashboard.Cells.Item($sfIdx, 16).NumberFormat = "#,##0"
    $dashboard.Cells.Item($sfIdx, 17).NumberFormat = "#,##0"
    $dashboard.Cells.Item($sfIdx, 18).NumberFormat = "#,##0.00"
    $dashboard.Range("O$sfIdx:R$sfIdx").Borders.LineStyle = 1
    $dashboard.Range("O$sfIdx:R$sfIdx").Borders.Weight = 2
    $dashboard.Range("O$sfIdx:R$sfIdx").Borders.Color = Get-OleColor 220 225 230
    $dashboard.Cells.Item($sfIdx, 15).Interior.Color = Get-OleColor 248 249 251
    $sfIdx++
}

# Source File Total Row
$dashboard.Cells.Item($sfIdx, 15) = "TOTAL KSS SOURCES"
$dashboard.Cells.Item($sfIdx, 16).Formula = "=SUM(P9:P$($sfIdx - 1))"
$dashboard.Cells.Item($sfIdx, 17).Formula = "=SUM(Q9:Q$($sfIdx - 1))"
$dashboard.Cells.Item($sfIdx, 18).Formula = "=SUM(R9:R$($sfIdx - 1))"
$dashboard.Range("O$sfIdx:R$sfIdx").Font.Bold = $true
$dashboard.Range("O$sfIdx:R$sfIdx").Interior.Color = Get-OleColor 235 241 222
$dashboard.Cells.Item($sfIdx, 16).NumberFormat = "#,##0"
$dashboard.Cells.Item($sfIdx, 17).NumberFormat = "#,##0"
$dashboard.Cells.Item($sfIdx, 18).NumberFormat = "#,##0.00"
$dashboard.Range("O$sfIdx:R$sfIdx").Borders.LineStyle = 1
$dashboard.Range("O$sfIdx:R$sfIdx").Borders.Weight = 2
$dashboard.Range("O$sfIdx:R$sfIdx").Borders.Color = Get-OleColor 166 166 166

# =========================================================================
# SECTION 6: STEEL GRADE & METALLURGY (Cols T-W, Rows 7-26)
# =========================================================================
$dashboard.Range("T7:W7").Merge()
$dashboard.Cells.Item(7, 20) = "STEEL GRADE & SPECIFICATION DISTRIBUTION"
$dashboard.Range("T7:W7").Font.Bold = $true
$dashboard.Range("T7:W7").Font.Size = 10
$dashboard.Range("T7:W7").Font.Color = Get-OleColor 255 255 255
$dashboard.Range("T7:W7").Interior.Color = Get-OleColor 31 78 120
$dashboard.Range("T7:W7").HorizontalAlignment = -4108

$dashboard.Cells.Item(8, 20) = "Grade"
$dashboard.Cells.Item(8, 21) = "Line Items"
$dashboard.Cells.Item(8, 22) = "Piece Qty"
$dashboard.Cells.Item(8, 23) = "Total Wt (lbs)"
$dashboard.Range("T8:W8").Font.Bold = $true
$dashboard.Range("T8:W8").Font.Size = 9
$dashboard.Range("T8:W8").Interior.Color = Get-OleColor 216 228 188
$dashboard.Range("T8:W8").Borders.LineStyle = 1
$dashboard.Range("T8:W8").Borders.Weight = 2
$dashboard.Range("T8:W8").Borders.Color = Get-OleColor 166 166 166

$topGrades = @($masterData | ForEach-Object { $_.Grade } | Where-Object { $_ } | Select-Object -Unique -First 10)
if ($topGrades.Count -eq 0) { $topGrades = @("A572-50") }
$grIdx = 9
foreach ($gr in $topGrades) {
    $dashboard.Cells.Item($grIdx, 20) = $gr
    $dashboard.Cells.Item($grIdx, 21).Formula = "=COUNTIF('Master BOM'!`$K`$2:`$K`$$lastMbRow, T$grIdx)"
    $dashboard.Cells.Item($grIdx, 22).Formula = "=SUMIF('Master BOM'!`$K`$2:`$K`$$lastMbRow, T$grIdx, 'Master BOM'!`$F`$2:`$F`$$lastMbRow)"
    $dashboard.Cells.Item($grIdx, 23).Formula = "=SUMIF('Master BOM'!`$K`$2:`$K`$$lastMbRow, T$grIdx, 'Master BOM'!`$N`$2:`$N`$$lastMbRow)"
    $dashboard.Cells.Item($grIdx, 21).NumberFormat = "#,##0"
    $dashboard.Cells.Item($grIdx, 22).NumberFormat = "#,##0"
    $dashboard.Cells.Item($grIdx, 23).NumberFormat = "#,##0.00"
    $dashboard.Range("T$grIdx:W$grIdx").Borders.LineStyle = 1
    $dashboard.Range("T$grIdx:W$grIdx").Borders.Weight = 2
    $dashboard.Range("T$grIdx:W$grIdx").Borders.Color = Get-OleColor 220 225 230
    $dashboard.Cells.Item($grIdx, 20).Interior.Color = Get-OleColor 248 249 251
    $grIdx++
}

# Grade Total Row
$dashboard.Cells.Item($grIdx, 20) = "TOTAL (Top Grades)"
$dashboard.Cells.Item($grIdx, 21).Formula = "=SUM(U9:U$($grIdx - 1))"
$dashboard.Cells.Item($grIdx, 22).Formula = "=SUM(V9:V$($grIdx - 1))"
$dashboard.Cells.Item($grIdx, 23).Formula = "=SUM(W9:W$($grIdx - 1))"
$dashboard.Range("T$grIdx:W$grIdx").Font.Bold = $true
$dashboard.Range("T$grIdx:W$grIdx").Interior.Color = Get-OleColor 235 241 222
$dashboard.Cells.Item($grIdx, 21).NumberFormat = "#,##0"
$dashboard.Cells.Item($grIdx, 22).NumberFormat = "#,##0"
$dashboard.Cells.Item($grIdx, 23).NumberFormat = "#,##0.00"
$dashboard.Range("T$grIdx:W$grIdx").Borders.LineStyle = 1
$dashboard.Range("T$grIdx:W$grIdx").Borders.Weight = 2
$dashboard.Range("T$grIdx:W$grIdx").Borders.Color = Get-OleColor 166 166 166

# =========================================================================
# SECTION 7: FASTENER TYPE DISTRIBUTION (Cols E-H, Rows 28-36)
# =========================================================================
$dashboard.Range("E28:H28").Merge()
$dashboard.Cells.Item(28, 5) = "HARDWARE & FASTENER SHAPE / TYPE DISTRIBUTION"
$dashboard.Range("E28:H28").Font.Bold = $true
$dashboard.Range("E28:H28").Font.Size = 10
$dashboard.Range("E28:H28").Font.Color = Get-OleColor 255 255 255
$dashboard.Range("E28:H28").Interior.Color = Get-OleColor 31 78 120
$dashboard.Range("E28:H28").HorizontalAlignment = -4108

$dashboard.Cells.Item(29, 5) = "Fastener Type"
$dashboard.Cells.Item(29, 6) = "Line Items"
$dashboard.Cells.Item(29, 7) = "Piece Quantity"
$dashboard.Cells.Item(29, 8) = "Total Wt (lbs)"
$dashboard.Range("E29:H29").Font.Bold = $true
$dashboard.Range("E29:H29").Font.Size = 9
$dashboard.Range("E29:H29").Interior.Color = Get-OleColor 216 228 188
$dashboard.Range("E29:H29").Borders.LineStyle = 1
$dashboard.Range("E29:H29").Borders.Weight = 2
$dashboard.Range("E29:H29").Borders.Color = Get-OleColor 166 166 166

$fastenerShapes = @("NUT", "WASHER", "BOLT", "ROD", "ANCHOR")
$fsRow = 30
foreach ($fShape in $fastenerShapes) {
    $dashboard.Cells.Item($fsRow, 5) = $fShape
    $dashboard.Cells.Item($fsRow, 6).Formula = "=COUNTIF('Hardware & Fasteners'!`$C`$2:`$C`$$lastHwRow, E$fsRow)"
    $dashboard.Cells.Item($fsRow, 7).Formula = "=SUMIF('Hardware & Fasteners'!`$C`$2:`$C`$$lastHwRow, E$fsRow, 'Hardware & Fasteners'!`$F`$2:`$F`$$lastHwRow)"
    $dashboard.Cells.Item($fsRow, 8).Formula = "=SUMIF('Hardware & Fasteners'!`$C`$2:`$C`$$lastHwRow, E$fsRow, 'Hardware & Fasteners'!`$J`$2:`$J`$$lastHwRow)"
    $dashboard.Cells.Item($fsRow, 6).NumberFormat = "#,##0"
    $dashboard.Cells.Item($fsRow, 7).NumberFormat = "#,##0"
    $dashboard.Cells.Item($fsRow, 8).NumberFormat = "#,##0.00"
    $dashboard.Range("E$fsRow:H$fsRow").Borders.LineStyle = 1
    $dashboard.Range("E$fsRow:H$fsRow").Borders.Weight = 2
    $dashboard.Range("E$fsRow:H$fsRow").Borders.Color = Get-OleColor 220 225 230
    $dashboard.Cells.Item($fsRow, 5).Interior.Color = Get-OleColor 248 249 251
    $fsRow++
}

# Fasteners Total Row
$dashboard.Cells.Item($fsRow, 5) = "TOTAL FASTENERS"
$dashboard.Cells.Item($fsRow, 6).Formula = "=SUM(F30:F$($fsRow - 1))"
$dashboard.Cells.Item($fsRow, 7).Formula = "=SUM(G30:G$($fsRow - 1))"
$dashboard.Cells.Item($fsRow, 8).Formula = "=SUM(H30:H$($fsRow - 1))"
$dashboard.Range("E$fsRow:H$fsRow").Font.Bold = $true
$dashboard.Range("E$fsRow:H$fsRow").Interior.Color = Get-OleColor 235 241 222
$dashboard.Cells.Item($fsRow, 6).NumberFormat = "#,##0"
$dashboard.Cells.Item($fsRow, 7).NumberFormat = "#,##0"
$dashboard.Cells.Item($fsRow, 8).NumberFormat = "#,##0.00"
$dashboard.Range("E$fsRow:H$fsRow").Borders.LineStyle = 1
$dashboard.Range("E$fsRow:H$fsRow").Borders.Weight = 2
$dashboard.Range("E$fsRow:H$fsRow").Borders.Color = Get-OleColor 166 166 166

# =========================================================================
# SECTION 8: LABOR OPERATIONS BREAKDOWN (Cols J-M, Rows 28-36)
# =========================================================================
$dashboard.Range("J28:M28").Merge()
$dashboard.Cells.Item(28, 10) = "SHOP LABOR & WELD OPERATIONS BREAKDOWN"
$dashboard.Range("J28:M28").Font.Bold = $true
$dashboard.Range("J28:M28").Font.Size = 10
$dashboard.Range("J28:M28").Font.Color = Get-OleColor 255 255 255
$dashboard.Range("J28:M28").Interior.Color = Get-OleColor 31 78 120
$dashboard.Range("J28:M28").HorizontalAlignment = -4108

$dashboard.Cells.Item(29, 10) = "Operation Type"
$dashboard.Cells.Item(29, 11) = "Operation Count"
$dashboard.Cells.Item(29, 12) = "Total Qty"
$dashboard.Cells.Item(29, 13) = "Avg Qty / Op"
$dashboard.Range("J29:M29").Font.Bold = $true
$dashboard.Range("J29:M29").Font.Size = 9
$dashboard.Range("J29:M29").Interior.Color = Get-OleColor 216 228 188
$dashboard.Range("J29:M29").Borders.LineStyle = 1
$dashboard.Range("J29:M29").Borders.Weight = 2
$dashboard.Range("J29:M29").Borders.Color = Get-OleColor 166 166 166

$laborTypes = @("HOLE", "WELD", "CUT", "COPE", "OTHER")
$loRow = 30
foreach ($lt in $laborTypes) {
    $dashboard.Cells.Item($loRow, 10) = $lt
    $dashboard.Cells.Item($loRow, 11).Formula = "=COUNTIF('Labor & Weld Operations'!`$D`$2:`$D`$$lastLbRow, J$loRow)"
    $dashboard.Cells.Item($loRow, 12).Formula = "=SUMIF('Labor & Weld Operations'!`$D`$2:`$D`$$lastLbRow, J$loRow, 'Labor & Weld Operations'!`$E`$2:`$E`$$lastLbRow)"
    $dashboard.Cells.Item($loRow, 13).Formula = "=IF(K$loRow>0, L$loRow/K$loRow, 0)"
    $dashboard.Cells.Item($loRow, 11).NumberFormat = "#,##0"
    $dashboard.Cells.Item($loRow, 12).NumberFormat = "#,##0"
    $dashboard.Cells.Item($loRow, 13).NumberFormat = "#,##0.0"
    $dashboard.Range("J$loRow:M$loRow").Borders.LineStyle = 1
    $dashboard.Range("J$loRow:M$loRow").Borders.Weight = 2
    $dashboard.Range("J$loRow:M$loRow").Borders.Color = Get-OleColor 220 225 230
    $dashboard.Cells.Item($loRow, 10).Interior.Color = Get-OleColor 248 249 251
    $loRow++
}

# Labor Total Row
$dashboard.Cells.Item($loRow, 10) = "TOTAL OPERATIONS"
$dashboard.Cells.Item($loRow, 11).Formula = "=SUM(K30:K$($loRow - 1))"
$dashboard.Cells.Item($loRow, 12).Formula = "=SUM(L30:L$($loRow - 1))"
$dashboard.Cells.Item($loRow, 13).Formula = "=IF(K$loRow>0, L$loRow/K$loRow, 0)"
$dashboard.Range("J$loRow:M$loRow").Font.Bold = $true
$dashboard.Range("J$loRow:M$loRow").Interior.Color = Get-OleColor 235 241 222
$dashboard.Cells.Item($loRow, 11).NumberFormat = "#,##0"
$dashboard.Cells.Item($loRow, 12).NumberFormat = "#,##0"
$dashboard.Cells.Item($loRow, 13).NumberFormat = "#,##0.0"
$dashboard.Range("J$loRow:M$loRow").Borders.LineStyle = 1
$dashboard.Range("J$loRow:M$loRow").Borders.Weight = 2
$dashboard.Range("J$loRow:M$loRow").Borders.Color = Get-OleColor 166 166 166

# =========================================================================
# SECTION 9: ASSEMBLY DENSITY & SAMPLE TOTALS (Cols O-R, Rows 28-36)
# =========================================================================
$dashboard.Range("O28:R28").Merge()
$dashboard.Cells.Item(28, 15) = "ASSEMBLY DENSITY & SAMPLE TOTALS"
$dashboard.Range("O28:R28").Font.Bold = $true
$dashboard.Range("O28:R28").Font.Size = 10
$dashboard.Range("O28:R28").Font.Color = Get-OleColor 255 255 255
$dashboard.Range("O28:R28").Interior.Color = Get-OleColor 31 78 120
$dashboard.Range("O28:R28").HorizontalAlignment = -4108

$dashboard.Cells.Item(29, 15) = "Assembly Sample"
$dashboard.Cells.Item(29, 16) = "Line Items"
$dashboard.Cells.Item(29, 17) = "Total Qty"
$dashboard.Cells.Item(29, 18) = "Total Wt (lbs)"
$dashboard.Range("O29:R29").Font.Bold = $true
$dashboard.Range("O29:R29").Font.Size = 9
$dashboard.Range("O29:R29").Interior.Color = Get-OleColor 216 228 188
$dashboard.Range("O29:R29").Borders.LineStyle = 1
$dashboard.Range("O29:R29").Borders.Weight = 2
$dashboard.Range("O29:R29").Borders.Color = Get-OleColor 166 166 166

$sampleAssms = @($masterData | ForEach-Object { $_.Assembly } | Where-Object { $_ } | Select-Object -Unique -First 5)
if ($sampleAssms.Count -eq 0) { $sampleAssms = @("11137101") }
$asRow = 30
foreach ($asm in $sampleAssms) {
    $dashboard.Cells.Item($asRow, 15) = $asm
    $dashboard.Cells.Item($asRow, 16).Formula = "=COUNTIF('Master BOM'!`$B`$2:`$B`$$lastMbRow, O$asRow)"
    $dashboard.Cells.Item($asRow, 17).Formula = "=SUMIF('Master BOM'!`$B`$2:`$B`$$lastMbRow, O$asRow, 'Master BOM'!`$F`$2:`$F`$$lastMbRow)"
    $dashboard.Cells.Item($asRow, 18).Formula = "=SUMIF('Master BOM'!`$B`$2:`$B`$$lastMbRow, O$asRow, 'Master BOM'!`$N`$2:`$N`$$lastMbRow)"
    $dashboard.Cells.Item($asRow, 16).NumberFormat = "#,##0"
    $dashboard.Cells.Item($asRow, 17).NumberFormat = "#,##0"
    $dashboard.Cells.Item($asRow, 18).NumberFormat = "#,##0.00"
    $dashboard.Range("O$asRow:R$asRow").Borders.LineStyle = 1
    $dashboard.Range("O$asRow:R$asRow").Borders.Weight = 2
    $dashboard.Range("O$asRow:R$asRow").Borders.Color = Get-OleColor 220 225 230
    $dashboard.Cells.Item($asRow, 15).Interior.Color = Get-OleColor 248 249 251
    $asRow++
}

# Assembly Sample Total
$dashboard.Cells.Item($asRow, 15) = "SAMPLE TOTAL"
$dashboard.Cells.Item($asRow, 16).Formula = "=SUM(P30:P$($asRow - 1))"
$dashboard.Cells.Item($asRow, 17).Formula = "=SUM(Q30:Q$($asRow - 1))"
$dashboard.Cells.Item($asRow, 18).Formula = "=SUM(R30:R$($asRow - 1))"
$dashboard.Range("O$asRow:R$asRow").Font.Bold = $true
$dashboard.Range("O$asRow:R$asRow").Interior.Color = Get-OleColor 235 241 222
$dashboard.Cells.Item($asRow, 16).NumberFormat = "#,##0"
$dashboard.Cells.Item($asRow, 17).NumberFormat = "#,##0"
$dashboard.Cells.Item($asRow, 18).NumberFormat = "#,##0.00"
$dashboard.Range("O$asRow:R$asRow").Borders.LineStyle = 1
$dashboard.Range("O$asRow:R$asRow").Borders.Weight = 2
$dashboard.Range("O$asRow:R$asRow").Borders.Color = Get-OleColor 166 166 166

# =========================================================================
# SECTION 10: ESTIMATING & PRODUCTION RATIOS (Cols T-W, Rows 28-36)
# =========================================================================
$dashboard.Range("T28:W28").Merge()
$dashboard.Cells.Item(28, 20) = "ESTIMATING & PRODUCTION RATIOS"
$dashboard.Range("T28:W28").Font.Bold = $true
$dashboard.Range("T28:W28").Font.Size = 10
$dashboard.Range("T28:W28").Font.Color = Get-OleColor 255 255 255
$dashboard.Range("T28:W28").Interior.Color = Get-OleColor 31 78 120
$dashboard.Range("T28:W28").HorizontalAlignment = -4108

$dashboard.Cells.Item(29, 20) = "KPI / Ratio Metric"
$dashboard.Range("T29:U29").Merge()
$dashboard.Cells.Item(29, 22) = "Formula Value"
$dashboard.Cells.Item(29, 23) = "Units"
$dashboard.Range("T29:W29").Font.Bold = $true
$dashboard.Range("T29:W29").Font.Size = 9
$dashboard.Range("T29:W29").Interior.Color = Get-OleColor 216 228 188
$dashboard.Range("T29:W29").Borders.LineStyle = 1
$dashboard.Range("T29:W29").Borders.Weight = 2
$dashboard.Range("T29:W29").Borders.Color = Get-OleColor 166 166 166

$ratios = @(
    @{ Name = "Overall Avg Wt per Piece"; Fml = "=IF(B10>0, B11/B10, 0)"; Unit = "lbs / pc"; Fmt = "#,##0.00" },
    @{ Name = "Plate Weight Percentage"; Fml = "=IF(B11>0, H18/B11, 0)"; Unit = "% of total"; Fmt = "0.0%" },
    @{ Name = "Profile Weight Percentage"; Fml = "=IF(B11>0, H19/B11, 0)"; Unit = "% of total"; Fmt = "0.0%" },
    @{ Name = "Hardware Weight Percentage"; Fml = "=IF(B11>0, H20/B11, 0)"; Unit = "% of total"; Fmt = "0.0%" },
    @{ Name = "Shop Operations per Assembly"; Fml = "=IF(B13>0, L35/B13, 0)"; Unit = "ops / assm"; Fmt = "#,##0.0" },
    @{ Name = "Shop Operations per Ton"; Fml = "=IF(B12>0, L35/B12, 0)"; Unit = "ops / ton"; Fmt = "#,##0.0" }
)

$rtRow = 30
foreach ($rt in $ratios) {
    $dashboard.Cells.Item($rtRow, 20) = $rt.Name
    $dashboard.Range("T$rtRow:U$rtRow").Merge()
    $dashboard.Cells.Item($rtRow, 22).Formula = $rt.Fml
    $dashboard.Cells.Item($rtRow, 23) = $rt.Unit
    $dashboard.Cells.Item($rtRow, 22).NumberFormat = $rt.Fmt
    $dashboard.Range("T$rtRow:W$rtRow").Borders.LineStyle = 1
    $dashboard.Range("T$rtRow:W$rtRow").Borders.Weight = 2
    $dashboard.Range("T$rtRow:W$rtRow").Borders.Color = Get-OleColor 220 225 230
    $dashboard.Cells.Item($rtRow, 20).Interior.Color = Get-OleColor 248 249 251
    $rtRow++
}

# --- ALIGNMENT & STYLING ---
$dashboard.Range("A8:W37").HorizontalAlignment = -4108
$dashboard.Range("A8:W37").VerticalAlignment = -4108

# Left-align text / description columns
$dashboard.Range("A9:A26").HorizontalAlignment = -4131
$dashboard.Range("E9:E15").HorizontalAlignment = -4131
$dashboard.Range("E18:E23").HorizontalAlignment = -4131
$dashboard.Range("E30:E35").HorizontalAlignment = -4131
$dashboard.Range("J9:J26").HorizontalAlignment = -4131
$dashboard.Range("J30:J35").HorizontalAlignment = -4131
$dashboard.Range("O9:O26").HorizontalAlignment = -4131
$dashboard.Range("O30:O35").HorizontalAlignment = -4131
$dashboard.Range("T9:T26").HorizontalAlignment = -4131
$dashboard.Range("T30:U35").HorizontalAlignment = -4131

# Column widths
$dashboard.Columns.Item(1).ColumnWidth = 30
$dashboard.Columns.Item(2).ColumnWidth = 16
$dashboard.Columns.Item(3).ColumnWidth = 22
$dashboard.Columns.Item(4).ColumnWidth = 4
$dashboard.Columns.Item(5).ColumnWidth = 24
$dashboard.Columns.Item(6).ColumnWidth = 12
$dashboard.Columns.Item(7).ColumnWidth = 12
$dashboard.Columns.Item(8).ColumnWidth = 16
$dashboard.Columns.Item(9).ColumnWidth = 4
$dashboard.Columns.Item(10).ColumnWidth = 14
$dashboard.Columns.Item(11).ColumnWidth = 12
$dashboard.Columns.Item(12).ColumnWidth = 12
$dashboard.Columns.Item(13).ColumnWidth = 16
$dashboard.Columns.Item(14).ColumnWidth = 4
$dashboard.Columns.Item(15).ColumnWidth = 26
$dashboard.Columns.Item(16).ColumnWidth = 12
$dashboard.Columns.Item(17).ColumnWidth = 12
$dashboard.Columns.Item(18).ColumnWidth = 16
$dashboard.Columns.Item(19).ColumnWidth = 4
$dashboard.Columns.Item(20).ColumnWidth = 16
$dashboard.Columns.Item(21).ColumnWidth = 12
$dashboard.Columns.Item(22).ColumnWidth = 12
$dashboard.Columns.Item(23).ColumnWidth = 16

# Builds the QPR sheets (one per TL, or per TL + sequence) in $Workbook. Returns the number of sheets made.
# -ReuseFirstSheet: the standalone QPR workbook uses its empty first sheet.
# -Linked: sheets go into the master BOM workbook; the Job: box follows Settings and the due / paint line follows Sequence Notes.
function Add-QualityProcessSheets {
    param(
        $Workbook,
        [System.Collections.Generic.List[PSCustomObject]]$MasterData,
        [string]$QprJobNumber,
        [string]$GroupBy,  # "TL", "Assembly", or "Sequence"
        [bool]$ReuseFirstSheet = $false,
        [bool]$Linked = $false,
        [string]$CustomerJob = "",
        [string]$OurJob = "",
        [bool]$HasSequenceNotes = $false
    )
    $wb = $Workbook

    $xlContinuous    = 1
    $xlThin          = 2
    $xlMedium        = -4138
    $xlNoneColorIdx  = -4142
    $xlCenter        = -4108
    $xlBottom        = -4107
    $xlLeft          = -4131
    $xlHoriz         = -4128
    $grayBg          = 14277081

    # Helper: set a single border side by literal index (avoids variable-cast COM error)
    # Uses the Range's BorderAround trick: set all borders then we handle sides separately via
    # individual cell references. For targeted single-side ops we call this small helper.
    function Set-BorderSide ($cellOrRange, [int]$side, [int]$style, [int]$weight) {
        # $side: 7=left 8=top 9=bottom 10=right
        try {
            $bd = $cellOrRange.Borders.Item($side)
            $bd.LineStyle = $style
            $bd.Weight    = $weight
        } catch {
            # fallback: skip per-side tweak if COM refuses
        }
    }

    # TL order is numeric (TL12 before TL118), not alphabetical
    $tlNumberOf = { param($name) $d = "$name" -replace '\D', ''; if ($d) { [int]$d } else { 0 } }
    if ($GroupBy -eq "TL") {
        $groups = @($MasterData | Group-Object TL | Sort-Object @{ Expression = { & $tlNumberOf $_.Name } }, Name)
    } elseif ($GroupBy -eq "Sequence") {
        # One sheet per TL + sequence (first 4 digits of assembly), so the sequence sheets still say which TL they came from
        $groups = @($MasterData | Group-Object {
            $assm = $_.Assembly
            $seq = if ($assm -match '^(\d{4})') { $Matches[1] } else { $assm.Substring(0, [Math]::Min(4, $assm.Length)) }
            "$($_.TL)`t$seq"
        } | Sort-Object @{ Expression = { & $tlNumberOf (($_.Name -split "`t", 2)[0]) } }, Name)
    } else {
        $groups = @($MasterData | Group-Object Assembly | Sort-Object Name)
    }

    if ($groups.Count -eq 0) {
        Write-Log "No data found for Quality Process Report." "Yellow"
        return 0
    }

    $headerDefs = @(
        [PSCustomObject]@{ Col=1;  Label="QTY";               Orient=$xlHoriz; Gray=$false; Va=$xlCenter; ThickL=$true  }
        [PSCustomObject]@{ Col=2;  Label="PART #";             Orient=$xlHoriz; Gray=$false; Va=$xlCenter; ThickL=$true  }
        [PSCustomObject]@{ Col=3;  Label="ITEM DESCRIPTION";   Orient=$xlHoriz; Gray=$false; Va=$xlCenter; ThickL=$false }
        [PSCustomObject]@{ Col=4;  Label="MATERIAL SIZE";      Orient=45;       Gray=$true;  Va=$xlBottom; ThickL=$false }
        [PSCustomObject]@{ Col=5;  Label="CUT LENGTH";         Orient=45;       Gray=$false; Va=$xlBottom; ThickL=$false }
        [PSCustomObject]@{ Col=6;  Label="HOLE SIZE";          Orient=45;       Gray=$true;  Va=$xlBottom; ThickL=$false }
        [PSCustomObject]@{ Col=7;  Label="LAYOUT";             Orient=45;       Gray=$false; Va=$xlBottom; ThickL=$false }
        [PSCustomObject]@{ Col=8;  Label="FIT-UP";             Orient=45;       Gray=$true;  Va=$xlBottom; ThickL=$false }
        [PSCustomObject]@{ Col=9;  Label="WELD SIZE";          Orient=45;       Gray=$false; Va=$xlBottom; ThickL=$false }
        [PSCustomObject]@{ Col=10; Label="WELDER I.D. STAMP";  Orient=45;       Gray=$true;  Va=$xlBottom; ThickL=$false }
        [PSCustomObject]@{ Col=11; Label="PART NUMBER STAMP";  Orient=45;       Gray=$false; Va=$xlBottom; ThickL=$false }
        [PSCustomObject]@{ Col=12; Label="SURFACE PREP.";      Orient=45;       Gray=$true;  Va=$xlBottom; ThickL=$false }
        [PSCustomObject]@{ Col=13; Label="COATING";            Orient=45;       Gray=$false; Va=$xlBottom; ThickL=$false }
    )

    $sheetIndex = 0
    foreach ($grp in $groups) {
        $sheetIndex++
        # Sheet / job label: {job} - {TL}, or {job} - {TL} - {sequence} when grouped by sequence
        $labelParts = @()
        if ($QprJobNumber) { $labelParts += $QprJobNumber }
        if ($GroupBy -eq "Sequence") {
            $seqTl, $seqNum = $grp.Name -split "`t", 2
            if ($seqTl) { $labelParts += $seqTl }
            $labelParts += $seqNum
        }
        else {
            $labelParts += $(if ($grp.Name) { $grp.Name } else { "(No TL)" })
        }
        $jobLabel  = $labelParts -join " - "
        $sheetName = ($jobLabel -replace '[\\\/\?\*\[\]\:]', '_')
        if ($sheetName.Length -gt 31) { $sheetName = $sheetName.Substring(0, 31) }

        $ws = if ($sheetIndex -eq 1 -and $ReuseFirstSheet) {
            $wb.Sheets.Item(1)
        } else {
            $wb.Sheets.Add([Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count))
        }
        if ($Linked) {
            # In the master workbook other tabs already exist: keep the QPR tab name unique
            $baseName = $sheetName; $n = 1
            while (@($wb.Sheets | Where-Object { $_.Name -eq $sheetName -and $_.Index -ne $ws.Index }).Count -gt 0) {
                $n++; $suffix = " ($n)"
                $sheetName = $baseName.Substring(0, [Math]::Min($baseName.Length, 31 - $suffix.Length)) + $suffix
            }
        }
        $ws.Name = $sheetName

        # Column widths
        $ws.Columns.Item(1).ColumnWidth  = 6
        $ws.Columns.Item(2).ColumnWidth  = 10
        $ws.Columns.Item(3).ColumnWidth  = 30
        for ($c = 4; $c -le 16; $c++) { $ws.Columns.Item($c).ColumnWidth = 6 }
        $ws.Columns.Item(17).ColumnWidth = 3.43

        # Each PageSetup property is a round trip to the printer driver (seconds each on a network printer); batch them
        try { $ws.Application.PrintCommunication = $false } catch { }
        $ps = $ws.PageSetup
        $ps.Orientation   = 2
        $ps.Zoom          = $false
        $ps.FitToPagesWide = 1
        $ps.FitToPagesTall = $false
        $ps.LeftMargin    = 7.2
        $ps.RightMargin   = 7.2
        $ps.TopMargin     = 7.2
        $ps.BottomMargin  = 7.2
        $ps.HeaderMargin  = 0
        $ps.FooterMargin  = 0
        $ps.CenterHeader  = ""
        $ps.LeftHeader    = ""
        $ps.RightHeader   = ""
        $ps.CenterFooter  = ""
        $ps.LeftFooter    = ""
        $ps.RightFooter   = ""
        try { $ws.Application.PrintCommunication = $true } catch { }

        # Row heights
        $ws.Rows.Item(1).RowHeight = 16.5
        $ws.Rows.Item(2).RowHeight = 16.5
        $ws.Rows.Item(3).RowHeight = 16.5
        $ws.Rows.Item(4).RowHeight = 21.75
        $ws.Rows.Item(5).RowHeight = 74.25

        # --- Title R1C3:R3C11 ---
        $ws.Range($ws.Cells.Item(1,3), $ws.Cells.Item(3,11)).Merge()
        $ws.Cells.Item(1,3).Value2              = "          PROJECT QUALITY PROCESS REPORT"
        $ws.Cells.Item(1,3).Font.Name           = "Arial Narrow"
        $ws.Cells.Item(1,3).Font.Size           = 16
        $ws.Cells.Item(1,3).Font.Bold           = $true
        $ws.Cells.Item(1,3).HorizontalAlignment = $xlLeft
        $ws.Cells.Item(1,3).VerticalAlignment   = $xlCenter

        # Job Number label R1C12:C13, value R1C14:C16 with bottom underline
        $ws.Range($ws.Cells.Item(1,12), $ws.Cells.Item(1,13)).Merge()
        $ws.Cells.Item(1,12).Value2    = "Job:"
        $ws.Cells.Item(1,12).Font.Name = "Arial Narrow"
        $ws.Cells.Item(1,12).Font.Bold = $true
        $jnRange = $ws.Range($ws.Cells.Item(1,14), $ws.Cells.Item(1,16))
        $jnRange.Merge()
        $ws.Cells.Item(1,14).Value2    = $jobLabel   # mirrors the sheet name (Excel cuts sheet names at 31 characters, this cell does not)
        if ($Linked -and (($OurJob -and $QprJobNumber -eq $OurJob) -or ($CustomerJob -and $QprJobNumber -eq $CustomerJob))) {
            # Job name left at the default: follow Settings (our job #, else the customer job #)
            $jobNameRef = if ($OurJob -and $QprJobNumber -eq $OurJob) { "Set_OurJob" } else { "Set_CustomerJob" }
            $tlText = if ($GroupBy -eq "Sequence") { $seqTl } else { $(if ($grp.Name) { $grp.Name } else { "(No TL)" }) }
            $jobParts = @($jobNameRef, """$tlText""")
            if ($GroupBy -eq "Sequence") { $jobParts += """$seqNum""" }
            $ws.Cells.Item(1,14).Formula = "=TEXTJOIN("" - "",TRUE," + ($jobParts -join ",") + ")"
        }
        $ws.Cells.Item(1,14).Font.Name = "Arial Narrow"
        $jnRange.ShrinkToFit = $true
        Set-BorderSide $jnRange 9 $xlContinuous $xlThin   # bottom underline

        # Inspector R2C12:C13, write-in area R2C14:C16 top+bottom lines
        $ws.Range($ws.Cells.Item(2,12), $ws.Cells.Item(2,13)).Merge()
        $ws.Cells.Item(2,12).Value2    = "Inspector:"
        $ws.Cells.Item(2,12).Font.Name = "Arial Narrow"
        $ws.Cells.Item(2,12).Font.Bold = $true
        $insRange = $ws.Range($ws.Cells.Item(2,14), $ws.Cells.Item(2,16))
        $insRange.Merge()
        Set-BorderSide $insRange 8 $xlContinuous $xlThin   # top
        Set-BorderSide $insRange 9 $xlContinuous $xlThin   # bottom

        # Date R3C12:C13, write-in area R3C14:C16 top+bottom lines
        $ws.Range($ws.Cells.Item(3,12), $ws.Cells.Item(3,13)).Merge()
        $ws.Cells.Item(3,12).Value2    = "Date:"
        $ws.Cells.Item(3,12).Font.Name = "Arial Narrow"
        $ws.Cells.Item(3,12).Font.Bold = $true
        $dtRange = $ws.Range($ws.Cells.Item(3,14), $ws.Cells.Item(3,16))
        $dtRange.Merge()
        Set-BorderSide $dtRange 8 $xlContinuous $xlThin    # top
        Set-BorderSide $dtRange 9 $xlContinuous $xlThin    # bottom

        # --- Row 4 separator: medium bottom border across C3:C12 and C13:C16 ---
        $sep1 = $ws.Range($ws.Cells.Item(4,3), $ws.Cells.Item(4,12))
        $sep1.Merge()
        if ($Linked -and $HasSequenceNotes -and $GroupBy -eq "Sequence") {
            # Due date and paint / REVISES note for this TL + sequence, read live from the Sequence Notes tab
            $seqKey = """$seqTl|$seqNum"""
            $noteFormula = "=TRIM(" + (Get-SeqNoteRef "I" $seqKey) + "&IF(" + (Get-SeqNoteRef "H" $seqKey) + "<>"""","" - ""&" + (Get-SeqNoteRef "H" $seqKey) + ",""""))"
            $ws.Cells.Item(4,3).Formula = $noteFormula
            $ws.Cells.Item(4,3).Font.Name = "Arial Narrow"
            $ws.Cells.Item(4,3).Font.Size = 11
            $ws.Cells.Item(4,3).Font.Bold = $true
            $ws.Cells.Item(4,3).HorizontalAlignment = $xlLeft
            $ws.Cells.Item(4,3).VerticalAlignment = $xlBottom
            $sep1.ShrinkToFit = $true
        }
        Set-BorderSide $sep1 9 $xlContinuous $xlMedium
        $sep2 = $ws.Range($ws.Cells.Item(4,13), $ws.Cells.Item(4,16))
        $sep2.Merge()
        Set-BorderSide $sep2 9 $xlContinuous $xlMedium

        # --- Header row 5 ---
        foreach ($hd in $headerDefs) {
            $cell = $ws.Cells.Item(5, $hd.Col)
            $cell.Value2              = $hd.Label
            $cell.Font.Name          = "Arial Narrow"
            $cell.Font.Size          = 10
            $cell.Font.Bold          = $true
            $cell.Orientation        = $hd.Orient
            $cell.VerticalAlignment  = $hd.Va
            $cell.HorizontalAlignment = $xlCenter
            $cell.WrapText           = $false
            if ($hd.Gray) {
                $cell.Interior.Color = $grayBg
            } else {
                $cell.Interior.ColorIndex = $xlNoneColorIdx
            }
            $cell.Borders.LineStyle = $xlContinuous
            $cell.Borders.Weight    = $xlThin
            if ($hd.ThickL) { Set-BorderSide $cell 7 $xlContinuous $xlMedium }
        }

        # --- Data rows: main-mark assemblies only ---
        $mainMarks = @($grp.Group |
            Where-Object { $_.PartMark -eq $_.Assembly -or $_.RawPartMark -eq $_.Assembly } |
            Group-Object Assembly |
            ForEach-Object { $_.Group[0] } |
            Sort-Object Assembly)

        $dataRow = 6
        foreach ($part in $mainMarks) {
            $ws.Rows.Item($dataRow).RowHeight = 16

            # C1: QTY â€” medium left border
            $ws.Cells.Item($dataRow, 1) = [int]$part.Qty
            $c1 = $ws.Cells.Item($dataRow, 1)
            $c1.Font.Name            = "Arial Narrow"
            $c1.Font.Size            = 11
            $c1.HorizontalAlignment  = $xlCenter
            $c1.Interior.ColorIndex  = $xlNoneColorIdx
            $c1.Borders.LineStyle    = $xlContinuous
            $c1.Borders.Weight       = $xlThin
            Set-BorderSide $c1 7 $xlContinuous $xlMedium

            # C2: PART NUMBER â€” medium left border
            $ws.Cells.Item($dataRow, 2) = [string]$part.PartMark
            $c2 = $ws.Cells.Item($dataRow, 2)
            $c2.Font.Name            = "Arial Narrow"
            $c2.Font.Size            = 11
            $c2.HorizontalAlignment  = $xlCenter
            $c2.Interior.ColorIndex  = $xlNoneColorIdx
            $c2.Borders.LineStyle    = $xlContinuous
            $c2.Borders.Weight       = $xlThin
            Set-BorderSide $c2 7 $xlContinuous $xlMedium

            # C3: ITEM DESCRIPTION
            $ws.Cells.Item($dataRow, 3) = [string]$part.Description
            $c3 = $ws.Cells.Item($dataRow, 3)
            $c3.Font.Name            = "Arial Narrow"
            $c3.Font.Size            = 11
            $c3.HorizontalAlignment  = $xlLeft
            $c3.Interior.ColorIndex  = $xlNoneColorIdx
            $c3.Borders.LineStyle    = $xlContinuous
            $c3.Borders.Weight       = $xlThin

            for ($cc = 4; $cc -le 13; $cc++) {
                $cell = $ws.Cells.Item($dataRow, $cc)
                if ($headerDefs[$cc - 1].Gray) { $cell.Interior.Color = $grayBg } else { $cell.Interior.ColorIndex = $xlNoneColorIdx }
                $cell.Borders.LineStyle = $xlContinuous
                $cell.Borders.Weight    = $xlThin
            }

            # C14-C16: merged notes column, thin borders all around
            $noteRange = $ws.Range($ws.Cells.Item($dataRow, 14), $ws.Cells.Item($dataRow, 16))
            $noteRange.Merge()
            $noteRange.Borders.LineStyle = $xlContinuous
            $noteRange.Borders.Weight    = $xlThin

            $dataRow++
        }

        # --- Bottom section (after last data row) ---
        # Blank separator
        $ws.Rows.Item($dataRow).RowHeight = 16
        Set-BorderSide ($ws.Cells.Item($dataRow, 1)) 8 $xlContinuous $xlThin
        $dataRow++

        # Instructions text: **INITIALS ARE TO BE PLACED...** merged C2:C16
        $ws.Rows.Item($dataRow).RowHeight = 16
        $instrRange = $ws.Range($ws.Cells.Item($dataRow, 2), $ws.Cells.Item($dataRow, 16))
        $instrRange.Merge()
        $ws.Cells.Item($dataRow, 2).Value2    = "**INITIALS ARE TO BE PLACED IN EACH BOX TO IDENTIFY THE CORRESPONDING ACTIVITY**"
        $ws.Cells.Item($dataRow, 2).Font.Name = "Arial Narrow"
        $ws.Cells.Item($dataRow, 2).Font.Size = 9
        $ws.Cells.Item($dataRow, 2).Font.Bold = $true
        $dataRow += 3  # skip 2 blank rows

        # Inspector signature row
        $ws.Rows.Item($dataRow).RowHeight = 16
        $ws.Range($ws.Cells.Item($dataRow, 1), $ws.Cells.Item($dataRow, 2)).Merge()
        $ws.Cells.Item($dataRow, 1).Value2    = "Inspector:"
        $ws.Cells.Item($dataRow, 1).Font.Name = "Arial Narrow"
        $ws.Cells.Item($dataRow, 1).Font.Bold = $true
        $sigR1 = $ws.Range($ws.Cells.Item($dataRow, 3), $ws.Cells.Item($dataRow, 5))
        $sigR1.Merge()
        Set-BorderSide $sigR1 9 $xlContinuous $xlThin
        $ws.Cells.Item($dataRow, 8).Value2    = "Date:"
        $ws.Cells.Item($dataRow, 8).Font.Name = "Arial Narrow"
        $ws.Cells.Item($dataRow, 8).Font.Bold = $true
        $dtR1 = $ws.Range($ws.Cells.Item($dataRow, 9), $ws.Cells.Item($dataRow, 10))
        $dtR1.Merge()
        Set-BorderSide $dtR1 9 $xlContinuous $xlThin
        $dataRow += 3  # skip 2 blank rows

        # Production Manager signature row
        $ws.Rows.Item($dataRow).RowHeight = 16
        $ws.Range($ws.Cells.Item($dataRow, 1), $ws.Cells.Item($dataRow, 2)).Merge()
        $ws.Cells.Item($dataRow, 1).Value2    = "Production Manager:"
        $ws.Cells.Item($dataRow, 1).Font.Name = "Arial Narrow"
        $ws.Cells.Item($dataRow, 1).Font.Bold = $true
        $sigR2 = $ws.Range($ws.Cells.Item($dataRow, 3), $ws.Cells.Item($dataRow, 5))
        $sigR2.Merge()
        Set-BorderSide $sigR2 9 $xlContinuous $xlThin
        $ws.Cells.Item($dataRow, 8).Value2    = "Date:"
        $ws.Cells.Item($dataRow, 8).Font.Name = "Arial Narrow"
        $ws.Cells.Item($dataRow, 8).Font.Bold = $true
        $dtR2 = $ws.Range($ws.Cells.Item($dataRow, 9), $ws.Cells.Item($dataRow, 10))
        $dtR2.Merge()
        Set-BorderSide $dtR2 9 $xlContinuous $xlThin
    }

    return $groups.Count
}

function Write-QualityProcessReport {
    param(
        [System.Collections.Generic.List[PSCustomObject]]$MasterData,
        [string]$ProjectName,
        [string]$JobNumber,
        [string]$QprJobNumber,  # Job number for sheet naming
        [string]$GroupBy  # "TL", "Assembly", or "Sequence"
    )

    $xlApp = New-Object -ComObject Excel.Application
    $xlApp.Visible = $false
    $xlApp.DisplayAlerts = $false
    $xlApp.ScreenUpdating = $false

    try {
        $wb = $xlApp.Workbooks.Add()
        while ($wb.Sheets.Count -gt 1) { $wb.Sheets.Item($wb.Sheets.Count).Delete() }

        $made = @(Add-QualityProcessSheets -Workbook $wb -MasterData $MasterData -QprJobNumber $QprJobNumber -GroupBy $GroupBy -ReuseFirstSheet $true)[-1]
        if (-not $made) { $wb.Close($false); return $null }

        # Save
        $safeProjectName = $ProjectName -replace '[\\/:*?"<>|]', '_'
        $stamp   = Get-Date -Format "yyyyMMdd-HHmmss"
        $qprPath = Join-Path (Get-Location) "$safeProjectName - Job $JobNumber - QPR $stamp.xlsx"
        if (Test-Path $qprPath) { Remove-Item $qprPath -Force -ErrorAction SilentlyContinue }
        $wb.Sheets.Item(1).Activate()
        $wb.SaveAs($qprPath)
        $wb.Close($false)

        Add-OutputFile $qprPath
        Write-Log "Quality Process Report saved to:" "Green"
        Write-Log " -> $qprPath" "Yellow"
        return $qprPath
    }
    finally {
        $xlApp.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xlApp) | Out-Null
        [gc]::Collect()
        [gc]::WaitForPendingFinalizers()
    }
}


# --- QPR OPTIONS (asked here so the QPR can also become tabs in this workbook) ---
Write-Section "Quality Process Report (QPR)"
Write-Host "  [N] No (default): skip it"
Write-Host "  [Y] Yes: shop-floor inspection sheets, added as tabs to the BOM and saved as their own workbook"
Write-Host ""
$qprDefaultYes = ($updateMode -and $prevState -and $prevState.Qpr)
$qprChoice = Read-Host "Generate Quality Process Report (QPR)? [Y]es / [N]o (default: $(if ($qprDefaultYes) { 'Yes, as last time' } else { 'No' }))"
if (-not $qprChoice.Trim() -and $qprDefaultYes) { $qprChoice = 'y' }
if ($qprChoice -match '^(y|yes)$') {
    Write-Host ""
    if ($ourJobNumber) {
        # Already asked once for the labels / work orders: the QPR uses the same job number (sheet prefix and the Job: box)
        $qprJobNumber = $ourJobNumber
        Write-Host "  QPR job name: $qprJobNumber  (your job number from above, e.g. '$qprJobNumber - TL1282')"
    }
    else {
        Write-Host "  Job name is the sheet prefix and the Job: box, e.g. '12-345' -> '12-345 - TL1282'"
        $qprJobInput = Read-Host "Job name (default: $jobNumber)"
        $qprJobNumber = if ($qprJobInput) { $qprJobInput } else { $jobNumber }
    }

    Write-Host ""
    Write-Host "  [S] TL, then sequence (default): one sheet per TL + sequence   $qprJobNumber - TL1296 - 5131 | $qprJobNumber - TL1296 - 5132"
    Write-Host "  [T] TL only: one sheet per transmittal                        $qprJobNumber - TL1282 | $qprJobNumber - TL1296"
    Write-Host ""
    $qprGroupChoice = Read-Host "Organize sheets by [S] TL then sequence (default) or [T]L only?"
    $qprGroupBy = if ($qprGroupChoice -match '^(t|tl)$') { "TL" } else { "Sequence" }
    if (-not $qprGroupChoice.Trim() -and $updateMode -and $prevState -and $prevState.QprBy -eq 'TL') { $qprGroupBy = "TL" }
}

# --- TAB: FOLDER LABELS (only when a Required Assm workbook was chosen) ---
if ($requiredAssmPath) {
    Write-Log "Building Folder Labels tab from $([System.IO.Path]::GetFileName($requiredAssmPath))..."
    try {
        $labelData = @($allWorkbookTLs)   # read once, before the Master BOM was built
        if ($allTLs.Count -gt 0) {
            $runNumbers = @($allTLs | ForEach-Object { [int]($_ -replace '\D', '0') })
            $skipped = @($labelData | Where-Object { $runNumbers -notcontains $_.Number } | ForEach-Object { $_.TL })
            if ($skipped.Count -gt 0) { Write-Log "No label for $($skipped -join ', '): not in the KSS files selected for this run." "Yellow" }
            $labelData = @($labelData | Where-Object { $runNumbers -contains $_.Number })
            $missingLabels = @($runNumbers | Where-Object { $n = $_; -not (@($labelData | Where-Object { $_.Number -eq $n })) })
            if ($missingLabels.Count -gt 0) { Write-Log "No Required Assm entry for TL$($missingLabels -join ', TL'); no label made for it." "Yellow" }
        }
        if ($labelData.Count -eq 0) {
            Write-Log "No transmittals with assemblies found in the Required Assm workbook; skipping the Folder Labels tab." "Yellow"
        }
        else {
            $tlLabelData = @($labelData | Sort-Object Number)
            # One label per folder = one per (TL, sequence), ordered by TL number then sequence
            $labelData = @($labelData | Sort-Object Number | ForEach-Object {
                $tl = $_
                foreach ($seq in $tl.Sequences) {
                    $note = $tl.SeqNotes[$seq]
                    $due = if ($note -and $note.DueDate) { $note.DueDate } else { $tl.DueDate }
                    $coat = if ($note -and $note.Coating) { $note.Coating } else { $tl.Coating }
                    $notes = $coat
                    if ($tl.IsRev) {
                        # REV: name the transmittals that hold the same assembly numbers in this sequence (non-REV ones preferred)
                        $hits = @(Get-RevisedTransmittals -Tl $tl -AllTLs $allWorkbookTLs -Sequences @($seq))
                        if ($hits.Count -gt 0) { $notes = (@("REVISES $(($hits | ForEach-Object { $_.TL }) -join ', ')", $coat) | Where-Object { $_ }) -join " - " }
                    }
                    [PSCustomObject]@{ TL = $tl.TL; IsRev = $tl.IsRev; Sequence = $seq; DueDate = $due; Notes = $notes }
                }
            })
            [void](Add-FolderLabelSheet -Workbook $workbook -Labels $labelData)
            foreach ($l in $labelData) {
                $line1 = (@($ourJobNumber, $l.TL, $l.Sequence) | Where-Object { $_ }) -join " - "
                Write-Log "  Label: $line1 | $($l.Notes) | $($l.DueDate)" "Cyan"
            }
            Write-Log "Folder Labels tab ready: $($labelData.Count) label(s). Print that tab on the DYMO LabelWriter 450 (30277 File Folder, 2 up)." "Green"
            [void](Add-TlLabelSheet -Workbook $workbook -TLs $tlLabelData -AllTLs $allWorkbookTLs)
            Write-Log "TL Labels tab ready: $($tlLabelData.Count) label(s) (one per transmittal)." "Green"
        }
    }
    catch {
        Write-Log "Could not build the Folder Labels tab: $($_.Exception.Message)" "Red"
    }
}

# --- TAB: TERRA WORK ORDER (KSS mode: one work order per sequence) ---
if ($modeChoice -ne "2") {
    Write-Log "Building TERRA Work Order tab..."
    try {
        [void](Add-WorkOrderSheet -Workbook $workbook -Pages $workOrderPages -LogoBase64 $script:TerraLogoBase64)
        Write-Log "TERRA Work Order tab ready: $($workOrderPages.Count) work order(s), one per TL and sequence." "Green"
    }
    catch {
        Write-Log "Could not build the TERRA Work Order tab: $($_.Exception.Message)" "Red"
    }
}

# --- TABS: QPR (one per TL, or per TL + sequence; Job: box follows Settings, due / paint line follows Sequence Notes) ---
if ($qprChoice -match '^(y|yes)$') {
    Write-Log "Building QPR tab(s) in the BOM workbook..."
    try {
        $qprTabs = @(Add-QualityProcessSheets -Workbook $workbook -MasterData $masterData -QprJobNumber $qprJobNumber -GroupBy $qprGroupBy -Linked $true -CustomerJob $jobNumber -OurJob $ourJobNumber -HasSequenceNotes ($modeChoice -ne "2"))[-1]
        Write-Log "QPR tab(s) ready: $qprTabs ($qprGroupBy)." "Green"
    }
    catch {
        Write-Log "Could not build the QPR tabs: $($_.Exception.Message)" "Red"
    }
}

# --- STATISTICS EXTRAS (below the existing tables; schedule needs the folder rows from the Required Assm workbook) ---
try {
    $scheduleFolders = @($labelData | ForEach-Object { if ($_) { [PSCustomObject]@{ TL = $_.TL; Sequence = $_.Sequence; DueDate = $_.DueDate } } })
    if ($script:UpdateSchedDue) {
        foreach ($sf in $scheduleFolders) {
            $sk = "$($sf.TL) / $($sf.Sequence)"
            if ($sf -and $script:UpdateSchedDue.ContainsKey($sk)) { $sf.DueDate = $script:UpdateSchedDue[$sk] }
        }
    }
    Add-DashboardExtras -Dashboard $dashboard -MasterData $masterData -Folders $scheduleFolders
}
catch {
    Write-Log "Could not build the Statistics schedule section: $($_.Exception.Message)" "Red"
}
if ($script:UpdateMode -and $script:UpdateLogRows.Count -gt 0) {
    try { [void](Add-UpdateLogSheet -Workbook $workbook -Rows $script:UpdateLogRows -PreviousName ([System.IO.Path]::GetFileName($prevBom.Path))) }
    catch { Write-Log "Could not build the Update Log tab: $($_.Exception.Message)" "Yellow" }
}
# Sheet presentation setup
$dashboard.Move($workbook.Sheets.Item(1))
$workbook.Sheets.Item("Settings").Move([Type]::Missing, $dashboard)   # Settings sits right after Statistics
$dashboard.Activate()
$excel.ActiveWindow.DisplayGridlines = $true
$dashboard.Range("A7").Select()
$excel.ActiveWindow.FreezePanes = $true

# 4. SAVE FILE AND CLEANUP
Write-Log "Finalizing and saving workbook..."
$safeProjectName = $projectName -replace '[\\/:*?"<>|]', '_'
$tlNamePart = ""
if ($allTLs.Count -gt 0) {
    $tlNamePart = " - " + ($allTLs -join "_")
    if (((Get-Location).Path.Length + $safeProjectName.Length + $jobNumber.Length + $tlNamePart.Length) -gt 220) {
        $tlNamePart = " - $($allTLs[0])-$($allTLs[$allTLs.Count - 1]) ($($allTLs.Count) TLs)"
    }
}
$exportPath = Join-Path (Get-Location) "$safeProjectName - Job $jobNumber$tlNamePart BOM.xlsx"

if (Test-Path $exportPath) {
    try {
        if ($script:UpdateMode) {
            # Update: the previous workbook (and its record) is kept under a new name, never overwritten
            $backup = Join-Path (Get-Location) ([System.IO.Path]::GetFileNameWithoutExtension($exportPath) + " (before update " + (Get-Date -Format 'yyyyMMdd-HHmmss') + ").xlsx")
            Move-Item -LiteralPath $exportPath -Destination $backup -ErrorAction Stop
            $oldStateFile = Get-KissStatePath $exportPath
            if (Test-Path -LiteralPath $oldStateFile) { Move-Item -LiteralPath $oldStateFile -Destination (Get-KissStatePath $backup) -Force -ErrorAction SilentlyContinue }
            Write-Log "The previous workbook was kept as: $([System.IO.Path]::GetFileName($backup))" "Yellow"
        }
        else { Remove-Item $exportPath -Force -ErrorAction Stop }
    }
    catch {
        $stamp = Get-Date -Format "yyyyMMdd-HHmmss"
        $exportPath = Join-Path (Get-Location) "$safeProjectName - Job $jobNumber$tlNamePart BOM $stamp.xlsx"
        Write-Log "Existing workbook locked; saving to a unique file instead." "Yellow"
        Write-Log " -> $exportPath" "Yellow"
    }
}

try { $excel.PrintCommunication = $true } catch { }
try { $excel.Calculation = -4105; $excel.CalculateFull() } catch { Write-Log "Could not run the final calculation: $($_.Exception.Message)" "Yellow" }
$sheet1.Activate()
$workbook.SaveAs($exportPath)
Add-OutputFile $exportPath
if ($modeChoice -ne "2" -and $script:FreshSeeds) {
    # The "last build" record: which .kss files and what the inputs said, so the next update can tell your edits from input changes
    try {
        Save-KissState -WorkbookPath $exportPath -Fresh $script:FreshSeeds -KssFiles $kssFiles -Merge $mergeDuplicates `
            -Qpr ($qprChoice -match '^(y|yes)$') -QprBy "$qprGroupBy"
    }
    catch { Write-Log "Could not save the last-build record (updates will ask more questions): $($_.Exception.Message)" "Yellow" }
}
$workbook.Close($false)
$excel.Quit()

Write-Log "SUCCESS! Formatted workbook saved directly to:" "Green"
Write-Log " -> $exportPath" "Yellow"

[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
Remove-Variable excel
[gc]::collect()
[gc]::WaitForPendingFinalizers()


# 5. GENERATE THE SHOP SCRIPTS (DXF SORT, QUANTITIES, GRADES): one set for the whole run.
#    Each script asks at runtime which transmittals / sequences are being nested now and only handles those.
Write-Log "Generating shop scripts..." "Yellow"
if (-not (Test-Path variable:tlNames)) { $tlNames = @{} }
$plateRows = @(foreach ($item in @($masterData | Where-Object { $_.Category -eq "Plate" -and $_.PartMark })) {
    # Same transmittal the Master BOM, labels and work orders use (a REV is placed under its own TL)
    $placed = $asmByKey["$($item.TL)|$($item.Assembly)"]
    $tlName = if ($placed -and $tlNames.ContainsKey($placed.TlNumber)) { $tlNames[$placed.TlNumber] }
              elseif ($placed) { "TL$($placed.TlNumber)" }
              elseif ($item.TL) { "$($item.TL)" }
              else { [System.IO.Path]::GetFileNameWithoutExtension("$($item.SourceFile)") }
    $assm = "$($item.Assembly)"
    [PSCustomObject]@{
        Mark = "$($item.PartMark)"; Size = "$($item.Size)"; Grade = "$($item.Grade)"
        TL = ($tlName -replace '[\\/:*?"<>|%!]', '_')
        Seq = if ($assm.Length -ge 4) { $assm.Substring(0, 4) } else { $assm }
        Qty = [int][Math]::Round([double]$item.Qty)
    }
})
$scriptLabel = if ($allTLs.Count -gt 0) { ($allTLs -join '_') } else { "ALL-KSS" }
if ($scriptLabel.Length -gt 60) { $scriptLabel = "$($allTLs[0])-$($allTLs[-1])" }
$scriptLabel = $scriptLabel -replace '[\\/:*?"<>|]', '_'
$shopScriptSet = Write-ShopScripts -PlateRows $plateRows -ProjectName $projectName -JobNumber $jobNumber -Label $scriptLabel
if ($shopScriptSet) { Write-Log "Shop scripts ready. Run one: it asks which transmittals / sequences you are nesting now." "Green" }
else { Write-Log "No plates in the output; skipping shop scripts." "Yellow" }


# =====================================================================
# 6. OPTIONAL: QUALITY PROCESS REPORT (standalone workbook; the questions were asked before the BOM workbook was built)
# =====================================================================

if ($qprChoice -match '^(y|yes)$') {
    Write-QualityProcessReport -MasterData $masterData -ProjectName $projectName -JobNumber $jobNumber -QprJobNumber $qprJobNumber -GroupBy $qprGroupBy
}

# =====================================================================
# 7. DONE: list what was made and offer to open the folder
# =====================================================================
Write-Section "Done"
$doneFolder = (Get-Location).Path
Write-Host "  Saved in: $doneFolder" -ForegroundColor Green
$groups = [ordered]@{
    'Workbooks'      = @($script:OutputFiles | Where-Object { $_ -like '*.xlsx' })
    'Filtered KISS'  = @($script:OutputFiles | Where-Object { $_ -like '*.kss' })
    'Shop scripts'   = @($script:OutputFiles | Where-Object { $_ -like '*.bat' })
    'Update report'  = @($script:OutputFiles | Where-Object { $_ -like '*.txt' })
}
foreach ($g in $groups.Keys) {
    if ($groups[$g].Count -gt 0) {
        Write-Host "  $g" -ForegroundColor Yellow
        foreach ($f in $groups[$g]) { Write-Host "    - $([System.IO.Path]::GetFileName($f))" }
    }
}
Write-Host ""
$openChoice = Read-Host "Open the folder now? [Y]es (default) / [N]o"
if ($openChoice -notmatch '^(n|no)$') { try { Start-Process explorer.exe -ArgumentList "`"$doneFolder`"" } catch { } }
