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

# --- AUTO UPDATE ---
# Looks at tools/version.txt on GitHub (a few bytes, 5 second limit, nothing installed: plain HTTPS from PowerShell). If the number is
# higher than this script's, offers to replace this file (and Upgrade-RequiredAssm.ps1 next to it), keeping the old one in "_old versions".
# No internet, no GitHub or a refusal: the run just goes on. Skip it with the environment variable KISS_NO_UPDATE=1.
$script:KissVersion = 2
try {
    if ($PSCommandPath -and -not $env:KISS_NO_UPDATE) {
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        $rawBase = 'https://raw.githubusercontent.com/ATagTheAwesomest/Kiss-parser/HEAD/tools'
        $remoteVersion = [int](("$((Invoke-WebRequest -Uri "$rawBase/version.txt" -UseBasicParsing -TimeoutSec 5).Content)").Trim())
        if ($remoteVersion -gt $script:KissVersion) {
            Microsoft.PowerShell.Utility\Write-Host ""
            Microsoft.PowerShell.Utility\Write-Host "  A newer KISS is available (version $remoteVersion, this is $($script:KissVersion))." -ForegroundColor Yellow
            $ans = (Microsoft.PowerShell.Utility\Read-Host "  Update now? [Y]es (default) / [N]o").Trim()
            if ($ans -notmatch '^(n|no)$') {
                $dir = Split-Path -Parent $PSCommandPath
                $tmp = Join-Path ([IO.Path]::GetTempPath()) "Parse-KSS-new.ps1"
                Invoke-WebRequest -Uri "$rawBase/Parse-KSS.ps1" -OutFile $tmp -UseBasicParsing -TimeoutSec 60
                $perr = $null; [void][System.Management.Automation.Language.Parser]::ParseFile($tmp, [ref]$null, [ref]$perr)
                if ($perr.Count -gt 0) { throw "the downloaded file did not check out" }
                $old = Join-Path $dir '_old versions'
                New-Item -ItemType Directory -Force -Path $old | Out-Null
                Copy-Item -LiteralPath $PSCommandPath -Destination (Join-Path $old ("Parse-KSS (version $($script:KissVersion), {0:yyyyMMdd-HHmmss}).ps1" -f (Get-Date)))
                Copy-Item -LiteralPath $tmp -Destination $PSCommandPath -Force
                try { Invoke-WebRequest -Uri "$rawBase/Upgrade-RequiredAssm.ps1" -OutFile (Join-Path $dir 'Upgrade-RequiredAssm.ps1') -UseBasicParsing -TimeoutSec 30 } catch { }
                Microsoft.PowerShell.Utility\Write-Host "  Updated to version $remoteVersion. Close this window and start KISS again." -ForegroundColor Green
                Microsoft.PowerShell.Utility\Read-Host "  Press Enter to close" | Out-Null
                exit 0
            }
        }
    }
}
catch { }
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

# Print setup shared by the label tabs: one 3.5 x 1.125 in label per page, margins 0, fit all columns on one page.
function Set-LabelPrintSetup {
    param($Sheet, [string]$LastCol, [int]$RowsPerLabel, [int]$LabelCount)
    try {
        try { $Sheet.Application.PrintCommunication = $false } catch { }     # batch the printer-driver round trips
        $ps = $Sheet.PageSetup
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
        Write-Log "$($Sheet.Name) tab built, but page setup failed (is a printer installed? select the Dymo and set the page to 3.5 x 1.125 in): $($_.Exception.Message)" "Yellow"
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

$script:TerraLogoBase64 = '/9j/4AAQSkZJRgABAQEAYABgAAD/2wBDAAgGBgcGBQgHBwcJCQgKDBQNDAsLDBkSEw8UHRofHh0aHBwgJC4nICIsIxwcKDcpLDAxNDQ0Hyc5PTgyPC4zNDL/2wBDAQkJCQwLDBgNDRgyIRwhMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjL/wAARCABlAS8DASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3+Pn6/9oADAMBAAIRAxEAPwD3+iiigAooooAKKKKACiiigAooooAKKKKACiiigAoorn/Enjbw94Tg8zV9SihfGVhU7pG+ijmgDoKRmVVLMQAOpNeSH4ieM/FzGPwX4XaG1PA1DUvlXHqB0/nT1+FPiHxCwl8ZeMry4U8m0sj5cY9vT9KAOy1j4h+EtC3Lf67aLIvWON/Mb8lzXJT/ABz0meQxaFoer6s/YxQbVP8AM/pXQ6P8KfBei7TBokE0g/5aXWZW/wDHuP0rroLaC2jEdvDHEg6LGoUD8qAPLP8AhNvidqv/ACC/Akdoh6PezY/TK0Cx+M+o/wCs1PRNNU9o03Efoa9YooA8o/4QD4jXZH234iyRjHIt4MfyxTP+FO6zcEm++IOsy5/uZX/2Y161RQB4+3wHikOZfGGtP/wIU0fAG0XlfFesg+u4V7FRQB5HH8D5YB+48ba2h7Yb/wCvT1+Fni61U/YviRqS/wB0SRk/+zV6zRQB5QfCnxZsebTxtZXYA6XFuB/7KaT+0PjNphzNpWi6ogxnyn2Mf1H8q9YooA8m/wCFseJNK48QfD/UoVH3pbYl1/l/WtTTfjb4Lv3EdxeT6fL0KXcJXB+oyK9FrL1Pw1oesoV1LSbO6B7ywqT+fWgCbTtZ0vV4hLp2oW10h7wyhv5VerzPUfgf4ZmlNxo819o10OVe0nOAfof6EVQOl/Ffwh81hqdr4msU/wCWNyNs2PYn/E0Aet0V5no/xm0p7sad4msLrw/qHQrdIfLJ9mxx+Ir0e3uYLuBJ7eaOaJxlXjYMCPYigCWiiigAooooAKKKKACiiigAooooAKKKKACiiigAqC8vLawtJbq7njgt4lLPJI2FUe5qWSRIo2kkYKigszE4AA714wwvvjR4lljEstt4L06XadhKm9kH9P5D3NAFu88c+JvH97LpfgG3Ntp6Nsn1m4XAHrsH+T9K2NB+Ffh3w0kmsa1I2r6iimWa8vjuC4GSQp4H45rvdP06z0qxisrC3jt7aJdqRxjAArzD48+LP7E8HjSLeTF3qhKHB5WIfeP48D8TQBGP2hfB8Z8tbXUQqnA2wrjH/fVerWd3DfWUF3buHhnjWRGHdSMivh8RaJ/wiJkNxJ/bn2viLYdvk7fXpnNe8/Cr4giD4Saobg+ZdaBExVCfvxkEp+uR+FAHtNxOttbSzuCViQucdcAZrg/Cfxe8P+MdeTR9PgvUuGRnBmjULhevQmvDtE1D4gfErUdSlg8QTwR20LTTDzmjjReflCr+NQfBO2a7+IRtlmeJpbK4QSRnDISuMg+ooA+uKK+X/B/xB1/wt441Kx8Satd3MUENxEUuJSwEiAlSM+pXH41q/BXVvE3ifxhc3upa5fS6bYxNLJHJOfLLNwoI6YHJ/CgD6Lor5V8W+ItSS41Cc/EmSafzXMNlYmUqBnhd4wo4+tb/AML/ABt4h1Pwt4utr7VLi4NnpzT28sjkyRtg9G6+lAH0XRXyB4Y8QfEbxRez6Zo+t6hPM0Jd99yRtRepyenYcVv/AAl8aeKLrxe2hXGqXN1HdwTIFuJS3lyBCVYE9ORQB73qfj/wvpGpppt3rEC3zSLELdMu4YnABA6de9dLXxBq2na3b+OZNPvrkya0LpY2mMu4+YSMHd+XNe/+JH8QeH/hbpFhqniuLSdX84/abyWdnd0y3C4BZuq9PSgD2CivjXUfGmvaRq6vpXjXUdRVQGMxZ1UnPTax5Fek/E34ra5YaLoNjpk32W6vtPju7q4jHzfMPur6dDQB9A0V8ga/dfEHwrZ6XqGoeIb5DqcRmhVbxmYLwfmHbqK7TxP8TvEGl/C3wvHbX0g1PU4XknvDy+1WI4PYn19qAPoujNfHS+NvE2irp+o2PjC7vbiYF57Zi7CIg/dbdw2R6V9L6eJ/FfhjS/ENlcPp2qT2qSb15QnHKuvRlzn3FA0rvU3NZ8P6T4htGtdWsILuI9pEyR9D1H4V5ldfD7xL4FnfUfAGpST2gO6TR7ttysPRSf8A6x966qz8dtYX39meJ7Q2F0Ok6ZMTj19QPzH0rsoZoriFZYZEkjYZV0OQR7GpjJS2LqUp0/iW5xngr4k6d4sd9PuIn03W4eJrCfhsjqVz1H6121cL4++Hdv4piXUtOf7D4gtfntryP5SSOisR1Hv2pvw38bXHiO0udJ1mP7P4g0xvKu4jxvxwHA9+/wD9eqMzvKKKKACiiigAooooAKKKKACiiigAooooA86+NGtT6Z4GNjZsVu9VmWzTHXDH5v04/Gut8LaDbeGfDVjpNqoVLeIKxA+838TH6nNef/Ha3dNG0LVsEw6fqSPLjspI5/T9a9UgmS4t454mDRyKHVh0IIyKAJK+f/iL8MPHHjbxncakI7RbJcRWytcDKxjvjHU8n8a+gKKAPOH+Cvg46CbRdKjF79n8sXW9t3mbcb+uOvNeeeDPg94v0XVbmG/jtf7K1C3ktLvy7gFtjDhgMdQcGvUPE/xa8MeEdbfSdUa8F0iK58qHcuCMjnNY3/DQPgj+/qP/AIDf/XoA84s/g18RNE1K7tNJvIYbO6Uwy3MdxtWSM+q9a6L4WfCfxN4R8cRarqiWotUhkQmObcckccYr0/wd4/0TxyLs6Obgi12+Z50ez72cY59jXU5HrQB4P8U/g7rXiTxg+saBHbGO5jUzrJLsIkHGfxAFdX4B+G1x4f8AhvqWiXsiQ6lqSyCaWI7gmV2rg98Dn8a9NyPWigD5l0j4JeMNPu9Tt5bXT5IJrSWJJmZWyxHy7c8qc45rpPh98KvE3hzTPE8GoR2wfUdPNvBsm3Zc56+g5r3bI9aM0AeIfCT4X+JPBviS8vtWjtlhls2hXyptx3FlP9Ko/Dz4S+KPDfxEtda1CK1FnG0pYpPub5lYDjHvXvtFAHzt8Qvg/wCLNR8d3ut6IsM8NzKJkYTBHjbA9fQjqKueMPhR4z8SeGNDnuLxbzWbSORLmOafO7c5IKt04GBXt2sa3pvh/T3v9VvIrW2Tq8h7+g9T7CvPpfj74HjlZFnvpAP40tjg/mRQB5tqnwU8Y6jpejrHZ6dFPb2xjnVXVOd5xnA+Y4xk1tfFD4dxv4a8N3VxqdnYalbWkdi63Mm2OUqucB8YBHPXrXq/g7x9ovjlLptHNwRalRJ50ez72cY59qn8YeDtL8baQum6qZhEkglVoX2sGAI9Pc0AfJHi+y1KyTTo9U1+21SVYikcdvc+eLeMYwM9Bn09q9bj+G0nj34N+F5bGeOHUbOF/L8z7silzlSe3TrWzH+zl4ZS4DvqepPEDkxlkGfbOK9Z0zTrTSNNt9PsYlitbdBHGg7AUAfPeneBfi9Y2MelW8ttBaR/Krb4iQvs2C1fRFnAbaxggJyY41Un1IFT0UAZmuaBYeILE217FnHKSLw0Z9Qa8ouofEXw81D9xOxs3b5GxmKT2K9m/wA5r2okAZPArzPx145tJbafR9PWK53jbNMwDIvsvqfftXPiFFLnbsz08tnVlP2KjzRe6e3r5GroHxK0zUtkGogWFyeMscxsfZu341xnxXlfwV4w0fxxpgAa4R7W6C9JPl+Un1/+xFV/D/gPVtdCysn2SzP/AC1mXlh/sr1P6Cq3xp0q30fwjoXhqxeaeeW6edRI25sKhzj0HPQUYedSUffQsxoYWlO1CV/Lt8z3uiiiug80KKKKACiiigAooooAKKKKACiiigDK8S6FbeJfDt7o90P3V1EU3f3T2YfQ4NcD8MPE9xps0ngLxG3k6vp3yWzucC4iH3dp7kD9PpXqdcd478AWXjK1jmWQ2er2vzWl9HwyHqAcdRmgDsaK8l0T4k6n4Wvo/D/xDtmtph8sGqKuYpx2LEfz/MCvVba5gvLdLi2mjmhcZV42DKw9iKAKt1oek305nu9Ms7iYjBklgVmI+pFfO3w+02xuPj/rNnPZ28tsr3e2F4wUGG4wDxxX0xXzj8N/+Titb/66Xn/odAF34ka0lt8Qrbwlp9/B4a0ooj311bIIi2QTyVwTgcAeprQ0LR/AcWvafJa/EbULu6W4QxwNd5ErbhhSMc5NL8TvCOoWfxDs/GUGh/25pxRUu7MJvPAK/d+mCD6irGi+JvCc+uWMNv8ADO9s53nRUuG09VETEjDE9sdaAOe8WrBqnx01HTNW8R3WkaaLdX8xLny1DCNcDnjmqWsyReDfEmhSeD/G15rM1xchJrY3Hmgrkdccc5xiuluvCsOvftEX41bSXutLa1B3Sxt5ZYRrjnpmotU8Lr8NPipp+uaVo5uNCvf3ckcUJkNq3QleCR2P5igCp8Q/Lv8A43W2l6lr1zpOmSWKtJLHceWEIViOvHJAFY3ikWngyfS73wh48vdUvXuQjW32oSgr7gcY7YPrXW+I/DcfiD9oOwGoaW93pMliN7PGxjJCORk9OuKreKvB0fw9+IGj+KNB0X7TpLsI7m0ihMnkn+8o5xxyD6j3oA7j4p+KpvDvgFzASup6gFtrdV+8HYckfQZ/HFcf8M7zVvBnj248G6/eS3H263jubaSVy3z7clQT/wACH/Aah8UaTqnxR+J8VlbS3enaTpUHmRXhhYAyHByucc5wP+A1n+N/ht4l8NxWfiq38QX+u39hOhVJIyXVc545JIz296AI/wBo7UGbXNC02SR1tViaZwPUtjOPUAGtPSfiR8JNI06Gzt9HYrGoBZ7BWZj6knkmuY+M2oDWfE/hO+MLx/aLKN2ikUgqTIcqQfxFfQyeGdB2L/xJdO6f8+qf4UAYPgTxd4V8Sw38vhy1FrHbbfPJt1hznOOnXoa8a17XPEetapq3xB0u8uF0vSL+KGGBXISSNTycdMdM/wC9XqnxPl/4RzwNd23h7Sgt7qRFsBZW+CAfvMdo9Mj8a5XS/gfq6+G47BvGV7a288YaeySP92GYZYEbueaAOv8AHeuJqnwX1DWdOndFns0ljdGwy5ZeMjuOleSeG7DwjqHhq0vNY+I2o2WoyRkzW4uj8jZPGMZ6YrR0lNbsfhd4y8FX1jdvNY5NowhYiVTIMhTjnnn8areGdV8OaZ4Xs7DVvhpqF7fxRlZbj7CD5hyecnn0oA7L4D6lrd9Z6zHe3dze6XDOFsrm4yS3XOCecY2nHbNet3V1BZW0lzdTJFDGNzO5wAK8j+BOla3YQ63Pe2VzYaXcTBrO1nyNvJJwDzjBAz3xXp2o6BZ6teQzX/mTxQjKWzN+63f3iv8AEfrxQNWvqcVqOp6945kaz0KF7XSM7Xu5cp5o/nj2H44rc8PfD/SdE2TTL9su158yUfKp/wBleg+vJrq0RY0CIoVVGAAMACub8WePNB8G2pk1K7BuCP3drF80sh9h2+prNU1fmerOiWKnyezp+7Hy6+r6/kbep6nZ6Nps+oX86QWsCl3djgAV5X4Js7n4g+Nrnx3qduyaXAjW2lQSDqvIL4/E/ifaorTQPEfxX1CHU/FMcml+Gom32+mAkPP6F/8AP09a9ftraGztY7a2iSKGJQiRoMBQOgArQ5iWiiigAooooAKKKKACiiigAooooAKKKKACiiigCjq2jabrtg9lqlnFdW79UkXP4j0PuK8yn+GniTwhO954A110gJ3Npd626NvYH/8AUfevW6KAPKLX4w3OizrZ+OPDt5pM3T7TEhkhb3H/ANYmu00DVvCOszG+0SfTJrh8lnhCiXnrn+L863bm1t7yBobqCOaJhhkkUMD+BrgtZ+C/hHVJTcWttNpd1nIlsZCmD/u9KAPQ6K8l/wCEG+I/h/8A5F/xot9Cv3YNSTP4ZOf6U7/hMvihonGr+CYtQjXrLp8vJ/AZ/lQB6xRXlUfxz0u3bZrPh/W9NcdfMt8gfyrYtPjP4Du8D+21hPpNC6f0oA72iuct/H3hG7H7nxHpjfW4UfzNaUWv6NMAYtWsXz/duEP9aANGiq639mwyt3AfpIP8aU3tqOtzD/38FAEd1pWn30qS3djbTyIMK8sSsV+hIq3VR9V06L/WX9qn+9Mo/rVKfxZ4dtv9drump/vXSf40AbFFcjdfFHwRZg+b4ksTjtG5c/8AjoNYV18dfBcJK2017evzhbe2bn88UAel0V5P/wALd1vUzt8P+AtXus/dkuB5a/yP86Tf8ZNf4Eek6BC3ckSSAf8Aj39KAPVpZooIzJLIkaDks7AAfjXEa/8AF3whoTGEah9vu+gt7IeaxPpkcfrWFH8GZ9WkE3i3xZqeqt1MKP5cf9f6V22g+BfDPhpR/ZekW0Mg/wCWpXc5/wCBHJoA4I658S/HfyaNpi+GtLf/AJe7vmYj2GOPy/Guh8LfCjRNAuv7Svnl1jV2O5ry8O7Deqqen6mu9ooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACkJAGSQB70tcJq8M/ifxTqmmmaNLXSrVDHFNkxvcSAkO4B+YKAMD1NAHd0V5fpPje9tNLt9Ns7aO/mt4p3VixBkt4RtRv8Aed8YHpSXPjbWZGs7/wA+0Swt7VtRmECMTcRk7I0wT8pJLceq/hQB6jRXm8nxB1iDUf7NawtJbwToriNm2IpiMj5bts+XJ9+laXg/xfqviPUhDc2EEMAsxcO6Fs5ZiE4PZlBOOuMetAHa71zjcM/WmySxwqGlkVFJCgscDJOAPzryGWOz0/xZrOqJoTXOn2LrapKbnmS7d9xJ/vfM6Lz0x0qxqniTWNcv4tMMVgYrW+MrTqzCPFuody3P3VdkHHUg9KAPVpIo5VKyIrr6MMisi78I+G9Q5utD06Ynu1uhP54riR4/1zUtIup4NLsxHFbQGUTM4zLKv+qXHUncmOmAeanj8ZXmkabAbDR4W0qCc6eirIdxkXC8En7vmEKOpxk0Aatx8JfAtz9/w7ar/wBcyyfyNZsnwO8ByyFl02ZPZLlwB+tQ3HivxDqc66fa3Fha51Awfa41YgpEm+Y8noDhM98npVez8a3NjaXl3aabaIzOl1csWf8AfmZ9sSoCThmQBj2HHFAE0nwF8FOfkjv4/wDduj/Wo/8AhQfgwcltSIHrdf8A1q1/D/jbVNb1+2tBYQLZTNcOJcncYUbasgHoTge/PpWV8QNa1HUhc6ZYWkr2SzLYmRZlQSXMmMDryqgk/Xr0oAlT4E+BgvNpdv7m6b+lWY/g58PrVo4n0lGkcnYJbhyzY5OBu5qhZfEK7sI4o/7NiGl24nVGDHe8MICqy9uWwue+fatfQru61rxpd32pG2VdHtREFiJKxSyjc4JPUqoUE8dTQBoWvw58F2jfufDmm7h/eiDH9c1vWukabYgC00+1gA/55Qqv8hXkdtNqEFvDrlppZigl1YzW07uA9wjnZHGDksVYncxboOg6V0EvxLnsWk+2QWzx20lyszxbgJFjChSmT3kbZ+BPagD0jGKYk0UrOsciO0bbXCnO09cH061wVx49v4NTuLCW1tYXithcvM7lkhVYw0obpuILKBjHX2rE8PeL73T7Ro4bJJJ2cXmpSurYVpR5jfN0ARNvXk8ACgD1ukyM4yM+lcVF4o1yPwHe+I9QsbaDbYie3iRmLFsH7wPQZ249qxjaXfhnW9Imju4bi/u7aT7RJMTlmwHllkOfuKAAqjHWgD0+gkDqcV5pbfEjU9SsrSWysbVJpZobYxzFv3krjcdvoqodxJ9cVRl8SahLB/aOpNaXds80+oW8JVlNvFACsbDDc7n28H+8aAPWaK85s/iBq8119judNtoLiRook3OdsTmMySb/AGVQDgeoFdX4U1m41/w/FqU8UcfnO/lmMnDoGID89M4zj3oA26KKKACiiigAooooAKKKKACiiigAooooAKzbrQNKvL8X1xZRvcYALnPzY5GR0OO2elFFAFH/AIQnw15cSDSLdRCCI9uQVyQTgg+oH0xU8vhTQZzH5mlWzeVB9nQFeBH/AHf1P50UUAOj8MaJFEY006EK0TxNxyyvjeCepzgZPWrNvpOn2l7JeW9rHHcSRLCzqMEov3R+FFFAEb6FpcmlvpjWURs3be0WOC2d27PXOec1UXwb4dQsV0m3Xc5dgAQCSADkdwcDI6cUUUAWpvD+k3FpPay2ELQXEonlTHDOMYY+/wAo/KoH8J6DIbgvpkB+0Nuk68tkHI9DkA5GORRRQBGfBnhwjH9kW2PMMuMcbiME49x2p8PhHQIGhMWlwL5KCOMYOABkDj1GTg9RmiigC1DoWl29xbXENlFHLawfZ4WUY2R/3R7VHL4c0efTE06Wwia0STzVjOfv5zuz1znvRRQBHN4V0KeGCGXTIGjgga3jXHCxnqv6U+Dw1o1tHdJBp8Ua3cYjnC5HmKBjBoooAs3elWN9YLY3Fqj2y7dsfQLt+7jHTGOMVUfwtoUiKjaVbFVga3UbOkZ5Kj60UUAEvhbQpkgSXTIHWBWWMMM4Dfez65wDzUI8GeHFBA0mDaY/LK84K4xyM8nHGetFFAGvNa29xZvaTQpJbunltEwypXGMY9Kym8I6A8SxPpsTqrbvnJJPGMEk5Ixxg8UUUAOm8J6DPd/apNLtzPvWTfjBDKMAj04AHviok8E+Go5EkTR7YMhJU4PGWDfzANFFAGT4x0HSmgXZYQLd6ldqjXBUkoxUrvAzydvHp65rrLCyg03Trextk2QW8axxr6ADAoooA//Z'

# Blank Required Assm workbook (Sheet1, Table1 Transposed, Sequences in Each TL, Sequences by TL, TL Notes, Exceptions): all formulas,
# tables and formatting, no data. Written out by menu choice 3. To change it: write a copy, edit it in Excel, re-embed the saved .xlsx as base64.
$script:RequiredAssmTemplateBase64 = (@'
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
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAC8lctOwzAQRfdI/EPkPXHTRwqoaRcgpC7YQPmAkTNNoiZ25Bke+XusAAmRKsMiynKu5TtH1/Z4s/uoyuAN
LRVGJyIKZyJArUxa6CwRL4eHq2sREINOoTQaE9Egid328mLzhCWw20R5UVPgXDQlImeub6UklWMFFJoatVs5GlsBu9JmsgZ1ggzlfDaLpf3tIbYDz2CfJsLuU9f/0NSu89/e5ngsFN4b
9Vqh5jMtJDsudIZgM+REtOWXGIUOVMjzDIsxGd6NPVGOyD1HJ5FsVxY+mPXEMGsfTDQfk0ZBqe5yKHQfTSf5KEaF+Mf5zL2RTHw+3psbTwwTe5OJxqRpX8ojMqTA0F+Y6lvxgawmTmXl
TcWN3PEmHOVgMX1m6wY49akMZB/NcuJolj6Ym1GT4aZ0n1c3/Kmtf9rLwX+2/QQAAP//AwBQSwMEFAAGAAgAAAAhANhCz530agQAUq4kABgAAAB4bC93b3Jrc2hlZXRzL3NoZWV0MS54
bWys3VuTlPeVZvH7iZjvQHDfgqziqJDUkYf3/Cbng6Q7jLBNtBBqwKeZmO8+T0GBqvbvPz1Whx1uy95emcC7aku1WU71N//+9zc/X/nrq3fvX7/95durm6+uX73y6peXb396/cufvr36
9En/b3euXnn/4cUvP734+e0vr769+o9X76/++3f/839887e37/7j/Z9fvfpwJe/wy/tvr/75w4dfv7527f3LP7968+L9V29/ffVL/ps/vn335sWH/Md3f7r2/td3r1789PFFb36+dnL9
+q1rb168/uXqp3f4+t0/8x5v//jH1y9fHd6+/MubV798+PQm7179/OJDfv7v//z61/ef3+3Ny3/m7d68ePcff/n1316+ffNr3uIPr39+/eEfH9/06pU3L7+e/vTL23cv/vBzft1/39x4
8fLK39/lnyf5v9PPP8zHOT/Sm9cv3719//aPH77KO1/79HP2l3/32t1rL15+eSd//f/U22xuXHv36q+vzwT+9lYn/72f0ubml/c6+e3NTv+bb3bry5udPa53X//l9U/fXv3f18//8W/5
4+bsX67/9i+f/7v/c/W7b356HcNnv6or71798dur283Xx+Pp6a2r17775uOX0LPXr/72/sK/v/LhxR8ev/r51csPr/LDbK5e+V9v3755/PLFmb3b+bL+8h/vnX1J/vxpePZV/Ie3b//j
7M2mvOx6fuD3H9/k7Ad+8fLD67++2r/6OfSz21mE//z4U3l2+7efyrUvP5fvvvnt33/+efUfv/ofvLvy06s/vvjLzx8evf3b+Or1n/78IT/Bm3kmZ19UX//0j8Or9y/z1Zwf/quTm2e/
wJdvf85b5F+vvHl9tpb5anzx949//Nvrnz78+durJze+ur25fvf0dt7l5V/ef3j75vmn/2Jz/vJPL4zEjy/M8z9/4ebmVzdvXz/d5Mf5r1544/yF+ePnH/H0q5M7Nzc3b/1/Xpn3/fhD
5o+ff8hb/9wrb33+yd7Mr/ef+ule+/ScPio4vPjw4rtv3r3925XsUd7g/a8vzv6stPn69Oztzp746clX+XefntYXC/8vCXn6Z2+0PXunb6/eys8t7/A+Xx1//e7mN9f+Gtkvz5HdF+RM
3NmL9kwOTDomPZOBychkYjIzWZisTI5M7jG5z+QBk4dMHjF5zOQJk6cXJ9ei9YvbfE3r9mTz1d0vX9H/tNyztypybxW5X5AvcpkcmHRMeiYDk5HJxGRmsjBZmRyZ3GNyn8kDJg+ZPGLy
mMkTJk8vTi7JzZ+o/lVyz96qyL1d5H5BvshlcmDSMemZDExGJhOTmcnCZGVyZHKPyX0mD5g8ZPKIyWMmT5g8vTi5JDd/MflXyT17qyJ3syl2vzBf7DI5MOmY9EwGJiOTicnMZGGyMjky
ucfkPpMHTB4yecTkMZMnTJ5enFyymz/9/qvsnr1VsXunyP2CfJHL5MCkY9IzGZiMTCYmM5OFycrkyOQek/tMHjB5yOQRk8dMnjB5enFySW6+//lXyT17q7q6N4rdL8wXu0wOTDomPZOB
ychkYjIzWZisTI5M7jG5z+QBk4dMHjF5zOQJk6cXJ5fsnp02fLv83/uW6uytcp7krwFfvl/enBS758wF5LR8Aew/IRff5bR8231oIOWbt66BlG8B+gZS/lQzNJC7l39Fo8iN65eR6ROS
P3t+eS43yl+w5k9IdvA3pDy6pYGcXv6B1gZSnu6xgZSne6+BlKd7v4GUp/uggZSn+7CBlKf7SORmebqPG0h5uk8aSHm6TxtIeboffxfg26sXHd0sv+jnjXcpv+jvG0j5Rf8gcqv8on9s
IOUXvd02mPKr3u4aTPllb88X8uKv+1b5qtqeb+QlpnxZbc9X8hJTvq625zt5iSnPeHu+lJeY8pC351t5iSlPeXu+lheZ2+Uxbxt7ebs+58Zi3q7PubGZt+tzbqzm7fqcG7t5uz7nxnLe
rs+5sZ2363NurOft+pwb+3m7PufGgt6pz7mxoXfqc26s6J36nBs7eqc+58aS3qnPubGld+pzbqzpnfqcG3t6p16ijT29U7/lbezpnfKcd409vVue866xp3fr7dTY07v1L+ONPb1bnvOu
sad36zd7jT29W3+PrbGnd+tv1TT29G59zo09vVufc2NP79bn3NjTzfX6oBuLurlen3RjUzfX66NurOrmen3WjV3dXK8Pu7Gsm+v1aTe2dXO9Pu7Gum6u1+fd2NfN9frAGwub39su3zQ2
NnazqU+8sbIbfl+gsbMbvkdtLO1mU574vrG1m039VraxtptNeeL7xt5uNuWJ7xuLu9mUJ75vbO5mU574vrG6m0154vvG7m5OyhPfN5Z3c1K+xveN7d2clK/xfWN9Nyf1iTf2d3NSn3hj
gdM7Ln897VsbfFKfeGuDT+oTb23wSX3irQ0+qU+8tcGn9Ym3Nvi0PvHWBp/WJ97a4NP6xFsbzLnW2uB6sO1bG3xan3hrg0/rE29t8Gl94q0NPi1P/NDa4Hq6HVobXI+3Q2uDb5Qnfmht
8I3yxA+tDb5RvsYPrQ2+UU/k1gbfKE/80NrgG+WJH1obfKM88UNrg2/UJ97a4HrOHVobfLN8jR9aG3yzPvHWBt+sT7y1wTfrE29t8M36xFsbfLM+8dYG1yvy0Nrgm/WJtzb4Zn3irQ2u
t+ShtcG36hNvbfCt+sRbG3yrPvHWBteD8tDa4FvliXetDb5VfyOotcG3ytd419rgW+WJd60NvlWeeNfa4HpWdq0Nrndl19rgelh2rQ2ul2XX2uB6WnatDa63Zdfa4Hpcdq0Nrtdl19rg
el52rQ2u92XX2uB6YHatDa4XZtfa4Hpidq0Nrjdm19rgemR2rQ2uV2bX2uB6ZnatDa53Ztfa4Hpodq0Nrpdm19rgemp2rQ2ut2bf2uB6bPatDa7XZt/a4Hpu9q0Nrvdm39rgenD2rQ2u
F2ff2uB6cvatDa43Z9/Y4Pxv6C5/W9s3Nvik3px9Y4NP6s3ZNzb4pN6cfWODT+rN2Tc2+KTenH1jg0/qzdk3Nvik3px9Y4NP6s3ZNzb4pN6cfWODT+rN2Tc2+KTenH1jg0/qzdk3Nvik
3px9Y4NP6s3ZNzb4pN6cfWODT+rN2Tc2+KTenENjg0/qzTk0Nvik3pxDY4NP6s05NDb4pN6cQ2ODT+rNOTQ2+KTenENjg0/qzTk0Nvik3pxDa4PrzTm0NrjenENrg+vNObQ2uN6cQ2uD
6805tDa43pxDa4PrzTm0NrjenENrg+vNObQ2uN6cQ2uD6805tDa43pxDa4PrzTm0NrjenENrg+vNObQ2uN6cQ2uD6805tDa43pxja4PrzTm2NrjenGNrg+vNObY2uN6cY2uD6805tja4
3pxja4PrzTm2NrjenGNrg+vNObY2uN6cY2uD6805tja43pxja4PrzTm2NrjenGNrg+vNObY2uN6cY2uD6805tja43pxja4PrzTm2NrjenGNrg+vNObY2uN6cY2uD6805tja43pxja4Pr
zTm2NrjenFNrg+vNObU2uN6cU2uD6805tTa43pxTa4PrzTm1NrjenFNrg+vNObU2uN6cU2uD6805tTa43pxTa4PrzTm1NrjenFNrg+vNObU2uN6cU2uD6805tTa43pxTa4PrzTm1Nrje
nFNrg+vNObU2uN6cU2uD6805tTa43pxTa4PrzTm1NrjenFNrg+vNObU2uN6cc2uD6805tza43pxza4PrzTm3NrjenHNjg0/rzTk3Nvi03pxzY4NP6805Nzb4tN6cc2ODT+vNOTc2+LTe
nHNjg0/rzTk3Nvi03pxzY4NP6805Nzb4tN6cc2ODT+vNOTc2+LTenHNjg/O5n8u/XzA3Nvi03pxzY4NP6805Nzb4tN6cc2ODT+vNOTc2+LTenHNjg0/rzTk3Nvi03pxzY4NP6805Nzb4
tN6cS2ODT+vNuTQ2+LTenEtjg0/rzbk0Nvi03pxLa4Przbm0NrjenEtrg+vNubQ2uN6cS2uD6825tDa43pxLa4Przbm0NrjenEtrg+vNubQ2uN6cS2uD6825tDa43pxLa4Przbm0Nrje
nEtrg+vNubQ2uN6cS2uD6825tDa43pxLa4Przbm0NrjenEtrg+vNubQ2uN6ca2uD6825tja43pxra4Przbm2NrjenGtrg+vNubY2uN6ca2uD6825tja43pxra4Przbm2NrjenGtrg+vN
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
8EdU71a/WwVvNbxV8VbHWyVvtbxV81bPW0VvNb1V9VbXW2Vvtb3T9k7bO23vtL3T9k7bO23vtL3T9m7G9k7bO23vtL3T9k7bO23vtL3T9k7bO23vtL3T9k7bO23vtL3T9l7be23vtb3X
9l7be23vtb3X9l7be23vtb3X9l7be23vtb3X9l7be23vtb3X9l7be23vtb3X9l7be20ftH3Q9kHbB20ftH3Q9kHbB20ftH3Q9kHbB20ftH3Q9kHbB20ftH3Q9kHbB20ftH3Q9kHbB20f
tH3QdqftTtudtjttd9rutN1pu9N2p+1O2522O2132u603Wm703an7U7bnbY7bXfa7rTdabvTdqftTtu9tntt99rutd03vv3Wdq/tXtu9tntt99rutd1ru9d2r+1e2722e2332u613Wu7
13av7V7bvbZ7bQ/aHrQ9aHvQ9qDtoXFtaXvQ9qDtQduDtgdtD9oetD1oe9D2oO1B24O2B20P2h60PWh70Pag7UHbo7ZHbY/aHrU9anvU9tg4rrU9anvU9qjtUdujtkdtj9oetT1qe9T2
qO1R26O2R22P2h61PWp71Pak7Unbk7YnbU/anrQ9aXvS9qTtSduTtidtT9qetD1pe9L2pO1J25O2J21P2p60PWl70vak7Unbs7Znbc/anrU9a3vW9qztWduztmdtz9qetT1re9b2rO1Z
27O2Z23P2p61PWt71vas7Vnbs7ZnbS/aXrS9aHvR9qLtRduLthdtL9petL1oe9H2ou1F24u2F20v2l60vWh70fai7UXbi7YXbS/aXrS9anvV9qrtVdurtldtr9petb1qe9X22viNcW2v
2l61vWp71faq7VXbq7ZXba/aXrW9anvV9qrtVdtHbR+1fdT2UdtHbR+1fdT2UdtHbR+1fdT2sdFBLtm+3IXyd+z6XV3ojL/chT5NLnahOuk2ddIzGZiMTKbzycUuVN954VUrkyOTe0zu
M3nA5CGTR0weM3nC5CmTZ0yeM/meyQ9MfmSSLlQf2XbnaO/o4Eix6UK8vWrThaA+y73UhaDUmy4EpeB0ISgVpwtBKTldCErN6UJQik4XglJ1uhCUstOFKpUuxEjb6UJQ2k4XgtJ2uhCU
ttOFoGZH2k4X4oXaTheC0na6EJS204WgtJ0uBKXtdCEobacLQWk7XahS6UKMtJ0uBKXtdCEobacLQWk7XQhK2+lCUNpOF4LSdroQlLbThaC0nS4Epe10IShtpwtBaTtdCErb6UKVShdi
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
haC0XReC0nZdCErbdaGRqgsxabsuBPXKz29t14U4qO26EJS260JQ2q4LQWm7LgSl7boQlLbrQlDargtBabsuBKXtuhCUtutCI1UXYtJ2XQhK23UhKG3XhaC0XReC0nZdCErbdSEobdeF
oLRdF4LSdl0IStt1ISht14WgtF0XGqm6EJO260JQ2q4LQWm7LgSl7boQlLbrQlDargtBabsuBKXtuhCUtutCUNquC0Fpuy4Epe26EJS260IjVRdi0nZdCErbdSEobdeFoLRdF4LSdl0I
Stt1ISht14WgtF0XgtJ2XQhK23UhKG3XhaC0XRcaqboQk7brQlDargtBabsuBKXtuhCUtutCUNquC0Fpuy4Epe26EJS260JQ2q4LQWm7LgSl7boQlLbrQiNVF2LSdl0IStt1ISht14Wg
tF0XgtJ2XQhK23UhKG3XhaC0XReC0nZdCErbdSEobdeFoLRdFxqpuhCTtutCUNquC0Fpuy4Epe26EJS260JQ2q4LQWm7LgSl7boQlLbrQlDargtBabsuBKXtuhCUtutCI1UXYtJ2XQhK
23UhKG3XhaC0XReC0nZdCOrJ9lMXevMff9eF/s0/daGX5aELsSwsF5Yry8qyvSwPXQjmYLmx3Fnesrxjec/ygeUjyyeWzyxfWL6yfGP5zvKD5SfL6eR0dpqcZifFnjR7Uu1Jt6c/ch+7
kP9F9Z70e1LwScMnFZ90fFLyScsnNZ/0fFL0SdMnVZ90fVL2SdtnbZ+1fdb2WdtnbZ+1fdb2WdtnbZ93bJ+1fdb2WdtnbZ+1fdb2WdtnbZ+1fdb2WdtnbZ+1fdb2WdtnbU/anrQ9aXvS
9qTtSduTtidtT9qetD1pe9L2pO1J25O2J21P2p60PWl70vak7Unbk7YnbU/anrQ9a3vW9qztWduztmdtz9qetT1re9b2rO1Z27O2Z23P2p61PWt71vas7Vnbs7Znbc/anrU9a3vW9qLt
RduLthdtL9petL1oe9H2ou1F24u2F20v2l60vWh70fai7UXbi7YXbS/aXrS9aHvR9qLtRdsXbV+0fdH2RduXV35+a/ui7Yu2L9q+aPui7Yu2L9q+aPui7Yu2L9q+aPui7Yu2L9q+aPui
7Yu2L9q+aPuq7au2r9q+avuq7esr/9rS9lXbV21ftX3V9lXbV21ftX3V9lXbV21ftX3V9lXbV21ftX3V9lXbV21ftb1qe9X2qu1V26u2V22vr/zjWturtldtr9petb1qe9X2qu1V26u2
V22v2l61vWp71faq7VXbq7ZXbW/a3rS9aXvT9qbtTdubtjdtb9retL1pe9P2pu1N25u2N21v2t60vWl70/am7U3bm7Y3bW/a3rS9a3vX9q7tXdu7tndt79retb1re9f2ru1d27u2d23v
2t61vWt71/au7V3bu7Z3be/a3rW9a3vX9qHtQ9uHtg9tH9o+tH1o+9D2oe1D24e2D20f2j60fWj70Pah7UPbh7YPbR/aPrR9aPvQ9qHtQ9s3bd+0fdP2Tds3bd+0fdP2Tds3bd+0fXvl
f4xr+6btm7Zv2r5p+6btm7Zv2r5p+6btm7Zv2r5p+6btm7bv2r5r+67tu7bv2r5r+67tu7bv2r5r+67t+ysd5Mn2cxfqLwr93//zv/53d4D+v/6+0Jtf/HMX+r08dqFxWV5OPfx9IZYr
y8qyvSyPXWj8bx2curHcWd6yvGN5z/KB5SPLJ5bPLF9YvrJ8Y/nO8oPlJ0tdaPzKTmenyWl2UmxdiI9XbV0I6o/cpy4Epd66EJSC60JQKq4LQSm5LgSl5roQlKLrQlCqrgtBKbsuNFJ1
ISZt14WgtF0XgtJ2XQhK23UhqN1J23UhDmq7LgSl7boQlLbrQlDargtBabsuBKXtuhCUtutCI1UXYtJ2XQhK23UhKG3XhaC0XReC0nZdCErbdSEobdeFoLRdF4LSdl0IStt1ISht14Wg
tF0XgtJ2XWik6kJM2q4LQWm7LgSl7boQlLbrQlDargtBabsuBKXtuhCUtutCUNquC0Fpuy4Epe26EJS260IjVRdi0nZdCErbdSEobdeFoLRdF4LSdl0IStt1ISht14WgtF0XgtJ2XQhK
23UhKG3XhaC0XReC0nZdaKTqQkzargtBvfLzW9t1IQ5quy4Epe26EJS260JQ2q4LQWm7LgSl7boQlLbrQlDargtBabsuBKXtutBI1YWYtF0XgtJ2XQhK23UhKG3XhaC0XReC0nZdCErb
dSEobdeFoLRdF4LSdl0IStt1ISht14VGqi7EpO26EJS260JQ2q4LQWm7LgSl7boQlLbrQlDargtBabsuBKXtuhCUtutCUNquC0Fpuy4Epe260EjVhZi0XReC0nZdCErbdSEobdeFoLRd
F4LSdl0IStt1ISht14WgtF0XgtJ2XQhK23UhKG3XhUaqLsSk7boQlLbrQlDargtBabsuBKXtuhCUtutCUNquC0Fpuy4Epe26EJS260JQ2q4LQWm7LgSl7brQSNWFmLRdF4LSdl0IStt1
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
22dtn7V91vZZ22dtn7U9aXvS9qTtSduTtidtT9qetD1pe9L2pO1J25O2J21P2p60PWl70vak7Unbk7YnbU/anrQ9aXvS9qztWduztmdtz9qetT1re9b2rO1Z27O2Z23P2p61PWt71vas
7Vnbs7Znbc/anrU9a3vW9qztWduLthdtL9petL1oe9H2ou1F24u2F20v2l60vWh70fai7UXbi7YXbS/aXrS9aHvR9qLtRduLthdtX7R90fZF2xdtX175+a3ti7Yv2r5o+6Lti7Yv2r5o
+6Lti7Yv2r5o+6Lti7Yv2r5o+6Lti7Yv2r5o+6Ltq7av2r5q+6rtq7avr/xrS9tXbV+1fdX2VdtXbV+1fdX2VdtXbV+1fdX2VdtXbV+1fdX2VdtXbV+1fdX2qu1V26u2V22v2l61vb7y
j2ttr9petb1qe9X2qu1V26u2V22v2l61vWp71faq7VXbq7ZXba/aXrW9aXvT9qbtTdubtjdtb9retL1pe9P2pu1N25u2N21v2t60vWl70/am7U3bm7Y3bW/a3rS9aXvT9q7tXdu7tndt
79retb1re9f2ru1d27u2d23v2t61vWt71/au7V3bu7Z3be/a3rW9a3vX9q7tXduHtg9tH9o+tH1o+9D2oe1D24e2D20f2j60fWj70Pah7UPbh7YPbR/aPrR9aPvQ9qHtQ9uHtg9t37R9
0/ZN2zdt37R90/ZN2zdt37R90/btlf8xru2btm/avmn7pu2btm/avmn7pu2btm/avmn7pu2btm/avmv7ru27tu/avmv7ru27tu/avmv7ru27tu+vdJAn289d6B9/2YV+8c9d6Pfy2IXG
ZfnnuFxYriwry/ayPHah8ZMPTt1Y7ixvWd6xvGf5wPKR5RPLZ5YvLF9ZvrF8Z/nB8pOlLjR+Zaez0+Q0Oym2LsTHq7YuBPVH7lMXglJvXQhKwXUhKBXXhaCUXBeCUnNdCErRdSEoVdeF
oJRdFxqpuhCTtutCUNquC0Fpuy4Epe26ENTupO26EAe1XReC0nZdCErbdSEobdeFoLRdF4LSdl0IStt1oZGqCzFpuy4Epe26EJS260JQ2q4LQWm7LgSl7boQlLbrQlDargtBabsuBKXt
uhCUtutCUNquC0Fpuy40UnUhJm3XhaC0XReC0nZdCErbdSEobdeFoLRdF4LSdl0IStt1ISht14WgtF0XgtJ2XQhK23WhkaoLMWm7LgSl7boQlLbrQlDargtBabsuBKXtuhCUtutCUNqu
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
m+HBzfDgZnhwMzy4GR7cDA9uhgc3w4Pb4cHt8OB2eHA7PLgdHtyu/0YcHtwOD26HB7fDg9vhwe3w4HZ4cDs8uB0e3A4PbocHt8OD2+HB7fDgdnhwOzy4HR7cDg9uhwe3w4O74cHd8OBu
eHA3PLgbHtwND+7W/ywYHtwND+6GB3fDg7vhwd3w4G54cDc8uBse3A0P7oYHd8ODu+HB3fDgbnhwNzy4Gx7cDQ/uhgf3w4P74cH98OB+eHA/PLgfHtwPD+6HB/fDg/vhwf3w4H54cD88
uB8e3A8P7ocH98OD++HB/fDgfnhwPzy4Hx7cDw/uhwf3w4P74cF5eHAeHpyHB+fhwXl4cB4enIcH5+HBeXhwHh6chwfn4cF5eHAeHpyHB+fhwXl4cB4enIcH5+HBeXhwHh6chwfn4cF5
eHAeHjwMDx6GBw/Dg4fhwcPw4GF48DA8eBgePAwPHoYHD8ODh+HBw/DgYXjwMDx4GB48DA8ehgcPw4OH4cHD8OBhePAwPHgYHjwMDx6GB4/Dg8fhwePw4HF48Dg8eBwePA4PHocHj8OD
x+HB4woKw4PH4cHj8OBxePA4PHgcHjwODx6HB4/Dg8fhwePw4HF48Dg8eBwePA4PnoYHT8ODp+HB0/DgaXjwNDx4Gh48DQ+ehgdPw4On4cHTKksvPXhZ3f76m9XtB3+obj9Pz6vbz9Pz
6sbp5hWnW093nu5/nZ5XNz7rwQcfPT15eu3pjae3nt55eu/pg6ePnj55+uzpi6evnr55+u6p6sbv8OJy3K7G7XrcTuM2Nq+6+XPH6lU3ufO4jeGrbj47pq+6yY3xq25yY/6qm9wQoOom
NxSouskNCapuckODqhtc1c3b8KDqJjc8qLrJDQ+qbnLDg6qb3PCg6iY3PKi6yQ0Pqm5yw4Oqm9zwoOomNzyouskND6pucsODqpvc8KDqBld18zY8qLrJDQ+qbnLDg6qb3PCg6iY3PKi6
yQ0Pqm5yw4Oqm9zwoOomNzyouskND6pucsODqpvc8KDqBld18zY8qLrJDQ+qbnLDg6qb3PCg6iY3PKi6yQ0Pqm5yw4Oqm9zwoOomNzyouskND6pucsODqpvc8KDqJjc8qLrBVd28DQ+q
bnLDg6qb3PCg6iY3PKi6yQ0Pqm5yw4Oqm9zwoOomNzyouskND6pucsODqpvc8KDqJjc8qLrBVd28DQ+qbnLDg6qb3PCg6iY3PKi6yQ0Pqm5yw4Oqm9zwoOomNzyouskND6pucsODqpvc
8KDqJjc8qLrJDQ+qbnBVN2/Dg6qb3PCg6iY3PKi6yQ0Pqm5yw4Oqm9zwoOomNzyouskND6pucsODqpvc8KDqJjc8qLrJDQ+qbnBVN2/Dg6qb3PCg6iY3PKi6yQ0Pqm5yw4Oqm9zwoOom
NzyouskND6pucsODqpvc8KDqJjc8qLrJDQ+qbnLDg6obXNXN2/Cg6iY3PKi6yQ0Pqm5yw4Oqm9zwoOomNzyouskND6pucsODqpvc8KDqJjc8qLrJDQ+qbnLDg6obXNXN2/Cg6iY3PKi6
yQ0Pqm5yw4Oqm9zwoOomNzyouskND6pucsODqpvc8KDqJjc8qLrJDQ+qbnLDg6qb3PCg6gZXdfM2PKi6yQ0Pqm5yw4Oqm9zwoOomNzyouskND6pucsODqpvc8KDqJjc8qLrJDQ+qbnLD
g6qb3PCg6gZXdfM2PKi6yQ0Pqm5yw4Oqm9zwoOomNzyouskND6pucsODqpvc8KDqJjc8qLrJDQ+qbnLDg6qb3PCg6iY3PKi6wVXdvA0Pqm5yw4Oqm9zwoOomNzyouskND6puci89eFnd
/vab1e0Hf6huP0/Pq9vP0/PqxunmFadbT3ee7n+dnlc3PuvBBx89PXl67emNp7ee3nl67+mDp4+ePnn67OmLp6+evnn67qnqxu+w6ubtatyux+00bmPzqps/Y6xedZM7j9sYvurms2P6
qpvcGL/qJjfmr7rJDQGqbnJDgaqb3JCg6iY3NKi6wVXdvA0Pqm5yw4Oqm9zwoOomNzyouskND6pucsODqpvc8KDqJjc8qLrJDQ+qbnLDg6qb3PCg6iY3PKi6yQ0Pqm5wVTdvw4Oqm9zw
oOomNzyouskND6pucsODqpvc8KDqJjc8qLrJDQ+qbnLDg6qb3PCg6iY3PKi6yQ0Pqm5wVTdvw4Oqm9zwoOomNzyouskND6pucsODqpvc8KDqJjc8qLrJDQ+qbnLDg6qb3PCg6iY3PKi6
yQ0Pqm5yw4OqG1zVzdvwoOomNzyouskND6pucsODqpvc8KDqJjc8qLrJDQ+qbnLDg6qb3PCg6iY3PKi6yQ0Pqm5yw4OqG1zVzdvwoOomNzyouskND6pucsODqpvc8KDqJjc8qLrJDQ+q
bnLDg6qb3PCg6iY3PKi6yQ0Pqm5yw4Oqm9zwoOoGV3XzNjyouskND6pucsODqpvc8KDqJjc8qLrJDQ+qbnLDg6qb3PCg6iY3PKi6yQ0Pqm5yw4Oqm9zwoOoGV3XzNjyouskND6pucsOD
qpvc8KDqJjc8qLrJDQ+qbnLDg6qb3PCg6iY3PKi6yQ0Pqm5yw4Oqm9zwoOomNzyousFV3bwND6pucsODqpvc8KDqJjc8qLrJDQ+qbnLDg6qb3PCg6iY3PKi6yQ0Pqm5yw4Oqm9zwoOom
NzyousFV3bwND6pucsODqpvc8KDqJjc8qLrJDQ+qbnLDg6qb3PCg6iY3PKi6yQ0Pqm5yw4Oqm9zwoOomNzyouskND6pucFU3b8ODqpvc8KDqJjc8qLrJDQ+qbnLDg6qb3PCg6iY3PKi6
yQ0Pqm5yw4Oqm9zwoOomNzyouskND6pucFU3b8ODqpvc8KDqJjc8qLrJDQ+qbnLDg6qb3PCg6iY3PKi6yQ0Pqm5yw4Oqm9zwoOomNzyouskND6pucsODqhtc1c3b8KDqJjc8qLrJDQ+q
bnLDg6qb3PCg6ib30oOX1e2P36xuP/hDdft5el7dfp6eVzdON6843Xq683T/6/S8uvFZDz746OnJ02tPbzy99fTO03tPHzx99PTJ02dPXzx99fTN03dPVTd+h1U3b1fjdj1up3Ebm1fd
/Blj9aqb3HncxvBVN58d01fd5Mb4VTe5MX/VTW4IUHWTGwpU3eSGBFU3uaFB1Q2u6uZteFB1kxseVN3khgdVN7nhQdVNbnhQdZMbHlTd5IYHVTe54UHVTW54UHWTGx5U3eSGB1U3ueFB
1U1ueFB1g6u6eRseVN3khgdVN7nhQdVNbnhQdZMbHlTd5IYHVTe54UHVTW54UHWTGx5U3eSGB1U3ueFB1U1ueFB1g6u6eRseVN3khgdVN7nhQdVNbnhQdZMbHlTd5IYHVTe54UHVTW54
UHWTGx5U3eSGB1U3ueFB1U1ueFB1kxseVN3gqm7ehgdVN7nhQdVNbnhQdZMbHlTd5IYHVTe54UHVTW54UHWTGx5U3eSGB1U3ueFB1U1ueFB1kxseVN3gqm7ehgdVN7nhQdVNbnhQdZMb
HlTd5IYHVTe54UHVTW54UHWTGx5U3eSGB1U3ueFB1U1ueFB1kxseVN3khgdVN7iqm7fhQdVNbnhQdZMbHlTd5IYHVTe54UHVTW54UHWTGx5U3eSGB1U3ueFB1U1ueFB1kxseVN3khgdV
N7iqm7fhQdVNbnhQdZMbHlTd5IYHVTe54UHVTW54UHWTGx5U3eSGB1U3ueFB1U1ueFB1kxseVN3khgdVN7nhQdUNrurmbXhQdZMbHlTd5IYHVTe54UHVTW54UHWTGx5U3eSGB1U3ueFB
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
B1U3ueFB1U3upQcvq9t//mZ1+8EfqtvP0/Pq9vP0vLpxunnF6dbTnaf7X6fn1Y3PevDBR09Pnl57euPprad3nt57+uDpo6dPnj57+uLpq6dvnr57qrrxO6y6ebsat+txO43b2Lzq5s8Y
q1fd5M7jNoavuvnsmL7qJjfGr7rJjfmrbnJDgKqb3FCg6iY3JKi6yQ0Nqm5wVTdvw4Oqm9zwoOomNzyouskND6pucsODqpvc8KDqJjc8qLrJDQ+qbnLDg6qb3PCg6iY3PKi6yQ0Pqm5y
w4OqG1zVzdvwoOomNzyouskND6pucsODqpvc8KDqJjc8qLrJDQ+qbnLDg6qb3PCg6iY3PKi6yQ0Pqm5yw4OqG1zVzdvwoOomNzyouskND6pucsODqtt/U2YmSW4sZhq7kt395LaXzHmi
5vn+B2nIUWWTAjbafoHMjOCPTRXMhQdUN3PhAdXNXHhAdTMXHlDdzIUHVDdz4QHVzVx4QHUzFx5Q3cyFB1Q3cVQ3b+EB1c1ceEB1MxceUN3MhQdUN3PhAdXNXHhAdTMXHlDdzIUHVDdz
4QHVzVx4QHUzFx5Q3cyFB1Q3cVQ3b+EB1c1ceEB1MxceUN3MhQdUN3PhAdXNXHhAdTMXHlDdzIUHVDdz4QHVzVx4QHUzFx5Q3cyFB1Q3c+EB1U0c1c1beEB1MxceUN3MhQdUN3PhAdXN
XHhAdTMXHlDdzIUHVDdz4QHVzVx4QHUzFx5Q3cyFB1Q3c+EB1U0c1c1beEB1MxceUN3MhQdUN3PhAdXNXHhAdTMXHlDdzIUHVDdz4QHVzVx4QHUzFx5Q3cyFB1Q3c+EB1c1ceEB1E0d1
8xYeUN3MhQdUN3PhAdXNXHhAdTMXHlDdzIUHVDdz4QHVzVx4QHUzFx5Q3cyFB1Q3c+EB1c1ceEB1E0d18xYeUN3MhQdUN3PhAdXNXHhAdTMXHlDdzIUHVDdz4QHVzVx4QHUzFx5Q3cyF
B1Q3c+EB1c1ceEB1MxceUN3EUd28hQdUN3PhAdXNXHhAdTMXHlDdzIUHVDdz4QHVzVx4QHUzFx5Q3cyFB1Q3c+EB1c1ceEB1MxceUN3EUd28hQdUN3PhAdXNXHhAdTMXHlDdzIUHVDdz
4QHVzVx4QHUzFx5Q3cyFB1Q3c+EB1c1ceEB1MxceUN3MhQdUN3FUN2/hAdXNXHhAdTMXHlDdzIUHVDdz4QHVzdyzB8/V7Z9/WN1+8b9Vt5fpsbq9TI/VTdPyl6bV0+Zpf50eq5vedfrB
y9Pd01tP7zy99/TB00dPnzx99vTF01dP3zx99/TD009PVDf9hlQ3b2NsU2xzbHFzqpu/EVenupk7YovDU938bJye6mYujk91Mxfnp7qZCwGobuZCAaqbuZCA6mYuNKC6iaO6eQsPqG7m
wgOqm7nwgOpmLjygupkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7iqG7ewgOqm7nwgOpmLjygupkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA
6mYuPKC6mQsPqG7iqG7ewgOqm7nwgOpmLjygupkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7mwgOqmziqm7fwgOpmLjygupkLD6hu5sIDqpu58IDqZi48
oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7mwgOqmziqm7fwgOpmLjygupkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7mwgOqm7nwgOomjurmLTygupkL
D6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7mwgOqm7nwgOomjurmLTygupkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7mwgOq
m7nwgOpmLjyguomjunkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7mwgOqm7nwgOpmLjyguomjunkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA
6mYuPKC6mQsPqG7mwgOqm7nwgOpmLjygupkLD6hu4qhu3sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7mwgOqm7nwgOpmLjygupkLD6hu4qhu3sIDqpu58IDqZi48
oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7mwgOqm7nwgOpmLjygupkLD6hu5sIDqps4qpu38IDqZi48oLqZCw+obubCA6qbufCA6mbu2YPn6vavP6xuv/jfqtvL9FjdXqbH6qZp+UvT
6mnztL9Oj9VN7zr94OXp7umtp3ee3nv64Omjp0+ePnv64umrp2+evnv64emnJ6qbfkOqm7cxtim2Oba4OdXN34irU93MHbHF4alufjZOT3UzF8enupmL81PdzIUAVDdzoQDVzVxIQHUz
FxpQ3cRR3byFB1Q3c+EB1c1ceEB1MxceUN3MhQdUN3PhAdXNXHhAdTMXHlDdzIUHVDdz4QHVzVx4QHUzFx5Q3cyFB1Q3cVQ3b+EB1c1ceEB1MxceUN3MhQdUN3PhAdXNXHhAdTMXHlDd
zIUHVDdz4QHVzVx4QHUzFx5Q3cyFB1Q3cVQ3b+EB1c1ceEB1MxceUN3MhQdUN3PhAdXNXHhAdTMXHlDdzIUHVDdz4QHVzVx4QHUzFx5Q3cyFB1Q3c+EB1U0c1c1beEB1MxceUN3MhQdU
N3PhAdXNXHhAdTMXHlDdzIUHVDdz4QHVzVx4QHUzFx5Q3cyFB1Q3c+EB1U0c1c1beEB1MxceUN3MhQdUN3PhAdXNXHhAdTMXHlDdzIUHVDdz4QHVzVx4QHUzFx5Q3cyFB1Q3c+EB1c1c
eEB1E0d18xYeUN3MhQdUN3PhAdXNXHhAdTMXHlDdzIUHVDdz4QHVzVx4QHUzFx5Q3cyFB1Q3c+EB1c1ceEB1E0d18xYeUN3MhQdUN3PhAdXNXHhAdTMXHlDdzIUHVDdz4QHVzVx4QHUz
Fx5Q3cyFB1Q3c+EB1c1ceEB1MxceUN3EUd28hQdUN3PhAdXNXHhAdTMXHlDdzIUHVDdz4QHVzVx4QHUzFx5Q3cyFB1Q3c+EB1c1ceEB1MxceUN3EUd28hQdUN3PhAdXNXHhAdTMXHlDd
zIUHVDdz4QHVzVx4QHUzFx5Q3cyFB1Q3c+EB1c1ceEB1MxceUN3MhQdUN3FUN2/hAdXNXHhAdTMXHlDdzIUHVDdz4QHVzVx4QHUzFx5Q3cyFB1Q3c+EB1c1ceEB1MxceUN3MhQdUN3FU
N2/hAdXNXHhAdTMXHlDdzIUHVDdz4QHVzVx4QHUzFx5Q3cyFB1Q3c+EB1c1ceEB1MxceUN3MhQdUN3PhAdVNHNXNW3hAdTMXHlDdzIUHVDdz4QHVzVx4QHUz9+zBU3V787c/q27/5p+r
2+v0UN1ep4fq5mnxtHraPO2v00N1M3V6ujzdPb319M7Te08fPH309MnTZ09fPH319M3Td08/PP30dLvFNsQ2xjbFNscWN7/F0W9x9dt/zv5fq25HfCMOf4vL3+L0t7j9LY5/i+vf4vy3
uP8tBLiFAbdQ4BYO3EKCW1hwCw1u4cEQHgzhwRAeDOHBEB4M4cEQHgzhwRAeDOHBEB4M4cEQHgzhwRAeDOHBEB4M4cEQHgzhwRAeDOHBEB4M4cEQHgzhwRgejOHBGB6M4cEYHozhwRge
jOHBGB6M4cEYHozhwRgejOHBGB6M4cEYHozhwRgejOHBGB6M4cEYHozhwRgejOHBFB5M4cEUHkzhwRQeTOHBFB5M4cEUHkzhwRQeTOHBFB5M4cEUHkzhwRQeTOHBFB5M4cEUHkzhwRQe
TOHBFB5M4cEcHszhwRwezOHBHB7M4cEcHszhwRwezOHBHB7M4cEcHszhwRwezOHBHB7M4cEcHszhwRwezOHBHB7M4cEcHszhwRIeLOHBEh4s4cESHizhwRIeLOHBEh4s4cESHizhwRIe
LOHBEh4s4cESHizhwRIeLOHBEh4s4cESHizhwRIeLOHBGh6s4cEaHqzhwRoerPU3YniwhgdreLCGB2t4sIYHa3iwhgdreLCGB2t4sIYHa3iwhgdreLCGB2t4sIYHa3iwhgdbeLCFB1t4
sIUHW3iwhQdb/bMgPNjCgy082MKDLTzYwoMtPNjCgy082MKDLTzYwoMtPNjCgy082MKDLTzYwoMtPNjDgz082MODPTzYw4M9PNjDgz082MODPTzYw4M9PNjDgz082MODPTzYw4M9PNjD
gz082MODPTzYw4M9PNjDgz08OMKDIzw4woMjPDjCgyM8OMKDIzw4woMjPDjCgyM8OMKDIzw4woMjPDjCgyM8OMKDIzw4woMjPDjCgyM8OMKDIzw4w4MzPDjDgzM8OMODMzw4w4MzPDjD
gzM8OMODMzw4w4MzPDjDgzM8OMODMzw4w4MzPDjDgzM8OMODMzw4w4MzPLjCgys8uMKDKzy4woMrPLjCgys8uMKDKzy4KiiEB1d4cIUHV3hwhQdXeHCFB1d4cIUHV3hwhQdXeHCFB1d4
cIUH9/DgHh7cw4N7eHAPD+7hwT08uIcH9/DgHh7cw4N7laVnD56r29//sLr94n+rbi/TY3V7mR6rm6bljabV0+Zpf50eq5vedfrBy9Pd01tP7zy99/TB00dPnzx99vTF01dP3zx99/TD
009PVDf9hrchtjG2KbY5trg51c3fjatT3cwdscXhqW5+Nk5PdTMXx6e6mYvzU93MhQBUN3OhANXNXEhAdTMXGlDdxFHdvIUHVDdz4QHVzVx4QHUzFx5Q3cyFB1Q3c+EB1c1ceEB1Mxce
UN3MhQdUN3PhAdXNXHhAdTMXHlDdzIUHVDdxVDdv4QHVzVx4QHUzFx5Q3cyFB1Q3c+EB1c1ceEB1MxceUN3MhQdUN3PhAdXNXHhAdTMXHlDdzIUHVDdxVDdv4QHVzVx4QHUzFx5Q3cyF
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
CA+G8GAID4bwYAgPhvBgCA+G8GAID4bwYAgPhvBgCA+G8GAID4bwYAgPhvBgDA/G8GAMD8bwYAwPxvBgDA/G8GAMD8bwYAwPxvBgDA/G8GAMD8bwYAwPxvBgDA/G8GAMD8bwYAwPxvBg
DA/G8GAKD6bwYAoPpvBgCg+m8GAKD6bwYAoPpvBgCg+m8GAKD6bwYAoPpvBgCg+m8GAKD6bwYAoPpvBgCg+m8GAKD6bwYA4P5vBgDg/m8GAOD+bwYA4P5vBgDg/m8GAOD+bwYA4P5vBg
Dg/m8GAOD+bwYA4P5vBgDg/m8GAOD+bwYA4P5vBgCQ+W8GAJD5bwYAkPlvBgCQ+W8GAJD5bwYAkPlvBgCQ+W8GAJD5bwYAkPlvBgCQ+W8GAJD5bwYAkPlvBgCQ+W8GAND9bwYA0P1vBg
DQ/W+hsxPFjDgzU8WMODNTxYw4M1PFjDgzU8WMODNTxYw4M1PFjDgzU8WMODNTxYw4M1PFjDgy082MKDLTzYwoMtPNjCg63+WRAebOHBFh5s4cEWHmzhwRYebOHBFh5s4cEWHmzhwRYe
bOHBFh5s4cEWHmzhwRYe7OHBHh7s4cEeHuzhwR4e7OHBHh7s4cEeHuzhwR4e7OHBHh7s4cEeHuzhwR4e7OHBHh7s4cEeHuzhwR4e7OHBHh4c4cERHhzhwREeHOHBER4c4cERHhzhwREe
HOHBER4c4cERHhzhwREeHOHBER4c4cERHhzhwREeHOHBER4c4cERHpzhwRkenOHBGR6c4cEZHpzhwRkenOHBGR6c4cEZHpzhwRkenOHBGR6c4cEZHpzhwRkenOHBGR6c4cEZHpzhwRke
XOHBFR5c4cEVHlzhwRUeXOHBFR5c4cEVHlwVFMKDKzy4woMrPLjCgys8uMKDKzy4woMrPLjCgys8uMKDKzy4woN7eHAPD+7hwT08uIcH9/DgHh7cw4N7eHAPD+7hwb3K0rMHz9Xt739Y
3X7xv1W3l+mxur1Mj9VN0/IPTaunzdP+Oj1WN73r9IOXp7unt57eeXrv6YOnj54+efrs6Yunr56+efru6Yenn56obvoNb0NsY2xTbHNscXOqm78bV6e6mTtii8NT3fxsnJ7qZi6OT3Uz
F+enupkLAahu5kIBqpu5kIDqZi40oLqJo7p5Cw+obubCA6qbufCA6mYuPKC6mQsPqG7mwgOqm7nwgOpmLjygupkLD6hu5sIDqpu58IDqZi48oLqZCw+obuKobt7CA6qbufCA6mYuPKC6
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
2xhb3HwTR9/E1Tf/O/v/rdrM8Y04/CYuv4nTb+L2mzj+Jq6/ifNv4v6bEGATBmxCgU04sAkJNmHBJjTYhAfb8GAbHmzDg214sA0PtuHBNjzYhgfb8GAbHmzDg214sA0PtuHBNjzYhgfb
8GAbHmzDg214sA0PtuHBNjzYhgfb8GAbHgzhwRAeDOHBEB4M4cEQHgzhwRAeDOHBEB4M4cEQHgzhwRAeDOHBEB4M4cEQHgzhwRAeDOHBEB4M4cEQHgzhwRAe7MKDXXiwCw924cEuPNiF
B7vwYBce7MKDXXiwCw924cEuPNiFB7vwYBce7MKDXXiwCw924cEuPNiFB7vwYBce7MKDXXgwhgdjeDCGB2N4MIYHY3gwhgdjeDCGB2N4MIYHY3gwhgdjeDCGB2N4MIYHY3gwhgdjeDCG
B2N4MIYHY3gwhgdjeLAPD/bhwT482IcH+/BgHx7sw4N9eLAPD/bhwT482IcH+/BgHx7sw4N9eLAPD/bhwT482IcH+/BgHx7sw4N9eLAPD/bhwSE8OIQHh/DgEB4cwoND/Y0YHhzCg0N4
cAgPDuHBITw4hAeH8OAQHhzCg0N4cAgPDuHBITw4hAeH8OAQHhzCg0N4cAgPjuHBMTw4hgfH8OAYHhzDg2P9syA8OIYHx/DgGB4cw4NjeHAMD47hwTE8OIYHx/DgGB4cw4NjeHAMD47h
wTE8OIYHx/BgCg+m8GAKD6bwYAoPpvBgCg+m8GAKD6bwYAoPpvBgCg+m8GAKD6bwYAoPpvBgCg+m8GAKD6bwYAoPpvBgCg+m8GAOD+bwYA4P5vBgDg/m8GAOD+bwYA4P5vBgDg/m8GAO
D+bwYA4P5vBgDg/m8GAOD+bwYA4P5vBgDg/m8GAOD+bwYAkPlvBgCQ+W8GAJD5bwYAkPlvBgCQ+W8GAJD5bwYAkPlvBgCQ+W8GAJD5bwYAkPlvBgCQ+W8GAJD5bwYAkPlvDgFB6cwoNT
eHAKD07hwSk8OIUHp/DgFB6cwoNTBYXw4BQenMKDU3hwCg9O4cEpPDiFB6fw4BQenMKDU3hwCg9O4cEpPDiHB+fw4BwenMODc3hwDg/O4cE5PDiHB+fw4BwenKssXXtwXd3++svq9sX/
qG6XaV3dLtO6umna/9F08HT0NH1P6+qmdy1+8OTp7OnW052ne08Pnh49PXl69vTi6dXTm6d3Tx+ePj1R3fQbbraxDbHtYhtji5tT3fzduDrVzdwcWxye6uZn4/RUN3NxfKqbuTg/1c1c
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
HlDdzIUHVDdz4QHVzVx4QHUzFx5Q3cxde3BV3X7942fV7V/8dXX7ni6q2/d0Ud08LZ5WT5un/Xu6qG6mTp7Onm483Xq683Tv6cHTo6cnT8+eXjy9enrz9O7pw9Onp8MhtiG2MbYptjm2
uPkhjn6Iqx/+ffb/WHU4xjfi8Ie4/CFOf4jbH+L4h7j+Ic5/iPsfQoBDGHAIBQ7hwCEkOIQFh9DgEB4M4cEQHgzhwRAeDOHBEB4M4cEQHgzhwRAeDOHBEB4M4cEQHgzhwRAeDOHBEB4M
4cEQHgzhwRAeDOHBEB4M4cEQHozhwRgejOHBGB6M4cEYHozhwRgejOHBGB6M4cEYHozhwRgejOHBGB6M4cEYHozhwRgejOHBGB6M4cEYHozhwRgeTOHBFB5M4cEUHkzhwRQeTOHBFB5M
4cEUHkzhwRQeTOHBFB5M4cEUHkzhwRQeTOHBFB5M4cEUHkzhwRQeTOHBFB7M4cEcHszhwRwezOHBHB7M4cEcHszhwRwezOHBHB7M4cEcHszhwRwezOHBHB7M4cEcHszhwRwezOHBHB7M
4cEcHizhwRIeLOHBEh4s4cESHizhwRIeLOHBEh4s4cESHizhwRIeLOHBEh4s4cESHizhwRIeLOHBEh4s4cESHizhwRIerOHBGh6s4cEaHqzhwVp/I4YHa3iwhgdreLCGB2t4sIYHa3iw
hgdreLCGB2t4sIYHa3iwhgdreLCGB2t4sIYHa3iwhQdbeLCFB1t4sIUHW3iw1T8LwoMtPNjCgy082MKDLTzYwoMtPNjCgy082MKDLTzYwoMtPNjCgy082MKDLTzYwoM9PNjDgz082MOD
PTzYw4M9PNjDgz082MODPTzYw4M9PNjDgz082MODPTzYw4M9PNjDgz082MODPTzYw4M9PNjDg2N4cAwPjuHBMTw4hgfH8OAYHhzDg2N4cAwPjuHBMTw4hgfH8OAYHhzDg2N4cAwPjuHB
MTw4hgfH8OAYHhzDg2N4cAwPTuHBKTw4hQen8OAUHpzCg1N4cAoPTuHBKTw4hQen8OAUHpzCg1N4cAoPTuHBKTw4hQen8OAUHpzCg1N4cAoPTuHBKTw4hwfn8OAcHpzDg3N4cA4PzuHB
OTw4hwfn8OBcQSE8OIcH5/DgHB6cw4NzeHAOD87hwTk8OIcH5/DgHB6cw4NzeHAOD27Cg5vw4CY8uAkPbsKDm/DgJjy4CQ9uwoOb8OAmPLipsnTtwXV1+68fVrff/B/V7Wu6rG5f02V1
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
Fx5Q3cyFB1Q3c+EB1c1ceEB1MxceUN3MhQdUN3PhAdXNXHhAdTMXHlDdzIUHVDdz4QHVzVx4QHUTR3XzFh5Q3cyFB1Q3c+EB1c1ceEB1MxceUN3MXXtwVd3+/sfPqtu/+Ovq9j1dVLfv
6aK6eVo8rZ42T/v3dFHdTJ08nT3deLr1dOfp3tODp0dPT56ePb14evX05und04enT0+HQ2xDbGNsU2xzbHHzQxz9EFc//Pvs/7HqcIxvxOEPcflDnP4Qtz/E8Q9x/UOc/xD3P4QAhzDg
EAocwoFDSHAICw6hwSE8GMKDITwYwoMhPBjCgyE8GMKDITwYwoMhPBjCgyE8GMKDITwYwoMhPBjCgyE8GMKDITwYwoMhPBjCgyE8GMKDITwYw4MxPBjDgzE8GMODMTwYw4MxPBjDgzE8
GMODMTwYw4MxPBjDgzE8GMODMTwYw4MxPBjDgzE8GMODMTwYw4MxPJjCgyk8mMKDKTyYwoMpPJjCgyk8mMKDKTyYwoMpPJjCgyk8mMKDKTyYwoMpPJjCgyk8mMKDKTyYwoMpPJjCgyk8
mMODOTyYw4M5PJjDgzk8mMODOTyYw4M5PJjDgzk8mMODOTyYw4M5PJjDgzk8mMODOTyYw4M5PJjDgzk8mMODOTxYwoMlPFjCgyU8WMKDJTxYwoMlPFjCgyU8WMKDJTxYwoMlPFjCgyU8
WMKDJTxYwoMlPFjCgyU8WMKDJTxYwoMlPFjDgzU8WMODNTxYw4O1/kYMD9bwYA0P1vBgDQ/W8GAND9bwYA0P1vBgDQ/W8GAND9bwYA0P1vBgDQ/W8GAND9bwYAsPtvBgCw+28GALD7bw
YKt/FoQHW3iwhQdbeLCFB1t4sIUHW3iwhQdbeLCFB1t4sIUHW3iwhQdbeLCFB1t4sIUHe3iwhwd7eLCHB3t4sIcHe3iwhwd7eLCHB3t4sIcHe3iwhwd7eLCHB3t4sIcHe3iwhwd7eLCH
B3t4sIcHe3iwhwfH8OAYHhzDg2N4cAwPjuHBPykzk+S2ggSLXamrqycvJVKURFKe5/sfpPGi5WpJwMbbF/hURCZyYeMcHpzDg3N4cA4PzuHBOTw4hwfn8OAcHpzDg3N4cA4PzuHBOTw4
hwfn8OAcHpzDg3N4cA4PLuHBJTy4hAeX8OASHlzCg0t4cAkPLuHBJTy4hAeX8OASHlzCg0t4cAkPLuHBJTy4hAeX8OASHlzCg0t4cAkPLuHBJTy4hgfX8OAaHlzDg2t4cA0PruHBNTy4
hgfX8OBaQSE8uIYH1/DgGh5cw4NreHAND67hwTU8uIYH1/DgGh5cw4NreHAND57Cg6fw4Ck8eAoPnsKDp/DgKTx4Cg+ewoOn8OApPHiqsvTag9fV7R9/Wd3Gv6luz9PL6vY8vaxumk7v
NN17evD0+Gd6Wd30Wxd/ePX05Om9pw+ePnr65Omzpy+evnr65um7px+efnr65em3J6qbzvDmNrZDbMfY7mKLO6e6+e/GrVPdzJ1ji4unuvnbuHqqm7m4fKqbubh+qpu5EIDqZi4UoLqZ
CwmobuZCA6qbOKqbt/CA6mYuPKC6mQsPqG7mwgOqm7nwgOpmLjygupkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6iaO6uYtPKC6mQsPqG7mwgOqm7nwgOpmLjygupkLD6hu
5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6iaO6uYtPKC6mQsPqG7mwgOqm7nwgOpmLjygupkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6iaO6eQsPqG7mwgOq
m7nwgOpmLjygupkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6iaO6eQsPqG7mwgOqm7nwgOpmLjygupkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYu
PKC6mQsPqG7iqG7ewgOqm7nwgOpmLjygupkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7iqG7ewgOqm7nwgOpmLjygupkLD6hu5sIDqpu58IDqZi48oLqZ
Cw+obubCA6qbufCA6mYuPKC6mQsPqG7mwgOqmziqm7fwgOpmLjygupkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7mwgOqmziqm7fwgOpmLjygupkLD6hu
5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7mwgOqm7nwgOomjurmLTygupkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7mwgOqm7nw
gOomjurmLTygupkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7mwgOqm7nwgOpmLjyguomjunkLD6hu5sIDqpu58IDqZi48oLqZCw+obuZee/C6uv37X1a3
8W+q2/P0sro9Ty+rm6bTO033nh48Pf6ZXlY3/dbFH149PXl67+mDp4+ePnn67OmLp6+evnn67umHp5+efnn67YnqpjOkunk7xHaM7S62uHOqm/9G3DrVzdw5trh4qpu/jaunupmLy6e6
mYvrp7qZCwGobuZCAaqbuZCA6mYuNKC6iaO6eQsPqG7mwgOqm7nwgOpmLjygupkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7iqG7ewgOqm7nwgOpmLjyg
upkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7iqG7ewgOqm7nwgOpmLjygupkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7m
wgOqmziqm7fwgOpmLjygupkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7mwgOqmziqm7fwgOpmLjygupkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qb
ufCA6mYuPKC6mQsPqG7mwgOqm7nwgOomjurmLTygupkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7mwgOqm7nwgOomjurmLTygupkLD6hu5sIDqpu58IDq
Zi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7mwgOqm7nwgOpmLjyguomjunkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7mwgOqm7nwgOpmLjyguomj
unkLD6hu5sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7mwgOqm7nwgOpmLjygupkLD6hu4qhu3sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7m
wgOqm7nwgOpmLjygupkLD6hu4qhu3sIDqpu58IDqZi48oLqZCw+obubCA6qbufCA6mYuPKC6mQsPqG7mwgOqm7nwgOpmLjygupkLD6hu5sIDqps4qpu38IDqZi48oLqZCw+obubCA6qb
ufCA6mbutQevq9s//7K6jX9T3Z6nl9XteXpZ3TSd3mm69/Tg6fHP9LK66bcu/vDq6cnTe08fPH309MnTZ09fPH319M3Td08/PP309MvTb09UN50h1c3bIbZjbHexxZ1T3fw34tapbubO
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
omaQZciiZpBlyKKmyUXNGMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEVNk4uaMZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGW
IYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5omFzVjLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjVNLmrG
WIYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsappc1IyxDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIM
WdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1DS5qBljGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZ8ixDnmXIomb8ZhmyqBlkGbKoGWQZsqgZZBmyqGlyUTPGMmRRM8gyZFEz
yDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUdPkomaMZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBl
yKJmkGXIomaQZciipslFzRjLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gL4Zcouab10ZNPrhGzWM7Rc1jO0VNbXsubXstbXssbXurYztFTXF7KW17KG17J207JG27I207I227Im07Im27
IW07IW27IG07IG27H207H227Hm07Hm1ETY87Ho87Ho87Ho87Ho9lA1HTZPlA1DS54/FYShA1TZYURE2TpQVR0+RPNZYZX5UaRE3/ZslB1DRZehA1TZYgRE2RRE2PZQhR02QZQtQ0WYYQ
NU2WIURNk2UIUdNkGULUNFmGEDVNliG3MuRWhhA1/ZtlCFHTZBlC1DRZhhA1TZYhRE2RRE2PZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1
TZYhRE2RRE2PZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliH3MuRehhA1/ZtlCFHTZBlC1DRZhhA1TZYhRE2RRE2PZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmG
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
aposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJom
yxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoafJiyCVqfv7aqMkH16h5bKeoeWynqKltz6Vtr6Vtj6Vtb3Vsp6gpbi+lbQ+lbe+kbYekbXekbWekbVekbUekbTekbSekbRekbQek
bfejbeejbdejbcejjajpccfjccfjccfjccfjsWwgaposH4iaJnc8HksJoqbJkoKoabK0IGqaLDGImiZLDaKmyZKDqGmy9CBqmixBiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJ
MoSoabIMIWqaLENuZQhR05+XIURNk2UIUdNkGULUNFmGEDVFEjU9liFETZNlyNsyhKjpz8sQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwh
aposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTLkXoYQNf15GULUNFmGEDVNliFETZNlCFFTJFHTYxlC1DRZhrwrQ4ia/rwMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCi
pskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDHmUIUdOflyFETZNlCFHTZBlC1DRZhhA1RRI1PZYhRE2TZcj7MoSo6c/LEKKmyTKEqGmy
DCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6
LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgx5liFETX9ehhA1
TZYhRE2TZQhR02QZQtQUSdT0WIYQNU2WIURNk2XISxlC1PTnZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFFTJFHTYxlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0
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
FdvfsS1q+lG/utX4tsZ7je9qLBsWNeNfLx8WNYN81lhKLGrG5yXFomaQpcWiZpAlxqJmkKXGomaQJceiZpClx6JmkCXIoqbJRc0Yy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0g
y5BFzf9Tbia7cpxnFHul2LIzLHN7UKJW5sQZ3v9BchiUA1WRm94e8L8CCvwWDUJBliEfZciiZjwvQxY1gyxDFjWDLEMWNYMsQxY1TS5qxliGLGoGWYYsagZZhixqBlmGLGoGWYbcypBF
zXhehixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqmlzUjLEMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgy5lyGLmvG8DFnUDLIMWdQMsgxZ1AyyDFnUNLmo
GWMZsqgZZBmyqBlkGbKoGWQZsqgZZBnyKEMWNeN5GbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoaXJRM8YyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJk
UTPIMuRZhixqxvMyZFEzyDJkUTPIMmRR0+SiZoxlyKJmkGXIomaQ+cu2DFnUjOdlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciipslFzRjLkEXNIMuQRc0g
y5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEVNk4uaMZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYh
i5pBliGLmkGWIYuaJhc1YyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQ76UIYua8bwMWdQMsgxZ1AyyDFnUNLmoGWMZsqgZZBmyqBlkGbKoGWQZsqgZZBmy
qBlkGfIqQxY143kZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoaXJRM8YyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gy
ZFHT5KJmjGXIomaQZciiZpBlyKJmkGXIomaQZciiZpAXQy5R87t3oyYPrlHz2E5R89hOUVPbPpe2fS1t+1ja9q2O7RQ1xe1LaduH0rbvpG2HpG13pG1npG1XpG1HpG03pG0npG0XpG0H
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
sQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTLkVoYQNf28DCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFq
mixDiJomy5B7GULU9PMyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTLkUYYQNf28DCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIM
IWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipsky5FmGEDX1nKjpsQwhaposQ4iaJvOXbRlC1PTzMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjp
sQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixD
iJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgz5UoYQNfWcqOmxDCFqmixDiJomyxCipskyhKhpsgwh
aposQ4iaJssQoqbJMoSoabIMeZUhRE0/L0OImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRq
eixDiJomyxCipskyhKhpsgwhaposQ4iaJi+GXKLmD+9GTR5co+axnaLmsZ2iprZ9Lm37Wtr2sbTtWx3bKWqK25fStg+lbd9J2w5J2+5I285I265I245I225I205I2y5I2w5I2+5H285H
265H245HG1HT447H447H447H447HY9lA1DRZPhA1Te54PJYSRE2TJQVR02RpQdQ0WWIQNU2WGkRNkyUHUdNk6UHUNFmCEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZ
QtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGfJQhRE09J2p6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ25lCFHTz8sQoqbJMoSoabIMIWqKJGp6LEOImibLEKKm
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
GULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2RRE2PZQhR02QZ8jl/2ZYhRE3/zTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOI
mibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJ
MoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTLkVYYQNf28DCFqmixDiJomyxCipsky
hKhpsgwhaposQ4iaJssQoqbJMoSoabIMeZUhRE09J2p6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKE
qGmyDCFqmixDiJomyxCipsmLIZeo+at3oyYPrlHz2E5R89hOUVPbPpe2fS1t+1ja9q2O7RQ1xe1LaduH0rbvpG2HpG13pG1npG1XpG1HpG03pG0npG0XpG0HpG33o23no23Xo23Ho42o
6XHH43HH43HH43HH47FsIGqaLB+ImiZ3PB5LCaKmyZKCqGmytCBqmiwxiJomSw2ipsmSg6hpsvQgaposQYiaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJom
yxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMuZUhRE0/L0OImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ25lCFFTz4maHssQoqbJMoSoabIMIWqaLEOI
mibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMeZQhRE0/L0OImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQx5lCFFT
z4maHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCi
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
WIYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliGvMoSo6edlCFHTZBlC1DRZhhA1
TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2XI1zKEqOnnZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1BRJ1PRYhhA1TZYhRE2TZQhR02QZQtQ0
WYYQNU1eDDlHzU+/eDNq/u/BJWr+vH0bNX/evo2a3p7fefsc2+9i+/3/t2+jpv/eK95+je0Psf0xtj/F9ufY/hLbX2P7W2x/j+0fsf0U2z9j+1ds/47tP7Etavqj/vajxluN9xofNZYN
i5rxr5cPi5pBfqmxlFjUjOclxaJmkKXFomaQJcaiZpClxqJmkCXHomaQpceiZpAlyKKmyUXNGMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0g
y5BFzSDLkEXNIMuQRU2Ti5oxliGLmkGWIYuaQZYhi5pBliGLmkGWIbcyZFEznpchi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5omFzVjLEMWNYMsQ+5lyKJmPC9DFjWDLEMW
NYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjVNLmrGWIYsagZZhixqBlmGLGoGWYYsagZZhjzKkEXNeF6GLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmG
LGqaXNSMsQxZ1AyyDHmWIYua8bwMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQ0uagZYxmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmy
qBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqhpclEzxjJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUdPkomaMZciiZpBl
yKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIoqbJRc0Yy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BF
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
FjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLENeZciipj9f1IyxDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1DS5
qBljGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoaXJRM8YyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEz
yDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRR0+SiZoxlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKKmyUXNGMuQRc0gy5BF
zSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEVNk4uaMZYhi5pBliGLmkGWIYuaQZYhH2XIomZ8niGmDFnUjM/LkEXNIMuQRc0gy5BFzSDLkEXN
IMuQRc0gy5BFzSDLkEVNk4uaMZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkEehhxR85t3oyYfnFHz2m5R89puUVPbnkvbXkvbHkvb3urablFT3F5K2x5K295J2w5J2+5I285I265I245I
225I205I2y5I2w5I2+5H285H265H245HG1HT447H447H447H447HY9lA1DRZPhA1Te54PJYSRE2TJQVR02RpQdQ0WWIQNU2WGkRNkyUHUdNk6UHUNFmCEDVFEjU9liFETZNlCFHTZBlC
1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVN
liFETZFETY9lCFHTZBlC1DRZhhA1TZYhjzKEqOnPyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LkGcZQtT052UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC
1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGvMoQoqY/L0OImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQz6XIURNf16GEDVN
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
hKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaPAw5ouZ370ZNPjij5rXdoua1
3aKmtj2Xtr2Wtj2Wtr3Vtd2ipri9lLY9lLa9k7YdkrbdkbadkbZdkbYdkbbdkLadkLZdkLYdkLbdj7adj7Zdj7Ydjzaipscdj8cdj8cdj8cdj8eygahpsnwgaprc8XgsJYiaJksKoqbJ
0oKoabLEIGqaLDWImiZLDqKmydKDqGmyBCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhp
sgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLkEcZQtT052UIUdNkGULU
NFmGEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZcizDCFq+vMyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhp
sgwhaposQ15lCFHTn5chRE2TZQhR02QZQtQUSdT0WIYQNU2WIURNk/nLtgwhavrzMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQ
oqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhp
sgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFq
mixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOI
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
omaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKKmyUXNGMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEVN
k4uaMZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5omjzJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPI
MmRRM8gyZFEzyDLkKEMWNePzMmRRM8gyZFHT5KJmjGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIoqbJ1zJkUTPIMmRR
M8j8y7YMWdSMz8uQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEVNk4uaMZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYh
i5pBliGLmkGWIYuaQZYhi5omFzVjLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjVNLmrGWIYsagZZhixqBlmGLGoGWYYsagZZ
hixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsappc1IyxDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ
1DS5qBljGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoaXJRM8YyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPImyG3qPnu
2ajJB/eoeW6XqHlul6ipbc+lba+lbY+lbW91bpeoKW4vpW0PpW3vpG2HpG13pG1npG1XpG1HpG03pG0npG0XpG0HpG33o23no23Xo23Ho42o6XHH43HH43HH43HH47FsIGqaLB+ImiZ3
PB5LCaKmyZKCqGmytCBqmiwxiJomSw2ipsmSg6hpsvQgaposQYiaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipsky5KUMeSlDiJr+zTKEqGmyDCFq
iiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOI
mibLEKKmyTKEqGmyDCFqmixDiJoiiZoey5CjDCFq+vMyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTLkKEOImv68DCFqiiRqeixDiJomyxCipskyhKhpsgwhapos
Q4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoey5DXMoSo6c/zL9syhKjpz8sQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkii
pscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmy
DCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqa
LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIoma
HssQoqbJMoSoabIMIWqaLEOImibLEKKmyZsht6j54bNRkw/uUfPcLlHz3C5RU9ueS9teS9seS9ve6twuUVPcXkrbHkrb3knbDknb7kjbzkjbrkjbjkjbbkjbTkjbLkjbDkjb7kfbzkfb
rkfbjkcbUdPjjsfjjsfjjsfjjsdj2UDUNFk+EDVN7ng8lhJETZMlBVHTZGlB1DRZYhA1TZYaRE2TJQdR02TpQdQ0WYIQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC
1DRZhhA1TZYhRE2TZchLGULU9OdlyEsZQtT052UIUVMkUdNjGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUVMkUdNjGULUNFmGEDVN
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
pskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyZsh16j56QdPRs1/PrhFzffb26j5fnsbNb093nl7je3L2L76d3sbNf1738S338b2XWzfx/ZDbD/G9lNsP8f2
S2y/xvZbbL/H9kdsf8b2V2x/x7ao6Uf97KXGz2v8osajxrJhUTP+9fJhUTPIr2ssJRY14/OSYlEzyNJiUTPIEmNRM8hSY1EzyJJjUTPI0mNRM8gSZFHT5KJmjGXIomaQZciiZpBlyKJm
kGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIoqbJRc0Yy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDL
kEXNIMuQRU2Ti5oxliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmiYXNWMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWD
LEMWNYMsQxY1gyxDFjWDLEMWNYMsQ44yZFEzPi9DFjWDLEMWNU0uasZYhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhjzKkEXN+LwMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1DS5
qBljGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqGlyUTPGMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEz
yDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRR0+SiZoxlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciipslFzRjLkEXNIMuQRc0gy5BF
zSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEVNk4uaMZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pB
liGLmkGWIYuaJhc1YyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjVNLmrGWIYsagZZhixqBlmGLGoGWYYsagZZhixq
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
EKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSo
abIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLkEcZQtT052UIUdNkGULUNFmGEDVNliFETZNlCFHT
ZBlC1DRZhhA1TZYhRE2TZcijDCFq+vMyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJ
MoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwh
aookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixD
iJomyxCipsky5P+Um0muZMcVxbZk2ZZKGrps53fft9r/QnRoPBkVQU5yesD3CwjwDhJEETVNliFETZNlCFFTJFHTYxlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNk
GULUNFmGEDVNliFETZNlCFHTZBlC1BRJ1PRYhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU1ehlxR8+t3oyYf3FHz2Y6o+WxH1NS259K219K2x9K2t3q2I2qK20tp20Np2ztp2yFp2x1p2xlp
2xVp2xFp2w1p2wlp2wVp2wFp2/1o2/lo2/Vo2/FoI2p63PF43PF43PF43PF4LBuImibLB6KmyR2Px1KCqGmypCBqmiwtiJomSwyipslSg6hpsuQgaposPYiaJksQoqZIoqbHMoSoabIM
IWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4ia
JssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCi
pskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTLkVYYQNf15GULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZ8ipDiJr6nKjpsQwhapos
Q4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCi
pskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKE
qGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIM
IWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGnyMuSKmt+8GzX54I6az3ZEzWc7oqa2PZe2vZa2
PZa2vdWzHVFT3F5K2x5K295J2w5J2+5I285I265I245I225I205I2y5I2w5I2+5H285H265H245HG1HT447H447H447H447HY9lA1DRZPhA1Te54PJYSRE2TJQVR02RpQdQ0WWIQNU2W
GkRNkyUHUdNk6UHUNFmCEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2T
ZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFFTJFHT
YxlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFFTJFHTYxlC1DRZhhA1TZYhRE2TZcirDCFq+vMyhKhpsgwhaposQ4iaJssQoqbJMoSo
abIMIWqaLEOImibLEKKmSKKmxzLkowwhavrzMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKm
yTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSo
abIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhapos
Q4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJom
L0OuqPnp3ajJB3fUfLYjaj7bETW17bm07bW07bG07a2e7Yia4vZS2vZQ2vZO2nZI2nZH2nZG2nZF2nZE2nZD2nZC2nZB2nZA2nY/2nY+2nY92nY82oiaHnc8Hnc8Hnc8Hnc8HssGoqbJ
8oGoaXLH47GUIGqaLCmImiZLC6KmyRKDqGmy1CBqmiw5iJomSw+ipskShKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhp
sgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFq
mixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOI
mibLkFcZQtT052UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1RRI1PZYhRE2TZchHGULU9OdlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULU
FEnU9FiGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQ
NU2WIURNk2UIUdNkGULUNFmGEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYh
RE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFFT
JFHTYxlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0eRlyRc1v342afHBHzWc7ouazHVFT255L215L2x5L297q2Y6oKW4vpW0PpW3vpG2HpG13pG1npG1XpG1HpG03pG0npG0XpG0HpG33o23n
o23Xo23Ho42o6XHH43HH43HH43HH47FsIGqaLB+ImiZ3PB5LCaKmyZKCqGmytCBqmiwxiJomSw2ipsmSg6hpsvQgaposQYiaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmy
DCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqa
LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQ
oqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDXmUIUdOflyFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhRUyRR02MZQtQ0WYYQNU3mL9syhKjpz8sQoqbJMoSoabIMIWqa
LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4ia
JssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipsky
hKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmy
DCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmycuQK2p+927U5IM7aj7bETWf7Yia2vZc2vZa2vZY2vZWz3ZETXF7KW17KG17J207JG27
I207I227Im07Im27IW07IW27IG07IG27H207H227Hm07Hm1ETY87Ho87Ho87Ho87Ho9lA1HTZPlA1DS54/FYShA1TZYURE2TpQVR02SJQdQ0WWoQNU2WHERNk6UHUdNkCULUFEnU9FiG
EDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURN
k2UIUdNkGULUNFmGEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR
02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYa8yhCipj8vQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKm
yTKEqGkyf9mWIURNf16GEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR
02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC
1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUVMkUdNjGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUVMkUdNjGULUNFmG
EDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUFEnU9FiGEDVNliFETZNlCFHTZBlC1DRZhhA1TV6GnFHz00/ejJr/++CKmj9uX0bNH7cv
o6a311fePmL7TWy//f/2ZdT03/t9fPuH2P4Y259i+3Nsf4ntr7H9Lba/x/aP2P4Z279i+3ds/4ntv7F9H9uiph/1F59r/GWNv6rx1zWWDYua8a+XD4uaQf6uxlJiUTM+LykWNYMsLRY1
gywxFjWDLDUWNYMsORY1gyw9FjWDLEEWNU0uasZYhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqmlzUjLEMWdQMsgxZ
1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUNLmoGWMZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZ
ZBmyqBlkGbKoGWQZsqhpclEzxjJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFHT5KJmjGXIomaQZciiZpBlyKJmkGXIomaQZcii
ZpBlyKJmkGXIomaQZcirDFnUjM/LkEXNIMuQRc0gy5BFzSDLkEVNk4uaMZYhi5pBliGLmkHmL9syZFEzPi9DFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1
TS5qxliGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGqaXNSMsQxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ
1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQ0uagZYxmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqGlyUTPGMmRRM8gy
ZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUdPkomaMZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZcii
ZpBlyKJmkGXIomaQZciipslFzRjLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gL0OuqPnVu1GTD+6o+WxH1Hy2I2pq23Np22tp22Np21s92xE1xe2ltO2htO2dtO2QtO2OtO2MtO2KtO2I
tO2GtO2EtO2CtO2AtO1+tO18tO16tO14tBE1Pe54PO54PO54PO54PJYNRE2T5QNR0+SOx2MpQdQ0WVIQNU2WFkRNkyUGUdNkqUHUNFlyEDVNlh5ETZMlCFFTJFHTYxlC1DRZhhA1TZYh
RE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliGfy5DPZQhR03+zDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKE
qGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIM
IWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLkFcZQtT052UIUdNkGULUNFmGEDVFEjU9liFETZNlCFHTZP6y
LUOImv68DCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIM
IWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhapos
Q4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJom
yxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhapq8DLmi5k/fjZp8cEfNZzui5rMdUVPbnkvbXkvbHkvb
3urZjqgpbi+lbQ+lbe+kbYekbXekbWekbVekbUekbTekbSekbRekbQekbfejbeejbdejbcejjajpccfjccfjccfjccfjsWwgaposH4iaJnc8HksJoqbJkoKoabK0IGqaLDGImiZLDaKm
yZKDqGmy9CBqmixBiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDPlchhA1/XkZ8rkMIWrqc6KmxzKEqGmyDCFqmixDiJomyxCipsky
hKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmx
DCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLENe
ZQhR05+XIURNk2UIUVMkUdNjGULUNFmGEDVN5i/bMoSo6c/LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmy
DCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqa
LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQ
oqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipsnL
kCtq/uzdqMkHd9R8tiNqPtsRNbXtubTttbTtsbTtrZ7tiJri9lLa9lDa9k7adkjadkfadkbadkXadkTadkPadkLadkHadkDadj/adj7adj3adjzaiJoedzwedzwedzwedzweywaipsny
gahpcsfjsZQgaposKYiaJksLoqbJEoOoabLUIGqaLDmImiZLD6KmyRKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKE/6lp
sgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFq
mixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOI
mibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgx5lSFETX9ehhA1RRI1PZYhRE2TZQhR02T+si1DiJr+vAwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFq
iiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOI
mibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQ
oqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgp
kqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqavAy5oubP342afHBHzWc7ouazHVFT255L215L2x5L297q2Y6oKW4vpW0PpW3vpG2HpG13pG1npG1XpG1HpG03pG0npG0XpG0HpG33o23n
o23Xo23Ho42o6XHH43HH43HH43HH47FsIGqaLB+ImiZ3PB5LCaKmyZKCqGmytCBqmiwxiJomSw2ipsmSg6hpsvQgaposQYiaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmy
DCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqa
LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQ
oqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMuRVhhA19TlR02MZQtQ0WYYQNU3mL9syhKjpz8sQoqbJMoSoabIMIWqa
LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4ia
JssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipsky
hKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmy
DCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmycuQK2p+/W7U5IM7aj7bETWf7Yia2vZc2vZa2vZY2vZWz3ZETXF7KW17KG17J207JG27
I207I227Im07Im27IW07IW27IG07IG27H207H227Hm07Hm1ETY87Ho87Ho87Ho87Ho9lA1HTZPlA1DS54/FYShA1TZYURE2TpQVR02SJQdQ0WWoQNU2WHERNk6UHUdNkCULUFEnU9FiG
EDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURN
k2UIUdNkGULUNFmGEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR
02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFFT5EcZQtQ0
WYYQNU3mL9syhKjpz8sQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFq
mixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOI
mibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQ
oqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmycuQK2p+827U5IM7aj7bETWf7Yia2vZc
2vZa2vZY2vZWz3ZETXF7KW17KG17J207JG27I207I227Im07Im27IW07IW27IG07IG27H207H227Hm07Hm1ETY87Ho87Ho87Ho87Ho9lA1HTZPlA1DS54/FYShA1TZYURE2TpQVR02SJ
QdQ0WWoQNU2WHERNk6UHUdNkCULUFEnU9FiGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVFEjU9liFETZNlCFHTZBlC1DRZ
hhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFE
TZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UI
UdNkGULUNFmGEDVNliFETZNlCFFTJFHTYxnyUYYQNf15/rItQ4ia/rwMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqa
LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIoma
HssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipsky
hKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmy
DCFqmrwMuaLmp3ejJh/cUfPZjqj5bEfU1Lbn0rbX0rbH0ra3erYjaorbS2nbQ2nbO2nbIWnbHWnbGWnbFWnbEWnbDWnbCWnbBWnbAWnb/Wjb+Wjb9Wjb8Wgjanrc8Xjc8Xjc8Xjc8Xgs
G4iaJssHoqbJHY/HUoKoabKkIGqaLC2ImiZLDKKmyVKDqGmy5CBqmiw9iJomSxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJom
yxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKm
yTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSo
abIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMuQjf9mWIURN/80yhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKm
yTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSo
abIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwh
aposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJom
yxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoafIy5Iqa374bNfngjprPdkTNZzuiprY9l7a9lrY9lra91bMdUVPcXkrbHkrb3knbDknb7kjbzkjbrkjbjkjbbkjbTkjbLkjbDkjb
7kfbzkfbrkfbjkcbUdPjjsfjjsfjjsfjjsdj2UDUNFk+EDVN7ng8lhJETZMlBVHTZGlB1DRZYhA1TZYaRE2TJQdR02TpQdQ0WYIQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNl
CFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNk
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
sgxZ1AyyDFnUNLmoGWMZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqhpclEzxjJkUTPIMmRRM8gyZFEzyDJkUTPIMmRR
M8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFHT5KJmjGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIoqbJ
Rc0Yy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRU2Ti5oxliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYua
QZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmiYXNWMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNU0uasZYhixqBlmGLGoGWYYs
agZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqmlzUjLEMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AzyMOSImi8ejZp8cEbNa7tFzWu7RU1tey5t
ey1teyxte6tru0VNcXspbXsobXsnbTskbbsjbTsjbbsibTsibbshbTshbbsgbTsgbbsfbTsfbbsebTsebURNjzsejzsejzsejzsej2UDUdNk+UDUNLnj8VhKEDVNlhRETZOlBVHTZIlB
1DRZahA1TZYcRE2TpQdR02QJQtQUSdT0WIYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmG
EDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURN
kURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR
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
LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQ
oqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipsky
hKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomD0OOqPnJo1GTD86oeW23qHltt6ipbc+lba+lbY+lbW91bbeoKW4vpW0PpW3vpG2HpG13
pG1npG1XpG1HpG03pG0npG0XpG0HpG33o23no23Xo23Ho42o6XHH43HH43HH43HH47FsIGqaLB+ImiZ3PB5LCaKmyZKCqGmytCBqmiwxiJomSw2ipsmSg6hpsvQgaposQYiaIomaHssQ
oqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhp
sgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFq
mixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOI
mibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJ
MoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhp
sgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFq
mixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhapo8DDmi5qePRk0+OKPmtd2i5rXdoqa2PZe2
vZa2PZa2vdW13aKmuL2Utj2Utr2Tth2Stt2Rtp2Rtl2Rth2Rtt2Qtp2Qtl2Qth2Qtt2Ptp2Ptl2Pth2PNqKmxx2Pxx2Pxx2Pxx2Px7KBqGmyfCBqmtzxeCwliJomSwqipsnSgqhpssQg
aposNYiaJksOoqbJ0oOoabIEIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixD
iJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKm
SKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSo
abIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwh
aposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixD
iJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKm
yTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSo
afIw5Iianz0aNfngjJrXdoua13aLmtr2XNr2Wtr2WNr2Vtd2i5ri9lLa9lDa9k7adkjadkfadkbadkXadkTadkPadkLadkHadkDadj/adj7adj3adjzaiJoedzwedzwedzwedzweywai
psnygahpcsfjsZQgaposKYiaJksLoqbJEoOoabLUIGqaLDmImiZLD6KmyRKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKE
qGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIM
IWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhapos
Q4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCi
pkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKE
qGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIM
IWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4ia
IomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmycOQI2p+/mjU5IMzal7bLWpe2y1qattzadtradtjadtbXdstaorbS2nbQ2nbO2nbIWnbHWnbGWnbFWnbEWnbDWnbCWnbBWnbAWnb/Wjb
+Wjb9Wjb8Wgjanrc8Xjc8Xjc8Xjc8XgsG4iaJssHoqbJHY/HUoKoabKkIGqaLC2ImiZLDKKmyVKDqGmy5CBqmiw9iJomSxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqa
LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4ia
JssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipsky
hKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmy
DCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqa
LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQ
oqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipsky
hKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomD0OOqPnFo1GTD86oeW23qHltt6ipbc+lba+lbY+lbW91bbeoKW4vpW0PpW3vpG2HpG13
pG1npG1XpG1HpG03pG0npG0XpG0HpG33o23no23Xo23Ho42o6XHH43HH43HH43HH47FsIGqaLB+ImiZ3PB5LCaKmyZKCqGmytCBqmiwxiJomSw2ipsmSg6hpsvQgaposQYiaIomaHssQ
oqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhp
sgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFq
mixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOI
mibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJ
MoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhp
sgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFq
mixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhapo8DDmi5qtHoyYfnFHz2m5R89puUVPbnkvb
XkvbHkvb3urablFT3F5K2x5K295J2w5J2+5I285I265I245I225I205I2y5I2w5I2+5H285H265H245HG1HT447H447H447H447HY9lA1DRZPhA1Te54PJYSRE2TJQVR02RpQdQ0WWIQ
NU2WGkRNkyUHUdNk6UHUNFmCEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYh
RE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFFT
JFHTYxlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFFTJFHTYxlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULU
NFmGEDVNliFETZNlCFHTZBlC1BRJ1PRYhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1BRJ1PRYhhA1TZYhRE2TZQhR02QZQtQ0WYYQ
NU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1RRI1PZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1RRI1PZYh
RE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2RRE2PZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHT
ZBlC1DRZhhA1TZYhRE2RRE2PZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhRUyRR02MZQtQ0WYYQNU2WIURNk2UIUdNkGULU
NHkYco+arz56MGr+98ERNT9sz6Pmh+151PT2zQtvb2L7Nrbv/t+eR03/3rv49vvYfojtx9h+iu3n2H6J7dfYfovt99j+iO3P2P6K7e/Y3sf2T2yLmn7UL59qfF3jVzV+XWPZsKgZf718
WNQM8m2NpcSiZnxeUixqBllaLGoGWWIsagZZaixqBllyLGoGWXosagZZgixqmlzUjLEMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1Ayy
DFnUDLIMWdQ0uagZYxmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqhpclEzxjJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEz
yDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUdPkomaMZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIoqbJRc0Yy5BF
zSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFTZOLmjGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pB
liGLmkGWIYuaQZYhi5pBliGLmiYXNWMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1TS5qxliGLGoGWYYsagZZhixq
BlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqmlzUjLEMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1Ayy
DFnUDLIMWdQ0uagZYxmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqhpclEzxjJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEz
yDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUdPkomaMZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkIchR9R88WjU5IMzal7bLWpe2y1qattzadtradtjadtbXdstaorbS2nb
Q2nbO2nbIWnbHWnbGWnbFWnbEWnbDWnbCWnbBWnbAWnb/Wjb+Wjb9Wjb8Wgjanrc8Xjc8Xjc8Xjc8XgsG4iaJssHoqbJHY/HUoKoabKkIGqaLC2ImiZLDKKmyVKDqGmy5CBqmiw9iJom
SxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomy5CnMuSpDCFq6jeJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwh
aposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixD
iJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKm
yTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSo
abIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwh
aposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoi
iZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoafIw5IiaHz8aNfngjJrX
doua13aLmtr2XNr2Wtr2WNr2Vtd2i5ri9lLa9lDa9k7adkjadkfadkbadkXadkTadkPadkLadkHadkDadj/adj7adj3adjzaiJoedzwedzwedzwedzweywaipsnygahpcsfjsZQgapos
KYiaJksLoqbJEoOoabLUIGqaLDmImiZLD6KmyRKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTLkqQwhaupzoqbHMuR1GULU
9OdlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNk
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
IURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2RRE2PZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR
UyRR02MZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2T/1JyJjmuptkV21K57OqGoS7UPff9/hfiQ1jIKomcxPSAgQQ+8A5eEr/KEKKmSKKm
xzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIM
IWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhapos
Q4iaJj8M+Yiaf/hp1OQPPqPma3uLmq/tLWpq23Np22tp22Np21u9treoKW4vpW0PpW3vpG2HpG13pG1npG1XpG1HpG03pG0npG0XpG0HpG33o23no23Xo23Ho42o6XHH43HH43HH43HH
47FsIGqaLB+ImiZ3PB5LCaKmyZKCqGmytCBqmiwxiJomSw2ipsmSg6hpsvQgaposQYiaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwh
aposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixD
iJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibL
EKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSo
abIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwh
aposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixD
iJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKm
yTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhapr8MOQjav7xp1GTP/iMmq/tLWq+treoqW3PpW2vpW2PpW1v9dreoqa4vZS2PZS2vZO2HZK23ZG2nZG2XZG2HZG23ZC2nZC2XZC2
HZC23Y+2nY+2XY+2HY82oqbHHY/HHY/HHY/HHY/HsoGoabJ8IGqa3PF4LCWImiZLCqKmydKCqGmyxCBqmiw1iJomSw6ipsnSg6hpsgQhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOI
mibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQ
oqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhp
sgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFq
mixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOI
mibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJ
MoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhp
sgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhp8sOQj6j5p59GTf7gM2q+treo+dreoqa2PZe2vZa2PZa2vdVre4ua4vZS2vZQ
2vZO2nZI2nZH2nZG2nZF2nZE2nZD2nZC2nZB2nZA2nY/2nY+2nY92nY82oiaHnc8Hnc8Hnc8Hnc8HssGoqbJ8oGoaXLH47GUIGqaLCmImiZLC6KmyRKDqGmy1CBqmiw5iJomSw+ipskS
hKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmy
DCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqa
LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQ
oqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipsky
hKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmy
DCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6
LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskPQz6i5p9/GjX5g8+o+dre
ouZre4ua2vZc2vZa2vZY2vZWr+0taorbS2nbQ2nbO2nbIWnbHWnbGWnbFWnbEWnbDWnbCWnbBWnbAWnb/Wjb+Wjb9Wjb8Wgjanrc8Xjc8Xjc8Xjc8XgsG4iaJssHoqbJHY/HUoKoabKk
IGqaLC2ImiZLDKKmyVKDqGmy5CBqmiw9iJomSxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhapos
Q4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCi
pskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKE
qGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIM
IWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4ia
JssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCi
pskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKE
qGmyDCFqmixDiJomPwz5iJp/+WnU5A8+o+Zre4uar+0tamrbc2nba2nbY2nbW722t6gpbi+lbQ+lbe+kbYekbXekbWekbVekbUekbTekbSekbRekbQekbfejbeejbdejbcejjajpccfj
ccfjccfjccfjsWwgaposH4iaJnc8HksJoqbJkoKoabK0IGqaLDGImiZLDaKmyZKDqGmy9CBqmixBiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKm
yTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSo
abIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwh
aposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJom
yxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKm
yTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSo
abIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhapos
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
tb1FTXF7KW17KG17J207JG27I207I227Im07Im27IW07IW27IG07IG27H207H227Hm07Hm1ETY87Ho87Ho87Ho87Ho9lA1HTZPlA1DS54/FYShA1TZYURE2TpcVXecGXmv7zMoMvNU2W
G3ypabLs4EtNk+UHX2qaLEOImiL5UtNjGcKXmibLEL7UNFmG8KWmyTKELzVNliF8qWmyDOFLTZNlCF9qmixD+FLTZBnCl5omyxC+1DRZhvClpskyhC81RRI1PZYhfKlpsgzhS02TZQhf
aposQ/hS02QZwpeaJssQvtQ0WYbwpabJMoQvNU2WIXypabIM4UtNk2UIX2qaLEP4UtNkGULUFMmXmh7LEL7UNFmG8KWmyTKELzVNliF8qWmyDOFLTZNlCF9qmixD+FLTZBnCl5omyxC+
1DRZhvClpskyhC81TZYhfKkpkqjpsQzhS02TZQhfaposQ/hS02QZwpeaJssQvtQ0WYbwpabJMoQvNU2WIXypabIM4UtNk2UIX2qaLEP4UtNkGcKXmibLEKKmSL7U9FiG8KWmyTKELzVN
liF8qWmyDOFLTZNlCF9qmixD+FLTZBnCl5omyxC+1DRZhvClpskyhC81TZYhfKlpsgzhS02RRE2PZQhfaposQ/hS02T+y7YMIWr6z8sQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmy
DCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqa
LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4ia
JssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipsky
hKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyQ9DPqLm3/80avIHn1Hztb1Fzdf2FjW17bm07bW07bG07a1e21vUFLeX0raH0rZ30rZD0rY70rYz0rYr0rYj0rYb
0rYT0rYL0rYD0rb70bbz0bbr0bbj0UbU9Ljj8bjj8bjj8bjj8Vg2EDVNlg9ETZM7Ho+lBFHTZElB1DRZWnyVF0RN/3mZQdQ0WW4QNU2WHURNk+UHUdNkGULUFEnU9FiGEDVNliFETZNl
CFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUFEnU9FiGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULU
NFmGEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQ
NU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DSZ/7ItQ4ia
/vMyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmy
DCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqa
LEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4ia
JssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoafLDkI+o+Q8/jZr8wWfUfG1vUfO1vUVNbXsubXstbXssbXur
1/YWNcXtpbTtobTtnbTtkLTtjrTtjLTtirTtiLTthrTthLTtgrTtgLTtfrTtfLTterTteLQRNT3ueDzueDzueDzueDyWDURNk+UDUdPkjsdjKUHUNFlSEDVNlhZETZMlBj8/a7LU4Odn
TZYc/PysydKDn581WYLw87MiiZoeyxB+ftZkGcLPz5osQ/j5WZNlCD8/a7IM4ednTZYh/PysyTKEn581WYbw87MmyxB+ftZkGcLPz5osQ/j5WZNlCD8/a7IMIWqK5OdnPZYh/PysyTKE
n581WYbw87MmyxB+ftZkGcLPz5osQ/j5WZNlCD8/a7IM4ednTZYh/PysyTKEn581WYbw87MmyxB+flYkUdNjGcLPz5osQ/j5WZNlCD8/a7IM4ednTZYh/PysyTKEn581WYbw87MmyxB+
ftZkGcLPz5osQ/j5WZNlCD8/a7IM4ednTZYhRE2R/PysxzKEn581WYbw87MmyxB+ftZkGcLPz5osQ/j5WZNlCD8/a7IM4ednTZYh/PysyTKEn581WYbw87MmyxB+ftZkGcLPz4okanos
Q/j5WZNlCD8/a7IM4ednTZYh/PysyTKEn581WYbw87MmyxB+ftZkGcLPz5osQ/j5WZNlCD8/a7IM4ednTZYh/PysyTKEqCmSn5/1WIbw87MmyxB+ftZkGULUNFmGEDVNliFETZNlCFHT
ZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULU
NFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2W
IURNk2UIUVMkUdNjGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUVMkUdNjGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2T
ZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUFEnU9FiGEDVNliFETZNlCFHTZBlC1DRZhhA1TX4Y8hE1//DTqMkffEbN1/YWNV/bW9TUtufSttfStsfStrd6bW9RU9xeStseStveSdsO
SdvuSNvOSNuuSNuOSNtuSNtOSNsuSNsOSNvuR9vOR9uuR9uORxtR0+OOx+OOx+OOx+OOx2PZQNQ0WT4QNU3ueDyWEkRNkyUFUdNkaUHUNFliEDVNlhpETZMlB1HTZOlB1DRZghA1RRI1
PZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2RRE2PZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNl
CFHTZBlC1DRZhhA1TZYhRE2RRE2PZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhRUyRR02MZQtQ0WYYQNU2WIURNk2UIUdNk
GULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhRUyRR02MZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQUSdT0
WIYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQUSdT0WIYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYh
RE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNl
CFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNk
GULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUVMkUdNjGULUNFmGEDVNliFETZNlCFHTZBlC1DT5YchH1PzjT6Mmf/AZNV/bW9R8bW9R
U9ueS9teS9seS9ve6rW9RU1xeylteyhteydtOyRtuyNtOyNtuyJtOyJtuyFtOyFtuyBtOyBtux9tOx9tux5tOx5tRE2POx6POx6POx6POx6PZQNR02T5QNQ0uePxWEoQNU2WFERNk6UF
UdNkiUHUNFlqEDVNlhxETZOlB1HTZAlC1BRJ1PRYhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1RRI1PZYhRE2TZQhR02QZ
QtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1RRI1PZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1
TZYhRE2RRE2PZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2RRE2PZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFE
TZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhRUyRR02MZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhRUyRR02MZQtQ0WYYQNU2WIURNk2UI
UdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQUSdT0WIYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQU
SdT0WIYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1
TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVNliFE
TZNlCFHT5IchH1HzTz+NmvzBZ9R8bW9R87W9RU1tey5tey1teyxte6vX9hY1xe2ltO2htO2dtO2QtO2OtO2MtO2KtO2ItO2GtO2EtO2CtO2AtO1+tO18tO16tO14tBE1Pe54PO54PO54
PO54PJYNRE2T5QNR0+SOx2MpQdQ0WVIQNU2WFkRNkyUGUdNkqUHUNFlyEDVNlh5ETZMlCFFTJFHTYxlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVN
liFETZNlCFHTZBlC1BRJ1PRYhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1BRJ1PRYhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURN
k2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1RRI1PZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1RRI1PZYhRE2TZQhR
02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2RRE2PZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZ
hhA1TZYhRE2RRE2PZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhRUyRR02MZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVN
liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhRUyRR02MZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQUSdT0WIYQNU2WIURN
k2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQUSdT0WIYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZ
QtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZMfhnxEzT//NGryB59R87W9Rc3X9hY1te25tO21tO2xtO2tXttb1BS3l9K2h9K2d9K2Q9K2O9K2M9K2K9K2I9K2G9K2E9K2
C9K2A9K2+9G289G269G249FG1PS44/G44/G44/G44/FYNhA1TZYPRE2TOx6PpQRR02RJQdQ0WVoQNU2WGERNk6UGUdNkyUHUNFl6EDVNliBETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2T
ZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFFTJFHTYxlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFFTJFHT
YxlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1BRJ1PRYhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmG
EDVNliFETZNlCFHTZBlC1BRJ1PRYhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1RRI1PZYhRE2TZQhR02QZQtQ0WYYQNU2W
IURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1RRI1PZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2RRE2P
ZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2RRE2PZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC
1DRZhhA1TZYhRE2TZQhRUyRR02MZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhRUyRR02MZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmG
EDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQUSdT0WIYQNU2WIURNk2UIUdNkGULUNFmGEDVNfhjyETX/8tOoyR98Rs3X9hY1X9tb1NS259K219K2x9K2t3ptb1FT3F5K
2x5K295J2w5J2+5I285I265I245I225I205I2y5I2w5I2+5H285H265H245HG1HT447H447H447H447HY9lA1DRZPhA1Te54PJYSRE2TJQVR02RpQdQ0WWIQNU2WGkRNkyUHUdNk6UHU
NFmCEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQ
NU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFFTJFHTYxlC1DRZhhA1TZYh
RE2T/0e5uexGUqZR8JXohpmBpQ3GFMW1ufP+DzInUDZyZsSmtkeRZelXfKuQyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJom
yxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKE
qCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIM
IWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhapos
Q4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCi
pkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoafJiyDlqvvvkwaj5zweXqPlxexs1P25vo6a3r997e43tm9hu/25vo6Z/7x7ffhfb97H9ENuPsf0U28+xfYjtl9h+je232H6P7Y/Y/ozt
r9j+jm1R04/69FzjlzV+VeNLjWXDomb89fJhUTPIb2ssJRY14/OSYlEzyNJiUTPIEmNRM8hSY1EzyJJjUTPI0mNRM8gSZFHT5KJmjGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJm
kGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIoqbJRc0Yy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRU2Ti5oxliGL
mkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmiYXNWMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWD
LEMWNYMsQxY1gyxDFjWDLEMWNU0uasZYhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqmlzUjLEMWdQMsgxZ1AyyDFnU
DLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUNLmoGWMZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlk
GbKoGWQZsqhpclEzxjJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFHT5KJmjGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJm
kGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIoqbJRc0Yy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRU2Ti5oxliGL
mkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmiYXNWMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDvBhyiZrvHo2afHCNmsd2
iprHdoqa2vZc2vZa2vZY2vZWx3aKmuL2Utr2UNr2Ttp2SNp2R9p2Rtp2Rdp2RNp2Q9p2Qtp2Qdp2QNp2P9p2Ptp2Pdp2PNqImh53PB53PB53PB53PB7LBqKmyfKBqGlyx+OxlCBqmiwp
iJomSwuipskSg6hpstQgaposOYiaJksPoqbJEoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibL
EKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSo
abIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwh
aposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixD
iJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKm
yTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSo
abIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwh
aposQ4iaJssQoqbJiyGXqPn+0ajJB9eoeWynqHlsp6ipbc+lba+lbY+lbW91bKeoKW4vpW0PpW3vpG2HpG13pG1npG1XpG1HpG03pG0npG0XpG0HpG33o23no23Xo23Ho42o6XHH43HH
43HH43HH47FsIGqaLB+ImiZ3PB5LCaKmyZKCqGmytCBqmiwxiJomSw2ipsmSg6hpsvQgaposQYiaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipsky
hKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmy
DCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqa
LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQ
oqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipsky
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
iZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoafJiyCVq/ufRqMkH16h5
bKeoeWynqKltz6Vtr6Vtj6Vtb3Vsp6gpbi+lbQ+lbe+kbYekbXekbWekbVekbUekbTekbSekbRekbQekbfejbeejbdejbcejjajpccfjccfjccfjccfjsWwgaposH4iaJnc8HksJoqbJ
koKoabK0IGqaLDGImiZLDaKmyZKDqGmy9CBqmixBiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhp
sgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixD
iJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibL
EKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJ
MoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwh
aposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixD
iJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibL
EKKmyTKEqGmyDCFqmrwYcoma/300avLBNWoe2ylqHtspamrbc2nba2nbY2nbWx3bKWqK20tp20Np2ztp2yFp2x1p2xlp2xVp2xFp2w1p2wlp2wVp2wFp2/1o2/lo2/Vo2/FoI2p63PF4
3PF43PF43PF4LBuImibLB6KmyR2Px1KCqGmypCBqmiwtiJomSwyipslSg6hpsuQgaposPYiaJksQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhp
sgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFq
mixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOI
mibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJ
MoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhp
sgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFq
mixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibL
EKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJi+GXKLm/x6NmnxwjZrHdoqax3aKmtr2XNr2Wtr2WNr2Vsd2ipri9lLa9lDa9k7adkjadkfadkbadkXadkTadkPa
dkLadkHadkDadj/adj7adj3adjzaiJoedzwedzwedzwedzweywaipsnygahpcsfjsZQgaposKYiaJksLoqbJEoOoabLUIGqaLDmImiZLD6KmyRKEqCmSqOmxDCFqmixDiJomyxCipsky
hKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFq
iiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOI
mibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQ
oqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgp
kqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFq
mixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOI
mibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyYshl6j5+aNRkw+uUfPYTlHz2E5RU9ueS9teS9seS9ve6thOUVPc
XkrbHkrb3knbDknb7kjbzkjbrkjbjkjbbkjbTkjbLkjbDkjb7kfbzkfbrkfbjkcbUdPjjsfjjsfjjsfjjsdj2UDUNFk+EDVN7ng8lhJETZMlBVHTZGlB1DRZYhA1TZYaRE2TJQdR02Tp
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
sqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqhpclEzxjJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRR
M8gyZFHT5KJmjGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIoqbJRc0Yy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQ
Rc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRU2Ti5oxliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmiYXNWMs
QxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDbmXIrQxZ1IzfLEMWNYMsQxY1gyxDFjVNLmrGWIYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmG
LGoGWYYsagZZhixqBlmGLGoGWYYsappc1IyxDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMuZch9zJkUTN+swxZ1AyyDFnUDLIMWdQ0uagZYxmyqBlkGbKoGWQZsqgZ
ZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqGlyUTPGMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyIshl6j57tGoyQfXqHlsp6h5bKeoqW3PpW2v
pW2PpW1vdWynqCluL6VtD6Vt76Rth6Rtd6RtZ6RtV6RtR6RtN6RtJ6RtF6RtB6Rt96Nt56Nt16Ntx6ONqOlxx+Nxx+Nxx+Nxx+OxbCBqmiwfiJomdzweSwmipsmSgqhpsrQgaposMZ7K
jKdSg6jp3yw5iJomSw+ipskShKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIM
IWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4ia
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
ZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFFTJFHT
YxlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlyGsZQtTUc6KmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMuRe
hhA1/bwMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzLkvQwhavp5GULUNJk/fpQhRE0/L0OI
mibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHsuQ
RxlC1PTzMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipsky5FGGEDX9vAwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCi
pskyhKhpsgwhaposQ4iaIomaHsuQrzKEqOnnZQhR02QZQtQ0WYYQNU1miClDiJp+XoYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFFTJFHTYxlC1DRZhhA1TZYhRE2TZQhR02QZ
QtQ0eTHkEjW/ezZq8uAaNY/tFDWP7RQ1te1zadvX0raPpW3f6thOUVPcvpS2fSht+07adkjadkfadkbadkXadkTadkPadkLadkHadkDadj/adj7adj3adjzaiJoedzwedzwedzwedzwe
ywaipsnygahpcsfjsZQgaposKYiaJksLoqbJEoOoabLUIGqaLDmImiZLD6KmyRKEqCmSqOmxDLmVIURNPy9DiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMuZUhRE0/L0OI
mibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQ
oqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixD7mUIUdPPyxCi
pskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLkHsZQtT08zKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKE
qGmyDCFqiiRqeixDiJomy5D3MoSo6ef540cZQtT08zKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJom
yxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEMeZQhR08/LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJsuQRxlC1PTzMoSoKZKo6bEMIWqaLEOI
mibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEO+yhCipp+XIURNk2UIUdNkhpgyhKjp52UIUdNkGULUNFmGEDVNliFETZNlCFHT
ZBlC1DRZhhA1RRI1PZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkxdDLlHz+2ejJg+uUfPYTlHz2E5RU9s+l7Z9LW37WNr2rY7tFDXF7Utp24fStu+kbYekbXekbWekbVekbUekbTekbSek
bRekbQekbfejbeejbdejbcejjajpccfjccfjccfjccfjsWwgaposH4iaJnc8HksJoqbJkoKoabK0IGqaLDGImiZLDaKmyZKDqGmy9CBqmixBiJoiiZoeyxCipsky5FaGEDX9vAwhapos
Q4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTLkVoYQNf28DCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoi
iZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKm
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
yTKEqGmyDCFqmixDiJomyxCipskyhKhpsgy5lSFETT8vQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSo
KZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwh
aposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEM+lCFETT/PX7ZlCFHTz8sQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJ
MoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjp
sQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJsuQexlC1PTzMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFq
mixDiJomyxCipsky5F6GEDX1nKjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqa
LEOImiYvhlyi5v8ejZo8uEbNYztFzWM7RU1t+1za9rW07WNp27c6tlPUFLcvpW0fStu+k7YdkrbdkbadkbZdkbYdkbbdkLadkLZdkLYdkLbdj7adj7Zdj7Ydjzaipscdj8cdj8cdj8cd
j8eygahpsnwgaprc8XgsJYiaJksKoqbJ0oKoabLEIGqaLDWImiZLDqKmydKDqGmyBCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKE
qGmyDCFqmixDiJoiiZoeyxCipsky5FaGEDX9vAwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTLkVoYQNf28DCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJ
MoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhp
sgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgz5kL9syxCipv9mGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2T
ZQhR02QZQtQUSdT0WIYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHT
ZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULU
NFmG3MsQoqaflyFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNka9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVN
liFETZNlCFFTJFHTYxlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0eTHkHDW//OzBqPnPg0vU/Lh9GjU/bp9GTW/Pb7x9iO2b2L79d/s0avrv3ePta2zfxfZ9bD/E9mNsP8X2c2y/xPZrbL/F
9ntsf8T2Z2x/xfZ3bIua/qjvnmq81fi+xq9rLBsWNeNfLx8WNYN8qbGUWNSM5yXFomaQpcWiZpAlxqJmkKXGomaQJceiZpClx6JmkCXIoqbJRc0Yy5BFzSDLkEXNIMuQRc0gy5BFzSDL
kEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFTZOLmjGWIYuaQZYhi5pBliG3MmRRM56XIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhtzJk
UdPPFzVjLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNU0uasZYhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZ
hixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsappc1IyxDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUNLmoGWMZsqgZ
ZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoaXJRM8YyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gy
ZFEzyDJkUTPIMmRRM8gyZFHT5KJmjGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKKmyUXNGMuQRc0gy5BFzSDLkEXNIMuQRc0g
y5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRU2Ti5oxliGLmkGWIYuaQZYhi5pBliH3MmRRM56XIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYua
QZYhi5omFzVjLENey5BFzXhehixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGqaXNSMsQxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDPJiyCVq
fv5o1OTBNWoe2ylqHtspamrb59K2r6VtH0vbvtWxnaKmuH0pbftQ2vadtO2QtO2OtO2MtO2KtO2ItO2GtO2EtO2CtO2AtO1+tO18tO16tO14tBE1Pe54PO54PO54PO54PJYNRE2T5QNR
0+SOx2MpQdQ0WVIQNU2WFkRNkyUGUdNkqUHUNFlyEDVNlh5ETZMlCFFTJFHTYxlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC
1BRJ1PRYhhA1TZYhRE2TZQhR02QZcitDiJp+XoYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1BT5vgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmy
DCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqa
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
QtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2XIRxlC1PTnZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UI
UdNkGULUNFmGEDVNZogpQ4ia/rwMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoafJhyCNqfvdq1OSDZ9S8tyNq3tsRNbXtubTt
tbTtsbTtre7tiJri9lLa9lDa9k7adkjadkfadkbadkXadkTadkPadkLadkHadkDadj/adj7adj3adjzaiJoedzwedzwedzwedzweywaipsnygahpcsfjsZQgaposKYiaJksLoqbJEoOo
abLUIGqaLDmImiZLD6KmyRKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwh
aposQ4iaJssQoqbJMoSoabIMIWqaLEPeyhCipj8vQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDLnKEKKmPy9DiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSo
KZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwh
aposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixD
iJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7L
EKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSo
abIM+ShDiJr+vAwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImiYzxJQhRE1/XoYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFFTJFHTYxlC1DRZhhA1TZYhRE2TZQhR02QZ
QtQ0+TDkETW/fzVq8sEzat7bETXv7Yia2vZc2vZa2vZY2vZW93ZETXF7KW17KG17J207JG27I207I227Im07Im27IW07IW27IG07IG27H207H227Hm07Hm1ETY87Ho87Ho87Ho87Ho9l
A1HTZPlA1DS54/FYShA1TZYURE2TpQVR02SJQdQ0WWoQNU2WHERNk6UHUdNkCULUFEnU9FiGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNk
GULUNFmGEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2XIWxlC1PTnZQhR02QZQtQUSdT0WIYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFXGULU
9OdlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQUSdT0WIYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQUSdT0WIYQNU2WIURNk2UI
UdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0
WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1
TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUVMkUdNjGULUNFmGEDVNliFE
TZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIR9lCFHTn5chRE2RRE2PZQhR02QZQtQ0WYYQNU2WIURNkxliyhCipj8vQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKm
yTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhapp8GPKImj+8GjX54Bk17+2Imvd2RE1tey5tey1teyxte6t7O6KmuL2Utj2Utr2Tth2Stt2Rtp2Rtl2Rth2Rtt2Qtp2Qtl2Qth2Q
tt2Ptp2Ptl2Pth2PNqKmxx2Pxx2Pxx2Pxx2Px7KBqGmyfCBqmtzxeCwliJomSwqipsnSgqhpssQgaposNYiaJksOoqbJ0oOoabIEIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJom
yxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMeStDiJr+vAwhaookanos
Q4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTLkKkOImv68DCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJom
yxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKm
yTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSo
abIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhapos
Q4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMuSjDCFq6nOipscyhKhpsgwhaposQ4iaJssQoqbJDDFlCFHT
n5chRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUFEnU9FiGEDVNliFETZNlCFHTZBlC1DRZhhA1TT4MeUTNX7waNfngGTXv7Yia93ZETW17Lm17LW17LG17q3s7oqa4vZS2PZS2
vZO2HZK23ZG2nZG2XZG2HZG23ZC2nZC2XZC2HZC23Y+2nY+2XY+2HY82oqbHHY/HHY/HHY/HHY/HsoGoabJ8IGqa3PF4LCWImiZLCqKmydKCqGmyxCBqmiw1iJomSw6ipsnSg6hpsgQh
aookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixD
iJomyxCipskyhKhpsgwhaposQ97KEKKmPidqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMucoQoqY/L0OImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhp
sgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixD
iJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibL
EKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJ
MoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjp
sQz5LEOImv68DCFqmixDiJomyxCipskMMWUIUdOflyFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQUSdT0WIYQNU2WIURNk2UIUdNkGULUNFmGEDVNPgw5o+Z3P3kxav7vg0fU
/HH7Omr+uH0dNb396htvv47tN7H99v/b11HTv/cR337G9vvY/hDbH2P7U2x/ju0vsf01tr/F9vfY/hHbP2P7V2z/ju0/sS1q+lG//LLGtxqvGt9rLBsWNeOvlw+LmkH+rsZSYlEzPi8p
FjWDLC0WNYMsMRY1gyw1FjWDLDkWNYMsPRY1gyxBFjVNLmrGWIYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsappc1Iyx
DFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1DS5qBljGXKVIYua8XkZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZ
ZBlylSGLmvF5GbKoGWQZsqgZZBmyqGlyUTPGMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUdPkomaMZciiZpBlyKJmkGXIomaQ
ZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciipslFzRjLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQ
Rc0gy5BFTZOLmjGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaJhc1YyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMs
QxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1TS5qxliGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGqaXNSM
sQxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQ0uagZYxmyqBlkGfJZhixqxudlyKJmkGXIomaQGWLKkEXN+LwMWdQMsgxZ1Ayy
DFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQ0uagZYxmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGeTDkEfU/OmrUZMPnlHz3o6oeW9H1NS259K219K2x9K2t7q3I2qK20tp20Np2ztp2yFp2x1p
2xlp2xVp2xFp2w1p2wlp2wVp2wFp2/1o2/lo2/Vo2/FoI2p63PF43PF43PF43PF4LBuImibLB6KmyR2Px1KCqGmypCBqmiwtiJomSwyipslSg6hpsuQgaposPYiaJksQoqZIoqbHMoSo
abIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhapos
Q4iaJssQoqbJMoSoKZKo6bEMIWqaLEOuMoSo6c/LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ64yhKjpz8sQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFq
mixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOI
mibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJ
MoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhp
sgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFq
mixDPssQoqY/L0OImiYzxJQhRE1/XoYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFFTJFHTYxlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0+TDkETW/eTVq8sEzat7bETXv7Yia2vZc
2vZa2vZY2vZW93ZETXF7KW17KG17J207JG27I207I227Im07Im27IW07IW27IG07IG27H207H227Hm07Hm1ETY87Ho87Ho87Ho87Ho9lA1HTZPlA1DS54/FYShA1TZYURE2TpQVR02SJ
QdQ0WWoQNU2WHF/Kji+lB1HTv1mCEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1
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
mixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOI
mibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZI
oqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhp
sgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFq
mixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomH4Y8oua3r0ZNPnhGzXs7oua9HVFT255L215L2x5L297q3o6oKW4v
pW0PpW3vpG2HpG13pG1npG1XpG1HpG03pG0npG0XpG0HpG33o23no23Xo23Ho42o6XHH43HH43HH43HH47FsIGqaLB+ImiZ3PB5LCaKmyZKCqGmytCBqmiwxiJomSw2ipsmSg6hpsvQg
aposQYiaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixD
iJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDLnKEKKmPy9DiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMeS9DiJr+
vAwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixD
iJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibL
EKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJ
MoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwh
aookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyYchj6j53atRkw+e
UfPejqh5b0fU1Lbn0rbX0rbH0ra3urcjaorbS2nbQ2nbO2nbIWnbHWnbGWnbFWnbEWnbDWnbCWnbBWnbAWnb/Wjb+Wjb9Wjb8Wgjanrc8Xjc8Xjc8Xjc8XgsG4iaJssHoqbJHY/HUoKo
abKkIGqaLC2ImiZLDKKmyVKDqGmy5CBqmiw9iJomSxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwh
aposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLkKsMIWr68zKEqGmyDCFqmixD
iJomyxCipskyhKgpkqjpsQwhaposQ4iaJsuQ9zKEqOnPyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwh
aposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixD
iJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKm
yTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSo
abIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwh
aposQ4iaJssQoqbJMoSoafJhyCNqfv9q1OSDZ9S8tyNq3tsRNbXtubTttbTtsbTtre7tiJri9lLa9lDa9k7adkjadkfadkbadkXadkTadkPadkLadkHadkDadj/adj7adj3adjzaiJoe
dzwedzwedzwedzweywaipsnygahpcsfjsZQgaposKYiaJksLoqbJEoOoabLUIGqaLDmImiZLD6KmyRKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIM
IWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhapos
Q4iaJssQoqbJMoSoabIMucoQoqY/L0OImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgx5L0OImv68DCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo
6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhapos
Q4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJom
yxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKm
xzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIM
IWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhapp8GPKImj+8GjX54Bk17+2Imvd2RE1tey5tey1teyxte6t7O6KmuL2Utj2Utr2Tth2Stt2Rtp2Rtl2Rth2R
tt2Qtp2Qtl2Qth2Qtt2Ptp2Ptl2Pth2PNqKmxx2Pxx2Pxx2Pxx2Px7KBqGmyfCBqmtzxeCwliJomSwqipsnSgqhpssQgaposNYiaJksOoqbJ0oOoabIEIWqKJGp6LEOImibLEKKmyTKE
qGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqa
LEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJsuQqwwhavrzMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomy5D3MoSo6c/LEKKmyTKE
qGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIM
IWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4ia
JssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCi
pskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKE
qGmyDCFqmixDiJomyxCipskyhKhpsgwhav6XMjNJlqTKotiWIKkqYJiQ8en7nv0vpI4wT+z7kyYxPSaPMHumO5LJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCi
pskyhKhp8jDkiJqfPhs1+eCMmtd2i5rXdoua2vZc2vZa2vZY2vZW13aLmuL2Utr2UNr2Ttp2SNp2R9p2Rtp2Rdp2RNp2Q9p2Qtp2Qdp2QNp2P9p2Ptp2Pdp2PNqImh53PB53PB53PB53
PB7LBqKmyfKBqGlyx+OxlCBqmiwpiJomSwuipskSg6hpstQgaposOYiaJksPoqbJEoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQ
oqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipsky
hKhpsgwhaposQ4iaJsuQd2UIUdOflyFETZNlCFFTJFHTYxlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYY8yhCipj8vQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFq
mixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibL
EKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJ
MoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhp
sgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixD
iJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoafIw5B41P/7gyaj5zwdH1Hy/vY6a77fXUdPbyxtvX8T2ZWxf/bu9jpr+vW/i229j+y6272P7IbYfY/sptp9j+yW2X2P7Lbbf
Y/sjtj9j+yu2v2Nb1PSjvv2sxs9rfFfjo8ayYVEz/r18WNQM8usaS4lFzfi8pFjUDLK0WNQMssRY1Ayy1FjUDLLkWNQMsvRY1AyyBFnUNLmoGWMZsqgZZBmyqBlkGbKoGWQZsqgZZBmy
qBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqhpclEzxjJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFHT
5KJmjGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZci7MmRRMz4vQxY1TS5qxliGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGPMqQ
Rc34vAxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUNLmoGWMZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqhpclEzxjJkUTPI
MmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFHT5KJmjGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXI
omaQZciiZpBlyKJmkGXIoqbJRc0Yy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRU2Ti5oxliGLmkGWIYuaQZYhi5pBliGLmkGW
IYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmiYXNWMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMW
NU0uasZYhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqmlzUjLEMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AzyMOSImh8+
GzX54Iya13aLmtd2i5ra9lza9lra9lja9lbXdoua4vZS2vZQ2vZO2nZI2nZH2nZG2nZF2nZE2nZD2nZC2nZB2nZA2nY/2nY+2nY92nY82oiaHnc8Hnc8Hnc8Hnc8HssGoqbJ8oGoaXLH
47GUIGqaLCmImiZLC6KmyRKDqGmy1CBqmiw5iJomSw+ipskShKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaook
anosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJom
yxCipskyhKhpsgx5V4YQNfU5UdNjGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZcijDCFq+vMyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKE
qGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEM
IWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4ia
JssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCi
pskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKE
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
IGqaLDmImiZLD6KmyRKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhapos
Q4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoe
yxCipsky5FGGEDX9eRlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2XIowwhavrzMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhapos
Q4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJom
yxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKm
yTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIM
IWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhapo8
DDmi5n+fjZp8cEbNa7tFzWu7RU1tey5tey1teyxte6tru0VNcXspbXsobXsnbTskbbsjbTsjbbsibTsibbshbTshbbsgbTsgbbsfbTsfbbsebTsebURNjzsejzsejzsejzsej2UDUdNk
+UDUNLnj8VhKEDVNlhRETZOlBVHTZIlB1DRZahA1TZYcRE2TpQdR02QJQtQUSdT0WIYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0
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
MoSo6c/LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ17KEKKmPy9DiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmx
DCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOI
mibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQ
oqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipsky
hKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoafIw5IianzwbNfngjJrXdoua13aLmtr2
XNr2Wtr2WNr2Vtd2i5ri9lLa9lDa9k7adkjadkfadkbadkXadkTadkPadkLadkHadkDadj/adj7adj3adjzaiJoedzwedzwedzwedzweywaipsnygahpcsfjsZQgaposKYiaJksLoqbJ
EoOoabLUIGqaLDmImiZLD6KmyRKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhp
sgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixD
iJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMuRRhhA1/XkZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVFEjU9liFETZNlyEsZQtT052UIUdNkGULUNFmGEDVNliFETZNlCFHT
ZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQUSdT0WIYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQUSdT0WIYQNU2WIURNk2UIUdNkGULU
NFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNUUS
NT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2T
ZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUVMkUdNjGULUNFmGEDVNliFETZNlCFHT
ZBlC1DR5GHJEzU+fjZp8cEbNa7tFzWu7RU1tey5tey1teyxte6tru0VNcXspbXsobXsnbTskbbsjbTsjbbsibTsibbshbTshbbsgbTsgbbsfbTsfbbsebTsebURNjzsejzsejzsejzse
j2UDUdNk+UDUNLnj8VhKEDVNlhRETZOlBVHTZIlB1DRZahA1TZYcRE2TpQdR02QJQtQUSdT0WIYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR
02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC
1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhjzKEKKmPy9DiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSo
abIMeSlDiJr+vAwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKE
qGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIM
IWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhapos
Q4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCi
pskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaPAy5R81PPngyav7zwRE132+vo+b77XXU9PbyxtsXsX0Z21f/bq+jpn/vm/j229i+i+372H6I7cfYfort59h+ie3X2H6L7ffY
/ojtz9j+iu3v2BY1/ahvP6vx8xrf1fiosWxY1Ix/Lx8WNYP8usZSYlEzPi8pFjWDLC0WNYMsMRY1gyw1FjWDLDkWNYMsPRY1gyxBFjVNLmrGWIYsagZZhixqBlmGLGoGWYYsagZZhixq
BlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsappc1IyxDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1DS5
qBljGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoaXJRM8YyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEz
yDLkUYYsasbnZciiZpBlyKJmkGXIomaQZciipslFzRjLkEXNIMuQRc0gy5BFzSDLkJcyZFEzPi9DFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNU0uasZYhixqBlmG
LGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsappc1IyxDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnU
DLIMWdQMsgxZ1AyyDFnUNLmoGWMZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoaXJRM8YyZFEzyDJkUTPIMmRRM8gyZFEzyDJk
UTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFHT5KJmjGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKKm
yUXNGMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRU2Ti5oxliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQR6GHFHzw2ej
Jh+cUfPablHz2m5RU9ueS9teS9seS9ve6tpuUVPcXkrbHkrb3knbDknb7kjbzkjbrkjbjkjbbkjbTkjbLkjbDkjb7kfbzkfbrkfbjkcbUdPjjsfjjsfjjsfjjsdj2UDUNFk+EDVN7ng8
lhJETZMlBVHTZGlB1DRZYhA1TZYaRE2TJQdR02TpQdQ0WYIQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURN
j2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZ
QtQ0WYYQNU2WIURNk2UIUVMkUdNjGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZ8ihDiJr+vAwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTLk
pQwhavrzMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCi
pskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmy
DCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqa
LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4ia
JssQoqbJMoSoabIMIWqaLEOImiYPQ46o+ebZqMkHZ9S8tlvUvLZb1NS259K219K2x9K2t7q2W9QUt5fStofStnfStkPStjvStjPStivStiPSthvSthPStgvStgPStvvRtvPRtuvRtuPR
RtT0uOPxuOPxuOPxuOPxWDYQNU2WD0RNkzsej6UEUdNkSUHUNFlaEDVNlhhETZOlBlHTZMlB1DRZerwtP96WIERN/SZR02MZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNl
CFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQUSdT0WIYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQUSdT0WIYQNU2WIURNk2UIUdNk
GULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZcijDCFq+vMyhKhp
sgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLkJcyhKjpz8sQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJ
MoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhp
sgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixD
iJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibL
EKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoafIw5IiaHz0bNfngjJrXdoua13aLmtr2XNr2Wtr2WNr2Vtd2i5ri9lLa9lDa9k7adkjadkfadkba
dkXadkTadkPadkLadkHadkDadj/adj7adj3adjzaiJoedzwedzwedzwedzweywaipsnygahpcsfjsZQgaposKYiaJksLoqbJEoOoabLUIGqaLDmImiZLj7flB1HTn5chRE2Rn5UhRE2T
ZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2RRE2PZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC
1DRZhhA1TZYhRE2RRE2PZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhRUyRR02MZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmG
EDVNliFETZNlCFHTZBlC1DRZhhA1TZYhjzKEqOnPyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLENeyhCipj8vQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKm
yTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIM
IWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhapos
Q4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhp8v+Um0muZMcVxbZky2qHbpTfliX3lpv9L8SHwpNREeQkpwd8v4AA7yBBVBlC1DRZhhA1
TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUVMkUdNjGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUFEnU9FiGEDVNliFE
TZNlCFHTZBlC1DRZhhA1TV6GXFHz83ejJh/cUfPZjqj5bEfU1Lbn0rbX0rbH0ra3erYjaorbS2nbQ2nbO2nbIWnbHWnbGWnbFWnbEWnbDWnbCWnbBWnbAWnb/Wjb+Wjb9Wjb8Wgjanrc
8Xjc8Xjc8Xjc8XgsG4iaJssHoqbJHY/HUoKoabKkIGqaLC2ImiZLDKKmyVKDqGmy5CBqmiw9iJomSxD+p6ZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipsky
hKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmy
DCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIM+bYMIWrq
c6KmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJsuQVxlC1PTnZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2T
ZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUVMkUdNjGULUNFmGEDVNliFETZNlCFHT
ZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUVMkUdNjGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUFEnU
9FiGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUFEnU9FiGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2W
IURNk2UIUdNkGULUNFmGEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TlyFX1Pzi3ajJB3fUfLYjaj7bETW17bm07bW07bG07a2e7Yia4vZS2vZQ2vZO2nZI2nZH2nZG2nZF2nZE
2nZD2nZC2nZB2nZA2nY/2nY+2nY92nY82oiaHnc8Hnc8Hnc8Hnc8HssGoqbJ8oGoaXLH47GUIGqaLCmImiZLC6KmyRKDqGmy1CBqmiw5iJomSw+ipskShKgpkqjpsQwhaposQ4iaJssQ
oqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhp
sgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFq
mixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHsuQVxlC1PTnZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliGvMoSo6c/LEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipsky
hKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFq
mixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOI
mibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQ
oqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqavAy5ouaX70ZNPrij5rMdUfPZjqipbc+lba+lbY+lbW/1
bEfUFLeX0raH0rZ30rZD0rY70rYz0rYr0rYj0rYb0rYT0rYL0rYD0rb70bbz0bbr0bbj0UbU9Ljj8bjj8bjj8bjj8Vg2EDVNlg9ETZM7Ho+lBFHTZElB1DRZWhA1TZYYRE2TpQZR02TJ
QdQ0WXoQNU2WIERNkURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUVMkUdNjGULUNFmGEDVNliFETZNlCFHTZBlC1DRZ
hhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUVMkUdNjGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUFEnU9FiGEDVN
liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUFEnU9FiGEDVNliGvMoSo6c/LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ15l
CFHTn5chRE2TZQhRUyRR02MZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhRUyRR02MZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVN
liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQUSdT0WIYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQUSdT0WIYQNU2WIURN
k2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZ
QtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHT5GXIFTW/
ejdq8sEdNZ/tiJrPdkRNbXsubXstbXssbXurZzuipri9lLY9lLa9k7YdkrbdkbadkbZdkbYdkbbdkLadkLZdkLYdkLbdj7adj7Zdj7Ydjzaipscdj8cdj8cdj8cdj8eygahpsnwgaprc
8XgsJYiaJksKoqbJ0oKoabLEIGqaLDWImiZLDqKmydKDqGmyBCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoi
iZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKm
yTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ15lCFHTn5chRE2T
ZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGvMoQoqY/L0OImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7L
EKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSo
abIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwh
aposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixD
iJomyxCipskyhKhpsgwhaposQ4iaJi9Drqj59btRkw/uqPlsR9R8tiNqattzadtradtjadtbPdsRNcXtpbTtobTtnbTtkLTtjrTtjLTtirTtiLTthrTthLTtgrTtgLTtfrTtfLTterTt
eLQRNT3ueDzueDzueDzueDyWDURNk+UDUdPkjsdjKUHUNFlSEDVNlhZETZMlBlHTZKlB1DRZchA1TZYeRE2TJQhRUyRR02MZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNl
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
liGLmkGWIYuaJhc1YyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1TS5qxliGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhrzK
kEXN+LwMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUNLmoGWMZsqgZZBnyUYYsasbnZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciipslFzRjL
kEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEVNk4uaMZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGL
mkGWIYuaQZYhi5pBliGLmkGWIYuaJhc1YyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjVNLmrGWIYsagZZhixqBlmG
LGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGqaXNSMsQxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnU
DLIMWdQMsgxZ1DS5qBljGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZ5GXIFTV/+W7U5IM7aj7bETWf7Yia2vZc2vZa2vZY2vZWz3ZETXF7KW17KG17J207JG27I207I227Im07Im27IW07
IW27IG07IG27H207H227Hm07Hm1ETY87Ho87Ho87Ho87Ho9lA1HTZPlA1DS54/FYShA1TZYURE2TpQVR02SJQdQ0WWoQNU2WHERNk6UHUdNkCULUFEnU9FiGEDVNliFETZNlCFHTZBlC
1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVF
EjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURN
k2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYa8yhCipj8vQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGkyf9mWIURNf16G
EDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURN
kURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR
02QZQtQ0WYYQNU2WIURNk2UIUVMkUdNjGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUVMkUdNjGULUNFmGEDVNliFETZNlCFHTZBlC
1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUFEnU9FiGEDVNliFETZNlCFHTZBlC1DRZhhA1TV6GXFHzs3ejJh/cUfPZjqj5bEfU1Lbn0rbX0rbH0ra3erYjaorb
S2nbQ2nbO2nbIWnbHWnbGWnbFWnbEWnbDWnbCWnbBWnbAWnb/Wjb+Wjb9Wjb8Wgjanrc8Xjc8Xjc8Xjc8XgsG4iaJssHoqbJHY/HUoKoabKkIGqaLC2ImiZLDKKmyVKDqGmy5CBqmiw9
iJomSxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibL
EKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJ
MoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDHmVIURNf16GEDVNliFETZNlCFHT
ZBlC1BRJ1PRYhhA1TZYhRE2T+cu2DCFq+vMyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJ
MoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhp
sgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixD
iJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoafIy5Iqav3o3avLB
HTWf7Yiaz3ZETW17Lm17LW17LG17q2c7oqa4vZS2PZS2vZO2HZK23ZG2nZG2XZG2HZG23ZC2nZC2XZC2HZC23Y+2nY+2XY+2HY82oqbHHY/HHY/HHY/HHY/HsoGoabJ8IGqa3PF4LCWI
miZLCqKmydKCqGmyxCBqmiw1iJomSw6ipsnSg6hpsgQhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQ
oqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhp
sgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFq
mixDiJomyxCipsky5FWGEDX9eRlC1DRZhhA1TZYhRE2RRE2PZQhR02QZQtQ0mb9syxCipj8vQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipsky
hKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFq
mixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOI
mibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQ
oqbJMoSoabIMIWqaLEOImiYvQ66o+fm7UZMP7qj5bEfUfLYjamrbc2nba2nbY2nbWz3bETXF7aW07aG07Z207ZC07Y607Yy07Yq07Yi07Ya07YS07YK07YC07X607Xy07Xq07Xi0ETU9
7ng87ng87ng87ng8lg1ETZPlA1HT5I7HYylB1DRZUhA1TZYWRE2TJQZR02SpQdQ0WXIQNU2WHkRNkyUIUVMkUdNjGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZ
QtQ0WYYQNU2WIURNk2UIUdNkGULUFEnU9FiGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUFEnU9FiGEDVNliFETZNlCFHTZBlC1DRZ
hhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVFEjU9
liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2XIqwwhavrzMoSoabIMIWqKJGp6LEOImibLEKKmyfxlW4YQNf15GULUNFmGEDVNliFETZNlCFHTZBlC1DRZ
hhA1TZYhRE2TZQhR02QZQtQUSdT0WIYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVN
liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURN
j2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZ
QtQ0WYYQNU2WIURNk2UIUVMkUdNjGULUNFmGEDVNliFETZNlCFHTZBlC1DR5GXJFzS/ejZp8cEfNZzui5rMdUVPbnkvbXkvbHkvb3urZjqgpbi+lbQ+lbe+kbYekbXekbWekbVekbUek
bTekbSekbRekbQekbfejbeejbdejbcejjajpccfjccfjccfjccfjsWwgaposH4iaJnc8HksJoqbJkoKoabK0IGqaLDGImiZLDaKmyZKDqGmy9CBqmixBiJoiiZoeyxCipskyhKhpsgwh
aposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJom
yxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKm
yTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomy5BXGULU9OdlCFFTJFHTYxlC1DRZhhA1TeYv2zKE
qOnPyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKm
yTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSo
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
xx2Pxx2Pxx2Pxx2Px7KBqGmyfCBqmtzxeCwliJomSwqipsnSgqhpssQgaposNYiaJksOoqbJ0oOoabIEIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhapos
Q4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJom
yxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKm
xzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIM
IWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhapos
Q4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoe
yxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKE
qGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoafLNkLeo+avvRk0+eI+az+0laj63l6ipbc+lba+lbY+lbW/13F6ipri9lLY9lLa9k7YdkrbdkbadkbZdkbYd
kbbdkLadkLZdkLYdkLbdj7adj7Zdj7Ydjzaipscdj8cdj8cdj8cdj8eygahpsnwgaprc8XgsJYiaJksKoqbJ0oKoabLEIGqaLDWImiZLDqKmydKDqGmyBCFqiiRqeixDiJomyxCipsky
hKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFq
mixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOI
mibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQ
oqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhp
sgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFq
mixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOI
mibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGnyzZC3qPnTd6MmH7xHzef2EjWf20vU1Lbn0rbX0rbH0ra3
em4vUVPcXkrbHkrb3knbDknb7kjbzkjbrkjbjkjbbkjbTkjbLkjbDkjb7kfbzkfbrkfbjkcbUdPjjsfjjsfjjsfjjsdj2UDUNFk+EDVN7ng8lhJETZMlBVHTZGlB1DRZYhA1TZYaRE2T
JQdR02TpQdQ0WYIQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHT
ZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUVMkUdNjGULU
NFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUVMkUdNjGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2W
IURNk2UIUdNkGULUFEnU9FiGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUFEnU9FiGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2T
ZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVFEjU9liFETZNlCFHT
ZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmG
EDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFFTJFHTYxlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0+WbIW9T8
j+9GTT54j5rP7SVqPreXqKltz6Vtr6Vtj6Vtb/XcXqKmuL2Utj2Utr2Tth2Stt2Rtp2Rtl2Rth2Rtt2Qtp2Qtl2Qth2Qtt2Ptp2Ptl2Pth2PNqKmxx2Pxx2Pxx2Pxx2Px7KBqGmyfCBq
mtzxeCwliJomSwqipsnSgqhpssQgaposNYiaJksOoqbJ0oOoabIEIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOI
miKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQ
oqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipsky
hKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmx
DCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOI
mibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQ
oqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscy
hKhpsgwhaposQ4iaJssQoqbJMoSoafLNkLeo+Z/fjZp88B41n9tL1HxuL1FT255L215L2x5L297qub1ETXF7KW17KG17J207JG27I207I227Im07Im27IW07IW27IG07IG27H207H227
Hm07Hm1ETY87Ho87Ho87Ho87Ho9lA1HTZPlA1DS54/FYShA1TZYURE2TpQVR02SJQdQ0WWoQNU2WHERNk6UHUdNkCULUFEnU9FiGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR
02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVFEjU9liFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVFEjU9liFETZNlCFHTZBlC
1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVN
liFETZFETY9lCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFFTJFHTYxlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURN
k2UIUdNkGULUNFmGEDVNliFETZNlCFFTJFHTYxlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1BRJ1PRYhhA1TZYhRE2TZQhR
02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1BRJ1PRYhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZ
hhA1RRI1PZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1RRI1PZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVN
liFETZNlCFHTZBlC1DRZhhA1TZYhRE2RRE2PZQhR02QZQtQ0WYYQNU2WIURNk2UIUdPkmyFvUfO/vhs1+eA9aj63l6j53F6iprY9l7a9lrY9lra91XN7iZri9lLa9lDa9k7adkjadkfa
dkbadkXadkTadkPadkLadkHadkDadj/adj7adj3adjzaiJoedzwedzwedzwedzweywaipsnygahpcsfjsZQgaposKYiaJksLoqbJEoOoabLUIGqaLDmImiZLD6KmyRKEqCmSqOmxDCFq
mixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibL
EKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJ
MoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhp
sgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixD
iJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibL
EKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJ
MoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTdD3qLmf383avLBe9R8bi9R87m9RE1tey5t
ey1teyxte6vn9hI1xe2ltO2htO2dtO2QtO2OtO2MtO2KtO2ItO2GtO2EtO2CtO2AtO1+tO18tO16tO14tBE1Pe54PO54PO54PO54PJYNRE2T5QNR0+SOx2MpQdQ0WVIQNU2WFkRNkyUG
UdNkqUHUNFlyEDVNlh5ETZMlCFFTJFHTYxlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1BRJ1PRYhhA1TZYhRE2TZQhR02QZ
QtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1BRJ1PRYhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1
RRI1PZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1RRI1PZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFE
TZNlCFHTZBlC1DRZhhA1TZYhRE2RRE2PZQhR02QZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2RRE2PZQhR02QZQtQ0WYYQNU2WIURNk2UI
UdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhRUyRR02MZQtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhRUyRR02MZ
QtQ0WYYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQUSdT0WIYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1
TZYhRE2TZQhR02QZQtQUSdT0WIYQNU2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFE
TZNvhrxFzf/5btTkg/eo+dxeouZze4ma2vZc2vZa2vZY2vZWz+0laorbS2nbQ2nbO2nbIWnbHWnbGWnbFWnbEWnbDWnbCWnbBWnbAWnb/Wjb+Wjb9Wjb8Wgjanrc8Xjc8Xjc8Xjc8Xgs
G4iaJssHoqbJHY/HUoKoabKkIGqaLC2ImiZLDKKmyVKDqGmy5CBqmiw9iJomSxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJom
yxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKm
yTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSo
abIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhapos
Q4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJom
yxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKm
yTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIM
IWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJom3wx5i5q//m7U5IP3qPncXqLmc3uJmtr2XNr2Wtr2WNr2Vs/tJWqK20tp20Np2ztp2yFp2x1p2xlp2xVp2xFp2w1p2wlp2wVp2wFp
2/1o2/lo2/Vo2/FoI2p63PF43PF43PF43PF4LBuImibLB6KmyR2Px1KCqGmypCBqmiwtiJomSwyipslSg6hpsuQgaposPYiaJksQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmy
DCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqa
LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQ
oqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipsky
hKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmy
DCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOI
mibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQ
oqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJt8MeY2av/zFN6Pm/33wFjX/uf08av5z+3nU9Hb5yds1ts/Ybv/afh41/fMe8e1X
bD9i+01sv43td7H9PrY/xPbH2P4U259j+0tsf43tb7H9PbZ/xLao6Uf9ONR4rPFU47nGsmFRM357+bCoGeS9xlJiUTM+LykWNYMsLRY1gywxFjWDLDUWNYMsORY1gyw9FjWDLEEWNU0u
asZYhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqmlzUjLEMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQM
sgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUNLmoGWMZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqhpclEzxjJkUTPIMmRR
M8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFHT5KJmjGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQ
ZciiZpBlyKJmkGXIoqbJRc0Yy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRU2Ti5oxliGLmkGWIYuaQZYhi5pBliGLmkGWIYua
QZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmiYXNWMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNU0u
asZYhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqmlzUjLEMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQM
sgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUNLmoGWMZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqhpclEzxjJkUTPIMmRR
M8gyZFEzyDJkUTPIMmRRM8g3Q96i5i+/GzX54D1qPreXqPncXqKmtj2Xtr2Wtj2Wtr3Vc3uJmuL2Utr2UNr2Ttp2SNp2R9p2Rtp2Rdp2RNp2Q9p2Qtp2Qdp2QNp2P9p2Ptp2Pdp2PNqI
mh53PB53PB53PB53PB7LBqKmyfKBqGlyx+OxlCBqmiwpiJomSwuipskSg6hpstQgaposOYiaJksPoqbJEoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhp
sgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFq
mixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJ
mh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJ
MoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhp
sgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRq
eixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibL
EKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJN0Peouavvhs1+eA9aj63l6j53F6iprY9l7a9lrY9lra91XN7iZri9lLa9lDa9k7adkjadkfadkbadkXa
dkTadkPadkLadkHadkDadj/adj7adj3adjzaiJoedzwedzwedzwedzweywaipsnygahpcsfjsZQgaposKYiaJksLoqbJEoOoabLUIGqaLDmImiZLD6KmyRKEqCmSqOmxDCFqmixDiJom
yxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKE
qGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIM
IWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhapos
Q4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCi
pskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKE
qGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIM
IWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTdD3qLmT9+NmnzwHjWf20vUfG4vUVPbnkvbXkvbHkvb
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
sQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixD
iJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibL
EKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbH
MoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwh
aposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixD
iJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibL
EKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipsnHkCdq/vDTqMkHb9Q82xU1z3ZFTW17
Lm17LW17LG17q7NdUVPcXkrbHkrb3knbDknb7kjbzkjbrkjbjkjbbkjbTkjbLkjbDkjb7kfbzkfbrkfbjkcbUdPjjsfjjsfjjsfjjsdj2UDUNFk+EDVN7ng8lhJETZMlBVHTZGlB1DRZ
YhA1TZYaRE2TJQdR02TpQdQ0WYIQNUUSNT2WIURNk2UIUdNkGULUNFmGEDVNliFETZNlCFHTZBlC1DRZhhA1TZYhRE2TZQhR02QZQtQ0WYYQNU2WIURNkURNj2UIUdNkGULUNFmGEDVN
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
pskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmy
DCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqa
LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4ia
JssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImiYfQ+6o+YPvfRg1//fBEzW/3b4bNb/dvhs1
vf3iC2+/jO1Xsf36/9t3o6Z/77fx7e9i+31sf4jtj7H9KbY/x/aX2P4a299i+3ts/4jtn7H9K7Z/x/af2BY1/ag//kmNP63xZzX+vMayYVEz/r18WNQM8jc1lhKLmvF5SbGoGWRpsagZ
ZImxqBlkqbGoGWTJsagZZOmxqBlkCbKoaXJRM8YyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFHT5KJmjGXIomaQZcii
ZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKKmyUXNGMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0g
y5BFzSDLkEXNIMuQRU2Ti5oxliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQZYhi5omFzVjLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1
gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNYMsQxY1gyxDFjWDLEMWNU0uasZYhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsagZZhixqBlmGLGoGWYYsappc
1IyxDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUDLIMWdQMsgxZ1AyyDFnUNLmoGWMZsqgZZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoGWQZsqgZ
ZBmyqBlkGbKoGWQZsqgZZBmyqBlkGbKoaXJRM8YyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFEzyDJkUTPIMmRRM8gyZFHT5KJmjGXIomaQZcii
ZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKJmkGXIomaQZciiZpBlyKKmyUXNGMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0gy5BFzSDLkEXNIMuQRc0g
y5BFzSDLkEXNIMuQRU2Ti5oxliGLmkGWIYuaQZYhi5pBliGLmkGWIYuaQT6GPFHz+59GTT54o+bZrqh5titqattzadtradtjadtbne2KmuL2Utr2UNr2Ttp2SNp2R9p2Rtp2Rdp2RNp2
Q9p2Qtp2Qdp2QNp2P9p2Ptp2Pdp2PNqImh53PB53PB53PB53PB7LBqKmyfKBqGlyx+OxlCBqmiwpiJomSwuipskSg6hpstQgaposOYiaJksPoqbJEoSoKZKo6bEMIWqaLEOImibLEKKm
yTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIM
IWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhapos
Q4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJom
yxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKE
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
IGqaLC2ImiZLDKKmyVKDqGmy5CBqmiw9iJomSxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhapos
Q4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKgpkqjpsQwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCi
pskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKE
qGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIM
IWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4ia
JssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCi
pskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKE
qGmyDCFqmixDiJomH0OeqPnNp1GTD96oebYrap7tipra9lza9lra9lja9lZnu6KmuL2Utj2Utr2Tth2Stt2Rtp2Rtl2Rth2Rtt2Qtp2Qtl2Qth2Qtt2Ptp2Ptl2Pth2PNqKmxx2Pxx2P
xx2Pxx2Px7KBqGmyfCBqmtzxeCwliJomSwqipsnSgqhpssQgaposNYiaJksOoqbJ0oOoabIEIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQ
oqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipsky
hKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEP+y9zZ9lZ5oGfwryArioKKwnsg3hAJY5zihIQmMX35UnmDIdYa2zWHNvvve485Bp8zs21oV9t+C1fmOcYPcwekSXaJmibLEKKmSKKm
xzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIM
IWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqCmSqOmxDCFqmixDiJomyxCipskyhKhpsgwhapos
Q4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqiiRqeixDiJom
yxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKE
qGmyDCFqmixDiJoiiZoeyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipkiipscyhKhpsgwhaposQ4iaJssQoqbJMoSoaXLN
kLWo+eXHRk0eWI+ay20lai63laipbV6Xtnlb2uZlaZt3tdxWoqa4eVPa5kVpm/ekbQ5J29yRtjkjbXNF2uaItM0NaZsT0jYXpG0OSNvcj7Y5H21zPdrmeLQRNT3O8Xic4/E4x+Nxjsdj
2UDUNFk+EDVNzvF4LCWImiZLCqKmydKCqGmyxCBqmiw1iJomSw6ipsnSg6hpsgQhaookanosQ4iaJssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhp
sgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaIomaHssQoqbJMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFq
mixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqZIoqbHMoSoabIMIWqaLEOI
mibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJ
MoSoKZKo6bEMIWqaLEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhp
sgwhaposQ4iaJssQoqbJMoSoabIMIWqKJGp6LEOImibLEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFq
mixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImiKJmh7LEKKmyTKEqGmyDCFqmixDiJomyxCipskyhKhpsgwhaposQ4iaJssQoqbJMoSoabIMIWqaLEOImibL
EKKmSKKmxzKEqGmyDCFqmixDiJomyxCipskyhKhpcs2Q1ah5+8ZHRs3zB9ai5sV2OWpebJejpred296+ie3vY3vyfrscNf1538az38X2NLbvY/shtmex/UNsP8b2U2w/x7YX2/PY/jG2
f4rtn2P7l9gmavqlPtyq8VGN2zU+rrFsmKgZX718mKgZ5G6NpcREzXi8pJioGWRpMVEzyBJjomaQpcZEzSBLjomaQZYeEzWDLEEmapqcqBljGTJRM8gyZKJmkGXIRM0gy5CJmkGWIRM1
gyxDJmoGWYZM1AyyDJmoGWQZMlEzyDJkomaQZchEzSDLkImaQZYhEzVNTtSMsQyZqBlkGTJRM8gyZKJmkGXIRM0gy5CJmkGWIRM1gyxDJmoGWYZM1AyyDJmoGWQZMlEzyDJkomaQZchE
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
x4t/0+uzk6vL68vTmwfhN2/cfuby8g83DjeOT9rfVF4/69fMdjauFu/O4gKuftXWX/tIs932d22tftn2X/xle+0vi+W6+vzt2cuj6f95PPvqcHv30e5n32zNms92Dg43P/vq8GD7s82t
g62Dw52tg/29nf87/fLhy7OwwvGqJleL06PpV7PPf9je2ZxufPlw2UH/42zx+3Xy95P/urx8/cvJcVys/dDF7X/9e+zA89vB2LS/XV7+M/7wPHyYzfDveXN8sZj88cubsPRH093p5Oby
zdPF6c03i/PwQ19tH04nxyc3Z+8WP4V5R9PfLm9uLl/HCcv74iYMnV5d/tfiYvnBFueLMDd85PhL88m3v+T2tz7ZC/+e6/9cXlf8+3BNG+1FpX9PF/h4eRf9dDV5uTg9fnt+8/Pl708W
Z/94FT7xLPyqZRN+/vKPR4vrk3BXhOt6sLX8rSeX5+FXhP8/eX0Wb+/Q1cfvl3/9/ezlzavwd/sPdvc3t2dh+uTk7XW4tP+JfxA/VPuDoRmWPxj+Sj8Y6vKBHwgLvvyB8Ff6ga0HO1u7
+wd/9q/awU+Gv+Int/Ye7M82D7f3P/wZwz9d/ivDX+kHD1gXt4cfDH+VVWUfPxj+KvuoYU9dftTwV9lHDUVf/mD4q+yjzsIdcbv04W9kH3bWdk34G9nHnVHfzJI++GDHbdx27PJmeHR8
c/zlw6vL3ydhZwz/7utwU4U/Z2afx98WW387tDl1YXs7dN4NO+E+P4m/5qv4e8JeEH5D+AXXYfjdl1ubDzfehbvuBHO+bufEWyD+1DfFyKNipClGHhcj3xYjT4qReTHyXTHyfTHytBj5
IR3ZCFVsSxlqVpZy60GYf3tDf7iUYaegWsZfFGoZ7tRVLWdrtWzntLUsRh4VI00x8rgY+bYYeVKMzIuR74qR74uRp8XID+lIVsvQR1ktu3diKlicHf6M2V7urbGxvi5GvilGHhUjTTHy
uBj5thh5UozMi5HvipHvi5GnxcgP6UhWntAagvLE2Xl5ipFvipFHxUhTjDwuRr4tRp4UI/Ni5Lti5Pti5Gkx8kM6kpUnUkC6qX24e+LsZXmS221r7XbrmrOdz/mmY87sIJ/zqOv37ORz
mq45u/mcx11z9vI533bN2c/nPOmas/aZ511zDvPf813HnO217f/7rjlr29rTrjlra/FD15zVWmSNENBD0AhxdmiEw9U2ghHsxDdXYSt/Hf/M/PLhaWyW46ur4z+mtxz99d70y/njT5v3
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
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
        $tlNamePart = " - " + (Get-TlFileLabel $TLs)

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
# Transmittal list for a file name: up to 5 are spelled out (TL12_TL17_TL27); more become first-last (TL202-594) so the name stays short.
function Get-TlFileLabel ($TLs) {
    $a = @($TLs)
    if ($a.Count -le 5) { return ($a -join '_') }
    return "$($a[0])-$(("$($a[-1])" -replace '^TLR?', ''))"
}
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
            Write-Log "Folder Labels tab ready: $($labelData.Count) label(s). Print that tab on the Dymo (3.5 x 1.125 in)." "Green"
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
    $tlNamePart = " - " + (Get-TlFileLabel $allTLs)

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
$scriptLabel = if ($allTLs.Count -gt 0) { Get-TlFileLabel $allTLs } else { "ALL-KSS" }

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
