<# 
.SYNOPSIS
    DupeFinder - Simple, brilliant duplicate file/folder finder for Windows.
.DESCRIPTION
    Scans selected folders for duplicate files or folders using presets.
    Offers safe actions for managing found duplicates.
.NOTES
    Run: powershell -ExecutionPolicy Bypass -STA -File .\DupeFinder.ps1
#>

[CmdletBinding()]
param(
    [string]$InitialPath = ""
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# --- STA guard (WinForms requires STA) ---
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    $argsList = @('-NoProfile','-ExecutionPolicy','Bypass','-STA','-File',"`"$PSCommandPath`"")
    if ($InitialPath) { $argsList += @('-InitialPath', "`"$InitialPath`"") }
    Start-Process -FilePath 'powershell.exe' -ArgumentList $argsList | Out-Null
    exit
}

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName Microsoft.VisualBasic

# -----------------------------
# Helpers
# -----------------------------
function Get-DefaultScanPath {
    $desktop = [Environment]::GetFolderPath('Desktop')
    $candidate = Join-Path $desktop 'New folder (2)'
    if (Test-Path -LiteralPath $candidate) { return $candidate }
    if (Test-Path -LiteralPath $desktop) { return $desktop }
    return $env:USERPROFILE
}

function Format-Size {
    param([long]$Bytes)
    if ($Bytes -ge 1GB) { return '{0:N2} GB' -f ($Bytes / 1GB) }
    if ($Bytes -ge 1MB) { return '{0:N2} MB' -f ($Bytes / 1MB) }
    if ($Bytes -ge 1KB) { return '{0:N2} KB' -f ($Bytes / 1KB) }
    return "$Bytes B"
}

function Get-FileHashSafe {
    param([string]$Path, [string]$Algorithm = 'SHA256')
    try { return (Get-FileHash -LiteralPath $Path -Algorithm $Algorithm -ErrorAction Stop).Hash }
    catch { return $null }
}

function Get-PartialHashSafe {
    param([string]$Path, [int]$BytesToRead = 65536)
    try {
        $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        try {
            $len = [Math]::Min($BytesToRead, $fs.Length)
            $buffer = New-Object byte[] $len
            $read = $fs.Read($buffer, 0, $len)
            if ($read -le 0) { return 'EMPTY' }
            $sha = [System.Security.Cryptography.SHA256]::Create()
            try {
                $hashBytes = $sha.ComputeHash($buffer, 0, $read)
                return ([BitConverter]::ToString($hashBytes)).Replace('-', '')
            } finally { $sha.Dispose() }
        } finally { $fs.Dispose() }
    } catch { return $null }
}

function New-FolderSignature {
    param([string]$FolderPath)
    try {
        $files = Get-ChildItem -LiteralPath $FolderPath -File -Recurse -Force -ErrorAction SilentlyContinue | Sort-Object FullName
        if (-not $files) { return $null } # skip empty folders
        $sb = New-Object System.Text.StringBuilder
        $base = (Resolve-Path -LiteralPath $FolderPath).Path.TrimEnd('\')
        foreach ($f in $files) {
            $rel = $f.FullName.Substring($base.Length).TrimStart('\').ToLowerInvariant()
            $ph = Get-PartialHashSafe -Path $f.FullName -BytesToRead 32768
            [void]$sb.AppendLine("$rel|$($f.Length)|$ph")
        }
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($sb.ToString())
        $sha = [System.Security.Cryptography.SHA256]::Create()
        try { $manifestHash = ([BitConverter]::ToString($sha.ComputeHash($bytes))).Replace('-', '') } finally { $sha.Dispose() }
        $totalSize = ($files | Measure-Object -Property Length -Sum).Sum
        return "FOLDER|$manifestHash|$($files.Count)|$totalSize"
    } catch { return $null }
}

function Test-ExtensionMatch {
    param([string]$Name, [string[]]$Filters)
    if (-not $Filters -or $Filters.Count -eq 0) { return $true }
    $ext = [System.IO.Path]::GetExtension($Name).TrimStart('.').ToLowerInvariant()
    return $Filters -contains $ext
}

function Ensure-Directory { param([string]$Path) if (-not (Test-Path -LiteralPath $Path)) { New-Item -ItemType Directory -Path $Path -Force | Out-Null } }

function Send-ToRecycleBinSafe {
    param([string]$Path, [bool]$IsFolder)
    if ($IsFolder) { [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory($Path, 'OnlyErrorDialogs', 'SendToRecycleBin') }
    else { [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($Path, 'OnlyErrorDialogs', 'SendToRecycleBin') }
}

function Get-UniqueDestination {
    param([string]$DestinationDir, [string]$Name)
    $base = [System.IO.Path]::GetFileNameWithoutExtension($Name)
    $ext  = [System.IO.Path]::GetExtension($Name)
    $candidate = Join-Path $DestinationDir $Name
    $i = 1
    while (Test-Path -LiteralPath $candidate) {
        $candidate = Join-Path $DestinationDir ("{0}__dup{1}{2}" -f $base, $i, $ext)
        $i++
    }
    return $candidate
}

function Show-Info { param([string]$Message, [string]$Title='DupeFinder') [System.Windows.Forms.MessageBox]::Show($Message,$Title,'OK','Information') | Out-Null }
function Show-Warn { param([string]$Message, [string]$Title='DupeFinder') [System.Windows.Forms.MessageBox]::Show($Message,$Title,'OK','Warning') | Out-Null }
function Show-ErrorBox { param([string]$Message, [string]$Title='DupeFinder') [System.Windows.Forms.MessageBox]::Show($Message,$Title,'OK','Error') | Out-Null }
function Ask-YesNo { param([string]$Message, [string]$Title='DupeFinder') return ([System.Windows.Forms.MessageBox]::Show($Message,$Title,'YesNo','Question') -eq 'Yes') }

function Parse-Extensions {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return @() }
    $parts = $Text -split '[,;\s]+' | Where-Object { $_ -and $_.Trim() -ne '' }
    $clean = @()
    foreach ($p in $parts) {
        $v = $p.Trim().TrimStart('.').ToLowerInvariant()
        if ($v) { $clean += $v }
    }
    return @($clean | Select-Object -Unique)
}

# -----------------------------
# Scan state
# -----------------------------
$script:CancelRequested = $false

function Get-FileGroupKeySeed {
    param([System.IO.FileInfo]$File, [string]$Preset)
    switch ($Preset) {
        'Quick (Name + Size)'      { return "NAMESIZE|$($File.Name.ToLowerInvariant())|$($File.Length)" }
        'Name Only (Loose)'         { return "NAME|$($File.Name.ToLowerInvariant())" }
        'Standard (Size + SHA256)'  { return "SIZE|$($File.Length)" }
        'Thorough (Full SHA256)'    { return "ALL" }
        default                     { return "SIZE|$($File.Length)" }
    }
}

function Find-DuplicateFiles {
    param(
        [string[]]$Roots,
        [string]$Preset,
        [bool]$Recurse,
        [long]$MinBytes,
        [string[]]$ExtFilters,
        [scriptblock]$Status,
        [scriptblock]$Progress
    )

    $all = New-Object System.Collections.Generic.List[System.IO.FileInfo]
    foreach ($root in $Roots) {
        if (-not (Test-Path -LiteralPath $root)) { continue }
        & $Status "Scanning files in: $root"
        $gciParams = @{ LiteralPath = $root; File = $true; Force = $true; ErrorAction = 'SilentlyContinue' }
        if ($Recurse) { $gciParams.Recurse = $true }
        $items = Get-ChildItem @gciParams
        foreach ($it in $items) {
            if ($script:CancelRequested) { return @() }
            if ($it.Length -lt $MinBytes) { continue }
            if (-not (Test-ExtensionMatch -Name $it.Name -Filters $ExtFilters)) { continue }
            $all.Add($it)
        }
    }

    & $Status "Grouping $($all.Count) files..."
    $groups = @{}
    foreach ($f in $all) {
        if ($script:CancelRequested) { return @() }
        $key = Get-FileGroupKeySeed -File $f -Preset $Preset
        if (-not $groups.ContainsKey($key)) { $groups[$key] = New-Object System.Collections.Generic.List[System.IO.FileInfo] }
        $groups[$key].Add($f)
    }

    $resultSets = New-Object System.Collections.Generic.List[object]
    $keys = @($groups.Keys)
    $idx = 0
    foreach ($k in $keys) {
        $idx++
        if ($script:CancelRequested) { return @() }
        $bucket = $groups[$k]
        if ($bucket.Count -lt 2) { continue }
        $pct = [int](($idx / [Math]::Max(1,$keys.Count)) * 100)
        & $Progress $pct

        if ($Preset -eq 'Quick (Name + Size)' -or $Preset -eq 'Name Only (Loose)') {
            $resultSets.Add([PSCustomObject]@{ Key = $k; Items = @($bucket); Kind = 'File' }) | Out-Null
            continue
        }

        # Hash refinement
        $hashBuckets = @{}
        $countInBucket = $bucket.Count
        $j = 0
        foreach ($f in $bucket) {
            $j++
            if ($script:CancelRequested) { return @() }
            & $Status "Hashing ($j/$countInBucket): $($f.Name)"
            if ($Preset -eq 'Standard (Size + SHA256)') {
                $ph = Get-PartialHashSafe -Path $f.FullName -BytesToRead 65536
                if ($null -eq $ph) { continue }
                $pKey = "P|$($f.Length)|$ph"
                if (-not $hashBuckets.ContainsKey($pKey)) { $hashBuckets[$pKey] = New-Object System.Collections.Generic.List[System.IO.FileInfo] }
                $hashBuckets[$pKey].Add($f)
            } else {
                $fh = Get-FileHashSafe -Path $f.FullName -Algorithm SHA256
                if ($null -eq $fh) { continue }
                $hKey = "H|$fh"
                if (-not $hashBuckets.ContainsKey($hKey)) { $hashBuckets[$hKey] = New-Object System.Collections.Generic.List[System.IO.FileInfo] }
                $hashBuckets[$hKey].Add($f)
            }
        }

        if ($Preset -eq 'Standard (Size + SHA256)') {
            foreach ($pk in @($hashBuckets.Keys)) {
                $pb = $hashBuckets[$pk]
                if ($pb.Count -lt 2) { continue }
                $full = @{}
                foreach ($f in $pb) {
                    if ($script:CancelRequested) { return @() }
                    $fh = Get-FileHashSafe -Path $f.FullName -Algorithm SHA256
                    if ($null -eq $fh) { continue }
                    $hKey = "H|$fh"
                    if (-not $full.ContainsKey($hKey)) { $full[$hKey] = New-Object System.Collections.Generic.List[System.IO.FileInfo] }
                    $full[$hKey].Add($f)
                }
                foreach ($hk in @($full.Keys)) {
                    if ($full[$hk].Count -gt 1) { $resultSets.Add([PSCustomObject]@{ Key = $hk; Items = @($full[$hk]); Kind = 'File' }) | Out-Null }
                }
            }
        } else {
            foreach ($hk in @($hashBuckets.Keys)) {
                if ($hashBuckets[$hk].Count -gt 1) { $resultSets.Add([PSCustomObject]@{ Key = $hk; Items = @($hashBuckets[$hk]); Kind = 'File' }) | Out-Null }
            }
        }
    }

    & $Progress 100
    return ,$resultSets.ToArray()
}

function Find-DuplicateFolders {
    param(
        [string[]]$Roots,
        [bool]$Recurse,
        [scriptblock]$Status,
        [scriptblock]$Progress
    )
    $folders = New-Object System.Collections.Generic.List[System.IO.DirectoryInfo]
    foreach ($root in $Roots) {
        if (-not (Test-Path -LiteralPath $root)) { continue }
        & $Status "Scanning folders in: $root"
        $gciParams = @{ LiteralPath = $root; Directory = $true; Force = $true; ErrorAction = 'SilentlyContinue' }
        if ($Recurse) { $gciParams.Recurse = $true }
        $items = Get-ChildItem @gciParams
        foreach ($it in $items) {
            if ($script:CancelRequested) { return @() }
            $folders.Add($it)
        }
    }
    $map = @{}
    $total = [Math]::Max(1, $folders.Count)
    $i = 0
    foreach ($dir in $folders) {
        $i++
        if ($script:CancelRequested) { return @() }
        & $Progress ([int](($i / $total) * 100))
        & $Status "Fingerprinting folder ($i/$total): $($dir.Name)"
        $sig = New-FolderSignature -FolderPath $dir.FullName
        if (-not $sig) { continue }
        if (-not $map.ContainsKey($sig)) { $map[$sig] = New-Object System.Collections.Generic.List[System.IO.DirectoryInfo] }
        $map[$sig].Add($dir)
    }
    $resultSets = New-Object System.Collections.Generic.List[object]
    foreach ($k in @($map.Keys)) {
        if ($map[$k].Count -gt 1) { $resultSets.Add([PSCustomObject]@{ Key = $k; Items = @($map[$k]); Kind = 'Folder' }) | Out-Null }
    }
    & $Progress 100
    return ,$resultSets.ToArray()
}

# -----------------------------
# GUI
# -----------------------------
function New-DupeFinderForm {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = "DupeFinder - Duplicate File & Folder Finder"
    $form.StartPosition = 'CenterScreen'
    $form.Size = New-Object System.Drawing.Size(1180, 760)
    $form.MinimumSize = New-Object System.Drawing.Size(980, 640)
    $form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $form.Font = New-Object System.Drawing.Font('Segoe UI', 9)

    # Header
    $header = New-Object System.Windows.Forms.Panel
    $header.Dock = 'Top'
    $header.Height = 72
    $header.BackColor = [System.Drawing.Color]::FromArgb(28, 45, 74)
    $form.Controls.Add($header)

    $title = New-Object System.Windows.Forms.Label
    $title.Text = "DupeFinder"
    $title.ForeColor = [System.Drawing.Color]::White
    $title.Font = New-Object System.Drawing.Font('Segoe UI Semibold', 20, [System.Drawing.FontStyle]::Bold)
    $title.AutoSize = $true
    $title.Location = New-Object System.Drawing.Point(16, 10)
    $header.Controls.Add($title)

    $subtitle = New-Object System.Windows.Forms.Label
    $subtitle.Text = "Find duplicates fast. Review clearly. Clean up safely."
    $subtitle.ForeColor = [System.Drawing.Color]::FromArgb(210, 225, 245)
    $subtitle.Font = New-Object System.Drawing.Font('Segoe UI', 10)
    $subtitle.AutoSize = $true
    $subtitle.Location = New-Object System.Drawing.Point(18, 44)
    $header.Controls.Add($subtitle)

    # Top options panel
    $top = New-Object System.Windows.Forms.Panel
    $top.Dock = 'Top'
    $top.Height = 150
    $top.Padding = New-Object System.Windows.Forms.Padding(10)
    $top.BackColor = [System.Drawing.Color]::FromArgb(250,251,253)
    $form.Controls.Add($top)

    $lblFolder = New-Object System.Windows.Forms.Label
    $lblFolder.Text = "Scan folder:"
    $lblFolder.Location = New-Object System.Drawing.Point(12, 15)
    $lblFolder.AutoSize = $true
    $top.Controls.Add($lblFolder)

    $txtFolder = New-Object System.Windows.Forms.TextBox
    $txtFolder.Location = New-Object System.Drawing.Point(95, 12)
    $txtFolder.Size = New-Object System.Drawing.Size(640, 24)
    $txtFolder.Anchor = 'Top,Left,Right'
    $defaultPath = if ($InitialPath -and (Test-Path -LiteralPath $InitialPath)) { $InitialPath } else { Get-DefaultScanPath }
    $txtFolder.Text = $defaultPath
    $top.Controls.Add($txtFolder)

    $btnBrowse = New-Object System.Windows.Forms.Button
    $btnBrowse.Text = "Browse..."
    $btnBrowse.Location = New-Object System.Drawing.Point(745, 10)
    $btnBrowse.Size = New-Object System.Drawing.Size(90, 28)
    $btnBrowse.Anchor = 'Top,Right'
    $top.Controls.Add($btnBrowse)

    $btnAddFolder = New-Object System.Windows.Forms.Button
    $btnAddFolder.Text = "Add to List"
    $btnAddFolder.Location = New-Object System.Drawing.Point(840, 10)
    $btnAddFolder.Size = New-Object System.Drawing.Size(90, 28)
    $btnAddFolder.Anchor = 'Top,Right'
    $top.Controls.Add($btnAddFolder)

    $btnRemoveFolder = New-Object System.Windows.Forms.Button
    $btnRemoveFolder.Text = "Remove"
    $btnRemoveFolder.Location = New-Object System.Drawing.Point(935, 10)
    $btnRemoveFolder.Size = New-Object System.Drawing.Size(80, 28)
    $btnRemoveFolder.Anchor = 'Top,Right'
    $top.Controls.Add($btnRemoveFolder)

    $lblRoots = New-Object System.Windows.Forms.Label
    $lblRoots.Text = "Folders to scan (multi-select supported):"
    $lblRoots.Location = New-Object System.Drawing.Point(12, 45)
    $lblRoots.AutoSize = $true
    $top.Controls.Add($lblRoots)

    $lstRoots = New-Object System.Windows.Forms.ListBox
    $lstRoots.Location = New-Object System.Drawing.Point(15, 65)
    $lstRoots.Size = New-Object System.Drawing.Size(720, 70)
    $lstRoots.Anchor = 'Top,Left,Right'
    $lstRoots.IntegralHeight = $false
    [void]$lstRoots.Items.Add($defaultPath)
    $top.Controls.Add($lstRoots)

    # Options group
    $grp = New-Object System.Windows.Forms.GroupBox
    $grp.Text = "Scan options"
    $grp.Location = New-Object System.Drawing.Point(745, 45)
    $grp.Size = New-Object System.Drawing.Size(400, 95)
    $grp.Anchor = 'Top,Right'
    $top.Controls.Add($grp)

    $lblMode = New-Object System.Windows.Forms.Label
    $lblMode.Text = "Mode:"
    $lblMode.Location = New-Object System.Drawing.Point(10, 22)
    $lblMode.AutoSize = $true
    $grp.Controls.Add($lblMode)

    $cmbMode = New-Object System.Windows.Forms.ComboBox
    $cmbMode.DropDownStyle = 'DropDownList'
    $cmbMode.Location = New-Object System.Drawing.Point(60, 18)
    $cmbMode.Size = New-Object System.Drawing.Size(120, 24)
    [void]$cmbMode.Items.AddRange(@('Files','Folders'))
    $cmbMode.SelectedIndex = 0
    $grp.Controls.Add($cmbMode)

    $lblPreset = New-Object System.Windows.Forms.Label
    $lblPreset.Text = "Preset:"
    $lblPreset.Location = New-Object System.Drawing.Point(190, 22)
    $lblPreset.AutoSize = $true
    $grp.Controls.Add($lblPreset)

    $cmbPreset = New-Object System.Windows.Forms.ComboBox
    $cmbPreset.DropDownStyle = 'DropDownList'
    $cmbPreset.Location = New-Object System.Drawing.Point(240, 18)
    $cmbPreset.Size = New-Object System.Drawing.Size(150, 24)
    [void]$cmbPreset.Items.AddRange(@(
        'Standard (Size + SHA256)',
        'Quick (Name + Size)',
        'Thorough (Full SHA256)',
        'Name Only (Loose)'
    ))
    $cmbPreset.SelectedIndex = 0
    $grp.Controls.Add($cmbPreset)

    $chkRecurse = New-Object System.Windows.Forms.CheckBox
    $chkRecurse.Text = "Include subfolders"
    $chkRecurse.Location = New-Object System.Drawing.Point(12, 48)
    $chkRecurse.AutoSize = $true
    $chkRecurse.Checked = $true
    $grp.Controls.Add($chkRecurse)

    $lblMin = New-Object System.Windows.Forms.Label
    $lblMin.Text = "Min size (KB):"
    $lblMin.Location = New-Object System.Drawing.Point(150, 50)
    $lblMin.AutoSize = $true
    $grp.Controls.Add($lblMin)

    $numMinKb = New-Object System.Windows.Forms.NumericUpDown
    $numMinKb.Location = New-Object System.Drawing.Point(235, 47)
    $numMinKb.Size = New-Object System.Drawing.Size(70, 24)
    $numMinKb.Maximum = 1048576
    $numMinKb.Value = 0
    $grp.Controls.Add($numMinKb)

    $lblExt = New-Object System.Windows.Forms.Label
    $lblExt.Text = "Ext filter:"
    $lblExt.Location = New-Object System.Drawing.Point(12, 72)
    $lblExt.AutoSize = $true
    $grp.Controls.Add($lblExt)

    $txtExt = New-Object System.Windows.Forms.TextBox
    $txtExt.Location = New-Object System.Drawing.Point(70, 69)
    $txtExt.Size = New-Object System.Drawing.Size(320, 22)
    $txtExt.Text = ""
    $txtExt.Anchor = 'Top,Left,Right'
    $grp.Controls.Add($txtExt)
    $toolTip = New-Object System.Windows.Forms.ToolTip
    $toolTip.SetToolTip($txtExt, "Optional. Examples: jpg,png  or  pdf;docx  (leave blank for all files)")

    # Split area: groups + items
    $split = New-Object System.Windows.Forms.SplitContainer
    $split.Dock = 'Fill'
    $split.Orientation = 'Vertical'
    $split.SplitterDistance = 420
    $split.BackColor = [System.Drawing.Color]::FromArgb(220,225,230)
    $form.Controls.Add($split)

    # Left: groups
    $grpGroups = New-Object System.Windows.Forms.GroupBox
    $grpGroups.Text = "Duplicate groups"
    $grpGroups.Dock = 'Fill'
    $grpGroups.Padding = New-Object System.Windows.Forms.Padding(8)
    $split.Panel1.Controls.Add($grpGroups)

    $lvGroups = New-Object System.Windows.Forms.ListView
    $lvGroups.Dock = 'Fill'
    $lvGroups.View = 'Details'
    $lvGroups.FullRowSelect = $true
    $lvGroups.MultiSelect = $false
    $lvGroups.HideSelection = $false
    $lvGroups.GridLines = $true
    [void]$lvGroups.Columns.Add("Group", 240)
    [void]$lvGroups.Columns.Add("Items", 60)
    [void]$lvGroups.Columns.Add("Size Each", 90)
    [void]$lvGroups.Columns.Add("Wasted", 90)
    $grpGroups.Controls.Add($lvGroups)

    # Right: items
    $grpItems = New-Object System.Windows.Forms.GroupBox
    $grpItems.Text = "Items in selected group (tick items to act on)"
    $grpItems.Dock = 'Fill'
    $grpItems.Padding = New-Object System.Windows.Forms.Padding(8)
    $split.Panel2.Controls.Add($grpItems)

    $lvItems = New-Object System.Windows.Forms.ListView
    $lvItems.Dock = 'Fill'
    $lvItems.View = 'Details'
    $lvItems.FullRowSelect = $true
    $lvItems.MultiSelect = $true
    $lvItems.HideSelection = $false
    $lvItems.CheckBoxes = $true
    $lvItems.GridLines = $true
    [void]$lvItems.Columns.Add("Name", 220)
    [void]$lvItems.Columns.Add("Size", 90)
    [void]$lvItems.Columns.Add("Modified", 130)
    [void]$lvItems.Columns.Add("Path", 520)
    $grpItems.Controls.Add($lvItems)

    # Bottom panel (actions + status)
    $bottom = New-Object System.Windows.Forms.Panel
    $bottom.Dock = 'Bottom'
    $bottom.Height = 130
    $bottom.Padding = New-Object System.Windows.Forms.Padding(10)
    $bottom.BackColor = [System.Drawing.Color]::FromArgb(250,251,253)
    $form.Controls.Add($bottom)

    # Action buttons row 1
    $btnScan = New-Object System.Windows.Forms.Button
    $btnScan.Text = "Scan for Duplicates"
    $btnScan.Location = New-Object System.Drawing.Point(12, 10)
    $btnScan.Size = New-Object System.Drawing.Size(150, 32)
    $btnScan.BackColor = [System.Drawing.Color]::FromArgb(40, 120, 80)
    $btnScan.ForeColor = [System.Drawing.Color]::White
    $btnScan.FlatStyle = 'Flat'
    $bottom.Controls.Add($btnScan)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = "Cancel"
    $btnCancel.Location = New-Object System.Drawing.Point(170, 10)
    $btnCancel.Size = New-Object System.Drawing.Size(80, 32)
    $btnCancel.Enabled = $false
    $bottom.Controls.Add($btnCancel)

    $btnKeepNewest = New-Object System.Windows.Forms.Button
    $btnKeepNewest.Text = "Keep Newest (tick others)"
    $btnKeepNewest.Location = New-Object System.Drawing.Point(270, 10)
    $btnKeepNewest.Size = New-Object System.Drawing.Size(165, 32)
    $bottom.Controls.Add($btnKeepNewest)

    $btnKeepOldest = New-Object System.Windows.Forms.Button
    $btnKeepOldest.Text = "Keep Oldest"
    $btnKeepOldest.Location = New-Object System.Drawing.Point(440, 10)
    $btnKeepOldest.Size = New-Object System.Drawing.Size(100, 32)
    $bottom.Controls.Add($btnKeepOldest)

    $btnKeepShortest = New-Object System.Windows.Forms.Button
    $btnKeepShortest.Text = "Keep Shortest Path"
    $btnKeepShortest.Location = New-Object System.Drawing.Point(545, 10)
    $btnKeepShortest.Size = New-Object System.Drawing.Size(130, 32)
    $bottom.Controls.Add($btnKeepShortest)

    $btnInvert = New-Object System.Windows.Forms.Button
    $btnInvert.Text = "Invert Ticks"
    $btnInvert.Location = New-Object System.Drawing.Point(680, 10)
    $btnInvert.Size = New-Object System.Drawing.Size(90, 32)
    $bottom.Controls.Add($btnInvert)

    $btnUntick = New-Object System.Windows.Forms.Button
    $btnUntick.Text = "Untick All"
    $btnUntick.Location = New-Object System.Drawing.Point(775, 10)
    $btnUntick.Size = New-Object System.Drawing.Size(80, 32)
    $bottom.Controls.Add($btnUntick)

    # Action buttons row 2
    $btnQuarantine = New-Object System.Windows.Forms.Button
    $btnQuarantine.Text = "Move Ticked to Quarantine"
    $btnQuarantine.Location = New-Object System.Drawing.Point(12, 50)
    $btnQuarantine.Size = New-Object System.Drawing.Size(180, 30)
    $bottom.Controls.Add($btnQuarantine)

    $btnRecycle = New-Object System.Windows.Forms.Button
    $btnRecycle.Text = "Send Ticked to Recycle Bin"
    $btnRecycle.Location = New-Object System.Drawing.Point(200, 50)
    $btnRecycle.Size = New-Object System.Drawing.Size(180, 30)
    $bottom.Controls.Add($btnRecycle)

    $btnDelete = New-Object System.Windows.Forms.Button
    $btnDelete.Text = "Delete Ticked Permanently"
    $btnDelete.Location = New-Object System.Drawing.Point(388, 50)
    $btnDelete.Size = New-Object System.Drawing.Size(175, 30)
    $btnDelete.ForeColor = [System.Drawing.Color]::DarkRed
    $bottom.Controls.Add($btnDelete)

    $btnOpen = New-Object System.Windows.Forms.Button
    $btnOpen.Text = "Open Location"
    $btnOpen.Location = New-Object System.Drawing.Point(571, 50)
    $btnOpen.Size = New-Object System.Drawing.Size(110, 30)
    $bottom.Controls.Add($btnOpen)

    $btnCopy = New-Object System.Windows.Forms.Button
    $btnCopy.Text = "Copy Paths"
    $btnCopy.Location = New-Object System.Drawing.Point(686, 50)
    $btnCopy.Size = New-Object System.Drawing.Size(90, 30)
    $bottom.Controls.Add($btnCopy)

    $btnExport = New-Object System.Windows.Forms.Button
    $btnExport.Text = "Export Report (CSV)"
    $btnExport.Location = New-Object System.Drawing.Point(781, 50)
    $btnExport.Size = New-Object System.Drawing.Size(140, 30)
    $bottom.Controls.Add($btnExport)

    $btnOpenQuarantine = New-Object System.Windows.Forms.Button
    $btnOpenQuarantine.Text = "Open Quarantine Folder"
    $btnOpenQuarantine.Location = New-Object System.Drawing.Point(930, 50)
    $btnOpenQuarantine.Size = New-Object System.Drawing.Size(160, 30)
    $btnOpenQuarantine.Anchor = 'Top,Right'
    $bottom.Controls.Add($btnOpenQuarantine)

    # Status strip
    $status = New-Object System.Windows.Forms.StatusStrip
    $status.SizingGrip = $false
    $statusLabel = New-Object System.Windows.Forms.ToolStripStatusLabel
    $statusLabel.Text = "Ready."
    $statusLabel.Spring = $true
    $statusLabel.TextAlign = 'MiddleLeft'
    $progress = New-Object System.Windows.Forms.ToolStripProgressBar
    $progress.Width = 220
    $progress.Minimum = 0
    $progress.Maximum = 100
    $progress.Value = 0
    $countLabel = New-Object System.Windows.Forms.ToolStripStatusLabel
    $countLabel.Text = "Groups: 0 | Wasted: 0 B"
    [void]$status.Items.Add($statusLabel)
    [void]$status.Items.Add($progress)
    [void]$status.Items.Add($countLabel)
    $form.Controls.Add($status)

    # State
    $state = @{
        Groups = @()  # array of @{ Key; Kind; Items; SizeEach; Wasted }
    }

    function Set-Status([string]$text) {
        $statusLabel.Text = $text
        [System.Windows.Forms.Application]::DoEvents()
    }
    function Set-Progress([int]$pct) {
        if ($pct -lt 0) { $pct = 0 }
        if ($pct -gt 100) { $pct = 100 }
        $progress.Value = $pct
        [System.Windows.Forms.Application]::DoEvents()
    }

    function Get-RootsFromUI {
        $roots = @()
        foreach ($item in $lstRoots.Items) { if ($item -and (Test-Path -LiteralPath "$item")) { $roots += "$item" } }
        return @($roots | Select-Object -Unique)
    }

    function Refresh-GroupsView {
        $lvGroups.BeginUpdate()
        $lvGroups.Items.Clear()
        $totalWasted = [int64]0
        $gi = 0
        foreach ($g in $state.Groups) {
            $gi++
            $name = if ($g.Kind -eq 'Folder') { "[Folder] " + ([System.IO.Path]::GetFileName($g.Items[0].Path)) } else { [System.IO.Path]::GetFileName($g.Items[0].Path) }
            $wasted = [int64]$g.Wasted
            $totalWasted += $wasted
            $item = New-Object System.Windows.Forms.ListViewItem($name)
            [void]$item.SubItems.Add("$($g.Items.Count)")
            [void]$item.SubItems.Add((Format-Size -Bytes ([int64]$g.SizeEach)))
            [void]$item.SubItems.Add((Format-Size -Bytes $wasted))
            $item.Tag = $g
            [void]$lvGroups.Items.Add($item)
        }
        $lvGroups.EndUpdate()
        $countLabel.Text = "Groups: $($state.Groups.Count) | Wasted: $(Format-Size -Bytes $totalWasted)"
    }

    function Show-GroupItems($group) {
        $lvItems.BeginUpdate()
        $lvItems.Items.Clear()
        if ($null -ne $group) {
            foreach ($it in $group.Items) {
                $li = New-Object System.Windows.Forms.ListViewItem($it.Name)
                [void]$li.SubItems.Add((Format-Size -Bytes ([int64]$it.Size)))
                [void]$li.SubItems.Add($it.Modified)
                [void]$li.SubItems.Add($it.Path)
                $li.Tag = $it
                # Mark "keeper" suggestion: first item unchecked, others unchecked by default (user chooses)
                $li.Checked = $false
                [void]$lvItems.Items.Add($li)
            }
        }
        $lvItems.EndUpdate()
    }

    function Get-SelectedGroup {
        if ($lvGroups.SelectedItems.Count -gt 0) { return $lvGroups.SelectedItems[0].Tag }
        return $null
    }

    function Get-TickedItemPaths {
        $paths = @()
        foreach ($li in $lvItems.Items) {
            if ($li.Checked) { $paths += [string]$li.Tag.Path }
        }
        return ,$paths
    }

    function Get-AllItemPathsInGroup($group) {
        if ($null -eq $group) { return @() }
        return @($group.Items | ForEach-Object { $_.Path })
    }

    function Mark-KeepBy {
        param([string]$Mode)
        $group = Get-SelectedGroup
        if ($null -eq $group) { Show-Warn "Select a group first."; return }
        $items = @($group.Items)
        if ($items.Count -lt 2) { return }
        $keeper = $null
        switch ($Mode) {
            'Newest' {
                $keeper = $items | Sort-Object @{Expression={ [DateTime]::Parse($_.Modified) }; Descending=$true }, @{Expression={$_.Path.Length}; Ascending=$true} | Select-Object -First 1
            }
            'Oldest' {
                $keeper = $items | Sort-Object @{Expression={ [DateTime]::Parse($_.Modified) }; Descending=$false }, @{Expression={$_.Path.Length}; Ascending=$true} | Select-Object -First 1
            }
            'Shortest' {
                $keeper = $items | Sort-Object @{Expression={$_.Path.Length}; Ascending=$true }, @{Expression={ [DateTime]::Parse($_.Modified) }; Descending=$true} | Select-Object -First 1
            }
        }
        foreach ($li in $lvItems.Items) {
            $li.Checked = ($li.Tag.Path -ne $keeper.Path)
        }
        Set-Status "Marked duplicates for action (keeping: $($keeper.Name)). Review ticks, then choose an action."
    }

    function Remove-PathsFromState([string[]]$removedPaths) {
        if (-not $removedPaths -or $removedPaths.Count -eq 0) { return }
        $set = @{}
        foreach ($p in $removedPaths) { $set[$p.ToLowerInvariant()] = $true }
        $newGroups = @()
        foreach ($g in $state.Groups) {
            $remaining = @($g.Items | Where-Object { -not $set.ContainsKey([string]$_.Path.ToLowerInvariant()) })
            if ($remaining.Count -gt 1) {
                # recompute wasted
                $sizeEach = [int64]$remaining[0].Size
                $wasted = [int64]($sizeEach * ([Math]::Max(0, $remaining.Count - 1)))
                $newGroups += [PSCustomObject]@{ Key=$g.Key; Kind=$g.Kind; Items=$remaining; SizeEach=$sizeEach; Wasted=$wasted }
            }
        }
        $state.Groups = $newGroups
        Refresh-GroupsView
        # refresh items view
        $sel = Get-SelectedGroup
        if ($null -ne $sel) {
            # find matching group by key
            $match = $state.Groups | Where-Object { $_.Key -eq $sel.Key } | Select-Object -First 1
            Show-GroupItems $match
        } else {
            Show-GroupItems $null
        }
    }

    # -------------------------
    # Events
    # -------------------------
    $btnBrowse.Add_Click({
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = "Select a folder to scan for duplicates"
        $dlg.ShowNewFolderButton = $false
        if (Test-Path -LiteralPath $txtFolder.Text) { $dlg.SelectedPath = $txtFolder.Text }
        if ($dlg.ShowDialog() -eq 'OK') { $txtFolder.Text = $dlg.SelectedPath }
    })

    $btnAddFolder.Add_Click({
        $p = $txtFolder.Text.Trim()
        if (-not $p) { return }
        if (-not (Test-Path -LiteralPath $p)) { Show-Warn "Folder not found: $p"; return }
        $exists = $false
        foreach ($i in $lstRoots.Items) { if ("$i".ToLowerInvariant() -eq $p.ToLowerInvariant()) { $exists = $true; break } }
        if (-not $exists) { [void]$lstRoots.Items.Add($p) }
    })

    $btnRemoveFolder.Add_Click({
        if ($lstRoots.SelectedIndex -ge 0) { $lstRoots.Items.RemoveAt($lstRoots.SelectedIndex) }
    })

    $cmbMode.Add_SelectedIndexChanged({
        $isFolder = ($cmbMode.SelectedItem.ToString() -eq 'Folders')
        $cmbPreset.Enabled = -not $isFolder
        $txtExt.Enabled = -not $isFolder
        $numMinKb.Enabled = -not $isFolder
        if ($isFolder) { Set-Status "Folder mode: matches folders with identical content signatures (empty folders ignored)." }
        else { Set-Status "File mode: choose a preset and scan." }
    })

    $lvGroups.Add_SelectedIndexChanged({
        $g = Get-SelectedGroup
        Show-GroupItems $g
    })

    $btnInvert.Add_Click({
        foreach ($li in $lvItems.Items) { $li.Checked = -not $li.Checked }
    })
    $btnUntick.Add_Click({
        foreach ($li in $lvItems.Items) { $li.Checked = $false }
    })

    $btnKeepNewest.Add_Click({ Mark-KeepBy -Mode 'Newest' })
    $btnKeepOldest.Add_Click({ Mark-KeepBy -Mode 'Oldest' })
    $btnKeepShortest.Add_Click({ Mark-KeepBy -Mode 'Shortest' })

    $btnOpen.Add_Click({
        $target = $null
        if ($lvItems.SelectedItems.Count -gt 0) { $target = $lvItems.SelectedItems[0].Tag.Path }
        elseif ($lvItems.Items.Count -gt 0) { $target = $lvItems.Items[0].Tag.Path }
        if (-not $target) { Show-Warn "Select an item first."; return }
        if (Test-Path -LiteralPath $target) {
            $isDir = (Get-Item -LiteralPath $target -ErrorAction SilentlyContinue).PSIsContainer
            if ($isDir) { Start-Process explorer.exe -ArgumentList "`"$target`"" | Out-Null }
            else { Start-Process explorer.exe -ArgumentList "/select,`"$target`"" | Out-Null }
        } else {
            Show-Warn "Path no longer exists: $target"
        }
    })

    $btnCopy.Add_Click({
        $paths = @()
        foreach ($li in $lvItems.Items) { if ($li.Checked) { $paths += $li.Tag.Path } }
        if ($paths.Count -eq 0 -and $lvItems.SelectedItems.Count -gt 0) { $paths += $lvItems.SelectedItems[0].Tag.Path }
        if ($paths.Count -eq 0) { Show-Warn "Tick or select an item to copy its path."; return }
        [System.Windows.Forms.Clipboard]::SetText(($paths -join [Environment]::NewLine))
        Set-Status "Copied $($paths.Count) path(s) to clipboard."
    })

    $btnExport.Add_Click({
        if (-not $state.Groups -or $state.Groups.Count -eq 0) { Show-Warn "No results to export."; return }
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Filter = "CSV files (*.csv)|*.csv"
        $dlg.FileName = "dupe-report-$(Get-Date -Format 'yyyyMMdd-HHmmss').csv"
        $dlg.InitialDirectory = [Environment]::GetFolderPath('Desktop')
        if ($dlg.ShowDialog() -ne 'OK') { return }
        $rows = New-Object System.Collections.Generic.List[object]
        $gIndex = 0
        foreach ($g in $state.Groups) {
            $gIndex++
            foreach ($it in $g.Items) {
                $rows.Add([PSCustomObject]@{
                    GroupIndex = $gIndex
                    Kind       = $g.Kind
                    Name       = $it.Name
                    SizeBytes  = $it.Size
                    Size       = (Format-Size -Bytes ([int64]$it.Size))
                    Modified   = $it.Modified
                    Path       = $it.Path
                    GroupKey   = $g.Key
                })
            }
        }
        $rows | Export-Csv -LiteralPath $dlg.FileName -NoTypeInformation -Encoding UTF8
        Set-Status "Exported report: $($dlg.FileName)"
        Show-Info "Report exported to:`n$($dlg.FileName)"
    })

    $btnOpenQuarantine.Add_Click({
        $q = Join-Path ([Environment]::GetFolderPath('Desktop')) 'DupeFinder_Quarantine'
        Ensure-Directory $q
        Start-Process explorer.exe -ArgumentList "`"$q`"" | Out-Null
    })

    $btnCancel.Add_Click({
        $script:CancelRequested = $true
        Set-Status "Cancelling..."
    })

    function Invoke-ActionOnTicked {
        param([string]$Action)
        $ticked = @(Get-TickedItemPaths)
        if ($ticked.Count -eq 0) { Show-Warn "No items ticked. Tick the duplicates you want to act on."; return }
        $group = Get-SelectedGroup
        $kindIsFolder = $false
        if ($group) { $kindIsFolder = ($group.Kind -eq 'Folder') } else { $kindIsFolder = ($cmbMode.SelectedItem.ToString() -eq 'Folders') }

        $confirmMsg = switch ($Action) {
            'Quarantine' { "Move $($ticked.Count) ticked item(s) to the quarantine folder?" }
            'Recycle'    { "Send $($ticked.Count) ticked item(s) to the Recycle Bin?" }
            'Delete'     { "PERMANENTLY delete $($ticked.Count) ticked item(s)? This cannot be undone." }
        }
        $title = if ($Action -eq 'Delete') { 'Confirm permanent delete' } else { 'Confirm action' }
        if (-not (Ask-YesNo $confirmMsg $title)) { return }

        $quarantine = Join-Path ([Environment]::GetFolderPath('Desktop')) 'DupeFinder_Quarantine'
        if ($Action -eq 'Quarantine') { Ensure-Directory $quarantine }

        $removed = New-Object System.Collections.Generic.List[string]
        $errors = New-Object System.Collections.Generic.List[string]
        $i = 0
        foreach ($p in $ticked) {
            $i++
            Set-Status "$Action ($i/$($ticked.Count)): $p"
            Set-Progress ([int](($i / [Math]::Max(1,$ticked.Count)) * 100))
            try {
                if (-not (Test-Path -LiteralPath $p)) {
                    $removed.Add($p) | Out-Null
                    continue
                }
                $isDir = (Get-Item -LiteralPath $p -ErrorAction Stop).PSIsContainer
                switch ($Action) {
                    'Quarantine' {
                        $name = Split-Path -Leaf $p
                        $dest = Get-UniqueDestination -DestinationDir $quarantine -Name $name
                        Move-Item -LiteralPath $p -Destination $dest -Force
                        $removed.Add($p) | Out-Null
                    }
                    'Recycle' {
                        Send-ToRecycleBinSafe -Path $p -IsFolder:$isDir
                        $removed.Add($p) | Out-Null
                    }
                    'Delete' {
                        if ($isDir) { Remove-Item -LiteralPath $p -Recurse -Force }
                        else { Remove-Item -LiteralPath $p -Force }
                        $removed.Add($p) | Out-Null
                    }
                }
            } catch {
                $errors.Add("$p :: $($_.Exception.Message)") | Out-Null
            }
        }

        Remove-PathsFromState -removedPaths $removed.ToArray()
        Set-Progress 0
        if ($errors.Count -gt 0) {
            $msg = "Completed with $($errors.Count) error(s).`n`n" + (($errors | Select-Object -First 8) -join "`n")
            if ($errors.Count -gt 8) { $msg += "`n...and $($errors.Count - 8) more." }
            Show-Warn $msg "Action completed with errors"
            Set-Status "Action completed with errors. Removed $($removed.Count) item(s)."
        } else {
            Set-Status "Done. Removed $($removed.Count) item(s)."
            Show-Info "Action complete. Processed $($removed.Count) item(s)."
        }
    }

    $btnQuarantine.Add_Click({ Invoke-ActionOnTicked -Action 'Quarantine' })
    $btnRecycle.Add_Click({ Invoke-ActionOnTicked -Action 'Recycle' })
    $btnDelete.Add_Click({ Invoke-ActionOnTicked -Action 'Delete' })

    $btnScan.Add_Click({
        try {
            $roots = @(Get-RootsFromUI)
            if ($roots.Count -eq 0) {
                # try to use text box
                $p = $txtFolder.Text.Trim()
                if ($p -and (Test-Path -LiteralPath $p)) { $roots = @($p); [void]$lstRoots.Items.Add($p) }
            }
            if ($roots.Count -eq 0) { Show-Warn "Please select at least one valid folder to scan."; return }

            $mode = $cmbMode.SelectedItem.ToString()
            $preset = $cmbPreset.SelectedItem.ToString()
            $recurse = $chkRecurse.Checked
            $minBytes = [int64]$numMinKb.Value * 1KB
            $extFilters = Parse-Extensions -Text $txtExt.Text

            $script:CancelRequested = $false
            $btnScan.Enabled = $false
            $btnCancel.Enabled = $true
            $lvGroups.Items.Clear()
            $lvItems.Items.Clear()
            $state.Groups = @()
            $countLabel.Text = "Groups: 0 | Wasted: 0 B"
            Set-Progress 0
            Set-Status "Starting scan..."

            $statusCb = { param($t) Set-Status ([string]$t) }
            $progressCb = { param($p) Set-Progress ([int]$p) }

            $resultSets = @()
            if ($mode -eq 'Folders') {
                $resultSets = Find-DuplicateFolders -Roots $roots -Recurse:$recurse -Status $statusCb -Progress $progressCb
            } else {
                $resultSets = Find-DuplicateFiles -Roots $roots -Preset $preset -Recurse:$recurse -MinBytes $minBytes -ExtFilters $extFilters -Status $statusCb -Progress $progressCb
            }

            if ($script:CancelRequested) {
                Set-Status "Scan cancelled."
                Set-Progress 0
                return
            }

            # Build UI model
            $groupsOut = New-Object System.Collections.Generic.List[object]
            foreach ($set in $resultSets) {
                $itemsOut = @()
                foreach ($it in @($set.Items)) {
                    $isDir = $false
                    try { $isDir = $it.PSIsContainer } catch { $isDir = ($set.Kind -eq 'Folder') }
                    if ($isDir) {
                        $size = 0L
                        try {
                            $size = (Get-ChildItem -LiteralPath $it.FullName -File -Recurse -Force -ErrorAction SilentlyContinue | Measure-Object -Property Length -Sum).Sum
                            if (-not $size) { $size = 0L }
                        } catch { $size = 0L }
                        $itemsOut += [PSCustomObject]@{
                            Name     = $it.Name
                            Path     = $it.FullName
                            Size     = [int64]$size
                            Modified = $it.LastWriteTime.ToString('yyyy-MM-dd HH:mm')
                            IsFolder = $true
                        }
                    } else {
                        $itemsOut += [PSCustomObject]@{
                            Name     = $it.Name
                            Path     = $it.FullName
                            Size     = [int64]$it.Length
                            Modified = $it.LastWriteTime.ToString('yyyy-MM-dd HH:mm')
                            IsFolder = $false
                        }
                    }
                }
                if ($itemsOut.Count -lt 2) { continue }
                # sort items (newest first for convenience)
                $itemsOut = @($itemsOut | Sort-Object @{Expression={ $_.Modified }; Descending=$true }, @{Expression={$_.Path}; Ascending=$true })
                $sizeEach = [int64]$itemsOut[0].Size
                $wasted = [int64]($sizeEach * ([Math]::Max(0, $itemsOut.Count - 1)))
                $groupsOut.Add([PSCustomObject]@{
                    Key      = $set.Key
                    Kind     = $set.Kind
                    Items    = $itemsOut
                    SizeEach = $sizeEach
                    Wasted   = $wasted
                }) | Out-Null
            }

            # Sort groups by wasted desc
            $state.Groups = @($groupsOut | Sort-Object @{Expression={$_.Wasted}; Descending=$true}, @{Expression={$_.Items.Count}; Descending=$true})
            Refresh-GroupsView
            if ($lvGroups.Items.Count -gt 0) { $lvGroups.Items[0].Selected = $true; $lvGroups.Select() }
            Set-Progress 100

            $totalWasted = ($state.Groups | Measure-Object -Property Wasted -Sum).Sum
            if (-not $totalWasted) { $totalWasted = 0 }
            if ($state.Groups.Count -eq 0) {
                Set-Status "Scan complete. No duplicates found."
                Show-Info "No duplicates found with the current settings."
            } else {
                Set-Status "Scan complete. Found $($state.Groups.Count) duplicate group(s)."
            }
        } catch {
            Show-ErrorBox "Scan failed: $($_.Exception.Message)"
            Set-Status "Error: $($_.Exception.Message)"
        } finally {
            $btnScan.Enabled = $true
            $btnCancel.Enabled = $false
            $script:CancelRequested = $false
        }
    })

    # Mode-dependent initial state
    $cmbPreset.Enabled = $true
    $txtExt.Enabled = $true
    $numMinKb.Enabled = $true

    return $form
}

# Run
$form = New-DupeFinderForm
[System.Windows.Forms.Application]::EnableVisualStyles()
[System.Windows.Forms.Application]::Run($form)
