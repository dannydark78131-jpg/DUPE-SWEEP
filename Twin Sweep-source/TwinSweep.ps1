<# 
.SYNOPSIS
    TwinSweep - Fast, safe duplicate file & folder finder for Windows.
.DESCRIPTION
    Scans selected folders for duplicate files or folders using smart presets.
    Runs scans in a background runspace to keep the UI responsive under load.
    Provides safe actions for managing duplicates (quarantine, recycle bin, export).
.NOTES
    Name: TwinSweep
    Run:  powershell -ExecutionPolicy Bypass -STA -File .\TwinSweep.ps1
    No-shell launch: use TwinSweep.vbs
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
    Start-Process -FilePath 'powershell.exe' -WindowStyle Hidden -ArgumentList $argsList | Out-Null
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
    param([int64]$Bytes)
    if ($Bytes -ge 1GB) { return '{0:N2} GB' -f ($Bytes / 1GB) }
    if ($Bytes -ge 1MB) { return '{0:N2} MB' -f ($Bytes / 1MB) }
    if ($Bytes -ge 1KB) { return '{0:N2} KB' -f ($Bytes / 1KB) }
    return "$Bytes B"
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

function Show-Info { param([string]$Message, [string]$Title='TwinSweep') [System.Windows.Forms.MessageBox]::Show($Message,$Title,'OK','Information') | Out-Null }
function Show-Warn { param([string]$Message, [string]$Title='TwinSweep') [System.Windows.Forms.MessageBox]::Show($Message,$Title,'OK','Warning') | Out-Null }
function Show-ErrorBox { param([string]$Message, [string]$Title='TwinSweep') [System.Windows.Forms.MessageBox]::Show($Message,$Title,'OK','Error') | Out-Null }
function Ask-YesNo { param([string]$Message, [string]$Title='TwinSweep') return ([System.Windows.Forms.MessageBox]::Show($Message,$Title,'YesNo','Question') -eq 'Yes') }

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
# Background scan scriptblock (runs in runspace)
# -----------------------------
$script:ScanScript = {
    param($Roots, $Mode, $Preset, $Recurse, $MinBytes, $ExtFilters, $Sync)

    function LHashBytes([byte[]]$Bytes, [int]$Count) {
        $sha = [System.Security.Cryptography.SHA256]::Create()
        try { return ([BitConverter]::ToString($sha.ComputeHash($Bytes,0,$Count))).Replace('-','') } finally { $sha.Dispose() }
    }
    function LPartialHash([string]$Path, [int]$BytesToRead = 65536) {
        try {
            $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
            try {
                $len = [int][Math]::Min([int64]$BytesToRead, $fs.Length)
                if ($len -le 0) { return 'EMPTY' }
                $buf = New-Object byte[] $len
                $read = $fs.Read($buf, 0, $len)
                if ($read -le 0) { return 'EMPTY' }
                return (LHashBytes -Bytes $buf -Count $read)
            } finally { $fs.Dispose() }
        } catch { return $null }
    }
    function LFullHash([string]$Path) {
        try { return (Get-FileHash -LiteralPath $Path -Algorithm SHA256 -ErrorAction Stop).Hash } catch { return $null }
    }
    function LFolderSig([string]$FolderPath) {
        try {
            $files = @(Get-ChildItem -LiteralPath $FolderPath -File -Recurse -Force -ErrorAction SilentlyContinue | Sort-Object FullName)
            if (-not $files -or $files.Count -eq 0) { return $null }
            $base = (Resolve-Path -LiteralPath $FolderPath).Path.TrimEnd('\')
            $sb = New-Object System.Text.StringBuilder
            $total = [int64]0
            foreach ($f in $files) {
                $rel = $f.FullName.Substring($base.Length).TrimStart('\').ToLowerInvariant()
                $ph = LPartialHash -Path $f.FullName -BytesToRead 32768
                $total += [int64]$f.Length
                [void]$sb.AppendLine("$rel|$($f.Length)|$ph")
            }
            $bytes = [System.Text.Encoding]::UTF8.GetBytes($sb.ToString())
            $manifest = LHashBytes -Bytes $bytes -Count $bytes.Length
            return "FOLDER|$manifest|$($files.Count)|$total"
        } catch { return $null }
    }
    function LExtMatch([string]$Name, [string[]]$Filters) {
        if (-not $Filters -or $Filters.Count -eq 0) { return $true }
        $ext = [System.IO.Path]::GetExtension($Name).TrimStart('.').ToLowerInvariant()
        return $Filters -contains $ext
    }
    function LSeed([object]$File, [string]$Preset) {
        switch ($Preset) {
            'Quick (Name + Size)'      { return "NAMESIZE|$($File.Name.ToLowerInvariant())|$($File.Length)" }
            'Name Only (Loose)'         { return "NAME|$($File.Name.ToLowerInvariant())" }
            'Standard (Size + SHA256)'  { return "SIZE|$($File.Length)" }
            'Thorough (Full SHA256)'    { return "ALL" }
            default                     { return "SIZE|$($File.Length)" }
        }
    }
    function SetStatus([string]$t) { $Sync.Status = $t }
    function SetProgress([int]$p) { if ($p -lt 0) { $p = 0 }; if ($p -gt 100) { $p = 100 }; $Sync.Progress = $p }
    function Cancelled() { return [bool]$Sync.CancelRequested }

    try {
        $resultSets = New-Object System.Collections.Generic.List[object]

        if ($Mode -eq 'Folders') {
            $folders = New-Object System.Collections.Generic.List[object]
            foreach ($root in @($Roots)) {
                if (Cancelled) { $Sync.Status = 'Cancelled.'; $Sync.Done = $true; return }
                if (-not (Test-Path -LiteralPath $root)) { continue }
                SetStatus "Scanning folders in: $root"
                $gci = @{ LiteralPath = $root; Directory = $true; Force = $true; ErrorAction = 'SilentlyContinue' }
                if ($Recurse) { $gci.Recurse = $true }
                foreach ($it in @(Get-ChildItem @gci)) {
                    if (Cancelled) { $Sync.Status = 'Cancelled.'; $Sync.Done = $true; return }
                    $folders.Add($it) | Out-Null
                    # light throttling for huge trees
                    if (($folders.Count % 500) -eq 0) { SetStatus "Scanning folders... $($folders.Count) found" }
                }
            }
            $map = @{}
            $total = [Math]::Max(1, $folders.Count)
            $i = 0
            foreach ($dir in $folders) {
                $i++
                if (Cancelled) { $Sync.Status = 'Cancelled.'; $Sync.Done = $true; return }
                if (($i % 5) -eq 0 -or $i -eq $total) {
                    SetProgress ([int](($i / $total) * 100))
                    SetStatus "Fingerprinting folder ($i/$total): $($dir.Name)"
                }
                $sig = LFolderSig -FolderPath $dir.FullName
                if (-not $sig) { continue }
                if (-not $map.ContainsKey($sig)) { $map[$sig] = New-Object System.Collections.Generic.List[object] }
                $map[$sig].Add($dir) | Out-Null
            }
            foreach ($k in @($map.Keys)) {
                if ($map[$k].Count -gt 1) { $resultSets.Add([PSCustomObject]@{ Key=$k; Kind='Folder'; Items=@($map[$k]) }) | Out-Null }
            }
        }
        else {
            $all = New-Object System.Collections.Generic.List[object]
            foreach ($root in @($Roots)) {
                if (Cancelled) { $Sync.Status = 'Cancelled.'; $Sync.Done = $true; return }
                if (-not (Test-Path -LiteralPath $root)) { continue }
                SetStatus "Scanning files in: $root"
                $gci = @{ LiteralPath = $root; File = $true; Force = $true; ErrorAction = 'SilentlyContinue' }
                if ($Recurse) { $gci.Recurse = $true }
                foreach ($it in @(Get-ChildItem @gci)) {
                    if (Cancelled) { $Sync.Status = 'Cancelled.'; $Sync.Done = $true; return }
                    if ([int64]$it.Length -lt [int64]$MinBytes) { continue }
                    if (-not (LExtMatch -Name $it.Name -Filters $ExtFilters)) { continue }
                    $all.Add($it) | Out-Null
                    if (($all.Count % 1000) -eq 0) { SetStatus "Scanning files... $($all.Count) matched" }
                }
            }

            SetStatus "Grouping $($all.Count) files..."
            $groups = @{}
            foreach ($f in $all) {
                if (Cancelled) { $Sync.Status = 'Cancelled.'; $Sync.Done = $true; return }
                $key = LSeed -File $f -Preset $Preset
                if (-not $groups.ContainsKey($key)) { $groups[$key] = New-Object System.Collections.Generic.List[object] }
                $groups[$key].Add($f) | Out-Null
            }

            $keys = @($groups.Keys)
            $idx = 0
            $totalKeys = [Math]::Max(1, $keys.Count)
            foreach ($k in $keys) {
                $idx++
                if (Cancelled) { $Sync.Status = 'Cancelled.'; $Sync.Done = $true; return }
                $bucket = $groups[$k]
                if ($bucket.Count -lt 2) { continue }
                if (($idx % 10) -eq 0 -or $idx -eq $totalKeys) { SetProgress ([int](($idx / $totalKeys) * 100)) }

                if ($Preset -eq 'Quick (Name + Size)' -or $Preset -eq 'Name Only (Loose)') {
                    $resultSets.Add([PSCustomObject]@{ Key=$k; Kind='File'; Items=@($bucket) }) | Out-Null
                    continue
                }

                $hashBuckets = @{}
                $j = 0
                $countInBucket = $bucket.Count
                foreach ($f in $bucket) {
                    $j++
                    if (Cancelled) { $Sync.Status = 'Cancelled.'; $Sync.Done = $true; return }
                    if (($j % 5) -eq 0 -or $j -eq $countInBucket) { SetStatus "Hashing ($j/$countInBucket): $($f.Name)" }
                    if ($Preset -eq 'Standard (Size + SHA256)') {
                        $ph = LPartialHash -Path $f.FullName -BytesToRead 65536
                        if ($null -eq $ph) { continue }
                        $pKey = "P|$($f.Length)|$ph"
                        if (-not $hashBuckets.ContainsKey($pKey)) { $hashBuckets[$pKey] = New-Object System.Collections.Generic.List[object] }
                        $hashBuckets[$pKey].Add($f) | Out-Null
                    } else {
                        $fh = LFullHash -Path $f.FullName
                        if ($null -eq $fh) { continue }
                        $hKey = "H|$fh"
                        if (-not $hashBuckets.ContainsKey($hKey)) { $hashBuckets[$hKey] = New-Object System.Collections.Generic.List[object] }
                        $hashBuckets[$hKey].Add($f) | Out-Null
                    }
                }

                if ($Preset -eq 'Standard (Size + SHA256)') {
                    foreach ($pk in @($hashBuckets.Keys)) {
                        $pb = $hashBuckets[$pk]
                        if ($pb.Count -lt 2) { continue }
                        $full = @{}
                        foreach ($f in $pb) {
                            if (Cancelled) { $Sync.Status = 'Cancelled.'; $Sync.Done = $true; return }
                            $fh = LFullHash -Path $f.FullName
                            if ($null -eq $fh) { continue }
                            $hKey = "H|$fh"
                            if (-not $full.ContainsKey($hKey)) { $full[$hKey] = New-Object System.Collections.Generic.List[object] }
                            $full[$hKey].Add($f) | Out-Null
                        }
                        foreach ($hk in @($full.Keys)) {
                            if ($full[$hk].Count -gt 1) { $resultSets.Add([PSCustomObject]@{ Key=$hk; Kind='File'; Items=@($full[$hk]) }) | Out-Null }
                        }
                    }
                } else {
                    foreach ($hk in @($hashBuckets.Keys)) {
                        if ($hashBuckets[$hk].Count -gt 1) { $resultSets.Add([PSCustomObject]@{ Key=$hk; Kind='File'; Items=@($hashBuckets[$hk]) }) | Out-Null }
                    }
                }
            }
        }

        # Build lightweight UI results
        $uiGroups = New-Object System.Collections.Generic.List[object]
        foreach ($set in $resultSets) {
            $itemsOut = New-Object System.Collections.Generic.List[object]
            foreach ($it in @($set.Items)) {
                $isDir = $false
                try { $isDir = [bool]$it.PSIsContainer } catch { $isDir = ($set.Kind -eq 'Folder') }
                if ($isDir) {
                    $size = [int64]0
                    try {
                        $sum = (Get-ChildItem -LiteralPath $it.FullName -File -Recurse -Force -ErrorAction SilentlyContinue | Measure-Object -Property Length -Sum).Sum
                        if ($null -ne $sum) { $size = [int64]$sum }
                    } catch { $size = [int64]0 }
                    $itemsOut.Add([PSCustomObject]@{
                        Name = $it.Name
                        Path = $it.FullName
                        Size = $size
                        Modified = $it.LastWriteTime.ToString('yyyy-MM-dd HH:mm')
                        IsFolder = $true
                    }) | Out-Null
                } else {
                    $itemsOut.Add([PSCustomObject]@{
                        Name = $it.Name
                        Path = $it.FullName
                        Size = [int64]$it.Length
                        Modified = $it.LastWriteTime.ToString('yyyy-MM-dd HH:mm')
                        IsFolder = $false
                    }) | Out-Null
                }
            }
            $arr = @($itemsOut | Sort-Object @{Expression={$_.Modified};Descending=$true}, @{Expression={$_.Path};Ascending=$true})
            if ($arr.Count -lt 2) { continue }
            $sizeEach = [int64]$arr[0].Size
            $wasted = [int64]($sizeEach * ([Math]::Max(0, $arr.Count - 1)))
            $uiGroups.Add([PSCustomObject]@{
                Key = $set.Key
                Kind = $set.Kind
                Items = $arr
                SizeEach = $sizeEach
                Wasted = $wasted
            }) | Out-Null
        }

        $final = @($uiGroups | Sort-Object @{Expression={$_.Wasted};Descending=$true}, @{Expression={$_.Items.Count};Descending=$true})
        $Sync.Results = $final
        $Sync.Progress = 100
        $Sync.Status = "Scan complete. Found $($final.Count) duplicate group(s)."
        $Sync.Done = $true
        $Sync.Cancelled = [bool]$Sync.CancelRequested
    }
    catch {
        $Sync.Error = $_.Exception.Message
        $Sync.Status = "Error: $($_.Exception.Message)"
        $Sync.Done = $true
    }
}# -----------------------------
# GUI
# -----------------------------
function New-TwinSweepForm {
    # Bind UI to script scope for event handlers
    $script:UI = @{}
    $script:UI.form = New-Object System.Windows.Forms.Form
    $script:UI.form.Text = "TwinSweep - Duplicate File & Folder Finder"
    $script:UI.form.StartPosition = 'CenterScreen'
    $script:UI.form.Size = New-Object System.Drawing.Size(1200, 780)
    $script:UI.form.MinimumSize = New-Object System.Drawing.Size(1000, 660)
    $script:UI.form.BackColor = [System.Drawing.Color]::FromArgb(245,247,250)
    $script:UI.form.Font = New-Object System.Drawing.Font('Segoe UI', 9)

    # Icon (optional)
    $iconPath = Join-Path $PSScriptRoot 'TwinSweep.ico'
    if (Test-Path -LiteralPath $iconPath) {
        try { $script:UI.form.Icon = New-Object System.Drawing.Icon($iconPath) } catch {}
    }

    $script:UI.header = New-Object System.Windows.Forms.Panel
    $script:UI.header.Dock = 'Top'
    $script:UI.header.Height = 74
    $script:UI.header.BackColor = [System.Drawing.Color]::FromArgb(24, 52, 88)
    $script:UI.form.Controls.Add($script:UI.header)

    $script:UI.title = New-Object System.Windows.Forms.Label
    $script:UI.title.Text = "TwinSweep"
    $script:UI.title.ForeColor = [System.Drawing.Color]::White
    $script:UI.title.Font = New-Object System.Drawing.Font('Segoe UI Semibold', 22, [System.Drawing.FontStyle]::Bold)
    $script:UI.title.AutoSize = $true
    $script:UI.title.Location = New-Object System.Drawing.Point(16, 8)
    $script:UI.header.Controls.Add($script:UI.title)

    $script:UI.subtitle = New-Object System.Windows.Forms.Label
    $script:UI.subtitle.Text = "Smart duplicate cleanup for files and folders - fast scan, safe actions."
    $script:UI.subtitle.ForeColor = [System.Drawing.Color]::FromArgb(210, 225, 245)
    $script:UI.subtitle.Font = New-Object System.Drawing.Font('Segoe UI', 10)
    $script:UI.subtitle.AutoSize = $true
    $script:UI.subtitle.Location = New-Object System.Drawing.Point(18, 45)
    $script:UI.header.Controls.Add($script:UI.subtitle)

    $script:UI.top = New-Object System.Windows.Forms.Panel
    $script:UI.top.Dock = 'Top'
    $script:UI.top.Height = 155
    $script:UI.top.Padding = New-Object System.Windows.Forms.Padding(10)
    $script:UI.top.BackColor = [System.Drawing.Color]::FromArgb(250,251,253)
    $script:UI.form.Controls.Add($script:UI.top)

    $script:UI.lblFolder = New-Object System.Windows.Forms.Label
    $script:UI.lblFolder.Text = "Scan folder:"
    $script:UI.lblFolder.Location = New-Object System.Drawing.Point(12, 15)
    $script:UI.lblFolder.AutoSize = $true
    $script:UI.top.Controls.Add($script:UI.lblFolder)

    $script:UI.txtFolder = New-Object System.Windows.Forms.TextBox
    $script:UI.txtFolder.Location = New-Object System.Drawing.Point(95, 12)
    $script:UI.txtFolder.Size = New-Object System.Drawing.Size(640, 24)
    $script:UI.txtFolder.Anchor = 'Top,Left,Right'
    $defaultPath = if ($InitialPath -and (Test-Path -LiteralPath $InitialPath)) { $InitialPath } else { Get-DefaultScanPath }
    $script:UI.txtFolder.Text = $defaultPath
    $script:UI.top.Controls.Add($script:UI.txtFolder)

    $script:UI.btnBrowse = New-Object System.Windows.Forms.Button
    $script:UI.btnBrowse.Text = "Browse..."
    $script:UI.btnBrowse.Location = New-Object System.Drawing.Point(745, 10)
    $script:UI.btnBrowse.Size = New-Object System.Drawing.Size(90, 28)
    $script:UI.btnBrowse.Anchor = 'Top,Right'
    $script:UI.top.Controls.Add($script:UI.btnBrowse)

    $script:UI.btnAddFolder = New-Object System.Windows.Forms.Button
    $script:UI.btnAddFolder.Text = "Add to List"
    $script:UI.btnAddFolder.Location = New-Object System.Drawing.Point(840, 10)
    $script:UI.btnAddFolder.Size = New-Object System.Drawing.Size(90, 28)
    $script:UI.btnAddFolder.Anchor = 'Top,Right'
    $script:UI.top.Controls.Add($script:UI.btnAddFolder)

    $script:UI.btnRemoveFolder = New-Object System.Windows.Forms.Button
    $script:UI.btnRemoveFolder.Text = "Remove"
    $script:UI.btnRemoveFolder.Location = New-Object System.Drawing.Point(935, 10)
    $script:UI.btnRemoveFolder.Size = New-Object System.Drawing.Size(80, 28)
    $script:UI.btnRemoveFolder.Anchor = 'Top,Right'
    $script:UI.top.Controls.Add($script:UI.btnRemoveFolder)

    $script:UI.btnClearRoots = New-Object System.Windows.Forms.Button
    $script:UI.btnClearRoots.Text = "Clear"
    $script:UI.btnClearRoots.Location = New-Object System.Drawing.Point(1020, 10)
    $script:UI.btnClearRoots.Size = New-Object System.Drawing.Size(60, 28)
    $script:UI.btnClearRoots.Anchor = 'Top,Right'
    $script:UI.top.Controls.Add($script:UI.btnClearRoots)

    $script:UI.lblRoots = New-Object System.Windows.Forms.Label
    $script:UI.lblRoots.Text = "Folders to scan (add multiple):"
    $script:UI.lblRoots.Location = New-Object System.Drawing.Point(12, 45)
    $script:UI.lblRoots.AutoSize = $true
    $script:UI.top.Controls.Add($script:UI.lblRoots)

    $script:UI.lstRoots = New-Object System.Windows.Forms.ListBox
    $script:UI.lstRoots.Location = New-Object System.Drawing.Point(15, 65)
    $script:UI.lstRoots.Size = New-Object System.Drawing.Size(720, 75)
    $script:UI.lstRoots.Anchor = 'Top,Left,Right'
    $script:UI.lstRoots.IntegralHeight = $false
    [void]$script:UI.lstRoots.Items.Add($defaultPath)
    $script:UI.top.Controls.Add($script:UI.lstRoots)

    $script:UI.grp = New-Object System.Windows.Forms.GroupBox
    $script:UI.grp.Text = "Scan options"
    $script:UI.grp.Location = New-Object System.Drawing.Point(745, 45)
    $script:UI.grp.Size = New-Object System.Drawing.Size(425, 98)
    $script:UI.grp.Anchor = 'Top,Right'
    $script:UI.top.Controls.Add($script:UI.grp)

    $script:UI.lblMode = New-Object System.Windows.Forms.Label
    $script:UI.lblMode.Text = "Mode:"
    $script:UI.lblMode.Location = New-Object System.Drawing.Point(10, 22)
    $script:UI.lblMode.AutoSize = $true
    $script:UI.grp.Controls.Add($script:UI.lblMode)

    $script:UI.cmbMode = New-Object System.Windows.Forms.ComboBox
    $script:UI.cmbMode.DropDownStyle = 'DropDownList'
    $script:UI.cmbMode.Location = New-Object System.Drawing.Point(58, 18)
    $script:UI.cmbMode.Size = New-Object System.Drawing.Size(120, 24)
    [void]$script:UI.cmbMode.Items.AddRange(@('Files','Folders'))
    $script:UI.cmbMode.SelectedIndex = 0
    $script:UI.grp.Controls.Add($script:UI.cmbMode)

    $script:UI.lblPreset = New-Object System.Windows.Forms.Label
    $script:UI.lblPreset.Text = "Preset:"
    $script:UI.lblPreset.Location = New-Object System.Drawing.Point(190, 22)
    $script:UI.lblPreset.AutoSize = $true
    $script:UI.grp.Controls.Add($script:UI.lblPreset)

    $script:UI.cmbPreset = New-Object System.Windows.Forms.ComboBox
    $script:UI.cmbPreset.DropDownStyle = 'DropDownList'
    $script:UI.cmbPreset.Location = New-Object System.Drawing.Point(238, 18)
    $script:UI.cmbPreset.Size = New-Object System.Drawing.Size(175, 24)
    [void]$script:UI.cmbPreset.Items.AddRange(@(
        'Standard (Size + SHA256)',
        'Quick (Name + Size)',
        'Thorough (Full SHA256)',
        'Name Only (Loose)'
    ))
    $script:UI.cmbPreset.SelectedIndex = 0
    $script:UI.grp.Controls.Add($script:UI.cmbPreset)

    $script:UI.chkRecurse = New-Object System.Windows.Forms.CheckBox
    $script:UI.chkRecurse.Text = "Include subfolders"
    $script:UI.chkRecurse.Location = New-Object System.Drawing.Point(12, 48)
    $script:UI.chkRecurse.AutoSize = $true
    $script:UI.chkRecurse.Checked = $true
    $script:UI.grp.Controls.Add($script:UI.chkRecurse)

    $script:UI.lblMin = New-Object System.Windows.Forms.Label
    $script:UI.lblMin.Text = "Min size (KB):"
    $script:UI.lblMin.Location = New-Object System.Drawing.Point(150, 50)
    $script:UI.lblMin.AutoSize = $true
    $script:UI.grp.Controls.Add($script:UI.lblMin)

    $script:UI.numMinKb = New-Object System.Windows.Forms.NumericUpDown
    $script:UI.numMinKb.Location = New-Object System.Drawing.Point(235, 47)
    $script:UI.numMinKb.Size = New-Object System.Drawing.Size(75, 24)
    $script:UI.numMinKb.Maximum = 1048576
    $script:UI.numMinKb.Value = 0
    $script:UI.grp.Controls.Add($script:UI.numMinKb)

    $script:UI.lblExt = New-Object System.Windows.Forms.Label
    $script:UI.lblExt.Text = "Ext filter:"
    $script:UI.lblExt.Location = New-Object System.Drawing.Point(12, 74)
    $script:UI.lblExt.AutoSize = $true
    $script:UI.grp.Controls.Add($script:UI.lblExt)

    $script:UI.txtExt = New-Object System.Windows.Forms.TextBox
    $script:UI.txtExt.Location = New-Object System.Drawing.Point(70, 71)
    $script:UI.txtExt.Size = New-Object System.Drawing.Size(343, 22)
    $script:UI.txtExt.Anchor = 'Top,Left,Right'
    $script:UI.grp.Controls.Add($script:UI.txtExt)
    $script:UI.toolTip = New-Object System.Windows.Forms.ToolTip
    $script:UI.toolTip.SetToolTip($script:UI.txtExt, "Optional. Examples: jpg,png  or  pdf;docx  (blank = all files)")

    $script:UI.split = New-Object System.Windows.Forms.SplitContainer
    $script:UI.split.Dock = 'Fill'
    $script:UI.split.Orientation = 'Vertical'
    $script:UI.split.SplitterDistance = 440
    $script:UI.split.BackColor = [System.Drawing.Color]::FromArgb(220,225,230)
    $script:UI.form.Controls.Add($script:UI.split)

    $script:UI.grpGroups = New-Object System.Windows.Forms.GroupBox
    $script:UI.grpGroups.Text = "Duplicate groups"
    $script:UI.grpGroups.Dock = 'Fill'
    $script:UI.grpGroups.Padding = New-Object System.Windows.Forms.Padding(8)
    $script:UI.split.Panel1.Controls.Add($script:UI.grpGroups)

    $script:UI.lvGroups = New-Object System.Windows.Forms.ListView
    $script:UI.lvGroups.Dock = 'Fill'
    $script:UI.lvGroups.View = 'Details'
    $script:UI.lvGroups.FullRowSelect = $true
    $script:UI.lvGroups.MultiSelect = $false
    $script:UI.lvGroups.HideSelection = $false
    $script:UI.lvGroups.GridLines = $true
    [void]$script:UI.lvGroups.Columns.Add("Group", 250)
    [void]$script:UI.lvGroups.Columns.Add("Items", 60)
    [void]$script:UI.lvGroups.Columns.Add("Size Each", 90)
    [void]$script:UI.lvGroups.Columns.Add("Wasted", 100)
    $script:UI.grpGroups.Controls.Add($script:UI.lvGroups)

    $script:UI.grpItems = New-Object System.Windows.Forms.GroupBox
    $script:UI.grpItems.Text = "Items in selected group (tick items to act on)"
    $script:UI.grpItems.Dock = 'Fill'
    $script:UI.grpItems.Padding = New-Object System.Windows.Forms.Padding(8)
    $script:UI.split.Panel2.Controls.Add($script:UI.grpItems)

    $script:UI.lvItems = New-Object System.Windows.Forms.ListView
    $script:UI.lvItems.Dock = 'Fill'
    $script:UI.lvItems.View = 'Details'
    $script:UI.lvItems.FullRowSelect = $true
    $script:UI.lvItems.MultiSelect = $true
    $script:UI.lvItems.HideSelection = $false
    $script:UI.lvItems.CheckBoxes = $true
    $script:UI.lvItems.GridLines = $true
    [void]$script:UI.lvItems.Columns.Add("Name", 240)
    [void]$script:UI.lvItems.Columns.Add("Size", 90)
    [void]$script:UI.lvItems.Columns.Add("Modified", 130)
    [void]$script:UI.lvItems.Columns.Add("Path", 560)
    $script:UI.grpItems.Controls.Add($script:UI.lvItems)

    $script:UI.bottom = New-Object System.Windows.Forms.Panel
    $script:UI.bottom.Dock = 'Bottom'
    $script:UI.bottom.Height = 135
    $script:UI.bottom.Padding = New-Object System.Windows.Forms.Padding(10)
    $script:UI.bottom.BackColor = [System.Drawing.Color]::FromArgb(250,251,253)
    $script:UI.form.Controls.Add($script:UI.bottom)

    $script:UI.btnScan = New-Object System.Windows.Forms.Button
    $script:UI.btnScan.Text = "Scan for Duplicates"
    $script:UI.btnScan.Location = New-Object System.Drawing.Point(12, 10)
    $script:UI.btnScan.Size = New-Object System.Drawing.Size(150, 32)
    $script:UI.btnScan.BackColor = [System.Drawing.Color]::FromArgb(40, 120, 80)
    $script:UI.btnScan.ForeColor = [System.Drawing.Color]::White
    $script:UI.btnScan.FlatStyle = 'Flat'
    $script:UI.bottom.Controls.Add($script:UI.btnScan)

    $script:UI.btnCancel = New-Object System.Windows.Forms.Button
    $script:UI.btnCancel.Text = "Cancel"
    $script:UI.btnCancel.Location = New-Object System.Drawing.Point(170, 10)
    $script:UI.btnCancel.Size = New-Object System.Drawing.Size(80, 32)
    $script:UI.btnCancel.Enabled = $false
    $script:UI.bottom.Controls.Add($script:UI.btnCancel)

    $script:UI.btnKeepNewest = New-Object System.Windows.Forms.Button
    $script:UI.btnKeepNewest.Text = "Keep Newest (tick others)"
    $script:UI.btnKeepNewest.Location = New-Object System.Drawing.Point(270, 10)
    $script:UI.btnKeepNewest.Size = New-Object System.Drawing.Size(170, 32)
    $script:UI.bottom.Controls.Add($script:UI.btnKeepNewest)

    $script:UI.btnKeepOldest = New-Object System.Windows.Forms.Button
    $script:UI.btnKeepOldest.Text = "Keep Oldest"
    $script:UI.btnKeepOldest.Location = New-Object System.Drawing.Point(445, 10)
    $script:UI.btnKeepOldest.Size = New-Object System.Drawing.Size(100, 32)
    $script:UI.bottom.Controls.Add($script:UI.btnKeepOldest)

    $script:UI.btnKeepShortest = New-Object System.Windows.Forms.Button
    $script:UI.btnKeepShortest.Text = "Keep Shortest Path"
    $script:UI.btnKeepShortest.Location = New-Object System.Drawing.Point(550, 10)
    $script:UI.btnKeepShortest.Size = New-Object System.Drawing.Size(130, 32)
    $script:UI.bottom.Controls.Add($script:UI.btnKeepShortest)

    $script:UI.btnInvert = New-Object System.Windows.Forms.Button
    $script:UI.btnInvert.Text = "Invert Ticks"
    $script:UI.btnInvert.Location = New-Object System.Drawing.Point(685, 10)
    $script:UI.btnInvert.Size = New-Object System.Drawing.Size(90, 32)
    $script:UI.bottom.Controls.Add($script:UI.btnInvert)

    $script:UI.btnUntick = New-Object System.Windows.Forms.Button
    $script:UI.btnUntick.Text = "Untick All"
    $script:UI.btnUntick.Location = New-Object System.Drawing.Point(780, 10)
    $script:UI.btnUntick.Size = New-Object System.Drawing.Size(80, 32)
    $script:UI.bottom.Controls.Add($script:UI.btnUntick)

    $script:UI.btnQuarantine = New-Object System.Windows.Forms.Button
    $script:UI.btnQuarantine.Text = "Move Ticked to Quarantine"
    $script:UI.btnQuarantine.Location = New-Object System.Drawing.Point(12, 50)
    $script:UI.btnQuarantine.Size = New-Object System.Drawing.Size(180, 30)
    $script:UI.bottom.Controls.Add($script:UI.btnQuarantine)

    $script:UI.btnRecycle = New-Object System.Windows.Forms.Button
    $script:UI.btnRecycle.Text = "Send Ticked to Recycle Bin"
    $script:UI.btnRecycle.Location = New-Object System.Drawing.Point(200, 50)
    $script:UI.btnRecycle.Size = New-Object System.Drawing.Size(180, 30)
    $script:UI.bottom.Controls.Add($script:UI.btnRecycle)

    $script:UI.btnDelete = New-Object System.Windows.Forms.Button
    $script:UI.btnDelete.Text = "Delete Ticked Permanently"
    $script:UI.btnDelete.Location = New-Object System.Drawing.Point(388, 50)
    $script:UI.btnDelete.Size = New-Object System.Drawing.Size(175, 30)
    $script:UI.btnDelete.ForeColor = [System.Drawing.Color]::DarkRed
    $script:UI.bottom.Controls.Add($script:UI.btnDelete)

    $script:UI.btnOpen = New-Object System.Windows.Forms.Button
    $script:UI.btnOpen.Text = "Open Location"
    $script:UI.btnOpen.Location = New-Object System.Drawing.Point(571, 50)
    $script:UI.btnOpen.Size = New-Object System.Drawing.Size(110, 30)
    $script:UI.bottom.Controls.Add($script:UI.btnOpen)

    $script:UI.btnCopy = New-Object System.Windows.Forms.Button
    $script:UI.btnCopy.Text = "Copy Paths"
    $script:UI.btnCopy.Location = New-Object System.Drawing.Point(686, 50)
    $script:UI.btnCopy.Size = New-Object System.Drawing.Size(90, 30)
    $script:UI.bottom.Controls.Add($script:UI.btnCopy)

    $script:UI.btnExport = New-Object System.Windows.Forms.Button
    $script:UI.btnExport.Text = "Export Report (CSV)"
    $script:UI.btnExport.Location = New-Object System.Drawing.Point(781, 50)
    $script:UI.btnExport.Size = New-Object System.Drawing.Size(140, 30)
    $script:UI.bottom.Controls.Add($script:UI.btnExport)

    $script:UI.btnOpenQuarantine = New-Object System.Windows.Forms.Button
    $script:UI.btnOpenQuarantine.Text = "Open Quarantine Folder"
    $script:UI.btnOpenQuarantine.Location = New-Object System.Drawing.Point(930, 50)
    $script:UI.btnOpenQuarantine.Size = New-Object System.Drawing.Size(160, 30)
    $script:UI.btnOpenQuarantine.Anchor = 'Top,Right'
    $script:UI.bottom.Controls.Add($script:UI.btnOpenQuarantine)

    $script:UI.status = New-Object System.Windows.Forms.StatusStrip
    $script:UI.status.SizingGrip = $false
    $script:UI.statusLabel = New-Object System.Windows.Forms.ToolStripStatusLabel
    $script:UI.statusLabel.Text = "Ready."
    $script:UI.statusLabel.Spring = $true
    $script:UI.statusLabel.TextAlign = 'MiddleLeft'
    $script:UI.progress = New-Object System.Windows.Forms.ToolStripProgressBar
    $script:UI.progress.Width = 220
    $script:UI.progress.Minimum = 0
    $script:UI.progress.Maximum = 100
    $script:UI.progress.Value = 0
    $script:UI.countLabel = New-Object System.Windows.Forms.ToolStripStatusLabel
    $script:UI.countLabel.Text = "Groups: 0 | Wasted: 0 B"
    [void]$script:UI.status.Items.Add($script:UI.statusLabel)
    [void]$script:UI.status.Items.Add($script:UI.progress)
    [void]$script:UI.status.Items.Add($script:UI.countLabel)
    $script:UI.form.Controls.Add($script:UI.status)

    $script:UI = @{}; $script:State = @{
        Groups = @()
        ScanTimer = $null
        ScanPowerShell = $null
        ScanHandle = $null
        ScanRunspace = $null
        ScanSync = $null
        Busy = $false
    }

    function script:Set-Status([string]$text) { $script:UI.statusLabel.Text = $text }
    function script:Set-Progress([int]$pct) { if ($pct -lt 0) { $pct = 0 }; if ($pct -gt 100) { $pct = 100 }; $script:UI.progress.Value = $pct }

    function script:Get-RootsFromUI {
        $roots = @()
        foreach ($item in $script:UI.lstRoots.Items) { if ($item -and (Test-Path -LiteralPath "$item")) { $roots += "$item" } }
        return @($roots | Select-Object -Unique)
    }

    function script:Refresh-GroupsView {
        $script:UI.lvGroups.BeginUpdate()
        $script:UI.lvGroups.Items.Clear()
        $totalWasted = [int64]0
        foreach ($g in $script:State.Groups) {
            $wasted = [int64]$g.Wasted
            $totalWasted += $wasted
            $name = if ($g.Kind -eq 'Folder') { "[Folder] " + ([System.IO.Path]::GetFileName($g.Items[0].Path)) } else { [System.IO.Path]::GetFileName($g.Items[0].Path) }
            $item = New-Object System.Windows.Forms.ListViewItem($name)
            [void]$item.SubItems.Add("$($g.Items.Count)")
            [void]$item.SubItems.Add((Format-Size -Bytes ([int64]$g.SizeEach)))
            [void]$item.SubItems.Add((Format-Size -Bytes $wasted))
            $item.Tag = $g
            [void]$script:UI.lvGroups.Items.Add($item)
        }
        $script:UI.lvGroups.EndUpdate()
        $script:UI.countLabel.Text = "Groups: $($script:State.Groups.Count) | Wasted: $(Format-Size -Bytes $totalWasted)"
    }

    function script:Show-GroupItems($group) {
        $script:UI.lvItems.BeginUpdate()
        $script:UI.lvItems.Items.Clear()
        if ($null -ne $group) {
            foreach ($it in @($group.Items)) {
                $li = New-Object System.Windows.Forms.ListViewItem($it.Name)
                [void]$li.SubItems.Add((Format-Size -Bytes ([int64]$it.Size)))
                [void]$li.SubItems.Add($it.Modified)
                [void]$li.SubItems.Add($it.Path)
                $li.Tag = $it
                $li.Checked = $false
                [void]$script:UI.lvItems.Items.Add($li)
            }
        }
        $script:UI.lvItems.EndUpdate()
    }

    function script:Get-SelectedGroup {
        if ($script:UI.lvGroups.SelectedItems.Count -gt 0) { return $script:UI.lvGroups.SelectedItems[0].Tag }
        return $null
    }

    function script:Get-TickedItemPaths {
        $paths = @()
        foreach ($li in @($script:UI.lvItems.Items)) { if ($li.Checked) { $paths += [string]$li.Tag.Path } }
        return ,$paths
    }

    function script:Mark-KeepBy([string]$Mode) {
        $group = Get-SelectedGroup
        if ($null -eq $group) { Show-Warn "Select a group first."; return }
        $items = @($group.Items)
        if ($items.Count -lt 2) { return }
        $keeper = $null
        switch ($Mode) {
            'Newest'   { $keeper = $items | Sort-Object @{Expression={ [DateTime]::Parse($_.Modified) }; Descending=$true }, @{Expression={$_.Path.Length}; Ascending=$true} | Select-Object -First 1 }
            'Oldest'   { $keeper = $items | Sort-Object @{Expression={ [DateTime]::Parse($_.Modified) }; Descending=$false }, @{Expression={$_.Path.Length}; Ascending=$true} | Select-Object -First 1 }
            'Shortest' { $keeper = $items | Sort-Object @{Expression={$_.Path.Length}; Ascending=$true }, @{Expression={ [DateTime]::Parse($_.Modified) }; Descending=$true} | Select-Object -First 1 }
        }
        foreach ($li in @($script:UI.lvItems.Items)) { $li.Checked = ($li.Tag.Path -ne $keeper.Path) }
        Set-Status "Marked duplicates for action (keeping: $($keeper.Name)). Review ticks, then choose an action."
    }

    function script:Remove-PathsFromState([string[]]$removedPaths) {
        if (-not $removedPaths -or $removedPaths.Count -eq 0) { return }
        $set = @{}
        foreach ($p in $removedPaths) { $set[$p.ToLowerInvariant()] = $true }
        $newGroups = @()
        foreach ($g in @($script:State.Groups)) {
            $remaining = @($g.Items | Where-Object { -not $set.ContainsKey([string]$_.Path.ToLowerInvariant()) })
            if ($remaining.Count -gt 1) {
                $sizeEach = [int64]$remaining[0].Size
                $wasted = [int64]($sizeEach * ([Math]::Max(0, $remaining.Count - 1)))
                $newGroups += [PSCustomObject]@{ Key=$g.Key; Kind=$g.Kind; Items=$remaining; SizeEach=$sizeEach; Wasted=$wasted }
            }
        }
        $script:State.Groups = @($newGroups)
        Refresh-GroupsView
        $sel = Get-SelectedGroup
        if ($null -ne $sel) {
            $match = $script:State.Groups | Where-Object { $_.Key -eq $sel.Key } | Select-Object -First 1
            Show-GroupItems $match
        } else {
            Show-GroupItems $null
        }
    }

    function script:Set-Busy([bool]$busy) {
        $script:State.Busy = $busy
        $script:UI.btnScan.Enabled = -not $busy
        $script:UI.btnCancel.Enabled = $busy
        $script:UI.btnBrowse.Enabled = -not $busy
        $script:UI.btnAddFolder.Enabled = -not $busy
        $script:UI.btnRemoveFolder.Enabled = -not $busy
        $script:UI.btnClearRoots.Enabled = -not $busy
        $script:UI.cmbMode.Enabled = -not $busy
        $script:UI.cmbPreset.Enabled = (-not $busy -and $script:UI.cmbMode.SelectedItem.ToString() -eq 'Files')
        $script:UI.chkRecurse.Enabled = -not $busy
        $script:UI.numMinKb.Enabled = (-not $busy -and $script:UI.cmbMode.SelectedItem.ToString() -eq 'Files')
        $script:UI.txtExt.Enabled = (-not $busy -and $script:UI.cmbMode.SelectedItem.ToString() -eq 'Files')
        $script:UI.btnQuarantine.Enabled = -not $busy
        $script:UI.btnRecycle.Enabled = -not $busy
        $script:UI.btnDelete.Enabled = -not $busy
        $script:UI.btnExport.Enabled = -not $busy
    }

    function script:Cleanup-Scan {
        if ($script:State.ScanTimer) { try { $script:State.ScanTimer.Stop(); $script:State.ScanTimer.Dispose() } catch {} ; $script:State.ScanTimer = $null }
        if ($script:State.ScanHandle -and $script:State.ScanPowerShell) {
            try { $script:State.ScanPowerShell.EndInvoke($script:State.ScanHandle) } catch {}
        }
        if ($script:State.ScanPowerShell) { try { $script:State.ScanPowerShell.Dispose() } catch {}; $script:State.ScanPowerShell = $null }
        if ($script:State.ScanRunspace) { try { $script:State.ScanRunspace.Close(); $script:State.ScanRunspace.Dispose() } catch {}; $script:State.ScanRunspace = $null }
        $script:State.ScanHandle = $null
        $script:State.ScanSync = $null
    }


    # map controls to script scope
    $script:UI.form = $script:UI.form
    $script:UI.header = $script:UI.header
    $script:UI.title = $script:UI.title
    $script:UI.subtitle = $script:UI.subtitle
    $script:UI.top = $script:UI.top
    $script:UI.lblFolder = $script:UI.lblFolder
    $script:UI.txtFolder = $script:UI.txtFolder
    $script:UI.btnBrowse = $script:UI.btnBrowse
    $script:UI.btnAddFolder = $script:UI.btnAddFolder
    $script:UI.btnRemoveFolder = $script:UI.btnRemoveFolder
    $script:UI.btnClearRoots = $script:UI.btnClearRoots
    $script:UI.lblRoots = $script:UI.lblRoots
    $script:UI.lstRoots = $script:UI.lstRoots
    $script:UI.grp = $script:UI.grp
    $script:UI.lblMode = $script:UI.lblMode
    $script:UI.cmbMode = $script:UI.cmbMode
    $script:UI.lblPreset = $script:UI.lblPreset
    $script:UI.cmbPreset = $script:UI.cmbPreset
    $script:UI.chkRecurse = $script:UI.chkRecurse
    $script:UI.lblMin = $script:UI.lblMin
    $script:UI.numMinKb = $script:UI.numMinKb
    $script:UI.lblExt = $script:UI.lblExt
    $script:UI.txtExt = $script:UI.txtExt
    $script:UI.toolTip = $script:UI.toolTip
    $script:UI.split = $script:UI.split
    $script:UI.grpGroups = $script:UI.grpGroups
    $script:UI.lvGroups = $script:UI.lvGroups
    $script:UI.grpItems = $script:UI.grpItems
    $script:UI.lvItems = $script:UI.lvItems
    $script:UI.bottom = $script:UI.bottom
    $script:UI.btnScan = $script:UI.btnScan
    $script:UI.btnCancel = $script:UI.btnCancel
    $script:UI.btnKeepNewest = $script:UI.btnKeepNewest
    $script:UI.btnKeepOldest = $script:UI.btnKeepOldest
    $script:UI.btnKeepShortest = $script:UI.btnKeepShortest
    $script:UI.btnInvert = $script:UI.btnInvert
    $script:UI.btnUntick = $script:UI.btnUntick
    $script:UI.btnQuarantine = $script:UI.btnQuarantine
    $script:UI.btnRecycle = $script:UI.btnRecycle
    $script:UI.btnDelete = $script:UI.btnDelete
    $script:UI.btnOpen = $script:UI.btnOpen
    $script:UI.btnCopy = $script:UI.btnCopy
    $script:UI.btnExport = $script:UI.btnExport
    $script:UI.btnOpenQuarantine = $script:UI.btnOpenQuarantine
    $script:UI.status = $script:UI.status
    $script:UI.statusLabel = $script:UI.statusLabel
    $script:UI.progress = $script:UI.progress
    $script:UI.countLabel = $script:UI.countLabel
    $script:UI.State = $script:State
    # UI events
    $script:UI.btnBrowse.Add_Click({
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = "Select a folder to scan for duplicates"
        $dlg.ShowNewFolderButton = $false
        if (Test-Path -LiteralPath $script:UI.txtFolder.Text) { $dlg.SelectedPath = $script:UI.txtFolder.Text }
        if ($dlg.ShowDialog() -eq 'OK') { $script:UI.txtFolder.Text = $dlg.SelectedPath }
    })
    $script:UI.btnAddFolder.Add_Click({
        $p = $script:UI.txtFolder.Text.Trim()
        if (-not $p) { return }
        if (-not (Test-Path -LiteralPath $p)) { Show-Warn "Folder not found: $p"; return }
        $exists = $false
        foreach ($i in $script:UI.lstRoots.Items) { if ("$i".ToLowerInvariant() -eq $p.ToLowerInvariant()) { $exists = $true; break } }
        if (-not $exists) { [void]$script:UI.lstRoots.Items.Add($p) }
    })
    $script:UI.btnRemoveFolder.Add_Click({ if ($script:UI.lstRoots.SelectedIndex -ge 0) { $script:UI.lstRoots.Items.RemoveAt($script:UI.lstRoots.SelectedIndex) } })
    $script:UI.btnClearRoots.Add_Click({ $script:UI.lstRoots.Items.Clear() })

    $script:UI.cmbMode.Add_SelectedIndexChanged({
        $isFolder = ($script:UI.cmbMode.SelectedItem.ToString() -eq 'Folders')
        $script:UI.cmbPreset.Enabled = -not $isFolder
        $script:UI.txtExt.Enabled = -not $isFolder
        $script:UI.numMinKb.Enabled = -not $isFolder
        Set-Status $(if ($isFolder) { "Folder mode: compares folder content signatures (empty folders ignored)." } else { "File mode: choose a preset and scan." })
    })

    $script:UI.lvGroups.Add_SelectedIndexChanged({ Show-GroupItems (Get-SelectedGroup) })
    $script:UI.btnInvert.Add_Click({ foreach ($li in @($script:UI.lvItems.Items)) { $li.Checked = -not $li.Checked } })
    $script:UI.btnUntick.Add_Click({ foreach ($li in @($script:UI.lvItems.Items)) { $li.Checked = $false } })
    $script:UI.btnKeepNewest.Add_Click({ Mark-KeepBy -Mode 'Newest' })
    $script:UI.btnKeepOldest.Add_Click({ Mark-KeepBy -Mode 'Oldest' })
    $script:UI.btnKeepShortest.Add_Click({ Mark-KeepBy -Mode 'Shortest' })

    $script:UI.btnOpen.Add_Click({
        $target = $null
        if ($script:UI.lvItems.SelectedItems.Count -gt 0) { $target = $script:UI.lvItems.SelectedItems[0].Tag.Path }
        elseif ($script:UI.lvItems.Items.Count -gt 0) { $target = $script:UI.lvItems.Items[0].Tag.Path }
        if (-not $target) { Show-Warn "Select an item first."; return }
        if (Test-Path -LiteralPath $target) {
            $isDir = (Get-Item -LiteralPath $target -ErrorAction SilentlyContinue).PSIsContainer
            if ($isDir) { Start-Process explorer.exe -ArgumentList "`"$target`"" | Out-Null }
            else { Start-Process explorer.exe -ArgumentList "/select,`"$target`"" | Out-Null }
        } else { Show-Warn "Path no longer exists: $target" }
    })

    $script:UI.btnCopy.Add_Click({
        $paths = @()
        foreach ($li in @($script:UI.lvItems.Items)) { if ($li.Checked) { $paths += $li.Tag.Path } }
        if ($paths.Count -eq 0 -and $script:UI.lvItems.SelectedItems.Count -gt 0) { $paths += $script:UI.lvItems.SelectedItems[0].Tag.Path }
        if ($paths.Count -eq 0) { Show-Warn "Tick or select an item to copy its path."; return }
        [System.Windows.Forms.Clipboard]::SetText(($paths -join [Environment]::NewLine))
        Set-Status "Copied $($paths.Count) path(s) to clipboard."
    })

    $script:UI.btnExport.Add_Click({
        if (-not $script:State.Groups -or $script:State.Groups.Count -eq 0) { Show-Warn "No results to export."; return }
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Filter = "CSV files (*.csv)|*.csv"
        $dlg.FileName = "twinsweep-report-$(Get-Date -Format 'yyyyMMdd-HHmmss').csv"
        $dlg.InitialDirectory = [Environment]::GetFolderPath('Desktop')
        if ($dlg.ShowDialog() -ne 'OK') { return }
        $rows = New-Object System.Collections.Generic.List[object]
        $gIndex = 0
        foreach ($g in @($script:State.Groups)) {
            $gIndex++
            foreach ($it in @($g.Items)) {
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

    $script:UI.btnOpenQuarantine.Add_Click({
        $q = Join-Path ([Environment]::GetFolderPath('Desktop')) 'TwinSweep_Quarantine'
        Ensure-Directory $q
        Start-Process explorer.exe -ArgumentList "`"$q`"" | Out-Null
    })

    $script:UI.btnCancel.Add_Click({
        if ($script:State.ScanSync) { $script:State.ScanSync.CancelRequested = $true }
        Set-Status "Cancelling scan..."
    })

    function script:Invoke-ActionOnTicked([string]$Action) {
        if ($script:State.Busy) { Show-Warn "Please wait for the scan to finish."; return }
        $ticked = @(Get-TickedItemPaths)
        if ($ticked.Count -eq 0) { Show-Warn "No items ticked. Tick the duplicates you want to act on."; return }
        $confirmMsg = switch ($Action) {
            'Quarantine' { "Move $($ticked.Count) ticked item(s) to the quarantine folder?" }
            'Recycle'    { "Send $($ticked.Count) ticked item(s) to the Recycle Bin?" }
            'Delete'     { "PERMANENTLY delete $($ticked.Count) ticked item(s)? This cannot be undone." }
        }
        $script:UI.title = if ($Action -eq 'Delete') { 'Confirm permanent delete' } else { 'Confirm action' }
        if (-not (Ask-YesNo $confirmMsg $script:UI.title)) { return }

        $quarantine = Join-Path ([Environment]::GetFolderPath('Desktop')) 'TwinSweep_Quarantine'
        if ($Action -eq 'Quarantine') { Ensure-Directory $quarantine }

        $removed = New-Object System.Collections.Generic.List[string]
        $errors  = New-Object System.Collections.Generic.List[string]
        $i = 0
        foreach ($p in $ticked) {
            $i++
            Set-Status "$Action ($i/$($ticked.Count)): $p"
            Set-Progress ([int](($i / [Math]::Max(1,$ticked.Count)) * 100))
            [System.Windows.Forms.Application]::DoEvents()
            try {
                if (-not (Test-Path -LiteralPath $p)) { $removed.Add($p) | Out-Null; continue }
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
                        if ($isDir) { Remove-Item -LiteralPath $p -Recurse -Force } else { Remove-Item -LiteralPath $p -Force }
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

    $script:UI.btnQuarantine.Add_Click({ Invoke-ActionOnTicked -Action 'Quarantine' })
    $script:UI.btnRecycle.Add_Click({ Invoke-ActionOnTicked -Action 'Recycle' })
    $script:UI.btnDelete.Add_Click({ Invoke-ActionOnTicked -Action 'Delete' })

    $script:UI.btnScan.Add_Click({
        try {
            if ($script:State.Busy) { return }
            $roots = @(Get-RootsFromUI)
            if ($roots.Count -eq 0) {
                $p = $script:UI.txtFolder.Text.Trim()
                if ($p -and (Test-Path -LiteralPath $p)) { $roots = @($p); [void]$script:UI.lstRoots.Items.Add($p) }
            }
            if ($roots.Count -eq 0) { Show-Warn "Please select at least one valid folder to scan."; return }

            $mode = $script:UI.cmbMode.SelectedItem.ToString()
            $preset = $script:UI.cmbPreset.SelectedItem.ToString()
            $recurse = [bool]$script:UI.chkRecurse.Checked
            $minBytes = [int64]$script:UI.numMinKb.Value * 1KB
            $extFilters = @(Parse-Extensions -Text $script:UI.txtExt.Text)

            $script:UI.lvGroups.Items.Clear()
            $script:UI.lvItems.Items.Clear()
            $script:State.Groups = @()
            $script:UI.countLabel.Text = "Groups: 0 | Wasted: 0 B"
            Set-Progress 0
            Set-Status "Starting scan..."
            Set-Busy $true

            # Shared sync object for background runspace
            $sync = [hashtable]::Synchronized(@{
                CancelRequested = $false
                Done            = $false
                Cancelled       = $false
                Progress        = 0
                Status          = 'Starting scan...'
                Results         = @()
                Error           = $null
            })
            $script:State.ScanSync = $sync

            $runspace = [runspacefactory]::CreateRunspace()
            $runspace.ApartmentState = 'STA'
            $runspace.ThreadOptions = 'ReuseThread'
            $runspace.Open()
            $script:State.ScanRunspace = $runspace

            $ps = [powershell]::Create()
            $ps.Runspace = $runspace
            [void]$ps.AddScript($script:ScanScript).AddArgument($roots).AddArgument($mode).AddArgument($preset).AddArgument($recurse).AddArgument($minBytes).AddArgument($extFilters).AddArgument($sync)
            $script:State.ScanPowerShell = $ps
            $script:State.ScanHandle = $ps.BeginInvoke()

            $timer = New-Object System.Windows.Forms.Timer
            $timer.Interval = 200
            $timer.Add_Tick({
                if (-not $script:State.ScanSync) { return }
                $s = $script:State.ScanSync
                try {
                    if ($null -ne $s.Status) { Set-Status ([string]$s.Status) }
                    if ($null -ne $s.Progress) { Set-Progress ([int]$s.Progress) }
                } catch {}

                if ([bool]$s.Done) {
                    if ($script:State.ScanTimer) { $script:State.ScanTimer.Stop() }
                    try {
                        # Collect results
                        $results = @($s.Results)
                        $err = $s.Error
                        $cancelled = [bool]$s.Cancelled
                        Cleanup-Scan
                        Set-Busy $false
                        Set-Progress 0

                        if ($err) {
                            Show-ErrorBox "Scan failed: $err"
                            Set-Status "Error: $err"
                            return
                        }
                        if ($cancelled) {
                            Set-Status "Scan cancelled."
                            return
                        }

                        $script:State.Groups = @($results)
                        Refresh-GroupsView
                        if ($script:UI.lvGroups.Items.Count -gt 0) { $script:UI.lvGroups.Items[0].Selected = $true; $script:UI.lvGroups.Select() }
                        Set-Progress 100
                        if ($script:State.Groups.Count -eq 0) {
                            Set-Status "Scan complete. No duplicates found."
                            Show-Info "No duplicates found with the current settings."
                        } else {
                            $totalWasted = ($script:State.Groups | Measure-Object -Property Wasted -Sum).Sum
                            if (-not $totalWasted) { $totalWasted = 0 }
                            Set-Status "Scan complete. Found $($script:State.Groups.Count) duplicate group(s). Potential reclaim: $(Format-Size -Bytes ([int64]$totalWasted))."
                        }
                    } catch {
                        Cleanup-Scan
                        Set-Busy $false
                        Show-ErrorBox "Scan finalize failed: $($_.Exception.Message)"
                        Set-Status "Error: $($_.Exception.Message)"
                    }
                }
            })
            $script:State.ScanTimer = $timer
            $timer.Start()
        } catch {
            Cleanup-Scan
            Set-Busy $false
            Show-ErrorBox "Scan failed to start: $($_.Exception.Message)"
            Set-Status "Error: $($_.Exception.Message)"
        }
    })

    $script:UI.form.Add_FormClosing({
        if ($script:State.ScanSync) { $script:State.ScanSync.CancelRequested = $true }
        try { Cleanup-Scan } catch {}
    })

    # initial mode state
    $script:UI.cmbPreset.Enabled = $true
    $script:UI.txtExt.Enabled = $true
    $script:UI.numMinKb.Enabled = $true
    Set-Status "Ready. Pick a folder and click Scan."

    return $script:UI.form
}

# Run
$script:UI.form = New-TwinSweepForm
[System.Windows.Forms.Application]::EnableVisualStyles()
[System.Windows.Forms.Application]::Run($script:UI.form)
