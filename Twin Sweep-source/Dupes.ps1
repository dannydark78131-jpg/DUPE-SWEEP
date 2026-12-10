param(
    [string]$Path = "",
    [switch]$AutoStart,
    [int]$AutoClose = 0
)

$script:Version = try { (Get-Content -LiteralPath (Join-Path (Split-Path $PSScriptRoot -Parent) 'version.txt') -Raw -ErrorAction Stop).Trim() } catch { '5.0.0' }

Add-Type -AssemblyName System.Windows.Forms
$commonTheme = Join-Path (Split-Path $PSScriptRoot -Parent) 'DGs-Applications-Common.ps1'
if (Test-Path -LiteralPath $commonTheme) { . $commonTheme }
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName Microsoft.VisualBasic

function Get-HumanSize([long]$Bytes) {
    if ($Bytes -ge 1GB) { return ("{0:N2} GB" -f ($Bytes / 1GB)) }
    if ($Bytes -ge 1MB) { return ("{0:N2} MB" -f ($Bytes / 1MB)) }
    if ($Bytes -ge 1KB) { return ("{0:N2} KB" -f ($Bytes / 1KB)) }
    return "$Bytes B"
}

function Remove-ToRecycleBin([string]$FilePath) {
    [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile(
        $FilePath, 'OnlyErrorDialogs', 'SendToRecycleBin')
}

$colors = @{
    bg      = [System.Drawing.Color]::FromArgb(32, 32, 38)
    panel   = [System.Drawing.Color]::FromArgb(45, 45, 52)
    accent  = [System.Drawing.Color]::FromArgb(0, 172, 222)
    accentD = [System.Drawing.Color]::FromArgb(0, 120, 160)
    danger  = [System.Drawing.Color]::FromArgb(190, 45, 45)
    dangerD = [System.Drawing.Color]::FromArgb(140, 30, 35)
    text    = [System.Drawing.Color]::FromArgb(230, 230, 235)
    dim     = [System.Drawing.Color]::FromArgb(150, 150, 160)
    amber   = [System.Drawing.Color]::FromArgb(255, 190, 80)
    green   = [System.Drawing.Color]::FromArgb(46, 168, 96)
    greenD  = [System.Drawing.Color]::FromArgb(34, 120, 70)
}

# ------------------------------------------------------------------- form
$form = New-Object System.Windows.Forms.Form
$form.Text = "DGs Pro Duplicate Finder v$script:Version"
$form.ClientSize = New-Object System.Drawing.Size(960, 640)
$form.StartPosition = "CenterScreen"
$form.AutoScaleMode = "None"
$form.BackColor = $colors.bg
$form.ForeColor = $colors.text
$form.Font = New-Object System.Drawing.Font("Segoe UI", 10)

$layout = New-Object System.Windows.Forms.TableLayoutPanel
$layout.Dock = "Fill"
$layout.ColumnCount = 1
$layout.RowCount = 7
$layout.Padding = New-Object System.Windows.Forms.Padding(16, 12, 16, 12)
$layout.BackColor = $colors.bg
$rowStyleTitle   = New-Object System.Windows.Forms.RowStyle("AutoSize")
$rowStyleSource  = New-Object System.Windows.Forms.RowStyle("AutoSize")
$rowStyleOpts    = New-Object System.Windows.Forms.RowStyle("AutoSize")
$rowStyleButtons = New-Object System.Windows.Forms.RowStyle("AutoSize")
$rowStyleProg    = New-Object System.Windows.Forms.RowStyle("AutoSize")
$rowStyleList    = New-Object System.Windows.Forms.RowStyle("Percent", 100)
$rowStyleFooter  = New-Object System.Windows.Forms.RowStyle("AutoSize")
$layout.RowStyles.Add($rowStyleTitle)   | Out-Null
$layout.RowStyles.Add($rowStyleSource)  | Out-Null
$layout.RowStyles.Add($rowStyleOpts)    | Out-Null
$layout.RowStyles.Add($rowStyleButtons) | Out-Null
$layout.RowStyles.Add($rowStyleProg)    | Out-Null
$layout.RowStyles.Add($rowStyleList)    | Out-Null
$layout.RowStyles.Add($rowStyleFooter)  | Out-Null

# --- title
$lblTitle = New-Object System.Windows.Forms.Label
$lblTitle.Text = "DGs PRO"
$lblTitle.Font = New-Object System.Drawing.Font("Segoe UI", 20, [System.Drawing.FontStyle]::Bold)
$lblTitle.ForeColor = $colors.accent
$lblTitle.AutoSize = $true
$lblTitle.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 6)

$lblSub = New-Object System.Windows.Forms.Label
$lblSub.Text = "DGs Pro v$script:Version - Scans drives and folders for files that are identical by content."
$lblSub.ForeColor = $colors.dim
$lblSub.AutoSize = $true

$titleStack = New-Object System.Windows.Forms.FlowLayoutPanel
$titleStack.AutoSize = $true
$titleStack.FlowDirection = "TopDown"
$titleStack.BackColor = $colors.bg
$titleStack.Controls.Add($lblTitle)
$titleStack.Controls.Add($lblSub)

# --- source panel
$srcPanel = New-Object System.Windows.Forms.Panel
$srcPanel.BackColor = $colors.panel
$srcPanel.BorderStyle = "FixedSingle"
$srcPanel.Height = 88
$srcPanel.Dock = "Fill"

$lblSrc = New-Object System.Windows.Forms.Label
$lblSrc.Text = "SEARCH WHERE"
$lblSrc.ForeColor = $colors.dim
$lblSrc.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$lblSrc.Location = New-Object System.Drawing.Point(14, 10)
$lblSrc.AutoSize = $true

$rbAll = New-Object System.Windows.Forms.RadioButton
$rbAll.Text = "Whole PC (all drives)"
$rbAll.ForeColor = $colors.text
$rbAll.BackColor = $colors.panel
$rbAll.Location = New-Object System.Drawing.Point(14, 32)
$rbAll.AutoSize = $true
$rbAll.Checked = $true

$rbFolder = New-Object System.Windows.Forms.RadioButton
$rbFolder.Text = "Choose a folder"
$rbFolder.ForeColor = $colors.text
$rbFolder.BackColor = $colors.panel
$rbFolder.Location = New-Object System.Drawing.Point(220, 32)
$rbFolder.AutoSize = $true

$txtPath = New-Object System.Windows.Forms.TextBox
$txtPath.Location = New-Object System.Drawing.Point(14, 56)
$txtPath.Size = New-Object System.Drawing.Size(720, 24)
$txtPath.BackColor = $colors.bg
$txtPath.ForeColor = $colors.text
$txtPath.BorderStyle = "FixedSingle"
$txtPath.Enabled = $false

$btnBrowse = New-Object System.Windows.Forms.Button
$btnBrowse.Text = "Browse..."
$btnBrowse.Location = New-Object System.Drawing.Point(742, 53)
$btnBrowse.Size = New-Object System.Drawing.Size(90, 28)
$btnBrowse.FlatStyle = "Flat"
$btnBrowse.BackColor = $colors.accentD
$btnBrowse.ForeColor = [System.Drawing.Color]::White
$btnBrowse.FlatAppearance.BorderSize = 0
$btnBrowse.Cursor = "Hand"
$btnBrowse.Enabled = $false

$rbAll.Add_CheckedChanged({
    $txtPath.Enabled = -not $rbAll.Checked
    $btnBrowse.Enabled = -not $rbAll.Checked
})
$rbFolder.Add_CheckedChanged({
    $txtPath.Enabled = $rbFolder.Checked
    $btnBrowse.Enabled = $rbFolder.Checked
})

$btnBrowse.Add_Click({
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = "Select a folder to scan for duplicates"
    $dlg.ShowNewFolderButton = $false
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $txtPath.Text = $dlg.SelectedPath
    }
})

$srcPanel.Controls.Add($lblSrc)
$srcPanel.Controls.Add($rbAll)
$srcPanel.Controls.Add($rbFolder)
$srcPanel.Controls.Add($txtPath)
$srcPanel.Controls.Add($btnBrowse)

# --- options panel
$optPanel = New-Object System.Windows.Forms.Panel
$optPanel.BackColor = $colors.panel
$optPanel.BorderStyle = "FixedSingle"
$optPanel.Height = 76
$optPanel.Dock = "Fill"

$lblOpt = New-Object System.Windows.Forms.Label
$lblOpt.Text = "OPTIONS"
$lblOpt.ForeColor = $colors.dim
$lblOpt.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$lblOpt.Location = New-Object System.Drawing.Point(14, 10)
$lblOpt.AutoSize = $true

$chkZero = New-Object System.Windows.Forms.CheckBox
$chkZero.Text = "Skip zero-byte files"
$chkZero.Checked = $true
$chkZero.ForeColor = $colors.text
$chkZero.BackColor = $colors.panel
$chkZero.Location = New-Object System.Drawing.Point(14, 34)
$chkZero.AutoSize = $true

$lblMin = New-Object System.Windows.Forms.Label
$lblMin.Text = "Min size (KB):"
$lblMin.ForeColor = $colors.dim
$lblMin.Location = New-Object System.Drawing.Point(212, 36)
$lblMin.AutoSize = $true

$nudMin = New-Object System.Windows.Forms.NumericUpDown
$nudMin.Location = New-Object System.Drawing.Point(318, 32)
$nudMin.Size = New-Object System.Drawing.Size(78, 24)
$nudMin.Minimum = 0
$nudMin.Maximum = 10000000
$nudMin.Value = 0
$nudMin.BackColor = $colors.bg
$nudMin.ForeColor = $colors.text
$nudMin.BorderStyle = "FixedSingle"

$lblExt = New-Object System.Windows.Forms.Label
$lblExt.Text = "Extensions (.jpg,.png):"
$lblExt.ForeColor = $colors.dim
$lblExt.Location = New-Object System.Drawing.Point(410, 36)
$lblExt.AutoSize = $true

$txtExt = New-Object System.Windows.Forms.TextBox
$txtExt.Location = New-Object System.Drawing.Point(578, 32)
$txtExt.Size = New-Object System.Drawing.Size(170, 24)
$txtExt.BackColor = $colors.bg
$txtExt.ForeColor = $colors.text
$txtExt.BorderStyle = "FixedSingle"

$chkNoRec = New-Object System.Windows.Forms.CheckBox
$chkNoRec.Text = "No subfolder recursion"
$chkNoRec.Checked = $false
$chkNoRec.ForeColor = $colors.text
$chkNoRec.BackColor = $colors.panel
$chkNoRec.Location = New-Object System.Drawing.Point(762, 34)
$chkNoRec.AutoSize = $true

$optPanel.Controls.Add($lblOpt) | Out-Null
$optPanel.Controls.Add($chkZero) | Out-Null
$optPanel.Controls.Add($lblMin) | Out-Null
$optPanel.Controls.Add($nudMin) | Out-Null
$optPanel.Controls.Add($lblExt) | Out-Null
$optPanel.Controls.Add($txtExt) | Out-Null
$optPanel.Controls.Add($chkNoRec) | Out-Null

# --- action buttons
$btnStart = New-Object System.Windows.Forms.Button
$btnStart.Text = "START SCAN"
$btnStart.Size = New-Object System.Drawing.Size(180, 42)
$btnStart.FlatStyle = "Flat"
$btnStart.BackColor = $colors.accent
$btnStart.ForeColor = [System.Drawing.Color]::White
$btnStart.Font = New-Object System.Drawing.Font("Segoe UI", 11, [System.Drawing.FontStyle]::Bold)
$btnStart.FlatAppearance.BorderSize = 0
$btnStart.Cursor = "Hand"
$btnStart.Anchor = "Left"

$btnCancel = New-Object System.Windows.Forms.Button
$btnCancel.Text = "Stop"
$btnCancel.Size = New-Object System.Drawing.Size(80, 42)
$btnCancel.FlatStyle = "Flat"
$btnCancel.BackColor = $colors.panel
$btnCancel.ForeColor = $colors.text
$btnCancel.FlatAppearance.BorderSize = 1
$btnCancel.FlatAppearance.BorderColor = $colors.dim
$btnCancel.Cursor = "Hand"
$btnCancel.Enabled = $false
$btnCancel.Anchor = "Left"

$actionStack = New-Object System.Windows.Forms.FlowLayoutPanel
$actionStack.AutoSize = $true
$actionStack.FlowDirection = "LeftToRight"
$actionStack.BackColor = $colors.bg
$actionStack.Controls.Add($btnStart)
$actionStack.Controls.Add($btnCancel)

# --- progress + status
$prog = New-Object System.Windows.Forms.ProgressBar
$prog.Height = 10
$prog.Style = "Continuous"
$prog.Value = 0
$prog.MarqueeAnimationSpeed = 30
$prog.Anchor = "Left,Right"

$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.Text = "Ready."
$lblStatus.ForeColor = $colors.dim
$lblStatus.AutoSize = $true

$progStack = New-Object System.Windows.Forms.FlowLayoutPanel
$progStack.AutoSize = $true
$progStack.FlowDirection = "TopDown"
$progStack.BackColor = $colors.bg
$progStack.Width = 920
$progStack.Controls.Add($prog)
$progStack.Controls.Add($lblStatus)

# --- results list
$list = New-Object System.Windows.Forms.ListView
$list.View = "Details"
$list.FullRowSelect = $true
$list.GridLines = $false
$list.HideSelection = $false
$list.HeaderStyle = "Nonclickable"
$list.Dock = "Fill"
$list.BackColor = $colors.panel
$list.ForeColor = $colors.text
$list.BorderStyle = "FixedSingle"
$list.MultiSelect = $true
$list.Columns.Add("Set", 60) | Out-Null
$list.Columns.Add("Size", 100) | Out-Null
$list.Columns.Add("File", 740) | Out-Null

# --- footer
$btnOpen = New-Object System.Windows.Forms.Button
$btnOpen.Text = "Open Folder"
$btnOpen.FlatStyle = "Flat"
$btnOpen.BackColor = $colors.panel
$btnOpen.ForeColor = $colors.text
$btnOpen.FlatAppearance.BorderSize = 1
$btnOpen.FlatAppearance.BorderColor = $colors.dim
$btnOpen.Cursor = "Hand"
$btnOpen.AutoSize = $true

$btnCopy = New-Object System.Windows.Forms.Button
$btnCopy.Text = "Copy Path"
$btnCopy.FlatStyle = "Flat"
$btnCopy.BackColor = $colors.panel
$btnCopy.ForeColor = $colors.text
$btnCopy.FlatAppearance.BorderSize = 1
$btnCopy.FlatAppearance.BorderColor = $colors.dim
$btnCopy.Cursor = "Hand"
$btnCopy.AutoSize = $true

$btnDelSel = New-Object System.Windows.Forms.Button
$btnDelSel.Text = "Delete Selected"
$btnDelSel.FlatStyle = "Flat"
$btnDelSel.BackColor = $colors.dangerD
$btnDelSel.ForeColor = [System.Drawing.Color]::White
$btnDelSel.FlatAppearance.BorderSize = 0
$btnDelSel.Cursor = "Hand"
$btnDelSel.AutoSize = $true

$btnBatch = New-Object System.Windows.Forms.Button
$btnBatch.Text = "Batch Delete (keep 1/set)"
$btnBatch.FlatStyle = "Flat"
$btnBatch.BackColor = $colors.danger
$btnBatch.ForeColor = [System.Drawing.Color]::White
$btnBatch.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
$btnBatch.FlatAppearance.BorderSize = 0
$btnBatch.Cursor = "Hand"
$btnBatch.AutoSize = $true

$btnSave = New-Object System.Windows.Forms.Button
$btnSave.Text = "Save Report..."
$btnSave.FlatStyle = "Flat"
$btnSave.BackColor = $colors.accentD
$btnSave.ForeColor = [System.Drawing.Color]::White
$btnSave.FlatAppearance.BorderSize = 0
$btnSave.Cursor = "Hand"
$btnSave.AutoSize = $true

$btnDirs = New-Object System.Windows.Forms.Button
$btnDirs.Text = "Delete Empty Folders"
$btnDirs.FlatStyle = "Flat"
$btnDirs.BackColor = $colors.amber
$btnDirs.ForeColor = [System.Drawing.Color]::Black
$btnDirs.FlatAppearance.BorderSize = 0
$btnDirs.Cursor = "Hand"
$btnDirs.AutoSize = $true

$btnSort = New-Object System.Windows.Forms.Button
$btnSort.Text = "Sort by Type"
$btnSort.FlatStyle = "Flat"
$btnSort.BackColor = $colors.green
$btnSort.ForeColor = [System.Drawing.Color]::White
$btnSort.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
$btnSort.FlatAppearance.BorderSize = 0
$btnSort.Cursor = "Hand"
$btnSort.AutoSize = $true

$lblCount = New-Object System.Windows.Forms.Label
$lblCount.Text = "Ready - choose a target and press START SCAN."
$lblCount.ForeColor = $colors.dim
$lblCount.AutoSize = $true

$footer = New-Object System.Windows.Forms.FlowLayoutPanel
$footer.AutoSize = $true
$footer.FlowDirection = "LeftToRight"
$footer.BackColor = $colors.bg
$footer.Controls.Add($btnOpen)
$footer.Controls.Add($btnCopy)
$footer.Controls.Add($btnDelSel)
$footer.Controls.Add($btnBatch)
$footer.Controls.Add($btnSave)
$footer.Controls.Add($btnDirs)
$footer.Controls.Add($btnSort)
$footer.Controls.Add($lblCount)

# ------------------------------------------------------------------- build
$layout.Controls.Add($titleStack, 0, 0)
$layout.Controls.Add($srcPanel, 0, 1)
$layout.Controls.Add($optPanel, 0, 2)
$layout.Controls.Add($actionStack, 0, 3)
$layout.Controls.Add($progStack, 0, 4)
$layout.Controls.Add($list, 0, 5)
$layout.Controls.Add($footer, 0, 6)
$form.Controls.Add($layout)

if ($Path) {
    $rbFolder.Checked = $true
    $rbAll.Checked = $false
    $txtPath.Text = $Path
}

# ------------------------------------------------------------------- scan
$rsScript = @'
param($form, $list, $lblStatus, $lblCount, $prog, $btnStart, $btnCancel, $state, $roots, $minBytes, $extFilter, $skipZero, $noRecurse)

function Get-HumanSize([long]$Bytes) {
    if ($Bytes -ge 1GB) { return ("{0:N2} GB" -f ($Bytes / 1GB)) }
    if ($Bytes -ge 1MB) { return ("{0:N2} MB" -f ($Bytes / 1MB)) }
    if ($Bytes -ge 1KB) { return ("{0:N2} KB" -f ($Bytes / 1KB)) }
    return "$Bytes B"
}

# Fast prefix hash: hashes only the first 128 KB of a file. Files that differ
# within that window are filtered out without reading the whole file.
function Get-PrefixHash([string]$FilePath, $HashAlgo, [int]$PrefixBytes = 131072) {
    try {
        $stream = [IO.File]::OpenRead($FilePath)
        try {
            $buf = New-Object byte[] $PrefixBytes
            $read = 0
            $total = 0
            while ($total -lt $PrefixBytes) {
                $read = $stream.Read($buf, $total, [Math]::Min($PrefixBytes - $total, 65536))
                if ($read -le 0) { break }
                $total += $read
            }
            if ($total -lt $PrefixBytes) {
                $short = New-Object byte[] $total
                [Array]::Copy($buf, $short, $total)
                return [BitConverter]::ToString($HashAlgo.ComputeHash($short)).Replace("-", "")
            }
            return [BitConverter]::ToString($HashAlgo.ComputeHash($buf)).Replace("-", "")
        } finally {
            $stream.Dispose()
        }
    } catch { return $null }
}

# Full SHA-256 of an entire file.
function Get-FullSha256([string]$FilePath, $HashAlgo) {
    try {
        $stream = [IO.File]::OpenRead($FilePath)
        try {
            return [BitConverter]::ToString($HashAlgo.ComputeHash($stream)).Replace("-", "")
        } finally {
            $stream.Dispose()
        }
    } catch { return $null }
}

$InvokeUI = {
    param([scriptblock]$Action)
    # Use BeginInvoke (async) so the scan runspace never blocks waiting on the
    # UI thread. This lets a hard Stop terminate the scan instantly.
    try {
        if ($form.InvokeRequired) {
            $form.BeginInvoke([System.Action]$Action) | Out-Null
        } else {
            & $Action
        }
    } catch { }
}

$candidates = 0
$dupeSets = 0
$dupeFiles = 0
$prefixHash = [System.Security.Cryptography.MD5]::Create()
$fullHash   = [System.Security.Cryptography.SHA256]::Create()

foreach ($root in $roots) {
    if ($state.Stop) { break }
    & $InvokeUI { $lblStatus.Text = "Scanning: $root" }

if ($noRecurse) {
        $files = @(Get-ChildItem -Path $root -File -Force `
            -Attributes !ReparsePoint -ErrorAction SilentlyContinue)
    } else {
        $files = @(Get-ChildItem -Path $root -File -Force -Recurse `
            -Attributes !ReparsePoint -ErrorAction SilentlyContinue)
    }

    $files = @($files | Where-Object {
        (-not $skipZero -or $_.Length -ne 0) -and
        ($_.Length -ge $minBytes) -and
        ($extFilter.Count -eq 0 -or $extFilter -contains $_.Extension.ToLower())
    })

    # Stage 1: group by file size (cheap). Only same-size files can be duplicates.
    $sizeGroups = $files | Group-Object Length | Where-Object { $_.Count -gt 1 }

    foreach ($grp in $sizeGroups) {
        if ($state.Stop) { break }

        # Stage 2: prefix-hash each same-size file; group by prefix hash.
        # This avoids reading full contents of non-matching files.
        $preMap = @{}
        foreach ($f in $grp.Group) {
            if ($state.Stop) { break }
            $candidates++
            $h = Get-PrefixHash $f.FullName $prefixHash
            if ($h) {
                if (-not $preMap.ContainsKey($h)) {
                    $preMap[$h] = New-Object System.Collections.Generic.List[object]
                }
                $preMap[$h].Add($f)
            }
        }

        # Stage 3: fully hash only files whose prefix hashes match.
        foreach ($pre in @($preMap.Keys)) {
            if ($state.Stop) { break }
            $grp2 = $preMap[$pre]
            if ($grp2.Count -lt 2) { continue }

            $fullMap = @{}
            foreach ($f in $grp2) {
                $h = Get-FullSha256 $f.FullName $fullHash
                if ($h) {
                    if (-not $fullMap.ContainsKey($h)) {
                        $fullMap[$h] = New-Object System.Collections.Generic.List[string]
                    }
                    $fullMap[$h].Add($f.FullName)
                }
            }

            foreach ($h in @($fullMap.Keys)) {
                $paths = $fullMap[$h]
                if ($paths.Count -lt 2) { continue }
                $dupeSets++
                $dupeFiles += $paths.Count

                $newItems = New-Object System.Collections.Generic.List[object]
                foreach ($p in $paths) {
                    $fi = New-Object System.IO.FileInfo($p)
                    $item = New-Object System.Windows.Forms.ListViewItem($dupeSets.ToString())
                    $item.SubItems.Add((Get-HumanSize $fi.Length)) | Out-Null
                    $item.SubItems.Add($p) | Out-Null
                    $newItems.Add($item)
                }

                & $InvokeUI {
                    $list.BeginUpdate()
                    $list.Items.AddRange([System.Windows.Forms.ListViewItem[]]$newItems.ToArray())
                    $list.EndUpdate()
                    $newItems.Clear()
                }
                & $InvokeUI {
                    $lblCount.Text = "$dupeSets duplicate sets - $dupeFiles duplicate files - $candidates files hashed"
                }
            }
        }
    }
}

$prefixHash.Dispose()
$fullHash.Dispose()

& $InvokeUI {
    $prog.Style = "Continuous"
    $prog.Value = $prog.Maximum
    if ($state.Stop) {
        $lblStatus.Text = "Scan cancelled."
    } else {
        $lblStatus.Text = "Scan complete."
    }
    $lblCount.Text = "$dupeSets duplicate sets - $dupeFiles duplicate files - $candidates files hashed"
    $btnCancel.Enabled = $false
}
'@

$state = @{ Stop = $false }
$script:scanPS = $null
$script:scanAsync = $null
$script:lastRoots = @()

$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 300
$timer.Add_Tick({
    if ($script:scanAsync -and $script:scanAsync.IsCompleted) {
        $timer.Stop()
        try { $script:scanPS.Dispose() } catch {}
        $script:scanPS = $null
        $script:scanAsync = $null
        $btnCancel.Enabled = $false
        $btnStart.Enabled = $true
        $btnStart.Text = "START SCAN"
    }
})

$btnStart.Add_Click({
    $roots = @()
    if ($rbFolder.Checked -and $txtPath.Text.Trim()) {
        $roots = @($txtPath.Text.Trim())
        if (-not (Test-Path -LiteralPath $roots[0])) {
            [System.Windows.Forms.MessageBox]::Show(
                "Folder not found:`n$($roots[0])", "DGs Pro Duplicate Finder",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
            return
        }
    } else {
        $roots = @(Get-PSDrive -PSProvider FileSystem | Select-Object -ExpandProperty Root -Unique)
    }

$script:lastRoots = $roots

    $extRaw = $txtExt.Text.Trim()
    $extList = @()
    if ($extRaw) {
        $extList = @($extRaw -split ',' | ForEach-Object {
            $x = $_.Trim().ToLower()
            if ($x) { if (-not $x.StartsWith('.')) { $x = "." + $x }; $x }
        } | Where-Object { $_ })
    }
    $minBytes = [long]$nudMin.Value * 1024
    $skipZero = $chkZero.Checked
    $noRecurse = $chkNoRec.Checked

    if ($script:scanPS) {
        try { $script:scanPS.Stop() } catch {}
        try { $script:scanPS.Dispose() } catch {}
    }

    $list.BeginUpdate()
    $list.Items.Clear()
    $list.EndUpdate()
    $lblCount.Text = "Scanning..."
    $lblStatus.Text = "Starting scan..."
    $prog.Style = "Marquee"
    $prog.Value = 0

    $state.Stop = $false
    $btnStart.Enabled = $false
    $btnStart.Text = "SCANNING..."
    $btnCancel.Enabled = $true

    $script:scanPS = [powershell]::Create()
    $script:scanPS.AddScript($rsScript) | Out-Null
    $script:scanPS.AddArgument($form) | Out-Null
    $script:scanPS.AddArgument($list) | Out-Null
    $script:scanPS.AddArgument($lblStatus) | Out-Null
    $script:scanPS.AddArgument($lblCount) | Out-Null
    $script:scanPS.AddArgument($prog) | Out-Null
    $script:scanPS.AddArgument($btnStart) | Out-Null
    $script:scanPS.AddArgument($btnCancel) | Out-Null
    $script:scanPS.AddArgument($state) | Out-Null
$script:scanPS.AddArgument($roots) | Out-Null
    $script:scanPS.AddArgument($minBytes) | Out-Null
    $script:scanPS.AddArgument($extList) | Out-Null
    $script:scanPS.AddArgument($skipZero) | Out-Null
    $script:scanPS.AddArgument($noRecurse) | Out-Null
    $script:scanAsync = $script:scanPS.BeginInvoke()
    $timer.Start()
})

$btnCancel.Add_Click({
    # Hard stop: kill the running scan runspace immediately.
    $state.Stop = $true
    $btnCancel.Enabled = $false
    if ($script:scanPS) {
        try { $script:scanPS.Stop() } catch {}
    }
    $lblStatus.Text = "Scan stopped."
    $lblCount.Text = "Scan stopped by user."
    $btnStart.Enabled = $true
    $btnStart.Text = "START SCAN"
})

$btnOpen.Add_Click({
    if ($list.SelectedItems.Count -gt 0) {
        $sel = $list.SelectedItems[0].SubItems[2].Text
        Start-Process -FilePath "explorer.exe" -ArgumentList "/select,`"$sel`""
    } else {
        [System.Windows.Forms.MessageBox]::Show(
            "Select a duplicate file first.", "DGs Pro Duplicate Finder",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
    }
})

$btnCopy.Add_Click({
    if ($list.SelectedItems.Count -gt 0) {
        $paths = @($list.SelectedItems | ForEach-Object { $_.SubItems[2].Text })
        [System.Windows.Forms.Clipboard]::SetText(($paths -join "`n"))
        $lblStatus.Text = "Copied $($paths.Count) path(s) to clipboard."
    }
})

$btnDelSel.Add_Click({
    if ($list.SelectedItems.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show(
            "Select one or more duplicate files first.", "DGs Pro Duplicate Finder",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
        return
    }
    $paths = @($list.SelectedItems | ForEach-Object { $_.SubItems[2].Text } | Select-Object -Unique)
    $plural = $(if ($paths.Count -eq 1) { "1 file" } else { "$($paths.Count) files" })
    $confirmed = $true
    if ($env:DUPLICATE_FINDER_NO_CONFIRM -ne "1") {
        $confirmed = [System.Windows.Forms.MessageBox]::Show(
            "Send $plural to the Recycle Bin?`n`nUnselected files are NOT touched.",
            "Confirm Delete",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Warning,
            [System.Windows.Forms.MessageBoxDefaultButton]::Button2) -eq "Yes"
    }
    if (-not $confirmed) { return }

    $ok = 0
    foreach ($p in $paths) {
        try {
            Remove-ToRecycleBin $p
            $ok++
        } catch {
            $lblStatus.Text = "Could not delete: $p"
        }
    }

    $list.BeginUpdate()
    foreach ($it in @($list.SelectedItems)) { $list.Items.Remove($it) }
    $list.EndUpdate()
    $lblStatus.Text = "Deleted $ok of $($paths.Count) file(s) to the Recycle Bin."
})

function Show-KeepChoice {
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = "Batch Delete - keep which file per set?"
    $dlg.StartPosition = "CenterParent"
    $dlg.FormBorderStyle = "FixedDialog"
    $dlg.MaximizeBox = $false
    $dlg.MinimizeBox = $false
    $dlg.ClientSize = New-Object System.Drawing.Size(430, 230)
    $dlg.BackColor = $colors.panel
    $dlg.ForeColor = $colors.text
    $dlg.Font = New-Object System.Drawing.Font("Segoe UI", 10)

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = "One file per duplicate set is KEPT. Choose which one:"
    $lbl.Location = New-Object System.Drawing.Point(14, 12)
    $lbl.AutoSize = $true
    $dlg.Controls.Add($lbl)

    $opts = @(
        @{ t = "Keep the newest (by modified date)"; v = "Newest" },
        @{ t = "Keep the oldest (by modified date)"; v = "Oldest" },
        @{ t = "Keep the largest (by size)";         v = "Largest" },
        @{ t = "Keep the first listed";              v = "First" }
    )
    $rbs = @{}
    $y = 42
    $first = $true
    foreach ($o in $opts) {
        $rb = New-Object System.Windows.Forms.RadioButton
        $rb.Text = $o.t
        $rb.AutoSize = $true
        $rb.Location = New-Object System.Drawing.Point(28, $y)
        $rb.Checked = $first
        $first = $false
        $dlg.Controls.Add($rb)
        $rbs[$o.v] = $rb
        $y += 30
    }

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = "Delete"
    $btnOk.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $btnOk.Location = New-Object System.Drawing.Point(210, $y + 8)
    $btnOk.FlatStyle = "Flat"
    $btnOk.BackColor = $colors.danger
    $btnOk.ForeColor = [System.Drawing.Color]::White
    $dlg.Controls.Add($btnOk)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = "Cancel"
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $btnCancel.Location = New-Object System.Drawing.Point(310, $y + 8)
    $btnCancel.FlatStyle = "Flat"
    $btnCancel.BackColor = $colors.panel
    $btnCancel.ForeColor = $colors.text
    $dlg.Controls.Add($btnCancel)

    $dlg.AcceptButton = $btnOk
    $dlg.CancelButton = $btnCancel

    if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return $null }
    foreach ($k in $rbs.Keys) { if ($rbs[$k].Checked) { return $k } }
    return $null
}

$btnBatch.Add_Click({
    if ($list.Items.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show(
            "Nothing to delete - run a scan first.", "DGs Pro Duplicate Finder",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
        return
    }

    $strategy = Show-KeepChoice
    if (-not $strategy) { return }

    $keep = @{}
    $keepItem = @{}
    $toDelete = New-Object System.Collections.Generic.List[object]
    $deletePaths = New-Object System.Collections.Generic.List[string]
    foreach ($it in $list.Items) {
        $set = $it.SubItems[0].Text
        $path = $it.SubItems[2].Text
        if (-not $keep.ContainsKey($set)) {
            $keep[$set] = $path
            $keepItem[$set] = $it
            continue
        }
        $keepPath = $keep[$set]
        $candA = $null; $candB = $null
        if ($strategy -ne "First") {
            $candA = Get-Item -LiteralPath $path -ErrorAction SilentlyContinue
            $candB = Get-Item -LiteralPath $keepPath -ErrorAction SilentlyContinue
        }
        $replace = $false
        if ($strategy -eq "Newest"   -and $candA -and $candB) { $replace = $candA.LastWriteTime -gt $candB.LastWriteTime }
        if ($strategy -eq "Oldest"   -and $candA -and $candB) { $replace = $candA.LastWriteTime -lt $candB.LastWriteTime }
        if ($strategy -eq "Largest"  -and $candA -and $candB) { $replace = $candA.Length -gt $candB.Length }

        if ($replace) {
            $toDelete.Add($keepItem[$set])
            $deletePaths.Add($keepPath)
            $keep[$set] = $path
            $keepItem[$set] = $it
        } else {
            $toDelete.Add($it)
            $deletePaths.Add($path)
        }
    }

    if ($deletePaths.Count -eq 0) { return }

    $confirmed = $true
    if ($env:DUPLICATE_FINDER_NO_CONFIRM -ne "1") {
        $confirmed = [System.Windows.Forms.MessageBox]::Show(
            "Batch delete $($deletePaths.Count) duplicate files?`n`nOne file per set is KEPT, the rest go to the Recycle Bin.",
            "Batch Delete",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Warning,
            [System.Windows.Forms.MessageBoxDefaultButton]::Button2) -eq "Yes"
    }
    if (-not $confirmed) { return }

    $ok = 0
    foreach ($p in $deletePaths) {
        try {
            Remove-ToRecycleBin $p
            $ok++
        } catch {
            $lblStatus.Text = "Could not delete: $p"
        }
    }

    $list.BeginUpdate()
    foreach ($it in $toDelete) { $list.Items.Remove($it) }
    $list.EndUpdate()
    $setsLeft = @($list.Items | ForEach-Object { $_.SubItems[0].Text }) | Select-Object -Unique
    $lblStatus.Text = "Deleted $ok file(s) to the Recycle Bin. $($setsLeft.Count) set(s) remain."
})

$btnSave.Add_Click({
    if ($list.Items.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show(
            "Nothing to save yet - run a scan first.", "DGs Pro Duplicate Finder",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
        return
    }
    $dlg = New-Object System.Windows.Forms.SaveFileDialog
    $dlg.Filter = "CSV files (*.csv)|*.csv"
    $dlg.FileName = "duplicates.csv"
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $lines = New-Object System.Collections.Generic.List[string]
        $lines.Add("Set,Size,File")
        foreach ($it in $list.Items) {
            $lines.Add(("{0},{1},{2}" -f $it.SubItems[0].Text, $it.SubItems[1].Text, $it.SubItems[2].Text))
        }
        [IO.File]::WriteAllLines($dlg.FileName, $lines, [System.Text.Encoding]::UTF8)
        $lblStatus.Text = "Report saved: $($dlg.FileName)"
    }
})

$btnDirs.Add_Click({
    $targets = $script:lastRoots
    if ($targets.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show(
            "Run a scan first so the app knows which folders to clean." ,
            "Delete Empty Folders",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
        return
    }

    # Collect every directory under the scanned roots.
    $allDirs = New-Object System.Collections.Generic.List[string]
    foreach ($t in $targets) {
        if (Test-Path -LiteralPath $t) {
            try {
                Get-ChildItem -LiteralPath $t -Directory -Recurse `
                    -Force -ErrorAction SilentlyContinue | ForEach-Object {
                        $allDirs.Add($_.FullName)
                    }
            } catch {}
        }
    }

    # Bottom-up: deepest first so nested emptied folders are caught.
    $sorted = @($allDirs | Sort-Object { $_.Length } -Descending)

    if ($sorted.Count -eq 0) {
        $lblStatus.Text = "No folders found under the scanned location."
        return
    }

    $confirm = $true
    if ($env:DUPLICATE_FINDER_NO_CONFIRM -ne "1") {
        $confirm = [System.Windows.Forms.MessageBox]::Show(
            "Delete empty folders under the scanned location?`n`nOnly folders with NO files left inside will be removed (to the Recycle Bin).",
            "Delete Empty Folders",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Warning,
            [System.Windows.Forms.MessageBoxDefaultButton]::Button2) -eq "Yes"
    }
    if (-not $confirm) { return }

    $deleted = 0
    foreach ($d in $sorted) {
        if (-not (Test-Path -LiteralPath $d)) { continue }
        # Skip if it still contains anything (files or leftover dirs).
        if ((Get-ChildItem -LiteralPath $d -Force -ErrorAction SilentlyContinue).Count -gt 0) { continue }
        try {
            [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory(
                $d, 'OnlyErrorDialogs', 'SendToRecycleBin')
            $deleted++
            $lblStatus.Text = "Removed empty folder: $d"
            [System.Windows.Forms.Application]::DoEvents()
        } catch {
            $lblStatus.Text = "Could not remove: $d"
        }
    }
    $lblStatus.Text = "Deleted $deleted empty folder(s)."
})

$btnSort.Add_Click({
    $targets = @($script:lastRoots | Where-Object { $_ -and (Test-Path -LiteralPath $_ -ErrorAction SilentlyContinue) })
    if ($targets.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show(
            "Run a scan first so the app knows which folders to sort.",
            "Sort by Type",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
        return
    }

    $confirm = $true
    if ($env:DUPLICATE_FINDER_NO_CONFIRM -ne "1") {
        $confirm = [System.Windows.Forms.MessageBox]::Show(
            "Move ALL files under the scanned location(s) into one central folder, arranged in subfolders named by file type (e.g. .EXE, .BAT, .JPG)?`n`n`nThis moves every file into its type folder - NOT just duplicates.`nThe type folders are created on your Desktop under 'Sorted by Type'.",
            "Sort by Type",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Warning,
            [System.Windows.Forms.MessageBoxDefaultButton]::Button2) -eq "Yes"
    }
    if (-not $confirm) { return }

    $desktop = [Environment]::GetFolderPath("Desktop")
    $baseDir = Join-Path $desktop "Sorted by Type"
    $count = 1
    while (Test-Path -LiteralPath $baseDir) {
        $baseDir = Join-Path $desktop ("Sorted by Type ({0})" -f $count)
        $count++
    }
    New-Item -ItemType Directory -Path $baseDir -Force | Out-Null

    $moved = 0
    $short = 0
    foreach ($t in $targets) {
        $files = @(Get-ChildItem -LiteralPath $t -File -Recurse -Force `
            -Attributes !ReparsePoint -ErrorAction SilentlyContinue)
        foreach ($f in $files) {
            # Never sort files that are already inside the central folder.
            if ($f.FullName.StartsWith($baseDir, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
            $ext = [IO.Path]::GetExtension($f.Name)
            $typeDirName = if ([string]::IsNullOrEmpty($ext)) { "[no extension]" } else { $ext.ToUpper() }
            $typeDir = Join-Path $baseDir $typeDirName
            if (-not (Test-Path -LiteralPath $typeDir)) {
                New-Item -ItemType Directory -Path $typeDir -Force | Out-Null
            }

            $dest = Join-Path $typeDir $f.Name
            $n = 1
            while (Test-Path -LiteralPath $dest) {
                $stem = [IO.Path]::GetFileNameWithoutExtension($f.Name)
                $dest = Join-Path $typeDir ("{0} ({1}){2}" -f $stem, $n, $ext)
                $n++
            }

            try {
                Move-Item -LiteralPath $f.FullName -Destination $dest -Force -ErrorAction Stop
                $moved++
                if ($moved % 25 -eq 0) {
                    $lblStatus.Text = "Sorting... moved $moved file(s)"
                    [System.Windows.Forms.Application]::DoEvents()
                }
            } catch {
                $short++
                $lblStatus.Text = "Could not move: $($f.FullName)"
            }
        }
    }

    $lblStatus.Text = "Sorted $moved file(s) by type into: $baseDir"
    [System.Windows.Forms.MessageBox]::Show(
        "Sorted $moved file(s) by type.`n`nSaved to:`n$baseDir",
        "Sort by Type",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
    try { Start-Process -FilePath "explorer.exe" -ArgumentList "`"$baseDir`"" } catch {}
})

$form.Add_FormClosed({
    if ($script:scanPS) {
        try { $script:scanPS.Stop() } catch {}
        try { $script:scanPS.Dispose() } catch {}
    }
})

if ($AutoClose -gt 0) {
    $closeTimer = New-Object System.Windows.Forms.Timer
    $closeTimer.Interval = ($AutoClose * 1000)
    $closeTimer.Add_Tick({
        $closeTimer.Stop()
        $form.Close()
    })
    $closeTimer.Start()
}

if ($AutoStart) {
    $form.Add_Shown({ $btnStart.PerformClick() })
}

if (Get-Command Apply-SuiteTheme -ErrorAction SilentlyContinue) { Apply-SuiteTheme $form }

$form.WindowState = [Windows.Forms.FormWindowState]::Normal
$__svr = $null; try { $__svr = (Get-Content -LiteralPath (Join-Path (Split-Path $PSScriptRoot -Parent) 'version.txt') -Raw -ErrorAction Stop).Trim() } catch { $__svr = '5.0.0' }
$__themeToggle = New-SuiteThemeToggle $form $colors
$__themeToggle.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$__themeToggle.Location = New-Object System.Drawing.Point(($form.ClientSize.Width - 130), 6)
$form.Controls.Add($__themeToggle)
$__verBadge = New-Object System.Windows.Forms.Label
$__verBadge.Text = "v$__svr"
$__verBadge.AutoSize = $true
$__verBadge.ForeColor = $script:C.Muted
$__verBadge.Font = New-Object System.Drawing.Font('Segoe UI Semibold',9)
$__verBadge.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right
$__verBadge.Location = New-Object System.Drawing.Point(($form.ClientSize.Width - 260), 9)
$form.Controls.Add($__verBadge)

[void]$form.ShowDialog()
