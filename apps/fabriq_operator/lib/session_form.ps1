# ========================================
# Fabriq Operator - Session Setup Form
# ========================================
# Displays a GUI form for worker selection,
# host selection (narrow-to-one search on the PC name),
# and master passphrase input.
# Returns a hashtable with session data or $null if cancelled.
# ========================================

# ========================================
# Host selection rules (no UI; pinned by tests/operator/SessionHostSelect.tests.ps1)
# ========================================
# A target host is selected only by explicit input (TM t-0113): the host
# auto-detected for this PC, or search text that equals exactly one
# NewPCName or narrows the host list to exactly one row. There is no
# default row - a pre-highlighted first row let the operator start kitting
# on a host nobody chose.
# The search text matches the END of NewPCName ("0002" -> PC2026010002),
# so a fragment never hits the middle of an unrelated name (e.g. "0105"
# inside PC2026010510 when PC2026010105 is missing from the list).
# AdminID and the other columns are not matched.

function Find-SessionAutoHost {
    param(
        [array]$HostList,
        [string]$CurrentPCName
    )
    if (-not $HostList) { return $null }

    # Pass 1: an explicit hostlist row whose NewPCName equals this PC wins.
    foreach ($h in $HostList) {
        if ($h.NewPCName -eq $CurrentPCName) { return $h }
    }
    # Pass 2: fall back to a self-referencing row (__SELF__ is by definition
    # "this PC"), so the operator does not have to hunt for it manually.
    foreach ($h in $HostList) {
        if ($h.NewPCName -eq '__SELF__' -or $h.OldPCName -eq '__SELF__') { return $h }
    }
    return $null
}

function Get-SessionHostCandidates {
    # Rows whose NewPCName ends with the search text (case-insensitive,
    # surrounding blanks ignored). Empty search text returns every row.
    # Returns a plain array; callers wrap the call in @().
    param(
        [array]$HostList,
        [string]$SearchText
    )
    if (-not $HostList) { return @() }
    $needle = if ($SearchText) { $SearchText.Trim() } else { '' }
    if (-not $needle) { return $HostList }

    $matched = @()
    foreach ($h in $HostList) {
        if ("$($h.NewPCName)".EndsWith($needle, [System.StringComparison]::OrdinalIgnoreCase)) {
            $matched += $h
        }
    }
    return $matched
}

function Get-SessionPinLabel {
    # Text for the Pin column: says that a PIN exists, never the value.
    # __SELF__ is not supported for Pin and resolves to empty at Start.
    param([string]$Pin)
    if ([string]::IsNullOrWhiteSpace($Pin) -or $Pin -eq '__SELF__') { return '' }
    return '(set)'
}

function Resolve-SessionHostSelection {
    # The host the session form treats as selected, or $null (Start Session
    # stays blocked). Empty search text falls back to the auto-detected host
    # ($AutoHost, may be $null). Non-empty search text always governs, even
    # over the auto-detected host. It selects a host when
    #   1. exactly one NewPCName equals it (any length), even if longer names
    #      also end with it ("PC-001" next to "TKY-PC-001"), or else
    #   2. exactly one NewPCName ends with it AND it is at least $MinLength
    #      characters.
    # Duplicate rows of the same NewPCName are never selected.
    param(
        [array]$HostList,
        [string]$SearchText,
        $AutoHost = $null,
        [int]$MinLength = 4
    )
    $needle = if ($SearchText) { $SearchText.Trim() } else { '' }
    if (-not $needle) { return $AutoHost }

    $candidates = @(Get-SessionHostCandidates -HostList $HostList -SearchText $needle)

    # A full name cannot be narrowed further by typing, so it wins over
    # longer names that merely end with it.
    $exact = @($candidates | Where-Object {
        "$($_.NewPCName)".Equals($needle, [System.StringComparison]::OrdinalIgnoreCase)
    })
    if ($exact.Count -eq 1) { return $exact[0] }

    if ($candidates.Count -ne 1) { return $null }
    if ($needle.Length -lt $MinLength) { return $null }
    return $candidates[0]
}

function Show-SessionSetupForm {
    param(
        [array]$Workers,
        [array]$HostList,
        [string]$VerifyTokenPath,
        [string]$CurrentPCName = $env:COMPUTERNAME
    )

    $result = @{
        WorkerID         = ""
        WorkerName       = ""
        SelectedHost     = $null
        MasterPassphrase = ""
        Cancelled        = $true
    }

    $form = New-Object System.Windows.Forms.Form
    Set-FormStyle -Form $form -Title "fabriq operator - Session Setup" -Width 620 -Height 656

    $yPos = 15

    # ========================================
    # Title
    # ========================================
    $titleLabel = New-StyledLabel -Text "fabriq operator" -X 20 -Y $yPos -Width 560 -Height 32 -Font $script:fontTitle -FgColor $script:fgHeader
    $form.Controls.Add($titleLabel)
    $yPos += 40

    # ========================================
    # Worker Selection Section
    # ========================================
    $workerLabel = New-StyledLabel -Text "Worker" -X 20 -Y $yPos -Width 560 -Height 20 -Font $script:fontBold -FgColor $script:fgHeader
    $form.Controls.Add($workerLabel)
    $yPos += 24

    $workerGrid = New-Object System.Windows.Forms.DataGridView
    $workerGrid.Location = New-Object System.Drawing.Point(20, $yPos)
    $workerGrid.Size = New-Object System.Drawing.Size(560, 100)
    Set-GridStyle -Grid $workerGrid

    # Add columns (SortMode = Automatic so header click sorts)
    $colWID = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colWID.Name = "ID"
    $colWID.HeaderText = "ID"
    $colWID.Width = 80
    $colWID.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::Automatic
    $workerGrid.Columns.Add($colWID) | Out-Null

    $colWName = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colWName.Name = "Name"
    $colWName.HeaderText = "Name"
    $colWName.AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::Fill
    $colWName.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::Automatic
    $workerGrid.Columns.Add($colWName) | Out-Null

    # Populate workers
    if ($Workers -and $Workers.Count -gt 0) {
        foreach ($w in $Workers) {
            $workerGrid.Rows.Add($w.ID, $w.Name) | Out-Null
        }
        if ($workerGrid.Rows.Count -gt 0) {
            $workerGrid.Rows[0].Selected = $true
        }
    }

    $form.Controls.Add($workerGrid)
    $yPos += 106

    # Manual worker input (exclusive with grid selection)
    $manualWorkerLabel = New-StyledLabel -Text "or enter manually:" -X 20 -Y $yPos -Width 130 -Height 22 -FgColor $script:fgDim
    $form.Controls.Add($manualWorkerLabel)

    $manualWorkerBox = New-Object System.Windows.Forms.TextBox
    $manualWorkerBox.Location = New-Object System.Drawing.Point(155, $yPos)
    $manualWorkerBox.Size = New-Object System.Drawing.Size(260, 22)
    Set-TextBoxStyle -TextBox $manualWorkerBox
    $form.Controls.Add($manualWorkerBox)
    $yPos += 32

    # ========================================
    # Host Selection Section
    # ========================================
    $hostLabel = New-StyledLabel -Text "Target Host" -X 20 -Y $yPos -Width 560 -Height 20 -Font $script:fontBold -FgColor $script:fgHeader
    $form.Controls.Add($hostLabel)
    $yPos += 24

    # ----------------------------------------
    # PC name input = the host selection input (TM t-0113).
    # The operator types the END of the target's PC name (e.g. the last
    # 4 digits) until exactly one host remains, or the full PC name; the
    # grid lists the rows still matching.
    # Rules: Resolve-SessionHostSelection (top of file).
    # ----------------------------------------
    $minHostInput = 4

    $searchLabel = New-StyledLabel -Text "PC name:" -X 20 -Y $yPos -Width 60 -Height 22 -FgColor $script:fgDim
    $form.Controls.Add($searchLabel)

    $searchBox = New-Object System.Windows.Forms.TextBox
    $searchBox.Location = New-Object System.Drawing.Point(85, $yPos)
    $searchBox.Size = New-Object System.Drawing.Size(380, 22)
    Set-TextBoxStyle -TextBox $searchBox
    $form.Controls.Add($searchBox)

    $totalHosts = if ($HostList) { $HostList.Count } else { 0 }
    $countLabel = New-StyledLabel -Text "$totalHosts / $totalHosts" -X 470 -Y $yPos -Width 110 -Height 22 -FgColor $script:fgDim
    $countLabel.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
    $form.Controls.Add($countLabel)
    $yPos += 30

    # ----------------------------------------
    # Host Grid
    # ----------------------------------------
    $hostGrid = New-Object System.Windows.Forms.DataGridView
    $hostGrid.Location = New-Object System.Drawing.Point(20, $yPos)
    $hostGrid.Size = New-Object System.Drawing.Size(560, 140)
    Set-GridStyle -Grid $hostGrid

    $colHID = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colHID.Name = "AdminID"
    $colHID.HeaderText = "ID"
    $colHID.Width = 50
    $colHID.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::Automatic
    $hostGrid.Columns.Add($colHID) | Out-Null

    $colOld = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colOld.Name = "OldPCName"
    $colOld.HeaderText = "OldPC"
    $colOld.Width = 140
    $colOld.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::Automatic
    $hostGrid.Columns.Add($colOld) | Out-Null

    $colNew = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colNew.Name = "NewPCName"
    $colNew.HeaderText = "NewPC"
    $colNew.AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::Fill
    $colNew.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::Automatic
    $hostGrid.Columns.Add($colNew) | Out-Null

    $colIP = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colIP.Name = "EthernetIP"
    $colIP.HeaderText = "IP"
    $colIP.Width = 130
    $colIP.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::Automatic
    $hostGrid.Columns.Add($colIP) | Out-Null

    $colPin = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colPin.Name = "Pin"
    $colPin.HeaderText = "Pin"
    $colPin.Width = 80
    $colPin.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::Automatic
    $hostGrid.Columns.Add($colPin) | Out-Null

    # HostGroup is shown only when hostlist.csv has the column. The fixed
    # columns give up some width so that the NewPC column stays readable.
    $hasHostGroup = ($totalHosts -gt 0) -and (@($HostList)[0].PSObject.Properties.Name -contains 'HostGroup')
    if ($hasHostGroup) {
        $colOld.Width = 100
        $colIP.Width  = 105
        $colPin.Width = 55
        $colHostGroup = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
        $colHostGroup.Name = "HostGroup"
        $colHostGroup.HeaderText = "HostGroup"
        $colHostGroup.Width = 110
        $colHostGroup.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::Automatic
        $hostGrid.Columns.Add($colHostGroup) | Out-Null
    }

    # ----------------------------------------
    # Selection state. $hostState.Selected is the ONLY source of truth for
    # the target host; the grid highlight merely mirrors it. Tracked by
    # OBJECT REFERENCE so it survives filter redraws (row indices shift on
    # Rows.Clear()+rebuild). Held in a hashtable so event handlers can
    # update it.
    # ----------------------------------------
    $autoSelectedHost = Find-SessionAutoHost -HostList $HostList -CurrentPCName $CurrentPCName
    $hostState = @{
        Auto     = $autoSelectedHost
        Selected = $autoSelectedHost
        Syncing  = $false
    }

    # Mirror $hostState.Selected onto the grid highlight. DataGridView
    # selects its first row on its own (on handle creation, on focus, and
    # on row rebuild - measured 2026-10-23), and a row click selects too.
    # Every such change is reverted here, so the highlight never shows a
    # host the operator did not choose by input.
    $syncHostGridSelection = {
        $hostState.Syncing = $true
        try {
            $hostGrid.ClearSelection()
            if ($null -ne $hostState.Selected) {
                foreach ($r in $hostGrid.Rows) {
                    if ([object]::ReferenceEquals($r.Tag, $hostState.Selected)) {
                        $r.Selected = $true
                        break
                    }
                }
            }
        }
        finally {
            $hostState.Syncing = $false
        }
    }

    $form.Controls.Add($hostGrid)
    $yPos += 146

    # Selection status (what the input resolved to, or what is missing)
    $hostOkColor  = [System.Drawing.Color]::FromArgb(46, 125, 50)
    $hostErrColor = [System.Drawing.Color]::FromArgb(198, 40, 40)
    $hostStatusLabel = New-StyledLabel -Text "" -X 20 -Y $yPos -Width 560 -Height 18 -FgColor $script:fgHeader
    $form.Controls.Add($hostStatusLabel)
    $yPos += 20

    # Target host, shown large so the operator can compare it with the
    # label on the PC before starting.
    $targetLabel = New-StyledLabel -Text "" -X 20 -Y $yPos -Width 560 -Height 24 -Font $script:fontLarge -FgColor $script:fgDim
    $form.Controls.Add($targetLabel)
    $yPos += 30

    $updateHostStatus = {
        param([string]$needle, [int]$candidateCount)

        $sel = $hostState.Selected
        if ($null -ne $sel) {
            $name = if ($sel.NewPCName -eq '__SELF__') { "(this PC) $CurrentPCName" } else { "$($sel.NewPCName)" }
            $idPart = if ([string]::IsNullOrWhiteSpace("$($sel.AdminID)")) { "" } else { "   (ID $($sel.AdminID))" }
            $targetLabel.Text = "Target: $name$idPart"
            $targetLabel.ForeColor = $hostOkColor
            $hostStatusLabel.ForeColor = $hostOkColor
            if (-not $needle) {
                $hostStatusLabel.Text = "* Auto-detected: $CurrentPCName (matches current PC)"
            }
            elseif ($candidateCount -gt 1) {
                # Selected by its full name while longer names still match
                $others = $candidateCount - 1
                $othersText = if ($others -eq 1) { "1 other PC name also ends" } else { "$others other PC names also end" }
                $hostStatusLabel.Text = "* Exact match - $othersText with '$needle'."
            }
            else {
                $hostStatusLabel.Text = "* Narrowed to one host"
            }
            return
        }

        $targetLabel.Text = "Target: (none)"
        $targetLabel.ForeColor = $script:fgDim
        $hostStatusLabel.ForeColor = $script:fgHeader
        if (-not $needle) {
            $hostStatusLabel.Text = "Type the end of the PC name ($minHostInput+ characters) until exactly one host remains."
        }
        elseif ($candidateCount -eq 0) {
            $hostStatusLabel.ForeColor = $hostErrColor
            $hostStatusLabel.Text = "No PC name ends with '$needle' - the host may be missing from the host list."
        }
        elseif ($candidateCount -gt 1) {
            $hostStatusLabel.Text = "$candidateCount hosts match - keep typing until exactly one remains."
        }
        else {
            $hostStatusLabel.Text = "Type at least $minHostInput characters (or the full PC name)."
        }
    }

    # ----------------------------------------
    # Filter scriptblock: rebuilds the Host Grid with the rows still
    # matching the PC name input, then resolves the selection. Stores the
    # source host object in Row.Tag so the Start handler can resolve the
    # highlight back to the source host regardless of sort order or filter.
    # ----------------------------------------
    $refreshHostGrid = {
        param([string]$searchText)

        $needle = if ($searchText) { $searchText.Trim() } else { '' }
        $candidates = @(Get-SessionHostCandidates -HostList $HostList -SearchText $needle)

        # Rebuilding rows makes the grid select its first row; suppress the
        # mirror while rebuilding and re-apply it once below.
        $hostState.Syncing = $true
        try {
            $hostGrid.Rows.Clear()
            foreach ($h in $candidates) {
                # Display __SELF__ cells as a friendly placeholder so the
                # operator is not shown an opaque token; the raw object
                # stays in Row.Tag, so Start-time resolution is unaffected.
                $selfLabel = '(this PC)'
                $dispOld = if ($h.OldPCName  -eq '__SELF__') { $selfLabel } else { $h.OldPCName }
                $dispNew = if ($h.NewPCName  -eq '__SELF__') { $selfLabel } else { $h.NewPCName }
                $dispEth = if ($h.EthernetIP -eq '__SELF__') { $selfLabel } else { $h.EthernetIP }
                $rowIdx = $hostGrid.Rows.Add($h.AdminID, $dispOld, $dispNew, $dispEth, (Get-SessionPinLabel -Pin $h.Pin))
                if ($hasHostGroup) { $hostGrid.Rows[$rowIdx].Cells['HostGroup'].Value = "$($h.HostGroup)" }
                $hostGrid.Rows[$rowIdx].Tag = $h
            }
        }
        finally {
            $hostState.Syncing = $false
        }

        $countLabel.Text = "$($candidates.Count) / $totalHosts"

        $hostState.Selected = Resolve-SessionHostSelection -HostList $HostList -SearchText $needle -AutoHost $hostState.Auto -MinLength $minHostInput
        & $syncHostGridSelection
        if ($hostGrid.SelectedRows.Count -gt 0) {
            try { $hostGrid.FirstDisplayedScrollingRowIndex = $hostGrid.SelectedRows[0].Index } catch { }
        }
        & $updateHostStatus $needle $candidates.Count
    }

    # Any selection change not made by the mirror itself (implicit first-row
    # selection, row click) is reverted to $hostState.Selected.
    $hostGrid.Add_SelectionChanged({
        if (-not $hostState.Syncing) { & $syncHostGridSelection }
    })

    # Initial populate
    & $refreshHostGrid ''

    # ========================================
    # Master Passphrase Section
    # ========================================
    $ppLabel = New-StyledLabel -Text "Master Passphrase" -X 20 -Y $yPos -Width 560 -Height 20 -Font $script:fontBold -FgColor $script:fgHeader
    $form.Controls.Add($ppLabel)
    $yPos += 24

    $ppBox = New-Object System.Windows.Forms.TextBox
    $ppBox.Location = New-Object System.Drawing.Point(20, $yPos)
    $ppBox.Size = New-Object System.Drawing.Size(400, 24)
    $ppBox.UseSystemPasswordChar = $true
    Set-TextBoxStyle -TextBox $ppBox
    $form.Controls.Add($ppBox)
    $yPos += 34

    # Validation message label
    $msgLabel = New-StyledLabel -Text "" -X 20 -Y $yPos -Width 560 -Height 20 -FgColor ([System.Drawing.Color]::FromArgb(198, 40, 40))
    $form.Controls.Add($msgLabel)
    $yPos += 28

    # ========================================
    # Buttons
    # ========================================
    $startButton = New-StyledButton -Text "Start Session" -X 370 -Y $yPos -Width 140 -Height 34 -BgColor $script:bgAccent
    $startButton.Font = $script:fontBold
    $form.Controls.Add($startButton)

    $cancelButton = New-StyledButton -Text "Quit" -X 240 -Y $yPos -Width 120 -Height 34
    $form.Controls.Add($cancelButton)

    # ========================================
    # Event Handlers
    # ========================================

    # Manual vs grid-selected worker: exclusive inputs
    $manualWorkerBox.Add_TextChanged({
        if ($manualWorkerBox.Text.Length -gt 0) {
            $workerGrid.ClearSelection()
        }
    })

    $workerGrid.Add_CellClick({
        $manualWorkerBox.Text = ""
    })

    # Live host filter + selection on every keystroke in the PC name box
    $searchBox.Add_TextChanged({
        $msgLabel.Text = ""
        & $refreshHostGrid $searchBox.Text
    })

    # Escape clears the search; Enter advances focus to passphrase
    $searchBox.Add_KeyDown({
        if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Escape) {
            $searchBox.Text = ""
            $_.Handled = $true
            $_.SuppressKeyPress = $true
        }
        elseif ($_.KeyCode -eq [System.Windows.Forms.Keys]::Return) {
            $ppBox.Focus()
            $_.Handled = $true
            $_.SuppressKeyPress = $true
        }
    })

    # Enter in passphrase box = Start Session
    $ppBox.Add_KeyDown({
        if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Return) {
            $startButton.PerformClick()
        }
    })

    # Start Session button
    $startButton.Add_Click({
        # Resolve worker
        if ($manualWorkerBox.Text.Length -gt 0) {
            $result.WorkerID = "MANUAL"
            $result.WorkerName = $manualWorkerBox.Text.Trim()
        }
        elseif ($workerGrid.SelectedRows.Count -gt 0) {
            $row = $workerGrid.SelectedRows[0]
            $result.WorkerID = $row.Cells["ID"].Value
            $result.WorkerName = $row.Cells["Name"].Value
        }
        else {
            $msgLabel.Text = "Please select a worker or enter a name manually."
            return
        }

        if ([string]::IsNullOrWhiteSpace($result.WorkerName)) {
            $msgLabel.Text = "Worker name cannot be empty."
            return
        }

        # Resolve host: only an explicitly selected host may start a session
        # (auto-detected, or resolved from the PC name input).
        # Fail-closed unless the highlighted row IS that host (Row.Tag,
        # stable across sort and filter states), so what the operator sees
        # is what gets applied.
        $selectedHostObj = $hostState.Selected
        if ($null -eq $selectedHostObj -or
            $hostGrid.SelectedRows.Count -ne 1 -or
            -not [object]::ReferenceEquals($hostGrid.SelectedRows[0].Tag, $selectedHostObj)) {
            $msgLabel.Text = "Select the target host: type the end of its PC name until exactly one host remains."
            $searchBox.Focus()
            return
        }
        $result.SelectedHost = $selectedHostObj

        # Validate passphrase
        $pp = $ppBox.Text
        if ([string]::IsNullOrWhiteSpace($pp)) {
            $msgLabel.Text = "Master passphrase is required."
            return
        }

        # Fail-closed: a missing verification token must BLOCK the session,
        # not skip verification — an unverified (possibly mistyped)
        # passphrase silently breaks every ENC: decryption downstream.
        if ([string]::IsNullOrWhiteSpace($VerifyTokenPath) -or -not (Test-Path $VerifyTokenPath)) {
            $msgLabel.Text = "Verification token not found - cannot verify passphrase. Run Fabriq Studio to generate it."
            return
        }
        if (-not (Test-MasterPassphrase -Passphrase $pp -VerifyTokenPath $VerifyTokenPath)) {
            $msgLabel.Text = "Passphrase verification failed. Please try again."
            $ppBox.SelectAll()
            $ppBox.Focus()
            return
        }

        $result.MasterPassphrase = $pp
        $result.Cancelled = $false
        $form.Close()
    })

    # Cancel button
    $cancelButton.Add_Click({
        $result.Cancelled = $true
        $form.Close()
    })

    # Show dialog. Re-apply the host highlight once the grid is live (the
    # first-row selection made on handle creation is reverted here at the
    # latest).
    $form.Add_Shown({
        & $syncHostGridSelection
        $form.Activate()
    })
    [void]$form.ShowDialog()
    $form.Dispose()

    return $result
}
