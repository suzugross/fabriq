# ========================================
# Fabriq Operator - FlexProfile Dashboard
# ========================================
# Per-module state-aware execution dashboard. Lets the operator
# selectively re-run modules from a profile while preserving the
# Linear pipeline (Resolve-ProfileModules -> Invoke-BatchExecution
# -> Complete-ProfileExecution).
#
# This file only renders the form and returns the operator's intent.
# Actual execution dispatch happens in main.ps1 (P6 wiring).
# ========================================

function Get-FlexModuleStateMap {
    # Resolves the state the dashboard shows for each row of ONE profile:
    # Order -> @{ Status; Verified; Message }. No UI - kept apart from
    # Show-FlexDashboard so the matching rules can be unit-tested.
    #
    # A result belongs to (SessionID, Profile, Order). Order is local to a
    # profile, so a result recorded for another profile earlier in this
    # session is NOT this profile's state, even when its Order equals a
    # row's Order here (an Order-only match used to paint a never-run row
    # with the other profile's Success).
    #
    # Precedence (later wins):
    #   1. Seed all rows as Pending
    #   2. Overlay history.csv (latest entry per Order; current SessionID,
    #      this profile)
    #   3. Overlay $LastBatchResults (most recent in-process record, this
    #      profile)
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][array]$Rows,
        [Parameter(Mandatory)][string]$ProfileName,
        [array]$LastBatchResults = @()
    )

    $stateMap = @{}
    foreach ($r in $Rows) {
        $stateMap[[int]$r.Order] = @{ Status = 'Pending'; Verified = $null; Message = '' }
    }

    if (-not [string]::IsNullOrEmpty($env:SELECTED_KANRI_NO)) {
        $history = @(Import-ExecutionHistory -FilterKanriNo $env:SELECTED_KANRI_NO)
        # Current session + this profile only. Rows without a profile
        # (ad-hoc runs from the Modules tab, menu-mode batches, markers)
        # drop out here: letting them through painted a never-run Profile
        # row with an unrelated result (false green / false UI gate).
        $profileHist = @($history | Where-Object {
            $_.SessionID -eq $script:SessionID -and "$($_.Profile)" -eq $ProfileName
        })

        # Import-ExecutionHistory returns descending by Timestamp, so the
        # first occurrence per Order is the latest. Order is the row
        # identity inside a profile; MenuName is not (two rows may run the
        # same module, e.g. same module + segment at Orders 80 and 110).
        $byOrder = @{}
        foreach ($h in $profileHist) {
            if ([string]::IsNullOrWhiteSpace($h.Order)) { continue }
            try {
                $hOrder = [int]$h.Order
                if ($hOrder -gt 0 -and -not $byOrder.ContainsKey($hOrder)) {
                    $byOrder[$hOrder] = $h
                }
            } catch { }
        }

        foreach ($r in $Rows) {
            $rOrder = [int]$r.Order
            if (-not $byOrder.ContainsKey($rOrder)) { continue }
            $found = $byOrder[$rOrder]
            $verified = if ($found.Verified -eq 'True') { $true }
                        elseif ($found.Verified -eq 'False') { $false }
                        else { $null }
            $stateMap[$rOrder] = @{
                Status   = $found.Status
                Verified = $verified
                Message  = $found.Message
            }
        }
    }

    foreach ($lbr in $LastBatchResults) {
        # The last batch may have run for another profile (or in menu mode).
        if ("$($lbr.ProfileName)" -ne $ProfileName) { continue }
        $ord = [int]$lbr.Order
        if ($stateMap.ContainsKey($ord)) {
            $stateMap[$ord] = @{
                Status   = $lbr.Status
                Verified = $lbr.Verified
                Message  = $lbr.Message
            }
        }
    }

    # Rows for other hosts (HostGroup) show N/A unless an outcome is recorded.
    foreach ($r in $Rows) {
        $st = $stateMap[[int]$r.Order]
        if (Test-FabriqRowNotApplicable -Module $r -Status $st.Status -Verified $st.Verified) {
            $stateMap[[int]$r.Order] = @{
                Status   = 'N/A'
                Verified = $null
                Message  = "Not for this host (HostGroup: $($r._HostGroup))"
            }
        }
    }

    return $stateMap
}

function Show-FlexDashboard {
    param(
        [Parameter(Mandatory)][string]$ProfilePath,
        [Parameter(Mandatory)][string]$ProfileName,
        [Parameter(Mandatory)][array]$AllModules,
        # Optional: most-recent batch results from $script:LastBatchResults.
        # When present, overlays history.csv for the rows it covers (more
        # authoritative than history because the history CSV may not have
        # been re-imported since the last write). Entries recorded for
        # another profile are ignored (see Get-FlexModuleStateMap).
        [array]$LastBatchResults = @(),
        # Optional: timestamp of last [Complete] press (display only)
        [string]$LastFinalizedAt = "",
        # When $true, the header shows a red "PENDING FINALIZE" badge in
        # place of the "Last finalized" line, and [Back] / X-button close
        # asks for confirmation. Caller (Invoke-FlexProfileLoop) tracks
        # this flag across dashboard reopens so it persists from batch
        # completion to operator's [Complete] press.
        [bool]$PendingFinalize = $false,
        [string]$HostName = $env:SELECTED_NEW_PCNAME,
        [string]$WorkerName = $env:FABRIQ_WORKER_NAME
    )

    # ----------------------------------------
    # Load profile rows (incl. Enabled=0 ones)
    # ----------------------------------------
    $resolved = Resolve-ProfileModules -ProfileCsvPath $ProfilePath -AllModules $AllModules -IncludeDisabled
    $rows = @($resolved.ValidModules | Sort-Object Order)

    # State map: Order -> { Status, Verified, Message } for THIS profile.
    $stateMap = Get-FlexModuleStateMap -Rows $rows -ProfileName $ProfileName -LastBatchResults $LastBatchResults

    # __GATE__ barrier (TM t-0073): the Order of the first unsatisfied gate,
    # or $null. A window is unsatisfied if a module in it has Status
    # Error/Partial OR a failed Post-Apply Verification (Verified = $false).
    # Rows at/after the barrier are blocked here in the UI (checkbox + Run
    # disabled); the kernel (Invoke-BatchExecution) enforces the same rule
    # authoritatively, so this grayout is the operator-facing reflection.
    $gateStatusMap = @{}
    $gateVerifiedMap = @{}
    foreach ($k in $stateMap.Keys) {
        $gateStatusMap[[int]$k]   = $stateMap[$k].Status
        $gateVerifiedMap[[int]$k] = $stateMap[$k].Verified
    }
    $gateBarrier = Get-FabriqGateBarrier -Rows $rows -StatusMap $gateStatusMap -VerifiedMap $gateVerifiedMap

    # ----------------------------------------
    # Result hashtable returned to caller
    # ----------------------------------------
    # Action values:
    #   Close / RunSingle / RunBatch / RunGroup / Complete /
    #   RestartNow / ResetState
    $result = @{
        Action           = "Close"
        SelectedOrders   = @()
        TargetOrder      = -1
        TargetGroup      = ""
        AutoPilot        = $false
        AutoPilotWaitSec = 3
        ResetTargetOrder = -1
    }

    # Internal dashboard state (separate from $result return value).
    # BulkUpdating: set $true while the AutoPilot toggle is bulk-setting
    # row checkboxes, so the per-cell CellValueChanged handler can
    # short-circuit its updateCounters call (which would otherwise fire
    # N times for N rows during a bulk operation). Hashtable is used so
    # event handler scriptblocks can mutate the value via reference.
    $flexState = @{ BulkUpdating = $false }

    # ----------------------------------------
    # Compute unique groups (preserves CSV appearance order)
    # ----------------------------------------
    # Groups bar is rendered only when at least one row has a non-empty
    # _Group value, so old profiles without the Group column have zero
    # layout impact (form / grid Y stays at the original position).
    $uniqueGroups = @()
    $seenGroups   = @{}
    foreach ($r in $rows) {
        $g = if ($r.PSObject.Properties.Name -contains '_Group') { "$($r._Group)".Trim() } else { "" }
        if (-not [string]::IsNullOrWhiteSpace($g) -and -not $seenGroups.ContainsKey($g)) {
            $seenGroups[$g] = $true
            $uniqueGroups += $g
        }
    }
    $hasGroups = ($uniqueGroups.Count -gt 0)

    # Layout offsets: with-Groups variants are 40px taller to fit the
    # Groups bar between header and grid. The +40 below the footer
    # accounts for the form's title bar + bottom border (chrome) so
    # the [Complete] button is fully visible. Pre-3.2.1 used +20
    # which truncated the [Complete] row at the bottom.
    $groupsBarY = 52
    $groupsBarH = 40
    $gridY      = if ($hasGroups) { $groupsBarY + $groupsBarH + 4 } else { 60 }
    $gridH      = 470
    $footerY    = $gridY + $gridH + 10
    $formH      = $footerY + 80 + 40

    # ----------------------------------------
    # Form scaffold
    # ----------------------------------------
    $form = New-Object System.Windows.Forms.Form
    Set-FormStyle -Form $form -Title "fabriq - FlexProfile: $ProfileName" -Width 900 -Height $formH

    # Header bar
    $headerPanel = New-StyledPanel -X 0 -Y 0 -Width 900 -Height 50 -BgColor $script:bgPanel
    $form.Controls.Add($headerPanel)

    $titleLbl = New-StyledLabel -Text "FlexProfile: $ProfileName" -X 16 -Y 6 -Width 600 -Height 22 -Font $script:fontLarge -FgColor $script:fgWhite
    $headerPanel.Controls.Add($titleLbl)

    # Header sub-line: Pending Finalize badge (warning) takes precedence
    # over the neutral "Last finalized" timestamp. They communicate
    # mutually exclusive states — pending = batch ran but no Complete
    # yet, finalized = Complete pressed.
    if ($PendingFinalize) {
        $finalizedLbl = New-Object System.Windows.Forms.Label
        $finalizedLbl.Location = New-Object System.Drawing.Point(16, 28)
        $finalizedLbl.Size = New-Object System.Drawing.Size(180, 18)
        $finalizedLbl.Text = "  PENDING FINALIZE  "
        $finalizedLbl.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
        $finalizedLbl.Font = $script:fontBold
        $finalizedLbl.BackColor = $script:bgDelete
        $finalizedLbl.ForeColor = $script:fgWhite
    }
    else {
        $finalizedTxt = if ([string]::IsNullOrEmpty($LastFinalizedAt)) {
            "Last finalized: -"
        } else {
            "Last finalized: $LastFinalizedAt"
        }
        $finalizedLbl = New-StyledLabel -Text $finalizedTxt -X 16 -Y 28 -Width 400 -Height 18 -FgColor ([System.Drawing.Color]::FromArgb(200, 200, 200))
    }
    $headerPanel.Controls.Add($finalizedLbl)

    $hostLbl = New-StyledLabel -Text "$HostName  |  W: $WorkerName" -X 500 -Y 14 -Width 380 -Height 22 -FgColor ([System.Drawing.Color]::FromArgb(200, 200, 200))
    $hostLbl.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
    $headerPanel.Controls.Add($hostLbl)

    # ----------------------------------------
    # Groups bar (only when CSV has Group column with values)
    # ----------------------------------------
    # One [Run: <Group>] button per unique Group value, dispatched as
    # the new "RunGroup" action which translates into the same Invoke-
    # BatchExecution call as RunBatch — just sourced from the group's
    # Order list rather than the operator's checkbox state. Layout:
    # single row, ~135px per button. Profiles with 5-6 groups fit in
    # the 870px panel without clipping; more groups will extend past
    # the right edge (not auto-wrapped — kept simple per YAGNI).
    if ($hasGroups) {
        $groupsPanel = New-StyledPanel -X 10 -Y $groupsBarY -Width 870 -Height $groupsBarH -BgColor $script:bgTabPage
        $form.Controls.Add($groupsPanel)

        $groupsLbl = New-StyledLabel -Text "Groups:" -X 8 -Y 11 -Width 60 -Height 20 -Font $script:fontBold -FgColor $script:fgText
        $groupsPanel.Controls.Add($groupsLbl)

        $btnX = 72
        $btnW = 130
        foreach ($g in $uniqueGroups) {
            $btnGroup = New-StyledButton -Text "Run: $g" -X $btnX -Y 6 -Width $btnW -Height 28 -BgColor $script:bgAccent
            $btnGroup.Font = $script:fontBold
            $btnGroup.ForeColor = $script:fgWhite
            $btnGroup.Tag = $g

            $btnGroup.Add_Click({
                param($s, $e)
                $clickedGroup = $s.Tag
                $groupOrders = @()
                foreach ($row in $grid.Rows) {
                    # Skip gate checkpoints and gate-blocked rows (mirror the
                    # per-row Run / Select-All guards; the kernel enforces this
                    # too, but pre-filtering keeps the UI consistent and avoids
                    # spurious [GATE] Blocked warnings for dimmed rows).
                    if ($row.Tag.IsGate -or $row.Tag.Blocked -or $row.Tag.NotForHost) { continue }
                    if ("$($row.Tag.Group)" -eq "$clickedGroup") {
                        $groupOrders += [int]$row.Tag.Order
                    }
                }
                if ($groupOrders.Count -eq 0) {
                    [System.Windows.Forms.MessageBox]::Show(
                        "No modules in group '$clickedGroup'.",
                        "FlexProfile",
                        [System.Windows.Forms.MessageBoxButtons]::OK,
                        [System.Windows.Forms.MessageBoxIcon]::Information
                    ) | Out-Null
                    return
                }
                $result.Action = "RunGroup"
                $result.TargetGroup = $clickedGroup
                $result.SelectedOrders = $groupOrders
                $result.AutoPilot = $true
                $result.AutoPilotWaitSec = [int]$waitInput.Value
                $form.Close()
            })
            $groupsPanel.Controls.Add($btnGroup)
            $btnX += ($btnW + 5)
        }
    }

    # ----------------------------------------
    # Module grid
    # ----------------------------------------
    $grid = New-Object System.Windows.Forms.DataGridView
    $grid.Location = New-Object System.Drawing.Point(10, $gridY)
    $grid.Size = New-Object System.Drawing.Size(870, $gridH)
    Set-GridStyle -Grid $grid

    # Set-GridStyle sets $grid.ReadOnly = $true, which in WinForms overrides
    # per-column ReadOnly settings — making cells uneditable regardless of
    # column-level configuration. Reset the grid-level ReadOnly so the
    # checkbox column can be toggled, and lock down the other columns
    # individually so only the checkbox is editable.
    $grid.ReadOnly = $false

    $colChk = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn
    $colChk.Name = "Checked"
    $colChk.HeaderText = "*"
    $colChk.Width = 36
    $colChk.ReadOnly = $false
    $grid.Columns.Add($colChk) | Out-Null

    $colOrder = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colOrder.Name = "Order"
    $colOrder.HeaderText = "#"
    $colOrder.Width = 50
    $colOrder.DefaultCellStyle.Alignment = "MiddleRight"
    $colOrder.ReadOnly = $true
    $grid.Columns.Add($colOrder) | Out-Null

    # Group column (3.2.1+) — shows the Profile CSV's Group value per
    # row so operators can see at a glance which Groups bar button
    # affects this row. Empty for ungrouped rows. Lightly tinted via
    # CellFormatting (below) to visually distinguish grouped from
    # ungrouped rows without competing with Status / Verified badges.
    $colGroup = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colGroup.Name = "Group"
    $colGroup.HeaderText = "Group"
    $colGroup.Width = 90
    $colGroup.DefaultCellStyle.Alignment = "MiddleCenter"
    $colGroup.ReadOnly = $true
    $grid.Columns.Add($colGroup) | Out-Null

    $colMenu = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colMenu.Name = "MenuName"
    $colMenu.HeaderText = "Module"
    $colMenu.AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::Fill
    $colMenu.ReadOnly = $true
    $grid.Columns.Add($colMenu) | Out-Null

    $colStatus = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colStatus.Name = "Status"
    $colStatus.HeaderText = "Status"
    $colStatus.Width = 90
    $colStatus.DefaultCellStyle.Alignment = "MiddleCenter"
    $colStatus.ReadOnly = $true
    $grid.Columns.Add($colStatus) | Out-Null

    $colVerified = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $colVerified.Name = "Verified"
    $colVerified.HeaderText = "Verified"
    $colVerified.Width = 70
    $colVerified.DefaultCellStyle.Alignment = "MiddleCenter"
    $colVerified.ReadOnly = $true
    $grid.Columns.Add($colVerified) | Out-Null

    # Per-row Log button. Opens a modal viewer over the entry's captured
    # telemetry (Show-ModuleLogViewer) so the operator can see HOW a module
    # behaved/failed without chasing the conhost window or the raw
    # transcript. Non-destructive: unlike RunBtn it does NOT set
    # $result.Action or close the dashboard.
    $colLog = New-Object System.Windows.Forms.DataGridViewButtonColumn
    $colLog.Name = "LogBtn"
    $colLog.HeaderText = ""
    $colLog.Text = "Log"
    $colLog.UseColumnTextForButtonValue = $true
    $colLog.Width = 52
    $colLog.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $colLog.DefaultCellStyle.Alignment = "MiddleCenter"
    $grid.Columns.Add($colLog) | Out-Null

    # Per-row Run button. Same dispatch as the legacy footer
    # [Run This: M] button (RunSingle action) — added at right end of
    # each row so single-execution becomes a 1-click action without
    # the "select row -> click footer" two-step. The footer button
    # was removed in 3.1.8 in favor of this per-row UI.
    $colRun = New-Object System.Windows.Forms.DataGridViewButtonColumn
    $colRun.Name = "RunBtn"
    $colRun.HeaderText = ""
    $colRun.Text = "Run"
    $colRun.UseColumnTextForButtonValue = $true
    $colRun.Width = 56
    $colRun.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $colRun.DefaultCellStyle.Alignment = "MiddleCenter"
    $grid.Columns.Add($colRun) | Out-Null

    $form.Controls.Add($grid)

    # ----------------------------------------
    # Populate grid rows
    # ----------------------------------------
    foreach ($r in $rows) {
        $ord = [int]$r.Order
        $st  = $stateMap[$ord]
        $verifiedDisplay = if ($null -eq $st.Verified) { "-" }
                           elseif ($st.Verified)      { "PASS" }
                           else                       { "FAIL" }
        # Initial checkbox state is always unchecked (Flex philosophy:
        # default mode = pick from blank). The CSV's Enabled value is
        # captured into row.Tag.IsCheckedDefault so the AutoPilot toggle
        # can bulk-check Enabled=1 rows on demand without losing the
        # CSV-author's intent.
        $rowGroupValue = if ($r.PSObject.Properties.Name -contains '_Group') { "$($r._Group)".Trim() } else { "" }
        $rowIndex = $grid.Rows.Add(
            $false,
            $ord,
            $rowGroupValue,
            $r.MenuName,
            $st.Status,
            $verifiedDisplay
        )
        $row = $grid.Rows[$rowIndex]
        $rowGroup = if ($r.PSObject.Properties.Name -contains '_Group') { "$($r._Group)".Trim() } else { "" }
        $isGateRow = ($r.PSObject.Properties.Name -contains '_IsGate') -and [bool]$r._IsGate
        $isBlocked = ($null -ne $gateBarrier) -and ($ord -ge [int]$gateBarrier)
        $isNotForHost = ((Get-FabriqHostGroupVerdict -Module $r) -ne 'Applies')

        $row.Tag = @{
            Order            = $ord
            MenuName         = $r.MenuName
            RelativePath     = $r.RelativePath
            IsRestart        = [bool]$r._IsRestart
            IsReexplorer     = [bool]$r._IsReexplorer
            IsGate           = $isGateRow
            IsCheckedDefault = [bool]$r._IsCheckedDefault
            Group            = $rowGroup
            Message          = $st.Message
            Blocked          = $isBlocked
            NotForHost       = $isNotForHost
        }

        # Tooltip on Status cell shows the full Message
        if (-not [string]::IsNullOrWhiteSpace($st.Message)) {
            $row.Cells['Status'].ToolTipText = $st.Message
        }

        # Visual hint for special markers
        if ($r._IsRestart -or $r._IsReexplorer) {
            $row.DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(232, 224, 200)
        }
        # __GATE__ checkpoint row: distinct tint, not runnable.
        if ($isGateRow) {
            $row.DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(214, 224, 240)
            $row.Cells['Checked'].ReadOnly = $true
            $row.Cells['Status'].ToolTipText = "Gate checkpoint: blocks Orders at/after it while the prior window has Error/Partial."
        }
        # Blocked rows (at/after an unsatisfied gate): disable selection and
        # dim, so the operator cannot queue them until upstream is cleared.
        # Status/Verified badge colors still render via CellFormatting so the
        # failure that caused the block stays visible; the [Log] button also
        # stays active so the operator can inspect it.
        if ($isBlocked) {
            $row.Cells['Checked'].Value = $false
            $row.Cells['Checked'].ReadOnly = $true
            $row.Cells['MenuName'].Style.ForeColor = [System.Drawing.Color]::FromArgb(150, 150, 150)
            $row.Cells['Order'].Style.ForeColor    = [System.Drawing.Color]::FromArgb(150, 150, 150)
            $row.Cells['MenuName'].ToolTipText = "Blocked by unsatisfied gate at Order $gateBarrier; resolve upstream failure(s) and re-run."
        }
        # Rows for other hosts (HostGroup): dimmed and never selectable.
        if ($isNotForHost) {
            $row.Cells['Checked'].Value = $false
            $row.Cells['Checked'].ReadOnly = $true
            $row.DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(236, 236, 236)
            $row.DefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(150, 150, 150)
            $row.Cells['MenuName'].ToolTipText = "Not for this host (HostGroup: $($r._HostGroup))"
        }
    }

    # ----------------------------------------
    # Status / Verified cell badge styling (CellFormatting)
    # ----------------------------------------
    # 3.1.9: switched from text-color hints to background fill for
    # at-a-glance visibility. The full Status / Verified cell becomes
    # a colored badge with bold contrast text. SelectionBackColor /
    # SelectionForeColor are also set so the badge remains visible
    # when the row is highlighted by selection.
    $grid.Add_CellFormatting({
        param($s, $e)
        if ($e.RowIndex -lt 0) { return }
        $colName = $grid.Columns[$e.ColumnIndex].Name

        $bg = $null
        $fg = $null

        if ($colName -eq 'Status') {
            switch ($e.Value) {
                'Success'   { $bg = $script:bgAdd;                                 $fg = $script:fgWhite }
                'Partial'   { $bg = $script:stripeYellow;                          $fg = $script:fgText }
                'Error'     { $bg = $script:bgDelete;                              $fg = $script:fgWhite }
                'Skipped'   { $bg = [System.Drawing.Color]::FromArgb(130,130,130); $fg = $script:fgWhite }
                'Cancelled' { $bg = [System.Drawing.Color]::FromArgb(130,130,130); $fg = $script:fgWhite }
                'Pending'   { $bg = [System.Drawing.Color]::FromArgb(200,200,200); $fg = [System.Drawing.Color]::FromArgb(80,80,80) }
                'N/A'       { $bg = [System.Drawing.Color]::FromArgb(236,236,236); $fg = [System.Drawing.Color]::FromArgb(150,150,150) }
            }
        }
        elseif ($colName -eq 'Verified') {
            switch ($e.Value) {
                'PASS' { $bg = $script:bgAdd;    $fg = $script:fgWhite }
                'FAIL' { $bg = $script:bgDelete; $fg = $script:fgWhite }
            }
        }
        # Group column intentionally has no per-cell fill — text content
        # ("Group" header + group name in cell) is sufficient as a
        # visual marker without competing for attention with the
        # Status / Verified badge colors. Reverted from the cyan tint
        # introduced in 3.2.1 per operator feedback.

        if ($null -ne $bg) {
            $e.CellStyle.BackColor          = $bg
            $e.CellStyle.SelectionBackColor = $bg
            $e.CellStyle.ForeColor          = $fg
            $e.CellStyle.SelectionForeColor = $fg
            $e.CellStyle.Font               = $script:fontBold
        }
    })

    # ----------------------------------------
    # Right-click context menu: Mark as Pending
    # ----------------------------------------
    $ctxMenu = New-Object System.Windows.Forms.ContextMenuStrip
    $ctxReset = $ctxMenu.Items.Add("Mark as Pending (reset state)")
    $grid.ContextMenuStrip = $ctxMenu

    # A right-click does not move the selection by itself, so acting on
    # SelectedRows[0] used to reset whatever row was selected EARLIER —
    # not the row under the cursor (accidentally unblocking a gate).
    # Select the clicked row first, and refuse to open the menu anywhere
    # that is not a data row.
    $grid.Add_CellMouseDown({
        param($sender, $e)
        if ($e.Button -eq [System.Windows.Forms.MouseButtons]::Right -and $e.RowIndex -ge 0) {
            $grid.ClearSelection()
            $grid.Rows[$e.RowIndex].Selected = $true
        }
    })
    $ctxMenu.Add_Opening({
        param($sender, $e)
        $pt  = $grid.PointToClient([System.Windows.Forms.Control]::MousePosition)
        $hit = $grid.HitTest($pt.X, $pt.Y)
        if ($hit.RowIndex -lt 0) { $e.Cancel = $true }
        elseif ($grid.Rows[$hit.RowIndex].Tag.NotForHost) { $e.Cancel = $true }
    })

    $ctxReset.Add_Click({
        if ($grid.SelectedRows.Count -eq 0) { return }
        $row = $grid.SelectedRows[0]
        $tag = $row.Tag
        if ($tag.NotForHost) { return }
        $result.Action = "ResetState"
        $result.ResetTargetOrder = [int]$tag.Order
        $form.Close()
    })

    # ----------------------------------------
    # Footer panel
    # ----------------------------------------
    $footerPanel = New-StyledPanel -X 10 -Y $footerY -Width 870 -Height 80 -BgColor $script:bgTabPage
    $form.Controls.Add($footerPanel)

    # Bulk-select buttons + WaitSec input (left).
    # AutoPilot checkbox was removed in 3.1.5 — execution is always
    # AutoPilot-style (unattended), and finalization is always manual
    # via [Complete]. [Select All] checks Enabled=1 rows (CSV author's
    # default set); [Clear All] unchecks everything.
    $btnSelectAll = New-StyledButton -Text "Select All" -X 10 -Y 8 -Width 90 -Height 24
    $footerPanel.Controls.Add($btnSelectAll)

    $btnClearAll = New-StyledButton -Text "Clear All" -X 105 -Y 8 -Width 90 -Height 24
    $footerPanel.Controls.Add($btnClearAll)

    $waitLbl = New-StyledLabel -Text "WaitSec:" -X 205 -Y 10 -Width 55 -Height 22
    $footerPanel.Controls.Add($waitLbl)

    $waitInput = New-Object System.Windows.Forms.NumericUpDown
    $waitInput.Location = New-Object System.Drawing.Point(260, 8)
    $waitInput.Size = New-Object System.Drawing.Size(55, 24)
    $waitInput.Minimum = 0
    $waitInput.Maximum = 60
    $waitInput.Value = 3
    $waitInput.BackColor = $script:bgInput
    $footerPanel.Controls.Add($waitInput)

    # Buttons (right side, two rows). 3.1.8: [Run This: M] removed in
    # favor of per-row [Run] buttons in the grid. [Run Selected] is
    # widened to fill the row 1 space and visually match the [Complete]
    # button in row 2.
    # Row 1: Run Selected (wide) / Restart Now
    $btnRunSelected = New-StyledButton -Text "Run Selected (0)" -X 320 -Y 6 -Width 340 -Height 30 -BgColor $script:bgAccent
    $btnRunSelected.Font = $script:fontBold
    $footerPanel.Controls.Add($btnRunSelected)

    $btnRestartNow = New-StyledButton -Text "Restart Now" -X 670 -Y 6 -Width 130 -Height 30
    $footerPanel.Controls.Add($btnRestartNow)

    # Row 2: Complete / Back
    $btnComplete = New-StyledButton -Text "Complete" -X 320 -Y 42 -Width 340 -Height 30 -BgColor $script:bgAdd
    $btnComplete.Font = $script:fontBold
    $btnComplete.ForeColor = $script:fgWhite
    $footerPanel.Controls.Add($btnComplete)

    $btnBack = New-StyledButton -Text "Back" -X 670 -Y 42 -Width 130 -Height 30
    $footerPanel.Controls.Add($btnBack)

    # ----------------------------------------
    # Counter helpers (closed over $grid / $btnRunSelected / $btnComplete)
    # ----------------------------------------
    $updateCounters = {
        $checkedCount = 0
        $issueCount = 0
        # "hasExecuted" tracks whether at least one row has a non-Pending
        # status — i.e., something actually ran in this session. The
        # initial dashboard state (all rows Pending, none checked) would
        # otherwise produce $issueCount=0 and a misleading green
        # "Complete" button, allowing the operator to finalize an empty
        # checklist with no execution behind it. Rows for other hosts (N/A)
        # are not an execution either.
        $hasExecuted = $false
        foreach ($row in $grid.Rows) {
            $isChecked = [bool]$row.Cells['Checked'].Value
            if ($isChecked) { $checkedCount++ }
            $st = "$($row.Cells['Status'].Value)"
            if ($st -notin @('Pending', 'N/A')) { $hasExecuted = $true }
            # Errors and Partials are facts about an actual execution
            # outcome — count regardless of check state (operator cannot
            # mask a real failure by simply unchecking the row).
            # Pending is intent-based: count only when the row is checked
            # (operator has declared "I plan to run this but haven't yet").
            # Success / Skipped / Cancelled are not flagged.
            if ($st -eq 'Error' -or $st -eq 'Partial') {
                $issueCount++
            }
            elseif ($st -eq 'Pending' -and $isChecked) {
                $issueCount++
            }
        }
        $btnRunSelected.Text = "Run Selected ($checkedCount)"

        # Warning state: explicit issues OR nothing has been executed.
        # Two separate labels so the operator can distinguish "rows
        # have problems" from "you haven't run anything yet".
        if ($issueCount -gt 0) {
            $btnComplete.Text = "Complete with $issueCount issue$(if ($issueCount -eq 1) { '' } else { 's' })"
            $btnComplete.BackColor = $script:stripeYellow
            $btnComplete.ForeColor = $script:fgText
        }
        elseif (-not $hasExecuted -and $grid.Rows.Count -gt 0) {
            $btnComplete.Text = "Complete (nothing executed)"
            $btnComplete.BackColor = $script:stripeYellow
            $btnComplete.ForeColor = $script:fgText
        }
        else {
            $btnComplete.Text = "Complete"
            $btnComplete.BackColor = $script:bgAdd
            $btnComplete.ForeColor = $script:fgWhite
        }
    }

    # ----------------------------------------
    # Events
    # ----------------------------------------
    # Commit checkbox edit immediately so CellValueChanged fires on click
    $grid.Add_CurrentCellDirtyStateChanged({
        if ($grid.IsCurrentCellDirty) {
            $grid.CommitEdit([System.Windows.Forms.DataGridViewDataErrorContexts]::Commit)
        }
    })

    # Per-row [Run] button click → dispatch RunSingle for that row.
    # Same action as the legacy footer [Run This: M] (replaced in 3.1.8).
    # Filter strictly on column name to avoid interfering with the
    # checkbox column's own click-and-toggle behavior.
    $grid.Add_CellContentClick({
        param($s, $e)
        if ($e.RowIndex -lt 0) { return }
        $colName = $grid.Columns[$e.ColumnIndex].Name
        $tag = $grid.Rows[$e.RowIndex].Tag
        if ($null -eq $tag) { return }

        # [Log] is non-destructive: open the viewer modally and return to
        # the dashboard. Must NOT touch $result / close the form.
        if ($colName -eq 'LogBtn') {
            Show-ModuleLogViewer -Order ([int]$tag.Order) -ModuleName "$($tag.MenuName)" -ProfileName $ProfileName
            return
        }

        if ($colName -ne 'RunBtn') { return }
        # Gate checkpoints are not executable; blocked rows are barred until
        # the upstream failure is cleared. The kernel enforces both too, so
        # this is the operator-facing guard.
        if ($tag.IsGate -or $tag.NotForHost) { return }
        if ($tag.Blocked) {
            [System.Windows.Forms.MessageBox]::Show(
                "This module is blocked by an unsatisfied gate.`n`nResolve the Error / Partial module(s) above the gate and re-run them first.",
                "FlexProfile - Gate",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
            return
        }
        $result.Action = "RunSingle"
        $result.TargetOrder = [int]$tag.Order
        $form.Close()
    })

    $grid.Add_CellValueChanged({
        param($s, $e)
        # During AutoPilot bulk update, suppress per-row counter recompute
        # to avoid N redundant updateCounters firings. The bulk handler
        # calls updateCounters once at its end.
        if ($flexState.BulkUpdating) { return }
        if ($e.RowIndex -ge 0 -and $grid.Columns[$e.ColumnIndex].Name -eq 'Checked') {
            & $updateCounters
        }
    })

    # [Select All] bulk-checks Enabled=1 rows (CSV author's default
    # set). Operators can then individually uncheck rows they want to
    # exclude. Enabled=0 rows stay unchecked unless the operator
    # explicitly checks them.
    $btnSelectAll.Add_Click({
        $flexState.BulkUpdating = $true
        try {
            foreach ($row in $grid.Rows) {
                # Gate checkpoints, gate-blocked rows and rows for other
                # hosts are never bulk-selected.
                if ($row.Tag.IsGate -or $row.Tag.Blocked -or $row.Tag.NotForHost) {
                    $row.Cells['Checked'].Value = $false
                    continue
                }
                $row.Cells['Checked'].Value = [bool]$row.Tag.IsCheckedDefault
            }
        }
        finally {
            $flexState.BulkUpdating = $false
        }
        & $updateCounters
    })

    # [Clear All] unchecks every row.
    $btnClearAll.Add_Click({
        $flexState.BulkUpdating = $true
        try {
            foreach ($row in $grid.Rows) {
                $row.Cells['Checked'].Value = $false
            }
        }
        finally {
            $flexState.BulkUpdating = $false
        }
        & $updateCounters
    })

    $btnRunSelected.Add_Click({
        $checkedOrders = @()
        foreach ($row in $grid.Rows) {
            if ([bool]$row.Cells['Checked'].Value) {
                $checkedOrders += [int]$row.Tag.Order
            }
        }
        if ($checkedOrders.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show(
                "No modules are checked.",
                "FlexProfile",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Information
            ) | Out-Null
            return
        }
        $result.Action = "RunBatch"
        $result.SelectedOrders = $checkedOrders
        # Execution mode is unconditionally AutoPilot since 3.1.5 —
        # the AutoPilot checkbox was removed and unattended batch
        # behavior is the default. Finalize is always manual via
        # the [Complete] button (handled in main.ps1).
        $result.AutoPilot = $true
        $result.AutoPilotWaitSec = [int]$waitInput.Value
        $form.Close()
    })

    $btnComplete.Add_Click({
        # Build SelectedOrders snapshot for issue accounting / artifact scope
        $checkedOrders = @()
        foreach ($row in $grid.Rows) {
            if ([bool]$row.Cells['Checked'].Value) {
                $checkedOrders += [int]$row.Tag.Order
            }
        }

        # Soft warning composition:
        #   (a) "nothing executed" — all rows still Pending in current
        #       session (initial state pressing Complete would generate
        #       an empty checklist, almost certainly a mistake).
        #   (b) "rows have unresolved status" — Error / Partial always,
        #       Pending only when checked (operator's declared intent).
        # Both conditions can fire simultaneously; the dialog combines them.
        $hasExecuted = $false
        $issueRows = @()
        foreach ($row in $grid.Rows) {
            $isChecked = [bool]$row.Cells['Checked'].Value
            $st = "$($row.Cells['Status'].Value)"
            if ($st -notin @('Pending', 'N/A')) { $hasExecuted = $true }
            $isIssue = $false
            if ($st -eq 'Error' -or $st -eq 'Partial') {
                $isIssue = $true
            }
            elseif ($st -eq 'Pending' -and $isChecked) {
                $isIssue = $true
            }
            if ($isIssue) {
                $issueRows += "  Order $($row.Tag.Order): $($row.Tag.MenuName) [$st]"
            }
        }

        $warnSections = @()
        if (-not $hasExecuted -and $grid.Rows.Count -gt 0) {
            $warnSections += "No modules have been executed in this session yet."
        }
        if ($issueRows.Count -gt 0) {
            $warnSections += "The following rows have unresolved status:`n" + ($issueRows -join "`n")
        }

        if ($warnSections.Count -gt 0) {
            $msg = ($warnSections -join "`n`n") + "`n`nMark this profile complete and export evidence?"
            $dlg = [System.Windows.Forms.MessageBox]::Show(
                $msg,
                "FlexProfile - Complete with issues",
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            )
            if ($dlg -ne [System.Windows.Forms.DialogResult]::Yes) { return }
        }

        $result.Action = "Complete"
        $result.SelectedOrders = $checkedOrders
        $form.Close()
    })

    $btnRestartNow.Add_Click({
        $dlg = [System.Windows.Forms.MessageBox]::Show(
            "Restart the computer now?`n`nFlexProfile state (checkboxes / module status) will be saved and the dashboard will be restored after reboot.",
            "FlexProfile - Restart Now",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Question
        )
        if ($dlg -ne [System.Windows.Forms.DialogResult]::Yes) { return }

        # Carry forward the current checkbox subset so post-reboot dashboard
        # opens with the same selection (orchestrated by main.ps1 in P6).
        $checkedOrders = @()
        foreach ($row in $grid.Rows) {
            if ([bool]$row.Cells['Checked'].Value) {
                $checkedOrders += [int]$row.Tag.Order
            }
        }
        $result.Action = "RestartNow"
        $result.SelectedOrders = $checkedOrders
        $form.Close()
    })

    $btnBack.Add_Click({
        $result.Action = "Close"
        $form.Close()
    })

    # Form close (Back button or X button). Warn the operator if a
    # batch ran but [Complete] has not been pressed yet — leaving in
    # this state means no HTML checklist is generated and no evidence
    # is uploaded to log_destinations. Active execution actions
    # (RunBatch / RunSingle / Complete / RestartNow / ResetState) set
    # $result.Action before calling form.Close, so they bypass the
    # warning. The warning fires only on the Close path.
    $form.Add_FormClosing({
        param($s, $e)
        $isCloseIntent = [string]::IsNullOrEmpty($result.Action) -or $result.Action -eq 'Close'
        if ($isCloseIntent -and $PendingFinalize) {
            $msg = "Batch results are pending finalize.`n`nPress [Complete] to generate the HTML checklist and upload evidence to log destinations.`n`nLeave the FlexProfile dashboard without finalizing anyway?"
            $dlg = [System.Windows.Forms.MessageBox]::Show(
                $msg,
                "FlexProfile - Pending Finalize",
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            )
            if ($dlg -ne [System.Windows.Forms.DialogResult]::Yes) {
                $e.Cancel = $true
                return
            }
        }
        if ([string]::IsNullOrEmpty($result.Action)) {
            $result.Action = "Close"
        }
    })

    # Initial counter sync
    & $updateCounters

    # Show dialog
    $form.Add_Shown({ $form.Activate() })
    [void]$form.ShowDialog()
    $form.Dispose()

    return $result
}
