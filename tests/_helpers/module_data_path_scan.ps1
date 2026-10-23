# ========================================
# Static scanner: module data paths that bypass the profile data overlay
# ========================================
# Used by tests/modules/ModuleDataPaths.Static.tests.ps1.
#
# A value derived from $PSScriptRoot is followed through assignments,
# foreach loops, Join-Path / Split-Path and string building until it reaches
# a command. That use is fine when the command is
#   - a resolver: Resolve-ModuleDataPath / Get-ModuleDataFiles, or
#     Import-ModuleCsv (which resolves internally), or
#   - a display / result call (Show-*, Write-Host, New-ModuleResult ...).
# Any other consumer (Test-Path, Get-ChildItem, New-Item, Copy-Item,
# Start-Process, a .NET file API, a local helper, return ...) is reported,
# unless the path names a framework file (*.ps1, lib\, tools\, module.csv,
# VERSION ...) or leaves the module tree (..\..\..\ = fabriq root: evidence,
# logs, apps, kernel).
#
# Flow is approximated by text order: a variable use sees the last
# assignment to that name written before it (branches are not modelled).
# Values passed into a local helper are reported at the call site, because
# the helper body is not followed - such sites go to the test's allowlist
# with the helper name, and the test checks that helper resolves the path.
# ========================================

$script:MdpSanitizers  = @('resolve-moduledatapath', 'get-moduledatafiles', 'import-modulecsv')
$script:MdpPropagators = @('join-path', 'split-path', 'resolve-path', 'convert-path')
$script:MdpDisplay     = @('show-info', 'show-success', 'show-warning', 'show-error', 'show-skip',
                           'write-host', 'write-verbose', 'write-warning', 'out-log', 'write-log',
                           'new-moduleresult', 'new-batchresult')
$script:MdpPipeSafe    = @('out-null', 'foreach-object', 'where-object', 'sort-object', 'select-object')
$script:MdpPathMethods = @('combine', 'getfullpath', 'getdirectoryname',
                           'replace', 'trim', 'trimend', 'trimstart', 'tolower', 'toupper')
$script:MdpNameMethods = @('getfilename', 'getfilenamewithoutextension', 'getextension', 'ispathrooted')
# Framework files and paths that leave the module tree (three levels up).
$script:MdpNotDataLiteral = '(?i)(\.ps1|\.psm1|\.psd1|\.exe|\.dll)$|^[\\/]?(lib|tools)([\\/]|$)|^(module\.csv|VERSION|REQUIRES_KERNEL|Guide\.txt)$|^(\.\.[\\/]){2}\.\.([\\/]|$)'

function Get-MdpVarName {
    param([System.Management.Automation.Language.VariableExpressionAst]$Variable)
    return ($Variable.VariablePath.UserPath -replace '^(script|local|global|private|using):', '').ToLowerInvariant()
}

function Get-MdpLiterals {
    param($Node)
    $out = @()
    foreach ($s in $Node.FindAll({ param($n)
        $n -is [System.Management.Automation.Language.StringConstantExpressionAst] -or
        $n -is [System.Management.Automation.Language.ExpandableStringExpressionAst] }, $true)) {
        $out += $s.Value
    }
    return $out
}

function Get-MdpCommandVerdict {
    # Classifies the command a path value is handed to.
    param([System.Management.Automation.Language.CommandAst]$Command)
    $name  = $Command.GetCommandName()
    $lname = if ($name) { $name.ToLowerInvariant() } else { '' }
    if ($script:MdpSanitizers -contains $lname -or $script:MdpDisplay -contains $lname) { return 'blocked' }
    if ($script:MdpPropagators -contains $lname) { return 'propagate' }
    return 'sink'
}

function Get-MdpFlow {
    # Walks up from one occurrence of a path value. Returns a hashtable:
    #   Kind = 'blocked'                       - resolved, displayed or not a path any more
    #   Kind = 'site'; Site = <node>           - assigned to a variable / foreach loop variable
    #   Kind = 'sink'; Sink; Node; Arg         - consumed without going through a resolver
    param($Occurrence)
    $node = $Occurrence
    while ($null -ne $node.Parent) {
        $child = $node
        $node  = $node.Parent

        if ($node -is [System.Management.Automation.Language.CommandAst]) {
            if ($node.InvocationOperator -ne 'Unknown' -and $node.CommandElements[0] -eq $child) {
                return @{ Kind = 'sink'; Sink = "invoke($($node.InvocationOperator))"; Node = $node; Arg = $child }
            }
            $verdict = Get-MdpCommandVerdict -Command $node
            if ($verdict -eq 'blocked') { return @{ Kind = 'blocked' } }
            if ($verdict -eq 'propagate') { continue }
            $name = $node.GetCommandName()
            return @{ Kind = 'sink'; Sink = $(if ($name) { $name } else { '<dynamic>' }); Node = $node; Arg = $child }
        }
        if ($node -is [System.Management.Automation.Language.InvokeMemberExpressionAst]) {
            $member = "$($node.Member)".ToLowerInvariant()
            if ($script:MdpPathMethods -contains $member) { continue }
            if ($node.Arguments -contains $child -and -not ($script:MdpNameMethods -contains $member)) {
                return @{ Kind = 'sink'; Sink = "$($node.Expression.Extent.Text)::$($node.Member)"; Node = $node; Arg = $child }
            }
            return @{ Kind = 'blocked' }
        }
        if ($node -is [System.Management.Automation.Language.BinaryExpressionAst]) {
            if ($node.Operator -eq 'Plus' -or $node.Operator -eq 'Format') { continue }
            return @{ Kind = 'blocked' }
        }
        if ($node -is [System.Management.Automation.Language.PipelineAst]) {
            $idx = [array]::IndexOf($node.PipelineElements, $child)
            if ($idx -ge 0 -and $idx -lt $node.PipelineElements.Count - 1) {
                $next = $node.PipelineElements[$idx + 1]
                if (-not ($next -is [System.Management.Automation.Language.CommandAst])) { return @{ Kind = 'blocked' } }
                $lname = "$($next.GetCommandName())".ToLowerInvariant()
                if ($script:MdpPipeSafe -contains $lname -or (Get-MdpCommandVerdict -Command $next) -ne 'sink') { return @{ Kind = 'blocked' } }
                return @{ Kind = 'sink'; Sink = $next.GetCommandName(); Node = $next; Arg = $child }
            }
            continue
        }
        if ($node -is [System.Management.Automation.Language.AssignmentStatementAst]) {
            if ($node.Right -eq $child) { return @{ Kind = 'site'; Site = $node } }
            return @{ Kind = 'blocked' }
        }
        if ($node -is [System.Management.Automation.Language.ForEachStatementAst]) {
            if ($node.Condition -eq $child) { return @{ Kind = 'site'; Site = $node } }
            return @{ Kind = 'blocked' }
        }
        if ($node -is [System.Management.Automation.Language.ReturnStatementAst]) {
            return @{ Kind = 'sink'; Sink = 'return'; Node = $node; Arg = $child }
        }
        if ($node -is [System.Management.Automation.Language.IfStatementAst] -or
            $node -is [System.Management.Automation.Language.WhileStatementAst] -or
            $node -is [System.Management.Automation.Language.SwitchStatementAst]) {
            return @{ Kind = 'blocked' }
        }
        if ($node -is [System.Management.Automation.Language.StatementBlockAst] -or
            $node -is [System.Management.Automation.Language.NamedBlockAst]) {
            # Bare expression statement = implicit output. Inside a function it is
            # the return value; at script level it goes nowhere that matters here.
            $fn = $node
            while ($null -ne $fn -and -not ($fn -is [System.Management.Automation.Language.FunctionDefinitionAst])) { $fn = $fn.Parent }
            if ($null -ne $fn) { return @{ Kind = 'sink'; Sink = 'output'; Node = $child; Arg = $child } }
            return @{ Kind = 'blocked' }
        }
    }
    return @{ Kind = 'blocked' }
}

function Find-UnresolvedModuleDataPath {
    # Returns one object per unresolved use: Line, Sink, Text (first line of the
    # consuming statement). -Source scans a code string instead of a file.
    param(
        [string]$Path,
        [string]$Source
    )
    $tokens = $null
    $errors = $null
    if ($PSBoundParameters.ContainsKey('Source')) {
        $ast = [System.Management.Automation.Language.Parser]::ParseInput($Source, [ref]$tokens, [ref]$errors)
    }
    else {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$tokens, [ref]$errors)
    }
    if ($errors -and $errors.Count -gt 0) { throw "Parse error in ${Path}: $($errors[0].Message)" }

    $vars = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.VariableExpressionAst] }, $true))

    # Assignment sites per variable name, in text order.
    $sites = @{}
    foreach ($n in $ast.FindAll({ param($n)
        $n -is [System.Management.Automation.Language.AssignmentStatementAst] -or
        $n -is [System.Management.Automation.Language.ForEachStatementAst] }, $true)) {
        $target = if ($n -is [System.Management.Automation.Language.ForEachStatementAst]) { $n.Variable } else { $n.Left }
        while ($target -is [System.Management.Automation.Language.AttributedExpressionAst]) { $target = $target.Child }
        if (-not ($target -is [System.Management.Automation.Language.VariableExpressionAst])) { continue }
        $name = Get-MdpVarName -Variable $target
        if (-not $sites.ContainsKey($name)) { $sites[$name] = @() }
        $sites[$name] += $n
    }
    $tainted = @{}   # site node -> literals seen on the way (for the framework / out-of-tree test)

    $getSourceLiterals = {
        param($Variable)
        $name = Get-MdpVarName -Variable $Variable
        if ($name -eq 'psscriptroot') { return ,@() }
        if (-not $sites.ContainsKey($name)) { return $null }
        $site = $null
        foreach ($s in $sites[$name]) {
            $end = if ($s -is [System.Management.Automation.Language.ForEachStatementAst]) { $s.Condition.Extent.EndOffset } else { $s.Extent.EndOffset }
            if ($end -le $Variable.Extent.StartOffset) { $site = $s }
        }
        if ($null -ne $site -and $tainted.ContainsKey($site)) { return ,@($tainted[$site]) }
        return $null
    }

    # Fixed point: mark every assignment site that receives an unresolved path.
    do {
        $changed = $false
        foreach ($v in $vars) {
            $lits = & $getSourceLiterals $v
            if ($null -eq $lits) { continue }
            $flow = Get-MdpFlow -Occurrence $v
            if ($flow.Kind -ne 'site' -or $tainted.ContainsKey($flow.Site)) { continue }
            $rhs = if ($flow.Site -is [System.Management.Automation.Language.ForEachStatementAst]) { $flow.Site.Condition } else { $flow.Site.Right }
            $tainted[$flow.Site] = @($lits) + @(Get-MdpLiterals -Node $rhs)
            $changed = $true
        }
    } while ($changed)

    $seen = @{}
    $out = @()
    foreach ($v in $vars) {
        $lits = & $getSourceLiterals $v
        if ($null -eq $lits) { continue }
        $flow = Get-MdpFlow -Occurrence $v
        if ($flow.Kind -ne 'sink') { continue }
        $all = @($lits) + @(Get-MdpLiterals -Node $flow.Arg)
        if (@($all | Where-Object { $_ -match $script:MdpNotDataLiteral }).Count -gt 0) { continue }
        $text = ($flow.Node.Extent.Text -split "`r?`n")[0].Trim()
        $key  = "$($flow.Node.Extent.StartLineNumber)|$($flow.Sink)|$text"
        if ($seen.ContainsKey($key)) { continue }
        $seen[$key] = $true
        $out += [PSCustomObject]@{ Line = $flow.Node.Extent.StartLineNumber; Sink = $flow.Sink; Text = $text }
    }
    return $out
}
