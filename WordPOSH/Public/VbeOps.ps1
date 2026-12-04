# Public/VbeOps.ps1 — VBA project: read, write, add, remove modules; search code; run macros

function Get-WordVbaCode {
    <#
    .SYNOPSIS
        Read VBA code from a specific module in the active Word document.
    .PARAMETER DocumentPath
        Path to a macro-enabled document (.docm/.doc/.dotm). Falls back to current session document.
    .PARAMETER ModuleName
        Name of the VBA module to read.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordVbaCode -ModuleName 'Module1' -AsJson
    .EXAMPLE
        Get-WordVbaCode -DocumentPath 'C:\docs\Report.docm' -ModuleName 'Utils' -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$ModuleName,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordVbaCode'
    $ext = [System.IO.Path]::GetExtension($DocumentPath).ToLower()
    if ($ext -notin '.docm', '.doc', '.dotm', '.dot') {
        $er = [System.Management.Automation.ErrorRecord]::new(
            [System.InvalidOperationException]::new("VBE operations require a macro-enabled file (.docm). Current file: $ext"),
            'VBE_NotMacroEnabled', [System.Management.Automation.ErrorCategory]::InvalidOperation, $DocumentPath)
        $PSCmdlet.ThrowTerminatingError($er)
    }

    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    try {
        $vbProj = $doc.VBProject
    }
    catch {
        $er = [System.Management.Automation.ErrorRecord]::new(
            [System.InvalidOperationException]::new("VBA project access denied. Enable 'Trust access to the VBA project object model' in Word Trust Center settings."),
            'VBE_AccessDenied', [System.Management.Automation.ErrorCategory]::PermissionDenied, $DocumentPath)
        $PSCmdlet.ThrowTerminatingError($er)
    }

    $mod = $vbProj.VBComponents.Item($ModuleName).CodeModule
    $lineCount = $mod.CountOfLines
    $code = if ($lineCount -gt 0) { $mod.Lines(1, $lineCount) } else { '' }

    $result = [ordered]@{
        status     = 'ok'
        moduleName = $ModuleName
        lineCount  = $lineCount
        code       = $code
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordVbaCode {
    <#
    .SYNOPSIS
        Replace VBA code in a specific module in the active Word document.
    .PARAMETER DocumentPath
        Path to a macro-enabled document (.docm/.doc/.dotm). Falls back to current session document.
    .PARAMETER ModuleName
        Name of the VBA module to write to.
    .PARAMETER Code
        The full VBA code to set in the module.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordVbaCode -ModuleName 'Module1' -Code 'Sub Hello()\n    MsgBox "Hi"\nEnd Sub'
    .EXAMPLE
        Set-WordVbaCode -DocumentPath 'C:\docs\Report.docm' -ModuleName 'Utils' -Code $vbaSource -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$ModuleName,
        [Parameter(Mandatory)][string]$Code,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordVbaCode'
    $ext = [System.IO.Path]::GetExtension($DocumentPath).ToLower()
    if ($ext -notin '.docm', '.doc', '.dotm', '.dot') {
        $er = [System.Management.Automation.ErrorRecord]::new(
            [System.InvalidOperationException]::new("VBE operations require a macro-enabled file (.docm). Current file: $ext"),
            'VBE_NotMacroEnabled', [System.Management.Automation.ErrorCategory]::InvalidOperation, $DocumentPath)
        $PSCmdlet.ThrowTerminatingError($er)
    }

    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    try {
        $vbProj = $doc.VBProject
    }
    catch {
        $er = [System.Management.Automation.ErrorRecord]::new(
            [System.InvalidOperationException]::new("VBA project access denied. Enable 'Trust access to the VBA project object model' in Word Trust Center settings."),
            'VBE_AccessDenied', [System.Management.Automation.ErrorCategory]::PermissionDenied, $DocumentPath)
        $PSCmdlet.ThrowTerminatingError($er)
    }

    if ($PSCmdlet.ShouldProcess("Module '$ModuleName'", 'Replace VBA code')) {
        $mod = $vbProj.VBComponents.Item($ModuleName).CodeModule
        if ($mod.CountOfLines -gt 0) {
            $mod.DeleteLines(1, $mod.CountOfLines)
        }
        $mod.AddFromString($Code)

        $result = [ordered]@{
            status     = 'ok'
            moduleName = $ModuleName
            lineCount  = $mod.CountOfLines
        }
        Format-WordOutput -Data $result -AsJson:$AsJson
    }
}

function Add-WordVbaModule {
    <#
    .SYNOPSIS
        Add a new VBA module to the active Word document.
    .PARAMETER DocumentPath
        Path to a macro-enabled document (.docm/.doc/.dotm). Falls back to current session document.
    .PARAMETER ModuleName
        Name for the new VBA module.
    .PARAMETER ModuleType
        Type of module to create: 'standard' or 'class'. Defaults to 'standard'.
    .PARAMETER Code
        Optional VBA code to add to the new module.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-WordVbaModule -ModuleName 'UtilityHelpers' -AsJson
    .EXAMPLE
        Add-WordVbaModule -ModuleName 'clsWidget' -ModuleType 'class' -Code $vbaSource -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$ModuleName,
        [ValidateSet('standard', 'class')]
        [string]$ModuleType = 'standard',
        [string]$Code,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Add-WordVbaModule'
    $ext = [System.IO.Path]::GetExtension($DocumentPath).ToLower()
    if ($ext -notin '.docm', '.doc', '.dotm', '.dot') {
        $er = [System.Management.Automation.ErrorRecord]::new(
            [System.InvalidOperationException]::new("VBE operations require a macro-enabled file (.docm). Current file: $ext"),
            'VBE_NotMacroEnabled', [System.Management.Automation.ErrorCategory]::InvalidOperation, $DocumentPath)
        $PSCmdlet.ThrowTerminatingError($er)
    }

    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    try {
        $vbProj = $doc.VBProject
    }
    catch {
        $er = [System.Management.Automation.ErrorRecord]::new(
            [System.InvalidOperationException]::new("VBA project access denied. Enable 'Trust access to the VBA project object model' in Word Trust Center settings."),
            'VBE_AccessDenied', [System.Management.Automation.ErrorCategory]::PermissionDenied, $DocumentPath)
        $PSCmdlet.ThrowTerminatingError($er)
    }

    # vbext_ct_StdModule = 1, vbext_ct_ClassModule = 2
    $typeValue = if ($ModuleType -eq 'class') { 2 } else { 1 }

    if ($PSCmdlet.ShouldProcess("Module '$ModuleName' ($ModuleType)", 'Add VBA module')) {
        $comp = $vbProj.VBComponents.Add($typeValue)
        $comp.Name = $ModuleName

        if (-not [string]::IsNullOrWhiteSpace($Code)) {
            $comp.CodeModule.AddFromString($Code)
        }

        $result = [ordered]@{
            status     = 'ok'
            moduleName = $ModuleName
            moduleType = $ModuleType
            lineCount  = $comp.CodeModule.CountOfLines
        }
        Format-WordOutput -Data $result -AsJson:$AsJson
    }
}

function Remove-WordVbaModule {
    <#
    .SYNOPSIS
        Remove a VBA module from the active Word document.
    .PARAMETER DocumentPath
        Path to a macro-enabled document (.docm/.doc/.dotm). Falls back to current session document.
    .PARAMETER ModuleName
        Name of the VBA module to remove.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Remove-WordVbaModule -ModuleName 'Module1' -AsJson
    .EXAMPLE
        Remove-WordVbaModule -DocumentPath 'C:\docs\Report.docm' -ModuleName 'OldUtils' -Confirm:$false
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$ModuleName,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Remove-WordVbaModule'
    $ext = [System.IO.Path]::GetExtension($DocumentPath).ToLower()
    if ($ext -notin '.docm', '.doc', '.dotm', '.dot') {
        $er = [System.Management.Automation.ErrorRecord]::new(
            [System.InvalidOperationException]::new("VBE operations require a macro-enabled file (.docm). Current file: $ext"),
            'VBE_NotMacroEnabled', [System.Management.Automation.ErrorCategory]::InvalidOperation, $DocumentPath)
        $PSCmdlet.ThrowTerminatingError($er)
    }

    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    try {
        $vbProj = $doc.VBProject
    }
    catch {
        $er = [System.Management.Automation.ErrorRecord]::new(
            [System.InvalidOperationException]::new("VBA project access denied. Enable 'Trust access to the VBA project object model' in Word Trust Center settings."),
            'VBE_AccessDenied', [System.Management.Automation.ErrorCategory]::PermissionDenied, $DocumentPath)
        $PSCmdlet.ThrowTerminatingError($er)
    }

    if ($PSCmdlet.ShouldProcess("Module '$ModuleName'", 'Remove VBA module')) {
        $comp = $vbProj.VBComponents.Item($ModuleName)
        $vbProj.VBComponents.Remove($comp)

        $result = [ordered]@{
            status     = 'ok'
            moduleName = $ModuleName
        }
        Format-WordOutput -Data $result -AsJson:$AsJson
    }
}

function Get-WordVbaModuleList {
    <#
    .SYNOPSIS
        List all VBA modules in the active Word document.
    .PARAMETER DocumentPath
        Path to a macro-enabled document (.docm/.doc/.dotm). Falls back to current session document.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordVbaModuleList -AsJson
    .EXAMPLE
        Get-WordVbaModuleList -DocumentPath 'C:\docs\Report.docm' -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordVbaModuleList'
    $ext = [System.IO.Path]::GetExtension($DocumentPath).ToLower()
    if ($ext -notin '.docm', '.doc', '.dotm', '.dot') {
        $er = [System.Management.Automation.ErrorRecord]::new(
            [System.InvalidOperationException]::new("VBE operations require a macro-enabled file (.docm). Current file: $ext"),
            'VBE_NotMacroEnabled', [System.Management.Automation.ErrorCategory]::InvalidOperation, $DocumentPath)
        $PSCmdlet.ThrowTerminatingError($er)
    }

    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    try {
        $vbProj = $doc.VBProject
    }
    catch {
        $er = [System.Management.Automation.ErrorRecord]::new(
            [System.InvalidOperationException]::new("VBA project access denied. Enable 'Trust access to the VBA project object model' in Word Trust Center settings."),
            'VBE_AccessDenied', [System.Management.Automation.ErrorCategory]::PermissionDenied, $DocumentPath)
        $PSCmdlet.ThrowTerminatingError($er)
    }

    $typeMap = @{ 1 = 'standard'; 2 = 'class'; 3 = 'form'; 100 = 'document' }
    $modules = [System.Collections.Generic.List[object]]::new()

    foreach ($comp in $vbProj.VBComponents) {
        $typeNum = [int]$comp.Type
        $typeName = if ($typeMap.ContainsKey($typeNum)) { $typeMap[$typeNum] } else { "unknown($typeNum)" }
        $modules.Add([ordered]@{
            name      = $comp.Name
            type      = $typeName
            lineCount = $comp.CodeModule.CountOfLines
        })
    }

    $result = [ordered]@{
        status  = 'ok'
        modules = @($modules)
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Find-WordVbaCode {
    <#
    .SYNOPSIS
        Search for text across all VBA modules in the active Word document.
    .PARAMETER DocumentPath
        Path to a macro-enabled document (.docm/.doc/.dotm). Falls back to current session document.
    .PARAMETER SearchText
        The text string to search for in VBA code.
    .PARAMETER MatchCase
        Perform a case-sensitive search.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Find-WordVbaCode -SearchText 'MsgBox' -AsJson
    .EXAMPLE
        Find-WordVbaCode -SearchText 'Option Explicit' -MatchCase -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$SearchText,
        [switch]$MatchCase,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Find-WordVbaCode'
    $ext = [System.IO.Path]::GetExtension($DocumentPath).ToLower()
    if ($ext -notin '.docm', '.doc', '.dotm', '.dot') {
        $er = [System.Management.Automation.ErrorRecord]::new(
            [System.InvalidOperationException]::new("VBE operations require a macro-enabled file (.docm). Current file: $ext"),
            'VBE_NotMacroEnabled', [System.Management.Automation.ErrorCategory]::InvalidOperation, $DocumentPath)
        $PSCmdlet.ThrowTerminatingError($er)
    }

    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    try {
        $vbProj = $doc.VBProject
    }
    catch {
        $er = [System.Management.Automation.ErrorRecord]::new(
            [System.InvalidOperationException]::new("VBA project access denied. Enable 'Trust access to the VBA project object model' in Word Trust Center settings."),
            'VBE_AccessDenied', [System.Management.Automation.ErrorCategory]::PermissionDenied, $DocumentPath)
        $PSCmdlet.ThrowTerminatingError($er)
    }

    $comparison = if ($MatchCase) {
        [System.StringComparison]::Ordinal
    }
    else {
        [System.StringComparison]::OrdinalIgnoreCase
    }

    $foundHits = [System.Collections.Generic.List[object]]::new()

    foreach ($comp in $vbProj.VBComponents) {
        $mod = $comp.CodeModule
        $totalLines = $mod.CountOfLines
        for ($i = 1; $i -le $totalLines; $i++) {
            $lineText = $mod.Lines($i, 1)
            if ($lineText.IndexOf($SearchText, $comparison) -ge 0) {
                $foundHits.Add([ordered]@{
                    moduleName = $comp.Name
                    lineNumber = $i
                    lineText   = $lineText
                })
            }
        }
    }

    $result = [ordered]@{
        status     = 'ok'
        searchText = $SearchText
        matchCount = $foundHits.Count
        matches    = @($foundHits)
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Invoke-WordVbaMacro {
    <#
    .SYNOPSIS
        Run a VBA macro (Sub or Function) in the active Word document.
    .PARAMETER DocumentPath
        Path to a macro-enabled document (.docm/.doc/.dotm). Falls back to current session document.
    .PARAMETER MacroName
        Fully qualified macro name, e.g. 'Module1.MyMacro'.
    .PARAMETER Args
        Optional array of arguments to pass to the macro (up to 30).
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Invoke-WordVbaMacro -MacroName 'Module1.FormatDocument' -AsJson
    .EXAMPLE
        Invoke-WordVbaMacro -MacroName 'Utils.CalcTotal' -Args @(100, 0.08) -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$MacroName,
        [object[]]$Args,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Invoke-WordVbaMacro'
    $ext = [System.IO.Path]::GetExtension($DocumentPath).ToLower()
    if ($ext -notin '.docm', '.doc', '.dotm', '.dot') {
        $er = [System.Management.Automation.ErrorRecord]::new(
            [System.InvalidOperationException]::new("VBE operations require a macro-enabled file (.docm). Current file: $ext"),
            'VBE_NotMacroEnabled', [System.Management.Automation.ErrorCategory]::InvalidOperation, $DocumentPath)
        $PSCmdlet.ThrowTerminatingError($er)
    }

    $app = Connect-WordDocument -DocumentPath $DocumentPath -EnableMacros
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath -EnableMacros

    # Verify VBE access is available
    try {
        $null = $doc.VBProject
    }
    catch {
        $er = [System.Management.Automation.ErrorRecord]::new(
            [System.InvalidOperationException]::new("VBA project access denied. Enable 'Trust access to the VBA project object model' in Word Trust Center settings."),
            'VBE_AccessDenied', [System.Management.Automation.ErrorCategory]::PermissionDenied, $DocumentPath)
        $PSCmdlet.ThrowTerminatingError($er)
    }

    if ($PSCmdlet.ShouldProcess("Macro '$MacroName'", 'Run VBA macro')) {
        $macroResult = $null

        if (-not $Args -or $Args.Count -eq 0) {
            $macroResult = $app.Run($MacroName)
        }
        else {
            if ($Args.Count -gt 30) {
                $er = [System.Management.Automation.ErrorRecord]::new(
                    [System.InvalidOperationException]::new("Application.Run supports a maximum of 30 arguments. Received: $($Args.Count)."),
                    'VBE_TooManyArgs', [System.Management.Automation.ErrorCategory]::InvalidArgument, $Args)
                $PSCmdlet.ThrowTerminatingError($er)
            }

            # Build positional argument list for Application.Run
            $runArgs = [System.Collections.Generic.List[object]]::new()
            $runArgs.Add($MacroName)
            foreach ($a in $Args) { $runArgs.Add($a) }

            # Pad with [System.Type]::Missing up to 31 total params (name + 30 args)
            while ($runArgs.Count -lt 31) {
                $runArgs.Add([System.Type]::Missing)
            }

            $macroResult = $app.GetType().InvokeMember(
                'Run',
                [System.Reflection.BindingFlags]::InvokeMethod,
                $null,
                $app,
                $runArgs.ToArray()
            )
        }

        $result = [ordered]@{
            status    = 'ok'
            macroName = $MacroName
            result    = $macroResult
        }
        Format-WordOutput -Data $result -AsJson:$AsJson
    }
}
