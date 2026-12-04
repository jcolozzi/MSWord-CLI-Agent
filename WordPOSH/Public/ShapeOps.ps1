# Public/ShapeOps.ps1 — Shape operations: add, get, list, remove, set properties/position/z-order

function Add-WordShape {
    <#
    .SYNOPSIS
        Add an auto shape to the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ShapeType
        Shape type key from WD_SHAPE_TYPE (e.g. 'rectangle', 'oval', 'rightArrow').
    .PARAMETER Left
        Left position in points.
    .PARAMETER Top
        Top position in points.
    .PARAMETER Width
        Width in points.
    .PARAMETER Height
        Height in points.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-WordShape -ShapeType rectangle -Left 100 -Top 100 -Width 200 -Height 100 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$ShapeType,
        [Parameter(Mandatory)][float]$Left,
        [Parameter(Mandatory)][float]$Top,
        [Parameter(Mandatory)][float]$Width,
        [Parameter(Mandatory)][float]$Height,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Add-WordShape'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $typeVal = Resolve-EnumValue -Map $script:WD_SHAPE_TYPE -Key $ShapeType

    if ($PSCmdlet.ShouldProcess("Document", "Add shape '$ShapeType' at ($Left, $Top) size ${Width}x${Height}")) {
        $shape = $doc.Shapes.AddShape($typeVal, $Left, $Top, $Width, $Height)
    }

    $result = [ordered]@{
        status    = 'ok'
        shapeName = $shape.Name
        shapeType = $ShapeType
        left      = $Left
        top       = $Top
        width     = $Width
        height    = $Height
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Add-WordTextBox {
    <#
    .SYNOPSIS
        Add a text box to the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Left
        Left position in points.
    .PARAMETER Top
        Top position in points.
    .PARAMETER Width
        Width in points.
    .PARAMETER Height
        Height in points.
    .PARAMETER Text
        Optional text content for the text box.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-WordTextBox -Left 50 -Top 50 -Width 200 -Height 80 -Text "Hello World" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][float]$Left,
        [Parameter(Mandatory)][float]$Top,
        [Parameter(Mandatory)][float]$Width,
        [Parameter(Mandatory)][float]$Height,
        [string]$Text,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Add-WordTextBox'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("Document", "Add text box at ($Left, $Top) size ${Width}x${Height}")) {
        # 1 = msoTextOrientationHorizontal
        $shape = $doc.Shapes.AddTextbox(1, $Left, $Top, $Width, $Height)
        if (-not [string]::IsNullOrWhiteSpace($Text)) {
            $shape.TextFrame.TextRange.Text = $Text
        }
    }

    $result = [ordered]@{
        status    = 'ok'
        shapeName = $shape.Name
        left      = $Left
        top       = $Top
        width     = $Width
        height    = $Height
        text      = if (-not [string]::IsNullOrWhiteSpace($Text)) { $Text } else { $null }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordShape {
    <#
    .SYNOPSIS
        Get shape information by name or index.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ShapeName
        Name of the shape to retrieve.
    .PARAMETER ShapeIndex
        1-based index of the shape to retrieve.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordShape -ShapeName "Rectangle 1" -AsJson
    .EXAMPLE
        Get-WordShape -ShapeIndex 1 -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [string]$ShapeName,
        [int]$ShapeIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordShape'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('ShapeName') -or $PSBoundParameters.ContainsKey('ShapeIndex')) {
        $shape = if ($PSBoundParameters.ContainsKey('ShapeName')) {
            $doc.Shapes.Item($ShapeName)
        } else {
            $doc.Shapes.Item($ShapeIndex)
        }

        $text = $null
        try {
            if ($shape.TextFrame.HasText) {
                $text = $shape.TextFrame.TextRange.Text
            }
        } catch {}

        $result = [ordered]@{
            status = 'ok'
            name   = $shape.Name
            type   = $shape.AutoShapeType
            left   = [double]$shape.Left
            top    = [double]$shape.Top
            width  = [double]$shape.Width
            height = [double]$shape.Height
            text   = $text
        }
    }
    else {
        $shapes = @()
        $count = [Math]::Min($doc.Shapes.Count, 20)
        for ($i = 1; $i -le $count; $i++) {
            $s = $doc.Shapes.Item($i)
            $shapes += [ordered]@{
                index  = $i
                name   = $s.Name
                type   = $s.AutoShapeType
                left   = [double]$s.Left
                top    = [double]$s.Top
                width  = [double]$s.Width
                height = [double]$s.Height
            }
        }
        $result = [ordered]@{
            status     = 'ok'
            shapeCount = $doc.Shapes.Count
            shapes     = $shapes
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordShapeList {
    <#
    .SYNOPSIS
        List all shapes in the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordShapeList -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordShapeList'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $shapes = @()
    for ($i = 1; $i -le $doc.Shapes.Count; $i++) {
        $s = $doc.Shapes.Item($i)
        $text = $null
        try {
            if ($s.TextFrame.HasText) {
                $text = $s.TextFrame.TextRange.Text
            }
        } catch {}

        $shapes += [ordered]@{
            index  = $i
            name   = $s.Name
            type   = $s.AutoShapeType
            left   = [double]$s.Left
            top    = [double]$s.Top
            width  = [double]$s.Width
            height = [double]$s.Height
            text   = $text
        }
    }

    $result = [ordered]@{
        status     = 'ok'
        shapeCount = $doc.Shapes.Count
        shapes     = $shapes
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Remove-WordShape {
    <#
    .SYNOPSIS
        Delete a shape from the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ShapeName
        Name of the shape to delete.
    .PARAMETER ShapeIndex
        1-based index of the shape to delete.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Remove-WordShape -ShapeName "Rectangle 1" -AsJson
    .EXAMPLE
        Remove-WordShape -ShapeIndex 2 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [string]$ShapeName,
        [int]$ShapeIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Remove-WordShape'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $shape = if ($PSBoundParameters.ContainsKey('ShapeName')) {
        $doc.Shapes.Item($ShapeName)
    } elseif ($PSBoundParameters.ContainsKey('ShapeIndex')) {
        $doc.Shapes.Item($ShapeIndex)
    } else {
        throw "Specify -ShapeName or -ShapeIndex"
    }

    $deletedName = $shape.Name

    if ($PSCmdlet.ShouldProcess("Document", "Delete shape '$deletedName'")) {
        $shape.Delete()
    }

    $result = [ordered]@{
        status    = 'ok'
        deleted   = $deletedName
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordShapeProperties {
    <#
    .SYNOPSIS
        Set properties (size, text) on a shape.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ShapeName
        Name of the shape.
    .PARAMETER ShapeIndex
        1-based index of the shape.
    .PARAMETER Width
        New width in points.
    .PARAMETER Height
        New height in points.
    .PARAMETER Text
        New text content for the shape's text frame.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordShapeProperties -ShapeName "Rectangle 1" -Width 300 -Height 150 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [string]$ShapeName,
        [int]$ShapeIndex,
        [float]$Width,
        [float]$Height,
        [string]$Text,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordShapeProperties'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $shape = if ($PSBoundParameters.ContainsKey('ShapeName')) {
        $doc.Shapes.Item($ShapeName)
    } elseif ($PSBoundParameters.ContainsKey('ShapeIndex')) {
        $doc.Shapes.Item($ShapeIndex)
    } else {
        throw "Specify -ShapeName or -ShapeIndex"
    }

    if ($PSCmdlet.ShouldProcess("Document", "Set properties on shape '$($shape.Name)'")) {
        if ($PSBoundParameters.ContainsKey('Width'))  { $shape.Width  = $Width }
        if ($PSBoundParameters.ContainsKey('Height')) { $shape.Height = $Height }
        if ($PSBoundParameters.ContainsKey('Text'))   { $shape.TextFrame.TextRange.Text = $Text }
    }

    $result = [ordered]@{
        status = 'ok'
        name   = $shape.Name
        width  = [double]$shape.Width
        height = [double]$shape.Height
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordShapePosition {
    <#
    .SYNOPSIS
        Set the position of a shape.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ShapeName
        Name of the shape.
    .PARAMETER ShapeIndex
        1-based index of the shape.
    .PARAMETER Left
        New left position in points.
    .PARAMETER Top
        New top position in points.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordShapePosition -ShapeName "Rectangle 1" -Left 200 -Top 300 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [string]$ShapeName,
        [int]$ShapeIndex,
        [float]$Left,
        [float]$Top,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordShapePosition'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $shape = if ($PSBoundParameters.ContainsKey('ShapeName')) {
        $doc.Shapes.Item($ShapeName)
    } elseif ($PSBoundParameters.ContainsKey('ShapeIndex')) {
        $doc.Shapes.Item($ShapeIndex)
    } else {
        throw "Specify -ShapeName or -ShapeIndex"
    }

    if ($PSCmdlet.ShouldProcess("Document", "Set position of shape '$($shape.Name)' to ($Left, $Top)")) {
        if ($PSBoundParameters.ContainsKey('Left')) { $shape.Left = $Left }
        if ($PSBoundParameters.ContainsKey('Top'))  { $shape.Top  = $Top }
    }

    $result = [ordered]@{
        status = 'ok'
        name   = $shape.Name
        left   = [double]$shape.Left
        top    = [double]$shape.Top
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordShapeZOrder {
    <#
    .SYNOPSIS
        Set the z-order of a shape.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ShapeName
        Name of the shape.
    .PARAMETER ShapeIndex
        1-based index of the shape.
    .PARAMETER ZOrderCmd
        Z-order command: bringToFront, sendToBack, bringForward, sendBackward.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordShapeZOrder -ShapeName "Rectangle 1" -ZOrderCmd bringToFront -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [string]$ShapeName,
        [int]$ShapeIndex,
        [Parameter(Mandatory)]
        [ValidateSet('bringToFront','sendToBack','bringForward','sendBackward')]
        [string]$ZOrderCmd,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordShapeZOrder'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $shape = if ($PSBoundParameters.ContainsKey('ShapeName')) {
        $doc.Shapes.Item($ShapeName)
    } elseif ($PSBoundParameters.ContainsKey('ShapeIndex')) {
        $doc.Shapes.Item($ShapeIndex)
    } else {
        throw "Specify -ShapeName or -ShapeIndex"
    }

    # MsoZOrderCmd: 0=BringToFront, 1=SendToBack, 2=BringForward, 3=SendBackward
    $zMap = @{
        bringToFront  = 0
        sendToBack    = 1
        bringForward  = 2
        sendBackward  = 3
    }
    $zVal = $zMap[$ZOrderCmd]

    if ($PSCmdlet.ShouldProcess("Document", "Set z-order '$ZOrderCmd' on shape '$($shape.Name)'")) {
        $shape.ZOrder($zVal)
    }

    $result = [ordered]@{
        status    = 'ok'
        name      = $shape.Name
        zOrderCmd = $ZOrderCmd
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}
