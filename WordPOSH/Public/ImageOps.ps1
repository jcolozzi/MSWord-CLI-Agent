# Public/ImageOps.ps1 — Image operations: add inline/floating, get, set properties, remove, resize

function Add-WordInlinePicture {
    <#
    .SYNOPSIS
        Add an inline picture to the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ImagePath
        Full path to the image file.
    .PARAMETER LinkToFile
        Link to the external file instead of embedding.
    .PARAMETER SaveWithDocument
        Save the image within the document. Defaults to true.
    .PARAMETER ParagraphIndex
        1-based paragraph index to insert the picture at. If omitted, inserts at end of document.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-WordInlinePicture -ImagePath "C:\images\logo.png" -AsJson
    .EXAMPLE
        Add-WordInlinePicture -ImagePath "C:\images\photo.jpg" -ParagraphIndex 3 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$ImagePath,
        [switch]$LinkToFile,
        [switch]$SaveWithDocument,
        [int]$ParagraphIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Add-WordInlinePicture'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $resolvedImage = [System.IO.Path]::GetFullPath($ImagePath)
    if (-not (Test-Path -LiteralPath $resolvedImage -PathType Leaf)) {
        throw "Image file not found: $resolvedImage"
    }

    # Default SaveWithDocument to true unless explicitly provided as false
    $saveWith = if ($PSBoundParameters.ContainsKey('SaveWithDocument')) { [bool]$SaveWithDocument } else { $true }

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $range = $doc.Paragraphs($ParagraphIndex).Range
    } else {
        $range = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
    }

    if ($PSCmdlet.ShouldProcess("Document", "Add inline picture '$resolvedImage'")) {
        $pic = $doc.InlineShapes.AddPicture($resolvedImage, [bool]$LinkToFile, $saveWith, $range)
    }

    $result = [ordered]@{
        status = 'ok'
        index  = $doc.InlineShapes.Count
        width  = [double]$pic.Width
        height = [double]$pic.Height
        path   = $resolvedImage
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Add-WordFloatingPicture {
    <#
    .SYNOPSIS
        Add a floating (anchored) picture to the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ImagePath
        Full path to the image file.
    .PARAMETER Left
        Left position in points.
    .PARAMETER Top
        Top position in points.
    .PARAMETER Width
        Width in points. If omitted, uses original image width.
    .PARAMETER Height
        Height in points. If omitted, uses original image height.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-WordFloatingPicture -ImagePath "C:\images\logo.png" -Left 100 -Top 50 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$ImagePath,
        [float]$Left = 0,
        [float]$Top = 0,
        [float]$Width,
        [float]$Height,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Add-WordFloatingPicture'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $resolvedImage = [System.IO.Path]::GetFullPath($ImagePath)
    if (-not (Test-Path -LiteralPath $resolvedImage -PathType Leaf)) {
        throw "Image file not found: $resolvedImage"
    }

    # Build width/height args; -1 means use original size
    $w = if ($PSBoundParameters.ContainsKey('Width'))  { $Width }  else { -1 }
    $h = if ($PSBoundParameters.ContainsKey('Height')) { $Height } else { -1 }

    if ($PSCmdlet.ShouldProcess("Document", "Add floating picture '$resolvedImage' at ($Left, $Top)")) {
        $shape = $doc.Shapes.AddPicture($resolvedImage, $false, $true, $Left, $Top, $w, $h)
    }

    $result = [ordered]@{
        status    = 'ok'
        shapeName = $shape.Name
        left      = [double]$shape.Left
        top       = [double]$shape.Top
        width     = [double]$shape.Width
        height    = [double]$shape.Height
        path      = $resolvedImage
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordImage {
    <#
    .SYNOPSIS
        Get image information (inline or floating).
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ImageIndex
        1-based image index. If omitted, returns count.
    .PARAMETER ImageType
        Type of image: 'inline' or 'floating'.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordImage -AsJson
    .EXAMPLE
        Get-WordImage -ImageIndex 1 -ImageType inline -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$ImageIndex,
        [ValidateSet('inline','floating')]
        [string]$ImageType = 'inline',
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordImage'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('ImageIndex')) {
        if ($ImageType -eq 'inline') {
            $img = $doc.InlineShapes($ImageIndex)
            $result = [ordered]@{
                status          = 'ok'
                imageType       = 'inline'
                index           = $ImageIndex
                width           = [double]$img.Width
                height          = [double]$img.Height
                alternativeText = $img.AlternativeText
            }
        } else {
            $shape = $doc.Shapes.Item($ImageIndex)
            $result = [ordered]@{
                status    = 'ok'
                imageType = 'floating'
                index     = $ImageIndex
                name      = $shape.Name
                width     = [double]$shape.Width
                height    = [double]$shape.Height
                left      = [double]$shape.Left
                top       = [double]$shape.Top
            }
        }
    } else {
        $result = [ordered]@{
            status            = 'ok'
            inlineShapeCount  = $doc.InlineShapes.Count
            floatingShapeCount = $doc.Shapes.Count
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordImageProperties {
    <#
    .SYNOPSIS
        Set properties on an image (width, height, alternative text).
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ImageIndex
        1-based image index.
    .PARAMETER ImageType
        Type of image: 'inline' or 'floating'.
    .PARAMETER Width
        New width in points.
    .PARAMETER Height
        New height in points.
    .PARAMETER AlternativeText
        Alternative text (inline images only).
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordImageProperties -ImageIndex 1 -Width 200 -Height 150 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$ImageIndex,
        [ValidateSet('inline','floating')]
        [string]$ImageType = 'inline',
        [float]$Width,
        [float]$Height,
        [string]$AlternativeText,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordImageProperties'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("Document", "Set properties on $ImageType image $ImageIndex")) {
        if ($ImageType -eq 'inline') {
            $img = $doc.InlineShapes($ImageIndex)
            if ($PSBoundParameters.ContainsKey('Width'))           { $img.Width  = $Width }
            if ($PSBoundParameters.ContainsKey('Height'))          { $img.Height = $Height }
            if ($PSBoundParameters.ContainsKey('AlternativeText')) { $img.AlternativeText = $AlternativeText }

            $result = [ordered]@{
                status          = 'ok'
                imageType       = 'inline'
                index           = $ImageIndex
                width           = [double]$img.Width
                height          = [double]$img.Height
                alternativeText = $img.AlternativeText
            }
        } else {
            $shape = $doc.Shapes.Item($ImageIndex)
            if ($PSBoundParameters.ContainsKey('Width'))  { $shape.Width  = $Width }
            if ($PSBoundParameters.ContainsKey('Height')) { $shape.Height = $Height }

            $result = [ordered]@{
                status    = 'ok'
                imageType = 'floating'
                index     = $ImageIndex
                name      = $shape.Name
                width     = [double]$shape.Width
                height    = [double]$shape.Height
            }
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Remove-WordImage {
    <#
    .SYNOPSIS
        Delete an image from the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ImageIndex
        1-based image index.
    .PARAMETER ImageType
        Type of image: 'inline' or 'floating'.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Remove-WordImage -ImageIndex 1 -AsJson
    .EXAMPLE
        Remove-WordImage -ImageIndex 2 -ImageType floating -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$ImageIndex,
        [ValidateSet('inline','floating')]
        [string]$ImageType = 'inline',
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Remove-WordImage'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("Document", "Delete $ImageType image $ImageIndex")) {
        if ($ImageType -eq 'inline') {
            $doc.InlineShapes($ImageIndex).Delete()
        } else {
            $doc.Shapes.Item($ImageIndex).Delete()
        }
    }

    $result = [ordered]@{
        status    = 'ok'
        deleted   = $ImageIndex
        imageType = $ImageType
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordImageSize {
    <#
    .SYNOPSIS
        Resize an image to specific dimensions.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ImageIndex
        1-based image index.
    .PARAMETER ImageType
        Type of image: 'inline' or 'floating'.
    .PARAMETER Width
        New width in points.
    .PARAMETER Height
        New height in points.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordImageSize -ImageIndex 1 -Width 300 -Height 200 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$ImageIndex,
        [ValidateSet('inline','floating')]
        [string]$ImageType = 'inline',
        [Parameter(Mandatory)][float]$Width,
        [Parameter(Mandatory)][float]$Height,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordImageSize'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("Document", "Resize $ImageType image $ImageIndex to ${Width}x${Height}")) {
        if ($ImageType -eq 'inline') {
            $img = $doc.InlineShapes($ImageIndex)
            $img.Width  = $Width
            $img.Height = $Height
            $result = [ordered]@{
                status    = 'ok'
                imageType = 'inline'
                index     = $ImageIndex
                width     = [double]$img.Width
                height    = [double]$img.Height
            }
        } else {
            $shape = $doc.Shapes.Item($ImageIndex)
            $shape.Width  = $Width
            $shape.Height = $Height
            $result = [ordered]@{
                status    = 'ok'
                imageType = 'floating'
                index     = $ImageIndex
                name      = $shape.Name
                width     = [double]$shape.Width
                height    = [double]$shape.Height
            }
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}
