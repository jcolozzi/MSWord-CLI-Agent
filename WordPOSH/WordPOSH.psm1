<#
.SYNOPSIS
    WordPOSH — PowerShell Word Document Automation

.DESCRIPTION
    160 public functions for document, text, paragraph, table, style, formatting,
    section, header/footer, bookmark, shape, image, content control, field,
    hyperlink, find/replace, export, print, metadata, revision, list,
    footnote/endnote, mail merge, VBE, and TOC operations.
    No MCP server needed — AI agents call functions directly via terminal.

    Usage:
        Import-Module .\WordPOSH\WordPOSH.psd1 -Force
        Get-WordDocumentInfo -DocumentPath "C:\doc.docx" -AsJson
        Close-WordDocument                  # release COM

.NOTES
    Requires: Windows + Microsoft Word (Microsoft 365)
    PowerShell: 5.1+ or PowerShell 7+
#>

# ═══════════════════════════════════════════════════════════════════════════
# CONSTANTS & TYPE MAPS
# ═══════════════════════════════════════════════════════════════════════════

# WdSaveFormat
$script:WD_SAVE_FORMAT = @{
    doc = 0; template = 1; txt = 2; txtLineBreaks = 3; dosText = 4
    dosTextLineBreaks = 5; rtf = 6; unicodeText = 7; html = 8; webArchive = 9
    filteredHtml = 10; xml = 11; xmlDocument = 12; xmlDocMacroEnabled = 13
    xmlTemplate = 14; xmlTemplateMacroEnabled = 15; docx = 16; pdf = 17; xps = 18
    flatXml = 19; flatXmlMacroEnabled = 20; flatXmlTemplate = 21
    flatXmlTemplateMacroEnabled = 22; openDocumentText = 23; strictOpenXml = 24
}

# WdSaveOptions
$script:WD_SAVE_OPTIONS = @{
    save = -1; dontSave = 0; prompt = -2
}

# WdViewType
$script:WD_VIEW_TYPE = @{
    normal = 1; outline = 2; print = 3; printPreview = 4; master = 5; web = 6; reading = 7
}

# WdWindowState
$script:WD_WINDOW_STATE = @{
    normal = 0; maximize = 1; minimize = 2
}

# WdAlertLevel
$script:WD_ALERT_LEVEL = @{
    none = 0; all = -1; messageBox = -2
}

# WdParagraphAlignment
$script:WD_PARA_ALIGN = @{
    left = 0; center = 1; right = 2; justify = 3; distribute = 4
    justifyMed = 5; justifyHi = 7; justifyLow = 8; thaiJustify = 9
}

# WdUnderline
$script:WD_UNDERLINE = @{
    none = 0; single = 1; words = 2; double = 3; dotted = 4; thick = 6
    dash = 7; dotDash = 9; dotDotDash = 10; wavy = 11; dottedHeavy = 20
    dashHeavy = 23; dotDashHeavy = 25; dotDotDashHeavy = 26; wavyHeavy = 27
    dashLong = 39; wavyDouble = 43; dashLongHeavy = 55
}

# WdColorIndex
$script:WD_COLOR_INDEX = @{
    auto = 0; black = 1; blue = 2; turquoise = 3; brightGreen = 4; pink = 5
    red = 6; yellow = 7; white = 8; darkBlue = 9; teal = 10; green = 11
    violet = 12; darkRed = 13; darkYellow = 14; gray50 = 15; gray25 = 16
}

# WdBreakType
$script:WD_BREAK_TYPE = @{
    sectionNext = 2; sectionContinuous = 3; sectionEvenPage = 4; sectionOddPage = 5
    lineBreak = 6; pageBreak = 7; columnBreak = 8; textWrapping = 11
}

# WdSectionStart
$script:WD_SECTION_START = @{
    continuous = 0; newColumn = 1; newPage = 2; evenPage = 3; oddPage = 4
}

# WdHeaderFooterIndex
$script:WD_HEADER_FOOTER = @{
    primary = 1; firstPage = 2; evenPages = 3
}

# WdContentControlType
$script:WD_CONTENT_CONTROL = @{
    richText = 0; text = 1; picture = 2; comboBox = 3; dropdownList = 4
    buildingBlockGallery = 5; datePicker = 6; group = 7; checkbox = 8; repeatingSection = 9
}

# WdOrientation
$script:WD_ORIENTATION = @{
    portrait = 0; landscape = 1
}

# WdReplace
$script:WD_REPLACE = @{
    none = 0; one = 1; all = 2
}

# WdUnits
$script:WD_UNITS = @{
    character = 1; word = 2; sentence = 3; paragraph = 4; line = 5; story = 6
    screen = 7; section = 8; column = 9; row = 10; window = 11; cell = 12; table = 15
}

# WdLineSpacing
$script:WD_LINE_SPACING = @{
    single = 0; onePointFive = 1; double = 2; atLeast = 3; exactly = 4; multiple = 5
}

# WdRevisionType
$script:WD_REVISION_TYPE = @{
    noRevision = 0; insert = 1; delete = 2; property = 3; paragraphNumber = 4
    displayField = 5; reconcile = 6; conflict = 7; style = 8; replace = 9
    paragraphProperty = 10; tableProperty = 11; sectionProperty = 12
    styleDefinition = 13; moveTo = 14; moveFrom = 15
    cellInsertion = 16; cellDeletion = 17; cellMerge = 18; cellSplit = 19
}

# WdMailMergeMainDocType
$script:WD_MAIL_MERGE_DOC = @{
    notAMergeDocument = -1; formLetters = 0; mailingLabels = 1; envelopes = 2
    catalog = 3; email = 4; fax = 5
}

# WdMailMergeDestination
$script:WD_MAIL_MERGE_DEST = @{
    newDocument = 0; printer = 1; email = 2; fax = 3
}

# WdStoryType
$script:WD_STORY_TYPE = @{
    mainText = 1; footnotes = 2; endnotes = 3; comments = 4; textFrame = 5
    evenPagesHeader = 6; primaryHeader = 7; evenPagesFooter = 8; primaryFooter = 9
    firstPageHeader = 10; firstPageFooter = 11; footnoteSeparator = 12; endnoteSeparator = 16
}

# MsoAutoShapeType (common subset)
$script:WD_SHAPE_TYPE = @{
    rectangle = 1; parallelogram = 2; trapezoid = 3; diamond = 4
    roundedRectangle = 5; octagon = 6; triangle = 7; rightTriangle = 8
    oval = 9; hexagon = 10; cross = 11; star5 = 12
    rightArrow = 33; leftArrow = 34; upArrow = 35; downArrow = 36
    callout1 = 41; callout2 = 42; heart = 21; cloud = 179
}

# WdListGalleryType
$script:WD_LIST_GALLERY = @{
    bullet = 1; number = 2; outline = 3
}

# WdBorderType
$script:WD_BORDER_TYPE = @{
    top = -1; left = -2; bottom = -3; right = -4
    horizontal = -5; vertical = -6; diagonalDown = -7; diagonalUp = -8
}

# MsoTriState
$script:WD_TRISTATE = @{
    true = -1; false = 0; mixed = -2; toggle = -3
}

# WdExportFormat
$script:WD_EXPORT_FORMAT = @{
    pdf = 17; xps = 18
}

# WdExportOptimizeFor
$script:WD_EXPORT_OPTIMIZE = @{
    print = 0; screen = 1
}

# WdFieldType (common subset)
$script:WD_FIELD_TYPE = @{
    empty = -1; page = 33; numPages = 26; date = 31; time = 32
    fileName = 29; author = 17; title = 15; mergeField = 59
    if = 7; docProperty = 85; hyperlink = 88; toc = 13
    pageRef = 37; ref = 3; seq = 12; styleRef = 10; createDate = 21
    saveDate = 22; printDate = 23; editTime = 25; numWords = 28; numChars = 30
}

# ═══════════════════════════════════════════════════════════════════════════
# SESSION STATE
# ═══════════════════════════════════════════════════════════════════════════

$script:WordSession = @{
    App                = $null   # COM Word.Application object
    DocumentPath       = $null   # Most recently accessed document path (resolved)
    OwnsApp            = $false  # $true when we created the COM instance; controls Quit() on exit
    Opened             = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    AutomationSecurity = 3       # 3=ForceDisable (default safe), 2=ByUI, 1=Low (macros enabled)
}

# ═══════════════════════════════════════════════════════════════════════════
# DOT-SOURCE ALL SUB-FILES
# ═══════════════════════════════════════════════════════════════════════════

# Private helpers first (session, utilities)
foreach ($file in (Get-ChildItem -Path "$PSScriptRoot\Private\*.ps1" -ErrorAction SilentlyContinue)) {
    . $file.FullName
}

# Public domain files
foreach ($file in (Get-ChildItem -Path "$PSScriptRoot\Public\*.ps1" -ErrorAction SilentlyContinue)) {
    . $file.FullName
}

# ═══════════════════════════════════════════════════════════════════════════
# CLEANUP ON MODULE REMOVE / EXIT
# ═══════════════════════════════════════════════════════════════════════════

$ExecutionContext.SessionState.Module.OnRemove = {
    Close-WordDocument -Discard -QuitApp | Out-Null
    Get-EventSubscriber -SourceIdentifier 'PowerShell.Exiting' -ErrorAction SilentlyContinue |
        Where-Object { $_.Action.Module -and $_.Action.Module.Name -eq 'WordPOSH' } |
        Unregister-Event -ErrorAction SilentlyContinue
}

Register-EngineEvent -SourceIdentifier PowerShell.Exiting -Action {
    if ($null -ne $script:WordSession -and $null -ne $script:WordSession.App) {
        # Only Quit if we created the instance
        if ($script:WordSession.OwnsApp) {
            try { $script:WordSession.App.DisplayAlerts = 0 } catch {}  # wdAlertsNone
            try { $script:WordSession.App.Quit([ref]0) } catch {}       # wdDoNotSaveChanges
        }
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($script:WordSession.App) } catch {}
        $script:WordSession.App          = $null
        $script:WordSession.DocumentPath = $null
        $script:WordSession.OwnsApp      = $false
        $script:WordSession.Opened.Clear()
    }
} | Out-Null

# ═══════════════════════════════════════════════════════════════════════════
# LOADED
# ═══════════════════════════════════════════════════════════════════════════
Write-Host 'WordPOSH module loaded. Use Close-WordDocument to release COM when done.' -ForegroundColor Cyan
