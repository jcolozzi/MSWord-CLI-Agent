# WordPOSH — Architecture & Implementation Plan

## Overview

**WordPOSH** is a PowerShell module providing COM automation for Microsoft Word. It follows the exact architectural patterns of `ExcelPOSH` (84 functions), `AccessPOSH` (89 functions), and `PowerPointPOSH` (127 functions), adapted for the Word object model.

**Target**: ~162 functions across 25 domain files, plus Private helpers, Pester tests, and a VS Code agent definition.

## Directory Structure

```
MSWord-agent/
├── ARCHITECTURE.md              ← this file
├── RUBBER_DUCK.md               ← design rationale & self-critique
├── README.md                    ← project overview & usage
├── todo.md                      ← implementation task tracking
├── .agent.md                    ← VS Code agent definition
├── WordPOSH/
│   ├── WordPOSH.psd1           ← module manifest
│   ├── WordPOSH.psm1           ← loader (constants, session state, dot-sourcing)
│   ├── Private/
│   │   ├── Session.ps1          ← COM session management
│   │   └── Utilities.ps1        ← value conversion & output formatting
│   └── Public/
│       ├── ApplicationOps.ps1
│       ├── DocumentOps.ps1
│       ├── TextOps.ps1
│       ├── ParagraphOps.ps1
│       ├── TableOps.ps1
│       ├── StyleOps.ps1
│       ├── FormattingOps.ps1
│       ├── SectionOps.ps1
│       ├── HeaderFooterOps.ps1
│       ├── BookmarkOps.ps1
│       ├── ShapeOps.ps1
│       ├── ImageOps.ps1
│       ├── ContentControlOps.ps1
│       ├── FieldOps.ps1
│       ├── HyperlinkOps.ps1
│       ├── FindReplaceOps.ps1
│       ├── ExportOps.ps1
│       ├── PrintOps.ps1
│       ├── MetadataOps.ps1
│       ├── RevisionOps.ps1
│       ├── ListOps.ps1
│       ├── FootnoteEndnoteOps.ps1
│       ├── MailMergeOps.ps1
│       ├── VbeOps.ps1
│       └── TocOps.ps1
└── Tests/
    ├── WordPOSH.Module.Tests.ps1
    ├── ApplicationOps.Tests.ps1
    ├── DocumentOps.Tests.ps1
    ├── TextOps.Tests.ps1
    ├── ParagraphOps.Tests.ps1
    ├── TableOps.Tests.ps1
    ├── StyleOps.Tests.ps1
    ├── FormattingOps.Tests.ps1
    ├── SectionOps.Tests.ps1
    ├── HeaderFooterOps.Tests.ps1
    ├── BookmarkOps.Tests.ps1
    ├── ShapeOps.Tests.ps1
    ├── ImageOps.Tests.ps1
    ├── ContentControlOps.Tests.ps1
    ├── FieldOps.Tests.ps1
    ├── HyperlinkOps.Tests.ps1
    ├── FindReplaceOps.Tests.ps1
    ├── ExportOps.Tests.ps1
    ├── PrintOps.Tests.ps1
    ├── MetadataOps.Tests.ps1
    ├── RevisionOps.Tests.ps1
    ├── ListOps.Tests.ps1
    ├── FootnoteEndnoteOps.Tests.ps1
    ├── MailMergeOps.Tests.ps1
    ├── VbeOps.Tests.ps1
    └── TocOps.Tests.ps1
```

## COM Object Model Map

```
Word.Application
├── .Version, .Name, .Path
├── .Visible (Boolean), .DisplayAlerts (WdAlertLevel: -1=All, -2=MessageBox, 0=None)
├── .WindowState (WdWindowState: 0=Normal, 1=Maximize, 2=Minimize)
├── .ActiveDocument → Document
├── .Documents → Documents collection
│   └── .Open(), .Add()
├── .ActiveWindow → Window
├── .Selection → Selection
├── .Options → Options (app-level settings)
├── .VBE → VBE (for macro support)
└── .ActivePrinter

Document
├── .Content → Range (entire document body)
├── .Range(Start, End) → Range
├── .Paragraphs → Paragraphs → Paragraph → .Range
├── .Sentences → Sentences → Range
├── .Words → Words → Range
├── .Characters → Characters → Range
├── .Sections → Sections → Section
│   └── .Headers(Index) / .Footers(Index) → HeaderFooter
│       └── .Range, .PageNumbers, .Shapes
├── .Tables → Tables → Table
│   └── .Cell(Row, Col) → Cell → .Range
│   └── .Rows, .Columns
├── .Shapes → Shapes → Shape (floating)
│   └── .TextFrame → .TextRange
├── .InlineShapes → InlineShapes → InlineShape (inline)
├── .Bookmarks → Bookmarks → Bookmark → .Range
├── .ContentControls → ContentControls → ContentControl → .Range
├── .Fields → Fields → Field → .Code, .Result
├── .Hyperlinks → Hyperlinks → Hyperlink
├── .Comments → Comments → Comment → .Range
├── .Revisions → Revisions → Revision
├── .Styles → Styles → Style
├── .MailMerge → MailMerge → .DataSource
│   └── .FieldNames, .DataFields
├── .TablesOfContents → TablesOfContents → TableOfContents
├── .Footnotes → Footnotes → Footnote → .Range
├── .Endnotes → Endnotes → Endnote → .Range
├── .ListParagraphs → ListParagraphs
├── .FormFields → FormFields → FormField
├── .PageSetup → PageSetup (margins, orientation, paper size)
├── .VBProject → VBComponents
├── .BuiltInDocumentProperties
├── .CustomDocumentProperties
├── .SaveFormat, .FullName, .Name, .Path
├── .Saved (Boolean)
└── .ProtectionType
```

## Constants Reference

All constants stored as `$script:WD_*` hashtables in the PSM1.

### WdSaveFormat
| Key | Value | Description |
|-----|-------|-------------|
| docx | 16 | Word default (DOCX) |
| doc | 0 | Word 97-2003 binary |
| template | 1 | Word template (.dot) |
| txt | 2 | Plain text |
| txtLineBreaks | 3 | Text with line breaks |
| dosText | 4 | DOS text |
| rtf | 6 | Rich Text Format |
| html | 8 | Standard HTML |
| webArchive | 9 | Web archive (MHT) |
| filteredHtml | 10 | Filtered HTML |
| xml | 11 | XML |
| xmlDocument | 12 | XML document |
| xmlDocMacroEnabled | 13 | XML macro-enabled (.docm) |
| xmlTemplate | 14 | XML template (.dotx) |
| xmlTemplateMacroEnabled | 15 | XML template macro (.dotm) |
| pdf | 17 | PDF |
| xps | 18 | XPS |
| flatXml | 19 | Flat XML |
| openDocumentText | 23 | OpenDocument Text (.odt) |
| strictOpenXml | 24 | Strict Open XML |

### WdAlertLevel
| Key | Value | Description |
|-----|-------|-------------|
| none | 0 | wdAlertsNone — suppress all |
| all | -1 | wdAlertsAll — show everything |
| messageBox | -2 | wdAlertsMessageBox — only message boxes |

### WdWindowState
| Key | Value | Description |
|-----|-------|-------------|
| normal | 0 | Normal |
| maximize | 1 | Maximized |
| minimize | 2 | Minimized |

### WdViewType
| Key | Value |
|-----|-------|
| normal | 1 |
| outline | 2 |
| print | 3 |
| printPreview | 4 |
| master | 5 |
| web | 6 |
| reading | 7 |

### WdParagraphAlignment
| Key | Value |
|-----|-------|
| left | 0 |
| center | 1 |
| right | 2 |
| justify | 3 |
| distribute | 4 |
| justifyMed | 5 |
| justifyHi | 7 |
| justifyLow | 8 |
| thaiJustify | 9 |

### WdUnderline
| Key | Value |
|-----|-------|
| none | 0 |
| single | 1 |
| words | 2 |
| double | 3 |
| dotted | 4 |
| thick | 6 |
| dash | 7 |
| dotDash | 9 |
| dotDotDash | 10 |
| wavy | 11 |

### WdBreakType
| Key | Value |
|-----|-------|
| sectionNext | 2 |
| sectionContinuous | 3 |
| sectionEvenPage | 4 |
| sectionOddPage | 5 |
| lineBreak | 6 |
| pageBreak | 7 |
| columnBreak | 8 |
| textWrapping | 11 |

### WdSaveOptions
| Key | Value |
|-----|-------|
| save | -1 |
| dontSave | 0 |
| prompt | -2 |

### WdOrientation
| Key | Value |
|-----|-------|
| portrait | 0 |
| landscape | 1 |

### WdHeaderFooterIndex
| Key | Value |
|-----|-------|
| primary | 1 |
| firstPage | 2 |
| evenPages | 3 |

### WdSectionStart
| Key | Value |
|-----|-------|
| continuous | 0 |
| newColumn | 1 |
| newPage | 2 |
| evenPage | 3 |
| oddPage | 4 |

### WdContentControlType
| Key | Value |
|-----|-------|
| richText | 0 |
| text | 1 |
| picture | 2 |
| comboBox | 3 |
| dropdownList | 4 |
| buildingBlockGallery | 5 |
| datePicker | 6 |
| group | 7 |
| checkbox | 8 |
| repeatingSection | 9 |

### WdReplace
| Key | Value |
|-----|-------|
| none | 0 |
| one | 1 |
| all | 2 |

### WdUnits
| Key | Value |
|-----|-------|
| character | 1 |
| word | 2 |
| sentence | 3 |
| paragraph | 4 |
| line | 5 |
| story | 6 |
| screen | 7 |
| section | 8 |
| column | 9 |
| row | 10 |
| window | 11 |
| cell | 12 |
| table | 15 |

### WdColorIndex
| Key | Value |
|-----|-------|
| auto | 0 |
| black | 1 |
| blue | 2 |
| turquoise | 3 |
| brightGreen | 4 |
| pink | 5 |
| red | 6 |
| yellow | 7 |
| white | 8 |
| darkBlue | 9 |
| teal | 10 |
| green | 11 |
| violet | 12 |
| darkRed | 13 |
| darkYellow | 14 |
| gray50 | 15 |
| gray25 | 16 |

### WdLineSpacing
| Key | Value |
|-----|-------|
| single | 0 |
| onePointFive | 1 |
| double | 2 |
| atLeast | 3 |
| exactly | 4 |
| multiple | 5 |

### WdRevisionType
| Key | Value |
|-----|-------|
| noRevision | 0 |
| insert | 1 |
| delete | 2 |
| property | 3 |
| paragraphNumber | 4 |
| displayField | 5 |
| reconcile | 6 |
| conflict | 7 |
| style | 8 |
| replace | 9 |
| paragraphProperty | 10 |
| tableProperty | 11 |
| sectionProperty | 12 |
| styleDefinition | 13 |
| moveTo | 14 |
| moveFrom | 15 |
| cellInsertion | 16 |
| cellDeletion | 17 |
| cellMerge | 18 |
| cellSplit | 19 |

### WdMailMergeMainDocType
| Key | Value |
|-----|-------|
| notAMergeDocument | -1 |
| formLetters | 0 |
| mailingLabels | 1 |
| envelopes | 2 |
| catalog | 3 |
| email | 4 |
| fax | 5 |

### WdMailMergeDestination
| Key | Value |
|-----|-------|
| newDocument | 0 |
| printer | 1 |
| email | 2 |
| fax | 3 |

### WdStoryType
| Key | Value |
|-----|-------|
| mainText | 1 |
| footnotes | 2 |
| endnotes | 3 |
| comments | 4 |
| textFrame | 5 |
| evenPagesHeader | 6 |
| primaryHeader | 7 |
| evenPagesFooter | 8 |
| primaryFooter | 9 |
| firstPageHeader | 10 |
| firstPageFooter | 11 |
| footnotesSeparator | 12 |
| endnotesSeparator | 16 |

### MsoAutoShapeType (common — same as PowerPointPOSH)
| Key | Value |
|-----|-------|
| rectangle | 1 |
| roundedRectangle | 5 |
| oval | 9 |
| diamond | 4 |
| triangle | 7 |
| rightArrow | 33 |
| leftArrow | 34 |
| upArrow | 35 |
| downArrow | 36 |
| callout1 | 41 |
| heart | 21 |
| star5 | 12 |
| cloud | 179 |

### WdListGalleryType
| Key | Value |
|-----|-------|
| bullet | 1 |
| number | 2 |
| outline | 3 |

### WdBorderType
| Key | Value |
|-----|-------|
| top | -1 |
| left | -2 |
| bottom | -3 |
| right | -4 |
| horizontal | -5 |
| vertical | -6 |
| diagonalDown | -7 |
| diagonalUp | -8 |

### MsoTriState
| Key | Value |
|-----|-------|
| true | -1 |
| false | 0 |
| mixed | -2 |
| toggle | -3 |

### WdExportFormat (for ExportAsFixedFormat)
| Key | Value |
|-----|-------|
| pdf | 17 |
| xps | 18 |

### WdExportOptimizeFor
| Key | Value |
|-----|-------|
| print | 0 |
| screen | 1 |

## Function Inventory

### ApplicationOps.ps1 (3 functions)
- `Get-WordApplicationInfo` — Version, path, OS info, active document
- `Set-WordOption` — DisplayAlerts, WindowState, Visible
- `Get-WordTip` — Usage tips for the module

### DocumentOps.ps1 (8 functions)
- `Open-WordDocument` — Open .docx/.docm/.doc/.rtf file
- `New-WordDocument` — Create new blank document
- `Save-WordDocument` — Save current document
- `Close-WordDocument` — Close and release
- `Get-WordDocumentInfo` — Name, path, page count, word count, etc.
- `Copy-WordDocument` — SaveCopyAs
- `Convert-WordDocument` — SaveAs2 different format
- `Repair-WordDocument` — Open and resave

### TextOps.ps1 (10 functions)
- `Get-WordText` — Read text from range, paragraph, or bookmark
- `Set-WordText` — Replace text in range or at bookmark
- `Add-WordText` — Append or insert text at position
- `Get-WordParagraphText` — Get text of specific paragraph(s)
- `Get-WordSentence` — Get sentence(s) by index
- `Get-WordWordList` — Get word(s) by index
- `Get-WordCharacter` — Get character(s) by index
- `Get-WordRange` — Get range by start/end positions
- `Set-WordRange` — Set text of a range
- `Get-WordContentText` — Get entire document body text

### ParagraphOps.ps1 (8 functions)
- `Get-WordParagraph` — Get paragraph info by index or range
- `New-WordParagraph` — Add paragraph at position
- `Remove-WordParagraph` — Delete paragraph
- `Format-WordParagraph` — Set alignment, indent, spacing
- `Set-WordParagraphStyle` — Apply a named style
- `Get-WordParagraphFormat` — Read paragraph formatting properties
- `Set-WordParagraphIndent` — Set left/right/first-line indent
- `Set-WordParagraphSpacing` — Set before/after/line spacing

### TableOps.ps1 (10 functions)
- `Add-WordTable` — Insert table at range or end
- `Get-WordTable` — Get table(s) info
- `Get-WordTableCell` — Read cell text by row/col
- `Set-WordTableCell` — Write cell text
- `Format-WordTableCell` — Set cell formatting (borders, shading)
- `Format-WordTable` — Set table-level style/autoformat
- `Add-WordTableRow` — Add row(s)
- `Remove-WordTableRow` — Delete row(s)
- `Add-WordTableColumn` — Add column(s)
- `Remove-WordTableColumn` — Delete column(s)

### StyleOps.ps1 (6 functions)
- `Get-WordStyle` — Get style info by name
- `Get-WordStyleList` — List all styles (or filtered)
- `Set-WordStyle` — Modify style properties
- `New-WordStyle` — Create custom style
- `Set-WordApplyStyle` — Apply style to range or paragraph
- `Copy-WordStyle` — Copy style from template

### FormattingOps.ps1 (10 functions)
- `Set-WordFont` — Font name, size, bold, italic, underline, color
- `Get-WordFont` — Read font properties
- `Set-WordHighlight` — Set highlight color
- `Set-WordBorders` — Set borders on range or paragraph
- `Set-WordShading` — Set background shading
- `Set-WordPageColor` — Set page background color
- `Set-WordTextCase` — Set text case (upper, lower, title)
- `Clear-WordFormatting` — Reset to default formatting
- `Set-WordColumns` — Set column layout for section
- `Set-WordTextDirection` — Set text direction (LTR/RTL)

### SectionOps.ps1 (6 functions)
- `Get-WordSection` — Get section(s) info
- `New-WordSectionBreak` — Insert section break (type)
- `Set-WordSectionFormat` — Set section page setup
- `Get-WordPageSetup` — Read margins, orientation, paper size
- `Set-WordPageSetup` — Set margins, orientation, paper size
- `Set-WordOrientation` — Set portrait/landscape

### HeaderFooterOps.ps1 (6 functions)
- `Get-WordHeaderFooter` — Get header or footer content
- `Set-WordHeaderText` — Set header text
- `Set-WordFooterText` — Set footer text
- `Set-WordPageNumbers` — Add/configure page numbers
- `Set-WordHeaderFooterLink` — Link/unlink to previous section
- `Get-WordHeaderFooterInfo` — Get header/footer metadata

### BookmarkOps.ps1 (5 functions)
- `Get-WordBookmark` — Get bookmark(s) info
- `New-WordBookmark` — Create bookmark at range
- `Remove-WordBookmark` — Delete bookmark
- `Get-WordBookmarkText` — Read text at bookmark
- `Set-WordBookmarkText` — Set text at bookmark

### ShapeOps.ps1 (8 functions)
- `Add-WordShape` — Add auto shape
- `Add-WordTextBox` — Add text box shape
- `Get-WordShape` — Get shape info
- `Get-WordShapeList` — List all shapes
- `Remove-WordShape` — Delete shape
- `Set-WordShapeProperties` — Size, position, text, formatting
- `Set-WordShapePosition` — Set exact position
- `Set-WordShapeZOrder` — Bring to front / send to back

### ImageOps.ps1 (6 functions)
- `Add-WordInlinePicture` — Insert inline image
- `Add-WordFloatingPicture` — Insert floating image
- `Get-WordImage` — Get image info
- `Set-WordImageProperties` — Set size, alt text, borders
- `Remove-WordImage` — Delete image
- `Set-WordImageSize` — Resize image (width/height)

### ContentControlOps.ps1 (7 functions)
- `Add-WordContentControl` — Add content control (type)
- `Get-WordContentControl` — Get content control info
- `Set-WordContentControlProperties` — Set title, tag, locking, etc.
- `Remove-WordContentControl` — Delete content control
- `Get-WordContentControlList` — List all content controls
- `Set-WordContentControlDropdown` — Set dropdown/combo box entries
- `Get-WordContentControlValue` — Read the content value

### FieldOps.ps1 (6 functions)
- `Add-WordField` — Insert field code
- `Get-WordField` — Get field info
- `Remove-WordField` — Delete field
- `Update-WordFields` — Update all or specific fields
- `Get-WordFieldCode` — Read field code and result
- `Set-WordFieldToggle` — Toggle field code display

### HyperlinkOps.ps1 (4 functions)
- `Add-WordHyperlink` — Add hyperlink
- `Get-WordHyperlink` — Get hyperlink(s) info
- `Remove-WordHyperlink` — Remove hyperlink
- `Set-WordHyperlinkProperties` — Modify address, text, tooltip

### FindReplaceOps.ps1 (6 functions)
- `Find-WordText` — Find text in document or range
- `Set-WordReplace` — Find and replace text
- `Find-WordFormatting` — Find by formatting (font, style)
- `Get-WordSearchResults` — Get all matches with positions
- `Get-WordMatchCount` — Count occurrences of text
- `Find-WordTextAdvanced` — Find with wildcards, match case, etc.

### ExportOps.ps1 (6 functions)
- `Export-WordToPdf` — Export document to PDF
- `Export-WordToHtml` — Export to HTML
- `Export-WordToRtf` — Export to RTF
- `Export-WordToText` — Export to plain text
- `Export-WordRange` — Export a specific range
- `Convert-WordFormat` — SaveAs2 with format conversion

### PrintOps.ps1 (4 functions)
- `Set-WordPageSetupPrint` — Set print-specific page setup
- `Get-WordPageSetupPrint` — Get print page setup
- `Invoke-WordPrint` — Print the document
- `Get-WordPrintPreview` — Enter/exit print preview

### MetadataOps.ps1 (7 functions)
- `Get-WordDocumentProperty` — Read built-in or custom property
- `Set-WordDocumentProperty` — Set property value
- `Get-WordComment` — Get comments
- `Add-WordComment` — Add comment at range
- `Remove-WordComment` — Delete comment(s)
- `Get-WordStatistics` — Word/page/paragraph/character counts
- `Get-WordDocumentProtection` — Get protection type info

### RevisionOps.ps1 (6 functions)
- `Get-WordRevision` — Get revision(s) info
- `Invoke-WordAcceptRevision` — Accept specific revision(s)
- `Invoke-WordRejectRevision` — Reject specific revision(s)
- `Invoke-WordAcceptAllRevisions` — Accept all revisions
- `Invoke-WordRejectAllRevisions` — Reject all revisions
- `Set-WordTrackChanges` — Enable/disable track changes

### ListOps.ps1 (5 functions)
- `Get-WordList` — Get list info from paragraph(s)
- `Set-WordListFormat` — Apply bullet/number list
- `Remove-WordListFormat` — Remove list formatting
- `Get-WordListTemplate` — Get available list templates
- `Set-WordListLevel` — Set indent level / list level

### FootnoteEndnoteOps.ps1 (5 functions)
- `Add-WordFootnote` — Insert footnote at range
- `Get-WordFootnote` — Get footnote(s)
- `Remove-WordFootnote` — Delete footnote
- `Add-WordEndnote` — Insert endnote at range
- `Get-WordEndnote` — Get endnote(s)

### MailMergeOps.ps1 (7 functions)
- `Get-WordMailMergeInfo` — Get merge state and data source info
- `Set-WordMailMergeType` — Set main document type (letters, labels, etc.)
- `Open-WordMailMergeDataSource` — Attach data source
- `Add-WordMailMergeField` — Insert merge field
- `Invoke-WordMailMerge` — Execute the mail merge
- `Get-WordMailMergeFields` — List available merge fields
- `Set-WordMailMergePreview` — Toggle merge preview

### VbeOps.ps1 (7 functions)
- `Get-WordVbaCode` — Read VBA module code
- `Set-WordVbaCode` — Replace VBA module code
- `Add-WordVbaModule` — Add new VBA module
- `Remove-WordVbaModule` — Delete VBA module
- `Get-WordVbaModuleList` — List all VBA modules
- `Find-WordVbaCode` — Search across VBA code
- `Invoke-WordVbaMacro` — Run a VBA macro

### TocOps.ps1 (4 functions)
- `Add-WordTableOfContents` — Insert TOC
- `Update-WordTableOfContents` — Update TOC page numbers
- `Remove-WordTableOfContents` — Delete TOC
- `Get-WordTableOfContents` — Get TOC info

## Subagent Work Division

### Subagent A — Infrastructure + Core (Phase 1)
**Files**: Private/Session.ps1, Private/Utilities.ps1, WordPOSH.psm1, WordPOSH.psd1, Public/ApplicationOps.ps1, Public/DocumentOps.ps1
**Functions**: 11
**Rationale**: Establishes the foundation. All other subagents depend on this.

### Subagent B — Text & Content (Phase 2)
**Files**: TextOps.ps1, ParagraphOps.ps1, FindReplaceOps.ps1, StyleOps.ps1, FormattingOps.ps1, ListOps.ps1
**Functions**: 45
**Rationale**: Core text manipulation — the bread and butter of Word automation.

### Subagent C — Document Structure (Phase 3)
**Files**: TableOps.ps1, SectionOps.ps1, HeaderFooterOps.ps1, BookmarkOps.ps1, ContentControlOps.ps1, TocOps.ps1, FootnoteEndnoteOps.ps1
**Functions**: 43
**Rationale**: Structural elements that organize document content.

### Subagent D — Objects & Output (Phase 4)
**Files**: ShapeOps.ps1, ImageOps.ps1, FieldOps.ps1, HyperlinkOps.ps1, ExportOps.ps1, PrintOps.ps1
**Functions**: 34
**Rationale**: Visual objects and output operations.

### Subagent E — Advanced (Phase 5)
**Files**: MetadataOps.ps1, RevisionOps.ps1, MailMergeOps.ps1, VbeOps.ps1
**Functions**: 27
**Rationale**: Specialized operations requiring deeper COM knowledge.

### Subagent F — Tests + Agent Definition (Phase 6)
**Files**: All 26 .Tests.ps1 files, .agent.md
**Functions**: 0 (test infrastructure)
**Rationale**: Quality assurance and agent integration.

**Grand Total: 160 functions + 26 test files + 1 agent definition**
