# MSWord-CLI-Agent

> **Automate Microsoft Word from plain English inside VS Code — no MCP server, no Python, no extra processes.**

![Platform: Windows](https://img.shields.io/badge/platform-Windows-blue?logo=windows)
![PowerShell: 5.1+](https://img.shields.io/badge/PowerShell-5.1%2B-blue?logo=powershell)
![VS Code](https://img.shields.io/badge/VS%20Code-GitHub%20Copilot%20Chat-blueviolet?logo=visual-studio-code)
![Functions: 160+](https://img.shields.io/badge/functions-160%2B-brightgreen)
![Module Version](https://img.shields.io/badge/version-1.0.0-orange)
![License: MIT](https://img.shields.io/badge/license-MIT-green)

## What is this?

**MSWord-CLI-Agent** is a VS Code agent (powered by GitHub Copilot Chat) that lets you talk to Microsoft Word in plain language. You describe what you want and the agent translates it into PowerShell commands that manipulate your `.docx` / `.docm` documents live via COM — no manual VBA editing required.

```text
You:   "Open my report, add a title page, and export it to PDF"
Agent: → Open-WordDocument → Add-WordText → Export-WordToPdf → confirms success
```

The **WordPOSH** module (included) is a comprehensive PowerShell interface to the Word Object Model, providing **160+ public functions** across 25 categories covering documents, text, paragraphs, tables, styles, formatting, sections, headers/footers, bookmarks, shapes, images, content controls, fields, find/replace, export, print, metadata, track changes, mail merge, VBA, and more.

## How it works

```text
VS Code Copilot Chat (agent mode)
        │
        ▼
  word-dev agent (.md instructions)
        │  describes which PowerShell command to run
        ▼
  WordPOSH module  (imported in the VS Code terminal)
        │  COM calls via Word Object Model
        ▼
  Microsoft Word (.docx / .docm / .doc / .rtf)
```

- **No separate server** — the module runs directly in the VS Code integrated terminal.
- **No Python / Node** — pure PowerShell 5.1+ on Windows.
- **Full COM access** — everything you can do from VBA, you can do from the agent.
- **-WhatIf / -Confirm** — all state-changing functions support PowerShell's standard risk-mitigation flags.
- **Pester tests** — 26 test files cover every public command group.

## Prerequisites

| Requirement | Details |
|---|---|
| **OS** | Windows 10 / 11 (COM automation is Windows-only) |
| **Microsoft Word** | Word 2016, 2019, 2021, or Microsoft 365 (desktop) |
| **PowerShell** | 5.1 (Windows PowerShell) **or** PowerShell 7+ |
| **VS Code** | Latest stable, with the **GitHub Copilot Chat** extension |
| **Copilot** | An active GitHub Copilot subscription |

## Setup

### 1 — Clone the repo

```powershell
git clone https://github.com/jcolozzi/MSWord-CLI-Agent.git
```

### 2 — Install the agent instructions

Choose **one** of the following:

#### Option A — User-level (available in every workspace)

Copy the `.agent.md` file from the repo root to:
```
C:\Users\%USERNAME%\AppData\Roaming\Code\User\prompts\
```

#### Option B — Workspace-level (scoped to this project)

Copy the `.agent.md` file into a `.github\agents\` folder in your workspace root. VS Code automatically detects any `.md` files in that folder as custom agents.

> [!NOTE]
> VS Code detects any `.md` files in the `.github/agents/` folder of your workspace as custom agents.

### 3 — Update the module path inside the agent file

Open the `.agent.md` file and replace the placeholder path with the actual path to `WordPOSH.psd1` on your machine:

```powershell
# Before
Import-Module "C:\path\to\WordPOSH\WordPOSH.psd1"

# After (example)
Import-Module "C:\Projects\MSWord-agent\WordPOSH\WordPOSH.psd1"
```

### 4 — Select the agent and start prompting

In VS Code Copilot Chat, click the agent picker and choose **word-dev**. Open (or have the agent open) a `.docx` or `.docm` file, then start describing what you want.

## Usage examples

| Prompt | Functions called |
|---|---|
| "Create a new Word document" | `New-WordDocument` |
| "Open my report and show info" | `Open-WordDocument`, `Get-WordDocumentInfo` |
| "Add a heading paragraph with 'Introduction'" | `New-WordParagraph`, `Set-WordParagraphStyle` |
| "Make all headings bold and blue" | `Find-WordFormatting`, `Set-WordFont` |
| "Insert a 3x4 table at the end" | `Add-WordTable` |
| "Add a bookmark called 'summary'" | `New-WordBookmark` |
| "Find and replace 'old' with 'new'" | `Set-WordReplace` |
| "Export to PDF" | `Export-WordToPdf` |
| "Add a header with the title" | `Set-WordHeaderText` |
| "Insert a page break" | `New-WordSectionBreak` |
| "Accept all tracked changes" | `Invoke-WordAcceptAllRevisions` |
| "Run a mail merge with data from Excel" | `Open-WordMailMergeDataSource`, `Invoke-WordMailMerge` |
| "Add a table of contents" | `Add-WordTableOfContents` |
| "Insert a footnote at the cursor" | `Add-WordFootnote` |

## Project structure

```text
MSWord-agent/
├── WordPOSH/                    # PowerShell module (the engine)
│   ├── WordPOSH.psd1           # Module manifest (v1.0.0, PS 5.1+, Desktop + Core)
│   ├── WordPOSH.psm1           # Module loader
│   ├── Public/                  # 25 files — one per command category
│   │   ├── ApplicationOps.ps1
│   │   ├── DocumentOps.ps1
│   │   ├── TextOps.ps1
│   │   ├── ParagraphOps.ps1
│   │   └── ...
│   └── Private/                 # Internal helpers (COM session, error formatting, etc.)
├── Tests/                       # Pester test suite — 26 test files
│   ├── WordPOSH.Module.Tests.ps1
│   ├── DocumentOps.Tests.ps1
│   └── ...
├── .agent.md                    # Agent instructions (the Copilot Chat prompt)
└── README.md
```

## Running the tests

```powershell
# From the repo root
Invoke-Pester .\Tests\ -Output Detailed
```

> Requires [Pester](https://github.com/pester/Pester) 5.x: `Install-Module Pester -MinimumVersion 5.0 -Force`

## Function reference

<details>
<summary><strong>View all 160+ public functions</strong></summary>

| Category | Functions |
|---|---|
| **Application** | `Get-WordApplication`, `Set-WordApplication`, `Get-WordTips` |
| **Document** | `Open-WordDocument`, `New-WordDocument`, `Save-WordDocument`, `Close-WordDocument`, `Get-WordDocumentInfo`, `Copy-WordDocument`, `Convert-WordDocument`, `Repair-WordDocument` |
| **Text** | `Get-WordText`, `Set-WordText`, `Add-WordText`, `Get-WordRange`, `Get-WordSentence`, `Get-WordWord`, `Get-WordCharacter`, `New-WordRange`, `Set-WordRangeText`, `Get-WordSelection` |
| **Paragraph** | `Get-WordParagraph`, `New-WordParagraph`, `Remove-WordParagraph`, `Set-WordParagraphStyle`, `Set-WordParagraphFormat`, `Set-WordParagraphIndent`, `Set-WordParagraphSpacing`, `Get-WordParagraphInfo` |
| **Table** | `Add-WordTable`, `Get-WordTable`, `Get-WordTableCell`, `Set-WordTableCell`, `Add-WordTableRow`, `Add-WordTableColumn`, `Remove-WordTableRow`, `Remove-WordTableColumn`, `Set-WordTableStyle`, `Format-WordTableCell` |
| **Style** | `Get-WordStyle`, `Set-WordStyle`, `New-WordStyle`, `Apply-WordStyle`, `Get-WordStyleList`, `Set-WordDefaultStyle` |
| **Formatting** | `Set-WordFont`, `Set-WordBorder`, `Set-WordShading`, `Set-WordHighlight`, `Set-WordPageColor`, `Get-WordFont`, `Get-WordBorder`, `Reset-WordFormatting`, `Find-WordFormatting`, `Set-WordCharacterFormat` |
| **Section** | `Get-WordSection`, `New-WordSectionBreak`, `Set-WordPageSetup`, `Get-WordPageSetup`, `Set-WordOrientation`, `Set-WordMargins` |
| **Header/Footer** | `Get-WordHeaderText`, `Set-WordHeaderText`, `Get-WordFooterText`, `Set-WordFooterText`, `Add-WordPageNumber`, `Remove-WordPageNumber` |
| **Bookmark** | `Get-WordBookmark`, `New-WordBookmark`, `Remove-WordBookmark`, `Set-WordBookmarkText`, `Get-WordBookmarkList` |
| **Shape** | `Add-WordShape`, `Get-WordShape`, `Remove-WordShape`, `Set-WordShapePosition`, `Set-WordShapeSize`, `Set-WordShapeZOrder`, `Add-WordTextBox`, `Set-WordShapeFormat` |
| **Image** | `Add-WordInlineImage`, `Add-WordFloatingImage`, `Get-WordImage`, `Set-WordImageSize`, `Remove-WordImage`, `Set-WordImageFormat` |
| **Content Control** | `Add-WordContentControl`, `Get-WordContentControl`, `Set-WordContentControl`, `Remove-WordContentControl`, `Add-WordDropdownOption`, `Set-WordCheckboxValue`, `Set-WordDatePickerValue` |
| **Field** | `Add-WordField`, `Get-WordField`, `Update-WordField`, `Remove-WordField`, `Toggle-WordFieldCode`, `Update-WordAllFields` |
| **Hyperlink** | `Add-WordHyperlink`, `Get-WordHyperlink`, `Remove-WordHyperlink`, `Set-WordHyperlink` |
| **Find/Replace** | `Find-WordText`, `Set-WordReplace`, `Find-WordWildcard`, `Find-WordAndFormat`, `Get-WordFindResult`, `Set-WordReplaceAll` |
| **Export** | `Export-WordToPdf`, `Export-WordToHtml`, `Export-WordToRtf`, `Export-WordToText`, `Export-WordRange`, `Export-WordSlide` |
| **Print** | `Get-WordPrintSetup`, `Set-WordPrintSetup`, `Invoke-WordPrint`, `Get-WordPageCount` |
| **Metadata** | `Get-WordProperty`, `Set-WordProperty`, `Get-WordComment`, `Add-WordComment`, `Remove-WordComment`, `Get-WordStatistics`, `Get-WordWordCount` |
| **Revision** | `Get-WordRevision`, `Invoke-WordAcceptRevision`, `Invoke-WordRejectRevision`, `Invoke-WordAcceptAllRevisions`, `Invoke-WordRejectAllRevisions`, `Set-WordTrackChanges` |
| **List** | `Set-WordBulletList`, `Set-WordNumberList`, `Set-WordOutlineList`, `Get-WordListFormat`, `Remove-WordList` |
| **Footnote/Endnote** | `Add-WordFootnote`, `Get-WordFootnote`, `Remove-WordFootnote`, `Add-WordEndnote`, `Get-WordEndnote` |
| **Mail Merge** | `Open-WordMailMergeDataSource`, `Get-WordMailMergeField`, `Add-WordMailMergeField`, `Set-WordMailMergeField`, `Invoke-WordMailMerge`, `Get-WordMailMergeStatus`, `Close-WordMailMerge` |
| **VBE** | `Get-WordVbaCode`, `Set-WordVbaCode`, `Add-WordVbaModule`, `Remove-WordVbaModule`, `Invoke-WordVbaMacro`, `Get-WordVbaReference`, `Add-WordVbaReference` |
| **TOC** | `Add-WordTableOfContents`, `Update-WordTableOfContents`, `Remove-WordTableOfContents`, `Get-WordTableOfContents` |

</details>

All state-changing functions support `-WhatIf` and `-Confirm` via PowerShell's standard `ShouldProcess` mechanism.

## Contributing

Pull requests are welcome. For significant changes, open an issue first to discuss what you would like to change. Please include or update Pester tests for any new or modified functions.

## Credits

- PowerShell port and VS Code agent integration: WordPOSH

## License

[MIT](LICENSE) © 2026 WordPOSH
