@{
    RootModule        = 'WordPOSH.psm1'
    ModuleVersion     = '1.0.0'
    GUID                 = '9d4e7a13-6c8b-4f21-a35e-81b2c90e4d77'
    Author            = 'WordPOSH'
    Description       = 'PowerShell Word Document Automation via COM — 160 functions for document, text, paragraph, table, style, formatting, section, header/footer, bookmark, shape, image, content control, field, hyperlink, find/replace, export, print, metadata, revision, list, footnote/endnote, mail merge, VBE, and TOC operations'
    PowerShellVersion = '5.1'

    FunctionsToExport = @(
        # Application (3)
        'Get-WordApplicationInfo'
        'Set-WordOption'
        'Get-WordTip'

        # Document (8)
        'Open-WordDocument'
        'New-WordDocument'
        'Save-WordDocument'
        'Close-WordDocument'
        'Get-WordDocumentInfo'
        'Copy-WordDocument'
        'Convert-WordDocument'
        'Repair-WordDocument'

        # Text (10)
        'Get-WordText'
        'Set-WordText'
        'Add-WordText'
        'Get-WordParagraphText'
        'Get-WordSentence'
        'Get-WordWordList'
        'Get-WordCharacter'
        'Get-WordRange'
        'Set-WordRange'
        'Get-WordContentText'

        # Paragraph (8)
        'Get-WordParagraph'
        'New-WordParagraph'
        'Remove-WordParagraph'
        'Format-WordParagraph'
        'Set-WordParagraphStyle'
        'Get-WordParagraphFormat'
        'Set-WordParagraphIndent'
        'Set-WordParagraphSpacing'

        # Table (10)
        'Add-WordTable'
        'Get-WordTable'
        'Get-WordTableCell'
        'Set-WordTableCell'
        'Format-WordTableCell'
        'Format-WordTable'
        'Add-WordTableRow'
        'Remove-WordTableRow'
        'Add-WordTableColumn'
        'Remove-WordTableColumn'

        # Style (6)
        'Get-WordStyle'
        'Get-WordStyleList'
        'Set-WordStyle'
        'New-WordStyle'
        'Set-WordApplyStyle'
        'Copy-WordStyle'

        # Formatting (10)
        'Set-WordFont'
        'Get-WordFont'
        'Set-WordHighlight'
        'Set-WordBorders'
        'Set-WordShading'
        'Set-WordPageColor'
        'Set-WordTextCase'
        'Clear-WordFormatting'
        'Set-WordColumns'
        'Set-WordTextDirection'

        # Section (6)
        'Get-WordSection'
        'New-WordSectionBreak'
        'Set-WordSectionFormat'
        'Get-WordPageSetup'
        'Set-WordPageSetup'
        'Set-WordOrientation'

        # HeaderFooter (6)
        'Get-WordHeaderFooter'
        'Set-WordHeaderText'
        'Set-WordFooterText'
        'Set-WordPageNumbers'
        'Set-WordHeaderFooterLink'
        'Get-WordHeaderFooterInfo'

        # Bookmark (5)
        'Get-WordBookmark'
        'New-WordBookmark'
        'Remove-WordBookmark'
        'Get-WordBookmarkText'
        'Set-WordBookmarkText'

        # Shape (8)
        'Add-WordShape'
        'Add-WordTextBox'
        'Get-WordShape'
        'Get-WordShapeList'
        'Remove-WordShape'
        'Set-WordShapeProperties'
        'Set-WordShapePosition'
        'Set-WordShapeZOrder'

        # Image (6)
        'Add-WordInlinePicture'
        'Add-WordFloatingPicture'
        'Get-WordImage'
        'Set-WordImageProperties'
        'Remove-WordImage'
        'Set-WordImageSize'

        # ContentControl (7)
        'Add-WordContentControl'
        'Get-WordContentControl'
        'Set-WordContentControlProperties'
        'Remove-WordContentControl'
        'Get-WordContentControlList'
        'Set-WordContentControlDropdown'
        'Get-WordContentControlValue'

        # Field (6)
        'Add-WordField'
        'Get-WordField'
        'Remove-WordField'
        'Update-WordFields'
        'Get-WordFieldCode'
        'Set-WordFieldToggle'

        # Hyperlink (4)
        'Add-WordHyperlink'
        'Get-WordHyperlink'
        'Remove-WordHyperlink'
        'Set-WordHyperlinkProperties'

        # FindReplace (6)
        'Find-WordText'
        'Set-WordReplace'
        'Find-WordFormatting'
        'Get-WordSearchResults'
        'Get-WordMatchCount'
        'Find-WordTextAdvanced'

        # Export (6)
        'Export-WordToPdf'
        'Export-WordToHtml'
        'Export-WordToRtf'
        'Export-WordToText'
        'Export-WordRange'
        'Convert-WordFormat'

        # Print (4)
        'Set-WordPageSetupPrint'
        'Get-WordPageSetupPrint'
        'Invoke-WordPrint'
        'Get-WordPrintPreview'

        # Metadata (7)
        'Get-WordDocumentProperty'
        'Set-WordDocumentProperty'
        'Get-WordComment'
        'Add-WordComment'
        'Remove-WordComment'
        'Get-WordStatistics'
        'Get-WordDocumentProtection'

        # Revision (6)
        'Get-WordRevision'
        'Invoke-WordAcceptRevision'
        'Invoke-WordRejectRevision'
        'Invoke-WordAcceptAllRevisions'
        'Invoke-WordRejectAllRevisions'
        'Set-WordTrackChanges'

        # List (5)
        'Get-WordList'
        'Set-WordListFormat'
        'Remove-WordListFormat'
        'Get-WordListTemplate'
        'Set-WordListLevel'

        # FootnoteEndnote (5)
        'Add-WordFootnote'
        'Get-WordFootnote'
        'Remove-WordFootnote'
        'Add-WordEndnote'
        'Get-WordEndnote'

        # MailMerge (7)
        'Get-WordMailMergeInfo'
        'Set-WordMailMergeType'
        'Open-WordMailMergeDataSource'
        'Add-WordMailMergeField'
        'Invoke-WordMailMerge'
        'Get-WordMailMergeFields'
        'Set-WordMailMergePreview'

        # VBE (7)
        'Get-WordVbaCode'
        'Set-WordVbaCode'
        'Add-WordVbaModule'
        'Remove-WordVbaModule'
        'Get-WordVbaModuleList'
        'Find-WordVbaCode'
        'Invoke-WordVbaMacro'

        # TOC (4)
        'Add-WordTableOfContents'
        'Update-WordTableOfContents'
        'Remove-WordTableOfContents'
        'Get-WordTableOfContents'
    )

    CmdletsToExport   = @()
    VariablesToExport  = @()
    AliasesToExport    = @()
}
