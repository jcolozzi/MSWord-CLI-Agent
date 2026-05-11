---
description: "Use when the user mentions Word documents (.docx/.docm/.doc/.rtf), WordPOSH, PowerShell COM automation for Word, or asks to create/edit/format documents."
---
# WordPOSH Module

When working with Microsoft Word documents, import the PowerShell module:

```powershell
Import-Module "K:\Workgrp\PERSONAL SHARE\Colozzi\Access Agent\MSWord-agent\WordPOSH\WordPOSH.psd1" -Force
```

This module provides 160+ PowerShell functions for full Word document automation via COM. Use `-AsJson` on any function for structured output. The `@word-dev` agent has the complete function reference.

## Error Handling

If the module fails to import, follow these steps in order:

### Step 1: Verify Module Path
Confirm the path exists and is syntactically correct. Verify the current user has accessible permissions.
- **If this fails:** Proceed to Step 2.

### Step 2: Check File Exists
Verify WordPOSH.psd1 file exists at the specified location.
- **If file is missing:** Check the path with your system administrator.
- **If file exists:** Proceed to Step 3.

### Step 3: Verify Dependencies & Permissions
Check for missing dependencies and verify sufficient permissions are granted.
- **If dependencies are missing:** Install required components.
- **If permissions are insufficient:** Request elevated access.
- **If both are OK:** Proceed to Step 4.

### Step 4: Check Execution Policy
Ensure PowerShell execution policy allows module loading.
- **If policy blocks execution:** Run `Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser`
- **If policy is acceptable:** Proceed to troubleshooting below.

**If Issue Persists**
Consult the system administrator or refer to the WordPOSH documentation for advanced troubleshooting.
