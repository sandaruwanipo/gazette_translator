# Paths are supplied by the local helper, never interpreted as commands.
$InputPath = $env:NIPO_WORD_INPUT
$OutputPath = $env:NIPO_WORD_OUTPUT
if ([string]::IsNullOrEmpty($InputPath) -or [string]::IsNullOrEmpty($OutputPath)) {
    throw "Input/output paths were not supplied."
}
$ErrorActionPreference = "Stop"
$word = $null
$doc = $null
$previousLinks = $null
$previousSecurity = $null
$failed = $false

try {
    # Use a dedicated automation instance rather than attaching to open Word.
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $previousSecurity = $word.AutomationSecurity
    $word.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
    $previousLinks = $word.Options.UpdateLinksAtOpen
    $word.Options.UpdateLinksAtOpen = $false
    # ConfirmConversions=false, ReadOnly=true, AddToRecentFiles=false.
    $doc = $word.Documents.Open($InputPath, $false, $true, $false)
    # 16 = wdFormatDocumentDefault (ordinary .docx, not macro-enabled).
    $doc.SaveAs2($OutputPath, 16)
}
catch {
    $failed = $true
    Write-Error -ErrorAction Continue "Microsoft Word conversion failed."
}
finally {
    if ($null -ne $doc) {
        try { $doc.Close(0) } catch {}
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($doc) } catch {}
    }
    if ($null -ne $word) {
        if ($null -ne $previousLinks) {
            try { $word.Options.UpdateLinksAtOpen = $previousLinks } catch {}
        }
        if ($null -ne $previousSecurity) {
            try { $word.AutomationSecurity = $previousSecurity } catch {}
        }
        try { $word.Quit(0) } catch {}
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($word) } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
if ($failed) { exit 1 }
