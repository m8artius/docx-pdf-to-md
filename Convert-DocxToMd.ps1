<#
.SYNOPSIS
    Converts .docx files to clean Markdown: strips hyperlink URLs, removes images,
    and applies case-aware keyword replacements.

.DESCRIPTION
    Owns a fixed folder structure next to the script:

        input\    drop .docx files here (a file picker offers to copy them in if empty)
        output\   .md files land here, never overwritten
        logs\     one timestamped log per run

    Conversion is done by pandoc. Images are dropped entirely (no media files are
    written to disk), hyperlinks keep their text but lose the URL, tracked changes
    are accepted, and comments, footnotes and document metadata are removed.

.PARAMETER Root
    Workspace folder. Defaults to the folder containing this script.

.PARAMETER ReplacementsPath
    Path to the keyword mapping file. Defaults to <Root>\replacements.json.

.PARAMETER NoPrompt
    Never show dialogs. Use for scheduled/unattended runs.

.PARAMETER KeepFootnotes
    Keep footnotes and endnotes instead of removing them.

.PARAMETER StripBareUrls
    Also remove bare URLs typed as plain text (off by default).

.PARAMETER PandocTimeoutSec
    Maximum seconds one document may spend inside pandoc before it is stopped and the file
    marked as failed (default 120). The rest of the batch continues.

.PARAMETER Version
    Print the script version and exit.

.EXAMPLE
    .\Convert-DocxToMd.ps1

.EXAMPLE
    .\Convert-DocxToMd.ps1 -NoPrompt -Verbose

.NOTES
    Requires PowerShell 7+ and pandoc, plus DocToMd.Common.ps1 next to this script.
    Install commands and version history: README.md.
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [string] $Root,
    [string] $ReplacementsPath,
    [switch] $NoPrompt,
    [switch] $KeepFootnotes,
    [switch] $StripBareUrls,
    [ValidateRange(1, 3600)]
    [int] $PandocTimeoutSec = 120,
    [switch] $Version
)

if ($PSVersionTable.PSVersion.Major -lt 7) {
    Write-Host "PowerShell 7 or later is required. Install it with:`n  winget install --id Microsoft.PowerShell`nthen run this script with pwsh, not powershell." -ForegroundColor Red
    exit 1
}

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:ScriptVersion = '1.5'

if ($Version) {
    Write-Host ('Convert-DocxToMd {0}' -f $script:ScriptVersion)
    exit 0
}

. (Join-Path $PSScriptRoot 'DocToMd.Common.ps1')

#region Helpers

function Get-InputDocuments {
    param([Parameter(Mandatory)][string] $InputFolder)
    Get-ChildItem -LiteralPath $InputFolder -Filter '*.docx' -File |
        Where-Object { $_.Name -notlike '~$*' } |
        Sort-Object Name
}

#endregion

#region Conversion

function Convert-OneDocument {
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)][System.IO.FileInfo] $File,
        [Parameter(Mandatory)][string] $OutputFolder,
        [Parameter(Mandatory)][AllowEmptyCollection()][psobject[]] $Rules
    )

    $temp = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), "docx2md-$([guid]::NewGuid()).md")
    try {
        $markdown = Invoke-Pandoc -DocxPath $File.FullName -OutFile $temp -TimeoutSec $PandocTimeoutSec
    }
    finally {
        if (Test-Path -LiteralPath $temp) {
            Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue -WhatIf:$false
        }
    }

    $result = Invoke-MarkdownPipeline -Markdown $markdown -Rules $Rules

    $target = Join-Path $OutputFolder ($File.BaseName + '.md')
    if ($PSCmdlet.ShouldProcess($target, 'Write Markdown')) {
        $target = Write-MarkdownAtomic -Folder $OutputFolder -BaseName $File.BaseName -Text $result.Text
    }

    return [pscustomobject]@{
        Source        = $File.FullName
        Target        = $target
        Images        = $result.Images
        Links         = $result.Links
        Footnotes     = $result.Footnotes
        Anchors       = $result.Anchors
        Tables        = $result.Tables
        Headers       = $result.Headers
        Html          = $result.Html
        KeywordCounts = $result.KeywordCounts
    }
}

#endregion

#region Main

$script:LogPath = $null

if (-not $Root) {
    $Root = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
}
$resolved = Resolve-Path -LiteralPath $Root -ErrorAction SilentlyContinue
if ($resolved) { $Root = $resolved.Path }

$folders = Initialize-Workspace -Path $Root
$script:LogPath = Join-Path $folders.Logs ('convert-{0}.log' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))

# Retention: keep the newest 30 run logs (names sort chronologically thanks to the timestamp).
Get-ChildItem -LiteralPath $folders.Logs -Filter 'convert-*.log' -File |
    Sort-Object Name -Descending |
    Select-Object -Skip 29 |
    Remove-Item -Force -WhatIf:$false -Confirm:$false -ErrorAction SilentlyContinue

Write-Host ''
Write-Host ('Convert-DocxToMd v{0}' -f $script:ScriptVersion) -ForegroundColor Cyan
Write-Host ('-' * 60) -ForegroundColor DarkGray
Write-Log -Level INFO -NoConsole ('Version   : {0}' -f $script:ScriptVersion)
Write-Log -Level INFO -NoConsole ('PowerShell: {0}' -f $PSVersionTable.PSVersion)
Write-Log -Level INFO -NoConsole ("Workspace : {0}" -f $folders.Root)

try {
    $script:PandocPath = Get-PandocPath
    Write-Log -Level INFO -NoConsole ('pandoc    : {0}' -f $script:PandocPath)

    if (-not $ReplacementsPath) { $ReplacementsPath = Join-Path $folders.Root 'replacements.json' }
    $rules = @(Import-ReplacementRule -Path $ReplacementsPath)
    Write-Host ('Rules     : {0} keyword replacement(s)' -f $rules.Count) -ForegroundColor Gray
    Write-Log -Level INFO -NoConsole ('Rules     : {0} from {1}' -f $rules.Count, $ReplacementsPath)

    $documents = @(Get-InputDocuments -InputFolder $folders.Input)

    if ($documents.Count -eq 0) {
        if ($NoPrompt) {
            Write-Log -Level WARN ('No .docx files found in "{0}". Add files and run again.' -f $folders.Input)
            exit 0
        }
        $copied = @(Request-InputFiles -InputFolder $folders.Input -Extension '.docx' -Kind 'Word documents' -Title 'Convert docx to Markdown')
        if ($copied.Count -eq 0) {
            Write-Log -Level WARN ('Nothing selected. Put your .docx files in "{0}" and run again.' -f $folders.Input)
            exit 0
        }
        $documents = @(Get-InputDocuments -InputFolder $folders.Input)
    }

    Write-Host ('Documents : {0}' -f $documents.Count) -ForegroundColor Gray
    Write-Host ('-' * 60) -ForegroundColor DarkGray

    $ok = 0; $failed = 0
    $totals = [ordered]@{ Images = 0; Links = 0; Footnotes = 0; Keywords = 0; Anchors = 0; Tables = 0; Html = 0 }

    foreach ($doc in $documents) {
        try {
            $result = Convert-OneDocument -File $doc -OutputFolder $folders.Output -Rules $rules

            $keywordHits = 0
            foreach ($v in $result.KeywordCounts.Values) { $keywordHits += $v }
            $totals.Images    += $result.Images
            $totals.Links     += $result.Links
            $totals.Footnotes += $result.Footnotes
            $totals.Keywords  += $keywordHits
            $totals.Anchors   += $result.Anchors
            $totals.Tables    += $result.Tables
            $totals.Html      += $result.Html
            $ok++

            $detail = 'links {0}, images {1}, footnotes {2}, anchors {3}, html tables {4}, html tags {5}, keywords {6}' -f
                $result.Links, $result.Images, $result.Footnotes, $result.Anchors, $result.Tables, $result.Html, $keywordHits
            Write-Host ('  OK    {0}' -f $doc.Name) -ForegroundColor Green -NoNewline
            Write-Host ('  ->  output\{0}  ({1})' -f (Split-Path $result.Target -Leaf), $detail) -ForegroundColor DarkGray

            Write-Log -Level OK -NoConsole ('{0} -> {1} | {2}' -f $doc.Name, (Split-Path $result.Target -Leaf), $detail)
            foreach ($pair in $result.KeywordCounts.GetEnumerator()) {
                Write-Log -Level INFO -NoConsole ('    keyword "{0}" replaced {1}x' -f $pair.Key, $pair.Value)
            }
        }
        catch {
            $failed++
            Write-Host ('  FAIL  {0}' -f $doc.Name) -ForegroundColor Red -NoNewline
            Write-Host ('  {0}' -f $_.Exception.Message) -ForegroundColor DarkGray
            Write-Log -Level ERROR -NoConsole ('{0} : {1}' -f $doc.Name, $_.Exception.Message)
        }
    }

    Write-Host ('-' * 60) -ForegroundColor DarkGray
    Write-Host ('Converted {0} of {1} document(s){2}' -f $ok, $documents.Count,
        $(if ($failed) { " - $failed failed" } else { '' })) -ForegroundColor $(if ($failed) { 'Yellow' } else { 'Green' })
    Write-Host ('Removed {0} link URL(s), {1} image(s), {2} footnote(s), {3} anchor(s)' -f
        $totals.Links, $totals.Images, $totals.Footnotes, $totals.Anchors) -ForegroundColor Gray
    Write-Host ('Converted {0} HTML table(s), unwrapped {1} HTML tag(s); replaced {2} keyword occurrence(s)' -f
        $totals.Tables, $totals.Html, $totals.Keywords) -ForegroundColor Gray
    Write-Host ('Output    : {0}' -f $folders.Output) -ForegroundColor Gray
    Write-Host ('Log       : {0}' -f $script:LogPath) -ForegroundColor DarkGray
    Write-Host ''

    Write-Log -Level INFO -NoConsole ('Done. ok={0} failed={1} links={2} images={3} footnotes={4} anchors={5} tables={6} html={7} keywords={8}' -f
        $ok, $failed, $totals.Links, $totals.Images, $totals.Footnotes, $totals.Anchors, $totals.Tables, $totals.Html, $totals.Keywords)

    exit $(if ($failed) { 1 } else { 0 })
}
catch {
    Write-Host ''
    Write-Host $_.Exception.Message -ForegroundColor Red
    Write-Log -Level ERROR -NoConsole ('Fatal: {0}' -f $_.Exception.ToString())
    exit 1
}

#endregion
