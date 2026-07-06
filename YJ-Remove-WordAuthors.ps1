<#
.SYNOPSIS
Removes author(s) information from DOCX and RTF files.

.DESCRIPTION
Removes document authors and anonymises authors in comments and tracked changes.
Comments and tracked changes are preserved, however, without names.

.PARAMETER Folder
Folder containing the DOC(X) and RTF files.

.PARAMETER Recurse
Also processes files in subfolders.

.PARAMETER Backup
Creates a .bak copy before changing each file.

.PARAMETER Confirm
Asks for confirmation before processing each file.

.PARAMETER Verbose
Shows details on the changes per file.

.PARAMETER WhatIf
Shows changes without commiting them.

.EXAMPLE
.\Remove-WordAuthors.ps1 -Folder ".\relative\path\to\folder"

.EXAMPLE
.\Remove-WordAuthors.ps1 -Folder "C:\full\path\to\folder" -Recurse -Backup

.EXAMPLE
.\Remove-WordAuthors.ps1 -Folder ".\relative\path\to\folder" -Recurse -WhatIf -Verbose
Shows what would be processed without changing files in details.

## AGPL 3.0 Yves Jeanrenaud, 2026.
# https://github.com/yjeanrenaud/yj_removeAuthorNames_RTF_DOC_DOCX
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $true)]
    [ValidateScript({
        Test-Path -LiteralPath $_ -PathType Container
    })]
    [string]$Folder,

    [switch]$Recurse,

    [switch]$Backup
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

# Microsoft Word constants
$wdDoNotSaveChanges = 0
$wdRDIRemovePersonalInformation = 4

function New-AdjacentTempPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    $directory = [System.IO.Path]::GetDirectoryName($Path)
    $tempName = [System.IO.Path]::GetRandomFileName()

    return [System.IO.Path]::Combine(
        $directory,
        $tempName
    )
}

function Remove-DocxPropertyAuthors {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    $tempPath = New-AdjacentTempPath -Path $Path

    $stream = $null
    $zip = $null
    $reader = $null
    $writer = $null
    $outputStream = $null

    $changed = $false

    try {
        Copy-Item `
            -LiteralPath $Path `
            -Destination $tempPath `
            -Force

        [System.IO.File]::SetAttributes(
            $tempPath,
            [System.IO.FileAttributes]::Normal
        )

        try {
            $stream = [System.IO.File]::Open(
                $tempPath,
                [System.IO.FileMode]::Open,
                [System.IO.FileAccess]::ReadWrite,
                [System.IO.FileShare]::None
            )

            $zip = [System.IO.Compression.ZipArchive]::new(
                $stream,
                [System.IO.Compression.ZipArchiveMode]::Update,
                $false
            )

            $entry = $zip.GetEntry("docProps/core.xml")

            if ($null -ne $entry) {
                $reader = [System.IO.StreamReader]::new(
                    $entry.Open(),
                    [System.Text.Encoding]::UTF8,
                    $true
                )

                $xmlText = $reader.ReadToEnd()

                $reader.Dispose()
                $reader = $null

                [xml]$xml = $xmlText

                $namespaceManager =
                    [System.Xml.XmlNamespaceManager]::new(
                        $xml.NameTable
                    )

                $namespaceManager.AddNamespace(
                    "cp",
                    "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
                )

                $namespaceManager.AddNamespace(
                    "dc",
                    "http://purl.org/dc/elements/1.1/"
                )

                $nodes = @(
                    $xml.SelectNodes(
                        "/cp:coreProperties/dc:creator | " +
                        "/cp:coreProperties/cp:lastModifiedBy",
                        $namespaceManager
                    )
                )

                if ($nodes.Count -gt 0) {
                    foreach ($node in $nodes) {
                        [void]$node.ParentNode.RemoveChild($node)
                    }

                    $entry.Delete()

                    $newEntry = $zip.CreateEntry(
                        "docProps/core.xml",
                        [System.IO.Compression.CompressionLevel]::Optimal
                    )

                    $outputStream = $newEntry.Open()

                    $settings =
                        [System.Xml.XmlWriterSettings]::new()

                    $settings.Encoding =
                        [System.Text.UTF8Encoding]::new($false)

                    $settings.Indent = $false
                    $settings.CloseOutput = $false

                    $writer =
                        [System.Xml.XmlWriter]::Create(
                            $outputStream,
                            $settings
                        )

                    $xml.Save($writer)
                    $writer.Flush()

                    $writer.Dispose()
                    $writer = $null

                    $outputStream.Dispose()
                    $outputStream = $null

                    $changed = $true
                }
            }
        }
        finally {
            if ($null -ne $writer) {
                $writer.Dispose()
            }

            if ($null -ne $outputStream) {
                $outputStream.Dispose()
            }

            if ($null -ne $reader) {
                $reader.Dispose()
            }

            if ($null -ne $zip) {
                $zip.Dispose()
            }

            if ($null -ne $stream) {
                $stream.Dispose()
            }
        }

        if ($changed) {
            Copy-Item `
                -LiteralPath $tempPath `
                -Destination $Path `
                -Force
        }
    }
    finally {
        if (Test-Path -LiteralPath $tempPath) {
            Remove-Item `
                -LiteralPath $tempPath `
                -Force
        }
    }

    return $changed
}

function Get-RtfGroupEnd {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Text,

        [Parameter(Mandatory = $true)]
        [int]$Start
    )

    $depth = 0

    for (
        $index = $Start
        $index -lt $Text.Length
        $index++
    ) {
        $character = $Text[$index]

        if ($character -eq '\') {
            if (($index + 1) -lt $Text.Length) {
                $nextCharacter = $Text[$index + 1]

                if (
                    ($nextCharacter -eq '\') -or
                    ($nextCharacter -eq '{') -or
                    ($nextCharacter -eq '}')
                ) {
                    $index++
                    continue
                }
            }
        }

        if ($character -eq '{') {
            $depth++
        }
        elseif ($character -eq '}') {
            $depth--

            if ($depth -eq 0) {
                return ($index + 1)
            }
        }
    }

    return -1
}

function Remove-RtfPropertyAuthors {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    # ISO-8859-1 keeps a one-to-one mapping between
    # characters and the original RTF bytes.
    $encoding =
        [System.Text.Encoding]::GetEncoding(28591)

    $bytes = [System.IO.File]::ReadAllBytes($Path)
    $text = $encoding.GetString($bytes)

    # Removes the RTF document-property groups:
    # {\author ...}
    # {\operator ...}
    $pattern =
        '\{\s*\\(?:author|operator)(?=[^A-Za-z])'

    $matches =
        [System.Text.RegularExpressions.Regex]::Matches(
            $text,
            $pattern,
            [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
        )

    if ($matches.Count -eq 0) {
        return $false
    }

    $ranges =
        New-Object "System.Collections.Generic.List[object]"

    $coveredUntil = -1

    foreach ($match in $matches) {
        if ($match.Index -lt $coveredUntil) {
            continue
        }

        $end = Get-RtfGroupEnd `
            -Text $text `
            -Start $match.Index

        if ($end -lt 0) {
            throw (
                "Malformed RTF metadata group in file: {0}" `
                -f $Path
            )
        }

        $range = [PSCustomObject]@{
            Start = [int]$match.Index
            End   = [int]$end
        }

        [void]$ranges.Add($range)
        $coveredUntil = $end
    }

    if ($ranges.Count -eq 0) {
        return $false
    }

    $builder = [System.Text.StringBuilder]::new()
    $position = 0

    foreach ($range in $ranges) {
        [void]$builder.Append(
            $text.Substring(
                $position,
                $range.Start - $position
            )
        )

        $position = $range.End
    }

    [void]$builder.Append(
        $text.Substring($position)
    )

    $newBytes = $encoding.GetBytes(
        $builder.ToString()
    )

    $tempPath = New-AdjacentTempPath -Path $Path

    try {
        [System.IO.File]::WriteAllBytes(
            $tempPath,
            $newBytes
        )

        Copy-Item `
            -LiteralPath $tempPath `
            -Destination $Path `
            -Force
    }
    finally {
        if (Test-Path -LiteralPath $tempPath) {
            Remove-Item `
                -LiteralPath $tempPath `
                -Force
        }
    }

    return $true
}

function Close-WordDocument {
    param(
        $Document
    )

    if ($null -eq $Document) {
        return
    }

    try {
        $Document.Close($wdDoNotSaveChanges)
    }
    catch {
        Write-Verbose (
            "Could not close Word document: {0}" `
            -f $_.Exception.Message
        )
    }

    try {
        [void][System.Runtime.InteropServices.Marshal]::
            FinalReleaseComObject($Document)
    }
    catch {
    }
}

$files = @(
    Get-ChildItem `
        -LiteralPath $Folder `
        -File `
        -Recurse:$Recurse |
    Where-Object {
        (
            $_.Extension.ToLowerInvariant() -in @(
                ".docx",
				".doc",
                ".rtf"
            )
        ) -and
        (-not $_.Name.StartsWith('~$'))
    }
)

if ($files.Count -eq 0) {
    Write-Host "No DOC(X) or RTF files found."
    exit
}

$word = $null

try {
    try {
        $word = New-Object -ComObject Word.Application
    }
    catch {
        throw (
            "Microsoft Word could not be started. " +
            "The desktop version of Word must be installed. " +
            $_.Exception.Message
        )
    }

    $word.Visible = $false
    $word.DisplayAlerts = 0

    foreach ($file in $files) {
        $document = $null

        try {
            if (-not $PSCmdlet.ShouldProcess(
                $file.FullName,
                "Remove and anonymize author information"
            )) {
                continue
            }

            if ($Backup) {
                Copy-Item `
                    -LiteralPath $file.FullName `
                    -Destination ($file.FullName + ".bak") `
                    -Force
            }

            # Open the file in Word so Word can anonymize
            # comment and revision authors safely.
            $document = $word.Documents.Open(
                $file.FullName,
                $false,
                $false,
                $false
            )

            # On save, Word removes user information from
            # comments, revisions and document properties.
            $document.RemovePersonalInformation = $true

            # Also request immediate removal of personal
            # information. Value 4 is:
            # wdRDIRemovePersonalInformation
            try {
                $document.RemoveDocumentInformation(
                    $wdRDIRemovePersonalInformation
                )
            }
            catch {
                # RemovePersonalInformation plus Save is the
                # fallback if this method is unavailable for
                # a particular document or Word version.
                Write-Verbose (
                    "RemoveDocumentInformation failed for {0}: {1}" `
                    -f $file.FullName,
                    $_.Exception.Message
                )
            }

            $document.Save()

            Close-WordDocument -Document $document
            $document = $null

            # Word may recreate Author or Last saved by while
            # saving. Remove those properties directly after
            # Word has closed the file.
            switch ($file.Extension.ToLowerInvariant()) {
                ".docx" {
                    [void](Remove-DocxPropertyAuthors `
                        -Path $file.FullName)
                }
                ".doc" {
                    [void](Remove-DocxPropertyAuthors `
                        -Path $file.FullName)
                }
                ".rtf" {
                    [void](Remove-RtfPropertyAuthors `
                        -Path $file.FullName)
                }
            }

            Write-Host (
                "Cleaned: {0}" -f $file.FullName
            )
        }
        catch {
            Write-Warning (
                "Failed: {0}: {1}" -f `
                $file.FullName,
                $_.Exception.Message
            )
        }
        finally {
            if ($null -ne $document) {
                Close-WordDocument -Document $document
                $document = $null
            }
        }
    }
}
finally {
    if ($null -ne $word) {
        try {
            $word.Quit()
        }
        catch {
        }

        try {
            [void][System.Runtime.InteropServices.Marshal]::
                FinalReleaseComObject($word)
        }
        catch {
        }
    }

    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
