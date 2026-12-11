<#
Turkish Character Renamer

Renames files and folders beneath a selected folder, converting Turkish
letters to US/ASCII equivalents. Names that are entirely uppercase are also
changed to first-letter-uppercase and remaining-letters-lowercase
(e.g. README.TXT -> Readme.txt). The selected root folder itself is not renamed.

Usage:
  1. Right-click this file and choose "Run with PowerShell", or run it from PowerShell.
  2. Enter a folder path when prompted (press Enter to use the current folder).
  3. Review the preview and confirm before changes are made.

You can also pass a folder directly:
  .\Turkish-Character-Renamer.ps1 -Path "D:\My Documents"
#>

[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [string]$Path
)

$ErrorActionPreference = 'Stop'

function Convert-TurkishCharacters {
    param([Parameter(Mandatory)][string]$Name)

    # Character codes keep this file pure ASCII, so it works regardless of how
    # it is saved. Order: c, C, g, G, dotless i, dotted I, o, O, s, S, u, U.
    $from = [char[]](0x00E7, 0x00C7, 0x011F, 0x011E, 0x0131, 0x0130,
                     0x00F6, 0x00D6, 0x015F, 0x015E, 0x00FC, 0x00DC)
    $to = [char[]]'cCgGiIoOsSuU'

    for ($i = 0; $i -lt $from.Length; $i++) {
        $Name = $Name.Replace($from[$i], $to[$i])
    }

    # If the complete name is uppercase, keep the first character and lowercase
    # the rest. This runs after Turkish-character conversion.
    if ($Name -cmatch '\p{Lu}' -and $Name -cnotmatch '\p{Ll}' -and $Name.Length -gt 1) {
        $Name = $Name.Substring(0, 1).ToUpperInvariant() + $Name.Substring(1).ToLowerInvariant()
    }

    return $Name
}

# Returns all descendants, children before their parent folder. Symbolic links
# and junctions are neither entered nor renamed.
function Get-Descendants {
    param([Parameter(Mandatory)][string]$Folder)

    foreach ($child in Get-ChildItem -LiteralPath $Folder -Force) {
        if ($child.LinkType -in 'SymbolicLink', 'Junction') { continue }
        if ($child.PSIsContainer) { Get-Descendants -Folder $child.FullName }
        $child
    }
}

$exitCode = 0

try {
    if ([string]::IsNullOrWhiteSpace($Path)) {
        Write-Host ''
        Write-Host 'Turkish Character Renamer' -ForegroundColor Cyan
        Write-Host 'Enter the folder to process, or press Enter to use the current folder.'
        $Path = Read-Host 'Folder path'
        # "Copy as path" in Explorer adds quotes.
        $Path = $Path.Trim().Trim('"')
        if ([string]::IsNullOrWhiteSpace($Path)) {
            $Path = (Get-Location).Path
        }
    }

    $root = (Resolve-Path -LiteralPath $Path).ProviderPath
    if (-not (Test-Path -LiteralPath $root -PathType Container)) {
        throw "The path is not a folder: $root"
    }

    Write-Host "`nSelected folder: $root" -ForegroundColor Cyan
    Write-Host 'Scanning files and folders...' -ForegroundColor Gray

    $changes = @()
    foreach ($item in Get-Descendants -Folder $root) {
        $newName = Convert-TurkishCharacters -Name $item.Name
        if ($newName -cne $item.Name) {
            $parent = Split-Path -Path $item.FullName -Parent
            $changes += [PSCustomObject]@{
                OldPath = $item.FullName
                OldName = $item.Name
                NewName = $newName
                NewPath = Join-Path -Path $parent -ChildPath $newName
            }
        }
    }

    if ($changes.Count -eq 0) {
        Write-Host "`nNothing to rename." -ForegroundColor Green
        return
    }

    Write-Host "`nPreview: $($changes.Count) item(s) will be renamed:`n" -ForegroundColor Yellow
    foreach ($change in $changes) {
        Write-Host "OLD: $($change.OldPath)"
        Write-Host "NEW: $($change.NewPath)`n" -ForegroundColor Green
    }

    $confirmation = Read-Host 'Proceed with these changes? Type YES to continue'
    if ($confirmation -cne 'YES') {
        Write-Host 'Cancelled. No files or folders were changed.' -ForegroundColor Yellow
        return
    }

    $renamed = 0
    $skipped = 0
    $failed = 0

    foreach ($change in $changes) {
        try {
            if ($change.NewName -ieq $change.OldName) {
                # Only the letter case differs. Windows treats both names as the
                # same, so go through a temporary name.
                $tempName = [guid]::NewGuid().ToString('N') + '.tmp'
                $tempPath = Join-Path -Path (Split-Path -Path $change.OldPath -Parent) -ChildPath $tempName
                Rename-Item -LiteralPath $change.OldPath -NewName $tempName
                try {
                    Rename-Item -LiteralPath $tempPath -NewName $change.NewName
                }
                catch {
                    Rename-Item -LiteralPath $tempPath -NewName $change.OldName
                    throw
                }
            }
            elseif (Test-Path -LiteralPath $change.NewPath) {
                Write-Warning "SKIPPED (destination already exists): $($change.NewPath)"
                $skipped++
                continue
            }
            else {
                Rename-Item -LiteralPath $change.OldPath -NewName $change.NewName
            }

            Write-Host "RENAMED: $($change.OldPath) -> $($change.NewName)" -ForegroundColor Green
            $renamed++
        }
        catch {
            Write-Error "FAILED: $($change.OldPath) - $($_.Exception.Message)" -ErrorAction Continue
            $failed++
        }
    }

    Write-Host "`nFinished." -ForegroundColor Cyan
    Write-Host "Renamed: $renamed | Skipped: $skipped | Failed: $failed"
}
catch {
    Write-Host "`nERROR: $($_.Exception.Message)" -ForegroundColor Red
    $exitCode = 1
}
finally {
    # Runs on every path, so the window stays open long enough to read.
    Write-Host "`nPress Enter to close." -ForegroundColor Gray
    [void](Read-Host)
}

exit $exitCode
