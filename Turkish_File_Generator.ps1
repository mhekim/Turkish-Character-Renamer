<#
Turkish Character Renamer

Renames files and folders beneath a selected folder, converting Turkish
letters to US/ASCII equivalents. Names that are entirely uppercase are also
changed to first-letter-uppercase and remaining-letters-lowercase
(e.g. README.TXT -> Readme.txt). The selected root folder itself is not renamed.

Menu:
  1. Rename
  2. Revert (undo), using the log file in the root of the folder
  3. Exit

Every run writes ONE log file, Renamed_YYMMDD-HHMMSS.xlsx, in the root of the
selected folder. It holds who did it, the date and time, and three columns:
Renamed, Original name, New name. Keep these files: Revert needs them.
Excel is not needed to create or read them.

Usage:
  Right-click this file and choose "Run with PowerShell", or:
  .\Turkish-Character-Renamer.ps1 -Path "D:\My Documents"
#>

[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [string]$Path
)

$ErrorActionPreference = 'Stop'
$LogPattern = '^Renamed_\d{6}-\d{6}\.xlsx$'

# ---------------------------------------------------------------- Names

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

    if ($Name -cmatch '\p{Lu}' -and $Name -cnotmatch '\p{Ll}' -and $Name.Length -gt 1) {
        $Name = $Name.Substring(0, 1).ToUpperInvariant() + $Name.Substring(1).ToLowerInvariant()
    }

    return $Name
}

# All descendants, children before their parent folder. Symbolic links and
# junctions are neither entered nor renamed.
function Get-Descendants {
    param([Parameter(Mandatory)][string]$Folder)

    foreach ($child in Get-ChildItem -LiteralPath $Folder -Force) {
        if ($child.LinkType -in 'SymbolicLink', 'Junction') { continue }
        if ($child.PSIsContainer) { Get-Descendants -Folder $child.FullName }
        $child
    }
}

# Renames one item. A change of letter case only goes through a temporary name.
function Rename-One {
    param([string]$ItemPath, [string]$NewName)

    $oldName = [System.IO.Path]::GetFileName($ItemPath)
    if ($NewName -ine $oldName) {
        Rename-Item -LiteralPath $ItemPath -NewName $NewName
        return
    }

    $tempName = [guid]::NewGuid().ToString('N') + '.tmp'
    $tempPath = [System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName($ItemPath), $tempName)
    Rename-Item -LiteralPath $ItemPath -NewName $tempName
    try {
        Rename-Item -LiteralPath $tempPath -NewName $NewName
    }
    catch {
        Rename-Item -LiteralPath $tempPath -NewName $oldName
        throw
    }
}

# ---------------------------------------------------------------- Questions

function Read-YesNo {
    param([string]$Question)

    while ($true) {
        $answer = ([string](Read-Host "$Question (yes/no)")).Trim()
        if ($answer -in 'yes', 'y') { return $true }
        if ($answer -in 'no', 'n') { return $false }
        Write-Host 'Please type yes or no.' -ForegroundColor Yellow
    }
}

function Read-UserName {
    while ($true) {
        $name = ([string](Read-Host 'Who is doing this update? (your name)')).Trim()
        if ($name) { return $name }
        Write-Host 'A name is required for the log.' -ForegroundColor Yellow
    }
}

# ---------------------------------------------------------------- Log files

function New-LogPath {
    param([string]$Root)

    while ($true) {
        $logPath = [System.IO.Path]::Combine($Root, "Renamed_$(Get-Date -Format 'yyMMdd-HHmmss').xlsx")
        if (-not (Test-Path -LiteralPath $logPath)) { return $logPath }
        Start-Sleep -Seconds 1
    }
}

function Get-LogFiles {
    param([string]$Root)

    Get-ChildItem -LiteralPath $Root -File -Force |
        Where-Object { $_.Name -match $LogPattern } |
        Sort-Object -Property Name -Descending
}

# Writes a real .xlsx file without needing Excel.
function Write-Workbook {
    param([string]$FilePath, [object[]]$Rows, [int]$HeaderRow)

    Add-Type -AssemblyName System.IO.Compression

    $main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $sheet = New-Object System.Text.StringBuilder
    [void]$sheet.Append("<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><worksheet xmlns=`"$main`">")
    [void]$sheet.Append('<cols><col min="1" max="1" width="30" customWidth="1"/><col min="2" max="2" width="90" customWidth="1"/><col min="3" max="3" width="45" customWidth="1"/></cols><sheetData>')

    $rowNumber = 0
    foreach ($row in $Rows) {
        $rowNumber++
        $style = 0
        if ($rowNumber -eq $HeaderRow) { $style = 1 }
        [void]$sheet.Append("<row r=`"$rowNumber`">")
        for ($c = 0; $c -lt $row.Count; $c++) {
            $cell = [string][char](65 + $c) + $rowNumber
            $text = ([string]$row[$c]) -replace '[^\x09\x0A\x0D\x20-\uFFFD]', '?'
            $text = [System.Security.SecurityElement]::Escape($text)
            [void]$sheet.Append("<c r=`"$cell`" s=`"$style`" t=`"inlineStr`"><is><t xml:space=`"preserve`">$text</t></is></c>")
        }
        [void]$sheet.Append('</row>')
    }
    [void]$sheet.Append('</sheetData></worksheet>')

    $header = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    $rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $pkg = 'http://schemas.openxmlformats.org/package/2006'
    $type = 'application/vnd.openxmlformats-officedocument.spreadsheetml'

    $parts = [ordered]@{
        '[Content_Types].xml' = "$header<Types xmlns=`"$pkg/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Default Extension=`"xml`" ContentType=`"application/xml`"/><Override PartName=`"/xl/workbook.xml`" ContentType=`"$type.sheet.main+xml`"/><Override PartName=`"/xl/styles.xml`" ContentType=`"$type.styles+xml`"/><Override PartName=`"/xl/worksheets/sheet1.xml`" ContentType=`"$type.worksheet+xml`"/></Types>"
        '_rels/.rels' = "$header<Relationships xmlns=`"$pkg/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/officeDocument`" Target=`"xl/workbook.xml`"/></Relationships>"
        'xl/workbook.xml' = "$header<workbook xmlns=`"$main`" xmlns:r=`"$rel`"><sheets><sheet name=`"Log`" sheetId=`"1`" r:id=`"rId1`"/></sheets></workbook>"
        'xl/_rels/workbook.xml.rels' = "$header<Relationships xmlns=`"$pkg/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/worksheet`" Target=`"worksheets/sheet1.xml`"/><Relationship Id=`"rId2`" Type=`"$rel/styles`" Target=`"styles.xml`"/></Relationships>"
        'xl/styles.xml' = "$header<styleSheet xmlns=`"$main`"><fonts count=`"2`"><font><sz val=`"11`"/><name val=`"Calibri`"/></font><font><b/><sz val=`"11`"/><name val=`"Calibri`"/></font></fonts><fills count=`"2`"><fill><patternFill patternType=`"none`"/></fill><fill><patternFill patternType=`"gray125`"/></fill></fills><borders count=`"1`"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count=`"1`"><xf/></cellStyleXfs><cellXfs count=`"2`"><xf fontId=`"0`" xfId=`"0`"/><xf fontId=`"1`" xfId=`"0`" applyFont=`"1`"/></cellXfs></styleSheet>"
        'xl/worksheets/sheet1.xml' = $sheet.ToString()
    }

    $stream = [System.IO.File]::Open($FilePath, [System.IO.FileMode]::Create)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            $utf8 = New-Object System.Text.UTF8Encoding($false)
            foreach ($partName in $parts.Keys) {
                $writer = New-Object System.IO.StreamWriter($zip.CreateEntry($partName).Open(), $utf8)
                try { $writer.Write($parts[$partName]) }
                finally { $writer.Dispose() }
            }
        }
        finally { $zip.Dispose() }
    }
    finally { $stream.Dispose() }
}

function Save-Log {
    param([hashtable]$Log)

    $rows = New-Object System.Collections.Generic.List[object]
    $rows.Add([string[]]@('Action:', $Log.Action))
    $rows.Add([string[]]@('Done by:', $Log.DoneBy))
    $rows.Add([string[]]@('Date and time:', $Log.Time))
    $rows.Add([string[]]@('Folder:', $Log.Folder))
    $rows.Add([string[]]@('Result:', $Log.Result))
    $rows.Add([string[]]@('Reverted log:', $Log.Source))
    $rows.Add([string[]]@(''))
    $rows.Add([string[]]@('Renamed', 'Original name', 'New name'))
    foreach ($entry in $Log.Rows) {
        $rows.Add([string[]]@($entry.Status, $entry.OldPath, $entry.NewName))
    }

    $temp = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), [guid]::NewGuid().ToString('N'))
    Write-Workbook -FilePath $temp -Rows $rows.ToArray() -HeaderRow 8
    while ($true) {
        try {
            [System.IO.File]::Copy($temp, $Log.File, $true)
            break
        }
        catch [System.IO.IOException] {
            [void](Read-Host "Cannot save the log. Close $($Log.File) in Excel, then press Enter")
        }
    }
    Remove-Item -LiteralPath $temp -Force
}

# Reads a log, including one that was opened and saved again in Excel.
function Read-Log {
    param([string]$FilePath)

    Add-Type -AssemblyName System.IO.Compression

    $stream = New-Object System.IO.FileStream($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Read)
        try {
            $documents = @{}
            foreach ($partName in 'xl/sharedStrings.xml', 'xl/worksheets/sheet1.xml') {
                $part = $zip.GetEntry($partName)
                if ($null -eq $part) { continue }
                $document = New-Object System.Xml.XmlDocument
                $document.PreserveWhitespace = $true
                $partStream = $part.Open()
                try { $document.Load($partStream) }
                finally { $partStream.Dispose() }
                $documents[$partName] = $document
            }
        }
        finally { $zip.Dispose() }
    }
    finally { $stream.Dispose() }

    $shared = @()
    if ($documents.ContainsKey('xl/sharedStrings.xml')) {
        $shared = @($documents['xl/sharedStrings.xml'].GetElementsByTagName('si') | ForEach-Object { $_.InnerText })
    }

    $log = @{ File = $FilePath; Action = ''; DoneBy = ''; Time = ''; Folder = ''; Result = ''; Source = '' }
    $labels = @{ 'Action:' = 'Action'; 'Done by:' = 'DoneBy'; 'Date and time:' = 'Time'
                 'Folder:' = 'Folder'; 'Result:' = 'Result'; 'Reverted log:' = 'Source' }
    $entries = New-Object System.Collections.Generic.List[object]
    $inTable = $false

    foreach ($row in $documents['xl/worksheets/sheet1.xml'].GetElementsByTagName('row')) {
        $values = @('', '', '')
        foreach ($cell in $row.GetElementsByTagName('c')) {
            $column = [int][char]($cell.GetAttribute('r').Substring(0, 1)) - 65
            if ($column -gt 2) { continue }
            $text = $cell.InnerText.Trim("`r", "`n", "`t")
            if ($cell.GetAttribute('t') -eq 's') { $text = $shared[[int]$text] }
            $values[$column] = $text
        }

        if ($inTable) {
            if ($values[1]) {
                $entries.Add([PSCustomObject]@{ Status = $values[0]; OldPath = $values[1]; NewName = $values[2] })
            }
        }
        elseif ($values[1] -eq 'Original name') { $inTable = $true }
        elseif ($labels.ContainsKey($values[0])) { $log[$labels[$values[0]]] = $values[1] }
    }

    $log.Rows = $entries.ToArray()
    return $log
}

# The newest rename log that still has something to undo.
function Find-RevertableLog {
    param([string]$Root)

    $logs = @()
    foreach ($file in Get-LogFiles -Root $Root) {
        try { $logs += Read-Log -FilePath $file.FullName }
        catch { Write-Warning "Could not read log file $($file.Name): $($_.Exception.Message)" }
    }

    $alreadyReverted = @($logs |
        Where-Object { $_.Action -eq 'Revert' -and $_.Result -eq 'Complete' } |
        ForEach-Object { $_.Source })

    foreach ($log in $logs) {
        if ($log.Action -ne 'Rename') { continue }
        if ($alreadyReverted -contains [System.IO.Path]::GetFileName($log.File)) { continue }
        if (@($log.Rows | Where-Object { $_.Status -in 'RENAMED', 'PENDING' }).Count -gt 0) {
            return $log
        }
    }
}

# ---------------------------------------------------------------- Revert

function Invoke-Revert {
    param([string]$Root, [hashtable]$Source, [string]$DoneBy)

    $separators = [char[]]'\/'
    $loggedRoot = $Source.Folder.TrimEnd($separators)
    $toUndo = @($Source.Rows | Where-Object { $_.Status -in 'RENAMED', 'PENDING' })
    # Reverse order: parent folders are restored before the items inside them.
    [array]::Reverse($toUndo)

    $log = @{
        File = New-LogPath -Root $Root; Action = 'Revert'; DoneBy = $DoneBy
        Time = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'); Folder = $Root
        Result = 'In progress'; Source = [System.IO.Path]::GetFileName($Source.File); Rows = @()
    }
    # Make sure the log can be written before changing anything.
    Save-Log -Log $log

    $results = New-Object System.Collections.Generic.List[object]
    $problems = 0
    $finished = $false

    try {
        foreach ($entry in $toUndo) {
            $current = $entry.OldPath
            $status = ''
            $oldName = ''
            try {
                if (-not $entry.OldPath.StartsWith($loggedRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
                    throw 'The path in the log is outside the logged folder.'
                }
                $relative = $entry.OldPath.Substring($loggedRoot.Length).TrimStart($separators)
                if (($relative.Split($separators) -contains '..') -or $entry.NewName.IndexOfAny($separators) -ge 0 -or $entry.NewName -in '', '.', '..') {
                    throw 'The log row is not valid.'
                }

                $original = [System.IO.Path]::Combine($Root, $relative)
                $oldName = [System.IO.Path]::GetFileName($original)
                $parent = [System.IO.Path]::GetDirectoryName($original)
                $current = [System.IO.Path]::Combine($parent, $entry.NewName)

                if (Test-Path -LiteralPath $current) {
                    if ($entry.NewName -ine $oldName -and (Test-Path -LiteralPath $original)) {
                        $status = 'SKIPPED (original name is taken)'
                        $problems++
                    }
                    else {
                        Rename-One -ItemPath $current -NewName $oldName
                        $status = 'REVERTED'
                    }
                }
                elseif (Test-Path -LiteralPath $original) {
                    $status = 'NOT CHANGED (already original)'
                }
                else {
                    $status = 'FAILED (item not found)'
                    $problems++
                }
            }
            catch {
                $status = "FAILED ($($_.Exception.Message))"
                $problems++
            }

            Write-Host "$status`: $current -> $oldName"
            $results.Add([PSCustomObject]@{ Status = $status; OldPath = $current; NewName = $oldName })
        }
        $finished = $true
    }
    finally {
        $log.Rows = $results.ToArray()
        if (-not $finished) { $log.Result = 'Interrupted' }
        elseif ($problems -gt 0) { $log.Result = 'Completed with problems' }
        else { $log.Result = 'Complete' }
        Save-Log -Log $log
    }

    Write-Host "`nRevert finished. Problems: $problems" -ForegroundColor Cyan
    Write-Host "Updated log: $($log.File)" -ForegroundColor Green
}

# ---------------------------------------------------------------- Rename

function Invoke-Rename {
    param([string]$Root)

    $doneBy = Read-UserName
    Write-Host 'Scanning files and folders...' -ForegroundColor Gray

    $entries = New-Object System.Collections.Generic.List[object]
    $claimed = @{}
    foreach ($item in Get-Descendants -Folder $Root) {
        if ($item.Name -match $LogPattern -or $item.Name.StartsWith('~$')) { continue }
        $newName = Convert-TurkishCharacters -Name $item.Name
        if ($newName -ceq $item.Name) { continue }

        $newPath = [System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName($item.FullName), $newName)
        $status = 'WILL RENAME'
        if ($newName -ine $item.Name -and ((Test-Path -LiteralPath $newPath) -or $claimed.ContainsKey($newPath))) {
            $status = 'SKIPPED (new name already taken)'
        }
        else { $claimed[$newPath] = $true }

        $entries.Add([PSCustomObject]@{ Status = $status; OldPath = $item.FullName; NewName = $newName })
    }

    if ($entries.Count -eq 0) {
        Write-Host "`nNothing to rename." -ForegroundColor Green
        return
    }

    $log = @{
        File = New-LogPath -Root $Root; Action = 'Rename'; DoneBy = $doneBy
        Time = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'); Folder = $Root
        Result = 'Preview only - nothing changed'; Source = ''; Rows = $entries.ToArray()
    }
    Save-Log -Log $log

    Write-Host "`n$($entries.Count) item(s) found. Preview saved to: $($log.File)" -ForegroundColor Yellow
    try { Invoke-Item -LiteralPath $log.File }
    catch { Write-Host 'Please open the preview file yourself.' -ForegroundColor Yellow }

    Write-Host ''
    if (-not (Read-YesNo -Question 'Do you have a backup of this folder?')) {
        Write-Host 'Please make a backup first. No files or folders were changed.' -ForegroundColor Red
        return
    }
    if (-not (Read-YesNo -Question 'Did you review the Excel file?')) {
        Write-Host 'Please review it first. No files or folders were changed.' -ForegroundColor Red
        return
    }

    foreach ($entry in $entries) {
        if ($entry.Status -eq 'WILL RENAME') { $entry.Status = 'PENDING' }
    }
    # Saved before renaming, so Revert still works if the run is cut short.
    $log.Time = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $log.Result = 'In progress'
    Save-Log -Log $log

    $renamed = 0
    $problems = 0
    $finished = $false

    try {
        foreach ($entry in $entries) {
            if ($entry.Status -ne 'PENDING') { $problems++; continue }
            $newPath = [System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName($entry.OldPath), $entry.NewName)
            try {
                if ($entry.NewName -ine [System.IO.Path]::GetFileName($entry.OldPath) -and (Test-Path -LiteralPath $newPath)) {
                    $entry.Status = 'SKIPPED (new name already taken)'
                    $problems++
                }
                else {
                    Rename-One -ItemPath $entry.OldPath -NewName $entry.NewName
                    $entry.Status = 'RENAMED'
                    $renamed++
                }
            }
            catch {
                $entry.Status = "FAILED ($($_.Exception.Message))"
                $problems++
            }
            Write-Host "$($entry.Status): $($entry.OldPath) -> $($entry.NewName)"
        }
        $finished = $true
    }
    finally {
        if (-not $finished) { $log.Result = 'Interrupted' }
        elseif ($problems -gt 0) { $log.Result = 'Completed with problems' }
        else { $log.Result = 'Complete' }
        Save-Log -Log $log
    }

    Write-Host "`nRenamed: $renamed | Skipped or failed: $problems" -ForegroundColor Cyan
    Write-Host "Log file: $($log.File)" -ForegroundColor Green

    if ($renamed -eq 0) { return }

    Write-Host "`nYour files are updated. Please check the files." -ForegroundColor Cyan
    if (Read-YesNo -Question 'Do you want to revert the changes?') {
        Invoke-Revert -Root $Root -Source (Read-Log -FilePath $log.File) -DoneBy $doneBy
    }
}

# ---------------------------------------------------------------- Menu

$exitCode = 0

try {
    Write-Host "`nTurkish Character Renamer" -ForegroundColor Cyan
    if ([string]::IsNullOrWhiteSpace($Path)) {
        Write-Host 'Enter the folder to process, or press Enter to use the current folder.'
        # "Copy as path" in Explorer adds quotes.
        $Path = ([string](Read-Host 'Folder path')).Trim().Trim('"')
        if ([string]::IsNullOrWhiteSpace($Path)) { $Path = (Get-Location).Path }
    }

    $root = (Resolve-Path -LiteralPath $Path).ProviderPath
    if (-not (Test-Path -LiteralPath $root -PathType Container)) {
        throw "The path is not a folder: $root"
    }

    while ($true) {
        Write-Host "`nSelected folder: $root" -ForegroundColor Cyan
        $logFiles = @(Get-LogFiles -Root $root)
        if ($logFiles.Count -gt 0) {
            Write-Host "Log files found: $($logFiles.Count) (latest: $($logFiles[0].Name))" -ForegroundColor Green
        }
        else {
            Write-Host 'No log file found in this folder.' -ForegroundColor Yellow
        }
        Write-Host '  1. Rename files and folders'
        Write-Host '  2. Revert (undo) using the log file'
        Write-Host '  3. Exit'
        $choice = ([string](Read-Host 'Choose 1, 2 or 3')).Trim()

        try {
            if ($choice -eq '1') {
                Invoke-Rename -Root $root
            }
            elseif ($choice -eq '2') {
                if (@(Get-LogFiles -Root $root).Count -eq 0) {
                    Write-Host "`nTo revert, the script needs the log file (Renamed_YYMMDD-HHMMSS.xlsx) in the root of the folder: $root" -ForegroundColor Red
                    continue
                }
                $source = Find-RevertableLog -Root $root
                if ($null -eq $source) {
                    Write-Host "`nNothing to revert: no readable log has renamed items that are still to be undone." -ForegroundColor Yellow
                    continue
                }
                $count = @($source.Rows | Where-Object { $_.Status -in 'RENAMED', 'PENDING' }).Count
                Write-Host "`nLog: $([System.IO.Path]::GetFileName($source.File))"
                Write-Host "Done by $($source.DoneBy) on $($source.Time), $count item(s)."
                if (Read-YesNo -Question 'Revert these changes?') {
                    Invoke-Revert -Root $root -Source $source -DoneBy (Read-UserName)
                }
            }
            elseif ($choice -eq '3') {
                break
            }
        }
        catch {
            Write-Host "`nERROR: $($_.Exception.Message)" -ForegroundColor Red
        }
    }
}
catch {
    Write-Host "`nERROR: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host 'Press Enter to close.' -ForegroundColor Gray
    [void](Read-Host)
    $exitCode = 1
}

exit $exitCode
