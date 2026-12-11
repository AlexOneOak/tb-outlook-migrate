#requires -Version 5.1
<#
.SYNOPSIS
Preview or import a limited set of Thunderbird filters into Exchange Online.
.DESCRIPTION
Supported: enabled type=17 filters, one Move to folder action, sender ends-with,
contains, is, subject contains, homogeneous OR and representable AND conditions.
Splits OR across condition types. Existing rules are never changed.
Exports a local CSV report of pending rules (including their original conditions).
Exchange matches address text, not exact suffixes. @domain and .domain are
used to approximate domain/subdomain matching. Unsupported filters are skipped.
No changes are made without -Apply. Connect to Exchange Online first for
-CheckExchange or -Apply. Existing named rules are not modified.
V4 decodes literal ampersands in IMAP paths (&-). The optional
-FixSeeedCondition switch changes only the specified Seeed AND condition to OR.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)] [string]$Path,
    [string]$Mailbox = 'alex@oneoakdesign.com',
    [switch]$CheckExchange,
    [switch]$Apply,
    [switch]$FixSeeedCondition,
    [string]$ReportPath = ".\PendingThunderbirdRules.csv",
    [ValidateRange(1,2147483647)] [int]$Limit = 2147483647
)
$ErrorActionPreference = 'Stop'
if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw 'Path must identify the msgFilterRules.dat file, not a directory.' }

# Preserve repeated keys (such as multiple actions) rather than silently
# overwriting them. Only recognize the documented subset of this file format.
$records = New-Object 'System.Collections.Generic.List[object]'
$current = $null
foreach ($line in [System.IO.File]::ReadAllLines((Resolve-Path -LiteralPath $Path).ProviderPath, [System.Text.Encoding]::UTF8)) {
    if ($line -match '^\s*name="(.*)"\s*$') {
        if ($null -ne $current) { $records.Add($current) }
        $current = @{ name = @($Matches[1]) }
    } elseif ($null -ne $current -and $line -match '^\s*([A-Za-z][A-Za-z0-9]*)="(.*)"\s*$') {
        $key = $Matches[1]; $value = $Matches[2]
        if ($current.ContainsKey($key)) { $current[$key] += $value }
        else { $current[$key] = @($value) }
    } elseif ($null -ne $current -and $line.Trim().Length -gt 0) {
        $current['_unparsed'] = @('yes')
    }
}
if ($null -ne $current) { $records.Add($current) }
if ($records.Count -eq 0) { throw 'No Thunderbird filters found.' }

$conditionPattern = '\G\s*(AND|OR)\s+\((from|subject),([^,()]+),([^()]+)\)'
$domainPattern = '^[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?(?:\.[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?)+$'
$addressPattern = '^[A-Za-z0-9.!#$%&''*+/=?^_`{|}~-]+@' + $domainPattern.Substring(1)
$required = @('name','enabled','type','action','actionValue','condition')
$allowed = $required + @('description')
$existing = @(); $folders = @()
if ($CheckExchange -or $Apply) {
    $folders = @(Get-EXOMailboxFolderStatistics -Identity $Mailbox -ErrorAction Stop | ForEach-Object { $_.FolderPath })
    $existing = @(Get-InboxRule -Mailbox $Mailbox -ErrorAction Stop)
}
$existingNames = @($existing | ForEach-Object { $_.Name })
$sourceNames = @($records | ForEach-Object { [string]$_.name[0] })
$dupes = @($sourceNames | Group-Object | Where-Object Count -gt 1 | ForEach-Object Name)
function New-PlanRow {
    param($Record, [string]$Name, [int]$SourceIndex, [string]$FolderPath, [hashtable]$Conditions, [string]$Status, [string]$Reason)
    [pscustomobject]@{
        Name = $Name; SourceName = [string]$Record.name[0]; SourceIndex = $SourceIndex
        FolderPath = $FolderPath; Status = $Status; Reason = $Reason
        OriginalCondition = [string]($Record.condition -join ' | ')
        OriginalDestination = [string]($Record.actionValue -join ' | ')
        Conditions = $Conditions
        SenderTerms = @($Conditions['FromAddressContainsWords']) -join ', '
        ExactSenders = @($Conditions['From']) -join ', '
        SubjectTerms = @($Conditions['SubjectContainsWords']) -join ', '
    }
}
$plan = @(for ($i = 0; $i -lt $records.Count; $i++) {
    $record = $records[$i]; $name = [string]$record.name[0]; $folderPath = ''
    # Original V1/V2 rules use the exact source name. Do not reinterpret them.
    if ($name -in $existingNames) { continue }
    try {
        if ($name -in $dupes) { throw 'Duplicate Thunderbird rule name' }
        foreach ($key in $record.Keys) { if ($key -notin $allowed) { throw "Unsupported field: $key" } }
        foreach ($key in $required) {
            if (-not $record.ContainsKey($key) -or @($record[$key]).Count -ne 1) { throw "Expected exactly one $key field" }
        }
        if ($name -match '[\\"]' -or [string]::IsNullOrWhiteSpace($name)) { throw 'Unsupported escaped or empty rule name' }
        if ($record.enabled[0] -ne 'yes') { throw 'Disabled in Thunderbird' }
        if ($record.type[0] -ne '17') { throw "Unsupported filter type: $($record.type[0])" }
        if ($record.action[0] -ne 'Move to folder') { throw 'Unsupported action' }
        $url = [string]$record.actionValue[0]
        if ($url -notmatch '^imap://[^/]+/(.+)$') { throw 'Destination is not a supported IMAP URL' }
        $segments = @(foreach ($segment in ($Matches[1] -split '/')) {
            # IMAP modified UTF-7 escapes a literal ampersand as &-.
            # Decode this escape after URL decoding; other encodings are unchanged.
            $decoded = [Uri]::UnescapeDataString($segment).Replace('&-','&')
            if ([string]::IsNullOrWhiteSpace($decoded) -or $decoded -match '[/\\]') { throw 'Ambiguous destination folder name' }
            $decoded
        })
        $folderPath = '/' + ($segments -join '/')
        $condition = [string]$record.condition[0]
        # Opt-in correction of the specific impossible Seeed suffix conjunction.
        # The original condition remains unchanged in the source and CSV report.
        if ($FixSeeedCondition -and $condition -eq 'AND (from,ends with,seeed.cc) AND (from,ends with,seeedstudio.com)') {
            Write-Host "Using OR instead of AND for: $name"
            $condition = 'OR (from,ends with,seeed.cc) OR (from,ends with,seeedstudio.com)'
        }
        if ($condition -match 'reply-to') { throw 'Reply-To condition requires manual review; no exact inbox-rule equivalent' }
        $parts = [regex]::Matches($condition, $conditionPattern, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        if ($parts.Count -eq 0 -or $parts[$parts.Count - 1].Index + $parts[$parts.Count - 1].Length -ne $condition.TrimEnd().Length) { throw 'Unsupported condition syntax' }
        $logic = @($parts | ForEach-Object { $_.Groups[1].Value.ToUpperInvariant() } | Select-Object -Unique)
        if ($logic.Count -ne 1) { throw 'Mixed AND and OR requires manual review' }
        $clauses = @(foreach ($part in $parts) {
            $field = $part.Groups[2].Value.ToLowerInvariant(); $op = $part.Groups[3].Value.ToLowerInvariant()
            $value = $part.Groups[4].Value
            if ([string]::IsNullOrWhiteSpace($value) -or $value -match '[\\"\r\n]') { throw 'Unsupported empty or escaped condition value' }
            $parameter = ''; $terms = @()
            if ($field -eq 'from' -and $op -eq 'is') {
                if ($value -notmatch $addressPattern) { throw "Unsupported exact sender: $value" }
                $parameter = 'From'; $terms = @($value)
            } elseif ($field -eq 'from' -and $op -eq 'contains') {
                $parameter = 'FromAddressContainsWords'; $terms = @($value)
            } elseif ($field -eq 'from' -and $op -eq 'ends with') {
                $parameter = 'FromAddressContainsWords'
                if ($value -match $domainPattern) { $terms = @("@$value", ".$value") }
                elseif (($value.StartsWith('@') -or $value.StartsWith('.')) -and $value.Substring(1) -match $domainPattern) { $terms = @($value) }
                elseif ($value -match $addressPattern) { $terms = @($value) }
                else { throw "Unsupported domain: $value" }
            } elseif ($field -eq 'subject' -and $op -eq 'contains') {
                $parameter = 'SubjectContainsWords'; $terms = @($value)
            } else { throw "Unsupported condition: $field,$op" }
            [pscustomobject]@{ Parameter = $parameter; Terms = $terms }
        })
        $groups = @($clauses | Group-Object Parameter)
        $variants = New-Object 'System.Collections.Generic.List[object]'
        if ($logic[0] -eq 'AND') {
            $map = @{}
            foreach ($group in $groups) {
                # Multiple values of one Exchange parameter are OR, not AND.
                if ($group.Count -gt 1) { throw "Multiple AND conditions of type $($group.Name) require manual review" }
                $terms = @($group.Group[0].Terms | Select-Object -Unique)
                if (($terms -join ',').Length -gt 255) { throw 'AND condition exceeds conservative term budget' }
                $map[$group.Name] = [string[]]$terms
            }
            $variants.Add($map)
        } else {
            foreach ($group in $groups) {
                $terms = @($group.Group | ForEach-Object { $_.Terms } | Select-Object -Unique)
                # Conservative 255-character budget per group; split OR safely.
                $chunk = @()
                foreach ($term in $terms) {
                    if ($term.Length -gt 255) { throw 'Individual condition exceeds conservative term budget' }
                    if ($chunk.Count -gt 0 -and (($chunk + $term) -join ',').Length -gt 255) {
                        $map = @{}; $map[$group.Name] = [string[]]$chunk; $variants.Add($map); $chunk = @()
                    }
                    $chunk += $term
                }
                if ($chunk.Count -gt 0) { $map = @{}; $map[$group.Name] = [string[]]$chunk; $variants.Add($map) }
            }
        }
        if ($variants.Count -eq 0) { throw 'No conditions to import' }
        if (($CheckExchange -or $Apply) -and $folderPath -notin $folders) { throw 'Exact destination folder not found in Exchange' }
        $variantNames = @(for ($j=0; $j -lt $variants.Count; $j++) {
            if ($variants.Count -eq 1) { $name }
            else { '{0} [TB {1}/{2}]' -f $name, ($j+1), $variants.Count }
        })
        if ($variants.Count -gt 1 -and @($variantNames | Where-Object { $_ -in $sourceNames }).Count -gt 0) { throw 'Generated name conflicts with an original rule name' }
        for ($j=0; $j -lt $variants.Count; $j++) {
            $variantName = $variantNames[$j]
            if ($variantName -in $existingNames) { continue }
            New-PlanRow $record $variantName $i $folderPath $variants[$j] 'Ready' ''
        }
    } catch {
        New-PlanRow $record $name $i $folderPath @{} 'Skipped' $_.Exception.Message
    }
})
# Guard against generated-name collisions across source records.
foreach ($group in @($plan | Group-Object Name | Where-Object Count -gt 1)) {
    foreach ($row in $group.Group) { $row.Status = 'Skipped'; $row.Reason = 'Generated rule name collision' }
}
$columns = @('Name','SourceName','SourceIndex','Status','Reason','OriginalCondition','OriginalDestination','FolderPath','SenderTerms','ExactSenders','SubjectTerms')
if ($plan.Count -gt 0) { $plan | Select-Object -Property $columns | Export-Csv -LiteralPath $ReportPath -NoTypeInformation -Encoding UTF8 }
else { ('"' + ($columns -join '","') + '"') | Set-Content -LiteralPath $ReportPath -Encoding UTF8 }
Write-Host "Local pending-rule report: $ReportPath"
$plan | Select-Object Name,Status,Reason,FolderPath | Format-Table -AutoSize -Wrap
$ready = @($plan | Where-Object Status -eq 'Ready')
$skipped = @($plan | Where-Object Status -eq 'Skipped')
Write-Host "Source filters: $($records.Count). Ready Exchange rules: $($ready.Count) from $(@($ready | Select-Object -ExpandProperty SourceIndex -Unique).Count) source filters. Unresolved: $($skipped.Count). Existing names omitted."
if (-not $Apply) { Write-Host 'Preview only: no Exchange rules created or changed.'; return }
if ($ready.Count -eq 0) { return }
$priority = 0
if ($existing.Count -gt 0) { $priority = 1 + [int](($existing | Measure-Object -Property Priority -Maximum).Maximum) }
$created = 0
foreach ($row in $ready) {
    if ($created -ge $Limit) { break }
    $destination = ('{0}:{1}' -f $Mailbox, $row.FolderPath.Replace('/','\'))
    $parameters = @{ Mailbox = $Mailbox; Name = $row.Name; MoveToFolder = $destination; StopProcessingRules = $true; Priority = $priority; ErrorAction = 'Stop' }
    foreach ($key in $row.Conditions.Keys) { $parameters[$key] = [string[]]$row.Conditions[$key] }
    Write-Host "Creating: $($row.Name) -> $destination"
    New-InboxRule @parameters | Out-Null
    $created++; $priority++
}
Write-Host "Created $created rule(s). Review in Outlook and rerun preview for remaining rules."
