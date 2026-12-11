#requires -Version 5.1
<#
.SYNOPSIS
Restore Exchange inbox rule relative order from Thunderbird's msgFilterRules.dat.
.DESCRIPTION
Read-only preview unless -Apply is specified. Maps original names and the
migration script's [TB n/m] suffixes, requires a complete one-to-one mapping
of Exchange rules to Thunderbird source filters, and keeps split rules together.
Does not create, delete, enable, disable or change conditions/actions of rules.
Use an existing Exchange Online PowerShell connection. Do not edit rules in
Outlook during application. -Limit caps the number of actual priority changes.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)] [string]$Path,
    [string]$Mailbox = 'alex@oneoakdesign.com',
    [switch]$Apply,
    [ValidateRange(1,2147483647)] [int]$Limit = 2147483647,
    [string]$ReportPath = '.\ExchangeRuleOrderPreview.csv'
)
$ErrorActionPreference = 'Stop'
if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw 'Path must point to msgFilterRules.dat.' }
$source = @(foreach ($line in [IO.File]::ReadAllLines((Resolve-Path -LiteralPath $Path).ProviderPath,[Text.Encoding]::UTF8)) {
    if ($line -match '^\s*name="(.*)"\s*$') { $Matches[1] }
})
if ($source.Count -eq 0) { throw 'No Thunderbird rule names found.' }
if (@($source | Group-Object | Where-Object Count -gt 1).Count -gt 0) { throw 'Duplicate Thunderbird names; cannot map safely.' }
function Get-CurrentOrder {
    $items = @(Get-InboxRule -Mailbox $Mailbox -ErrorAction Stop | Sort-Object Priority)
    if ($items.Count -eq 0) { throw 'No Exchange inbox rules found.' }
    if (@($items | Group-Object Name | Where-Object Count -gt 1).Count -gt 0) { throw 'Duplicate Exchange names; cannot map safely.' }
    if (@($items | Group-Object Priority | Where-Object Count -gt 1).Count -gt 0) { throw 'Duplicate Exchange priorities; cannot establish order safely.' }
    $items
}
$current = @(Get-CurrentOrder)
$lookup = @{}
foreach ($name in $source) { $lookup[$name] = New-Object 'System.Collections.Generic.List[object]' }
$unmapped = @()
foreach ($rule in $current) {
    $name = [string]$rule.Name
    if ($lookup.ContainsKey($name)) {
        $lookup[$name].Add([pscustomobject]@{Rule=$rule; Part=1; Total=1; Split=$false})
    } elseif ($name -match '^(.*) \[TB ([1-9][0-9]*)/([1-9][0-9]*)\]$' -and $lookup.ContainsKey($Matches[1])) {
        $lookup[$Matches[1]].Add([pscustomobject]@{Rule=$rule; Part=[int]$Matches[2]; Total=[int]$Matches[3]; Split=$true})
    } else { $unmapped += $name }
}
$issues = @()
if ($unmapped.Count) { $issues += ('Unmapped Exchange rules: ' + ($unmapped -join '; ')) }
$desired = @(foreach ($name in $source) {
    $parts = @($lookup[$name] | Sort-Object Part)
    if ($parts.Count -eq 0) { $issues += "Missing source rule: $name"; continue }
    if ($parts.Count -eq 1 -and -not $parts[0].Split) { $parts[0].Rule; continue }
    $valid = $true
    for ($p=0; $p -lt $parts.Count; $p++) {
        if (-not $parts[$p].Split -or $parts[$p].Total -ne $parts.Count -or $parts[$p].Part -ne ($p+1)) { $valid=$false; break }
    }
    if (-not $valid) { $issues += "Incomplete or ambiguous split rules: $name"; continue }
    foreach ($part in $parts) { $part.Rule }
})
if ($issues.Count -gt 0 -or $desired.Count -ne $current.Count) {
    $issues | ForEach-Object { Write-Warning $_ }
    throw 'Mapping incomplete. No rules changed.'
}
$positions = @{}
for ($i=0; $i -lt $current.Count; $i++) { $positions[[string]$current[$i].Name] = $i+1 }
$plan = @(for ($i=0; $i -lt $desired.Count; $i++) {
    $r = $desired[$i]; $old = $positions[[string]$r.Name]
    [pscustomobject]@{Name=$r.Name; CurrentPosition=$old; ProposedPosition=$i+1; CurrentPriority=$r.Priority; PositionChanged=($old -ne ($i+1)); Enabled=$r.Enabled; RuleIdentity=[string]$r.RuleIdentity}
})
$plan | Export-Csv -LiteralPath $ReportPath -NoTypeInformation -Encoding UTF8
$changed = @($plan | Where-Object PositionChanged)
Write-Host "Mapped $($source.Count) Thunderbird filters to $($desired.Count) Exchange rules."
Write-Host "$($changed.Count) rules have a different proposed position (not the number of required commands)."
Write-Host "Preview CSV: $ReportPath"
$changed | Select-Object -First 20 Name,CurrentPosition,ProposedPosition | Format-Table -AutoSize
if (-not $Apply) { Write-Host 'Preview only: no Exchange rules changed.'; return }
if ($changed.Count -eq 0) { Write-Host 'Already in correct order.'; return }
$backup = '.\ExchangeRulePriorities-Reorder-' + (Get-Date -Format 'yyyyMMdd-HHmmss-fff') + '.csv'
$current | Select-Object Priority,Name,Enabled,RuleIdentity | Export-Csv -LiteralPath $backup -NoTypeInformation -Encoding UTF8
Write-Host "Saved pre-apply snapshot: $backup"
# Work from the front, moving only the next required rule to the current
# priority of the rule occupying its desired slot. Re-read after each write
# rather than assuming how Exchange renumbers priorities. Stop if the already
# fixed prefix changes, the rule set changes, or a move does not land correctly.
$expectedIds = @($desired | ForEach-Object { [string]$_.RuleIdentity } | Sort-Object)
if (@($expectedIds | Where-Object { [string]::IsNullOrWhiteSpace($_) }).Count -gt 0 -or @($expectedIds | Select-Object -Unique).Count -ne $desired.Count) { throw 'Missing or duplicate rule identity; no rules changed.' }
function Assert-RuleSet($items) {
    $ids = @($items | ForEach-Object { [string]$_.RuleIdentity } | Sort-Object)
    if ($ids.Count -ne $expectedIds.Count -or ($ids -join '|') -ne ($expectedIds -join '|')) { throw 'Exchange rule set changed; stopping.' }
}
function Assert-Prefix($items, [int]$last) {
    for ($j=0; $j -le $last; $j++) {
        if ([string]$items[$j].RuleIdentity -ne [string]$desired[$j].RuleIdentity) { throw "Unexpected rule order at position $($j+1). Stopping; rerun preview to inspect." }
    }
}
$writes = 0
$current = @(Get-CurrentOrder)
Assert-RuleSet $current
for ($i=0; $i -lt $desired.Count; $i++) {
    Assert-Prefix $current ($i-1)
    if ([string]$current[$i].RuleIdentity -eq [string]$desired[$i].RuleIdentity) { continue }
    if ($writes -ge $Limit) { break }
    $r = $desired[$i]
    $target = [int]$current[$i].Priority
    Write-Host "Moving '$($r.Name)' to position $($i+1) (priority $target)"
    Set-InboxRule -Mailbox $Mailbox -Identity ([string]$r.RuleIdentity) -Priority $target -ErrorAction Stop
    $writes++
    $current = @(Get-CurrentOrder)
    Assert-RuleSet $current
    Assert-Prefix $current $i
}
$after = @(Get-CurrentOrder)
Assert-RuleSet $after
$remaining = @(for ($i=0; $i -lt $desired.Count; $i++) { if ([string]$after[$i].RuleIdentity -ne [string]$desired[$i].RuleIdentity) { $i } })
$after | Select-Object Priority,Name,Enabled,RuleIdentity | Export-Csv -LiteralPath '.\ExchangeRulePriorities-After.csv' -NoTypeInformation -Encoding UTF8
Write-Host "Priority changes: $writes. Positions still different: $($remaining.Count)."
if ($remaining.Count -eq 0) { Write-Host 'Verified: Exchange order matches Thunderbird order.' }
else { Write-Host 'Partial result. Rerun preview and then -Apply to continue.' }
