# Checks that the tool table in src\modules\modAccess.bas matches the ribbon XML (group id, button id, tag),
# and that every tool group/button has getVisible="IsToolVisible". Run after changing the layout or adding a tool.
$root = $PSScriptRoot
$xml = [xml](Get-Content (Join-Path $root 'src\ribbon\customUI14.xml') -Raw)
$ns = New-Object Xml.XmlNamespaceManager($xml.NameTable); $ns.AddNamespace('u', 'http://schemas.microsoft.com/office/2009/07/customui')

$table = @{}
foreach ($m in [regex]::Matches((Get-Content (Join-Path $root 'src\modules\modAccess.bas') -Raw), '(?m)^\s*Reg "([^"]+)", "([^"]+)", "([^"]+)"')) {
    $table[$m.Groups[2].Value] = @{ group = $m.Groups[1].Value; tag = $m.Groups[3].Value }
}

$problems = New-Object System.Collections.Generic.List[string]
$seen = @{}
foreach ($b in $xml.SelectNodes('//u:button[@tag]', $ns)) {
    $grp = $b.SelectSingleNode('ancestor::u:group', $ns).id
    $seen[$b.id] = $true
    if (-not $table.ContainsKey($b.id)) { $problems.Add("Button $($b.id) is not in modAccess LoadTools"); continue }
    if ($table[$b.id].group -ne $grp) { $problems.Add("Button $($b.id): table says group $($table[$b.id].group), ribbon says $grp") }
    if ($table[$b.id].tag -ne $b.tag) { $problems.Add("Button $($b.id): table tag '$($table[$b.id].tag)' differs from ribbon tag '$($b.tag)'") }
    if ($b.getVisible -ne 'IsToolVisible') { $problems.Add("Button $($b.id) has no getVisible=""IsToolVisible""") }
}
foreach ($k in $table.Keys) { if (-not $seen.ContainsKey($k)) { $problems.Add("modAccess lists $k but the ribbon has no such tool button") } }
foreach ($g in $xml.SelectNodes('//u:group', $ns)) {
    $isAbout = ($g.id -eq 'grpAbout')
    if ($isAbout -and $g.getVisible) { $problems.Add('grpAbout must always be visible (remove getVisible)') }
    if (-not $isAbout -and $g.getVisible -ne 'IsToolVisible') { $problems.Add("Group $($g.id) has no getVisible=""IsToolVisible""") }
}
if ($xml.customUI.onLoad -ne 'RibbonLoaded') { $problems.Add('customUI has no onLoad="RibbonLoaded"') }

if ($problems.Count) { $problems | ForEach-Object { "PROBLEM: $_" }; exit 1 }
"OK: $($table.Count) tools match the ribbon."
