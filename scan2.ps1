$s = Get-Content baidu.js -Raw
$pattern = 'TransitRoute|getscript|services|getRouteNum|getRoutes|RoutePlan|getPlan|getNumPlans|getLine|getStep'
$matches = [regex]::Matches($s, $pattern)
$out = @()
$out += "count=$($matches.Count)"
foreach ($m in $matches | Select-Object -First 60) {
    $i = $m.Index
    $start = [Math]::Max(0, $i - 70)
    $len = [Math]::Min(160, $s.Length - $start)
    $ctx = $s.Substring($start, $len)
    $out += "==== " + $m.Value + " ===="
    $out += $ctx
}
Set-Content -Path scan2_out.txt -Value $out -Encoding UTF8
Write-Host "written $($matches.Count) matches"