$s = Get-Content baidu.js -Raw
$pattern = 'getRouteNum|getRoutes|TransitRoutePlan|getLineNum|getPath|getStepNum|getStep|getLine|getDuration|getDistance|getPlan|getNumPlans|getDescription'
$matches = [regex]::Matches($s, $pattern)
$out = @()
$out += "count=$($matches.Count)"
foreach ($m in $matches | Select-Object -First 50) {
    $i = $m.Index
    $start = [Math]::Max(0, $i - 90)
    $len = [Math]::Min(180, $s.Length - $start)
    $ctx = $s.Substring($start, $len)
    $out += "==== " + $m.Value + " ===="
    $out += $ctx
}
Set-Content -Path scan_out.txt -Value $out -Encoding UTF8
Write-Host "written $($matches.Count) matches"