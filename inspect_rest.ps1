$f = Get-Item rest_out.json
Write-Host ("size=" + $f.Length)
$c = Get-Content rest_out.json -Raw
if ($c) {
    if ($c.Length -gt 1200) { Write-Host $c.Substring(0, 1200) } else { Write-Host $c }
} else {
    Write-Host "EMPTY"
}