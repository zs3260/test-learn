$s = Get-Content baidu.js -Raw
$idx = $s.IndexOf('var ag=$f.prototype;V(ag,{')
$out = @()
$out += "idx=$idx"
if ($idx -ge 0) {
    $chunk = $s.Substring($idx, [Math]::Min(3000, $s.Length - $idx))
    $out += $chunk
}
Set-Content -Path scan3_out.txt -Value $out -Encoding UTF8
Write-Host "done idx=$idx"