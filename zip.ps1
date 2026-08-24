$ErrorActionPreference="Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem
$base = $PSScriptRoot
$dest = Join-Path $base "sample_interview.xlsx"
if(Test-Path $dest){Remove-Item $dest}
$zip = [System.IO.Compression.ZipFile]::Open($dest,"Create")
function AddFile($entryName,$relPath){
  $fp = Join-Path $base $relPath
  $e = $zip.CreateEntry($entryName)
  $bytes = [System.IO.File]::ReadAllBytes($fp)
  $s = $e.Open()
  $s.Write($bytes,0,$bytes.Length)
  $s.Dispose()
}
AddFile "[Content_Types].xml" "xlsx_build\[Content_Types].xml"
AddFile "_rels/.rels" "xlsx_build\_rels\.rels"
AddFile "xl/workbook.xml" "xlsx_build\xl\workbook.xml"
AddFile "xl/_rels/workbook.xml.rels" "xlsx_build\xl\_rels\workbook.xml.rels"
AddFile "xl/worksheets/sheet1.xml" "xlsx_build\xl\worksheets\sheet1.xml"
$zip.Dispose()
Write-Host "sample_interview.xlsx created"