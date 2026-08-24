$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem

$headers = @("公司名称","面试地点","预约日期","时间","面试结果")
$rows = @(
  @("腾讯科技","深圳总部A栋","2025-01-08","10:00","待面试"),
  @("阿里巴巴","杭州西湖园区","2025-01-08","14:30","已通过"),
  @("字节跳动","北京中关村","2025-01-15","09:30","待面试"),
  @("百度","北京上地","2025-01-18","13:00","已拒绝"),
  @("美团","北京望京","2025-01-28","11:00","待面试"),
  @("京东","北京亦庄","2025-02-02","15:00","待面试"),
  @("小米","北京清河","2025-02-10","10:30","已通过"),
  @("华为","深圳坂田","2025-02-15","16:00","待面试"),
  @("网易","杭州滨江","2025-02-20","09:00","待面试"),
  @("拼多多","上海张江","2025-02-20","14:00","已通过")
)

function Xesc($s){
  return [System.Security.SecurityElement]::Escape([string]$s)
}

$cols = @("A","B","C","D","E")
$sb = New-Object System.Text.StringBuilder
$all = New-Object System.Collections.ArrayList
[void]$all.Add($headers)
foreach($r in $rows){ [void]$all.Add($r) }
for($ri=0; $ri -lt $all.Count; $ri++){
  $data = $all[$ri]
  $rowNum = $ri + 1
  $cells = ""
  for($ci=0; $ci -lt $data.Count; $ci++){
    $ref = $cols[$ci] + $rowNum
    $cells += '<c r="'+$ref+'" t="inlineStr"><is><t xml:space="preserve">'+ (Xesc $data[$ci]) +'</t></is></c>'
  }
  [void]$sb.Append('<row r="'+$rowNum+'">'+$cells+'</row>')
}
$sheetData = $sb.ToString()

$contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'

$rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'

$workbook = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="'+ (Xesc "面试安排") +'" sheetId="1" r:id="rId1"/></sheets></workbook>'

$wbRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'

$sheet = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'+$sheetData+'</sheetData></worksheet>'

$dest = Join-Path $PSScriptRoot "sample_interview.xlsx"
if(Test-Path $dest){ Remove-Item $dest }

$zip = [System.IO.Compression.ZipFile]::Open($dest, [System.IO.Compression.ZipArchiveMode]::Create)
function AddEntry($name, $content){
  $e = $zip.CreateEntry($name)
  $w = New-Object System.IO.StreamWriter($e.Open())
  $w.Write($content)
  $w.Dispose()
}
AddEntry("[Content_Types].xml", $contentTypes)
AddEntry("_rels/.rels", $rels)
AddEntry("xl/workbook.xml", $workbook)
AddEntry("xl/_rels/workbook.xml.rels", $wbRels)
AddEntry("xl/worksheets/sheet1.xml", $sheet)
$zip.Dispose()
Write-Host "sample_interview.xlsx created"