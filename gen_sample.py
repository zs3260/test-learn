import zipfile

headers = ["公司名称", "面试地点", "预约日期", "时间", "面试结果"]
rows = [
    ["腾讯科技", "深圳总部A栋", "2025-01-08", "10:00", "待面试"],
    ["阿里巴巴", "杭州西湖园区", "2025-01-08", "14:30", "已通过"],
    ["字节跳动", "北京中关村", "2025-01-15", "09:30", "待面试"],
    ["百度", "北京上地", "2025-01-18", "13:00", "已拒绝"],
    ["美团", "北京望京", "2025-01-28", "11:00", "待面试"],
    ["京东", "北京亦庄", "2025-02-02", "15:00", "待面试"],
    ["小米", "北京清河", "2025-02-10", "10:30", "已通过"],
    ["华为", "深圳坂田", "2025-02-15", "16:00", "待面试"],
    ["网易", "杭州滨江", "2025-02-20", "09:00", "待面试"],
    ["拼多多", "上海张江", "2025-02-20", "14:00", "已通过"],
]

def xesc(s):
    s = str(s)
    s = s.replace("&", chr(38) + "amp;")
    s = s.replace("<", chr(60) + "lt;")
    s = s.replace(">", chr(62) + "gt;")
    s = s.replace('"', chr(34) + "quot;")
    s = s.replace("'", chr(39) + "apos;")
    return s

cols = ["A", "B", "C", "D", "E"]

sheet_rows = ""
all_data = [headers] + rows
for ri, row in enumerate(all_data, start=1):
    cells = ""
    for ci, val in enumerate(row):
        col = cols[ci]
        ref = "%s%d" % (col, ri)
        cells += ('<c r="%s" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>'
                  % (ref, xesc(val)))
    sheet_rows += '<row r="%d">%s</row>' % (ri, cells)

content_types = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>'''

rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>'''

workbook = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets>
<sheet name="%s" sheetId="1" r:id="rId1"/>
</sheets>
</workbook>''' % xesc("面试安排")

wb_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>'''

sheet = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData>%s</sheetData>
</worksheet>''' % sheet_rows

with zipfile.ZipFile("sample_interview.xlsx", "w", zipfile.ZIP_DEFLATED) as z:
    z.writestr("[Content_Types].xml", content_types)
    z.writestr("_rels/.rels", rels)
    z.writestr("xl/workbook.xml", workbook)
    z.writestr("xl/_rels/workbook.xml.rels", wb_rels)
    z.writestr("xl/worksheets/sheet1.xml", sheet)

print("sample_interview.xlsx created")