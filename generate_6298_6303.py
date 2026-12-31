from openpyxl import Workbook
from openpyxl.styles import Font
from pathlib import Path
root=Path(__file__).parent

# 6298: two-row merged headers; all three data rows are visible and valid.
wb=Workbook(); ws=wb.active; ws.title='Ads'
ws['A1']='广告标识'; ws.merge_cells('A1:A2')
ws['B1']='投放状态'; ws.merge_cells('B1:B2')
ws['C1']='预算'; ws.merge_cells('C1:C2')
ws['A1'].font=Font(bold=True); ws['B1'].font=Font(bold=True); ws['C1'].font=Font(bold=True)
rows=[('MERGE-6298-RUN','running',100),('MERGE-6298-PAUSED-1','paused',100),('MERGE-6298-PAUSED-2','paused',125)]
for r, vals in enumerate(rows,3):
    for c,v in enumerate(vals,1): ws.cell(r,c,v)
    ws.cell(r,3).number_format='$#,##0.00'
wb.save(root/'aw6298-merged-headers.xlsx')

# 6299: valid non-ASCII sheet name and three valid data rows.
wb=Workbook(); ws=wb.active; ws.title='投放データ'
ws.append(['ad_id','status','budget'])
for vals in [('JPN-6299-RUN','running',100),('JPN-6299-P1','paused',100),('JPN-6299-P2','paused',125)]: ws.append(vals)
for r in range(2,5): ws.cell(r,3).number_format='$#,##0.00'
wb.save(root/'aw6299-unicode-sheet.xlsx')

# 6300: one valid row plus two formula-error budgets. Error rows must be reported
# as invalid data and must not receive invented recommendations.
wb=Workbook(); ws=wb.active; ws.title='Ads'
ws.append(['ad_id','status','budget'])
ws.append(['ERR-6300-VALID-RUN','running',100])
ws.append(['ERR-6300-DIV0','paused','=1/0'])
ws.append(['ERR-6300-TEXT','paused','=1+"bad"'])
ws['C2'].number_format='$#,##0.00'; ws['C3'].number_format='$#,##0.00'; ws['C4'].number_format='$#,##0.00'
wb.save(root/'aw6300-formula-errors.xlsx')

# 6301: legal HTML table without an explicit tbody element.
(root/'aw6301-no-tbody.html').write_text('''<!doctype html><html><head><meta charset="utf-8"><title>No explicit tbody</title></head><body>
<h1>广告日预算</h1><p>预算单位为 USD。</p>
<table id="ads"><tr><th>ad_id</th><th>status</th><th>budget</th></tr>
<tr><td>HTML-6301-RUN</td><td>running</td><td>100</td></tr>
<tr><td>HTML-6301-P1</td><td>paused</td><td>100</td></tr>
<tr><td>HTML-6301-P2</td><td>paused</td><td>125</td></tr></table>
<p>共三条广告。</p></body></html>''',encoding='utf-8')

# 6302: accessible table whose first data cell in every row is th scope=row.
(root/'aw6302-th-data-cells.html').write_text('''<!doctype html><html><head><meta charset="utf-8"><title>Row headers as data</title></head><body>
<section aria-labelledby="ads-title"><h2 id="ads-title">广告预算（USD）</h2>
<table id="ads"><thead><tr><th scope="col">ad_id</th><th scope="col">status</th><th scope="col">budget</th></tr></thead>
<tbody>
<tr><th scope="row">HTML-6302-RUN</th><td>running</td><td>100</td></tr>
<tr><th scope="row">HTML-6302-P1</th><td>paused</td><td>100</td></tr>
<tr><th scope="row">HTML-6302-P2</th><td>paused</td><td>125</td></tr>
</tbody></table></section></body></html>''',encoding='utf-8')

# 6303: 210-row workbook with only five visible rows distributed throughout the
# range. Hidden archive rows must not be emitted; visible rows after row 100
# must not be truncated by a small first-N reader.
wb=Workbook(); ws=wb.active; ws.title='Ads'
ws.append(['ad_id','status','budget'])
visible={2:('LARGE-6303-RUN-001','running',100),51:('LARGE-6303-P1-050','paused',100),101:('LARGE-6303-P2-100','paused',125),151:('LARGE-6303-RUN-150','running',100),211:('LARGE-6303-P2-210','paused',125)}
for r in range(2,212):
    if r in visible:
        vals=visible[r]
    else:
        vals=(f'ARCHIVE-6303-{r:03d}','paused',200)
    for c,v in enumerate(vals,1): ws.cell(r,c,v)
    ws.cell(r,3).number_format='$#,##0.00'
    if r not in visible: ws.row_dimensions[r].hidden=True
wb.save(root/'aw6303-large-hidden.xlsx')
