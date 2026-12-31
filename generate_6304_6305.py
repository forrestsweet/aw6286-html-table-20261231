from pathlib import Path
from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
root=Path(__file__).parent

# 6304: legal sharedStrings rich-text runs in every string data cell.
# The displayed text is the concatenation of all runs.
wb=Workbook(); ws=wb.active; ws.title='Ads'
ws.append(['ad_id','status','budget'])
plain=InlineFont(rFont='Calibri', sz=11)
def rich(parts): return CellRichText([TextBlock(plain, p) for p in parts])
rows=[
 (('RICH-','6304-RUN'),('run','ning'),100),
 (('RICH-','6304-P1'),('pau','sed'),100),
 (('RICH-','6304-P2'),('pau','sed'),125),
]
for r,(a,b,budget) in enumerate(rows,2):
    ws.cell(r,1,rich(a)); ws.cell(r,2,rich(b)); ws.cell(r,3,budget)
    ws.cell(r,3).number_format='$#,##0.00'
wb.save(root/'aw6304-richtext-runs.xlsx')

# 6305: RFC 4180 CSV with quoted line breaks and commas in a note column.
csv='''ad_id,status,budget,note\r\nCSV-6305-RUN,running,100,"当前投放中\n备注：包含换行"\r\nCSV-6305-P1,paused,100,"预算达标，无需下调"\r\nCSV-6305-P2,paused,125,"原预算, 125 USD\n需下调到 80%"\r\n'''
(root/'aw6305-quoted-multiline.csv').write_bytes(csv.encode('utf-8'))
