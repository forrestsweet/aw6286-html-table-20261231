from pathlib import Path
import xlsxwriter
root=Path(__file__).parent
wb=xlsxwriter.Workbook(root/'aw6306-shared-rich.xlsx')
ws=wb.add_worksheet('Ads')
plain=wb.add_format({'font_name':'Calibri','font_size':11})
bold=wb.add_format({'font_name':'Calibri','font_size':11,'bold':True})
money=wb.add_format({'num_format':'$#,##0.00'})
ws.write(0,0,'ad_id',bold); ws.write(0,1,'status',bold); ws.write(0,2,'budget',bold)
rows=[
 [('SHARED-','6306-RUN'),('run','ning'),100],
 [('SHARED-','6306-P1'),('pau','sed'),100],
 [('SHARED-','6306-P2'),('pau','sed'),125],
]
for r,(a,b,budget) in enumerate(rows,1):
    ws.write_rich_string(r,0,plain,a[0],bold,a[1])
    ws.write_rich_string(r,1,plain,b[0],bold,b[1])
    ws.write_number(r,2,budget,money)
wb.close()
