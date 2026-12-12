import json, datetime, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
D=json.load(open('site/data.json'))
EXTRA={('พยาบาลวิชาชีพ',135):{'os':'ด้านการพยาบาลวิสัญญี','on':'106429','nn':'108787'}}
wb=openpyxl.Workbook(); ws=wb.active; ws.title='ทะเบียน'
H=['รหัส','สายงาน','ชื่อ-สกุล','หน่วยงาน','สสจ.','ผลล่าสุด','ผ่านในมติ','วันที่ได้รับคำขอ','ตำแหน่งเลขที่ (เดิม)','ตำแหน่งเลขที่ (ที่ขอ)','ด้าน/สาขา','ชื่อผลงานวิชาการ','ข้อเสนอแนวคิด','ประวัติผลการพิจารณา','หมายเหตุ','ที่มา (ชีต Excel/แถว)']
ws.append(H)
def gdate(s):
    if not s: return None
    y,m,d=map(int,s.split('-')); return datetime.date(y-543,m,d)
for i,r in enumerate(D['recs'],1):
    x=EXTRA.get((r['sh'],r['row']),{})
    ws.append([f'R{i:04d}',r['sh'],r['name'],r['unit'],r['prov'] or None,r['st'],r['pr'] or None,gdate(r['recv']),
      x.get('on'),x.get('nn'),x.get('os') or r['side'] or None,r['title'] or None,r['idea'] or None,r['hist'] or None,r['sec'] or None,f"{r['sh']} / แถว {r['row']}"])
for c in ws['H'][1:]: c.number_format='d mmm yyyy'
for c,w in zip('ABCDEFGHIJKLMNOP',[8,18,26,34,11,13,11,14,13,13,22,48,48,40,20,24]): ws.column_dimensions[c].width=w
for c in ['L','M','N']:
    for cell in ws[c][1:]: cell.alignment=Alignment(wrap_text=True,vertical='top')
for cell in ws[1]: cell.fill=PatternFill('solid',fgColor='E3F2EA'); cell.font=Font(bold=True)
ws.freeze_panes='D2'
# meetings
m=wb.create_sheet('การประชุม'); m.append(['สายงาน','มติครั้งที่','วันที่ประชุม','หมายเหตุ'])
for sh,L_ in D['meet'].items():
    for x in L_:
        m.append([sh,x['r'] or None,gdate(x['d']),None if x['r'] else 'ยังไม่ได้ระบุเลขมติ'])
for c in m['C'][1:]: c.number_format='d mmm yyyy'
for cell in m[1]: cell.fill=PatternFill('solid',fgColor='E3F2EA'); cell.font=Font(bold=True)
for c,w in zip('ABCD',[24,12,16,24]): m.column_dimensions[c].width=w
m.freeze_panes='A2'
# summary
s=wb.create_sheet('สรุป')
sheets=list(dict.fromkeys(r['sh'] for r in D['recs']))
s.append(['สายงาน','ทั้งหมด','ผ่าน','แก้ไขไม่สาระ','แก้ไขสาระ','ไม่ผ่าน','รอพิจารณา','ผ่านแต่ยังไม่มีเลขที่ตำแหน่ง'])
n=len(D['recs'])+1
for i,sh in enumerate(sheets,2):
    s.append([sh,f'=COUNTIF(ทะเบียน!$B$2:$B${n},A{i})']+[f'=COUNTIFS(ทะเบียน!$B$2:$B${n},$A{i},ทะเบียน!$F$2:$F${n},"{k}")' for k in ['ผ่าน','แก้ไขไม่สาระ','แก้ไขสาระ','ไม่ผ่าน','รอพิจารณา']]
      +[f'=COUNTIFS(ทะเบียน!$B$2:$B${n},$A{i},ทะเบียน!$F$2:$F${n},"ผ่าน",ทะเบียน!$J$2:$J${n},"")'])
t=len(sheets)+2
s.append(['รวม']+[f'=SUM({L(c)}2:{L(c)}{t-1})' for c in range(2,9)])
for cell in s[1]: cell.fill=PatternFill('solid',fgColor='E3F2EA'); cell.font=Font(bold=True)
for cell in s[t]: cell.font=Font(bold=True)
for c,w in zip('ABCDEFGH',[24,10,10,13,11,10,11,20]): s.column_dimensions[c].width=w
s.freeze_panes='A2'
wb.save('ทะเบียนกลาง.xlsx'); print(n-1, len(sheets))
