import openpyxl, sys, json, re, datetime
wb=openpyxl.load_workbook(sys.argv[1])
SKIP={'ส่งแก้ไขสาระ นวก.สธ.','ส่งแก้ไขไม่สาระ นวก.สธ.','ค้างส่งแก้ไข นวก','สำเนาของ ทันตกรรม','แจ้งมติ นวก.สธ.','สำรวจ ชพ. เขต1'}
POS={'พยาบาลวิชาชีพ':('พยาบาลวิชาชีพ',''),'ทันตกรรม':('ทันตแพทย์','ด้านทันตกรรม'),'นวก.สธ.':('นักวิชาการสาธารณสุข',''),
'ทันตสาธารณสุข':('ทันตแพทย์','ด้านทันตสาธารณสุข'),'เภสัชกร':('เภสัชกร',''),'นักเทคนิค':('นักเทคนิคการแพทย์',''),'นักกายภาพ':('นักกายภาพบำบัด',''),
'นักรังสี':('นักรังสีการแพทย์',''),'นักวิชาการเงินและบัญชี':('นักวิชาการเงินและบัญชี',''),'นักวิเคราะห์นโยบายและแผน':('นักวิเคราะห์นโยบายและแผน',''),
'นักวิทยาศาสตร์':('นักวิทยาศาสตร์การแพทย์',''),'นักจัดการงานทั่วไป':('นักจัดการงานทั่วไป',''),'นักวิชาการพัสดุ':('นักวิชาการพัสดุ',''),'นักทรัพยากรบุคคล':('นักทรัพยากรบุคคล',''),
'แพทย์ อายุรกรรม':('นายแพทย์','ด้านเวชกรรม สาขาอายุรกรรม'),'แพทย์ ศัลยกรรม':('นายแพทย์','ด้านเวชกรรม สาขาศัลยกรรม'),'แพทย์ กุมาร':('นายแพทย์','ด้านเวชกรรม สาขากุมารเวชกรรม'),
'แพทย์ สูติ':('นายแพทย์','ด้านเวชกรรม สาขาสูติ-นรีเวชกรรม'),'แพทย์ ศัลย ออร์โธ':('นายแพทย์','ด้านเวชกรรม สาขาศัลยกรรมออร์โธปิดิกส์'),'แพทย์ จักษุ':('นายแพทย์','ด้านเวชกรรม สาขาจักษุวิทยา'),
'แพทย์ โสต':('นายแพทย์','ด้านเวชกรรม สาขาโสต ศอ นาสิกวิทยา'),'แพทย์ วิสัญญี':('นายแพทย์','ด้านเวชกรรม สาขาวิสัญญีวิทยา'),'แพทย์ รังสี':('นายแพทย์','ด้านเวชกรรม สาขารังสีวิทยา'),
'แพทย์ พยาธิ':('นายแพทย์','ด้านเวชกรรม สาขาพยาธิวิทยา'),'แพทย์ จิตเวช':('นายแพทย์','ด้านเวชกรรม สาขาจิตเวช'),'แพทย์ ฟื้นฟู':('นายแพทย์','ด้านเวชกรรม สาขาเวชกรรมฟื้นฟู'),
'แพทย์ เวชกรรมป้องกัน':('นายแพทย์','ด้านเวชกรรมป้องกัน'),'แพทย์ FM':('นายแพทย์','ด้านเวชกรรม สาขาเวชศาสตร์ครอบครัว'),'แพทย์ นิติเวช':('นายแพทย์','ด้านเวชกรรม สาขานิติเวชศาสตร์'),
'แพทย์ ER':('นายแพทย์','ด้านเวชกรรม สาขาเวชศาสตร์ฉุกเฉิน'),'แพทย์ เวชฯทั่วไป':('นายแพทย์','ด้านเวชกรรม สาขาเวชกรรมทั่วไป')}
RX=re.compile(r'(?:รอบ|ครั้งที่)\s*(\d{1,2})\s*[-/]\s*(25\d\d|\d\d)')
def rnd(*vals):
    for v in vals:
        if v is None: continue
        m=RX.search(str(v))
        if m:
            y=m.group(2); y=y if len(y)==4 else '25'+y
            return f'{int(m.group(1))}/{y}'
    return None
def dt(v):
    if isinstance(v,datetime.datetime):
        y=v.year
        if y<2000: y+=600  # 1968 typo -> 2568
        if y<2400: y+=543
        return f'{y:04d}-{v.month:02d}-{v.day:02d}'
    return str(v).strip() if v not in (None,'') else ''
def s(v): return re.sub(r'\s+',' ',str(v)).strip() if v not in (None,'') else ''
out=[]
for n in wb.sheetnames[wb.sheetnames.index('พยาบาลวิชาชีพ'):]:
    if n in SKIP: continue
    ws=wb[n]
    hr=next(r for r in range(1,5) if str(ws.cell(r,1).value or '').startswith('ลำดับ'))
    H={}
    for c in ws[hr]:
        if c.value: H.setdefault(s(c.value),c.column)
    def col(prefix):
        for k,v in H.items():
            if k.startswith(prefix): return v
    blocks=sorted(v for k,v in H.items() if k.startswith('ผลการพิจารณาผลงาน'))
    hcols=sorted(H.values())
    bl=[]
    for b in blocks:
        end=next((h for h in hcols if h>b), b+4)
        subs={}
        for c in range(b,end):
            lab=s(ws.cell(hr+1,c).value)+' '+s(ws.cell(hr+2,c).value)
            lab=lab.strip()
            if 'ไม่ผ่าน' in lab: k='ไม่ผ่าน'
            elif 'ไม่ใช่สาระ' in lab: k='แก้ไขไม่สาระ'
            elif 'สาระ' in lab: k='แก้ไขสาระ'
            elif 'ผ่าน' in lab: k='ผ่าน'
            else: k=None
            if k: subs[c]=k
        lastb=max([x for x in blocks if x<b], default=0)
        cands=[v for k,v in H.items() if lastb<v<b and ('วันที่พิจารณา' in k or 'วันที่ประชุม' in k)]
        bl.append((subs, max(cands) if cands else None))
    section=''
    for r in range(hr+3, ws.max_row+1):
        a=ws.cell(r,1).value; name=ws.cell(r,2).value
        if name and a in (None,''): section=s(name); continue
        if not (isinstance(a,(int,float)) and name): continue
        rounds=[]
        for subs,dc in bl:
            res=None;raw=None
            for c,k in subs.items():
                v=ws.cell(r,c).value
                if v not in (None,''): res=k; raw=v; break
            dv=ws.cell(r,dc).value if dc else None
            if res or dv: rounds.append({'res':res,'round':rnd(raw,dv),'date':dt(dv) if isinstance(dv,datetime.datetime) else ''})
        final=next((x for x in reversed(rounds) if x['res']),None)
        note=s(ws.cell(r,col('หมายเหตุ')).value) if col('หมายเหตุ') else ''
        pos,side=POS.get(n,(n,''))
        passround=None
        if final and final['res']=='ผ่าน':
            passround=final['round'] or rnd(section) 
        def hc(sub):
            for k,v in H.items():
                if sub in k.replace(' ',''): return v
        def cv(sub):
            c=hc(sub); return ws.cell(r,c).value if c else None
        def tdate(v):
            if isinstance(v,datetime.datetime): return dt(v)
            s=str(v or '').strip()
            for a,b in zip('๐๑๒๓๔๕๖๗๘๙','0123456789'): s=s.replace(a,b)
            m=re.match(r'(\d{1,2})\s*([^\d\s]+)\s*(\d{2,4})',s)
            TM={'ม.ค.':1,'ก.พ.':2,'มี.ค.':3,'เม.ย.':4,'พ.ค.':5,'มิ.ย.':6,'ก.ค.':7,'ส.ค.':8,'ก.ย.':9,'ต.ค.':10,'พ.ย.':11,'ธ.ค.':12}
            if m and m.group(2) in TM:
                y=int(m.group(3)); y=y+2500 if y<100 else y
                return f'{y}-{TM[m.group(2)]:02d}-{int(m.group(1)):02d}'
            return ''
        CODE={'ผ่าน':'pass','แก้ไขไม่สาระ':'ns','แก้ไขสาระ':'s','ไม่ผ่าน':'fail'}
        rr=[x['res'] for x in rounds]
        extra={'cm':s(cv('กรรมการหลัก')),'r1':CODE.get(rr[0],'') if len(rr)>0 and rr[0] else '','r2':CODE.get(rr[1],'') if len(rr)>1 and rr[1] else '',
               'due1':tdate(cv('วันครบกำหนดส่งเอกสาร')),'fix1':tdate(cv('วันที่ส่งเอกสารแก้ไข')),'toCom':tdate(cv('วันที่ส่งให้กก'))}
        lastIdx=max([i for i,x in enumerate(rounds) if x['res']],default=-1)
        out.append({**extra,'lastIdx':lastIdx,'row':r,'sheet':n,'pos':pos,'side':side,'no':int(a),'name':s(name),'unit':s(ws.cell(r,3).value),'prov':s(ws.cell(r,4).value),
          'recv':dt(ws.cell(r,col('วันที่ส่งเอกสาร')).value) if col('วันที่ส่งเอกสาร') else '',
          'title':s(ws.cell(r,col('ชื่อเรื่อง')).value) if col('ชื่อเรื่อง') else '',
          'idea':s(ws.cell(r,col('แนวคิด')).value) if col('แนวคิด') else '',
          'section':section,'note':note,'rounds':rounds,'status':final['res'] if final else 'รอพิจารณา','passRound':passround})
json.dump(out,open(sys.argv[2],'w'),ensure_ascii=False)
import collections
print(len(out)); print(collections.Counter(o['status'] for o in out))
print(collections.Counter((o['sheet'],o['passRound']) for o in out if o['status']=='ผ่าน').most_common(60))
print(len(out),'records')
