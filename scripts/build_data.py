import json, re, sys, datetime, collections, openpyxl
recs=json.load(open(sys.argv[1]))
PROVS=['เชียงใหม่','เชียงราย','ลำปาง','ลำพูน','แพร่','น่าน','พะเยา','แม่ฮ่องสอน']
def clean(t): return re.sub(r'([ัิ-ฺ็-๎])\1+', r'\1', t or '')
def findprov(t):
    t=clean(t).replace(' ','')
    for p in sorted(PROVS,key=len,reverse=True):
        if p in t: return p
def hosp(u):
    m=re.search(r'(รพ\.?|รพร\.|โรงพยาบาล)\s*(\S+)',clean(u))
    return m.group(2) if m else None
learn=collections.Counter()
for r in recs:
    r['unit']=clean(r['unit']); r['name']=clean(r['name'])
    p=findprov(r['prov'])
    h=hosp(r['unit'])
    if p and h: learn[(h,p)]+=1
hmap={}
for (h,p),c in learn.most_common():
    hmap.setdefault(h,p)
# known provincial hospitals by name
hmap.update({'นครพิงค์':'เชียงใหม่','เชียงราย':'เชียงราย','เชียงรายประชานุเคราะห์':'เชียงราย','ลำปาง':'ลำปาง','ลำพูน':'ลำพูน','แพร่':'แพร่','น่าน':'น่าน','พะเยา':'พะเยา','ศรีสังวาลย์':'แม่ฮ่องสอน',
 'แม่สะเรียง':'แม่ฮ่องสอน','ขุนยวม':'แม่ฮ่องสอน','สบเมย':'แม่ฮ่องสอน','ปัว':'น่าน','พาน':'เชียงราย','แม่จัน':'เชียงราย','เกาะคา':'ลำปาง','แม่เมาะ':'ลำปาง','งาว':'ลำปาง','สบปราบ':'ลำปาง',
 'เถิน':'ลำปาง','จอมทอง':'เชียงใหม่','ดอยหล่อ':'เชียงใหม่','สะเมิง':'เชียงใหม่','สารภี':'เชียงใหม่','พร้าว':'เชียงใหม่','ปง':'พะเยา','จุน':'พะเยา','เชียงม่วน':'พะเยา','ดอกคำใต้':'พะเยา',
 'ขุนตาล':'เชียงราย','เทพรัตนเวชชานุกูลเฉลิมพระเกียรติ':'เชียงราย','ฝาง':'เชียงใหม่','สันทราย':'เชียงใหม่','เชียงคำ':'พะเยา','แม่สาย':'เชียงราย','ยุพราชเชียงของ':'เชียงราย'})
out=[]; unknown=0
for r in recs:
    p=findprov(r['prov']) or findprov(r['unit'])
    if not p:
        h=hosp(r['unit'])
        if h:
            h2=h.replace('เเ','แ')
            p=hmap.get(h2) or next((v for k,v in hmap.items() if h2.startswith(k)),None)
    if not p: unknown+=1
    st=r['status']; 
    hist=' → '.join(f"{x['res'] or '-'}{' ('+x['round']+')' if x['round'] else ''}" for x in r['rounds'] if x['res'] or x['round'])
    out.append({'row':r['row'],'sh':r['sheet'],'pos':r['pos'],'side':r['side'],'no':r['no'],'name':r['name'],'unit':r['unit'],
     'prov':p or '','recv':r['recv'] if re.match(r'\d{4}-\d\d-\d\d',r['recv']) else '','title':clean(r['title']),'idea':clean(r['idea']),
     'st':('แก้ไขไม่สาระ ครั้งที่ 1' if r['lastIdx']<=0 else 'แก้ไขไม่สาระ ครั้งที่ 2') if st=='แก้ไขไม่สาระ' else st,'pr':r['passRound'] or '','hist':hist,'sec':r['section'],
     'cm':r['cm'],'r1':r['r1'],'r2':r['r2'],'due1':r['due1'],'fix1':r['fix1'],'toCom':r['toCom']})
print('unknown prov',unknown, [ (o['sh'],o['unit']) for o in out if not o['prov']][:30])
# meetings
wb=openpyxl.load_workbook(sys.argv[2])
ws=wb['ประชุม คกก. ปีงบ 69']
KEY=[('พยาบาล','พยาบาลวิชาชีพ'),('ทันตกรรม)','ทันตกรรม'),('ทันตสาธารณสุข','ทันตสาธารณสุข'),('นวก','นวก.สธ.'),('เภสัช','เภสัชกร'),('เทคนิค','นักเทคนิค'),('กายภาพ','นักกายภาพ'),
('นักรังสี','นักรังสี'),('วิทยาศาสตร์','นักวิทยาศาสตร์'),('นโยบาย','นักวิเคราะห์นโยบายและแผน'),('จัดการงาน','นักจัดการงานทั่วไป'),('พัสดุ','นักวิชาการพัสดุ'),('ทรัพยากร','นักทรัพยากรบุคคล'),
('อายุรกรรม','แพทย์ อายุรกรรม'),('ออร์โธ','แพทย์ ศัลย ออร์โธ'),('ศัลยกรรม','แพทย์ ศัลยกรรม'),('กุมาร','แพทย์ กุมาร'),('สูติ','แพทย์ สูติ'),('จักษุ','แพทย์ จักษุ'),('โสต','แพทย์ โสต'),
('วิสัญญี','แพทย์ วิสัญญี'),('รังสี','แพทย์ รังสี'),('พยาธิ','แพทย์ พยาธิ'),('จิตเวช','แพทย์ จิตเวช'),('ฟื้นฟู','แพทย์ ฟื้นฟู'),('ป้องกัน','แพทย์ เวชกรรมป้องกัน'),('ครอบครัว','แพทย์ FM'),
('นิติเวช','แพทย์ นิติเวช'),('ฉุกเฉิน','แพทย์ ER'),('ทั่วไป','แพทย์ เวชฯทั่วไป')]
TM={'ม.ค.':1,'ก.พ.':2,'มี.ค.':3,'เม.ย.':4,'พ.ค.':5,'มิ.ย.':6,'ก.ค.':7,'ส.ค.':8,'ก.ย.':9,'ต.ค.':10,'พ.ย.':11,'ธ.ค.':12}
def pdate(v):
    if isinstance(v,datetime.datetime):
        y=v.year
        if y<2000: y+=600
        if y<2400: y+=543
        return f'{y}-{v.month:02d}-{v.day:02d}'
    m=re.match(r'\s*(\d{1,2})\s*([^\d\s]+)\s*(\d{2,4})',clean(str(v or '')))
    if m and m.group(2) in TM:
        y=int(m.group(3)); y= y+2500 if y<100 else y
        return f'{y}-{TM[m.group(2)]:02d}-{int(m.group(1)):02d}'
meet=collections.defaultdict(list)
for r in range(3,ws.max_row+1):
    b=ws.cell(r,2).value
    if not b: continue
    b=clean(str(b)); d=pdate(ws.cell(r,1).value)
    if not d: continue
    sh=next((s for k,s in KEY if k in b),None)
    if sh: meet[sh].append(d)
M={}
for sh,ds in meet.items():
    ds=sorted(set(ds)); cnt=collections.Counter(); L=[]
    for d in ds:
        y=d[:4]; cnt[y]+=1; L.append({'d':d,'r':f'{cnt[y]}/{y}' if y>='2569' else ''})
    M[sh]=L
print(M.get('พยาบาลวิชาชีพ'))
json.dump({'recs':out,'meet':M,'src':'ไฟล์ Excel ทะเบียนประเมินผลงาน เขตสุขภาพที่ 1 (ปีงบ 2569)'},open(sys.argv[3],'w'),ensure_ascii=False,separators=(',',':'))
