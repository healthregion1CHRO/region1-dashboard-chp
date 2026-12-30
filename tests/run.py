import os
HERE=os.path.dirname(os.path.abspath(__file__))
import asyncio, base64, json, os
from playwright.async_api import async_playwright

URL = 'http://localhost:8765/index.html'
OUT = os.path.join(HERE,'out')
os.makedirs(OUT, exist_ok=True)
log = []

def ok(step, cond, detail=''):
    log.append(('PASS' if cond else 'FAIL', step, detail))
    print(('PASS' if cond else 'FAIL'), step, detail, flush=True)

async def store(pg, path):
    return await pg.evaluate("p=>{const v=window.__store.get(p);return v?JSON.parse(JSON.stringify(v)):null}", path)

async def find_rec(pg, name):
    return await pg.evaluate("n=>{for(const [k,v] of window.__store){if(k.startsWith('recs/')&&v.name===n)return v}return null}", name)

async def shot(pg, name):
    await pg.screenshot(path=f'{OUT}/{name}.png')

async def main():
    async with async_playwright() as p:
        b = await p.chromium.launch()
        pg = await b.new_page(viewport={'width': 1400, 'height': 950})
        errs = []
        pg.on('pageerror', lambda e: errs.append(str(e)))
        await pg.add_init_script(path=os.path.join(HERE,'mock.js'))
        await pg.add_init_script("localStorage.setItem('reg:sess',JSON.stringify({org:'เขต',h:'admin',at:Date.now()}))")
        await pg.goto(URL + '#settings'); await pg.wait_for_timeout(800)
        await pg.add_script_tag(path=os.path.join(HERE,'docx.js'))
        await pg.add_script_tag(path=os.path.join(HERE,'xlsx.js'))

        # 1 import
        await pg.set_input_files('#impFile', os.environ.get('DATA_JSON', os.path.join(HERE, '..', 'data.json')))
        for _ in range(120):
            await pg.wait_for_timeout(500)
            t = await pg.inner_text('#impNote')
            if 'เรียบร้อย' in t or 'ไม่สำเร็จ' in t: break
        n = await pg.evaluate("[...window.__store.keys()].filter(k=>k.startsWith('recs/')).length")
        m = await pg.evaluate("[...window.__store.keys()].filter(k=>k.startsWith('meet/')).length")
        bud = await store(pg, 'cfg/budget')
        ok('1 นำเข้าข้อมูลตั้งต้น', n == 505 and m > 0 and bud is not None, f'คำขอ {n} ราย · การประชุม {m} ครั้ง · งบ {len(bud["rounds"]) if bud else 0} รอบ')
        await pg.goto(URL + '#overview'); await pg.wait_for_timeout(800)
        k0 = await pg.inner_text('#kpis'); await shot(pg, '01_overview_before')
        ok('1.2 ภาพรวมแสดงตัวเลขหลัง import', '505' in k0, k0.replace('\n', ' ')[:80])

        # 2 upload position databases
        await pg.goto(URL + '#positions'); await pg.wait_for_timeout(500)
        for kind, f in [('j18', 'j18_sample.xlsx')]:
            await pg.set_input_files(f'#pFile_{kind}', os.path.join(HERE,f)); await pg.wait_for_timeout(800)
            await pg.click('#pGo'); await pg.wait_for_timeout(1200)
        mj = await store(pg, 'posdb/j18_meta'); pc = await pg.inner_text('#pCount')
        ok('2 อัปโหลด จ.18 (มีอัตราว่าง 1)', mj and mj['count'] == 3 and 'อัตราว่าง 1' in pc and not await pg.is_visible('#pFile_vac'), f"จ.18 {mj and mj['count']} · {pc}")
        await shot(pg, '02_positions_before')

        # 3 add new request
        await pg.goto(URL + '#register'); await pg.wait_for_timeout(500)
        await pg.click('#rNew'); await pg.wait_for_timeout(300)
        await pg.fill('#f_name', 'นางสาวกานดา ตัวอย่าง'); await pg.dispatch_event('#f_name', 'change')
        await pg.select_option('#f_sh', 'พยาบาลวิชาชีพ')
        await pg.focus('#f_unit'); await pg.fill('#f_unit', 'กลุ่มงานการพยาบาลผู้ป่วยหนัก รพ.ลำปาง'); await pg.press('#f_unit', 'Tab')
        await pg.select_option('#f_prov', 'รพศ.ลำปาง')
        await pg.fill('#f_recv', '2026-01-15')
        await pg.fill('#f_title', 'ผลของโปรแกรมป้องกันปอดอักเสบจากการใช้เครื่องช่วยหายใจ หอผู้ป่วยหนัก โรงพยาบาลลำปาง')
        await pg.fill('#f_idea', 'การพัฒนาระบบติดตามผู้ป่วยหลังย้ายออกจากหอผู้ป่วยหนัก โรงพยาบาลลำปาง')
        await pg.wait_for_timeout(200)
        hint = await pg.inner_text('#j18Hint')
        ok('3.1 ค้นชื่อใน จ.18 เจอ', '123456' in hint, hint.replace('\n', ' ')[:80])
        await pg.click('#j18Hint [data-j18="0"]'); await pg.wait_for_timeout(200)
        v = {k: await pg.input_value('#f_'+k) for k in ['on','ou','og','op','ol']}
        ok('3.2 เลือกเลขที่จาก จ.18 → เติมส่วนราชการ/กลุ่มงาน/ตำแหน่ง/ระดับ', v['on']=='123456' and 'สำนักงานสาธารณสุขจังหวัดลำปาง' in v['ou'] and v['og']=='กลุ่มงานการพยาบาลผู้ป่วยหนัก' and v['op']=='พยาบาลวิชาชีพ' and v['ol']=='ชำนาญการ', str(v))
        await pg.fill('#f_nn', '234567'); await pg.wait_for_timeout(300)
        w = {k: await pg.input_value('#f_'+k) for k in ['nu','ng','np','nl']}; same = await pg.is_checked('#f_same')
        vh = await pg.inner_text('#vacHint')
        ok('3.3 พิมพ์เลขที่ที่ขอ → ค้น จ.18 เจอและเติมให้อัตโนมัติ', 'พบใน จ.18' in vh and 'โรงพยาบาลลำปาง' in w['nu'] and w['ng']=='กลุ่มงานการพยาบาลผู้ป่วยหนัก' and w['nl']=='ชำนาญการพิเศษ' and not same, str(w))
        ok('3.3b เลขที่ที่ขอไม่มีผู้ครอง → แจ้ง อัตราว่าง', 'อัตราว่าง' in vh, vh[:90])
        await pg.fill('#f_nn', '123457'); await pg.wait_for_timeout(300); vh2 = await pg.inner_text('#vacHint')
        ok('3.3c เลขที่ที่ขอมีคนอื่นครอง → เตือน แต่ยังใช้ได้', 'มีผู้ครองอยู่' in vh2 and 'นายสมมติ ทดสอบ' in vh2, vh2.replace('\n',' ')[:120])
        await pg.fill('#f_nn', '234567'); await pg.wait_for_timeout(300)
        await pg.fill('#f_ng', 'กลุ่มงานแก้ไขเอง'); await pg.fill('#f_ng', 'กลุ่มงานการพยาบาลผู้ป่วยหนัก')
        await pg.fill('#f_on', '999999'); await pg.wait_for_timeout(200)
        nf = await pg.inner_text('#j18Hint'); kept = await pg.input_value('#f_og')
        ok('3.4 เลขที่ไม่มีใน จ.18 → แจ้งไม่พบ ข้อมูลเดิมยังอยู่ให้แก้เอง', 'ไม่พบเลขที่' in nf and kept=='กลุ่มงานการพยาบาลผู้ป่วยหนัก', nf[:60])
        await pg.fill('#f_on', '123456'); await pg.wait_for_timeout(200)
        await pg.evaluate("document.querySelector('#dlg .db').scrollTop=0"); await shot(pg, '03_new_request')
        await pg.click('#dSave'); await pg.wait_for_timeout(600)
        r = await find_rec(pg, 'นางสาวกานดา ตัวอย่าง')
        ok('3.5 บันทึกคำขอใหม่', r is not None and r.get('org') == 'รพศ.ลำปาง' and r.get('prov') == 'ลำปาง' and r.get('nn') == '234567' and r.get('st') == 'รอพิจารณา',
           f"id {r and r['id']} · ต้นสังกัด {r and r.get('org')} · จังหวัด {r and r.get('prov')} · ผล {r and r.get('st')}")
        rid = r['id']

        # 4 committee results
        await pg.goto(URL + '#results'); await pg.wait_for_timeout(500)
        await pg.fill('#sQ', 'กานดา'); await pg.wait_for_timeout(300)
        cnt = await pg.inner_text('#sCount')
        ok('4.1 คำขอใหม่ขึ้นในเมนูผลการพิจารณา', cnt.startswith('1 '), cnt)
        pg.once('dialog', lambda d: asyncio.ensure_future(d.accept('นางสมศรี กรรมการ'))); await pg.select_option('#sBody select[data-k="cm"]', '_other'); await pg.wait_for_timeout(400)
        await pg.click('#sBody .mk[data-k="r1"][data-v="ns"]'); await pg.wait_for_timeout(500)
        r = await find_rec(pg, 'นางสาวกานดา ตัวอย่าง')
        ok('4.2 ครั้งที่ 1 ไม่ใช่สาระ → ทะเบียนเปลี่ยนเป็นแก้ไขไม่สาระ ครั้งที่ 1', r['st'] == 'แก้ไขไม่สาระ ครั้งที่ 1' and r['cm'] == 'นางสมศรี กรรมการ', r['st'])
        for k, d in [('due1', '2026-03-25'), ('fix1', '2026-03-20')]:
            await pg.click(f'#sBody .dc[data-k="{k}"]'); await pg.wait_for_timeout(150)
            await pg.fill('#sBody input[type=date]', d); await pg.dispatch_event('#sBody input[type=date]', 'change'); await pg.wait_for_timeout(400)
        await pg.click('#sBody .mk[data-k="r2"][data-v="ns"]'); await pg.wait_for_timeout(500)
        r = await find_rec(pg, 'นางสาวกานดา ตัวอย่าง')
        ok('4.3 ครั้งที่ 2 ไม่ใช่สาระ → แก้ไขไม่สาระ ครั้งที่ 2', r['st'] == 'แก้ไขไม่สาระ ครั้งที่ 2', r['st'])
        await pg.click('#sBody .mk[data-k="r2"][data-v="pass"]'); await pg.wait_for_timeout(500)
        await pg.click('#sBody .dc[data-k="toCom"]'); await pg.wait_for_timeout(150)
        await pg.fill('#sBody input[type=date]', '2026-04-10'); await pg.dispatch_event('#sBody input[type=date]', 'change'); await pg.wait_for_timeout(400)
        r = await find_rec(pg, 'นางสาวกานดา ตัวอย่าง')
        ok('4.4 ครั้งที่ 2 ผ่าน → ทะเบียนเป็นผ่าน + ประวัติครบ', r['st'] == 'ผ่าน' and [x['res'] for x in r.get('rounds',[])][-3:]==['แก้ไขไม่สาระ ครั้งที่ 1','แก้ไขไม่สาระ ครั้งที่ 2','ผ่าน'] and r['due1'] == '2569-03-25' and r['fix1'] == '2569-03-20' and r['toCom'] == '2569-04-10',
           ' → '.join(x['res'] for x in r.get('rounds', [])))
        await shot(pg, '04_results')

        # 5 meeting + record result
        await pg.goto(URL + '#meetings'); await pg.wait_for_timeout(400)
        await pg.select_option('#mLine', 'พยาบาลวิชาชีพ'); await pg.fill('#mRound', '9/2569'); await pg.fill('#mDate', '2026-12-10')
        await pg.click('#mAdd'); await pg.wait_for_timeout(500)
        meet = await pg.evaluate("()=>{for(const [k,v] of window.__store){if(k.startsWith('meet/')&&v.round==='9/2569'&&v.sh==='พยาบาลวิชาชีพ')return v}return null}")
        ok('5.1 บันทึกการประชุมมติ 9/2569', meet is not None and meet['date'] == '2569-12-10', meet and meet['date'])
        await pg.click(f'#mBody [data-res="{meet["id"]}"]'); await pg.wait_for_timeout(300)
        await pg.click('#mdTabs button[data-f="all"]'); await pg.wait_for_timeout(200)
        await pg.select_option(f'#mdList select[data-id="{rid}"]', 'ผ่าน'); await pg.dispatch_event(f'#mdList select[data-id="{rid}"]', 'change')
        await shot(pg, '05_meeting_result')
        await pg.click('#mdSave'); await pg.wait_for_timeout(600)
        r = await find_rec(pg, 'นางสาวกานดา ตัวอย่าง')
        ok('5.2 บันทึกผลจากการประชุม → ผ่านในมติ 9/2569', r['pr'] == '9/2569' and r['prDate'] == '2569-12-10', f"มติ {r['pr']} · {r['prDate']}")
        row = await pg.inner_text('#mBody')
        ok('5.3 รายการประชุมนับผ่านในมตินี้', '9/2569' in row, '')

        # 6 annex from meeting
        await pg.click(f'#mBody [data-annex="{meet["id"]}"]'); await pg.wait_for_timeout(800)
        hsh = await pg.evaluate('location.hash'); summ = await pg.inner_text('#aSum'); desk = await pg.inner_text('#aDesk')
        ok('6.1 ปุ่มออกบัญชี → เปิดหน้าบัญชีพร้อมรายชื่อ', hsh == '#annex' and 'กานดา' in desk and '๒๓๔๕๖๗' in desk and '๑๒๓๔๕๖' in desk, summ)
        ok('6.2 หัวบัญชีมีมติและวันที่ประชุม', '๙/๒๕๖๙' in desk and '๑๐ ธันวาคม ๒๕๖๙' in desk, '')
        await shot(pg, '06_annex')
        await pg.click('#aDocx'); await pg.wait_for_timeout(2500)
        await pg.click('#aHtml'); await pg.wait_for_timeout(800)

        # 7 positions linkage
        await pg.goto(URL + '#positions'); await pg.wait_for_timeout(300)
        row = await pg.evaluate("[...document.querySelectorAll('#pBody tr')].map(r=>r.innerText).find(x=>x.includes('234567'))||''")
        ok('7 เลขที่ 234567 (อัตราว่าง) แสดงว่าขอแต่งตั้งในคำขอของกานดา', 'อัตราว่าง' in row and 'กานดา' in row, row.replace('\n', ' ')[:110])
        await shot(pg, '07_positions_after')

        # 8 overview + register + export
        await pg.goto(URL + '#overview'); await pg.wait_for_timeout(500)
        k1 = await pg.inner_text('#kpis'); await shot(pg, '08_overview_after')
        ok('8.1 ภาพรวมนับเพิ่ม (506 คำขอ · ผ่าน 363)', '506' in k1 and '363' in k1, k1.replace('\n', ' ')[:90])
        await pg.goto(URL + '#register'); await pg.wait_for_timeout(300)
        await pg.fill('#rQ', 'กานดา'); await pg.wait_for_timeout(300)
        rt = await pg.inner_text('#rBody')
        ok('8.2 ทะเบียนแสดงผ่าน มติ 9/2569 และไม่ขึ้นป้ายยังไม่มีเลขที่', 'ผ่าน' in rt and '9/2569' in rt and 'ยังไม่มีเลขที่' not in rt, rt.replace('\n', ' ')[:90])
        await pg.goto(URL + '#settings'); await pg.wait_for_timeout(300)
        await pg.click('#xExport'); await pg.wait_for_timeout(2500)

        dls = await pg.evaluate('window.__dl')
        for d in dls:
            fn = d['filename'].replace('/', '-')
            open(f'{OUT}/{fn}', 'wb').write(base64.b64decode(d['b64']))
        ok('9 ดาวน์โหลดไฟล์', len(dls) == 3, ', '.join(d['filename'] for d in dls))
        ok('ไม่มี error ใน JavaScript', not errs, '; '.join(errs)[:200])
        json.dump(log, open(f'{OUT}/log.json', 'w'), ensure_ascii=False)
        await b.close()

asyncio.run(main())
