import asyncio,base64
from playwright.async_api import async_playwright
U='http://localhost:8765/index.html'
async def main():
  async with async_playwright() as p:
    b=await p.chromium.launch();pg=await b.new_page(viewport={'width':1400,'height':950});errs=[]
    pg.on('pageerror',lambda e:errs.append(str(e)))
    await pg.add_init_script(path='mock.js');await pg.goto(U+'#settings');await pg.wait_for_timeout(700)
    for f in ['h2c.js','jspdf.js','docx.js']:await pg.add_script_tag(path=f)
    await pg.click('#demoAdd');await pg.wait_for_timeout(1500)
    # make many people for long-table test: add D01 clones in same meeting
    await pg.evaluate("""async()=>{const db=await window.claude.use('db');const base=window.__store.get('recs/D02');for(let i=0;i<0;i++){await db.doc('recs/X'+i).set({...base,id:'X'+i,name:'นางทดสอบ'+i+' หลายแถว',nn:String(300000+i)})}}""")
    await pg.wait_for_timeout(500)
    await pg.goto(U+'#meetings');await pg.wait_for_timeout(400)
    await pg.click('#mBody [data-annex="demo-m1"]');await pg.wait_for_timeout(800)
    print(await pg.inner_text('#aSum'))
    await pg.screenshot(path='out/a_prev.png');await pg.click('#aPdf');await pg.wait_for_timeout(12000);await pg.click('#aDocx');await pg.wait_for_timeout(3000)
    for d in await pg.evaluate('window.__dl'):open('out/'+d['filename'],'wb').write(base64.b64decode(d['b64']));print('dl',d['filename'])
    print('errors',errs);await b.close()
asyncio.run(main())
