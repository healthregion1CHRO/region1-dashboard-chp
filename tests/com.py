import asyncio,base64
from playwright.async_api import async_playwright
U='http://localhost:8765/index.html'
async def main():
  async with async_playwright() as p:
    b=await p.chromium.launch();pg=await b.new_page(viewport={'width':1400,'height':950});errs=[];pg.on('pageerror',lambda e:errs.append(str(e)))
    await pg.add_init_script(path='mock.js');await pg.goto(U+'#settings');await pg.wait_for_timeout(700)
    for f in ['h2c.js','jspdf.js','docx.js']:await pg.add_script_tag(path=f)
    await pg.click('#demoAdd');await pg.wait_for_timeout(1500)
    await pg.goto(U+'#committee');await pg.wait_for_timeout(600)
    print('sum:',await pg.inner_text('#cSum'));print('stat:',(await pg.inner_text('#cStat')).replace(chr(10),' | '));await pg.screenshot(path='out/com_list.png',full_page=True)
    # add new set
    await pg.click('#cNew');await pg.wait_for_timeout(300)
    print('rows:',await pg.evaluate("document.querySelectorAll('#c_mem tbody tr').length"))
    print('no:',await pg.input_value('#c_no'));await pg.click('#c_lines label:has-text("นักกายภาพบำบัด")')
    await pg.fill('#c_mem tbody tr:nth-child(1) [data-f=name]','นายทดสอบ ใหม่');await pg.fill('#c_mem tbody tr:nth-child(1) [data-f=pos]','นักกายภาพบำบัดชำนาญการพิเศษ')
    await pg.screenshot(path='out/com_dlg.png')
    await pg.click('#cSave');await pg.wait_for_timeout(600)
    print('sets:',await pg.evaluate("[...window.__store.keys()].filter(k=>k.startsWith('committee/')).length"))
    # link to results
    await pg.click('#cList a[data-cm="นางอัมพร กรรมการ"]');await pg.wait_for_timeout(600)
    print('results:',location:=await pg.evaluate('location.hash'),await pg.inner_text('#sCount'))
    # datalist
    print('chair options:',await pg.evaluate("document.querySelectorAll('#sBody select[data-k=cm] option').length"))
    # annex grouping
    await pg.goto(U+'#meetings');await pg.wait_for_timeout(400);await pg.click('#mBody [data-annex="demo-m1"]');await pg.wait_for_timeout(800)
    print('annex:',await pg.inner_text('#aSum'));await pg.click('#aPdf');await pg.wait_for_timeout(12000)
    for d in await pg.evaluate('window.__dl'):open('out/'+d['filename'],'wb').write(base64.b64decode(d['b64']));print('dl',d['filename'])
    await pg.goto(U+'#settings');await pg.wait_for_timeout(300);await pg.click('#demoDel');await pg.click('#demoDel');await pg.wait_for_timeout(1500)
    print('after del:',await pg.evaluate("[...window.__store.keys()]"))
    print('errors',errs);await b.close()
asyncio.run(main())
