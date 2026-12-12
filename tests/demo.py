import asyncio,base64
from playwright.async_api import async_playwright
U='http://localhost:8765/index.html'
async def main():
  async with async_playwright() as p:
    b=await p.chromium.launch();pg=await b.new_page(viewport={'width':1400,'height':950});errs=[]
    pg.on('pageerror',lambda e:errs.append(str(e)))
    await pg.add_init_script(path='mock.js');await pg.goto(U+'#settings');await pg.wait_for_timeout(700)
    await pg.add_script_tag(path='docx.js')
    print('import panel visible before:',await pg.is_visible('#importPanel'))
    await pg.click('#demoAdd');await pg.wait_for_timeout(1500)
    print('note:',await pg.inner_text('#demoNote'));print('import panel visible after demo:',await pg.is_visible('#importPanel'))
    await pg.screenshot(path='out/d1_settings.png',full_page=True)
    await pg.goto(U+'#overview');await pg.wait_for_timeout(500);print('overview:',(await pg.inner_text('#kpis')).replace('\n',' ')[:150]);await pg.screenshot(path='out/d2_overview.png')
    await pg.goto(U+'#register');await pg.wait_for_timeout(400);print('register:',await pg.inner_text('#rCount'));await pg.screenshot(path='out/d3_register.png')
    await pg.goto(U+'#results');await pg.wait_for_timeout(400);await pg.select_option('#sF','overdue');await pg.wait_for_timeout(300)
    print('overdue:',(await pg.inner_text('#sBody')).replace('\n',' ')[:100]);await pg.select_option('#sF','open');await pg.wait_for_timeout(300);await pg.screenshot(path='out/d4_results.png')
    await pg.goto(U+'#meetings');await pg.wait_for_timeout(400);print('meetings:',(await pg.inner_text('#mBody')).replace('\n',' | ')[:300]);await pg.screenshot(path='out/d5_meet.png')
    await pg.click('#mBody [data-annex="demo-m1"]');await pg.wait_for_timeout(800)
    print('annex:',await pg.inner_text('#aSum'));await pg.screenshot(path='out/d6_annex.png')
    await pg.click('#aDocx');await pg.wait_for_timeout(2500)
    await pg.goto(U+'#positions');await pg.wait_for_timeout(300);print('vac:',(await pg.inner_text('#pBody')).replace('\n',' ')[:300]);await pg.screenshot(path='out/d7_pos.png')
    # open D04 for duplicate warning
    await pg.goto(U+'#register');await pg.wait_for_timeout(300);await pg.evaluate("openRec('D04')") if False else None
    await pg.fill('#rQ','พรทิพย์');await pg.wait_for_timeout(300);await pg.click('#rBody tr.click');await pg.wait_for_timeout(400)
    print('vacHint D04:',(await pg.inner_text('#vacHint')).replace('\n',' ')[:120]);await pg.screenshot(path='out/d8_dup.png')
    await pg.click('#dSave');await pg.wait_for_timeout(500)
    print('D04 demo kept after save:',await pg.evaluate("window.__store.get('recs/D04').demo"))
    await pg.goto(U+'#settings');await pg.wait_for_timeout(300);await pg.click('#demoShow');await pg.wait_for_timeout(300)
    await pg.goto(U+'#overview');await pg.wait_for_timeout(400);print('hidden overview:',(await pg.inner_text('#kpis')).replace('\n',' ')[:80])
    await pg.goto(U+'#settings');await pg.wait_for_timeout(300);await pg.click('#demoShow');await pg.click('#demoDel');await pg.click('#demoDel');await pg.wait_for_timeout(1500)
    print('after delete keys:',await pg.evaluate("[...window.__store.keys()]"))
    for d in await pg.evaluate('window.__dl'):open('out/'+d['filename'],'wb').write(base64.b64decode(d['b64']));print('dl',d['filename'])
    print('errors',errs);await b.close()
asyncio.run(main())
