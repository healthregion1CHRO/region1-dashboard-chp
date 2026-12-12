import asyncio,base64
from playwright.async_api import async_playwright
U='http://localhost:8765/index.html'
async def main():
  async with async_playwright() as p:
    b=await p.chromium.launch();pg=await b.new_page(viewport={'width':1400,'height':950});errs=[];pg.on('pageerror',lambda e:errs.append(str(e)))
    await pg.add_init_script(path='mock.js');await pg.goto(U+'#settings');await pg.wait_for_timeout(700)
    await pg.add_script_tag(path='xlsx.js')
    await pg.click('#demoAdd');await pg.wait_for_timeout(1500)
    print('badge:',await pg.inner_text('#dueBadge'))
    await pg.goto(U+'#due');await pg.wait_for_timeout(600)
    print('kpi:',(await pg.inner_text('#dKpi')).replace('\n',' '));print('rows:',(await pg.inner_text('#dBody')).replace('\n',' | ')[:600])
    await pg.screenshot(path='out/due1.png')
    # auto set none
    await pg.click('#dAuto');await pg.wait_for_timeout(800);print('after auto kpi:',(await pg.inner_text('#dKpi')).replace('\n',' '))
    # mark D05 received
    await pg.click('#dBody [data-fix="D05"]');await pg.wait_for_timeout(600)
    print('D05 fix1:',await pg.evaluate("window.__store.get('recs/D05').fix1"))
    print('D06 due2:',await pg.evaluate("window.__store.get('recs/D06').due2"))
    await pg.click('#dMsg');await pg.wait_for_timeout(400);await pg.screenshot(path='out/due_msg.png')
    print('msg:',(await pg.input_value('#dmsgList textarea'))[:400])
    await pg.click('#dmsgDlg button[value=cancel]')
    await pg.click('#dXlsx');await pg.wait_for_timeout(1500)
    for d in await pg.evaluate('window.__dl'):print('dl',d['filename'])
    await pg.goto(U+'#results');await pg.wait_for_timeout(400);await pg.select_option('#sF','overdue');await pg.wait_for_timeout(300);print('results overdue:',await pg.inner_text('#sCount'))
    print('errors',errs);await b.close()
asyncio.run(main())
