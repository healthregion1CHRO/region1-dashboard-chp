import asyncio
from playwright.async_api import async_playwright
U='http://localhost:8765/index.html'
async def main():
  async with async_playwright() as p:
    b=await p.chromium.launch();ctx=await b.new_context(viewport={'width':1400,'height':900});pg=await ctx.new_page();errs=[];pg.on('pageerror',lambda e:errs.append(str(e)))
    await pg.add_init_script(path='mock.js');await pg.goto(U);await pg.wait_for_timeout(900)
    print('login visible:',await pg.is_visible('#login'),'admin btn:',await pg.is_visible('#lgAdmin'))
    await pg.screenshot(path='out/login.png')
    await pg.click('#lgAdmin');await pg.wait_for_timeout(500)
    print('after admin, login visible:',await pg.is_visible('#login'),'who:',await pg.inner_text('#whoName'))
    await pg.goto(U+'#settings');await pg.wait_for_timeout(400);await pg.click('#demoAdd');await pg.wait_for_timeout(1500)
    await pg.goto(U+'#users');await pg.wait_for_timeout(400);await pg.click('#accAll');await pg.wait_for_timeout(800)
    codes=await pg.evaluate("[...document.querySelectorAll('#accNew tr')].map(r=>[...r.cells].map(c=>c.innerText))")
    print('codes:',len(codes),codes[:3]);code={c[0]:c[1] for c in codes}
    await pg.screenshot(path='out/acc_dlg.png');await pg.click('#accDlg button[value=cancel]');await pg.wait_for_timeout(300);await pg.screenshot(path='out/users.png',full_page=True)
    await pg.click('#logoutBtn');await pg.wait_for_timeout(400);print('after logout login visible:',await pg.is_visible('#login'))
    lab=[k for k in code if '(รพศ.ลำปาง)' in k][0]
    await pg.select_option('#lgOrg','รพศ.ลำปาง');await pg.fill('#lgCode','WRONG');await pg.click('#lgGo');await pg.wait_for_timeout(400);print('err:',await pg.inner_text('#lgErr'))
    await pg.fill('#lgCode',code[lab].lower());await pg.click('#lgGo');await pg.wait_for_timeout(600)
    print('logged as:',await pg.inner_text('#whoName'))
    print('nav:',await pg.evaluate("[...document.querySelectorAll('#nav a')].filter(a=>!a.hidden).map(a=>a.innerText.trim())"))
    await pg.goto(U+'#register');await pg.wait_for_timeout(400);print('register count:',await pg.inner_text('#rCount'))
    print('names:',await pg.evaluate("[...document.querySelectorAll('#rBody tr b')].map(b=>b.innerText)"))
    await pg.goto(U+'#results');await pg.wait_for_timeout(400);print('hash after results:',await pg.evaluate('location.hash'),'visible section:',await pg.evaluate("[...document.querySelectorAll('section[data-tab]')].find(s=>!s.hidden).dataset.tab"))
    await pg.goto(U+'#register');await pg.wait_for_timeout(300);await pg.click('#rNew');await pg.wait_for_timeout(300)
    print('org options:',await pg.eval_on_selector_all('#f_prov option','e=>e.map(o=>o.value)'),'st disabled:',await pg.is_disabled('#f_st'))
    await pg.screenshot(path='out/agency_new.png');await pg.keyboard.press('Escape')
    await pg.goto(U+'#overview');await pg.wait_for_timeout(400);await pg.screenshot(path='out/agency_overview.png');print('kpis:',(await pg.inner_text('#kpis')).replace('\n',' ')[:100])
    # reload persists
    # สสจ. scope
    await pg.click('#logoutBtn');lab2=[k for k in code if '(สสจ.เชียงราย)' in k][0]
    await pg.select_option('#lgOrg','สสจ.เชียงราย');await pg.fill('#lgCode',code[lab2]);await pg.click('#lgGo');await pg.wait_for_timeout(600)
    await pg.goto(U+'#register');await pg.wait_for_timeout(400);print('สสจ.เชียงราย names:',await pg.evaluate("[...document.querySelectorAll('#rBody tr b')].map(b=>b.innerText)"))
    await pg.click('#logoutBtn');await pg.click('#lgAdmin');await pg.wait_for_timeout(400);await pg.goto(U+'#users');await pg.wait_for_timeout(500);print('logins col:',await pg.evaluate("[...document.querySelectorAll('#accBody tr')].filter(r=>!r.innerText.includes('ยังไม่เคย')).map(r=>r.cells[1].innerText.split('\\n')[0])"));await pg.screenshot(path='out/users2.png');print('errors',errs);await b.close()
asyncio.run(main())
