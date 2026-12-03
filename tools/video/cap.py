import json, asyncio
from playwright.async_api import async_playwright
S='/home/claude/vid/shots/'
MINE=[{"oid":"DSGEB27-261203-1430ABC","store":"示範高爾夫","contact":"王小姐","submittedAt":"2026-12-03T14:30:00","status":"已送出","styles":2,"qty":5,"amount":44560,"lines":[{"sheet":"MENS","sku":"DS32MFKP71BEGG","size":"100(L)","qty":3,"price":9600},{"sheet":"WOMENS","sku":"DS32WFSP71NAVG","size":"64(S)","qty":2,"price":7880}]}]
async def handle(route):
    try: j=json.loads(route.request.post_data or '{}')
    except: j={}
    a=j.get('action')
    if a=='otp_send': return await route.fulfill(body='ok')
    if a=='otp_verify': return await route.fulfill(body=json.dumps({'token':'demo','email':j.get('email')}))
    if a=='mine': return await route.fulfill(body=json.dumps({'orders':MINE if STATE['mine'] else []}))
    return await route.fulfill(body='ok')
STATE={'mine':False}
async def main():
    async with async_playwright() as p:
        b=await p.chromium.launch(); pg=await b.new_page(viewport={'width':1440,'height':810},device_scale_factor=1.3334)
        await pg.route('**/script.google.com/**',handle); await pg.route('**/script.googleusercontent.com/**',handle)
        await pg.route('**/fonts.googleapis.com/**',lambda r:r.abort())
        async def shot(n): await pg.wait_for_timeout(500); await pg.screenshot(path=S+n+'.jpg',type='jpeg',quality=92)
        await pg.goto('http://localhost:8813/'); await pg.wait_for_timeout(2000)
        await shot('01_home')
        await pg.fill('#ac-email','store@example.com'); await shot('02_email')
        await pg.click('#ac-send'); await pg.wait_for_timeout(500); await pg.fill('#ac-code','483920'); await shot('03_code')
        await pg.click('#ac-verify'); await pg.wait_for_timeout(800); await shot('04_loggedin')
        await pg.fill('#d-store','示範高爾夫'); await pg.fill('#d-contact','王小姐'); await pg.fill('#d-phone','0912-345-678'); await shot('05_dealer')
        # filters
        await pg.evaluate("document.querySelector('#rail').scrollIntoView()"); await pg.locator('#tabs button').nth(1).click(); await pg.wait_for_timeout(400); await shot('06_women')
        await pg.locator('#tabs button').nth(0).click(); await pg.wait_for_timeout(400)
        await pg.evaluate("window.scrollTo(0, document.querySelector('.sgrp').getBoundingClientRect().top+scrollY-90)"); await shot('07_card')
        await pg.evaluate("window.scrollBy(0,330)"); await shot('08_r26')
        # photo zoom
        await pg.evaluate("window.scrollTo(0, document.querySelector('.sgrp .item').getBoundingClientRect().top+scrollY-120)")
        await pg.locator('.sgrp .item [data-pic="photo"]').first.click(); await pg.wait_for_timeout(900); await shot('09_photo')
        await pg.click('[data-zm="in"]'); await pg.click('[data-zm="in"]'); await shot('10_zoomin')
        await pg.keyboard.press('Escape'); await pg.wait_for_timeout(300)
        await pg.locator('.sgrp .item [data-pic="doll"]').first.click(); await pg.wait_for_timeout(700); await shot('11_doll')
        await pg.keyboard.press('Escape')
        # qty
        ins=pg.locator('.sgrp .item input[type=number]')
        vals=['2','3','3','1','1','2','2','1']
        for i,v in enumerate(vals): await ins.nth(i).fill(v)
        await pg.evaluate("document.activeElement.blur(); document.querySelector('.sgrp .item').scrollIntoView({block:'center'})"); await shot('12_qty')
        await pg.evaluate("window.scrollTo(0,0)"); await pg.locator('#tabs button').nth(1).click(); await pg.wait_for_timeout(500)
        ins2=pg.locator('.sgrp .item input[type=number]')
        for i2,v in enumerate(['2','2','1','0','0','0','0','0','2','3']):
            if v!='0': await ins2.nth(i2).fill(v)
        await pg.locator('body').click(position={'x':5,'y':400}); await pg.locator('#tabs button').nth(0).click(); await pg.wait_for_timeout(300)
        # overview
        await pg.click('#b-ov'); await pg.wait_for_timeout(800); await shot('13_overview')
        await pg.keyboard.press('Escape'); await pg.wait_for_timeout(300)
        await pg.click('#b-review'); await pg.wait_for_timeout(900); await shot('16_review')
        await pg.evaluate("document.querySelector('#overlay .panel')&&document.querySelector('#overlay .panel').scrollBy(0,2000)"); await shot('17_review_bottom')
        await pg.keyboard.press('Escape'); await pg.wait_for_timeout(300)
        STATE['mine']=True
        await pg.click('#v-mine'); await pg.wait_for_timeout(1500); await shot('18_mine')
        # chain
        await pg.click('#v-order'); await pg.wait_for_timeout(800)
        await pg.evaluate("window.scrollTo(0,0)"); await pg.wait_for_timeout(200)
        await pg.check('#chain'); await pg.wait_for_timeout(800)
        await pg.locator('#br-name').fill('台中店'); await shot('14_chain')
        await pg.click('#br-ok'); await pg.wait_for_timeout(800)
        await pg.evaluate("window.scrollTo(0, document.querySelector('.sgrp .item').getBoundingClientRect().top+scrollY-140)"); await pg.wait_for_timeout(400)
        await pg.evaluate("(document.querySelector('.sgrp .item .mx-wrap')||document.querySelector('.mx-wrap')).scrollIntoView({block:'center'})"); await pg.wait_for_timeout(300)
        ins=pg.locator('.sgrp .item input[type=number]:not([disabled])')
        n=await ins.count(); print('mx inputs',n)
        for i2,v in enumerate(['1','2','1','1','2','1']):
            if i2<n: await ins.nth(i2).fill(v)
        await pg.evaluate("document.activeElement.blur()"); await pg.evaluate("(document.querySelector('.mx-wrap')).scrollIntoView({block:'center'})"); await shot('15_chainmx')
        await pg.click('#b-ov'); await pg.wait_for_timeout(900)
        await pg.evaluate("(document.querySelector('#overlay .brtbl')).scrollIntoView({block:'center'})"); await pg.wait_for_timeout(300); await shot('15c_brtable')
        r=await pg.evaluate("(()=>{const r=document.querySelector('#overlay .brtbl').getBoundingClientRect();return [r.left,r.top,r.right,r.bottom].map(v=>Math.round(v*4/3))})()"); print('brtbl',r)
        await b.close()
asyncio.run(main())
