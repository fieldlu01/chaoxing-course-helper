const fs=require('node:fs'),{chromium}=require('playwright-core'),assert=require('node:assert/strict');
(async()=>{
 const browser=await chromium.launch({channel:'msedge'});
 try{
 const page=await browser.newPage({viewport:{width:375,height:800}}),errors=[];
 page.setDefaultTimeout(5000);
 page.on('pageerror',e=>errors.push(e.message));
 const code=fs.readFileSync('chaoxing-course-downloader.user.js','utf8');
 await page.route('**/*',r=>{
   const u=new URL(r.request().url());
   let body='<body></body>';
   if(u.hostname==='mooc1-1.chaoxing.com')body='<h1>旧课测验</h1><div class="TiMu"><div class="Zy_TItle">【单选题】题目</div><div class="Py_answer">我的答案：A</div></div>';
   if(u.pathname.includes('login'))body='<form id="loginForm"></form>';
   return r.fulfill({contentType:'text/html; charset=utf-8',body});
 });
 await page.addInitScript('document.addEventListener('+JSON.stringify('DOMContentLoaded')+',()=>{'+code+'});');
 await page.goto('https://mooc1.chaoxing.com/login');
 assert.equal(await page.locator('#cxdl-host').count(),0);
 await page.goto('https://mooc2-ans.chaoxing.com/course');
 await page.locator('#cxdl-host').waitFor({state:'attached'});
 await page.evaluate(()=>{
   const f=document.createElement('iframe');
   f.src='https://mooc1-1.chaoxing.com/chapter?oldWorkId=54a04f1234567890abcdef1234567890&knowledgeid=1';
   document.body.appendChild(f);
 });
 await page.waitForFunction(()=>document.querySelector('#cxdl-host').shadowRoot.querySelector('#n-papers').textContent==='1');
 await page.locator('[data-t="papers"]').click();
 await page.getByText('旧课测验',{exact:true}).first().waitFor({state:'attached'});
 await page.getByRole('button',{name:'AI 答题',exact:true}).click();
 await page.keyboard.press('Escape');
 await page.waitForTimeout(100);
 await page.evaluate(()=>{
   const section=document.createElement('div');
   section.innerHTML='<div class="questionLi"><div class="mark_name">电机测试</div><div class="answerBg"><span data="A"></span><span class="answer_p">交流</span><input type="radio" value="A"></div></div>';
   document.body.appendChild(section);
 });
 await page.locator('.stt').filter({hasText:'未作答'}).first().waitFor({state:'attached'});
 await page.locator('#collapse').click();
 await page.locator('input[type=radio]').check();
 await page.locator('#fab').click();
 await page.waitForFunction(()=>document.querySelector('#cxdl-host').shadowRoot.querySelectorAll('.stt').length===2 &&
   !document.querySelector('#cxdl-host').shadowRoot.querySelector('.list').textContent.includes('未作答'));
 await page.locator('[data-t="docs"]').click();
 await page.evaluate(()=>{
   const link=document.createElement('a');link.href='/课件.xlsx';link.textContent='课件.xlsx';
   document.body.append(link);history.pushState({},'', '/course?chapterId=2');
 });
 await page.getByText('课件.xlsx',{exact:true}).first().waitFor({state:'attached'});
 await page.waitForTimeout(2700);
 for(const w of [320,375,480,1280]){
   await page.setViewportSize({width:w,height:800});
   await page.waitForTimeout(100);
   for(const tab of ['docs','papers','videos']){
    await page.locator('[data-t="'+tab+'"]').click();
    const overflow=await page.locator('.panel').evaluate(el=>el.scrollWidth-el.clientWidth);
    assert.ok(overflow<=1,w+' '+tab+' overflow='+overflow);
   }
 }
 assert.deepEqual(errors,[]);
 console.log('Bootstrap, login, cross-frame, dynamic resources and 12 viewport/tab checks passed');
 }finally{await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1});
