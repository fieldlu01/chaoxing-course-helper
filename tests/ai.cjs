const fs=require('node:fs'),{chromium}=require('playwright-core');
(async()=>{
 const browser=await chromium.launch({channel:'msedge'});
 try{
 const page=await browser.newPage({viewport:{width:375,height:750}});
 await page.route('**/*',r=>r.fulfill({contentType:'text/html',body:'<body></body>'}));
 await page.goto('https://mooc1.chaoxing.com/course');
 await page.addScriptTag({path:require.resolve('docx')});
 await page.exposeFunction('xmlOf',async bytes=>(await require('jszip').loadAsync(Buffer.from(bytes))).file('word/document.xml').async('string'));
 const result=await page.evaluate(async code=>{
 async function exercise(){
 let count=0;
 const check=(ok,name)=>{if(!ok)throw Error(name);count++};
 let settings={},sent=[],mode='ok',stop=false;
 window.GM_getValue=(k,v)=>settings[k]??v;
 window.GM_setValue=(k,v)=>settings[k]=v;
 window.GM_xmlhttpRequest=r=>{
   sent.push(r);
   if(mode==='hang')return {abort(){stop=true;r.onabort()}};
   setTimeout(()=>{r.onload({status:mode==='error'?401:200,responseText:mode==='invalid'?'{}':JSON.stringify({choices:[{message:{content:'B. 乙\n简要解析'}}]})});r.onloadend()},1);
 };
 const p={key:'work:abc',name:'测试章节',source:'chapter',questions:[1,2].map(i=>({no:i,type:'单选题（2 分）',stem:'问题'+i,options:[{name:'B',text:'乙'}],mine:'个人记录',correct:'平台标答',analysis:'平台解析'}))};
 ingestPaper(p);ui.tab='papers';ui.filter='pdf';setCollapsed(false);render();
 check(sent.length===0,'silent');
 check(panelEl.scrollWidth===panelEl.clientWidth,'width');
 check(aiEndpoint('https://example.org/v1/')==='https://example.org/v1/chat/completions','base');
 check(aiEndpoint('http://127.0.0.1:80/v1/chat/completions').endsWith('/v1/chat/completions'),'local');
 for(const u of ['http://remote.test','https://a:b@test','https://example.org?token=x','file:///abc']){
   let failed=false;try{aiEndpoint(u)}catch{failed=true}check(failed,'reject '+u);
 }
 let fail=false;try{aiQuestion({stem:'问题 我的答案：A'})}catch{fail=true}check(fail,'private text');
 const $ai=s=>$('#cx-ai').shadowRoot.querySelector(s);
 const click=s=>$ai(s).click();
 const until=async f=>{for(let i=0;i<150;i++){if(f())return;await sleep(10)}throw Error('timeout '+$ai('output').textContent)};
 Array.from(shadow.querySelectorAll('.chip')).find(x=>x.textContent==='AI 配置').click();
 check(ui.filter==='pdf','filter preserved');
 $ai('#url').value='https://example.org/v1';$ai('#model').value='mock';$ai('#key').value='secret-fixture';click('#save');
 check(!settings[AI_STORAGE]&&!JSON.stringify(localStorage).includes('secret-fixture'),'memory');
 click('#test');await until(()=>!$ai('#test').disabled);
 check(sent.length===1&&!sent[0].data.includes('问题'),'test no course');
 $ai('#remember').checked=true;click('#save');check(settings[AI_STORAGE].model==='mock','save');
 click('#close');await until(()=>!$('#cx-ai'));
 $('[aria-label="AI 答题"]').click();await until(()=>$ai('select').options.length===4);
 check($ai('select').value==='pending','default pending');$ai('select').value='0';
 window.confirm=()=>false;click('#start');check(sent.length===1,'cancel');
 window.confirm=()=>true;click('#start');await until(()=>!$ai('#start').disabled);
 check(sent.length===2&&$ai('pre').textContent.includes('B. 乙'),'single answer');
 const r=sent[1];
 check(r.anonymous&&r.headers.Authorization==='Bearer secret-fixture'&&!/个人记录|平台标答|平台解析|secret-fixture|2 分/.test(r.data),'minimal payload');
 check(r.url==='https://example.org/v1/chat/completions'&&JSON.parse(r.data).model==='mock','request');
 $ai('select').value='all';click('#start');await until(()=>!$ai('#start').disabled);
 check(sent.length===3&&$ai('pre').textContent.includes('问题2'),'resume');
 let md,blob;saveText=t=>md=t;saveBlobFile=b=>blob=b;
 click('#md');check(md.includes('AI 建议')&&!md.includes('个人记录')&&!md.includes('平台标答'),'md');
 click('#word');await until(()=>blob);
 const xml=await window.xmlOf(Array.from(new Uint8Array(await blob.arrayBuffer())));
 check(xml.includes('AI 建议')&&xml.includes('B. 乙')&&!xml.includes('个人记录'),'word');
 $ai('select').value='0';
 for(const m of ['error','invalid']){mode=m;click('#start');await until(()=>!$ai('#start').disabled);check(/401|未收到有效/.test($ai('output').textContent),m)}
 mode='hang';click('#start');click('#stop');await until(()=>!$ai('#start').disabled);
 check(stop&&$ai('pre').textContent.includes('问题2'),'stop retains');
 click('#close');await until(()=>!$('#cx-ai'));
 mode='ok';sent=[];
 history.replaceState({},'', '/mooc2/work/task?workId=4123');
 document.body.innerHTML='<h1>待完成练习</h1>'+[1,2,3].map(n=>
   '<div class="questionLi" data="'+n+'" typename="单选题"><div class="mark_name"><span class="qtContent">测试题'+n+'</span></div>'+
   '<ul><li role="radio" aria-checked="'+(n===1)+'"><i>A.</i><a class="after">选项甲</a></li><li role="radio"><i>B.</i><a class="after">选项乙</a></li></ul></div>').join('');
 const active=scanDocument(document).find(x=>x.key==='work:4123');
 check(active?.status==='部分作答'&&active.questions.length===3,'open work');
 check(active.questions[0].mine==='A. 选项甲'&&!active.questions[1].mine,'checked only');
 ingest(active);render();
 rowEls.get('work:4123').row.querySelector('.ai-action').click();
 await until(()=>$ai('select').options.length===5);
 check($ai('select').value==='pending'&&!sent.length,'first pending');
 $ai('select').value='pending';click('#start');await until(()=>!$ai('#start').disabled);
 check(sent.length===2&&sent[0].data.includes('测试题2')&&sent[1].data.includes('测试题3'),'pending only');
 check(sent.every(r=>r.data.includes('选项甲')&&r.data.includes('选项乙')&&!r.data.includes('测试题1')),'options and isolation');
 click('#md');check(md.includes('### 2.')&&md.includes('### 3.')&&!md.includes('测试题1'),'original numbers');
 check(document.querySelectorAll('[aria-checked=true]').length===1&&!active.questions[1].mine,'no page edits');
 click('#close');await until(()=>!$('#cx-ai'));sent=[];
 document.querySelector('[aria-checked=true]').setAttribute('aria-checked','false');
 const fresh=scanDocument(document).find(x=>x.key==='work:4123');
 ingest(fresh);render();check(papers.get('work:4123').status==='未作答','clear answer');
 rowEls.get('work:4123').row.querySelector('.ai-action').click();
 await until(()=>$ai('select').options.length===5);
 click('#start');await until(()=>!$ai('#start').disabled);
 check(sent.length===3&&sent.every((r,i)=>r.data.includes('测试题'+(i+1))),'fully unanswered AI');
 blob=null;
 await runPaperTask('work:4123',{format:'docx',fields:{stem:true,mine:true,correct:true}});
 const blankXML=await window.xmlOf(Array.from(new Uint8Array(await blob.arrayBuffer())));
 check(blankXML.includes('测试题3')&&blankXML.includes('B. 选项乙')&&blankXML.includes('未作答')&&blankXML.includes('未识别到标准答案')&&!blankXML.includes('简要解析'),'unanswered Word');
 check(sent.length===3,'ordinary export does not call AI');
 $ai('#url').value='https://other.test';$ai('#url').dispatchEvent(new Event('input'));check(!$ai('#key').value,'changed address');
 click('#reset');check(!settings[AI_STORAGE]&&!aiSession,'forget');
 return count;
 }
 return eval(code.slice(0,code.indexOf('  (function bootstrap()')).replace("mode:'closed'","mode:'open'")+'return ('+exercise.toString()+')();})();');
 },fs.readFileSync('chaoxing-course-downloader.user.js','utf8'));
 console.log('AI checks passed:',result);
 }finally{await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1});
