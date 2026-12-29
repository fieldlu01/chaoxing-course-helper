const fs=require('node:fs'),assert=require('node:assert/strict'),{chromium}=require('playwright-core');
(async()=>{
 const browser=await chromium.launch({channel:'msedge',ignoreDefaultArgs:['--disable-popup-blocking']});
 try{
 const page=await browser.newPage();
 const code=fs.readFileSync('chaoxing-course-downloader.user.js','utf8');
 const task='<form><div class="questionLi"><div class="mark_name">概述原理</div><textarea name="answer1"></textarea></div><button type="submit">提交</button></form>';
 const ctx=page.context();
 const errors=[];
 ctx.on('page',p=>p.on('pageerror',e=>errors.push(e.message)));
 await ctx.route('**/*',r=>{
   if(r.request().url().endsWith('/helper.js'))return r.fulfill({contentType:'application/javascript; charset=utf-8',body:code});
   const doc=r.request().url().includes('/task?')?task+'<script src="/helper.js"></script>':'<body></body>';
   return r.fulfill({contentType:'text/html; charset=utf-8',body:doc});
 });
 await page.goto('https://mooc1.chaoxing.com/course');
 const popup=page.waitForEvent('popup',{timeout:10000});
 const run=page.evaluate(async code=>{
 async function exercise(){
   let count=0;
   function ok(v,m){if(!v)throw Error(m);count++}
   const area=document.createElement('div');document.body.append(area);
   function setup(content){
     area.innerHTML='<div class="questionLi"><div class="mark_name">测试问题</div>'+content+'</div>';
     return readWorkQuestion(area.firstElementChild,0);
   }
   const parts=answerParts('**答案：**\n## 主要原理\n\n1. **电压**与电流\n2. 公式 2 * 3 = 6\n\n**解析：**不写入');
   ok(parts.vals[0]==='主要原理\n\n1. 电压与电流\n2. 公式 2 * 3 = 6',JSON.stringify(parts));
   ok(parts.why==='不写入','explanation');
   ok(answerText('**答案：** 2 * 3 = 6')==='2 * 3 = 6','product');
   ok(answerText('1. **甲**\n2. *乙*')==='1. 甲\n2. 乙','ordered list');
   ok(answerText('<p>甲</p><p>乙</p>')==='甲\n\n乙','paragraphs');
   ok(answerText('$\\frac{1}{2} \\times 4$')==='(1)/(2) × 4','formula');
   let q=setup('<textarea name="answer1"></textarea>');
   let events=0;area.addEventListener('input',()=>events++);area.addEventListener('change',()=>events++);
   ok(await fillQuestion(document,q,parts.vals,false)==='已填写','textarea');
   ok(events===2&&area.querySelector('textarea').value===parts.vals[0],'events');
   ok(await fillQuestion(document,q,['替换'],false)==='保留已有作答','preserve');
   ok(await fillQuestion(document,q,['替换'],true)==='已填写'&&area.querySelector('textarea').value==='替换','replace');
   q=setup('<input class="blankInput"><input class="blankInput">');
   ok(await fillQuestion(document,q,['错误'],false)==='答题框数量不匹配','length');
   ok(await fillQuestion(document,q,['甲','乙'],false)==='已填写'&&area.querySelectorAll('input')[1].value==='乙','blanks');
   q=setup('<input class="blankInput">');
   ok(await fillQuestion(document,{...q,type:'填空题'},['甲','乙'],false)==='答题框数量不匹配','missing blank');
   for(const type of ['简答题','论述题']){
     q=setup('<iframe class="edui-body-frame"></iframe><textarea id="answer1" hidden></textarea>');
     const body=area.querySelector('iframe').contentDocument.body,field=area.querySelector('textarea');
     body.contentEditable='true';
     field.value='草稿';
     ok(await fillQuestion(document,q,parts.vals,false)==='保留已有作答','hidden draft');
     field.value='';
     if(type==='论述题')window.UE={instants:{test:{body,sync(){field.value=body.innerHTML}}}};
     ok(await fillQuestion(document,q,parts.vals,false)==='已填写',type);
     ok(field.value===body.innerHTML && body.querySelectorAll('p').length===4&&!field.value.includes('解析'),type+' sync');
     delete window.UE;
   }
   q=setup('<div contenteditable="true"></div>');
   ok(await fillQuestion(document,q,['第一段\n第二段 < 3'],true)==='已填写'&&area.querySelectorAll('p').length===2,'rich text');
   q=setup('<div class="answerBg"><span data="A"></span><span class="answer_p">选项甲</span><input type="radio" name="c"></div><div class="answerBg"><span data="B"></span><span class="answer_p">选项乙</span><input type="radio" name="c"></div>');
   q.options.reverse();q.options[0].name='A';q.options[1].name='B';
   ok(await fillQuestion(document,q,['A'],false)==='已填写'&&area.querySelectorAll('input')[1].checked,'option shuffle');
   area.innerHTML=area.innerHTML.replaceAll('radio','checkbox');
   ok(await fillQuestion(document,q,['A','B'],true)==='已填写'&&area.querySelectorAll(':checked').length===2,'multi');
   area.append(area.firstElementChild.cloneNode(true));
   ok(await fillQuestion(document,q,['A'],true)==='题干不匹配或重复','ambiguous');
   const p={key:'work:888',name:'未提交练习',taskUrl:'https://mooc1.chaoxing.com/mooc2/work/task?workId=888',source:'work',status:'未提交'};
   p.url=p.taskUrl;
   aiSession={url:'https://example.org/v1',model:'test',key:'',remember:false};
   window.confirm=()=>true;
   window.GM_xmlhttpRequest=req=>{req.onload({status:200,responseText:JSON.stringify({choices:[{message:{content:JSON.stringify({answer:['**第一段**\n\n第二段'],explanation:'不能出现在答题框'})}}]})});};
   openAIHelper(p);
   const box=$('#cx-ai').shadowRoot;
   const start=box.querySelector('#start');
   for(let i=0;i<100&&start.disabled;i++)await sleep(20);
   ok(!start.disabled,'loaded');
   start.click();
   ok(!box.querySelector('#review').hidden,'review');
   box.querySelector('#cancelRun').click();
   await sleep(20);
   ok(!start.disabled,'cancel');
   start.click();
   await new Promise(resolve=>box.querySelector('#proceed').addEventListener('click',resolve,{once:true}));
   for(let i=0;i<250&&start.disabled;i++)await sleep(40);
   ok(box.querySelector('output').textContent.includes('已填写 1 题'),box.querySelector('output').textContent);
   return count;
 }
 return eval(code.slice(0,code.indexOf('  (function bootstrap()')).replace("mode:'closed'","mode:'open'")+'return ('+exercise.toString()+')();})();');
 },code);
 const confirm=page.locator('#proceed');
 await confirm.waitFor({timeout:5000});
 await page.waitForFunction(()=>!navigator.userActivation.isActive);
 await confirm.click();
 const n=await run;
 const tab=await popup;
 assert.equal(await tab.locator('textarea').inputValue(),'第一段\n\n第二段');
 assert.ok(tab.url().includes('/task?workId=888'));assert.deepEqual(errors,[]);
 console.log('Fill checks passed:',n,'new tab and plain text confirmed');
 }finally{await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1});
