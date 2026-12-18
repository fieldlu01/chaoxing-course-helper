const fs=require('node:fs'),{chromium}=require('playwright-core'),assert=require('node:assert/strict');
(async()=>{
 const browser=await chromium.launch({channel:'msedge'});
 try{
 const page=await browser.newPage({acceptDownloads:true});
 if(process.env.DEBUG_TEST){
 page.on('request',r=>console.log(r.url().slice(0,100)));page.on('pageerror',e=>console.log(e.message));page.on('console',m=>console.log(m.text().slice(0,100)));
 await page.addInitScript(()=>window.addEventListener('message',e=>console.log(e.data.type,e.origin)));
 }
 const code=fs.readFileSync('chaoxing-course-downloader.user.js','utf8');
 const files=new Map(),events=[],errors=[];
 page.on('pageerror',err=>errors.push(err.message));
 page.on('download',d=>events.push((async()=>files.set(d.suggestedFilename(),fs.readFileSync(await d.path())))()));
 const contents={'a.pdf':'%PDF-1.4\nfirst','b.pptx':'PK-second'};
 await page.route('**/*',async r=>{
   const url=new URL(r.request().url()),name=url.pathname.slice(1);
   if(url.hostname==='pan-yz.chaoxing.com'){
     if(name==='worker.js')return r.fulfill({contentType:'application/javascript; charset=utf-8',body:code});
     if(name==='a.pdf')await new Promise(res=>setTimeout(res,180));
     const file={download:'https://cdn.chaoxing.com/'+name,name,filesize:contents[name].length};
     return r.fulfill({contentType:'text/html; charset=utf-8',body:'<script>var fileinfo='+JSON.stringify(file)+';</script><script src="/worker.js"></script>'});
   }
   if(url.hostname==='cdn.chaoxing.com')return r.fulfill({headers:{'Access-Control-Allow-Origin':'*'},contentType:'application/octet-stream',body:contents[name]});
   return r.fulfill({contentType:'text/html',body:'<body></body>'});
 });
 await page.goto('https://mooc1.chaoxing.com/course?courseId=1&classId=2');
 const n=await page.evaluate(async code=>{
 async function exercise(){
 let count=0;
 const check=(ok,name)=>{if(!ok)throw Error(name);count++};
 const html=s=>new DOMParser().parseFromString(s,'text/html');
 const rejected=async fn=>{try{await fn();return false}catch{return true}};
 const preview=previewFile("fileinfo = {download:'https://example.org/f?x=1&amp;fn=a%20b.docx',filesize:12};");
 check(preview?.size===12&&preview.name==='a b.docx','preview file');
 check(!previewFile('fileinfo = {download:"javascript:bad"};'),'protocol');
 const archive = parseCards(html("<iframe data='"+JSON.stringify({objectid:'z1',name:'教材.zip'})+"'></iframe>"),null);
 check(archive[0]?.name==='教材.zip','zip');
 const urls=[];
 getDoc=async u=>{urls.push(new URL(u));return html(u.includes('dataId=')?' ':"<dt onclick=\"toOpen('file','afolder',12,'','','',0,0,'','sign')\"></dt>");};
 await scanDataArea(ctx(),()=>{});check(urls[1]?.searchParams.get('enc')==='sign','folder enc');
 const items=['a.pdf','b.pptx'].map((name,i)=>({name,dataId:String(i+1),key:'doc:'+i,kind:'doc',group:groupOf(extOf(name)),objectid:''}));
 previewUrlByDataId=async it=>'https://pan-yz.chaoxing.com/'+it.name;
 items.forEach(item=>ingest(item));
 enqueue(items.map(x=>x.key));
 for(let i=0;i<150&&running;i++)await sleep(30);
 for(const it of items)check(statusMap.get(it.key).state==='done','preview '+it.name+JSON.stringify(statusMap.get(it.key)));
 check(!pendingTasks.size&&!previewWaiters.size&&!document.querySelector('[data-cxdl-worker]'),'cleanup');
 const testData=new Uint8Array(4194304+11);testData[0]=12;testData[4194304]=96;testData[testData.length-1]=33;
 let parts=0;
 window.GM_xmlhttpRequest=r=>{
   const [a,b]=r.headers.Range.slice(6).split('-').map(Number);parts++;
   r.onload({status:206,responseHeaders:'Content-Range: bytes '+a+'-'+b+'/'+testData.length,response:testData.slice(a,b+1).buffer});
 };
 const blob=await fetchVideoBlob('https://cdn.chaoxing.com/v',testData.length);
 const bytes=new Uint8Array(await blob.arrayBuffer());
 check(parts===2&&bytes.length===testData.length&&bytes.every((v,i)=>v===testData[i]),'joined bytes');
 const resp=(status,responseHeaders,response)=>window.GM_xmlhttpRequest=r=>r.onload({status,responseHeaders,response});
 resp(206,'Content-Range: bytes 20-22/30',new ArrayBuffer(3));check(await rejected(()=>fetchVideoBlob('x',3)),'range mismatch');
 resp(200,'Content-Length: 14',new ArrayBuffer(10));check(await rejected(()=>gmBinary('x')),'short');
 resp(200,'Content-Type: text/html',new TextEncoder().encode('<html>login').buffer);check(await rejected(()=>gmBinary('x')),'login');
 resp(200,'',new ArrayBuffer(0));check(await rejected(()=>gmBinary('x')),'empty');
 resp(403,'',new ArrayBuffer(12));check(await rejected(()=>gmBinary('x')),'permission');
 resp(200,'',new TextEncoder().encode('#EXTM3U').buffer);check(await rejected(()=>fetchVideoBlob('x',7)),'playlist');
 httpGet=async()=>({text:JSON.stringify({httpmd:'https://example.org/a.mp3',length:4})});
 const info=await videoInfo('audio');check(info.download.endsWith('.mp3'),'media address');
 let copied='';
 copyText=async value=>{copied=value;return true};
 await copyLink({kind:'video',dataId:'75'});
 check(copied.includes('downloadData?')&&new URL(copied).searchParams.get('dataId')==='75','video dataId only');
 const dataVideo={key:'onlydata',name:'资料视频.mp4',kind:'video',dataId:'75'};
 ingest(dataVideo);
 resp(200,'Content-Length: 4',new Uint8Array([1,2,3,4]).buffer);
 await runVideoTask(dataVideo.key);
 check(statusMap.get(dataVideo.key).state==='done','data video');
 const audio={key:'audio',name:'录音.mp3',kind:'video',objectid:'audio'};ingest(audio);
 resp(200,'Content-Length: 4',new Uint8Array([73,68,51,1]).buffer);await runVideoTask('audio');
 check(statusMap.get('audio').state==='done','audio');
 const item={key:'file',objectid:'z',dataId:'3',name:'文档.docx',kind:'doc'};
 ingest(item);fetchByFrame=async()=>{throw Error('test')};resolveByHtml=async()=>null;
 window.GM_xmlhttpRequest=r=>{check(r.url.includes('/coursedata/downloadData?')&&r.url.includes('dataId=3'),'fallback url');r.onload({status:200,response:new Uint8Array([80,75,1,2]).buffer})};
 await runDocTask('file');check(statusMap.get('file').state==='done','doc fallback');
 resp(200,'Content-Type: text/html',new ArrayBuffer(30));await runDocTask('file');check(statusMap.get('file').state==='error','no false success');
 const x=parseWorkQuestions('<div class="questionLi" data="12"><div class="mark_name"><b class="qtContent">问题</b></div><div class="answerBg"><span data="B"></span><p class="answer_p">选项</p></div><input id="answer12" value="B"></div>')[0];
 check(x?.mine==='B. 选项','answerBg');
 check(parseWorkQuestions('<div class="questionLi"><div class="mark_name">问题</div><ul class="mark_letter"><li>A. 甲</li></ul></div>')[0].options[0].text==='甲','letter');
 const q=quizQuestions({data:{questionList:[{type:1,answer:[{name:'A',content:'甲'},{name:'B',content:'乙'}],personAnswer:{myoption:'A'}}]}})[0];
 check(!q.correct&&q.mine==='A. 甲','options not answers');
 const pendingChapter=html('<div class="TiMu"><div class="Zy_TItle"><i>7</i>【单选题】未答章节</div><ul class="Zy_ulTop"><li><i>A</i><a>甲</a></li><li><i>B</i><a>乙</a></li></ul></div>');
 const q7=parseWorkQuestions(pendingChapter)[0];
 check(q7.no===7&&q7.options.length===2&&!q7.mine&&!q7.correct,'legacy pending chapter');
 const graded='<div class="mark_item"><div class="mark_name">单选</div><ul class="mark_letter"><li>A. 甲</li><li>B. 乙</li></ul><div class="mark_answer"><div class="mark_key"><div class="colorDeep"><span class="stuAnswerContent">B</span></div><div class="colorGreen"><span class="stuAnswerContent">A</span></div></div></div><div class="analysisDiv"><p class="qtAnalysis">理由</p></div></div>';
 getDoc=async()=>html(graded);
 const hw={name:'作业',source:'work',url:'/work/view?workId=3',key:'work:3'};
 const row=(await loadPaperQuestions(hw,{correct:true,mine:true})).questions[0];
 check(row.mine==='B. 乙'&&row.correct==='A. 甲'&&row.analysis==='理由','marked work');
 const blank=parseWorkQuestions(graded.replace('>B</span>','></span>'))[0];check(!blank.mine&&blank.correct==='A. 甲','empty answer');
 const short=parseWorkQuestions('<div class="TiMu"><div class="Zy_TItle">简答</div><div class="newAnswerBx"><div class="correctAnswerBx"><p class="correctAnswer">正确答案：</p><p class="correctAnswer">参考内容</p></div><div class="myAnswerBx"><div class="answerCon">学生内容</div></div></div></div>')[0];
 check(short.correct==='参考内容'&&short.mine==='学生内容','split labels');
 const fill=parseWorkQuestions('<div class="questionLi"><div class="mark_name">填空</div><dl class="mark_fill colorDeep"><dd>甲</dd><dd></dd><dd>丙</dd></dl><dl class="mark_fill colorGreen"><dd>甲</dd><dd>乙</dd><dd>丁</dd></dl></div>')[0];
 check(fill.mine==='1) 甲；2) —；3) 丙'&&fill.correct==='1) 甲；2) 乙；3) 丁','fill');
 return count;
 }
 return eval(code.slice(0,code.indexOf('  (function bootstrap()'))+'return ('+exercise.toString()+')();})();');
 },code);
 for(let i=0;i<60&&events.length<5;i++)await page.waitForTimeout(50);
 await Promise.all(events);assert.deepEqual(errors,[]);assert.equal(events.length,5);
 for(const [name,body] of Object.entries(contents))assert.deepEqual(files.get(name),Buffer.from(body));
 assert.deepEqual(files.get('资料视频.mp4'),Buffer.from([1,2,3,4]));
 assert.deepEqual(files.get('录音.mp3'),Buffer.from([73,68,51,1]));
 assert.deepEqual(files.get('文档.docx'),Buffer.from([80,75,1,2]));
 console.log('Download & legacy checks:',n,'verified downloads:',files.size);
 }finally{await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1});
