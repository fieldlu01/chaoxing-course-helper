const fs=require('node:fs'),{chromium}=require('playwright-core'),{execFileSync}=require('node:child_process');
const file='chaoxing-course-downloader.user.js';
(async()=>{
 const browser=await chromium.launch({channel:'msedge'});
 try{
 const run=async code=>{
 const page=await browser.newPage({viewport:{width:1280,height:850}});
 await page.route('**/*',r=>r.fulfill({contentType:'text/html',body:'<body></body>'}));
 await page.goto('https://mooc1.chaoxing.com/course?courseId=1&classId=2&cpi=3');
 await page.addScriptTag({path:require.resolve('docx')});
 await page.exposeFunction('xmlOf',async bytes=>(await require('jszip').loadAsync(Buffer.from(bytes))).file('word/document.xml').async('string'));
 const results=await page.evaluate(async code=>{
 async function exercise(){
 const out={},test=(label,ok)=>out[label]=!!ok,html=s=>new DOMParser().parseFromString(s,'text/html');
 const chapters=parseChapters(html('<div class="posCatalog_select firstLayer"><span title="基础"></span></div>'+[1,2].map(n=>'<div onclick="getTeacherAjax(\'1\',\'2\',\''+n+'\')" title="小节'+n+'"></div>').join('')));
 test('新目录分节',chapters.length===2&&chapters[0].path!==chapters[1].path);
 test('旧目录去重',parseOldChapters(html('<a onclick="toOld(\'1\',\'2\',\'3\')">第一节已完成</a>'.repeat(2)))[0]?.name==='第一节');
 const cards=parseCards(html([{workid:'54a04f1234'},{objectid:'cat',name:'材料.pdf'},{objectid:'vid',name:'视频.mp4'}].map(x=>"<iframe data='"+JSON.stringify(x)+"'></iframe>").join('')),chapters[0]);
 cards.forEach(x=>ingest(x));test('课件三类识别',papers.size===1&&docs.size===1&&videos.size===1);
 const work=[...papers.values()][0];test('测验命名',work.name.includes('小节1')&&!work.name.includes('54a04f'));
 const resources=parseDatalistAll(html(['folder','afolder','pdf','pdf'].map((t,i)=>'<a onclick="toOpen(\'资源.pdf\',\''+t+'\',\''+Math.min(3,i+1)+'\',\'\',\'xx\')"></a>').join('')));
 test('双目录标记',resources.folders.length===2);test('资料去重',resources.items.length===1);
 const q=parseWorkQuestions('<div class="TiMu"><div class="Zy_TItle">【单选题】题干</div><ul class="Zy_ulTop"><li><i>A.</i><a>甲</a></li><li><i>B.</i><a>乙</a></li></ul><div class="myAnswer"><div class="answerCon">B</div></div><div class="correctAnswer"><div class="answerCon">A</div></div></div>')[0];
 test('个人作答',q.mine==='B. 乙');test('独立标准答案',q.correct==='A. 甲');
 test('方括号题号多题',splitQuestions('1.[单选题]题目一 我的答案：A\n2.[判断题]题目二 我的答案：对').length===2);
 const alt=splitQuestions('1.（单选题）问题 你的答案：乙 参考答案：甲');
 test('作答别名与题干隔离',alt[0]?.mine==='乙'&&alt[0].correct==='甲'&&alt[0].stem==='问题');
 test('作业列表',parseWorkList(html('<li data="/task?workId=23"><b class="overHidden2">作业</b></li>'))[0]?.url==='/view?workId=23');
 test('考试列表',parseExamList(html('<li><b onclick="viewExamAnswer(\'3\',\'4\')">考试</b></li>'))[0]?.key==='exam:3');
 test('随堂活动过滤',activityItems(html('<li activeid="2" activetype="42">练习</li><li activeid="1" activetype="5">其他</li>')).length===1);
 const key1=cacheKey('1');history.replaceState({},'', '?courseId=1&classId=4&cpi=5');test('班级缓存隔离',key1!==cacheKey('1'));
 const example={no:1,type:'单选',stem:'题干标识',options:[{name:'A',text:'选项标识'}],correct:'标答标识',mine:'作答标识',analysis:'解析标识'};
 for(let mask=1;mask<16;mask++){
 const f={stem:mask&1,correct:mask&2,mine:mask&4,analysis:mask&8};
 const word=await window.xmlOf(Array.from(new Uint8Array(await (await paperToDocx(work,[example],f)).arrayBuffer())));
 const md=questionsToMarkdown(work,[example],f);
 for(const [name,body] of [['Word',word],['Markdown',md]])test(name+'字段组合'+mask,['题干','标答','作答','解析','选项'].every((v,i)=>body.includes(v+'标识')===!!(mask&(1<<(i%4)))));
 }
 let saves=0;getDoc=async()=>html('<p>试卷尚未开放</p>');saveBlobFile=saveText=()=>saves++;
 papers.set('exam:3',{key:'exam:3',name:'考试',source:'exam',url:'/exam'});
 await runPaperTask('exam:3',{format:'docx',fields:{mine:true}});test('空试卷拦截',!saves&&statusMap.get('exam:3').state==='error');
 const doc=[...docs.values()][0];let attempts=0,bytes=0;
 fetchByFrame=async()=>{if(++attempts===1)throw Error('超时');return {buf:new ArrayBuffer(8)}};
 saveBlob=b=>bytes=b.byteLength;await runDocTask(doc.key);test('文档重试',bytes===8&&attempts===2&&statusMap.get(doc.key).state==='done');
 fetchByFrame=async()=>{throw Error('超时')};resolveByHtml=async()=>({download:'https://example.com/test'});gmBinary=async()=>new ArrayBuffer(12);await runDocTask(doc.key);test('文档直连回退',bytes===12);
 gmRange=async(url,start,end)=>({status:206,total:9,buf:new ArrayBuffer(Math.min(end+1,9)-start)});
 test('视频校正长度',(await fetchVideoBlob('test',6)).size===9);
 gmRange=async()=>({status:200,buf:new ArrayBuffer(16)});test('视频整包回退',(await fetchVideoBlob('test',8)).size===16);
 test('未知长度视频',(await fetchVideoBlob('test',0)).size===12);
 test('版本号比较',compareVersion('1.1.0.12','1.1.0.9')>0&&compareVersion('1.1','1.1.0')===0);
 httpGet=async()=>({text:'// @version 9.0.0'});await checkUpdate(true);test('发现新版',UPDATE_STATE.hasNew);
 httpGet=async()=>({text:'<html>error</html>'});await checkUpdate(true);test('更新失败无残留',!!UPDATE_STATE.error&&!UPDATE_STATE.hasNew&&!UPDATE_STATE.info);
 setCollapsed(false);render();$('#collapse').click();const folded=panelEl.style.display==='none';fabEl.click();test('收起展开',folded&&panelEl.style.display!=='none');
 ui.tab='docs';ui.filter='pdf';search.value='材料';render();test('分类搜索',visibleItems().length===1);search.value='';
 const tree=buildTree([{key:'1',chapter:'甲/乙'},{key:'2',chapter:'甲/丙'}]);test('递归整章',chapterKeys(tree).length===2&&countNode(tree)===2);

 const legacy=parseOldChapters(html('<a onclick="toOld(10,22,31,0)">第二节</a>'));
 test('旧课数字参数',legacy[0]?.id==='22');
 test('新课数字参数',parseChapters(html('<b onclick="getTeacherAjax(10,20,30)">章节</b>'))[0]?.id==='30');
 test('班级参数别名',readCtx('https://example.org/?clazzId=56').clazzid==='56');
 test('旧版主机优先',cardHosts({oldCourse:true})[0].startsWith('https://mooc1-1.'));
 const extra="<iframe data='"+JSON.stringify({workId:'tt',workName:'章节二'})+"'></iframe>";
 test('新版附件名称',parseCards(html(extra),chapters[1])[0]?.name==='章节二');
 const config={defaults:{ktoken:'fixture2'},attachments:[{property:{workId:'tt'},enc:'demo2'}]};
 const page2='AttachmentSetting = '+JSON.stringify(config)+';'+extra;
 httpGet=async()=>({text:page2});
 const multi=await collectCardPages(ctx(),'https://example.org',1,'2','<iframe data=\'{"objectid":"a"}\'></iframe>');
 test('短卡片与重复终止',multi.length===2);
 const api=new URL(workApiUrl(ctx(),{workid:'tt'},{pages:multi,setting:{defaults:{ktoken:'fixture1'}}}));
 test('第二张卡片独立设置',api.searchParams.get('ktoken')==='fixture2'&&api.searchParams.get('enc')==='demo2');
 const source=questionsToMarkdown({...work,url:'https://example.org/?enc=demo2&cpi=demo3',source:'work',workid:''},[example],{stem:true});
 test('导出来源去除敏感参数',!source.includes('demo2')&&!source.includes('demo3'));
 const mark=parseWorkQuestions('<div class="mark_item"><div class="seeTitle">新版试题</div><ul class="answerList"><li class="is-checked"><em id-param="A">A.</em>选项内容</li></ul></div>')[0];
 test('新阅卷页题目选项',mark?.stem==='新版试题'&&mark?.mine==='A. 选项内容');
 const oldQ=parseWorkQuestions('<div class="TiMu"><div class="Zy_TItle">【判断题】旧题</div><div class="Py_answer"><span>我的答案：对</span><span>正确答案：错</span></div></div>')[0];
 test('旧阅卷页判断题',oldQ?.mine==='对'&&oldQ?.correct==='错');
 const noTitle=parseWorkQuestions('<div class="TiMu">内容<div class="Py_answer"><span>我的答案：秘密</span></div></div>')[0];
 test('缺标题时题干隔离',noTitle?.stem==='内容');
 const frame=document.createElement('iframe');document.body.append(frame);
 const live=frame.contentDocument;live.body.innerHTML='<style>.a{color:red}</style><div class="TiMu"><b class="Zy_TItle">原题</b></div>';
 parseWorkQuestions(live);test('原页面样式保留',!!live.querySelector('style'));frame.remove();
 const before=docs.size;
 for(const id of ['obj1','obj2'])ingest({kind:'doc',sectionKey:'ch:7',objectid:id,key:id,name:'同名.pdf',group:'pdf',size:23});
 test('同名不同文件保留',docs.size===before+2);
 test('文档分类', ['pdf','pptx','docx','xlsx','csv'].map(groupOf).join()==='pdf,ppt,doc,xls,xls');
 let copied;copyText=async s=>{copied=s;return true};videoInfo=async()=>({download:'http://test.example/movie'});
 await copyLink({kind:'video',objectid:'vid'});test('视频复制与HTTPS',copied==='https://test.example/movie');
 copyText=async()=>false;await copyLink({kind:'doc',name:'文件',link:'https://example.org/doc'});
 test('剪贴板回退',$('.upd-ta')?.value==='https://example.org/doc');$('#lk-close')?.click();
 const fire=(target,name,x,y)=>target.dispatchEvent(new PointerEvent(name,{bubbles:true,clientX:x,clientY:y}));
 panelEl.classList.add('sized');
 const reset=()=>Object.assign(panelEl.style,{width:'520px',height:'540px',left:'180px',top:'110px',right:'auto',bottom:'auto'});
 reset();fire($('#head'),'mousedown',300,130);fire(window,'mousemove',310,150);fire(window,'mouseup',310,150);
 test('面板拖动',ui.pos.left===190&&ui.pos.top===130);
 for(const dir of ['n','s','w','e','nw','ne','sw','se']){
 reset();const handle=$('.rs-'+dir);fire(handle,'pointerdown',300,300);fire(handle,'pointermove',320,320);fire(handle,'pointerup',320,320);
 test('缩放'+dir,ui.size?.w===520+(dir.includes('e')?20:dir.includes('w')?-20:0)&&ui.size.h===540+(dir.includes('s')?20:dir.includes('n')?-20:0));
 }
 fire($('.rs-se'),'dblclick',0,0);test('双击重置',!ui.size&&!panelEl.classList.contains('sized'));
 setCollapsed(true);panelEl.style.left='1450px';setCollapsed(false);test('展开后位置修正',panelEl.getBoundingClientRect().right<=innerWidth);
 reset();ui.groupBy='place';render();$('#foldAll').click();const hiddenRows=rowEls.size;$('#foldAll').click();test('全部折叠再展开',hiddenRows===0&&rowEls.size>0);
 $('#groupBy').click();test('切换名称排序',ui.groupBy==='name');$('#groupBy').click();
 const retryKeys=[doc.key,[...videos.keys()][0],work.key];retryKeys.forEach(k=>statusMap.set(k,{state:'error'}));test('跨分类重试',retryKeys.every(k=>failedKeys().includes(k)));
 const jobs=['j1','j2','j3','j4'];jobs.forEach(key=>papers.set(key,{key,name:key}));
 let tasks=[],release=[];runTask=async(k,c)=>{tasks.push([k,c.format]);await new Promise(r=>release.push(r));setStatus(k,{state:'done'})};
 ui.format='md';enqueue([...jobs,'j3']);test('并发去重',running===2&&queue.length===2);ui.format='docx';
 $('#pause').click();release.shift()();await sleep(5);test('暂停只影响排队项',tasks.length===2&&running===1);
 $('#pause').click();test('恢复与设置快照',tasks[2]?.[1]==='md');$('#cancel').click();test('取消不影响运行项',queue.length===0&&running===2&&statusMap.get('j4').state==='idle');
 release.forEach(r=>r());await sleep(5);$('#clear').click();test('清除记录',statusMap.get('j1').state==='idle');
 return out;
 }
 return eval(code.slice(0,code.indexOf('  (function bootstrap()'))+'return ('+exercise.toString()+')();})();');
 },code);
 await page.close();return results;
 };
 const now=await run(fs.readFileSync(file,'utf8'));
 const old=process.argv[2]?await run(execFileSync('git',['show',process.argv[2]+':'+file],{encoding:'utf8'})):{};
 for(const [k,v] of Object.entries(now))if(!v||old[k]===false)console.log(k,old[k],'=>',v);
 console.log('total',Object.keys(now).length,'baseline',Object.values(old).filter(Boolean).length,'current',Object.values(now).filter(Boolean).length);
 if(Object.values(now).includes(false))process.exitCode=1;
 }finally{await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1});
