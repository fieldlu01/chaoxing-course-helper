const {chromium}=require('playwright-core'),fs=require('fs');
(async()=>{
const b=await chromium.launch({channel:'msedge'});try{
const p=await b.newPage(),s=fs.readFileSync('chaoxing-course-downloader.user.js','utf8');
const part=(a,z)=>s.slice(s.indexOf(a),s.indexOf(z,s.indexOf(a)));
await p.addScriptTag({content:["const sleep=ms=>new Promise(r=>setTimeout(r,ms));",part('function domToText','\n  }')+'\n}',s.match(/  const (QUESTION_ROWS|EDIT_OPTIONS) = .*;/g).join('\n'),part('const QTYPE_HINT','// 只接受当前课程'),part('function formatAnswer','/* ==='),part('function openAIHelper','async function loadPaperQuestions').replace("mode:'closed'","mode:'open'"),"const shadow=document.body,$=s=>shadow.querySelector(s),aiEndpoint=x=>x,loadPaperQuestions=async p=>p,cleanErr=String,answerTarget=()=>({}),applyAnswer=(_,q,v,r)=>fillQuestion(document,q,v,r),calls=[],askAI=async(_,q)=>{calls.push(q.no);return JSON.stringify({answer:['正确']})};let aiSession={model:'mock',url:'mock'};window.confirm=()=>true;"].join('\n')});
console.log(await p.evaluate(async()=>{
const tests=[];
async function test(type,html,v,expected,replace=false,modify=null){
document.body.innerHTML='<div class="TiMu" typename="'+type+'"><div class="Zy_TItle">测试</div>'+html+'</div>';
const n=document.body.firstChild,q=readWorkQuestion(n,0);modify?.(q);
const status=await fillQuestion(document,q,answerParts(JSON.stringify({answer:v})).vals,replace);
const actual=optionElements(n).map((r,i)=>isPicked(r)?i:'').join('');
if((expected.startsWith('!')?status!==expected.slice(1):status!=='已填写'||actual!==expected))throw Error(JSON.stringify({q,status,actual,expected}));
tests.push(status)}
const rows=(t,items)=>items.map((x,i)=>'<div class="answerBg" onclick="this.firstChild.classList.toggle(\'check_answer\')"><span class="num_option'+t+'" data="'+x+'"></span></div>').join('');
const j=rows('_z',['false','true']);
for(const v of [false,'错误','×','false','A',true,'正确','√','true','B'])await test('判断题',j,v,[false,'错误','×','false','A'].includes(v)?'0':'1');
const h='<ul class="Zy_ulTop">'+['甲','乙','丙'].map((t,i)=>'<li><div onclick="this.firstChild.classList.toggle(\'check_answer_dx\')"><span class="num_option_dx" data="'+'ABC'[i]+'"></span><p class="answer_p">'+t+'</p></div></li>').join('')+'</ul>';
await test('多选题',h,['A','C'],'02');await test('多选题',h,'Ａ，Ｃ','02');await test('单选题',h,'B','1');await test('单选题',h,'B','0',false,q=>[q.options[0].text,q.options[1].text]=['乙','甲']);
await test('单选题',h,'D','!选项不匹配');await test('单选题',h,'AB','!请核对单选答案');
const r='<label><input type=radio name=x checked>甲</label><label><input type=radio name=x>乙</label>';
await test('单选题',r,'B','!保留已有作答');await test('单选题',r,'B','1',true);
await test('单选题',h.replaceAll("this.firstChild.classList.toggle('check_answer_dx')","setTimeout(()=>this.firstChild.classList.toggle('check_answer_dx'),100)"),'C','2');
await test('判断题',j.replaceAll("this.firstChild.classList.toggle('check_answer')","void 0"),'正确','!请核对选中状态');
const quiz=(type,body)=>'<div class="question-box"><div class="question-item single-choice"><p class="question-name">7. <span class="grey-text">['+type+']</span><span class="html-content-box">测试题干</span></p>'+body+'</div></div>';
const check=(ok,msg)=>{if(!ok)throw Error(msg);tests.push(msg)};
for(const [ty,ans,idx] of [['判断题','正确',0],['判断题',false,1],['判断题','2',1],['单选题','A',0],['单选题','B',1]]){
document.body.innerHTML=quiz(ty,'<ul class="option-list">'+(ty==='判断题'?['对','错']:['甲','乙']).map((v,i)=>'<li class=""><span class="option-letter">'+(i+1)+'</span><p class="option-result">'+v+'</p></li>').join('')+'</ul>');
const n=document.querySelector('.question-item'),q=readWorkQuestion(n,0);
n.querySelectorAll('li').forEach(el=>el.addEventListener('click',()=>el.classList.add('active')));
check(q.type===ty&&q.stem==='测试题干'&&q.options.length===2,'标题');
const status=await fillQuestion(document,q,answerParts(JSON.stringify({answer:ans})).vals,false);
check(status==='已填写'&&n.querySelectorAll('li')[idx].classList.contains('active'),status);
check(!!readWorkQuestion(n,0).mine,'识别选中');
}
document.body.innerHTML=quiz('填空题','<input class="ofl-ipt"><input class="ofl-ipt">');
const n=document.querySelector('.question-item'),inputs=n.querySelectorAll('input');
inputs[0].value='原答';
const q=readWorkQuestion(n,0);
check(q.partial&&q.filled===1&&q.total===2,'部分');
check(await fillQuestion(document,q,['新答','乙'],false)==='已填写','补填');
check(inputs[0].value==='原答'&&inputs[1].value==='乙'&&!readWorkQuestion(n,0).partial,'保留');
for(const [raw,v] of [['说明：{"answer":["A",],}','A'],['{"答案":"正确"}','正确'],['{"answers":["A","C"]}','AC'],['{"answer":false}','false'],['{"answer":["A"',''],['{"other":"x"}',''],['[{"answer":"B"}]','B']])check(answerParts(raw).vals.join('')===v,raw);

document.body.innerHTML=Array.from({length:13},(_,i)=>quiz(i<6?'填空题':i<11?'判断题':'简答题',i<6?'<input class="ofl-ipt" value="原文">':i<11?'<ul class="option-list"><li><span class="option-letter">1</span><p class="option-result">对</p></li><li><span class="option-letter">2</span><p class="option-result">错</p></li></ul>':'<div class="short-answer-textarea"><textarea>原文</textarea></div>').replace('测试题干','测试题干'+i).replace('7. ',(i+1)+'. ')).join('');
document.querySelectorAll('li').forEach(el=>el.addEventListener('click',()=>el.classList.add('active')));
openAIHelper({live:true,questions:[...document.querySelectorAll('.question-item')].map(readWorkQuestion)});
await sleep(10);
const box=document.querySelector('#cx-ai').shadowRoot,select=box.querySelector('select');
check(select.value==='pending'&&select.selectedOptions[0].textContent==='仅未填写（5）',select.innerText);
await box.querySelector('#start').onclick();
check(calls.join(',')==='7,8,9,10,11',box.querySelector('output').textContent);
check(select.selectedOptions[0].textContent==='仅未填写（0）',select.innerText);
check(document.querySelectorAll('li.active').length===5,'勾选数量');
await box.querySelector('#start').onclick();
check(calls.length===5,'重复请求');
return tests.length
}))
}finally{await b.close()}})()
