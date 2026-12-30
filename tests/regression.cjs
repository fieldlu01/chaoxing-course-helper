const fs = require('node:fs');
const { chromium } = require('playwright-core');
const assert = require('node:assert/strict');
(async () => {
  const browser = await chromium.launch({channel:'msedge'});
  try {
    const page = await browser.newPage({viewport:{width:375,height:700}});
    await page.route('**/*', route => route.fulfill({contentType:'text/html',body:'<body></body>'}));
    await page.goto('https://mooc1.chaoxing.com/course');
    await page.addScriptTag({path:require.resolve('docx')});
    const src = fs.readFileSync('chaoxing-course-downloader.user.js','utf8');
    const notice = JSON.parse(fs.readFileSync('notice.json','utf8'));
    const version = src.match(/@version\s+([\d.]+)/)[1];
    assert.equal(version, notice.version);
    assert.ok(notice.title.includes(version));
    assert.ok(notice.items.slice(0,2).every(item=>src.includes(item)));
    assert.ok(fs.readFileSync('CHANGELOG.md','utf8').includes('## '+version));
    assert.ok(src.includes("const VERSION = '" + version + "'"));
    assert.ok(src.includes('@license      AGPL-3.0'));
    assert.ok(fs.readFileSync('LICENSE','utf8').includes('GNU AFFERO GENERAL PUBLIC LICENSE'));
    assert.ok(fs.readFileSync('README.md','utf8').includes('version-' + version));
    assert.equal(src.match(/@downloadURL\s+(\S+)/)[1], notice.downloadURL);
    await page.exposeFunction('checkWord', async bytes => {
      const zip = await require('jszip').loadAsync(Buffer.from(bytes));
      const xml = await zip.file('word/document.xml').async('string');
      assert.ok(xml.includes('我的作答：') && xml.includes('B. 乙') && xml.includes('未识别到个人作答'));
      assert.ok(!xml.includes('标准答案：'));
    });
    const result = await page.evaluate(code => {
      const fixtures = [
        {type:3,options:['甲','乙','丙'],rightAnswer:'AC',personAnswer:{myoption:'B'}},
        {type:1,options:'[{"name":"A","content":"甲","isRight":true}]'},
        {type:16,rightAnswer:false}, {type:2,answer:0},
        {type:2,answer:'[{"content":"<b>甲</b>"},{"content":"乙"}]'},
        {type:1,options:['唯一'],studentAnswer:'A'},
        {type:4,options:[{content:'参考'}]},
        {type:4,answer:'简答',answerAnalysis:'分析'}
      ];
      return eval(code.slice(0,code.indexOf('  (function bootstrap()')) + `
        return (async () => {
          const p = {key:'quiz:9',source:'quiz',name:'练习',paperType:'随堂练习'};
          papers.set(p.key,p);
          papers.set('quiz:8',{...p,key:'quiz:8',name:'测试'});
          for (const [tab,bucket,group] of [['docs',docs,'pdf'],['videos',videos,'video']]) {
            ui.tab=tab;
            bucket.set(group,{name:group,key:group,group,chapter:'第一章/第一节'});
            render();
            if (rowEls.size !== 1) throw Error(tab);
            $('#selAll').click();
            if ($('#batch').disabled) throw Error('disabled '+tab);
            $('#selAll').click();
          }
          ui.tab='papers';
          render();
          setCollapsed(false);
          renderNotice(NOTICE_CFG.fallback);
          const toggle = $('#noticeToggle');
          const checkNotice = open => {
            if (toggle.getAttribute('aria-expanded') !== String(open) ||
                ($('#notice-content').offsetHeight > 0) !== open) throw Error('notice toggle');
          };
          checkNotice(true);
          toggle.click();
          renderNotice(NOTICE_CFG.fallback);
          checkNotice(false);
          toggle.click();
          checkNotice(true);
          clampPanelToViewport();
          $('#selAll').click();
          $('#foldAll').click();
          render();
          if (rowEls.size !== 0) throw Error('fold');
          const checkFold = text => {
            const feedback = $('#foldFeedback');
            const r = feedback.getBoundingClientRect();
            if (feedback.textContent !== text || !r.width || r.right > $('#foldAll').getBoundingClientRect().left) throw Error('fold feedback');
          };
          checkFold('已全部折叠');
          if (!$('#head').contains($('#xy-support'))) throw Error('support placement');
          search.value='测试';
          search.dispatchEvent(new Event('input'));
          const hint=$('#selHint').textContent;
          if (rowEls.size !== 1) throw Error('search');
          const realRun = runTask;
          const started = [];
          runTask = async (key,settings) => {
            started.push([key,settings?.format]);
            setStatus(key,{state:'done'});
          };
          paused = true;
          $('.chapterAction').click();
          if (queue.length !== 1 || queue[0].key !== 'quiz:8') throw Error('filtered chapter');
          $('#cancel').click();
          if (paused || queue.length) throw Error('cancel');
          paused = true;
          enqueue(['quiz:8','quiz:8','pdf','video']);
          if (queue.length !== 3) throw Error('dedupe');
          ui.format='md';
          $('#pause').click();
          if (started.length !== 2 || started[0][1] !== 'docx') throw Error('concurrency/settings');
          $('#pause').click();
          await new Promise(r=>setTimeout(r,10));
          if (started.length !== 2 || !paused) throw Error('pause');
          $('#pause').click();
          await new Promise(r=>setTimeout(r,10));
          setStatus('video',{state:'error'});
          $('#retry').click();
          await new Promise(r=>setTimeout(r,10));
          if (started.length !== 4 || queue.length || running) throw Error('retry');
          runTask = realRun;
          ui.format='docx';
          let batch;
          enqueue=keys=>batch=keys;
          $('#batch').click();
          if (batch.join() !== 'quiz:8' || !ui.selected.has(p.key)) throw Error('batch');
          search.value='';
          search.dispatchEvent(new Event('input'));
          if (rowEls.size !== 0) throw Error('restore');
          $('#foldAll').click();
          if (rowEls.size !== 2) throw Error('expand');
          checkFold('已全部展开');
          const link=$('#xy-support');
          const qs=quizQuestions({data:{questionList:fixtures}});
          let failed=false;
          try {quizQuestions({data:{questionList:[]}})} catch { failed=true; }
          let blob,md;
          httpGet=async()=>({text:JSON.stringify({data:{questionList:fixtures}})});
          saveBlobFile=b=>blob=b;
          saveText=t=>md=t;
          const question = answer => '<div class="TiMu"><div class="Zy_TItle">【单选题】测试</div><ul class="Zy_ulTop"><li><i>A.</i><a>甲</a></li><li><i>B.</i><a>乙</a></li></ul>'+answer+'</div>';
          const work = parseWorkQuestions([
            '<div class="myAnswer"><span class="fl answerCon">B</span></div>',
            '<div class="Py_answer"><div><b>正确答案：</b>A <span>我的答案：</span>B 得分：0</div></div>',
            '<div class="Py_answer">正确答案：A</div>',
            '<div class="Py_answer"><span>我的答案：<b>A、B</b></span></div>'
          ].map(question).join(''));
          if (work.map(q=>q.mine).join('|') !== 'B. 乙|B. 乙||A. 甲；B. 乙' || work[1].correct !== 'A. 甲') throw Error(JSON.stringify(work));
          const item={key:'work:54a04f',source:'chapter',kind:'paper',name:'章节测验',questions:work};
          ingest(item);
          ingest({...item,chapter:'第二章'});
          if (papers.get(item.key).name !== '第二章 · 章节测验') throw Error('chapter path');
          ingest({...item,name:'小测'});
          ingest(item);
          if (papers.get(item.key).name !== '小测') throw Error('title');
          await runPaperTask(item.key,{format:'docx',fields:{stem:true,mine:true,correct:false}});
          await window.checkWord(Array.from(new Uint8Array(await blob.arrayBuffer())));
          if (work[2].mine) throw Error('cache modified');
          blob=null;
          ui.exportFields.analysis=true;
          await runPaperTask(p.key);
          const status=statusMap.get(p.key).msg;
          if (!blob || (await blob.slice(0,2).text()) !== 'PK') throw Error('invalid DOCX');
          ui.exportFields.stem=false;
          ui.exportFields.correct=false;
          const mineOnly=questionsToMarkdown(p,qs);
          if (mineOnly.includes('标准答案') || mineOnly.includes('甲') || !mineOnly.includes('B. 乙')) throw Error('fields');
          ui.exportFields.stem=ui.exportFields.correct=true;
          await runPaperTask(p.key,{format:'md',fields:ui.exportFields});
          if (!md?.includes('标准答案') || statusMap.get(p.key).msg.includes('DOCX')) throw Error('direct markdown');
          md='';
          ensureDocx=async()=>null;
          await runPaperTask(p.key);
          return {hint,link:link.href,target:link.target,failed,answers:qs.map(q=>q.correct),
            mine:qs[0].mine,md,status,size:blob?.size,overflow:panelEl.scrollWidth-panelEl.clientWidth};
        })();
      })();`);
    }, src);
    console.log(result.status,result.hint,result.size);
    assert.deepEqual(result.answers,['A. 甲、C. 丙','A. 甲','false','0','甲、乙','','参考','简答']);
    assert.equal(result.mine,'B. 乙');
    assert.equal(result.link,'https://afdian.com/a/blankarios');
    assert.equal(result.target,'_blank');
    assert.equal(result.hint,'已选 1 项');
    assert.ok(result.failed && result.size>1000);
    assert.match(result.status,/标答 7\/8/);
    assert.match(result.md,/未识别到标准答案/);
    assert.match(result.md,/分析/);
    assert.equal(result.overflow,0);
  } finally { await browser.close(); }
})().catch(e=>{console.error(e);process.exitCode=1});
