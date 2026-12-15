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
          clampPanelToViewport();
          $('#selAll').click();
          $('#foldAll').click();
          if (rowEls.size !== 0) throw Error('fold');
          search.value='测试';
          search.dispatchEvent(new Event('input'));
          const hint=$('#selHint').textContent;
          if (rowEls.size !== 1) throw Error('search');
          let batch;
          enqueue=keys=>batch=keys;
          $('#batch').click();
          if (batch.join() !== 'quiz:8' || !ui.selected.has(p.key)) throw Error('batch');
          search.value='';
          search.dispatchEvent(new Event('input'));
          if (rowEls.size !== 0) throw Error('restore');
          $('#foldAll').click();
          if (rowEls.size !== 2) throw Error('expand');
          const link=$('#xy-support');
          const qs=quizQuestions({data:{questionList:fixtures}});
          let failed=false;
          try {quizQuestions({data:{questionList:[]}})} catch { failed=true; }
          let blob,md;
          httpGet=async()=>({text:JSON.stringify({data:{questionList:fixtures}})});
          saveBlobFile=b=>blob=b;
          saveText=t=>md=t;
          ui.exportFields.analysis=true;
          await runPaperTask(p.key);
          const status=statusMap.get(p.key).msg;
          if (!blob || (await blob.slice(0,2).text()) !== 'PK') throw Error('invalid DOCX');
          ui.exportFields.stem=false;
          ui.exportFields.correct=false;
          const mineOnly=questionsToMarkdown(p,qs);
          if (mineOnly.includes('标准答案') || mineOnly.includes('甲') || !mineOnly.includes('B. 乙')) throw Error('fields');
          ui.exportFields.stem=ui.exportFields.correct=true;
          ensureDocx=async()=>null;
          await runPaperTask(p.key);
          return {hint,link:link.hostname,target:link.target,failed,answers:qs.map(q=>q.correct),
            mine:qs[0].mine,md,status,size:blob?.size,overflow:panelEl.scrollWidth-panelEl.clientWidth};
        })();
      })();`);
    }, src);
    console.log(result.status,result.hint,result.size);
    assert.deepEqual(result.answers,['A. 甲、C. 丙','A. 甲','false','0','甲、乙','','参考','简答']);
    assert.equal(result.mine,'B. 乙');
    assert.equal(result.link,'ifdian.net');
    assert.equal(result.target,'_blank');
    assert.equal(result.hint,'已选 1 项');
    assert.ok(result.failed && result.size>1000);
    assert.match(result.status,/标答 7\/8/);
    assert.match(result.md,/未识别到标准答案/);
    assert.match(result.md,/分析/);
    assert.equal(result.overflow,0);
  } finally { await browser.close(); }
})().catch(e=>{console.error(e);process.exitCode=1});
