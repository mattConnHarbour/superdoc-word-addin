import assert from 'node:assert/strict';
import { mkdtemp, mkdir, readFile, writeFile, rm } from 'node:fs/promises';
import { spawn, execFileSync } from 'node:child_process';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { chromium, webkit } from 'playwright';
import { unzipSync, strFromU8 } from 'fflate';

const out = process.env.REFERENCE_PROOF_DIR || '.tmp/browser-proof';
await mkdir(out, { recursive: true });
const tls = await mkdtemp(path.join(tmpdir(), 'word-web-reference-tls-'));
execFileSync('openssl', ['req','-x509','-newkey','rsa:2048','-nodes','-keyout',path.join(tls,'localhost.key'),'-out',path.join(tls,'localhost.crt'),'-days','1','-subj','/CN=localhost'], { stdio:'ignore' });
const server = spawn(process.execPath, ['--import','tsx','test/browser-server.ts'], { env: { ...process.env, REFERENCE_TEST_TLS_DIR: tls }, stdio:['ignore','pipe','pipe'] });
let serverLog = '';server.stdout.on('data', x => serverLog += x);server.stderr.on('data', x => serverLog += x);
const results = [];
const mapResults = [];
try {
  await new Promise((resolve,reject) => {
    const timeout = setTimeout(() => reject(new Error(`Local test server did not start: ${serverLog}`)),10000);
    server.stdout.on('data', x => { if(String(x).includes('REFERENCE_TEST_READY')) {clearTimeout(timeout);resolve();} });
    server.once('exit', code => {clearTimeout(timeout);reject(new Error(`Local server exited ${code}: ${serverLog}`));});
  });
  for (const [name, engine, width, height] of [['chromium-desktop',chromium,1440,1100],['chromium-phone',chromium,390,844],['webkit-phone',webkit,390,844]]) {
    const browser = await engine.launch({ headless:true });
    const context = await browser.newContext({ ignoreHTTPSErrors:true, viewport:{width,height}, deviceScaleFactor:3, hasTouch:width<768, isMobile:width<768 });
    const page = await context.newPage(), requests = [], errors = [];
    page.on('request', request => { if (!request.url().startsWith('https://localhost:3000/') && !request.url().startsWith('blob:') && !request.url().startsWith('data:')) requests.push(request.url()); });
    page.on('pageerror', error => errors.push(String(error)));
    page.on('response', response => { if(response.status()>=400) errors.push(`HTTP ${response.status()} ${response.url()}`); });
    try {
      await page.goto('https://localhost:3000/reference.html', { waitUntil:'networkidle', timeout:30_000 });
      await page.waitForFunction(() => document.querySelector('#status').textContent.startsWith('Ready.'), null, {timeout:30_000});
      await page.getByRole('button', {name:'Start synthetic agreement'}).click();
      await page.waitForFunction(() => document.querySelector('#status').textContent.includes('Synthetic agreement ready'), null, { timeout:30_000 });
      const writingAssistance = await page.locator('.ts-ime').evaluate(element => ({maxTouchPoints:navigator.maxTouchPoints,spellcheck:element.spellcheck,autocorrect:element.getAttribute('autocorrect'),autocapitalize:element.getAttribute('autocapitalize')}));
      assert.equal(writingAssistance.spellcheck,true,'the document input must opt into browser spellcheck');
      // WebKit's touch-event emulation can report zero maxTouchPoints. Assert
      // the actual capability used by the app, not a viewport-width surrogate.
      if(name==='chromium-phone') assert.ok(writingAssistance.maxTouchPoints>0);
      assert.equal(writingAssistance.autocorrect,writingAssistance.maxTouchPoints>0?'on':'off');
      assert.equal(writingAssistance.autocapitalize,writingAssistance.maxTouchPoints>0?'sentences':'off');
      assert.equal(await page.locator('#mode option[value=model]').isDisabled(), true);
      const code = await page.locator('#code').inputValue();
      await page.getByRole('button',{name:'Prepare proposal'}).click();
      await page.waitForFunction(() => document.querySelector('#proposal').hidden === false, null, { timeout:30_000 });
      assert.match(await page.locator('#summary').innerText(), /No model was called/);
      assert.ok(code.endsWith(':1'));
      await page.getByRole('button',{name:'Decline proposal',exact:true}).click();
      await page.waitForFunction(() => document.querySelector('#status').textContent.includes('Proposal declined'));
      assert.equal(await page.locator('#code').inputValue(), code);
      await page.getByRole('button',{name:'Prepare proposal'}).click();
      await page.getByRole('button',{name:'Approve tracked proposal',exact:true}).waitFor({state:'visible',timeout:30_000});
      await page.screenshot({path:path.join(out,`${name}-proposal.png`),fullPage:true});
      await page.getByRole('button',{name:'Approve tracked proposal',exact:true}).click();
      await page.waitForFunction(() => document.querySelector('#status').textContent.includes('Tracked proposal applied'), null, { timeout:30_000 });
      const acceptedCode = await page.locator('#code').inputValue();assert.ok(acceptedCode.endsWith(':2'));
      const downloadEvent = page.waitForEvent('download');await page.getByRole('button',{name:'Download DOCX',exact:true}).click();const download = await downloadEvent;
      const file = path.join(out,`${name}-tracked.docx`);await download.saveAs(file);
      const parts = unzipSync(await readFile(file)), xml = strFromU8(parts['word/document.xml']);
      assert.match(xml,/<w:ins\b/);assert.match(xml,/<w:del\b/);assert.ok(parts['customXml/superdoc-reference.xml']);
      const geometry = await page.evaluate(() => ({viewport:innerWidth,width:document.documentElement.scrollWidth}));assert.ok(geometry.width <= geometry.viewport+1,JSON.stringify(geometry));
      await page.screenshot({path:path.join(out,`${name}-tracked.png`),fullPage:true});
      assert.deepEqual(requests,[]);assert.deepEqual(errors,[]);
      results.push({name,width,height,scale:3,writingAssistance,nativeDictionaryQualified:false,declinePreservedRevision:true,approvedTrackedRevision:acceptedCode.split(':')[1],trackedDocx:true,identityRetained:true,requests,errors,geometry});
    } catch (error) {
      await page.screenshot({path:path.join(out,`${name}-failed.png`),fullPage:true}).catch(()=>{});
      const failure = {name,status:await page.locator('#status').innerText().catch(()=>''),errors,requests,error:String(error)};
      await writeFile(path.join(out,`${name}-failure.json`),JSON.stringify(failure,null,2)+'\n');console.error(JSON.stringify(failure));throw error;
    } finally { await browser.close(); }
  }
  for(const [engineName,engine] of [['chromium',chromium],['webkit',webkit]]) {
    const browser=await engine.launch({headless:true});
    try {
      for(const width of [390,820,1440]) for(const javaScriptEnabled of [false,true]) {
        const context=await browser.newContext({ignoreHTTPSErrors:true,viewport:{width,height:1000},deviceScaleFactor:3,hasTouch:width<768,isMobile:width<768,javaScriptEnabled});
        const page=await context.newPage(),requests=[],errors=[];
        page.on('request',r=>requests.push(r.url()));page.on('pageerror',e=>errors.push(String(e)));
        try {
          await page.goto('https://localhost:3000/task-map.html',{waitUntil:'networkidle'});
          assert.equal(await page.locator('article[data-task]').count(),8);
          assert.equal(await page.locator('h1').count(),1);
          const json=await (await context.request.get('https://localhost:3000/task-map.json')).json();assert.equal(json.tasks.length,8);assert.equal(json.compatibilityLayer,false);
          const markdown=await (await context.request.get('https://localhost:3000/OFFICEJS-TASK-MAP.md')).text();
          for(const name of ['sdk.ts','office.ts']) assert.equal(await (await context.request.get(`https://localhost:3000/recipes/${name}`)).text(),await readFile(`src/recipes/${name}`,'utf8'));
          for(const task of json.tasks) {assert.ok(markdown.includes(task.officeSource));assert.ok(markdown.includes(task.sdkSource));assert.equal(await page.locator(`#${task.id} h2`).innerText(),task.goal);}
          if(javaScriptEnabled) {
            await page.getByLabel('Show',{exact:true}).selectOption('agent');assert.equal(await page.locator('article[data-task]:visible').count(),4);assert.equal(await page.locator('#decide-revision').isVisible(),false);
            await page.getByRole('button',{name:'Clear filters'}).click();
            await page.getByLabel('Find an Office.js member or task').fill('ContentControlCollection.getByTag');
            assert.equal(await page.locator('article[data-task]:visible').count(),1);assert.equal(await page.locator('article[data-task]:visible').getAttribute('id'),'named-control');
            await page.getByLabel('Find an Office.js member or task').fill('not-a-mapped-member');assert.equal(await page.locator('article[data-task]:visible').count(),0);assert.equal(await page.locator('#no-results').isVisible(),true);
            await page.getByRole('button',{name:'Clear filters'}).click();assert.equal(await page.locator('article[data-task]:visible').count(),8);
            await page.getByLabel('Find an Office.js member or task').fill('Body.search');
            const card=page.locator('#find-passage');await card.locator('summary').first().click();
            const pre=card.locator('pre').first();await pre.focus();await page.keyboard.press('End');
            const scroll=await pre.evaluate(e=>({left:e.scrollLeft,width:e.clientWidth,full:e.scrollWidth}));if(scroll.full>scroll.width)assert.ok(scroll.left>0);
            // An isolated browser denial exercises manual copy without reading
            // or writing the operator's system clipboard.
            await page.evaluate(()=>Object.defineProperty(navigator,'clipboard',{configurable:true,value:{writeText:async()=>{throw new Error('Synthetic clipboard denial');}}}));
            await card.getByRole('button',{name:'Copy Office.js code',exact:true}).click();
            await page.getByText('Clipboard access is unavailable. Code selected for manual copy.').waitFor();
            assert.equal(await page.evaluate(()=>getSelection().toString()),json.tasks[0].officeSource);
            await page.getByRole('button',{name:'Clear filters'}).click();
          } else {
            assert.equal(await page.locator('#filters').isVisible(),false);
            assert.equal(await page.locator('article[data-task]:visible').count(),8);
          }
          const geometry=await page.evaluate(()=>({viewport:innerWidth,width:document.documentElement.scrollWidth}));assert.ok(geometry.width<=geometry.viewport+1,JSON.stringify(geometry));
          assert.deepEqual(errors,[]);assert.ok(requests.every(u=>['/task-map.html','/task-map.js','/task-map.css'].includes(new URL(u).pathname)),JSON.stringify(requests));
          await page.screenshot({path:path.join(out,`${engineName}-map-${width}-${javaScriptEnabled?'js':'nojs'}.png`)});
          mapResults.push({engine:engineName,width,javaScriptEnabled,scale:3,tasks:8,samePairedCodeInHtmlMarkdownJson:true,editorStarted:false,modelCalls:0,requests,errors,geometry});
        } finally {await context.close();}
      }
    } finally {await browser.close();}
  }
  await writeFile(path.join(out,'results.json'),JSON.stringify({results,mapResults,nativeWord:false,liveSync:false,modelCalls:0},null,2)+'\n');
  console.log(JSON.stringify({profiles:results.length,mapCases:mapResults.length,passed:true,out}));
} finally { server.kill('SIGTERM');await writeFile(path.join(out,'server.log'),serverLog);await rm(tls,{recursive:true,force:true}); }
