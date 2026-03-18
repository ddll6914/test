const WebSocket = require('ws');
const http = require('http');
const fs = require('fs');

function getPageId() {
  return new Promise((resolve, reject) => {
    http.get('http://localhost:9222/json', (res) => {
      let data = '';
      res.on('data', d => data += d);
      res.on('end', () => {
        const pages = JSON.parse(data);
        const p = pages.find(p => p.type === 'page' && p.url.includes('sbs.koreagroupware.com'));
        resolve(p ? p.id : null);
      });
    }).on('error', reject);
  });
}

let _ws = null;
let _msgCounter = 0;
let _pageId = null;

function cdp(method, params) {
  return new Promise((resolve, reject) => {
    const ws = new WebSocket('ws://localhost:9222/devtools/page/' + _pageId);
    const msgId = ++_msgCounter;
    let done = false;
    const timer = setTimeout(() => {
      if (!done) { done = true; ws.close(); reject(new Error('CDP timeout: ' + method)); }
    }, 20000);
    ws.on('open', () => ws.send(JSON.stringify({id: msgId, method, params: params || {}})));
    ws.on('message', (data) => {
      const msg = JSON.parse(data);
      if (msg.id === msgId && !done) {
        done = true;
        clearTimeout(timer);
        ws.close();
        resolve(msg.result);
      }
    });
    ws.on('error', (e) => { if (!done) { done = true; clearTimeout(timer); reject(e); } });
  });
}

function sleep(ms) { return new Promise(r => setTimeout(r, ms)); }

async function evaluate(expr) {
  const res = await cdp('Runtime.evaluate', { expression: expr, returnByValue: true });
  if (res && res.result) return res.result.value;
  return null;
}

async function submitForm(weekType, openDate) {
  console.log('\n--- Fetching: WeekType=' + weekType + ' Date=' + openDate + ' ---');

  // Navigate fresh each time
  await cdp('Page.navigate', { url: 'http://sbs.koreagroupware.com/app/sv/sv_time_list/sv_time_list.asp' });
  await sleep(2500);

  // Set form values
  await evaluate(`
    (function(){
      document.querySelector('#SiteCode').value = '01';
      // Trigger change to reload PlaceSeq if needed
      var evt = new Event('change');
      document.querySelector('#SiteCode').dispatchEvent(evt);
    })()
  `);
  await sleep(1000);

  await evaluate(`
    (function(){
      document.querySelector('#PlaceSeq').value = '2';
      document.querySelector('#WeekType').value = '${weekType}';
      document.querySelector('#selOpenDate').value = '${openDate}';
      return 'set';
    })()
  `);

  // Check what was set
  const check = await evaluate(`JSON.stringify({
    site: document.querySelector('#SiteCode').value,
    place: document.querySelector('#PlaceSeq').value,
    week: document.querySelector('#WeekType').value,
    date: document.querySelector('#selOpenDate').value
  })`);
  console.log('Form values:', check);

  // Find and click search button
  const btnInfo = await evaluate(`JSON.stringify(
    Array.from(document.querySelectorAll('input[type=button],button,input[type=submit]')).map(function(b){ return {type:b.type, value:b.value||b.innerText, onclick: b.getAttribute('onclick')||''}; })
  )`);
  console.log('Buttons:', btnInfo);

  // Click search button (find button with 조회 or search text)
  const clicked = await evaluate(`
    (function(){
      var btns = document.querySelectorAll('input[type=button],button,input[type=submit]');
      for(var i=0; i<btns.length; i++) {
        var t = (btns[i].value || btns[i].innerText || '').trim();
        if(t === '조회' || t.includes('검색') || t.includes('조회') || t.includes('Search')) {
          btns[i].click();
          return 'clicked: ' + t;
        }
      }
      // Try form submit
      var f = document.forms[0];
      if(f) { f.submit(); return 'form submitted'; }
      return 'no button found';
    })()
  `);
  console.log('Submit result:', clicked);

  await sleep(3000);

  // Extract table
  const result = await evaluate(`
    (function(){
      var el = document.querySelector('#excel_view');
      if(el) return el.innerText;
      return 'NO #excel_view | body: ' + document.body.innerText.substring(0, 1000);
    })()
  `);

  return result;
}

async function main() {
  _pageId = await getPageId();
  if (!_pageId) { console.error('SBS page not found'); return; }
  console.log('Connected to page:', _pageId);

  const dates = ['2026-01-07', '2026-02-02', '2026-03-16', '2026-04-13'];
  const weekTypes = ['0', '1']; // 0=평일, 1=주말

  const results = {};

  for (const wt of weekTypes) {
    const label = wt === '0' ? '평일반' : '주말반';
    results[label] = {};
    for (const date of dates) {
      const data = await submitForm(wt, date);
      results[label][date] = data;
      console.log('Data length:', data ? data.length : 0);
      await sleep(1000);
    }
  }

  // Save raw results
  fs.writeFileSync('C:/Users/admin/Desktop/siyeon/sbs_raw.json',
    JSON.stringify(results, null, 2), 'utf8');
  console.log('\n=== Saved to sbs_raw.json ===');

  // Print summary
  for (const [label, dates] of Object.entries(results)) {
    console.log('\n======', label, '======');
    for (const [date, data] of Object.entries(dates)) {
      console.log('\n--- ' + date + ' ---');
      if (data) console.log(data.substring(0, 3000));
    }
  }
}

main().catch(console.error);
