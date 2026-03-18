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

let _pageId = null;
let _cnt = 0;

function cdp(method, params) {
  return new Promise((resolve, reject) => {
    const ws = new WebSocket('ws://localhost:9222/devtools/page/' + _pageId);
    const msgId = ++_cnt;
    let done = false;
    const timer = setTimeout(() => { if (!done) { done = true; ws.close(); reject(new Error('CDP timeout: ' + method)); } }, 20000);
    ws.on('open', () => ws.send(JSON.stringify({ id: msgId, method, params: params || {} })));
    ws.on('message', (data) => {
      const msg = JSON.parse(data);
      if (msg.id === msgId && !done) { done = true; clearTimeout(timer); ws.close(); resolve(msg.result); }
    });
    ws.on('error', (e) => { if (!done) { done = true; clearTimeout(timer); reject(e); } });
  });
}

function sleep(ms) { return new Promise(r => setTimeout(r, ms)); }

async function evaluate(expr) {
  const res = await cdp('Runtime.evaluate', { expression: expr, returnByValue: true });
  return res && res.result ? res.result.value : null;
}

async function fetchTimetable(weekType, openDate) {
  console.log('\n=== ' + (weekType === '0' ? '평일반' : '주말반') + ' | 개강일: ' + openDate + ' ===');

  // Navigate fresh
  await cdp('Page.navigate', { url: 'http://sbs.koreagroupware.com/app/sv/sv_time_list/sv_time_list.asp' });
  await sleep(2500);

  // Set SiteCode and wait for PlaceSeq to update
  await evaluate(`document.querySelector('#SiteCode').value = '01';`);
  await evaluate(`sv_time_list.Fn_sv_changeSite();`);
  await sleep(1000);

  // Set PlaceSeq and wait
  await evaluate(`document.querySelector('#PlaceSeq').value = '2';`);
  await evaluate(`sv_time_list.Fn_sv_changePlace();`);
  await sleep(1000);

  // Set WeekType
  await evaluate(`document.querySelector('#WeekType').value = '${weekType}';`);
  await evaluate(`sv_time_list.Fn_sv_changeWeekType();`);
  await sleep(1000);

  // Set date (reload selOpenDate options after place/weektype change)
  const dateSet = await evaluate(`
    (function(){
      var sel = document.querySelector('#selOpenDate');
      var opts = Array.from(sel.options).map(function(o){ return o.value; });
      if(opts.indexOf('${openDate}') >= 0) {
        sel.value = '${openDate}';
        return 'set:' + sel.value;
      }
      return 'not found. Available: ' + opts.slice(0,10).join(',');
    })()
  `);
  console.log('Date set:', dateSet);

  if (!dateSet || !dateSet.startsWith('set:')) {
    console.log('Date not available, skipping');
    return null;
  }

  // Click search
  await evaluate(`sv_time_list.Fn_sv_loadData();`);
  await sleep(4000);

  // Extract table content
  const tableText = await evaluate(`
    (function(){
      var el = document.querySelector('#excel_view');
      if (!el) return 'NO #excel_view';
      // Get all rows
      var rows = el.querySelectorAll('tr');
      var lines = [];
      rows.forEach(function(tr) {
        var cells = tr.querySelectorAll('th, td');
        var row = [];
        cells.forEach(function(td) {
          row.push((td.innerText || '').trim().replace(/\\n/g, ' '));
        });
        if (row.some(function(c){ return c.length > 0; })) {
          lines.push(row.join('\\t'));
        }
      });
      return lines.join('\\n');
    })()
  `);

  console.log('Data preview (first 2000 chars):');
  console.log(tableText ? tableText.substring(0, 2000) : 'EMPTY');
  return tableText;
}

async function main() {
  _pageId = await getPageId();
  if (!_pageId) { console.error('SBS page not found'); return; }
  console.log('Connected:', _pageId);

  const dates = ['2026-01-07', '2026-02-02', '2026-03-16', '2026-04-13'];
  const weekTypes = [
    { wt: '0', label: '평일반' },
    { wt: '1', label: '주말반' }
  ];

  const allResults = {};

  for (const { wt, label } of weekTypes) {
    allResults[label] = {};
    for (const date of dates) {
      const data = await fetchTimetable(wt, date);
      allResults[label][date] = data || '';
      await sleep(500);
    }
  }

  // Save
  fs.writeFileSync('C:/Users/admin/Desktop/siyeon/sbs_raw2.json',
    JSON.stringify(allResults, null, 2), 'utf8');

  // Also save as readable text
  let txt = '';
  for (const [label, dates] of Object.entries(allResults)) {
    txt += '\n\n========== ' + label + ' ==========\n';
    for (const [date, data] of Object.entries(dates)) {
      txt += '\n---------- 개강일: ' + date + ' ----------\n';
      txt += (data || '(데이터 없음)') + '\n';
    }
  }
  fs.writeFileSync('C:/Users/admin/Desktop/siyeon/sbs_timetable_raw.txt', txt, 'utf8');

  console.log('\n=== 완료 ===');
  console.log('JSON: C:/Users/admin/Desktop/siyeon/sbs_raw2.json');
  console.log('TXT:  C:/Users/admin/Desktop/siyeon/sbs_timetable_raw.txt');
}

main().catch(console.error);
