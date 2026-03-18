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
    const timer = setTimeout(() => { if (!done) { done = true; ws.close(); reject(new Error('CDP timeout')); } }, 20000);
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
  const label = weekType === '0' ? '평일반' : '주말반';
  console.log('\n=== ' + label + ' | 개강일: ' + openDate + ' ===');

  await cdp('Page.navigate', { url: 'http://sbs.koreagroupware.com/app/sv/sv_time_list/sv_time_list.asp' });
  await sleep(2500);

  await evaluate('document.querySelector("#SiteCode").value = "01";');
  await evaluate('sv_time_list.Fn_sv_changeSite();');
  await sleep(800);

  await evaluate('document.querySelector("#PlaceSeq").value = "2";');
  await evaluate('sv_time_list.Fn_sv_changePlace();');
  await sleep(800);

  await evaluate('document.querySelector("#WeekType").value = "' + weekType + '";');
  await evaluate('sv_time_list.Fn_sv_changeWeekType();');
  await sleep(1000);

  // Check available dates
  const availDates = await evaluate('JSON.stringify(Array.from(document.querySelector("#selOpenDate").options).map(function(o){ return o.value; }).filter(function(v){ return v.length > 0; }))');
  const dateArr = JSON.parse(availDates);

  if (dateArr.indexOf(openDate) < 0) {
    console.log('Date not available. Available:', dateArr.slice(0, 8).join(', '));
    return null;
  }

  await evaluate('document.querySelector("#selOpenDate").value = "' + openDate + '";');
  console.log('Date set OK. Clicking search...');

  await evaluate('sv_time_list.Fn_sv_loadData();');
  await sleep(4000);

  // Extract full table
  const tableText = await evaluate(`
    (function(){
      var el = document.querySelector('#excel_view');
      if (!el) return 'NO #excel_view found';
      var rows = el.querySelectorAll('tr');
      var lines = [];
      rows.forEach(function(tr) {
        var cells = tr.querySelectorAll('th, td');
        var row = [];
        cells.forEach(function(td) {
          var t = (td.innerText || '').trim().replace(/\\s+/g, ' ');
          row.push(t);
        });
        if (row.some(function(c){ return c.length > 0; })) {
          lines.push(row.join('\\t'));
        }
      });
      return lines.join('\\n');
    })()
  `);

  console.log('Data length:', tableText ? tableText.length : 0);
  return tableText;
}

async function main() {
  _pageId = await getPageId();
  if (!_pageId) { console.error('SBS page not found'); return; }

  // 주말반 dates
  const weekendDates = ['2026-01-03', '2026-02-21', '2026-03-14', '2026-04-18'];

  const results = {};
  for (const date of weekendDates) {
    const data = await fetchTimetable('1', date);
    results[date] = data || '';
    await sleep(500);
  }

  // Load existing data
  let existing = {};
  try { existing = JSON.parse(fs.readFileSync('C:/Users/admin/Desktop/siyeon/sbs_raw2.json', 'utf8')); } catch(e) {}
  existing['주말반'] = results;

  fs.writeFileSync('C:/Users/admin/Desktop/siyeon/sbs_raw2.json', JSON.stringify(existing, null, 2), 'utf8');

  // Build text summary
  let txt = '=== 주말반 시간표 (2026 1~4월) ===\n';
  for (const [date, data] of Object.entries(results)) {
    txt += '\n---------- 개강일: ' + date + ' ----------\n';
    txt += (data || '(없음)') + '\n';
  }
  fs.appendFileSync('C:/Users/admin/Desktop/siyeon/sbs_timetable_raw.txt', '\n\n' + txt, 'utf8');

  console.log('\n=== 완료 ===');

  // Print sample
  for (const [date, data] of Object.entries(results)) {
    console.log('\n--- ' + date + ' ---');
    if (data) console.log(data.substring(0, 1500));
  }
}

main().catch(console.error);
