const WebSocket = require('ws');

const PAGE_ID_PLACEHOLDER = '__PAGE_ID__';

function getPageId() {
  return new Promise((resolve, reject) => {
    const http = require('http');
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

function cdp(pageId, method, params) {
  return new Promise((resolve, reject) => {
    const ws = new WebSocket('ws://localhost:9222/devtools/page/' + pageId);
    const msgId = Math.floor(Math.random() * 10000);
    let resolved = false;
    ws.on('open', () => ws.send(JSON.stringify({id: msgId, method, params: params || {}})));
    ws.on('message', (data) => {
      const msg = JSON.parse(data);
      if (msg.id === msgId) {
        ws.close();
        resolved = true;
        resolve(msg.result);
      }
    });
    ws.on('error', (e) => { if (!resolved) reject(e); });
    setTimeout(() => { if (!resolved) { ws.close(); reject(new Error('timeout')); } }, 15000);
  });
}

function sleep(ms) { return new Promise(r => setTimeout(r, ms)); }

async function evaluate(pageId, expr) {
  const res = await cdp(pageId, 'Runtime.evaluate', {
    expression: expr,
    returnByValue: true,
    awaitPromise: false
  });
  if (res && res.result) return res.result.value;
  return null;
}

async function scrapeTable(pageId, weekType, openDate) {
  // Set form values and submit
  const script = `
    (function() {
      // Set SiteCode
      var sc = document.querySelector('select[name="SiteCode"]');
      if(sc) sc.value = '01';

      // Set PlaceSeq
      var ps = document.querySelector('select[name="PlaceSeq"]');
      if(ps) ps.value = '2';

      // Set WeekType
      var wt = document.querySelector('select[name="WeekType"]');
      if(wt) wt.value = '${weekType}';

      // Set date
      var dt = document.querySelector('input[name="selOpenDate"], #selOpenDate');
      if(dt) { dt.value = '${openDate}'; } else {
        // try other selectors
        var allInputs = document.querySelectorAll('input');
        for(var i=0; i<allInputs.length; i++) {
          if(allInputs[i].name && allInputs[i].name.toLowerCase().includes('date')) {
            allInputs[i].value = '${openDate}';
          }
        }
      }

      return JSON.stringify({
        siteCode: sc ? sc.value : 'N/A',
        placeSeq: ps ? ps.value : 'N/A',
        weekType: wt ? wt.value : 'N/A',
        formCount: document.forms.length,
        url: location.href
      });
    })()
  `;

  const info = await evaluate(pageId, script);
  console.log('Form state:', info);

  // Submit form
  await evaluate(pageId, `
    (function() {
      var f = document.forms[0] || document.querySelector('form');
      if(f) f.submit();
      return 'submitted';
    })()
  `);

  await sleep(3000);

  // Extract table data
  const tableData = await evaluate(pageId, `
    (function() {
      var result = { url: location.href, html: '' };
      var excel = document.querySelector('#excel_view');
      if(excel) {
        result.html = excel.innerText.substring(0, 50000);
      } else {
        result.html = document.body.innerText.substring(0, 5000);
      }
      return JSON.stringify(result);
    })()
  `);

  return tableData;
}

async function main() {
  const pageId = await getPageId();
  if (!pageId) {
    console.error('SBS page not found. Make sure you are logged in.');
    return;
  }
  console.log('Page ID:', pageId);

  // Navigate to timetable
  await cdp(pageId, 'Page.navigate', { url: 'http://sbs.koreagroupware.com/app/sv/sv_time_list/sv_time_list.asp' });
  await sleep(3000);

  // Check page structure
  const pageInfo = await evaluate(pageId, `JSON.stringify({
    title: document.title,
    url: location.href,
    selects: Array.from(document.querySelectorAll('select')).map(function(s) { return {name: s.name, id: s.id, optCount: s.options.length, first3: Array.from(s.options).slice(0,3).map(function(o){ return o.value+':'+o.text; })}; }),
    inputs: Array.from(document.querySelectorAll('input')).slice(0,10).map(function(i){ return {name: i.name, id: i.id, type: i.type, value: i.value}; })
  })`);

  console.log('=== Page Structure ===');
  console.log(pageInfo);
}

main().catch(console.error);
