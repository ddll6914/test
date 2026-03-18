const WebSocket = require('ws');
const http = require('http');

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
    const timer = setTimeout(() => { if (!done) { done = true; ws.close(); reject(new Error('timeout')); } }, 15000);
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

async function main() {
  _pageId = await getPageId();
  console.log('Page ID:', _pageId);

  // Navigate to timetable page
  await cdp('Page.navigate', { url: 'http://sbs.koreagroupware.com/app/sv/sv_time_list/sv_time_list.asp' });
  await sleep(2500);

  // Find ALL clickable elements
  const allClickable = await evaluate(`JSON.stringify(
    Array.from(document.querySelectorAll('a, button, input[type=button], input[type=submit], input[type=image]')).map(function(el) {
      return {
        tag: el.tagName,
        type: el.type || '',
        id: el.id || '',
        className: el.className || '',
        text: (el.innerText || el.value || el.alt || '').trim().substring(0, 50),
        onclick: (el.getAttribute('onclick') || '').substring(0, 100),
        href: el.getAttribute('href') || ''
      };
    })
  )`);
  console.log('=== All Clickable Elements ===');
  console.log(allClickable);

  // Check for any element containing 검색
  const searchElements = await evaluate(`JSON.stringify(
    Array.from(document.querySelectorAll('*')).filter(function(el) {
      var t = (el.innerText || el.value || el.alt || '').trim();
      return t === '검색' || t === '조회';
    }).map(function(el) {
      return {
        tag: el.tagName,
        id: el.id,
        className: el.className,
        text: (el.innerText || el.value || '').trim().substring(0, 30),
        onclick: el.getAttribute('onclick') || ''
      };
    })
  )`);
  console.log('\n=== Elements with 검색/조회 text ===');
  console.log(searchElements);

  // Get search area HTML around the date select
  const searchAreaHTML = await evaluate(`
    (function() {
      var dateEl = document.querySelector('#selOpenDate');
      if (!dateEl) return 'No date select found';
      var parent = dateEl.parentElement;
      for (var i = 0; i < 3; i++) {
        if (parent && parent.parentElement) parent = parent.parentElement;
      }
      return parent ? parent.outerHTML.substring(0, 3000) : 'no parent';
    })()
  `);
  console.log('\n=== Search Area HTML ===');
  console.log(searchAreaHTML);
}

main().catch(console.error);
