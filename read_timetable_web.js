const puppeteer = require('puppeteer-core');

(async () => {
  const browser = await puppeteer.launch({
    executablePath: 'C:\\Users\\admin\\AppData\\Local\\Google\\Chrome\\Application\\chrome.exe',
    userDataDir: 'C:\\Users\\admin\\AppData\\Local\\Google\\Chrome\\User Data',
    headless: true,
    args: ['--no-sandbox', '--profile-directory=Default']
  });

  const page = await browser.newPage();
  await page.goto('http://sbs.koreagroupware.com/app/sv/sv_time_list/sv_time_list.asp', {
    waitUntil: 'networkidle2',
    timeout: 30000
  });

  // 페이지 제목 확인
  const title = await page.title();
  console.log('페이지 제목:', title);
  console.log('URL:', page.url());

  // 테이블 데이터 추출
  const data = await page.evaluate(() => {
    const results = [];
    const tables = document.querySelectorAll('table');
    tables.forEach((table, ti) => {
      const rows = table.querySelectorAll('tr');
      if (rows.length === 0) return;
      results.push('=== 테이블 ' + (ti+1) + ' (행수:' + rows.length + ') ===');
      rows.forEach((row, ri) => {
        const cells = row.querySelectorAll('td, th');
        const cellTexts = Array.from(cells).map(c => c.innerText.trim().replace(/\n/g, ' ').substring(0, 30));
        if (cellTexts.some(t => t !== '')) {
          results.push('행' + (ri+1) + ': ' + cellTexts.join(' | '));
        }
      });
    });
    return results;
  });

  data.forEach(line => console.log(line));

  await browser.close();
})();
