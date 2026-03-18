// 핵심 시트만 빠르게 추출 (수식 + 헤더 위주)
const winax = require('winax');
const fs = require('fs');

const xl = new ActiveXObject('Excel.Application');
xl.Visible = false;
xl.DisplayAlerts = false;

// 추출 대상 파일 및 시트
const TARGETS = [
  {
    key: 'student_mgmt',
    path: 'C:\\Users\\admin\\Desktop\\★멘토업무파일\\1.영업자료(영업일정,수강생,견적서)\\★수강생관리파일_v0713_자동저장2.xlsx',
    label: '수강생관리파일',
    sheets: ['잔액리스트', '시간표법칙_평일', '시간표법칙_주말', 'DB규정', '수강료&할인율', '환불양식(중퇴,공제금기간등)']
  },
  {
    key: 'estimate',
    path: 'C:\\Users\\admin\\Desktop\\★멘토업무파일\\1.영업자료(영업일정,수강생,견적서)\\과정별 견적서_12.30.xlsx',
    label: '과정별 견적서',
    sheets: null // 전체
  },
  {
    key: 'attendance',
    path: 'C:\\Users\\admin\\Desktop\\★멘토업무파일\\4.국취출석부\\출석부 양식.xls',
    label: '출석부 양식',
    sheets: null // 전체
  }
];

var memDir = 'C:\\Users\\admin\\.claude\\projects\\C--Users-admin\\memory\\excel';
if (!fs.existsSync(memDir)) fs.mkdirSync(memDir, { recursive: true });

function extractSheet(ws, label) {
  var out = [];
  var ur;
  try { ur = ws.UsedRange; } catch(e) { return ['(시트 오류: ' + e.message + ')']; }
  var rows = ur.Rows.Count;
  var cols = ur.Columns.Count;
  out.push('### 시트: ' + ws.Name + ' (' + rows + '행 × ' + cols + '열)');

  // 헤더 (1~3행)
  var maxHdr = Math.min(3, rows);
  for (var r = 1; r <= maxHdr; r++) {
    var row = [];
    for (var c = 1; c <= Math.min(cols, 20); c++) {
      var v = ws.Cells.Item(r, c).Value2;
      row.push(v === null || v === undefined ? '' : String(v).substring(0, 25));
    }
    if (row.some(function(x){ return x !== ''; }))
      out.push('행' + r + ': ' + row.join(' | '));
  }

  // 수식 수집 (최대 30행)
  var formulas = [];
  var maxFR = Math.min(rows, 30);
  for (var r = 1; r <= maxFR; r++) {
    for (var c = 1; c <= cols; c++) {
      try {
        var f = String(ws.Cells.Item(r, c).Formula || '');
        if (f.indexOf('=') === 0) {
          var col = c <= 26 ? String.fromCharCode(64 + c) : String.fromCharCode(64 + Math.floor((c-1)/26)) + String.fromCharCode(64 + ((c-1)%26+1));
          formulas.push(col + r + ': ' + f.substring(0, 100));
        }
      } catch(e) {}
    }
  }
  if (formulas.length > 0) {
    out.push('**수식:**');
    formulas.forEach(function(f) { out.push('  ' + f); });
  }

  // 샘플 데이터 (4~15행)
  if (rows > 3) {
    out.push('**샘플 (4~15행):**');
    var maxD = Math.min(rows, 15);
    for (var r = 4; r <= maxD; r++) {
      var row = [];
      for (var c = 1; c <= Math.min(cols, 15); c++) {
        var v = ws.Cells.Item(r, c).Value2;
        row.push(v === null || v === undefined ? '' : String(v).substring(0, 20));
      }
      if (row.some(function(x){ return x !== ''; }))
        out.push('행' + r + ': ' + row.join(' | '));
    }
  }
  out.push('');
  return out;
}

TARGETS.forEach(function(t) {
  console.log('\n처리 중:', t.label);
  var wb;
  try { wb = xl.Workbooks.Open(t.path); }
  catch(e) { console.log('열기 실패:', e.message); return; }

  var out = ['# ' + t.label + ' - 구조 메모리', '경로: ' + t.path, ''];
  var count = wb.Sheets.Count;

  for (var s = 1; s <= count; s++) {
    var ws = wb.Sheets.Item(s);
    var name = ws.Name;
    if (t.sheets && t.sheets.indexOf(name) < 0) continue;
    console.log(' 시트:', name);
    var lines = extractSheet(ws, t.label);
    lines.forEach(function(l) { out.push(l); });
  }

  wb.Close(false);
  var outPath = memDir + '\\' + t.key + '.md';
  fs.writeFileSync(outPath, out.join('\n'), 'utf8');
  console.log('저장:', outPath);
});

xl.Quit();
console.log('\n완료');
