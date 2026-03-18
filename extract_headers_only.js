// 헤더 + 첫 5행 + 수식(첫 3행) 만 추출 (초고속)
const winax = require('winax');
const fs = require('fs');

const xl = new ActiveXObject('Excel.Application');
xl.Visible = false;
xl.DisplayAlerts = false;

var memDir = 'C:\\Users\\admin\\.claude\\projects\\C--Users-admin\\memory\\excel';
if (!fs.existsSync(memDir)) fs.mkdirSync(memDir, { recursive: true });

function extractHeaders(wb, sheetName) {
  var ws;
  try { ws = wb.Sheets(sheetName); } catch(e) { return '(시트 없음: ' + sheetName + ')'; }
  var out = [];
  var ur;
  try { ur = ws.UsedRange; } catch(e) { return '(오류)'; }
  var rows = ur.Rows.Count;
  var cols = ur.Columns.Count;
  out.push('### ' + sheetName + ' (' + rows + '행×' + cols + '열)');

  // 1~5행 데이터
  var maxR = Math.min(rows, 5);
  for (var r = 1; r <= maxR; r++) {
    var row = [];
    var maxC = Math.min(cols, 20);
    for (var c = 1; c <= maxC; c++) {
      var v = ws.Cells.Item(r, c).Value2;
      row.push(v === null || v === undefined ? '' : String(v).substring(0, 20));
    }
    if (row.some(function(x){ return x !== ''; }))
      out.push('행' + r + ': ' + row.join(' | '));
  }

  // 수식 (1~5행만)
  var formulas = [];
  for (var r = 1; r <= Math.min(rows, 5); r++) {
    for (var c = 1; c <= Math.min(cols, 30); c++) {
      try {
        var f = String(ws.Cells.Item(r, c).Formula || '');
        if (f.indexOf('=') === 0) {
          var col = c <= 26 ? String.fromCharCode(64+c) : String.fromCharCode(64+Math.floor((c-1)/26))+String.fromCharCode(64+((c-1)%26+1));
          formulas.push('  ' + col + r + ': ' + f.substring(0, 100));
        }
      } catch(e) {}
    }
  }
  if (formulas.length) { out.push('수식:'); formulas.forEach(function(f){out.push(f);}); }
  out.push('');
  return out.join('\n');
}

// 1. 수강생관리파일 - 핵심 시트만
console.log('수강생관리파일 처리...');
var wb1 = xl.Workbooks.Open('C:\\Users\\admin\\Desktop\\★멘토업무파일\\1.영업자료(영업일정,수강생,견적서)\\★수강생관리파일_v0713_자동저장2.xlsx');
var sheets1 = ['잔액리스트', '시간표법칙_평일', '시간표법칙_주말', 'DB규정', '수강료&할인율', '환불양식(중퇴,공제금기간등)'];
var out1 = ['# 수강생관리파일 - 핵심 시트 구조\n경로: ★수강생관리파일_v0713_자동저장2.xlsx\n'];
sheets1.forEach(function(s) {
  console.log(' 시트:', s);
  out1.push(extractHeaders(wb1, s));
});
wb1.Close(false);
fs.writeFileSync(memDir + '\\student_mgmt.md', out1.join('\n'), 'utf8');
console.log('저장: student_mgmt.md');

// 2. 견적서
console.log('\n견적서 처리...');
var wb2;
try {
  wb2 = xl.Workbooks.Open('C:\\Users\\admin\\Desktop\\★멘토업무파일\\1.영업자료(영업일정,수강생,견적서)\\과정별 견적서_12.30.xlsx');
  var out2 = ['# 과정별 견적서 - 구조\n'];
  for (var s = 1; s <= wb2.Sheets.Count; s++) {
    var ws = wb2.Sheets.Item(s);
    console.log(' 시트:', ws.Name);
    out2.push(extractHeaders(wb2, ws.Name));
  }
  wb2.Close(false);
  fs.writeFileSync(memDir + '\\estimate.md', out2.join('\n'), 'utf8');
  console.log('저장: estimate.md');
} catch(e) { console.log('견적서 실패:', e.message); }

// 3. 출석부 양식
console.log('\n출석부 양식 처리...');
try {
  var wb3 = xl.Workbooks.Open('C:\\Users\\admin\\Desktop\\★멘토업무파일\\4.국취출석부\\출석부 양식.xls');
  var out3 = ['# 출석부 양식 - 구조\n'];
  for (var s = 1; s <= wb3.Sheets.Count; s++) {
    var ws = wb3.Sheets.Item(s);
    console.log(' 시트:', ws.Name);
    out3.push(extractHeaders(wb3, ws.Name));
  }
  wb3.Close(false);
  fs.writeFileSync(memDir + '\\attendance.md', out3.join('\n'), 'utf8');
  console.log('저장: attendance.md');
} catch(e) { console.log('출석부 실패:', e.message); }

xl.Quit();
console.log('\n완료');
