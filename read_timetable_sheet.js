const winax = require('winax');
const fs = require('fs');
const xl = new ActiveXObject('Excel.Application');
xl.Visible = false;
xl.DisplayAlerts = false;

const wb = xl.Workbooks.Open('C:\\Users\\admin\\Desktop\\★멘토업무파일\\1.영업자료(영업일정,수강생,견적서)\\★수강생관리파일_v0713_자동저장2.xlsx');

// 시간표 시트 전체 읽기 (앞부분 100행)
var ws = wb.Sheets('시간표');
var ur = ws.UsedRange;
var rows = ur.Rows.Count;
var cols = ur.Columns.Count;
console.log('시간표 시트:', rows + '행 × ' + cols + '열');

// Value2 배열로 한번에
var vals = ur.Value2;

function getV(r, c) {
  if (rows === 1 && cols === 1) return vals;
  if (rows === 1) return vals[c-1];
  if (cols === 1) return vals[r-1];
  try { return vals[r-1][c-1]; } catch(e) { return ''; }
}

// 처음 80행 출력 (구조 파악)
var out = [];
for (var r = 1; r <= Math.min(rows, 80); r++) {
  var row = [];
  for (var c = 1; c <= Math.min(cols, 20); c++) {
    var v = getV(r, c);
    row.push(v === null || v === undefined ? '' : String(v).substring(0, 20));
  }
  if (row.some(function(x){ return x !== ''; }))
    out.push('행' + r + ': ' + row.join(' | '));
}
console.log(out.join('\n'));

// 실제 셀 색상/서식도 확인 (1~30행, 1~15열)
console.log('\n=== 셀 서식 (행1~30) ===');
for (var r = 1; r <= 30; r++) {
  var cl = ws.Cells.Item(r, 1);
  var bg = cl.Interior.Color;
  var h = cl.RowHeight;
  var v = getV(r, 1);
  if (v !== null && v !== undefined && String(v) !== '')
    console.log('행' + r + ' 높이:' + h + ' bg:' + bg + ' val:' + String(v).substring(0, 30));
}

// 수업시간표(정규) 시트도 확인
try {
  var ws2 = wb.Sheets('수업시간표(정규)');
  var ur2 = ws2.UsedRange;
  var r2 = ur2.Rows.Count, c2 = ur2.Columns.Count;
  console.log('\n=== 수업시간표(정규):', r2 + '행×' + c2 + '열 ===');
  var vals2 = ur2.Value2;
  function getV2(r, c) {
    if (r2===1&&c2===1) return vals2;
    if (r2===1) return vals2[c-1];
    if (c2===1) return vals2[r-1];
    try { return vals2[r-1][c-1]; } catch(e) { return ''; }
  }
  for (var r = 1; r <= Math.min(r2, 40); r++) {
    var row = [];
    for (var c = 1; c <= Math.min(c2, 20); c++) {
      var v = getV2(r, c);
      row.push(v===null||v===undefined?'':String(v).substring(0,18));
    }
    if (row.some(function(x){ return x!==''; }))
      console.log('행' + r + ': ' + row.join(' | '));
  }
} catch(e) { console.log('수업시간표(정규) 오류:', e.message); }

wb.Close(false);
xl.Quit();
console.log('\n완료');
