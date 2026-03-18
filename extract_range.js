// UsedRange.Value2로 전체 배열 한번에 읽기 (빠름)
const winax = require('winax');
const fs = require('fs');

const xl = new ActiveXObject('Excel.Application');
xl.Visible = false;
xl.DisplayAlerts = false;

var memDir = 'C:\\Users\\admin\\.claude\\projects\\C--Users-admin\\memory\\excel';
if (!fs.existsSync(memDir)) fs.mkdirSync(memDir, { recursive: true });

function sheetToMd(ws) {
  var out = [];
  var ur, rows, cols;
  try {
    ur = ws.UsedRange;
    rows = ur.Rows.Count;
    cols = ur.Columns.Count;
  } catch(e) { return ['(읽기 오류: ' + e.message + ')']; }

  out.push('### ' + ws.Name + ' (' + rows + '행×' + cols + '열)');

  // Value2 배열로 한번에 가져오기
  var vals;
  try {
    vals = ur.Value2;
  } catch(e) {
    out.push('(Value2 오류: ' + e.message + ')');
    return out;
  }

  // 최대 20행만 출력
  var maxR = Math.min(rows, 20);
  for (var r = 1; r <= maxR; r++) {
    var row = [];
    var maxC = Math.min(cols, 20);
    for (var c = 1; c <= maxC; c++) {
      var v;
      try {
        v = rows === 1 ? (cols === 1 ? vals : vals[c-1]) :
            cols === 1 ? vals[r-1] : vals[r-1][c-1];
      } catch(e) { v = ''; }
      row.push(v === null || v === undefined ? '' : String(v).substring(0, 20));
    }
    if (row.some(function(x){ return x !== ''; }))
      out.push('행' + r + ': ' + row.join(' | '));
  }
  if (rows > 20) out.push('...(총 ' + rows + '행)');
  out.push('');
  return out;
}

// 수강생관리파일 핵심 시트
console.log('수강생관리파일...');
var wb1 = xl.Workbooks.Open('C:\\Users\\admin\\Desktop\\★멘토업무파일\\1.영업자료(영업일정,수강생,견적서)\\★수강생관리파일_v0713_자동저장2.xlsx');
var targets1 = ['잔액리스트', '시간표법칙_평일', '시간표법칙_주말', 'DB규정', '수강료&할인율', '환불양식(중퇴,공제금기간등)'];
var out1 = ['# 수강생관리파일 핵심시트\n'];
targets1.forEach(function(name) {
  process.stdout.write(' ' + name + '... ');
  try {
    var ws = wb1.Sheets(name);
    sheetToMd(ws).forEach(function(l){ out1.push(l); });
    console.log('OK');
  } catch(e) { console.log('실패:', e.message); out1.push('### ' + name + ' (오류)\n'); }
});
wb1.Close(false);
fs.writeFileSync(memDir + '\\student_mgmt.md', out1.join('\n'), 'utf8');
console.log('저장 완료: student_mgmt.md');

// 견적서
console.log('\n견적서...');
try {
  var wb2 = xl.Workbooks.Open('C:\\Users\\admin\\Desktop\\★멘토업무파일\\1.영업자료(영업일정,수강생,견적서)\\과정별 견적서_12.30.xlsx');
  var out2 = ['# 과정별 견적서\n'];
  for (var s = 1; s <= wb2.Sheets.Count; s++) {
    var ws = wb2.Sheets.Item(s);
    process.stdout.write(' ' + ws.Name + '... ');
    sheetToMd(ws).forEach(function(l){ out2.push(l); });
    console.log('OK');
  }
  wb2.Close(false);
  fs.writeFileSync(memDir + '\\estimate.md', out2.join('\n'), 'utf8');
  console.log('저장 완료: estimate.md');
} catch(e) { console.log('견적서 실패:', e.message); }

// 출석부
console.log('\n출석부...');
try {
  var wb3 = xl.Workbooks.Open('C:\\Users\\admin\\Desktop\\★멘토업무파일\\4.국취출석부\\출석부 양식.xls');
  var out3 = ['# 출석부 양식\n'];
  for (var s = 1; s <= wb3.Sheets.Count; s++) {
    var ws = wb3.Sheets.Item(s);
    process.stdout.write(' ' + ws.Name + '... ');
    sheetToMd(ws).forEach(function(l){ out3.push(l); });
    console.log('OK');
  }
  wb3.Close(false);
  fs.writeFileSync(memDir + '\\attendance.md', out3.join('\n'), 'utf8');
  console.log('저장 완료: attendance.md');
} catch(e) { console.log('출석부 실패:', e.message); }

xl.Quit();
console.log('\n전체 완료');
