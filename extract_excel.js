const winax = require('winax');
const fs = require('fs');
const path = require('path');

const xl = new ActiveXObject('Excel.Application');
xl.Visible = false;
xl.DisplayAlerts = false;

const FILES = [
  {
    key: 'student_mgmt',
    path: 'C:\\Users\\admin\\Desktop\\★멘토업무파일\\1.영업자료(영업일정,수강생,견적서)\\★수강생관리파일_v0713_자동저장2.xlsx',
    label: '수강생관리파일'
  },
  {
    key: 'estimate',
    path: 'C:\\Users\\admin\\Desktop\\★멘토업무파일\\1.영업자료(영업일정,수강생,견적서)\\과정별 견적서_12.30.xlsx',
    label: '과정별 견적서'
  },
  {
    key: 'attendance',
    path: 'C:\\Users\\admin\\Desktop\\★멘토업무파일\\4.국취출석부\\출석부 양식.xls',
    label: '출석부 양식'
  }
];

function getCellInfo(ws, r, c) {
  var cell = ws.Cells.Item(r, c);
  var val = cell.Value2;
  var formula = cell.Formula;
  var result = {
    val: val === null || val === undefined ? '' : String(val).substring(0, 40),
    formula: (formula && formula !== '' && formula.indexOf('=') === 0) ? formula.substring(0, 80) : ''
  };
  return result;
}

var memoryDir = 'C:\\Users\\admin\\.claude\\projects\\C--Users-admin\\memory\\excel';
if (!fs.existsSync(memoryDir)) fs.mkdirSync(memoryDir, { recursive: true });

FILES.forEach(function(fileInfo) {
  console.log('\n========================================');
  console.log('파일:', fileInfo.label);
  console.log('경로:', fileInfo.path);
  console.log('========================================');

  var wb;
  try {
    wb = xl.Workbooks.Open(fileInfo.path);
  } catch(e) {
    console.log('열기 실패:', e.message);
    return;
  }

  var output = [];
  output.push('# ' + fileInfo.label + ' - Excel 구조 메모리');
  output.push('경로: ' + fileInfo.path);
  output.push('추출일: ' + new Date().toLocaleDateString('ko-KR'));
  output.push('');

  for (var s = 1; s <= wb.Sheets.Count; s++) {
    var ws = wb.Sheets.Item(s);
    var sheetName = ws.Name;
    var ur;
    var rows, cols;

    try {
      ur = ws.UsedRange;
      rows = ur.Rows.Count;
      cols = ur.Columns.Count;
    } catch(e) {
      continue;
    }

    console.log('\n--- 시트:', sheetName, '(' + rows + '행 x ' + cols + '열)');
    output.push('## 시트: ' + sheetName + ' (' + rows + '행 x ' + cols + '열)');
    output.push('');

    var formulas = [];
    var headerRow = [];

    // 헤더(1행) 추출
    for (var c = 1; c <= cols; c++) {
      var cell = ws.Cells.Item(1, c);
      var v = cell.Value2;
      headerRow.push(v === null || v === undefined ? '' : String(v).substring(0, 30));
    }
    if (headerRow.filter(function(x){ return x !== ''; }).length > 0) {
      output.push('### 헤더(1행)');
      output.push('| ' + headerRow.join(' | ') + ' |');
      output.push('');
    }

    // 수식 수집 (전체)
    var maxR = Math.min(rows, 50);
    for (var r = 1; r <= maxR; r++) {
      for (var c = 1; c <= cols; c++) {
        try {
          var formula = ws.Cells.Item(r, c).Formula;
          if (formula && formula !== '' && String(formula).indexOf('=') === 0) {
            var colLetter = String.fromCharCode(64 + c);
            formulas.push('  ' + colLetter + r + ': ' + String(formula).substring(0, 100));
          }
        } catch(e) {}
      }
    }

    if (formulas.length > 0) {
      output.push('### 수식 (1~50행)');
      formulas.forEach(function(f) { output.push(f); });
      output.push('');
    }

    // 샘플 데이터 (첫 10행)
    output.push('### 샘플 데이터 (최대 10행)');
    var maxPreviewR = Math.min(rows, 10);
    for (var r = 1; r <= maxPreviewR; r++) {
      var rowData = [];
      for (var c = 1; c <= Math.min(cols, 15); c++) {
        var v = ws.Cells.Item(r, c).Value2;
        rowData.push(v === null || v === undefined ? '' : String(v).substring(0, 20));
      }
      if (rowData.filter(function(x){ return x !== ''; }).length > 0) {
        output.push('행' + r + ': ' + rowData.join(' | '));
      }
    }
    output.push('');
  }

  wb.Close(false);

  var outPath = memoryDir + '\\' + fileInfo.key + '.md';
  fs.writeFileSync(outPath, output.join('\n'), 'utf8');
  console.log('저장 완료:', outPath);
});

xl.Quit();
console.log('\n\n=== 전체 추출 완료 ===');
