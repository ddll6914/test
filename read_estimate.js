const winax = require('winax');
const xl = new ActiveXObject('Excel.Application');
xl.Visible = false;
xl.DisplayAlerts = false;

const path = 'C:\\Users\\admin\\Desktop\\★멘토업무파일\\1.영업자료(영업일정,수강생,견적서)\\과정별 견적서_12 (복구됨) (자동 저장됨3).xlsx';
const wb = xl.Workbooks.Open(path);
console.log('시트 수:', wb.Sheets.Count);
for (var s = 1; s <= wb.Sheets.Count; s++) {
  console.log(s + ':', wb.Sheets.Item(s).Name);
}

// 이유나 찾기 - 모든 시트에서 검색
for (var s = 1; s <= wb.Sheets.Count; s++) {
  var ws = wb.Sheets.Item(s);
  var ur;
  try { ur = ws.UsedRange; } catch(e) { continue; }
  var rows = ur.Rows.Count;
  var cols = ur.Columns.Count;
  var vals;
  try { vals = ur.Value2; } catch(e) { continue; }

  for (var r = 1; r <= rows; r++) {
    for (var c = 1; c <= cols; c++) {
      var v;
      try {
        v = rows === 1 ? (cols === 1 ? vals : vals[c-1]) :
            cols === 1 ? vals[r-1] : vals[r-1][c-1];
      } catch(e) { continue; }
      if (v && String(v).indexOf('이유나') >= 0) {
        console.log('\n=== 발견! 시트:', ws.Name, '행:', r, '열:', c, '값:', v);
        // 해당 행 주변 10행 출력
        var start = Math.max(1, r-5);
        var end = Math.min(rows, r+30);
        for (var rr = start; rr <= end; rr++) {
          var row = [];
          for (var cc = 1; cc <= Math.min(cols, 15); cc++) {
            var vv;
            try {
              vv = rows === 1 ? (cols === 1 ? vals : vals[cc-1]) :
                   cols === 1 ? vals[rr-1] : vals[rr-1][cc-1];
            } catch(e) { vv = ''; }
            row.push(vv === null || vv === undefined ? '' : String(vv).substring(0, 25));
          }
          if (row.some(function(x){ return x !== ''; }))
            console.log('행' + rr + ': ' + row.join(' | '));
        }
      }
    }
  }
}

wb.Close(false);
xl.Quit();
console.log('\n완료');
