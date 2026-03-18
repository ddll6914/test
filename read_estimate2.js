var winax = require('winax');
var xl = new ActiveXObject('Excel.Application');
xl.Visible = false;
xl.DisplayAlerts = false;

var path = 'C:\\Users\\admin\\Desktop\\★멘토업무파일\\1.영업자료(영업일정,수강생,견적서)\\과정별 견적서_12 (복구됨) (자동 저장됨3).xlsx';
var wb = xl.Workbooks.Open(path);

console.log('=== 시트 목록 ===');
for(var s=1; s<=wb.Sheets.Count; s++) {
  console.log(s + ':', wb.Sheets.Item(s).Name);
}

// 과정_신규 시트만 출력
for(var s=1; s<=wb.Sheets.Count; s++) {
  var ws = wb.Sheets.Item(s);
  if(ws.Name.indexOf('신규') < 0) continue;

  var ur;
  try { ur = ws.UsedRange; } catch(e) { continue; }
  var rows = ur.Rows.Count;
  var cols = ur.Columns.Count;

  var vals;
  try { vals = ur.Value2; } catch(e) { continue; }

  console.log('\n====== 시트:', ws.Name, '(' + rows + '행 x ' + cols + '열) ======');

  for(var r=1; r<=rows; r++) {
    var row = [];
    for(var c=1; c<=cols; c++) {
      var v;
      try {
        v = (rows===1) ? (cols===1 ? vals : vals[c-1]) :
            (cols===1 ? vals[r-1] : vals[r-1][c-1]);
      } catch(e) { v=''; }
      row.push(v===null||v===undefined ? '' : String(v).substring(0,50));
    }
    if(row.some(function(x){ return x.trim()!==''; })) {
      console.log('행'+r+': ' + row.join(' | '));
    }
  }
}

wb.Close(false);
xl.Quit();
console.log('\n완료');
