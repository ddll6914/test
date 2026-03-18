const winax = require('winax');
const xl = new ActiveXObject('Excel.Application');
xl.Visible = false;
const path = 'C:/Users/admin/Desktop/★멘토업무파일/4.국취출석부/국취/김민지_국취_3900(시간표 수정필요)/02월 출석부_김민지.xls';
const wb = xl.Workbooks.Open(path);
const ws = wb.ActiveSheet;
const ur = ws.UsedRange;
const rows = ur.Rows.Count;
const cols = ur.Columns.Count;
console.log('총 행수:', rows, '열수:', cols);
for(let r=1; r<=rows; r++){
  let row = [];
  for(let c=1; c<=cols; c++){
    const v = ws.Cells.Item(r,c).Value2;
    row.push(v === null || v === undefined ? '' : String(v).substring(0,15));
  }
  const nonEmpty = row.filter(function(x){ return x !== ''; }).length;
  if(nonEmpty > 0) console.log('행'+r+'['+cols+']:', row.join(' | '));
}
wb.Close(false);
xl.Quit();
