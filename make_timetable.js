const winax = require('winax');
const xl = new ActiveXObject('Excel.Application');
xl.Visible = false;
xl.DisplayAlerts = false;

var wb = xl.Workbooks.Add();

// ─── 색상 (Excel OLE Color: R + G*256 + B*65536)
function rgb(r,g,b){ return r + (g<<8) + (b<<16); }
var C = {
  TITLE_BG  : rgb(31, 78,121),   // 진남색
  TITLE_FG  : rgb(255,255,255),
  HEADER_BG : rgb(68,114,196),   // 중간 파랑
  HEADER_FG : rgb(255,255,255),
  TIME_BG   : rgb(189,215,238),  // 연하늘
  TIME_FG   : rgb(31, 78,121),
  EDIT_BG   : rgb(255,230,153),  // 노랑  – 시각편집
  UX_BG     : rgb(197,224,180),  // 연초록 – UX/UI
  AI_BG     : rgb(255,192,203),  // 분홍  – AI
  FOLIO_BG  : rgb(210,180,222),  // 연보라 – 포폴
  EMPTY_BG  : rgb(242,242,242),  // 연회색
  BORDER    : rgb(166,166,166),
  GOLD      : rgb(255,217,102),
  WHITE     : rgb(255,255,255),
  LEGEND_FG : rgb(50, 50, 50),
};

function courseColor(name){
  if(!name) return C.EMPTY_BG;
  if(/포토웍스|디일러|어드밴스/.test(name)) return C.EDIT_BG;
  if(/UIUX|피그마/.test(name))              return C.UX_BG;
  if(/AI크리에이터/.test(name))              return C_AI2_BG;
  if(/AI프롬프트/.test(name))               return C.AI_BG;
  if(/편집포폴|포폴디렉터/.test(name))       return C.FOLIO_BG;
  return C.WHITE;
}

// ─── AI크리에이터 시각편집 강조색 추가
var C_AI2_BG = rgb(255,160,122); // 연어색 – AI크리에이터시각편집 금요반

// ─── 셀 헬퍼
function sc(ws, r, c, val, o){
  var cl = ws.Cells.Item(r,c);
  if(val!==undefined && val!==null) cl.Value = val;
  o = o||{};
  if(o.bg!==undefined)   cl.Interior.Color = o.bg;
  if(o.fg!==undefined)   cl.Font.Color = o.fg;
  if(o.bold!==undefined) cl.Font.Bold   = o.bold;
  if(o.sz!==undefined)   cl.Font.Size   = o.sz;
  if(o.ha!==undefined)   cl.HorizontalAlignment = o.ha; // -4108=center,-4131=left
  if(o.va!==undefined)   cl.VerticalAlignment   = o.va; // -4108=center
  if(o.wrap!==undefined) cl.WrapText = o.wrap;
}

function mg(ws,r1,c1,r2,c2){
  ws.Range(ws.Cells.Item(r1,c1),ws.Cells.Item(r2,c2)).Merge();
}

function bd(ws,r1,c1,r2,c2,color){
  var rng = ws.Range(ws.Cells.Item(r1,c1),ws.Cells.Item(r2,c2));
  color = color||C.BORDER;
  for(var b=7;b<=12;b++){
    try{ rng.Borders.Item(b).LineStyle=1; rng.Borders.Item(b).Color=color; }catch(e){}
  }
}

function cw(ws,c,w){ ws.Columns.Item(c).ColumnWidth=w; }
function rh(ws,r,h){ ws.Rows.Item(r).RowHeight=h; }

// ═══════════════════════════════════════════════
// 섹션 빌더 (startRow 기준으로 그리기, 다음 행 반환)
// ═══════════════════════════════════════════════
function buildSection(ws, startRow, titleText, subText, months, grid, notes){
  var nM = months.length;
  var nT = grid.length;
  var r  = startRow;

  // 타이틀
  rh(ws,r,32);
  mg(ws,r,2,r,2+nM);
  sc(ws,r,2,titleText,{bg:C.TITLE_BG,fg:C.TITLE_FG,bold:true,sz:15,ha:-4108,va:-4108});
  r++;

  // 부제
  rh(ws,r,18);
  mg(ws,r,2,r,2+nM);
  sc(ws,r,2,subText,{bg:C.GOLD,fg:C.TITLE_BG,bold:true,sz:9,ha:-4108,va:-4108});
  r++;

  // 요일 헤더 라벨
  rh(ws,r,16);
  mg(ws,r,2,r,2+nM);
  sc(ws,r,2,'평일 (월~목) 14:00 이후 수강  ·  금요반 AI크리에이터시각편집 14:00~18:00',{bg:C.HEADER_BG,fg:C.HEADER_FG,bold:true,sz:9,ha:-4108,va:-4108});
  r++;

  // 컬럼 헤더 (시간 / 월)
  rh(ws,r,36);
  sc(ws,r,2,'시간 / 수강월',{bg:C.TITLE_BG,fg:C.TITLE_FG,bold:true,sz:9,ha:-4108,va:-4108,wrap:true});
  for(var m=0;m<nM;m++){
    sc(ws,r,3+m,months[m],{bg:C.HEADER_BG,fg:C.HEADER_FG,bold:true,sz:8,ha:-4108,va:-4108,wrap:true});
  }
  var headerRow = r;
  r++;

  // 데이터 행
  for(var t=0;t<nT;t++){
    rh(ws,r,42);
    var g = grid[t];
    var timeLabel = g.time + (g.remark ? '\n(' + g.remark + ')' : '');
    sc(ws,r,2,timeLabel,{bg:C.TIME_BG,fg:C.TIME_FG,bold:true,sz:8,ha:-4108,va:-4108,wrap:true});
    for(var m=0;m<nM;m++){
      var name = g.courses[m]||'';
      var bg   = courseColor(name);
      sc(ws,r,3+m,name,{bg:bg,fg:C.LEGEND_FG,bold:!!name,sz:9,ha:-4108,va:-4108,wrap:true});
    }
    r++;
  }

  // 테두리
  bd(ws,headerRow,2,r-1,2+nM,C.BORDER);

  // 범례
  r++;
  rh(ws,r,16);
  sc(ws,r,2,'■ 색상 범례',{bold:true,sz:9,ha:-4131,fg:rgb(31,78,121)});
  r++;
  var legends=[
    {bg:C.EDIT_BG,  text:'시각편집 과정  (포토웍스 · 디일러 · 어드밴스디자인) – 16:00 월~목'},
    {bg:C.UX_BG,    text:'UX/UI 과정  (UIUX · 피그마1 · 피그마2) – 18:00 또는 20:00 월~목'},
    {bg:C_AI2_BG,   text:'AI크리에이터 시각편집 – 금요반 14:00~18:00 (3~5월, 9~11월)'},
    {bg:C.AI_BG,    text:'AI 프롬프트 과정  (AI프롬프트1·2) – 20:00 짝수달 월~목'},
    {bg:C.FOLIO_BG, text:'포트폴리오 과정  (편집포폴1·2 · 포폴디렉터) – 18:00/20:00'},
  ];
  for(var li=0;li<legends.length;li++){
    rh(ws,r,15);
    sc(ws,r,2,'   ',{bg:legends[li].bg});
    mg(ws,r,3,r,2+nM);
    sc(ws,r,3,legends[li].text,{sz:8,ha:-4131,fg:C.LEGEND_FG});
    r++;
  }

  // 안내사항
  rh(ws,r,16);
  sc(ws,r,2,'■ 배정 안내',{bold:true,sz:9,ha:-4131,fg:rgb(31,78,121)});
  r++;
  for(var ni=0;ni<notes.length;ni++){
    rh(ws,r,14);
    mg(ws,r,2,r,2+nM);
    sc(ws,r,2,notes[ni],{sz:8,ha:-4131,fg:rgb(80,80,80)});
    r++;
  }

  // 총 과목 요약 박스
  rh(ws,r,20);
  mg(ws,r,2,r,2+nM);
  sc(ws,r,2,
    '총 12과목 | 포토웍스·디일러·어드밴스디자인·UIUX·피그마1·피그마2·AI프롬프트1·AI프롬프트2·AI크리에이터시각편집·편집포폴1·편집포폴2·포폴디렉터',
    {bg:C.TITLE_BG,fg:C.TITLE_FG,bold:true,sz:7.5,ha:-4108,va:-4108,wrap:false});
  r++;

  return r; // 다음 섹션 시작 가능 행
}

// ═══════════════════════════════════════════════
// 단일 시트 구성
// ═══════════════════════════════════════════════
var ws = wb.Sheets.Item(1);
ws.Name = '수강계획 시간표';

// 열 너비 – 12개월 플랜 기준(최대 14열)으로 일괄 설정
cw(ws,1,1.5);          // A: 여백
cw(ws,2,17);           // B: 시간 라벨
for(var m=0;m<12;m++) cw(ws,3+m,11.5); // C~N: 월 컬럼 (12개)
cw(ws,15,1.5);         // O: 여백

// 행 1: 상단 여백
rh(ws,1,6);

// ── 섹션 1: 최단기 이수 (6개월), 행 2부터 시작
var nextRow = buildSection(
  ws, 2,
  '이유나님 수강 계획 - 최단기 이수 시간표',
  '총 6개월 완성  |  평일 최대 3타임 + 금요반 병행  |  2026년 3월 개강',
  [
    '3월\n(03/16~04/09)',
    '4월\n(04/13~05/08)',
    '5월\n(05/13~06/05)',
    '6월\n(06/09~07/03)',
    '7월\n(07/07~07/31)',
    '8월\n(08/05~08/28)',
  ],
  [
    { time:'14:00~18:00', remark:'금요반',
      courses:['AI크리에이터\n시각편집','AI크리에이터\n시각편집','AI크리에이터\n시각편집','','',''] },
    { time:'16:00~18:00', remark:'월~목',
      courses:['포토웍스','어드밴스디자인','디일러','','',''] },
    { time:'18:00~20:00', remark:'월~목',
      courses:['','UIUX','피그마1','피그마2','편집포폴1','편집포폴2'] },
    { time:'20:00~22:00', remark:'월~목',
      courses:['','AI프롬프트1','AI프롬프트2','','','포폴디렉터'] },
  ],
  [
    '• AI크리에이터 시각편집: 3~5월 금요반 14:00~18:00 (4시간 수업 / SBS 실제 개설)',
    '• 포토웍스: 3월 16:00 개설 (SBS 확인) | 어드밴스디자인: 4월 16:00 | 디일러: 5월 16:00',
    '• UIUX: 4월 18:00 개설 → 피그마1: 5월 18:00 → 피그마2: 6월 18:00 (로테이션)',
    '• AI프롬프트1: 4월 20:00 (짝수달 개설) → AI프롬프트2: 5월 20:00 연속',
    '• 편집포폴1 → 편집포폴2: 7~8월 18:00 상시 개설 | 포폴디렉터: 8월 20:00 짝수달',
    '• 선수과목 순서: 포토웍스→어드밴스→디일러 | UIUX→피그마1→2 | 포폴1→2→디렉터',
  ]
);

// ── 섹션 구분 여백 (3행)
rh(ws, nextRow,   8);
rh(ws, nextRow+1, 8);
rh(ws, nextRow+2, 8);
nextRow += 3;

// ── 섹션 2: 최장기 이수 (12개월)
buildSection(
  ws, nextRow,
  '이유나님 수강 계획 - 최장기 이수 시간표',
  '총 12개월 완성  |  월 1~2과목 순차 수강  |  2026년 3월 ~ 2027년 2월',
  [
    '3월\n(03/16~)',
    '4월\n(04/13~)',
    '5월\n(05/13~)',
    '6월\n(06/09~)',
    '7월\n(07/07~)',
    '8월\n(08/05~)',
    '9월\n(09/08~)',
    '10월\n(10/13~)',
    '11월\n(11/10~)',
    '12월\n(12/08~)',
    '1월\n(01/06~)',
    '2월\n(02/03~)',
  ],
  [
    { time:'14:00~18:00', remark:'금요반',
      courses:['AI크리에이터\n시각편집','AI크리에이터\n시각편집','AI크리에이터\n시각편집','','','','AI크리에이터\n시각편집','AI크리에이터\n시각편집','AI크리에이터\n시각편집','','',''] },
    { time:'16:00~18:00', remark:'월~목',
      courses:['포토웍스','어드밴스디자인','디일러','','','','','','','','',''] },
    { time:'18:00~20:00', remark:'월~목',
      courses:['','','','','','','','편집포폴1','편집포폴2','','',''] },
    { time:'20:00~22:00', remark:'월~목',
      courses:['','AI프롬프트1','AI프롬프트2','','UIUX','피그마1','피그마2','','','포폴디렉터','',''] },
  ],
  [
    '• 3~5월: 시각편집 심화 (포토웍스→어드밴스디자인→디일러) @ 16:00 월~목',
    '• 4~5월: AI프롬프트1·2 병행 @ 20:00 (짝수·홀수월 연속, 배정특이사항 기준)',
    '• 7~9월: UIUX→피그마1→피그마2 @ 20:00 로테이션 (SBS 7월 UIUX 20:00 개설)',
    '• 10~11월: 편집포폴1·2 @ 18:00 상시 개설 (선수과목 완료 후)',
    '• 12월: 포폴디렉터 @ 20:00 짝수달 개설 (편집포폴 완료 후)',
    '• AI크리에이터 시각편집: 3~5월, 9~11월 금요반 14:00~18:00 병행 (SBS 실제 개설 월)',
    '• 국민취업지원제도 1유형 12개월 이내 완료 (2026.03~2027.02)',
  ]
);

// ═══════════════════════════════════════════════
// 불필요 시트 제거 및 저장
// ═══════════════════════════════════════════════
for(var s=wb.Sheets.Count;s>=1;s--){
  var sh=wb.Sheets.Item(s);
  if(/^Sheet\d+$/.test(sh.Name)){
    try{ sh.Delete(); }catch(e){}
  }
}

var savePath='C:\\Users\\admin\\Desktop\\AI작업물\\시간표_AI_Test.xlsx';
wb.SaveAs(savePath, 51);
console.log('저장 완료:', savePath);
xl.Quit();
