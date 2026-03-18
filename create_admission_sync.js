// 2,3년제 대학 입시 전형 정리 Excel 파일 생성 (동기 버전)
const winax = require('winax');

const OUTPUT_PATH = 'C:\\Users\\admin\\Desktop\\AI작업물\\입시_AI.xlsx';

const data = [
  // 계명문화대
  { univ: '계명문화대', dept: '디자인융합학부', type: '수시1·2차', apply: '-', exam: '-', result: '-', note: 'PDF 직접 확인 필요 (입학원서 양식만 있음)' },
  { univ: '계명문화대', dept: '패션디자인·쇼핑몰과', type: '수시1·2차', apply: '-', exam: '-', result: '-', note: 'PDF 직접 확인 필요' },
  { univ: '계명문화대', dept: '건축인테리어학부 건축인테리어전공', type: '수시1·2차', apply: '-', exam: '-', result: '-', note: 'PDF 직접 확인 필요' },
  { univ: '계명문화대', dept: '웹툰·애니메이션학부', type: '수시1·2차', apply: '-', exam: '-', result: '-', note: 'PDF 직접 확인 필요' },
  // 계원예대 수시1차
  { univ: '계원예대', dept: '공간연출과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.31', note: '' },
  { univ: '계원예대', dept: '사진예술과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.31', note: '' },
  { univ: '계원예대', dept: '순수미술과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.31', note: '' },
  { univ: '계원예대', dept: '융합예술과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.31', note: '' },
  { univ: '계원예대', dept: '광고·브랜드디자인과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.31', note: '' },
  { univ: '계원예대', dept: '시각디자인과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.31', note: '' },
  { univ: '계원예대', dept: '게임미디어과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.31', note: '' },
  { univ: '계원예대', dept: '디지털미디어디자인과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.31', note: '' },
  { univ: '계원예대', dept: '영상디자인과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.31', note: '' },
  { univ: '계원예대', dept: '애니메이션과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.31', note: '' },
  { univ: '계원예대', dept: '리빙가구디자인과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.31', note: '' },
  { univ: '계원예대', dept: '스마트프로덕트디자인과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.31', note: '' },
  { univ: '계원예대', dept: '플라워디자인과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.31', note: '' },
  { univ: '계원예대', dept: '건축디자인과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.31', note: '' },
  { univ: '계원예대', dept: '실내건축디자인과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.31', note: '' },
  { univ: '계원예대', dept: '전시콘텐츠디자인과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.31', note: '' },
  { univ: '계원예대', dept: '미래디자인학부', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.31', note: '스페이스아트앤테크/메타스페이스/VR콘텐츠디자인' },
  // 계원예대 수시2차
  { univ: '계원예대', dept: '(전체 디자인 학과)', type: '수시2차', apply: '2025.11.07~11.21', exam: '2025.11.26~12.07 (면접)', result: '2025.12.12', note: '' },
  // 계원예대 정시
  { univ: '계원예대', dept: '(전체 디자인 학과)', type: '정시', apply: '2025.12.29~2026.01.14', exam: '2026.01.19~01.25 (실기/면접)', result: '2026.02.02', note: '' },
  // 동서울대
  { univ: '동서울대', dept: '-', type: '-', apply: '-', exam: '-', result: '-', note: 'PDF 직접 확인 필요 (이미지 기반 PDF, 텍스트 추출 불가)' },
  // 동아방송대
  { univ: '동아방송대', dept: '-', type: '-', apply: '-', exam: '-', result: '-', note: 'PDF 직접 확인 필요 (이미지 기반 PDF, 텍스트 추출 불가)' },
  // 명지전문대 수시1차
  { univ: '명지전문대', dept: '산업디자인학과', type: '수시1차', apply: '2025.09.08~09.30', exam: '2025.10.19 (실기)', result: '2025.11.05', note: '3년제' },
  { univ: '명지전문대', dept: '패션·리빙디자인과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.11.05', note: '2년제' },
  { univ: '명지전문대', dept: '커뮤니케이션디자인과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.11.05', note: '2년제' },
  { univ: '명지전문대', dept: 'AI미디어디자인학과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.11.05', note: '3년제, 2026년 신설' },
  // 명지전문대 수시2차
  { univ: '명지전문대', dept: '(위 학과 동일)', type: '수시2차', apply: '2025.11.07~11.21', exam: '-', result: '2025.12.12', note: '' },
  // 배화여대 수시1차
  { univ: '배화여대', dept: '패션산업학과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.30', note: '디자인학부 소속' },
  { univ: '배화여대', dept: '한복문화콘텐츠학과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.30', note: '디자인학부 소속' },
  { univ: '배화여대', dept: '디지털콘텐츠디자인과 (영상미디어전공)', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.30', note: '디자인학부 소속' },
  { univ: '배화여대', dept: '디지털콘텐츠디자인과 (시각미디어전공)', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.30', note: '디자인학부 소속' },
  // 배화여대 수시2차
  { univ: '배화여대', dept: '(위 학과 동일)', type: '수시2차', apply: '2025.11.07~11.21', exam: '-', result: '2025.12.11', note: '' },
  // 배화여대 정시
  { univ: '배화여대', dept: '(위 학과 동일)', type: '정시', apply: '2025.12.29~2026.01.14', exam: '-', result: '2026.01.30', note: '' },
  // 백석예대 수시1차
  { univ: '백석예대', dept: '디자인학부 시각디자인전공', type: '수시1차', apply: '2025.09.08~09.30', exam: '2025.10.21~10.24 (면접/실기)', result: '2025.11.06', note: '' },
  { univ: '백석예대', dept: '디자인학부 공간디자인전공', type: '수시1차', apply: '2025.09.08~09.30', exam: '2025.10.21~10.24 (면접/실기)', result: '2025.11.06', note: '' },
  { univ: '백석예대', dept: '디자인학부 디지털콘텐츠디자인전공', type: '수시1차', apply: '2025.09.08~09.30', exam: '2025.10.21~10.24 (면접/실기)', result: '2025.11.06', note: '' },
  { univ: '백석예대', dept: '디자인학부 일러스트레이션전공', type: '수시1차', apply: '2025.09.08~09.30', exam: '2025.10.21~10.24 (면접/실기)', result: '2025.11.06', note: '2026년 신설' },
  { univ: '백석예대', dept: '영상학부 만화애니메이션전공', type: '수시1차', apply: '2025.09.08~09.30', exam: '2025.10.21~10.24 (면접/실기)', result: '2025.11.06', note: '' },
  { univ: '백석예대', dept: '영상학부 게임그래픽디자인전공', type: '수시1차', apply: '2025.09.08~09.30', exam: '2025.10.21~10.24 (면접/실기)', result: '2025.11.06', note: '' },
  { univ: '백석예대', dept: '영상학부 영상미디어전공', type: '수시1차', apply: '2025.09.08~09.30', exam: '2025.10.21~10.24 (면접/실기)', result: '2025.11.06', note: '' },
  // 백석예대 수시2차
  { univ: '백석예대', dept: '(위 학과 동일)', type: '수시2차', apply: '2025.11.07~11.21', exam: '2025.12.02~12.05 (면접/실기)', result: '2025.12.12', note: '' },
  // 백석예대 정시
  { univ: '백석예대', dept: '(위 학과 동일)', type: '정시', apply: '2025.12.29~2026.01.14', exam: '2026.01.21~01.24 (면접/실기)', result: '2026.02.02', note: '' },
  // 부산과기대 수시1차
  { univ: '부산과기대', dept: '컴퓨터·디지털미디어과', type: '수시1차', apply: '2025.09.08~09.30', exam: '2025.10.24~10.25 (면접)', result: '2025.11.05', note: '' },
  { univ: '부산과기대', dept: '생활도예과', type: '수시1차', apply: '2025.09.08~09.30', exam: '2025.10.24~10.25 (면접)', result: '2025.11.05', note: '' },
  // 부산과기대 수시2차
  { univ: '부산과기대', dept: '(위 학과 동일)', type: '수시2차', apply: '2025.11.07~11.21', exam: '-', result: '2025.12.15', note: '수시2차 면접 없음' },
  // 부산과기대 정시
  { univ: '부산과기대', dept: '(위 학과 동일)', type: '정시', apply: '2025.12.29~2026.01.14', exam: '-', result: '2026.02.03', note: '정시 면접 없음' },
  // 서울예대 수시
  { univ: '서울예대', dept: '디자인학부 시각디자인전공', type: '수시', apply: '2025.09.08~09.30', exam: '2025.10.18~11.02 (실기)', result: '2025.11.07', note: '' },
  { univ: '서울예대', dept: '디자인학부 사진전공', type: '수시', apply: '2025.09.08~09.30', exam: '2025.10.18~11.02 (실기)', result: '2025.11.07', note: '' },
  { univ: '서울예대', dept: '디자인학부 공간디자인전공', type: '수시', apply: '2025.09.08~09.30', exam: '2025.10.18~11.02 (실기)', result: '2025.11.07', note: '' },
  { univ: '서울예대', dept: '영상학부 디지털아트전공', type: '수시', apply: '2025.09.08~09.30', exam: '2025.10.18~11.02 (실기)', result: '2025.11.07', note: '' },
  // 예원예대
  { univ: '예원예대', dept: '-', type: '-', apply: '-', exam: '-', result: '-', note: 'PDF 직접 확인 필요 (이미지 기반 PDF, 텍스트 추출 불가)' },
  // 인하공전 수시1차
  { univ: '인하공전', dept: '산업디자인학과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.31', note: '2년제, 면접 없음' },
  { univ: '인하공전', dept: '패션디자인학과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.31', note: '2년제, 면접 없음' },
  { univ: '인하공전', dept: '실내건축학과', type: '수시1차', apply: '2025.09.08~09.30', exam: '-', result: '2025.10.31', note: '3년제, 면접 없음' },
  // 인하공전 수시2차
  { univ: '인하공전', dept: '(위 학과 동일)', type: '수시2차', apply: '2025.11.07~11.21', exam: '-', result: '2025.12.12', note: '' },
  // 인하공전 정시
  { univ: '인하공전', dept: '(위 학과 동일)', type: '정시', apply: '2025.12.29~2026.01.14', exam: '-', result: '2026.02.02', note: '' },
  // 청강문화대
  { univ: '청강문화대', dept: '-', type: '-', apply: '-', exam: '-', result: '-', note: 'PDF 직접 확인 필요 (이미지 기반 PDF, 텍스트 추출 불가)' },
  // 한국영상대 수시1차
  { univ: '한국영상대', dept: '영상디자인학과', type: '수시1차', apply: '2025.09.08~09.30', exam: '2025.10.16~10.19 (실기/면접)', result: '2025.10.27', note: '3년제' },
  { univ: '한국영상대', dept: '만화웹툰전공', type: '수시1차', apply: '2025.09.08~09.30', exam: '2025.10.16~10.19 (실기/면접)', result: '2025.10.27', note: '' },
  { univ: '한국영상대', dept: '웹툰PD전공', type: '수시1차', apply: '2025.09.08~09.30', exam: '2025.10.16~10.19 (실기/면접)', result: '2025.10.27', note: '2026년 신설' },
  { univ: '한국영상대', dept: '웹툰일러스트전공', type: '수시1차', apply: '2025.09.08~09.30', exam: '2025.10.16~10.19 (실기/면접)', result: '2025.10.27', note: '2026년 신설' },
  { univ: '한국영상대', dept: '애니메이션전공', type: '수시1차', apply: '2025.09.08~09.30', exam: '2025.10.16~10.19 (실기/면접)', result: '2025.10.27', note: '' },
  // 한국영상대 수시2차
  { univ: '한국영상대', dept: '(위 학과 동일)', type: '수시2차', apply: '2025.11.07~11.21', exam: '2025.11.28~11.29 (실기/면접)', result: '2025.12.05', note: '' },
  // 한국영상대 정시
  { univ: '한국영상대', dept: '(위 학과 동일)', type: '정시', apply: '2025.12.29~2026.01.14', exam: '2026.01.16 (면접)', result: '2026.01.23', note: '' },
  // 한예종 (4년제 예술사 과정)
  { univ: '한예종', dept: '미술원 조형예술과', type: '11월입시(일반전형)', apply: '2025.09.29~10.02', exam: '1차: 2025.11.22~11.23 / 2차: 2025.12.10~12.17', result: '2025.12.19', note: '4년제 예술사 과정' },
  { univ: '한예종', dept: '미술원 디자인과', type: '11월입시(일반전형)', apply: '2025.09.29~10.02', exam: '1차: 2025.11.22~11.23 / 2차: 2025.12.10~12.17', result: '2025.12.19', note: '4년제 예술사 과정' },
  { univ: '한예종', dept: '미술원 건축과', type: '11월입시(일반전형)', apply: '2025.09.29~10.02', exam: '1차: 2025.11.22~11.23 / 2차: 2025.12.10~12.17', result: '2025.12.19', note: '4년제 예술사 과정 (5년제 학과)' },
  { univ: '한예종', dept: '영상원 영화과', type: '11월입시(일반전형)', apply: '2025.09.29~10.02', exam: '1차: 2025.11.22~11.23 / 2차: 2025.12.10~12.17', result: '2025.12.19', note: '4년제 예술사 과정' },
  { univ: '한예종', dept: '영상원 애니메이션과', type: '11월입시(일반전형)', apply: '2025.09.29~10.02', exam: '1차: 2025.11.22~11.23 / 2차: 2025.12.10~12.17', result: '2025.12.19', note: '4년제 / 특별전형: 원서 2025.06.23~06.26, 시험 2025.08.13~08.21' },
  { univ: '한예종', dept: '영상원 멀티미디어영상과', type: '11월입시(일반전형)', apply: '2025.09.29~10.02', exam: '1차: 2025.11.22~11.23 / 2차: 2025.12.10~12.17', result: '2025.12.19', note: '4년제 예술사 과정' },
  { univ: '한예종', dept: '연극원 무대미술과', type: '10월입시(일반전형)', apply: '2025.08.18~08.21', exam: '1차: 2025.09.18~09.25 / 2차: 2025.10.21~10.29', result: '2025.11.04', note: '4년제 예술사 과정' },
];

try {
  console.log('Excel 시작...');
  const excel = new winax.Object('Excel.Application', { activate: true });
  excel.Visible = true;
  excel.DisplayAlerts = false;

  const wb = excel.Workbooks.Add();
  const ws = wb.Worksheets.Item(1);
  ws.Name = '입시전형정리';

  const headers = ['대학교명', '학과명', '전형유형', '원서접수 기간', '시험일', '합격발표일', '비고'];
  for (let i = 0; i < headers.length; i++) {
    const cell = ws.Cells(1, i + 1);
    cell.Value = headers[i];
    cell.Font.Bold = true;
    cell.Interior.Color = 0xD8E4BC; // 연두색
    cell.Font.Size = 11;
    cell.HorizontalAlignment = -4108; // xlCenter
  }

  ws.Rows.Item(1).RowHeight = 22;
  console.log('헤더 완료');

  const univBgMap = {};
  const colors = [0xFFFFFF, 0xDCE6F1]; // 흰색, 연파랑
  let colorToggle = 0;
  let lastUniv = '';

  for (let i = 0; i < data.length; i++) {
    const row = i + 2;
    const d = data[i];

    if (d.univ !== lastUniv) {
      colorToggle = 1 - colorToggle;
      lastUniv = d.univ;
    }
    const bgColor = colors[colorToggle];

    ws.Cells(row, 1).Value = d.univ;
    ws.Cells(row, 2).Value = d.dept;
    ws.Cells(row, 3).Value = d.type;
    ws.Cells(row, 4).Value = d.apply;
    ws.Cells(row, 5).Value = d.exam;
    ws.Cells(row, 6).Value = d.result;
    ws.Cells(row, 7).Value = d.note;

    for (let col = 1; col <= 7; col++) {
      ws.Cells(row, col).Interior.Color = bgColor;
    }

    ws.Rows.Item(row).RowHeight = 18;
  }

  console.log('데이터 입력 완료');

  // 열 너비
  ws.Columns.Item('A').ColumnWidth = 14;
  ws.Columns.Item('B').ColumnWidth = 36;
  ws.Columns.Item('C').ColumnWidth = 18;
  ws.Columns.Item('D').ColumnWidth = 24;
  ws.Columns.Item('E').ColumnWidth = 40;
  ws.Columns.Item('F').ColumnWidth = 18;
  ws.Columns.Item('G').ColumnWidth = 45;

  // 테두리
  const totalRows = data.length + 1;
  const dataRange = ws.Range(ws.Cells(1, 1), ws.Cells(totalRows, 7));
  const borders = dataRange.Borders;
  for (let b = 7; b <= 12; b++) {
    borders.Item(b).LineStyle = 1;
    borders.Item(b).Weight = 2;
  }

  // 폰트
  dataRange.Font.Name = '맑은 고딕';
  dataRange.Font.Size = 10;
  dataRange.VerticalAlignment = -4108; // xlCenter

  console.log('서식 완료, 저장 중...');
  wb.SaveAs(OUTPUT_PATH);
  console.log('저장 완료!', OUTPUT_PATH);

  // 닫지 않고 열어둠
} catch(e) {
  console.error('오류 발생:', e.message, e.stack);
  process.exit(1);
}
