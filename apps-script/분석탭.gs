/**
 * 우리집 가계부 - 분석 탭 만들기
 *
 * Apps Script 편집기에서 '분석탭_만들기'를 한 번 실행하면 아래 4개 탭이 생깁니다.
 *   월별 요약        : 월마다 수입 / 지출 / 저축·투자 / 실제 소비 / 남은 돈 / 저축률 / 이체 + 차트
 *   연도별 요약      : 위와 같은 항목을 연도별로
 *   카테고리별 지출  : 월 x 지출 카테고리 표
 *   카테고리별 수입  : 월 x 수입 카테고리 표
 *
 * 모두 '내역' 탭을 읽는 수식이라, 앱에서 입력하면 자동으로 다시 계산됩니다.
 * 카테고리를 앱에서 추가하면 카테고리별 표의 열도 자동으로 늘어납니다(최대 30개).
 * 다시 실행하면 이 4개 탭을 지우고 새로 만듭니다. (내역 / 통장 / 카테고리 탭은 건드리지 않습니다.)
 */

const ANA_FIRST_MONTH = '2022-12';
const ANA_LAST_YEAR = 2027;   // 이 해 12월까지 줄을 만들어 둡니다. 늘리려면 숫자만 바꾸고 다시 실행하세요.

function 분석탭_만들기() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const months = anaMonths_();
  const years = [];
  for (let y = Number(ANA_FIRST_MONTH.slice(0, 4)); y <= ANA_LAST_YEAR; y++) years.push(String(y));

  anaSummary_(ss, '월별 요약', '월', months, '&"*"', true);
  anaSummary_(ss, '연도별 요약', '연도', years, '&"-*"', false);
  anaByCat_(ss, '카테고리별 지출', '지출', months);
  anaByCat_(ss, '카테고리별 수입', '수입', months);
  ss.setActiveSheet(ss.getSheetByName('월별 요약'));
}

function anaMonths_() {
  const out = [];
  let y = Number(ANA_FIRST_MONTH.slice(0, 4)), m = Number(ANA_FIRST_MONTH.slice(5, 7));
  while (y <= ANA_LAST_YEAR) {
    out.push(y + '-' + (m < 10 ? '0' : '') + m);
    m++; if (m > 12) { m = 1; y++; }
  }
  return out;
}

function anaReset_(ss, name) {
  const old = ss.getSheetByName(name);
  if (old) ss.deleteSheet(old);
  return ss.insertSheet(name);
}

function anaHeader_(s, n) {
  s.getRange(1, 1, 1, n).setFontWeight('bold').setBackground('#dce7ff').setHorizontalAlignment('center');
  s.setFrozenRows(1);
}

function anaSummary_(ss, name, label, keys, wild, withChart) {
  const s = anaReset_(ss, name);
  const R = "'내역'!";
  s.getRange(1, 1, 1, 8).setValues([[label, '수입', '지출', '저축·투자', '실제 소비', '남은 돈 (수입-지출)', '저축률', '이체']]);
  const now = withChart ? 'TEXT(TODAY(),"yyyy-mm")' : 'TEXT(TODAY(),"yyyy")';
  const rows = keys.map((k, i) => {
    const r = i + 2, key = '$A' + r + wild, fut = '$A' + r + '>' + now;
    const sum = (type, extra) => 'SUMIFS(' + R + '$E:$E,' + R + '$B:$B,' + key + ',' + R + '$C:$C,"' + type + '"' + (extra || '') + ')';
    return [
      k,
      '=IF(' + fut + ',"",' + sum('수입') + ')',
      '=IF(' + fut + ',"",' + sum('지출') + ')',
      '=IF(' + fut + ',"",' + sum('지출', ',' + R + '$D:$D,"저축"') + '+' + sum('지출', ',' + R + '$D:$D,"투자"') + ')',
      '=IF(' + fut + ',"",C' + r + '-D' + r + ')',
      '=IF(' + fut + ',"",B' + r + '-C' + r + ')',
      '=IF(OR(' + fut + ',N(B' + r + ')=0),"",D' + r + '/B' + r + ')',
      '=IF(' + fut + ',"",' + sum('이체') + ')'
    ];
  });
  s.getRange(2, 1, rows.length, 1).setNumberFormat('@');
  s.getRange(2, 1, rows.length, 8).setValues(rows);
  s.getRange(2, 2, rows.length, 5).setNumberFormat('#,##0');
  s.getRange(2, 7, rows.length, 1).setNumberFormat('0.0%');
  s.getRange(2, 8, rows.length, 1).setNumberFormat('#,##0');
  anaHeader_(s, 8);
  s.setColumnWidth(1, 80);
  for (let c = 2; c <= 8; c++) s.setColumnWidth(c, 120);

  if (withChart) {
    const n = rows.length + 1;
    s.insertChart(s.newChart().asColumnChart()
      .addRange(s.getRange(1, 1, n, 1))
      .addRange(s.getRange(1, 2, n, 1))
      .addRange(s.getRange(1, 5, n, 1))
      .setOption('title', '월별 수입과 실제 소비')
      .setOption('colors', ['#e0703a', '#2357d9'])
      .setOption('legend', { position: 'top' })
      .setOption('width', 760).setOption('height', 360)
      .setPosition(2, 10, 0, 0)
      .build());
  }
}

function anaByCat_(ss, name, type, months) {
  const s = anaReset_(ss, name);
  const R = "'내역'!";
  const COLS = 30;
  s.getRange(1, 1).setValue('월');
  s.getRange(1, 2).setFormula("=IFERROR(TRANSPOSE(FILTER('카테고리'!$B$2:$B,'카테고리'!$A$2:$A=\"" + type + "\")),\"\")");
  const now = 'TEXT(TODAY(),"yyyy-mm")';
  const rows = months.map((m, i) => {
    const r = i + 2, row = [m];
    for (let c = 0; c < COLS; c++) {
      const col = colName_(c + 2);
      row.push('=IF(OR(' + col + '$1="",$A' + r + '>' + now + '),"",SUMIFS(' + R + '$E:$E,' + R + '$B:$B,$A' + r + '&"*",' + R + '$C:$C,"' + type + '",' + R + '$D:$D,' + col + '$1))');
    }
    return row;
  });
  s.getRange(2, 1, rows.length, 1).setNumberFormat('@');
  s.getRange(2, 1, rows.length, COLS + 1).setValues(rows);
  s.getRange(2, 2, rows.length, COLS).setNumberFormat('#,##0;-#,##0;"-"');
  anaHeader_(s, COLS + 1);
  s.setFrozenColumns(1);
  s.setColumnWidth(1, 80);
}

function colName_(n) {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}
