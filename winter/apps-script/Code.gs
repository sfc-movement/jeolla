/**
 * 2027 전라권역 SFC 겨울중고생대회 — 온라인 사무입회 접수
 *
 * 홍보 페이지의 '온라인 입회원서'에서 보낸 교회 단위 원서를 이 시트에 쌓습니다.
 *   통계  : 교회별 남·여·학년 인원과 전체 합계 (자동)
 *   명단  : 한 사람당 한 줄 (모든 교회)
 *   단체  : 접수 한 건당 한 줄 (입금 확인용)
 *   교회별 탭 : 그 교회 인원 통계 + 명단 (자동, 보기 전용)
 *
 * 처음 한 번 / 코드를 바꾼 뒤에는:
 *   1) 함수 'setup' 을 골라 ▶ 실행
 *   2) 배포 → 배포 관리 → 연필(수정) → 버전 '새 버전' → 배포  (주소는 그대로)
 */

// 접수될 때마다 알림 메일을 받으려면 주소를 넣으세요. 비워 두면 보내지 않습니다.
var NOTIFY_EMAIL = 'dmsdud3454@gmail.com'; // 고은영 간사

// 선입회 기간(한국 시간)에만 접수를 받습니다. 비워 두면 제한 없음.
var OPEN_AT = '2026-12-21T00:00:00+09:00';
var CLOSE_AT = '2027-01-03T23:59:59+09:00';

var MAX_PEOPLE = 150;
var SHEET_PEOPLE = '명단';
var SHEET_GROUPS = '단체';
var SHEET_STATS = '통계';
var FEE = 50000;

var HEAD_PEOPLE = ['접수시각', '접수번호', '단체명', '대표자', '대표 연락처',
  '이름', '성별', '학년(원서)', '구분', '연락처', '교회명', '교사 숙소', '확인 필요', '노회'];
var HEAD_GROUPS = ['접수시각', '접수번호', '단체명', '대표자', '대표 연락처',
  '남', '여', '계', '선입금 합계(원)', '입금 확인', '메모', '노회'];

// 입회할 때 고르는 노회 (페이지의 선택지와 같아야 해요)
var PRESBYTERIES = ['전라노회', '전남동부노회', '전북노회', '타교단'];

// 페이지의 '구분' → 원서 학년 규칙 (중1~3 = 1~3, 고1~3 = 4~6, 예비대학생 = 7)
var GRADE = {
  '중1': '1', '중2': '2', '중3': '3',
  '고1': '4', '고2': '5', '고3': '6',
  '예비대학생': '7', '교사': '교사', '교역자': '교역자'
};

var CREAM = '#f3e6cf';

/* ───────── 설정 ───────── */

function setup() {
  var ss = SpreadsheetApp.getActive();
  prepSheet_(ss, SHEET_PEOPLE, HEAD_PEOPLE);
  prepSheet_(ss, SHEET_GROUPS, HEAD_GROUPS);
  statsTab_(true);
  var first = ss.getSheetByName('시트1') || ss.getSheetByName('Sheet1');
  if (first && first.getLastRow() === 0 && ss.getSheets().length > 3) ss.deleteSheet(first);
  makeChurchTabs();
}

function prepSheet_(ss, name, head) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.appendRow(head);
  } else if (sh.getLastColumn() < head.length) {
    sh.getRange(1, 1, 1, head.length).setValues([head]); // 이전 버전 시트에 새 칸 머리글 추가
  }
  sh.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground(CREAM);
  sh.setFrozenRows(1);
  return sh;
}

/* ───────── 접수 ───────── */

function doGet() {
  return json_({ ok: true, open: isOpen_() });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    if (OPEN_AT && new Date() < new Date(OPEN_AT)) return json_({ ok: false, error: 'not_open' });
    if (!isOpen_()) return json_({ ok: false, error: 'closed' });

    var d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.website) return json_({ ok: true, id: '-', count: 0 }); // 자동 등록 방지용 빈칸

    var g = d.group || {};
    var group = clean_(g.name, 60), rep = clean_(g.rep, 30), repTel = tel_(g.tel);
    var pres = PRESBYTERIES.indexOf(g.pres) > -1 ? g.pres : '';
    if (!group || !rep || !pres || repTel.replace(/-/g, '').length < 9) return json_({ ok: false, error: 'group' });
    if (d.agree !== true) return json_({ ok: false, error: 'agree' });

    var list = Array.isArray(d.people) ? d.people : [];
    if (!list.length) return json_({ ok: false, error: 'empty' });
    if (list.length > MAX_PEOPLE) return json_({ ok: false, error: 'too_many' });

    var people = [], male = 0, female = 0;
    for (var i = 0; i < list.length; i++) {
      var p = list[i] || {};
      var name = clean_(p.name, 30);
      var sex = p.sex === '남' || p.sex === '여' ? p.sex : '';
      var kind = GRADE.hasOwnProperty(p.grade) ? p.grade : '';
      if (!name || !sex || !kind) return json_({ ok: false, error: 'row', row: i + 1 });
      if (sex === '남') male++; else female++;
      people.push({ name: name, sex: sex, kind: kind, tel: tel_(p.tel),
        sep: (kind === '교사' || kind === '교역자') && p.sep === true });
    }

    lock.waitLock(20000);
    var ss = SpreadsheetApp.getActive();
    var sheet = prepSheet_(ss, SHEET_PEOPLE, HEAD_PEOPLE);

    // 띄어쓰기만 다른 교회명은 먼저 접수된 이름으로 통일, 같은 교회·같은 이름은 중복 의심
    var existing = sheet.getLastRow() > 1
      ? sheet.getRange(2, 3, sheet.getLastRow() - 1, 4).getValues() // 단체명 … 이름
      : [];
    var canon = {}, seen = {};
    existing.forEach(function (r) {
      var c = String(r[0]); if (!c) return;
      var k = norm_(c);
      if (!canon[k]) canon[k] = c;
      seen[k + '|' + norm_(r[3])] = true;
    });
    if (canon[norm_(group)]) group = canon[norm_(group)];

    var id = nextId_(), now = new Date(), dups = [], here = {};
    var rows = people.map(function (p) {
      var key = norm_(group) + '|' + norm_(p.name);
      var dup = seen[key] || here[key];
      here[key] = true;
      if (dup) dups.push(p.name);
      return [now, id, group, rep, repTel, p.name, p.sex, GRADE[p.kind], p.kind,
        p.tel, group, p.sep ? 0 : '', dup ? '중복 의심' : '', pres];
    });

    var start = sheet.getLastRow() + 1;
    sheet.getRange(start, 1, rows.length, HEAD_PEOPLE.length).setValues(rows);
    rows.forEach(function (r, k) {
      if (r[12] === '중복 의심') sheet.getRange(start + k, 1, 1, HEAD_PEOPLE.length).setBackground('#fbe3dc');
    });

    var groups = prepSheet_(ss, SHEET_GROUPS, HEAD_GROUPS);
    groups.appendRow([now, id, group, rep, repTel, male, female, rows.length, rows.length * FEE, '',
      dups.length ? '중복 의심 ' + dups.length + '명' : '', pres]);

    try { statsTab_(false); churchTab_(group); } catch (err) { /* 보기 탭이 실패해도 접수는 유지 */ }
    SpreadsheetApp.flush();

    if (NOTIFY_EMAIL) {
      try {
        MailApp.sendEmail(NOTIFY_EMAIL, '[겨울중고생대회] 온라인 입회 ' + group + ' ' + rows.length + '명',
          '접수번호 ' + id + '\n교회 ' + group + ' (' + pres + ') / 대표 ' + rep + ' (' + repTel + ')\n남 ' + male +
          ' · 여 ' + female + ' · 계 ' + rows.length + '명' +
          (dups.length ? '\n중복 의심: ' + dups.join(', ') + ' (명단 탭에서 확인해 주세요)' : '') +
          '\n\n명단: ' + people.map(function (p) { return p.name; }).join(', ') +
          '\n\n시트 열기: ' + ss.getUrl());
      } catch (err) { /* 메일이 실패해도 접수는 유지 */ }
    }

    return json_({ ok: true, id: id, count: rows.length, male: male, female: female,
      group: group, pres: pres, dups: dups });
  } catch (err) {
    return json_({ ok: false, error: 'server' });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

// 알림 메일이 잘 가는지 확인할 때 한 번 실행하세요. (메일 보내기 권한도 이때 허용돼요)
function testNotify() {
  if (!NOTIFY_EMAIL) throw new Error('NOTIFY_EMAIL 이 비어 있어요');
  MailApp.sendEmail(NOTIFY_EMAIL, '[겨울중고생대회] 온라인 입회 알림 시험',
    '온라인 입회가 들어오면 이 주소로 알림이 갑니다.\n\n시트 열기: ' + SpreadsheetApp.getActive().getUrl());
}

/* ───────── 통계 탭 (전체) ───────── */
// 모두 수식이라 '명단' 탭이 바뀌면 바로 다시 계산돼요. (메일로 받은 원서를 명단 탭에 직접 붙여 넣어도 반영)

// 참가 교회 수: COUNTUNIQUE는 FILTER의 '일치 없음' 오류까지 1로 세므로 ROWS(UNIQUE())를 씀 (2026-12-24 수정)
var STATS_MARK = '■ 전체 요약';

function statsTab_(rebuild) {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(SHEET_STATS);
  if (sh && !rebuild && sh.getRange(1, 1).getValue() === STATS_MARK) return sh;
  if (!sh) sh = ss.insertSheet(SHEET_STATS, 0);
  sh.clear();
  ss.setActiveSheet(sh); ss.moveActiveSheet(1);

  var P = "'" + SHEET_PEOPLE + "'!";
  var C = P + 'C2:C', F = P + 'F2:F', G = P + 'G2:G', I = P + 'I2:I', M = P + 'M2:M', N = P + 'N2:N';
  var head = function (r, vals) {
    sh.getRange(r, 1, 1, vals.length).setValues([vals]).setFontWeight('bold').setBackground(CREAM);
  };
  var title = function (r, t) { sh.getRange(r, 1).setValue(t).setFontWeight('bold').setFontSize(12).setFontColor('#4a1c0f'); };

  // ① 전체 요약: 성별 / 구분 / 교회·금액을 서로 다른 열에 나눠서 (각 묶음의 합계가 같은 총인원이 되도록)
  title(1, STATS_MARK);
  var box = function (col, hd, labels, formulas) {
    sh.getRange(2, col, 1, 2).setValues([hd]).setFontWeight('bold').setBackground(CREAM);
    sh.getRange(3, col, labels.length, 1).setValues(labels.map(function (x) { return [x]; }));
    sh.getRange(3, col + 1, formulas.length, 1).setFormulas(formulas.map(function (x) { return [x]; }));
  };
  box(1, ['성별', '인원'], ['남', '여', '합계'], [
    '=COUNTIF(' + G + ',"남")', '=COUNTIF(' + G + ',"여")', '=B3+B4']);
  sh.getRange(5, 1, 1, 2).setFontWeight('bold').setBackground('#fbf5ea');
  box(4, ['구분', '인원'], ['중등부', '고등부', '예비대학생', '교사·교역자', '합계'], [
    '=COUNTIF(' + I + ',"중*")', '=COUNTIF(' + I + ',"고*")', '=COUNTIF(' + I + ',"예비대학생")',
    '=COUNTIF(' + I + ',"교*")', '=SUM(E3:E6)']);
  sh.getRange(7, 4, 1, 2).setFontWeight('bold').setBackground('#fbf5ea');
  box(7, ['교회·금액', ''], ['참가 교회', '선입금 합계(원)', '중복 의심'], [
    '=IFERROR(ROWS(UNIQUE(FILTER(' + C + ',' + F + '<>""))),0)', '=B5*' + FEE, '=COUNTIF(' + M + ',"중복 의심")']);
  sh.getRange(4, 8).setNumberFormat('#,##0');
  sh.getRange(9, 1).setFormula('=IF(B5=E7,"","※ 성별 합계와 구분 합계가 달라요. 명단 탭의 성별·구분 칸을 확인해 주세요.")').setFontColor('#a82424');

  // ② 학년별
  var gTop = 11;
  title(gTop, '■ 학년별');
  head(gTop + 1, ['구분', '남', '여', '계']);
  var kinds = ['중1', '중2', '중3', '고1', '고2', '고3', '예비대학생', '교사', '교역자'];
  var k0 = gTop + 2;
  sh.getRange(k0, 1, kinds.length, 1).setValues(kinds.map(function (k) { return [k]; }));
  sh.getRange(k0, 2, kinds.length, 3).setFormulas(kinds.map(function (k, i) {
    var r = k0 + i;
    return ['=COUNTIFS(' + I + ',$A' + r + ',' + G + ',"남")', '=COUNTIFS(' + I + ',$A' + r + ',' + G + ',"여")', '=B' + r + '+C' + r];
  }));
  var gEnd = k0 + kinds.length;
  sh.getRange(gEnd, 1, 1, 4).setValues([['합계', '', '', '']]).setFontWeight('bold').setBackground('#fbf5ea');
  sh.getRange(gEnd, 2, 1, 3).setFormulas([['=SUM(B' + k0 + ':B' + (gEnd - 1) + ')', '=SUM(C' + k0 + ':C' + (gEnd - 1) + ')', '=SUM(D' + k0 + ':D' + (gEnd - 1) + ')']]);

  // ③ 노회별
  var pTop = gEnd + 2;                                 // 18행
  title(pTop, '■ 노회별');
  head(pTop + 1, ['노회', '참가 교회', '입회자', '남', '여', '교사·교역자', '중등부', '고등부', '예비대학생']);
  var plist = PRESBYTERIES.concat(['노회 미기재']);
  var rows = plist.map(function (pname, i) {
    var r = pTop + 2 + i;
    var cond = pname === '노회 미기재' ? N + ',""' : N + ',$A' + r;
    var flt = pname === '노회 미기재' ? '(' + N + '="")*(' + F + '<>"")' : N + '=$A' + r;
    return [
      '=IFERROR(ROWS(UNIQUE(FILTER(' + C + ',' + flt + '))),0)',
      '=COUNTIFS(' + cond + ',' + F + ',"?*")',
      '=COUNTIFS(' + cond + ',' + G + ',"남")',
      '=COUNTIFS(' + cond + ',' + G + ',"여")',
      '=COUNTIFS(' + cond + ',' + I + ',"교*")',
      '=COUNTIFS(' + cond + ',' + I + ',"중*")',
      '=COUNTIFS(' + cond + ',' + I + ',"고*")',
      '=COUNTIFS(' + cond + ',' + I + ',"예비대학생")'
    ];
  });
  sh.getRange(pTop + 2, 1, plist.length, 1).setValues(plist.map(function (x) { return [x]; }));
  sh.getRange(pTop + 2, 2, plist.length, 8).setFormulas(rows);
  var pSum = pTop + 2 + plist.length;
  sh.getRange(pSum, 1).setValue('합계');
  var sums = [];
  for (var c = 2; c <= 9; c++) {
    var L = String.fromCharCode(64 + c);
    sums.push('=SUM(' + L + (pTop + 2) + ':' + L + (pSum - 1) + ')');
  }
  sh.getRange(pSum, 2, 1, 8).setFormulas([sums]);
  sh.getRange(pSum, 1, 1, 9).setFontWeight('bold').setBackground('#fbf5ea');

  // ④ 교회별 (접수되면 자동으로 늘어남)
  var cTop = pSum + 2;
  title(cTop, '■ 교회별');
  head(cTop + 1, ['교회', '노회', '남', '여', '계', '중등부', '고등부', '예비대학생', '교사·교역자', '선입금 합계(원)', '중복 의심']);
  var r0 = cTop + 2, A = 'A' + r0 + ':A';
  sh.getRange(r0, 1).setFormula('=IFERROR(SORT(UNIQUE(FILTER(' + C + ',' + F + '<>""))),"")');
  var col = function (expr) { return '=ARRAYFORMULA(IF(' + A + '="",,' + expr + '))'; };
  sh.getRange(r0, 2, 1, 10).setFormulas([[
    col('IFERROR(VLOOKUP(' + A + ',{' + C + ',' + N + '},2,FALSE),"")'),
    col('COUNTIFS(' + C + ',' + A + ',' + G + ',"남")'),
    col('COUNTIFS(' + C + ',' + A + ',' + G + ',"여")'),
    col('COUNTIF(' + C + ',' + A + ')'),
    col('COUNTIFS(' + C + ',' + A + ',' + I + ',"중*")'),
    col('COUNTIFS(' + C + ',' + A + ',' + I + ',"고*")'),
    col('COUNTIFS(' + C + ',' + A + ',' + I + ',"예비대학생")'),
    col('COUNTIFS(' + C + ',' + A + ',' + I + ',"교*")'),
    col('COUNTIF(' + C + ',' + A + ')*' + FEE),
    col('COUNTIFS(' + C + ',' + A + ',' + M + ',"중복 의심")')
  ]]);
  sh.getRange(r0, 10, 500, 1).setNumberFormat('#,##0');
  sh.setColumnWidth(1, 170);
  sh.setColumnWidth(4, 110);
  sh.setColumnWidth(7, 120);
  return sh;
}

/* ───────── 교회별 탭 ───────── */
// 위: 그 교회 남·여·학년 인원 / 아래: 명단 ('명단' 탭에서 실시간으로 끌어옴, 보기 전용)

function churchTab_(group) {
  var ss = SpreadsheetApp.getActive();
  var plain = group.replace(/^'/, '');
  var tab = plain.replace(/[\[\]\*\?\/\\:]/g, ' ').trim().slice(0, 90) || '이름없음';
  if ([SHEET_PEOPLE, SHEET_GROUPS, SHEET_STATS].indexOf(tab) > -1) tab += ' (교회)';
  var title = '■ ' + plain;
  var sh = ss.getSheetByName(tab);
  if (sh && sh.getRange(1, 1).getValue() === title && sh.getRange(1, 9).getValue() === 'v2') return; // 이미 새 양식
  if (!sh) sh = ss.insertSheet(tab); else sh.clear();          // 없거나 옛 양식이면 새로 그림

  var P = "'" + SHEET_PEOPLE + "'!";
  var key = '$B$1';
  sh.getRange(1, 1).setValue(title).setFontWeight('bold').setFontSize(13);
  sh.getRange(1, 2).setValue(group).setFontColor('#ffffff'); // 찾기 기준(흰 글씨, 지우지 마세요)
  sh.getRange(1, 3).setFormula('=IFERROR("노회: "&VLOOKUP($B$1,{' + P + 'C2:C,' + P + 'N2:N},2,FALSE),"")').setFontColor('#7d5c4c');
  sh.getRange(1, 9).setValue('v2').setFontColor('#ffffff');

  var label = ['남', '여', '계', '중학생', '고등학생', '예비대학생', '교사·교역자', '선입금 합계(원)'];
  sh.getRange(2, 1, 1, label.length).setValues([label]).setFontWeight('bold').setBackground(CREAM);
  sh.getRange(3, 1, 1, label.length).setFormulas([[
    '=COUNTIFS(' + P + 'C2:C,' + key + ',' + P + 'G2:G,"남")',
    '=COUNTIFS(' + P + 'C2:C,' + key + ',' + P + 'G2:G,"여")',
    '=COUNTIF(' + P + 'C2:C,' + key + ')',
    '=COUNTIFS(' + P + 'C2:C,' + key + ',' + P + 'I2:I,"중*")',
    '=COUNTIFS(' + P + 'C2:C,' + key + ',' + P + 'I2:I,"고*")',
    '=COUNTIFS(' + P + 'C2:C,' + key + ',' + P + 'I2:I,"예비대학생")',
    '=COUNTIFS(' + P + 'C2:C,' + key + ',' + P + 'I2:I,"교*")',
    '=C3*' + FEE
  ]]).setFontWeight('bold').setFontSize(12);
  sh.getRange(3, 8).setNumberFormat('#,##0');

  var head = ['접수번호', '이름', '성별', '구분', '학년(원서)', '연락처', '교사 숙소', '확인 필요'];
  sh.getRange(5, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground(CREAM);
  sh.getRange(6, 1).setFormula('=IFERROR(FILTER({' + P + 'B2:B,' + P + 'F2:F,' + P + 'G2:G,' + P + 'I2:I,' +
    P + 'H2:H,' + P + 'J2:J,' + P + 'L2:L,' + P + 'M2:M},' + P + 'C2:C=' + key + '),"아직 접수된 사람이 없어요")');
  sh.setFrozenRows(5);
}

// 이미 접수된 교회들의 탭을 만들거나 새 양식으로 바꿀 때 실행하세요. (setup 이 함께 실행해요)
function makeChurchTabs() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEET_PEOPLE);
  if (!sh || sh.getLastRow() < 2) return;
  var done = {};
  sh.getRange(2, 3, sh.getLastRow() - 1, 1).getValues().forEach(function (r) {
    var g = String(r[0]);
    if (g && !done[g]) { done[g] = 1; churchTab_(g); }
  });
}

/* ───────── 도움 함수 ───────── */

function nextId_() {
  var props = PropertiesService.getScriptProperties();
  var n = Number(props.getProperty('seq') || 0) + 1;
  props.setProperty('seq', String(n));
  return 'W27-' + ('000' + n).slice(-3);
}

function isOpen_() {
  if (OPEN_AT && new Date() < new Date(OPEN_AT)) return false;
  return !CLOSE_AT || new Date() <= new Date(CLOSE_AT);
}

function norm_(v) {
  return String(v == null ? '' : v).replace(/^'/, '').replace(/\s+/g, '');
}

function clean_(v, max) {
  v = String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').replace(/\s+/g, ' ').trim();
  if (/^[=+\-@]/.test(v)) v = "'" + v; // 시트 수식으로 읽히지 않게
  return v.slice(0, max);
}

function tel_(v) {
  var n = String(v == null ? '' : v).replace(/[^0-9]/g, '').slice(0, 11);
  if (n.length === 11) return n.slice(0, 3) + '-' + n.slice(3, 7) + '-' + n.slice(7);
  if (n.length === 10) return n.slice(0, 3) + '-' + n.slice(3, 6) + '-' + n.slice(6);
  return n;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
