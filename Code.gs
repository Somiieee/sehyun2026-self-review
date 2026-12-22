// 구글 시트의 [확장 프로그램] > [Apps Script]에 붙여넣으세요.
const DEADLINE = new Date('2026-12-24T23:59:59+09:00');
const HEADERS = ['제출시각','번호','이름','학교 프로그램','진로특강','의미 있었던 프로그램',
  '자율·자치 선택','자율·자치에서 한 일','개인활동','맡은 일','학급 기여','학급 프로그램','참여 내용'];

// 처음 한 번만 실행: 입장 코드를 정하고 반별 탭을 만듭니다.
function setup() {
  const CODE = '';  // 학생에게 알려줄 입장 코드를 넣고 실행한 뒤, 지워도 됩니다.
  if (!CODE) throw new Error('CODE에 입장 코드를 넣어 주세요.');
  PropertiesService.getScriptProperties().setProperty('CODE', CODE);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  for (let c = 1; c <= 6; c++) {
    const name = '2-' + c;
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) { sh.appendRow(HEADERS); sh.setFrozenRows(1); }
  }
  const status = ss.getSheetByName('제출현황') || ss.insertSheet('제출현황');
  status.clear();
  status.appendRow(['반', '제출 인원', '제출한 번호']);
  for (let c = 1; c <= 6; c++) {
    const r = "'2-" + c + "'!B2:B";
    status.appendRow(['2-' + c,
      '=IFERROR(COUNTA(UNIQUE(FILTER(' + r + ',' + r + '<>""))),0)',
      '=IFERROR(TEXTJOIN(", ",TRUE,SORT(UNIQUE(FILTER(' + r + ',' + r + '<>"")))),"")']);
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const d = JSON.parse(e.postData.contents);
    const now = new Date();
    if (now > DEADLINE) return reply(false, '제출 기간이 끝났어요. 담임 선생님께 말씀해 주세요.');
    const code = PropertiesService.getScriptProperties().getProperty('CODE');
    if (!code || d.code !== code) return reply(false, '입장 코드가 맞지 않아요.');
    const cls = Number(d.cls), num = Number(d.num);
    if (![1,2,3,4,5,6].includes(cls) || !Number.isInteger(num) || num < 1 || num > 40)
      return reply(false, '반과 번호를 확인해 주세요.');
    if (!text(d.name) || !text(d.give)) return reply(false, '이름과 학급 기여를 적어 주세요.');
    const row = [now, num, text(d.name), list(d.programs), text(d.lecture), text(d.best),
      list(d.autos, 3), text(d.autoText), list(d.roles), text(d.roleText), text(d.give),
      list(d.classes), text(d.classText)];
    lock.waitLock(30000);
    // 다시 제출하면 덮어쓰지 않고 새 줄로 쌓입니다.
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName('2-' + cls).appendRow(row);
    SpreadsheetApp.flush();
    return reply(true, '', Utilities.formatDate(now, 'Asia/Seoul', 'M월 d일 HH:mm'));
  } catch (err) {
    console.error(err);
    return reply(false, '저장하지 못했어요. 잠시 뒤 다시 눌러 주세요.');
  } finally {
    lock.releaseLock();
  }
}

// 수식으로 실행되지 않도록 앞에 작은따옴표를 붙입니다.
function text(v) {
  const s = String(v || '').trim().slice(0, 1000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
function list(v, max) {
  return text((Array.isArray(v) ? v : []).slice(0, max || 20).join(', '));
}
function reply(ok, message, time) {
  return ContentService.createTextOutput(JSON.stringify({ ok: ok, message: message, time: time }))
    .setMimeType(ContentService.MimeType.JSON);
}
