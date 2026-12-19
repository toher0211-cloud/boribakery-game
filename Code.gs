const LOG = '게임 기록', REPORT = '방문자 요약';
const labels = {visit:'방문',score:'게임 완료',ad_click:'광고 클릭',
  share_attempt:'공유 시도',share_native:'기기 공유 성공',share_copy:'링크 복사',share_manual:'복사창 표시'};

function setup() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  const tabs = [
    [LOG,['수신 시각 (한국)','방문자 ID','행동','점수','선택한 빵','광고 주소 설정','공유 ID','방문 ID','게임 ID','중복 확인 키']],
    [REPORT,['방문자 ID','방문 수','게임 수','최고점','광고 클릭','공유 시도','기기 공유 성공','링크 복사','공유 유입 브라우저 수']]
  ];
  for (const [name, headers] of tabs) {
    const sheet = book.getSheetByName(name) || book.insertSheet(name);
    if (sheet.getLastRow()) {
      if (sheet.getRange(1,1,1,headers.length).getValues()[0].join('|') !== headers.join('|'))
        throw Error(name + ' 탭 이름이 이미 사용 중입니다.');
      continue;
    }
    sheet.getRange(1,1,1,headers.length).setValues([headers])
      .setBackground('#694025').setFontColor('#ffffff').setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.setColumnWidths(1,headers.length,145);
    sheet.setColumnWidth(1,185);
    if (name === REPORT) {
      sheet.setColumnWidth(9,200);
      sheet.getRange('A2').setFormula("=BORI_SUMMARY('게임 기록'!A2:J)");
    } else {
      sheet.setColumnWidth(2,185);
      sheet.getRange('A:J').setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
    }
  }
  PropertiesService.getScriptProperties().setProperty('BOOK_ID',book.getId());
}

function eventRow_(data) {
  const uuid = x => typeof x === 'string' && /^[a-f0-9]{8}-[a-f0-9]{4}-4[a-f0-9]{3}-[89ab][a-f0-9]{3}-[a-f0-9]{12}$/.test(x);
  const {visitor,visit,kind,score,product,round,share,linked} = data;
  if (!uuid(visitor) || !uuid(visit) || typeof kind !== 'string' ||
      !Object.prototype.hasOwnProperty.call(labels,kind)) return null;
  const isShare = kind.startsWith('share_');
  if (kind !== 'visit' && !uuid(round)) return null;
  if ((isShare || share != null) && !uuid(share)) return null;
  if (kind === 'score' && (!Number.isInteger(score) || score < 0 || score > 500 || score%10 ||
      !['보리 소금빵','보리 바삭 크림빵','보리 무화과 깜빠뉴'].includes(product))) return null;
  if (kind === 'ad_click' && typeof linked !== 'boolean') return null;
  const key = kind + ':' + (isShare ? share : kind === 'visit' ? visit : round);
  return [Utilities.formatDate(new Date(),'Asia/Seoul','yyyy-MM-dd HH:mm:ss'),visitor,labels[kind],
    kind==='score'?score:'',kind==='score'?product:'',kind==='ad_click'?(linked?'있음':'없음'):'',
    share || '',visit,kind==='visit'?'':round,key];
}

function doPost(e) {
  const reply = text => ContentService.createTextOutput(text);
  if (!e || !e.postData || e.postData.contents.length > 1500) return reply('invalid');
  let row;
  try { row = eventRow_(JSON.parse(e.postData.contents)); } catch (_) { return reply('invalid'); }
  if (!row) return reply('invalid');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const book = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('BOOK_ID'));
    const sheet = book.getSheetByName(LOG);
    if (!sheet.getRange('J:J').createTextFinder(row[9]).matchEntireCell(true).findNext()) {
      sheet.appendRow(row);
      SpreadsheetApp.flush();
    }
    return reply('ok');
  } finally { lock.releaseLock(); }
}

// 공유자와 방문 기록은 도착 순서에 상관없이 공유 ID로 연결한다.
function BORI_SUMMARY(rows) {
  const visitors = new Map(), owners = new Map(), recipients = new Map();
  for (const [,id,action,score,,,sid] of rows) {
    if (!id) continue;
    if (!visitors.has(id)) visitors.set(id,[id,0,0,'',0,0,0,0,0]);
    const v = visitors.get(id);
    if (action === labels.visit) v[1]++;
    if (action === labels.score) { v[2]++; v[3] = Math.max(v[3],score); }
    if (action === labels.ad_click) v[4]++;
    if (action === labels.share_attempt) { v[5]++; owners.set(sid,id); }
    if (action === labels.share_native) v[6]++;
    if (action === labels.share_copy) v[7]++;
  }
  for (const [,id,action,,,,sid] of rows) {
    const owner = owners.get(sid);
    if (action !== labels.visit || !owner || owner === id) continue;
    if (!recipients.has(owner)) recipients.set(owner,new Set());
    recipients.get(owner).add(id);
    visitors.get(owner)[8] = recipients.get(owner).size;
  }
  return visitors.size ? Array.from(visitors.values()) : '';
}
