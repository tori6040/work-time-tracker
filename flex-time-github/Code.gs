/** 개인 전용: 배포 시 액세스 권한을 반드시 '나만'으로 설정하세요. */
const SPREADSHEET_ID = '여기에_스프레드시트_ID_입력';
const SHEET_NAME = 'WorkRecords';
const HEADERS = ['RecordID','UserID','Date','Start','End','ElapsedMinutes','BreakMinutes','WorkMinutes','Status','InputMethod','Memo','CreatedAt','UpdatedAt','AbsenceStart','AbsenceEnd','AbsenceMinutes'];
const OWNER = 'personal-owner';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index').setTitle('FLEX TIME TRACKER').addMetaTag('viewport','width=device-width, initial-scale=1');
}
function sheet_() {
  if (!SPREADSHEET_ID || SPREADSHEET_ID.indexOf('여기에_') === 0) throw new Error('Code.gs에 스프레드시트 ID를 입력해 주세요.');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) { sh = ss.insertSheet(SHEET_NAME); sh.appendRow(HEADERS); sh.setFrozenRows(1); sh.getRange('A:P').setNumberFormat('@'); }
  const oldHeaders = HEADERS.slice(0, 13);
  const old = sh.getRange(1,1,1,13).getDisplayValues()[0];
  const extra = sh.getRange(1,14,1,3).getDisplayValues()[0];
  if (old.join('|') === oldHeaders.join('|') && extra.every(x => !x)) { sh.getRange(1,14,1,3).setValues([HEADERS.slice(13)]); sh.getRange('N:P').setNumberFormat('@'); }
  const h = sh.getRange(1,1,1,HEADERS.length).getDisplayValues()[0];
  if (h.join('|') !== HEADERS.join('|')) throw new Error('WorkRecords 시트의 열 구성이 올바르지 않습니다.');
  return sh;
}
function validDate_(s) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
  const d = new Date(s+'T00:00:00Z'); return !isNaN(d.getTime()) && d.toISOString().slice(0,10) === s;
}
function minute_(s) { if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(s)) throw new Error('시간은 HH:mm 형식으로 입력해 주세요.'); return Number(s.slice(0,2))*60+Number(s.slice(3)); }
function calculate_(start,end,absenceStart,absenceEnd) {
  const s=minute_(start), e=minute_(end); if (e<=s) throw new Error('퇴근시간은 출근시간보다 늦어야 합니다.');
  const a=Math.max(s,420), b=Math.min(e,1260);
  const overlap=(x,y)=>Math.max(0,Math.min(b,y)-Math.max(a,x));
  const br=overlap(720,780)+overlap(1140,1200);
  let absent=0;
  if (absenceStart) { const x=minute_(absenceStart), y=absenceEnd?minute_(absenceEnd):e; if (y<x) throw new Error('복귀시간은 외출시간보다 늦어야 합니다.'); const l=Math.max(a,x), r=Math.min(b,y); const overlapAbs=(p,q)=>Math.max(0,Math.min(r,q)-Math.max(l,p)); absent=Math.max(0,r-l)-overlapAbs(720,780)-overlapAbs(1140,1200); }
  return {elapsed:e-s, breaks:br, absence:absent, work:Math.max(0,b-a)-br-absent};
}
function getRecords() {
  const sh=sheet_(), n=sh.getLastRow(); if(n<2) return [];
  return sh.getRange(2,1,n-1,HEADERS.length).getDisplayValues().filter(r=>r[1]===OWNER).map(rowObject_);
}
function rowObject_(r) { return {id:r[0],date:r[2],start:r[3],end:r[4],elapsed:Number(r[5])||0,breaks:Number(r[6])||0,work:Number(r[7])||0,status:r[8],method:r[9],memo:r[10],created:r[11],updated:r[12],absenceStart:r[13]||'',absenceEnd:r[14]||'',absence:Number(r[15])||0}; }
function saveRecord(input) {
  if (!input || !validDate_(input.date || '')) throw new Error('올바른 날짜를 입력해 주세요.');
  const day=new Date(input.date+'T00:00:00Z').getUTCDay(); if(day===0||day===6) throw new Error('월요일부터 금요일까지만 기록할 수 있습니다.');
  const start=String(input.start||''), end=String(input.end||''); minute_(start);
  const absenceStart=String(input.absenceStart||''), absenceEnd=String(input.absenceEnd||'');
  if(absenceEnd && !absenceStart) throw new Error('외출시간을 먼저 입력해 주세요.');
  if(absenceStart) { const a=minute_(absenceStart); if(a<minute_(start)) throw new Error('외출시간은 출근시간 이후여야 합니다.'); if(absenceEnd && minute_(absenceEnd)<=a) throw new Error('복귀시간은 외출시간보다 늦어야 합니다.'); if(end && (!absenceEnd || minute_(absenceEnd)>minute_(end))) throw new Error('퇴근 기록에는 퇴근 이전의 복귀시간이 필요합니다.'); }
  const calc=end?calculate_(start,end,absenceStart,absenceEnd):{elapsed:0,breaks:0,work:0,absence:0};
  const memo=String(input.memo||'').trim(); if(memo.length>500) throw new Error('메모는 500자 이내로 입력해 주세요.');
  const method=['manual','automatic','mixed'].includes(input.method)?input.method:'manual';
  const lock=LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh=sheet_(), n=sh.getLastRow(), rows=n>1?sh.getRange(2,1,n-1,HEADERS.length).getDisplayValues():[];
    const existing=rows.findIndex(r=>r[1]===OWNER && r[2]===input.date);
    if(existing>=0 && (!input.id || rows[existing][0]!==input.id)) throw new Error('이미 이 날짜의 기록이 있습니다. 해당 기록을 불러와 수정해 주세요.');
    if(input.id && (existing<0 || rows[existing][0]!==input.id)) throw new Error('기록이 변경되었거나 존재하지 않습니다. 새로고침 후 다시 시도해 주세요.');
    const now=new Date().toISOString(), id=existing>=0?rows[existing][0]:Utilities.getUuid(), created=existing>=0?rows[existing][11]:now;
    // setValues가 메모의 =, +, -, @ 접두사를 수식으로 해석하지 않도록 이스케이프한다.
    const safeMemo=/^[=+\-@]/.test(memo)?"'"+memo:memo;
    const row=[id,OWNER,input.date,start,end,calc.elapsed,calc.breaks,calc.work,end?'completed':'in_progress',method,safeMemo,created,now,absenceStart,absenceEnd,calc.absence];
    sh.getRange(existing>=0?existing+2:n+1,1,1,HEADERS.length).setValues([row]); SpreadsheetApp.flush();
    return rowObject_(sh.getRange(existing>=0?existing+2:n+1,1,1,HEADERS.length).getDisplayValues()[0]);
  } finally { lock.releaseLock(); }
}
function runCalculationTests() {
  const cases=[['08:00','17:00',480],['09:00','18:00',480],['07:00','16:00',480],['10:00','20:00',480],['13:00','19:00',360],['14:00','21:00',360],['11:30','13:30',60],['18:30','20:30',60],['06:30','08:00',60],['20:00','22:00',60]];
  cases.forEach(c=>{const actual=calculate_(c[0],c[1]).work;if(actual!==c[2]) throw new Error(c.join(' ')+' actual: '+actual)});
  try { calculate_('18:00','09:00'); throw new Error('Invalid input accepted'); } catch(e) { if(e.message==='Invalid input accepted') throw e; }
  const absenceCases=[['08:00','17:00','14:00','15:00',420,60],['08:00','17:00','11:30','13:30',420,60],['08:00','17:00','12:00','13:00',480,0],['06:00','08:00','06:15','07:30',30,30]];
  absenceCases.forEach(c=>{const r=calculate_(c[0],c[1],c[2],c[3]);if(r.work!==c[4]||r.absence!==c[5])throw new Error('외출 계산 오류: '+c.join(','));});
  Logger.log('모든 계산 테스트 통과: '+cases.length+'개 및 잘못된 입력'); return '모든 계산 테스트 통과';
}
