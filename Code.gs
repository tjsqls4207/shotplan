/**
 * 촬영 부감도 제출함 — Google Apps Script 수집기
 * 학생: 부감도 프로그램(GitHub Pages)의 [📤 제출하기] → 이 스크립트 → 구글 시트 + 드라이브
 * 선생님: 관리자 페이지(admin.html)에서 비밀번호로 확인
 *
 * 처음 한 번: 위쪽 함수 목록에서 setup 을 골라 ▶ 실행하세요.
 * 관리자 비밀번호: 프로젝트 설정(⚙) → 스크립트 속성 → ADMIN_PASSWORD
 */

const SHEET_ASSIGN = '과제';
const SHEET_SUB = '부감도 제출';
const SHEET_ROSTER = '명단';
const ROOT_NAME = '부감도 제출함';
const TZ = 'Asia/Seoul';
const MAX_BYTES = 20 * 1024 * 1024;   // 한 번 제출 최대 약 20MB
const MAX_SCENES = 30;

const SUB_HEAD = ['제출시각', '과제', '학번', '이름', '반', '작품명', '씬 수', '컷 수', '버전', '지각', '상태', '작품 폴더', 'JSON ID', '이미지 ID', '썸네일 ID'];
const C = { time: 0, asg: 1, sid: 2, name: 3, cls: 4, title: 5, scenes: 6, cuts: 7, ver: 8, late: 9, status: 10, folder: 11, json: 12, imgs: 13, thumb: 14 };

/* ---------- 처음 설정 ---------- */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const props = PropertiesService.getScriptProperties();
  props.setProperty('SHEET_ID', ss.getId());

  let a = ss.getSheetByName(SHEET_ASSIGN);
  if (!a) {
    a = ss.insertSheet(SHEET_ASSIGN);
    a.getRange(1, 1, 1, 3).setValues([['과제명', '마감일시', '열림']]).setFontWeight('bold');
    a.getRange(2, 1, 1, 3).setValues([['1차 부감도 과제', '', true]]);
    a.getRange('C2:C50').insertCheckboxes();
    a.getRange('B2:B50').setNumberFormat('yyyy-mm-dd hh:mm');
    a.setColumnWidth(1, 220); a.setColumnWidth(2, 160);
    a.setFrozenRows(1);
  }
  let s = ss.getSheetByName(SHEET_SUB);
  if (!s) {
    s = ss.insertSheet(SHEET_SUB);
    s.getRange(1, 1, 1, SUB_HEAD.length).setValues([SUB_HEAD]).setFontWeight('bold');
    s.setFrozenRows(1);
    s.hideColumns(C.json + 1, 3);   // 파일 ID 칸은 숨김
  }
  let r = ss.getSheetByName(SHEET_ROSTER);
  if (!r) {
    r = ss.insertSheet(SHEET_ROSTER);
    r.getRange(1, 1, 1, 2).setValues([['학번', '이름']]).setFontWeight('bold');
    r.getRange('A:A').setNumberFormat('@');
    r.setFrozenRows(1);
  }
  const first = ss.getSheets()[0];
  if (first.getName() === '시트1' && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);

  rootFolder_();
  const pw = props.getProperty('ADMIN_PASSWORD');
  Logger.log('✅ 설정 완료! ' + (pw ? '관리자 비밀번호도 설정되어 있어요.' : '⚠ 이제 스크립트 속성에 ADMIN_PASSWORD 를 추가하세요.'));
}

/* ---------- 요청 받기 ---------- */
function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || '';
  try {
    if (action === 'assignments') return out_({ ok: true, assignments: assignments_() });
    return out_({ ok: true, message: '촬영 부감도 제출함이 작동 중이에요.' });
  } catch (err) {
    return out_({ ok: false, error: '서버 오류: ' + err.message });
  }
}

function doPost(e) {
  let body;
  try {
    const raw = e.postData.contents;
    if (raw.length > MAX_BYTES * 1.4) return out_({ ok: false, error: '파일이 너무 커요. 씬 수를 줄여서 다시 제출해 주세요.' });
    body = JSON.parse(raw);
  } catch (err) {
    return out_({ ok: false, error: '보낸 내용을 읽지 못했어요.' });
  }
  try {
    switch (body.action) {
      case 'assignments': return out_({ ok: true, assignments: assignments_() });
      case 'submit': return out_(submit_(body));
      case 'list': checkPw_(body.pw); return out_(list_());
      case 'thumbs': checkPw_(body.pw); return out_(thumbs_(body.ids));
      case 'detail': checkPw_(body.pw); return out_(detail_(body.row));
      case 'saveAsg': checkPw_(body.pw); return out_(saveAsg_(body));
      case 'delAsg': checkPw_(body.pw); return out_(delAsg_(body));
      case 'renameAsg': checkPw_(body.pw); return out_(renameAsg_(body));
      default: return out_({ ok: false, error: '알 수 없는 요청이에요.' });
    }
  } catch (err) {
    return out_({ ok: false, error: err.userMsg || ('서버 오류: ' + err.message) });
  }
}

/* ---------- 학생 제출 ---------- */
function submit_(b) {
  const sid = String(b.sid || '').trim();
  const name = String(b.name || '').trim();
  if (!/^\d{5}$/.test(sid)) return { ok: false, error: '학번은 숫자 5자리로 적어 주세요. (예: 20315)' };
  if (!name || name.length > 20) return { ok: false, error: '이름을 확인해 주세요.' };

  const asg = assignments_(true).filter(x => x.name === b.assignment)[0];
  if (!asg) return { ok: false, error: '선택한 과제를 찾을 수 없어요. 새로고침 후 다시 골라 주세요.' };
  if (!asg.open) return { ok: false, error: '이 과제는 제출이 닫혔어요. 선생님께 여쭤보세요.' };

  const pj = b.project;
  if (!pj || !Array.isArray(pj.scenes) || !pj.scenes.length) return { ok: false, error: '작품 내용이 비어 있어요.' };
  const images = Array.isArray(b.images) ? b.images.slice(0, MAX_SCENES) : [];
  const cuts = pj.scenes.reduce((n, sc) => n + ((sc.order || []).length), 0);
  const title = String((pj.info && pj.info.title) || '').slice(0, 60);
  const cls = sid[0] + '학년 ' + Number(sid.slice(1, 3)) + '반';
  const now = new Date();
  const late = asg.deadline ? now.getTime() > asg.deadline : false;

  // ① 잠깐 잠그고: 폴더 준비 + 버전 번호 정하기 + 줄 예약
  const sheet = ss_().getSheetByName(SHEET_SUB);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { ok: false, error: '지금 제출하는 친구가 많아요. 잠시 뒤 다시 눌러 주세요.' };
  let row, version, folder;
  try {
    const asgFolder = childFolder_(rootFolder_(), safe_(asg.name));
    folder = childFolder_(asgFolder, sid + '_' + safe_(name));
    const data = sheet.getLastRow() > 1 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, SUB_HEAD.length).getValues() : [];
    version = data.filter(r => r[C.asg] === asg.name && String(r[C.sid]) === sid).length + 1;
    const line = [now, asg.name, sid, name, cls, title, pj.scenes.length, cuts, version, late ? '지각' : '', '저장 중', folder.getUrl(), '', '', ''];
    sheet.appendRow(line);
    row = sheet.getLastRow();
    sheet.getRange(row, C.sid + 1).setNumberFormat('@').setValue(sid);
  } finally {
    lock.releaseLock();
  }

  // ② 잠금 없이: 파일 저장 (여러 명이 동시에 해도 괜찮음)
  try {
    const tag = 'v' + version + '_';
    const json = folder.createFile(tag + '작품.json', JSON.stringify(pj), MimeType.PLAIN_TEXT);
    const imgIds = images.map((im, i) => {
      const blob = dataUrlBlob_(im.data, tag + '씬' + safe_(im.scene || String(i + 1)) + '.png');
      return blob ? { scene: String(im.scene || i + 1), id: folder.createFile(blob).getId() } : null;
    }).filter(Boolean);
    const tb = dataUrlBlob_(b.thumb, tag + '미리보기.jpg');
    const thumbId = tb ? folder.createFile(tb).getId() : '';
    sheet.getRange(row, C.status + 1, 1, 5).setValues([['완료', folder.getUrl(), json.getId(), JSON.stringify(imgIds), thumbId]]);
  } catch (err) {
    sheet.getRange(row, C.status + 1).setValue('실패');
    return { ok: false, error: '파일을 저장하지 못했어요. 다시 제출해 주세요.' };
  }
  return { ok: true, version: version, late: late, time: Utilities.formatDate(now, TZ, 'M월 d일 HH:mm') };
}

/* ---------- 선생님 확인 ---------- */
function list_() {
  const ss = ss_();
  const s = ss.getSheetByName(SHEET_SUB);
  const rows = s.getLastRow() > 1 ? s.getRange(2, 1, s.getLastRow() - 1, SUB_HEAD.length).getValues() : [];
  const subs = [];
  rows.forEach((r, i) => {
    if (r[C.status] !== '완료') return;
    subs.push({
      row: i + 2, time: r[C.time] instanceof Date ? r[C.time].getTime() : 0, assignment: r[C.asg],
      sid: String(r[C.sid]).padStart(5, '0'), name: r[C.name], cls: r[C.cls], title: r[C.title],
      scenes: r[C.scenes], cuts: r[C.cuts], version: r[C.ver], late: r[C.late] === '지각', folder: r[C.folder], thumb: r[C.thumb]
    });
  });
  const rs = ss.getSheetByName(SHEET_ROSTER);
  const roster = rs && rs.getLastRow() > 1 ? rs.getRange(2, 1, rs.getLastRow() - 1, 2).getValues()
    .filter(r => String(r[0]).trim()).map(r => ({ sid: String(r[0]).trim().padStart(5, '0'), name: String(r[1]).trim() })) : [];
  return { ok: true, submissions: subs, roster: roster, assignments: assignments_(true), sheetUrl: ss.getUrl() };
}

function thumbs_(ids) {
  const res = {};
  (ids || []).slice(0, 15).forEach(id => {
    try { res[id] = blobUrl_(DriveApp.getFileById(id).getBlob()); } catch (e) { res[id] = ''; }
  });
  return { ok: true, thumbs: res };
}

function detail_(row) {
  row = Number(row);
  const s = ss_().getSheetByName(SHEET_SUB);
  if (!(row >= 2 && row <= s.getLastRow())) return { ok: false, error: '제출물을 찾을 수 없어요.' };
  const r = s.getRange(row, 1, 1, SUB_HEAD.length).getValues()[0];
  const project = JSON.parse(DriveApp.getFileById(r[C.json]).getBlob().getDataAsString('UTF-8'));
  const images = JSON.parse(r[C.imgs] || '[]').map(im => {
    try { return { scene: im.scene, data: blobUrl_(DriveApp.getFileById(im.id).getBlob()) }; } catch (e) { return { scene: im.scene, data: '' }; }
  });
  return { ok: true, project: project, images: images };
}

/* ---------- 과제 만들기·바꾸기·지우기 (관리자 페이지) ---------- */
function saveAsg_(b) {
  const name = String(b.name || '').trim();
  if (!name || name.length > 40) return { ok: false, error: '과제명은 1~40자로 적어 주세요.' };
  if (/[\\/:*?"<>|]/.test(name)) return { ok: false, error: '과제명에는 \\ / : * ? " < > | 기호를 쓸 수 없어요.' };
  let deadline = '';
  if (b.deadline) {
    try { deadline = Utilities.parseDate(String(b.deadline), TZ, "yyyy-MM-dd'T'HH:mm"); }
    catch (e) { return { ok: false, error: '마감일시를 확인해 주세요.' }; }
  }
  const sh = ss_().getSheetByName(SHEET_ASSIGN);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, error: '잠시 뒤 다시 시도해 주세요.' };
  try {
    const n = Math.max(sh.getLastRow() - 1, 0);
    const names = n ? sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0]).trim()) : [];
    const idx = names.indexOf(name);
    if (b.isNew && idx >= 0) return { ok: false, error: '같은 이름의 과제가 이미 있어요.' };
    if (!b.isNew && idx < 0) return { ok: false, error: '과제를 찾을 수 없어요. 새로고침해 주세요.' };
    let row;
    if (idx >= 0) row = idx + 2;
    else { const empty = names.indexOf(''); row = empty >= 0 ? empty + 2 : sh.getLastRow() + 1; }
    sh.getRange(row, 1, 1, 2).setValues([[name, deadline]]);
    sh.getRange(row, 2).setNumberFormat('yyyy-mm-dd hh:mm');
    const cell = sh.getRange(row, 3);
    cell.insertCheckboxes();
    cell.setValue(b.open !== false);
  } finally {
    lock.releaseLock();
  }
  return { ok: true, assignments: assignments_(true) };
}

function renameAsg_(b) {
  const from = String(b.name || '').trim(), to = String(b.newName || '').trim();
  if (!to || to.length > 40) return { ok: false, error: '과제명은 1~40자로 적어 주세요.' };
  if (/[\\/:*?"<>|]/.test(to)) return { ok: false, error: '과제명에는 \\ / : * ? " < > | 기호를 쓸 수 없어요.' };
  if (from === to) return { ok: true, assignments: assignments_(true) };
  const sh = ss_().getSheetByName(SHEET_ASSIGN), s = ss_().getSheetByName(SHEET_SUB);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, error: '잠시 뒤 다시 시도해 주세요.' };
  try {
    const n = Math.max(sh.getLastRow() - 1, 0);
    const names = n ? sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0]).trim()) : [];
    const idx = names.indexOf(from);
    if (idx < 0) return { ok: false, error: '과제를 찾을 수 없어요. 새로고침해 주세요.' };
    if (names.indexOf(to) >= 0) return { ok: false, error: '같은 이름의 과제가 이미 있어요.' };
    sh.getRange(idx + 2, 1).setValue(to);
    if (s.getLastRow() > 1) {   // 제출물 기록도 새 이름으로
      const col = s.getRange(2, C.asg + 1, s.getLastRow() - 1, 1);
      col.setValues(col.getValues().map(r => [r[0] === from ? to : r[0]]));
    }
    const it = rootFolder_().getFoldersByName(safe_(from));   // 드라이브 폴더 이름도
    if (it.hasNext()) it.next().setName(safe_(to));
  } finally {
    lock.releaseLock();
  }
  return { ok: true, assignments: assignments_(true) };
}

function delAsg_(b) {
  const name = String(b.name || '').trim();
  const s = ss_().getSheetByName(SHEET_SUB);
  const used = s.getLastRow() > 1 && s.getRange(2, C.asg + 1, s.getLastRow() - 1, 1).getValues().some(r => r[0] === name);
  if (used) return { ok: false, error: '제출물이 있는 과제는 지울 수 없어요. 대신 "제출 받기"를 끄세요.' };
  const sh = ss_().getSheetByName(SHEET_ASSIGN);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, error: '잠시 뒤 다시 시도해 주세요.' };
  try {
    const n = Math.max(sh.getLastRow() - 1, 0);
    const idx = n ? sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0]).trim()).indexOf(name) : -1;
    if (idx < 0) return { ok: false, error: '과제를 찾을 수 없어요.' };
    sh.deleteRow(idx + 2);
  } finally {
    lock.releaseLock();
  }
  return { ok: true, assignments: assignments_(true) };
}

/* ---------- 도우미 함수 ---------- */
function assignments_(withClosed) {
  const sh = ss_().getSheetByName(SHEET_ASSIGN);
  if (!sh || sh.getLastRow() < 2) return [];
  const now = Date.now();
  return sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues()
    .filter(r => String(r[0]).trim())
    .map(r => {
      const d = r[1] instanceof Date ? r[1].getTime() : null;
      return {
        name: String(r[0]).trim(), deadline: d, open: r[2] === true || String(r[2]).toUpperCase() === 'TRUE',
        deadlineText: d ? Utilities.formatDate(r[1], TZ, 'M월 d일 HH:mm') : '', past: d ? now > d : false
      };
    })
    .filter(x => withClosed || x.open);
}
function checkPw_(pw) {
  const real = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!real) throw userErr_('관리자 비밀번호가 아직 설정되지 않았어요. (스크립트 속성 ADMIN_PASSWORD)');
  if (String(pw || '') !== real) { Utilities.sleep(800); throw userErr_('비밀번호가 맞지 않아요.'); }
}
function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}
function rootFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('ROOT_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder(ROOT_NAME);
  props.setProperty('ROOT_ID', f.getId());
  return f;
}
function childFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}
function dataUrlBlob_(dataUrl, fileName) {
  const m = /^data:(image\/(png|jpeg));base64,(.+)$/.exec(String(dataUrl || ''));
  if (!m) return null;
  return Utilities.newBlob(Utilities.base64Decode(m[3]), m[1], fileName);
}
function blobUrl_(blob) { return 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes()); }
function safe_(s) { return String(s).replace(/[\\/:*?"<>|]/g, '_').slice(0, 40); }
function userErr_(msg) { const e = new Error(msg); e.userMsg = msg; return e; }
function out_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
