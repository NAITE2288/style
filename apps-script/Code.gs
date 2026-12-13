/**
 * 내 옷장 코디 — 구글 드라이브 저장 서버 (앱스 스크립트)
 *
 * 하는 일: 앱에서 보낸 옷 사진과 옷장 정보(폴더·태그·기록)를
 *          내 구글 드라이브 「옷장코디」 폴더에 저장하고, 다시 꺼내 줍니다.
 *          사진은 비공개로 저장돼 나만 볼 수 있어요.
 *
 * 처음 한 번:
 *   1) 위 메뉴에서 함수 setup 을 골라 ▶실행 → 권한 허용
 *   2) 실행 로그에 나온 「연결 키」를 복사
 *   3) 배포 → 새 배포 → 유형: 웹 앱 / 실행 계정: 나 / 액세스: 모든 사용자 → 배포
 *   4) 나온 웹 앱 주소(…/exec)와 연결 키를 앱의 「기록 → 구글 드라이브 연결」에 붙여 넣기
 */

const FOLDER_NAME = '옷장코디';
const DATA_FILE = 'closet-data.json';

function setup() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('KEY');
  if (!key) {
    key = Utilities.getUuid().replace(/-/g, '').slice(0, 20);
    props.setProperty('KEY', key);
  }
  const root = rootFolder_();
  imageFolder_();
  Logger.log('준비 끝! 드라이브 폴더: ' + root.getUrl());
  Logger.log('연결 키: ' + key);
}

function doGet() {
  return out_({ ok: true, app: 'closet', msg: '옷장 코디 서버가 켜져 있어요.' });
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    const key = PropertiesService.getScriptProperties().getProperty('KEY');
    if (!key || req.key !== key) return out_({ ok: false, error: 'key' });
    switch (req.op) {
      case 'ping':
        return out_({ ok: true, folder: rootFolder_().getUrl() });
      case 'putImage': {
        const name = safe_(req.id);
        const bytes = Utilities.base64Decode(req.data);
        const blob = Utilities.newBlob(bytes, req.mime || 'image/webp', name);
        const folder = imageFolder_();
        trashByName_(folder, name);
        const f = folder.createFile(blob);
        return out_({ ok: true, fileId: f.getId() });
      }
      case 'getImage': {
        const f = findByName_(imageFolder_(), safe_(req.id));
        if (!f) return out_({ ok: false, error: 'notfound' });
        const b = f.getBlob();
        return out_({ ok: true, mime: b.getContentType(), data: Utilities.base64Encode(b.getBytes()) });
      }
      case 'delImage': {
        const folder = imageFolder_();
        (req.ids || [req.id]).forEach(id => trashByName_(folder, safe_(id)));
        return out_({ ok: true });
      }
      case 'putData': {
        const folder = rootFolder_();
        const text = JSON.stringify(req.data || {});
        const f = findByName_(folder, DATA_FILE);
        if (f) f.setContent(text); else folder.createFile(DATA_FILE, text, 'application/json');
        return out_({ ok: true, at: new Date().toISOString() });
      }
      case 'getData': {
        const f = findByName_(rootFolder_(), DATA_FILE);
        if (!f) return out_({ ok: true, data: null });
        return out_({ ok: true, data: JSON.parse(f.getBlob().getDataAsString()) });
      }
      default:
        return out_({ ok: false, error: 'op' });
    }
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

function rootFolder_() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}
function imageFolder_() {
  const root = rootFolder_();
  const it = root.getFoldersByName('사진');
  return it.hasNext() ? it.next() : root.createFolder('사진');
}
function findByName_(folder, name) {
  const it = folder.getFilesByName(name);
  return it.hasNext() ? it.next() : null;
}
function trashByName_(folder, name) {
  const it = folder.getFilesByName(name);
  while (it.hasNext()) it.next().setTrashed(true);
}
function safe_(id) {
  return String(id || '').replace(/[^A-Za-z0-9_\-]/g, '').slice(0, 60) || 'x';
}
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
