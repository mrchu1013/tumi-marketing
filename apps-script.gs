/**
 * 투미 마케팅 요청 수신기 (구글 Apps Script)
 * 구글 시트에 붙여서 웹앱으로 배포합니다. 설치 방법은 README.md 참고.
 *
 * - 블로그 요청은 '블로그' 시트, 쇼츠 요청은 '쇼츠' 시트에 한 줄씩 쌓입니다.
 * - 쇼츠 요청에는 투미숏츠메이커용 JSON이 함께 저장됩니다.
 *   (그 칸을 복사해서 투미숏츠메이커\매물\구역명.json 으로 저장하면 바로 제작 가능)
 * - 첨부한 사진·영상은 내 구글 드라이브의 '투미 마케팅 요청 첨부' 폴더 아래
 *   요청마다 폴더 하나씩(예: 20261117_1430 블로그 마천1구역 김철수) 저장되고,
 *   시트의 '첨부 폴더' 칸과 디스코드 알림에 그 폴더 링크가 들어갑니다.
 *   폴더는 공유되지 않은 내 드라이브 폴더라 나만 볼 수 있습니다.
 * - 새 요청이 오면 아래 DISCORD_WEBHOOK_URL 채널로 디스코드 알림이 갑니다. (메일은 보내지 않음)
 */

// 디스코드 채널 웹후크 주소 (채널 설정 → 연동 → 웹후크 → 새 웹후크 → 웹후크 URL 복사)
// 이 주소는 이 스크립트 안에만 있고, 공개 페이지(index.html)에는 들어가지 않습니다.
const DISCORD_WEBHOOK_URL = '';
// 첨부 파일을 모을 드라이브 폴더 이름 (없으면 자동으로 만듭니다)
const ROOT_FOLDER_NAME = '투미 마케팅 요청 첨부';

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const type = data.type === 'shorts' ? '쇼츠' : '블로그';
    const fields = data.fields || {};
    if (!fields['담당자'] || !fields['구역명']) throw new Error('필수 항목 누락');

    const row = { '접수시각': new Date(), '상태': '접수' };
    Object.keys(fields).forEach(function (k) { row[k] = String(fields[k]).slice(0, 5000); });
    if (data.scenes) {
      row['자막 줄'] = data.scenes.map(function (s, i) { return (i + 1) + '. ' + s['그림'] + ' ' + s['자막']; }).join('\n');
    }
    if (data.shortsJson) row['숏츠메이커 JSON'] = JSON.stringify(data.shortsJson, null, 2);

    let folderUrl = '';
    const files = (data.files || []).slice(0, 20);
    if (files.length) {
      const stamp = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd_HHmm');
      const name = [stamp, type, fields['구역명'], fields['담당자']].join(' ').replace(/[\\/:*?"<>|]/g, '');
      const folder = rootFolder_().createFolder(name);
      files.forEach(function (f, i) {
        const blob = Utilities.newBlob(Utilities.base64Decode(f.data), f.type || 'application/octet-stream',
          String(i + 1).padStart(2, '0') + '_' + String(f.name || 'file').replace(/[\\/:*?"<>|]/g, ''));
        folder.createFile(blob);
      });
      folderUrl = folder.getUrl();
      row['첨부 개수'] = files.length;
      row['첨부 폴더'] = folderUrl;
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try { appendRow_(type, row); } finally { lock.releaseLock(); }

    notifyDiscord_(type, fields, data.text, files.length, folderUrl);

    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

// 헤더 이름으로 칸을 맞춰 넣습니다. 폼에 새 항목이 생기면 열이 자동으로 추가됩니다.
function appendRow_(sheetName, row) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);
  let headers = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
  Object.keys(row).forEach(function (k) {
    if (headers.indexOf(k) === -1) {
      headers.push(k);
      sh.getRange(1, headers.length).setValue(k).setFontWeight('bold');
    }
  });
  if (sh.getFrozenRows() === 0) sh.setFrozenRows(1);
  sh.appendRow(headers.map(function (h) { return row[h] !== undefined ? row[h] : ''; }));
}

// 디스코드 알림. 요청 내용은 txt 파일로 첨부합니다(블로그 자동발행 도구에 그대로 올리는 원고).
// 실패해도 요청 저장은 그대로 성공 처리합니다(시트에는 이미 들어감).
function notifyDiscord_(type, fields, text, fileCount, folderUrl) {
  if (!DISCORD_WEBHOOK_URL) return;
  const stamp = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd_HHmm');
  const fileName = (type + '요청_' + fields['구역명'] + '_' + stamp).replace(/[\/:*?"<>|\s]+/g, '_') + '.txt';
  const content = '📩 **[투미 ' + type + ' 요청] ' + fields['구역명'] + ' / ' + fields['담당자'] + '**\n'
    + '📄 요청 내용: 첨부한 `' + fileName + '`' + (type === '블로그' ? ' (블로그 자동발행에 바로 올리면 됩니다)' : '') + '\n'
    + (folderUrl ? '📷 첨부 ' + fileCount + '개: ' + folderUrl + '\n' : '')
    + '📋 시트: ' + SpreadsheetApp.getActiveSpreadsheet().getUrl();
  // UTF-8 BOM을 붙여 메모장·블로그 도구 어디서 열어도 한글이 깨지지 않게 합니다.
  const txt = Utilities.newBlob('﻿' + requestTxt_(type, fields, text), 'text/plain; charset=utf-8', fileName);
  try {
    const res = UrlFetchApp.fetch(DISCORD_WEBHOOK_URL, {
      method: 'post', muteHttpExceptions: true,
      payload: {
        payload_json: JSON.stringify({ username: '투미 마케팅 요청', content: content, allowed_mentions: { parse: [] } }),
        'files[0]': txt
      }
    });
    if (res.getResponseCode() >= 300) console.warn('디스코드 알림 실패: ' + res.getResponseCode() + ' ' + res.getContentText());
  } catch (err) { console.warn('디스코드 알림 실패: ' + err); }
}

// 블로그 원고용 txt. 첫 줄이 글 제목, 항목마다 빈 줄로 구분합니다.
// 체크박스·연락용 칸처럼 글에 들어가면 안 되는 항목은 뺍니다.
const TXT_SKIP = ['담당자', '사실 확인', '사진 카톡 전송', '사진·동영상 링크', '사진·영상 링크'];
function requestTxt_(type, fields, text) {
  const lines = [fields['구역명'] + (type === '블로그' ? ' 재개발 블로그 원고 자료' : ' 쇼츠 대본 자료'), ''];
  Object.keys(fields).forEach(function (k) {
    const v = String(fields[k] || '').trim();
    if (!v || TXT_SKIP.indexOf(k) !== -1) return;
    lines.push('■ ' + k, v, '');
  });
  return lines.length > 2 ? lines.join('\r\n') : String(text || '');
}

function rootFolder_() {
  const it = DriveApp.getFoldersByName(ROOT_FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(ROOT_FOLDER_NAME);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// 배포 전 테스트용: 편집기에서 이 함수를 한 번 실행하면 권한 승인 창이 뜨고, 시트에 테스트 줄이 들어가고 디스코드에 알림이 옵니다.
function testRequest() {
  const res = doPost({ postData: { contents: JSON.stringify({
    type: 'blog',
    fields: { '담당자': '테스트','구역명': '테스트구역', '사업진행 상세현황': '테스트', '구역 특장점': '테스트', '사실 확인': '확인함' },
    text: '[테스트 요청]',
    files: [{ name: '테스트.txt', type: 'text/plain', data: Utilities.base64Encode('첨부 테스트', Utilities.Charset.UTF_8) }]
  }) } });
  Logger.log(res.getContent());
}

// 디스코드 txt 첨부만 따로 시험: 편집기에서 실행하면 디스코드에 테스트 알림+txt 가 옵니다(시트에는 안 들어감).
function testDiscordTxt() {
  notifyDiscord_('블로그', { '담당자': '테스트', '구역명': '테스트구역', '사업진행 상세현황': '관리처분인가 후 이주 진행 중',
    '구역 특장점': '역세권, 대단지', '사실 확인': '확인함' }, '', 0, '');
}
