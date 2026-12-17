/**
 * 가계부 자동 백업
 * - 구글 드라이브의 '가계부 백업' 폴더에 시트 사본을 날짜 이름으로 만듭니다.
 * - 최근 BACKUP_KEEP개만 남기고 오래된 사본은 휴지통으로 옮깁니다.
 *   (휴지통에서 30일 동안은 되살릴 수 있고, 그 뒤 구글이 완전히 지웁니다)
 *
 * 처음 한 번만: 함수 목록에서 '백업_예약하기' 선택 → ▶ 실행 → 권한 허용
 *   → 지금 바로 첫 백업을 만들고, 이후 매주 일요일 새벽 3~4시에 자동 실행돼요.
 * 끄고 싶을 때: '백업_예약끄기' 실행
 */
const BACKUP_FOLDER = '가계부 백업';
const BACKUP_KEEP = 8;          // 남길 사본 개수 (주 1회 × 8 = 약 2달)
const BACKUP_WEEKDAY = ScriptApp.WeekDay.SUNDAY;
const BACKUP_HOUR = 3;          // 새벽 3시대

function 백업_만들기() {
  const book = ss();
  const file = DriveApp.getFileById(book.getId());
  const folder = backupFolder_();
  const prefix = book.getName() + '_백업_';
  const name = prefix + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HHmm');
  file.makeCopy(name, folder);

  // 오래된 사본 정리: 이 시트의 백업만, 최신순으로 KEEP개 남김
  const list = [];
  const it = folder.getFiles();
  while (it.hasNext()) {
    const f = it.next();
    if (f.getName().indexOf(prefix) === 0) list.push(f);
  }
  list.sort((a, b) => b.getDateCreated() - a.getDateCreated());
  const old = list.slice(BACKUP_KEEP);
  old.forEach(f => f.setTrashed(true));

  const msg = '백업 완료: ' + name + ' (보관 ' + Math.min(list.length, BACKUP_KEEP) + '개, 휴지통으로 ' + old.length + '개)';
  Logger.log(msg);
  return msg;
}

function 백업_예약하기() {
  백업_예약끄기();
  ScriptApp.newTrigger('백업_만들기').timeBased().onWeekDay(BACKUP_WEEKDAY).atHour(BACKUP_HOUR).inTimezone(TZ).create();
  Logger.log('매주 일요일 새벽 ' + BACKUP_HOUR + '시대에 자동 백업하도록 예약했어요.');
  return 백업_만들기();
}

function 백업_예약끄기() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === '백업_만들기')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

function backupFolder_() {
  const it = DriveApp.getFoldersByName(BACKUP_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(BACKUP_FOLDER);
}
