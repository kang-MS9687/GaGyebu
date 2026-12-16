/**
 * 우리집 가계부 - Apps Script (구글 시트 연결용)
 *
 * 시트 탭
 *   내역     : ID | 날짜 | 종류 | 카테고리 | 금액 | 통장 | 받는 통장 | 메모 | 작성자 | 입력 시각 | 수정자 | 수정 시각
 *   통장     : 이름 | 시작 잔액 | 순서 | 현재 잔액(수식)
 *   카테고리 : 종류(지출/수입) | 이름 | 순서
 *   경조사   : ID | 날짜 | 구분(받음/보냄) | 이름 | 관계 | 행사 | 금액 | 메모 | 작성자 | 입력 시각 | 수정자 | 수정 시각 | 돈 출처 | 가계부 ID  (없으면 자동 생성)
 *              돈 출처가 GIFT_LINK_ACC(비정기지출)이면 가계부 '내역'에도 같은 기록을 만들고, 그 ID를 '가계부 ID'에 적어 연결합니다.
 *
 * 비밀번호
 *   프로젝트 설정(톱니바퀴) > 스크립트 속성에  "이름 = 비밀번호"  형태로 저장합니다.
 *   예) 문식 = ******,  현영 = ******
 *   속성 이름이 내역의 '작성자'로 기록됩니다.
 *   '_' 로 시작하는 속성은 비밀번호로 쓰지 않습니다(내부용).
 *
 * 배포
 *   배포 > 새 배포 > 웹 앱 / 실행: 나 / 액세스 권한: 모든 사용자
 */

const TZ = 'Asia/Seoul';
const SH_ITEMS = '내역';
const SH_ACCS = '통장';
const SH_CATS = '카테고리';
const SH_GIFT = '경조사';
const GIFT_HEADER = ['ID', '날짜', '구분', '이름', '관계', '행사', '금액', '메모', '작성자', '입력 시각', '수정자', '수정 시각', '돈 출처', '가계부 ID'];
const GIFT_LINK_ACC = '비정기지출';   // 이 통장을 고르면 가계부와 연동
const GIFT_CAT_OUT = '선물';          // 보냄 → 가계부 지출 카테고리
const GIFT_CAT_IN = '용돈';           // 받음 → 가계부 수입 카테고리
const ITEM_HEADER = ['ID', '날짜', '종류', '카테고리', '금액', '통장', '받는 통장', '메모', '작성자', '입력 시각', '수정자', '수정 시각'];
const TYPES = ['지출', '수입', '이체'];
const MAX_FAILS = 10;          // 10분 안에 이만큼 틀리면
const LOCK_SECONDS = 10 * 60;  // 10분 동안 잠금

/* ---------------- 진입점 ---------------- */

function doGet() {
  return out({ ok: true, app: '우리집 가계부', version: 2 });
}

function doPost(e) {
  let req;
  try {
    req = JSON.parse(e.postData.contents);
  } catch (err) {
    return out({ ok: false, error: 'bad_request' });
  }

  const user = auth(req.pw);
  if (user.error) return out({ ok: false, error: user.error });

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    ensureSetup();
    switch (req.action) {
      case 'login':         return out({ ok: true, user: user.name });
      case 'load':          return out(Object.assign({ ok: true, user: user.name }, loadAll()));
      case 'saveItem':      return out({ ok: true, item: saveItem(req.item, user.name) });
      case 'deleteItem':    deleteItem(req.id); return out({ ok: true });
      case 'saveAccount':   return out({ ok: true, account: saveAccount(req.account) });
      case 'deleteAccount': deleteAccount(req.name); return out({ ok: true });
      case 'saveCats':      saveCats(req.cats); return out({ ok: true });
      case 'saveGift':      return out(Object.assign({ ok: true }, saveGift(req.gift, user.name)));
      case 'deleteGift':    return out(Object.assign({ ok: true }, deleteGift(req.id)));
      case 'changePw':      changePw(user.name, req.newPw); return out({ ok: true });
      default:              return out({ ok: false, error: 'unknown_action' });
    }
  } catch (err) {
    return out({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- 비밀번호 ---------------- */

function auth(pw) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('fails') || 0);
  if (fails >= MAX_FAILS) return { error: 'locked' };

  if (typeof pw === 'string' && pw.length > 0) {
    const props = PropertiesService.getScriptProperties().getProperties();
    for (const name in props) {
      if (name.charAt(0) === '_') continue;
      if (props[name] === pw) return { name: name };
    }
  }
  cache.put('fails', String(fails + 1), LOCK_SECONDS);
  return { error: 'wrong_password' };
}

function changePw(name, newPw) {
  if (typeof newPw !== 'string' || newPw.length < 4) throw new Error('비밀번호는 4자 이상이어야 해요.');
  const sp = PropertiesService.getScriptProperties();
  const props = sp.getProperties();
  for (const other in props) {
    if (other !== name && other.charAt(0) !== '_' && props[other] === newPw) {
      throw new Error('다른 사람과 같은 비밀번호는 쓸 수 없어요.');
    }
  }
  sp.setProperty(name, newPw);
}

/* ---------------- 공통 ---------------- */

function ss() { return SpreadsheetApp.getActiveSpreadsheet(); }

function sheet(name) {
  const s = ss().getSheetByName(name);
  if (!s) throw new Error("'" + name + "' 탭이 없어요.");
  return s;
}

function now() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }

function asDate(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v || '').trim();
}

function ensureSetup() {
  const s = sheet(SH_ITEMS);
  // 날짜 칸은 항상 글자 형식(2026-12-03)으로 저장
  if (s.getRange('B2').getNumberFormat() !== '@') s.getRange('B:B').setNumberFormat('@');
}

function accountNames() {
  const s = sheet(SH_ACCS);
  const n = s.getLastRow() - 1;
  if (n < 1) return [];
  return s.getRange(2, 1, n, 1).getValues().map(r => String(r[0]).trim()).filter(Boolean);
}

/* ---------------- 불러오기 ---------------- */

function loadAll() {
  const si = sheet(SH_ITEMS);
  const n = si.getLastRow() - 1;
  const rows = n > 0 ? si.getRange(2, 1, n, 12).getValues() : [];
  const items = [];
  rows.forEach(r => {
    if (r[0] === '' || r[0] === null) return;
    items.push([
      Number(r[0]), asDate(r[1]), String(r[2]), String(r[3]), Number(r[4]),
      String(r[5]), String(r[6] || ''), String(r[7] || ''),
      String(r[8] || ''), String(r[9] || ''), String(r[10] || ''), String(r[11] || '')
    ]);
  });

  const sa = sheet(SH_ACCS);
  const na = sa.getLastRow() - 1;
  const accounts = (na > 0 ? sa.getRange(2, 1, na, 3).getValues() : [])
    .filter(r => String(r[0]).trim())
    .map(r => ({ name: String(r[0]).trim(), start: Number(r[1]) || 0, order: Number(r[2]) || 0 }))
    .sort((a, b) => a.order - b.order);

  const sc = sheet(SH_CATS);
  const nc = sc.getLastRow() - 1;
  const cats = { out: [], in: [] };
  (nc > 0 ? sc.getRange(2, 1, nc, 3).getValues() : [])
    .filter(r => String(r[1]).trim())
    .sort((a, b) => (Number(a[2]) || 0) - (Number(b[2]) || 0))
    .forEach(r => {
      const k = String(r[0]).trim() === '수입' ? 'in' : 'out';
      cats[k].push(String(r[1]).trim());
    });

  return { items: items, accounts: accounts, cats: cats, gifts: loadGifts() };
}

/* ---------------- 내역 ---------------- */

function findRow(s, id) {
  const n = s.getLastRow() - 1;
  if (n < 1) return -1;
  const ids = s.getRange(2, 1, n, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (Number(ids[i][0]) === Number(id)) return i + 2;
  return -1;
}

function nextId(s) {
  // 지운 번호를 다시 쓰지 않도록 탭별 최고 번호를 스크립트 속성('_' 로 시작)에 기억합니다.
  const key = '_nextId_' + s.getName();
  const sp = PropertiesService.getScriptProperties();
  let next = Number(sp.getProperty(key) || 1);
  const n = s.getLastRow() - 1;
  if (n > 0) s.getRange(2, 1, n, 1).getValues().forEach(r => { const v = Number(r[0]); if (v + 1 > next) next = v + 1; });
  sp.setProperty(key, String(next + 1));
  return next;
}

function saveItem(it, user) {
  if (!it) throw new Error('내역이 비어 있어요.');
  const date = String(it.date || '');
  const type = String(it.type || '');
  const amt = Math.round(Number(it.amt));
  const acc = String(it.acc || '').trim();
  const to = type === '이체' ? String(it.to || '').trim() : '';
  const cat = type === '이체' ? '' : String(it.cat || '').trim();
  const memo = String(it.memo || '').slice(0, 200);

  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('날짜 형식이 맞지 않아요.');
  if (TYPES.indexOf(type) < 0) throw new Error('종류가 맞지 않아요.');
  if (!(amt > 0)) throw new Error('금액을 확인해 주세요.');
  const names = accountNames();
  if (names.indexOf(acc) < 0) throw new Error("'" + acc + "' 통장이 없어요.");
  if (type === '이체') {
    if (names.indexOf(to) < 0) throw new Error('받는 통장을 확인해 주세요.');
    if (to === acc) throw new Error('보내는 통장과 받는 통장이 같아요.');
  } else if (!cat) {
    throw new Error('카테고리를 골라 주세요.');
  }

  const s = sheet(SH_ITEMS);
  const t = now();
  if (it.id) {
    const row = findRow(s, it.id);
    if (row < 0) throw new Error('수정할 내역을 찾지 못했어요. 새로고침해 주세요.');
    s.getRange(row, 2, 1, 7).setValues([[date, type, cat, amt, acc, to, memo]]);
    s.getRange(row, 11, 1, 2).setValues([[user, t]]);
    const r = s.getRange(row, 1, 1, 12).getValues()[0];
    return [Number(r[0]), date, type, cat, amt, acc, to, memo, String(r[8] || ''), String(r[9] || ''), user, t];
  }
  const id = nextId(s);
  const row = s.getLastRow() + 1;
  s.getRange(row, 2).setNumberFormat('@');
  s.getRange(row, 1, 1, 12).setValues([[id, date, type, cat, amt, acc, to, memo, user, t, '', '']]);
  return [id, date, type, cat, amt, acc, to, memo, user, t, '', ''];
}

function deleteItem(id) {
  const s = sheet(SH_ITEMS);
  const row = findRow(s, id);
  if (row < 0) throw new Error('삭제할 내역을 찾지 못했어요.');
  s.deleteRow(row);
}

/* ---------------- 통장 ---------------- */

function balanceFormula(r) {
  const R = "'" + SH_ITEMS + "'!";
  return '=B' + r +
    '+SUMIFS(' + R + 'E:E,' + R + 'F:F,A' + r + ',' + R + 'C:C,"수입")' +
    '-SUMIFS(' + R + 'E:E,' + R + 'F:F,A' + r + ',' + R + 'C:C,"지출")' +
    '-SUMIFS(' + R + 'E:E,' + R + 'F:F,A' + r + ',' + R + 'C:C,"이체")' +
    '+SUMIFS(' + R + 'E:E,' + R + 'G:G,A' + r + ',' + R + 'C:C,"이체")';
}

function saveAccount(a) {
  const name = String(a && a.name || '').trim();
  const start = Math.round(Number(a && a.start) || 0);
  const oldName = String(a && a.oldName || '').trim();
  if (!name) throw new Error('통장 이름을 입력해 주세요.');

  const s = sheet(SH_ACCS);
  const names = accountNames();
  if (name !== oldName && names.indexOf(name) >= 0) throw new Error('같은 이름의 통장이 이미 있어요.');

  if (oldName) {
    const idx = names.indexOf(oldName);
    if (idx < 0) throw new Error('수정할 통장을 찾지 못했어요.');
    const row = idx + 2;
    s.getRange(row, 1, 1, 2).setValues([[name, start]]);
    if (name !== oldName) {
      // 내역의 통장/받는 통장 이름도 함께 변경
      const si = sheet(SH_ITEMS);
      const n = si.getLastRow() - 1;
      if (n > 0) {
        const rng = si.getRange(2, 6, n, 2);
        const vals = rng.getValues();
        let changed = false;
        vals.forEach(v => {
          if (v[0] === oldName) { v[0] = name; changed = true; }
          if (v[1] === oldName) { v[1] = name; changed = true; }
        });
        if (changed) rng.setValues(vals);
      }
    }
    return { name: name, start: start };
  }

  const row = s.getLastRow() + 1;
  s.getRange(row, 1, 1, 3).setValues([[name, start, names.length + 1]]);
  s.getRange(row, 4).setFormula(balanceFormula(row));
  return { name: name, start: start };
}

function deleteAccount(name) {
  const names = accountNames();
  const idx = names.indexOf(String(name || '').trim());
  if (idx < 0) throw new Error('삭제할 통장을 찾지 못했어요.');
  sheet(SH_ACCS).deleteRow(idx + 2);
  // 내역은 지우지 않고 통장 이름을 그대로 남겨 둡니다(앱에서는 '통장 미지정'으로 표시).
}

/* ---------------- 카테고리 ---------------- */

function saveCats(cats) {
  if (!cats || !Array.isArray(cats.out) || !Array.isArray(cats.in)) throw new Error('카테고리 형식이 맞지 않아요.');
  const rows = [];
  cats.out.forEach((c, i) => { c = String(c).trim(); if (c) rows.push(['지출', c, i + 1]); });
  cats.in.forEach((c, i) => { c = String(c).trim(); if (c) rows.push(['수입', c, i + 1]); });
  if (!rows.length) throw new Error('카테고리가 비어 있어요.');
  const s = sheet(SH_CATS);
  const n = s.getLastRow() - 1;
  if (n > 0) s.getRange(2, 1, n, 3).clearContent();
  s.getRange(2, 1, rows.length, 3).setValues(rows);
}

/* ---------------- 경조사 ---------------- */

function giftSheet() {
  let s = ss().getSheetByName(SH_GIFT);
  if (!s) {
    s = ss().insertSheet(SH_GIFT);
    s.getRange(1, 1, 1, GIFT_HEADER.length).setValues([GIFT_HEADER]).setFontWeight('bold');
    s.setFrozenRows(1);
    s.getRange('B:B').setNumberFormat('@');
  } else if (String(s.getRange(1, 13).getValue()) === '') {
    s.getRange(1, 13, 1, 2).setValues([[GIFT_HEADER[12], GIFT_HEADER[13]]]).setFontWeight('bold');
  }
  return s;
}

function loadGifts() {
  const s = giftSheet();
  const n = s.getLastRow() - 1;
  if (n < 1) return [];
  return s.getRange(2, 1, n, 14).getValues()
    .filter(r => r[0] !== '' && r[0] !== null)
    .map(giftOut_);
}

function giftOut_(r) {
  return [Number(r[0]), asDate(r[1]), String(r[2]), String(r[3]), String(r[4] || ''), String(r[5] || ''), Number(r[6]) || 0,
    String(r[7] || ''), String(r[8] || ''), String(r[9] || ''), String(r[10] || ''), String(r[11] || ''), String(r[12] || ''), r[13] ? Number(r[13]) : ''];
}

function saveGift(g, user) {
  if (!g) throw new Error('경조사 내용이 비어 있어요.');
  const date = String(g.date || '');
  const kind = String(g.kind || '');
  const name = String(g.name || '').trim().slice(0, 30);
  const rel = String(g.rel || '').trim().slice(0, 20);
  const ev = String(g.ev || '').trim().slice(0, 20);
  const amt = Math.max(0, Math.round(Number(g.amt) || 0));
  const memo = String(g.memo || '').slice(0, 200);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('날짜 형식이 맞지 않아요.');
  if (kind !== '받음' && kind !== '보냄') throw new Error('받음/보냄을 골라 주세요.');
  if (!name) throw new Error('이름을 입력해 주세요.');
  if (!amt && !memo) throw new Error('금액이나 메모 중 하나는 입력해 주세요.');

  const src = String(g.src || '').trim().slice(0, 20);
  const s = giftSheet();
  const t = now();
  let row = -1, prevLink = '', old = null;
  if (g.id) {
    row = findRow(s, g.id);
    if (row < 0) throw new Error('수정할 경조사 기록을 찾지 못했어요. 새로고침해 주세요.');
    old = s.getRange(row, 1, 1, 14).getValues()[0];
    prevLink = old[13] ? Number(old[13]) : '';
  }

  // 가계부 연동
  let item = null, removedItem = null, link = '';
  if (src === GIFT_LINK_ACC && amt > 0) {
    const rec = {
      date: date, type: kind === '보냄' ? '지출' : '수입', cat: kind === '보냄' ? GIFT_CAT_OUT : GIFT_CAT_IN,
      amt: amt, acc: GIFT_LINK_ACC, memo: [name, ev, memo].filter(Boolean).join(' ').slice(0, 200)
    };
    if (prevLink) {
      const its = sheet(SH_ITEMS), ir = findRow(its, prevLink);
      if (ir > 0) {
        rec.id = prevLink;
        const cur = its.getRange(ir, 1, 1, 8).getValues()[0];
        // 가져온 기록은 가계부에 원래 적힌 카테고리·메모를 그대로 둡니다 (같은 종류일 때)
        if (old && String(old[8]) === '가져오기' && String(cur[2]) === rec.type) { rec.cat = String(cur[3]) || rec.cat; rec.memo = String(cur[7]); }
      }
    }
    item = saveItem(rec, user);
    link = item[0];
  } else if (prevLink) {
    try { deleteItem(prevLink); removedItem = prevLink; } catch (e) { removedItem = prevLink; }
  }

  if (row > 0) {
    s.getRange(row, 2, 1, 7).setValues([[date, kind, name, rel, ev, amt, memo]]);
    s.getRange(row, 11, 1, 4).setValues([[user, t, src, link]]);
    return { gift: giftOut_(s.getRange(row, 1, 1, 14).getValues()[0]), item: item, removedItem: removedItem };
  }
  const id = nextId(s);
  row = s.getLastRow() + 1;
  s.getRange(row, 2).setNumberFormat('@');
  const vals = [id, date, kind, name, rel, ev, amt, memo, user, t, '', '', src, link];
  s.getRange(row, 1, 1, 14).setValues([vals]);
  return { gift: giftOut_(vals), item: item, removedItem: removedItem };
}

function deleteGift(id) {
  const s = giftSheet();
  const row = findRow(s, id);
  if (row < 0) throw new Error('삭제할 경조사 기록을 찾지 못했어요.');
  const link = s.getRange(row, 14).getValue();
  s.deleteRow(row);
  let removedItem = null;
  if (link) { try { deleteItem(Number(link)); } catch (e) {} removedItem = Number(link); }
  return { removedItem: removedItem };
}

/* ---------------- 점검용 (편집기에서 직접 실행) ---------------- */

function 점검() {
  ensureSetup();
  const d = loadAll();
  const props = PropertiesService.getScriptProperties().getProperties();
  const users = Object.keys(props).filter(k => k.charAt(0) !== '_');
  Logger.log('경조사 ' + d.gifts.length + '건');
  Logger.log('내역 ' + d.items.length + '건, 통장 ' + d.accounts.length + '개, 카테고리 지출 ' + d.cats.out.length + '개 / 수입 ' + d.cats.in.length + '개');
  Logger.log('등록된 사용자: ' + (users.length ? users.join(', ') : '없음 (스크립트 속성에 비밀번호를 넣어 주세요)'));
}
