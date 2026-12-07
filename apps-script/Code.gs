/**
 * 장유중앙교회 2027 사역신청서 — 서버(앱스 스크립트)
 * 구글 시트 「2027 사역신청서」의 [확장 프로그램 → Apps Script]에 붙여 넣고
 * [배포 → 새 배포 → 웹 앱] (실행: 나, 액세스: 모든 사용자)로 배포합니다.
 * 고칠 때는 [배포 관리 → 연필 → 새 버전]으로 배포해야 주소가 그대로 유지됩니다.
 */

const SHEET = {
  apply: '신청현황',
  roster: '사역별명단',
  list: '사역목록',
  mokjang: '목장목록',
  config: '설정'
};
const SHEET_ID = '1Oq5ovT30vtj1WqilKTbM9BgnpgQJVn8SMpCPYoaWty8'; // 「2027 사역신청서」 시트
const TZ = 'Asia/Seoul';
const ACTIVE = '접수';
const OLD = '이전 신청';

/* ───────── 입구 ───────── */

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === 'admin') return out_(adminData_(p.pin));
    return out_(publicConfig_());
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (data.action === 'admin') return out_(adminData_(data.pin));
    return out_(submit_(data));
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ───────── 설정·목록 읽기 ───────── */

function ss_() {
  return SpreadsheetApp.openById(SHEET_ID);
}

function sheet_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('시트 탭을 찾을 수 없습니다: ' + name);
  return sh;
}

function settings_() {
  const rows = sheet_(SHEET.config).getDataRange().getValues();
  const map = {};
  rows.forEach(r => { if (r[0]) map[String(r[0]).trim()] = r[1]; });
  return map;
}

function ministries_() {
  const rows = sheet_(SHEET.list).getDataRange().getValues().slice(1);
  const counts = rosterCounts_();
  return rows
    .filter(r => String(r[1]).trim())
    .map(r => {
      const name = String(r[1]).trim();
      const need = Number(r[4]) || 0;
      return {
        field: String(r[0]).trim() || '기타',
        name: name,
        desc: String(r[2] || '').trim(),
        open: String(r[3]).trim() !== '마감',
        need: need,
        count: counts[name] || 0
      };
    });
}

function rosterCounts_() {
  const sh = sheet_(SHEET.roster);
  const last = sh.getLastRow();
  const counts = {};
  if (last < 2) return counts;
  sh.getRange(2, 4, last - 1, 1).getValues().forEach(r => {
    const k = String(r[0]).trim();
    if (k) counts[k] = (counts[k] || 0) + 1;
  });
  return counts;
}

function mokjangs_() {
  const sh = sheet_(SHEET.mokjang);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 1).getValues()
    .map(r => String(r[0]).trim()).filter(Boolean);
}

function openState_(s) {
  if (String(s['신청 받기'] || '열림').trim() === '닫힘') {
    return { open: false, reason: '사역 신청이 마감되었습니다.' };
  }
  const d = s['신청 마감일'];
  let deadline = '';
  if (d) {
    const dt = d instanceof Date ? d : new Date(String(d).replace(/\./g, '-'));
    if (!isNaN(dt)) {
      deadline = Utilities.formatDate(dt, TZ, 'yyyy-MM-dd');
      const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
      if (today > deadline) return { open: false, reason: '사역 신청이 마감되었습니다.', deadline: deadline };
    }
  }
  return { open: true, deadline: deadline };
}

function publicConfig_() {
  const s = settings_();
  const st = openState_(s);
  return {
    ok: true,
    open: st.open,
    reason: st.reason || '',
    deadline: st.deadline || '',
    intro: String(s['안내 문구'] || ''),
    ministries: ministries_(),
    mokjangs: mokjangs_()
  };
}

/* ───────── 신청 저장 ───────── */

function clean_(v, max) {
  let t = String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim();
  if (max) t = t.slice(0, max);
  if (/^[=+\-@]/.test(t)) t = "'" + t; // 시트 수식 주입 막기
  return t;
}

function phone_(v) {
  const d = String(v || '').replace(/\D/g, '');
  if (d.length === 11) return d.replace(/(\d{3})(\d{4})(\d{4})/, '$1-$2-$3');
  if (d.length === 10) return d.replace(/(\d{3})(\d{3})(\d{4})/, '$1-$2-$3');
  return '';
}

function submit_(data) {
  const s = settings_();
  const st = openState_(s);
  if (!st.open) return { ok: false, error: st.reason };

  const name = clean_(data.name, 20);
  const tel = phone_(data.phone);
  if (!name) return { ok: false, error: '이름을 적어 주세요.' };
  if (!tel) return { ok: false, error: '휴대폰 번호를 다시 확인해 주세요.' };
  if (!data.agree) return { ok: false, error: '개인정보 사용에 동의해 주세요.' };

  const all = ministries_();
  const byName = {};
  all.forEach(m => { byName[m.name] = m; });
  const picked = (Array.isArray(data.ministries) ? data.ministries : [])
    .map(x => String(x).trim())
    .filter((x, i, a) => x && a.indexOf(x) === i);
  if (!picked.length) return { ok: false, error: '섬기고 싶은 사역을 한 가지 이상 골라 주세요.' };
  const bad = picked.filter(x => !byName[x] || !byName[x].open);
  if (bad.length) return { ok: false, error: '지금은 신청할 수 없는 사역이 있습니다: ' + bad.join(', ') };

  const role = clean_(data.role, 20);
  const mokjang = clean_(data.mokjang, 30);
  const times = (Array.isArray(data.times) ? data.times : []).map(x => clean_(x, 20)).filter(Boolean).join(', ');
  const prev = clean_(data.prev, 200);
  const gifts = clean_(data.gifts, 500);
  const memo = clean_(data.memo, 500);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const now = new Date();
    const stamp = Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH:mm');
    const id = 'S' + Utilities.formatDate(now, TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);

    // 같은 이름+번호로 다시 내면 이전 신청을 정리
    const ap = sheet_(SHEET.apply);
    let updated = false;
    const lastA = ap.getLastRow();
    if (lastA >= 2) {
      const vals = ap.getRange(2, 1, lastA - 1, 12).getValues();
      vals.forEach((r, i) => {
        if (String(r[1]).trim() === name && phone_(r[2]) === tel && String(r[11]).trim() === ACTIVE) {
          ap.getRange(i + 2, 12).setValue(OLD);
          updated = true;
        }
      });
    }
    const ro = sheet_(SHEET.roster);
    const lastR = ro.getLastRow();
    if (lastR >= 2) {
      const vals = ro.getRange(2, 1, lastR - 1, 6).getValues();
      for (let i = vals.length - 1; i >= 0; i--) {
        if (String(vals[i][4]).trim() === name && phone_(vals[i][5]) === tel) ro.deleteRow(i + 2);
      }
    }

    ap.appendRow([stamp, name, tel, role, mokjang, picked.join(', '), picked.length,
      times, prev, gifts, memo, ACTIVE, '', id]);
    ap.getRange(ap.getLastRow(), 3).setNumberFormat('@').setValue(tel);

    const rows = picked.map(m => [id, stamp, byName[m].field, m, name, tel, role, mokjang]);
    const start = ro.getLastRow() + 1;
    ro.getRange(start, 6, rows.length, 1).setNumberFormat('@');
    ro.getRange(start, 1, rows.length, 8).setValues(rows);

    return { ok: true, id: id, updated: updated, stamp: stamp };
  } finally {
    lock.releaseLock();
  }
}

/* ───────── 관리 화면 ───────── */

function adminData_(pin) {
  const s = settings_();
  const real = String(s['관리 비밀번호'] || '').trim();
  if (!real || String(pin || '').trim() !== real) return { ok: false, error: '비밀번호가 맞지 않습니다.' };

  const ms = ministries_();
  const ro = sheet_(SHEET.roster);
  const lastR = ro.getLastRow();
  const people = {};
  if (lastR >= 2) {
    ro.getRange(2, 1, lastR - 1, 8).getDisplayValues().forEach(r => {
      const m = r[3];
      (people[m] = people[m] || []).push({ name: r[4], phone: r[5], role: r[6], mokjang: r[7], at: r[1] });
    });
  }
  ms.forEach(m => { m.people = people[m.name] || []; });

  const ap = sheet_(SHEET.apply);
  const lastA = ap.getLastRow();
  let applicants = [];
  if (lastA >= 2) {
    applicants = ap.getRange(2, 1, lastA - 1, 13).getDisplayValues()
      .filter(r => r[11] === ACTIVE)
      .map(r => ({ at: r[0], name: r[1], phone: r[2], role: r[3], mokjang: r[4], ministries: r[5],
        times: r[7], prev: r[8], gifts: r[9], memo: r[10], assigned: r[12] }))
      .reverse();
  }
  const st = openState_(s);
  return { ok: true, open: st.open, deadline: st.deadline || '', total: applicants.length,
    ministries: ms, applicants: applicants,
    sheetUrl: ss_().getUrl() };
}

/* 배포 전에 한 번 눌러 보면 권한 승인 창이 뜹니다. */
function 권한승인() {
  Logger.log(JSON.stringify(publicConfig_()).slice(0, 300));
}
