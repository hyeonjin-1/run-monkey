// ==UserScript==
// @name         웰체크 건생포인트 잔여금 메모 입력
// @namespace    wellcheck-tools
// @version      1.5
// @description  정보마당 자동 차감 결과 파일(CSV·엑셀)을 넣으면, 건생포인트 차감 관리장에서 환자를 찾아 메모에 '잔여금0000원'을 입력합니다.
// @match        https://web.well-check.co.kr/*
// @updateURL    https://raw.githubusercontent.com/hyeonjin-1/run-monkey/main/wellcheck-remain.user.js
// @downloadURL  https://raw.githubusercontent.com/hyeonjin-1/run-monkey/main/wellcheck-remain.user.js
// @grant        GM_xmlhttpRequest
// @grant        GM_getValue
// @grant        GM_setValue
// @connect      raw.githubusercontent.com
// @run-at       document-idle
// @require      https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js
// ==/UserScript==

/*
 * 사용 순서
 *  1) 웰체크 > 건강생활실천지원금 > 건생포인트 차감 관리장 화면을 열면 오른쪽 위에 창이 뜸
 *  2) 정보마당 자동 차감에서 받은 결과 파일(차감결과_날짜.csv)을 넣기
 *  3) [메모 입력 시작]
 *  ※ '잔여포인트조회_날짜.csv'(정보마당 잔여 포인트 조회 결과)를 넣으면 메모는 바꾸지 않고,
 *     환자별 잔여금을 기억해 두었다가 관리장·차감 내역 추가 창에 주황색으로 보여줌
 *
 * 환자 찾기: 진료일 + 환자명 + 생년월일이 모두 같은 줄 (여러 줄이면 차감 포인트까지 비교)
 * 차감 여부: 결과 파일의 처리 결과가 '성공'인 건은 '완료 (포털 신청완료)'로 변경 (차감 완료일은 화면 기본값=오늘)
 * 메모: '잔여금12400원' (기존 메모가 있으면 뒤에 붙이고, 이미 잔여금이 적혀 있으면 새 금액으로 바꿈, 최대 20자)
 * 이전 잔여금 보기: 메모가 빈 줄과 차감 내역 추가/수정 창에, 같은 환자(이름+생년월일)의 가장 최근 '잔여금…원' 메모를 주황색 글씨로 보여줌
 *   (화면에만 보이고 저장되지는 않음 · 이 PC에서 한 번이라도 표에 보였던 기록 기준)
 * 차감 내역 추가 창: 열면 진료일을 달력에서 '오늘'로 자동 선택 (비어 있을 때 한 번만)
 * 환자 정보는 이 PC의 브라우저 안에서만 처리되며 외부로 보내지 않습니다.
 */
(function () {
  'use strict';

  const PAGE_RE = /\/health-life-incentive\/point-deductions/;
  const MEMO_MAX = 20;

  // ---- 새 버전 알림 (칼퇴몽키 공통) ----
  (function kaltoeUpdateNotice(cfg) {
    try {
      if (window.top !== window.self) return;
      const cur = (typeof GM_info !== 'undefined' && GM_info.script && GM_info.script.version) || cfg.fallback;
      const newer = (a, b) => { const x = String(a).split('.').map(Number), y = String(b).split('.').map(Number); for (let i = 0; i < Math.max(x.length, y.length); i++) { const d = (x[i] || 0) - (y[i] || 0); if (d) return d > 0; } return false; };
      const key = 'kaltoe-upd-' + cfg.id;
      const getText = (url) => new Promise((res, rej) => {
        if (typeof GM_xmlhttpRequest === 'function') {
          GM_xmlhttpRequest({ method: 'GET', url, headers: { 'Cache-Control': 'no-cache' }, timeout: 8000, onload: (r) => (r.status === 200 ? res(r.responseText) : rej(r.status)), onerror: rej, ontimeout: rej });
        } else fetch(url, { cache: 'no-store' }).then((r) => (r.ok ? r.text() : Promise.reject(r.status))).then(res, rej);
      });
      setTimeout(() => {
        getText(cfg.url + '?t=' + Date.now()).then((txt) => {
          const m = /@version\s+([\d.]+)/.exec(txt || '');
          if (!m || !newer(m[1], cur)) return;
          const latest = m[1];
          try { const sn = JSON.parse(localStorage.getItem(key) || 'null'); if (sn && sn.v === latest && Date.now() < sn.until) return; } catch (e) {}
          if (document.getElementById('kaltoe-upd-card-' + cfg.id)) return;
          const c = document.createElement('div');
          c.id = 'kaltoe-upd-card-' + cfg.id;
          c.style.cssText = 'position:fixed;left:8px;bottom:' + (cfg.bottom || 70) + 'px;z-index:2147483646;width:280px;background:#fff;color:#222;border:2px solid #ef6c00;border-radius:12px;padding:12px 14px;box-shadow:0 4px 16px rgba(0,0,0,.2);font:13px/1.5 "Malgun Gothic",sans-serif';
          c.innerHTML = '<div style="font-weight:700;font-size:14px;margin-bottom:4px">🐵 ' + cfg.title + ' 새 버전이 나왔어요</div>' +
            '<div style="color:#666;margin-bottom:10px">지금 v' + cur + ' → 새 버전 v' + latest + '</div>' +
            '<div style="display:flex;gap:6px"><button type="button" data-a="go" style="flex:1;background:#ef6c00;color:#fff;border:0;border-radius:6px;padding:6px;cursor:pointer;font-weight:700">지금 업데이트</button>' +
            '<button type="button" data-a="later" style="background:#fff;border:1px solid #bbb;border-radius:6px;padding:6px 10px;cursor:pointer">나중에</button></div>';
          c.addEventListener('click', (e) => {
            const a = e.target && e.target.getAttribute('data-a');
            if (a === 'go') {
              window.open(cfg.url, '_blank');
              c.querySelector('div:nth-child(2)').textContent = '새 탭에서 Overwrite(덮어쓰기)를 누른 뒤 이 화면을 새로고침해 주세요.';
            } else if (a === 'later') {
              try { localStorage.setItem(key, JSON.stringify({ v: latest, until: Date.now() + 24 * 3600 * 1000 })); } catch (e2) {}
              c.remove();
            }
          });
          (document.body || document.documentElement).appendChild(c);
        }).catch(() => {});
      }, cfg.delay || 3000);
    } catch (e) {}
  })({ id: 'remain', title: '잔여금 메모 입력', url: 'https://raw.githubusercontent.com/hyeonjin-1/run-monkey/main/wellcheck-remain.user.js', fallback: '1.5', bottom: 150 });

  // ---------------- 도우미 ----------------
  const norm = t => String(t == null ? '' : t).replace(/\s/g, '');
  const digits = t => String(t == null ? '' : t).replace(/\D/g, '');
  const toNum = v => { const d = String(v == null ? '' : v).replace(/[^\d-]/g, ''); return d === '' || d === '-' ? null : parseInt(d, 10); };
  const isVisible = el => !!el && (el.offsetParent !== null || el.getClientRects().length > 0);
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const pad = n => String(n).padStart(2, '0');
  const nowHM = () => { const d = new Date(); return `${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`; };
  function birth6(v) { const d = digits(v); if (d.length === 8) return d.slice(2); if (d && d.length < 6) return d.padStart(6, '0'); return d; }
  function ymd(v) {
    if (v instanceof Date && !isNaN(v)) return `${v.getFullYear()}${pad(v.getMonth() + 1)}${pad(v.getDate())}`;
    if (typeof v === 'number' && v > 20000 && v < 80000) { const d = new Date(Math.round((v - 25569) * 86400000)); return `${d.getUTCFullYear()}${pad(d.getUTCMonth() + 1)}${pad(d.getUTCDate())}`; }
    return digits(v).slice(0, 8);
  }
  async function waitFor(fn, ms, step) {
    const t0 = Date.now();
    while (Date.now() - t0 < (ms || 5000)) { try { const v = fn(); if (v) return v; } catch (e) {} await sleep(step || 150); }
    return null;
  }
  function click(el) {
    const t = (el.closest && el.closest('button,a')) || el;
    const win = t.ownerDocument.defaultView;
    ['pointerdown', 'mousedown', 'pointerup', 'mouseup'].forEach(type => { try { t.dispatchEvent(new win.MouseEvent(type, { bubbles: true, cancelable: true })); } catch (e) {} });
    try { t.click(); } catch (e) { t.dispatchEvent(new win.MouseEvent('click', { bubbles: true })); }
  }
  // React 입력칸에 값 넣기 (화면 값 + React 상태 같이 바뀌게)
  function setReactValue(el, v) {
    const win = el.ownerDocument.defaultView;
    const proto = el.tagName === 'TEXTAREA' ? win.HTMLTextAreaElement.prototype : win.HTMLInputElement.prototype;
    try { el.focus(); } catch (e) {}
    Object.getOwnPropertyDescriptor(proto, 'value').set.call(el, v);
    el.dispatchEvent(new win.Event('input', { bubbles: true }));
    el.dispatchEvent(new win.Event('change', { bubbles: true }));
  }
  function pressEnter(el) {
    const win = el.ownerDocument.defaultView;
    for (const t of ['keydown', 'keypress', 'keyup']) el.dispatchEvent(new win.KeyboardEvent(t, { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true }));
  }

  // ---------------- 파일 읽기 ----------------
  function parseCSV(text) {
    const rows = []; let row = [], cur = '', q = false;
    text = text.replace(/^﻿/, '');
    for (let i = 0; i < text.length; i++) {
      const c = text[i];
      if (q) { if (c === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += c; }
      else if (c === '"') q = true;
      else if (c === ',') { row.push(cur); cur = ''; }
      else if (c === '\n' || c === '\r') { if (c === '\r' && text[i + 1] === '\n') i++; row.push(cur); cur = ''; if (row.some(x => x !== '')) rows.push(row); row = []; }
      else cur += c;
    }
    row.push(cur); if (row.some(x => x !== '')) rows.push(row);
    return rows;
  }
  async function readRows(file) {
    const buf = await file.arrayBuffer();
    if (/\.xlsx?$/i.test(file.name)) {
      if (typeof XLSX === 'undefined') throw new Error('엑셀 읽기 도구를 불러오지 못했어요. 새로고침하거나 CSV로 넣어 주세요.');
      const wb = XLSX.read(buf, { type: 'array', cellDates: true });
      return XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true, defval: '' });
    }
    let t = new TextDecoder('utf-8').decode(buf);
    if (t.includes('�')) { try { t = new TextDecoder('euc-kr').decode(buf); } catch (e) {} }
    return parseCSV(t);
  }
  // 결과 파일 → 메모 넣을 목록 (잔여 포인트가 적힌 줄만)
  function buildItems(raw) {
    const hi = raw.findIndex(r => r.some(c => ['환자명', '이름'].includes(String(c).trim())) && r.some(c => String(c).trim() === '진료일'));
    if (hi < 0) throw new Error('머리글(진료일·환자명)을 찾지 못했어요.');
    const head = raw[hi].map(c => String(c).trim());
    const col = (...ns) => { for (const n of ns) { const i = head.indexOf(n); if (i >= 0) return i; } return -1; };
    const C = { date: col('진료일'), name: col('환자명', '이름'), birth: col('생년월일'), amount: col('차감 포인트', '차감할 금액'),
                remain: col('잔여 포인트'), result: col('처리 결과'), asof: col('잔여 포인트 기준') };
    if (C.remain < 0) throw new Error("'잔여 포인트' 칸이 없어요. 정보마당 자동 차감에서 받은 결과 파일을 넣어 주세요.");
    const miss = ['date', 'name', 'birth'].filter(k => C[k] < 0);
    if (miss.length) throw new Error('파일에 진료일·환자명·생년월일 칸이 모두 있어야 해요.');
    const items = [];
    raw.slice(hi + 1).forEach((r, i) => {
      const remain = toNum(r[C.remain]);
      const name = String(r[C.name] || '').trim();
      if (remain == null || !name) return;
      items.push({ no: i + 1, date8: ymd(r[C.date]), name, birth6: birth6(r[C.birth] instanceof Date ? ymd(r[C.birth]) : r[C.birth]),
                   amount: C.amount >= 0 ? Math.abs(toNum(r[C.amount]) || 0) : null, remain,
                   result: C.result >= 0 ? String(r[C.result] || '') : '', asof: C.asof >= 0 ? String(r[C.asof] || '') : '' });
    });
    return items;
  }

  // 정보마당 '잔여 포인트 조회' 결과 파일 (진료일 없이 환자명·생년월일·잔여 포인트) → 기억만 함
  function importLookup(raw) {
    const hi = raw.findIndex(r => r.some(c => ['환자명', '이름'].includes(String(c).trim())) && r.some(c => String(c).trim() === '잔여 포인트'));
    if (hi < 0) return null;
    const head = raw[hi].map(c => String(c).trim());
    if (head.includes('진료일')) return null;   // 차감 결과 파일
    const ix = n => head.indexOf(n);
    const cn = ix('환자명') >= 0 ? ix('환자명') : ix('이름'), cb = ix('생년월일'), cr = ix('잔여 포인트'), cd = ix('조회일');
    if (cb < 0) throw new Error('생년월일 칸이 없어요.');
    const todayD = (() => { const d = new Date(); return `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}`; })();
    let n = 0, skip = 0;
    raw.slice(hi + 1).forEach(r => {
      const remain = toNum(r[cr]);
      const name = String(r[cn] || '').trim();
      if (!name) return;
      if (remain == null) { skip++; return; }
      const d = cd >= 0 && ymd(r[cd]).length === 8 ? ymd(r[cd]) : todayD;
      remember(name, birth6(r[cb] instanceof Date ? ymd(r[cb]) : r[cb]), d, remain, true);
      n++;
    });
    saveCache();
    return { n, skip };
  }

  // ---------------- 관리장 표 읽기 ----------------
  function readTable() {
    const trs = Array.from(document.querySelectorAll('tr')).filter(isVisible);
    let head = null, M = null;
    for (const tr of trs) {
      const t = Array.from(tr.children).map(c => norm(c.textContent));
      if (t.includes('진료일') && t.includes('환자명') && t.includes('메모')) {
        head = tr;
        M = { date: t.indexOf('진료일'), name: t.indexOf('환자명'), birth: t.indexOf('생년월일'), amount: t.indexOf('차감포인트'), memo: t.indexOf('메모') };
        break;
      }
    }
    if (!head) return null;
    const pick = scope => Array.from(scope.querySelectorAll('tbody tr')).filter(tr => tr !== head && isVisible(tr) && tr.children.length > M.memo && !tr.querySelector('th'));
    let rows = pick(head.closest('table') || document);
    if (!rows.length) rows = pick(document);   // 머리글과 내용이 서로 다른 표로 나뉜 경우
    return rows.map(tr => {
      const c = tr.children, memo = (c[M.memo].textContent || '').trim();
      return { tr, memoTd: c[M.memo], date8: digits(c[M.date].textContent).slice(0, 8), name: norm(c[M.name].textContent),
               birth6: M.birth >= 0 ? birth6(c[M.birth].textContent) : '', birthText: M.birth >= 0 ? norm(c[M.birth].textContent) : '',
               amount: M.amount >= 0 ? Math.abs(toNum(c[M.amount].textContent) || 0) : null, memo: memo === '-' ? '' : memo };
    }).filter(r => r.name);
  }
  function matchRows(rows, it) {
    let m = (rows || []).filter(r => r.date8 === it.date8 && r.name === norm(it.name) && r.birth6 === it.birth6);
    if (m.length > 1 && it.amount) m = m.filter(r => r.amount === it.amount);
    return m;
  }
  const searchBox = () => Array.from(document.querySelectorAll('input[placeholder*="환자명"]')).find(isVisible) || null;
  async function searchName(name) {
    const box = searchBox();
    if (!box) return false;
    if (box.value === name) return true;
    setReactValue(box, name); pressEnter(box);
    const filtered = () => { const r = readTable(); return r && (r.length === 0 || r.every(x => x.name === norm(name))); };
    if (await waitFor(filtered, 1500)) { await sleep(300); return true; }
    // 엔터로 안 되면 돋보기 아이콘 클릭
    const icon = box.parentElement && Array.from(box.parentElement.querySelectorAll('button,svg,[role=button]')).find(isVisible);
    if (icon) click(icon);
    const ok = await waitFor(filtered, 2500);
    await sleep(300);
    return !!ok;
  }
  async function clearSearch() {
    const box = searchBox();
    if (box && box.value) { setReactValue(box, ''); pressEnter(box); await sleep(800); }
  }
  async function locate(it) {
    let m = matchRows(readTable(), it);
    if (m.length) return m;
    await searchName(it.name);
    return matchRows(readTable(), it);
  }

  // 메모 만들기: 이미 '잔여금…원'이 있으면 바꾸고, 다른 메모가 있으면 뒤에 붙임
  function composeMemo(old, remain) {
    const tag = `잔여금${remain}원`;
    old = (old || '').trim();
    if (/잔여금[\d,]+원/.test(old)) { const v = old.replace(/잔여금[\d,]+원/, tag); return v.length <= MEMO_MAX ? v : null; }
    if (!old) return tag;
    const v = `${old} ${tag}`;
    return v.length <= MEMO_MAX ? v : null;
  }

  // ---------------- 수정 창에서 메모 입력 ----------------
  const editDialog = () => Array.from(document.querySelectorAll('[role="dialog"]')).find(d => isVisible(d) && norm(d.textContent).includes('차감항목수정'));
  async function closeDialog(dlg) {
    const b = Array.from(dlg.querySelectorAll('button')).find(x => norm(x.textContent) === '취소');
    if (b) click(b); else document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    await waitFor(() => !editDialog(), 2000);
  }
  async function editMemo(row, it) {
    const btn = Array.from(row.tr.querySelectorAll('button')).find(b => norm(b.textContent) === '수정');
    if (!btn) return { ok: false, msg: '[수정] 버튼을 찾지 못함' };
    click(btn);
    const dlg = await waitFor(editDialog, 5000);
    if (!dlg) return { ok: false, msg: '수정 창이 열리지 않음' };
    await sleep(300);
    // 창에 뜬 환자가 맞는지 다시 확인 (이름·생년월일·진료일)
    // 진료일은 달력 버튼이라 입력칸이 아닐 수 있음 → 창 전체 글자 + 입력칸 값에서 찾기
    const txt = norm(dlg.innerText) + '|' + Array.from(dlg.querySelectorAll('input,textarea,button')).map(i => norm(i.value || i.textContent)).join('|');
    const dg = txt.replace(/\D/g, ' ');
    const y = it.date8.slice(0, 4), mo = it.date8.slice(4, 6), d = it.date8.slice(6);
    const dateOk = [`${y}.${mo}.${d}`, `${y}-${mo}-${d}`, `${y}/${mo}/${d}`, `${y}년${mo}월${d}일`].some(f => txt.includes(f)) || (' ' + dg + ' ').includes(' ' + it.date8 + ' ');
    const b6 = it.birth6, by = (+b6.slice(0, 2) > new Date().getFullYear() % 100 ? '19' : '20') + b6.slice(0, 2);
    const birthOk = !b6 || txt.includes(`${by}.${b6.slice(2, 4)}.${b6.slice(4)}`) || txt.includes(`${by}-${b6.slice(2, 4)}-${b6.slice(4)}`) || (row.birthText && txt.includes(row.birthText));
    const bad = [!txt.includes(norm(it.name)) && '환자명', !birthOk && '생년월일', !dateOk && '진료일'].filter(Boolean);
    if (bad.length) { await closeDialog(dlg); return { ok: false, msg: `수정 창의 ${bad.join('·')}이(가) 파일과 다름` }; }

    // 차감 여부 → 완료 (정보마당 차감 성공 건만)
    let statusNote = '';
    if (S.setDone && /성공/.test(it.result || '')) {
      const r = await setDone(dlg);
      if (!r.ok) { await closeDialog(dlg); return { ok: false, msg: r.msg }; }
      statusNote = r.msg;
    }
    const ta = dlg.querySelector('textarea') || dlg.querySelector('input[placeholder*="20자"]');
    if (!ta) { await closeDialog(dlg); return { ok: false, msg: '메모 칸을 찾지 못함' }; }
    const memo = composeMemo(ta.value, it.remain);
    if (memo == null) { await closeDialog(dlg); return { ok: false, msg: `기존 메모("${ta.value}")와 합치면 ${MEMO_MAX}자 초과 · 직접 입력 필요` }; }
    if (ta.value !== memo) {
      setReactValue(ta, memo);
      await sleep(250);
      if (ta.value !== memo) { await closeDialog(dlg); return { ok: false, msg: '메모가 입력되지 않음' }; }
    } else if (!statusNote) { await closeDialog(dlg); return { ok: true, msg: '이미 같은 메모', memo }; }
    const save = Array.from(dlg.querySelectorAll('button')).filter(b => isVisible(b) && norm(b.textContent) === '수정').pop();
    if (!save) { await closeDialog(dlg); return { ok: false, msg: '창의 [수정] 버튼을 찾지 못함' }; }
    click(save);
    const closed = await waitFor(() => !editDialog(), 6000);
    if (!closed) {
      const d = editDialog();
      const err = d ? (d.innerText.match(/[^\n]*(필수|입력|확인|오류|실패)[^\n]*/) || [''])[0].trim() : '';
      if (d) await closeDialog(d);
      return { ok: false, msg: '저장되지 않음' + (err ? ' · ' + err.slice(0, 60) : '') };
    }
    // 표에 반영됐는지 확인
    const after = await waitFor(() => { const r = matchRows(readTable(), it); return r.length === 1 && r[0].memo.includes(`잔여금${it.remain}원`) ? r[0] : null; }, 3000);
    return { ok: true, msg: [statusNote, after ? '' : '표에서 메모 확인 권장'].filter(Boolean).join(' · '), memo };
  }

  // 수정 창에서 '완료 (포털 신청완료)' 선택
  async function setDone(dlg) {
    const isOpt = e => /^완료\(포털/.test(norm(e.textContent));
    const opts = Array.from(dlg.querySelectorAll('button,[role=radio],label,div,span')).filter(e => isVisible(e) && isOpt(e));
    const opt = opts.find(e => !Array.from(e.children).some(isOpt)) || null;   // 가장 안쪽
    if (!opt) return { ok: false, msg: "'완료 (포털 신청완료)' 선택지를 찾지 못함" };
    const box = opt.closest('button,[role=radio],label') || opt;
    const checked = () => {
      const r = box.matches('[role=radio]') ? box : box.querySelector('[role=radio],input[type=radio]');
      if (r && (r.getAttribute('aria-checked') === 'true' || r.getAttribute('data-state') === 'checked' || r.checked)) return true;
      return norm(dlg.innerText).includes('차감완료일');   // 완료를 고르면 '차감 완료일' 칸이 생김
    };
    if (!checked()) {
      click(box);
      if (!(await waitFor(checked, 1500))) { const dot = opt.querySelector('span,svg') || opt; click(dot); }
      if (!(await waitFor(checked, 1500))) return { ok: false, msg: "차감 여부를 '완료'로 바꾸지 못함" };
    }
    await sleep(250);
    // 차감 완료일 확인 (기본값 오늘)
    const m = /차감완료일\*?(\d{4}[.\-/]\d{2}[.\-/]\d{2})/.exec(norm(dlg.innerText) + Array.from(dlg.querySelectorAll('input,button')).map(i => norm(i.value || i.textContent)).join(''));
    let doneDate = m ? m[1] : '';
    if (!doneDate) { const inp = Array.from(dlg.querySelectorAll('input')).filter(isVisible).map(i => i.value).find(v => /\d{4}[.\-/]\d{2}[.\-/]\d{2}/.test(v) && digits(v) !== ''); doneDate = inp || ''; }
    return { ok: true, msg: `차감 여부 완료${doneDate ? `(완료일 ${doneDate})` : ''}` };
  }

  // ---------------- 이전 잔여금 보기 ----------------
  // 표에 보인 '잔여금…원' 메모를 환자별(이름+생년월일)로 이 PC 브라우저에 기억해 두고,
  // 메모가 빈 줄·차감 내역 추가/수정 창에 '이전 잔여금'으로 보여줌 (화면 표시만, 저장 안 함)
  const CACHE_KEY = 'wr_remain_cache_v1';
  let cache = null;
  function loadCache() {
    if (cache) return cache;
    let raw = {};
    try { raw = JSON.parse(GM_getValue(CACHE_KEY, '{}')) || {}; } catch (e) {}
    cache = {};
    for (const k of Object.keys(raw)) {   // 예전(v1.2~1.3) 8자리 생년월일 키도 6자리로 합침
      const [n, b] = k.split('|'), nk = pkey(n, b);
      cache[nk] = (cache[nk] || []).concat(raw[k] || []);
    }
    return cache;
  }
  function saveCache() { try { GM_setValue(CACHE_KEY, JSON.stringify(cache)); } catch (e) {} }
  const pkey = (name, birthDigits) => norm(name) + '|' + birth6(birthDigits);
  const remainIn = memo => { const m = /잔여금([\d,]+)원/.exec(memo || ''); return m ? m[1].replace(/,/g, '') : null; };
  // date8: 진료일(차감 메모) 또는 조회일(q=true, 정보마당 잔여 포인트 조회)
  function remember(name, birthDigits, date8, remain, q) {
    if (!name || !birthDigits || !date8 || remain == null) return false;
    const c = loadCache(), k = pkey(name, birthDigits), list = c[k] || (c[k] = []);
    const old = list.find(x => x.d === date8 && !!x.q === !!q);
    if (old && old.r === String(remain)) return false;
    if (old) old.r = String(remain); else list.push(q ? { d: date8, r: String(remain), q: 1 } : { d: date8, r: String(remain) });
    list.sort((a, b) => b.d.localeCompare(a.d) || (a.q ? 1 : 0) - (b.q ? 1 : 0)); list.length = Math.min(list.length, 10);
    return true;
  }
  // 이 진료일 줄이 아닌, 가장 최근 기록 (조회 기록 포함)
  function prevRemain(name, birthDigits, exceptDate8) {
    const list = loadCache()[pkey(name, birthDigits)] || [];
    return list.find(x => x.q || x.d !== exceptDate8) || null;
  }
  const hintLabel = (p, full) => `${full ? dotDate(p.d) : dotDate(p.d).slice(5)} ${p.q ? '조회' : '건'}`;
  const dotDate = d8 => `${d8.slice(0, 4)}.${d8.slice(4, 6)}.${d8.slice(6)}`;

  function injectStyle() {
    if (document.getElementById('wr-style')) return;
    const st = document.createElement('style'); st.id = 'wr-style';
    st.textContent = 'td[data-wr-hint]::after{content:attr(data-wr-hint);display:block;margin-top:2px;color:#e8620c;font-size:11px;white-space:nowrap}';
    document.head.appendChild(st);
  }
  function updateTableHints() {
    const rows = readTable();
    if (!rows) return;
    let changed = false;
    for (const r of rows) {
      const bd = digits(r.birthText);
      const rem = remainIn(r.memo);
      if (rem != null) changed = remember(r.name, bd, r.date8, rem) || changed;
    }
    if (changed) saveCache();
    for (const r of rows) {
      const p = remainIn(r.memo) == null ? prevRemain(r.name, digits(r.birthText), r.date8) : null;
      const hint = p ? `↳ ${p.q ? '' : '이전 '}잔여금${p.r}원 (${hintLabel(p)})` : null;
      if (hint) { if (r.memoTd.getAttribute('data-wr-hint') !== hint) r.memoTd.setAttribute('data-wr-hint', hint); }
      else if (r.memoTd.hasAttribute('data-wr-hint')) r.memoTd.removeAttribute('data-wr-hint');
    }
  }
  // 차감 내역 추가/수정 창: 메모 칸 위에 이전 잔여금 표시 (창 밖에 띄우고 클릭은 통과시켜 창 동작에 영향 없게)
  function updateDialogHint() {
    let tag = document.getElementById('wr-dlg-hint');
    const dlg = Array.from(document.querySelectorAll('[role="dialog"]')).find(d => isVisible(d) && d.querySelector('textarea'));
    const ta = dlg && dlg.querySelector('textarea');
    let text = '';
    if (ta) {
      const t = dlg.innerText || '';
      const pm = /([가-힣A-Za-z]{2,10})\s*\((\d{4})[.\-](\d{2})[.\-](\d{2})\)/.exec(t);   // 이체크 (1984.02.13)
      const dm = /(\d{4})[.\-](\d{2})[.\-](\d{2})/.exec(t);                                    // 맨 처음 날짜 = 진료일
      if (pm) {
        const p = prevRemain(pm[1], pm[2] + pm[3] + pm[4], dm ? dm[1] + dm[2] + dm[3] : '');
        if (p) text = `${p.q ? '최근 조회' : '이전 기록'}: 잔여금${p.r}원 (${hintLabel(p, true)})`;
      }
    }
    if (!text) { if (tag) tag.remove(); return; }
    if (!tag) {
      tag = document.createElement('div'); tag.id = 'wr-dlg-hint';
      tag.style.cssText = 'position:fixed;z-index:2147483647;pointer-events:none;background:#fff4ec;color:#c4500a;border:1px solid #f3b58a;border-radius:6px;padding:2px 8px;font:600 12px "Malgun Gothic",sans-serif;white-space:nowrap';
      document.body.appendChild(tag);
    }
    if (tag.textContent !== text) tag.textContent = text;
    const r = ta.getBoundingClientRect();
    tag.style.top = Math.max(0, r.top - 26) + 'px';
    tag.style.left = Math.max(0, r.right - tag.offsetWidth) + 'px';
  }

  // ---------------- 차감 내역 추가 창: 진료일 오늘로 ----------------
  const doneDialogs = new WeakSet();
  let todayBusy = false;
  async function autoToday() {
    if (todayBusy) return;
    const dlg = Array.from(document.querySelectorAll('[role="dialog"]')).find(d => isVisible(d) && norm(d.textContent).startsWith('차감내역추가'));
    if (!dlg || doneDialogs.has(dlg)) return;
    const trig = Array.from(dlg.querySelectorAll('button[class*="date-picker_trigger"]')).find(isVisible);
    if (!trig) return;
    doneDialogs.add(dlg);                       // 창 하나당 한 번만 (사용자가 지우거나 바꾸면 그대로 둠)
    if (/\d{4}/.test(trig.textContent)) return; // 이미 날짜가 있으면 건드리지 않음
    todayBusy = true;
    try {
      const d = new Date(), want = `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}`;
      const ko = `${d.getFullYear()}년 ${d.getMonth() + 1}월 ${d.getDate()}일`;
      const todayBtn = () => Array.from(document.querySelectorAll('button[class*="day_button"],.rdp-day_button,[role="gridcell"] button')).find(b => {
        const n = (b.getAttribute('aria-label') || '');
        return isVisible(b) && (/^오늘/.test(n) || n.includes(ko));
      });
      click(trig);
      const b = await waitFor(todayBtn, 2000);
      if (!b) { log('진료일 자동 선택: 달력의 오늘 날짜를 찾지 못함'); return; }
      click(b);
      const ok = await waitFor(() => digits(trig.textContent) === want, 1500);
      if (!ok) log('진료일 자동 선택: 오늘 날짜가 들어가지 않음 · 직접 선택해 주세요');
    } finally { todayBusy = false; }
  }

  // ---------------- 실행 ----------------
  const S = { items: [], running: false, stop: false, log: [], fileName: '', setDone: true, note: '' };
  function log(msg) { S.log.unshift(`[${nowHM()}] ${msg}`); if (S.log.length > 300) S.log.pop(); render(); }

  async function run(lookOnly) {
    if (S.running || !S.items.length) return;
    if (!readTable()) { alert('건생포인트 차감 관리장 표를 찾지 못했어요. 화면이 다 열린 뒤 다시 눌러 주세요.'); return; }
    const nDone = S.setDone ? S.items.filter(i => /성공/.test(i.result || '')).length : 0;
    if (!lookOnly && !confirm(`${S.items.length}건의 메모에 잔여금을 입력합니다.` + (nDone ? `\n(그중 정보마당 차감 성공 ${nDone}건은 차감 여부를 '완료'로 변경)` : '') + '\n진행할까요?')) return;
    S.running = true; S.stop = false;
    let ok = 0, fail = 0;
    log(lookOnly ? '🔍 찾기만 테스트 시작 (메모는 안 바꿈)' : '▶ 메모 입력 시작');
    for (const it of S.items) {
      if (S.stop) { log('■ 중지'); break; }
      const label = `${it.name}(${it.date8.slice(0, 4)}.${it.date8.slice(4, 6)}.${it.date8.slice(6)})`;
      try {
        const m = await locate(it);
        if (m.length === 0) { fail++; log(`✖ ${label} → 관리장에서 찾지 못함`); continue; }
        if (m.length > 1) { fail++; log(`✖ ${label} → 같은 진료일·이름·생년월일 ${m.length}건 · 직접 확인 필요`); continue; }
        if (lookOnly) {
          ok++;
          const memo = composeMemo(m[0].memo, it.remain);
          const willDone = S.setDone && /성공/.test(it.result || '');
          log(`✔ ${label} 찾음 → 메모 "${memo == null ? '(20자 초과, 건너뜀)' : memo}"${willDone ? ' + 차감 여부 완료' : ''} 예정${m[0].memo ? ` (지금: "${m[0].memo}")` : ''}`);
          continue;
        }
        const r = await editMemo(m[0], it);
        if (r.ok) { if (remember(it.name, m[0].birthText, it.date8, it.remain)) saveCache(); }
        if (r.ok) { ok++; log(`✔ ${label} → 메모 "${r.memo}"${r.msg ? ' · ' + r.msg : ''}`); }
        else { fail++; log(`✖ ${label} → ${r.msg}`); }
        await sleep(400);
      } catch (e) { fail++; log(`✖ ${label} → 오류: ${e.message}`); }
    }
    await clearSearch();
    S.running = false;
    log(`${lookOnly ? '🔍 찾기만 테스트 끝' : '✔ 끝'}: 성공 ${ok} · 실패 ${fail}`);
  }

  // ---------------- 화면 창 ----------------
  function render() {
    const p = document.getElementById('wc-remain-panel');
    if (!p) return;
    const st = p.querySelector('#wr-status');
    st.innerHTML = S.items.length
      ? `메모 넣을 대상 <b>${S.items.length}</b>건` + (S.running ? '<br>▶ 진행 중…' : '')
      : S.note ? S.note : '정보마당 자동 차감 <b>결과 파일</b>이나 <b>잔여 포인트 조회 결과</b>를 넣어 주세요.';
    p.querySelector('#wr-run').disabled = S.running || !S.items.length;
    const pick = p.querySelector('#wr-pick');
    pick.textContent = S.fileName ? `📂 ${S.fileName} (다시 선택)` : '📂 결과 파일 선택 (CSV·엑셀)';
    pick.style.opacity = S.running ? '.5' : '1'; pick.style.pointerEvents = S.running ? 'none' : '';
    p.querySelector('#wr-stop').disabled = !S.running;
    p.querySelector('#wr-log').textContent = S.log.join('\n');
  }
  function makePanel() {
    if (document.getElementById('wc-remain-panel')) return;
    const p = document.createElement('div');
    p.id = 'wc-remain-panel';
    p.innerHTML = `
      <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:6px">
        <b style="font-size:14px">🐵 잔여금 메모 입력</b>
        <button id="wr-min" title="접기/펴기" style="border:0;background:none;cursor:pointer;font-size:16px;padding:0 4px">－</button>
      </div>
      <div id="wr-body">
        <input type="file" id="wr-file" accept=".csv,.xlsx,.xls" style="display:none">
        <label for="wr-file" id="wr-pick" style="display:flex;align-items:center;justify-content:center;gap:6px;width:100%;box-sizing:border-box;padding:9px 10px;border:2px dashed #e8620c;border-radius:8px;background:#fff7f0;color:#c4500a;font-size:13px;font-weight:700;cursor:pointer">📂 결과 파일 선택 (CSV·엑셀)</label>
        <div id="wr-status" style="margin:8px 0;font-size:12px;line-height:1.6"></div>
        <label style="display:flex;align-items:center;gap:4px;font-size:12px;margin-bottom:6px;cursor:pointer"><input type="checkbox" id="wr-done" checked> 차감 성공 건은 차감 여부 '완료'로 변경</label>
        <div style="display:flex;gap:4px;flex-wrap:wrap">
          <button id="wr-run" data-main="1">메모 입력 시작</button>
          <button id="wr-stop">중지</button>
        </div>
        <pre id="wr-log" style="margin-top:8px;max-height:220px;overflow:auto;background:#f6f6f6;padding:6px;font-size:11px;white-space:pre-wrap"></pre>
      </div>`;
    p.style.cssText = 'position:fixed;bottom:44px;right:12px;width:330px;z-index:2147483000;background:#fff;border:2px solid #e8620c;border-radius:10px;padding:12px;box-shadow:0 6px 20px rgba(0,0,0,.2);font-family:"Malgun Gothic",sans-serif;color:#222';
    for (const b of p.querySelectorAll('#wr-body button')) b.style.cssText = 'font-size:12px;padding:5px 8px;border:1px solid ' + (b.dataset.main ? '#e8620c' : '#bbb') + ';border-radius:6px;cursor:pointer;background:' + (b.dataset.main ? '#e8620c;color:#fff' : '#fff');
    document.body.appendChild(p);

    p.querySelector('#wr-min').onclick = () => { const b = p.querySelector('#wr-body'); const hide = b.style.display !== 'none'; b.style.display = hide ? 'none' : ''; p.querySelector('#wr-min').textContent = hide ? '＋' : '－'; };
    p.querySelector('#wr-file').addEventListener('change', async e => {
      const f = e.target.files[0]; if (!f) return;
      try {
        const raw = await readRows(f);
        const lk = importLookup(raw);
        if (lk) {
          S.items = []; S.fileName = f.name;
          S.note = `잔여 포인트 조회 결과 <b>${lk.n}</b>명 저장 완료<br>관리장 메모 칸과 차감 내역 추가 창에 주황색으로 보여요` + (lk.skip ? ` · 조회 안 된 ${lk.skip}명 제외` : '');
          log(`조회 결과 불러옴: ${f.name} · 잔여금 ${lk.n}명 저장${lk.skip ? ` (조회 안 된 ${lk.skip}명 제외)` : ''} · 메모는 바꾸지 않음`);
        } else {
          S.items = buildItems(raw); S.fileName = f.name; S.note = '';
          log(`파일 불러옴: ${f.name} · 잔여 포인트 있는 ${S.items.length}건`);
          S.items.forEach(it => log(`  · ${it.name} ${it.date8} → 잔여금${it.remain}원${it.result ? ` (${it.result})` : ''}`));
        }
      } catch (err) { S.items = []; S.fileName = ''; alert('파일을 읽지 못했어요: ' + err.message); }
      e.target.value = '';   // 같은 파일을 다시 골라도 읽히게
      render();
    });
    p.querySelector('#wr-done').onchange = e => { S.setDone = e.target.checked; };
    p.querySelector('#wr-run').onclick = () => run(false);
    p.querySelector('#wr-stop').onclick = () => { S.stop = true; };
    render();
  }

  // 웰체크는 화면 이동 시 새로고침이 없으므로 주소를 계속 확인해서 관리장 화면에서만 창을 보여줌
  setInterval(() => {
    if (!document.body) return;
    const on = PAGE_RE.test(location.pathname);
    const p = document.getElementById('wc-remain-panel');
    if (on && !p) makePanel();
    else if (p) p.style.display = on ? '' : 'none';
    if (on) { try { injectStyle(); updateTableHints(); updateDialogHint(); autoToday(); } catch (e) {} }
    else { const t = document.getElementById('wr-dlg-hint'); if (t) t.remove(); }
  }, 800);
})();
