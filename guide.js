'use strict';
// 商品呼出番号表利用ガイド。← 戻る＝来た画面へ（この画面から開いたら履歴で・ほかは番号表の画面）・↑ TOP＝本文のいちばん上（上の帯の左の端・いつも見える）。言葉（本文）はログインの後に窓口から受け取る（公開の画面に本文を置かない）。
//   0.2.13 から図の中身（図解の見本の字・写真の大きさと丸の位置）も窓口が節ごとに返し（figDef）、写真はログインの後に窓口から少しずつ受け取る（公開の画面に図の中身も写真も置かない）。
//   節 = { id, title, fig: 図の名前, figDef: 図の中身, steps: [{ h: 見出し, t: 補い }]（図の番号の丸 ①②… の説明・順番が番号）, items: [短い文] }
//   図の中身は、決まった形（下の figOf で数と種類を確かめる）の物だけを出す。形の違う物・無い物は図なしで言葉だけ出す。
//   図解は styles.css の部品（札・行の色・保存の印・ボタン）をそのまま使う＝色と名前は画面と同じ。窓口の文字は全部 textContent（HTML として入れない）。
//   型: 左に目次・右に本文・双方向に連動。目次を押した見出しは、自分でスクロールするまで優先する。
(function () {
  const CONFIG = window.APP_CONFIG || {};
  const IS_DEV = CONFIG.dev === true && /^(127\.0\.0\.1|localhost)$/.test(location.hostname);
  const GAS_URL = String(CONFIG.gasUrl || '');
  const OK = /^https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]+\/exec$/.test(GAS_URL) || (IS_DEV && GAS_URL === '/__gas');
  const own = (o, k) => typeof k === 'string' && Object.prototype.hasOwnProperty.call(o, k);
  const el = (t, c, x) => { const n = document.createElement(t); if (c) n.className = c; if (x !== undefined && x !== null) n.textContent = String(x); return n; };
  const status = document.getElementById('guide-status');
  const scroller = document.getElementById('guide-scroll');
  // ← 戻る: この番号表の画面から開いたなら履歴で戻る（開いていた画面・タブのまま）。ほかから直接開いたなら番号表の画面へ（リンクのまま）。↑ TOP: 本文のいちばん上へ
  document.getElementById('nav-back').addEventListener('click', (e) => { let same = false; try { same = document.referrer && new URL(document.referrer).origin === location.origin && history.length > 1; } catch { same = false; } if (same) { e.preventDefault(); history.back(); } });
  document.getElementById('nav-top').addEventListener('click', () => { scroller.scrollTop = 0; });

  // ------------------------------------------------------------ 図の中身（窓口の figDef・0.2.13）を、決まった形の物だけ受け取る
  //   flow＝矢印でつなぐ箱・cards＝並べるだけの箱（ui＝箱の上に置く画面の部品の見本 [種類, 字]）／forms＝販売形態ごとの色の見本 [販売形態, 一覧の行の印, 一覧の色の名前, 番号表・Excel の見本, 説明]／shot＝写真（大きさ・丸の位置・印）
  const NAME_RE = /^[a-z0-9-]{1,40}$/;
  const UI_KINDS = ['quiet', 'btn', 'tab', 'alert', 'sheettab', 'sheets', 'chip', 'sec', 'file', 'paper', 'save', 'saving', 'saveerr', 'cells', 'who', 'state', 'state-off'];
  const ROW_MARKS = ['f-reg', 'f-sale', 'f-new', 'f-both', 'f-cut', 'f-rest', 'f-off']; // 一覧の行の色（styles.css の .lr.f-*）
  const SHEET_LOOKS = ['', 'ink', 'fill', 'ink fill', 'cut', 'off'];                 // 番号表・Excel の見本（ink＝ピンクの字・fill＝水色のセル）
  const isStr = (v, max) => typeof v === 'string' && v.length <= max;
  const pct = (v) => typeof v === 'number' && Number.isFinite(v) && v >= 0 && v <= 100;
  const size = (v) => Number.isInteger(v) && v > 0 && v <= 4000;
  function figOf(name, d) {
    if (!NAME_RE.test(String(name || '')) || !d || typeof d !== 'object') return null;
    if (d.kind === 'flow' || d.kind === 'cards') {
      const ui = Array.isArray(d.ui) && d.ui.length <= 12 ? d.ui : null;
      return ui && ui.every((u) => Array.isArray(u) && UI_KINDS.indexOf(u[0]) >= 0 && isStr(u[1], 80)) ? { kind: d.kind, ui: ui.map((u) => [u[0], u[1]]) } : null;
    }
    if (d.kind === 'forms') {
      const rows = Array.isArray(d.rows) && d.rows.length && d.rows.length <= 12 ? d.rows : null;
      return rows && rows.every((r) => Array.isArray(r) && r.length === 5 && isStr(r[0], 40) && r[0] && ROW_MARKS.indexOf(r[1]) >= 0 && isStr(r[2], 40) && SHEET_LOOKS.indexOf(r[3]) >= 0 && isStr(r[4], 40))
        ? { kind: 'forms', rows: rows.map((r) => r.slice()), sheetOnly: d.sheetOnly === true } : null;
    }
    if (d.kind === 'shot') {
      if (!size(d.w) || !size(d.h) || !/^[0-9a-f]{8}$/.test(String(d.v)) || !isStr(d.alt, 200)) return null;
      const marks = Array.isArray(d.marks) && d.marks.length <= 20 ? d.marks : null;
      return marks && marks.every((m) => Array.isArray(m) && m.length === 6 && m.every(pct)) ? { kind: 'shot', name, w: d.w, h: d.h, v: d.v, alt: d.alt, marks: marks.map((m) => m.slice()) } : null;
    }
    return null;
  }

  // 画面の部品の見本（styles.css の部品をそのまま使う。押せない見本なので button にしない）
  function ui(kind, text) {
    const bar = (child) => { const b = el('span', 'gui-bar'); b.append(child); return b; };
    switch (kind) {
      case 'quiet': return bar(el('span', 'btn btn-quiet btn-small', text));
      case 'btn': return bar(el('span', 'btn', text));
      case 'tab': { const b = el('span', 'gui-bar gui-tabs'); b.append(el('span', 'is-active', text), el('span', '', '番号表'), el('span', '', '記録')); return b; }
      case 'alert': { const c = el('span', 'alert-chip is-zero'); c.textContent = text; return bar(c); }
      case 'sheettab': case 'sheets': { // sheettab＝その1枚だけ（選んだ形）・sheets＝4枚
        const b = el('span', 'gui-sheettabs');
        [['月間特売', 't-mon'], ['新規商品', 't-mon'], ['首都圏', 't-shu'], ['北関東', 't-kita'], ['焼き物', 't-yaki']].filter(([t]) => kind === 'sheets' || t === text).forEach(([t, c]) => b.append(el('span', c + (kind === 'sheettab' ? ' is-active' : ''), t)));
        return b;
      }
      case 'chip': { const c = el('span', 'chip', text); c.dataset.chip = text; return c; }
      case 'sec': return el('span', 'gui-sec', text);
      case 'file': { const b = el('span', 'gui-file'); b.append(el('i', '', 'X'), document.createTextNode(text)); return b; }
      case 'paper': { const b = el('span', 'gui-paper'); for (let i = 0; i < 5; i++) b.append(el('i')); return b; }
      case 'save': return bar(el('span', 'save-state', text));
      case 'saving': { const s = el('span', 'save-state'); s.append(el('span', 'spinner'), document.createTextNode(' ' + text)); return bar(s); }
      case 'saveerr': return bar(el('span', 'save-state is-error', text));
      case 'cells': { const b = el('span', 'gui-cells'); String(text).split('|').forEach((t) => b.append(el('span', '', t))); return b; }
      case 'who': return el('span', 'gui-who', text);
      case 'state': case 'state-off': { const b = el('span', 'gui-bar'); b.append(el('strong', '', '2026年11月'), el('span', 'gui-state' + (kind === 'state-off' ? ' is-off' : ''), text)); return b; } // 月と、店に見えるかどうか
      default: return el('span', '', text);
    }
  }
  function num(n) { const c = el('span', 'gnum', n); c.setAttribute('aria-hidden', 'true'); return c; }

  // 流れの箱（番号・部品の見本・見出し・補い）
  function flowFig(f, steps) {
    const box = el('div', f.kind === 'flow' ? 'gflow' : 'gflow gcards');
    const list = el('ol', 'gflow-list');
    steps.forEach((s, i) => {
      const li = el('li', 'gflow-step'); li.append(num(i + 1));
      const u = f.ui && f.ui[i]; if (u) { const w = el('span', 'gflow-ui'); w.setAttribute('aria-hidden', 'true'); w.append(ui(u[0], u[1])); li.append(w); }
      li.append(el('strong', '', s.h)); if (s.t) li.append(el('span', 'gflow-t', s.t));
      list.append(li);
    });
    box.append(list);
    return box;
  }
  // 販売形態と色の見本（一覧の行の色は styles.css の .lr.f-* をそのまま使う）
  function formsFig(f) {
    const wrap = el('div', 'gforms-wrap');
    const t = el('table', 'gforms');
    const head = el('tr'); (f.sheetOnly ? ['販売形態', '番号表・Excel の見え方'] : ['販売形態', '一覧（行の色）', '番号表・Excel']).forEach((h) => { const th = el('th', '', h); th.scope = 'col'; head.append(th); });
    const thead = el('thead'); thead.append(head); t.append(thead);
    const body = el('tbody');
    f.rows.forEach(([form, cls, colorName, sheet, sheetText]) => {
      const tr = el('tr');
      const c1 = el('td'); form.split('・').forEach((x) => { const c = el('span', 'chip', x); c.dataset.chip = x; c1.append(c); });
      const c2 = el('td'); const row = el('span', 'gm lr ' + cls); row.setAttribute('aria-hidden', 'true'); row.append(el('span', 'gm-call', '9001'), el('span', 'gm-name', '【見本】商品')); c2.append(row, el('span', 'gm-text', colorName));
      const c3 = el('td');
      if (sheet === 'off') c3.append(el('span', 'goff', sheetText));
      else if (sheet === 'cut') { c3.append(el('span', 'gui-sec', '≪カット商品≫'), el('span', 'gm-text', sheetText)); }
      else { const s = el('span', 'gsheet' + sheet.split(' ').filter(Boolean).map((k) => ' is-' + k).join(''), '【見本】商品'); s.setAttribute('aria-hidden', 'true'); c3.append(s, el('span', 'gm-text', sheetText)); }
      if (f.sheetOnly) tr.append(c1, c3); else tr.append(c1, c2, c3); body.append(tr);
    });
    t.append(body); wrap.append(t);
    return wrap;
  }
  // 写真＋番号の丸（丸の位置は％なので、どの大きさでもずれない）。丸か手順にさわると、同じ番号の枠が光る
  //   0.2.13: 写真は窓口から後で届く。枠の大きさ（w・h の比）を先に決めた仮の枠を置き、届いたら同じ大きさの写真に替える（ずれない）
  function shotFig(f) {
    const fig = el('figure', 'gshot'); fig.style.setProperty('--gw', f.w + 'px');
    const scroll = el('div', 'gshot-scroll');
    const frame = el('div', 'gshot-frame is-wait');
    const ph = el('div', 'gshot-ph'); ph.style.aspectRatio = f.w + ' / ' + f.h; ph.setAttribute('role', 'img'); ph.setAttribute('aria-label', f.alt); ph.setAttribute('aria-busy', 'true');
    frame.append(ph);
    holdShot(f, frame, ph); // 番号の丸と枠は、写真が出たときに置く（待つ間・読めないときは出さない）
    scroll.append(frame); fig.append(scroll);
    const cap = el('figcaption', 'gcap'); cap.append(el('span', '', '見本の写真（作り物のデータ）'));
    if (f.w > 640) {
      const z = el('button', 'btn btn-small gzoom', '大きく見る'); z.type = 'button'; z.setAttribute('aria-pressed', 'false');
      z.addEventListener('click', () => { const on = fig.classList.toggle('is-zoom'); z.textContent = on ? '画面の幅に戻す' : '大きく見る'; z.setAttribute('aria-pressed', String(on)); });
      cap.append(z);
    }
    fig.append(cap);
    return fig;
  }
  // ------------------------------------------------------------ 写真（0.2.13: ログインの後に窓口から受け取る・公開の画面に写真を置かない）
  //   近づいた節（上下 600px）の写真だけを、8 枚ずつ・同時に 2 本まで頼む。待つ間は枠の中にハチ（0.3 秒を超えたら部品が出す）・読めなければ枠の中に困り顔と「もう一度」。
  //   その端末で初めて開くとき（覚えた印が無いとき）は、上の写真 2 枚をガイドの返事に入れてもらう（imgFirst）＝最初に見える写真を、もう 1 往復待たせない。
  //   2 回目からは、この端末の覚え（Cache Storage・ログインの札の印つき）から出す＝窓口を呼ばない。ほかの札で覚えた物は使わずに消す。
  //   ログアウト・札の期限切れ・取り消しで覚えを消す（app.js も同じ名前を消す）。覚えが使えない端末は、ページを開いている間だけ覚える
  const IMG_CACHE = 'souzai-number-guide-img-v1'; // app.js の GUIDE_IMG_CACHE と同じ名前
  const IMG_BATCH = 8, IMG_LANES = 2, IMG_NEAR = '600px 0px';
  const B64_RE = /^[A-Za-z0-9+/]+={0,2}$/;
  const shots = new Map();   // 名前 → { f: 図の中身, state: ''｜'look'（覚えを見ている）｜'net'（窓口に頼んだ）｜'done'｜'err', url, frames: [{ frame, ph, host, wait }] }
  const memo = new Map();    // ページを開いている間の覚え（名前?v=印 → data: の URL）
  const secShot = new WeakMap(); // 節 → 写真の名前（見張る物）
  const queue = []; let lanes = 0; let sessTok = ''; let tagP = null; let io = null; let known = new Map(); // known＝いま受け取ったガイド全部の写真（名前 → 印）
  const imgStore = (() => { try { return window.isSecureContext && window.caches && typeof window.caches.open === 'function' ? window.caches : null; } catch { return null; } })();
  const imgKey = (n, v) => new URL('__guide-img/' + n + '?v=' + v, location.href).href;
  function tagOf() { // ログインの札の印（SHA-256 の頭 16 字）。札そのものは覚えに書かない
    if (!tagP) tagP = (async () => { try { if (!sessTok || !(window.crypto && crypto.subtle)) return ''; const d = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(sessTok)); return Array.from(new Uint8Array(d).slice(0, 8), (b) => b.toString(16).padStart(2, '0')).join(''); } catch { return ''; } })();
    return tagP;
  }
  // 上の写真をガイドの返事に入れてもらうか（imgFirst）: この端末の覚えに、いまの札で写真を入れた印（札の期限の時刻＝札そのものではない）が無いときだけ頼む
  const IMG_FIRST = 2, IMG_MARK = 'souzai-number-gimg-e'; // app.js の GUIDE_IMG_MARK も同じ印を消す
  const sessE = () => { try { const o = JSON.parse(localStorage.getItem('souzai-number-session-v1') || 'null'); return o && o.e ? String(o.e) : ''; } catch { return ''; } };
  const marked = () => { try { return !!imgStore && !!sessE() && localStorage.getItem(IMG_MARK) === sessE(); } catch { return false; } };
  function dropImgCache() { memo.clear(); try { localStorage.removeItem(IMG_MARK); } catch { /* 読めない端末 */ } if (imgStore) imgStore.delete(IMG_CACHE).catch(() => { /* 次に開いたとき */ }); }
  async function readStore(n, v) {
    const k = n + '?v=' + v; if (memo.has(k)) return memo.get(k);
    if (!imgStore) return '';
    try {
      const tag = await tagOf(); if (!tag) return '';
      const c = await imgStore.open(IMG_CACHE); const r = await c.match(imgKey(n, v)); if (!r) return '';
      const b = r.headers.get('X-Guide-Tag') === tag ? await r.text() : '';
      if (!B64_RE.test(b)) { await c.delete(imgKey(n, v)); return ''; } // ほかの札で覚えた物・壊れた物は使わずに消す
      const url = 'data:image/png;base64,' + b; memo.set(k, url); return url;
    } catch { return ''; }
  }
  function writeStore(n, v, b) {
    memo.set(n + '?v=' + v, 'data:image/png;base64,' + b);
    if (!imgStore) return;
    const e = sessE();
    (async () => { try { const tag = await tagOf(); if (!tag) return; const c = await imgStore.open(IMG_CACHE); await c.put(imgKey(n, v), new Response(b, { headers: { 'Content-Type': 'text/plain', 'X-Guide-Tag': tag } })); if (e && e === sessE()) localStorage.setItem(IMG_MARK, e); } catch { /* 覚えなくても見られる */ } })();
  }
  async function sweepStore() { // 本文を出した後に、ほかの札・古い印・もう無い写真の覚えを消す
    if (!imgStore) return;
    try {
      const tag = await tagOf(); const c = await imgStore.open(IMG_CACHE);
      for (const req of await c.keys()) {
        const u = new URL(req.url); const n = u.pathname.split('/').pop(); const r = await c.match(req);
        if (!tag || known.get(n) !== u.searchParams.get('v') || !r || r.headers.get('X-Guide-Tag') !== tag) await c.delete(req);
      }
    } catch { /* 次に開いたとき */ }
  }
  function holdShot(f, frame, ph) {
    let s = shots.get(f.name);
    if (!s || s.f.v !== f.v) { s = { f, state: '', url: '', frames: [] }; shots.set(f.name, s); }
    const host = el('div', 'gwait'); ph.append(host);
    s.frames.push({ frame, ph, host, wait: null, near: false, painted: false });
    if (s.state === 'err') s.state = ''; // 前に読めなかった写真は、近づいたらもう一度頼む
  }
  // 近づいた節: 届いている写真は出す（遠い節の写真は描かない＝開く・切り替えを重くしない）・待っている写真は枠の中にハチ・まだの写真は頼む
  function nearShots(names) {
    const want = [];
    names.forEach((n) => {
      const s = shots.get(n); if (!s) return;
      s.frames.forEach((fr) => { fr.near = true; });
      if (s.state === 'done') s.frames.forEach((fr) => paintShot(s, fr)); else if (s.state === 'net') s.frames.forEach(waitShot); else if (!s.state) want.push(n);
    });
    if (want.length) wantShots(want);
  }
  function paintShot(s, fr) {
    if (!fr.near || fr.painted) return;
    fr.painted = true; if (fr.wait) { fr.wait.end(); fr.wait = null; }
    const img = el('img'); img.alt = s.f.alt; img.width = s.f.w; img.height = s.f.h; img.decoding = 'async'; img.src = s.url;
    fr.ph.replaceWith(img); fr.frame.classList.remove('is-wait', 'is-err');
    (s.f.marks || []).forEach((m, i) => {
      const n = String(i + 1);
      const b = el('span', 'gbox'); b.dataset.n = n; b.style.left = m[2] + '%'; b.style.top = m[3] + '%'; b.style.width = m[4] + '%'; b.style.height = m[5] + '%';
      const k = num(n); k.classList.add('gmark'); k.dataset.n = n; k.style.left = m[0] + '%'; k.style.top = m[1] + '%';
      fr.frame.append(b, k);
    });
  }
  function waitShot(fr) { if (fr.near && !fr.wait && MB) fr.wait = MB.wait(fr.host, { text: '写真を読み込んでいます…', place: 'inline' }); }
  function failShot(s, msg, retry) {
    s.state = 'err';
    s.frames.forEach((fr) => {
      if (fr.wait) { fr.wait.end(); fr.wait = null; }
      fr.host.replaceChildren(); fr.ph.style.aspectRatio = ''; fr.frame.classList.add('is-err'); fr.ph.removeAttribute('aria-busy');
      const again = () => { s.frames.forEach((x) => { x.host.replaceChildren(); x.ph.style.aspectRatio = s.f.w + ' / ' + s.f.h; x.frame.classList.remove('is-err'); x.ph.setAttribute('aria-busy', 'true'); }); s.state = ''; wantShots([s.f.name]); };
      if (MB) MB.error(fr.host, { title: '写真を読み込めませんでした', text: msg, retryLabel: 'もう一度', onRetry: retry ? again : undefined, size: 's48', place: 'inline' });
      else fr.host.append(el('p', 'gs-text', msg));
    });
  }
  function doneShot(s, url) { s.state = 'done'; s.url = url; s.frames.forEach((fr) => paintShot(s, fr)); }
  // 頼む: まず覚えを見て、無い物だけを窓口へ（1 回の見張りで近づいた分を 1 本にまとめる）
  function wantShots(names) {
    const list = names.map((n) => shots.get(n)).filter((s) => s && !s.state);
    if (!list.length) return;
    list.forEach((s) => { s.state = 'look'; });
    Promise.all(list.map((s) => readStore(s.f.name, s.f.v))).then((urls) => {
      list.forEach((s, i) => { if (s.state !== 'look') return; if (urls[i]) doneShot(s, urls[i]); else { s.state = 'net'; queue.push(s.f.name); s.frames.forEach(waitShot); } });
      pumpShots();
    });
  }
  function pumpShots() {
    while (lanes < IMG_LANES && queue.length) { const batch = queue.splice(0, IMG_BATCH); lanes++; fetchShots(batch).finally(() => { lanes--; pumpShots(); }); }
  }
  async function fetchShots(names) {
    const ctl = typeof AbortController === 'function' ? new AbortController() : null; let gaveUp = false;
    const timer = ctl ? window.setTimeout(() => { gaveUp = true; ctl.abort(); }, GIVEUP_MS) : 0;
    let out = null;
    try {
      const res = await fetch(GAS_URL, { method: 'POST', cache: 'no-store', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ action: 'getGuideImages', data: { names }, session: sessTok }), signal: ctl ? ctl.signal : undefined });
      out = await res.json();
    } catch {
      names.forEach((n) => failShot(shots.get(n), gaveUp ? '30 秒たっても返事がありません。通信を確かめて、もう一度お試しください。' : '通信できませんでした。通信を確かめて、もう一度お試しください。', true));
      return;
    } finally { window.clearTimeout(timer); }
    if (!out || out.ok !== true) {
      const code = out && out.code; if (code === 'SESSION') dropImgCache(); // 札の期限切れ・取り消し＝覚えも消す
      names.forEach((n) => failShot(shots.get(n), String((out && out.message) || '読めませんでした。'), code !== 'SESSION' && code !== 'DENIED'));
      return;
    }
    const d = out.data || {}; const imgs = d.images && typeof d.images === 'object' ? d.images : {}; const vs = d.v && typeof d.v === 'object' ? d.v : {};
    names.forEach((n) => {
      const s = shots.get(n); const b = own(imgs, n) ? imgs[n] : '';
      if (typeof b !== 'string' || b.length > 200000 || !B64_RE.test(b) || !own(vs, n) || vs[n] !== s.f.v) { failShot(s, '写真を読めませんでした。もう一度お試しください。', true); return; }
      writeStore(n, s.f.v, b); doneShot(s, memo.get(n + '?v=' + s.f.v));
    });
  }
  // 見張る: 写真のある節が近づいたら頼む（節の箱を見張る＝画面の外の節の中身は描いていないため）
  function watchShots() {
    const secs = [...document.querySelectorAll('.guide-section')].filter((s) => secShot.has(s));
    if (typeof IntersectionObserver !== 'function') { nearShots(secs.map((s) => secShot.get(s))); return; }
    io = new IntersectionObserver((entries) => {
      const near = entries.filter((e) => e.isIntersecting).map((e) => { io.unobserve(e.target); return secShot.get(e.target); });
      if (near.length) nearShots(near);
    }, { root: scroller, rootMargin: IMG_NEAR });
    secs.forEach((s) => io.observe(s));
  }
  function resetShots() { if (io) { io.disconnect(); io = null; } shots.forEach((s) => { s.frames.forEach((fr) => { if (fr.wait) fr.wait.end(); }); s.frames = []; }); }
  function stepList(steps) {
    const ol = el('ol', 'gsteps');
    steps.forEach((s, i) => { const li = el('li'); li.dataset.n = String(i + 1); li.append(num(i + 1), el('strong', '', s.h)); if (s.t) li.append(el('span', 'gstep-t', s.t)); ol.append(li); });
    return ol;
  }
  function linkHot(sec) {
    const set = (n) => sec.querySelectorAll('[data-n]').forEach((x) => x.classList.toggle('is-hot', x.dataset.n === n));
    sec.addEventListener('mouseover', (e) => { const t = e.target.closest('[data-n]'); set(t ? t.dataset.n : ''); });
    sec.addEventListener('mouseleave', () => set(''));
    sec.addEventListener('click', (e) => { const t = e.target.closest('.gmark, .gsteps li'); if (t) set(t.dataset.n); });
  }

  // ------------------------------------------------------------ 目次と本文の連動
  let pinned = '';
  const toc = document.getElementById('guide-toc');
  const narrow = window.matchMedia('(max-width: 760px)');
  const topGap = () => (narrow.matches ? toc.offsetHeight : 0); // スマホでは目次の帯が上に残る分
  function setCurrent(id) {
    document.querySelectorAll('#guide-toc a').forEach((a) => {
      const on = a.dataset.id === id; a.classList.toggle('is-current', on);
      if (on) { a.setAttribute('aria-current', 'true'); if (toc.scrollWidth > toc.clientWidth + 1) toc.scrollLeft = a.offsetLeft - (toc.clientWidth - a.offsetWidth) / 2; } else a.removeAttribute('aria-current');
    });
  }
  function spy() {
    if (pinned) { setCurrent(pinned); return; }
    const secs = [...document.querySelectorAll('.guide-section')]; if (!secs.length) return;
    const top = scroller.getBoundingClientRect().top + topGap() + 40; let cur = secs[0];
    secs.forEach((s) => { if (s.getBoundingClientRect().top <= top) cur = s; });
    if (scroller.scrollTop + scroller.clientHeight >= scroller.scrollHeight - 2) cur = secs[secs.length - 1];
    setCurrent(cur.id.replace('g-', ''));
  }
  // 画面の外の節は描いていない（大きさが仮）ので、着いてから描いた分のずれを、少し後に直して着地させる（自分で送ったらやめる）
  function jump(id) {
    const s = document.getElementById('g-' + id); if (!s) return;
    pinned = id; setCurrent(id);
    const land = () => { const d = s.getBoundingClientRect().top - scroller.getBoundingClientRect().top - topGap() - 8; if (Math.abs(d) > 1) scroller.scrollTop += d; };
    land(); [60, 180, 400].forEach((ms) => window.setTimeout(() => { if (pinned === id) land(); }, ms));
    s.classList.remove('is-landing'); void s.offsetWidth; s.classList.add('is-landing');
  }
  ['wheel', 'touchstart', 'keydown', 'mousedown'].forEach((ev) => scroller.addEventListener(ev, () => { pinned = ''; }, { passive: true }));
  scroller.addEventListener('scroll', spy, { passive: true });
  // 印刷のときは、まだ頼んでいない写真も頼む（届いた物から入る）
  window.addEventListener('beforeprint', () => nearShots([...shots.keys()]));

  const textList = (a) => (Array.isArray(a) ? a.filter((x) => typeof x === 'string' && x) : []);
  const stepsOf = (a) => (Array.isArray(a) ? a.filter((s) => s && typeof s.h === 'string').map((s) => ({ h: s.h, t: typeof s.t === 'string' ? s.t : '' })) : []);
  // だれ向けのガイド（BY・本部向け／店舗主任向け。PO 2026-11-07）。本部と PO には両方を1往復で返す（切り替えで窓口を呼ばない）・店には店舗主任向けだけ
  const FOR_KEYS = ['hq', 'store'];
  let guides = [];
  function wantFor() { const v = new URLSearchParams(location.search).get('for'); return FOR_KEYS.indexOf(v) >= 0 ? v : ''; }
  function paintFor(key) {
    const bar = document.getElementById('guide-for'); bar.replaceChildren();
    bar.hidden = guides.length < 2;
    guides.forEach((g) => {
      const b = el('button', 'gfor' + (g.key === key ? ' is-on' : ''), g.label); b.type = 'button'; b.setAttribute('role', 'tab'); b.setAttribute('aria-selected', String(g.key === key));
      b.addEventListener('click', () => { if (g.key === key) return; show(g.key); try { const u = new URL(location.href); u.searchParams.set('for', g.key); history.replaceState(null, '', u); } catch { /* 印は無くても見られる */ } });
      bar.append(b);
    });
  }
  function show(key) {
    const g = guides.find((x) => x.key === key) || guides[0]; if (!g) return;
    paintFor(g.key);
    resetShots(); toc.replaceChildren(); document.getElementById('guide-content').replaceChildren(); pinned = ''; scroller.scrollTop = 0;
    render(g); watchShots();
  }
  // 待つ間のハチの絵（節 bee）: 言葉は窓口が返す（0.2.12 から）。画面の側は、絵を選ぶ所（部品 mitsubachi.js）と図 flow-bee だけ。部品が読めない端末では節ごと出さない
  const MB = window.Mitsubachi || null;
  function beeFig() { const box = el('div', 'gbee'); MB.picker(box, { label: '待つ間のハチの絵を選ぶ' }); return box; }
  const CREDIT = '生成物の作成にAIを利用しています。'; // 社内の生成AI利用ガイドライン 6.(4) の明示。ガイドのいちばん最後に小さく1行（字と置き場はハブ 50_operations\rule_genai_label_on_outputs.md・PO 2026-11-25）
  function render(g) {
    document.title = String(g.title || document.title);
    const sections = (Array.isArray(g.sections) ? g.sections : []).filter((s) => s && (s.id !== 'bee' || MB));
    const box = document.getElementById('guide-content');
    sections.forEach((s, si) => {
      const id = String(s.id || '').replace(/[^a-z0-9-]/gi, ''); if (!id) return;
      const a = el('a', '', s.title); a.href = '#g-' + id; a.dataset.id = id; a.addEventListener('click', (e) => { e.preventDefault(); jump(id); }); toc.append(a);
      // 0.2.9: 最初の画面の2節は、すぐ描く（content-visibility の仮の高さのまま測られて、1枚目の図が下へずれて見えることがあった＝ガイドを切り替えた直後）
      const sec = el('section', 'guide-section' + (si < 2 ? ' is-first' : '')); sec.id = 'g-' + id; sec.append(el('h2', '', s.title));
      const steps = stepsOf(s.steps), fig = figOf(s.fig, s.figDef);
      if (fig && fig.kind === 'shot') secShot.set(sec, fig.name);
      if (id === 'bee') sec.append(beeFig());
      if (fig && (fig.kind === 'flow' || fig.kind === 'cards')) sec.append(flowFig(fig, steps));
      else if (fig && fig.kind === 'forms') { sec.append(formsFig(fig)); if (steps.length) sec.append(stepList(steps)); }
      else if (fig && fig.kind === 'shot') { const pair = el('div', 'gpair' + (fig.w <= 640 || (fig.w <= 1000 && fig.w / fig.h < 1.6) ? ' is-side' : '')); pair.append(shotFig(fig)); if (steps.length) pair.append(stepList(steps)); sec.append(pair); linkHot(sec); }
      else if (steps.length) sec.append(stepList(steps));
      const items = textList(s.items);
      if (items.length) { const ul = el('ul', 'gnotes'); items.forEach((t) => ul.append(el('li', '', t))); sec.append(ul); }
      box.append(sec);
    });
    box.append(el('p', 'guide-credit', CREDIT)); // 0.2.9: いちばん最後にクレジットとして小さく（どちら向けのガイドにも）
    status.hidden = true; document.getElementById('guide-root').hidden = false; spy(); setTocGap();
  }
  // 表の見出しを、上に残る目次の帯（狭い幅）の下に残す（帯の高さは決め打ちせず測る）
  function setTocGap() { document.documentElement.style.setProperty('--gtoc-h', topGap() + 'px'); }
  window.addEventListener('resize', setTocGap, { passive: true });
  function session() { try { const o = JSON.parse(localStorage.getItem('souzai-number-session-v1') || 'null'); return o && o.t && Date.now() < o.e ? o.t : ''; } catch { return ''; } }
  const say = (...nodes) => { const p = el('p', 'gs-text'); p.append(...nodes); status.replaceChildren(p); }; // 字だけの知らせ（真ん中に・guide.css の .gs-text）
  function askLogin(msg) { say(msg + ' ', Object.assign(el('a', '', '画面でログインする'), { href: 'index.html' })); }
  // 待ち（0.3 秒を超えたらハチと字・8 秒で「時間がかかっています」）・30 秒で止める・通信や混雑はハチの困り顔と「もう一度」（0.2.7・番号表の画面と同じ決まり）
  //   置き場は本文の場所の真ん中（0.2.10: 真ん中に寄せる箱は部品 0.3.2 が #guide-status の中に作る。#guide-status は本文の高さいっぱい＝guide.css）
  const GIVEUP_MS = 30000;
  function retryCard(msg) {
    status.replaceChildren();
    if (!MB) { say(msg + '開き直してください。'); return; }
    MB.error(status, { title: '利用ガイドを読み込めませんでした', text: msg, retryLabel: 'もう一度', onRetry: () => { status.replaceChildren(); start(); }, size: 's64' });
  }
  async function start() {
    if (!OK) { say('窓口の設定が終わると、ガイドを表示します。'); return; }
    const s = session(); if (!s) { dropImgCache(); askLogin('ログインすると、ガイドを表示します。'); return; } // ログアウト・期限切れ＝写真の覚えも消す
    if (s !== sessTok) { sessTok = s; tagP = null; }
    status.replaceChildren(); status.hidden = false;
    const wait = MB ? MB.wait(status, { text: '利用ガイドを読み込んでいます…' }) : null;
    if (!wait) say('読み込んでいます…');
    const ctl = typeof AbortController === 'function' ? new AbortController() : null; let gaveUp = false;
    const timer = ctl ? window.setTimeout(() => { gaveUp = true; ctl.abort(); }, GIVEUP_MS) : 0;
    let out = null;
    try {
      const res = await fetch(GAS_URL, { method: 'POST', cache: 'no-store', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ action: 'getGuide', data: marked() ? {} : Object.assign({ imgFirst: IMG_FIRST }, wantFor() ? { imgFor: wantFor() } : {}), session: s }), signal: ctl ? ctl.signal : undefined });
      out = await res.json();
    } catch {
      if (wait) wait.end();
      retryCard(gaveUp ? '30 秒たっても返事がありません。通信を確かめて、もう一度お試しください。' : '通信できませんでした。通信を確かめて、もう一度お試しください。');
      return;
    } finally { window.clearTimeout(timer); }
    if (wait) wait.end();
    status.replaceChildren();
    if (!out || out.ok !== true) { if (out && out.code === 'BUSY') { retryCard(String(out.message || '混み合っています。')); return; } if (out && out.code === 'SESSION') dropImgCache(); askLogin(out && out.message ? out.message : '読めませんでした。'); return; }
    const d = out.data || {};
    guides = (Array.isArray(d.guides) ? d.guides : []).filter((g) => g && FOR_KEYS.indexOf(g.key) >= 0 && typeof g.label === 'string');
    if (!guides.length) { say('読めませんでした。開き直してください。'); return; }
    known = new Map(); guides.forEach((g) => (Array.isArray(g.sections) ? g.sections : []).forEach((x) => { const f = x && figOf(x.fig, x.figDef); if (f && f.kind === 'shot') known.set(f.name, f.v); }));
    // 上の写真（頼んだときだけ入っている）: 節の図の中身の印と合い、base64 の形の物だけ、描く前に覚えに入れる（＝窓口へ頼まない）
    const imgs = d.images && typeof d.images === 'object' ? d.images : {}, iv = d.imgV && typeof d.imgV === 'object' ? d.imgV : {};
    known.forEach((v, n) => { const b = own(imgs, n) ? imgs[n] : ''; if (typeof b === 'string' && b && b.length <= 200000 && B64_RE.test(b) && own(iv, n) && iv[n] === v) writeStore(n, v, b); });
    show(wantFor() || guides[0].key);
    window.setTimeout(sweepStore, 2000); // 古い覚えの片付けは、写真を出し終えた後に
  }
  window.addEventListener('DOMContentLoaded', start);
})();
