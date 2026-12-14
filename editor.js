// Sửa trực tiếp bài trên trang + tự lưu trong trình duyệt + xuất file Word (.docx) theo định dạng của bài
(function () {
  const page = document.getElementById('page'), st = document.getElementById('st');
  const KEY = 'tracuu-baitongquan-v1';
  const ORIG = page.innerHTML;
  const $ = (id) => document.getElementById(id);
  const say = (t) => { st.textContent = t; };
  const store = {
    get() { try { return localStorage.getItem(KEY); } catch (e) { return null; } },
    set(v) { try { localStorage.setItem(KEY, v); return true; } catch (e) { return false; } },
    del() { try { localStorage.removeItem(KEY); } catch (e) {} },
  };
  const BUILD = window.BUILD || '';
  // ===== Lưu THEO TỪNG ĐOẠN =====
  // Mỗi đoạn/ô bảng có mã data-k cố định (băm nội dung lúc dựng). Chỉ những đoạn bạn sửa được lưu lại (mã -> HTML mới).
  // Khi Claude cập nhật bài, các đoạn bạn sửa được ÁP LẠI tự động lên bản mới; đoạn nào Claude cũng đã sửa (mã đổi)
  // thì được báo là "chưa khớp" để bạn xem, không bị mất.
  // Nơi lưu: mở qua MoTrangTraCuu.bat -> thư mục BanSua của dự án; mở trực tiếp file -> bộ nhớ trình duyệt.
  const SERVER = /^https?:$/.test(location.protocol);
  const KEY2 = 'tracuu-baitongquan-doan-v2';
  let missing = {};
  function applyPatches(P) {
    let n = 0;
    Object.entries(P || {}).forEach(([k, h]) => {
      const els = [...page.querySelectorAll(`[data-k="${k}"]`)];
      if (!els.length) { missing[k] = h; return; }
      const tpl = document.createElement('template'); tpl.innerHTML = h;
      els[0].replaceWith(...tpl.content.childNodes); els.slice(1).forEach((e) => e.remove()); n++;
    });
    return n;
  }
  // ===== Tự gắn liên kết cho trích dẫn BẠN TỰ GÕ (chữ xanh) =====
  // Liên kết trích dẫn được tạo lúc Claude dựng trang; trích dẫn bạn gõ thêm trên trang thì được nhận diện ở đây:
  // dạng "Tác giả et al., 2026" / "A & B, 2024" trong ngoặc, hoặc "Tác giả et al. (2026)" / "A và B (2024)" trong câu.
  // Nguồn khớp theo danh sách tài liệu của bài; đoạn tô vàng lấy từ lần trích dẫn gần nghĩa nhất của cùng nguồn.
  const CITES = (() => {
    const M = window.META; if (!M) return null;
    const L = [];
    Object.entries(M.src).forEach(([sid, m]) => {
      const c = (m.cite || '').replace(/‐/g, '-'), mm = c.match(/^(.*), (\d{4}[a-z]?|k\.n\.)$/);
      L.push([c, sid]);
      if (mm) { L.push([`${mm[1]} (${mm[2]})`, sid]); if (mm[1].includes(' & ')) L.push([`${mm[1].replace(' & ', ' và ')} (${mm[2]})`, sid]); }
    });
    L.sort((a, b) => b[0].length - a[0].length);
    const re = new RegExp(L.map(([t]) => t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|'), 'g');
    return { re, map: Object.fromEntries(L) };
  })();
  const words = (t) => new Set((t || '').toLowerCase().split(/[^\p{L}\p{N}]+/u).filter((w) => w.length > 2));
  function bestOcc(sid, text) {
    const W = words(text); let best = null, bs = -1;
    Object.entries(window.META.occ).forEach(([id, o]) => {
      if (o.src !== sid) return;
      let s = 0; words(o.sentence).forEach((w) => { if (W.has(w)) s++; });
      if (s > bs) { bs = s; best = id; }
    });
    return best;
  }
  // Danh mục bảng / hình trên trang: lập lại từ chú thích hiện có (kể cả chú thích bạn đã sửa), bỏ chữ gạch ngang
  function refreshLists() {
    const lists = { bang: page.querySelector('.field[data-field="bang"]'), hinh: page.querySelector('.field[data-field="hinh"]') };
    if (!lists.bang && !lists.hinh) return;
    const items = { bang: [], hinh: [] };
    page.querySelectorAll('section[data-sec="body"] p.cap').forEach((c, i) => {
      const x = c.cloneNode(true); x.querySelectorAll('s.rm').forEach((s) => s.remove());
      const txt = x.textContent.replace(/\s+/g, ' ').trim(); if (!txt) return;
      if (!c.id) c.id = 'capx' + i;
      const kind = /^Hình/i.test(txt) ? 'hinh' : /^Bảng/i.test(txt) ? 'bang' : null; if (!kind) return;
      const a = document.createElement('a'); a.className = 'lof'; a.href = '#' + c.id; a.textContent = txt; items[kind].push(a);
    });
    Object.entries(lists).forEach(([k, el]) => { if (el && items[k].length) el.replaceChildren(...items[k]); });
  }
  function autoLink(root) {
    if (!CITES) return 0;
    let n = 0;
    (root || page).querySelectorAll('.ue').forEach((ue) => {
      const tw = document.createTreeWalker(ue, NodeFilter.SHOW_TEXT), nodes = [];
      while (tw.nextNode()) if (!tw.currentNode.parentElement.closest('a, s, .rm')) nodes.push(tw.currentNode);
      nodes.forEach((tn) => {
        const t = tn.nodeValue; CITES.re.lastIndex = 0;
        if (!CITES.re.test(t)) return;
        const ctx = (ue.closest('[data-k]') || ue).textContent, frag = document.createDocumentFragment();
        let last = 0; CITES.re.lastIndex = 0; let m;
        while ((m = CITES.re.exec(t))) {
          const sid = CITES.map[m[0]], oc = bestOcc(sid, ctx); if (!oc) continue;
          frag.append(t.slice(last, m.index));
          const a = document.createElement('a'); a.className = 'cite'; a.href = '#'; a.dataset.src = sid; a.dataset.occ = oc; a.textContent = m[0];
          frag.append(a); last = m.index + m[0].length; n++;
        }
        if (!last) return;
        frag.append(t.slice(last)); tn.replaceWith(frag);
      });
    });
    return n;
  }
  function collect() {
    const G = snapshot(), P = {};
    Object.keys(ORIGK).forEach((k) => { const g = G[k] || ''; if (g !== ORIGK[k]) P[k] = g; });
    return Object.assign({}, missing, P);
  }
  // ảnh chụp chuẩn hóa của bài: mã đoạn -> HTML (bỏ các lớp chỉ dùng để hiển thị)
  function snapshot() {
    const c = page.cloneNode(true);
    c.querySelectorAll('.flash').forEach((e) => e.classList.remove('flash'));
    c.querySelectorAll('a.cite.active').forEach((e) => e.classList.remove('active'));
    c.querySelectorAll('[class=""]').forEach((e) => e.removeAttribute('class'));
    const G = {};
    c.querySelectorAll('[data-k]').forEach((el) => { if (!el.parentElement.closest('[data-k]')) G[el.dataset.k] = (G[el.dataset.k] || '') + el.outerHTML; });
    // đoạn mới bạn tạo bằng Enter mà trình duyệt không chép mã -> gắn vào đoạn đứng trước nó
    c.querySelectorAll('section').forEach((sec) => {
      let lastK = null;
      [...sec.children].forEach((el) => {
        if (el.dataset && el.dataset.k) { lastK = el.dataset.k; return; }
        if (el.matches('.tw, .field, hr.pb') || !lastK) return;
        G[lastK] = (G[lastK] || '') + el.outerHTML;
      });
    });
    return G;
  }
  const ORIGK = snapshot();
  // ----- Bản online trên GitHub Pages: lưu phần sửa vào file BanSua/edits.json của chính kho GitHub -----
  const GH = !!window.ONLINE && /\.github\.io$/.test(location.hostname);
  const GH_OWNER = GH ? location.hostname.split('.')[0] : '', GH_REPO = GH ? (location.pathname.split('/')[1] || `${GH_OWNER}.github.io`) : '';
  const GH_URL = `https://api.github.com/repos/${GH_OWNER}/${GH_REPO}/contents/BanSua/edits.json`;
  const TKEY = 'tracuu-gh-token';
  const ghToken = () => { try { return localStorage.getItem(TKEY) || ''; } catch (e) { return ''; } };
  let ghSha = null;
  const b64e = (s) => btoa(unescape(encodeURIComponent(s)));
  const b64d = (s) => decodeURIComponent(escape(atob(s.replace(/\s/g, ''))));
  async function ghGet() {
    const h = { Accept: 'application/vnd.github+json' }; if (ghToken()) h.Authorization = 'Bearer ' + ghToken();
    const r = await fetch(GH_URL + '?ref=main&t=' + Date.now(), { headers: h, cache: 'no-store' });
    if (r.status === 404) { ghSha = null; return {}; }
    if (!r.ok) throw new Error('GitHub ' + r.status);
    const j = await r.json(); ghSha = j.sha; return JSON.parse(b64d(j.content));
  }
  async function ghPut(body, retry = true) {
    const r = await fetch(GH_URL, { method: 'PUT', headers: { Accept: 'application/vnd.github+json', Authorization: 'Bearer ' + ghToken(), 'Content-Type': 'application/json' },
      body: JSON.stringify({ message: 'Cập nhật phần sửa trên trang (' + new Date().toLocaleString('vi-VN') + ')', content: b64e(body), branch: 'main', ...(ghSha ? { sha: ghSha } : {}) }) });
    if ((r.status === 409 || r.status === 422) && retry) { await ghGet().catch(() => {}); return ghPut(body, false); }
    if (!r.ok) throw new Error('GitHub ' + r.status);
    ghSha = (await r.json()).content.sha; return true;
  }
  async function loadPatches() {
    if (GH) { try { return (await ghGet()).patches || {}; } catch (e) { say('Không đọc được phần sửa trên GitHub (' + e.message + ') – dùng bản trong trình duyệt'); } }
    if (SERVER && !GH) { try { const r = await fetch('api/edits', { cache: 'no-store' }); if (r.ok) { const j = await r.json(); return j.patches || {}; } } catch (e) {} }
    try { return (JSON.parse(localStorage.getItem(KEY2) || 'null') || {}).patches || {}; } catch (e) { return {}; }
  }
  async function writePatches(P) {
    const body = JSON.stringify({ build: BUILD, savedAt: new Date().toISOString(), patches: P }, null, 1);
    try { localStorage.setItem(KEY2, body); } catch (e) {}   // luôn giữ một bản nháp trong trình duyệt
    if (GH) {
      if (!ghToken()) return 'browser-notoken';
      try { await ghPut(body); return 'github'; } catch (e) { return 'browser-ghfail:' + e.message; }
    }
    if (SERVER) { try { const r = await fetch('api/edits', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body }); if (r.ok) return 'server'; } catch (e) {} }
    return 'browser';
  }
  // nút kết nối GitHub (chỉ hiện trên bản online)
  const bGh = $('bGh');
  const labelGh = () => { if (bGh) bGh.textContent = ghToken() ? '🔗 Đã kết nối GitHub' : '🔑 Kết nối GitHub để lưu'; };
  if (bGh && GH) {
    bGh.style.display = ''; labelGh();
    bGh.onclick = () => {
      if (ghToken()) { if (confirm('Ngắt kết nối GitHub trên trình duyệt này? (xóa mã truy cập đã lưu)')) { localStorage.removeItem(TKEY); labelGh(); } return; }
      const t = prompt('Dán mã truy cập GitHub (fine-grained token, chỉ cấp quyền "Contents: Read and write" cho kho ' + GH_REPO + '). Mã chỉ được lưu trong trình duyệt này.');
      if (t && t.trim()) { localStorage.setItem(TKEY, t.trim()); labelGh(); save(); }
    };
  }
  // bản sửa kiểu cũ (lưu cả trang, trước khi có lưu theo đoạn): giữ để xem lại
  const OLDKEY = KEY + '-ban-sua-cu';
  try { const legacy = localStorage.getItem(KEY); if (legacy) { localStorage.setItem(OLDKEY, legacy.startsWith('{') ? legacy : JSON.stringify({ html: legacy })); localStorage.removeItem(KEY); } } catch (e) {}
  const getOld = () => { try { return JSON.parse(localStorage.getItem(OLDKEY) || 'null'); } catch (e) { return null; } };
  const ready = loadPatches().then((P) => {
    const n = applyPatches(P), m = Object.keys(missing).length;
    autoLink(); refreshLists();
    const where = GH ? 'kho GitHub' : SERVER ? 'thư mục BanSua của dự án' : 'bộ nhớ trình duyệt này';
    if (n || m) say(`Đã áp lại ${n} đoạn bạn sửa (lưu trong ${where})` + (m ? ` – ⚠ ${m} đoạn chưa khớp bản mới, bấm nút cam để xem` : ''));
    else say(GH ? (ghToken() ? 'Phần sửa sẽ tự lưu lên kho GitHub' : 'Bấm "🔑 Kết nối GitHub để lưu" để phần sửa được lưu lên kho GitHub')
      : SERVER ? 'Phần sửa sẽ tự lưu vào thư mục BanSua của dự án' : 'Đang mở trực tiếp file: phần sửa lưu trong trình duyệt. Mở qua MoTrangTraCuu.bat để lưu vào thư mục dự án.');
    showConflicts();
    if (typeof labelRed === 'function') labelRed();
  });
  if ($('bConf')) $('bConf').onclick = () => { const b = document.getElementById('conflicts'); if (b) { b.style.display = b.style.display === 'none' ? '' : 'none'; if (b.style.display === '') b.scrollIntoView({ block: 'start' }); } };
  function showConflicts() {
    let box = document.getElementById('conflicts'); const m = Object.keys(missing);
    const bC = $('bConf');
    if (bC) { bC.style.display = m.length ? '' : 'none'; bC.textContent = `⚠ ${m.length} đoạn bạn sửa chưa khớp bản mới`; }
    if (!m.length) { if (box) box.remove(); return; }
    if (!box) { box = document.createElement('div'); box.id = 'conflicts'; box.style.display = 'none'; page.parentElement.insertBefore(box, page); }
    box.innerHTML = '<p><b>Các đoạn bạn đã sửa nhưng Claude cũng đã sửa đoạn đó trong lần cập nhật mới</b> (nên không tự áp được). Bạn chép phần cần giữ vào đúng chỗ trong bài, rồi bấm “Đã xử lý” để bỏ đoạn khỏi danh sách.</p>' +
      m.map((k) => `<div class="cf"><div class="cfh">${missing[k] || '<i>(đoạn bị xóa)</i>'}</div><button data-k="${k}">Đã xử lý</button></div>`).join('');
    box.querySelectorAll('button[data-k]').forEach((b) => b.onclick = () => { delete missing[b.dataset.k]; save(); showConflicts(); });
  }
  // Nút nhảy qua từng chỗ chữ đỏ
  let redIdx = -1;
  // mỗi "chỗ thay đổi" = một cụm chữ đỏ (thêm) hoặc gạch ngang (bỏ); các cụm liền nhau tính là một chỗ
  const reds = () => {
    const all = [...page.querySelectorAll('span, s.rm')].filter((s) => (s.matches('s.rm') || /ff0000|208,\s*0,\s*0|255,\s*0,\s*0/i.test(s.getAttribute('style') || '')) && s.textContent.trim()
      && !(s.parentElement && s.parentElement.closest('span[style*="FF0000"], span[style*="ff0000"], s.rm')));
    return all.filter((s, i) => { const prev = all[i - 1]; if (!prev) return true; const gap = document.createRange(); gap.setStartAfter(prev); gap.setEndBefore(s); return gap.toString().trim().length > 0; });
  };
  const bRed = $('bRed');
  const labelRed = () => { const n = reds().length; bRed.textContent = n ? `🔴 Chữ đỏ tiếp theo (${redIdx + 1 > 0 ? redIdx + 1 : 0}/${n})` : '🔴 Không có chữ đỏ'; };
  if (bRed) {
    labelRed();
    bRed.onclick = () => {
      const R = reds(); if (!R.length) return;
      redIdx = (redIdx + 1) % R.length;
      const el = R[redIdx]; el.scrollIntoView({ block: 'center', behavior: 'smooth' });
      el.classList.remove('flash'); void el.offsetWidth; el.classList.add('flash');
      labelRed();
    };
  }
  const bOld = $('bOld');
  if (bOld) {
    let showingOld = false;
    bOld.style.display = getOld() ? '' : 'none';
    bOld.onclick = () => {
      const o = getOld(); if (!o) return;
      if (!showingOld) { page.innerHTML = o.html; showingOld = true; bOld.textContent = '↩ Về bản mới nhất'; say('Đang xem bản bạn sửa trước lần cập nhật gần nhất (chỉ để xem/tải Word; sửa tiếp sẽ ghi đè bản mới).'); }
      else { page.innerHTML = ORIG; showingOld = false; bOld.textContent = '🕘 Bản bạn sửa trước đó'; say('Đang xem bản mới nhất.'); }
    };
  }

  // ---------- chế độ sửa ----------
  let timer = null;
  function setEditing(on) {
    document.body.classList.toggle('editing', on);
    page.contentEditable = on ? 'true' : 'false';
    page.querySelectorAll('.field, hr.pb').forEach((x) => x.contentEditable = 'false');
    $('bEdit').classList.toggle('on', on);
    $('bEdit').textContent = on ? '✓ Xong' : '✎ Chỉnh sửa';
    ['bB', 'bI', 'bUndo'].forEach((id) => $(id).disabled = !on);
    try { document.execCommand('defaultParagraphSeparator', false, 'p'); } catch (e) {}
    if (on) { page.focus(); say('Đang sửa – thay đổi tự lưu. Ctrl + bấm trích dẫn để mở nguồn.'); }
    else { if (autoLink()) say('Đã gắn liên kết cho trích dẫn bạn gõ thêm'); refreshLists(); save(); }
  }
  async function save() {
    clearTimeout(timer);
    const P = collect(), where = await writePatches(P);
    const n = Object.keys(P).length, t = new Date().toLocaleTimeString('vi-VN');
    say(where === 'server' ? `Đã lưu ${n} đoạn sửa vào thư mục BanSua lúc ${t}`
      : where === 'github' ? `Đã lưu ${n} đoạn sửa lên kho GitHub lúc ${t}`
      : where === 'browser-notoken' ? `Đã lưu ${n} đoạn sửa trong trình duyệt – bấm "🔑 Kết nối GitHub" để lưu lên kho`
      : where.startsWith('browser-ghfail') ? `⚠ Chưa lưu được lên GitHub (${where.split(':')[1]}); đã giữ bản nháp trong trình duyệt lúc ${t}`
      : where === 'browser' ? `Đã lưu ${n} đoạn sửa trong trình duyệt lúc ${t}` : 'Không lưu được – hãy tải file Word để giữ bản sửa');
  }
  // Trên GitHub mỗi lần lưu là một commit, nên đợi 15 giây không gõ mới lưu (bấm "✓ Xong" thì lưu ngay)
  page.addEventListener('input', () => { clearTimeout(timer); timer = setTimeout(save, GH ? 15000 : 700); say(GH ? 'Đang sửa – sẽ lưu sau 15 giây không gõ' : 'Đang lưu…'); });
  // Chữ bạn gõ/dán thêm được bọc trong <span class="ue"> (màu xanh) để phân biệt với bản gốc và phần Claude sửa (màu đỏ)
  let busy = false;
  const escH = (t) => t.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  function insertUser(t) {
    busy = true;
    try {
      const sel = getSelection(); if (!sel.rangeCount) return;
      const n = sel.getRangeAt(0).startContainer;
      let host = n.nodeType === 3 ? n.parentElement : n;
      while (host && host !== page && !(host.tagName === 'SPAN' && /21,\s*101,\s*192|1565c0/i.test(host.getAttribute('style') || '') || (host.classList && host.classList.contains('ue')))) host = host.parentElement;
      if (host && host !== page && sel.isCollapsed) document.execCommand('insertText', false, t);
      else document.execCommand('insertHTML', false, '<span class="ue" style="color:#1565c0">' + escH(t).replace(/^ | $/g, ' ').replace(/\n/g, '<br>') + '</span>');
    } finally { busy = false; }
  }
  page.addEventListener('beforeinput', (e) => {
    if (busy || !document.body.classList.contains('editing')) return;
    if ((e.inputType === 'insertText' || e.inputType === 'insertReplacementText') && (e.data || (e.dataTransfer && e.dataTransfer.getData('text/plain')))) {
      e.preventDefault(); insertUser(e.data || e.dataTransfer.getData('text/plain'));
    }
  });
  page.addEventListener('paste', (e) => { // dán chữ thuần (màu xanh), tránh mang định dạng lạ vào bài
    if (!document.body.classList.contains('editing')) return;
    e.preventDefault();
    insertUser((e.clipboardData || window.clipboardData).getData('text/plain'));
  });
  $('bEdit').onclick = () => setEditing(!document.body.classList.contains('editing'));
  $('bB').onmousedown = (e) => { e.preventDefault(); document.execCommand('bold'); };
  $('bI').onmousedown = (e) => { e.preventDefault(); document.execCommand('italic'); };
  $('bUndo').onmousedown = (e) => { e.preventDefault(); document.execCommand('undo'); };
  $('bReset').onclick = () => {
    if (!confirm('Bỏ toàn bộ chỉnh sửa và quay về bản gốc? Thao tác này không hoàn tác được (trừ khi bạn đã tải file Word).')) return;
    missing = {}; page.innerHTML = ORIG; setEditing(false); showConflicts();
    writePatches({}).then(() => say('Đã khôi phục bản gốc (đã xóa các đoạn sửa đã lưu)'));
  };

  // ---------- xuất Word ----------
  $('bExport').onclick = async () => {
    if (!window.docx) { alert('Không tải được thư viện tạo file Word (lib/docx.iife.js).'); return; }
    const btn = $('bExport'); btn.disabled = true; say('Đang tạo file Word…');
    try {
      const blob = await buildDocx();
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      const d = new Date(), pad = (n) => String(n).padStart(2, '0');
      a.download = `BaiTongQuan_TinHieuPhiNgonNgu_${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}_${pad(d.getHours())}${pad(d.getMinutes())}.docx`;
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(a.href), 4000);
      let extra = '';
      if (SERVER) { try { const r = await fetch('api/docx', { method: 'POST', headers: { 'X-Filename': a.download }, body: blob }); if (r.ok) extra = ' (đã lưu thêm một bản vào thư mục BanSua của dự án)'; } catch (e) {} }
      say('Đã tạo ' + a.download + extra + ' – mở trong Word, chọn Yes khi được hỏi cập nhật mục lục');
    } catch (err) {
      console.error(err); alert('Lỗi khi tạo file Word: ' + err.message); say('Tạo file Word thất bại');
    } finally { btn.disabled = false; }
  };

  async function buildDocx() {
    const D = window.docx;
    const { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, Table, TableRow, TableCell, WidthType, ShadingType, BorderStyle,
      LevelFormat, PageBreak, Footer, PageNumber, TableOfContents, LineRuleType, ImageRun, PageBorderDisplay, PageBorderOffsetFrom, StyleLevel } = D;
    const FONT = 'Times New Roman', TEXT_W = 8504;
    const hex = (c) => { const m = String(c).match(/rgb\((\d+),\s*(\d+),\s*(\d+)/); return m ? [m[1], m[2], m[3]].map((x) => (+x).toString(16).padStart(2, '0')).join('').toUpperCase() : (String(c).startsWith('#') ? c.slice(1) : undefined); };

    // gom chữ + định dạng trong một nút
    function segs(node, f = {}, out = []) {
      node.childNodes.forEach((n) => {
        if (n.nodeType === 3) { const t = n.textContent.replace(/\s+/g, ' '); if (t) out.push({ t, f }); return; }
        if (n.nodeType !== 1) return;
        const tg = n.tagName;
        if (tg === 'BR') { out.push({ br: true }); return; }
        if (tg === 'IMG') { out.push({ img: n }); return; }
        const g = { ...f }, s = n.style || {};
        if (tg === 'B' || tg === 'STRONG' || s.fontWeight === 'bold' || +s.fontWeight >= 600) g.b = true;
        if (tg === 'I' || tg === 'EM' || s.fontStyle === 'italic') g.i = true;
        if (tg === 'U' || (s.textDecoration || '').includes('underline')) g.u = true;
        if (tg === 'S' || tg === 'DEL' || tg === 'STRIKE' || (s.textDecoration || '').includes('line-through')) { g.st = true; g.c = g.c || 'FF0000'; }
        if (s.color) g.c = hex(s.color);
        if (n.classList && n.classList.contains('ue')) g.c = '1565C0';
        if (n.dataset && n.dataset.sz) g.sz = +n.dataset.sz;
        segs(n, g, out);
      });
      return out;
    }
    function dataUrlBytes(u) {
      const b = atob(u.split(',')[1]); const a = new Uint8Array(b.length);
      for (let i = 0; i < b.length; i++) a[i] = b.charCodeAt(i); return a;
    }
    function runs(node, base = {}) {
      const S = segs(node);
      while (S.length && S[0].t !== undefined && !S[0].t.trim()) S.shift();
      if (S.length && S[0].t) S[0] = { ...S[0], t: S[0].t.replace(/^\s+/, '') };
      const L = S.length - 1; if (L >= 0 && S[L].t) S[L] = { ...S[L], t: S[L].t.replace(/\s+$/, '') };
      return S.map((s) => {
        if (s.br) return new TextRun({ break: 1 });
        if (s.img) {
          const im = s.img, w0 = im.naturalWidth || 600, h0 = im.naturalHeight || 300, w = Math.min(560, w0);
          const type = (im.src.match(/^data:image\/(\w+)/) || [])[1] || 'png';
          return new ImageRun({ type: type === 'jpeg' ? 'jpg' : type, data: dataUrlBytes(im.src), transformation: { width: w, height: Math.round(h0 * w / w0) } });
        }
        return new TextRun({ text: s.t, font: FONT, bold: s.f.b || base.bold || undefined, italics: s.f.i || base.italics || undefined,
          underline: s.f.u ? {} : undefined, strike: s.f.st || undefined, color: s.f.c && s.f.c !== '000000' ? s.f.c : undefined, size: s.f.sz || base.size });
      });
    }
    const border = { style: BorderStyle.SINGLE, size: 4, color: '7F7F7F' }, nb = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
    function table(el) {
      const plain = el.classList.contains('plain');
      const trs = [...el.querySelectorAll('tr')];
      const first = trs[0] ? [...trs[0].children] : [];
      const ws = first.map((c) => c.offsetWidth || 1), tot = ws.reduce((a, b) => a + b, 0) || 1;
      const widths = ws.map((w) => Math.max(300, Math.floor(TEXT_W * w / tot)));
      const ncol = widths.length, size = ncol >= 8 ? 17 : trs.length > 30 ? 18 : 22;
      const B = plain ? { top: nb, bottom: nb, left: nb, right: nb } : { top: border, bottom: border, left: border, right: border };
      return new Table({ width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: widths,
        rows: trs.map((tr, ri) => new TableRow({ tableHeader: ri === 0 && !plain, cantSplit: true,
          children: [...tr.children].map((td, ci) => new TableCell({ width: { size: widths[ci] || widths[widths.length - 1], type: WidthType.DXA }, borders: B,
            shading: td.tagName === 'TH' && !plain ? { type: ShadingType.CLEAR, fill: 'D9E2F3', color: 'auto' } : undefined,
            margins: { top: 40, bottom: 40, left: 80, right: 80 },
            children: [new Paragraph({ alignment: td.tagName === 'TH' ? AlignmentType.CENTER : AlignmentType.LEFT,
              spacing: { before: 0, after: 0, line: 260, lineRule: LineRuleType.AUTO },
              children: runs(td, { size, bold: td.tagName === 'TH' && !plain }) })] })) })) });
    }
    function para(el) {
      const tg = el.tagName, cls = el.classList, sa = el.dataset.sa !== undefined ? +el.dataset.sa : undefined;
      if (tg === 'HR') return new Paragraph({ children: [new PageBreak()] });
      if (tg === 'H1' && cls.contains('front')) return new Paragraph({ style: 'FrontTitle', children: runs(el) });
      if (tg === 'H1') return new Paragraph({ heading: HeadingLevel.HEADING_1, children: runs(el) });
      if (tg === 'H2') return new Paragraph({ heading: HeadingLevel.HEADING_2, children: runs(el) });
      if (tg === 'H3' || tg === 'H4') return new Paragraph({ heading: HeadingLevel.HEADING_3, children: runs(el) });
      const spacing = sa !== undefined ? { after: sa } : undefined;
      if (cls.contains('cap')) {
        const t = el.textContent.trim();
        return new Paragraph({ style: /^Bảng/.test(t) ? 'BangCaption' : 'HinhCaption', keepNext: /^Bảng/.test(t), children: runs(el, { bold: true }) });
      }
      if (cls.contains('li')) {
        const c = el.cloneNode(true); const tn = c.firstChild;
        if (tn && tn.nodeType === 3) tn.textContent = tn.textContent.replace(/^\s*-\s*/, '');
        return new Paragraph({ numbering: { reference: 'dash', level: 0 }, alignment: AlignmentType.JUSTIFIED, children: runs(c) });
      }
      if (cls.contains('ref')) return new Paragraph({ alignment: AlignmentType.LEFT, indent: { left: 567, hanging: 567 }, spacing: { after: 100 }, children: runs(el) });
      if (el.querySelector('img') && !el.textContent.trim()) return new Paragraph({ alignment: AlignmentType.CENTER, children: runs(el) });
      if (cls.contains('center')) return new Paragraph({ alignment: AlignmentType.CENTER, spacing, children: runs(el) });
      if (cls.contains('left') || el.dataset.left) return new Paragraph({ alignment: AlignmentType.LEFT, spacing, indent: el.dataset.left ? { left: +el.dataset.left } : undefined, children: runs(el, cls.contains('left') && el.closest('section[data-sec="body"]') && /^Ghi chú/.test(el.textContent.trim()) ? { italics: true, size: 22 } : {}) });
      return new Paragraph({ alignment: AlignmentType.JUSTIFIED, indent: { firstLine: 567 }, spacing, children: runs(el) });
    }
    function field(kind) {
      if (kind === 'toc') return new TableOfContents('Mục lục', { hyperlink: true, headingStyleRange: '1-3' });
      return new TableOfContents(kind === 'bang' ? 'Danh mục bảng' : 'Danh mục hình', { hyperlink: true, stylesWithLevels: [new StyleLevel(kind === 'bang' ? 'BangCaption' : 'HinhCaption', 1)] });
    }
    function convert(sec) {
      const out = [];
      if (!sec) return out;
      [...sec.children].forEach((el) => {
        if (el.classList.contains('tw')) { const t = el.querySelector('table'); if (t) out.push(table(t)); return; }
        if (el.tagName === 'TABLE') { out.push(table(el)); return; }
        if (el.classList.contains('field')) { out.push(field(el.dataset.field)); return; }
        if (el.tagName === 'DIV' && !el.classList.length) { [...el.children].forEach((c) => out.push(...convert({ children: [c] }))); return; }
        if (/^(P|H1|H2|H3|H4|HR|UL|OL|BLOCKQUOTE)$/.test(el.tagName)) {
          if (el.tagName === 'UL' || el.tagName === 'OL') { el.querySelectorAll('li').forEach((li) => out.push(new Paragraph({ numbering: { reference: 'dash', level: 0 }, alignment: AlignmentType.JUSTIFIED, children: runs(li) }))); return; }
          out.push(para(el));
        }
      });
      return out;
    }
    const q = (s) => page.querySelector(`section[data-sec="${s}"]`);
    const pageSz = { size: { width: 11906, height: 16838 }, margin: { top: 1417, bottom: 1417, left: 1984, right: 1417 } };
    const bline = { style: BorderStyle.SINGLE, size: 12, color: '000000', space: 24 };
    const coverPage = { ...pageSz, borders: { pageBorders: { display: PageBorderDisplay.ALL_PAGES, offsetFrom: PageBorderOffsetFrom.TEXT }, pageBorderTop: bline, pageBorderBottom: bline, pageBorderLeft: bline, pageBorderRight: bline } };
    const body = convert(q('body'));
    const doc = new Document({
      creator: 'Sinh viên', title: 'Tín hiệu phi ngôn ngữ của robot – tổng quan hệ thống',
      features: { updateFields: true },
      styles: {
        default: { document: { run: { font: FONT, size: 26 }, paragraph: { spacing: { line: 312, lineRule: LineRuleType.AUTO, before: 0, after: 120 } } } },
        paragraphStyles: [
          { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: FONT, size: 28, bold: true, color: '000000' }, paragraph: { alignment: AlignmentType.CENTER, spacing: { before: 0, after: 360 }, keepNext: true, outlineLevel: 0 } },
          { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: FONT, size: 26, bold: true, color: '000000' }, paragraph: { spacing: { before: 200, after: 100 }, keepNext: true, outlineLevel: 1 } },
          { id: 'Heading3', name: 'Heading 3', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: FONT, size: 26, bold: true, italics: true, color: '000000' }, paragraph: { spacing: { before: 160, after: 80 }, keepNext: true, outlineLevel: 2 } },
          { id: 'FrontTitle', name: 'FrontTitle', basedOn: 'Normal', next: 'Normal', run: { font: FONT, size: 28, bold: true }, paragraph: { alignment: AlignmentType.CENTER, spacing: { before: 0, after: 360 }, keepNext: true } },
          { id: 'BangCaption', name: 'BangCaption', basedOn: 'Normal', next: 'Normal', run: { font: FONT, size: 26, bold: true }, paragraph: { alignment: AlignmentType.CENTER, spacing: { before: 120, after: 60 }, keepNext: true } },
          { id: 'HinhCaption', name: 'HinhCaption', basedOn: 'Normal', next: 'Normal', run: { font: FONT, size: 26, bold: true }, paragraph: { alignment: AlignmentType.CENTER, spacing: { before: 60, after: 160 } } },
        ],
      },
      numbering: { config: [{ reference: 'dash', levels: [{ level: 0, format: LevelFormat.BULLET, text: '-', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 567, hanging: 283 } } } }] }] },
      sections: [
        { properties: { page: coverPage }, children: convert(q('cover')) },
        { properties: { page: pageSz }, children: convert(q('front')) },
        { properties: { page: { ...pageSz, pageNumbers: { start: 1 } } },
          footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 26 })] })] }) },
          children: body.length ? body : [new Paragraph('')] },
      ],
    });
    return Packer.toBlob(doc);
  }
})();
