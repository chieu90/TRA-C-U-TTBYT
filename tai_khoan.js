// Nút tài khoản trên mọi trang: tên + vai trò, đổi mật khẩu, quản trị (admin), đăng xuất.
// Ẩn các tab người dùng không có quyền. Việc chặn thật nằm ở middleware.js (máy chủ).
(() => {
  const TAB_OF = { '/goi-thau': 'goi-thau', '/bao-gia': 'bao-gia', '/co-so-y-te': 'co-so-y-te', '/trung-thau': 'trung-thau',
    '/duong-huyet': 'duong-huyet', '/tong-quan': 'trung-thau', '/so-sanh': 'so-sanh', '/so-sanh-duong-huyet': 'so-sanh' };
  const css = `.acct{position:relative;margin-left:auto}.acct>button{display:flex;align-items:center;gap:8px;background:rgba(255,255,255,.16);color:#fff;
    border:1px solid rgba(255,255,255,.35);border-radius:10px;padding:7px 12px;font:inherit;font-size:14px;font-weight:500;cursor:pointer;white-space:nowrap}
    .acct .dot{background:#f97316;color:#fff;border-radius:999px;font-size:11px;padding:1px 6px;font-weight:700}
    .acct .menu{display:none;position:absolute;right:0;top:calc(100% + 6px);min-width:220px;background:var(--surface,#fff);color:var(--text,#14213d);
    border-radius:12px;box-shadow:0 8px 30px rgba(16,35,70,.18);padding:6px;z-index:80}.acct.open .menu{display:block}
    .acct .who{padding:8px 10px;border-bottom:1px solid var(--line,#e2e8f0);margin-bottom:4px;font-size:13px}.acct .who small{display:block;color:var(--muted,#5b6b82)}
    .acct .menu a,.acct .menu button{display:flex;justify-content:space-between;width:100%;text-align:left;padding:9px 10px;border:0;background:none;
    color:inherit;font:inherit;font-size:14px;border-radius:8px;text-decoration:none;cursor:pointer}.acct .menu a:hover,.acct .menu button:hover{background:var(--line-2,#eef2f7)}
    .acct-toast{position:fixed;left:50%;top:16px;transform:translateX(-50%);background:#14213d;color:#fff;padding:10px 16px;border-radius:10px;font-size:14px;z-index:90}`;
  const ICON = {
    '/goi-thau': '<path d="M4 6h16M4 12h16M4 18h10"/>',
    '/bao-gia': '<path d="M20 12 12 20 4 12V4h8z"/><circle cx="8.5" cy="8.5" r="1.5"/>',
    '/co-so-y-te': '<path d="M4 21V5l8-3 8 3v16M9 21v-5h6v5M12 7v4M10 9h4"/>',
    '/trung-thau': '<path d="M4 20V10M10 20V4M16 20v-7M22 20H2"/>',
    '/duong-huyet': '<path d="M12 3s6 6.5 6 11a6 6 0 0 1-12 0c0-4.5 6-11 6-11z"/>',
    '/cong-viec': '<path d="M9 11l3 3 8-8"/><path d="M20 12v7a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h9"/>',
    '/so-sanh': '<path d="M8 3v18M16 3v18M3 8h5M16 16h5"/>',
    '/trang-chu': '<path d="M3 11 12 4l9 7"/><path d="M5 10v10h14V10"/><path d="M10 20v-6h4v6"/>',
    '/': '<circle cx="11" cy="11" r="7"/><path d="m21 21-4.3-4.3"/>',
  };
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const toast = t => { const d = document.createElement('div'); d.className = 'acct-toast'; d.textContent = t; document.body.appendChild(d); setTimeout(() => d.remove(), 4000); };

  // ---- thanh menu dọc bên trái trên mọi trang (yêu cầu 03/12/2026: vào web mở thẳng Tổng quan, các tab xếp dọc) ----
  // máy tính (>= 900px): luôn hiện; điện thoại: nút "Menu" ở thanh trên mở/đóng
  const SI = {
  'tong-quan': `<rect x="6" y="8" width="52" height="48" rx="7" fill="#0b5cad"/><rect x="14" y="34" width="7" height="14" rx="2" fill="#8cc0f5"/><rect x="25" y="26" width="7" height="22" rx="2" fill="#fff"/><rect x="36" y="30" width="7" height="18" rx="2" fill="#8cc0f5"/><path d="M14 24l11-7 10 5 13-8" stroke="#f2b705" stroke-width="4" fill="none" stroke-linecap="round" stroke-linejoin="round"/><circle cx="48" cy="14" r="4" fill="#f2b705"/>`,
  'goi-thau': `<rect x="14" y="8" width="32" height="42" rx="4" fill="#8b5cf6"/><path d="M22 14h22l8 8v34a4 4 0 0 1-4 4H22a4 4 0 0 1-4-4V18a4 4 0 0 1 4-4z" fill="#f97316"/><path d="M44 14v8h8z" fill="#fdba74"/><rect x="25" y="32" width="20" height="4" rx="2" fill="#fff"/><rect x="25" y="41" width="14" height="4" rx="2" fill="#fff"/>`,
  'bao-gia': `<path d="M8 30V12a4 4 0 0 1 4-4h18l26 26-22 22z" fill="#14b8a6"/><circle cx="20" cy="20" r="5" fill="#fff"/><circle cx="44" cy="44" r="13" fill="#fbbf24" fill-opacity=".92"/><path d="M44 37v14M40 40.5c0-1.6 1.8-2.5 4-2.5s4 .9 4 2.5-1.8 2.3-4 2.7-4 1.1-4 2.8 1.8 2.5 4 2.5 4-.9 4-2.5" stroke="#92400e" stroke-width="2.4" fill="none" stroke-linecap="round"/>`,
  'co-so-y-te': `<path d="M10 56V22l22-12 22 12v34z" fill="#0e7490"/><rect x="18" y="30" width="28" height="26" fill="#22d3ee" fill-opacity=".85"/><path d="M28 18h8v6h6v8h-6v6h-8v-6h-6v-8h6z" fill="#f43f5e"/><rect x="27" y="44" width="10" height="12" fill="#0e7490"/>`,
  'trung-thau': `<path d="M18 8h28v14a14 14 0 0 1-28 0z" fill="#fbbf24"/><path d="M18 12H8v4a10 10 0 0 0 10 10M46 12h10v4a10 10 0 0 1-10 10" stroke="#f59e0b" stroke-width="4" fill="none"/><rect x="28" y="34" width="8" height="10" fill="#f59e0b"/><rect x="16" y="44" width="32" height="12" rx="3" fill="#8b5cf6"/><path d="m32 14 2.4 4.8 5.3.8-3.9 3.7.9 5.3-4.7-2.5-4.7 2.5.9-5.3-3.9-3.7 5.3-.8z" fill="#fff"/>`,
  'duong-huyet': `<path d="M30 6s18 18 18 31a18 18 0 0 1-36 0C12 24 30 6 30 6z" fill="#f43f5e"/><path d="M26 40h7l3-7 4 14 3-7h11" stroke="#14b8a6" stroke-width="5" fill="none" stroke-linecap="round" stroke-linejoin="round"/><circle cx="23" cy="30" r="4" fill="#fff" fill-opacity=".55"/>`,
  'so-sanh': `<rect x="8" y="22" width="20" height="34" rx="4" fill="#3b82f6"/><rect x="36" y="10" width="20" height="46" rx="4" fill="#f97316" fill-opacity=".9"/><path d="M14 40h8M42 30h8M42 40h8" stroke="#fff" stroke-width="4" stroke-linecap="round"/><path d="M22 14h12m0 0-4-4m4 4-4 4" stroke="#8b5cf6" stroke-width="4" fill="none" stroke-linecap="round" stroke-linejoin="round"/>`,
  'cong-viec': `<rect x="12" y="10" width="36" height="46" rx="5" fill="#8b5cf6"/><rect x="22" y="6" width="16" height="9" rx="3" fill="#fbbf24"/><rect x="18" y="20" width="24" height="30" rx="2" fill="#ede9fe"/><path d="m26 37 8 8 18-20" stroke="#14b8a6" stroke-width="7" fill="none" stroke-linecap="round" stroke-linejoin="round"/>`,
  'quan-tri': `<path d="M32 6 52 13v15c0 13-8.5 23-20 28-11.5-5-20-15-20-28V13z" fill="#0b5cad"/><circle cx="32" cy="27" r="7" fill="#fbbf24"/><path d="M19 46c2.5-6.5 7.3-10 13-10s10.5 3.5 13 10" fill="#22d3ee"/>`,
  'tra-cuu': `<rect x="8" y="10" width="30" height="30" rx="5" fill="#f97316"/><rect x="14" y="18" width="18" height="4" rx="2" fill="#fff"/><rect x="14" y="26" width="12" height="4" rx="2" fill="#fff"/><circle cx="38" cy="38" r="13" fill="#3b82f6" fill-opacity=".9"/><circle cx="38" cy="38" r="7" fill="#fff"/><path d="m47.5 47.5 8 8" stroke="#1e3a8a" stroke-width="6" stroke-linecap="round"/>`,
  'hop-dong': `<path d="M14 8h26l10 10v38H14z" fill="#14b8a6"/><path d="M40 8v10h10z" fill="#99f6e4"/><rect x="20" y="24" width="20" height="3.5" rx="1.7" fill="#fff"/><rect x="20" y="32" width="14" height="3.5" rx="1.7" fill="#fff"/><path d="M26 50c4-8 6 2 10-4s6 1 10-2" stroke="#8b5cf6" stroke-width="4" fill="none" stroke-linecap="round"/><circle cx="48" cy="46" r="8" fill="#f43f5e" fill-opacity=".9"/>`,
};
  const APPS = [
    { id: 'tong-quan', tab: 'trung-thau', ten: 'Tổng quan sản phẩm', href: '/tong-quan' },
    { id: 'goi-thau', ten: 'Gói thầu', href: '/goi-thau' },
    { id: 'bao-gia', ten: 'Báo giá', href: '/bao-gia' },
    { id: 'co-so-y-te', ten: 'Cơ sở y tế', href: '/co-so-y-te' },
    { id: 'trung-thau', ten: 'KQ Test', href: '/trung-thau' },
    { id: 'duong-huyet', ten: 'KQ Đường huyết', href: '/duong-huyet' },
    { id: 'so-sanh', ten: `So sánh ${new Date().getFullYear() - 1}–${new Date().getFullYear()}`, href: '/so-sanh', also: ['/so-sanh-duong-huyet'] },
    { id: 'cong-viec', ten: 'Công việc', href: '/cong-viec', luon: true },
    { id: 'quan-tri', ten: 'Quản trị', href: '/quan-tri', admin: true },
  ];
  const sbCss = `body{transition:padding .2s}
    .sb{position:fixed;left:0;top:0;bottom:0;width:224px;z-index:75;background:#0f2a47;color:#c9d8ea;display:flex;flex-direction:column;
      padding:18px 12px;overflow-y:auto;font-family:"Be Vietnam Pro",system-ui,sans-serif;box-sizing:border-box}
    .sb .sb-brand{display:flex;align-items:center;gap:10px;padding:2px 8px 18px;margin-bottom:10px;border-bottom:1px solid rgba(255,255,255,.1);
      color:#fff;font-weight:700;font-size:15px;text-decoration:none}
    .sb .sb-brand i{width:34px;height:34px;border-radius:10px;background:linear-gradient(135deg,#0e9f9a,#14b8a6);display:grid;place-items:center;flex:none}
    .sb a.sb-i{display:flex;align-items:center;gap:12px;padding:9px 10px;margin:2px 0;border-radius:10px;color:inherit;text-decoration:none;
      font-size:14.5px;line-height:1.25;position:relative}
    .sb a.sb-i:hover{background:rgba(255,255,255,.07);color:#fff}
    .sb a.sb-i.on{background:rgba(20,184,166,.18);color:#fff;font-weight:600}
    .sb a.sb-i.on::before{content:"";position:absolute;left:-12px;top:8px;bottom:8px;width:4px;border-radius:0 4px 4px 0;background:#14b8a6}
    .sb a.sb-i svg{width:28px;height:28px;flex:none;background:#fff;border-radius:8px;padding:3px;box-sizing:border-box}
    .sb a.sb-i b{margin-left:auto;background:#e11d48;color:#fff;border-radius:999px;font-size:11px;padding:1px 7px}
    .sb-bg{display:none}
    .nav a[href="/trang-chu"]{display:none!important}
    .sb-menu{display:none;align-items:center;gap:7px}
    @media (min-width:900px){body{padding-left:224px}}
    @media (max-width:899px){
      .sb{transform:translateX(-100%);transition:transform .2s;box-shadow:0 0 30px rgba(0,0,0,.3)}
      .sb.open{transform:none}
      .sb-bg.open{display:block;position:fixed;inset:0;background:rgba(10,20,35,.45);z-index:74}
      .sb-menu{display:inline-flex}}
    @media print{.sb,.sb-bg{display:none}body{padding-left:0}}`;
  const here = location.pathname.replace(/\.html$/, '').replace(/\/$/, '') || '/';
  function veMenu(u, cho) {
    const tabs = u ? u.tabs : APPS.map(a => a.tab || a.id);
    const ds = APPS.filter(a => a.admin ? u && u.vai_tro === 'admin' : a.luon || tabs.includes(a.tab || a.id));
    let sb = document.querySelector('.sb');
    if (!sb) {
      const st = document.createElement('style'); st.textContent = sbCss; document.head.appendChild(st);
      sb = document.createElement('aside'); sb.className = 'sb notranslate'; sb.setAttribute('translate', 'no'); sb.setAttribute('aria-label', 'Menu');
      const bg = document.createElement('div'); bg.className = 'sb-bg';
      document.body.prepend(bg); document.body.prepend(sb);
      bg.onclick = () => { sb.classList.remove('open'); bg.classList.remove('open'); };
      // điện thoại: nút Menu ở chỗ nút "Trang chủ" cũ
      const nav = document.querySelector('.nav');
      if (nav) { const b = document.createElement('a'); b.href = '#'; b.className = 'sb-menu';
        b.innerHTML = '<svg class="ic" width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M4 6h16M4 12h16M4 18h16"/></svg>Menu';
        b.onclick = e => { e.preventDefault(); sb.classList.add('open'); bg.classList.add('open'); }; nav.prepend(b); }
    }
    sb.innerHTML = `<a class="sb-brand" href="/tong-quan"><i><svg width="18" height="18" viewBox="0 0 32 32"><path d="M13 7h6v6h6v6h-6v6h-6v-6H7v-6h6z" fill="#fff"/></svg></i>Muasamcong ADC</a>` +
      ds.map(a => `<a class="sb-i${a.href === here || (a.also || []).includes(here) ? ' on' : ''}" href="${a.href}"${a.href === here ? ' aria-current="page"' : ''}>` +
        `<svg viewBox="0 0 64 64" aria-hidden="true">${SI[a.id]}</svg><span>${esc(a.ten)}</span>${a.id === 'quan-tri' && cho ? `<b>${cho}</b>` : ''}</a>`).join('');
  }
  if (here !== '/dang-nhap') veMenu(null, 0);
  async function post(action, data) {
    const r = await fetch('/api/auth?action=' + action, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(data || {}) });
    const d = await r.json().catch(() => ({})); if (!r.ok) throw new Error(d.loi || 'Lỗi'); return d;
  }
  fetch('/api/auth?action=toi', { cache: 'no-store' }).then(async r => {
    if (r.status === 503) return;                       // chưa bật đăng nhập
    if (r.status === 401) { location.replace('/dang-nhap?tiep=' + encodeURIComponent(location.pathname + location.search)); return; }
    if (!r.ok) return;
    const { tai_khoan: u, cho_duyet: cho } = await r.json();
    veMenu(u, cho);
    const tab = TAB_OF[location.pathname.replace(/\.html$/, '')];
    if (tab && !u.tabs.includes(tab)) { location.replace('/'); return; }  // vai trò vừa bị đổi
    document.querySelectorAll('.nav a, .tabbar a').forEach(a => {
      const t = TAB_OF[a.getAttribute('href')]; if (t && !u.tabs.includes(t)) a.remove();
    });
    // tab Công việc: mọi tài khoản đã đăng nhập đều có (chỉ thấy gói phân cho mình)
    const nav = document.querySelector('.nav');
    if (nav && !nav.querySelector('a[href="/cong-viec"]')) { const a = document.createElement('a'); a.href = '/cong-viec'; a.textContent = 'Công việc'; nav.appendChild(a); }
    // icon cho từng nút tab trên thanh trên cùng (cùng bộ icon với thanh tab dưới đáy trên điện thoại)
    if (nav && !nav.querySelector('a[href="/trang-chu"]')) { const a = document.createElement('a'); a.href = '/trang-chu'; a.textContent = 'Trang chủ'; nav.prepend(a); }
    // đã vào 1 tab thì thanh trên chỉ còn nút Trang chủ (chuyển tab qua lưới icon ở trang chủ) — yêu cầu 21/11/2026
    if (nav) nav.querySelectorAll('a:not([href="/trang-chu"])').forEach(a => a.remove());
    if (nav) {
      const st2 = document.createElement('style');
      st2.textContent = '.nav a{display:inline-flex;align-items:center;gap:7px}.nav a .ic{width:17px;height:17px;flex:none}';
      document.head.appendChild(st2);
      nav.querySelectorAll('a').forEach(a => {
        const p = ICON[a.getAttribute('href')]; if (!p || a.querySelector('.ic')) return;
        a.insertAdjacentHTML('afterbegin', `<svg class="ic" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${p}</svg>`);
      });
    }
    const tb = document.querySelector('.tabbar');
    if (tb && !tb.querySelector('a[href="/cong-viec"]')) { const a = document.createElement('a'); a.href = '/cong-viec';
      a.innerHTML = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M9 11l3 3 8-8"/><path d="M20 12v7a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h9"/></svg><span>Công việc</span>';
      tb.appendChild(a); }
    if (new URLSearchParams(location.search).get('khong-quyen')) toast('Tài khoản của bạn chưa được cấp quyền xem trang đó.');
    if (u.kq_nv && ['trung-thau', 'duong-huyet', 'so-sanh'].includes(tab)) {  // nhắc 1 lần mỗi phiên
      try { if (!sessionStorage.getItem('kq_nhac')) { toast(`Bạn đang xem kết quả các khách do ${u.kq_nv} phụ trách.`); sessionStorage.setItem('kq_nhac', '1'); } } catch (e) {}
    }
    const st = document.createElement('style'); st.textContent = css; document.head.appendChild(st);
    const box = document.createElement('div'); box.className = 'acct notranslate'; box.setAttribute('translate', 'no');
    box.innerHTML = `<button type="button" aria-haspopup="true">👤 ${esc(u.ten.split(' ').slice(-1)[0])}${cho ? `<span class="dot">${cho}</span>` : ''}</button>
      <div class="menu"><div class="who"><b>${esc(u.ten)}</b><small>${esc(u.email)} · ${esc(u.ten_vai_tro)}</small></div>
      ${u.vai_tro === 'admin' ? `<a href="/quan-tri">Quản trị tài khoản${cho ? `<span class="dot">${cho} chờ duyệt</span>` : ''}</a>` : ''}
      <button type="button" data-a="mk">Đổi mật khẩu</button><button type="button" data-a="out">Đăng xuất</button></div>`;
    (document.querySelector('.hero .top') || document.querySelector('.hero') || document.body).appendChild(box);
    box.querySelector(':scope > button').onclick = e => { e.stopPropagation(); box.classList.toggle('open'); };
    document.addEventListener('click', e => { if (!box.contains(e.target)) box.classList.remove('open'); });
    box.querySelector('[data-a=out]').onclick = async () => {
      await post('dang-xuat').catch(() => {});
      try { for (const k of await caches.keys()) await caches.delete(k); } catch (e) {}
      location.replace('/dang-nhap');
    };
    // nút Lên đầu trang + Trợ lý AI trên mọi trang (trang nào đã có thì tro-ly.js tự bỏ qua) — yêu cầu 23/11/2026
    if (!document.getElementById('toTop') || !document.getElementById('aiBtn')) {
      const sc = document.createElement('script'); sc.src = '/tro-ly.js'; sc.onload = () => window.TroLy && window.TroLy(u); document.body.appendChild(sc);
    }
    box.querySelector('[data-a=mk]').onclick = async () => {
      const cu = prompt('Mật khẩu hiện tại:'); if (!cu) return;
      const moi = prompt('Mật khẩu mới (tối thiểu 8 ký tự):'); if (!moi) return;
      try { await post('doi-mat-khau', { cu, moi }); toast('Đã đổi mật khẩu.'); } catch (e) { toast(e.message); }
    };
  }).catch(() => {});
})();
