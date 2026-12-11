// ==========================================
// WeM: ส่วนกลางที่ทุกหน้าใช้ร่วมกัน
// ใส่ใน <head> ต่อจาก Tailwind, SweetAlert และ wem-api.js:
//   <script src="js/wem-common.js"></script>
// ==========================================

// ---------- ธีม (สี navy/gold และฟอนต์ Sarabun) ----------
tailwind.config = {
  theme: {
    extend: {
      fontFamily: { sans: ['Sarabun', 'sans-serif'] },
      colors: { navy: { 800: '#1e3a8a', 900: '#0f172a' }, gold: { 400: '#fbbf24', 500: '#f59e0b' } }
    }
  }
};

// ---------- เรียก Google Apps Script ----------
const GAS_API_URL = "https://script.google.com/macros/s/AKfycbzps4XSEOdv9oCOAhiC8K5DAs-p29M9KFzhHEGebcS8W7kYUxaHzoVvKt3Xg9cRXkVU/exec";

// ส่งคำสั่งไป Apps Script แล้วคืนผลเป็นออบเจกต์ เช่น await wemApi({ action: 'getResearch', name })
// (token แนบให้อัตโนมัติโดย wem-api.js)
function wemApi(payload) {
  return fetch(GAS_API_URL, { method: 'POST', body: JSON.stringify(payload) }).then(r => r.json());
}

// ---------- กำลังโหลด: จุดเด้ง 3 จุด (ทอง-ทอง-กรมท่า) ใช้แบบเดียวกันทุกหน้า ----------
(function () {
  const style = document.createElement('style');
  style.textContent =
    '@keyframes wemDot{0%,80%,100%{transform:translateY(0);opacity:.35}40%{transform:translateY(-6px);opacity:1}}' +
    '.wem-dots{display:inline-flex;gap:6px;align-items:flex-end;height:20px;vertical-align:middle}' +
    '.wem-dots>span{width:10px;height:10px;border-radius:50%;background:#f59e0b;animation:wemDot 1s infinite}' +
    '.wem-dots>span:nth-child(2){animation-delay:.15s}' +
    '.wem-dots>span:nth-child(3){background:#0f172a;animation-delay:.3s}' +
    '.wem-dots-sm{gap:5px;height:16px}.wem-dots-sm>span{width:8px;height:8px}' +
    '@media (prefers-reduced-motion:reduce){.wem-dots>span{animation:none;opacity:.8}}';
  document.head.appendChild(style);
})();

// HTML ของจุดเด้ง ใช้ใส่ในหน้า เช่น container.innerHTML = `<div class="text-center py-10">${WEM_DOTS}</div>`
const WEM_DOTS = '<span class="wem-dots" role="status" aria-label="กำลังโหลด"><span></span><span></span><span></span></span>';

// ---------- หน้าต่างแจ้งเตือน ----------
// หน้าต่างกำลังโหลดกลางจอ: title = ข้อความหลัก, detail = ข้อความเล็กด้านล่าง (ใส่ HTML ได้)
function showLoading(title, detail) {
  return Swal.fire({
    title: title,
    html: '<div style="padding:6px 0 2px">' + WEM_DOTS + '</div>' + (detail ? '<div style="margin-top:8px">' + detail + '</div>' : ''),
    allowOutsideClick: false, allowEscapeKey: false, showConfirmButton: false
  });
}

function alertSuccess(title, timer) {
  return Swal.fire({ icon: 'success', title: title, timer: timer || 1500, showConfirmButton: false });
}

// ---------- Sidebar และข้อมูลผู้ใช้ ----------
async function loadSidebarComponent() {
  try {
    const response = await fetch('sidebar.html');
    document.getElementById('sidebar-container').innerHTML = await response.text();
  } catch (error) { console.error('Error loading sidebar:', error); }
}

// อ่านผู้ใช้ที่เข้าสู่ระบบ แสดงชื่อ/ตำแหน่ง/รูปใน sidebar และเริ่มนาฬิกา
// คืนข้อมูลผู้ใช้ หรือ null (ยังไม่เข้าสู่ระบบ → ไปหน้า index.html)
function initUserProfile() {
  const userData = localStorage.getItem('wem_user');
  if (!userData) { window.location.href = "index.html"; return null; }
  const user = JSON.parse(userData);

  const setText = (id, text) => { const el = document.getElementById(id); if (el) el.textContent = text; };
  const nameParts = (user.name || "").split(" ");
  setText('display-firstname', nameParts[0] || "ไม่ระบุชื่อ");
  setText('display-lastname', nameParts.slice(1).join(" ") || "");
  setText('display-position', user.position || "-");
  setText('display-group', user.group || "-");
  setText('display-room', user.room || "-");

  const img = document.getElementById('sidebar-user-img');
  const icon = document.getElementById('sidebar-user-icon');
  if (user.image && user.image.trim() !== "" && img && icon) {
    img.src = user.image;
    img.classList.remove('hidden');
    icon.classList.add('hidden');
  }

  wemManagerBadge(user);
  setInterval(() => {
    const now = new Date();
    const clock = document.getElementById('current-date');
    if (clock) clock.textContent = `${now.toLocaleDateString('th-TH', { year: 'numeric', month: 'long', day: 'numeric' })} | ${now.toLocaleTimeString('th-TH')}`;
  }, 1000);
  return user;
}

// ป้าย "คุณคือผู้จัดการระบบงานนี้" สีทอง ข้างวันที่/เวลา: ผู้มีสิทธิ์ดูแลงานของหน้านั้น (admin เห็นทุกหน้า)
// หน้าที่ไม่อยู่ในรายการ = งานที่ผู้ดูแลระบบ (admin) จัดการ
const WEM_PAGE_ROLES = {
  'a-02PLC.html': 'plc', 'a-07TestBank.html': 'testbank',
  'bud-01Project.html': 'budget', 'bud-03DevPlan.html': 'budget',
  'p-04SalaryReview.html': 'salary', 'p-05PA3.html': 'salary', 'p-06WeightHeight.html': 'health', 'p-07Character.html': 'character', 'a-06QA.html': 'qa'
};
function wemManagerBadge(user) {
  const clock = document.getElementById('current-date');
  if (!clock || document.getElementById('wem-manager-badge')) return;
  const page = (location.pathname.split('/').pop() || 'main.html').replace(/\?.*$/, '');
  const role = WEM_PAGE_ROLES[page] || WEM_PAGE_ROLES[page + '.html'] || 'admin';
  const roles = (user && user.roles) || [];
  if (roles.indexOf('admin') === -1 && roles.indexOf(role) === -1) return;
  const badge = document.createElement('span');
  badge.id = 'wem-manager-badge';
  badge.className = 'inline-flex items-center gap-1.5 rounded-full px-3 py-1 text-xs font-bold text-white shadow-sm whitespace-nowrap';
  badge.style.background = 'linear-gradient(135deg, #f59e0b, #b45309)';
  badge.innerHTML = '<i class="fa-solid fa-crown text-yellow-100" aria-hidden="true"></i>คุณคือผู้จัดการระบบงานนี้';
  clock.parentNode.insertBefore(badge, clock);
}

function toggleSidebar() {
  const sidebar = document.getElementById('sidebar');
  const overlay = document.getElementById('sidebarOverlay');
  if (sidebar) sidebar.classList.toggle('-translate-x-full');
  if (overlay) overlay.classList.toggle('hidden');
}

// ปิด sidebar บนมือถือ (จอกว้างน้อยกว่า 768px)
function closeSidebarMobile() {
  const sidebar = document.getElementById('sidebar');
  const overlay = document.getElementById('sidebarOverlay');
  if (sidebar && !sidebar.classList.contains('-translate-x-full') && window.innerWidth < 768) {
    sidebar.classList.add('-translate-x-full');
    if (overlay) overlay.classList.add('hidden');
  }
}

function handleLogout() {
  localStorage.removeItem('wem_user');
  window.location.href = "index.html";
}

// เปิด-ปิดเมนูตามการตั้งค่าระบบ และแสดงเวอร์ชันใน sidebar
function applyMenuStates() {
  const savedSettings = JSON.parse(localStorage.getItem('wem_sys_settings')) || {};
  document.querySelectorAll('a[id^="menu-"]').forEach(link => {
    const disabled = ['opacity-40', 'pointer-events-none', 'grayscale'];
    if (savedSettings[link.id] !== false) link.classList.remove(...disabled);
    else link.classList.add(...disabled);
  });
  const versionDisplay = document.getElementById('sidebar-version-display');
  if (versionDisplay) versionDisplay.textContent = `WeM System Version ${savedSettings['sys_version'] || '2.0.1'}`;
}

// ---------- การ์ดแถวมาตรฐาน (แบบ ข. ป้ายสถานะ) ----------
// ใช้แสดงรายการในทุกระบบ เช่น
//   container.appendChild(wemRowCard({
//     icon: 'fa-solid fa-flask', iconTone: 'amber', title: 'ชื่อเรื่อง', meta: 'ภาคเรียน 1/2569',
//     status: { text: 'ส่งแล้ว', tone: 'success' },
//     actions: [
//       { label: 'เปิดไฟล์', icon: 'fa-solid fa-file-pdf', href: url, kind: 'primary', disabledLabel: 'ยังไม่มีไฟล์' },
//       { label: 'แก้ไข', icon: 'fa-solid fa-pen', onclick: "openModal('id')" },
//       { label: 'ลบ', icon: 'fa-solid fa-trash', onclick: "deleteData('id')", kind: 'danger' }
//     ],
//     extra: '<div>ส่วนเพิ่มเติมใต้แถว</div>'
//   }));
// tone ของป้าย: success (เขียว), warning (ทอง), danger (แดง), info (ฟ้า), neutral (เทา) หรือส่ง className เอง
const WEM_TONES = {
  success: 'bg-green-100 text-green-800', warning: 'bg-amber-100 text-amber-800', danger: 'bg-red-100 text-red-800',
  info: 'bg-blue-100 text-blue-800', neutral: 'bg-slate-100 text-slate-700'
};
const WEM_ICON_TONES = {
  amber: 'bg-amber-50 text-amber-600', blue: 'bg-blue-50 text-blue-600', emerald: 'bg-emerald-50 text-emerald-600',
  green: 'bg-green-50 text-green-600', indigo: 'bg-indigo-50 text-indigo-600', slate: 'bg-slate-100 text-slate-500'
};
const WEM_BUTTONS = {
  primary: 'bg-navy-900 text-white border-navy-900 hover:bg-navy-800',
  secondary: 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50',
  danger: 'bg-white text-red-600 border-red-200 hover:bg-red-50',
  disabled: 'bg-slate-100 text-slate-400 border-slate-200 cursor-default'
};

function wemButton(a) {
  if (a.html) return a.html; // ปุ่มพิเศษที่หน้าสร้างเอง
  const base = 'inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg border text-[13px] font-semibold whitespace-nowrap transition-colors';
  const icon = a.icon ? `<i class="${a.icon}" aria-hidden="true"></i>` : '';
  const title = a.title ? ` title="${a.title}"` : '';
  // ลิงก์ที่ยังไม่มีไฟล์ → ปุ่มสีเทากดไม่ได้ พร้อมข้อความบอก
  if (a.disabled || (a.href !== undefined && !a.href)) {
    return `<span class="${base} ${WEM_BUTTONS.disabled}" aria-disabled="true"${title}>${a.disabledIcon ? `<i class="${a.disabledIcon}" aria-hidden="true"></i>` : icon}${a.disabledLabel || a.label}</span>`;
  }
  const cls = `${base} ${WEM_BUTTONS[a.kind || 'secondary']}`;
  if (a.href) return `<a href="${a.href}" target="_blank" class="${cls}"${title}>${icon}${a.label}</a>`;
  return `<button type="button" onclick="${a.onclick}" class="${cls}"${title}>${icon}${a.label}</button>`;
}

function wemRowCard(o) {
  const card = document.createElement('div');
  card.className = 'bg-white border border-slate-200 rounded-xl p-3.5 sm:p-4 hover:border-slate-300 transition-colors' + (o.className ? ' ' + o.className : '');
  const status = o.status
    ? `<span class="shrink-0 rounded-full px-2.5 py-1 text-xs font-semibold whitespace-nowrap ${o.status.className || WEM_TONES[o.status.tone || 'neutral']}">${o.status.text}</span>` : '';
  const actions = (o.actions || []).filter(Boolean);
  card.innerHTML = `
    <div class="flex flex-col sm:flex-row sm:items-center gap-3">
      <div class="flex items-center gap-3 flex-1 min-w-0">
        <div class="w-11 h-11 rounded-full flex items-center justify-center text-lg shrink-0 ${WEM_ICON_TONES[o.iconTone || 'blue']}"><i class="${o.icon}" aria-hidden="true"></i></div>
        <div class="flex-1 min-w-0">
          <p class="font-bold text-navy-900 text-[15px] sm:text-base leading-snug">${o.title}</p>
          ${o.meta ? `<p class="text-xs text-slate-500 mt-0.5 leading-relaxed">${o.meta}</p>` : ''}
        </div>
        ${status}
      </div>
      ${actions.length ? `<div class="flex flex-wrap gap-2 sm:justify-end sm:shrink-0">${actions.map(wemButton).join('')}</div>` : ''}
    </div>
    ${o.extra || ''}`;
  return card;
}
