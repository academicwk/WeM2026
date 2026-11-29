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

  setInterval(() => {
    const now = new Date();
    const clock = document.getElementById('current-date');
    if (clock) clock.textContent = `${now.toLocaleDateString('th-TH', { year: 'numeric', month: 'long', day: 'numeric' })} | ${now.toLocaleTimeString('th-TH')}`;
  }, 1000);
  return user;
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
