// ==========================================
// WeM: แนบ token ไปกับทุกคำขอที่ส่งถึง Google Apps Script อัตโนมัติ
// ------------------------------------------
// ใส่ไฟล์นี้ใน <head> ของทุกหน้า (ก่อนสคริปต์ของหน้านั้น)
//   <script src="js/wem-api.js"></script>
// หน้าเว็บเดิมเรียก fetch(GAS_API_URL, ...) ได้เหมือนเดิมทุกอย่าง ไม่ต้องแก้
// ถ้า token หมดอายุ/ถูกยกเลิก ระบบจะพาไปหน้าเข้าสู่ระบบให้เอง
// ==========================================
(function () {
  const GAS_PREFIX = 'https://script.google.com/macros/s/';
  const STORAGE_KEY = 'wem_user';
  const LOGIN_PAGE = 'index.html';
  const nativeFetch = window.fetch.bind(window);
  let expiring = false;

  const isLoginPage = () => {
    const page = location.pathname.split('/').pop();
    return page === '' || page === LOGIN_PAGE;
  };

  const wemSession = {
    user() {
      try { return JSON.parse(localStorage.getItem(STORAGE_KEY)) || null; } catch (e) { return null; }
    },
    token() {
      const u = wemSession.user();
      return u && u.token ? u.token : null;
    },
    // admin มีทุกสิทธิ์
    hasRole(role) {
      const u = wemSession.user();
      const roles = (u && u.roles) || [];
      return roles.indexOf('admin') !== -1 || roles.indexOf(role) !== -1;
    },
    // เรียกเมื่อเซิร์ฟเวอร์แจ้งว่า token ใช้ไม่ได้
    expire() {
      if (expiring) return;
      expiring = true;
      localStorage.removeItem(STORAGE_KEY);
      const go = () => { window.location.href = LOGIN_PAGE; };
      if (window.Swal) {
        Swal.fire({ icon: 'info', title: 'กรุณาเข้าสู่ระบบอีกครั้ง', text: 'เซสชันของคุณหมดอายุหรือมีการเปลี่ยนแปลงบัญชี', confirmButtonColor: '#1e3a8a' }).then(go);
      } else { go(); }
    }
  };
  window.wemSession = wemSession;

  // ผู้ที่เข้าสู่ระบบไว้ก่อนอัปเดต (ยังไม่มี token) ต้องเข้าสู่ระบบใหม่หนึ่งครั้ง
  const saved = wemSession.user();
  if (saved && !saved.token) {
    localStorage.removeItem(STORAGE_KEY);
    if (!isLoginPage()) { window.location.replace(LOGIN_PAGE); return; }
  }

  window.fetch = async function (input, init) {
    const url = typeof input === 'string' ? input : (input && input.url) || '';
    if (url.indexOf(GAS_PREFIX) !== 0 || !init || typeof init.body !== 'string') return nativeFetch(input, init);

    let payload;
    try { payload = JSON.parse(init.body); } catch (e) { return nativeFetch(input, init); }
    const token = wemSession.token();
    if (token) payload.token = token;

    const res = await nativeFetch(input, Object.assign({}, init, { body: JSON.stringify(payload) }));
    if (payload.action !== 'login') {
      try {
        const json = await res.clone().json();
        if (json && json.code === 'AUTH') wemSession.expire();
      } catch (e) { /* ไม่ใช่ JSON ปล่อยให้หน้าเว็บจัดการเอง */ }
    }
    return res;
  };
})();
