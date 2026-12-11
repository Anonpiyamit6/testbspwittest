// ============================================================
//  เรียก Google Apps Script
// ============================================================

const Api = {
  /** token ของแอดมิน (เก็บใน sessionStorage จะหายเมื่อปิดแท็บ) */
  token: sessionStorage.getItem('adminToken'),

  setToken(token) {
    this.token = token || null;
    if (token) sessionStorage.setItem('adminToken', token);
    else sessionStorage.removeItem('adminToken');
  },

  /**
   * ส่งคำสั่งไปที่ Apps Script — คืนค่า { success, message, ... } เสมอ ไม่ throw
   * ใช้ text/plain เพื่อเลี่ยง CORS preflight ของ Apps Script
   */
  async call(action, payload = {}) {
    let res;
    try {
      const response = await fetch(API_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ action, token: this.token, ...payload }),
      });
      if (!response.ok) throw new Error('HTTP ' + response.status);
      res = await response.json();
    } catch (e) {
      return { success: false, message: 'เชื่อมต่อเซิร์ฟเวอร์ไม่ได้ กรุณาลองใหม่ (' + e.message + ')' };
    }

    if (res.code === 'UNAUTHORIZED') {
      this.setToken(null);
      onSessionExpired();
    }
    return res;
  },
};
