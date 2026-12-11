// ============================================================
//  สถานะของแอป และจุดเริ่มต้น
// ============================================================

const state = {
  view: 'login',        // 'login' | 'student' | 'admin'
  loginMode: null,      // 'student' | 'admin'
  student: null,        // ข้อมูลของผู้เข้าสอบที่ล็อกอิน
  students: [],         // ข้อมูลทั้งหมด (โหลดเฉพาะเมื่อแอดมินล็อกอิน)
  loaded: false,
  adminTab: 'm1',
  search: '',
  selected: new Set(),
  formMode: 'create',   // 'create' | 'update'
  excelCache: [],
  scoreCache: [],
};

function resetState() {
  Object.assign(state, {
    view: 'login', loginMode: null, student: null, students: [], loaded: false,
    adminTab: 'm1', search: '', selected: new Set(), excelCache: [], scoreCache: [],
  });
  closeModal();
}

function render() {
  if (state.view === 'admin') renderAdmin();
  else if (state.view === 'student') renderStudent();
  else renderLogin();
}

function onSessionExpired() {
  if (state.view !== 'admin') return;
  resetState();
  render();
  showAlert('หมดเวลาใช้งาน', 'กรุณาเข้าสู่ระบบแอดมินใหม่อีกครั้ง');
}

document.addEventListener('DOMContentLoaded', () => {
  initForms();
  if (Api.token) {
    // รีเฟรชหน้าแล้วยังอยู่ในระบบแอดมิน (ถ้า token หมดอายุ จะเด้งกลับหน้า login เอง)
    state.view = 'admin';
    render();
    loadStudents();
  } else {
    render();
  }
});
