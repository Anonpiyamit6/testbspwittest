// ============================================================
//  หน้าเข้าสู่ระบบ
// ============================================================

function renderLogin() {
  $('app').innerHTML = `
<div class="h-full w-full bg-[#B2B2B2] flex flex-col items-center justify-center p-4 overflow-auto">
  <div class="w-full max-w-md bg-white rounded-[2rem] shadow-xl p-8 relative overflow-hidden shrink-0">
    <div class="absolute -top-10 -right-10 w-32 h-32 bg-yellow-100 rounded-full opacity-50 blur-xl"></div>
    <div class="absolute -bottom-10 -left-10 w-32 h-32 bg-green-100 rounded-full opacity-50 blur-xl"></div>

    <div class="text-center mb-8 relative z-10">
      <img src="${esc(APP.logoUrl)}" alt="โลโก้โรงเรียน" class="h-32 w-auto mx-auto mb-6 object-contain drop-shadow-md">
      <div class="text-gray-900 font-bold text-lg md:text-xl whitespace-nowrap leading-tight">${esc(APP.title)}</div>
      <div class="text-gray-900 font-bold whitespace-nowrap mt-1 leading-tight -mx-6 px-1 text-[13px] min-[360px]:text-[14.5px] min-[390px]:text-[16px] sm:text-xl sm:mx-0">${esc(APP.examName)}</div>
      <p class="text-gray-600 text-xs sm:text-sm font-normal mt-2">${esc(APP.school)}</p>
      <p class="text-gray-400 mt-4 text-sm">ปีการศึกษา <span class="text-lime-600 font-bold">${esc(APP.admissionYear)}</span></p>
    </div>

    <div class="space-y-3 mb-6 relative z-10" id="login-buttons">
      <button type="button" onclick="showLoginForm('student')" class="w-full py-4 px-6 rounded-2xl border-2 border-lime-300 text-lime-700 font-bold hover:bg-lime-50 active:scale-95 transition-all flex items-center justify-center gap-3 shadow-sm">${icon('user')}ผู้เข้าสอบ</button>
      <button type="button" onclick="showLoginForm('admin')" class="w-full py-4 px-6 rounded-2xl border-2 border-amber-200 text-amber-500 font-bold hover:bg-amber-50 active:scale-95 transition-all flex items-center justify-center gap-3 shadow-sm">${icon('lock')}สำหรับแอดมิน</button>
    </div>

    <div id="login-form-container" class="hidden-force relative z-10 bg-gray-50/80 p-5 rounded-2xl border border-gray-100">
      <form onsubmit="handleLogin(event)" class="space-y-4" novalidate>
        <div id="input-student" class="hidden-force">
          <label for="login-id" class="form-label">เลขบัตรประชาชน 13 หลัก</label>
          <input type="text" inputmode="numeric" autocomplete="off" id="login-id" class="w-full px-4 py-3 rounded-xl input-field" placeholder="กรอกเลขบัตรประชาชน">
        </div>
        <div id="input-admin" class="hidden-force space-y-3">
          <div><label for="admin-user" class="form-label">ชื่อผู้ใช้</label><input type="text" id="admin-user" autocomplete="username" class="w-full px-4 py-3 rounded-xl input-field" placeholder="Admin Username"></div>
          <div><label for="admin-pass" class="form-label">รหัสผ่าน</label><input type="password" id="admin-pass" autocomplete="current-password" class="w-full px-4 py-3 rounded-xl input-field" placeholder="••••••••"></div>
        </div>
        <div class="flex gap-2 pt-2">
          <button type="button" onclick="resetLogin()" class="px-4 py-3 bg-gray-200 text-gray-600 rounded-xl font-bold text-sm">กลับ</button>
          <button type="submit" class="flex-1 py-3 btn-primary rounded-xl font-bold shadow-lg shadow-amber-100 text-sm">เข้าสู่ระบบ</button>
        </div>
      </form>
    </div>
  </div>

  <p class="mt-6 text-xs text-white font-medium drop-shadow-md bg-black/10 px-3 py-1 rounded-full">พัฒนาระบบโดย ${esc(APP.developer)}</p>
</div>`;
}

function showLoginForm(mode) {
  state.loginMode = mode;
  setHidden('login-buttons', true);
  setHidden('login-form-container', false);
  setHidden('input-student', mode !== 'student');
  setHidden('input-admin', mode !== 'admin');
  $(mode === 'student' ? 'login-id' : 'admin-user').focus();
}

function resetLogin() {
  state.loginMode = null;
  setHidden('login-form-container', true);
  setHidden('login-buttons', false);
}

async function handleLogin(e) {
  e.preventDefault();
  if (state.loginMode === 'student') return loginStudent();
  if (state.loginMode === 'admin') return loginAdmin();
}

async function loginStudent() {
  const nationalId = $('login-id').value.replace(/[\s-]/g, '');
  if (!nationalId) return showAlert('แจ้งเตือน', 'กรุณากรอกเลขบัตรประชาชน');

  const res = await withLoading('กำลังค้นหาข้อมูล...', () => Api.call('studentLogin', { national_id: nationalId }));
  if (!res.success) return showAlert('ไม่พบข้อมูล', res.message);

  state.student = res.student;
  state.view = 'student';
  render();
}

async function loginAdmin() {
  const username = $('admin-user').value.trim();
  const password = $('admin-pass').value;
  if (!username || !password) return showAlert('แจ้งเตือน', 'กรุณากรอกชื่อผู้ใช้และรหัสผ่าน');

  const res = await withLoading('กำลังเข้าสู่ระบบ...', () => Api.call('adminLogin', { username, password }));
  if (!res.success) return showAlert('เข้าสู่ระบบไม่สำเร็จ', res.message);

  Api.setToken(res.token);
  state.view = 'admin';
  render();
  loadStudents();
}

function logout() {
  if (Api.token) Api.call('adminLogout'); // ไม่ต้องรอผล
  Api.setToken(null);
  resetState();
  render();
}
