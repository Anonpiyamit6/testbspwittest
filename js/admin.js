// ============================================================
//  หน้าแอดมิน: ตารางผู้สอบ ค้นหา ลบ ประมวลผลจัดห้อง
// ============================================================

async function loadStudents() {
  const res = await withLoading('กำลังโหลดข้อมูล...', () => Api.call('getAllStudents'));
  if (!res.success) {
    if (res.code !== 'UNAUTHORIZED') showAlert('โหลดข้อมูลไม่สำเร็จ', res.message);
    return;
  }
  state.students = res.students.sort((a, b) => b.total_score - a.total_score);
  state.loaded = true;
  state.selected.clear();
  if (state.view === 'admin') renderAdminTable();
}

/**
 * เรียกคำสั่งที่แก้ข้อมูล แล้วโหลดข้อมูลใหม่และแจ้งผล
 * ใช้ร่วมกันทุกปุ่ม (เพิ่ม / แก้ / ลบ / นำเข้า)
 */
async function mutate(loadingMessage, action, payload, { closeForm = false } = {}) {
  const res = await withLoading(loadingMessage, () => Api.call(action, payload));
  if (res.code === 'UNAUTHORIZED') return res;

  const details = skippedText(res.skipped);
  if (!res.success) {
    showAlert('ไม่สำเร็จ', res.message + details);
    return res;
  }
  if (closeForm) closeModal();
  await loadStudents();
  showAlert('สำเร็จ', res.message + details);
  return res;
}

function skippedText(list) {
  if (!list || !list.length) return '';
  const shown = list.slice(0, 10).join('\n');
  const more = list.length > 10 ? `\n...และอีก ${list.length - 10} รายการ` : '';
  return `\n\nข้ามไป ${list.length} รายการ:\n${shown}${more}`;
}

// ---------- ข้อมูลที่แสดง ----------
function studentsOfLevel(level) {
  return state.students.filter((s) => levelOf(s.grade_level) === level);
}

function visibleStudents() {
  const list = studentsOfLevel(state.adminTab);
  const q = state.search.trim().toLowerCase();
  if (!q) return list;
  return list.filter((s) => [s.full_name, s.exam_id, s.national_id, s.previous_school]
    .some((v) => String(v || '').toLowerCase().includes(q)));
}

// ---------- โครงหน้า ----------
function renderAdmin() {
  const level = LEVELS[state.adminTab];
  $('app').innerHTML = `
<div class="h-full flex flex-col md:flex-row overflow-hidden bg-[#f8fafc]">
  <div class="md:hidden bg-white p-4 shadow-sm flex justify-between items-center z-20 shrink-0 border-b border-gray-100">
    <div class="flex items-center gap-2"><div class="w-8 h-8 rounded-full bg-lime-100 flex items-center justify-center text-lime-500">${icon('box')}</div><h2 class="font-bold text-gray-700">ระบบแอดมิน</h2></div>
    <button onclick="openSidebar()" class="p-2 text-gray-500 hover:bg-gray-100 rounded-lg" aria-label="เมนู">${icon('menu', 'w-6 h-6')}</button>
  </div>

  <div id="sidebar-overlay" class="hidden-force fixed inset-0 bg-black/30 z-30 md:hidden backdrop-blur-sm" onclick="closeSidebar()"></div>
  <aside id="sidebar" class="fixed inset-y-0 left-0 z-40 w-64 bg-white flex flex-col p-6 shadow-2xl transform -translate-x-full transition-transform duration-300 md:translate-x-0 md:static md:shadow-xl">
    <div class="hidden md:flex mb-10 px-2 items-center gap-3"><div class="w-10 h-10 rounded-full bg-lime-100 flex items-center justify-center text-lime-500">${icon('box', 'w-6 h-6')}</div><h2 class="text-lg font-bold text-gray-700">ระบบแอดมิน</h2></div>
    <nav class="flex-1">
      ${Object.entries(LEVELS).map(([key, lv]) => `
      <button class="sidebar-btn ${state.adminTab === key ? 'active' : ''}" onclick="selectAdminTab('${key}')">
        <span class="w-2 h-2 rounded-full ${state.adminTab === key ? 'bg-lime-400' : 'bg-gray-300'}"></span> จัดการข้อมูล ${esc(lv.label)}
      </button>`).join('')}
      <div class="border-t border-gray-100 pt-4 mt-4">
        <button class="sidebar-btn text-lime-600" onclick="closeSidebar();showAddForm()">${icon('plus')} เพิ่มผู้เข้าสอบ</button>
        <button class="sidebar-btn text-purple-600" onclick="closeSidebar();confirmRunAdmission()">${icon('sparkles')} ประมวลผลจัดห้อง</button>
        <button class="sidebar-btn" onclick="closeSidebar();loadStudents()">${icon('refresh')} รีเฟรชข้อมูล</button>
      </div>
    </nav>
    <button class="sidebar-btn text-red-400 hover:bg-red-50 mt-auto" onclick="logout()">${icon('logout')} ออกจากระบบ</button>
  </aside>

  <main class="flex-1 overflow-auto p-4 md:p-10 w-full">
    <div class="mb-6">
      <h1 class="text-2xl md:text-3xl font-bold text-gray-800 mb-1">ข้อมูลผู้สอบ ${esc(level.label)}</h1>
      <p class="text-gray-400 text-sm">ทั้งหมด <span id="admin-count" class="font-bold text-lime-600">-</span> คน</p>
    </div>

    <div class="bg-white p-2 rounded-2xl shadow-sm mb-6 flex gap-2">
      <div class="relative flex-1">
        <input type="search" id="search-input" placeholder="ค้นหาชื่อ, รหัส, เลขบัตร, โรงเรียน..." value="${esc(state.search)}" oninput="onSearchInput(this.value)"
          class="w-full pl-10 pr-4 py-3 rounded-xl border-none bg-gray-50 focus:bg-white focus:ring-2 focus:ring-lime-100 transition-all text-gray-600">
        <span class="text-gray-400 absolute left-3 top-3.5">${icon('search')}</span>
      </div>
      <button id="btn-bulk-delete" onclick="confirmBulkDelete()" class="hidden-force px-4 md:px-6 bg-red-400 hover:bg-red-500 text-white rounded-xl font-bold shadow-lg shadow-red-200 transition-all flex items-center gap-2">
        ${icon('trash')}<span class="hidden md:inline">ลบที่เลือก (<span id="selected-count">0</span>)</span>
      </button>
    </div>

    <div id="admin-stats" class="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4"></div>
    <div id="admin-programs" class="flex flex-wrap gap-2 mb-6"></div>

    <div class="bg-white rounded-3xl shadow-sm overflow-hidden border border-gray-100">
      <div class="overflow-x-auto">
        <table class="w-full text-left min-w-[860px]">
          <thead class="bg-lime-50/50 text-lime-800 text-sm">
            <tr>
              <th class="px-4 py-4 w-10 text-center"><input type="checkbox" id="check-all" onchange="toggleAllRows(this)" class="rounded text-lime-500 focus:ring-lime-400" aria-label="เลือกทั้งหมด"></th>
              <th class="px-4 py-4 font-semibold text-center">อันดับ</th>
              <th class="px-4 py-4 font-semibold">รหัส</th>
              <th class="px-4 py-4 font-semibold">ชื่อ-สกุล</th>
              <th class="px-4 py-4 font-semibold">บัตร ปชช.</th>
              <th class="px-4 py-4 font-semibold">ชั้น</th>
              <th class="px-4 py-4 font-semibold text-center">คะแนน</th>
              <th class="px-4 py-4 font-semibold text-center">ผลคัดเลือก</th>
              <th class="px-4 py-4 font-semibold text-center">จัดการ</th>
            </tr>
          </thead>
          <tbody id="admin-tbody" class="divide-y divide-gray-50"></tbody>
        </table>
      </div>
    </div>
  </main>
</div>`;
  renderAdminTable();
}

/** วาดเฉพาะตัวเลขและตาราง (ไม่วาดทั้งหน้าใหม่ ช่องค้นหาจึงไม่หลุดโฟกัส) */
function renderAdminTable() {
  if (!$('admin-tbody')) return;
  const all = studentsOfLevel(state.adminTab);
  const list = visibleStudents();

  $('admin-count').textContent = list.length === all.length ? all.length : `${list.length} / ${all.length}`;
  $('admin-stats').innerHTML = statsCards(list);
  $('admin-programs').innerHTML = programSummary(all);

  let emptyText = '';
  if (!state.loaded) emptyText = 'กำลังโหลดข้อมูล...';
  else if (!all.length) emptyText = 'ยังไม่มีข้อมูลผู้สอบ';
  else if (!list.length) emptyText = 'ไม่พบข้อมูลที่ค้นหา';

  $('admin-tbody').innerHTML = emptyText
    ? `<tr><td colspan="9" class="px-4 py-12 text-center text-gray-400">${emptyText}</td></tr>`
    : list.map(studentRow).join('');
  updateBulkBar();
}

function statsCards(list) {
  const totals = list.map((s) => Number(s.total_score) || 0);
  const card = (label, value, border, color) => `
    <div class="bg-white p-5 rounded-2xl shadow-sm border-l-4 ${border} flex justify-between items-center">
      <p class="text-gray-400 text-xs font-bold uppercase">${label}</p>
      <p class="text-2xl font-bold ${color}">${value}</p>
    </div>`;
  const has = totals.length > 0;
  return card('สูงสุด', has ? Math.max(...totals).toFixed(2) : '-', 'border-lime-300', 'text-lime-600')
    + card('ต่ำสุด', has ? Math.min(...totals).toFixed(2) : '-', 'border-red-300', 'text-red-400')
    + card('เฉลี่ย', has ? (totals.reduce((a, b) => a + b, 0) / totals.length).toFixed(2) : '-', 'border-amber-300', 'text-amber-400');
}

/** จำนวนคนที่ได้แต่ละโครงการ (แสดงเมื่อประมวลผลจัดห้องแล้ว) */
function programSummary(all) {
  if (!all.some((s) => s.admission_result)) return '';
  const programs = LEVELS[state.adminTab].programs;
  const count = (r) => all.filter((s) => s.admission_result === r).length;
  return programs.map((p) => `<span class="px-3 py-1 rounded-full bg-lime-100 text-lime-700 text-sm font-bold">${esc(p)}: ${count(p)} คน</span>`).join('')
    + `<span class="px-3 py-1 rounded-full bg-gray-100 text-gray-500 text-sm font-bold">${NOT_ADMITTED}: ${count(NOT_ADMITTED)} คน</span>`;
}

function studentRow(s) {
  const hasScore = s.total_score > 0;
  return `
<tr class="hover:bg-gray-50 transition-colors" data-id="${esc(s.id)}">
  <td class="px-4 py-3 text-center"><input type="checkbox" class="row-checkbox rounded text-lime-500 focus:ring-lime-400" ${state.selected.has(s.id) ? 'checked' : ''} onchange="toggleRow(this)"></td>
  <td class="px-4 py-3 text-center font-bold text-gray-500">${hasScore ? s.rank : '-'}</td>
  <td class="px-4 py-3 text-lime-600 font-bold font-mono">${esc(s.exam_id)}</td>
  <td class="px-4 py-3 cursor-pointer text-gray-700 font-medium hover:text-lime-600" onclick="showEditForm(rowId(this))">${esc(s.full_name)}</td>
  <td class="px-4 py-3 text-gray-400 text-sm font-mono">${esc(s.national_id || '-')}</td>
  <td class="px-4 py-3 text-xs font-bold text-gray-400"><span class="bg-gray-100 px-2 py-1 rounded-md whitespace-nowrap">${esc(gradeName(s.grade_level))}</span></td>
  <td class="px-4 py-3 text-center font-bold ${hasScore ? 'text-amber-500' : 'text-gray-200'}">${hasScore ? formatScore(s.total_score) : '-'}</td>
  <td class="px-4 py-3 text-center">${resultBadge(s.admission_result)}</td>
  <td class="px-4 py-3">
    <div class="flex justify-center gap-2">
      <button onclick="showEditForm(rowId(this))" class="text-lime-500 bg-lime-50 p-2 rounded-lg" aria-label="แก้ไข">${icon('pencil', 'w-4 h-4')}</button>
      <button onclick="confirmDeleteStudent(rowId(this))" class="text-red-400 bg-red-50 p-2 rounded-lg" aria-label="ลบ">${icon('trash', 'w-4 h-4')}</button>
    </div>
  </td>
</tr>`;
}

function resultBadge(result) {
  if (!result) return '<span class="text-gray-300">-</span>';
  if (result === NOT_ADMITTED) return `<span class="text-xs px-2 py-1 rounded-md bg-gray-100 text-gray-500 whitespace-nowrap">${esc(result)}</span>`;
  return `<span class="text-xs px-2 py-1 rounded-md bg-lime-100 text-lime-700 font-bold">${esc(result)}</span>`;
}

function rowId(el) {
  return el.closest('tr').dataset.id;
}

// ---------- เมนูด้านข้าง (มือถือ) ----------
function openSidebar() {
  $('sidebar').classList.remove('-translate-x-full');
  setHidden('sidebar-overlay', false);
}
function closeSidebar() {
  const sb = $('sidebar');
  if (sb) sb.classList.add('-translate-x-full');
  setHidden('sidebar-overlay', true);
}

function selectAdminTab(level) {
  state.adminTab = level;
  state.search = '';
  state.selected.clear();
  closeSidebar();
  renderAdmin();
}

function onSearchInput(value) {
  state.search = value;
  state.selected.clear();
  renderAdminTable();
}

// ---------- เลือกหลายแถว ----------
function toggleRow(cb) {
  const id = rowId(cb);
  if (cb.checked) state.selected.add(id);
  else state.selected.delete(id);
  updateBulkBar();
}

function toggleAllRows(cb) {
  visibleStudents().forEach((s) => (cb.checked ? state.selected.add(s.id) : state.selected.delete(s.id)));
  document.querySelectorAll('.row-checkbox').forEach((x) => { x.checked = cb.checked; });
  updateBulkBar();
}

function updateBulkBar() {
  const n = state.selected.size;
  setHidden('btn-bulk-delete', n === 0);
  $('selected-count').textContent = n;
  const visible = visibleStudents();
  $('check-all').checked = visible.length > 0 && visible.every((s) => state.selected.has(s.id));
}

// ---------- ลบ ----------
function confirmDeleteStudent(id) {
  const s = state.students.find((x) => x.id === id);
  showConfirm('ยืนยันลบ', `ลบข้อมูลของ ${s ? s.full_name : 'ผู้สอบคนนี้'} หรือไม่?`,
    () => mutate('กำลังลบ...', 'deleteStudent', { id }));
}

function confirmBulkDelete() {
  const ids = Array.from(state.selected);
  if (!ids.length) return;
  showConfirm('ยืนยันลบหลายรายการ', `ต้องการลบข้อมูล ${ids.length} รายการหรือไม่?`,
    () => mutate(`กำลังลบ ${ids.length} รายการ...`, 'deleteStudentsBulk', { ids }));
}

// ---------- ประมวลผลจัดห้อง ----------
function confirmRunAdmission() {
  showConfirm('ประมวลผลจัดห้อง',
    'ระบบจะคำนวณผลการคัดเลือกใหม่ทั้งหมดจากคะแนนรวมและอันดับที่เลือก แล้วเขียนทับผลเดิม\nดำเนินการต่อหรือไม่?',
    () => mutate('กำลังประมวลผลจัดห้อง...', 'runAdmission', {}));
}
