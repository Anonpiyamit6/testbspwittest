// ============================================================
//  หน้าต่างเพิ่ม/แก้ไขข้อมูล และนำเข้าจาก Excel (แอดมิน)
// ============================================================

const ADD_TABS = ['single', 'multiple', 'excel', 'score'];

/** สร้างตัวเลือกในฟอร์มที่มาจาก config (เรียกครั้งเดียวตอนเปิดหน้า) */
function initForms() {
  $('form-grade').innerHTML = gradeOptions('name');

  $('score-inputs').innerHTML = SUBJECTS.map((sub) => `
    <div>
      <label for="input-${sub.key}" class="text-xs text-gray-500 font-semibold">${esc(sub.label)} (${sub.max})</label>
      <input type="number" step="0.01" min="0" max="${sub.max}" id="input-${sub.key}" class="w-full px-3 py-2 rounded-lg text-center font-bold text-lime-600 input-field">
    </div>`).join('');

  $('score-instructions').innerHTML = '<li>A: รหัสสอบ (ตรงกับในระบบ)</li>'
    + SUBJECTS.map((sub, i) => `<li>${String.fromCharCode(66 + i)}: ${esc(sub.label)} (เต็ม ${sub.max})</li>`).join('');
}

function gradeOptions(labelKey) {
  return Object.entries(GRADES).map(([code, g]) => `<option value="${code}">${esc(g[labelKey])}</option>`).join('');
}

// ---------- แท็บ ----------
function switchAddTab(tab) {
  document.querySelectorAll('#add-mode-tabs .tab-btn').forEach((b) => b.classList.toggle('active', b.dataset.tab === tab));
  ADD_TABS.forEach((t) => setHidden('view-' + t, t !== tab));
  if (tab === 'multiple' && !$('multiple-tbody').children.length) addMultipleRow();
}

function resetForms() {
  $('student-form').reset();
  $('form-id').value = '';
  $('multiple-tbody').innerHTML = '';
  state.excelCache = [];
  state.scoreCache = [];
  setHidden('excel-preview-area', true);
  setHidden('score-preview-area', true);
}

// ---------- เพิ่ม / แก้ไขทีละคน ----------
function showAddForm() {
  state.formMode = 'create';
  resetForms();
  $('modal-title').textContent = 'เพิ่มผู้เข้าสอบใหม่';
  setHidden('add-mode-tabs', false);
  setHidden('score-section', true);
  $('form-grade').value = LEVELS[state.adminTab].defaultGrade;
  updateChoiceSelects(['', '', '']);
  switchAddTab('single');
  openModal();
}

function showEditForm(id) {
  const s = state.students.find((x) => x.id === id);
  if (!s) return;

  state.formMode = 'update';
  resetForms();
  $('modal-title').textContent = 'แก้ไขข้อมูล';
  setHidden('add-mode-tabs', true);
  setHidden('score-section', false);
  ADD_TABS.forEach((t) => setHidden('view-' + t, t !== 'single'));

  $('form-id').value = s.id;
  $('form-national-id').value = s.national_id || '';
  $('form-exam-id').value = s.exam_id || '';
  $('form-grade').value = s.grade_level;
  $('form-name').value = s.full_name || '';
  $('form-school').value = s.previous_school || '';
  updateChoiceSelects([s.choice_1, s.choice_2, s.choice_3]);
  SUBJECTS.forEach((sub) => { $('input-' + sub.key).value = s[sub.key] ?? ''; });
  openModal();
}

/** ตัวเลือกโครงการเปลี่ยนตามระดับชั้น (ม.1 มี 3 อันดับ, ม.4 มี 2 อันดับ) */
function updateChoiceSelects(values) {
  values = values || [1, 2, 3].map((n) => $('form-choice-' + n).value);
  const lv = LEVELS[levelOf($('form-grade').value)];
  const programs = lv ? lv.programs : [];

  [1, 2, 3].forEach((n, i) => {
    const sel = $('form-choice-' + n);
    sel.innerHTML = '<option value="">- ไม่ระบุ -</option>'
      + programs.map((p) => `<option value="${esc(p)}">${esc(p)}</option>`).join('');
    sel.value = programs.includes(values[i]) ? values[i] : '';
    setHidden('choice-wrap-' + n, !lv || n > lv.maxChoices);
  });
}

async function handleSingleSubmit(e) {
  e.preventDefault();
  const grade = $('form-grade').value;
  const lv = LEVELS[levelOf(grade)];
  const choices = [1, 2, 3].map((n) => (lv && n <= lv.maxChoices ? $('form-choice-' + n).value : ''));

  const data = {
    exam_id: $('form-exam-id').value.trim(),
    national_id: cleanNationalId($('form-national-id').value),
    full_name: $('form-name').value.trim(),
    previous_school: $('form-school').value.trim(),
    grade_level: grade,
    choice_1: choices[0],
    choice_2: choices[1],
    choice_3: choices[2],
  };

  const err = validateStudentInput(data, { requireNationalId: true });
  if (err) return showAlert('ข้อมูลไม่ถูกต้อง', err);

  const isUpdate = state.formMode === 'update';
  if (isUpdate) {
    data.id = $('form-id').value;
    for (const sub of SUBJECTS) {
      const raw = $('input-' + sub.key).value;
      const v = raw === '' ? 0 : Number(raw);
      if (!Number.isFinite(v) || v < 0 || v > sub.max) {
        return showAlert('คะแนนไม่ถูกต้อง', `คะแนน${sub.label}ต้องอยู่ระหว่าง 0–${sub.max}`);
      }
      data[sub.key] = v;
    }
  }

  await mutate('กำลังบันทึก...', isUpdate ? 'updateStudent' : 'createStudent', { data }, { closeForm: true });
}

// ---------- เพิ่มหลายคน ----------
function addMultipleRow() {
  const input = (cls, placeholder) => `<input type="text" class="w-full border rounded px-2 py-1 text-xs ${cls}" placeholder="${placeholder}">`;
  const tr = document.createElement('tr');
  tr.className = 'bg-white border-b hover:bg-gray-50';
  tr.innerHTML = `
    <td class="p-2">${input('multi-national-id', 'บัตรฯ')}</td>
    <td class="p-2">${input('multi-exam-id', 'รหัส')}</td>
    <td class="p-2">${input('multi-name', 'ชื่อ')}</td>
    <td class="p-2"><select class="w-full border rounded px-2 py-1 text-xs multi-grade">${gradeOptions('short')}</select></td>
    <td class="p-2">${input('multi-school', 'รร.')}</td>
    <td class="p-2 text-center"><button type="button" onclick="this.closest('tr').remove()" class="text-red-500 font-bold px-2" aria-label="ลบแถว">x</button></td>`;
  tr.querySelector('.multi-grade').value = LEVELS[state.adminTab].defaultGrade;
  $('multiple-tbody').appendChild(tr);
}

function handleMultipleSubmit() {
  const list = [];
  const errors = [];
  document.querySelectorAll('#multiple-tbody tr').forEach((row, i) => {
    const d = {
      national_id: cleanNationalId(row.querySelector('.multi-national-id').value),
      exam_id: row.querySelector('.multi-exam-id').value.trim(),
      full_name: row.querySelector('.multi-name').value.trim(),
      grade_level: row.querySelector('.multi-grade').value,
      previous_school: row.querySelector('.multi-school').value.trim(),
    };
    if (!d.exam_id && !d.full_name && !d.national_id) return; // แถวว่าง
    const err = validateStudentInput(d);
    if (err) errors.push(`แถว ${i + 1}: ${err}`);
    else list.push(d);
  });

  if (errors.length) return showAlert('ข้อมูลไม่ถูกต้อง', errors.join('\n'));
  if (!list.length) return showAlert('แจ้งเตือน', 'กรุณากรอกข้อมูลอย่างน้อย 1 รายการ');

  showConfirm('ยืนยัน', `เพิ่ม ${list.length} รายการ?`,
    () => mutate('กำลังบันทึก...', 'createStudentsBulk', { data: list }, { closeForm: true }));
}

// ---------- นำเข้าจาก Excel ----------
async function handleExcelUpload(input, type) {
  const file = input.files[0];
  input.value = ''; // ให้เลือกไฟล์เดิมซ้ำได้
  if (!file) return;

  let rows;
  try {
    rows = await withLoading('กำลังอ่านไฟล์...', async () => {
      await loadXlsx();
      const workbook = XLSX.read(new Uint8Array(await file.arrayBuffer()), { type: 'array' });
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      // raw: true เพื่อให้เลขยาว ๆ (เลขบัตร) ไม่ถูกแปลงเป็น 1.23E+12
      return XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: '' });
    });
  } catch (err) {
    return showAlert('อ่านไฟล์ไม่ได้', err.message);
  }

  if (type === 'student') parseStudentRows(rows);
  else parseScoreRows(rows);
}

/** วนทุกแถวข้อมูล (ข้ามหัวตารางและแถวว่าง) พร้อมเลขแถวจริงใน Excel */
function eachDataRow(rows, fn) {
  rows.slice(1).forEach((row, i) => {
    if (!row.some((c) => String(c).trim() !== '')) return;
    fn(row, i + 2);
  });
}

function parseStudentRows(rows) {
  const valid = [];
  const errors = [];
  eachDataRow(rows, (r, line) => {
    const d = {
      exam_id: cellText(r[0]),
      national_id: nationalIdFromCell(r[1]),
      full_name: cellText(r[2]),
      grade_level: normalizeGrade(r[3]),
      previous_school: cellText(r[4]),
      choice_1: normalizeChoice(r[5]),
      choice_2: normalizeChoice(r[6]),
      choice_3: normalizeChoice(r[7]),
    };
    const err = validateStudentInput(d, { rawGrade: cellText(r[3]) });
    if (err) errors.push(`แถว ${line}: ${err}`);
    else valid.push(d);
  });

  state.excelCache = valid;
  renderImportPreview('excel', valid, errors, [
    { label: 'รหัส', get: (d) => d.exam_id },
    { label: 'ชื่อ', get: (d) => d.full_name },
    { label: 'ชั้น', get: (d) => GRADES[d.grade_level].short },
    { label: 'เลือก 1', get: (d) => d.choice_1 },
    { label: 'เลือก 2', get: (d) => d.choice_2 },
    { label: 'เลือก 3', get: (d) => d.choice_3 },
  ]);
}

function parseScoreRows(rows) {
  const valid = [];
  const errors = [];
  eachDataRow(rows, (r, line) => {
    const d = { exam_id: cellText(r[0]) };
    if (!d.exam_id) return errors.push(`แถว ${line}: ไม่มีรหัสสอบ`);
    for (let i = 0; i < SUBJECTS.length; i++) {
      const sub = SUBJECTS[i];
      const raw = r[i + 1];
      const v = raw === '' ? 0 : Number(raw);
      if (!Number.isFinite(v) || v < 0 || v > sub.max) {
        return errors.push(`แถว ${line}: คะแนน${sub.label} "${raw}" ต้องอยู่ระหว่าง 0–${sub.max}`);
      }
      d[sub.key] = v;
    }
    valid.push(d);
  });

  state.scoreCache = valid;
  renderImportPreview('score', valid, errors, [
    { label: 'รหัส', get: (d) => d.exam_id },
    ...SUBJECTS.map((sub) => ({ label: sub.label, get: (d) => d[sub.key] })),
  ]);
}

function renderImportPreview(prefix, valid, errors, columns) {
  $(prefix + '-count').textContent = valid.length;
  $(prefix + '-confirm').disabled = valid.length === 0;

  $(prefix + '-errors').innerHTML = errors.length ? `
    <div class="bg-red-50 border border-red-100 text-red-600 p-3 rounded-xl text-xs mb-3">
      <p class="font-bold mb-1">ข้ามไป ${errors.length} แถว (แก้ในไฟล์แล้วอัปโหลดใหม่ได้)</p>
      <ul class="list-disc ml-5">${errors.slice(0, 10).map((e) => `<li>${esc(e)}</li>`).join('')}</ul>
      ${errors.length > 10 ? `<p class="mt-1">...และอีก ${errors.length - 10} แถว</p>` : ''}
    </div>` : '';

  const shown = valid.slice(0, 10);
  $(prefix + '-table').innerHTML = `
    <thead><tr class="bg-gray-100">${columns.map((c) => `<th class="px-2 py-1">${esc(c.label)}</th>`).join('')}</tr></thead>
    <tbody>${shown.map((d) => `<tr class="border-t">${columns.map((c) => `<td class="px-2 py-1">${esc(c.get(d))}</td>`).join('')}</tr>`).join('')}</tbody>
    ${valid.length > shown.length ? `<tfoot><tr><td colspan="${columns.length}" class="px-2 py-1 text-gray-400">แสดง ${shown.length} จาก ${valid.length} รายการ</td></tr></tfoot>` : ''}`;

  setHidden(prefix + '-preview-area', false);
}

function confirmExcelImport(type) {
  if (type === 'student' && state.excelCache.length) {
    const data = state.excelCache;
    showConfirm('ยืนยัน', `นำเข้า ${data.length} รายการ?`,
      () => mutate('กำลังนำเข้า...', 'createStudentsBulk', { data }, { closeForm: true }));
  } else if (type === 'score' && state.scoreCache.length) {
    const data = state.scoreCache;
    showConfirm('ยืนยัน', `อัปเดตคะแนน ${data.length} รายการ?`,
      () => mutate('กำลังอัปเดตคะแนน...', 'updateScoresBulk', { data }, { closeForm: true }));
  }
}

// ---------- ตรวจและแปลงข้อมูล ----------
function validateStudentInput(d, { requireNationalId = false, rawGrade } = {}) {
  if (!d.exam_id) return 'กรุณากรอกรหัสประจำตัวสอบ';
  if (!d.full_name) return 'กรุณากรอกชื่อ-นามสกุล';
  if (requireNationalId && !d.national_id) return 'กรุณากรอกเลขบัตรประชาชน';
  if (d.national_id && !/^\d+$/.test(d.national_id)) return 'เลขบัตรประชาชนต้องเป็นตัวเลขเท่านั้น';

  const level = levelOf(d.grade_level);
  if (!level) return `ระดับชั้นไม่ถูกต้อง (${rawGrade || d.grade_level || 'ว่าง'})`;

  const picked = [d.choice_1, d.choice_2, d.choice_3].filter(Boolean);
  const unknown = picked.find((c) => !LEVELS[level].programs.includes(c));
  if (unknown) return `ไม่มีโครงการ ${unknown} ในระดับ ${LEVELS[level].label}`;
  if (new Set(picked).size !== picked.length) return 'เลือกโครงการซ้ำกัน';
  return '';
}

function cellText(v) {
  return String(v ?? '').trim();
}

function cleanNationalId(v) {
  return String(v ?? '').replace(/[\s-]/g, '');
}

/** เลขบัตรที่ Excel เก็บเป็นตัวเลขจะเสียเลข 0 ข้างหน้า — เติมกลับให้ครบ 13 หลัก */
function nationalIdFromCell(v) {
  const id = cleanNationalId(v);
  return typeof v === 'number' && id.length < 13 ? id.padStart(13, '0') : id;
}

/** รับได้ทั้ง p6 / P6 / ป.6 / ป6 / ม.3 */
function normalizeGrade(v) {
  const g = String(v ?? '').toLowerCase().replace(/[\s.]/g, '').replace(/^ป/, 'p').replace(/^ม/, 'm');
  return GRADES[g] ? g : '';
}

function normalizeChoice(v) {
  return String(v ?? '').toUpperCase().replace(/\s+/g, '');
}
