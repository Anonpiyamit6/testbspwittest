// ============================================================
//  หน้าประกาศผลของผู้เข้าสอบ
// ============================================================

function renderStudent() {
  const s = state.student;
  if (!s) return renderLogin();

  const grade = String(s.grade_level || '').toLowerCase();
  const level = levelOf(grade);
  const showPrograms = level && !GRADES_WITHOUT_PROGRAMS.includes(grade);
  const choiceCount = level ? LEVELS[level].maxChoices : 0;

  const scores = SUBJECTS.map((sub) => {
    const value = Number(s[sub.key]) || 0;
    const pct = sub.max ? Math.min(100, Math.max(0, (value / sub.max) * 100)) : 0;
    return { ...sub, value, pct };
  });
  const total = scores.reduce((sum, x) => sum + x.value, 0);
  const maxTotal = maxTotalScore();

  $('app').innerHTML = `
<div class="h-full bg-[#fdfbf7] overflow-auto">
  <div class="gradient-bg h-48 w-full absolute top-0 left-0 z-0 rounded-b-[3rem] shadow-lg opacity-90"></div>
  <div class="relative z-10 max-w-4xl mx-auto p-4 pt-8 pb-10">

    <div class="flex justify-between items-start mb-6">
      <div class="flex flex-col">
        <span class="text-lg md:text-xl font-bold text-lime-900 leading-tight">ประกาศผลคะแนนการสอบ</span>
        <span class="text-lg md:text-xl font-bold text-lime-900 leading-tight">${esc(APP.examName.replace(/^การสอบ/, ''))}</span>
        <span class="text-lg md:text-xl font-bold text-lime-900 leading-tight">ปีการศึกษา ${esc(APP.admissionYear)}</span>
        <span class="text-lime-800 font-medium text-sm mt-2">${esc(APP.school)}</span>
      </div>
      <button onclick="logout()" class="shrink-0 bg-white/80 backdrop-blur-sm text-red-500 hover:bg-red-500 hover:text-white px-4 py-2 rounded-full text-xs font-bold shadow-sm transition-all border border-red-100 ml-2">ออกจากระบบ</button>
    </div>

    <div class="bg-white rounded-[2rem] p-6 shadow-xl mb-6 relative overflow-hidden border border-lime-100">
      <div class="absolute top-0 right-0 w-32 h-32 bg-lime-50 rounded-full -mr-10 -mt-10 opacity-60"></div>
      <div class="relative z-10 text-center md:text-left">
        <h2 class="text-2xl font-bold text-gray-800 mb-1">${esc(s.full_name)}</h2>
        <p class="text-lime-600 font-medium mb-4 text-sm">${esc(gradeName(grade))}</p>
        <div class="grid grid-cols-1 gap-3 text-gray-600 text-sm">
          ${infoRow('เลขประจำตัวสอบ', s.exam_id)}
          ${infoRow('โรงเรียนปัจจุบัน', s.previous_school || '-')}
        </div>
      </div>
    </div>

    ${s.admission_result ? admissionCard(s.admission_result) : ''}

    ${showPrograms ? `
    <div class="mb-8">
      <h3 class="text-gray-600 font-bold text-lg mb-4 ml-2 flex items-center gap-2"><span class="text-lime-500">${icon('clipboard')}</span>อันดับโครงการที่เลือก</h3>
      <div class="grid grid-cols-1 md:grid-cols-3 gap-3">
        ${[1, 2, 3].slice(0, choiceCount).map((n) => choiceCard(n, s['choice_' + n])).join('')}
      </div>
    </div>` : ''}

    <h3 class="text-gray-600 font-bold text-lg mb-4 ml-2 flex items-center gap-2"><span class="text-lime-500">${icon('chart')}</span>คะแนนรายวิชา</h3>
    <div class="grid grid-cols-1 md:grid-cols-3 gap-4 mb-6">
      ${scores.map(subjectCard).join('')}
    </div>

    <div class="bg-gradient-to-br from-amber-50 via-orange-50 to-white rounded-3xl p-6 border border-amber-100 text-center shadow-sm">
      <p class="text-amber-700 font-bold uppercase tracking-widest text-xs mb-2">คะแนนรวม ${SUBJECTS.length} วิชา (เต็ม ${maxTotal})</p>
      <p class="text-5xl font-black text-amber-500 drop-shadow-sm tracking-tight">${total.toFixed(2)}</p>
      <span class="inline-block text-xs font-bold text-amber-700 bg-amber-100/50 px-4 py-1.5 rounded-full mt-3 border border-amber-200">คิดเป็นร้อยละ ${((total / maxTotal) * 100).toFixed(1)}</span>
    </div>

    <p class="mt-8 mb-4 text-center border-t border-gray-200/50 pt-4 text-xs text-gray-400 font-medium">พัฒนาระบบโดย ${esc(APP.developer)}</p>
  </div>
</div>`;
}

function infoRow(label, value) {
  return `<div class="bg-gray-50 px-4 py-3 rounded-xl border border-gray-100 flex justify-between gap-4"><span>${esc(label)}</span><span class="font-bold text-gray-800 truncate">${esc(value)}</span></div>`;
}

function choiceCard(n, value) {
  const dot = ['bg-lime-500', 'bg-lime-400', 'bg-lime-300'][n - 1];
  return `
<div class="bg-white border-2 border-lime-100 p-4 rounded-2xl flex items-center gap-4 shadow-sm relative overflow-hidden ${value ? '' : 'opacity-50 grayscale'}">
  <div class="${dot} text-white w-8 h-8 rounded-full flex items-center justify-center font-bold text-sm shrink-0 shadow-md">${n}</div>
  <div class="flex flex-col z-10">
    <span class="text-[10px] text-gray-400 font-bold uppercase">อันดับที่ ${n}</span>
    <span class="font-bold text-gray-700 text-lg">${esc(value || '-')}</span>
  </div>
  <div class="absolute right-[-10px] bottom-[-10px] text-lime-50 opacity-50 font-black text-6xl pointer-events-none">${n}</div>
</div>`;
}

function subjectCard(x) {
  return `
<div class="bg-white p-5 rounded-2xl shadow-sm border border-gray-100 flex flex-col gap-2 relative overflow-hidden group hover:shadow-md transition-shadow">
  <div class="absolute right-0 top-0 w-16 h-16 ${x.theme.corner} rounded-bl-full -mr-2 -mt-2 transition-transform group-hover:scale-110"></div>
  <div class="flex justify-between items-center mb-1 relative z-10">
    <div class="flex items-center gap-2">
      <div class="w-8 h-8 ${x.theme.icon} rounded-full flex items-center justify-center">${icon(x.icon, 'w-4 h-4')}</div>
      <span class="text-gray-600 text-xs font-bold uppercase tracking-wider">${esc(x.label)}</span>
    </div>
    <span class="text-[10px] text-gray-400 font-bold bg-gray-50 px-2 py-0.5 rounded-full border border-gray-100">เต็ม ${x.max}</span>
  </div>
  <div class="flex justify-between items-end relative z-10">
    <span class="text-3xl font-bold text-gray-800">${formatScore(x.value)}</span>
    <span class="text-[10px] font-bold ${x.theme.badge} px-2 py-1 rounded-lg">ร้อยละ ${x.pct.toFixed(1)}</span>
  </div>
  <div class="w-full bg-gray-100 h-2 rounded-full overflow-hidden mt-3 relative z-10"><div class="${x.theme.bar} h-2 rounded-full" style="width:${x.pct}%"></div></div>
</div>`;
}

function admissionCard(result) {
  const passed = result !== NOT_ADMITTED;
  return passed
    ? `<div class="bg-lime-500 text-white rounded-3xl p-6 mb-6 text-center shadow-lg">
         <p class="text-sm font-bold opacity-90">ผลการคัดเลือก</p>
         <p class="text-2xl font-black mt-1">ผ่านการคัดเลือก โครงการ ${esc(result)}</p>
       </div>`
    : `<div class="bg-white border-2 border-gray-200 rounded-3xl p-6 mb-6 text-center">
         <p class="text-sm font-bold text-gray-400">ผลการคัดเลือก</p>
         <p class="text-xl font-bold text-gray-600 mt-1">${esc(result)}</p>
       </div>`;
}
