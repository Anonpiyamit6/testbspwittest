// ============================================================
//  ตั้งค่าระบบ — ปีการศึกษา ชื่อโรงเรียน ระดับชั้น วิชา อยู่ที่ไฟล์นี้ไฟล์เดียว
// ============================================================

// URL ของ Google Apps Script Web App (Deploy > Manage deployments)
const API_URL = 'https://script.google.com/macros/s/AKfycbzkDOBBuhB-erTc_36OJ3kqVpUE7mh1JpEmSwDfVJMXgpALiLPZ40c470dBODmPQZVOsA/exec';

const APP = {
  title: 'ระบบประกาศผลคะแนน',
  examName: 'การสอบแข่งขันทักษะวิชาการเพชรราชพฤกษ์',
  school: 'โรงเรียนบางสะพานวิทยา จังหวัดประจวบคีรีขันธ์',
  admissionYear: '2569',
  logoUrl: 'https://img2.pic.in.th/pic/-69-1.png',
  developer: 'ครูอานนท์ เมืองแก้ว',
};

const GRADES = {
  p4: { name: 'ประถมศึกษาปีที่ 4', short: 'ป.4' },
  p5: { name: 'ประถมศึกษาปีที่ 5', short: 'ป.5' },
  p6: { name: 'ประถมศึกษาปีที่ 6', short: 'ป.6' },
  m1: { name: 'มัธยมศึกษาปีที่ 1', short: 'ม.1' },
  m3: { name: 'มัธยมศึกษาปีที่ 3', short: 'ม.3' },
  m4: { name: 'มัธยมศึกษาปีที่ 4', short: 'ม.4' },
};

// ระดับที่เปิดรับ — ชั้นและโครงการต้องตรงกับ LEVELS ใน Code.gs
const LEVELS = {
  m1: { label: 'ม.1', grades: ['p4', 'p5', 'p6', 'm1'], defaultGrade: 'p6', programs: ['S&M', 'GATE', 'EIS'], maxChoices: 3 },
  m4: { label: 'ม.4', grades: ['m3', 'm4'], defaultGrade: 'm3', programs: ['SME', 'GATE'], maxChoices: 2 },
};

// ชั้นที่ไม่แสดงส่วน "อันดับโครงการที่เลือก" ในหน้าผู้เข้าสอบ
const GRADES_WITHOUT_PROGRAMS = ['p4', 'p5'];

// วิชาที่สอบ เรียงตามลำดับที่แสดงและลำดับคอลัมน์ในไฟล์ Excel คะแนน (B, C, D, ...)
const SUBJECTS = [
  {
    key: 'science_score', label: 'วิทยาศาสตร์', max: 40,
    theme: { corner: 'bg-blue-50', icon: 'bg-blue-100 text-blue-500', badge: 'text-blue-600 bg-blue-50', bar: 'bg-blue-400' },
    icon: 'M19.428 15.428a2 2 0 00-1.022-.547l-2.384-.477a6 6 0 00-3.86.517l-.318.158a6 6 0 01-3.86.517L6.05 15.21a2 2 0 00-1.806.547M8 4h8l-1 1v5.172a2 2 0 00.586 1.414l5 5c1.26 1.26.367 3.414-1.415 3.414H4.828c-1.782 0-2.674-2.154-1.414-3.414l5-5A2 2 0 009 10.172V5L8 4z',
  },
  {
    key: 'math_score', label: 'คณิตศาสตร์', max: 30,
    theme: { corner: 'bg-red-50', icon: 'bg-red-100 text-red-500', badge: 'text-red-600 bg-red-50', bar: 'bg-red-400' },
    icon: 'M9 7h6m0 10v-3m-3 3h.01M9 17h.01M9 14h.01M12 14h.01M15 11h.01M12 11h.01M9 11h.01M7 21h10a2 2 0 002-2V5a2 2 0 00-2-2H7a2 2 0 00-2 2v14a2 2 0 002 2z',
  },
  {
    key: 'english_score', label: 'ภาษาอังกฤษ', max: 30,
    theme: { corner: 'bg-purple-50', icon: 'bg-purple-100 text-purple-500', badge: 'text-purple-600 bg-purple-50', bar: 'bg-purple-400' },
    icon: 'M3 5h12M9 3v2m1.048 9.5A18.022 18.022 0 016.412 9m6.088 9h7M11 21l5-10 5 10M12.751 5C11.783 10.77 8.07 15.61 3 18.129',
  },
];

const NOT_ADMITTED = 'ไม่ผ่านการคัดเลือก';

// ---------- ตัวช่วยที่อิงค่าตั้งค่าด้านบน ----------
function levelOf(grade) {
  const g = String(grade || '').toLowerCase();
  return Object.keys(LEVELS).find((k) => LEVELS[k].grades.includes(g)) || null;
}

function gradeName(code) {
  const g = GRADES[String(code || '').toLowerCase()];
  return g ? g.name : (code || '-');
}

function maxTotalScore() {
  return SUBJECTS.reduce((sum, s) => sum + s.max, 0);
}
