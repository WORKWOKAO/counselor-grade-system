const express = require('express');
const multer = require('multer');
const XLSX = require('xlsx');
const { v4: uuidv4 } = require('uuid');
const path = require('path');
const fs = require('fs');

const app = express();
const PORT = 8080;

// Middleware
app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.use(express.static(path.join(__dirname, 'public'), {
  etag: false,
  lastModified: false,
  setHeaders: (res, filePath) => {
    if (filePath.endsWith('.html')) {
      res.set('Cache-Control', 'no-store, no-cache, must-revalidate');
      res.set('Pragma', 'no-cache');
      res.set('Expires', '0');
    }
  }
}));

// Ensure directories exist
const uploadDir = path.join(__dirname, 'uploads');
const dataDir = path.join(__dirname, 'data');
if (!fs.existsSync(uploadDir)) fs.mkdirSync(uploadDir, { recursive: true });
if (!fs.existsSync(dataDir)) fs.mkdirSync(dataDir, { recursive: true });

// ===== Simple JSON File Store =====
const storePath = path.join(dataDir, 'store.json');
let store = { users: [], files: [], students: [], signatures: [], comparisons: [] };

function loadStore() {
  try {
    if (fs.existsSync(storePath)) {
      store = JSON.parse(fs.readFileSync(storePath, 'utf-8'));
    }
  } catch(e) { console.error('Store load error:', e); }
  // Ensure default admin
  if (!store.users.find(u => u.username === 'admin')) {
    store.users.push({ id: uuidv4(), username: 'admin', password: 'admin123', name: '辅导员', role: 'admin' });
  }
  saveStore();
}

function saveStore() {
  try { fs.writeFileSync(storePath, JSON.stringify(store, null, 2)); } catch(e) { console.error('Store save error:', e); }
}

loadStore();

// File upload config
const storage = multer.diskStorage({
  destination: (req, file, cb) => cb(null, uploadDir),
  filename: (req, file, cb) => {
    const ext = path.extname(file.originalname);
    cb(null, `${uuidv4()}${ext}`);
  }
});
const upload = multer({ storage, limits: { fileSize: 20 * 1024 * 1024 } });

// Session store (in-memory)
const sessions = {};

function auth(req, res, next) {
  const sid = req.headers.authorization?.replace('Bearer ', '') || req.query.token;
  if (!sid || !sessions[sid]) return res.status(401).json({ error: '未登录' });
  req.user = sessions[sid];
  next();
}

// ===== Excel Parser =====
function parseGradeExcel(filePath) {
  const workbook = XLSX.readFile(filePath);
  const results = [];

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: null });
    if (!rows || rows.length < 5) continue;

    // Find header row (containing "课程名称")
    let headerRowIdx = -1;
    for (let i = 0; i < Math.min(rows.length, 10); i++) {
      if (rows[i] && String(rows[i][0] || '').includes('课程名称')) { headerRowIdx = i; break; }
    }
    if (headerRowIdx === -1) continue;

    // Parse metadata
    let meta = { sheetName, department: '', major: '', grade: '', className: '', semester: '' };
    for (let i = 0; i <= headerRowIdx; i++) {
      const row = rows[i];
      if (!row || !row[0]) continue;
      const text = String(row[0]);
      const deptM = text.match(/院系[:：]\s*(.+?)(?:\s+专业|$)/);
      const majorM = text.match(/专业[:：]\s*(.+?)(?:\s+年级|$)/);
      const gradeM = text.match(/年级[:：]\s*(.+?)(?:\s+班级|$)/);
      const classM = text.match(/班级[:：]\s*(.+?)(?:[（(]|$)/);
      if (deptM) meta.department = deptM[1].trim();
      if (majorM) meta.major = majorM[1].trim();
      if (gradeM) meta.grade = gradeM[1].trim();
      if (classM) meta.className = classM[1].trim();
      for (const val of row) {
        if (val && /^\d{4}-\d{4}-\d+$/.test(String(val).trim())) meta.semester = String(val).trim();
      }
    }

    // Parse course headers
    const headerRow = rows[headerRowIdx];
    const courses = [];
    for (let i = 3; i < headerRow.length; i += 2) {
      const regH = headerRow[i] ? String(headerRow[i]).trim() : '';
      const exH = headerRow[i + 1] ? String(headerRow[i + 1]).trim() : '';
      if (!regH && !exH) continue;
      const hStr = regH || exH;
      const nameM = hStr.match(/^(.+?)\s*[\[（(]/);
      const typeM = hStr.match(/\[([^\]]+)\]/);
      const creditM = hStr.match(/\[(\d+(?:\.\d+)?)\]/);
      const examM = hStr.match(/[（(](.+?)[）)]/);
      courses.push({
        name: nameM ? nameM[1].trim() : hStr.replace(/[\[\]（）()]/g, ''),
        type: typeM ? typeM[1] : '',
        credit: creditM ? parseFloat(creditM[1]) : 0,
        regularCol: i, examCol: i + 1,
        examType: examM ? examM[1] : ''
      });
    }

    // Parse students
    const students = [];
    for (let i = headerRowIdx + 1; i < rows.length; i++) {
      const row = rows[i];
      if (!row || !row[0]) continue;
      const fc = String(row[0]).trim();
      if (fc.includes('备注') || fc.includes('打印时间')) continue;
      if (!/^\d{8,}$/.test(fc)) continue;

      const studentId = fc;
      const name = String(row[1] || '').trim();
      const gender = String(row[2] || '').trim();
      const grades = [];
      for (const course of courses) {
        const rp = parseGradeValue(row[course.regularCol]);
        const ep = parseGradeValue(row[course.examCol]);
        let finalGrade = null, finalType = '';
        if (ep.value !== null) { finalGrade = ep.value; finalType = '考试'; }
        else if (rp.value !== null) { finalGrade = rp.value; finalType = '平时'; }
        grades.push({
          course: course.name, credit: course.credit, type: course.type,
          examType: course.examType,
          regularGrade: rp.value, examGrade: ep.value,
          finalGrade, finalType,
          isRetake: rp.isRetake || ep.isRetake,
          isRetakeCourse: rp.isRetakeCourse || ep.isRetakeCourse
        });
      }
      students.push({ studentId, name, gender, grades });
    }
    results.push({ meta, courses, students, sheetName });
  }
  return results;
}

function parseGradeValue(raw) {
  if (raw === null || raw === undefined || raw === '') return { value: null, isRetake: false, isRetakeCourse: false };
  const str = String(raw).trim();
  if (!str) return { value: null, isRetake: false, isRetakeCourse: false };
  let isRetake = false, isRetakeCourse = false, cleaned = str;
  if (cleaned.includes('$')) { isRetake = true; cleaned = cleaned.replace(/\$/g, ''); }
  if (cleaned.includes('*')) { isRetakeCourse = true; cleaned = cleaned.replace(/\*/g, ''); }
  const num = parseFloat(cleaned);
  return { value: isNaN(num) ? cleaned : num, isRetake, isRetakeCourse };
}

// ===== API Routes =====

app.post('/api/login', (req, res) => {
  const { username, password } = req.body;
  const user = store.users.find(u => u.username === username && u.password === password);
  if (!user) return res.status(401).json({ error: '账号或密码错误' });
  const sid = uuidv4();
  sessions[sid] = { id: user.id, username: user.username, name: user.name };
  res.json({ success: true, token: sid, user: { name: user.name, username: user.username } });
});

app.get('/api/session', (req, res) => {
  const sid = req.headers.authorization?.replace('Bearer ', '');
  if (!sid || !sessions[sid]) return res.json({ logged: false });
  res.json({ logged: true, user: sessions[sid] });
});

app.post('/api/logout', (req, res) => {
  const sid = req.headers.authorization?.replace('Bearer ', '');
  if (sid) delete sessions[sid];
  res.json({ success: true });
});

// Upload file
app.post('/api/upload', auth, upload.single('file'), (req, res) => {
  if (!req.file) return res.status(400).json({ error: '请选择文件' });
  try {
    const filePath = path.join(uploadDir, req.file.filename);
    const parsed = parseGradeExcel(filePath);
    if (!parsed.length || !parsed[0].students.length) {
      return res.status(400).json({ error: '未能解析出学生数据，请确认文件格式为成绩报表' });
    }
    const sheet = parsed[0];
    const fileId = uuidv4();
    const meta = sheet.meta;
    const courses = sheet.courses.map(c => ({ name: c.name, type: c.type, credit: c.credit, examType: c.examType }));

    store.files.push({
      id: fileId, filename: req.file.filename, original_name: req.file.originalname,
      uploaded_by: req.user.id, created_at: new Date().toISOString(),
      row_count: sheet.students.length, meta, courses
    });

    for (const student of sheet.students) {
      store.students.push({ id: uuidv4(), file_id: fileId, ...student });
    }
    saveStore();

    res.json({
      success: true, fileId, fileName: req.file.originalname,
      rowCount: sheet.students.length, meta, courses,
      preview: sheet.students.slice(0, 5)
    });
  } catch(e) {
    console.error('Upload error:', e);
    res.status(500).json({ error: '文件解析失败：' + e.message });
  }
});

// List files
app.get('/api/files', auth, (req, res) => {
  const files = [...store.files].sort((a,b) => new Date(b.created_at) - new Date(a.created_at));
  res.json(files);
});

// Delete file
app.delete('/api/files/:id', auth, (req, res) => {
  const idx = store.files.findIndex(f => f.id === req.params.id);
  if (idx !== -1) {
    const file = store.files[idx];
    try { fs.unlinkSync(path.join(uploadDir, file.filename)); } catch(e) {}
    store.students = store.students.filter(s => s.file_id !== req.params.id);
    store.signatures = store.signatures.filter(s => s.file_id !== req.params.id);
    store.files.splice(idx, 1);
    saveStore();
  }
  res.json({ success: true });
});

// Get file data
app.get('/api/files/:id/data', auth, (req, res) => {
  const page = parseInt(req.query.page) || 1;
  const pageSize = parseInt(req.query.pageSize) || 100;
  const offset = (page - 1) * pageSize;
  const file = store.files.find(f => f.id === req.params.id);
  if (!file) return res.status(404).json({ error: '文件不存在' });
  let students = store.students.filter(s => s.file_id === req.params.id)
    .sort((a,b) => a.studentId.localeCompare(b.studentId));
  const total = students.length;
  students = students.slice(offset, offset + pageSize);
  res.json({ total, page, pageSize, meta: file.meta, courses: file.courses, data: students });
});

// Get all students
app.get('/api/students', auth, (req, res) => {
  const fileId = req.query.fileId;
  let students = fileId
    ? store.students.filter(s => s.file_id === fileId)
    : [...store.students];
  students.sort((a,b) => a.studentId.localeCompare(b.studentId));
  students = students.slice(0, 2000);
  res.json(students.map(s => ({ studentId: s.studentId, name: s.name, gender: s.gender, grades: s.grades })));
});

// Analytics
app.get('/api/analytics', auth, (req, res) => {
  const fileId = req.query.fileId;
  if (!fileId) return res.status(400).json({ error: '请选择文件' });
  const file = store.files.find(f => f.id === fileId);
  if (!file) return res.status(404).json({ error: '文件不存在' });
  const students = store.students.filter(s => s.file_id === fileId);
  const courses = file.courses || [];

  const courseStats = [];
  for (const course of courses) {
    const grades = [];
    let retakeCount = 0, retakeCourseCount = 0, failCount = 0;
    for (const student of students) {
      const grade = student.grades.find(g => g.course === course.name);
      if (grade && grade.finalGrade !== null) {
        const val = typeof grade.finalGrade === 'number' ? grade.finalGrade : parseFloat(grade.finalGrade);
        if (!isNaN(val)) {
          grades.push(val);
          if (grade.isRetake) retakeCount++;
          if (grade.isRetakeCourse) retakeCourseCount++;
          if (val < 60) failCount++;
        }
      }
    }
    if (grades.length === 0) continue;
    const sum = grades.reduce((a,b) => a+b, 0);
    const avg = sum / grades.length;
    const dist = { excellent: 0, good: 0, medium: 0, pass: 0, fail: 0 };
    grades.forEach(v => {
      if (v >= 90) dist.excellent++;
      else if (v >= 80) dist.good++;
      else if (v >= 70) dist.medium++;
      else if (v >= 60) dist.pass++;
      else dist.fail++;
    });
    courseStats.push({
      course: course.name, credit: course.credit, type: course.type,
      avg: avg.toFixed(2), max: Math.max(...grades), min: Math.min(...grades),
      count: grades.length, passRate: ((grades.filter(v=>v>=60).length / grades.length)*100).toFixed(1),
      failCount, retakeCount, retakeCourseCount, distribution: dist
    });
  }

  const maleCount = students.filter(s => s.gender === '男').length;
  const femaleCount = students.filter(s => s.gender === '女').length;
  const allAvgs = courseStats.map(c => parseFloat(c.avg)).filter(a => !isNaN(a));
  const overallAvg = allAvgs.length ? (allAvgs.reduce((a,b)=>a+b,0)/allAvgs.length).toFixed(2) : '0';

  res.json({
    fileId, fileName: file.original_name, meta: file.meta,
    totalStudents: students.length, maleCount, femaleCount, overallAvg, courseStats
  });
});

// File Comparison
app.post('/api/compare', auth, (req, res) => {
  const { file1Id, file2Id } = req.body;
  if (!file1Id || !file2Id) return res.status(400).json({ error: '请选择两个文件' });
  const f1 = store.files.find(f => f.id === file1Id);
  const f2 = store.files.find(f => f.id === file2Id);
  if (!f1 || !f2) return res.status(404).json({ error: '文件不存在' });

  const d1 = store.students.filter(s => s.file_id === file1Id);
  const d2 = store.students.filter(s => s.file_id === file2Id);
  const map1 = new Map(d1.map(s => [s.studentId, s]));
  const map2 = new Map(d2.map(s => [s.studentId, s]));

  const added = [], removed = [], modified = [];
  for (const s2 of d2) {
    if (!map1.has(s2.studentId)) added.push({ studentId: s2.studentId, name: s2.name, gender: s2.gender });
  }
  for (const s1 of d1) {
    if (!map2.has(s1.studentId)) removed.push({ studentId: s1.studentId, name: s1.name, gender: s1.gender });
  }
  for (const s1 of d1) {
    const s2 = map2.get(s1.studentId);
    if (!s2) continue;
    const gradeChanges = [];
    const c1Map = new Map((s1.grades||[]).map(g => [g.course, g]));
    const c2Map = new Map((s2.grades||[]).map(g => [g.course, g]));
    const allCourses = new Set([...c1Map.keys(), ...c2Map.keys()]);
    for (const cn of allCourses) {
      const g1 = c1Map.get(cn), g2 = c2Map.get(cn);
      const v1 = g1 ? g1.finalGrade : null, v2 = g2 ? g2.finalGrade : null;
      if (String(v1) !== String(v2)) {
        gradeChanges.push({
          course: cn, oldGrade: v1, newGrade: v2,
          oldIsRetake: g1?.isRetake||false, newIsRetake: g2?.isRetake||false,
          oldIsRetakeCourse: g1?.isRetakeCourse||false, newIsRetakeCourse: g2?.isRetakeCourse||false
        });
      }
    }
    if (gradeChanges.length > 0 || s1.name !== s2.name) {
      modified.push({ studentId: s1.studentId, name: s2.name, oldName: s1.name, gradeChanges });
    }
  }

  const c1Names = (f1.courses||[]).map(c => c.name);
  const c2Names = (f2.courses||[]).map(c => c.name);
  const addedCourses = c2Names.filter(n => !c1Names.includes(n));
  const removedCourses = c1Names.filter(n => !c2Names.includes(n));

  const compId = uuidv4();
  store.comparisons.push({
    id: compId, file1_id: file1Id, file2_id: file2Id,
    file1_name: f1.original_name, file2_name: f2.original_name,
    result: { addedCount: added.length, modifiedCount: modified.length, removedCount: removed.length },
    created_at: new Date().toISOString()
  });
  saveStore();

  res.json({
    compId, file1Name: f1.original_name, file2Name: f2.original_name,
    added, modified, removed, addedCourses, removedCourses,
    summary: { added: added.length, modified: modified.length, removed: removed.length,
      addedCourses: addedCourses.length, removedCourses: removedCourses.length }
  });
});

// Comparison history
app.get('/api/compare/history', auth, (req, res) => {
  const history = [...store.comparisons].sort((a,b) => new Date(b.created_at) - new Date(a.created_at)).slice(0, 20);
  res.json(history);
});

// Signature management
app.get('/api/signatures', auth, (req, res) => {
  const fileId = req.query.fileId;
  if (!fileId) return res.status(400).json({ error: '请选择文件' });
  const sigs = store.signatures.filter(s => s.file_id === fileId)
    .sort((a,b) => a.student_id.localeCompare(b.student_id));
  const confirmed = sigs.filter(s => s.confirmed).length;
  res.json({ signatures: sigs, total: sigs.length, confirmed, pending: sigs.length - confirmed });
});

// Generate signature links
app.post('/api/signatures/generate', auth, (req, res) => {
  const { fileId } = req.body;
  if (!fileId) return res.status(400).json({ error: '请选择文件' });
  store.signatures = store.signatures.filter(s => s.file_id !== fileId);
  const students = store.students.filter(s => s.file_id === fileId).sort((a,b) => a.studentId.localeCompare(b.studentId));
  const results = [];
  // Determine base URL reliably
  const proto = req.protocol || 'http';
  const host = req.get('host') || 'localhost:' + PORT;
  const baseUrl = proto + '://' + host;
  for (const student of students) {
    const token = uuidv4().substring(0, 12);
    const sigId = uuidv4();
    store.signatures.push({
      id: sigId, file_id: fileId, student_id: student.studentId,
      student_name: student.name, token, confirmed: 0,
      confirmed_at: null, ip: null, created_at: new Date().toISOString()
    });
    results.push({
      id: sigId, studentId: student.studentId, studentName: student.name,
      link: baseUrl + '/confirm.html?token=' + token, token,
      shortToken: token
    });
  }
  saveStore();
  res.json({ success: true, signatures: results, total: results.length, baseUrl });
});

// Student confirmation info (no auth)
app.get('/api/confirm/info', (req, res) => {
  const { token } = req.query;
  const sig = store.signatures.find(s => s.token === token);
  if (!sig) return res.status(404).json({ error: '链接无效' });
  const file = store.files.find(f => f.id === sig.file_id);
  const user = store.users.find(u => u.id === file?.uploaded_by);
  const student = store.students.find(s => s.file_id === sig.file_id && s.studentId === sig.student_id);
  res.json({
    id: sig.id, studentId: sig.student_id, studentName: sig.student_name,
    fileName: file?.original_name, counselorName: user?.name,
    confirmed: sig.confirmed, confirmedAt: sig.confirmed_at, createdAt: sig.created_at,
    meta: file?.meta || {}, courses: file?.courses || [],
    grades: student?.grades || []
  });
});

// Submit confirmation
app.post('/api/confirm/:token', (req, res) => {
  const { token } = req.params;
  const sig = store.signatures.find(s => s.token === token);
  if (!sig) return res.status(404).json({ error: '链接无效' });
  if (sig.confirmed) return res.status(400).json({ error: '已确认，无需重复操作' });
  sig.confirmed = 1;
  sig.confirmed_at = new Date().toISOString();
  sig.ip = req.ip || 'unknown';
  saveStore();
  res.json({ success: true, message: '确认成功！' });
});

app.get('/', (req, res) => { res.redirect('/login.html'); });

app.listen(PORT, () => {
  console.log(`辅导员成绩管理系统运行中 http://localhost:${PORT}`);
  console.log(`默认账号: admin  密码: admin123`);
});
