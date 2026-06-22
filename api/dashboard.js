const path = require('path');
const ExcelJS = require('exceljs');

const EXCEL_FILE = process.env.EXCEL_FILE || 'ANALISIS AKADEMIK SKBK 2026.xlsx';
const EXCEL_PATH = path.join(process.cwd(), 'data', EXCEL_FILE);

const SUBJECTS = [
  { key: 'bm', code: 'BM', name: 'Bahasa Melayu', aliases: ['bahasa melayu', 'bm'], fallbackStart: 3 },
  { key: 'bi', code: 'BI', name: 'Bahasa Inggeris', aliases: ['bahasa inggeris', 'bi'], fallbackStart: 13 },
  { key: 'sn', code: 'SN', name: 'Sains', aliases: ['sains', 'sn'], fallbackStart: 23 },
  { key: 'mt', code: 'MT', name: 'Matematik', aliases: ['matematik', 'mt'], fallbackStart: 33 }
];

const CHECKPOINTS = [
  { key: 'tov', label: 'TOV' },
  { key: 'oti1', label: 'OTI1' },
  { key: 'oti2', label: 'OTI2' },
  { key: 'oti3', label: 'OTI3' },
  { key: 'etr', label: 'ETR' }
];

module.exports = async function handler(req, res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Cache-Control', 's-maxage=120, stale-while-revalidate=300');

  try {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(EXCEL_PATH);

    const classSheets = workbook.worksheets
      .map(ws => ws.name)
      .filter(name => cleanClassName(name));

    let students = [];
    const warnings = [];

    for (const sheetName of classSheets) {
      const ws = workbook.getWorksheet(sheetName);
      const kelas = cleanClassName(sheetName);
      if (!ws || !kelas) continue;
      students = students.concat(parseClassSheet(ws, sheetName, kelas, warnings));
    }

    students = removeDuplicates(students);
    students.sort((a, b) => classSort(a.kelas, b.kelas) || a.sourceRow - b.sourceRow || a.nama.localeCompare(b.nama));
    students.forEach((s, i) => {
      s.bil = i + 1;
    });

    const summary = buildSummary(students, classSheets, warnings);

    return res.status(200).json({
      success: true,
      message: `${students.length} murid dibaca daripada ${classSheets.length} tab kelas.`,
      source: EXCEL_FILE,
      lastUpdated: new Date().toLocaleString('ms-MY', { timeZone: 'Asia/Kuala_Lumpur' }),
      sheetNames: classSheets,
      warnings,
      students,
      summary
    });
  } catch (err) {
    return res.status(500).json({
      success: false,
      message: 'Gagal baca fail Excel.',
      error: String(err && err.stack ? err.stack : err),
      students: [],
      summary: emptySummary()
    });
  }
};

function parseClassSheet(ws, sheetName, kelas, warnings) {
  const result = [];
  const maxCol = Math.max(ws.columnCount || 0, 90);
  const values = [];

  for (let r = 1; r <= Math.min(ws.rowCount, 10); r++) {
    values.push(rowValues(ws, r, maxCol));
  }

  const columnMap = detectColumnMap(values);

  for (let r = 1; r <= ws.rowCount; r++) {
    const row = rowValues(ws, r, maxCol);
    const rowText = normalize(row.join(' '));
    if (!rowText || isTrashRow(rowText)) continue;

    const bilIndex = findBilIndex(row);
    if (bilIndex < 0) continue;

    let nama = '';
    const combined = splitBilAndName(row[bilIndex]);
    if (combined.name) {
      nama = cleanName(combined.name);
    } else {
      const nameIndex = findNameIndex(row, bilIndex, columnMap.firstSubjectStart);
      if (nameIndex >= 0) nama = cleanName(row[nameIndex]);
    }

    if (!nama) continue;

    const bilCell = ws.getRow(r).getCell(bilIndex + 1);
    const student = makeStudent(row, kelas, nama, sheetName, r, columnMap, cellBackgroundHex(bilCell));
    if (isValidStudent(student)) result.push(student);
  }

  if (!result.length) warnings.push(`Tiada murid dibaca pada tab ${sheetName}.`);
  return result;
}

function rowValues(ws, rowNumber, maxCol) {
  const row = ws.getRow(rowNumber);
  const values = [];
  for (let c = 1; c <= maxCol; c++) {
    values.push(cellText(row.getCell(c)));
  }
  return values;
}

function cellText(cell) {
  if (!cell || cell.value === null || cell.value === undefined) return '';
  if (cell.text !== undefined && cell.text !== null) return String(cell.text).trim();
  if (typeof cell.value === 'object' && cell.value.text) return String(cell.value.text).trim();
  if (typeof cell.value === 'object' && cell.value.result !== undefined) return String(cell.value.result).trim();
  return String(cell.value).trim();
}

function detectColumnMap(values) {
  const starts = {};
  SUBJECTS.forEach(sub => {
    starts[sub.key] = sub.fallbackStart;
  });

  for (let r = 0; r < Math.min(values.length, 8); r++) {
    const row = values[r] || [];
    for (let c = 0; c < row.length; c++) {
      const cell = normalize(row[c]);
      if (!cell) continue;
      SUBJECTS.forEach(sub => {
        if (sub.aliases.some(alias => cell === alias || cell.includes(alias)) && c >= 2) {
          starts[sub.key] = c + 1;
        }
      });
    }
  }

  const subjectStarts = SUBJECTS.map(sub => starts[sub.key]).filter(isRealNumber).map(Number);
  return { starts, firstSubjectStart: subjectStarts.length ? Math.min(...subjectStarts) : 3 };
}

function makeStudent(row, kelas, nama, sheetName, sourceRow, columnMap, bilColor) {
  const s = {
    bil: 0,
    original_bil: parseStudentNumber(row[0]),
    sheet: sheetName,
    sourceRow,
    kelas,
    nama,
    pindah: /\bPINDAH\b/i.test(nama),
    red_focus: isRedColor(bilColor),
    missing_tp_count: 0,
    missing_tp_detail: [],
    data_points: 0
  };

  SUBJECTS.forEach(sub => {
    CHECKPOINTS.forEach(cp => {
      s[`${sub.key}_${cp.key}_markah`] = null;
      s[`${sub.key}_${cp.key}_tp`] = null;
    });
  });

  SUBJECTS.forEach(sub => fillSubject(s, row, sub, columnMap.starts[sub.key]));
  calculateStudent(s);
  return s;
}

function fillSubject(s, row, subject, start1Based) {
  const start = Number(start1Based) - 1;
  CHECKPOINTS.forEach((cp, i) => {
    const markKey = `${subject.key}_${cp.key}_markah`;
    const tpKey = `${subject.key}_${cp.key}_tp`;
    const mark = parseMarkah(row[start + (i * 2)]);
    const tpValue = parseTp(row[start + (i * 2) + 1]);

    s[markKey] = mark;
    s[tpKey] = tpValue;

    if (isRealNumber(mark)) s.data_points++;
    if (isRealNumber(tpValue)) s.data_points++;

    if (isRealNumber(mark) && !isRealNumber(tpValue)) {
      s.missing_tp_count++;
      s.missing_tp_detail.push(`${subject.code} ${cp.label}`);
    }
  });
}

function calculateStudent(s) {
  CHECKPOINTS.forEach(cp => {
    const marks = SUBJECTS.map(sub => s[`${sub.key}_${cp.key}_markah`]).filter(isRealNumber);
    const tps = SUBJECTS.map(sub => s[`${sub.key}_${cp.key}_tp`]).filter(isRealNumber);
    s[`avg_${cp.key}_markah`] = average(marks);
    s[`avg_${cp.key}_tp`] = average(tps);
    s[`grade_${cp.key}`] = gradeFromMark(s[`avg_${cp.key}_markah`]);
  });

  s.status = getStudentStatus(s);
  s.fokus_subjek = getFocusSubject(s);
  s.tp_semak = s.missing_tp_detail.length ? s.missing_tp_detail.slice(0, 4).join(', ') : '-';
  s.has_tov_data = hasTovData(s);
}

function getStudentStatus(s) {
  if (s.pindah) return 'Pindah';
  if (s.red_focus) return 'Murid Fokus';
  if (s.data_points === 0) return 'Data Tidak Lengkap';
  if (!hasTovData(s)) return 'Data TOV Kosong';
  return 'Stabil';
}

function hasTovData(s) {
  return SUBJECTS.some(sub => isRealNumber(s[`${sub.key}_tov_markah`]) || isRealNumber(s[`${sub.key}_tov_tp`]));
}

function getFocusSubject(s) {
  const scored = SUBJECTS.map(sub => {
    const markah = s[`${sub.key}_tov_markah`];
    const tp = s[`${sub.key}_tov_tp`];
    return {
      name: sub.name,
      markah,
      tp,
      score: (isRealNumber(tp) && tp <= 2 ? 20 : 0) + (isRealNumber(markah) && markah < 40 ? 20 : 0)
    };
  }).filter(x => isRealNumber(x.markah) || isRealNumber(x.tp));

  if (!scored.length) return '-';
  scored.sort((a, b) => b.score - a.score || safeNumber(a.markah, 999) - safeNumber(b.markah, 999));
  return scored[0].score > 0 ? scored[0].name : 'Murid Fokus';
}

function buildSummary(students, sheetNames, warnings) {
  const classes = unique(students.map(s => s.kelas)).filter(Boolean).sort(classSort);
  const subjectSummary = SUBJECTS.map(sub => buildSubjectSummary(students, sub));
  const focusStudents = students.filter(s => s.red_focus).sort((a, b) => classSort(a.kelas, b.kelas) || a.sourceRow - b.sourceRow);

  return {
    totalStudents: students.length,
    totalClasses: classes.length,
    totalSheets: sheetNames.length,
    classes,
    subjectSummary,
    classSummary: classes.map(kelas => {
      const list = students.filter(s => s.kelas === kelas);
      return {
        kelas,
        total: list.length,
        avgTovMark: average(list.map(s => s.avg_tov_markah).filter(isRealNumber)),
        focusCount: list.filter(s => s.red_focus).length
      };
    }),
    focusStudents,
    bestStudents: students.filter(s => isRealNumber(s.avg_tov_markah)).sort((a, b) => b.avg_tov_markah - a.avg_tov_markah).slice(0, 10),
    quality: {
      redFocusCount: focusStudents.length,
      missingTpCells: sum(students.map(s => s.missing_tp_count)),
      warnings
    },
    avgTovMark: average(students.map(s => s.avg_tov_markah).filter(isRealNumber)),
    avgOti1Mark: average(students.map(s => s.avg_oti1_markah).filter(isRealNumber)),
    avgOti2Mark: average(students.map(s => s.avg_oti2_markah).filter(isRealNumber)),
    avgOti3Mark: average(students.map(s => s.avg_oti3_markah).filter(isRealNumber)),
    avgEtrMark: average(students.map(s => s.avg_etr_markah).filter(isRealNumber))
  };
}

function buildSubjectSummary(students, sub) {
  return {
    key: sub.key,
    code: sub.code,
    name: sub.name,
    avgTovMark: average(students.map(s => s[`${sub.key}_tov_markah`]).filter(isRealNumber)),
    avgOti1Mark: average(students.map(s => s[`${sub.key}_oti1_markah`]).filter(isRealNumber)),
    avgEtrMark: average(students.map(s => s[`${sub.key}_etr_markah`]).filter(isRealNumber)),
    focusCount: students.filter(s => s.red_focus).length,
    redFocusCount: students.filter(s => s.red_focus).length
  };
}

function cellBackgroundHex(cell) {
  const fg = cell && cell.fill && cell.fill.fgColor;
  if (!fg) return '#ffffff';
  if (fg.argb && /^[0-9A-Fa-f]{8}$/.test(fg.argb)) return `#${fg.argb.slice(2).toLowerCase()}`;
  if (fg.argb && /^[0-9A-Fa-f]{6}$/.test(fg.argb)) return `#${fg.argb.toLowerCase()}`;
  if (fg.rgb && /^[0-9A-Fa-f]{6}$/.test(fg.rgb)) return `#${fg.rgb.toLowerCase()}`;
  return '#ffffff';
}

function isRedColor(color) {
  const text = String(color || '').trim().toLowerCase();
  const match = text.match(/^#([0-9a-f]{6})$/);
  if (!match) return false;

  const r = parseInt(match[1].slice(0, 2), 16);
  const g = parseInt(match[1].slice(2, 4), 16);
  const b = parseInt(match[1].slice(4, 6), 16);
  return r >= 190 && r > g + 20 && r > b + 20;
}

function isValidStudent(s) {
  if (!s.nama || !s.kelas) return false;
  if (isTrashName(s.nama)) return false;
  return s.data_points > 0;
}

function findBilIndex(row) {
  for (let c = 0; c < Math.min(row.length, 3); c++) {
    if (isStudentNumber(row[c])) return c;
  }
  return -1;
}

function findNameIndex(row, bilIndex, firstSubjectStart1Based) {
  const from = bilIndex + 1;
  const to = Math.max(from, Math.min(row.length - 1, firstSubjectStart1Based - 2));
  for (let c = from; c <= to; c++) {
    if (cleanName(row[c])) return c;
  }
  return -1;
}

function splitBilAndName(value) {
  const match = String(value || '').trim().match(/^(\d{1,2})\s+(.+)$/);
  return match ? { bil: Number(match[1]), name: match[2] } : { bil: parseStudentNumber(value), name: '' };
}

function parseStudentNumber(value) {
  const match = String(value || '').trim().match(/^(\d{1,2})(?:\s|$|[.)-])/);
  if (!match) return null;
  const n = Number(match[1]);
  return Number.isInteger(n) && n > 0 && n < 100 ? n : null;
}

function isStudentNumber(value) {
  return isRealNumber(parseStudentNumber(value));
}

function cleanName(value) {
  const text = String(value || '').trim().replace(/^\d+\s*[.)\-:]*\s*/, '').replace(/\s+/g, ' ');
  if (!text || text.length < 3 || /^\d+$/.test(text) || !/[A-Za-z]/.test(text) || isTrashName(text)) return '';
  return text.toUpperCase();
}

function isTrashName(value) {
  const text = normalize(value);
  return ['nama', 'nama murid', 'murid', 'kelas', 'bil', 'gred', 'markah', 'tov', 'oti', 'etr', 'tp', 'jumlah', 'purata', 'rumusan', 'analisis'].includes(text);
}

function isTrashRow(text) {
  return ['jumlah tahap', 'jumlah tp', 'jumlah murid', 'jumlah keseluruhan', 'tahap penguasaan', 'mata pelajaran', 'analisis kelas', 'senarai murid'].some(x => text.includes(x));
}

function cleanClassName(value) {
  const text = String(value || '').toUpperCase().replace(/\s+/g, ' ').trim();
  if (!text || /^(DATA|ANALISIS|RUMUSAN|SENARAI)\b/.test(text)) return '';
  const exact = text.match(/\b([1-6])\s*(CERDIK|BIJAK|PINTAR|ARIF|BESTARI|GIGIH|JUJUR|AMANAH|RAJIN|IKHLAS|DINAMIK|KREATIF|CEKAP|GEMILANG|MAJU|SUKSES|INOVATIF)\b/);
  if (exact) return `${exact[1]} ${exact[2]}`;
  const flexible = text.match(/^([1-6])\s+([A-Z]{3,20})$/);
  if (flexible && !['DATA', 'ANALISIS', 'RUMUSAN', 'MARKAH', 'MURID', 'KELAS'].includes(flexible[2])) return `${flexible[1]} ${flexible[2]}`;
  return '';
}

function parseMarkah(value) {
  const text = String(value ?? '').trim().replace('%', '').replace(/,/g, '');
  if (!/^-?\d+(\.\d+)?$/.test(text)) return null;
  const n = Number(text);
  return Number.isFinite(n) && n >= 0 && n <= 100 ? n : null;
}

function parseTp(value) {
  const text = String(value ?? '').trim();
  if (!text) return null;
  const match = text.match(/\b(?:TP|TAHAP)\s*[:\-]?\s*([1-6])\b/i);
  if (match) return Number(match[1]);
  return /^[1-6](\.0+)?$/.test(text) ? Number(text) : null;
}

function gradeFromMark(mark) {
  if (!isRealNumber(mark)) return '-';
  const n = Number(mark);
  if (n >= 90) return 'A';
  if (n >= 75) return 'B';
  if (n >= 60) return 'C';
  if (n >= 45) return 'D';
  if (n >= 31) return 'E';
  return 'G';
}

function average(arr) {
  const clean = arr.filter(isRealNumber).map(Number);
  if (!clean.length) return null;
  return Math.round((sum(clean) / clean.length) * 100) / 100;
}

function sum(arr) {
  return arr.reduce((a, b) => a + Number(b || 0), 0);
}

function isRealNumber(value) {
  return value !== null && value !== undefined && value !== '' && Number.isFinite(Number(value));
}

function safeNumber(value, fallback) {
  return isRealNumber(value) ? Number(value) : fallback;
}

function normalize(value) {
  return String(value || '').toLowerCase().replace(/[()_\-\/\\:|.,]/g, ' ').replace(/\s+/g, ' ').trim();
}

function unique(arr) {
  return [...new Set(arr.filter(Boolean))];
}

function removeDuplicates(students) {
  const byKey = {};
  students.forEach(s => {
    const key = normalize(`${s.kelas} ${s.nama.replace(/\bPINDAH\b/g, '')}`);
    if (!byKey[key] || s.data_points > byKey[key].data_points) byKey[key] = s;
  });
  return Object.values(byKey);
}

function classSort(a, b) {
  const pa = parseClass(a);
  const pb = parseClass(b);
  if (pa.year !== pb.year) return pa.year - pb.year;
  return pa.name.localeCompare(pb.name);
}

function parseClass(kelas) {
  const match = String(kelas || '').match(/^(\d+)\s+(.+)$/);
  return match ? { year: Number(match[1]), name: match[2] } : { year: 99, name: String(kelas || '') };
}

function emptySummary() {
  return {
    totalStudents: 0,
    totalClasses: 0,
    classes: [],
    subjectSummary: [],
    classSummary: [],
    focusStudents: [],
    bestStudents: [],
    quality: { redFocusCount: 0, missingTpCells: 0, warnings: [] }
  };
}
