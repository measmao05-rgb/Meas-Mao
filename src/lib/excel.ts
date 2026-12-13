import * as XLSX from 'xlsx';
import {
  buildAssignmentDocId,
  DEFAULT_SCHOOL_NAME,
  formatClassLabel,
  getDisabledSubjectsForGrade,
  getStrictSectionsForGrade,
  getSubjectMaxScore,
  GRADE_11_12_SCIENCE_SECTIONS,
  GRADE_11_12_SOCIAL_SECTIONS,
  GRADES,
  isSectionAllowedForGrade,
  normalizeSection,
  SUBJECTS,
  VALIDATION_LIMITS,
} from '../constants/school';
import type {
  CellCompletion,
  ClassGroup,
  Gender,
  GradeLevel,
  ParsedExcelRow,
  ScoreRecord,
  Student,
  SubjectId,
  TeacherAssignment,
} from '../types/school';

function normalizeHeader(header: string): string {
  return header.trim().toLowerCase().replace(/[\s_\-./]+/g, '');
}

function parseGender(raw: unknown): Gender | null {
  const s = String(raw ?? '').trim().toLowerCase();
  if (!s) return null;
  if (['ប្រុស', 'ប', 'm', 'male', 'boy', '1'].includes(s)) return 'ប្រុស';
  if (['ស្រី', 'ស', 'f', 'female', 'girl', '2'].includes(s)) return 'ស្រី';
  if (s.includes('ស្រី') || s.startsWith('f')) return 'ស្រី';
  if (s.includes('ប្រុស') || s.startsWith('m')) return 'ប្រុស';
  return null;
}

function formatExcelDate(raw: unknown): string {
  if (raw === null || raw === undefined || raw === '') return '';
  if (typeof raw === 'number' && Number.isFinite(raw) && raw > 1000 && raw < 100000) {
    const parsed = XLSX.SSF.parse_date_code(raw);
    if (parsed && parsed.y && parsed.m && parsed.d) {
      const y = String(parsed.y).padStart(4, '0');
      const m = String(parsed.m).padStart(2, '0');
      const d = String(parsed.d).padStart(2, '0');
      return `${y}-${m}-${d}`;
    }
  }
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    const y = raw.getFullYear();
    const m = String(raw.getMonth() + 1).padStart(2, '0');
    const d = String(raw.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  const str = String(raw).trim();
  const dmy = str.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);
  if (dmy) {
    const [, d, m, y] = dmy;
    return `${y}-${m.padStart(2, '0')}-${d.padStart(2, '0')}`;
  }
  return str.slice(0, VALIDATION_LIMITS.dobMax);
}

function parseGradeAndSection(
  rawGrade: unknown,
  rawSection: unknown
): { grade: GradeLevel | null; section: string; streamError?: string } {
  let gStr = String(rawGrade ?? '')
    .trim()
    .replace(/ថ្នាក់ទី|ថ្នាក់|grade/gi, '')
    .trim();
  let sStr = String(rawSection ?? '')
    .trim()
    .replace(/ផ្នែក|section/gi, '')
    .trim();

  // Convert Khmer digits to ASCII digits
  const khmerDigits = '០១២៣៤៥៦៧៨៩';
  gStr = gStr.replace(/[០-៩]/g, (ch) => String(khmerDigits.indexOf(ch)));

  const normalizedSpace = gStr.replace(/\s+/g, ' ');

  // Match number + optional stream + optional trailing section
  const match = normalizedSpace.match(/^(7|8|9|10|11|12)\s*(.*)$/);
  if (!match) {
    return { grade: null, section: normalizeSection(sStr) };
  }

  const num = match[1];
  const rest = match[2].trim();

  if (!sStr && rest) {
    // e.g. "7A", "11A", "12G", or "11 វិទ្យាសាស្ត្រ G"
    const trailingSec = rest.match(/([A-Za-z0-9]{1,3})$/);
    if (
      trailingSec &&
      !rest.endsWith('វិទ្យាសាស្ត្រ') &&
      !rest.endsWith('សង្គម') &&
      !rest.endsWith('វិជ្ជាជីវៈ')
    ) {
      sStr = trailingSec[1];
    }
  }

  const cleanSection = normalizeSection(sStr);

  if (num === '7' || num === '8' || num === '9') {
    return { grade: num, section: cleanSection };
  }

  const isVocational = rest.includes('វិជ្ជាជីវ') || rest.toLowerCase().includes('voc');
  const isSocial = rest.includes('សង្គម') || rest.toLowerCase().includes('social');
  const isScience = !isSocial && (rest.includes('វិទ្យាសាស្ត្រ') || rest.toLowerCase().includes('sci'));

  if (num === '10') {
    return { grade: '10', section: cleanSection };
  }

  // Grade 11 and Grade 12 strict rule: A-F = វិទ្យាសាស្ត្រសង្គម, G-H = វិទ្យាសាស្ត្រ, nothing else
  if (isVocational) {
    return {
      grade: null,
      section: cleanSection,
      streamError: `ថ្នាក់ទី ${num} មិនមានថ្នាក់វិជ្ជាជីវៈទេ (មានតែ A–F វិទ្យាសាស្ត្រសង្គម និង G–H វិទ្យាសាស្ត្រ)`,
    };
  }

  const inSocialSections = (GRADE_11_12_SOCIAL_SECTIONS as readonly string[]).includes(cleanSection);
  const inScienceSections = (GRADE_11_12_SCIENCE_SECTIONS as readonly string[]).includes(cleanSection);

  // Infer exact Grade 11/12 stream directly from section letter (A-F = Social, G-H = Science)
  if (inScienceSections) {
    return { grade: `${num} វិទ្យាសាស្ត្រ` as GradeLevel, section: cleanSection };
  }
  if (inSocialSections) {
    return { grade: `${num} វិទ្យាសាស្ត្រសង្គម` as GradeLevel, section: cleanSection };
  }

  if (isSocial) {
    const grade = `${num} វិទ្យាសាស្ត្រសង្គម` as GradeLevel;
    return { grade, section: cleanSection };
  }
  if (isScience) {
    const grade = `${num} វិទ្យាសាស្ត្រ` as GradeLevel;
    return { grade, section: cleanSection };
  }

  if (GRADES.includes(normalizedSpace as GradeLevel)) {
    return { grade: normalizedSpace as GradeLevel, section: cleanSection };
  }

  return {
    grade: `${num} វិទ្យាសាស្ត្រសង្គម` as GradeLevel,
    section: cleanSection,
  };
}

export function downloadStudentTemplate(schoolName = DEFAULT_SCHOOL_NAME): void {
  const sampleRows = [
    {
      'អត្តលេខ': 'STD-001',
      'គោត្តនាម និងនាម': 'សុខ ដារ៉ា',
      'ភេទ': 'ប្រុស',
      'ថ្ងៃខែឆ្នាំកំណើត': '2012-05-14',
      'កម្រិតថ្នាក់': '7',
      'ផ្នែកនៃថ្នាក់': 'A',
    },
    {
      'អត្តលេខ': 'STD-002',
      'គោត្តនាម និងនាម': 'ចាន់ សុភា',
      'ភេទ': 'ស្រី',
      'ថ្ងៃខែឆ្នាំកំណើត': '2009-08-22',
      'កម្រិតថ្នាក់': '10',
      'ផ្នែកនៃថ្នាក់': 'A',
    },
    {
      'អត្តលេខ': 'STD-003',
      'គោត្តនាម និងនាម': 'លី វិសាល',
      'ភេទ': 'ប្រុស',
      'ថ្ងៃខែឆ្នាំកំណើត': '2008-02-09',
      'កម្រិតថ្នាក់': '11 វិទ្យាសាស្ត្រសង្គម',
      'ផ្នែកនៃថ្នាក់': 'B',
    },
    {
      'អត្តលេខ': 'STD-004',
      'គោត្តនាម និងនាម': 'កែវ ម៉ាលី',
      'ភេទ': 'ស្រី',
      'ថ្ងៃខែឆ្នាំកំណើត': '2007-11-03',
      'កម្រិតថ្នាក់': '12 វិទ្យាសាស្ត្រ',
      'ផ្នែកនៃថ្នាក់': 'G',
    },
  ];

  const sheet = XLSX.utils.json_to_sheet(sampleRows);
  sheet['!cols'] = [
    { wch: 14 },
    { wch: 28 },
    { wch: 10 },
    { wch: 18 },
    { wch: 24 },
    { wch: 14 },
  ];

  const guideRows = [
    { 'ឈ្មោះជួរឈរ': 'អត្តលេខ', 'ការណែនាំ': 'មិនបង្ខំ (ឧ. STD-001)' },
    { 'ឈ្មោះជួរឈរ': 'គោត្តនាម និងនាម', 'ការណែនាំ': 'បង្ខំត្រូវបំពេញ (ឈ្មោះពេញសិស្ស)' },
    { 'ឈ្មោះជួរឈរ': 'ភេទ', 'ការណែនាំ': 'សរសេរ "ប្រុស" ឬ "ស្រី"' },
    { 'ឈ្មោះជួរឈរ': 'ថ្ងៃខែឆ្នាំកំណើត', 'ការណែនាំ': 'ទម្រង់ YYYY-MM-DD ឬ DD/MM/YYYY (ឧ. 2011-05-14)' },
    {
      'ឈ្មោះជួរឈរ': 'កម្រិតថ្នាក់',
      'ការណែនាំ':
        '7, 8, 9, 10, 11 វិទ្យាសាស្ត្រសង្គម (A–F), 11 វិទ្យាសាស្ត្រ (G–H), 12 វិទ្យាសាស្ត្រសង្គម (A–F), 12 វិទ្យាសាស្ត្រ (G–H)',
    },
    {
      'ឈ្មោះជួរឈរ': 'ផ្នែកនៃថ្នាក់',
      'ការណែនាំ': 'ថ្នាក់ 11-12 វិទ្យាសាស្ត្រសង្គម មានតែ A, B, C, D, E, F និង ថ្នាក់ 11-12 វិទ្យាសាស្ត្រ មានតែ G, H ប៉ុណ្ណោះ',
    },
  ];
  const guideSheet = XLSX.utils.json_to_sheet(guideRows);
  guideSheet['!cols'] = [{ wch: 22 }, { wch: 80 }];

  const safeSchool = schoolName.replace(/[\\/:*?"<>|]/g, '_').trim() || 'សាលារៀន';
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, 'បញ្ជីសិស្ស');
  XLSX.utils.book_append_sheet(workbook, guideSheet, 'ការណែនាំ');
  XLSX.writeFile(workbook, `គម្រូបញ្ជីឈ្មោះសិស្ស_${safeSchool}.xlsx`);
}

export async function parseStudentsExcel(file: File): Promise<ParsedExcelRow[]> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array', cellDates: false });
  const firstSheetName = workbook.SheetNames[0];
  if (!firstSheetName) return [];

  const worksheet = workbook.Sheets[firstSheetName];
  const rawRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(worksheet, {
    defval: '',
    raw: true,
  });

  const findValue = (row: Record<string, unknown>, candidates: string[]): unknown => {
    for (const [key, val] of Object.entries(row)) {
      const nk = normalizeHeader(key);
      if (candidates.some((c) => nk === c || nk.includes(c))) {
        return val;
      }
    }
    return '';
  };

  return rawRows
    .map((row, idx): ParsedExcelRow | null => {
      const rawName = findValue(row, [
        'គោត្តនាមនិងនាម',
        'គោត្តនាម',
        'ឈ្មោះសិស្ស',
        'ឈ្មោះពេញ',
        'ឈ្មោះ',
        'fullname',
        'studentname',
        'name',
      ]);
      const rawCode = findValue(row, ['អត្តលេខ', 'លេខសម្គាល់', 'studentcode', 'code', 'id']);
      const rawGender = findValue(row, ['ភេទ', 'gender', 'sex']);
      const rawDob = findValue(row, ['ថ្ងៃខែឆ្នាំកំណើត', 'ថ្ងៃកំណើត', 'កំណើត', 'dob', 'birthdate', 'birthday']);
      const rawGrade = findValue(row, ['កម្រិតថ្នាក់', 'ថ្នាក់ទី', 'ថ្នាក់', 'grade', 'class']);
      const rawSection = findValue(row, ['ផ្នែកនៃថ្នាក់', 'ផ្នែក', 'ក្រុម', 'section', 'room']);

      const fullName = String(rawName ?? '').trim().slice(0, VALIDATION_LIMITS.fullNameMax);
      const studentCode = String(rawCode ?? '').trim().slice(0, VALIDATION_LIMITS.studentCodeMax);
      const dob = formatExcelDate(rawDob);

      if (!fullName && !studentCode && !rawGrade && !rawSection) {
        return null;
      }

      const errors: string[] = [];
      if (!fullName) {
        errors.push('ខ្វះឈ្មោះសិស្ស');
      }

      const gender = parseGender(rawGender);
      if (!gender) {
        errors.push('ភេទមិនត្រឹមត្រូវ (ប្រើ ប្រុស ឬ ស្រី)');
      }

      const { grade, section, streamError } = parseGradeAndSection(rawGrade, rawSection);
      if (streamError) {
        errors.push(streamError);
      } else if (!grade) {
        errors.push('កម្រិតថ្នាក់មិនត្រឹមត្រូវ (7–12)');
      }
      if (!section || !VALIDATION_LIMITS.sectionPattern.test(section)) {
        errors.push('ខ្វះផ្នែកនៃថ្នាក់ (ឧ. A, B, C)');
      } else if (grade && !isSectionAllowedForGrade(grade, section)) {
        const allowed = getStrictSectionsForGrade(grade);
        errors.push(
          `ថ្នាក់ទី ${grade} មានតែផ្នែក ${allowed ? allowed.join(', ') : ''} ប៉ុណ្ណោះ`
        );
      }

      return {
        rowIndex: idx + 2,
        studentCode,
        fullName,
        gender: gender ?? 'ប្រុស',
        dob,
        grade: grade ?? '7',
        section: section || 'A',
        errors,
      };
    })
    .filter((item): item is ParsedExcelRow => item !== null);
}

export function exportStudentsExcel(
  students: Student[],
  schoolName = DEFAULT_SCHOOL_NAME
): void {
  const rows = students.map((s, idx) => ({
    'ល.រ': idx + 1,
    'អត្តលេខ': s.studentCode || '',
    'គោត្តនាម និងនាម': s.fullName,
    'ភេទ': s.gender,
    'ថ្ងៃខែឆ្នាំកំណើត': s.dob || '',
    'កម្រិតថ្នាក់': s.grade,
    'ផ្នែកនៃថ្នាក់': s.section,
  }));

  const sheet = XLSX.utils.json_to_sheet(rows);
  sheet['!cols'] = [
    { wch: 6 },
    { wch: 14 },
    { wch: 28 },
    { wch: 10 },
    { wch: 18 },
    { wch: 24 },
    { wch: 14 },
  ];
  const safeSchool = schoolName.replace(/[\\/:*?"<>|]/g, '_').trim() || 'សាលារៀន';
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, 'បញ្ជីឈ្មោះសិស្ស');
  XLSX.writeFile(workbook, `បញ្ជីឈ្មោះសិស្ស_${safeSchool}.xlsx`);
}

export function exportSubjectScoresExcel(
  students: Student[],
  scoresByStudentId: Map<string, ScoreRecord>,
  subjectId: SubjectId,
  subjectName: string,
  grade: string,
  section: string,
  termLabel: string,
  teacherName = ''
): void {
  const maxScore = getSubjectMaxScore(grade, subjectId);
  const classLabel = formatClassLabel(grade, section);

  const rows = students.map((s, idx) => {
    const rec = scoresByStudentId.get(s.id);
    return {
      'ល.រ': idx + 1,
      'អត្តលេខ': s.studentCode || '',
      'គោត្តនាម និងនាម': s.fullName,
      'ភេទ': s.gender,
      'ថ្ងៃខែឆ្នាំកំណើត': s.dob || '',
      'ថ្នាក់': classLabel,
      'មុខវិជ្ជា': subjectName,
      'គ្រូបង្រៀន': teacherName,
      'សម័យកាល': termLabel,
      'ពិន្ទុ': rec && rec.score !== null ? rec.score : '',
      'ពិន្ទុអតិបរមា': maxScore,
      'កំណត់សម្គាល់': rec?.note ?? '',
    };
  });

  const sheet = XLSX.utils.json_to_sheet(rows);
  sheet['!cols'] = [
    { wch: 6 },
    { wch: 14 },
    { wch: 26 },
    { wch: 8 },
    { wch: 16 },
    { wch: 22 },
    { wch: 18 },
    { wch: 22 },
    { wch: 20 },
    { wch: 10 },
    { wch: 14 },
    { wch: 22 },
  ];
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, 'ពិន្ទុតាមមុខវិជ្ជា');
  XLSX.writeFile(workbook, `ពិន្ទុ_${subjectName}_${classLabel}_${termLabel}.xlsx`);
}

export function exportTeacherAssignmentsExcel(
  classes: { grade: GradeLevel; section: string; label: string }[],
  assignmentsByDocId: Map<string, TeacherAssignment>,
  schoolName = DEFAULT_SCHOOL_NAME
): void {
  const rows = classes.map((cls, idx) => {
    const row: Record<string, string | number> = {
      'ល.រ': idx + 1,
      'ថ្នាក់': cls.label,
    };
    for (const subj of SUBJECTS) {
      const rec = assignmentsByDocId.get(
        buildAssignmentDocId(cls.grade, cls.section, subj.id)
      );
      row[subj.name] = rec?.teacherName || '';
    }
    return row;
  });

  const sheet = XLSX.utils.json_to_sheet(rows);
  sheet['!cols'] = [
    { wch: 6 },
    { wch: 22 },
    ...SUBJECTS.map(() => ({ wch: 20 })),
  ];
  const safeSchool = schoolName.replace(/[\\/:*?"<>|]/g, '_').trim() || 'សាលារៀន';
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, 'គ្រូបង្រៀនតាមថ្នាក់');
  XLSX.writeFile(workbook, `បញ្ជីគ្រូមុខវិជ្ជាតាមថ្នាក់_${safeSchool}.xlsx`);
}

export function exportCompletionReportExcel(
  classes: ClassGroup[],
  cellMap: Map<string, CellCompletion>,
  termLabel: string,
  disabledSubjectsByGrade?: Partial<Record<string, SubjectId[]>> | null
): void {
  const rows = classes.map((cls, idx) => {
    const disabledSet = getDisabledSubjectsForGrade(cls.grade, disabledSubjectsByGrade);
    const row: Record<string, string | number> = {
      'ល.រ': idx + 1,
      'ថ្នាក់': cls.label,
      'សិស្សសរុប': cls.students.length,
    };
    let completedSubjects = 0;
    let activeSubjectsCount = 0;
    for (const subj of SUBJECTS) {
      if (disabledSet.has(subj.id)) {
        row[subj.name] = 'មិនបង្រៀន';
        continue;
      }
      activeSubjectsCount += 1;
      const cell = cellMap.get(`${cls.key}__${subj.id}`);
      if (cell) {
        const statusLabel =
          cell.state === 'completed'
            ? 'ពេញ'
            : cell.state === 'partial'
            ? 'មិនទាន់គ្រប់'
            : 'ទទេ';
        row[subj.name] = `${cell.scoredCount}/${cell.totalStudents} (${statusLabel})`;
        if (cell.state === 'completed') completedSubjects += 1;
      } else {
        row[subj.name] = `0/${cls.students.length}`;
      }
    }
    row['មុខវិជ្ជាបានបំពេញ'] = `${completedSubjects}/${activeSubjectsCount}`;
    return row;
  });

  const sheet = XLSX.utils.json_to_sheet(rows);
  sheet['!cols'] = [
    { wch: 6 },
    { wch: 10 },
    { wch: 12 },
    ...SUBJECTS.map(() => ({ wch: 18 })),
    { wch: 18 },
  ];
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, 'របាយការណ៍បំពេញពិន្ទុ');
  XLSX.writeFile(workbook, `របាយការណ៍រដ្ឋបាល_${termLabel}.xlsx`);
}
