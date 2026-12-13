import {
  buildAssignmentDocId,
  buildScoreDocId,
  compareGrades,
  DEFAULT_SCHOOL_NAME,
  DEFAULT_TERM_ID,
  formatClassLabel,
  getDefaultSectionForGrade,
  getDisabledSubjectsForGrade,
  getStrictSectionsForGrade,
  getSubjectMaxScore,
  GRADE_11_12_SCIENCE_SECTIONS,
  GRADE_11_12_SOCIAL_SECTIONS,
  GRADES,
  isSectionAllowedForGrade,
  normalizeLegacyGrade,
  normalizeSection,
  SUBJECTS,
  TERMS,
  VALIDATION_LIMITS,
} from '../constants/school';
import type {
  ClassGroup,
  Gender,
  GradeLevel,
  ScoreRecord,
  Student,
  SubjectId,
  TeacherAssignment,
} from '../types/school';

const SHEETS_API_BASE = 'https://sheets.googleapis.com/v4/spreadsheets';

export interface SpreadsheetMeta {
  spreadsheetId: string;
  title: string;
  spreadsheetUrl: string;
  sheetTitles: string[];
}

export interface SyncResult {
  spreadsheetId: string;
  spreadsheetUrl: string;
  updatedTabs: string[];
  totalRowsWritten: number;
}

export class SheetsAuthExpiredError extends Error {
  constructor() {
    super('សិទ្ធិតភ្ជាប់ Google Sheets បានផុតកំណត់។ សូមភ្ជាប់គណនី Google ម្តងទៀត។');
    this.name = 'SheetsAuthExpiredError';
  }
}

export function isPublishedSpreadsheetLink(input: string): boolean {
  return /\/spreadsheets\/d\/e\/2PACX-/i.test(input.trim());
}

export function extractSpreadsheetId(input: string): string | null {
  const trimmed = input.trim();
  if (!trimmed) return null;
  if (isPublishedSpreadsheetLink(trimmed)) return null;

  // Match /spreadsheets/d/<ID> or /spreadsheets/u/0/d/<ID>
  const urlMatch = trimmed.match(/\/spreadsheets\/(?:u\/\d+\/)?d\/([a-zA-Z0-9-_]{15,120})/);
  if (urlMatch) return urlMatch[1];

  // Match generic Google Drive /d/<ID> or ?id=<ID>
  const driveMatch = trimmed.match(/(?:\/d\/|[?&]id=)([a-zA-Z0-9-_]{20,120})/);
  if (driveMatch) return driveMatch[1];

  // Match raw spreadsheet ID
  if (/^[a-zA-Z0-9-_]{20,120}$/.test(trimmed)) return trimmed;
  return null;
}

export function buildSpreadsheetUrl(spreadsheetId: string): string {
  return `https://docs.google.com/spreadsheets/d/${encodeURIComponent(spreadsheetId)}/edit`;
}

function sanitizeSheetTabTitle(title: string): string {
  // Google Sheets forbids []:*?/\ and enforces <= 100 chars
  return title.replace(/[[\]:*?/\\]/g, '-').trim().slice(0, 95) || 'ទិន្នន័យពិន្ទុ';
}

function quoteSheetName(name: string): string {
  return `'${name.replace(/'/g, "''")}'`;
}

async function sheetsFetch<T>(
  url: string,
  accessToken: string,
  options?: RequestInit
): Promise<T> {
  const res = await fetch(url, {
    ...options,
    headers: {
      Authorization: `Bearer ${accessToken}`,
      'Content-Type': 'application/json',
      ...(options?.headers ?? {}),
    },
  });

  if (res.status === 401) {
    throw new SheetsAuthExpiredError();
  }

  if (!res.ok) {
    let detail = `HTTP ${res.status}`;
    try {
      const errJson = await res.json();
      if (errJson?.error?.message) {
        detail = errJson.error.message;
      }
    } catch {
      // ignore parse failure
    }
    if (res.status === 403) {
      throw new Error(
        `គណនីរបស់អ្នកមិនមានសិទ្ធិកែសម្រួល Google Sheet នេះទេ (${detail})។ សូមពិនិត្យថា Sheet ត្រូវបានចែករំលែកជា Editor។`
      );
    }
    throw new Error(`មិនអាចទាក់ទង Google Sheets បានទេ៖ ${detail}`);
  }

  return (await res.json()) as T;
}

export async function fetchSpreadsheetMeta(
  spreadsheetId: string,
  accessToken: string
): Promise<SpreadsheetMeta> {
  interface RawMeta {
    spreadsheetId: string;
    spreadsheetUrl: string;
    properties?: { title?: string };
    sheets?: { properties?: { title?: string } }[];
  }
  const data = await sheetsFetch<RawMeta>(
    `${SHEETS_API_BASE}/${encodeURIComponent(spreadsheetId)}?fields=spreadsheetId,spreadsheetUrl,properties.title,sheets.properties.title`,
    accessToken
  );

  return {
    spreadsheetId: data.spreadsheetId,
    title: data.properties?.title || 'Google Sheet',
    spreadsheetUrl:
      data.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${data.spreadsheetId}/edit`,
    sheetTitles: (data.sheets ?? [])
      .map((s) => s.properties?.title)
      .filter((t): t is string => Boolean(t)),
  };
}

function a1ColLettersToIndex(letters: string): number {
  let idx = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i += 1) {
    idx = idx * 26 + (upper.charCodeAt(i) - 64);
  }
  return Math.max(0, idx - 1);
}

function parseA1StartOffset(rangeStr?: string): { rowOffset: number; colOffset: number } {
  if (!rangeStr) return { rowOffset: 0, colOffset: 0 };
  const bangIdx = rangeStr.lastIndexOf('!');
  const refPart = (bangIdx !== -1 ? rangeStr.slice(bangIdx + 1) : rangeStr).trim();
  const startCell = refPart.split(':')[0]?.replace(/\$/g, '').trim() ?? '';
  const match = startCell.match(/^([A-Za-z]+)(\d+)$/);
  if (!match) return { rowOffset: 0, colOffset: 0 };
  return {
    colOffset: a1ColLettersToIndex(match[1]),
    rowOffset: Math.max(0, Number(match[2]) - 1),
  };
}

export async function fetchSheetTabValues(
  spreadsheetId: string,
  accessToken: string,
  tabTitle: string,
  range = 'A1:ZZ5000'
): Promise<string[][]> {
  interface ValuesResponse {
    range?: string;
    values?: (string | number | boolean)[][];
  }
  const fullRange = `${quoteSheetName(tabTitle)}!${range}`;
  const data = await sheetsFetch<ValuesResponse>(
    `${SHEETS_API_BASE}/${encodeURIComponent(spreadsheetId)}/values/${encodeURIComponent(fullRange)}?valueRenderOption=FORMATTED_VALUE`,
    accessToken
  );
  const { rowOffset, colOffset } = parseA1StartOffset(data.range);
  const colPad = colOffset > 0 ? Array<string>(colOffset).fill('') : [];
  const normalized = (data.values ?? []).map((row) => {
    const mapped = row.map((cell) => (cell === null || cell === undefined ? '' : String(cell)));
    return colPad.length > 0 ? [...colPad, ...mapped] : mapped;
  });
  if (rowOffset > 0) {
    return [...Array.from({ length: rowOffset }, () => [] as string[]), ...normalized];
  }
  return normalized;
}

export interface PublicSpreadsheetWorkbookResult {
  ok: boolean;
  requiresOAuth?: boolean;
  title?: string;
  sheetTitles?: string[];
  tabs?: { title: string; rows: string[][] }[];
  error?: string;
}

export async function fetchPublicSpreadsheetWorkbook(
  spreadsheetId: string,
  firebaseIdToken: string
): Promise<PublicSpreadsheetWorkbookResult> {
  try {
    const res = await fetch('/api/sheets/read-public', {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'X-Firebase-Auth': firebaseIdToken,
      },
      body: JSON.stringify({ spreadsheetId }),
    });
    if (!res.ok) {
      return { ok: false, requiresOAuth: true };
    }
    return (await res.json()) as PublicSpreadsheetWorkbookResult;
  } catch {
    return { ok: false, requiresOAuth: true };
  }
}

export async function createSchoolSpreadsheet(
  accessToken: string,
  customTitle?: string,
  schoolName = DEFAULT_SCHOOL_NAME
): Promise<SpreadsheetMeta> {
  const activeSchool = schoolName.trim() || DEFAULT_SCHOOL_NAME;
  const title = (customTitle?.trim() || `ពិន្ទុសិស្ស — ${activeSchool}`).slice(0, 180);

  interface CreateResponse {
    spreadsheetId: string;
    spreadsheetUrl: string;
    properties?: { title?: string };
    sheets?: { properties?: { title?: string } }[];
  }

  const created = await sheetsFetch<CreateResponse>(SHEETS_API_BASE, accessToken, {
    method: 'POST',
    body: JSON.stringify({
      properties: { title, locale: 'km_KH' },
      sheets: [
        { properties: { title: 'របាយការណ៍រដ្ឋបាល' } },
        { properties: { title: 'ទិន្នន័យពិន្ទុទាំងអស់' } },
      ],
    }),
  });

  return {
    spreadsheetId: created.spreadsheetId,
    title: created.properties?.title || title,
    spreadsheetUrl:
      created.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${created.spreadsheetId}/edit`,
    sheetTitles: (created.sheets ?? [])
      .map((s) => s.properties?.title)
      .filter((t): t is string => Boolean(t)),
  };
}

async function ensureSheetTabsExist(
  spreadsheetId: string,
  accessToken: string,
  requiredTabs: string[]
): Promise<SpreadsheetMeta> {
  const meta = await fetchSpreadsheetMeta(spreadsheetId, accessToken);
  const existingSet = new Set(meta.sheetTitles);
  const missing = requiredTabs.filter((tab) => !existingSet.has(tab));

  if (missing.length > 0) {
    await sheetsFetch(`${SHEETS_API_BASE}/${encodeURIComponent(spreadsheetId)}:batchUpdate`, accessToken, {
      method: 'POST',
      body: JSON.stringify({
        requests: missing.map((title) => ({
          addSheet: { properties: { title } },
        })),
      }),
    });
  }

  return {
    ...meta,
    sheetTitles: Array.from(new Set([...meta.sheetTitles, ...missing])),
  };
}

function buildClassScoreMatrixRows(
  cls: { grade: string; section: string; students: Student[] },
  scoresByDocId: Map<string, ScoreRecord>,
  teacherAssignmentsByDocId: Map<string, TeacherAssignment>,
  termId: string,
  schoolName = DEFAULT_SCHOOL_NAME
): (string | number)[][] {
  const termLabel = TERMS.find((t) => t.id === termId)?.label ?? termId;
  const classLabel = formatClassLabel(cls.grade, cls.section);
  const activeSchool = schoolName.trim() || DEFAULT_SCHOOL_NAME;

  const titleRow: (string | number)[] = [
    `${activeSchool} — តារាងពិន្ទុថ្នាក់ ${classLabel} (${termLabel})`,
  ];

  const maxScoreRow: (string | number)[] = [
    '',
    '',
    'ពិន្ទុអតិបរមា',
    '',
    '',
    ...SUBJECTS.map((subj) => getSubjectMaxScore(cls.grade, subj.id)),
    '',
    '',
  ];

  const teacherRow: (string | number)[] = [
    '',
    '',
    'គ្រូមុខវិជ្ជា',
    '',
    '',
    ...SUBJECTS.map(
      (subj) =>
        teacherAssignmentsByDocId.get(
          buildAssignmentDocId(cls.grade, cls.section, subj.id)
        )?.teacherName || ''
    ),
    '',
    '',
  ];

  const headerRow: (string | number)[] = [
    'ល.រ',
    'អត្តលេខ',
    'គោត្តនាម និងនាម',
    'ភេទ',
    'ថ្ងៃខែឆ្នាំកំណើត',
    ...SUBJECTS.map((s) => s.name),
    'ពិន្ទុសរុប',
    'មធ្យមភាគ',
  ];

  const dataRows: (string | number)[][] = cls.students.map((st, idx) => {
    let sum = 0;
    let count = 0;
    const subjectValues = SUBJECTS.map((subj) => {
      const rec = scoresByDocId.get(buildScoreDocId(termId, subj.id, st.id));
      if (rec && rec.score !== null && rec.score !== undefined) {
        sum += rec.score;
        count += 1;
        return rec.score;
      }
      return '';
    });

    const totalVal = count > 0 ? Math.round(sum * 100) / 100 : '';
    const avgVal = count > 0 ? Math.round((sum / count) * 100) / 100 : '';

    return [
      idx + 1,
      st.studentCode || '',
      st.fullName,
      st.gender,
      st.dob || '',
      ...subjectValues,
      totalVal,
      avgVal,
    ];
  });

  return [titleRow, teacherRow, maxScoreRow, headerRow, ...dataRows];
}

function buildAdminReportRows(
  classGroups: ClassGroup[],
  scoresByDocId: Map<string, ScoreRecord>,
  termId: string,
  disabledSubjectsByGrade?: Partial<Record<string, SubjectId[]>> | null,
  schoolName = DEFAULT_SCHOOL_NAME
): (string | number)[][] {
  const termLabel = TERMS.find((t) => t.id === termId)?.label ?? termId;
  const activeSchool = schoolName.trim() || DEFAULT_SCHOOL_NAME;
  const titleRow: (string | number)[] = [
    `${activeSchool} — របាយការណ៍ត្រួតពិនិត្យការបំពេញពិន្ទុ (${termLabel})`,
  ];
  const headerRow: (string | number)[] = [
    'ល.រ',
    'ថ្នាក់',
    'សិស្សសរុប',
    ...SUBJECTS.map((s) => s.name),
    'មុខវិជ្ជាពេញ',
  ];

  const rows: (string | number)[][] = classGroups.map((cls, idx) => {
    const disabledSet = getDisabledSubjectsForGrade(cls.grade, disabledSubjectsByGrade);
    let fullCount = 0;
    let activeCount = 0;
    const total = cls.students.length;
    const cells = SUBJECTS.map((subj) => {
      if (disabledSet.has(subj.id)) {
        return 'មិនបង្រៀន';
      }
      activeCount += 1;
      let scored = 0;
      for (const st of cls.students) {
        const rec = scoresByDocId.get(buildScoreDocId(termId, subj.id, st.id));
        if (rec && rec.score !== null && rec.score !== undefined) {
          scored += 1;
        }
      }
      if (total > 0 && scored === total) {
        fullCount += 1;
        return `${scored}/${total} (ពេញ)`;
      }
      if (scored > 0) return `${scored}/${total} (មិនទាន់គ្រប់)`;
      return `0/${total} (ទទេ)`;
    });

    return [idx + 1, cls.label, total, ...cells, `${fullCount}/${activeCount}`];
  });

  return [titleRow, headerRow, ...rows];
}

function buildFlatScoreRows(
  classGroups: ClassGroup[],
  scoresByDocId: Map<string, ScoreRecord>,
  teacherAssignmentsByDocId: Map<string, TeacherAssignment>,
  termId: string
): (string | number)[][] {
  const termLabel = TERMS.find((t) => t.id === termId)?.label ?? termId;
  const header: (string | number)[] = [
    'សម័យកាល',
    'កម្រិតថ្នាក់',
    'ផ្នែក',
    'ថ្នាក់',
    'អត្តលេខ',
    'គោត្តនាម និងនាម',
    'ភេទ',
    'មុខវិជ្ជា',
    'គ្រូបង្រៀន',
    'ពិន្ទុ',
    'ពិន្ទុអតិបរមា',
    'កំណត់សម្គាល់',
    'អ្នកបញ្ចូលចុងក្រោយ',
  ];

  const rows: (string | number)[][] = [];
  for (const cls of classGroups) {
    for (const subj of SUBJECTS) {
      const maxScore = getSubjectMaxScore(cls.grade, subj.id);
      const teacherName =
        teacherAssignmentsByDocId.get(
          buildAssignmentDocId(cls.grade, cls.section, subj.id)
        )?.teacherName || '';

      for (const st of cls.students) {
        const rec = scoresByDocId.get(buildScoreDocId(termId, subj.id, st.id));
        if (rec && rec.score !== null && rec.score !== undefined) {
          rows.push([
            termLabel,
            cls.grade,
            cls.section,
            cls.label,
            st.studentCode || '',
            st.fullName,
            st.gender,
            subj.name,
            teacherName,
            rec.score,
            maxScore,
            rec.note || '',
            rec.updatedByName || '',
          ]);
        }
      }
    }
  }

  return [header, ...rows];
}

function collectTermsForStudents(
  students: Student[],
  scoresByDocId: Map<string, ScoreRecord>,
  focusTermIds: string[]
): string[] {
  const studentIdSet = new Set(students.map((s) => s.id));
  const activeTerms = new Set<string>(
    focusTermIds.filter((t) => Boolean(t && t.trim()))
  );
  if (activeTerms.size === 0) {
    activeTerms.add(DEFAULT_TERM_ID);
  }

  for (const rec of scoresByDocId.values()) {
    if (
      rec &&
      rec.score !== null &&
      rec.score !== undefined &&
      studentIdSet.has(rec.studentId) &&
      rec.term
    ) {
      activeTerms.add(rec.term);
    }
  }

  const ordered: string[] = [];
  for (const t of TERMS) {
    if (activeTerms.has(t.id)) {
      ordered.push(t.id);
      activeTerms.delete(t.id);
    }
  }
  for (const extra of activeTerms) {
    ordered.push(extra);
  }
  return ordered;
}

function buildGradeConsolidatedRows(params: {
  grade: string;
  gradeClasses: ClassGroup[];
  scoresByDocId: Map<string, ScoreRecord>;
  teacherAssignmentsByDocId: Map<string, TeacherAssignment>;
  focusTermIds: string[];
  schoolName?: string;
}): (string | number)[][] {
  const sortedClasses = [...params.gradeClasses].sort((a, b) =>
    a.section.localeCompare(b.section, 'en')
  );
  const allGradeStudents = sortedClasses.flatMap((c) => c.students);
  const termsToInclude = collectTermsForStudents(
    allGradeStudents,
    params.scoresByDocId,
    params.focusTermIds
  );
  const gradeTitle = getGradeTabTitle(params.grade);

  const rows: (string | number)[][] = [];
  termsToInclude.forEach((termId, termIdx) => {
    if (termIdx > 0) {
      rows.push([], []);
    }
    const termLabel = TERMS.find((t) => t.id === termId)?.label ?? termId;
    rows.push([`📅 ${termLabel} — ${gradeTitle}`]);

    if (sortedClasses.length === 0) {
      rows.push(['មិនទាន់មានសិស្សក្នុងកម្រិតថ្នាក់នេះនៅឡើយទេ']);
      return;
    }

    sortedClasses.forEach((cls, clsIdx) => {
      if (clsIdx > 0) {
        rows.push([]);
      }
      rows.push(
        ...buildClassScoreMatrixRows(
          cls,
          params.scoresByDocId,
          params.teacherAssignmentsByDocId,
          termId,
          params.schoolName
        )
      );
    });
  });

  return rows;
}

function buildConsolidatedAdminReportRows(
  classGroups: ClassGroup[],
  scoresByDocId: Map<string, ScoreRecord>,
  focusTermIds: string[],
  disabledSubjectsByGrade?: Partial<Record<string, SubjectId[]>> | null,
  schoolName?: string
): (string | number)[][] {
  const allStudents = classGroups.flatMap((c) => c.students);
  const termsToInclude = collectTermsForStudents(allStudents, scoresByDocId, focusTermIds);
  const rows: (string | number)[][] = [];

  termsToInclude.forEach((termId, idx) => {
    if (idx > 0) {
      rows.push([], []);
    }
    const termLabel = TERMS.find((t) => t.id === termId)?.label ?? termId;
    rows.push([`📅 ${termLabel}`]);
    rows.push(
      ...buildAdminReportRows(
        classGroups,
        scoresByDocId,
        termId,
        disabledSubjectsByGrade,
        schoolName
      )
    );
  });

  return rows;
}

function buildConsolidatedFlatScoreRows(
  classGroups: ClassGroup[],
  scoresByDocId: Map<string, ScoreRecord>,
  teacherAssignmentsByDocId: Map<string, TeacherAssignment>,
  focusTermIds: string[]
): (string | number)[][] {
  const allStudents = classGroups.flatMap((c) => c.students);
  const termsToInclude = collectTermsForStudents(allStudents, scoresByDocId, focusTermIds);

  const header: (string | number)[] = [
    'សម័យកាល',
    'កម្រិតថ្នាក់',
    'ផ្នែក',
    'ថ្នាក់',
    'អត្តលេខ',
    'គោត្តនាម និងនាម',
    'ភេទ',
    'មុខវិជ្ជា',
    'គ្រូបង្រៀន',
    'ពិន្ទុ',
    'ពិន្ទុអតិបរមា',
    'កំណត់សម្គាល់',
    'អ្នកបញ្ចូលចុងក្រោយ',
  ];

  const rows: (string | number)[][] = [header];
  for (const termId of termsToInclude) {
    const termRows = buildFlatScoreRows(
      classGroups,
      scoresByDocId,
      teacherAssignmentsByDocId,
      termId
    );
    // Skip duplicate header row at index 0
    for (let i = 1; i < termRows.length; i += 1) {
      rows.push(termRows[i]);
    }
  }

  return rows;
}

export interface SheetTabPayload {
  tabTitle: string;
  rows: (string | number)[][];
}

export function isValidAppsScriptWebhookUrl(input: string): boolean {
  const trimmed = input.trim();
  return /^https:\/\/script\.google\.com\/(?:macros\/(?:s|a\/[^/]+\/s)|a\/macros\/[^/]+\/s)\/[a-zA-Z0-9_-]+\/exec(\?.*)?$/i.test(
    trimmed
  );
}

export interface MonthCellPatch {
  tabTitle: string;
  range: string;
  rowNumber: number; // 1-based
  colNumber: number; // 1-based
  studentName: string;
  subjectName: string;
  value: number | '';
}

export interface SmartMonthCellPatch {
  tabTitle: string;
  termId: string;
  termKeywords: string[];
  studentCode: string;
  studentName: string;
  grade: string;
  section: string;
  subjectId: SubjectId;
  subjectName: string;
  subjectAliases: string[];
  value: number | '';
}

export interface WebhookSyncResult {
  updatedTabs: string[];
  totalCellsWritten: number;
  bridgeVersion?: number;
  smartPatchedCells?: number;
  verifiedViaProxy: boolean;
}

export function buildAppsScriptBridgeCode(fallbackSpreadsheetId?: string): string {
  const safeSpreadsheetId = (fallbackSpreadsheetId ?? '')
    .replace(/[^a-zA-Z0-9-_]/g, '')
    .slice(0, 120);
  return `// ប្រព័ន្ធស្រង់ពិន្ទុសាលារៀន — ស្គ្រីបតភ្ជាប់ Google Sheet ស្វ័យប្រវត្តិ (Live Sync v3)
var FALLBACK_SPREADSHEET_ID = '${safeSpreadsheetId}';

function doGet() {
  return ContentService.createTextOutput(
    JSON.stringify({
      ok: true,
      bridgeVersion: 3,
      hasFallbackId: Boolean(FALLBACK_SPREADSHEET_ID),
      message: 'School Score Google Sheets Live Sync Ready'
    })
  ).setMimeType(ContentService.MimeType.JSON);
}

function normKmText_(raw) {
  var s = String(raw || '');
  var kh = '០១២៣៤៥៦៧៨៩';
  var out = '';
  for (var i = 0; i < s.length; i++) {
    var idx = kh.indexOf(s.charAt(i));
    out += idx >= 0 ? String(idx) : s.charAt(i);
  }
  return out
    .replace(/[\\u200b\\u200c\\u200d\\ufeff]/g, '')
    .replace(/គោត្ដ/g, 'គោត្ត')
    .replace(/កំនើត/g, 'កំណើត')
    .replace(/សំគាល់/g, 'សម្គាល់')
    .replace(/ឈ្នោះ/g, 'ឈ្មោះ')
    .replace(/ស្ដ/g, 'ស្ត')
    .replace(/\\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function normCompact_(raw) {
  return normKmText_(raw).replace(/[\\s_\\-./()[\\]:,&+។៖"'\\r\\n]+/g, '');
}

function parseClassTokens_(raw) {
  var s = normKmText_(raw)
    .replace(/វិទ្យាសាស្ត្រសង្គម|វិទ្យាសាស្រ្តសង្គម|វិទ្យាសាស្ត្រ|វិទ្យាសាស្រ្ត|សង្គម|ថ្នាក់ទី|ថ្នាក់|grade|class/g, ' ')
    .replace(/\\s+/g, ' ')
    .trim();
  var m = s.match(/^(7|8|9|10|11|12)(?:\\s*[-./_]?\\s*([a-z\\u1780-\\u17a20-9]{1,4}))?/);
  if (!m) return { grade: '', section: '' };
  return { grade: m[1] || '', section: (m[2] || '').toUpperCase() };
}

function resolveTargetSheet_(ss, tabTitle, termKeywords) {
  var cleanTitle = String(tabTitle || '').trim();
  if (cleanTitle) {
    var exact = ss.getSheetByName(cleanTitle);
    if (exact) return exact;
  }
  var sheets = ss.getSheets();
  var targetNorm = normKmText_(cleanTitle);
  var targetComp = normCompact_(cleanTitle);
  if (targetNorm) {
    for (var i = 0; i < sheets.length; i++) {
      var nm = sheets[i].getName();
      if (normKmText_(nm) === targetNorm || normCompact_(nm) === targetComp) {
        return sheets[i];
      }
    }
  }
  if (Array.isArray(termKeywords)) {
    for (var k = 0; k < termKeywords.length; k++) {
      var kw = normKmText_(termKeywords[k]);
      if (!kw || /^\\d{1,2}$/.test(kw)) continue;
      for (var j = 0; j < sheets.length; j++) {
        var sName = normKmText_(sheets[j].getName());
        if (sName === kw || sName.indexOf(kw) !== -1) {
          return sheets[j];
        }
      }
    }
  }
  return null;
}

function matchSubjectHeaderCol_(cellText, aliasesBySubject) {
  var comp = normCompact_(cellText);
  if (!comp || comp.length > 48) return '';
  for (var sid in aliasesBySubject) {
    if (!aliasesBySubject.hasOwnProperty(sid)) continue;
    var aliases = aliasesBySubject[sid];
    for (var a = 0; a < aliases.length; a++) {
      if (comp === normCompact_(aliases[a])) return sid;
    }
  }
  for (var sid2 in aliasesBySubject) {
    if (!aliasesBySubject.hasOwnProperty(sid2)) continue;
    var aliases2 = aliasesBySubject[sid2];
    for (var a2 = 0; a2 < aliases2.length; a2++) {
      var na = normCompact_(aliases2[a2]);
      if (na.length >= 3 && comp.indexOf(na) !== -1) return sid2;
    }
  }
  return '';
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    var payload = JSON.parse(raw);
    var targetSsId = String((payload && payload.spreadsheetId) || FALLBACK_SPREADSHEET_ID || '').trim();
    var ss = SpreadsheetApp.getActiveSpreadsheet() || (targetSsId ? SpreadsheetApp.openById(targetSsId) : null);
    if (!ss) {
      throw new Error('រកមិនឃើញឯកសារ Google Sheet គោលដៅទេ (សូមបើកពី Extensions → Apps Script ឬបញ្ចូល Spreadsheet ID)។');
    }
    var updatedTabSet = {};
    var patchedCells = 0;
    var smartPatchedCells = 0;

    // 1. Direct cell coordinate patches for existing month tabs (preserves names & formulas)
    if (Array.isArray(payload.patches) && payload.patches.length > 0) {
      for (var p = 0; p < payload.patches.length; p++) {
        var patch = payload.patches[p];
        var pTitle = String(patch.tabTitle || '').trim();
        var rowNum = Number(patch.rowNumber || 0);
        var colNum = Number(patch.colNumber || 0);
        if (!pTitle || rowNum < 1 || colNum < 1) continue;
        var pSheet = resolveTargetSheet_(ss, pTitle, null);
        if (!pSheet) continue;
        pSheet.getRange(rowNum, colNum).setValue(patch.value === '' ? '' : patch.value);
        updatedTabSet[pSheet.getName()] = true;
        patchedCells += 1;
      }
    }

    // 2. Smart patches for existing month tabs (resolves student row + subject header inside Sheet directly)
    if (Array.isArray(payload.smartPatches) && payload.smartPatches.length > 0) {
      var groups = {};
      var aliasesBySubject = {};
      for (var spIdx = 0; spIdx < payload.smartPatches.length; spIdx++) {
        var sp = payload.smartPatches[spIdx];
        if (!sp || !sp.subjectId) continue;
        if (!aliasesBySubject[sp.subjectId]) {
          aliasesBySubject[sp.subjectId] = Array.isArray(sp.subjectAliases) && sp.subjectAliases.length > 0
            ? sp.subjectAliases
            : [sp.subjectName || sp.subjectId];
        }
        var gKey = String(sp.tabTitle || '') + '||' + String(sp.termId || '');
        if (!groups[gKey]) {
          groups[gKey] = {
            tabTitle: sp.tabTitle || '',
            termKeywords: Array.isArray(sp.termKeywords) ? sp.termKeywords : [],
            items: []
          };
        }
        groups[gKey].items.push(sp);
      }

      for (var gk in groups) {
        if (!groups.hasOwnProperty(gk)) continue;
        var grp = groups[gk];
        var targetSheet = resolveTargetSheet_(ss, grp.tabTitle, grp.termKeywords);
        if (!targetSheet) continue;

        var values = targetSheet.getDataRange().getDisplayValues();
        if (!values || values.length === 0) continue;

        var byCode = {};
        var byName = {};
        for (var ii = 0; ii < grp.items.length; ii++) {
          var item = grp.items[ii];
          var codeNorm = normKmText_(item.studentCode || '');
          var nameNorm = normKmText_(item.studentName || '');
          if (codeNorm) {
            if (!byCode[codeNorm]) byCode[codeNorm] = [];
            byCode[codeNorm].push(item);
          }
          if (nameNorm) {
            if (!byName[nameNorm]) byName[nameNorm] = [];
            byName[nameNorm].push(item);
          }
        }

        var fullNameCol = -1;
        var lastNameCol = -1;
        var firstNameCol = -1;
        var codeCol = -1;
        var classCol = -1;
        var headerRowIdx = -1;
        var subjectCols = {};

        for (var r = 0; r < values.length; r++) {
          var row = values[r] || [];
          var rowSubjCount = 0;
          var foundNameInRow = false;
          var tempFullNameCol = -1;
          var tempLastCol = -1;
          var tempFirstCol = -1;
          var tempCodeCol = -1;
          var tempClassCol = -1;

          for (var c = 0; c < row.length; c++) {
            var comp = normCompact_(row[c]);
            if (!comp) continue;
            if (
              (comp.indexOf('គោត្តនាម') !== -1 && (comp.indexOf('នាម') !== -1 || comp.length > 10)) ||
              comp === 'នាមត្រកូលនិងនាមខ្លួន' ||
              comp === 'នាមត្រកូលនិងនាម' ||
              comp === 'នាមខ្លួននិងនាមត្រកូល'
            ) {
              tempFullNameCol = c;
              foundNameInRow = true;
            } else if (comp === 'ឈ្មោះសិស្ស' || comp === 'ឈ្មោះពេញ' || comp === 'ឈ្មោះខ្មែរ' || comp === 'រាយនាមសិស្ស' || comp === 'fullname' || comp === 'studentname') {
              tempFullNameCol = c;
              foundNameInRow = true;
            } else if (comp === 'ឈ្មោះ' && tempFullNameCol === -1) {
              tempFullNameCol = c;
              foundNameInRow = true;
            } else if (comp === 'គោត្តនាម' || comp === 'នាមត្រកូល') {
              tempLastCol = c;
            } else if (comp === 'នាម' || comp === 'នាមខ្លួន') {
              tempFirstCol = c;
            } else if (comp.indexOf('អត្តលេខ') !== -1 || comp === 'studentcode' || comp === 'studentid') {
              tempCodeCol = c;
            } else if (comp === 'ថ្នាក់' || comp === 'ថ្នាក់ទី' || comp === 'ថ្នាក់រៀន' || comp === 'class') {
              tempClassCol = c;
            }
            if (matchSubjectHeaderCol_(row[c], aliasesBySubject)) {
              rowSubjCount += 1;
            }
          }

          if (foundNameInRow || (tempLastCol !== -1 && tempFirstCol !== -1)) {
            if (headerRowIdx === -1 || r > headerRowIdx + 3 || foundNameInRow) {
              if (r > headerRowIdx + 3) subjectCols = {};
              headerRowIdx = r;
              if (tempFullNameCol !== -1) fullNameCol = tempFullNameCol;
              if (tempLastCol !== -1) lastNameCol = tempLastCol;
              if (tempFirstCol !== -1) firstNameCol = tempFirstCol;
              if (tempCodeCol !== -1) codeCol = tempCodeCol;
              if (tempClassCol !== -1) classCol = tempClassCol;
              for (var c2 = 0; c2 < row.length; c2++) {
                var sidH = matchSubjectHeaderCol_(row[c2], aliasesBySubject);
                if (sidH && subjectCols[sidH] === undefined) subjectCols[sidH] = c2;
              }
              continue;
            }
          }

          if (headerRowIdx !== -1 && r <= headerRowIdx + 4 && rowSubjCount >= 2) {
            for (var c3 = 0; c3 < row.length; c3++) {
              var sidSub = matchSubjectHeaderCol_(row[c3], aliasesBySubject);
              if (sidSub && subjectCols[sidSub] === undefined) subjectCols[sidSub] = c3;
            }
            continue;
          }

          // Fallback for C17:D + E17:E sheets if header wasn't recognized above Row 17
          if (headerRowIdx === -1 && r <= 20 && rowSubjCount >= 2) {
            headerRowIdx = r;
            if (fullNameCol === -1) fullNameCol = 2;
            if (codeCol === -1 && tempCodeCol !== -1) codeCol = tempCodeCol;
            if (classCol === -1) classCol = tempClassCol !== -1 ? tempClassCol : 4;
            for (var c4 = 0; c4 < row.length; c4++) {
              var sidFb = matchSubjectHeaderCol_(row[c4], aliasesBySubject);
              if (sidFb && subjectCols[sidFb] === undefined) subjectCols[sidFb] = c4;
            }
            continue;
          }

          if (headerRowIdx === -1) continue;

          var rawName = '';
          var altCombined = '';
          if (fullNameCol !== -1) {
            rawName = String(row[fullNameCol] || '').replace(/\\s+/g, ' ').trim();
            if (fullNameCol === 2) {
              var colDVal = String(row[3] || '').replace(/\\s+/g, ' ').trim();
              var colDNorm = normKmText_(colDVal);
              if (colDVal && colDNorm !== 'ប្រុស' && colDNorm !== 'ស្រី' && !parseClassTokens_(colDVal).grade) {
                altCombined = (rawName + ' ' + colDVal).replace(/\\s+/g, ' ').trim();
              }
            }
          } else if (lastNameCol !== -1 && firstNameCol !== -1) {
            rawName = (String(row[lastNameCol] || '').trim() + ' ' + String(row[firstNameCol] || '').trim()).replace(/\\s+/g, ' ').trim();
          }

          var rawCode = codeCol !== -1 ? String(row[codeCol] || '').trim() : '';
          var matches = [];
          if (rawCode) {
            matches = byCode[normKmText_(rawCode)] || [];
          }
          if (matches.length === 0 && altCombined) {
            matches = byName[normKmText_(altCombined)] || [];
          }
          if (matches.length === 0 && rawName) {
            matches = byName[normKmText_(rawName)] || [];
          }
          if (matches.length === 0) continue;

          var effClassCol = classCol !== -1 ? classCol : 4;
          var rowClass = parseClassTokens_(row[effClassCol] || '');
          for (var mIdx = 0; mIdx < matches.length; mIdx++) {
            var candidate = matches[mIdx];
            if (rowClass.grade) {
              var candGrade = parseClassTokens_(candidate.grade).grade || String(candidate.grade || '');
              var candSec = String(candidate.section || '').trim().toUpperCase();
              if (candGrade && rowClass.grade !== candGrade) continue;
              if (rowClass.section && candSec && rowClass.section !== candSec) continue;
            }
            var targetCol = subjectCols[candidate.subjectId];
            if (targetCol === undefined || targetCol < 0) continue;
            targetSheet.getRange(r + 1, targetCol + 1).setValue(candidate.value === '' ? '' : candidate.value);
            updatedTabSet[targetSheet.getName()] = true;
            smartPatchedCells += 1;
          }
        }
      }
    }

    // 3. Full grade-tab mode (if tabs array is sent)
    var tabs = Array.isArray(payload.tabs) ? payload.tabs : [];
    for (var i = 0; i < tabs.length; i++) {
      var tab = tabs[i];
      var title = String(tab.tabTitle || '').trim();
      var rows = Array.isArray(tab.rows) ? tab.rows : [];
      if (!title) continue;

      var sheet = ss.getSheetByName(title);
      if (!sheet) {
        sheet = ss.insertSheet(title);
      }

      sheet.clearContents();
      sheet.clearFormats();
      if (rows.length > 0) {
        var maxCols = 1;
        for (var r = 0; r < rows.length; r++) {
          if (Array.isArray(rows[r]) && rows[r].length > maxCols) {
            maxCols = rows[r].length;
          }
        }
        var grid = [];
        for (var r2 = 0; r2 < rows.length; r2++) {
          var srcRow = Array.isArray(rows[r2]) ? rows[r2] : [];
          var rowOut = [];
          for (var c = 0; c < maxCols; c++) {
            rowOut.push(c < srcRow.length && srcRow[c] !== null && srcRow[c] !== undefined ? srcRow[c] : '');
          }
          grid.push(rowOut);
        }
        sheet.getRange(1, 1, grid.length, maxCols).setValues(grid);

        for (var r3 = 0; r3 < grid.length; r3++) {
          var c0 = String(grid[r3][0] || '');
          if (c0.indexOf('📅') === 0) {
            sheet.getRange(r3 + 1, 1, 1, maxCols).setFontWeight('bold').setBackground('#DBEAFE').setFontColor('#1E3A8A');
          } else if (c0.indexOf('វិទ្យាល័យ') === 0 || c0.indexOf('សាលា') === 0 || c0.indexOf('ប្រព័ន្ធ') === 0) {
            sheet.getRange(r3 + 1, 1, 1, maxCols).setFontWeight('bold').setBackground('#F1F5F9');
          } else if (c0 === 'ល.រ' || c0 === 'សម័យកាល') {
            sheet.getRange(r3 + 1, 1, 1, maxCols).setFontWeight('bold').setBackground('#EEF2FF');
          }
        }
      }
      updatedTabSet[title] = true;
    }

    var updatedTabs = [];
    for (var uk in updatedTabSet) {
      if (updatedTabSet.hasOwnProperty(uk)) updatedTabs.push(uk);
    }

    return ContentService.createTextOutput(
      JSON.stringify({
        ok: true,
        bridgeVersion: 3,
        updatedTabs: updatedTabs,
        patchedCells: patchedCells,
        smartPatchedCells: smartPatchedCells
      })
    ).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ ok: false, bridgeVersion: 3, error: String(err) })
    ).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}`;
}

export const APPS_SCRIPT_BRIDGE_CODE = buildAppsScriptBridgeCode();

async function postAppsScriptWebhook(
  cleanUrl: string,
  payloadBody: Record<string, unknown>,
  firebaseIdToken?: string
): Promise<{
  verifiedViaProxy: boolean;
  ok: boolean;
  bridgeVersion?: number;
  updatedTabs?: string[];
  patchedCells?: number;
  smartPatchedCells?: number;
  error?: string;
}> {
  try {
    const headers: Record<string, string> = {
      'Content-Type': 'application/json',
    };
    if (firebaseIdToken) {
      headers['X-Firebase-Auth'] = firebaseIdToken;
    }
    const proxyResp = await fetch('/api/sheets/webhook-proxy', {
      method: 'POST',
      headers,
      body: JSON.stringify({
        webhookUrl: cleanUrl,
        payload: payloadBody,
      }),
    });

    const isExpressProxy = proxyResp.headers.get('x-hsvr-webhook-proxy') === '1';
    const contentType = (proxyResp.headers.get('content-type') ?? '').toLowerCase();
    const isJson = contentType.includes('application/json');

    if (proxyResp.status !== 404 && (isExpressProxy || isJson)) {
      const json = (await proxyResp.json().catch(() => null)) as {
        ok?: boolean;
        requiresAnyoneAccess?: boolean;
        bridgeVersion?: number;
        updatedTabs?: string[];
        patchedCells?: number;
        smartPatchedCells?: number;
        error?: string;
      } | null;

      if (json) {
        // Surface real Apps Script deployment/execution failures directly
        if (json.requiresAnyoneAccess) {
          throw new Error(
            json.error ||
              'តំណលីង Apps Script មិនទាន់បើកសិទ្ធិ "Anyone" នៅពេល Deploy ទេ។'
          );
        }

        // If our own proxy rejected auth (e.g. guest/stale config before sync),
        // fall through to direct browser delivery rather than blocking the teacher.
        if (
          (proxyResp.status === 401 || proxyResp.status === 403) &&
          !json.requiresAnyoneAccess
        ) {
          // Fall through to direct browser delivery below
        } else if (!proxyResp.ok || json.ok === false) {
          throw new Error(
            json.error || `មិនអាចបញ្ជូនទៅ Google Apps Script បានទេ (HTTP ${proxyResp.status})។`
          );
        } else {
          return {
            verifiedViaProxy: true,
            ok: true,
            bridgeVersion: json.bridgeVersion,
            updatedTabs: Array.isArray(json.updatedTabs) ? json.updatedTabs : [],
            patchedCells: typeof json.patchedCells === 'number' ? json.patchedCells : 0,
            smartPatchedCells:
              typeof json.smartPatchedCells === 'number' ? json.smartPatchedCells : 0,
          };
        }
      }
    }
  } catch (err) {
    // Re-throw real Apps Script or permission errors from the server proxy
    if (err instanceof Error && !/Failed to fetch|NetworkError|Load failed/i.test(err.message)) {
      throw err;
    }
  }

  // Fallback for static environments or outer HTTP proxies blocking /api POST
  await fetch(cleanUrl, {
    method: 'POST',
    mode: 'no-cors',
    headers: {
      'Content-Type': 'text/plain;charset=utf-8',
    },
    body: JSON.stringify(payloadBody),
  });
  return {
    verifiedViaProxy: false,
    ok: true,
  };
}

export async function verifyAppsScriptWebhookAccess(
  webhookUrl: string,
  firebaseIdToken?: string,
  spreadsheetId?: string
): Promise<{
  verifiedViaProxy: boolean;
  bridgeVersion?: number;
}> {
  const cleanUrl = webhookUrl.trim();
  const cleanSpreadsheetId = (spreadsheetId ?? '').trim();
  if (!isValidAppsScriptWebhookUrl(cleanUrl)) {
    throw new Error('តំណលីង Google Apps Script Web App មិនត្រឹមត្រូវទេ។');
  }
  const res = await postAppsScriptWebhook(
    cleanUrl,
    {
      source: 'school-score-app',
      ping: true,
      ...(cleanSpreadsheetId ? { spreadsheetId: cleanSpreadsheetId } : {}),
      patches: [],
      sentAt: new Date().toISOString(),
    },
    firebaseIdToken
  );
  if (!res.verifiedViaProxy) {
    throw new Error(
      'មិនអាចផ្ទៀងផ្ទាត់សិទ្ធិ "Anyone" របស់តំណលីង Apps Script តាម Server បានទេ។ សូមពិនិត្យថាបាន Deploy ជា Web App ដោយកំណត់ Who has access = Anyone។'
    );
  }
  return {
    verifiedViaProxy: res.verifiedViaProxy,
    bridgeVersion: res.bridgeVersion,
  };
}

export async function syncTabsViaWebhook(
  webhookUrl: string,
  tabData: SheetTabPayload[],
  firebaseIdToken?: string,
  spreadsheetId?: string
): Promise<WebhookSyncResult> {
  const cleanUrl = webhookUrl.trim();
  const cleanSpreadsheetId = (spreadsheetId ?? '').trim();
  if (!isValidAppsScriptWebhookUrl(cleanUrl)) {
    throw new Error('តំណលីង Google Apps Script Web App មិនត្រឹមត្រូវទេ។');
  }
  if (tabData.length === 0) {
    return { updatedTabs: [], totalCellsWritten: 0, verifiedViaProxy: false };
  }

  const res = await postAppsScriptWebhook(
    cleanUrl,
    {
      source: 'school-score-app',
      sentAt: new Date().toISOString(),
      ...(cleanSpreadsheetId ? { spreadsheetId: cleanSpreadsheetId } : {}),
      tabs: tabData,
    },
    firebaseIdToken
  );

  const totalRowsWritten = tabData.reduce((acc, t) => acc + t.rows.length, 0);
  return {
    updatedTabs: res.updatedTabs?.length ? res.updatedTabs : tabData.map((t) => t.tabTitle),
    totalCellsWritten: totalRowsWritten,
    bridgeVersion: res.bridgeVersion,
    verifiedViaProxy: res.verifiedViaProxy,
  };
}

export async function syncMonthPatchesViaWebhook(
  webhookUrl: string,
  patchesOrPayload:
    | MonthCellPatch[]
    | { patches?: MonthCellPatch[]; smartPatches?: SmartMonthCellPatch[] },
  firebaseIdToken?: string,
  spreadsheetId?: string
): Promise<WebhookSyncResult> {
  const cleanUrl = webhookUrl.trim();
  const cleanSpreadsheetId = (spreadsheetId ?? '').trim();
  if (!isValidAppsScriptWebhookUrl(cleanUrl)) {
    throw new Error('តំណលីង Google Apps Script Web App មិនត្រឹមត្រូវទេ។');
  }

  const patches = Array.isArray(patchesOrPayload)
    ? patchesOrPayload
    : patchesOrPayload.patches ?? [];
  const smartPatches = Array.isArray(patchesOrPayload)
    ? []
    : patchesOrPayload.smartPatches ?? [];

  if (patches.length === 0 && smartPatches.length === 0) {
    return { updatedTabs: [], totalCellsWritten: 0, verifiedViaProxy: false };
  }

  const res = await postAppsScriptWebhook(
    cleanUrl,
    {
      source: 'school-score-app',
      sentAt: new Date().toISOString(),
      ...(cleanSpreadsheetId ? { spreadsheetId: cleanSpreadsheetId } : {}),
      ...(patches.length > 0 ? { patches } : {}),
      ...(smartPatches.length > 0 ? { smartPatches } : {}),
    },
    firebaseIdToken
  );

  if (
    res.verifiedViaProxy &&
    patches.length === 0 &&
    smartPatches.length > 0 &&
    !res.bridgeVersion
  ) {
    throw new Error(
      'ស្គ្រីប Apps Script ក្នុង Google Sheet ជាកំណែចាស់ — សូមចម្លងកូដ Apps Script កំណែថ្មីពីផ្ទាំង «ផ្ទុកក្នុង Google Sheets» ទៅ Paste & Deploy (New deployment) ម្តងទៀត ដើម្បីឱ្យពិន្ទុរត់ចូល Tab ខែដោយស្វ័យប្រវត្តិ។'
    );
  }

  const totalWritten = res.verifiedViaProxy
    ? (res.patchedCells ?? 0) + (res.smartPatchedCells ?? 0)
    : patches.length + smartPatches.length;

  return {
    updatedTabs:
      res.updatedTabs?.length
        ? res.updatedTabs
        : Array.from(
            new Set([
              ...patches.map((p) => p.tabTitle),
              ...smartPatches.map((s) => s.tabTitle).filter(Boolean),
            ])
          ),
    totalCellsWritten: totalWritten,
    bridgeVersion: res.bridgeVersion,
    smartPatchedCells: res.smartPatchedCells,
    verifiedViaProxy: res.verifiedViaProxy,
  };
}

export async function clearAndWriteTabs(
  spreadsheetId: string,
  accessToken: string,
  tabData: SheetTabPayload[]
): Promise<SyncResult> {
  const tabTitles = tabData.map((t) => t.tabTitle);
  const meta = await ensureSheetTabsExist(spreadsheetId, accessToken, tabTitles);

  // Clear previous cell contents across full columns so multi-month stacked rows never leave stale data
  await sheetsFetch(
    `${SHEETS_API_BASE}/${encodeURIComponent(spreadsheetId)}/values:batchClear`,
    accessToken,
    {
      method: 'POST',
      body: JSON.stringify({
        ranges: tabTitles.map((title) => `${quoteSheetName(title)}!A:AZ`),
      }),
    }
  );

  // Write fresh structured values
  await sheetsFetch(
    `${SHEETS_API_BASE}/${encodeURIComponent(spreadsheetId)}/values:batchUpdate`,
    accessToken,
    {
      method: 'POST',
      body: JSON.stringify({
        valueInputOption: 'USER_ENTERED',
        data: tabData.map((t) => ({
          range: `${quoteSheetName(t.tabTitle)}!A1`,
          values: t.rows,
        })),
      }),
    }
  );

  const totalRowsWritten = tabData.reduce((acc, t) => acc + t.rows.length, 0);
  return {
    spreadsheetId: meta.spreadsheetId,
    spreadsheetUrl: meta.spreadsheetUrl,
    updatedTabs: tabTitles,
    totalRowsWritten,
  };
}

const KHMER_DIGITS = '០១២៣៤៥៦៧៨៩';

function toKhmerDigits(str: string): string {
  return str.replace(/[0-9]/g, (d) => KHMER_DIGITS[Number(d)] ?? d);
}

export const REPORT_TAB_TITLE = 'របាយការណ៍រដ្ឋបាល';
export const ALL_SCORES_TAB_TITLE = 'ទិន្នន័យពិន្ទុទាំងអស់';

export function getGradeTabTitle(grade: string): string {
  const normalized = normalizeLegacyGrade(grade);
  return sanitizeSheetTabTitle(`ថ្នាក់ទី${toKhmerDigits(normalized)}`);
}

export function buildLiveTabsForTargets(params: {
  classGroups: ClassGroup[];
  targetClasses: { grade: string; section?: string }[];
  scoresByDocId: Map<string, ScoreRecord>;
  teacherAssignmentsByDocId: Map<string, TeacherAssignment>;
  termId?: string;
  focusTermIds?: string[];
  includeSummaryTabs?: boolean;
  disabledSubjectsByGrade?: Partial<Record<string, SubjectId[]>> | null;
  schoolName?: string;
}): SheetTabPayload[] {
  const seenGrades = new Set<string>();
  const tabs: SheetTabPayload[] = [];
  const focusTerms = params.focusTermIds?.length
    ? params.focusTermIds
    : [params.termId || DEFAULT_TERM_ID];

  for (const target of params.targetClasses) {
    const normalizedGrade = normalizeLegacyGrade(target.grade, target.section);
    if (seenGrades.has(normalizedGrade)) continue;
    seenGrades.add(normalizedGrade);

    const gradeClasses = params.classGroups.filter(
      (g) => normalizeLegacyGrade(g.grade, g.section) === normalizedGrade
    );

    tabs.push({
      tabTitle: getGradeTabTitle(normalizedGrade),
      rows: buildGradeConsolidatedRows({
        grade: normalizedGrade,
        gradeClasses,
        scoresByDocId: params.scoresByDocId,
        teacherAssignmentsByDocId: params.teacherAssignmentsByDocId,
        focusTermIds: focusTerms,
        schoolName: params.schoolName,
      }),
    });
  }

  if (params.includeSummaryTabs) {
    tabs.push({
      tabTitle: REPORT_TAB_TITLE,
      rows: buildConsolidatedAdminReportRows(
        params.classGroups,
        params.scoresByDocId,
        focusTerms,
        params.disabledSubjectsByGrade,
        params.schoolName
      ),
    });
    tabs.push({
      tabTitle: ALL_SCORES_TAB_TITLE,
      rows: buildConsolidatedFlatScoreRows(
        params.classGroups,
        params.scoresByDocId,
        params.teacherAssignmentsByDocId,
        focusTerms
      ),
    });
  }

  return tabs;
}

export function buildAllTabsPayload(params: {
  classGroups: ClassGroup[];
  scoresByDocId: Map<string, ScoreRecord>;
  teacherAssignmentsByDocId: Map<string, TeacherAssignment>;
  termId?: string;
  focusTermIds?: string[];
  disabledSubjectsByGrade?: Partial<Record<string, SubjectId[]>> | null;
  schoolName?: string;
}): SheetTabPayload[] {
  const focusTerms = params.focusTermIds?.length
    ? params.focusTermIds
    : [params.termId || DEFAULT_TERM_ID];

  const groupsByGrade = new Map<string, ClassGroup[]>();
  for (const cls of params.classGroups) {
    const normalizedGrade = normalizeLegacyGrade(cls.grade, cls.section);
    const list = groupsByGrade.get(normalizedGrade) ?? [];
    list.push(cls);
    groupsByGrade.set(normalizedGrade, list);
  }

  const orderedGrades = Array.from(groupsByGrade.keys()).sort(compareGrades);
  const gradeTabs: SheetTabPayload[] = orderedGrades.map((grade) => ({
    tabTitle: getGradeTabTitle(grade),
    rows: buildGradeConsolidatedRows({
      grade,
      gradeClasses: groupsByGrade.get(grade) ?? [],
      scoresByDocId: params.scoresByDocId,
      teacherAssignmentsByDocId: params.teacherAssignmentsByDocId,
      focusTermIds: focusTerms,
      schoolName: params.schoolName,
    }),
  }));

  return [
    {
      tabTitle: REPORT_TAB_TITLE,
      rows: buildConsolidatedAdminReportRows(
        params.classGroups,
        params.scoresByDocId,
        focusTerms,
        params.disabledSubjectsByGrade,
        params.schoolName
      ),
    },
    {
      tabTitle: ALL_SCORES_TAB_TITLE,
      rows: buildConsolidatedFlatScoreRows(
        params.classGroups,
        params.scoresByDocId,
        params.teacherAssignmentsByDocId,
        focusTerms
      ),
    },
    ...gradeTabs,
  ];
}

export async function syncGradeToGoogleSheet(params: {
  spreadsheetId: string;
  accessToken: string;
  grade: string;
  gradeClasses: ClassGroup[];
  scoresByDocId: Map<string, ScoreRecord>;
  teacherAssignmentsByDocId: Map<string, TeacherAssignment>;
  termId: string;
  schoolName?: string;
}): Promise<SyncResult> {
  const normalizedGrade = normalizeLegacyGrade(params.grade);
  const tabTitle = getGradeTabTitle(normalizedGrade);
  const rows = buildGradeConsolidatedRows({
    grade: normalizedGrade,
    gradeClasses: params.gradeClasses,
    scoresByDocId: params.scoresByDocId,
    teacherAssignmentsByDocId: params.teacherAssignmentsByDocId,
    focusTermIds: [params.termId],
    schoolName: params.schoolName,
  });

  return clearAndWriteTabs(params.spreadsheetId, params.accessToken, [{ tabTitle, rows }]);
}

export async function syncAllClassesToGoogleSheet(params: {
  spreadsheetId: string;
  accessToken: string;
  classGroups: ClassGroup[];
  scoresByDocId: Map<string, ScoreRecord>;
  teacherAssignmentsByDocId: Map<string, TeacherAssignment>;
  termId: string;
  disabledSubjectsByGrade?: Partial<Record<string, SubjectId[]>> | null;
  schoolName?: string;
}): Promise<SyncResult> {
  const tabData = buildAllTabsPayload(params);
  return clearAndWriteTabs(params.spreadsheetId, params.accessToken, tabData);
}

export function buildClassScoreTsv(params: {
  grade: string;
  section: string;
  students: Student[];
  scoresByDocId: Map<string, ScoreRecord>;
  teacherAssignmentsByDocId: Map<string, TeacherAssignment>;
  termId: string;
  schoolName?: string;
}): string {
  const rows = buildClassScoreMatrixRows(
    { grade: params.grade, section: params.section, students: params.students },
    params.scoresByDocId,
    params.teacherAssignmentsByDocId,
    params.termId,
    params.schoolName
  );
  return rows
    .map((row) =>
      row
        .map((cell) =>
          String(cell ?? '')
            .replace(/\t/g, ' ')
            .replace(/\r?\n/g, ' ')
        )
        .join('\t')
    )
    .join('\n');
}

// ============================================================================
// Existing Month-Tab Google Sheets Helpers (Non-Destructive Read & Patch)
// ============================================================================

const TERM_MONTH_KEYWORDS: Record<string, string[]> = {
  '2026-11': ['វិច្ឆិកា', 'november', 'nov', '11'],
  '2026-12': ['ធ្នូ', 'december', 'dec', '12'],
  '2027-01': ['មករា', 'january', 'jan', '01'],
  '2027-02': ['កុម្ភៈ', 'កុម្ភះ', 'february', 'feb', '02'],
  '2027-03': ['មីនា', 'march', 'mar', '03'],
  '2027-S1': ['ឆមាសទី១', 'ឆមាសទី1', 'ឆមាស១', 'ឆមាស ១', 'ឆមាស 1', 'semester 1', 'sem1', 's1'],
  '2027-04': ['មេសា', 'april', 'apr', '04'],
  '2027-05': ['ឧសភា', 'may', '05'],
  '2027-06': ['មិថុនា', 'june', 'jun', '06'],
  '2027-07': ['កក្កដា', 'july', 'jul', '07'],
  '2027-S2': ['ឆមាសទី២', 'ឆមាសទី2', 'ឆមាស២', 'ឆមាស ២', 'ឆមាស 2', 'semester 2', 'sem2', 's2'],
};

function convertKhmerDigitsToAscii(str: string): string {
  return str.replace(/[០-៩]/g, (ch) => String(KHMER_DIGITS.indexOf(ch)));
}

function normalizeKhmerHeaderVariants(str: string): string {
  return str
    .replace(/គោត្ដ/g, 'គោត្ត')
    .replace(/កំនើត/g, 'កំណើត')
    .replace(/សំគាល់/g, 'សម្គាល់')
    .replace(/ឈ្នោះ/g, 'ឈ្មោះ');
}

export function normalizeSheetMatchText(raw: string): string {
  return normalizeKhmerHeaderVariants(
    convertKhmerDigitsToAscii(raw)
      .trim()
      .toLowerCase()
      .replace(/[\u200b\u200c\u200d\ufeff]/g, '')
      .replace(/\s+/g, ' ')
  );
}

function normalizeHeaderCompact(raw: string): string {
  return normalizeSheetMatchText(raw).replace(/[\s_\-./()[\]:,&+។៖"'\r\n]+/g, '');
}

export function autoMapTermsToSheetTabs(sheetTitles: string[]): Record<string, string> {
  const mapped: Record<string, string> = {};
  const normalizedTabs = sheetTitles.map((title) => ({
    raw: title,
    norm: normalizeSheetMatchText(title),
    compact: normalizeHeaderCompact(title),
  }));

  for (const term of TERMS) {
    const keywords = TERM_MONTH_KEYWORDS[term.id] ?? [];
    let matchedTitle = '';
    for (const kw of keywords) {
      const nkw = normalizeSheetMatchText(kw);
      const exact = normalizedTabs.find(
        (t) => t.norm === nkw || t.compact === normalizeHeaderCompact(kw)
      );
      if (exact) {
        matchedTitle = exact.raw;
        break;
      }
      if (/^\d{1,2}$/.test(nkw)) {
        continue;
      }
      const partial = normalizedTabs.find((t) => t.norm.includes(nkw));
      if (partial) {
        matchedTitle = partial.raw;
        break;
      }
    }
    if (matchedTitle) {
      mapped[term.id] = matchedTitle;
    }
  }

  return mapped;
}

export const PREFERRED_STUDENT_SOURCE_TAB = 'តេស្តដើមឆ្នាំ';

function normalizeSheetTabName(name: string): string {
  return name
    .trim()
    .toLowerCase()
    .replace(/ស្ដ/g, 'ស្ត')
    .replace(/[\u200B-\u200D\uFEFF]/g, '')
    .replace(/[‐‑‒–—―−]/g, '-')
    .replace(/\s+/g, '');
}

export function findPreferredStudentSourceTab(sheetTitles: string[]): string | null {
  if (sheetTitles.length === 0) return null;

  const exact = sheetTitles.find((t) => t.trim() === PREFERRED_STUDENT_SOURCE_TAB);
  if (exact) return exact;

  const targetNorm = normalizeSheetTabName(PREFERRED_STUDENT_SOURCE_TAB);
  const normalizedMatch = sheetTitles.find((t) => normalizeSheetTabName(t) === targetNorm);
  if (normalizedMatch) return normalizedMatch;

  const containsExactPhrase = sheetTitles.find((t) =>
    normalizeSheetTabName(t).includes(targetNorm)
  );
  if (containsExactPhrase) return containsExactPhrase;

  const bothParts = sheetTitles.find((t) => {
    const n = normalizeSheetTabName(t);
    return n.includes('តេស្ត') && n.includes('ដើមឆ្នាំ');
  });
  if (bothParts) return bothParts;

  const rosterKeywords = [
    'បញ្ជីឈ្មោះសិស្ស',
    'បញ្ជីរាយនាមសិស្ស',
    'ឈ្មោះសិស្ស',
    'ទិន្នន័យសិស្ស',
    'បញ្ជីសិស្ស',
    'studentlist',
    'students',
    'roster',
  ];
  const explicitRosterTab = sheetTitles.find((t) => {
    const n = normalizeSheetTabName(t);
    if (n === normalizeSheetTabName(REPORT_TAB_TITLE) || n === normalizeSheetTabName(ALL_SCORES_TAB_TITLE)) {
      return false;
    }
    return rosterKeywords.some((kw) => n.includes(kw));
  });
  return explicitRosterTab ?? null;
}

export function resolveRequestedStudentTabs(
  sheetTitles: string[],
  targetTab?: string
): string[] {
  if (sheetTitles.length === 0) {
    return targetTab && targetTab !== '__AUTO__' && targetTab !== '__ALL_TABS__'
      ? [targetTab]
      : [];
  }

  const trimmed = (targetTab || '').trim();
  if (!trimmed || trimmed === '__AUTO__') {
    const preferred = findPreferredStudentSourceTab(sheetTitles);
    if (preferred) return [preferred];
    const reportNorm = normalizeSheetTabName(REPORT_TAB_TITLE);
    const flatScoresNorm = normalizeSheetTabName(ALL_SCORES_TAB_TITLE);
    const filtered = sheetTitles.filter((t) => {
      const n = normalizeSheetTabName(t);
      return n !== reportNorm && n !== flatScoresNorm;
    });
    return filtered.length > 0 ? filtered : sheetTitles;
  }

  if (trimmed === '__ALL_TABS__') {
    return sheetTitles;
  }

  const exact = sheetTitles.find((t) => t === trimmed || t.trim() === trimmed);
  if (exact) return [exact];

  const targetNorm = normalizeSheetTabName(trimmed);
  const normMatch = sheetTitles.find((t) => normalizeSheetTabName(t) === targetNorm);
  if (normMatch) return [normMatch];

  if (targetNorm.includes('តេស្ត') && targetNorm.includes('ដើមឆ្នាំ')) {
    const preferred = findPreferredStudentSourceTab(sheetTitles);
    if (preferred) return [preferred];
  }

  return [trimmed];
}

function columnIndexToA1Letter(zeroBasedIndex: number): string {
  let n = zeroBasedIndex + 1;
  let result = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result || 'A';
}

function parseGenderCell(raw: string): { gender: Gender; inferred: boolean } {
  const s = normalizeSheetMatchText(raw);
  if (!s) return { gender: 'ប្រុស', inferred: true };
  if (['ស្រី', 'ស', 'f', 'female', 'girl', '2'].includes(s) || s.includes('ស្រី') || s.startsWith('f')) {
    return { gender: 'ស្រី', inferred: false };
  }
  if (['ប្រុស', 'ប', 'm', 'male', 'boy', '1'].includes(s) || s.includes('ប្រុស') || s.startsWith('m')) {
    return { gender: 'ប្រុស', inferred: false };
  }
  return { gender: 'ប្រុស', inferred: true };
}

function stripClassStreamKeywords(raw: string): string {
  return convertKhmerDigitsToAscii(raw)
    .replace(/[\u200b\u200c\u200d\ufeff]/g, '')
    .replace(
      /ថ្នាក់ទី|ថ្នាក់វិទ្យាសាស[្ត្រ្ដ]+|ថ្នាក់|វិទ្យាសាស[្ត្រ្ដ]+សង្គម|វិទ្យាសាស[្ត្រ្ដ]+ពិត|វិទ្យាសាស[្ត្រ្ដ]+|សង្គម|វិជ្ជាជីវៈ|grade|class|[()[\]]/gi,
      ' '
    )
    .replace(/(?:^|\s)(?:ទី|ពិត)(?=\s*\d|\s*[A-Za-z\u1780-\u17a2]|\s*$)/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function parseGradeSectionFromText(
  rawGrade: string,
  rawSection: string,
  fallbackGrade: GradeLevel,
  fallbackSection: string
): { grade: GradeLevel; section: string } | null {
  const gClean = stripClassStreamKeywords(rawGrade);
  const sClean = convertKhmerDigitsToAscii(rawSection)
    .replace(/[\u200b\u200c\u200d\ufeff]/g, '')
    .replace(/ផ្នែក|ក្រុម|section|[()[\]]/gi, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  const combined = `${gClean} ${sClean}`.trim();
  const match = combined.match(
    /(?:^|[^\d])(7|8|9|10|11|12)(?:\s*[-./_]?\s*([A-Za-z\u1780-\u17a2][A-Za-z0-9\u1780-\u17a2]{0,3})|(?:\s+|\s*[-./_]\s*)([0-9]{1,2})(?=$|[^\d]))?/
  );
  if (!match) {
    if (sClean && /^[A-Za-z0-9\u1780-\u17a2]{1,4}$/.test(sClean)) {
      const sec = normalizeSection(sClean);
      const nextGrade = normalizeLegacyGrade(fallbackGrade, sec);
      return {
        grade: nextGrade,
        section: isSectionAllowedForGrade(nextGrade, sec)
          ? sec
          : getDefaultSectionForGrade(nextGrade, fallbackSection),
      };
    }
    return null;
  }

  const num = match[1];
  const matchedSectionToken = match[2] || match[3] || '';
  const fallbackBaseGrade = fallbackGrade.trim().split(/\s+/)[0] ?? '';
  const defaultSecForNum = num === fallbackBaseGrade ? fallbackSection || 'A' : 'A';
  let sec = normalizeSection(matchedSectionToken || sClean || defaultSecForNum);
  if (!sec || !VALIDATION_LIMITS.sectionPattern.test(sec)) {
    sec = defaultSecForNum;
  }
  const grade = normalizeLegacyGrade(num, sec);
  const validSec = isSectionAllowedForGrade(grade, sec)
    ? sec
    : getDefaultSectionForGrade(grade, sec);
  return { grade, section: validSec };
}

function detectClassBannerInRow(
  row: string[],
  fallbackGrade: GradeLevel,
  fallbackSection: string
): { grade: GradeLevel; section: string } | null {
  for (const cell of row) {
    const clean = convertKhmerDigitsToAscii(cell).trim();
    if (!clean || clean.length > 90) continue;
    if (/ថ្នាក់ទី|ថ្នាក់\s*(7|8|9|10|11|12)|class\s*(7|8|9|10|11|12)|grade\s*(7|8|9|10|11|12)/i.test(clean)) {
      const m = clean.match(
        /(?:ថ្នាក់ទី|ថ្នាក់|class|grade)\s*(7|8|9|10|11|12)\s*[-./]?\s*([A-Za-z\u1780-\u17a2])?/i
      );
      if (m) {
        const sec = normalizeSection(m[2] || fallbackSection);
        const grade = normalizeLegacyGrade(m[1], sec);
        return {
          grade,
          section: getDefaultSectionForGrade(grade, sec),
        };
      }
    }
  }
  return null;
}

export interface ParsedSheetStudentRow {
  sheetRowNumber: number; // 1-based
  sourceTab?: string;
  studentCode: string;
  fullName: string;
  gender: Gender;
  genderInferred: boolean;
  dob: string;
  grade: GradeLevel;
  section: string;
  isDuplicate: boolean;
}

export interface SkippedSheetStudentRow {
  sheetRowNumber: number; // 1-based
  sourceTab?: string;
  rawName: string;
  rawClass: string;
  reason: string;
}

interface DetectedSheetHeader {
  rowIndex: number;
  fullNameCol: number;
  firstNameCol: number;
  lastNameCol: number;
  codeCol: number;
  genderCol: number;
  dobCol: number;
  gradeCol: number;
  sectionCol: number;
  classCol: number;
}

function detectHeaderInRow(row: string[], allowSubHeaderOnly = false): DetectedSheetHeader | null {
  const nonEmptyCount = row.filter((c) => c.trim() !== '').length;
  if (nonEmptyCount < 1) return null;
  if (!allowSubHeaderOnly && nonEmptyCount < 2) return null;

  let fullNameCol = -1;
  let fullNamePriority = 0; // 2 = explicit student name header, 1 = generic ឈ្មោះ/name
  let firstNameCol = -1;
  let lastNameCol = -1;
  let codeCol = -1;
  let genderCol = -1;
  let dobCol = -1;
  let gradeCol = -1;
  let sectionCol = -1;
  let classCol = -1;
  let matchedKeywords = 0;
  let hasStrongStudentNameHeader = false;

  const alwaysNonStudentExclusions = [
    'សាលា',
    'គ្រឹះស្ថាន',
    'វិទ្យាល័យ',
    'អនុវិទ្យាល័យ',
    'បឋម',
    'អង្គភាព',
    'មុខវិជ្ជា',
    'គ្រូ',
    'នាយក',
    'ប្រធាន',
    'ឡាតាំង',
    'អង់គ្លេស',
    'school',
    'subject',
    'teacher',
    'director',
    'latin',
  ];

  const contextNonStudentExclusions = [
    'ថ្នាក់',
    'ភូមិ',
    'ឃុំ',
    'សង្កាត់',
    'ស្រុក',
    'ខណ្ឌ',
    'ខេត្ត',
    'តារាង',
    'គម្រោង',
    'ទិន្នន័យ',
    'class',
    'village',
    'commune',
    'district',
    'province',
  ];

  const specificStudentNameHeaders = [
    'គោត្តនាមនិងនាម',
    'គោត្តនាមនាម',
    'គោត្តនាមនិងនាមសិស្ស',
    'គោត្តនាមនាមសិស្ស',
    'គោត្តនាមនិងនាមខ្មែរ',
    'គោត្តនាមនាមខ្មែរ',
    'នាមនិងគោត្តនាម',
    'ឈ្មោះនិងគោត្តនាម',
    'ឈ្មោះសិស្ស',
    'រាយនាមសិស្ស',
    'បញ្ជីរាយនាម',
    'ឈ្មោះពេញ',
    'ឈ្មោះពេញសិស្ស',
    'ឈ្មោះខ្មែរ',
    'ឈ្មោះអក្សរខ្មែរ',
    'ឈ្មោះជាអក្សរខ្មែរ',
    'នាមត្រកូលនិងនាមខ្លួន',
    'នាមត្រកូលនិងនាម',
    'គោត្តនាមនិងនាមខ្លួន',
    'នាមខ្លួននិងនាមត្រកូល',
    'នាមសិស្ស',
    'fullname',
    'studentname',
    'khmername',
  ];

  row.forEach((rawCell, colIdx) => {
    const compact = normalizeHeaderCompact(rawCell);
    if (!compact || compact.length > 48) return;

    if (
      classCol === -1 &&
      !/\d/.test(compact) &&
      !compact.includes('ចំណាត់ថ្នាក់') &&
      (compact === 'ថ្នាក់' ||
        compact === 'ថ្នាក់ទី' ||
        compact === 'class' ||
        ['ថ្នាក់រៀន', 'ថ្នាក់សិក្សា', 'ថ្នាក់ផ្នែក', 'ថ្នាក់ទីផ្នែក', 'ថ្នាក់ក្រុម', 'ឈ្មោះថ្នាក់'].some(
          (k) => compact.includes(k)
        ) ||
        (compact.includes('ថ្នាក់') &&
          !compact.includes('សាលា') &&
          !compact.includes('កម្រិត') &&
          !compact.includes('សិស្ស')))
    ) {
      classCol = colIdx;
      matchedKeywords += 1;
      return;
    }

    const explicitlyStudent =
      compact.includes('សិស្ស') ||
      compact.includes('គោត្តនាម') ||
      compact.includes('student');
    const hasNonStudentWord =
      alwaysNonStudentExclusions.some((w) => compact.includes(w)) ||
      (!explicitlyStudent && contextNonStudentExclusions.some((w) => compact.includes(w)));

    if (!hasNonStudentWord) {
      const isSpecificName = specificStudentNameHeaders.some(
        (k) => compact === k || compact.includes(k)
      );
      const isGenericName = compact === 'ឈ្មោះ' || compact === 'name';
      if (isSpecificName && fullNamePriority < 2) {
        if (fullNameCol === -1) matchedKeywords += 1;
        fullNameCol = colIdx;
        fullNamePriority = 2;
        hasStrongStudentNameHeader = true;
        return;
      }
      if (isGenericName && fullNamePriority < 1) {
        fullNameCol = colIdx;
        fullNamePriority = 1;
        matchedKeywords += 1;
        return;
      }
    }

    if (
      lastNameCol === -1 &&
      !alwaysNonStudentExclusions.some((w) => compact.includes(w)) &&
      [
        'គោត្តនាម',
        'គោត្តនាមខ្មែរ',
        'គោត្តនាមសិស្ស',
        'នាមត្រកូល',
        'ត្រកូល',
        'firstname',
        'surname',
        'lastname',
      ].includes(compact)
    ) {
      lastNameCol = colIdx;
      matchedKeywords += 1;
      return;
    }

    if (
      firstNameCol === -1 &&
      !alwaysNonStudentExclusions.some((w) => compact.includes(w)) &&
      ['នាម', 'នាមខ្លួន', 'នាមខ្មែរ', 'នាមខ្លួនខ្មែរ', 'givenname'].includes(compact)
    ) {
      firstNameCol = colIdx;
      matchedKeywords += 1;
      return;
    }

    if (
      codeCol === -1 &&
      !compact.includes('សាលា') &&
      !/\d/.test(compact) &&
      ['អត្តលេខ', 'លេខសម្គាល់', 'studentcode', 'studentid', 'code'].some((k) =>
        compact.includes(k)
      )
    ) {
      codeCol = colIdx;
      matchedKeywords += 1;
      return;
    }

    if (
      genderCol === -1 &&
      (['ភេទ', 'gender', 'sex'].includes(compact) || compact.startsWith('ភេទ'))
    ) {
      genderCol = colIdx;
      matchedKeywords += 1;
      return;
    }

    if (
      dobCol === -1 &&
      ['ថ្ងៃខែឆ្នាំកំណើត', 'ថ្ងៃកំណើត', 'កំណើត', 'dob', 'birthdate', 'birthday'].some((k) =>
        compact.includes(k)
      )
    ) {
      dobCol = colIdx;
      matchedKeywords += 1;
      return;
    }

    if (
      gradeCol === -1 &&
      !/\d/.test(compact) &&
      ['កម្រិតថ្នាក់', 'grade'].some((k) => compact === k || compact.includes(k))
    ) {
      gradeCol = colIdx;
      matchedKeywords += 1;
      return;
    }

    if (
      sectionCol === -1 &&
      ['ផ្នែកនៃថ្នាក់', 'ផ្នែក', 'ក្រុម', 'section', 'room'].some((k) => compact === k)
    ) {
      sectionCol = colIdx;
      matchedKeywords += 1;
    }
  });

  const hasNameCol = fullNameCol !== -1 || (lastNameCol !== -1 && firstNameCol !== -1);
  if (!hasNameCol) {
    if (allowSubHeaderOnly && matchedKeywords >= 1) {
      return {
        rowIndex: -1,
        fullNameCol,
        firstNameCol,
        lastNameCol,
        codeCol,
        genderCol,
        dobCol,
        gradeCol,
        sectionCol,
        classCol,
      };
    }
    return null;
  }

  const hasSerial = row.some((c) => ['លរ', 'no', '#'].includes(normalizeHeaderCompact(c)));
  const isWeakGenericHeader =
    !hasStrongStudentNameHeader &&
    genderCol === -1 &&
    dobCol === -1 &&
    classCol === -1 &&
    gradeCol === -1 &&
    sectionCol === -1;
  if (isWeakGenericHeader) {
    const rowHasSummaryOrSchoolContext = row.some((c) => {
      const cc = normalizeHeaderCompact(c);
      return [
        'សាលា',
        'វិទ្យាល័យ',
        'អនុវិទ្យាល័យ',
        'គ្រឹះស្ថាន',
        'ភាគរយ',
        'សរុប',
        'មធ្យម',
        'តេស្តដើមឆ្នាំ',
        'តេស្ដដើមឆ្នាំ',
        'តំណភ្ជាប់',
        'សម្គាល់',
        'link',
        'url',
        'school',
        'percent',
      ].some((kw) => cc.includes(kw));
    });
    if (rowHasSummaryOrSchoolContext) {
      return null;
    }
  }

  if (matchedKeywords >= 2 || hasSerial || hasStrongStudentNameHeader) {
    return {
      rowIndex: -1,
      fullNameCol,
      firstNameCol,
      lastNameCol,
      codeCol,
      genderCol,
      dobCol,
      gradeCol,
      sectionCol,
      classCol,
    };
  }
  return null;
}

function mergeSheetHeaders(
  prev: DetectedSheetHeader,
  next: DetectedSheetHeader,
  nextRowIndex: number
): DetectedSheetHeader {
  const hasExplicitSplit =
    next.lastNameCol !== -1 &&
    next.firstNameCol !== -1 &&
    next.lastNameCol !== next.firstNameCol &&
    next.fullNameCol === -1;
  return {
    rowIndex: nextRowIndex,
    fullNameCol: hasExplicitSplit
      ? -1
      : next.fullNameCol !== -1
      ? next.fullNameCol
      : prev.fullNameCol,
    firstNameCol: next.firstNameCol !== -1 ? next.firstNameCol : prev.firstNameCol,
    lastNameCol: next.lastNameCol !== -1 ? next.lastNameCol : prev.lastNameCol,
    codeCol: next.codeCol !== -1 ? next.codeCol : prev.codeCol,
    genderCol: next.genderCol !== -1 ? next.genderCol : prev.genderCol,
    dobCol: next.dobCol !== -1 ? next.dobCol : prev.dobCol,
    gradeCol: next.gradeCol !== -1 ? next.gradeCol : prev.gradeCol,
    sectionCol: next.sectionCol !== -1 ? next.sectionCol : prev.sectionCol,
    classCol: next.classCol !== -1 ? next.classCol : prev.classCol,
  };
}

function isLikelyClassValueCell(raw: string, allowBareGradeNumber = false): boolean {
  const hasExplicitClassKeyword = /ថ្នាក់ទី|ថ្នាក់|grade|class/i.test(raw);
  const clean = stripClassStreamKeywords(raw);
  if (
    /^(7|8|9|10|11|12)(?:\s*[-./_]?\s*([A-Za-z\u1780-\u17a2][A-Za-z0-9\u1780-\u17a2]{0,3})|(?:\s*[-./_]\s*|\s+)(\d{1,2}))$/.test(
      clean
    )
  ) {
    return true;
  }
  return (hasExplicitClassKeyword || allowBareGradeNumber) && /^(7|8|9|10|11|12)$/.test(clean);
}

function inferClassColFromRows(
  rows: string[][],
  startRowIndex: number,
  header: DetectedSheetHeader
): number {
  const skipCols = new Set(
    [
      header.fullNameCol,
      header.firstNameCol,
      header.lastNameCol,
      header.codeCol,
      header.genderCol,
      header.dobCol,
    ].filter((c) => c >= 0)
  );
  const sampleRows: string[][] = [];
  for (let r = startRowIndex; r < rows.length && sampleRows.length < 50; r += 1) {
    const row = rows[r] ?? [];
    if (row.some((c) => c.trim() !== '')) {
      sampleRows.push(row);
    }
  }
  if (sampleRows.length === 0) return -1;

  // Prefer Column E (index 4) first, then scan other columns
  const maxCols = sampleRows.reduce((m, r) => Math.max(m, r.length), 0);
  const candidates = [4, ...Array.from({ length: maxCols }, (_, i) => i).filter((i) => i !== 4)];
  for (const colIdx of candidates) {
    if (skipCols.has(colIdx)) continue;
    let nonEmpty = 0;
    let matched = 0;
    for (const row of sampleRows) {
      const val = (row[colIdx] ?? '').trim();
      if (!val) continue;
      nonEmpty += 1;
      if (isLikelyClassValueCell(val, colIdx === 4)) matched += 1;
    }
    if (
      (nonEmpty >= 2 && matched / nonEmpty >= 0.5) ||
      (colIdx === 4 && matched >= 1 && (nonEmpty <= 2 || matched / nonEmpty >= 0.35))
    ) {
      return colIdx;
    }
  }
  return -1;
}

function isSkippableNonStudentRow(fullName: string, rowTextNorm: string): boolean {
  const normName = normalizeSheetMatchText(fullName);
  if (!normName) return true;
  if (normName.length > 55) return true;
  if (/^[()[\]\d.\s\-_/%]+$/.test(normName)) return true;
  if (/%/.test(normName)) return true;
  if (/^[*\u2022👉※\-–+=#@!?/]/.test(normName)) return true;
  if (/[*_\\|<>?!=@#$%^&{}\[\]~`]/.test(normName)) return true;
  if (/[:៖]\s+\S/.test(normName)) return true;
  if (!/[\u1780-\u17D3A-Za-z]{2,}/.test(normName.replace(/[:៖]/g, 'ៈ'))) return true;
  if (/^\d/.test(normName) || /\d{2,}/.test(normName)) return true;
  if (/^ថ្នាក់\s*(ទី)?\s*(7|8|9|10|11|12)\b/.test(normName)) return true;
  if (/(?:^|[\s\-–.])សាលា/.test(normName)) return true;

  // Reject URLs, domains, spreadsheet links, and email addresses
  if (
    /https?:\/\/|www\.|docs\.google|drive\.google|spreadsheets|gid=|usp=|@|\.(com|org|net|edu|gov|kh|io)\b/i.test(
      normName
    )
  ) {
    return true;
  }

  // Reject spreadsheet boolean literals, formula errors, gender labels, and empty placeholders
  const exactBogusTokens = new Set([
    'true',
    'false',
    'null',
    'undefined',
    'none',
    'nil',
    'nan',
    'n/a',
    'na',
    'ok',
    'yes',
    'no',
    'error',
    'err',
    'ប្រុស',
    'ស្រី',
    'male',
    'female',
    'គ្មាន',
    'មិនមាន',
    'ទទេ',
    'សរុប',
    'មធ្យម',
    'ផ្សេងៗ',
  ]);
  if (exactBogusTokens.has(normName)) {
    return true;
  }

  const nonStudentTokens = [
    'អនុវិទ្យាល័យ',
    'វិទ្យាល័យ',
    'បឋមសិក្សា',
    'សាលារៀន',
    'សាលាបឋម',
    'សាលាអនុ',
    'សាលាវិទ្យា',
    'មត្តេយ្យ',
    'មជ្ឈមណ្ឌល',
    'វិទ្យាស្ថាន',
    'សាកលវិទ្យាល័យ',
    'អង្គភាព',
    'មន្ទីរអប់រំ',
    'ការិយាល័យអប់រំ',
    'ក្រសួងអប់រំ',
    'គ្រឹះស្ថាន',
    'ព្រះរាជាណាចក្រ',
    'សាធារណរដ្ឋ',
    'តេស្តដើមឆ្នាំ',
    'តេស្ដដើមឆ្នាំ',
    'ឆ្នាំសិក្សា',
    'ធ្វើផែនការ',
    'កិច្ចព្រមព្រៀង',
    'កំណត់សម្គាល់',
    'សម្គាល់៖',
    'ចំណាំ៖',
    'ពិន្ទុ',
    'មុខវិជ្ជា',
    'លេខសូន្យ',
    'អវត្តមាន',
    'ប្រសិនបើ',
    'សូមជំនួស',
    'សូមបញ្ចូល',
    'ត្រូវបញ្ចូល',
    'រៀបចំដោយ',
    'ពិនិត្យដោយ',
    'បានឃើញ',
    'អនុ-',
    'វិទ្យា-',
    'សាលា-',
    'high school',
    'secondary school',
    'primary school',
  ];
  if (
    nonStudentTokens.some((tok) => normName.includes(tok)) ||
    /\d+\s*នាក់/.test(normName) ||
    normName === 'សម្គាល់' ||
    normName === 'ចំណាំ'
  ) {
    return true;
  }

  const skipPrefixes = [
    'ពិន្ទុអតិបរមា',
    'គ្រូមុខវិជ្ជា',
    'គ្រូបង្រៀន',
    'គោត្តនាម',
    'ឈ្មោះសិស្ស',
    'ឈ្មោះ',
    'ថ្នាក់ទី',
    'សរុប',
    'មធ្យម',
    'សិស្សសរុប',
    'សិស្សស្រី',
    'ចំនួនសិស្ស',
    'ប្រធាន',
    'នាយក',
    'នាយិកា',
    'កាលបរិច្ឆេទ',
    'សាលារៀន',
    'សាលា ',
    'ហត្ថលេខា',
    'កំណត់សម្គាល់',
    'សម្គាល់',
    'ផ្សេងៗ',
    'ភាគរយ',
    'ចំណាត់ថ្នាក់',
    'និទ្ទេស',
  ];
  const rowSummaryPrefixes = [
    'ពិន្ទុអតិបរមា',
    'គ្រូមុខវិជ្ជា',
    'គ្រូបង្រៀន',
    'សរុប',
    'មធ្យម',
    'សិស្សសរុប',
    'សិស្សស្រី',
    'ចំនួនសិស្ស',
    'ប្រធាន',
    'នាយក',
    'នាយិកា',
    'ហត្ថលេខា',
    'កំណត់សម្គាល់',
  ];
  return (
    skipPrefixes.some((p) => normName.startsWith(p)) ||
    rowSummaryPrefixes.some((p) => rowTextNorm.startsWith(p))
  );
}

export function isLikelyBogusImportedStudent(student: {
  fullName: string;
  grade: string;
  section: string;
}): boolean {
  const norm = normalizeSheetMatchText(student.fullName);
  if (isSkippableNonStudentRow(student.fullName, norm)) return true;
  if (student.section === '77') return true;
  return false;
}

function isTrivialPlaceholderCode(normCode: string): boolean {
  return !normCode || /^[-_.0/\\]+$/.test(normCode) || ['na', 'n/a', 'none', 'គ្មាន', 'មិនមាន'].includes(normCode);
}

export function parseStudentsFromSheetValues(params: {
  rows: string[][];
  defaultGrade: GradeLevel;
  defaultSection: string;
  tabTitle?: string;
  existingStudents?: Student[];
}): ParsedSheetStudentRow[] {
  return parseStudentsFromSheetValuesWithReport(params).rows;
}

export function parseStudentsFromSheetValuesWithReport(params: {
  rows: string[][];
  defaultGrade: GradeLevel;
  defaultSection: string;
  tabTitle?: string;
  existingStudents?: Student[];
}): { rows: ParsedSheetStudentRow[]; skippedRows: SkippedSheetStudentRow[] } {
  const skippedRows: SkippedSheetStudentRow[] = [];
  const existingKeys = new Set<string>();
  const existingKeyCounts = new Map<string, number>();
  const existingCodeCounts = new Map<string, number>();
  for (const st of params.existingStudents ?? []) {
    const key = `${normalizeSheetMatchText(st.fullName)}__${st.grade}__${normalizeSection(st.section)}`;
    existingKeys.add(key);
    existingKeyCounts.set(key, (existingKeyCounts.get(key) ?? 0) + 1);
    const normCode = normalizeSheetMatchText(st.studentCode);
    if (!isTrivialPlaceholderCode(normCode)) {
      existingCodeCounts.set(normCode, (existingCodeCounts.get(normCode) ?? 0) + 1);
    }
  }

  const tabClassHint = params.tabTitle
    ? detectClassBannerInRow([params.tabTitle], params.defaultGrade, params.defaultSection) ??
      parseGradeSectionFromText(
        params.tabTitle,
        '',
        params.defaultGrade,
        params.defaultSection
      )
    : null;

  let currentGrade = tabClassHint?.grade ?? params.defaultGrade;
  let currentSection =
    tabClassHint?.section ??
    getDefaultSectionForGrade(params.defaultGrade, params.defaultSection);

  const extractStudentNameFromCD = (row: string[], colDIsNonName: boolean): string => {
    const colC = (row[2] ?? '').trim().replace(/\s+/g, ' ');
    const colD = colDIsNonName ? '' : (row[3] ?? '').trim().replace(/\s+/g, ' ');
    if (colC && colD) {
      const normD = normalizeSheetMatchText(colD);
      const dIsGender = ['ប្រុស', 'ស្រី', 'ប', 'ស', 'm', 'f', 'male', 'female'].includes(normD);
      const dIsNumberOrDate = /^\d+([-/.\s]\d+)*$/.test(convertKhmerDigitsToAscii(colD).trim());
      if (dIsGender || dIsNumberOrDate || isLikelyClassValueCell(colD)) {
        return colC.slice(0, VALIDATION_LIMITS.fullNameMax);
      }
      return `${colC} ${colD}`.trim().slice(0, VALIDATION_LIMITS.fullNameMax);
    }
    return (colC || colD).slice(0, VALIDATION_LIMITS.fullNameMax);
  };

  // Strict C17:D (student name in Col C to Col D) + E17:E (class in Col E) parser starting at Row 17
  if (params.rows.length >= 17) {
    const sampleLimit = Math.min(params.rows.length, 150);
    const isPreferredTestTab = Boolean(
      params.tabTitle && findPreferredStudentSourceTab([params.tabTitle])
    );

    let optHeader: DetectedSheetHeader | null = null;
    for (let r = 11; r <= 15 && r < params.rows.length; r += 1) {
      const row = params.rows[r] ?? [];
      const allowSub = Boolean(optHeader && r === optHeader.rowIndex + 1);
      const h = detectHeaderInRow(row, allowSub);
      if (h) {
        optHeader =
          optHeader && r <= optHeader.rowIndex + 2
            ? mergeSheetHeaders(optHeader, h, r)
            : { ...h, rowIndex: r };
      }
    }

    // Check if Col D (index 3) is actually a non-name column (gender, class, date, code, or Latin name)
    let colDExplicitNonName = false;
    if (
      optHeader &&
      (optHeader.genderCol === 3 ||
        optHeader.dobCol === 3 ||
        optHeader.codeCol === 3 ||
        optHeader.classCol === 3 ||
        optHeader.gradeCol === 3 ||
        optHeader.sectionCol === 3)
    ) {
      colDExplicitNonName = true;
    } else {
      for (let r = 11; r <= 15 && r < params.rows.length; r += 1) {
        const dHeader = normalizeHeaderCompact(params.rows[r]?.[3] ?? '');
        if (
          dHeader &&
          ['ឡាតាំង', 'អង់គ្លេស', 'latin', 'english', 'ភេទ', 'gender', 'sex'].some((kw) =>
            dHeader.includes(kw)
          )
        ) {
          colDExplicitNonName = true;
          break;
        }
      }
    }

    let dNonEmpty = 0;
    let dNonNameHits = 0;
    for (let r = 16; r < sampleLimit; r += 1) {
      const dRaw = (params.rows[r]?.[3] ?? '').trim();
      if (!dRaw) continue;
      dNonEmpty += 1;
      const dNorm = normalizeSheetMatchText(dRaw);
      const dAscii = convertKhmerDigitsToAscii(dRaw).trim();
      if (
        ['ប្រុស', 'ស្រី', 'ប', 'ស', 'm', 'f', 'male', 'female'].includes(dNorm) ||
        isLikelyClassValueCell(dRaw) ||
        /^\d+([-/.\s]\d+)*$/.test(dAscii)
      ) {
        dNonNameHits += 1;
      }
    }
    const colDIsNonName =
      colDExplicitNonName || (dNonEmpty >= 2 && dNonNameHits / dNonEmpty >= 0.5);

    let cd17NameHits = 0;
    for (let r = 16; r < params.rows.length; r += 1) {
      const row = params.rows[r] ?? [];
      const candidateName = extractStudentNameFromCD(row, colDIsNonName);
      if (candidateName && !isSkippableNonStudentRow(candidateName, normalizeSheetMatchText(candidateName))) {
        cd17NameHits += 1;
      }
    }

    // Explicitly scan Column E (E17:E, index 4) across ALL student rows (r >= 16) for class values
    let colENonEmpty = 0;
    let colEClassHits = 0;
    let colEGenderHits = 0;
    let colEDobHits = 0;
    for (let r = 16; r < params.rows.length; r += 1) {
      const row = params.rows[r] ?? [];
      const candidateName = extractStudentNameFromCD(row, colDIsNonName);
      if (!candidateName || isSkippableNonStudentRow(candidateName, normalizeSheetMatchText(candidateName))) {
        continue;
      }
      const v = (row[4] ?? '').trim();
      if (!v) continue;
      colENonEmpty += 1;
      const vNorm = normalizeSheetMatchText(v);
      const vAscii = convertKhmerDigitsToAscii(v).trim();
      if (isLikelyClassValueCell(v, true)) colEClassHits += 1;
      if (['ប្រុស', 'ស្រី', 'ប', 'ស', 'm', 'f', 'male', 'female'].includes(vNorm)) colEGenderHits += 1;
      if (/^\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}$/.test(vAscii)) colEDobHits += 1;
    }
    const colEIsClass =
      colEClassHits >= 1 &&
      (colENonEmpty <= 2 || colEClassHits / Math.max(colENonEmpty, 1) >= 0.35) &&
      colEGenderHits / Math.max(colENonEmpty, 1) < 0.5 &&
      colEDobHits / Math.max(colENonEmpty, 1) < 0.5;

    // Ensure we don't chop off rows 2..16 if the sheet actually has a normal table starting at rows 1..11
    let hasEarlyTable = false;
    if (!isPreferredTestTab && !optHeader && !colEIsClass) {
      let earlyHeader: DetectedSheetHeader | null = null;
      let earlyNameHits = 0;
      for (let r = 0; r <= 14; r += 1) {
        const row = params.rows[r] ?? [];
        const allowSub = Boolean(earlyHeader && r === earlyHeader.rowIndex + 1);
        const h = detectHeaderInRow(row, allowSub);
        if (h && r <= 10) {
          earlyHeader = { ...h, rowIndex: r };
          continue;
        }
        if (earlyHeader) {
          const n =
            earlyHeader.fullNameCol !== -1
              ? (row[earlyHeader.fullNameCol] ?? '').trim()
              : earlyHeader.lastNameCol !== -1 && earlyHeader.firstNameCol !== -1
              ? `${(row[earlyHeader.lastNameCol] ?? '').trim()} ${(row[earlyHeader.firstNameCol] ?? '').trim()}`.trim()
              : '';
          if (n && !isSkippableNonStudentRow(n, normalizeSheetMatchText(n))) {
            earlyNameHits += 1;
          }
        }
      }
      hasEarlyTable = earlyNameHits >= 2;
    }

    const maxCols = params.rows
      .slice(16, sampleLimit)
      .reduce((m, r) => Math.max(m, r.length), 0);

    let codeCol = optHeader?.codeCol ?? -1;
    let genderCol = optHeader?.genderCol ?? -1;
    let dobCol = optHeader?.dobCol ?? -1;
    let gradeCol = optHeader?.gradeCol ?? -1;
    let classCol = optHeader?.classCol ?? -1;
    let sectionCol = optHeader?.sectionCol ?? -1;

    if (codeCol === 2 || (!colDIsNonName && codeCol === 3)) codeCol = -1;
    if (genderCol === 2 || (!colDIsNonName && genderCol === 3)) genderCol = -1;
    if (dobCol === 2 || (!colDIsNonName && dobCol === 3)) dobCol = -1;
    if (gradeCol === 2 || (!colDIsNonName && gradeCol === 3)) gradeCol = -1;
    if (classCol === 2 || (!colDIsNonName && classCol === 3)) classCol = -1;
    if (sectionCol === 2 || (!colDIsNonName && sectionCol === 3)) sectionCol = -1;

    // Prioritize Column E (E17:E) whenever Column E contains class values
    if (colEIsClass) {
      classCol = 4;
      gradeCol = -1;
      if (sectionCol === 4) sectionCol = -1;
      if (codeCol === 4) codeCol = -1;
      if (genderCol === 4) genderCol = -1;
      if (dobCol === 4) dobCol = -1;
    }

    if (genderCol === -1) {
      for (let c = 0; c < maxCols; c += 1) {
        if (c === 2 || (!colDIsNonName && c === 3) || c === classCol || c === gradeCol) continue;
        let nonEmpty = 0;
        let genderHits = 0;
        for (let r = 16; r < sampleLimit; r += 1) {
          const v = normalizeSheetMatchText(params.rows[r]?.[c] ?? '');
          if (!v) continue;
          nonEmpty += 1;
          if (['ប្រុស', 'ស្រី', 'ប', 'ស', 'm', 'f', 'male', 'female'].includes(v)) {
            genderHits += 1;
          }
        }
        if (nonEmpty >= 2 && genderHits / nonEmpty >= 0.5) {
          genderCol = c;
          break;
        }
      }
    }

    if (classCol === -1 && gradeCol === -1) {
      const colCandidates = [
        4,
        5,
        6,
        ...Array.from({ length: maxCols }, (_, i) => i).filter(
          (i) => i !== 4 && i !== 5 && i !== 6
        ),
      ];
      for (const c of colCandidates) {
        if (c === 2 || (!colDIsNonName && c === 3) || c === genderCol || c === codeCol || c === dobCol) {
          continue;
        }
        let nonEmpty = 0;
        let classHits = 0;
        for (let r = 16; r < params.rows.length; r += 1) {
          const v = (params.rows[r]?.[c] ?? '').trim();
          if (!v) continue;
          nonEmpty += 1;
          if (isLikelyClassValueCell(v, c === 4)) classHits += 1;
        }
        if (
          (nonEmpty >= 2 && classHits / nonEmpty >= 0.5) ||
          (c === 4 && classHits >= 1 && (nonEmpty <= 2 || classHits / nonEmpty >= 0.35))
        ) {
          classCol = c;
          break;
        }
      }
    }

    if (dobCol === -1) {
      for (let c = 0; c < maxCols; c += 1) {
        if (
          c === 2 ||
          (!colDIsNonName && c === 3) ||
          c === genderCol ||
          c === classCol ||
          c === gradeCol ||
          c === codeCol
        ) {
          continue;
        }
        let nonEmpty = 0;
        let dobHits = 0;
        for (let r = 16; r < sampleLimit; r += 1) {
          const v = convertKhmerDigitsToAscii(params.rows[r]?.[c] ?? '').trim();
          if (!v) continue;
          nonEmpty += 1;
          if (/^\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}$/.test(v)) {
            dobHits += 1;
          }
        }
        if (nonEmpty >= 2 && dobHits / nonEmpty >= 0.5) {
          dobCol = c;
          break;
        }
      }
    }

    const shouldActivateCD17 =
      !hasEarlyTable &&
      ((cd17NameHits >= 2 &&
        (isPreferredTestTab ||
          optHeader !== null ||
          classCol !== -1 ||
          gradeCol !== -1 ||
          colEIsClass ||
          cd17NameHits >= 2)) ||
        (isPreferredTestTab && cd17NameHits >= 1));

    if (shouldActivateCD17) {
      const cd17Parsed: ParsedSheetStudentRow[] = [];
      const cd17Seen = new Set<string>();
      const colEHasPerRowClasses =
        colEIsClass && colEClassHits / Math.max(cd17NameHits, 1) >= 0.65;
      let consecutiveEmptyRows = 0;
      let inPostTableFooter = false;

      for (let r = 16; r < params.rows.length; r += 1) {
        const row = params.rows[r] ?? [];
        if (!row.some((c) => c.trim() !== '')) {
          consecutiveEmptyRows += 1;
          continue;
        }

        const fullName = extractStudentNameFromCD(row, colDIsNonName);
        const rawClassPreview = (row[4] ?? '').trim();
        const rowSummary = normalizeSheetMatchText(
          row.filter((c) => c.trim() !== '').slice(0, 4).join(' ')
        );
        const isStrictFooterTrigger =
          /(ឈប់រៀន|បោះបង់|ផ្ទេរចេញ|ផ្លាស់ចេញ|លុបឈ្មោះ|បញ្ជីគ្រូ|គណៈកម្មការ|នាយកសាលា|ហត្ថលេខា)/.test(
            rowSummary
          );
        const isSummaryFooterTrigger = /(សិស្សសរុប|សរុបរួម|សរុប)/.test(rowSummary);
        if (cd17Parsed.length >= 20 && (isStrictFooterTrigger || isSummaryFooterTrigger)) {
          inPostTableFooter = true;
        }
        if (!fullName) {
          consecutiveEmptyRows += 1;
          continue;
        }
        if (isSkippableNonStudentRow(fullName, rowSummary)) {
          if (cd17Parsed.length > 0 && !isSummaryFooterTrigger && !isStrictFooterTrigger) {
            skippedRows.push({
              sheetRowNumber: r + 1,
              sourceTab: params.tabTitle,
              rawName: fullName,
              rawClass: rawClassPreview,
              reason: 'មិនមែនឈ្មោះសិស្ស (ក្បាលតារាង ឬពាក្យសម្គាល់)',
            });
          } else if (isSummaryFooterTrigger || isStrictFooterTrigger) {
            skippedRows.push({
              sheetRowNumber: r + 1,
              sourceTab: params.tabTitle,
              rawName: fullName,
              rawClass: rawClassPreview,
              reason: 'ជួរសរុប / បាតតារាង',
            });
          }
          continue;
        }

        const effectiveClassCol = gradeCol !== -1 ? gradeCol : classCol !== -1 ? classCol : 4;
        const rawClassCell = (row[effectiveClassCol] ?? '').trim();
        const rawClassNorm = normalizeSheetMatchText(rawClassCell);
        if (
          rawClassNorm &&
          /(ឈប់រៀន|បោះបង់|ផ្ទេរចេញ|ផ្លាស់ចេញ|លុបឈ្មោះ|អវត្តមាន|dropout|transferred)/i.test(
            rawClassNorm
          )
        ) {
          skippedRows.push({
            sheetRowNumber: r + 1,
            sourceTab: params.tabTitle,
            rawName: fullName,
            rawClass: rawClassCell,
            reason: 'ឈប់រៀន / ផ្ទេរចេញ',
          });
          consecutiveEmptyRows = 0;
          continue;
        }

        const rawSectionCell =
          sectionCol !== -1 &&
          sectionCol !== effectiveClassCol &&
          !isLikelyClassValueCell(rawClassCell, false)
            ? (row[sectionCol] ?? '').trim()
            : '';
        const resolvedClass =
          rawClassCell || rawSectionCell
            ? parseGradeSectionFromText(
                rawClassCell,
                rawSectionCell,
                currentGrade,
                currentSection
              )
            : null;

        const studentCode =
          codeCol !== -1
            ? (row[codeCol] ?? '').trim().slice(0, VALIDATION_LIMITS.studentCodeMax)
            : '';
        const { gender, inferred: genderInferred } =
          genderCol !== -1
            ? parseGenderCell(row[genderCol] ?? '')
            : { gender: 'ប្រុស' as Gender, inferred: true };
        const dob =
          dobCol !== -1
            ? (row[dobCol] ?? '').trim().slice(0, VALIDATION_LIMITS.dobMax)
            : '';
        const rawSerialColA = convertKhmerDigitsToAscii((row[0] ?? '').trim()).replace(/[.)]+$/, '');
        const rawSerialColB = convertKhmerDigitsToAscii((row[1] ?? '').trim()).replace(/[.)]+$/, '');
        const rawSerialAscii = /^\d{1,5}$/.test(rawSerialColA)
          ? rawSerialColA
          : /^\d{1,5}$/.test(rawSerialColB)
          ? rawSerialColB
          : '';
        const hasSerialNumber = Boolean(rawSerialAscii);

        if (resolvedClass || hasSerialNumber) {
          inPostTableFooter = false;
        }

        // If we already hit a footer/summary/dropout section and this row has no explicit class or serial, skip it
        if (
          inPostTableFooter &&
          !resolvedClass &&
          !hasSerialNumber &&
          cd17Parsed.length >= 20 &&
          colEHasPerRowClasses
        ) {
          skippedRows.push({
            sheetRowNumber: r + 1,
            sourceTab: params.tabTitle,
            rawName: fullName,
            rawClass: rawClassCell,
            reason: 'ជួរសរុប / បាតតារាង',
          });
          consecutiveEmptyRows = 0;
          continue;
        }
        // Skip blank-E rows only when trailing after empty gap or completely lacking serial, code, gender, and dob
        if (
          colEHasPerRowClasses &&
          !resolvedClass &&
          cd17Parsed.length >= 20 &&
          ((consecutiveEmptyRows >= 2 || inPostTableFooter) && !hasSerialNumber && !studentCode)
        ) {
          inPostTableFooter = true;
          skippedRows.push({
            sheetRowNumber: r + 1,
            sourceTab: params.tabTitle,
            rawName: fullName,
            rawClass: rawClassCell,
            reason: 'ជួរក្រោយបាតតារាង (គ្មានថ្នាក់ និងលេខរៀង)',
          });
          consecutiveEmptyRows = 0;
          continue;
        }
        if (
          colEHasPerRowClasses &&
          !resolvedClass &&
          cd17Parsed.length >= 20 &&
          !hasSerialNumber &&
          !studentCode &&
          genderInferred &&
          !dob
        ) {
          skippedRows.push({
            sheetRowNumber: r + 1,
            sourceTab: params.tabTitle,
            rawName: fullName,
            rawClass: rawClassCell,
            reason: 'គ្មានថ្នាក់ (E17) និងគ្មានលេខរៀង',
          });
          consecutiveEmptyRows = 0;
          continue;
        }
        inPostTableFooter = false;
        consecutiveEmptyRows = 0;

        if (resolvedClass) {
          currentGrade = resolvedClass.grade;
          currentSection = resolvedClass.section;
        }
        const grade = resolvedClass?.grade ?? currentGrade;
        const section = normalizeSection(resolvedClass?.section ?? currentSection) || 'A';

        const baseMatchKey = `${normalizeSheetMatchText(fullName)}__${grade}__${normalizeSection(section)}`;
        const distinctIdentity =
          hasSerialNumber || Boolean(resolvedClass)
            ? `row:${r + 1}`
            : studentCode && !isTrivialPlaceholderCode(normalizeSheetMatchText(studentCode))
            ? `code:${normalizeSheetMatchText(studentCode)}`
            : dob
            ? `dob:${dob}`
            : '';
        const cd17DedupKey = distinctIdentity ? `${baseMatchKey}__${distinctIdentity}` : baseMatchKey;
        if (cd17Seen.has(cd17DedupKey)) {
          skippedRows.push({
            sheetRowNumber: r + 1,
            sourceTab: params.tabTitle,
            rawName: fullName,
            rawClass: formatClassLabel(grade, section),
            reason: 'ឈ្មោះស្ទួនក្នុង Sheet',
          });
          continue;
        }
        cd17Seen.add(cd17DedupKey);

        const normCode = studentCode ? normalizeSheetMatchText(studentCode) : '';
        const remainingCodeCount = !isTrivialPlaceholderCode(normCode)
          ? existingCodeCounts.get(normCode) ?? 0
          : 0;
        const matchedByCode = remainingCodeCount > 0;
        const remainingKeyCount = existingKeyCounts.get(baseMatchKey) ?? 0;
        const isDuplicate = matchedByCode || remainingKeyCount > 0;
        if (matchedByCode) {
          existingCodeCounts.set(normCode, remainingCodeCount - 1);
        }
        if (remainingKeyCount > 0) {
          existingKeyCounts.set(baseMatchKey, remainingKeyCount - 1);
        }

        cd17Parsed.push({
          sheetRowNumber: r + 1,
          sourceTab: params.tabTitle,
          studentCode,
          fullName,
          gender,
          genderInferred,
          dob,
          grade,
          section,
          isDuplicate,
        });
      }

      if (cd17Parsed.length > 0) {
        return { rows: cd17Parsed, skippedRows };
      }
    }
  }

  let activeHeader: DetectedSheetHeader | null = null;
  let activeHeaderHasDemographics = false;
  const parsed: ParsedSheetStudentRow[] = [];
  const seenInSheet = new Set<string>();

  for (let r = 0; r < params.rows.length; r += 1) {
    const row = params.rows[r] ?? [];
    const nonEmptyCells = row.filter((c) => c.trim() !== '');
    if (nonEmptyCells.length === 0) continue;

    // Detect table header row first (merge across adjacent 2-row headers e.g. Rows 15–16)
    const allowSubHeader = Boolean(activeHeader && r === activeHeader.rowIndex + 1);
    const maybeHeader = detectHeaderInRow(row, allowSubHeader);
    if (maybeHeader) {
      if (activeHeader && r <= activeHeader.rowIndex + 2) {
        activeHeader = mergeSheetHeaders(activeHeader, maybeHeader, r);
      } else {
        const nextHasDemographics =
          maybeHeader.genderCol !== -1 ||
          maybeHeader.classCol !== -1 ||
          maybeHeader.gradeCol !== -1 ||
          maybeHeader.dobCol !== -1;
        if (activeHeader && !activeHeaderHasDemographics && nextHasDemographics) {
          parsed.length = 0;
          seenInSheet.clear();
        }
        activeHeader = { ...maybeHeader, rowIndex: r };
      }
      if (
        activeHeader.classCol === -1 &&
        activeHeader.gradeCol === -1
      ) {
        const inferredCol = inferClassColFromRows(params.rows, r + 1, activeHeader);
        if (inferredCol !== -1) {
          activeHeader = { ...activeHeader, classCol: inferredCol };
        }
      }
      activeHeaderHasDemographics =
        activeHeader.genderCol !== -1 ||
        activeHeader.classCol !== -1 ||
        activeHeader.gradeCol !== -1 ||
        activeHeader.dobCol !== -1;
      continue;
    }

    let candidateFullName = '';
    if (activeHeader) {
      if (activeHeader.fullNameCol !== -1) {
        candidateFullName = (row[activeHeader.fullNameCol] ?? '').trim();
      } else if (activeHeader.lastNameCol !== -1 && activeHeader.firstNameCol !== -1) {
        const ln = (row[activeHeader.lastNameCol] ?? '').trim();
        const fn = (row[activeHeader.firstNameCol] ?? '').trim();
        candidateFullName = `${ln} ${fn}`.trim();
      }
      candidateFullName = candidateFullName
        .replace(/\s+/g, ' ')
        .slice(0, VALIDATION_LIMITS.fullNameMax);
    }

    const rowSummary = normalizeSheetMatchText(nonEmptyCells.slice(0, 3).join(' '));
    const hasStudentNameInRow =
      Boolean(activeHeader) && !isSkippableNonStudentRow(candidateFullName, rowSummary);

    // Detect class block banner row (never skip if this row already holds a valid student name)
    const bannerClass = !hasStudentNameInRow
      ? detectClassBannerInRow(row, currentGrade, currentSection)
      : null;
    if (bannerClass && nonEmptyCells.length <= 6) {
      currentGrade = bannerClass.grade;
      currentSection = bannerClass.section;
      continue;
    }

    if (!activeHeader || !hasStudentNameInRow) continue;
    const fullName = candidateFullName;

    const studentCode =
      activeHeader.codeCol !== -1
        ? (row[activeHeader.codeCol] ?? '').trim().slice(0, VALIDATION_LIMITS.studentCodeMax)
        : '';
    const { gender, inferred: genderInferred } =
      activeHeader.genderCol !== -1
        ? parseGenderCell(row[activeHeader.genderCol] ?? '')
        : { gender: 'ប្រុស' as Gender, inferred: true };
    const dob =
      activeHeader.dobCol !== -1
        ? (row[activeHeader.dobCol] ?? '').trim().slice(0, VALIDATION_LIMITS.dobMax)
        : '';

    const rawClassCell =
      activeHeader.classCol !== -1 ? (row[activeHeader.classCol] ?? '').trim() : '';
    const rawGradeCell =
      activeHeader.gradeCol !== -1 ? (row[activeHeader.gradeCol] ?? '').trim() : '';
    const rawSectionCell =
      activeHeader.sectionCol !== -1 ? (row[activeHeader.sectionCol] ?? '').trim() : '';

    const primaryClassCell =
      rawClassCell && (isLikelyClassValueCell(rawClassCell, false) || !rawGradeCell)
        ? rawClassCell
        : rawGradeCell || rawClassCell;

    const resolvedClass =
      primaryClassCell || rawSectionCell
        ? parseGradeSectionFromText(
            primaryClassCell,
            !isLikelyClassValueCell(primaryClassCell, false) ? rawSectionCell : '',
            currentGrade,
            currentSection
          )
        : null;

    if (resolvedClass) {
      if (
        (resolvedClass.grade === '11 វិទ្យាសាស្ត្រ' || resolvedClass.grade === '12 វិទ្យាសាស្ត្រ') &&
        /សង្គម/.test(rawGradeCell)
      ) {
        resolvedClass.grade = (resolvedClass.grade.startsWith('11')
          ? '11 វិទ្យាសាស្ត្រសង្គម'
          : '12 វិទ្យាសាស្ត្រសង្គម') as GradeLevel;
      }
      currentGrade = resolvedClass.grade;
      currentSection = resolvedClass.section;
    }

    const grade = resolvedClass?.grade ?? currentGrade;
    const section = normalizeSection(resolvedClass?.section ?? currentSection) || 'A';

    const dedupKey = `${normalizeSheetMatchText(fullName)}__${grade}__${normalizeSection(section)}`;
    if (seenInSheet.has(dedupKey)) continue;
    seenInSheet.add(dedupKey);

    const normCode = studentCode ? normalizeSheetMatchText(studentCode) : '';
    const remainingCodeCount = !isTrivialPlaceholderCode(normCode)
      ? existingCodeCounts.get(normCode) ?? 0
      : 0;
    const isDuplicate =
      existingKeys.has(dedupKey) || remainingCodeCount > 0;
    if (remainingCodeCount > 0) {
      existingCodeCounts.set(normCode, remainingCodeCount - 1);
    }

    parsed.push({
      sheetRowNumber: r + 1,
      sourceTab: params.tabTitle,
      studentCode,
      fullName,
      gender,
      genderInferred,
      dob,
      grade,
      section,
      isDuplicate,
    });
  }

  // Fallback for sheets without recognized header text (e.g. class column starting at E17 with names to its left)
  if (parsed.length <= 2) {
    let classStartRow = -1;
    let inferredClassCol = -1;
    let bestHits = 0;
    const maxCols = params.rows.reduce((m, r) => Math.max(m, r.length), 0);
    const colOrder = [4, ...Array.from({ length: maxCols }, (_, i) => i).filter((i) => i !== 4)];
    for (const colIdx of colOrder) {
      const hitRows: number[] = [];
      for (let r = 0; r < params.rows.length; r += 1) {
        const val = (params.rows[r]?.[colIdx] ?? '').trim();
        if (val && isLikelyClassValueCell(val, colIdx === 4)) {
          hitRows.push(r);
        }
      }
      if ((hitRows.length >= 2 || (colIdx === 4 && hitRows.length >= 1)) && hitRows.length > bestHits) {
        bestHits = hitRows.length;
        inferredClassCol = colIdx;
        // If there is a gap > 4 rows between top summary hits and the main table cluster (e.g. Row 17+), start at main cluster
        let clusterStart = hitRows[0];
        for (let k = 1; k < hitRows.length; k += 1) {
          if (hitRows[k] - hitRows[k - 1] > 4 && hitRows.length - k >= 3) {
            clusterStart = hitRows[k];
          }
        }
        classStartRow = clusterStart;
      }
    }

    if (inferredClassCol !== -1 && classStartRow !== -1) {
      const sampleEnd = Math.min(params.rows.length, classStartRow + 35);
      let inferredNameCol = -1;
      let bestNameScore = 0;
      let inferredGenderCol = -1;
      let inferredCodeCol = -1;

      for (let c = 0; c < maxCols; c += 1) {
        if (c === inferredClassCol) continue;
        let nameScore = 0;
        let genderHits = 0;
        let codeHits = 0;
        let nonEmpty = 0;
        for (let r = classStartRow; r < sampleEnd; r += 1) {
          const v = (params.rows[r]?.[c] ?? '').trim();
          if (!v) continue;
          nonEmpty += 1;
          const norm = normalizeSheetMatchText(v);
          if (['ប្រុស', 'ស្រី', 'ប', 'ស', 'm', 'f', 'male', 'female'].includes(norm)) {
            genderHits += 1;
          } else if (
            !/^\d{1,3}$/.test(norm) &&
            !isLikelyClassValueCell(v) &&
            !isSkippableNonStudentRow(v, norm) &&
            !/\d{2,}/.test(v) &&
            v.length >= 3
          ) {
            nameScore += /[\u1780-\u17FF]/.test(v) ? 2 : 1;
          } else if (c > 0 && /^[A-Za-z0-9\-_]{3,24}$/.test(v) && !/^\d{1,2}$/.test(v)) {
            codeHits += 1;
          }
        }
        if (nonEmpty > 0) {
          if (genderHits / nonEmpty >= 0.5 && inferredGenderCol === -1) {
            inferredGenderCol = c;
          } else if (codeHits / nonEmpty >= 0.5 && inferredCodeCol === -1) {
            inferredCodeCol = c;
          } else if (nameScore > bestNameScore) {
            bestNameScore = nameScore;
            inferredNameCol = c;
          }
        }
      }

      if (inferredNameCol !== -1) {
        const fallbackParsed: ParsedSheetStudentRow[] = [];
        const fallbackSeen = new Set<string>();
        let fbGrade = tabClassHint?.grade ?? params.defaultGrade;
        let fbSection =
          tabClassHint?.section ??
          getDefaultSectionForGrade(params.defaultGrade, params.defaultSection);

        for (let r = classStartRow; r < params.rows.length; r += 1) {
          const row = params.rows[r] ?? [];
          const fullName = (row[inferredNameCol] ?? '')
            .trim()
            .replace(/\s+/g, ' ')
            .slice(0, VALIDATION_LIMITS.fullNameMax);
          const rowSummary = normalizeSheetMatchText(
            row.filter((c) => c.trim() !== '').slice(0, 3).join(' ')
          );
          if (isSkippableNonStudentRow(fullName, rowSummary)) continue;

          const rawClass = (row[inferredClassCol] ?? '').trim();
          const resolved = rawClass
            ? parseGradeSectionFromText(rawClass, '', fbGrade, fbSection)
            : null;
          if (resolved) {
            fbGrade = resolved.grade;
            fbSection = resolved.section;
          }
          const grade = resolved?.grade ?? fbGrade;
          const section = normalizeSection(resolved?.section ?? fbSection) || 'A';
          const { gender, inferred: genderInferred } =
            inferredGenderCol !== -1
              ? parseGenderCell(row[inferredGenderCol] ?? '')
              : { gender: 'ប្រុស' as Gender, inferred: true };
          const studentCode =
            inferredCodeCol !== -1
              ? (row[inferredCodeCol] ?? '').trim().slice(0, VALIDATION_LIMITS.studentCodeMax)
              : '';

          const dedupKey = `${normalizeSheetMatchText(fullName)}__${grade}__${normalizeSection(section)}`;
          if (fallbackSeen.has(dedupKey)) continue;
          fallbackSeen.add(dedupKey);

          const normCode = studentCode ? normalizeSheetMatchText(studentCode) : '';
          const remainingCodeCount = !isTrivialPlaceholderCode(normCode)
            ? existingCodeCounts.get(normCode) ?? 0
            : 0;
          const isDuplicate =
            existingKeys.has(dedupKey) || remainingCodeCount > 0;
          if (remainingCodeCount > 0) {
            existingCodeCounts.set(normCode, remainingCodeCount - 1);
          }

          fallbackParsed.push({
            sheetRowNumber: r + 1,
            sourceTab: params.tabTitle,
            studentCode,
            fullName,
            gender,
            genderInferred,
            dob: '',
            grade,
            section,
            isDuplicate,
          });
        }
        if (fallbackParsed.length > parsed.length) {
          return { rows: fallbackParsed, skippedRows };
        }
      }
    }
  }

  return { rows: parsed, skippedRows };
}

export interface ClassCountMismatch {
  label: string;
  sheetCount: number;
  appCount: number;
}

export function summarizeClassCountMismatches(
  sheetRows: readonly { grade: string; section: string }[],
  appStudents: readonly { grade: string; section: string }[]
): ClassCountMismatch[] {
  const sheetCounts = new Map<string, number>();
  const appCounts = new Map<string, number>();

  for (const r of sheetRows) {
    const label = formatClassLabel(r.grade, r.section);
    sheetCounts.set(label, (sheetCounts.get(label) ?? 0) + 1);
  }
  for (const s of appStudents) {
    const label = formatClassLabel(s.grade, s.section);
    appCounts.set(label, (appCounts.get(label) ?? 0) + 1);
  }

  const allLabels = new Set([...sheetCounts.keys(), ...appCounts.keys()]);
  const mismatches: ClassCountMismatch[] = [];
  for (const label of allLabels) {
    const sheetCount = sheetCounts.get(label) ?? 0;
    const appCount = appCounts.get(label) ?? 0;
    if (sheetCount !== appCount) {
      mismatches.push({ label, sheetCount, appCount });
    }
  }

  mismatches.sort(
    (a, b) => Math.abs(b.appCount - b.sheetCount) - Math.abs(a.appCount - a.sheetCount)
  );
  return mismatches;
}

const SUBJECT_HEADER_ALIASES: { subjectId: SubjectId; aliases: string[] }[] = [
  { subjectId: 'dictation', aliases: ['សរសេរតាមអាន', 'តាមអាន', 'សរសេរ', 'dictation'] },
  { subjectId: 'essay', aliases: ['តែងសេចក្តី', 'តែងសេចក្ដី', 'តែង', 'essay'] },
  { subjectId: 'reading_speed', aliases: ['ល្បឿនអំណាន', 'អំណាន', 'readingspeed'] },
  {
    subjectId: 'khmer',
    aliases: ['ភាសាខ្មែរ', 'អក្សរសាស្ត្រខ្មែរ', 'អក្សរសាស្រ្តខ្មែរ', 'ខ្មែរ', 'khmer'],
  },
  { subjectId: 'math', aliases: ['គណិតវិទ្យា', 'គណិត', 'math', 'mathematics'] },
  { subjectId: 'physics', aliases: ['រូបវិទ្យា', 'រូបវិ', 'រូប', 'physics'] },
  { subjectId: 'chemistry', aliases: ['គីមីវិទ្យា', 'គីមី', 'chemistry'] },
  { subjectId: 'biology', aliases: ['ជីវវិទ្យា', 'ជីវសាស្ត្រ', 'ជីវ', 'biology'] },
  { subjectId: 'history', aliases: ['ប្រវត្តិវិទ្យា', 'ប្រវត្តិសាស្ត្រ', 'ប្រវត្តិ', 'history'] },
  {
    subjectId: 'ict',
    aliases: ['ព័ត៌មានវិទ្យា', 'ពត៌មានវិទ្យា', 'កុំព្យូទ័រ', 'អាយស៊ីធី', 'ict', 'computer'],
  },
  {
    subjectId: 'morality',
    aliases: [
      'សីល-ពលរដ្ឋ',
      'សីលពលរដ្ឋ',
      'សីលធម៌ពលរដ្ឋ',
      'សីលធម៌-ពលរដ្ឋ',
      'សីលធម៌វិជ្ជា',
      'ពលរដ្ឋវិទ្យា',
      'សីលធម៌',
      'ពលរដ្ឋ',
      'សីល',
      'morality',
      'civics',
    ],
  },
  {
    subjectId: 'earth_science',
    aliases: ['ផែនដីវិទ្យា', 'ផែនដីនិងបរិស្ថាន', 'ផែនដី', 'earthscience'],
  },
  { subjectId: 'geography', aliases: ['ភូមិវិទ្យា', 'ភូមិ', 'geography'] },
  {
    subjectId: 'home_economics',
    aliases: ['គេហវិទ្យា', 'គេហកិច្ចវិទ្យា', 'គេហកិច្ច', 'គេហ', 'homeeconomics'],
  },
  {
    subjectId: 'physical_education',
    aliases: ['អប់រំកាយ និងកីឡា', 'អប់រំកាយ-កីឡា', 'អប់រំកាយ', 'កីឡា', 'កាយ', 'pe', 'physicaleducation'],
  },
  {
    subjectId: 'chinese_skills',
    aliases: ['ភាសាចិន/បំណិន', 'ចិន/បំណិន', 'ភាសាចិនបំណិន', 'ភាសាចិន', 'ចិនបំណិន', 'បំណិនជីវិត', 'បំណិន', 'ចិន', 'chinese'],
  },
  { subjectId: 'economics', aliases: ['សេដ្ឋកិច្ច', 'economics'] },
  { subjectId: 'art', aliases: ['សិល្បៈ', 'សិល្បៈ-តន្ត្រី', 'គំនូរ', 'art'] },
  { subjectId: 'agriculture', aliases: ['កសិកម្ម', 'agriculture'] },
  {
    subjectId: 'foreign_language',
    aliases: ['ភាសាបរទេស', 'ភាសាអង់គ្លេស', 'អង់គ្លេស', 'english', 'foreignlanguage'],
  },
];

function matchSubjectIdFromHeader(cellText: string): SubjectId | null {
  const compact = normalizeHeaderCompact(cellText);
  if (!compact || compact.length > 48) return null;
  for (const entry of SUBJECT_HEADER_ALIASES) {
    if (entry.aliases.some((a) => compact === normalizeHeaderCompact(a))) {
      return entry.subjectId;
    }
  }
  for (const entry of SUBJECT_HEADER_ALIASES) {
    if (
      entry.aliases.some((a) => {
        const na = normalizeHeaderCompact(a);
        return na.length >= 3 && compact.includes(na);
      })
    ) {
      return entry.subjectId;
    }
  }
  return null;
}

export interface MonthTabPatchPlan {
  tabTitle: string;
  termId: string;
  matchedStudentsCount: number;
  matchedSubjects: SubjectId[];
  patches: MonthCellPatch[];
  unmatchedStudentsCount: number;
}

export function planMonthTabScorePatches(params: {
  tabTitle: string;
  rows: string[][];
  students: Student[];
  scoresByDocId: Map<string, ScoreRecord>;
  termId: string;
  filterGrade?: string;
  filterSection?: string;
  targetClasses?: { grade: string; section: string }[];
  includeNullClears?: boolean;
  skipUnchangedCells?: boolean;
}): MonthTabPatchPlan {
  const targetClassSet =
    params.targetClasses && params.targetClasses.length > 0
      ? new Set(
          params.targetClasses.map(
            (c) => `${normalizeLegacyGrade(c.grade, c.section)}__${normalizeSection(c.section) || 'A'}`
          )
        )
      : null;

  const targetStudents = params.students.filter((st) => {
    if (params.filterGrade && st.grade !== params.filterGrade) return false;
    if (params.filterSection && st.section !== params.filterSection) return false;
    if (targetClassSet) {
      const key = `${normalizeLegacyGrade(st.grade, st.section)}__${normalizeSection(st.section) || 'A'}`;
      if (!targetClassSet.has(key)) return false;
    }
    return true;
  });

  const studentsByCode = new Map<string, Student[]>();
  const studentsByName = new Map<string, Student[]>();
  for (const st of targetStudents) {
    if (st.studentCode.trim()) {
      const ck = normalizeSheetMatchText(st.studentCode);
      const list = studentsByCode.get(ck) ?? [];
      list.push(st);
      studentsByCode.set(ck, list);
    }
    const nk = normalizeSheetMatchText(st.fullName);
    const nList = studentsByName.get(nk) ?? [];
    nList.push(st);
    studentsByName.set(nk, nList);
  }

  let activeHeader: DetectedSheetHeader | null = null;
  let subjectColMap = new Map<SubjectId, number>();
  let currentGrade: GradeLevel | null = null;
  let currentSection: string | null = null;
  let seenStudentsUnderHeader = false;

  const matchedStudentIds = new Set<string>();
  const matchedSubjectIds = new Set<SubjectId>();
  const patches: MonthCellPatch[] = [];

  for (let r = 0; r < params.rows.length; r += 1) {
    const row = params.rows[r] ?? [];
    const nonEmptyCells = row.filter((c) => c.trim() !== '');
    if (nonEmptyCells.length === 0) continue;

    let looksLikeStudentDataRow = false;
    let allowSub = false;
    if (activeHeader) {
      looksLikeStudentDataRow =
        (activeHeader.genderCol !== -1 &&
          ['ប្រុស', 'ស្រី', 'ប', 'ស', 'm', 'f', 'male', 'female'].includes(
            normalizeSheetMatchText(row[activeHeader.genderCol] ?? '')
          )) ||
        (activeHeader.classCol !== -1 &&
          isLikelyClassValueCell((row[activeHeader.classCol] ?? '').trim(), true)) ||
        (activeHeader.codeCol !== -1 &&
          /^[A-Za-z]{1,6}[-_]?\d{2,}/.test((row[activeHeader.codeCol] ?? '').trim()));
      allowSub =
        !seenStudentsUnderHeader &&
        !looksLikeStudentDataRow &&
        r <= activeHeader.rowIndex + 4;
    }
    const maybeHeader: DetectedSheetHeader | null = !looksLikeStudentDataRow
      ? detectHeaderInRow(row, allowSub)
      : null;
    if (maybeHeader) {
      if (activeHeader && r <= activeHeader.rowIndex + 4 && !seenStudentsUnderHeader) {
        activeHeader = mergeSheetHeaders(activeHeader, maybeHeader, r);
      } else {
        activeHeader = { ...maybeHeader, rowIndex: r };
        subjectColMap = new Map<SubjectId, number>();
        seenStudentsUnderHeader = false;
      }
      if (activeHeader.classCol === -1 && activeHeader.gradeCol === -1) {
        const inferredCol = inferClassColFromRows(params.rows, r + 1, activeHeader);
        if (inferredCol !== -1) {
          activeHeader = { ...activeHeader, classCol: inferredCol };
        }
      }
      row.forEach((cellText, colIdx) => {
        const subjId = matchSubjectIdFromHeader(cellText);
        if (subjId && !subjectColMap.has(subjId)) {
          subjectColMap.set(subjId, colIdx);
        }
      });
      continue;
    }

    // Absorb subject names from multi-row merged headers above student rows
    if (
      activeHeader &&
      !seenStudentsUnderHeader &&
      !looksLikeStudentDataRow &&
      r <= activeHeader.rowIndex + 4
    ) {
      let foundSubHeaderSubjects = 0;
      row.forEach((cellText, colIdx) => {
        const subjId = matchSubjectIdFromHeader(cellText);
        if (subjId) {
          foundSubHeaderSubjects += 1;
          if (!subjectColMap.has(subjId)) {
            subjectColMap.set(subjId, colIdx);
          }
        }
      });
      if (foundSubHeaderSubjects >= 2) {
        continue;
      }
    }

    // Fallback for C17:D + E17:E sheets whose name header row was formatted without recognized text
    if (!activeHeader && r <= 20) {
      const rowSubjects: { subjId: SubjectId; colIdx: number }[] = [];
      row.forEach((cellText, colIdx) => {
        const subjId = matchSubjectIdFromHeader(cellText);
        if (subjId) rowSubjects.push({ subjId, colIdx });
      });
      if (rowSubjects.length >= 2) {
        activeHeader = {
          rowIndex: r,
          fullNameCol: 2,
          firstNameCol: -1,
          lastNameCol: -1,
          codeCol: -1,
          genderCol: -1,
          dobCol: -1,
          gradeCol: -1,
          sectionCol: -1,
          classCol: 4,
        };
        subjectColMap = new Map<SubjectId, number>();
        for (const item of rowSubjects) {
          if (!subjectColMap.has(item.subjId)) {
            subjectColMap.set(item.subjId, item.colIdx);
          }
        }
        seenStudentsUnderHeader = false;
        continue;
      }
    }

    let rawName = '';
    let altCombinedName = '';
    if (activeHeader) {
      if (activeHeader.fullNameCol !== -1) {
        rawName = (row[activeHeader.fullNameCol] ?? '').trim();
        if (activeHeader.fullNameCol === 2) {
          const colD = (row[3] ?? '').trim();
          const normD = normalizeSheetMatchText(colD);
          if (
            colD &&
            !['ប្រុស', 'ស្រី', 'ប', 'ស', 'm', 'f', 'male', 'female'].includes(normD) &&
            !isLikelyClassValueCell(colD)
          ) {
            altCombinedName = `${rawName} ${colD}`.replace(/\s+/g, ' ').trim();
          }
        }
      } else if (activeHeader.lastNameCol !== -1 && activeHeader.firstNameCol !== -1) {
        const ln = (row[activeHeader.lastNameCol] ?? '').trim();
        const fn = (row[activeHeader.firstNameCol] ?? '').trim();
        rawName = `${ln} ${fn}`.trim();
        if (ln && !fn) altCombinedName = ln;
      }
    }
    const primaryNameForCheck = rawName || altCombinedName;
    const rowSummary = normalizeSheetMatchText(nonEmptyCells.slice(0, 3).join(' '));
    const hasStudentNameInRow =
      Boolean(activeHeader) && !isSkippableNonStudentRow(primaryNameForCheck, rowSummary);

    const banner: { grade: GradeLevel; section: string } | null = !hasStudentNameInRow
      ? detectClassBannerInRow(row, currentGrade ?? '7', currentSection ?? 'A')
      : null;
    if (banner && nonEmptyCells.length <= 6) {
      currentGrade = banner.grade;
      currentSection = banner.section;
      continue;
    }

    if (!activeHeader || subjectColMap.size === 0 || !hasStudentNameInRow) continue;
    seenStudentsUnderHeader = true;

    const rawCode =
      activeHeader.codeCol !== -1 ? (row[activeHeader.codeCol] ?? '').trim() : '';

    let candidateList: Student[] = [];
    if (rawCode) {
      candidateList = studentsByCode.get(normalizeSheetMatchText(rawCode)) ?? [];
    }
    if (candidateList.length === 0 && altCombinedName) {
      candidateList = studentsByName.get(normalizeSheetMatchText(altCombinedName)) ?? [];
    }
    if (candidateList.length === 0 && rawName) {
      candidateList = studentsByName.get(normalizeSheetMatchText(rawName)) ?? [];
    }
    if (candidateList.length === 0) continue;

    const rawRowClassCell =
      activeHeader.classCol !== -1 ? (row[activeHeader.classCol] ?? '').trim() : '';
    const rawRowGradeCell =
      activeHeader.gradeCol !== -1 ? (row[activeHeader.gradeCol] ?? '').trim() : '';
    const rawRowSectionCell =
      activeHeader.sectionCol !== -1 ? (row[activeHeader.sectionCol] ?? '').trim() : '';

    const primaryRowClassCell =
      rawRowClassCell && (isLikelyClassValueCell(rawRowClassCell, false) || !rawRowGradeCell)
        ? rawRowClassCell
        : rawRowGradeCell || rawRowClassCell;

    const rowClassHint =
      primaryRowClassCell || rawRowSectionCell
        ? parseGradeSectionFromText(
            primaryRowClassCell,
            !isLikelyClassValueCell(primaryRowClassCell, false) ? rawRowSectionCell : '',
            currentGrade ?? '7',
            currentSection ?? 'A'
          )
        : null;
    if (rowClassHint && /សង្គម/.test(rawRowGradeCell)) {
      if (rowClassHint.grade === '11 វិទ្យាសាស្ត្រ') {
        rowClassHint.grade = '11 វិទ្យាសាស្ត្រសង្គម';
      } else if (rowClassHint.grade === '12 វិទ្យាសាស្ត្រ') {
        rowClassHint.grade = '12 វិទ្យាសាស្ត្រសង្គម';
      }
    }
    const rowHasExplicitSection =
      isLikelyClassValueCell(rawRowClassCell, false) || Boolean(rawRowSectionCell);

    let matchedStudent: Student | undefined = candidateList[0];
    if (candidateList.length > 1) {
      const targetGrade = rowClassHint?.grade ?? currentGrade;
      const targetSection = rowHasExplicitSection
        ? rowClassHint?.section ?? currentSection
        : currentSection;
      if (targetGrade && targetSection) {
        matchedStudent =
          candidateList.find(
            (st) => st.grade === targetGrade && st.section === targetSection
          ) ??
          candidateList.find((st) => st.grade === targetGrade) ??
          candidateList[0];
      }
    } else if (candidateList.length === 1 && rowClassHint) {
      const only = candidateList[0];
      const baseOnlyGrade = only.grade.split(/\s+/)[0];
      const baseHintGrade = rowClassHint.grade.split(/\s+/)[0];
      if (baseOnlyGrade !== baseHintGrade) {
        continue;
      }
      if (rowHasExplicitSection && only.section !== rowClassHint.section) {
        continue;
      }
    }
    if (!matchedStudent) continue;

    matchedStudentIds.add(matchedStudent.id);

    for (const [subjectId, colIdx] of subjectColMap.entries()) {
      const rec = params.scoresByDocId.get(
        buildScoreDocId(params.termId, subjectId, matchedStudent.id)
      );
      if (!rec) continue;
      const isCleared = rec.score === null || rec.score === undefined;
      if (isCleared && !params.includeNullClears) continue;

      const existingCellRaw = convertKhmerDigitsToAscii(String(row[colIdx] ?? '')).trim();
      if (isCleared) {
        if (!existingCellRaw) continue;
      } else if (params.skipUnchangedCells) {
        const existingNum = Number(existingCellRaw);
        if (existingCellRaw !== '' && Number.isFinite(existingNum) && existingNum === rec.score) {
          matchedSubjectIds.add(subjectId);
          continue;
        }
      }

      matchedSubjectIds.add(subjectId);
      const colLetter = columnIndexToA1Letter(colIdx);
      const rowNumber = r + 1;
      const subjDef = SUBJECTS.find((s) => s.id === subjectId);
      patches.push({
        tabTitle: params.tabTitle,
        range: `${quoteSheetName(params.tabTitle)}!${colLetter}${rowNumber}`,
        rowNumber,
        colNumber: colIdx + 1,
        studentName: matchedStudent.fullName,
        subjectName: subjDef?.name ?? subjectId,
        value: isCleared ? '' : (rec.score as number),
      });
    }
  }

  return {
    tabTitle: params.tabTitle,
    termId: params.termId,
    matchedStudentsCount: matchedStudentIds.size,
    matchedSubjects: Array.from(matchedSubjectIds),
    patches,
    unmatchedStudentsCount: Math.max(0, targetStudents.length - matchedStudentIds.size),
  };
}

export function buildSmartMonthPatches(params: {
  tabTitle: string;
  termId: string;
  students: Student[];
  scoresByDocId: Map<string, ScoreRecord>;
  targetClasses?: { grade: string; section: string }[];
  includeNullClears?: boolean;
}): SmartMonthCellPatch[] {
  const targetClassSet =
    params.targetClasses && params.targetClasses.length > 0
      ? new Set(
          params.targetClasses.map(
            (c) => `${normalizeLegacyGrade(c.grade, c.section)}__${normalizeSection(c.section) || 'A'}`
          )
        )
      : null;

  const targetStudents = params.students.filter((st) => {
    if (!targetClassSet) return true;
    const key = `${normalizeLegacyGrade(st.grade, st.section)}__${normalizeSection(st.section) || 'A'}`;
    return targetClassSet.has(key);
  });

  const termKeywords = TERM_MONTH_KEYWORDS[params.termId] ?? [];
  const aliasesMap = new Map<SubjectId, string[]>(
    SUBJECT_HEADER_ALIASES.map((e) => [e.subjectId, e.aliases])
  );
  const patches: SmartMonthCellPatch[] = [];

  for (const st of targetStudents) {
    for (const subj of SUBJECTS) {
      const rec = params.scoresByDocId.get(buildScoreDocId(params.termId, subj.id, st.id));
      if (!rec) continue;
      const isCleared = rec.score === null || rec.score === undefined;
      if (isCleared && !params.includeNullClears) continue;
      patches.push({
        tabTitle: params.tabTitle,
        termId: params.termId,
        termKeywords,
        studentCode: st.studentCode,
        studentName: st.fullName,
        grade: st.grade,
        section: st.section,
        subjectId: subj.id,
        subjectName: subj.name,
        subjectAliases: aliasesMap.get(subj.id) ?? [subj.name],
        value: isCleared ? '' : (rec.score as number),
      });
    }
  }

  return patches;
}

export async function applyMonthTabScorePatches(
  spreadsheetId: string,
  accessToken: string,
  patches: MonthCellPatch[]
): Promise<{ updatedCells: number; updatedTabs: string[] }> {
  if (patches.length === 0) {
    return { updatedCells: 0, updatedTabs: [] };
  }

  const chunkSize = 400;
  for (let i = 0; i < patches.length; i += chunkSize) {
    const chunk = patches.slice(i, i + chunkSize);
    await sheetsFetch(
      `${SHEETS_API_BASE}/${encodeURIComponent(spreadsheetId)}/values:batchUpdate`,
      accessToken,
      {
        method: 'POST',
        body: JSON.stringify({
          valueInputOption: 'USER_ENTERED',
          data: chunk.map((p) => ({
            range: p.range,
            values: [[p.value]],
          })),
        }),
      }
    );
  }

  return {
    updatedCells: patches.length,
    updatedTabs: Array.from(new Set(patches.map((p) => p.tabTitle))),
  };
}
