import type { GradeLevel, SubjectDefinition, SubjectId, TermOption } from '../types/school';

export const SCHOOL_ID = 'hsvr' as const;
export const DEFAULT_SCHOOL_NAME = 'ប្រព័ន្ធស្រង់ពិន្ទុសាលារៀន';
export const DEFAULT_SCHOOL_SUBTITLE = 'ប្រព័ន្ធស្រង់ពិន្ទុតាមមុខវិជ្ជា និងរបាយការណ៍រដ្ឋបាល';
export const DEFAULT_SCHOOL_LOCATION = 'ព្រះរាជាណាចក្រកម្ពុជា · ក្រសួងអប់រំ យុវជន និងកីឡា';
export const SCHOOL_NAME = DEFAULT_SCHOOL_NAME;
export const SCHOOL_SUBTITLE = DEFAULT_SCHOOL_SUBTITLE;
export const BOOTSTRAP_ADMIN_EMAIL = '';

// Synchronized verbatim with firebase-blueprint.json constraints
export const VALIDATION_LIMITS = {
  studentCodeMax: 32,
  fullNameMax: 120,
  dobMax: 20,
  gradeMax: 40,
  sectionMax: 10,
  sectionPattern: /^[^/\s]{1,10}$/,
  termPattern: /^[a-zA-Z0-9_-]{3,20}$/,
  idPattern: /^[a-zA-Z0-9_-]{1,128}$/,
  noteMax: 200,
  displayNameMax: 100,
  schoolNameMax: 140,
  schoolSubtitleMax: 200,
  schoolLocationMax: 200,
  maxAllowedScore: 200,
} as const;

export const GRADES: GradeLevel[] = [
  '7',
  '8',
  '9',
  '10',
  '11 វិទ្យាសាស្ត្រសង្គម',
  '11 វិទ្យាសាស្ត្រ',
  '12 វិទ្យាសាស្ត្រសង្គម',
  '12 វិទ្យាសាស្ត្រ',
];

export const DEFAULT_SECTIONS = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J'];

export const GRADE_11_12_SOCIAL_SECTIONS = ['A', 'B', 'C', 'D', 'E', 'F'] as const;
export const GRADE_11_12_SCIENCE_SECTIONS = ['G', 'H'] as const;

export const STRICT_GRADE_SECTIONS: Partial<Record<GradeLevel, readonly string[]>> = {
  '11 វិទ្យាសាស្ត្រសង្គម': GRADE_11_12_SOCIAL_SECTIONS,
  '11 វិទ្យាសាស្ត្រ': GRADE_11_12_SCIENCE_SECTIONS,
  '12 វិទ្យាសាស្ត្រសង្គម': GRADE_11_12_SOCIAL_SECTIONS,
  '12 វិទ្យាសាស្ត្រ': GRADE_11_12_SCIENCE_SECTIONS,
};

export function getStrictSectionsForGrade(grade: GradeLevel): readonly string[] | null {
  return STRICT_GRADE_SECTIONS[grade] ?? null;
}

export function getSectionOptionsForGrade(
  grade: GradeLevel,
  existingSections?: Iterable<string>
): string[] {
  const strict = STRICT_GRADE_SECTIONS[grade];
  if (strict) {
    return [...strict];
  }
  const merged = new Set<string>(DEFAULT_SECTIONS);
  if (existingSections) {
    for (const s of existingSections) merged.add(s);
  }
  return Array.from(merged).sort((a, b) => a.localeCompare(b, 'en'));
}

export function isSectionAllowedForGrade(grade: GradeLevel, section: string): boolean {
  const clean = normalizeSection(section);
  if (!clean || !VALIDATION_LIMITS.sectionPattern.test(clean)) return false;
  const strict = STRICT_GRADE_SECTIONS[grade];
  if (strict) {
    return strict.includes(clean);
  }
  return true;
}

export function getDefaultSectionForGrade(grade: GradeLevel, currentSection?: string): string {
  const strict = STRICT_GRADE_SECTIONS[grade];
  const clean = currentSection ? normalizeSection(currentSection) : '';
  if (strict) {
    return clean && strict.includes(clean) ? clean : strict[0];
  }
  return clean || 'A';
}

export function formatGradeOptionLabel(grade: GradeLevel): string {
  const strict = STRICT_GRADE_SECTIONS[grade];
  if (strict) {
    return `ថ្នាក់ទី ${grade} (${strict.join(', ')})`;
  }
  return `ថ្នាក់ទី ${grade}`;
}

export const SUBJECTS: SubjectDefinition[] = [
  { id: 'dictation', name: 'សរសេរតាមអាន', shortName: 'សរសេរតាមអាន', defaultMaxScore: 40 },
  { id: 'essay', name: 'តែងសេចក្តី', shortName: 'តែងសេចក្តី', defaultMaxScore: 60 },
  { id: 'reading_speed', name: 'ល្បឿនអំណាន', shortName: 'ល្បឿនអំណាន', defaultMaxScore: 100 },
  { id: 'khmer', name: 'ភាសាខ្មែរ', shortName: 'ភាសាខ្មែរ', defaultMaxScore: 100 },
  { id: 'math', name: 'គណិតវិទ្យា', shortName: 'គណិតវិទ្យា', defaultMaxScore: 100 },
  { id: 'physics', name: 'រូបវិទ្យា', shortName: 'រូបវិទ្យា', defaultMaxScore: 50 },
  { id: 'chemistry', name: 'គីមីវិទ្យា', shortName: 'គីមីវិទ្យា', defaultMaxScore: 50 },
  { id: 'biology', name: 'ជីវវិទ្យា', shortName: 'ជីវវិទ្យា', defaultMaxScore: 50 },
  { id: 'history', name: 'ប្រវត្តិវិទ្យា', shortName: 'ប្រវត្តិវិទ្យា', defaultMaxScore: 50 },
  { id: 'ict', name: 'ព័ត៌មានវិទ្យា', shortName: 'ព័ត៌មានវិទ្យា', defaultMaxScore: 50 },
  { id: 'morality', name: 'សីល-ពលរដ្ឋ', shortName: 'សីល-ពលរដ្ឋ', defaultMaxScore: 50 },
  { id: 'earth_science', name: 'ផែនដីវិទ្យា', shortName: 'ផែនដីវិទ្យា', defaultMaxScore: 50 },
  { id: 'geography', name: 'ភូមិវិទ្យា', shortName: 'ភូមិវិទ្យា', defaultMaxScore: 50 },
  { id: 'home_economics', name: 'គេហវិទ្យា', shortName: 'គេហវិទ្យា', defaultMaxScore: 50 },
  { id: 'physical_education', name: 'អប់រំកាយ', shortName: 'អប់រំកាយ', defaultMaxScore: 50 },
  { id: 'chinese_skills', name: 'ភាសាចិន/បំណិន', shortName: 'ចិន/បំណិន', defaultMaxScore: 50 },
  { id: 'economics', name: 'សេដ្ឋកិច្ច', shortName: 'សេដ្ឋកិច្ច', defaultMaxScore: 50 },
  { id: 'art', name: 'សិល្បៈ', shortName: 'សិល្បៈ', defaultMaxScore: 50 },
  { id: 'agriculture', name: 'កសិកម្ម', shortName: 'កសិកម្ម', defaultMaxScore: 50 },
  { id: 'foreign_language', name: 'ភាសាបរទេស', shortName: 'ភាសាបរទេស', defaultMaxScore: 50 },
];

export const SUBJECT_MAP: Record<SubjectId, SubjectDefinition> = SUBJECTS.reduce(
  (acc, subject) => {
    acc[subject.id] = subject;
    return acc;
  },
  {} as Record<SubjectId, SubjectDefinition>
);

const GRADE_7_8_MAX: Record<SubjectId, number> = {
  dictation: 40,
  essay: 60,
  reading_speed: 100,
  khmer: 100,
  math: 100,
  physics: 50,
  chemistry: 50,
  biology: 50,
  history: 50,
  ict: 50,
  morality: 50,
  earth_science: 50,
  geography: 50,
  home_economics: 50,
  physical_education: 50,
  chinese_skills: 50,
  economics: 50,
  art: 50,
  agriculture: 50,
  foreign_language: 50,
};

const GRADE_9_MAX: Record<SubjectId, number> = {
  dictation: 40,
  essay: 60,
  reading_speed: 100,
  khmer: 100,
  math: 100,
  physics: 35,
  chemistry: 25,
  biology: 35,
  history: 33,
  ict: 50,
  morality: 35,
  earth_science: 25,
  geography: 32,
  home_economics: 50,
  physical_education: 50,
  chinese_skills: 50,
  economics: 50,
  art: 50,
  agriculture: 50,
  foreign_language: 50,
};

const GRADE_10_MAX: Record<SubjectId, number> = {
  dictation: 40,
  essay: 60,
  reading_speed: 100,
  khmer: 150,
  math: 150,
  physics: 50,
  chemistry: 37,
  biology: 38,
  history: 37,
  ict: 50,
  morality: 38,
  earth_science: 25,
  geography: 38,
  home_economics: 37,
  physical_education: 50,
  chinese_skills: 50,
  economics: 50,
  art: 50,
  agriculture: 50,
  foreign_language: 100,
};

const GRADE_11_12_SCIENCE_MAX: Record<SubjectId, number> = {
  dictation: 40,
  essay: 60,
  reading_speed: 100,
  khmer: 75,
  math: 125,
  physics: 75,
  chemistry: 75,
  biology: 75,
  history: 50,
  ict: 50,
  morality: 50,
  earth_science: 50,
  geography: 50,
  home_economics: 50,
  physical_education: 50,
  chinese_skills: 50,
  economics: 50,
  art: 50,
  agriculture: 50,
  foreign_language: 50,
};

const GRADE_11_12_SOCIAL_VOCATIONAL_MAX: Record<SubjectId, number> = {
  dictation: 40,
  essay: 60,
  reading_speed: 100,
  khmer: 125,
  math: 75,
  physics: 50,
  chemistry: 50,
  biology: 50,
  history: 75,
  ict: 50,
  morality: 75,
  earth_science: 50,
  geography: 75,
  home_economics: 50,
  physical_education: 50,
  chinese_skills: 50,
  economics: 50,
  art: 50,
  agriculture: 50,
  foreign_language: 50,
};

export const MAX_SCORE_MATRIX: Record<GradeLevel, Record<SubjectId, number>> = {
  '7': GRADE_7_8_MAX,
  '8': GRADE_7_8_MAX,
  '9': GRADE_9_MAX,
  '10': GRADE_10_MAX,
  '11 វិទ្យាសាស្ត្រសង្គម': GRADE_11_12_SOCIAL_VOCATIONAL_MAX,
  '11 វិទ្យាសាស្ត្រ': GRADE_11_12_SCIENCE_MAX,
  '12 វិទ្យាសាស្ត្រសង្គម': GRADE_11_12_SOCIAL_VOCATIONAL_MAX,
  '12 វិទ្យាសាស្ត្រ': GRADE_11_12_SCIENCE_MAX,
};

export function normalizeLegacyGrade(raw: string, section?: string): GradeLevel {
  const trimmed = raw.trim();
  const cleanSection = section ? normalizeSection(section) : '';

  if (
    trimmed === '11' ||
    trimmed === '11 វិទ្យាសាស្ត្រ' ||
    trimmed === '11 វិទ្យាសាស្ត្រសង្គម' ||
    trimmed === '11 វិជ្ជាជីវៈ' ||
    trimmed.startsWith('11 ')
  ) {
    if ((GRADE_11_12_SOCIAL_SECTIONS as readonly string[]).includes(cleanSection)) {
      return '11 វិទ្យាសាស្ត្រសង្គម';
    }
    if ((GRADE_11_12_SCIENCE_SECTIONS as readonly string[]).includes(cleanSection)) {
      return '11 វិទ្យាសាស្ត្រ';
    }
    return GRADES.includes(trimmed as GradeLevel)
      ? (trimmed as GradeLevel)
      : '11 វិទ្យាសាស្ត្រសង្គម';
  }

  if (
    trimmed === '12' ||
    trimmed === '12 វិទ្យាសាស្ត្រ' ||
    trimmed === '12 វិទ្យាសាស្ត្រសង្គម' ||
    trimmed === '12 វិជ្ជាជីវៈ' ||
    trimmed.startsWith('12 ')
  ) {
    if ((GRADE_11_12_SOCIAL_SECTIONS as readonly string[]).includes(cleanSection)) {
      return '12 វិទ្យាសាស្ត្រសង្គម';
    }
    if ((GRADE_11_12_SCIENCE_SECTIONS as readonly string[]).includes(cleanSection)) {
      return '12 វិទ្យាសាស្ត្រ';
    }
    return GRADES.includes(trimmed as GradeLevel)
      ? (trimmed as GradeLevel)
      : '12 វិទ្យាសាស្ត្រសង្គម';
  }

  if (GRADES.includes(trimmed as GradeLevel)) return trimmed as GradeLevel;
  if (
    trimmed === '10' ||
    trimmed === '10 វិទ្យាសាស្ត្រ' ||
    trimmed === '10 វិទ្យាសាស្ត្រសង្គម' ||
    trimmed === '10 វិជ្ជាជីវៈ' ||
    trimmed.startsWith('10 ')
  ) {
    return '10';
  }
  return '7';
}

export function getSubjectMaxScore(grade: string, subjectId: SubjectId): number {
  const normalized = normalizeLegacyGrade(grade);
  return MAX_SCORE_MATRIX[normalized]?.[subjectId] ?? SUBJECT_MAP[subjectId]?.defaultMaxScore ?? 100;
}

export function compareGrades(a: string, b: string): number {
  const idxA = GRADES.indexOf(normalizeLegacyGrade(a));
  const idxB = GRADES.indexOf(normalizeLegacyGrade(b));
  return idxA - idxB;
}

export function formatClassLabel(grade: string, section: string): string {
  const parts = grade.trim().split(' ');
  if (parts.length > 1) {
    const num = parts[0];
    const stream = parts.slice(1).join(' ');
    return `${num}${section} (${stream})`;
  }
  return `${grade}${section}`;
}

export const TERMS: TermOption[] = [
  { id: '2026-11', label: 'ប្រចាំខែវិច្ឆិកា ២០២៦' },
  { id: '2026-12', label: 'ប្រចាំខែធ្នូ ២០២៦' },
  { id: '2027-01', label: 'ប្រចាំខែមករា ២០២៧' },
  { id: '2027-02', label: 'ប្រចាំខែកុម្ភៈ ២០២៧' },
  { id: '2027-03', label: 'ប្រចាំខែមីនា ២០២៧' },
  { id: '2027-S1', label: 'ប្រឡងឆមាសទី១' },
  { id: '2027-04', label: 'ប្រចាំខែមេសា ២០២៧' },
  { id: '2027-05', label: 'ប្រចាំខែឧសភា ២០២៧' },
  { id: '2027-06', label: 'ប្រចាំខែមិថុនា ២០២៧' },
  { id: '2027-07', label: 'ប្រចាំខែកក្កដា ២០២៧' },
  { id: '2027-S2', label: 'ប្រឡងឆមាសទី២' },
];

export const DEFAULT_TERM_ID = '2026-12';

export function isValidSubjectId(value: string | null): value is SubjectId {
  return Boolean(value && value in SUBJECT_MAP);
}

export function isValidGradeLevel(value: string | null): value is GradeLevel {
  return Boolean(value && GRADES.includes(value as GradeLevel));
}

export const GRADE_SLUG_MAP: Record<GradeLevel, string> = {
  '7': 'g7',
  '8': 'g8',
  '9': 'g9',
  '10': 'g10',
  '11 វិទ្យាសាស្ត្រសង្គម': 'g11_soc',
  '11 វិទ្យាសាស្ត្រ': 'g11_sci',
  '12 វិទ្យាសាស្ត្រសង្គម': 'g12_soc',
  '12 វិទ្យាសាស្ត្រ': 'g12_sci',
};

function encodeSectionSlug(section: string): string {
  const clean = normalizeSection(section) || 'A';
  if (/^[A-Za-z0-9_-]+$/.test(clean)) return clean;
  return Array.from(clean)
    .map((ch) => `u${ch.codePointAt(0)?.toString(16) ?? '0'}`)
    .join('_');
}

export function buildAssignmentDocId(
  grade: string,
  section: string,
  subjectId: SubjectId
): string {
  const normalizedGrade = normalizeLegacyGrade(grade, section);
  const gSlug = GRADE_SLUG_MAP[normalizedGrade];
  const sSlug = encodeSectionSlug(section);
  return `ta__${gSlug}__${sSlug}__${subjectId}`;
}

export function buildScoreDocId(term: string, subjectId: SubjectId, studentId: string): string {
  return `${term}__${subjectId}__${studentId}`;
}

export function normalizeSection(raw: string): string {
  return raw.trim().toUpperCase().replace(/[/\s]+/g, '').slice(0, VALIDATION_LIMITS.sectionMax);
}

export function getDisabledSubjectsForGrade(
  grade: string,
  disabledByGrade?: Partial<Record<string, SubjectId[]>> | null
): Set<SubjectId> {
  if (!disabledByGrade) return new Set();
  const normalized = normalizeLegacyGrade(grade);
  const list = disabledByGrade[normalized] ?? disabledByGrade[grade] ?? [];
  const result = new Set<SubjectId>();
  for (const id of list) {
    if (id in SUBJECT_MAP) {
      result.add(id);
    }
  }
  return result;
}

export function getActiveSubjectsForGrade(
  grade: string,
  disabledByGrade?: Partial<Record<string, SubjectId[]>> | null
): SubjectDefinition[] {
  const disabled = getDisabledSubjectsForGrade(grade, disabledByGrade);
  if (disabled.size === 0) return SUBJECTS;
  return SUBJECTS.filter((s) => !disabled.has(s.id));
}
