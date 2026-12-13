import type { Timestamp } from 'firebase/firestore';

export type Gender = 'ប្រុស' | 'ស្រី';

export type GradeLevel =
  | '7'
  | '8'
  | '9'
  | '10'
  | '11 វិទ្យាសាស្ត្រសង្គម'
  | '11 វិទ្យាសាស្ត្រ'
  | '12 វិទ្យាសាស្ត្រសង្គម'
  | '12 វិទ្យាសាស្ត្រ';

export type SubjectId =
  | 'dictation'
  | 'essay'
  | 'reading_speed'
  | 'khmer'
  | 'math'
  | 'physics'
  | 'chemistry'
  | 'biology'
  | 'history'
  | 'ict'
  | 'morality'
  | 'earth_science'
  | 'geography'
  | 'home_economics'
  | 'physical_education'
  | 'chinese_skills'
  | 'economics'
  | 'art'
  | 'agriculture'
  | 'foreign_language';

export interface SubjectDefinition {
  id: SubjectId;
  name: string;
  shortName: string;
  defaultMaxScore: number;
}

export interface TermOption {
  id: string;
  label: string;
}

export interface Student {
  id: string;
  schoolId: 'hsvr';
  studentCode: string;
  fullName: string;
  gender: Gender;
  dob: string;
  grade: GradeLevel;
  section: string;
  createdByUid: string;
  createdByName: string;
  createdAt: Timestamp | null;
  updatedAt: Timestamp | null;
}

export interface StudentInput {
  studentCode: string;
  fullName: string;
  gender: Gender;
  dob: string;
  grade: GradeLevel;
  section: string;
}

export interface ScoreRecord {
  id: string;
  schoolId: 'hsvr';
  studentId: string;
  subjectId: SubjectId;
  term: string;
  score: number | null;
  maxScore: number;
  note: string;
  createdByUid: string;
  updatedByUid: string;
  updatedByName: string;
  createdAt: Timestamp | null;
  updatedAt: Timestamp | null;
}

export interface TeacherAssignment {
  id: string;
  schoolId: 'hsvr';
  grade: GradeLevel;
  section: string;
  subjectId: SubjectId;
  teacherName: string;
  createdByUid: string;
  updatedByUid: string;
  createdAt: Timestamp | null;
  updatedAt: Timestamp | null;
}

export type SheetSyncMode = 'grade_tabs' | 'month_tabs';

export interface SchoolConfig {
  schoolId: 'hsvr';
  schoolName?: string;
  schoolSubtitle?: string;
  schoolLocation?: string;
  primaryAdminUid?: string;
  adminEmails?: string[];
  academicYear: string;
  activeTerm: string;
  spreadsheetId: string;
  spreadsheetTitle: string;
  spreadsheetUrl: string;
  sheetSyncMode?: SheetSyncMode;
  termSheetTabMap?: Record<string, string>;
  liveSyncEnabled?: boolean;
  liveWebhookUrl?: string;
  disabledSubjectsByGrade?: Partial<Record<GradeLevel, SubjectId[]>>;
  scoreEntryLocked?: boolean;
  scoreEntryAutoLockEnabled?: boolean;
  scoreEntryDeadlineAt?: string;
  scoreEntryDeadlineTimestamp?: Timestamp | null;
  telegramAutoEnabled?: boolean;
  telegramScheduleTime?: string;
  telegramReportTerm?: string;
  telegramLastSentDate?: string;
  telegramLastSentAt?: string;
  telegramLastStatus?: string;
  autoSyncTeacherLink?: boolean;
  teacherPortalNotice?: string;
  portalRevision?: number;
  portalUpdatedAt?: string;
  lastSyncedAt: string;
  lastSyncedBy: string;
  updatedByUid: string;
  updatedAt: Timestamp | null;
}

export type AppView =
  | 'scores'
  | 'monthly_sheet'
  | 'report'
  | 'students'
  | 'teachers'
  | 'sheets'
  | 'links';

export type CompletionState = 'completed' | 'partial' | 'empty';

export interface ClassGroup {
  key: string;
  grade: GradeLevel;
  section: string;
  label: string;
  students: Student[];
}

export interface CellCompletion {
  classKey: string;
  grade: GradeLevel;
  section: string;
  subjectId: SubjectId;
  totalStudents: number;
  scoredCount: number;
  percent: number;
  state: CompletionState;
  lastUpdatedBy: string;
  lastUpdatedAt: Date | null;
}

export interface ParsedExcelRow {
  rowIndex: number;
  studentCode: string;
  fullName: string;
  gender: Gender;
  dob: string;
  grade: GradeLevel;
  section: string;
  errors: string[];
}
