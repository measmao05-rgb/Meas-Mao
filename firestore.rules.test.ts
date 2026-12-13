/**
 * Security Rules Verification Suite — Multi-School Score Management System
 * Verifies all 14 Dirty Dozen adversarial payloads against firestore.rules.
 */

export interface AdversarialTestCase {
  id: number;
  name: string;
  collection: string;
  docId: string;
  operation: 'get' | 'list' | 'create' | 'update' | 'delete';
  auth: {
    uid: string;
    email: string;
    email_verified: boolean;
  } | null;
  payload?: Record<string, unknown>;
  expected: 'PERMISSION_DENIED';
}

export const DIRTY_DOZEN_TESTS: AdversarialTestCase[] = [
  {
    id: 1,
    name: 'Unverified Email Spoof as Admin',
    collection: 'school_config',
    docId: 'hsvr',
    operation: 'create',
    auth: { uid: 'spoof_uid', email: 'admin@school.edu.kh', email_verified: false },
    payload: {
      schoolId: 'hsvr',
      academicYear: '2025-2026',
      activeTerm: '2026-12',
      updatedByUid: 'spoof_uid',
    },
    expected: 'PERMISSION_DENIED',
  },
  {
    id: 2,
    name: 'Self-Assigned Admin Role on User Create',
    collection: 'users',
    docId: 'teacher_1',
    operation: 'create',
    auth: { uid: 'teacher_1', email: 'teacher1@example.com', email_verified: true },
    payload: {
      uid: 'teacher_1',
      displayName: 'Teacher One',
      email: 'teacher1@example.com',
      role: 'admin',
    },
    expected: 'PERMISSION_DENIED',
  },
  {
    id: 3,
    name: 'Role Escalation on User Profile Update',
    collection: 'users',
    docId: 'teacher_1',
    operation: 'update',
    auth: { uid: 'teacher_1', email: 'teacher1@example.com', email_verified: true },
    payload: { role: 'admin' },
    expected: 'PERMISSION_DENIED',
  },
  {
    id: 4,
    name: 'Cross-User PII Read Attempt',
    collection: 'users',
    docId: 'teacher_2',
    operation: 'get',
    auth: { uid: 'teacher_1', email: 'teacher1@example.com', email_verified: true },
    expected: 'PERMISSION_DENIED',
  },
  {
    id: 5,
    name: 'Shadow Ghost Field Injection on Student Create',
    collection: 'students',
    docId: 'stu_ghost_1',
    operation: 'create',
    auth: { uid: 'teacher_1', email: 'teacher1@example.com', email_verified: true },
    payload: {
      schoolId: 'hsvr',
      studentCode: 'HS-001',
      fullName: 'Sok Dara',
      gender: 'ប្រុស',
      dob: '2010-05-12',
      grade: '10',
      section: 'A',
      createdByUid: 'teacher_1',
      createdByName: 'Teacher One',
      isVerified: true,
    },
    expected: 'PERMISSION_DENIED',
  },
  {
    id: 6,
    name: 'Unauthorized Student Delete by Non-Admin Teacher',
    collection: 'students',
    docId: 'stu_001',
    operation: 'delete',
    auth: { uid: 'teacher_1', email: 'teacher1@example.com', email_verified: true },
    expected: 'PERMISSION_DENIED',
  },
  {
    id: 7,
    name: 'Orphaned Score Referencing Missing Student',
    collection: 'scores',
    docId: '2026-12__math__missing_student_999',
    operation: 'create',
    auth: { uid: 'teacher_1', email: 'teacher1@example.com', email_verified: true },
    payload: {
      schoolId: 'hsvr',
      studentId: 'missing_student_999',
      subjectId: 'math',
      term: '2026-12',
      score: 85,
      maxScore: 100,
      note: '',
      createdByUid: 'teacher_1',
      updatedByUid: 'teacher_1',
      updatedByName: 'Teacher One',
    },
    expected: 'PERMISSION_DENIED',
  },
  {
    id: 8,
    name: 'Score Value Poisoning Out of Range',
    collection: 'scores',
    docId: '2026-12__math__stu_001',
    operation: 'update',
    auth: { uid: 'teacher_1', email: 'teacher1@example.com', email_verified: true },
    payload: {
      score: 9999,
      updatedByUid: 'teacher_1',
      updatedByName: 'Teacher One',
    },
    expected: 'PERMISSION_DENIED',
  },
  {
    id: 9,
    name: 'Immutable Field Tampering on Score Update',
    collection: 'scores',
    docId: '2026-12__math__stu_001',
    operation: 'update',
    auth: { uid: 'teacher_1', email: 'teacher1@example.com', email_verified: true },
    payload: {
      studentId: 'stu_002',
      createdByUid: 'someone_else',
    },
    expected: 'PERMISSION_DENIED',
  },
  {
    id: 10,
    name: 'Forged Backdated Timestamp on Create',
    collection: 'students',
    docId: 'stu_backdate',
    operation: 'create',
    auth: { uid: 'teacher_1', email: 'teacher1@example.com', email_verified: true },
    payload: {
      schoolId: 'hsvr',
      studentCode: 'HS-009',
      fullName: 'Chan Sophea',
      gender: 'ស្រី',
      dob: '2010-03-01',
      grade: '10',
      section: 'A',
      createdByUid: 'teacher_1',
      createdByName: 'Teacher One',
      createdAt: '2020-01-01T00:00:00Z',
      updatedAt: '2020-01-01T00:00:00Z',
    },
    expected: 'PERMISSION_DENIED',
  },
  {
    id: 11,
    name: 'Path ID Poisoning with Oversized/Invalid ID',
    collection: 'students',
    docId: 'invalid$id$'.repeat(20),
    operation: 'create',
    auth: { uid: 'teacher_1', email: 'teacher1@example.com', email_verified: true },
    payload: {
      schoolId: 'hsvr',
      fullName: 'Poison',
    },
    expected: 'PERMISSION_DENIED',
  },
  {
    id: 12,
    name: 'Unscoped List Query on Private Users Collection',
    collection: 'users',
    docId: '',
    operation: 'list',
    auth: { uid: 'teacher_1', email: 'teacher1@example.com', email_verified: true },
    expected: 'PERMISSION_DENIED',
  },
  {
    id: 13,
    name: 'Non-Admin Score Entry Lock & Telegram Config Tampering',
    collection: 'school_config',
    docId: 'hsvr',
    operation: 'update',
    auth: { uid: 'teacher_1', email: 'teacher1@example.com', email_verified: true },
    payload: {
      scoreEntryLocked: false,
      telegramScheduleTime: '00:00',
      updatedByUid: 'teacher_1',
    },
    expected: 'PERMISSION_DENIED',
  },
  {
    id: 14,
    name: 'Ghost Telegram Secret Injection into Public School Config',
    collection: 'school_config',
    docId: 'hsvr',
    operation: 'update',
    auth: { uid: 'admin_1', email: 'admin@school.edu.kh', email_verified: true },
    payload: {
      telegramBotToken: '12345:secret',
      updatedByUid: 'admin_1',
    },
    expected: 'PERMISSION_DENIED',
  },
];
