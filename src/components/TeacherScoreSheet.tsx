import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  Check,
  CheckCircle2,
  Copy,
  Download,
  Eraser,
  ExternalLink,
  FileSpreadsheet,
  Keyboard,
  Loader2,
  Lock,
  Megaphone,
  QrCode,
  RefreshCw,
  Search,
  Table2,
  Trash2,
  UploadCloud,
  UserCheck,
  UserPlus,
  AlertCircle,
  X,
} from 'lucide-react';
import { TeacherQrModal } from './TeacherQrCode';
import {
  buildAssignmentDocId,
  buildScoreDocId,
  DEFAULT_SCHOOL_NAME,
  formatClassLabel,
  getDisabledSubjectsForGrade,
  getSectionOptionsForGrade,
  getSubjectMaxScore,
  GRADES,
  SUBJECT_MAP,
  SUBJECTS,
  TERMS,
  VALIDATION_LIMITS,
} from '../constants/school';
import type {
  ResolvedTeacherOption,
  TeacherAccessScope,
} from '../constants/teacherSchedule';
import type { LiveSyncState } from '../hooks/useSchoolData';
import { exportSubjectScoresExcel } from '../lib/excel';
import { auth } from '../lib/firebase';
import {
  applyMonthTabScorePatches,
  autoMapTermsToSheetTabs,
  buildClassScoreTsv,
  buildLiveTabsForTargets,
  buildSmartMonthPatches,
  fetchSheetTabValues,
  fetchSpreadsheetMeta,
  getGradeTabTitle,
  isLikelyBogusImportedStudent,
  isValidAppsScriptWebhookUrl,
  planMonthTabScorePatches,
  PREFERRED_STUDENT_SOURCE_TAB,
  SheetsAuthExpiredError,
  summarizeClassCountMismatches,
  syncGradeToGoogleSheet,
  syncMonthPatchesViaWebhook,
  syncTabsViaWebhook,
} from '../lib/googleSheets';
import {
  buildTeacherShareUrl,
  copyTextToClipboard,
} from '../lib/links';
import { formatPhnomPenhDateTime } from '../lib/telegramReport';
import type {
  ClassGroup,
  GradeLevel,
  SchoolConfig,
  ScoreRecord,
  Student,
  StudentInput,
  SubjectId,
  TeacherAssignment,
} from '../types/school';
import { MaxScoreTableModal } from './MaxScoreTableModal';
import { StudentModal } from './StudentModal';

interface TeacherScoreSheetProps {
  students: Student[];
  classGroups?: ClassGroup[];
  scoresByDocId: Map<string, ScoreRecord>;
  teacherAssignmentsByDocId: Map<string, TeacherAssignment>;
  teacherRoster?: ResolvedTeacherOption[];
  uniqueTeacherNames: string[];
  availableSectionsByGrade: Map<string, Set<string>>;
  selectedSubject: SubjectId;
  selectedGrade: GradeLevel;
  selectedSection: string;
  selectedTerm: string;
  onChangeSubject: (subject: SubjectId) => void;
  onChangeGrade: (grade: GradeLevel) => void;
  onChangeSection: (section: string) => void;
  onChangeTerm: (term: string) => void;
  onSelectSubjectGradeSection?: (params: {
    subject: SubjectId;
    grade: GradeLevel;
    section: string;
  }) => void;
  selectedGuestTeacher?: string;
  onChangeGuestTeacher?: (teacherName: string) => void;
  guestTeacherScope?: TeacherAccessScope | null;
  onSaveScore: (params: {
    studentId: string;
    subjectId: SubjectId;
    term: string;
    score: number | null;
    maxScore: number;
    note?: string;
    teacherLabel?: string;
  }) => Promise<void>;
  onClearScoresBatch: (params: {
    studentIds: string[];
    subjectId: SubjectId;
    term: string;
    maxScore: number;
    teacherLabel?: string;
  }) => Promise<number>;
  onSaveTeacherAssignment: (params: {
    grade: GradeLevel;
    section: string;
    subjectId: SubjectId;
    teacherName: string;
  }) => Promise<void>;
  onAddStudent: (input: StudentInput) => Promise<string>;
  onOpenStudentsTab?: () => void;
  onOpenSheetsTab?: () => void;
  onPullStudentsFromLinkedSheet?: (opts?: {
    reconcileExactWithSheet?: boolean;
    replaceAllExisting?: boolean;
  }) => Promise<{
    status: string;
    importedCount: number;
    extraInDbCount?: number;
    removedExtraCount?: number;
    title: string;
    sheetTitles: string[];
    sourceTabs?: string[];
    rows?: { grade: string; section: string }[];
  }>;
  onDeleteAllStudents?: (options?: {
    grade?: string;
    section?: string;
    alsoDeleteScores?: boolean;
    onProgress?: (done: number, total: number) => void;
  }) => Promise<{ deletedStudents: number; deletedScores: number }>;
  needsSheetOAuthBanner?: boolean;
  onOpenScoreControlSettings?: () => void;
  schoolConfig: SchoolConfig | null;
  schoolName?: string;
  disabledSubjectsByGrade?: Partial<Record<GradeLevel, SubjectId[]>> | null;
  isScoreEntryClosed?: boolean;
  scoreEntryDeadlineAt?: string;
  isAdmin?: boolean;
  googleAccessToken: string | null;
  liveSyncState?: LiveSyncState;
  signingIn: boolean;
  onConnectGoogleSheets: () => Promise<string | null>;
  onClearGoogleToken: () => void;
  onTriggerLiveSyncAll?: (termId?: string, customWebhookUrl?: string) => Promise<boolean>;
  onRecordSheetSync: () => Promise<void>;
  isGuestTeacherMode?: boolean;
  teacherPortalNotice?: string;
  portalActiveTerm?: string;
  autoSyncTeacherLink?: boolean;
  appUpdateAvailable?: boolean;
  onRefreshApp?: () => void;
  loading: boolean;
}

type SaveStatus = 'idle' | 'saving' | 'saved' | 'error';

export function TeacherScoreSheet({
  students,
  classGroups,
  scoresByDocId,
  teacherAssignmentsByDocId,
  uniqueTeacherNames,
  availableSectionsByGrade,
  selectedSubject,
  selectedGrade,
  selectedSection,
  selectedTerm,
  onChangeSubject,
  onChangeGrade,
  onChangeSection,
  onChangeTerm,
  onSelectSubjectGradeSection,
  selectedGuestTeacher = '',
  onChangeGuestTeacher,
  onSaveScore,
  onClearScoresBatch,
  onSaveTeacherAssignment,
  onAddStudent,
  onOpenStudentsTab,
  onOpenSheetsTab,
  onPullStudentsFromLinkedSheet,
  onDeleteAllStudents,
  needsSheetOAuthBanner = false,
  onOpenScoreControlSettings,
  schoolConfig,
  schoolName,
  disabledSubjectsByGrade,
  isScoreEntryClosed = false,
  scoreEntryDeadlineAt,
  isAdmin = false,
  googleAccessToken,
  liveSyncState,
  signingIn,
  onConnectGoogleSheets,
  onClearGoogleToken,
  onRecordSheetSync,
  isGuestTeacherMode = false,
  teacherPortalNotice = '',
  portalActiveTerm,
  autoSyncTeacherLink = true,
  appUpdateAvailable = false,
  onRefreshApp,
  loading,
}: TeacherScoreSheetProps) {
  const activeSchoolName = schoolName?.trim() || schoolConfig?.schoolName?.trim() || DEFAULT_SCHOOL_NAME;
  const maxScore = useMemo(
    () => getSubjectMaxScore(selectedGrade, selectedSubject),
    [selectedGrade, selectedSubject]
  );
  const disabledSubjectsForGrade = useMemo(
    () =>
      getDisabledSubjectsForGrade(
        selectedGrade,
        disabledSubjectsByGrade ?? schoolConfig?.disabledSubjectsByGrade
      ),
    [disabledSubjectsByGrade, schoolConfig?.disabledSubjectsByGrade, selectedGrade]
  );
  const isSelectedSubjectDisabled = disabledSubjectsForGrade.has(selectedSubject);
  const assignedTeacherName = useMemo(() => {
    const docId = buildAssignmentDocId(selectedGrade, selectedSection, selectedSubject);
    return teacherAssignmentsByDocId.get(docId)?.teacherName ?? '';
  }, [selectedGrade, selectedSection, selectedSubject, teacherAssignmentsByDocId]);

  const [teacherDraft, setTeacherDraft] = useState<string>('');
  const [savingTeacher, setSavingTeacher] = useState(false);
  const [teacherError, setTeacherError] = useState<string | null>(null);
  const guestNameInputRef = useRef<HTMLInputElement | null>(null);
  const lastAutoSavedTeacherKeyRef = useRef<string>('');
  const [searchQuery, setSearchQuery] = useState('');
  const [draftScores, setDraftScores] = useState<Record<string, string>>({});
  const [rowStatus, setRowStatus] = useState<Record<string, SaveStatus>>({});
  const [rowError, setRowError] = useState<Record<string, string>>({});
  const [addModalOpen, setAddModalOpen] = useState(false);
  const [maxScoreTableOpen, setMaxScoreTableOpen] = useState(false);
  const [copiedLink, setCopiedLink] = useState(false);
  const [qrModalOpen, setQrModalOpen] = useState(false);
  const [shareBaseUrlTick, setShareBaseUrlTick] = useState(0);
  const [sheetModalOpen, setSheetModalOpen] = useState(false);

  useEffect(() => {
    const onBaseChanged = () => setShareBaseUrlTick((t) => t + 1);
    window.addEventListener('hsvr-share-base-url-changed', onBaseChanged);
    return () => window.removeEventListener('hsvr-share-base-url-changed', onBaseChanged);
  }, []);
  const [syncingSheet, setSyncingSheet] = useState(false);
  const [pullingStudents, setPullingStudents] = useState(false);
  const [pullNotice, setPullNotice] = useState<{
    type: 'success' | 'error' | 'info';
    message: string;
    extraCount?: number;
  } | null>(null);
  const hasOnlyBogusStudents = useMemo(
    () => students.length > 0 && students.every(isLikelyBogusImportedStudent),
    [students]
  );

  const [replaceRosterModalOpen, setReplaceRosterModalOpen] = useState(false);
  const [clearRosterModalOpen, setClearRosterModalOpen] = useState(false);
  const [clearingRoster, setClearingRoster] = useState(false);

  const handlePullStudentsFromSheet = useCallback(
    async (mode: 'merge' | 'reconcile' | 'replace' = 'merge') => {
      if (!onPullStudentsFromLinkedSheet) return;
      setPullNotice(null);
      setPullingStudents(true);
      try {
        const res = await onPullStudentsFromLinkedSheet({
          reconcileExactWithSheet: mode === 'reconcile',
          replaceAllExisting: mode === 'replace',
        });
        const tabDesc =
          res.sourceTabs && res.sourceTabs.length > 0
            ? `Tab «${res.sourceTabs.join(', ')}»`
            : `Tab «${PREFERRED_STUDENT_SOURCE_TAB}»`;
        const extraCount = isAdmin ? (res.extraInDbCount ?? 0) : 0;
        const removedCount = res.removedExtraCount ?? 0;

        let classBreakdown = '';
        if (Array.isArray(res.rows) && res.rows.length > 0) {
          const counts = new Map<string, number>();
          for (const r of res.rows) {
            const label = formatClassLabel(r.grade, r.section);
            counts.set(label, (counts.get(label) ?? 0) + 1);
          }
          const parts = Array.from(counts.entries())
            .slice(0, 8)
            .map(([label, cnt]) => `${label} (${cnt})`);
          if (parts.length > 0) {
            classBreakdown = ` · ថ្នាក់ E17:E៖ ${parts.join(', ')}${counts.size > 8 ? ` (+${counts.size - 8})` : ''}`;
          }
        }

        const sheetRowCount = res.rows?.length ?? 0;
        let mismatchSummary = '';
        if (
          mode === 'merge' &&
          res.status === 'already_synced' &&
          Array.isArray(res.rows) &&
          res.rows.length > 0 &&
          students.length > 0
        ) {
          const mismatches = summarizeClassCountMismatches(res.rows, students);
          if (mismatches.length > 0) {
            mismatchSummary = ` · ថ្នាក់ខុសគ្នា៖ ${mismatches
              .slice(0, 6)
              .map((m) => `${m.label} (Sheet ${m.sheetCount} / App ${m.appCount})`)
              .join(', ')}${mismatches.length > 6 ? ` (+${mismatches.length - 6})` : ''}`;
          }
        }
        const removedSuffix =
          removedCount > 0
            ? mode === 'replace'
              ? ` (បានសម្អាតបញ្ជីចាស់ ${removedCount} នាក់ចេញជាមុន)`
              : ` និងបានលុបទិន្នន័យក្រៅពី C17:D · E17:E ចំនួន ${removedCount} ជួរចេញរួចរាល់`
            : '';
        const extraSuffix =
          extraCount > 0
            ? ` (ក្នុង Sheet មាន ${sheetRowCount} នាក់ · ក្នុង App មានទិន្នន័យចាស់/លើសចំនួន ${extraCount} នាក់ទៀត — សូមចុច «សម្អាតទាំងអស់ & ទាញថ្មី» ដើម្បីឱ្យស្មើនឹង Sheet)`
            : '';

        if (res.status === 'imported') {
          setPullNotice({
            type: 'success',
            message: `បានទាញបញ្ជីឈ្មោះសិស្សចំនួន ${res.importedCount} នាក់ពី ${tabDesc} (សរុបក្នុង Sheet ${sheetRowCount} នាក់ · ឈ្មោះ C17:D · ថ្នាក់ E17:E) ចូលប្រព័ន្ធដោយជោគជ័យ${removedSuffix}${classBreakdown}។${extraSuffix}`,
            extraCount,
          });
        } else if (res.status === 'already_synced') {
          setPullNotice({
            type: extraCount > 0 || mismatchSummary ? 'info' : 'success',
            message:
              removedCount > 0
                ? `បានសម្អាតទិន្នន័យខុសគ្នាចំនួន ${removedCount} នាក់ចេញ និងរក្សាទុកឈ្មោះសិស្ស ${sheetRowCount} នាក់ពី ${tabDesc} (C17:D · E17:E) ដោយជោគជ័យ${classBreakdown}។`
                : `បានពិនិត្យ ${tabDesc} (ក្នុង Sheet មាន ${sheetRowCount} នាក់ · ក្នុង App មាន ${students.length} នាក់ · C17:D · E17:E) រួចរាល់${mismatchSummary}${classBreakdown}។${extraSuffix}`,
            extraCount,
          });
        } else if (res.status === 'needs_oauth') {
          setPullNotice({
            type: 'info',
            message:
              'សូមអនុញ្ញាតសិទ្ធិ Google Sheets ក្នុងផ្ទាំង Popup ដើម្បីទាញបញ្ជីឈ្មោះសិស្ស (C17:D) និងថ្នាក់ (E17:E)។',
          });
        } else if (res.status === 'empty') {
          setPullNotice({
            type: 'error',
            message: `រកមិនឃើញឈ្មោះសិស្សនៅជួរ C17:D ក្នុង ${tabDesc} នៃ Google Sheet ទេ។ សូមពិនិត្យតារាងក្នុងផ្ទាំង Google Sheets។`,
          });
        }
      } catch (err) {
        setPullNotice({
          type: 'error',
          message:
            err instanceof Error ? err.message : 'មិនអាចទាញឈ្មោះសិស្សពី Google Sheet បានទេ។',
        });
      } finally {
        setPullingStudents(false);
        setReplaceRosterModalOpen(false);
      }
    },
    [isAdmin, onPullStudentsFromLinkedSheet, students]
  );

  const handleConfirmClearAllStudents = useCallback(async () => {
    if (!onDeleteAllStudents || !isAdmin) return;
    setClearingRoster(true);
    setPullNotice(null);
    try {
      const res = await onDeleteAllStudents({ alsoDeleteScores: true });
      setClearRosterModalOpen(false);
      setPullNotice({
        type: 'success',
        message: `បានសម្អាតបញ្ជីឈ្មោះសិស្សចាស់ទាំងអស់ (${res.deletedStudents} នាក់) ចេញពីប្រព័ន្ធរួចរាល់ — ឥឡូវអាចចុច «ទាញឈ្មោះសិស្សពី Google Sheet» ដើម្បីចាប់យក C17:D និងថ្នាក់ E17:E។`,
      });
    } catch (err) {
      setPullNotice({
        type: 'error',
        message:
          err instanceof Error ? err.message : 'មិនអាចសម្អាតបញ្ជីឈ្មោះសិស្សទាំងអស់បានទេ។',
      });
      setClearRosterModalOpen(false);
    } finally {
      setClearingRoster(false);
    }
  }, [isAdmin, onDeleteAllStudents]);

  const [clearAllModalOpen, setClearAllModalOpen] = useState(false);
  const [clearingAll, setClearingAll] = useState(false);
  const [sheetModalError, setSheetModalError] = useState<string | null>(null);
  const [copiedSheetTsv, setCopiedSheetTsv] = useState(false);
  const [textScale, setTextScale] = useState<'large' | 'xlarge'>(() => {
    try {
      const saved = window.localStorage.getItem('hsvr_teacher_text_scale');
      return saved === 'xlarge' ? 'xlarge' : 'large';
    } catch {
      return 'large';
    }
  });
  const [sheetNotice, setSheetNotice] = useState<{
    type: 'success' | 'error';
    message: string;
    url?: string;
  } | null>(null);

  const handleChangeTextScale = (next: 'large' | 'xlarge') => {
    setTextScale(next);
    try {
      window.localStorage.setItem('hsvr_teacher_text_scale', next);
    } catch {
      // Ignore storage failures in restricted contexts
    }
  };
  const isXLarge = textScale === 'xlarge';

  const mobileScoreInputRefs = useRef<Record<string, HTMLInputElement | null>>({});
  const desktopScoreInputRefs = useRef<Record<string, HTMLInputElement | null>>({});
  const debounceTimers = useRef<Record<string, ReturnType<typeof setTimeout>>>({});
  const dirtyFlags = useRef<Record<string, boolean>>({});

  const teacherOptionList = useMemo(() => {
    const set = new Set<string>(uniqueTeacherNames);
    if (assignedTeacherName.trim()) set.add(assignedTeacherName.trim());
    return Array.from(set).sort((a, b) => a.localeCompare(b, 'km'));
  }, [assignedTeacherName, uniqueTeacherNames]);

  const activeGuestTeacherName = isGuestTeacherMode ? selectedGuestTeacher.trim() : '';
  const teacherSelectionRequired = false;
  const isGuestScopeAllowed = true;
  const scoreInputsDisabled = isScoreEntryClosed;

  // Clear local drafts & timers when switching class/subject/term
  useEffect(() => {
    Object.values(debounceTimers.current).forEach((t) => clearTimeout(t));
    debounceTimers.current = {};
    dirtyFlags.current = {};
    setDraftScores({});
    setRowStatus({});
    setRowError({});
    setTeacherDraft(assignedTeacherName.trim());
    setTeacherError(null);
  }, [
    assignedTeacherName,
    selectedSubject,
    selectedGrade,
    selectedSection,
    selectedTerm,
  ]);

  const visibleSubjects = SUBJECTS;
  const visibleGrades = GRADES;

  const populatedClassGroups = useMemo<ClassGroup[]>(() => {
    if (classGroups && classGroups.length > 0) return classGroups;
    const map = new Map<string, ClassGroup>();
    for (const s of students) {
      const key = `${s.grade}__${s.section}`;
      let grp = map.get(key);
      if (!grp) {
        grp = {
          key,
          grade: s.grade,
          section: s.section,
          label: formatClassLabel(s.grade, s.section),
          students: [],
        };
        map.set(key, grp);
      }
      grp.students.push(s);
    }
    return Array.from(map.values());
  }, [classGroups, students]);

  const handleJumpToPopulatedClass = useCallback(
    (cls: ClassGroup) => {
      if (onSelectSubjectGradeSection) {
        onSelectSubjectGradeSection({
          subject: selectedSubject,
          grade: cls.grade,
          section: cls.section,
        });
      } else {
        onChangeGrade(cls.grade);
        onChangeSection(cls.section);
      }
    },
    [onChangeGrade, onChangeSection, onSelectSubjectGradeSection, selectedSubject]
  );

  const selectedClassKey = `${selectedGrade}__${selectedSection}`;

  const classSelectGroups = useMemo(() => {
    const populatedMap = new Map<string, ClassGroup>();
    for (const cls of populatedClassGroups) {
      populatedMap.set(`${cls.grade}__${cls.section.toUpperCase()}`, cls);
    }

    const otherClasses: { key: string; grade: GradeLevel; section: string; label: string }[] = [];
    for (const g of visibleGrades) {
      const secs = getSectionOptionsForGrade(g, availableSectionsByGrade.get(g));
      for (const sec of secs) {
        const key = `${g}__${sec.toUpperCase()}`;
        if (populatedMap.has(key)) continue;
        otherClasses.push({
          key: `${g}__${sec}`,
          grade: g,
          section: sec,
          label: formatClassLabel(g, sec),
        });
      }
    }

    const currentUpperKey = `${selectedGrade}__${selectedSection.toUpperCase()}`;
    const hasCurrent =
      populatedMap.has(currentUpperKey) ||
      otherClasses.some((c) => `${c.grade}__${c.section.toUpperCase()}` === currentUpperKey);
    if (!hasCurrent) {
      otherClasses.unshift({
        key: selectedClassKey,
        grade: selectedGrade,
        section: selectedSection,
        label: formatClassLabel(selectedGrade, selectedSection),
      });
    }

    return {
      populated: populatedClassGroups,
      others: otherClasses,
    };
  }, [
    availableSectionsByGrade,
    populatedClassGroups,
    selectedClassKey,
    selectedGrade,
    selectedSection,
    visibleGrades,
  ]);

  const handleSelectSingleClass = useCallback(
    (classKey: string) => {
      const sepIdx = classKey.indexOf('__');
      if (sepIdx === -1) return;
      const grade = classKey.slice(0, sepIdx) as GradeLevel;
      const section = classKey.slice(sepIdx + 2);
      if (onSelectSubjectGradeSection) {
        onSelectSubjectGradeSection({
          subject: selectedSubject,
          grade,
          section,
        });
      } else {
        onChangeGrade(grade);
        onChangeSection(section);
      }
    },
    [onChangeGrade, onChangeSection, onSelectSubjectGradeSection, selectedSubject]
  );

  const classStudents = useMemo(() => {
    return students.filter(
      (s) =>
        !isLikelyBogusImportedStudent(s) &&
        s.grade === selectedGrade &&
        s.section.toUpperCase() === selectedSection.toUpperCase()
    );
  }, [students, selectedGrade, selectedSection]);

  const filteredStudents = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return classStudents;
    return classStudents.filter(
      (s) =>
        s.fullName.toLowerCase().includes(q) ||
        (s.studentCode && s.studentCode.toLowerCase().includes(q))
    );
  }, [classStudents, searchQuery]);

  const classScoresMap = useMemo(() => {
    const map = new Map<string, ScoreRecord>();
    for (const st of classStudents) {
      const docId = buildScoreDocId(selectedTerm, selectedSubject, st.id);
      const rec = scoresByDocId.get(docId);
      if (rec) {
        map.set(st.id, rec);
      }
    }
    return map;
  }, [classStudents, scoresByDocId, selectedSubject, selectedTerm]);

  const stats = useMemo(() => {
    let scoredCount = 0;
    let totalScore = 0;
    let highest: number | null = null;
    for (const st of classStudents) {
      const rec = classScoresMap.get(st.id);
      if (rec && rec.score !== null && rec.score !== undefined) {
        scoredCount += 1;
        totalScore += rec.score;
        if (highest === null || rec.score > highest) highest = rec.score;
      }
    }
    const average = scoredCount > 0 ? totalScore / scoredCount : null;
    const percent = classStudents.length > 0 ? Math.round((scoredCount / classStudents.length) * 100) : 0;
    return {
      total: classStudents.length,
      scoredCount,
      percent,
      average,
      highest,
    };
  }, [classStudents, classScoresMap]);

  const commitRow = useCallback(
    async (studentId: string, rawScoreStr: string, clearNote = false) => {
      if (isScoreEntryClosed || teacherSelectionRequired || !isGuestScopeAllowed) return;
      if (debounceTimers.current[studentId]) {
        clearTimeout(debounceTimers.current[studentId]);
        delete debounceTimers.current[studentId];
      }

      const trimmed = rawScoreStr.trim();
      let parsedScore: number | null = null;

      if (trimmed !== '') {
        const num = Number(trimmed);
        if (!Number.isFinite(num) || num < 0 || num > maxScore) {
          setRowStatus((prev) => ({ ...prev, [studentId]: 'error' }));
          setRowError((prev) => ({
            ...prev,
            [studentId]: `ពិន្ទុត្រូវនៅចន្លោះ 0 ដល់ ${maxScore}`,
          }));
          return;
        }
        parsedScore = Math.round(num * 100) / 100;
      }

      const existing = classScoresMap.get(studentId);
      const existingScore = existing?.score ?? null;
      const existingNote = existing?.note ?? '';
      const cleanNote = clearNote ? '' : existingNote;

      if (existingScore === parsedScore && existingNote === cleanNote && existing) {
        dirtyFlags.current[studentId] = false;
        setRowStatus((prev) => ({ ...prev, [studentId]: parsedScore !== null ? 'saved' : 'idle' }));
        setRowError((prev) => ({ ...prev, [studentId]: '' }));
        return;
      }

      if (!existing && parsedScore === null && cleanNote === '') {
        dirtyFlags.current[studentId] = false;
        setRowStatus((prev) => ({ ...prev, [studentId]: 'idle' }));
        return;
      }

      setRowStatus((prev) => ({ ...prev, [studentId]: 'saving' }));
      setRowError((prev) => ({ ...prev, [studentId]: '' }));
      dirtyFlags.current[studentId] = false;

      try {
        await onSaveScore({
          studentId,
          subjectId: selectedSubject,
          term: selectedTerm,
          score: parsedScore,
          maxScore,
          note: cleanNote,
          teacherLabel:
            (activeGuestTeacherName || assignedTeacherName || teacherDraft).trim() || undefined,
        });
        if (isGuestTeacherMode && activeGuestTeacherName && assignedTeacherName.trim() !== activeGuestTeacherName) {
          const autoKey = `${selectedGrade}__${selectedSection}__${selectedSubject}__${activeGuestTeacherName}`;
          if (lastAutoSavedTeacherKeyRef.current !== autoKey) {
            lastAutoSavedTeacherKeyRef.current = autoKey;
            void onSaveTeacherAssignment({
              grade: selectedGrade,
              section: selectedSection,
              subjectId: selectedSubject,
              teacherName: activeGuestTeacherName,
            }).catch(() => {
              // Non-blocking background sync of teacher name
            });
          }
        }
        setRowStatus((prev) => ({
          ...prev,
          [studentId]: parsedScore === null && cleanNote === '' ? 'idle' : 'saved',
        }));
      } catch (err) {
        setRowStatus((prev) => ({ ...prev, [studentId]: 'error' }));
        setRowError((prev) => ({
          ...prev,
          [studentId]: err instanceof Error ? 'រក្សាទុកមិនបានជោគជ័យ' : 'មានបញ្ហា',
        }));
      }
    },
    [
      activeGuestTeacherName,
      assignedTeacherName,
      classScoresMap,
      isGuestScopeAllowed,
      isGuestTeacherMode,
      isScoreEntryClosed,
      maxScore,
      onSaveScore,
      onSaveTeacherAssignment,
      selectedGrade,
      selectedSection,
      selectedSubject,
      selectedTerm,
      teacherDraft,
      teacherSelectionRequired,
    ]
  );

  const scheduleAutoSave = useCallback(
    (studentId: string, nextScoreStr: string) => {
      dirtyFlags.current[studentId] = true;
      if (debounceTimers.current[studentId]) {
        clearTimeout(debounceTimers.current[studentId]);
      }
      debounceTimers.current[studentId] = setTimeout(() => {
        void commitRow(studentId, nextScoreStr);
      }, 550);
    },
    [commitRow]
  );

  const getDisplayScore = (studentId: string): string => {
    if (studentId in draftScores) return draftScores[studentId];
    const rec = classScoresMap.get(studentId);
    return rec && rec.score !== null ? String(rec.score) : '';
  };

  const handleScoreChange = (studentId: string, value: string) => {
    if (isScoreEntryClosed || teacherSelectionRequired || !isGuestScopeAllowed) return;
    setDraftScores((prev) => ({ ...prev, [studentId]: value }));
    setRowError((prev) => ({ ...prev, [studentId]: '' }));
    scheduleAutoSave(studentId, value);
  };

  const handleClearRow = useCallback(
    async (studentId: string) => {
      if (isScoreEntryClosed || teacherSelectionRequired || !isGuestScopeAllowed) return;
      if (debounceTimers.current[studentId]) {
        clearTimeout(debounceTimers.current[studentId]);
        delete debounceTimers.current[studentId];
      }
      dirtyFlags.current[studentId] = false;
      setDraftScores((prev) => ({ ...prev, [studentId]: '' }));
      setRowError((prev) => ({ ...prev, [studentId]: '' }));

      const existing = classScoresMap.get(studentId);
      const hasPersistedData = Boolean(
        existing && (existing.score !== null || (existing.note ?? '') !== '')
      );
      if (hasPersistedData) {
        await commitRow(studentId, '', true);
      } else {
        setRowStatus((prev) => ({ ...prev, [studentId]: 'idle' }));
      }
    },
    [
      classScoresMap,
      commitRow,
      isGuestScopeAllowed,
      isScoreEntryClosed,
      teacherSelectionRequired,
    ]
  );

  const anyFilledCount = useMemo(() => {
    let count = 0;
    for (const st of classStudents) {
      const scoreStr =
        st.id in draftScores
          ? draftScores[st.id]
          : classScoresMap.get(st.id)?.score !== null &&
              classScoresMap.get(st.id)?.score !== undefined
            ? String(classScoresMap.get(st.id)?.score)
            : '';
      const existing = classScoresMap.get(st.id);
      if (
        scoreStr.trim() !== '' ||
        (existing && (existing.score !== null || (existing.note ?? '') !== ''))
      ) {
        count += 1;
      }
    }
    return count;
  }, [classScoresMap, classStudents, draftScores]);

  const handleConfirmClearAll = useCallback(async () => {
    if (
      classStudents.length === 0 ||
      isScoreEntryClosed ||
      teacherSelectionRequired ||
      !isGuestScopeAllowed
    ) {
      return;
    }
    setClearingAll(true);
    setSheetNotice(null);

    const idSet = new Set(classStudents.map((s) => s.id));
    for (const id of idSet) {
      if (debounceTimers.current[id]) {
        clearTimeout(debounceTimers.current[id]);
        delete debounceTimers.current[id];
      }
      dirtyFlags.current[id] = false;
    }

    setDraftScores((prev) => {
      const next = { ...prev };
      for (const id of idSet) delete next[id];
      return next;
    });
    setRowError((prev) => {
      const next = { ...prev };
      for (const id of idSet) delete next[id];
      return next;
    });
    setRowStatus((prev) => {
      const next = { ...prev };
      for (const id of idSet) next[id] = 'idle';
      return next;
    });

    try {
      await onClearScoresBatch({
        studentIds: Array.from(idSet),
        subjectId: selectedSubject,
        term: selectedTerm,
        maxScore,
        teacherLabel:
          (activeGuestTeacherName || assignedTeacherName || teacherDraft).trim() || undefined,
      });
      setClearAllModalOpen(false);
      setSheetNotice({
        type: 'success',
        message: `បានសម្អាតពិន្ទុទាំងអស់ក្នុងថ្នាក់ ${formatClassLabel(selectedGrade, selectedSection)} (${SUBJECT_MAP[selectedSubject].name}) រួចរាល់ហើយ។`,
      });
    } catch (err) {
      setSheetNotice({
        type: 'error',
        message:
          err instanceof Error
            ? err.message
            : 'មិនអាចសម្អាតពិន្ទុទាំងអស់បានទេ។ សូមព្យាយាមម្តងទៀត។',
      });
      setClearAllModalOpen(false);
    } finally {
      setClearingAll(false);
    }
  }, [
    activeGuestTeacherName,
    assignedTeacherName,
    classStudents,
    isGuestScopeAllowed,
    isScoreEntryClosed,
    maxScore,
    onClearScoresBatch,
    selectedGrade,
    selectedSection,
    selectedSubject,
    selectedTerm,
    teacherDraft,
    teacherSelectionRequired,
  ]);

  const getVisibleScoreInput = (studentId: string): HTMLInputElement | null => {
    const mobileEl = mobileScoreInputRefs.current[studentId];
    if (mobileEl && mobileEl.offsetParent !== null) return mobileEl;
    const desktopEl = desktopScoreInputRefs.current[studentId];
    if (desktopEl && desktopEl.offsetParent !== null) return desktopEl;
    return mobileEl ?? desktopEl ?? null;
  };

  const focusRowInput = (index: number) => {
    const target = filteredStudents[index];
    if (!target) return;
    const inputEl = getVisibleScoreInput(target.id);
    if (inputEl) {
      inputEl.focus();
      inputEl.select();
    }
  };

  const handleScoreKeyDown = (
    e: React.KeyboardEvent<HTMLInputElement>,
    studentId: string,
    rowIndex: number
  ) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      const scoreVal = getDisplayScore(studentId);
      void commitRow(studentId, scoreVal);
      const nextIndex = e.shiftKey ? rowIndex - 1 : rowIndex + 1;
      if (nextIndex >= 0 && nextIndex < filteredStudents.length) {
        focusRowInput(nextIndex);
      }
    } else if (e.key === 'ArrowDown') {
      e.preventDefault();
      if (rowIndex + 1 < filteredStudents.length) {
        focusRowInput(rowIndex + 1);
      }
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      if (rowIndex - 1 >= 0) {
        focusRowInput(rowIndex - 1);
      }
    }
  };

  const currentClassShareUrl = useMemo(() => {
    void shareBaseUrlTick;
    return buildTeacherShareUrl({
      subject: selectedSubject,
      grade: selectedGrade,
      section: selectedSection,
      term: selectedTerm,
      autoTerm: true,
    });
  }, [selectedGrade, selectedSection, selectedSubject, selectedTerm, shareBaseUrlTick]);

  const handleCopyCurrentLink = async () => {
    const ok = await copyTextToClipboard(currentClassShareUrl);
    if (ok) {
      setCopiedLink(true);
      setTimeout(() => setCopiedLink(false), 2200);
    }
  };

  const handleExportExcel = () => {
    const subjectName = SUBJECT_MAP[selectedSubject].name;
    const termLabel = TERMS.find((t) => t.id === selectedTerm)?.label ?? selectedTerm;
    exportSubjectScoresExcel(
      classStudents,
      classScoresMap,
      selectedSubject,
      subjectName,
      selectedGrade,
      selectedSection,
      termLabel,
      assignedTeacherName
    );
  };

  const saveTeacherNameSelection = async (rawName: string, focusFirstRow = false) => {
    if (isScoreEntryClosed) return;
    const nextVal = rawName.trim().slice(0, VALIDATION_LIMITS.displayNameMax);
    setTeacherError(null);
    setSavingTeacher(true);
    try {
      await onSaveTeacherAssignment({
        grade: selectedGrade,
        section: selectedSection,
        subjectId: selectedSubject,
        teacherName: nextVal,
      });
      setTeacherDraft(nextVal);
      if (focusFirstRow && classStudents.length > 0) {
        setTimeout(() => focusRowInput(0), 120);
      }
    } catch (err) {
      setTeacherError(
        err instanceof Error ? err.message : 'មិនអាចរក្សាទុកឈ្មោះគ្រូបង្រៀនបានទេ។'
      );
    } finally {
      setSavingTeacher(false);
    }
  };

  const handleCreateStudent = async (input: StudentInput) => {
    const newId = await onAddStudent(input);
    // Switch selector if teacher entered a different grade/section
    if (input.grade !== selectedGrade) onChangeGrade(input.grade);
    if (input.section !== selectedSection) onChangeSection(input.section);
    setTimeout(() => {
      const el = getVisibleScoreInput(newId);
      if (el) {
        el.focus();
        el.select();
      }
    }, 350);
  };

  const gradeClassGroups = useMemo<ClassGroup[]>(() => {
    const map = new Map<string, ClassGroup>();
    for (const s of students) {
      if (s.grade !== selectedGrade) continue;
      const key = `${s.grade}__${s.section}`;
      let grp = map.get(key);
      if (!grp) {
        grp = {
          key,
          grade: s.grade,
          section: s.section,
          label: formatClassLabel(s.grade, s.section),
          students: [],
        };
        map.set(key, grp);
      }
      grp.students.push(s);
    }
    return Array.from(map.values()).sort((a, b) =>
      a.section.localeCompare(b.section, 'en')
    );
  }, [selectedGrade, students]);

  const activeSubject = SUBJECT_MAP[selectedSubject];
  const activeTermLabel = TERMS.find((t) => t.id === selectedTerm)?.label ?? selectedTerm;
  const effectiveSheetSyncMode = schoolConfig?.sheetSyncMode ?? 'month_tabs';
  const mappedMonthTabTitle = (schoolConfig?.termSheetTabMap?.[selectedTerm] ?? '').trim();
  const classTabTitle = getGradeTabTitle(selectedGrade);
  const hasSavingRows = Object.values(rowStatus).some((s) => s === 'saving');
  const hasValidWebhook = Boolean(
    schoolConfig?.liveWebhookUrl && isValidAppsScriptWebhookUrl(schoolConfig.liveWebhookUrl)
  );

  const handleConfirmSyncToSheet = async () => {
    if (!googleAccessToken && !hasValidWebhook) return;
    setSyncingSheet(true);
    setSheetNotice(null);
    try {
      let targetUrl = schoolConfig?.spreadsheetUrl;
      const idToken = await auth.currentUser?.getIdToken().catch(() => undefined);

      if (effectiveSheetSyncMode === 'month_tabs') {
        let targetTab = mappedMonthTabTitle;

        if (googleAccessToken && schoolConfig?.spreadsheetId) {
          if (!targetTab) {
            const meta = await fetchSpreadsheetMeta(schoolConfig.spreadsheetId, googleAccessToken);
            targetTab = autoMapTermsToSheetTabs(meta.sheetTitles)[selectedTerm] ?? '';
            targetUrl = meta.spreadsheetUrl || targetUrl;
          }
          if (!targetTab) {
            throw new Error(
              `មិនទាន់បានកំណត់ឈ្មោះ Tab សម្រាប់ «${activeTermLabel}» ទេ។ សូមចូលទៅម៉ឺនុយ «ផ្ទុកក្នុង Google Sheets» ដើម្បីផ្គូផ្គង Tab ខែជាមុនសិន។`
            );
          }

          const tabRows = await fetchSheetTabValues(
            schoolConfig.spreadsheetId,
            googleAccessToken,
            targetTab
          );
          const plan = planMonthTabScorePatches({
            tabTitle: targetTab,
            rows: tabRows,
            students,
            scoresByDocId,
            termId: selectedTerm,
            filterGrade: selectedGrade,
            filterSection: selectedSection,
            includeNullClears: true,
          });
          if (plan.patches.length === 0) {
            throw new Error(
              `មិនមានក្រឡាពិន្ទុត្រូវបញ្ជូនទៅ Tab «${targetTab}» សម្រាប់ថ្នាក់ ${formatClassLabel(
                selectedGrade,
                selectedSection
              )} ទេ (សូមពិនិត្យថាបានបញ្ចូលពិន្ទុ ហើយឈ្មោះសិស្ស និងជួរមុខវិជ្ជាត្រូវគ្នាជាមួយ Google Sheet)។`
            );
          }
          const patchRes = await applyMonthTabScorePatches(
            schoolConfig.spreadsheetId,
            googleAccessToken,
            plan.patches
          );
          await onRecordSheetSync();
          setSheetModalOpen(false);
          setSheetNotice({
            type: 'success',
            message: `បានបញ្ជូនពិន្ទុថ្នាក់ ${formatClassLabel(
              selectedGrade,
              selectedSection
            )} (${patchRes.updatedCells} ក្រឡា · ${plan.matchedStudentsCount} សិស្ស) ចូល Tab «${targetTab}» ដោយជោគជ័យ។`,
            url: targetUrl,
          });
          return;
        } else if (hasValidWebhook && schoolConfig?.liveWebhookUrl) {
          const smartPatches = buildSmartMonthPatches({
            tabTitle: targetTab,
            termId: selectedTerm,
            students,
            scoresByDocId,
            targetClasses: [{ grade: selectedGrade, section: selectedSection }],
            includeNullClears: true,
          });
          if (smartPatches.length === 0) {
            throw new Error(
              `មិនទាន់មានពិន្ទុក្នុងថ្នាក់ ${formatClassLabel(
                selectedGrade,
                selectedSection
              )} សម្រាប់ «${activeTermLabel}» ទេ។`
            );
          }
          const res = await syncMonthPatchesViaWebhook(
            schoolConfig.liveWebhookUrl,
            { smartPatches },
            idToken,
            schoolConfig.spreadsheetId
          );
          if (res.verifiedViaProxy && res.totalCellsWritten === 0) {
            throw new Error(
              `រកមិនឃើញក្រឡាសិស្ស ឬមុខវិជ្ជាត្រូវគ្នាក្នុង Tab «${
                targetTab || activeTermLabel
              }» នៃ Google Sheet ទេ។`
            );
          }
          await onRecordSheetSync();
          setSheetModalOpen(false);
          setSheetNotice({
            type: 'success',
            message: `បានបញ្ជូនពិន្ទុថ្នាក់ ${formatClassLabel(
              selectedGrade,
              selectedSection
            )} ចូល Tab «${res.updatedTabs[0] || targetTab || activeTermLabel}» តាម Live ដោយជោគជ័យ។`,
            url: targetUrl,
          });
          return;
        }
      }

      if (googleAccessToken && schoolConfig?.spreadsheetId) {
        const result = await syncGradeToGoogleSheet({
          spreadsheetId: schoolConfig.spreadsheetId,
          accessToken: googleAccessToken,
          grade: selectedGrade,
          gradeClasses: gradeClassGroups,
          scoresByDocId,
          teacherAssignmentsByDocId,
          termId: selectedTerm,
          schoolName: activeSchoolName,
        });
        targetUrl = result.spreadsheetUrl;
      } else if (hasValidWebhook && schoolConfig?.liveWebhookUrl) {
        const payload = buildLiveTabsForTargets({
          classGroups: gradeClassGroups,
          targetClasses: [{ grade: selectedGrade, section: selectedSection }],
          scoresByDocId,
          teacherAssignmentsByDocId,
          termId: selectedTerm,
          includeSummaryTabs: false,
          schoolName: activeSchoolName,
        });
        await syncTabsViaWebhook(
          schoolConfig.liveWebhookUrl,
          payload,
          idToken,
          schoolConfig?.spreadsheetId
        );
      }
      await onRecordSheetSync();
      setSheetModalOpen(false);
      setSheetNotice({
        type: 'success',
        message: `បានបញ្ជូនពិន្ទុថ្នាក់ ${formatClassLabel(selectedGrade, selectedSection)} ទៅសន្លឹករួម "${classTabTitle}" ក្នុង Google Sheet ដោយជោគជ័យ។`,
        url: targetUrl,
      });
    } catch (err) {
      if (err instanceof SheetsAuthExpiredError) {
        onClearGoogleToken();
      }
      setSheetNotice({
        type: 'error',
        message:
          err instanceof Error
            ? err.message
            : 'មិនអាចបញ្ជូនពិន្ទុទៅ Google Sheets បានទេ។ សូមព្យាយាមម្តងទៀត។',
      });
      setSheetModalOpen(false);
    } finally {
      setSyncingSheet(false);
    }
  };

  const formattedDeadline = useMemo(
    () => formatPhnomPenhDateTime(scoreEntryDeadlineAt),
    [scoreEntryDeadlineAt]
  );

  return (
    <div className="space-y-3 sm:space-y-6 w-full">
      {isGuestTeacherMode && appUpdateAvailable && (
        <div className="mx-2.5 sm:mx-0 p-3.5 sm:p-4 rounded-2xl bg-[#142B63] text-white flex flex-wrap items-center justify-between gap-3 shadow-xs">
          <div className="flex items-center gap-2.5 text-xs sm:text-sm">
            <RefreshCw className="w-4 h-4 text-[#FDE68A] shrink-0" />
            <span>
              ប្រព័ន្ធទើបមានមុខងារ និងការអាប់ដេតថ្មីពីសាលារៀន — សូមចុចផ្ទុកឡើងវិញដើម្បីប្រើកំណែថ្មីចុងក្រោយ។
            </span>
          </div>
          {onRefreshApp && (
            <button
              type="button"
              onClick={onRefreshApp}
              className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-semibold text-[#102454] bg-[#FDE68A] rounded-xl hover:bg-amber-200 transition-colors cursor-pointer whitespace-nowrap"
            >
              <RefreshCw className="w-3.5 h-3.5" />
              អាប់ដេតទំព័រឥឡូវនេះ
            </button>
          )}
        </div>
      )}

      {isGuestTeacherMode && teacherPortalNotice.trim() && (
        <div className="mx-2.5 sm:mx-0 px-4 py-3 rounded-2xl bg-sky-50 border border-sky-200 flex items-start gap-2.5 text-xs sm:text-sm text-sky-950">
          <Megaphone className="w-4 h-4 text-sky-700 shrink-0 mt-0.5" />
          <div>
            <span className="font-semibold">សេចក្តីជូនដំណឹងពីរដ្ឋបាលសាលា៖ </span>
            <span>{teacherPortalNotice.trim()}</span>
          </div>
        </div>
      )}

      {isScoreEntryClosed ? (
        <div className="mx-2.5 sm:mx-0 p-4 rounded-2xl bg-rose-50 border border-rose-200 flex flex-wrap items-center justify-between gap-3 text-rose-900">
          <div className="flex items-start gap-3">
            <div className="w-9 h-9 rounded-xl bg-rose-100 border border-rose-200 text-rose-700 flex items-center justify-center shrink-0">
              <Lock className="w-4 h-4" />
            </div>
            <div className="space-y-0.5">
              <div className="text-sm sm:text-base font-bold text-rose-900">
                ការបញ្ចូលពិន្ទុត្រូវបានបិទជាបណ្តោះអាសន្ន
              </div>
              <p className="text-xs sm:text-sm text-rose-800 leading-relaxed">
                ប្រព័ន្ធបានបិទការបញ្ចូល និងកែប្រែពិន្ទុដោយស្វ័យប្រវត្តិ (ឬដោយរដ្ឋបាលសាលា)
                {formattedDeadline ? ` · ផុតកំណត់នៅ ${formattedDeadline}` : ''}។ លុះត្រាតែរដ្ឋបាលសាលាបើកដំណើរការវិញទើបអាចបញ្ចូលពិន្ទុបន្តបាន។
              </p>
            </div>
          </div>
          {isAdmin && onOpenScoreControlSettings && (
            <button
              type="button"
              onClick={onOpenScoreControlSettings}
              className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-semibold text-white bg-rose-700 rounded-xl hover:bg-rose-800 transition-colors cursor-pointer whitespace-nowrap"
            >
              ទៅបើកការបញ្ចូលពិន្ទុវិញ
            </button>
          )}
        </div>
      ) : formattedDeadline ? (
        <div className="mx-2.5 sm:mx-0 px-4 py-2.5 rounded-xl bg-amber-50 border border-amber-200 flex flex-wrap items-center justify-between gap-2 text-xs sm:text-sm text-amber-900">
          <span>
            កាលបរិច្ឆេទកំណត់បិទការបញ្ចូលពិន្ទុស្វ័យប្រវត្តិ៖{' '}
            <strong className="font-numeric">{formattedDeadline}</strong> (ម៉ោងកម្ពុជា)
          </span>
        </div>
      ) : null}

      {sheetNotice && (
        <div
          className={`mx-2.5 sm:mx-0 p-3.5 sm:p-4 rounded-xl border flex flex-wrap items-center justify-between gap-3 ${
            sheetNotice.type === 'success'
              ? 'bg-emerald-50 border-emerald-200 text-emerald-900'
              : 'bg-rose-50 border-rose-200 text-rose-800'
          }`}
        >
          <div className="flex items-start gap-2.5 text-xs sm:text-sm">
            {sheetNotice.type === 'success' ? (
              <CheckCircle2 className="w-4 h-4 mt-0.5 shrink-0 text-emerald-600" />
            ) : (
              <AlertCircle className="w-4 h-4 mt-0.5 shrink-0 text-rose-600" />
            )}
            <span>{sheetNotice.message}</span>
          </div>
          <div className="flex items-center gap-2">
            {sheetNotice.url && (
              <a
                href={sheetNotice.url}
                target="_blank"
                rel="noopener noreferrer"
                className="inline-flex items-center gap-1.5 h-8 px-3 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 whitespace-nowrap"
              >
                <ExternalLink className="w-3.5 h-3.5" />
                បើក Google Sheet
              </a>
            )}
            <button
              type="button"
              onClick={() => setSheetNotice(null)}
              className="p-1 opacity-70 hover:opacity-100 cursor-pointer"
              aria-label="បិទសារ"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>
      )}

      {/* Taught By (បង្រៀនដោយ) Optional Teacher Name Step */}
      <div className="rounded-none sm:rounded-2xl border-y sm:border p-3.5 sm:p-5 transition-colors space-y-3 bg-white border-slate-200/90 sm:shadow-[0_1px_3px_rgba(15,23,42,0.04)]">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
          <div className="flex items-start gap-3">
            <div className="w-10 h-10 rounded-xl border flex items-center justify-center shrink-0 bg-[#142B63]/8 border-[#142B63]/15 text-[#142B63]">
              <UserCheck className="w-5 h-5" />
            </div>
            <div className="space-y-0.5">
              <div className="flex flex-wrap items-center gap-2">
                <span className="font-khmer-heading text-sm sm:text-base font-bold text-[#102454]">
                  បង្រៀនដោយ
                </span>
                {isGuestTeacherMode ? (
                  (activeGuestTeacherName || assignedTeacherName.trim()) ? (
                    <span className="inline-flex items-center gap-1 px-2.5 py-0.5 text-xs font-semibold rounded-md bg-emerald-100 text-emerald-800">
                      <Check className="w-3.5 h-3.5" />
                      {activeGuestTeacherName || assignedTeacherName.trim()}
                    </span>
                  ) : (
                    <span className="text-xs text-slate-500">មិនបង្ខំ (អាចបញ្ចូលពិន្ទុភ្លាម)</span>
                  )
                ) : assignedTeacherName.trim() ? (
                  <span className="inline-flex items-center gap-1 px-2 py-0.5 text-[11px] font-semibold rounded-md bg-emerald-100 text-emerald-800">
                    <Check className="w-3 h-3" />
                    {assignedTeacherName.trim()}
                  </span>
                ) : (
                  <span className="text-xs text-slate-500">មិនទាន់កំណត់ឈ្មោះគ្រូ</span>
                )}
              </div>
              <p className="text-xs text-slate-600 leading-relaxed">
                {isGuestTeacherMode
                  ? `${activeSubject.name} · ថ្នាក់ ${formatClassLabel(selectedGrade, selectedSection)} — អាចវាយពិន្ទុខាងក្រោមបានភ្លាមៗ`
                  : `ឈ្មោះគ្រូបង្រៀនមុខវិជ្ជា ${activeSubject.name} · ថ្នាក់ ${formatClassLabel(selectedGrade, selectedSection)}`}
              </p>
            </div>
          </div>

          <div className="flex flex-col sm:flex-row sm:items-center gap-2.5 lg:min-w-[440px]">
            <datalist id="teacher-name-suggestions">
              {teacherOptionList.map((name) => (
                <option key={name} value={name} />
              ))}
            </datalist>

            {isGuestTeacherMode ? (
              <div className="flex flex-wrap sm:flex-nowrap items-center gap-2 flex-1">
                <input
                  ref={guestNameInputRef}
                  type="text"
                  list="teacher-name-suggestions"
                  maxLength={VALIDATION_LIMITS.displayNameMax}
                  disabled={isScoreEntryClosed}
                  value={selectedGuestTeacher}
                  onChange={(e) => {
                    onChangeGuestTeacher?.(e.target.value);
                    setTeacherError(null);
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter' && classStudents.length > 0) {
                      e.preventDefault();
                      focusRowInput(0);
                    }
                  }}
                  placeholder={
                    assignedTeacherName.trim()
                      ? `គ្រូ៖ ${assignedTeacherName.trim()} (អាចប្តូរបាន)`
                      : 'ឈ្មោះគ្រូបង្រៀន (មិនបង្ខំ)...'
                  }
                  aria-label="បញ្ចូលឈ្មោះគ្រូបង្រៀន"
                  className={`font-khmer flex-1 min-w-[230px] px-3.5 font-medium text-slate-900 bg-white border border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-[#142B63]/20 focus:border-[#142B63] disabled:bg-slate-100 disabled:text-slate-500 ${
                    isXLarge ? 'h-12 text-lg' : 'h-11 text-base'
                  }`}
                />
                {activeGuestTeacherName && (
                  <button
                    type="button"
                    onClick={() => {
                      onChangeGuestTeacher?.('');
                      setTimeout(() => guestNameInputRef.current?.focus(), 30);
                    }}
                    className="h-11 px-3 text-xs sm:text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 cursor-pointer whitespace-nowrap"
                  >
                    ប្តូរឈ្មោះ
                  </button>
                )}
              </div>
            ) : (
              <div className="flex flex-wrap sm:flex-nowrap items-center gap-2 flex-1">
                <input
                  type="text"
                  list="teacher-name-suggestions"
                  maxLength={VALIDATION_LIMITS.displayNameMax}
                  disabled={isScoreEntryClosed || savingTeacher}
                  value={teacherDraft}
                  onChange={(e) => {
                    setTeacherDraft(e.target.value);
                    setTeacherError(null);
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') {
                      e.preventDefault();
                      void saveTeacherNameSelection(teacherDraft, true);
                    }
                  }}
                  placeholder="បញ្ចូលឈ្មោះគ្រូខ្លួនឯង (បង្រៀនដោយ)..."
                  aria-label="បញ្ចូលឈ្មោះគ្រូបង្រៀន"
                  className={`font-khmer flex-1 min-w-[200px] px-3.5 font-medium text-slate-900 bg-white border rounded-xl focus:outline-none focus:ring-2 focus:ring-[#142B63]/20 focus:border-[#142B63] disabled:bg-slate-100 disabled:text-slate-500 border-slate-300 ${
                    isXLarge ? 'h-12 text-lg' : 'h-11 text-base'
                  }`}
                />
                <button
                  type="button"
                  disabled={isScoreEntryClosed || savingTeacher}
                  onClick={() => void saveTeacherNameSelection(teacherDraft, true)}
                  className="inline-flex items-center justify-center gap-1.5 h-11 px-4 text-sm font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] disabled:opacity-50 cursor-pointer whitespace-nowrap"
                >
                  {savingTeacher ? (
                    <Loader2 className="w-4 h-4 animate-spin" />
                  ) : (
                    <Check className="w-4 h-4 text-[#FDE68A]" />
                  )}
                  បញ្ជាក់ឈ្មោះគ្រូ
                </button>
              </div>
            )}

            {savingTeacher && !isGuestTeacherMode && (
              <Loader2 className="w-4 h-4 text-amber-600 animate-spin shrink-0" />
            )}
          </div>
        </div>

        {teacherError && (
          <p className="text-xs font-medium text-rose-700">{teacherError}</p>
        )}
      </div>

          {/* Selector Bar */}
          <div className="bg-white border-y sm:border border-slate-200/90 sm:shadow-[0_1px_3px_rgba(15,23,42,0.04)] rounded-none sm:rounded-2xl p-3.5 sm:p-6 space-y-4 sm:space-y-5">
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3 sm:gap-4">
              <div className="sm:col-span-2 lg:col-span-2 space-y-1.5">
                <label
                  htmlFor="subject-select"
                  className={`block font-semibold text-slate-800 ${
                    isXLarge ? 'text-base' : 'text-sm sm:text-[15px]'
                  }`}
                >
                  ជ្រើសរើសមុខវិជ្ជា
                </label>
                <select
                  id="subject-select"
                  value={selectedSubject}
                  onChange={(e) => onChangeSubject(e.target.value as SubjectId)}
                  className={`w-full px-3.5 font-medium text-slate-900 bg-slate-50/70 hover:bg-white border border-slate-300 rounded-xl focus:outline-none focus:bg-white focus:ring-2 focus:ring-[#142B63]/20 focus:border-[#142B63] transition-colors ${
                    isXLarge ? 'h-13 text-lg' : 'h-12 text-base'
                  }`}
                >
                  {visibleSubjects.map((subj, index) => (
                    <option key={subj.id} value={subj.id}>
                      {index + 1}. {subj.name}
                      {disabledSubjectsForGrade.has(subj.id) ? ' (មិនដំណើរការ · គ្មានម៉ោង)' : ''}
                    </option>
                  ))}
                </select>
                {isSelectedSubjectDisabled && (
                  <p className="text-xs text-amber-800 bg-amber-50 border border-amber-200 rounded-md px-2.5 py-1.5">
                    មុខវិជ្ជានេះត្រូវបានកំណត់ថា «មិនដំណើរការ / គ្មានម៉ោងបង្រៀន» សម្រាប់ថ្នាក់ទី {selectedGrade} (មិនរាប់បញ្ចូលក្នុងរបាយការណ៍ខ្វះពិន្ទុទេ)។
                  </p>
                )}
              </div>

              <div className="space-y-1.5">
                <label
                  htmlFor="class-select"
                  className={`block font-semibold text-slate-800 ${
                    isXLarge ? 'text-base' : 'text-sm sm:text-[15px]'
                  }`}
                >
                  ជ្រើសរើសថ្នាក់
                </label>
                <select
                  id="class-select"
                  value={selectedClassKey}
                  onChange={(e) => handleSelectSingleClass(e.target.value)}
                  className={`w-full px-3.5 font-medium text-slate-900 bg-slate-50/70 hover:bg-white border border-slate-300 rounded-xl focus:outline-none focus:bg-white focus:ring-2 focus:ring-[#142B63]/20 focus:border-[#142B63] transition-colors ${
                    isXLarge ? 'h-13 text-lg' : 'h-12 text-base'
                  }`}
                >
                  {classSelectGroups.populated.length > 0 ? (
                    <>
                      <optgroup label="ថ្នាក់ដែលមានសិស្ស">
                        {classSelectGroups.populated.map((cls) => (
                          <option key={cls.key} value={cls.key}>
                            ថ្នាក់ {cls.label} ({cls.students.length} នាក់)
                          </option>
                        ))}
                      </optgroup>
                      {classSelectGroups.others.length > 0 && (
                        <optgroup label="ថ្នាក់ផ្សេងទៀត">
                          {classSelectGroups.others.map((cls) => (
                            <option key={cls.key} value={cls.key}>
                              ថ្នាក់ {cls.label}
                            </option>
                          ))}
                        </optgroup>
                      )}
                    </>
                  ) : (
                    classSelectGroups.others.map((cls) => (
                      <option key={cls.key} value={cls.key}>
                        ថ្នាក់ {cls.label}
                      </option>
                    ))
                  )}
                </select>
              </div>

              <div className="space-y-1.5">
                <label
                  htmlFor="term-select"
                  className={`flex flex-wrap items-center gap-1.5 font-semibold text-slate-800 ${
                    isXLarge ? 'text-base' : 'text-sm sm:text-[15px]'
                  }`}
                >
                  <span>សម័យកាល / ខែ</span>
                  {isGuestTeacherMode &&
                    portalActiveTerm &&
                    selectedTerm === portalActiveTerm &&
                    autoSyncTeacherLink && (
                      <span className="text-[11px] font-medium text-emerald-700">
                        (ខែសកម្មស្វ័យប្រវត្តិ)
                      </span>
                    )}
                </label>
                <select
                  id="term-select"
                  value={selectedTerm}
                  onChange={(e) => onChangeTerm(e.target.value)}
                  className={`w-full px-3.5 font-medium text-slate-900 bg-slate-50/70 hover:bg-white border border-slate-300 rounded-xl focus:outline-none focus:bg-white focus:ring-2 focus:ring-[#142B63]/20 focus:border-[#142B63] transition-colors ${
                    isXLarge ? 'h-13 text-lg' : 'h-12 text-base'
                  }`}
                >
                  {TERMS.map((t) => (
                    <option key={t.id} value={t.id}>
                      {t.label}
                    </option>
                  ))}
                </select>
              </div>
            </div>

            {!isGuestTeacherMode && populatedClassGroups.length > 0 && (
              <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="text-xs font-semibold text-slate-600 mr-1">
                    ថ្នាក់ដែលមានសិស្ស៖
                  </span>
                  {populatedClassGroups.map((cls) => {
                    const isCurrent =
                      cls.grade === selectedGrade &&
                      cls.section.toUpperCase() === selectedSection.toUpperCase();
                    return (
                      <button
                        key={cls.key}
                        type="button"
                        onClick={() => handleJumpToPopulatedClass(cls)}
                        className={`inline-flex items-center gap-1.5 h-8 px-2.5 text-xs font-medium rounded-lg border transition-colors cursor-pointer whitespace-nowrap ${
                          isCurrent
                            ? 'bg-[#142B63] text-white border-[#142B63]'
                            : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100 hover:border-slate-300'
                        }`}
                      >
                        <span>{cls.label}</span>
                        <span
                          className={`font-numeric text-[11px] ${
                            isCurrent ? 'text-[#FDE68A]' : 'text-slate-500'
                          }`}
                        >
                          ({cls.students.length})
                        </span>
                      </button>
                    );
                  })}
                </div>

                {!isGuestTeacherMode && isAdmin && (
                  <div className="flex flex-wrap items-center gap-2">
                    {schoolConfig?.spreadsheetId && onPullStudentsFromLinkedSheet && (
                      <button
                        type="button"
                        disabled={pullingStudents || clearingRoster || signingIn}
                        onClick={() => setReplaceRosterModalOpen(true)}
                        className="inline-flex items-center gap-1.5 h-8 px-3 text-xs font-semibold text-amber-900 bg-amber-50 border border-amber-300 rounded-lg hover:bg-amber-100 disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
                      >
                        <RefreshCw className="w-3.5 h-3.5" />
                        សម្អាតទាំងអស់ & ទាញថ្មី (C17:D · E17:E)
                      </button>
                    )}
                    {onDeleteAllStudents && students.length > 0 && (
                      <button
                        type="button"
                        disabled={pullingStudents || clearingRoster}
                        onClick={() => setClearRosterModalOpen(true)}
                        className="inline-flex items-center gap-1.5 h-8 px-3 text-xs font-semibold text-rose-700 bg-rose-50 border border-rose-200 rounded-lg hover:bg-rose-100 disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                        សម្អាតថ្នាក់/សិស្សទាំងអស់
                      </button>
                    )}
                  </div>
                )}
              </div>
            )}

            <div className="pt-4 border-t border-slate-200/80 flex flex-wrap items-center justify-between gap-4">
              <div
                className={`flex flex-wrap items-center gap-x-4 gap-y-2 text-slate-700 leading-relaxed ${
                  isXLarge ? 'text-base sm:text-lg' : 'text-sm sm:text-base'
                }`}
              >
                <span
                  className={`font-khmer-heading font-bold text-[#102454] ${
                    isXLarge ? 'text-lg sm:text-xl' : 'text-base sm:text-lg'
                  }`}
                >
                  {activeSubject.name} · ថ្នាក់ {formatClassLabel(selectedGrade, selectedSection)}
                </span>
                <span aria-hidden="true" className="text-slate-300">
                  ·
                </span>
                <span className="font-bold text-[#142B63] font-numeric">
                  ពិន្ទុអតិបរមា {maxScore}
                </span>
                <span aria-hidden="true" className="text-slate-300">
                  ·
                </span>
                <span className="inline-flex items-center gap-2 font-numeric font-medium">
                  <span>
                    បានបំពេញ {stats.scoredCount}/{stats.total} សិស្ស ({stats.percent}%)
                  </span>
                  <span
                    className="hidden sm:inline-block w-20 h-1.5 bg-slate-200 rounded-full overflow-hidden align-middle"
                    aria-hidden="true"
                  >
                    <span
                      className={`block h-full rounded-full transition-all duration-300 ${
                        stats.percent === 100 ? 'bg-emerald-600' : 'bg-[#142B63]'
                      }`}
                      style={{ width: `${stats.percent}%` }}
                    />
                  </span>
                </span>
                {stats.average !== null && (
                  <>
                    <span aria-hidden="true" className="text-slate-300">
                      ·
                    </span>
                    <span className="font-numeric font-medium">
                      មធ្យមភាគ {stats.average.toFixed(2)}
                    </span>
                  </>
                )}
                <span aria-hidden="true" className="text-slate-300 hidden xl:inline">
                  ·
                </span>
                <span className="hidden xl:inline-flex items-center gap-1.5 text-slate-600">
                  <Keyboard className="w-4 h-4 shrink-0" />
                  ចុច Enter ដើម្បីចុះបន្ទាត់ និងរក្សាទុកស្វ័យប្រវត្តិ
                </span>
                {!isGuestTeacherMode && liveSyncState && liveSyncState.mode !== 'none' ? (
                  <>
                    <span aria-hidden="true" className="text-slate-300">
                      ·
                    </span>
                    {liveSyncState.status === 'syncing' ? (
                      <span className="inline-flex items-center gap-1.5 font-semibold text-amber-700">
                        <Loader2 className="w-4 h-4 animate-spin shrink-0" />
                        កំពុងបញ្ជូន Live...
                      </span>
                    ) : liveSyncState.status === 'error' ? (
                      <button
                        type="button"
                        onClick={() => {
                          setSheetNotice(null);
                          if (!isGuestTeacherMode) {
                            setSheetModalError(null);
                            setSheetModalOpen(true);
                          } else {
                            setSheetNotice({
                              type: 'error',
                              message:
                                liveSyncState.error ||
                                'មិនអាចបញ្ជូនពិន្ទុ Live ទៅ Google Sheet បានទេ។',
                            });
                          }
                        }}
                        title={liveSyncState.error || undefined}
                        className="inline-flex items-center gap-1.5 font-semibold text-rose-700 hover:underline cursor-pointer"
                      >
                        <AlertCircle className="w-4 h-4 shrink-0" />
                        <span>
                          {isGuestTeacherMode
                            ? 'Live Sheet មានបញ្ហា'
                            : 'Live Sheet មិនទាន់រត់ (ចុចភ្ជាប់ Google)'}
                        </span>
                      </button>
                    ) : (
                      <span className="inline-flex items-center gap-1.5 font-semibold text-emerald-700">
                        <CheckCircle2 className="w-4 h-4 shrink-0" />
                        Live Google Sheet ស្វ័យប្រវត្តិ
                      </span>
                    )}
                  </>
                ) : (
                  !isGuestTeacherMode &&
                  schoolConfig?.spreadsheetId &&
                  schoolConfig?.liveSyncEnabled !== false && (
                    <>
                      <span aria-hidden="true" className="text-slate-300">
                        ·
                      </span>
                      <button
                        type="button"
                        onClick={() => {
                          setSheetNotice(null);
                          setSheetModalOpen(true);
                        }}
                        className="inline-flex items-center gap-1.5 font-semibold text-amber-700 hover:underline cursor-pointer"
                      >
                        <AlertCircle className="w-4 h-4 shrink-0" />
                        Live Sheet មិនទាន់ភ្ជាប់ (ចុចភ្ជាប់ Google)
                      </button>
                    </>
                  )
                )}
              </div>

              <div className="flex flex-wrap items-center gap-2.5">
                {!isGuestTeacherMode && (
                  <>
                    <button
                      type="button"
                      onClick={() => setMaxScoreTableOpen(true)}
                      className="inline-flex items-center gap-1.5 h-10 px-3.5 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 transition-colors cursor-pointer whitespace-nowrap"
                    >
                      <Table2 className="w-4 h-4 text-[#142B63]" />
                      តារាងពិន្ទុអតិបរមា
                    </button>

                    <button
                      type="button"
                      onClick={handleCopyCurrentLink}
                      className="inline-flex items-center gap-1.5 h-10 px-3.5 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 transition-colors cursor-pointer whitespace-nowrap"
                    >
                      {copiedLink ? (
                        <>
                          <Check className="w-4 h-4 text-emerald-600" />
                          បានចម្លងលីង
                        </>
                      ) : (
                        <>
                          <Copy className="w-4 h-4" />
                          ចម្លងលីងថ្នាក់នេះ
                        </>
                      )}
                    </button>

                    <button
                      type="button"
                      onClick={() => setQrModalOpen(true)}
                      className="inline-flex items-center gap-1.5 h-10 px-3.5 text-sm font-medium text-[#142B63] bg-white border border-slate-300 rounded-xl hover:bg-slate-50 transition-colors cursor-pointer whitespace-nowrap"
                    >
                      <QrCode className="w-4 h-4" />
                      QR ថ្នាក់នេះ
                    </button>

                    <button
                      type="button"
                      onClick={handleExportExcel}
                      disabled={classStudents.length === 0}
                      className="inline-flex items-center gap-1.5 h-10 px-3.5 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
                    >
                      <Download className="w-4 h-4" />
                      នាំចេញ Excel
                    </button>

                    <button
                      type="button"
                      onClick={() => {
                        setSheetNotice(null);
                        setSheetModalOpen(true);
                      }}
                      disabled={classStudents.length === 0}
                      className="inline-flex items-center gap-1.5 h-10 px-3.5 text-sm font-semibold text-emerald-800 bg-emerald-50 border border-emerald-300 rounded-xl hover:bg-emerald-100 disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
                    >
                      <FileSpreadsheet className="w-4 h-4 text-emerald-700" />
                      បញ្ជូនទៅ Google Sheets
                    </button>

                    {schoolConfig?.spreadsheetUrl && (
                      <a
                        href={schoolConfig.spreadsheetUrl}
                        target="_blank"
                        rel="noopener noreferrer"
                        className="inline-flex items-center gap-1.5 h-10 px-3.5 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 transition-colors whitespace-nowrap"
                      >
                        <ExternalLink className="w-4 h-4 text-slate-500" />
                        បើក Sheet
                      </a>
                    )}

                    {schoolConfig?.spreadsheetId && onPullStudentsFromLinkedSheet && (
                      <button
                        type="button"
                        disabled={pullingStudents || signingIn}
                        onClick={() => void handlePullStudentsFromSheet('merge')}
                        className="inline-flex items-center gap-1.5 h-10 px-3.5 text-sm font-semibold text-emerald-800 bg-white border border-emerald-300 rounded-xl hover:bg-emerald-50 disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
                      >
                        {pullingStudents ? (
                          <Loader2 className="w-4 h-4 animate-spin text-emerald-700" />
                        ) : (
                          <RefreshCw className="w-4 h-4 text-emerald-700" />
                        )}
                        {pullingStudents ? 'កំពុងទាញសិស្ស...' : 'ទាញសិស្សពី Sheet'}
                      </button>
                    )}
                  </>
                )}

                {isGuestScopeAllowed && (
                  <button
                    type="button"
                    onClick={() => setAddModalOpen(true)}
                    className="w-full sm:w-auto inline-flex items-center justify-center gap-2 h-11 px-4 text-sm sm:text-[15px] font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] shadow-xs transition-colors cursor-pointer whitespace-nowrap"
                  >
                    <UserPlus className="w-4 h-4 text-[#FDE68A]" />
                    បន្ថែមសិស្សថ្មី
                  </button>
                )}
              </div>
            </div>
          </div>

          {!isGuestTeacherMode &&
            ((schoolConfig?.spreadsheetId &&
              onPullStudentsFromLinkedSheet &&
              (needsSheetOAuthBanner || hasOnlyBogusStudents)) ||
              pullNotice) && (
              <div
                className={`mx-2.5 sm:mx-0 p-4 rounded-2xl border flex flex-wrap items-center justify-between gap-3 ${
                  pullNotice?.type === 'success'
                    ? 'bg-emerald-50 border-emerald-300 text-emerald-950'
                    : pullNotice?.type === 'error'
                    ? 'bg-rose-50 border-rose-300 text-rose-950'
                    : 'bg-amber-50 border-amber-300 text-amber-950'
                }`}
              >
                <div className="flex items-start gap-3 text-xs sm:text-sm leading-relaxed">
                  <FileSpreadsheet className="w-5 h-5 mt-0.5 shrink-0" />
                  <div>
                    {pullNotice ? (
                      pullNotice.message
                    ) : hasOnlyBogusStudents ? (
                      <>
                        រកឃើញទិន្នន័យមិនមែនជាឈ្មោះសិស្ស — ចុចប៊ូតុងខាងស្តាំដើម្បីជំនួស និងទាញបញ្ជីឈ្មោះសិស្ស (C17:D) និងថ្នាក់ (E17:E) ពី Tab{' '}
                        <strong>«{PREFERRED_STUDENT_SOURCE_TAB}»</strong> ចូលប្រព័ន្ធឥឡូវនេះ។
                      </>
                    ) : (
                      <>
                        បានភ្ជាប់ Google Sheet រួចហើយ — ចុចប៊ូតុងខាងស្តាំដើម្បីទាញបញ្ជីឈ្មោះសិស្ស (C17:D) និងថ្នាក់ (E17:E) ពី Tab{' '}
                        <strong>«{PREFERRED_STUDENT_SOURCE_TAB}»</strong> ចូលប្រព័ន្ធ។
                      </>
                    )}
                  </div>
                </div>
                {schoolConfig?.spreadsheetId && onPullStudentsFromLinkedSheet && (
                  <div className="flex flex-wrap items-center gap-2">
                    {isAdmin && (pullNotice?.extraCount ?? 0) > 0 && (
                      <button
                        type="button"
                        disabled={pullingStudents || signingIn}
                        onClick={() => void handlePullStudentsFromSheet('reconcile')}
                        className="inline-flex items-center gap-2 h-9 px-4 text-xs sm:text-sm font-semibold text-white bg-rose-600 rounded-xl hover:bg-rose-700 disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
                      >
                        {pullingStudents ? (
                          <Loader2 className="w-4 h-4 animate-spin" />
                        ) : (
                          <Trash2 className="w-4 h-4" />
                        )}
                        {`សម្អាតឈ្មោះខុសគ្នា (${pullNotice?.extraCount ?? 0})`}
                      </button>
                    )}
                    {isAdmin && students.length > 0 && (
                      <button
                        type="button"
                        disabled={pullingStudents || signingIn}
                        onClick={() => setReplaceRosterModalOpen(true)}
                        className="inline-flex items-center gap-2 h-9 px-4 text-xs sm:text-sm font-semibold text-amber-950 bg-amber-200 rounded-xl hover:bg-amber-300 disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
                      >
                        <RefreshCw className="w-4 h-4" />
                        សម្អាតទាំងអស់ & ទាញថ្មី (E17:E)
                      </button>
                    )}
                    <button
                      type="button"
                      disabled={pullingStudents || signingIn}
                      onClick={() => void handlePullStudentsFromSheet('merge')}
                      className="inline-flex items-center gap-2 h-9 px-4 text-xs sm:text-sm font-semibold text-white bg-emerald-700 rounded-xl hover:bg-emerald-800 disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
                    >
                      {pullingStudents ? (
                        <Loader2 className="w-4 h-4 animate-spin" />
                      ) : (
                        <FileSpreadsheet className="w-4 h-4" />
                      )}
                      {pullingStudents ? 'កំពុងទាញឈ្មោះសិស្ស...' : 'ទាញសិស្សពី Sheet (C17:D · E17:E)'}
                    </button>
                  </div>
                )}
              </div>
            )}

          {/* Main High-Readability Score Grid */}
          <div className="bg-white border-y sm:border border-slate-200/90 sm:shadow-[0_1px_3px_rgba(15,23,42,0.04)] rounded-none sm:rounded-2xl overflow-hidden">
            <div className="px-3.5 sm:px-5 py-3.5 sm:py-4 border-b border-slate-200/90 bg-slate-50/50 flex flex-wrap items-center justify-between gap-3 sm:gap-4">
              <div className="flex flex-wrap items-center gap-3 flex-1 min-w-0 w-full sm:w-auto">
                <div className="relative w-full sm:w-72">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    placeholder="ស្វែងរកឈ្មោះ ឬអត្តលេខសិស្ស..."
                    className="w-full h-11 pl-10 pr-3.5 text-base bg-white border border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-[#142B63]/20 focus:border-[#142B63]"
                  />
                </div>
              </div>

              <div className="flex flex-wrap items-center gap-3 sm:gap-4">
                <div
                  className="inline-flex items-center p-1 bg-slate-200/70 rounded-xl border border-slate-200"
                  role="group"
                  aria-label="ជ្រើសរើសទំហំអក្សរ"
                >
                  <button
                    type="button"
                    onClick={() => handleChangeTextScale('large')}
                    className={`h-8 px-3 text-sm font-medium rounded-lg transition-colors cursor-pointer whitespace-nowrap ${
                      !isXLarge
                        ? 'bg-white text-[#102454] shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    អក្សរធំ
                  </button>
                  <button
                    type="button"
                    onClick={() => handleChangeTextScale('xlarge')}
                    className={`h-8 px-3 text-sm font-semibold rounded-lg transition-colors cursor-pointer whitespace-nowrap ${
                      isXLarge
                        ? 'bg-white text-[#102454] shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    អក្សរធំណាស់
                  </button>
                </div>

                {classStudents.length > 0 && (
                  <button
                    type="button"
                    disabled={scoreInputsDisabled || anyFilledCount === 0 || clearingAll}
                    onClick={() => setClearAllModalOpen(true)}
                    className="inline-flex items-center gap-1.5 h-10 px-3.5 text-sm font-semibold text-rose-700 bg-rose-50 border border-rose-200 rounded-xl hover:bg-rose-100 disabled:opacity-40 disabled:cursor-not-allowed transition-colors cursor-pointer whitespace-nowrap"
                  >
                    <Eraser className="w-4 h-4 shrink-0" />
                    សម្អាតទាំងអស់
                  </button>
                )}

                <div className="text-sm sm:text-base text-slate-600 whitespace-nowrap">
                  {activeTermLabel} · សិស្សក្នុងថ្នាក់{' '}
                  <span className="font-numeric font-bold text-[#102454]">{classStudents.length}</span>{' '}
                  នាក់
                </div>
              </div>
            </div>

            {loading ? (
              <div className="p-6 space-y-3">
                {Array.from({ length: 6 }).map((_, idx) => (
                  <div key={idx} className="h-12 bg-slate-100 rounded-lg animate-pulse" />
                ))}
              </div>
            ) : classStudents.length === 0 ? (
              <div className="px-6 py-14 text-center space-y-5">
                {populatedClassGroups.length > 0 ? (
                  <>
                    <div className="space-y-2">
                      <h3 className="font-khmer-heading text-lg sm:text-xl font-bold text-slate-900">
                        ថ្នាក់ {formatClassLabel(selectedGrade, selectedSection)} មិនទាន់មានឈ្មោះសិស្សទេ
                      </h3>
                      <p className="text-sm sm:text-base text-slate-600 max-w-xl mx-auto leading-relaxed">
                        មានសិស្សសរុប{' '}
                        <strong className="font-numeric text-[#102454]">
                          {students.length}
                        </strong>{' '}
                        នាក់នៅក្នុងថ្នាក់ផ្សេងទៀត — សូមជ្រើសរើសថ្នាក់ខាងក្រោមដើម្បីបង្ហាញបញ្ជីឈ្មោះសិស្ស៖
                      </p>
                    </div>
                    <div className="flex flex-wrap items-center justify-center gap-2.5 max-w-2xl mx-auto">
                      {populatedClassGroups.map((cls) => (
                        <button
                          key={cls.key}
                          type="button"
                          onClick={() => handleJumpToPopulatedClass(cls)}
                          className="inline-flex items-center gap-2 h-10 px-4 text-sm font-semibold text-[#102454] bg-blue-50/80 border border-blue-200 rounded-xl hover:bg-blue-100 transition-colors cursor-pointer"
                        >
                          <span>ថ្នាក់ {cls.label}</span>
                          <span className="font-numeric text-xs text-[#1E3A8A]">
                            ({cls.students.length} នាក់)
                          </span>
                        </button>
                      ))}
                    </div>
                    <div className="pt-1 flex flex-wrap items-center justify-center gap-3">
                      {!isGuestTeacherMode &&
                        schoolConfig?.spreadsheetId &&
                        onPullStudentsFromLinkedSheet && (
                          <button
                            type="button"
                            disabled={pullingStudents || signingIn}
                            onClick={() => void handlePullStudentsFromSheet()}
                            className="inline-flex items-center gap-2 h-10 px-4 text-sm font-semibold text-white bg-emerald-700 rounded-xl hover:bg-emerald-800 disabled:opacity-50 transition-colors cursor-pointer"
                          >
                            {pullingStudents ? (
                              <Loader2 className="w-4 h-4 animate-spin" />
                            ) : (
                              <FileSpreadsheet className="w-4 h-4" />
                            )}
                            {pullingStudents
                              ? 'កំពុងទាញឈ្មោះសិស្ស...'
                              : 'ទាញឈ្មោះសិស្សពី Sheet ឥឡូវនេះ'}
                          </button>
                        )}
                      <button
                        type="button"
                        onClick={() => setAddModalOpen(true)}
                        className="inline-flex items-center gap-2 h-10 px-4 text-sm font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] transition-colors cursor-pointer"
                      >
                        <UserPlus className="w-4 h-4 text-[#FDE68A]" />
                        បន្ថែមសិស្សក្នុងថ្នាក់ {formatClassLabel(selectedGrade, selectedSection)}
                      </button>
                    </div>
                  </>
                ) : (
                  <>
                    <div className="space-y-2">
                      <h3 className="font-khmer-heading text-lg sm:text-xl font-bold text-slate-900">
                        មិនទាន់មានបញ្ជីឈ្មោះសិស្សក្នុងប្រព័ន្ធនៅឡើយទេ
                      </h3>
                      <p className="text-sm sm:text-base text-slate-600 max-w-lg mx-auto leading-relaxed">
                        {isGuestTeacherMode
                          ? 'រដ្ឋបាលសាលាមិនទាន់បានទាញបញ្ជីឈ្មោះសិស្សចូលប្រព័ន្ធនៅឡើយទេ។ លោកគ្រូ អ្នកគ្រូក៏អាចបន្ថែមឈ្មោះសិស្សដោយផ្ទាល់នៅទីនេះបានដែរ។'
                          : schoolConfig?.spreadsheetId
                          ? `បានភ្ជាប់ Google Sheet "${schoolConfig.spreadsheetTitle || 'សាលារៀន'}" រួចហើយ — ចុចប៊ូតុងខាងក្រោមដើម្បីទាញបញ្ជីឈ្មោះសិស្សពី Tab «${PREFERRED_STUDENT_SOURCE_TAB}» ចូលប្រព័ន្ធភ្លាមៗ។`
                          : 'សូមទាញបញ្ជីឈ្មោះសិស្សពី Google Sheet ដែលបានភ្ជាប់ ឬនាំចូលពី Excel ឬបន្ថែមសិស្សថ្មីនៅទីនេះ។'}
                      </p>
                    </div>
                    {pullNotice && (
                      <div
                        className={`max-w-lg mx-auto px-4 py-2.5 rounded-xl text-xs sm:text-sm border ${
                          pullNotice.type === 'success'
                            ? 'bg-emerald-50 border-emerald-200 text-emerald-800'
                            : pullNotice.type === 'error'
                            ? 'bg-rose-50 border-rose-200 text-rose-800'
                            : 'bg-amber-50 border-amber-200 text-amber-900'
                        }`}
                      >
                        {pullNotice.message}
                      </div>
                    )}
                    <div className="flex flex-wrap items-center justify-center gap-3">
                      {!isGuestTeacherMode &&
                        schoolConfig?.spreadsheetId &&
                        onPullStudentsFromLinkedSheet && (
                          <button
                            type="button"
                            disabled={pullingStudents || signingIn}
                            onClick={() => void handlePullStudentsFromSheet()}
                            className="inline-flex items-center gap-2 h-11 px-5 text-sm sm:text-base font-semibold text-white bg-emerald-700 rounded-xl hover:bg-emerald-800 disabled:opacity-50 transition-colors cursor-pointer"
                          >
                            {pullingStudents ? (
                              <Loader2 className="w-5 h-5 animate-spin" />
                            ) : (
                              <FileSpreadsheet className="w-5 h-5" />
                            )}
                            {pullingStudents
                              ? 'កំពុងទាញឈ្មោះសិស្ស...'
                              : 'ទាញឈ្មោះសិស្សពី Google Sheet ឥឡូវនេះ'}
                          </button>
                        )}
                      {onOpenSheetsTab && (
                        <button
                          type="button"
                          onClick={onOpenSheetsTab}
                          className="inline-flex items-center gap-2 h-11 px-5 text-sm sm:text-base font-semibold text-[#142B63] bg-emerald-50 border border-emerald-300 rounded-xl hover:bg-emerald-100 transition-colors cursor-pointer"
                        >
                          <FileSpreadsheet className="w-5 h-5 text-emerald-700" />
                          គ្រប់គ្រង Google Sheet
                        </button>
                      )}
                      <button
                        type="button"
                        onClick={() => setAddModalOpen(true)}
                        className="inline-flex items-center gap-2 h-11 px-5 text-sm sm:text-base font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] transition-colors cursor-pointer"
                      >
                        <UserPlus className="w-5 h-5 text-[#FDE68A]" />
                        បន្ថែមសិស្សក្នុងថ្នាក់ {formatClassLabel(selectedGrade, selectedSection)}
                      </button>
                      {onOpenStudentsTab && (
                        <button
                          type="button"
                          onClick={onOpenStudentsTab}
                          className="inline-flex items-center gap-2 h-11 px-5 text-sm sm:text-base font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 transition-colors cursor-pointer"
                        >
                          នាំចូលឈ្មោះសិស្សពី Excel
                        </button>
                      )}
                    </div>
                  </>
                )}
              </div>
            ) : (
          <>
            {/* Mobile Full-Screen Touch List (iOS & Android, Zero Horizontal Scroll) */}
            <div className="md:hidden divide-y divide-slate-200">
              {filteredStudents.map((student, index) => {
                const scoreVal = getDisplayScore(student.id);
                const existingRec = classScoresMap.get(student.id);
                const status =
                  rowStatus[student.id] ??
                  (existingRec && existingRec.score !== null ? 'saved' : 'idle');
                const errMsg = rowError[student.id];
                const hasRowData = Boolean(
                  scoreVal.trim() !== '' ||
                    (existingRec && (existingRec.score !== null || (existingRec.note ?? '') !== ''))
                );

                return (
                  <div
                    key={student.id}
                    className="px-3.5 py-3.5 even:bg-slate-50/70 focus-within:bg-blue-50/50 transition-colors"
                  >
                    <div className="flex items-center justify-between gap-3">
                      <div className="min-w-0 flex-1 space-y-1">
                        <div className="flex items-baseline gap-2 min-w-0">
                          <span className="font-numeric font-semibold text-slate-500 text-sm shrink-0">
                            {index + 1}.
                          </span>
                          <span
                            className={`font-khmer font-medium text-slate-900 leading-relaxed break-words ${
                              isXLarge ? 'text-[21px]' : 'text-[18px]'
                            }`}
                          >
                            {student.fullName}
                          </span>
                        </div>
                        <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 pl-6 text-xs text-slate-600 font-khmer">
                          <span>{student.gender}</span>
                          {student.studentCode && (
                            <>
                              <span aria-hidden="true" className="text-slate-300">
                                ·
                              </span>
                              <span className="font-numeric">{student.studentCode}</span>
                            </>
                          )}
                          <span aria-hidden="true" className="text-slate-300">
                            ·
                          </span>
                          {status === 'saving' && (
                            <span className="inline-flex items-center gap-1 font-medium text-amber-700">
                              <Loader2 className="w-3 h-3 animate-spin" />
                              កំពុងរក្សាទុក
                            </span>
                          )}
                          {status === 'saved' && (
                            <span className="inline-flex items-center gap-1 font-medium text-emerald-700">
                              <Check className="w-3 h-3" />
                              រក្សាទុកហើយ
                            </span>
                          )}
                          {status === 'error' && (
                            <span className="inline-flex items-center gap-1 font-medium text-rose-700">
                              <AlertCircle className="w-3 h-3" />
                              កំហុស
                            </span>
                          )}
                          {status === 'idle' && (
                            <span className="text-slate-500">មិនទាន់បញ្ចូល</span>
                          )}
                        </div>
                      </div>

                      <div className="shrink-0 flex flex-col items-end">
                        <input
                          ref={(el) => {
                            mobileScoreInputRefs.current[student.id] = el;
                          }}
                          type="number"
                          inputMode="decimal"
                          enterKeyHint="next"
                          step="any"
                          min={0}
                          max={maxScore}
                          disabled={scoreInputsDisabled}
                          value={scoreVal}
                          onChange={(e) => handleScoreChange(student.id, e.target.value)}
                          onKeyDown={(e) => handleScoreKeyDown(e, student.id, index)}
                          onBlur={() => {
                            if (dirtyFlags.current[student.id]) {
                              void commitRow(student.id, scoreVal);
                            }
                          }}
                          placeholder={`/${maxScore}`}
                          aria-label={`ពិន្ទុរបស់ ${student.fullName}`}
                          className={`px-3 text-right font-numeric font-bold rounded-xl border-2 bg-white focus:outline-none focus:ring-4 transition-colors disabled:bg-slate-100 disabled:text-slate-500 disabled:cursor-not-allowed ${
                            isXLarge ? 'w-28 h-14 text-2xl' : 'w-24 h-12 text-xl'
                          } ${
                            errMsg
                              ? 'border-rose-400 text-rose-700 focus:ring-rose-200 focus:border-rose-500'
                              : 'border-slate-300 text-slate-900 focus:ring-[#1E3A8A]/15 focus:border-[#1E3A8A]'
                          }`}
                        />
                        {errMsg && (
                          <span className="text-xs font-medium text-rose-700 mt-1 text-right max-w-[135px]">
                            {errMsg}
                          </span>
                        )}
                      </div>
                    </div>

                    {hasRowData && !scoreInputsDisabled && (
                      <div className="mt-2 pl-6 flex justify-end">
                        <button
                          type="button"
                          disabled={status === 'saving'}
                          onClick={() => void handleClearRow(student.id)}
                          aria-label={`សម្អាតពិន្ទុរបស់ ${student.fullName}`}
                          className="inline-flex items-center justify-center gap-1 h-9 px-3 text-sm font-medium text-rose-700 bg-rose-50 border border-rose-200 rounded-lg active:bg-rose-100 disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
                        >
                          <Eraser className="w-4 h-4 shrink-0" />
                          សម្អាត
                        </button>
                      </div>
                    )}
                  </div>
                );
              })}
            </div>

            {/* Desktop & Tablet Table */}
            <div className="hidden md:block overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr
                    className={`bg-slate-50 border-b border-slate-200 font-bold text-[#102454] ${
                      isXLarge ? 'text-base' : 'text-sm sm:text-[15px]'
                    }`}
                  >
                    <th className="py-3.5 pl-5 pr-3 w-14 text-center">ល.រ</th>
                    <th className="py-3.5 px-3 min-w-[220px]">គោត្តនាម និងនាម</th>
                    <th className="py-3.5 px-3 w-24">ភេទ</th>
                    <th className="py-3.5 px-3 w-40 hidden lg:table-cell">ថ្ងៃខែឆ្នាំកំណើត</th>
                    <th className="py-3.5 px-3 w-40 text-right">
                      ពិន្ទុ (/{maxScore})
                    </th>
                    <th className="py-3.5 px-3 w-40 text-right">ស្ថានភាព</th>
                    <th className="py-3.5 pl-2 pr-5 w-28 text-right">សម្អាត</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200/80">
                  {filteredStudents.map((student, index) => {
                    const scoreVal = getDisplayScore(student.id);
                    const existingRec = classScoresMap.get(student.id);
                    const status = rowStatus[student.id] ?? (existingRec && existingRec.score !== null ? 'saved' : 'idle');
                    const errMsg = rowError[student.id];
                    const hasRowData = Boolean(
                      scoreVal.trim() !== '' ||
                        (existingRec && (existingRec.score !== null || (existingRec.note ?? '') !== ''))
                    );

                    return (
                      <tr
                        key={student.id}
                        className="even:bg-slate-50/60 hover:bg-blue-50/40 focus-within:bg-blue-50/80 transition-colors"
                      >
                        <td
                          className={`py-3.5 pl-5 pr-3 text-center font-numeric font-semibold text-slate-600 ${
                            isXLarge ? 'text-lg' : 'text-base'
                          }`}
                        >
                          {index + 1}
                        </td>
                        <td className="py-3.5 px-3">
                          <div
                            className={`font-khmer font-medium text-slate-900 leading-relaxed ${
                              isXLarge ? 'text-xl sm:text-[22px]' : 'text-[17px] sm:text-lg'
                            }`}
                          >
                            {student.fullName}
                          </div>
                          {student.studentCode && (
                            <div
                              className={`font-numeric text-slate-500 ${
                                isXLarge ? 'text-sm' : 'text-xs sm:text-sm'
                              }`}
                            >
                              {student.studentCode}
                            </div>
                          )}
                        </td>
                        <td
                          className={`font-khmer py-3.5 px-3 text-slate-800 whitespace-nowrap ${
                            isXLarge ? 'text-lg' : 'text-base'
                          }`}
                        >
                          {student.gender}
                        </td>
                        <td
                          className={`py-3.5 px-3 font-numeric text-slate-700 hidden lg:table-cell whitespace-nowrap ${
                            isXLarge ? 'text-base sm:text-lg' : 'text-sm sm:text-base'
                          }`}
                        >
                          {student.dob || '—'}
                        </td>
                        <td className="py-3.5 px-3">
                          <div className="flex flex-col items-end">
                            <input
                              ref={(el) => {
                                desktopScoreInputRefs.current[student.id] = el;
                              }}
                              type="number"
                              inputMode="decimal"
                              step="any"
                              min={0}
                              max={maxScore}
                              disabled={scoreInputsDisabled}
                              value={scoreVal}
                              onChange={(e) => handleScoreChange(student.id, e.target.value)}
                              onKeyDown={(e) => handleScoreKeyDown(e, student.id, index)}
                              onBlur={() => {
                                if (dirtyFlags.current[student.id]) {
                                  void commitRow(student.id, scoreVal);
                                }
                              }}
                              placeholder="0.0"
                              aria-label={`ពិន្ទុរបស់ ${student.fullName}`}
                              className={`px-3.5 text-right font-numeric font-bold rounded-lg border-2 bg-white focus:outline-none focus:ring-4 transition-colors disabled:bg-slate-100 disabled:text-slate-500 disabled:cursor-not-allowed ${
                                isXLarge
                                  ? 'w-36 sm:w-40 h-14 text-2xl'
                                  : 'w-32 sm:w-36 h-12 text-xl'
                              } ${
                                errMsg
                                  ? 'border-rose-400 text-rose-700 focus:ring-rose-200 focus:border-rose-500'
                                  : 'border-slate-300 text-slate-900 focus:ring-[#1E3A8A]/15 focus:border-[#1E3A8A]'
                              }`}
                            />
                            {errMsg && (
                              <span className="text-sm font-medium text-rose-700 mt-1">{errMsg}</span>
                            )}
                          </div>
                        </td>
                        <td className="py-3.5 px-3 text-right whitespace-nowrap">
                          {status === 'saving' && (
                            <span
                              className={`inline-flex items-center gap-1.5 font-semibold text-amber-700 ${
                                isXLarge ? 'text-base' : 'text-sm sm:text-[15px]'
                              }`}
                            >
                              <Loader2 className="w-4 h-4 animate-spin" />
                              កំពុងរក្សាទុក
                            </span>
                          )}
                          {status === 'saved' && (
                            <span
                              className={`inline-flex items-center gap-1.5 font-semibold text-emerald-700 ${
                                isXLarge ? 'text-base' : 'text-sm sm:text-[15px]'
                              }`}
                            >
                              <Check className="w-4 h-4" />
                              រក្សាទុកហើយ
                            </span>
                          )}
                          {status === 'error' && (
                            <span
                              className={`inline-flex items-center gap-1.5 font-semibold text-rose-700 ${
                                isXLarge ? 'text-base' : 'text-sm sm:text-[15px]'
                              }`}
                            >
                              <AlertCircle className="w-4 h-4" />
                              កំហុស
                            </span>
                          )}
                          {status === 'idle' && (
                            <span
                              className={`font-medium text-slate-500 ${
                                isXLarge ? 'text-base' : 'text-sm sm:text-[15px]'
                              }`}
                            >
                              មិនទាន់បញ្ចូល
                            </span>
                          )}
                        </td>
                        <td className="py-3.5 pl-2 pr-5 text-right whitespace-nowrap">
                          <button
                            type="button"
                            disabled={scoreInputsDisabled || !hasRowData || status === 'saving'}
                            onClick={() => void handleClearRow(student.id)}
                            aria-label={`សម្អាតពិន្ទុរបស់ ${student.fullName}`}
                            title="សម្អាតពិន្ទុ និងកំណត់សម្គាល់ជួរនេះ"
                            className={`inline-flex items-center gap-1.5 px-2.5 rounded-lg border font-medium transition-colors cursor-pointer disabled:opacity-30 disabled:cursor-not-allowed ${
                              isXLarge ? 'h-11 text-base' : 'h-9 text-sm'
                            } ${
                              hasRowData && !scoreInputsDisabled
                                ? 'text-rose-700 bg-rose-50/80 border-rose-200 hover:bg-rose-100'
                                : 'text-slate-400 bg-slate-50 border-slate-200'
                            }`}
                          >
                            <Eraser className="w-4 h-4 shrink-0" />
                            សម្អាត
                          </button>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </>
        )}
      </div>

      <StudentModal
        open={addModalOpen}
        mode="create"
        defaultGrade={selectedGrade}
        defaultSection={selectedSection}
        lockClass={isGuestTeacherMode}
        onClose={() => setAddModalOpen(false)}
        onSubmit={handleCreateStudent}
      />

      {!isGuestTeacherMode && (
        <MaxScoreTableModal
          open={maxScoreTableOpen}
          highlightGrade={selectedGrade}
          highlightSubject={selectedSubject}
          onClose={() => setMaxScoreTableOpen(false)}
        />
      )}

      {/* Google Sheets Sync Confirmation Modal */}
      {sheetModalOpen && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-[2px] p-4"
          role="dialog"
          aria-modal="true"
          aria-labelledby="teacher-sheet-sync-title"
        >
          <div className="bg-white border border-slate-200 rounded-2xl max-w-md w-full p-6 space-y-5 shadow-2xl">
            <div className="flex items-start justify-between gap-3">
              <div className="space-y-1">
                <h3
                  id="teacher-sheet-sync-title"
                  className="text-base font-semibold text-slate-900"
                >
                  បញ្ជូនពិន្ទុទៅ Google Sheets
                </h3>
                <p className="text-xs text-slate-500">
                  ថ្នាក់ {formatClassLabel(selectedGrade, selectedSection)} · {activeTermLabel}
                </p>
              </div>
              <button
                type="button"
                disabled={syncingSheet}
                onClick={() => setSheetModalOpen(false)}
                className="text-slate-400 hover:text-slate-700 cursor-pointer"
                aria-label="បិទ"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {!schoolConfig?.spreadsheetId && !hasValidWebhook ? (
              <div className="space-y-4">
                <div className="p-4 rounded-lg bg-amber-50 border border-amber-200 text-xs text-amber-900 leading-relaxed">
                  សាលារៀនមិនទាន់បានបង្កើត ឬភ្ជាប់ឯកសារ Google Sheet នៅឡើយទេ។ សូមចូលទៅកាន់ម៉ឺនុយ "ផ្ទុកក្នុង Google Sheets" ដើម្បីបង្កើត ឬភ្ជាប់ឯកសារជាមុនសិន។
                </div>
                <div className="flex items-center justify-end gap-2">
                  <button
                    type="button"
                    onClick={() => setSheetModalOpen(false)}
                    className="h-9 px-4 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
                  >
                    បិទ
                  </button>
                  {onOpenSheetsTab && (
                    <button
                      type="button"
                      onClick={() => {
                        setSheetModalOpen(false);
                        onOpenSheetsTab();
                      }}
                      className="h-9 px-4 text-xs font-semibold text-white bg-[#1E3A8A] rounded-lg hover:bg-[#172554] cursor-pointer"
                    >
                      ទៅកាន់ការភ្ជាប់ Google Sheets
                    </button>
                  )}
                </div>
              </div>
            ) : !googleAccessToken && !hasValidWebhook ? (
              <div className="space-y-4">
                <p className="text-sm text-slate-700 leading-relaxed">
                  ដើម្បីបញ្ជូនពិន្ទុដោយស្វ័យប្រវត្តិចូលទៅក្នុង Google Sheet{' '}
                  <strong className="text-slate-900">
                    "{schoolConfig?.spreadsheetTitle || schoolConfig?.spreadsheetId}"
                  </strong>{' '}
                  សូមចុចភ្ជាប់សិទ្ធិគណនី Google Sheets ជាមុនសិន។
                </p>

                {sheetModalError && (
                  <div className="p-3 rounded-lg bg-rose-50 border border-rose-200 text-xs text-rose-800 leading-relaxed">
                    {sheetModalError}
                  </div>
                )}

                <button
                  type="button"
                  disabled={signingIn}
                  onClick={async () => {
                    setSheetModalError(null);
                    try {
                      const token = await onConnectGoogleSheets();
                      if (!token) {
                        setSheetModalError(
                          'ផ្ទាំងអនុញ្ញាត Google ត្រូវបានបិទ ឬមិនទាន់អនុញ្ញាត។ ប្រសិនបើវាលោតទៅផ្ទាំង Google Account សូមបិទ VPN Extension ឬបើកកម្មវិធីក្នុងផ្ទាំង Chrome ថ្មី (Incognito) រួចសាកល្បងម្តងទៀត។'
                        );
                      }
                    } catch (err) {
                      setSheetModalError(
                        err instanceof Error ? err.message : 'មិនអាចភ្ជាប់គណនី Google បានទេ។'
                      );
                    }
                  }}
                  className="w-full inline-flex items-center justify-center gap-2.5 h-11 px-4 text-sm font-medium text-slate-800 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 shadow-xs transition-colors cursor-pointer"
                >
                  <svg className="w-4 h-4 shrink-0" viewBox="0 0 24 24" aria-hidden="true">
                    <path
                      fill="#4285F4"
                      d="M22.56 12.25c0-.78-.07-1.53-.2-2.25H12v4.26h5.92c-.26 1.37-1.04 2.53-2.21 3.31v2.77h3.57c2.08-1.92 3.28-4.74 3.28-8.09z"
                    />
                    <path
                      fill="#34A853"
                      d="M12 23c2.97 0 5.46-.98 7.28-2.66l-3.57-2.77c-.98.66-2.23 1.06-3.71 1.06-2.86 0-5.29-1.93-6.16-4.53H2.18v2.84C3.99 20.53 7.7 23 12 23z"
                    />
                    <path
                      fill="#FBBC05"
                      d="M5.84 14.09c-.22-.66-.35-1.36-.35-2.09s.13-1.43.35-2.09V7.07H2.18C1.43 8.55 1 10.22 1 12s.43 3.45 1.18 4.93l2.85-2.22.81-.62z"
                    />
                    <path
                      fill="#EA4335"
                      d="M12 5.38c1.62 0 3.06.56 4.21 1.64l3.15-3.15C17.45 2.09 14.97 1 12 1 7.7 1 3.99 3.47 2.18 7.07l3.66 2.84c.87-2.6 3.3-4.53 6.16-4.53z"
                    />
                  </svg>
                  {signingIn ? 'កំពុងភ្ជាប់គណនី Google...' : 'ភ្ជាប់គណនី Google Sheets'}
                </button>

                <div className="pt-3 border-t border-slate-100 space-y-2">
                  <p className="text-xs text-slate-500 leading-relaxed">
                    ឬចម្លងតារាងពិន្ទុថ្នាក់នេះ រួចបើក Google Sheet ហើយចុច Paste (Ctrl+V) ក្នុងក្រឡា A1 ភ្លាមៗដោយមិនចាំបាច់ភ្ជាប់គណនី៖
                  </p>
                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={async () => {
                        const tsv = buildClassScoreTsv({
                          grade: selectedGrade,
                          section: selectedSection,
                          students: classStudents,
                          scoresByDocId,
                          teacherAssignmentsByDocId,
                          termId: selectedTerm,
                          schoolName: activeSchoolName,
                        });
                        const ok = await copyTextToClipboard(tsv);
                        if (ok) {
                          setCopiedSheetTsv(true);
                          setTimeout(() => setCopiedSheetTsv(false), 3000);
                        }
                      }}
                      className="flex-1 inline-flex items-center justify-center gap-1.5 h-10 px-3 text-xs font-semibold text-white bg-[#1E3A8A] rounded-lg hover:bg-[#172554] transition-colors cursor-pointer whitespace-nowrap"
                    >
                      {copiedSheetTsv ? (
                        <>
                          <Check className="w-4 h-4" />
                          បានចម្លងតារាងហើយ! ទៅ Paste ក្នុង Sheet
                        </>
                      ) : (
                        <>
                          <Copy className="w-4 h-4" />
                          ចម្លងតារាង Paste ចូល Sheet
                        </>
                      )}
                    </button>
                    {schoolConfig?.spreadsheetUrl && (
                      <a
                        href={schoolConfig.spreadsheetUrl}
                        target="_blank"
                        rel="noopener noreferrer"
                        className="inline-flex items-center gap-1.5 h-10 px-3 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap"
                      >
                        <ExternalLink className="w-3.5 h-3.5" />
                        បើក Sheet
                      </a>
                    )}
                  </div>
                </div>

                <div className="flex justify-end">
                  <button
                    type="button"
                    onClick={() => {
                      setSheetModalError(null);
                      setSheetModalOpen(false);
                    }}
                    className="h-9 px-4 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
                  >
                    បោះបង់
                  </button>
                </div>
              </div>
            ) : (
              <div className="space-y-4">
                <div className="p-4 rounded-lg bg-slate-50 border border-slate-200 space-y-1.5 text-xs text-slate-700">
                  <div>
                    ឯកសារគោល៖{' '}
                    <strong className="text-slate-900">
                      {schoolConfig?.spreadsheetTitle ||
                        schoolConfig?.spreadsheetId ||
                        'Google Sheet (Apps Script Live)'}
                    </strong>
                  </div>
                  <div>
                    {effectiveSheetSyncMode === 'month_tabs' ? (
                      <>
                        Tab ខែគោលដៅ៖{' '}
                        <strong className="font-numeric text-slate-900">
                          {mappedMonthTabTitle || `${activeTermLabel} (ផ្គូផ្គងស្វ័យប្រវត្តិ)`}
                        </strong>
                      </>
                    ) : (
                      <>
                        សន្លឹកថ្នាក់៖{' '}
                        <strong className="font-numeric text-slate-900">{classTabTitle}</strong>
                      </>
                    )}
                  </div>
                  <div className="font-numeric">
                    មុខវិជ្ជាបច្ចុប្បន្ន ({activeSubject.name})៖ បានបំពេញ {stats.scoredCount}/{stats.total} សិស្ស
                  </div>
                  <div className="text-slate-500 pt-1">
                    {effectiveSheetSyncMode === 'month_tabs'
                      ? `ប្រព័ន្ធនឹងបំពេញតែពិន្ទុថ្នាក់ ${formatClassLabel(
                          selectedGrade,
                          selectedSection
                        )} ចូលក្រឡាមុខវិជ្ជាក្នុង Tab ខែគោលដៅ ដោយរក្សាឈ្មោះសិស្ស និងរូបមន្តដើមក្នុង Google Sheet ទាំងស្រុង។`
                      : `តារាងពិន្ទុទាំង ២០ មុខវិជ្ជា រួមទាំងផ្នែកផ្សេងៗនៃកម្រិតថ្នាក់នេះ នឹងត្រូវរក្សាទុកក្នុងសន្លឹក "${classTabTitle}" តែមួយ ដោយខែនីមួយៗលោតបន្តគ្នាមកខាងក្រោម។`}
                  </div>
                </div>

                {!googleAccessToken && hasValidWebhook && liveSyncState?.status === 'error' && (
                  <div className="p-3.5 rounded-lg bg-rose-50 border border-rose-200 space-y-2.5 text-xs text-rose-900">
                    <div className="font-semibold text-rose-800">
                      {liveSyncState.error ||
                        'តំណលីង Apps Script បច្ចុប្បន្នមិនទាន់អាចបញ្ជូន Live បានទេ — សូមភ្ជាប់គណនី Google ផ្ទាល់ជំនួសវិញ៖'}
                    </div>
                    <button
                      type="button"
                      disabled={signingIn || syncingSheet}
                      onClick={async () => {
                        setSheetModalError(null);
                        try {
                          const token = await onConnectGoogleSheets();
                          if (!token) {
                            setSheetModalError(
                              'ផ្ទាំងអនុញ្ញាត Google ត្រូវបានបិទ ឬមិនទាន់អនុញ្ញាត។'
                            );
                          }
                        } catch (err) {
                          setSheetModalError(
                            err instanceof Error ? err.message : 'មិនអាចភ្ជាប់គណនី Google បានទេ។'
                          );
                        }
                      }}
                      className="w-full inline-flex items-center justify-center gap-2 h-9 px-3 text-xs font-semibold text-emerald-900 bg-white border border-emerald-300 rounded-lg hover:bg-emerald-50 cursor-pointer"
                    >
                      {signingIn ? (
                        <Loader2 className="w-3.5 h-3.5 animate-spin" />
                      ) : (
                        <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
                      )}
                      ភ្ជាប់គណនី Google Sheets ផ្ទាល់
                    </button>
                    {sheetModalError && (
                      <p className="text-rose-700">{sheetModalError}</p>
                    )}
                  </div>
                )}

                {hasSavingRows && (
                  <p className="text-xs text-amber-700">
                    កំពុងរក្សាទុកពិន្ទុចុងក្រោយ សូមរង់ចាំមួយភ្លែតមុនពេលបញ្ជូន...
                  </p>
                )}

                <div className="flex items-center justify-end gap-2.5">
                  <button
                    type="button"
                    disabled={syncingSheet}
                    onClick={() => setSheetModalOpen(false)}
                    className="h-9 px-4 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
                  >
                    បោះបង់
                  </button>
                  <button
                    type="button"
                    disabled={syncingSheet || hasSavingRows}
                    onClick={handleConfirmSyncToSheet}
                    className="inline-flex items-center gap-2 h-9 px-4 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 disabled:opacity-60 cursor-pointer"
                  >
                    {syncingSheet ? (
                      <Loader2 className="w-3.5 h-3.5 animate-spin" />
                    ) : (
                      <UploadCloud className="w-3.5 h-3.5" />
                    )}
                    បញ្ជាក់បញ្ជូនទៅ Google Sheet
                  </button>
                </div>
              </div>
            )}
          </div>
        </div>
      )}

      {/* Clear All Scores Confirmation Modal */}
      {clearAllModalOpen && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-[2px] p-4"
          role="dialog"
          aria-modal="true"
          aria-labelledby="clear-all-scores-title"
        >
          <div className="bg-white border border-slate-200 rounded-2xl max-w-md w-full p-6 space-y-5 shadow-2xl">
            <div className="flex items-start justify-between gap-3">
              <div className="space-y-1">
                <h3
                  id="clear-all-scores-title"
                  className="text-base font-semibold text-rose-800"
                >
                  បញ្ជាក់ការសម្អាតពិន្ទុទាំងអស់
                </h3>
                <p className="text-xs text-slate-500">
                  {activeSubject.name} · ថ្នាក់ {formatClassLabel(selectedGrade, selectedSection)} · {activeTermLabel}
                </p>
              </div>
              <button
                type="button"
                disabled={clearingAll}
                onClick={() => setClearAllModalOpen(false)}
                className="text-slate-400 hover:text-slate-700 cursor-pointer"
                aria-label="បិទ"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-4 rounded-lg bg-rose-50 border border-rose-200 space-y-1.5 text-sm text-rose-900 leading-relaxed">
              <div>
                តើអ្នកពិតជាចង់សម្អាតពិន្ទុរបស់សិស្ស{' '}
                <strong className="font-numeric">{anyFilledCount}</strong> នាក់ក្នុងថ្នាក់នេះមែនទេ?
              </div>
              <div className="text-xs text-rose-700">
                ទិន្នន័យពិន្ទុមុខវិជ្ជា «{activeSubject.name}» ក្នុងខែនេះនឹងត្រូវលុបចេញទាំងក្នុងប្រព័ន្ធ និងក្នុង Google Sheet ដោយស្វ័យប្រវត្តិ (មិនប៉ះពាល់ឈ្មោះសិស្ស ឬមុខវិជ្ជាផ្សេងទេ)។
              </div>
            </div>

            <div className="flex items-center justify-end gap-2.5">
              <button
                type="button"
                disabled={clearingAll}
                onClick={() => setClearAllModalOpen(false)}
                className="h-10 px-4 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
              >
                បោះបង់
              </button>
              <button
                type="button"
                disabled={clearingAll}
                onClick={() => void handleConfirmClearAll()}
                className="inline-flex items-center gap-2 h-10 px-4 text-sm font-semibold text-white bg-rose-600 rounded-lg hover:bg-rose-700 disabled:opacity-60 cursor-pointer"
              >
                {clearingAll ? (
                  <Loader2 className="w-4 h-4 animate-spin" />
                ) : (
                  <Eraser className="w-4 h-4" />
                )}
                បញ្ជាក់សម្អាតទាំងអស់
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Clear & Re-Pull Roster From Sheet Confirmation Modal */}
      {replaceRosterModalOpen && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-[2px] p-4"
          role="dialog"
          aria-modal="true"
          aria-labelledby="replace-roster-title"
        >
          <div className="bg-white border border-slate-200 rounded-2xl max-w-md w-full p-6 space-y-5 shadow-2xl">
            <div className="flex items-start justify-between gap-3">
              <div className="space-y-1">
                <h3
                  id="replace-roster-title"
                  className="text-base font-semibold text-[#102454]"
                >
                  សម្អាតឈ្មោះសិស្សចាស់ទាំងអស់ និងទាញថ្មីពី Google Sheet
                </h3>
                <p className="text-xs text-slate-500">
                  ចាប់យកឈ្មោះសិស្សពីជួរ C17:D និងថ្នាក់ពីជួរ E17:E
                </p>
              </div>
              <button
                type="button"
                disabled={pullingStudents}
                onClick={() => setReplaceRosterModalOpen(false)}
                className="text-slate-400 hover:text-slate-700 cursor-pointer"
                aria-label="បិទ"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-4 rounded-lg bg-amber-50 border border-amber-200 space-y-1.5 text-sm text-amber-950 leading-relaxed">
              <div>
                ប្រព័ន្ធនឹងលុបបញ្ជីឈ្មោះសិស្សចាស់ទាំង{' '}
                <strong className="font-numeric">{students.length}</strong> នាក់ចេញជាមុន រួចទាញឈ្មោះសិស្ស (<strong>C17:D</strong>) និងថ្នាក់រៀន (<strong>E17:E</strong>) ថ្មីទាំងអស់ពី Google Sheet មកជំនួស។
              </div>
              <div className="text-xs text-amber-800">
                ប្រសិនបើ Sheet មិនទាន់អានបាន ឬទទេ ប្រព័ន្ធនឹងមិនលុបទិន្នន័យចាស់ឡើយ។
              </div>
            </div>

            <div className="flex items-center justify-end gap-2.5">
              <button
                type="button"
                disabled={pullingStudents}
                onClick={() => setReplaceRosterModalOpen(false)}
                className="h-10 px-4 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
              >
                បោះបង់
              </button>
              <button
                type="button"
                disabled={pullingStudents}
                onClick={() => void handlePullStudentsFromSheet('replace')}
                className="inline-flex items-center gap-2 h-10 px-4 text-sm font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 disabled:opacity-60 cursor-pointer"
              >
                {pullingStudents ? (
                  <Loader2 className="w-4 h-4 animate-spin" />
                ) : (
                  <RefreshCw className="w-4 h-4" />
                )}
                {pullingStudents ? 'កំពុងសម្អាត & ទាញថ្មី...' : 'បញ្ជាក់សម្អាត & ទាញថ្មី'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Clear All Students Roster Confirmation Modal */}
      {clearRosterModalOpen && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-[2px] p-4"
          role="dialog"
          aria-modal="true"
          aria-labelledby="clear-roster-title"
        >
          <div className="bg-white border border-slate-200 rounded-2xl max-w-md w-full p-6 space-y-5 shadow-2xl">
            <div className="flex items-start justify-between gap-3">
              <div className="space-y-1">
                <h3
                  id="clear-roster-title"
                  className="text-base font-semibold text-rose-800"
                >
                  បញ្ជាក់ការសម្អាតបញ្ជីឈ្មោះសិស្សទាំងអស់
                </h3>
                <p className="text-xs text-slate-500">
                  លុបឈ្មោះសិស្ស និងថ្នាក់រៀនចាស់ទាំងអស់ចេញពីប្រព័ន្ធ
                </p>
              </div>
              <button
                type="button"
                disabled={clearingRoster}
                onClick={() => setClearRosterModalOpen(false)}
                className="text-slate-400 hover:text-slate-700 cursor-pointer"
                aria-label="បិទ"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-4 rounded-lg bg-rose-50 border border-rose-200 space-y-1.5 text-sm text-rose-900 leading-relaxed">
              <div>
                តើអ្នកពិតជាចង់លុបសិស្សទាំង{' '}
                <strong className="font-numeric">{students.length}</strong> នាក់ចេញពីប្រព័ន្ធមែនទេ?
              </div>
              <div className="text-xs text-rose-700">
                បន្ទាប់ពីសម្អាតរួច អ្នកអាចចុច «ទាញឈ្មោះសិស្សពី Google Sheet» ដើម្បីចាប់យកឈ្មោះពី C17:D និងថ្នាក់ពី E17:E ម្តងទៀត។
              </div>
            </div>

            <div className="flex items-center justify-end gap-2.5">
              <button
                type="button"
                disabled={clearingRoster}
                onClick={() => setClearRosterModalOpen(false)}
                className="h-10 px-4 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
              >
                បោះបង់
              </button>
              <button
                type="button"
                disabled={clearingRoster}
                onClick={() => void handleConfirmClearAllStudents()}
                className="inline-flex items-center gap-2 h-10 px-4 text-sm font-semibold text-white bg-rose-600 rounded-lg hover:bg-rose-700 disabled:opacity-60 cursor-pointer"
              >
                {clearingRoster ? (
                  <Loader2 className="w-4 h-4 animate-spin" />
                ) : (
                  <Trash2 className="w-4 h-4" />
                )}
                {clearingRoster ? 'កំពុងសម្អាត...' : 'បញ្ជាក់សម្អាតទាំងអស់'}
              </button>
            </div>
          </div>
        </div>
      )}

      <TeacherQrModal
        open={qrModalOpen}
        url={currentClassShareUrl}
        schoolName={activeSchoolName}
        title={`QR · ${SUBJECT_MAP[selectedSubject].name} · ${formatClassLabel(selectedGrade, selectedSection)}`}
        subtitle={
          assignedTeacherName
            ? `បង្រៀនដោយ៖ ${assignedTeacherName} — ស្កេនដើម្បីបើកតារាងពិន្ទុថ្នាក់នេះ`
            : 'ស្កេនដើម្បីបើកតារាងពិន្ទុថ្នាក់ និងមុខវិជ្ជានេះដោយស្វ័យប្រវត្តិ'
        }
        fileName={`Teacher-QR-${selectedSubject}-${selectedGrade}-${selectedSection}.png`}
        onClose={() => setQrModalOpen(false)}
      />
    </div>
  );
}
