import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { onAuthStateChanged, signOut, type User } from 'firebase/auth';
import {
  collection,
  deleteDoc,
  doc,
  getDoc,
  onSnapshot,
  query,
  serverTimestamp,
  setDoc,
  Timestamp,
  updateDoc,
  where,
  writeBatch,
} from 'firebase/firestore';
import {
  buildAssignmentDocId,
  buildScoreDocId,
  compareGrades,
  DEFAULT_SCHOOL_LOCATION,
  DEFAULT_SCHOOL_NAME,
  DEFAULT_SCHOOL_SUBTITLE,
  DEFAULT_TERM_ID,
  formatClassLabel,
  getDefaultSectionForGrade,
  GRADES,
  isValidSubjectId,
  normalizeLegacyGrade,
  normalizeSection,
  SCHOOL_ID,
  TERMS,
  VALIDATION_LIMITS,
} from '../constants/school';
import {
  buildMergedAssignmentsByDocId,
  getMergedTeacherRoster,
  resolveTeacherAccessScope,
} from '../constants/teacherSchedule';
import {
  assertFirestoreWriteAllowed,
  auth,
  clearGoogleAccessToken,
  db,
  getGoogleAccessToken,
  handleFirestoreError,
  isFirestoreQuotaExceeded,
  OperationType,
  reportFirestoreWarning,
  signInWithGoogleSheets,
  subscribeFirestoreQuotaError,
} from '../lib/firebase';
import {
  applyMonthTabScorePatches,
  autoMapTermsToSheetTabs,
  buildAllTabsPayload,
  buildLiveTabsForTargets,
  buildSmartMonthPatches,
  buildSpreadsheetUrl,
  clearAndWriteTabs,
  fetchPublicSpreadsheetWorkbook,
  fetchSheetTabValues,
  fetchSpreadsheetMeta,
  isLikelyBogusImportedStudent,
  isValidAppsScriptWebhookUrl,
  type MonthCellPatch,
  normalizeSheetMatchText,
  type ParsedSheetStudentRow,
  parseStudentsFromSheetValuesWithReport,
  planMonthTabScorePatches,
  resolveRequestedStudentTabs,
  SheetsAuthExpiredError,
  type SkippedSheetStudentRow,
  syncMonthPatchesViaWebhook,
  syncTabsViaWebhook,
} from '../lib/googleSheets';
import {
  buildIncompleteTelegramReport,
  fetchTelegramStatus,
  getPhnomPenhClock,
  sendTelegramReportApi,
  syncTelegramScheduleToServer,
  type TelegramServerStatus,
} from '../lib/telegramReport';
import type {
  ClassGroup,
  GradeLevel,
  SchoolConfig,
  ScoreRecord,
  SheetSyncMode,
  Student,
  StudentInput,
  SubjectId,
  TeacherAssignment,
} from '../types/school';

export type LiveSyncStatus = 'idle' | 'syncing' | 'synced' | 'error';
export type LiveSyncMode = 'none' | 'oauth' | 'webhook';

export interface LiveSyncState {
  status: LiveSyncStatus;
  mode: LiveSyncMode;
  lastSyncedAt: string | null;
  error: string | null;
}

interface LiveSyncScheduleOptions {
  targets?: { grade: string; section: string }[];
  term?: string;
  includeSummary?: boolean;
  syncAll?: boolean;
}

interface PendingSyncJob {
  targets: Map<string, { grade: string; section: string }>;
  terms: Set<string>;
  includeSummary: boolean;
  syncAll: boolean;
}

function resolveLiveSyncMode(
  cfg: SchoolConfig | null,
  token: string | null
): LiveSyncMode {
  if (cfg && cfg.liveSyncEnabled === false) return 'none';
  if (token && cfg?.spreadsheetId) return 'oauth';
  if (cfg?.liveWebhookUrl && isValidAppsScriptWebhookUrl(cfg.liveWebhookUrl)) {
    return 'webhook';
  }
  return 'none';
}

function generateDocId(prefix: string): string {
  const rand = Math.random().toString(36).slice(2, 10);
  const ts = Date.now().toString(36);
  return `${prefix}_${ts}_${rand}`;
}

function sanitizeStudentInput(input: StudentInput): StudentInput {
  const rawSection = normalizeSection(input.section);
  const normalizedGrade = normalizeLegacyGrade(input.grade, rawSection);
  const cleanSection = getDefaultSectionForGrade(normalizedGrade, rawSection);
  return {
    studentCode: input.studentCode.trim().slice(0, VALIDATION_LIMITS.studentCodeMax),
    fullName: input.fullName.trim().slice(0, VALIDATION_LIMITS.fullNameMax),
    gender: input.gender === 'ស្រី' ? 'ស្រី' : 'ប្រុស',
    dob: input.dob.trim().slice(0, VALIDATION_LIMITS.dobMax),
    grade: normalizedGrade,
    section: cleanSection,
  };
}

function createGuestTeacherUid(): string {
  const rand = Math.random().toString(36).slice(2, 10);
  const ts = Date.now().toString(36);
  return `teacher_${ts}_${rand}`;
}

export function useSchoolData(
  allowTeacherGuestMode = false,
  guestTeacherName = ''
) {
  const [user, setUser] = useState<User | null>(null);
  const [authReady, setAuthReady] = useState(false);
  const [hasAdminDoc, setHasAdminDoc] = useState(false);
  const [authError, setAuthError] = useState<string | null>(null);
  const [signingIn, setSigningIn] = useState(false);
  const [guestTeacherUid] = useState<string>(() => createGuestTeacherUid());

  const [students, setStudents] = useState<Student[]>([]);
  const [scores, setScores] = useState<ScoreRecord[]>([]);
  const [teacherAssignments, setTeacherAssignments] = useState<TeacherAssignment[]>([]);
  const [schoolConfig, setSchoolConfig] = useState<SchoolConfig | null>(null);
  const [googleAccessToken, setGoogleAccessToken] = useState<string | null>(() =>
    getGoogleAccessToken()
  );
  const [loadingData, setLoadingData] = useState(true);
  const [dataError, setDataError] = useState<string | null>(null);
  const [liveSyncState, setLiveSyncState] = useState<LiveSyncState>({
    status: 'idle',
    mode: 'none',
    lastSyncedAt: null,
    error: null,
  });
  const [clockMs, setClockMs] = useState<number>(() => Date.now());
  const [telegramStatus, setTelegramStatus] = useState<TelegramServerStatus | null>(null);

  useEffect(() => {
    return subscribeFirestoreQuotaError(() => {
      setDataError(
        'ប្រព័ន្ធបានប្រើប្រាស់ចំនួនការសរសេរទិន្នន័យប្រចាំថ្ងៃរបស់ Firestore (Free Tier) អស់កំណត់ហើយ។ កូតានឹងកំណត់ឡើងវិញនៅថ្ងៃស្អែក (ម៉ោងអធ្រាត្រ Pacific)។'
      );
    });
  }, []);

  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, async (nextUser) => {
      setUser(nextUser);
      setAuthError(null);

      if (!nextUser) {
        clearGoogleAccessToken();
        setGoogleAccessToken(null);
        setHasAdminDoc(false);
        setStudents([]);
        setScores([]);
        setTeacherAssignments([]);
        setSchoolConfig(null);
        setLoadingData(false);
        setAuthReady(true);
        return;
      }

      if (!nextUser.emailVerified) {
        setAuthError('គណនី Google របស់អ្នកមិនទាន់បានផ្ទៀងផ្ទាត់អ៊ីមែលទេ។ សូមប្រើគណនីដែលបានផ្ទៀងផ្ទាត់។');
        setHasAdminDoc(false);
        setLoadingData(false);
        setAuthReady(true);
        return;
      }

      const safeName = (nextUser.displayName || nextUser.email || 'គ្រូបង្រៀន')
        .trim()
        .slice(0, VALIDATION_LIMITS.displayNameMax);
      const emailLower = (nextUser.email || '').trim().toLowerCase();

      let adminDocExists = false;
      try {
        const adminSnap = await getDoc(doc(db, 'admins', nextUser.uid));
        adminDocExists = adminSnap.exists();
      } catch {
        adminDocExists = false;
      }

      // Auto-claim first school admin on a new or uninitialized remix database
      if (!isFirestoreQuotaExceeded()) {
        try {
          const cfgRef = doc(db, 'school_config', SCHOOL_ID);
          const cfgSnap = await getDoc(cfgRef);
          const cfgData = cfgSnap.exists() ? (cfgSnap.data() as SchoolConfig) : null;
          const canClaim = !cfgSnap.exists() || !cfgData?.primaryAdminUid;

          if (canClaim) {
            if (!adminDocExists) {
              await setDoc(doc(db, 'admins', nextUser.uid), {
                schoolId: SCHOOL_ID,
                uid: nextUser.uid,
                displayName: safeName,
                addedByUid: nextUser.uid,
                createdAt: serverTimestamp(),
              });
              adminDocExists = true;
            }

            if (!cfgSnap.exists()) {
              await setDoc(cfgRef, {
                schoolId: SCHOOL_ID,
                schoolName: DEFAULT_SCHOOL_NAME,
                schoolSubtitle: DEFAULT_SCHOOL_SUBTITLE,
                schoolLocation: DEFAULT_SCHOOL_LOCATION,
                primaryAdminUid: nextUser.uid,
                adminEmails: emailLower ? [emailLower] : [],
                academicYear: '2026-2027',
                activeTerm: DEFAULT_TERM_ID,
                spreadsheetId: '',
                spreadsheetTitle: '',
                spreadsheetUrl: '',
                sheetSyncMode: 'month_tabs',
                termSheetTabMap: {},
                liveSyncEnabled: true,
                liveWebhookUrl: '',
                lastSyncedAt: '',
                lastSyncedBy: '',
                updatedByUid: nextUser.uid,
                updatedAt: serverTimestamp(),
              });
            } else if (!cfgData?.primaryAdminUid) {
              const mergedEmails = Array.from(
                new Set([
                  ...(Array.isArray(cfgData?.adminEmails)
                    ? cfgData.adminEmails.map((e) => e.trim().toLowerCase()).filter(Boolean)
                    : []),
                  ...(emailLower ? [emailLower] : []),
                ])
              ).slice(0, 20);
              await updateDoc(cfgRef, {
                primaryAdminUid: nextUser.uid,
                adminEmails: mergedEmails,
                updatedByUid: nextUser.uid,
                updatedAt: serverTimestamp(),
              });
            }
          }
        } catch (claimErr) {
          reportFirestoreWarning('School bootstrap claim warning:', claimErr);
        }
      }

      setHasAdminDoc(adminDocExists);

      // Sync private user profile cleanly (skip no-op update when displayName is unchanged)
      if (!isFirestoreQuotaExceeded()) {
        try {
          const userRef = doc(db, 'users', nextUser.uid);
          const existingSnap = await getDoc(userRef);
          if (!existingSnap.exists()) {
            await setDoc(userRef, {
              uid: nextUser.uid,
              displayName: safeName,
              email: (nextUser.email || '').slice(0, 160),
              role: 'teacher',
              createdAt: serverTimestamp(),
              updatedAt: serverTimestamp(),
            });
          } else if (existingSnap.data()?.displayName !== safeName) {
            await updateDoc(userRef, {
              displayName: safeName,
              updatedAt: serverTimestamp(),
            });
          }
        } catch (err) {
          reportFirestoreWarning('Profile sync warning:', err);
        }
      }

      setAuthReady(true);
    });

    return () => unsubscribe();
  }, []);

  const isAdmin = useMemo(() => {
    if (!user || !user.emailVerified) return false;
    if (hasAdminDoc) return true;
    if (schoolConfig?.primaryAdminUid && schoolConfig.primaryAdminUid === user.uid) {
      return true;
    }
    const emailLower = (user.email || '').trim().toLowerCase();
    if (
      emailLower &&
      Array.isArray(schoolConfig?.adminEmails) &&
      schoolConfig.adminEmails.some((e) => e.trim().toLowerCase() === emailLower)
    ) {
      return true;
    }
    return false;
  }, [hasAdminDoc, schoolConfig?.adminEmails, schoolConfig?.primaryAdminUid, user]);

  const isVerifiedSignedIn = Boolean(user && user.emailVerified);
  const canAccessSchoolData = isVerifiedSignedIn || allowTeacherGuestMode;
  const isGuestSession = allowTeacherGuestMode && !isVerifiedSignedIn;

  const firestoreAssignmentsByDocId = useMemo(() => {
    const map = new Map<string, TeacherAssignment>();
    for (const a of teacherAssignments) {
      map.set(a.id, a);
      map.set(buildAssignmentDocId(a.grade, a.section, a.subjectId), a);
    }
    return map;
  }, [teacherAssignments]);

  const teacherAssignmentsByDocId = useMemo(
    () => buildMergedAssignmentsByDocId(firestoreAssignmentsByDocId),
    [firestoreAssignmentsByDocId]
  );

  const mergedTeacherAssignments = useMemo(
    () => Array.from(teacherAssignmentsByDocId.values()),
    [teacherAssignmentsByDocId]
  );

  const teacherRoster = useMemo(
    () => getMergedTeacherRoster(teacherAssignmentsByDocId),
    [teacherAssignmentsByDocId]
  );

  const uniqueTeacherNames = useMemo(
    () => teacherRoster.map((t) => t.teacherName),
    [teacherRoster]
  );

  const guestTeacherScope = useMemo(() => {
    if (!isGuestSession) return null;
    return resolveTeacherAccessScope({
      teacherName: guestTeacherName,
      mergedAssignmentsByDocId: teacherAssignmentsByDocId,
      disabledSubjectsByGrade: schoolConfig?.disabledSubjectsByGrade,
    });
  }, [
    guestTeacherName,
    isGuestSession,
    schoolConfig?.disabledSubjectsByGrade,
    teacherAssignmentsByDocId,
  ]);

  const shouldSubscribeRosterAndScores =
    isVerifiedSignedIn || allowTeacherGuestMode;

  // Subscribe to teacher_assignments and school_config (no student PII or scores)
  useEffect(() => {
    if (!authReady || !canAccessSchoolData) {
      return;
    }

    const assignmentsQuery = query(
      collection(db, 'teacher_assignments'),
      where('schoolId', '==', SCHOOL_ID)
    );
    const unsubAssignments = onSnapshot(
      assignmentsQuery,
      (snapshot) => {
        const list: TeacherAssignment[] = snapshot.docs.map((d) => {
          const raw = d.data() as Omit<TeacherAssignment, 'id'>;
          return {
            id: d.id,
            ...raw,
            grade: normalizeLegacyGrade(raw.grade, raw.section),
          };
        });
        setTeacherAssignments(list);
      },
      (error) => {
        handleFirestoreError(error, OperationType.LIST, 'teacher_assignments');
      }
    );

    const configRef = doc(db, 'school_config', SCHOOL_ID);
    const unsubConfig = onSnapshot(
      configRef,
      (snap) => {
        if (snap.exists()) {
          setSchoolConfig(snap.data() as SchoolConfig);
        } else {
          setSchoolConfig(null);
        }
      },
      (error) => {
        console.warn('School config listener warning:', error);
      }
    );

    return () => {
      unsubAssignments();
      unsubConfig();
    };
  }, [authReady, canAccessSchoolData]);

  // Subscribe to students & scores only for verified users OR once a guest teacher has selected their name
  useEffect(() => {
    if (!authReady || !canAccessSchoolData) {
      return;
    }

    if (!shouldSubscribeRosterAndScores) {
      setStudents([]);
      setScores([]);
      setLoadingData(false);
      return;
    }

    setLoadingData(true);
    setDataError(null);

    let studentsLoaded = false;
    let scoresLoaded = false;
    const finishIfReady = () => {
      if (studentsLoaded && scoresLoaded) {
        setLoadingData(false);
      }
    };

    const studentsQuery = query(
      collection(db, 'students'),
      where('schoolId', '==', SCHOOL_ID)
    );
    const unsubStudents = onSnapshot(
      studentsQuery,
      (snapshot) => {
        const list: Student[] = snapshot.docs.map((d) => {
          const raw = d.data() as Omit<Student, 'id'>;
          return {
            id: d.id,
            ...raw,
            grade: normalizeLegacyGrade(raw.grade, raw.section),
          };
        });
        list.sort((a, b) => {
          const gradeDiff = compareGrades(a.grade, b.grade);
          if (gradeDiff !== 0) return gradeDiff;
          const secDiff = a.section.localeCompare(b.section, 'en');
          if (secDiff !== 0) return secDiff;
          return a.fullName.localeCompare(b.fullName, 'km');
        });
        setStudents(list);
        studentsLoaded = true;
        finishIfReady();
      },
      (error) => {
        setDataError('មិនអាចទាញយកបញ្ជីឈ្មោះសិស្សបានទេ។');
        setLoadingData(false);
        handleFirestoreError(error, OperationType.LIST, 'students');
      }
    );

    let initialScoresSnapshotHandled = false;
    const scoresQuery = query(
      collection(db, 'scores'),
      where('schoolId', '==', SCHOOL_ID)
    );
    const unsubScores = onSnapshot(
      scoresQuery,
      (snapshot) => {
        const list: ScoreRecord[] = snapshot.docs.map((d) => ({
          id: d.id,
          ...(d.data() as Omit<ScoreRecord, 'id'>),
        }));
        const nextMap = new Map<string, ScoreRecord>();
        for (const s of list) {
          nextMap.set(s.id, s);
        }
        scoresByDocIdRef.current = nextMap;
        setScores(list);
        scoresLoaded = true;
        finishIfReady();

        if (!initialScoresSnapshotHandled) {
          initialScoresSnapshotHandled = true;
          return;
        }

        // Bridge real-time score changes from other teachers/devices into Google Sheet when Admin OAuth is connected
        if (
          googleAccessTokenRef.current &&
          schoolConfigRef.current?.spreadsheetId &&
          schoolConfigRef.current?.liveSyncEnabled !== false
        ) {
          const targetsByKey = new Map<string, { grade: string; section: string }>();
          const changedTerms = new Set<string>();
          for (const change of snapshot.docChanges()) {
            if (change.type !== 'added' && change.type !== 'modified') continue;
            if (change.doc.metadata.hasPendingWrites) continue;
            const rec = change.doc.data() as Omit<ScoreRecord, 'id'>;
            if (!rec?.studentId || !rec?.term) continue;
            changedTerms.add(rec.term);
            const st = rawStudentsRef.current.find((item) => item.id === rec.studentId);
            if (st) {
              const sec = normalizeSection(st.section) || 'A';
              targetsByKey.set(`${st.grade}__${sec}`, { grade: st.grade, section: sec });
            }
          }
          if (changedTerms.size > 0) {
            const targetList = Array.from(targetsByKey.values());
            for (const termId of changedTerms) {
              scheduleLiveSyncRef.current?.({
                targets: targetList,
                term: termId,
                includeSummary: true,
              });
            }
          }
        }
      },
      (error) => {
        setDataError('មិនអាចទាញយកទិន្នន័យពិន្ទុបានទេ។');
        setLoadingData(false);
        handleFirestoreError(error, OperationType.LIST, 'scores');
      }
    );

    return () => {
      unsubStudents();
      unsubScores();
    };
  }, [authReady, canAccessSchoolData, shouldSubscribeRosterAndScores]);

  const cleanStudents = useMemo(
    () => students.filter((s) => !isLikelyBogusImportedStudent(s)),
    [students]
  );

  const bogusStudentCount = students.length - cleanStudents.length;

  const scopedStudents = cleanStudents;

  const scopedScores = scores;

  const scoresByDocId = useMemo(() => {
    const map = new Map<string, ScoreRecord>();
    for (const s of scopedScores) {
      map.set(s.id, s);
    }
    return map;
  }, [scopedScores]);

  const classGroups = useMemo<ClassGroup[]>(() => {
    const map = new Map<string, ClassGroup>();
    for (const s of scopedStudents) {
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
    return Array.from(map.values()).sort((a, b) => {
      const gDiff = compareGrades(a.grade, b.grade);
      if (gDiff !== 0) return gDiff;
      return a.section.localeCompare(b.section, 'en');
    });
  }, [scopedStudents]);

  const availableSectionsByGrade = useMemo(() => {
    const map = new Map<string, Set<string>>();
    for (const s of scopedStudents) {
      let set = map.get(s.grade);
      if (!set) {
        set = new Set<string>();
        map.set(s.grade, set);
      }
      set.add(s.section);
    }
    return map;
  }, [scopedStudents]);

  const scoreEntryDeadlineMs = useMemo(() => {
    if (schoolConfig?.scoreEntryDeadlineTimestamp?.toMillis) {
      return schoolConfig.scoreEntryDeadlineTimestamp.toMillis();
    }
    if (schoolConfig?.scoreEntryDeadlineAt) {
      const parsed = Date.parse(schoolConfig.scoreEntryDeadlineAt);
      return Number.isNaN(parsed) ? null : parsed;
    }
    return null;
  }, [schoolConfig?.scoreEntryDeadlineAt, schoolConfig?.scoreEntryDeadlineTimestamp]);

  const isScoreEntryClosed = useMemo(() => {
    if (!schoolConfig) return false;
    if (schoolConfig.scoreEntryLocked === true) return true;
    if (schoolConfig.scoreEntryAutoLockEnabled === true && scoreEntryDeadlineMs !== null) {
      return clockMs >= scoreEntryDeadlineMs;
    }
    return false;
  }, [clockMs, schoolConfig, scoreEntryDeadlineMs]);

  useEffect(() => {
    if (
      !schoolConfig?.scoreEntryAutoLockEnabled ||
      schoolConfig?.scoreEntryLocked ||
      scoreEntryDeadlineMs === null ||
      Date.now() >= scoreEntryDeadlineMs
    ) {
      return;
    }
    const now = Date.now();
    setClockMs(now);
    const id = setInterval(() => {
      const current = Date.now();
      setClockMs(current);
      if (current >= scoreEntryDeadlineMs) {
        clearInterval(id);
      }
    }, 5000);
    return () => clearInterval(id);
  }, [
    schoolConfig?.scoreEntryAutoLockEnabled,
    schoolConfig?.scoreEntryLocked,
    scoreEntryDeadlineMs,
  ]);

  // Keep fresh refs for debounced Live Sync & score lock checks
  const rawStudentsRef = useRef<Student[]>(students);
  const studentsRef = useRef<Student[]>(scopedStudents);
  const classGroupsRef = useRef<ClassGroup[]>(classGroups);
  const scoresByDocIdRef = useRef<Map<string, ScoreRecord>>(scoresByDocId);
  const teacherAssignmentsByDocIdRef = useRef<Map<string, TeacherAssignment>>(
    teacherAssignmentsByDocId
  );
  const schoolConfigRef = useRef<SchoolConfig | null>(schoolConfig);
  const googleAccessTokenRef = useRef<string | null>(googleAccessToken);
  const userRef = useRef<User | null>(user);
  const isAdminRef = useRef<boolean>(isAdmin);
  const isVerifiedSignedInRef = useRef<boolean>(isVerifiedSignedIn);
  const isScoreEntryClosedRef = useRef<boolean>(isScoreEntryClosed);
  const activeSyncTermRef = useRef<string>(DEFAULT_TERM_ID);

  rawStudentsRef.current = students;
  studentsRef.current = scopedStudents;
  classGroupsRef.current = classGroups;
  scoresByDocIdRef.current = scoresByDocId;
  teacherAssignmentsByDocIdRef.current = teacherAssignmentsByDocId;
  schoolConfigRef.current = schoolConfig;
  googleAccessTokenRef.current = googleAccessToken;
  userRef.current = user;
  isAdminRef.current = isAdmin;
  isVerifiedSignedInRef.current = isVerifiedSignedIn;
  isScoreEntryClosedRef.current = isScoreEntryClosed;

  // Latch scoreEntryLocked=true in Firestore once deadline expires while an admin is connected (at most once per deadline)
  const latchingLockRef = useRef(false);
  const autoLockAttemptedDeadlineRef = useRef<number | null>(null);
  useEffect(() => {
    if (
      !isAdmin ||
      !isVerifiedSignedIn ||
      !user ||
      !schoolConfig ||
      schoolConfig.scoreEntryLocked ||
      !schoolConfig.scoreEntryAutoLockEnabled ||
      scoreEntryDeadlineMs === null ||
      clockMs < scoreEntryDeadlineMs ||
      latchingLockRef.current ||
      isFirestoreQuotaExceeded() ||
      autoLockAttemptedDeadlineRef.current === scoreEntryDeadlineMs
    ) {
      return;
    }

    latchingLockRef.current = true;
    autoLockAttemptedDeadlineRef.current = scoreEntryDeadlineMs;
    void updateDoc(doc(db, 'school_config', SCHOOL_ID), {
      scoreEntryLocked: true,
      updatedByUid: user.uid,
      updatedAt: serverTimestamp(),
    })
      .catch((err) => {
        reportFirestoreWarning('Auto-lock latch warning:', err);
      })
      .finally(() => {
        latchingLockRef.current = false;
      });
  }, [clockMs, isAdmin, isVerifiedSignedIn, schoolConfig, scoreEntryDeadlineMs, user]);

  // Sync resolved mode into liveSyncState when config or token updates
  const currentLiveMode = resolveLiveSyncMode(schoolConfig, googleAccessToken);
  useEffect(() => {
    setLiveSyncState((prev) => {
      const switchedFromFailedWebhookToOAuth =
        prev.mode === 'webhook' && currentLiveMode === 'oauth' && prev.status === 'error';
      const nextStatus =
        currentLiveMode === 'none' || switchedFromFailedWebhookToOAuth ? 'idle' : prev.status;
      const nextError =
        currentLiveMode === 'none' || switchedFromFailedWebhookToOAuth ? null : prev.error;
      const nextLastSyncedAt = schoolConfig?.lastSyncedAt || prev.lastSyncedAt;

      if (
        prev.mode === currentLiveMode &&
        prev.lastSyncedAt === nextLastSyncedAt &&
        prev.status === nextStatus &&
        prev.error === nextError
      ) {
        return prev;
      }
      return {
        ...prev,
        mode: currentLiveMode,
        lastSyncedAt: nextLastSyncedAt,
        status: nextStatus,
        error: nextError,
      };
    });
  }, [currentLiveMode, schoolConfig?.lastSyncedAt]);

  const pendingSyncRef = useRef<PendingSyncJob>({
    targets: new Map(),
    terms: new Set(),
    includeSummary: false,
    syncAll: false,
  });
  const syncTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const syncInFlightRef = useRef(false);
  const resyncNeededRef = useRef(false);
  const scheduleLiveSyncRef = useRef<((opts: LiveSyncScheduleOptions) => void) | null>(null);

  const setLiveSyncTerm = useCallback((term: string) => {
    activeSyncTermRef.current = term || DEFAULT_TERM_ID;
  }, []);

  const recordSheetSync = useCallback(async (): Promise<void> => {
    const activeUser = userRef.current;
    if (!activeUser || !isVerifiedSignedInRef.current || isFirestoreQuotaExceeded()) return;
    const configRef = doc(db, 'school_config', SCHOOL_ID);
    const syncUserName = (activeUser.displayName || activeUser.email || 'គ្រូបង្រៀន')
      .trim()
      .slice(0, VALIDATION_LIMITS.displayNameMax);

    try {
      const existingSnap = await getDoc(configRef);
      if (!existingSnap.exists()) return;
      await updateDoc(configRef, {
        lastSyncedAt: new Date().toISOString().slice(0, 64),
        lastSyncedBy: syncUserName,
        updatedByUid: activeUser.uid,
        updatedAt: serverTimestamp(),
      });
    } catch (error) {
      reportFirestoreWarning('Record sheet sync warning:', error);
    }
  }, []);

  const publicWorkbookCacheRef = useRef<{
    spreadsheetId: string;
    fetchedAtMs: number;
    ok: boolean;
    requiresOAuth?: boolean;
    sheetTitles: string[];
    tabs: { title: string; rows: string[][] }[];
  } | null>(null);

  const flushLiveSync = useCallback(async (throwOnError = false): Promise<boolean> => {
    const cfg = schoolConfigRef.current;
    const token = googleAccessTokenRef.current;
    const mode = resolveLiveSyncMode(cfg, token);

    if (mode === 'none') {
      pendingSyncRef.current = {
        targets: new Map(),
        terms: new Set(),
        includeSummary: false,
        syncAll: false,
      };
      return false;
    }

    if (syncInFlightRef.current) {
      resyncNeededRef.current = true;
      return false;
    }

    const jobSnapshot = pendingSyncRef.current;
    pendingSyncRef.current = {
      targets: new Map(),
      terms: new Set(),
      includeSummary: false,
      syncAll: false,
    };

    const targetList = Array.from(jobSnapshot.targets.values());
    const useSyncAll = jobSnapshot.syncAll || targetList.length === 0;
    const termsToSync =
      jobSnapshot.terms.size > 0
        ? Array.from(jobSnapshot.terms)
        : [activeSyncTermRef.current || DEFAULT_TERM_ID];

    syncInFlightRef.current = true;
    setLiveSyncState((prev) => ({
      ...prev,
      status: 'syncing',
      mode,
      error: null,
    }));

    let usedMode: LiveSyncMode = mode;

    try {
      const schoolName = cfg?.schoolName?.trim() || DEFAULT_SCHOOL_NAME;
      const effectiveSyncMode: SheetSyncMode = cfg?.sheetSyncMode ?? 'month_tabs';
      const activeUser = userRef.current;
      const idToken =
        isVerifiedSignedInRef.current && activeUser
          ? await activeUser.getIdToken().catch(() => undefined)
          : undefined;

      const getPublicWorkbookCached = async (spreadsheetId: string) => {
        if (!idToken || !spreadsheetId) return null;
        const cached = publicWorkbookCacheRef.current;
        const now = Date.now();
        if (cached && cached.spreadsheetId === spreadsheetId && now - cached.fetchedAtMs < 15_000) {
          return cached;
        }
        try {
          const pub = await fetchPublicSpreadsheetWorkbook(spreadsheetId, idToken);
          const entry = {
            spreadsheetId,
            fetchedAtMs: now,
            ok: pub.ok,
            requiresOAuth: pub.requiresOAuth,
            sheetTitles: pub.sheetTitles ?? pub.tabs?.map((t) => t.title) ?? [],
            tabs: pub.tabs ?? [],
          };
          publicWorkbookCacheRef.current = entry;
          return entry;
        } catch {
          return null;
        }
      };

      if (effectiveSyncMode === 'month_tabs') {
        const resolvedTabMap: Record<string, string> = { ...(cfg?.termSheetTabMap ?? {}) };
        const hasMissingTab = termsToSync.some((tid) => !resolvedTabMap[tid]?.trim());

        let cachedPub: Awaited<ReturnType<typeof getPublicWorkbookCached>> = null;
        let resolvedAutoMap: Record<string, string> = {};

        if (hasMissingTab && cfg?.spreadsheetId) {
          if (mode === 'oauth' && token) {
            try {
              const meta = await fetchSpreadsheetMeta(cfg.spreadsheetId, token);
              resolvedAutoMap = autoMapTermsToSheetTabs(meta.sheetTitles);
            } catch (metaErr) {
              if (metaErr instanceof SheetsAuthExpiredError) {
                clearGoogleAccessToken();
                setGoogleAccessToken(null);
              } else {
                throw metaErr;
              }
            }
          }
          if (Object.keys(resolvedAutoMap).length === 0 && idToken) {
            cachedPub = await getPublicWorkbookCached(cfg.spreadsheetId);
            if (cachedPub?.ok && cachedPub.sheetTitles.length > 0) {
              resolvedAutoMap = autoMapTermsToSheetTabs(cachedPub.sheetTitles);
            }
          }
          if (Object.keys(resolvedAutoMap).length > 0) {
            let addedNewMapping = false;
            for (const [k, v] of Object.entries(resolvedAutoMap)) {
              if (v && !resolvedTabMap[k]?.trim()) {
                resolvedTabMap[k] = v;
                addedNewMapping = true;
              }
            }
            if (
              addedNewMapping &&
              isVerifiedSignedInRef.current &&
              activeUser &&
              !isFirestoreQuotaExceeded()
            ) {
              schoolConfigRef.current = cfg
                ? { ...cfg, termSheetTabMap: resolvedTabMap }
                : cfg;
              void updateDoc(doc(db, 'school_config', SCHOOL_ID), {
                termSheetTabMap: resolvedTabMap,
                updatedByUid: activeUser.uid,
                updatedAt: serverTimestamp(),
              }).catch(() => {});
            }
          }
        }

        const filterClasses = !useSyncAll && targetList.length > 0 ? targetList : undefined;
        let wroteAnything = false;
        const unmappedTermLabels: string[] = [];
        const unmatchedTabs: string[] = [];

        const syncViaWebhookForTerm = async (termId: string, targetTab: string) => {
          const webhookUrl = cfg?.liveWebhookUrl?.trim() || '';
          if (!webhookUrl || !isValidAppsScriptWebhookUrl(webhookUrl)) {
            return false;
          }

          let exactPatches: MonthCellPatch[] = [];
          let matchedInSheetAlreadyUpToDate = false;

          if (cfg?.spreadsheetId && idToken) {
            if (!cachedPub || cachedPub.spreadsheetId !== cfg.spreadsheetId) {
              cachedPub = await getPublicWorkbookCached(cfg.spreadsheetId);
            }
            if (cachedPub?.ok && targetTab) {
              const matchedTabData = cachedPub.tabs.find(
                (t) =>
                  t.title === targetTab ||
                  normalizeSheetMatchText(t.title) === normalizeSheetMatchText(targetTab)
              );
              if (matchedTabData) {
                const plan = planMonthTabScorePatches({
                  tabTitle: matchedTabData.title,
                  rows: matchedTabData.rows,
                  students: studentsRef.current,
                  scoresByDocId: scoresByDocIdRef.current,
                  termId,
                  targetClasses: filterClasses,
                  includeNullClears: !useSyncAll,
                  skipUnchangedCells: true,
                });
                exactPatches = plan.patches;
                if (
                  exactPatches.length === 0 &&
                  plan.matchedStudentsCount > 0 &&
                  plan.matchedSubjects.length > 0
                ) {
                  matchedInSheetAlreadyUpToDate = true;
                }
              }
            }
          }

          if (exactPatches.length > 0) {
            await syncMonthPatchesViaWebhook(
              webhookUrl,
              { patches: exactPatches },
              idToken,
              cfg?.spreadsheetId
            );
            usedMode = 'webhook';
            return true;
          }
          if (matchedInSheetAlreadyUpToDate) {
            usedMode = 'webhook';
            return true;
          }

          const smartPatches = buildSmartMonthPatches({
            tabTitle: targetTab,
            termId,
            students: studentsRef.current,
            scoresByDocId: scoresByDocIdRef.current,
            targetClasses: filterClasses,
            includeNullClears: !useSyncAll,
          });
          if (smartPatches.length === 0) {
            return true;
          }

          const webhookRes = await syncMonthPatchesViaWebhook(
            webhookUrl,
            { smartPatches },
            idToken,
            cfg?.spreadsheetId
          );
          if (webhookRes.verifiedViaProxy && webhookRes.totalCellsWritten === 0) {
            const termLabel = TERMS.find((t) => t.id === termId)?.label ?? termId;
            unmatchedTabs.push(targetTab || termLabel);
            return false;
          }
          usedMode = 'webhook';
          return true;
        };

        for (const termId of termsToSync) {
          const targetTab = (resolvedTabMap[termId] ?? '').trim();
          const activeTokenNow = googleAccessTokenRef.current;

          if (mode === 'oauth' && activeTokenNow && cfg?.spreadsheetId) {
            if (!targetTab) {
              unmappedTermLabels.push(TERMS.find((t) => t.id === termId)?.label ?? termId);
              continue;
            }
            try {
              const tabRows = await fetchSheetTabValues(
                cfg.spreadsheetId,
                activeTokenNow,
                targetTab
              );
              const plan = planMonthTabScorePatches({
                tabTitle: targetTab,
                rows: tabRows,
                students: studentsRef.current,
                scoresByDocId: scoresByDocIdRef.current,
                termId,
                targetClasses: filterClasses,
                includeNullClears: !useSyncAll,
                skipUnchangedCells: true,
              });
              if (plan.patches.length > 0) {
                await applyMonthTabScorePatches(
                  cfg.spreadsheetId,
                  activeTokenNow,
                  plan.patches
                );
                wroteAnything = true;
              } else if (plan.matchedStudentsCount > 0 && plan.matchedSubjects.length > 0) {
                wroteAnything = true;
              } else {
                const targetStudentIds = filterClasses
                  ? new Set(
                      studentsRef.current
                        .filter((st) =>
                          filterClasses.some(
                            (tc) =>
                              tc.grade === st.grade &&
                              (tc.section || 'A') === (st.section || 'A')
                          )
                        )
                        .map((st) => st.id)
                    )
                  : null;
                const hasScoresInTerm = Array.from(scoresByDocIdRef.current.values()).some(
                  (rec) =>
                    rec.term === termId &&
                    rec.score !== null &&
                    rec.score !== undefined &&
                    (!targetStudentIds || targetStudentIds.has(rec.studentId))
                );
                if (hasScoresInTerm) {
                  unmatchedTabs.push(targetTab);
                } else {
                  wroteAnything = true;
                }
              }
              usedMode = 'oauth';
            } catch (oauthErr) {
              if (oauthErr instanceof SheetsAuthExpiredError) {
                clearGoogleAccessToken();
                setGoogleAccessToken(null);
                if (cfg.liveWebhookUrl && isValidAppsScriptWebhookUrl(cfg.liveWebhookUrl)) {
                  const ok = await syncViaWebhookForTerm(termId, targetTab);
                  if (ok) wroteAnything = true;
                } else {
                  throw oauthErr;
                }
              } else {
                throw oauthErr;
              }
            }
          } else if (cfg?.liveWebhookUrl && isValidAppsScriptWebhookUrl(cfg.liveWebhookUrl)) {
            const ok = await syncViaWebhookForTerm(termId, targetTab);
            if (ok) wroteAnything = true;
          }
        }

        if (!wroteAnything) {
          if (unmappedTermLabels.length > 0) {
            throw new Error(
              `មិនទាន់បានផ្គូផ្គងខែ (${unmappedTermLabels.join(', ')}) ទៅ Tab ក្នុង Google Sheet ទេ។`
            );
          }
          if (unmatchedTabs.length > 0) {
            throw new Error(
              `រកមិនឃើញជួរឈ្មោះសិស្ស ឬក្បាលមុខវិជ្ជាត្រូវគ្នាក្នុង Tab «${unmatchedTabs.join(', ')}» នៃ Google Sheet ទេ។`
            );
          }
        }
      } else {
        const tabsPayload = useSyncAll
          ? buildAllTabsPayload({
              classGroups: classGroupsRef.current,
              scoresByDocId: scoresByDocIdRef.current,
              teacherAssignmentsByDocId: teacherAssignmentsByDocIdRef.current,
              focusTermIds: termsToSync,
              disabledSubjectsByGrade: cfg?.disabledSubjectsByGrade,
              schoolName,
            })
          : buildLiveTabsForTargets({
              classGroups: classGroupsRef.current,
              targetClasses: targetList,
              scoresByDocId: scoresByDocIdRef.current,
              teacherAssignmentsByDocId: teacherAssignmentsByDocIdRef.current,
              focusTermIds: termsToSync,
              includeSummaryTabs: jobSnapshot.includeSummary,
              disabledSubjectsByGrade: cfg?.disabledSubjectsByGrade,
              schoolName,
            });

        if (tabsPayload.length > 0) {
          if (mode === 'oauth' && token && cfg?.spreadsheetId) {
            try {
              await clearAndWriteTabs(cfg.spreadsheetId, token, tabsPayload);
              usedMode = 'oauth';
            } catch (oauthErr) {
              if (oauthErr instanceof SheetsAuthExpiredError) {
                clearGoogleAccessToken();
                setGoogleAccessToken(null);
                if (cfg.liveWebhookUrl && isValidAppsScriptWebhookUrl(cfg.liveWebhookUrl)) {
                  await syncTabsViaWebhook(
                    cfg.liveWebhookUrl,
                    tabsPayload,
                    idToken,
                    cfg?.spreadsheetId
                  );
                  usedMode = 'webhook';
                } else {
                  throw oauthErr;
                }
              } else {
                throw oauthErr;
              }
            }
          } else if (cfg?.liveWebhookUrl && isValidAppsScriptWebhookUrl(cfg.liveWebhookUrl)) {
            await syncTabsViaWebhook(
              cfg.liveWebhookUrl,
              tabsPayload,
              idToken,
              cfg?.spreadsheetId
            );
            usedMode = 'webhook';
          }
        }
      }

      publicWorkbookCacheRef.current = null;
      const nowIso = new Date().toISOString();
      setLiveSyncState({
        status: 'synced',
        mode: usedMode,
        lastSyncedAt: nowIso,
        error: null,
      });

      if (isVerifiedSignedInRef.current && userRef.current) {
        void recordSheetSync();
      }
      return true;
    } catch (error) {
      const msg =
        error instanceof Error
          ? error.message
          : 'មិនអាចបញ្ជូន Live ទៅ Google Sheets បានទេ។';
      setLiveSyncState((prev) => ({
        ...prev,
        status: 'error',
        mode: usedMode,
        error: msg,
      }));
      if (throwOnError) {
        throw error;
      }
      return false;
    } finally {
      syncInFlightRef.current = false;
      if (resyncNeededRef.current) {
        resyncNeededRef.current = false;
        syncTimerRef.current = setTimeout(() => {
          void flushLiveSync(false);
        }, 450);
      }
    }
  }, [recordSheetSync]);

  const scheduleLiveSync = useCallback(
    (opts: LiveSyncScheduleOptions) => {
      const cfg = schoolConfigRef.current;
      const token = googleAccessTokenRef.current;
      if (resolveLiveSyncMode(cfg, token) === 'none') {
        return;
      }

      const job = pendingSyncRef.current;
      if (opts.syncAll) {
        job.syncAll = true;
      }
      if (opts.includeSummary) {
        job.includeSummary = true;
      }
      if (opts.term) {
        job.terms.add(opts.term);
      } else {
        job.terms.add(activeSyncTermRef.current || DEFAULT_TERM_ID);
      }
      if (opts.targets) {
        for (const t of opts.targets) {
          const sec = normalizeSection(t.section) || 'A';
          job.targets.set(`${t.grade}__${sec}`, { grade: t.grade, section: sec });
        }
      }

      if (syncTimerRef.current) {
        clearTimeout(syncTimerRef.current);
      }
      syncTimerRef.current = setTimeout(() => {
        syncTimerRef.current = null;
        void flushLiveSync(false);
      }, 1100);
    },
    [flushLiveSync]
  );

  scheduleLiveSyncRef.current = scheduleLiveSync;

  useEffect(() => {
    return () => {
      if (syncTimerRef.current) {
        clearTimeout(syncTimerRef.current);
      }
    };
  }, []);

  const triggerLiveSyncAll = useCallback(
    async (termId?: string, customWebhookUrl?: string): Promise<boolean> => {
      if (syncTimerRef.current) {
        clearTimeout(syncTimerRef.current);
        syncTimerRef.current = null;
      }
      const targetTerm = termId || activeSyncTermRef.current || DEFAULT_TERM_ID;
      if (customWebhookUrl && isValidAppsScriptWebhookUrl(customWebhookUrl)) {
        schoolConfigRef.current = {
          ...(schoolConfigRef.current ?? {
            schoolId: SCHOOL_ID,
            academicYear: '2025-2026',
            activeTerm: DEFAULT_TERM_ID,
            spreadsheetId: '',
            spreadsheetTitle: '',
            spreadsheetUrl: '',
            lastSyncedAt: '',
            lastSyncedBy: '',
            updatedByUid: userRef.current?.uid || '',
            updatedAt: null,
          }),
          liveSyncEnabled: true,
          liveWebhookUrl: customWebhookUrl.trim(),
        };
      }
      pendingSyncRef.current.syncAll = true;
      pendingSyncRef.current.includeSummary = true;
      pendingSyncRef.current.terms.add(targetTerm);
      return flushLiveSync(true);
    },
    [flushLiveSync]
  );

  const signInWithGoogle = useCallback(async () => {
    setSigningIn(true);
    setAuthError(null);
    try {
      const { accessToken } = await signInWithGoogleSheets();
      googleAccessTokenRef.current = accessToken;
      setGoogleAccessToken(accessToken);
    } catch (error) {
      const msg = error instanceof Error ? error.message : String(error);
      if (!msg.includes('popup-closed-by-user')) {
        setAuthError('ការចូលគណនី Google មានបញ្ហា។ សូមព្យាយាមម្តងទៀត។');
      }
    } finally {
      setSigningIn(false);
    }
  }, []);

  const connectGoogleSheets = useCallback(async (): Promise<string | null> => {
    setSigningIn(true);
    try {
      const { accessToken } = await signInWithGoogleSheets(true);
      googleAccessTokenRef.current = accessToken;
      setGoogleAccessToken(accessToken);
      return accessToken;
    } catch (error) {
      const msg = error instanceof Error ? error.message : String(error);
      if (msg.includes('popup-closed-by-user') || msg.includes('cancelled-popup-request')) {
        return null;
      }
      if (msg.includes('popup-blocked')) {
        throw new Error(
          'កម្មវិធីរុករកបានបិទផ្ទាំង Popup របស់ Google។ សូមអនុញ្ញាត Popup នៅលើរបារអាសយដ្ឋានខាងលើ ឬកំណត់ Share Google Sheet ជា «Anyone with the link (Viewer)» រួចចុចម្តងទៀត។'
        );
      }
      throw new Error(`មិនអាចភ្ជាប់សិទ្ធិ Google Sheets បានទេ (${msg})។ សូមព្យាយាមម្តងទៀត។`);
    } finally {
      setSigningIn(false);
    }
  }, []);

  const clearGoogleToken = useCallback(() => {
    clearGoogleAccessToken();
    googleAccessTokenRef.current = null;
    setGoogleAccessToken(null);
  }, []);

  const logout = useCallback(async () => {
    clearGoogleAccessToken();
    googleAccessTokenRef.current = null;
    setGoogleAccessToken(null);
    await signOut(auth);
  }, []);

  const addStudent = useCallback(
    async (rawInput: StudentInput): Promise<string> => {
      if (!canAccessSchoolData) throw new Error('សូមចូលប្រើប្រាស់ប្រព័ន្ធជាមុនសិន');
      assertFirestoreWriteAllowed();
      const clean = sanitizeStudentInput(rawInput);
      if (!clean.fullName) throw new Error('សូមបញ្ចូលឈ្មោះសិស្ស');

      const studentId = generateDocId('stu');
      const path = `students/${studentId}`;
      const actorUid = isVerifiedSignedIn && user ? user.uid : guestTeacherUid;
      const creatorName = (
        isVerifiedSignedIn && user?.displayName
          ? user.displayName
          : guestTeacherName.trim() || 'គ្រូមុខវិជ្ជា'
      )
        .trim()
        .slice(0, VALIDATION_LIMITS.displayNameMax);

      try {
        await setDoc(doc(db, 'students', studentId), {
          schoolId: SCHOOL_ID,
          studentCode: clean.studentCode,
          fullName: clean.fullName,
          gender: clean.gender,
          dob: clean.dob,
          grade: clean.grade,
          section: clean.section,
          createdByUid: actorUid,
          createdByName: creatorName,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
        scheduleLiveSync({
          targets: [{ grade: clean.grade, section: clean.section }],
          includeSummary: true,
        });
        return studentId;
      } catch (error) {
        handleFirestoreError(error, OperationType.CREATE, path);
      }
    },
    [
      canAccessSchoolData,
      guestTeacherName,
      guestTeacherScope,
      guestTeacherUid,
      isGuestSession,
      isVerifiedSignedIn,
      scheduleLiveSync,
      user,
    ]
  );

  const updateStudent = useCallback(
    async (studentId: string, rawInput: StudentInput): Promise<void> => {
      if (!user) throw new Error('សូមចូលគណនីជាមុនសិន');
      assertFirestoreWriteAllowed();
      const clean = sanitizeStudentInput(rawInput);
      if (!clean.fullName) throw new Error('សូមបញ្ចូលឈ្មោះសិស្ស');
      const prevStudent = studentsRef.current.find((s) => s.id === studentId);
      const path = `students/${studentId}`;
      try {
        await updateDoc(doc(db, 'students', studentId), {
          studentCode: clean.studentCode,
          fullName: clean.fullName,
          gender: clean.gender,
          dob: clean.dob,
          grade: clean.grade,
          section: clean.section,
          updatedAt: serverTimestamp(),
        });
        const targets: { grade: string; section: string }[] = [
          { grade: clean.grade, section: clean.section },
        ];
        if (prevStudent) {
          targets.push({ grade: prevStudent.grade, section: prevStudent.section });
        }
        scheduleLiveSync({
          targets,
          includeSummary: true,
        });
      } catch (error) {
        handleFirestoreError(error, OperationType.UPDATE, path);
      }
    },
    [scheduleLiveSync, user]
  );

  const deleteStudent = useCallback(
    async (studentId: string): Promise<void> => {
      if (!user) throw new Error('សូមចូលគណនីជាមុនសិន');
      assertFirestoreWriteAllowed();
      const prevStudent = studentsRef.current.find((s) => s.id === studentId);
      const path = `students/${studentId}`;
      try {
        await deleteDoc(doc(db, 'students', studentId));
        scheduleLiveSync({
          targets: prevStudent
            ? [{ grade: prevStudent.grade, section: prevStudent.section }]
            : [],
          syncAll: !prevStudent,
          includeSummary: true,
        });
      } catch (error) {
        handleFirestoreError(error, OperationType.DELETE, path);
      }
    },
    [scheduleLiveSync, user]
  );

  const deleteAllStudents = useCallback(
    async (options?: {
      grade?: string;
      section?: string;
      alsoDeleteScores?: boolean;
      onProgress?: (done: number, total: number) => void;
    }): Promise<{ deletedStudents: number; deletedScores: number }> => {
      if (!user || !isVerifiedSignedIn) {
        throw new Error('សូមចូលគណនីរដ្ឋបាលជាមុនសិន។');
      }
      if (!isAdmin) {
        throw new Error('មានតែរដ្ឋបាលសាលារៀនប៉ុណ្ណោះដែលអាចលុបបញ្ជីឈ្មោះសិស្សទាំងអស់បាន។');
      }
      assertFirestoreWriteAllowed();

      const targetStudents = rawStudentsRef.current.filter((st) => {
        if (options?.grade && st.grade !== options.grade) return false;
        if (options?.section && st.section !== options.section) return false;
        return true;
      });

      if (targetStudents.length === 0) {
        return { deletedStudents: 0, deletedScores: 0 };
      }

      const targetStudentIds = new Set(targetStudents.map((s) => s.id));
      const alsoDeleteScores = options?.alsoDeleteScores !== false;
      const targetScores = alsoDeleteScores
        ? Array.from(scoresByDocIdRef.current.values()).filter((sc) =>
            targetStudentIds.has(sc.studentId)
          )
        : [];

      type DeleteOp = { col: 'students' | 'scores'; id: string };
      const ops: DeleteOp[] = [
        ...targetScores.map((sc) => ({ col: 'scores' as const, id: sc.id })),
        ...targetStudents.map((st) => ({ col: 'students' as const, id: st.id })),
      ];

      const chunkSize = 350;
      for (let i = 0; i < ops.length; i += chunkSize) {
        const chunk = ops.slice(i, i + chunkSize);
        const batch = writeBatch(db);
        for (const op of chunk) {
          batch.delete(doc(db, op.col, op.id));
        }
        try {
          await batch.commit();
        } catch (error) {
          handleFirestoreError(error, OperationType.DELETE, 'students');
        }
        options?.onProgress?.(Math.min(i + chunk.length, ops.length), ops.length);
      }

      if (schoolConfigRef.current?.sheetSyncMode !== 'month_tabs') {
        scheduleLiveSync({ syncAll: true, includeSummary: true });
      }

      return {
        deletedStudents: targetStudents.length,
        deletedScores: targetScores.length,
      };
    },
    [isAdmin, isVerifiedSignedIn, scheduleLiveSync, user]
  );

  const cleanupBogusStudents = useCallback(async (): Promise<{
    deletedStudents: number;
    deletedScores: number;
  }> => {
    const activeUser = userRef.current;
    if (
      !activeUser ||
      !isVerifiedSignedInRef.current ||
      !isAdminRef.current ||
      isFirestoreQuotaExceeded()
    ) {
      return { deletedStudents: 0, deletedScores: 0 };
    }

    const bogusStudents = rawStudentsRef.current.filter(isLikelyBogusImportedStudent);
    if (bogusStudents.length === 0) {
      return { deletedStudents: 0, deletedScores: 0 };
    }

    const bogusIds = new Set(bogusStudents.map((s) => s.id));
    const bogusScores = Array.from(scoresByDocIdRef.current.values()).filter((sc) =>
      bogusIds.has(sc.studentId)
    );

    type DeleteOp = { col: 'students' | 'scores'; id: string };
    const ops: DeleteOp[] = [
      ...bogusScores.map((sc) => ({ col: 'scores' as const, id: sc.id })),
      ...bogusStudents.map((st) => ({ col: 'students' as const, id: st.id })),
    ];

    const chunkSize = 350;
    for (let i = 0; i < ops.length; i += chunkSize) {
      const chunk = ops.slice(i, i + chunkSize);
      const batch = writeBatch(db);
      for (const op of chunk) {
        batch.delete(doc(db, op.col, op.id));
      }
      try {
        await batch.commit();
      } catch (error) {
        handleFirestoreError(error, OperationType.DELETE, 'students');
      }
    }

    if (schoolConfigRef.current?.sheetSyncMode !== 'month_tabs') {
      scheduleLiveSync({ syncAll: true, includeSummary: true });
    }

    return {
      deletedStudents: bogusStudents.length,
      deletedScores: bogusScores.length,
    };
  }, [scheduleLiveSync]);

  const importStudentsBatch = useCallback(
    async (
      inputs: StudentInput[],
      onProgress?: (done: number, total: number) => void
    ): Promise<number> => {
      if (!user) throw new Error('សូមចូលគណនីជាមុនសិន');
      assertFirestoreWriteAllowed();
      const creatorName = (user.displayName || 'រដ្ឋបាលសាលា')
        .trim()
        .slice(0, VALIDATION_LIMITS.displayNameMax);

      const chunkSize = 350;
      let imported = 0;

      for (let i = 0; i < inputs.length; i += chunkSize) {
        const chunk = inputs.slice(i, i + chunkSize);
        const batch = writeBatch(db);

        for (const item of chunk) {
          const clean = sanitizeStudentInput(item);
          if (!clean.fullName) continue;
          const studentId = generateDocId('stu');
          batch.set(doc(db, 'students', studentId), {
            schoolId: SCHOOL_ID,
            studentCode: clean.studentCode,
            fullName: clean.fullName,
            gender: clean.gender,
            dob: clean.dob,
            grade: clean.grade,
            section: clean.section,
            createdByUid: user.uid,
            createdByName: creatorName,
            createdAt: serverTimestamp(),
            updatedAt: serverTimestamp(),
          });
          imported += 1;
        }

        try {
          await batch.commit();
        } catch (error) {
          handleFirestoreError(error, OperationType.WRITE, 'students');
        }
        onProgress?.(Math.min(i + chunk.length, inputs.length), inputs.length);
      }

      if (imported > 0) {
        scheduleLiveSync({
          syncAll: true,
          includeSummary: true,
        });
      }

      return imported;
    },
    [scheduleLiveSync, user]
  );

  const saveScore = useCallback(
    async (params: {
      studentId: string;
      subjectId: SubjectId;
      term: string;
      score: number | null;
      maxScore: number;
      note?: string;
      teacherLabel?: string;
    }): Promise<void> => {
      if (!canAccessSchoolData) throw new Error('សូមចូលប្រើប្រាស់ប្រព័ន្ធជាមុនសិន');
      if (isScoreEntryClosedRef.current) {
        throw new Error('ការបញ្ចូលពិន្ទុត្រូវបានបិទជាបណ្តោះអាសន្ន។ សូមទាក់ទងរដ្ឋបាលសាលាដើម្បីបើកវិញ។');
      }
      assertFirestoreWriteAllowed();

      const { studentId, subjectId, term, score, maxScore, note = '', teacherLabel } = params;

      const clampedMax = Math.min(Math.max(Number(maxScore) || 100, 1), VALIDATION_LIMITS.maxAllowedScore);
      const validScore =
        score === null || Number.isNaN(score)
          ? null
          : Math.round(Math.min(Math.max(score, 0), clampedMax) * 100) / 100;
      const safeNote = note.trim().slice(0, VALIDATION_LIMITS.noteMax);
      const actorUid = isVerifiedSignedIn && user ? user.uid : guestTeacherUid;
      const updaterName = (
        (isGuestSession ? guestTeacherName.trim() : '') ||
        teacherLabel?.trim() ||
        (isVerifiedSignedIn && user?.displayName ? user.displayName : 'គ្រូមុខវិជ្ជា')
      )
        .trim()
        .slice(0, VALIDATION_LIMITS.displayNameMax);

      const docId = buildScoreDocId(term, subjectId, studentId);
      const path = `scores/${docId}`;
      const scoreRef = doc(db, 'scores', docId);
      const alreadyExists = scoresByDocId.has(docId);

      const triggerScoreLiveSync = () => {
        const existingRec = scoresByDocIdRef.current.get(docId);
        const updatedMap = new Map(scoresByDocIdRef.current);
        updatedMap.set(docId, {
          id: docId,
          schoolId: SCHOOL_ID,
          studentId,
          subjectId,
          term,
          score: validScore,
          maxScore: clampedMax,
          note: safeNote,
          createdByUid: existingRec?.createdByUid ?? actorUid,
          updatedByUid: actorUid,
          updatedByName: updaterName,
          createdAt: existingRec?.createdAt ?? null,
          updatedAt: null,
        });
        scoresByDocIdRef.current = updatedMap;

        const student = studentsRef.current.find((s) => s.id === studentId);
        scheduleLiveSync({
          targets: student ? [{ grade: student.grade, section: student.section }] : [],
          term,
          includeSummary: true,
        });
      };

      try {
        if (alreadyExists) {
          await updateDoc(scoreRef, {
            score: validScore,
            maxScore: clampedMax,
            note: safeNote,
            updatedByUid: actorUid,
            updatedByName: updaterName,
            updatedAt: serverTimestamp(),
          });
        } else {
          await setDoc(scoreRef, {
            schoolId: SCHOOL_ID,
            studentId,
            subjectId,
            term,
            score: validScore,
            maxScore: clampedMax,
            note: safeNote,
            createdByUid: actorUid,
            updatedByUid: actorUid,
            updatedByName: updaterName,
            createdAt: serverTimestamp(),
            updatedAt: serverTimestamp(),
          });
        }
        triggerScoreLiveSync();
      } catch (error) {
        // Fallback if doc was created concurrently by another user
        const errMsg = error instanceof Error ? error.message : String(error);
        if (!alreadyExists && errMsg.includes('PERMISSION_DENIED')) {
          try {
            await updateDoc(scoreRef, {
              score: validScore,
              maxScore: clampedMax,
              note: safeNote,
              updatedByUid: actorUid,
              updatedByName: updaterName,
              updatedAt: serverTimestamp(),
            });
            triggerScoreLiveSync();
            return;
          } catch (retryError) {
            handleFirestoreError(retryError, OperationType.UPDATE, path);
          }
        }
        handleFirestoreError(error, alreadyExists ? OperationType.UPDATE : OperationType.CREATE, path);
      }
    },
    [
      canAccessSchoolData,
      guestTeacherName,
      guestTeacherUid,
      isGuestSession,
      isVerifiedSignedIn,
      scheduleLiveSync,
      scoresByDocId,
      user,
    ]
  );

  const clearScoresBatch = useCallback(
    async (params: {
      studentIds: string[];
      subjectId: SubjectId;
      term: string;
      maxScore: number;
      teacherLabel?: string;
    }): Promise<number> => {
      if (!canAccessSchoolData) throw new Error('សូមចូលប្រើប្រាស់ប្រព័ន្ធជាមុនសិន');
      if (isScoreEntryClosedRef.current) {
        throw new Error('ការបញ្ចូលពិន្ទុត្រូវបានបិទជាបណ្តោះអាសន្ន។ សូមទាក់ទងរដ្ឋបាលសាលាដើម្បីបើកវិញ។');
      }
      assertFirestoreWriteAllowed();

      const { studentIds, subjectId, term, maxScore, teacherLabel } = params;

      const clampedMax = Math.min(Math.max(Number(maxScore) || 100, 1), VALIDATION_LIMITS.maxAllowedScore);
      const actorUid = isVerifiedSignedIn && user ? user.uid : guestTeacherUid;
      const updaterName = (
        (isGuestSession ? guestTeacherName.trim() : '') ||
        teacherLabel?.trim() ||
        (isVerifiedSignedIn && user?.displayName ? user.displayName : 'គ្រូមុខវិជ្ជា')
      )
        .trim()
        .slice(0, VALIDATION_LIMITS.displayNameMax);

      const docsToClear: { docId: string; studentId: string }[] = [];
      for (const studentId of studentIds) {
        const docId = buildScoreDocId(term, subjectId, studentId);
        const existing = scoresByDocIdRef.current.get(docId);
        if (existing && (existing.score !== null || (existing.note ?? '') !== '')) {
          docsToClear.push({ docId, studentId });
        }
      }

      if (docsToClear.length === 0) {
        return 0;
      }

      const chunkSize = 350;
      for (let i = 0; i < docsToClear.length; i += chunkSize) {
        const chunk = docsToClear.slice(i, i + chunkSize);
        const batch = writeBatch(db);
        for (const item of chunk) {
          batch.update(doc(db, 'scores', item.docId), {
            score: null,
            maxScore: clampedMax,
            note: '',
            updatedByUid: actorUid,
            updatedByName: updaterName,
            updatedAt: serverTimestamp(),
          });
        }
        try {
          await batch.commit();
        } catch (error) {
          handleFirestoreError(error, OperationType.WRITE, 'scores');
        }
      }

      const syncTargets: { grade: string; section: string }[] = [];
      const seenClasses = new Set<string>();
      for (const item of docsToClear) {
        const st = studentsRef.current.find((s) => s.id === item.studentId);
        if (st) {
          const key = `${st.grade}__${st.section}`;
          if (!seenClasses.has(key)) {
            seenClasses.add(key);
            syncTargets.push({ grade: st.grade, section: st.section });
          }
        }
      }
      scheduleLiveSync({
        targets: syncTargets,
        term,
        includeSummary: true,
      });

      return docsToClear.length;
    },
    [
      canAccessSchoolData,
      guestTeacherName,
      guestTeacherUid,
      isGuestSession,
      isVerifiedSignedIn,
      scheduleLiveSync,
      user,
    ]
  );

  const saveTeacherAssignment = useCallback(
    async (params: {
      grade: GradeLevel;
      section: string;
      subjectId: SubjectId;
      teacherName: string;
    }): Promise<void> => {
      if (!canAccessSchoolData) throw new Error('សូមចូលប្រើប្រាស់ប្រព័ន្ធជាមុនសិន');
      assertFirestoreWriteAllowed();
      const cleanSection = normalizeSection(params.section) || 'A';
      const normalizedGrade = normalizeLegacyGrade(params.grade, cleanSection);
      const cleanName = params.teacherName.trim().slice(0, VALIDATION_LIMITS.displayNameMax);
      const docId = buildAssignmentDocId(normalizedGrade, cleanSection, params.subjectId);
      const path = `teacher_assignments/${docId}`;
      const ref = doc(db, 'teacher_assignments', docId);
      const existingAssignment = firestoreAssignmentsByDocId.get(docId);
      const alreadyExistsInFirestore = Boolean(existingAssignment);
      if (existingAssignment && existingAssignment.teacherName === cleanName) {
        return;
      }
      const actorUid = isVerifiedSignedIn && user ? user.uid : guestTeacherUid;

      const triggerAssignmentLiveSync = () => {
        scheduleLiveSync({
          targets: [{ grade: normalizedGrade, section: cleanSection }],
          includeSummary: true,
        });
      };

      try {
        if (alreadyExistsInFirestore) {
          await updateDoc(ref, {
            teacherName: cleanName,
            updatedByUid: actorUid,
            updatedAt: serverTimestamp(),
          });
        } else {
          await setDoc(ref, {
            schoolId: SCHOOL_ID,
            grade: normalizedGrade,
            section: cleanSection,
            subjectId: params.subjectId,
            teacherName: cleanName,
            createdByUid: actorUid,
            updatedByUid: actorUid,
            createdAt: serverTimestamp(),
            updatedAt: serverTimestamp(),
          });
        }
        triggerAssignmentLiveSync();
      } catch (error) {
        const errMsg = error instanceof Error ? error.message : String(error);
        if (!alreadyExistsInFirestore && errMsg.includes('PERMISSION_DENIED')) {
          try {
            await updateDoc(ref, {
              teacherName: cleanName,
              updatedByUid: actorUid,
              updatedAt: serverTimestamp(),
            });
            triggerAssignmentLiveSync();
            return;
          } catch (retryError) {
            handleFirestoreError(retryError, OperationType.UPDATE, path);
          }
        }
        handleFirestoreError(
          error,
          alreadyExistsInFirestore ? OperationType.UPDATE : OperationType.CREATE,
          path
        );
      }
    },
    [
      canAccessSchoolData,
      firestoreAssignmentsByDocId,
      guestTeacherUid,
      isVerifiedSignedIn,
      scheduleLiveSync,
      user,
    ]
  );

  const saveSchoolProfile = useCallback(
    async (profile: {
      schoolName: string;
      schoolSubtitle?: string;
      schoolLocation?: string;
      adminEmails?: string[];
    }): Promise<void> => {
      if (!user || !isVerifiedSignedIn) {
        throw new Error('សូមចូលគណនី Google Email ជាមុនសិន។');
      }
      assertFirestoreWriteAllowed();
      const cleanName = profile.schoolName
        .trim()
        .slice(0, VALIDATION_LIMITS.schoolNameMax);
      if (!cleanName) {
        throw new Error('សូមបញ្ចូលឈ្មោះសាលារៀន។');
      }
      const cleanSubtitle = (
        profile.schoolSubtitle ??
        schoolConfigRef.current?.schoolSubtitle ??
        DEFAULT_SCHOOL_SUBTITLE
      )
        .trim()
        .slice(0, VALIDATION_LIMITS.schoolSubtitleMax);
      const cleanLocation = (
        profile.schoolLocation ??
        schoolConfigRef.current?.schoolLocation ??
        DEFAULT_SCHOOL_LOCATION
      )
        .trim()
        .slice(0, VALIDATION_LIMITS.schoolLocationMax);

      const cleanAdminEmails =
        isAdmin && Array.isArray(profile.adminEmails)
          ? Array.from(
              new Set(
                profile.adminEmails
                  .map((e) => e.trim().toLowerCase())
                  .filter((e) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e))
              )
            ).slice(0, 20)
          : undefined;

      const configRef = doc(db, 'school_config', SCHOOL_ID);
      const path = `school_config/${SCHOOL_ID}`;
      try {
        const existingSnap = await getDoc(configRef);
        if (!existingSnap.exists()) {
          await setDoc(configRef, {
            schoolId: SCHOOL_ID,
            schoolName: cleanName,
            schoolSubtitle: cleanSubtitle,
            schoolLocation: cleanLocation,
            primaryAdminUid: user.uid,
            adminEmails:
              cleanAdminEmails ??
              (user.email ? [user.email.trim().toLowerCase()] : []),
            academicYear: '2026-2027',
            activeTerm: DEFAULT_TERM_ID,
            spreadsheetId: '',
            spreadsheetTitle: '',
            spreadsheetUrl: '',
            sheetSyncMode: 'month_tabs',
            termSheetTabMap: {},
            liveSyncEnabled: true,
            liveWebhookUrl: '',
            lastSyncedAt: '',
            lastSyncedBy: '',
            updatedByUid: user.uid,
            updatedAt: serverTimestamp(),
          });
        } else {
          const updates: Record<string, unknown> = {
            schoolName: cleanName,
            schoolSubtitle: cleanSubtitle,
            schoolLocation: cleanLocation,
            updatedByUid: user.uid,
            updatedAt: serverTimestamp(),
          };
          if (cleanAdminEmails !== undefined) {
            updates.adminEmails = cleanAdminEmails;
          }
          await updateDoc(configRef, updates);
        }
      } catch (error) {
        handleFirestoreError(error, OperationType.WRITE, path);
      }
    },
    [isAdmin, isVerifiedSignedIn, user]
  );

  const saveSheetTabMapping = useCallback(
    async (settings: {
      sheetSyncMode: SheetSyncMode;
      termSheetTabMap: Record<string, string>;
    }): Promise<void> => {
      if (!user || !isVerifiedSignedIn) {
        throw new Error('សូមចូលគណនី Google ជាមុនសិន។');
      }
      assertFirestoreWriteAllowed();
      const cleanMap: Record<string, string> = {};
      for (const [k, v] of Object.entries(settings.termSheetTabMap)) {
        const cleanKey = k.trim().slice(0, 20);
        const cleanVal = v.trim().slice(0, 100);
        if (cleanKey && cleanVal && Object.keys(cleanMap).length < 24) {
          cleanMap[cleanKey] = cleanVal;
        }
      }

      const configRef = doc(db, 'school_config', SCHOOL_ID);
      const path = `school_config/${SCHOOL_ID}`;
      try {
        const existingSnap = await getDoc(configRef);
        if (!existingSnap.exists()) {
          await setDoc(configRef, {
            schoolId: SCHOOL_ID,
            schoolName: DEFAULT_SCHOOL_NAME,
            schoolSubtitle: DEFAULT_SCHOOL_SUBTITLE,
            schoolLocation: DEFAULT_SCHOOL_LOCATION,
            academicYear: '2026-2027',
            activeTerm: DEFAULT_TERM_ID,
            spreadsheetId: '',
            spreadsheetTitle: '',
            spreadsheetUrl: '',
            sheetSyncMode: settings.sheetSyncMode,
            termSheetTabMap: cleanMap,
            liveSyncEnabled: true,
            liveWebhookUrl: '',
            lastSyncedAt: '',
            lastSyncedBy: '',
            updatedByUid: user.uid,
            updatedAt: serverTimestamp(),
          });
        } else {
          await updateDoc(configRef, {
            sheetSyncMode: settings.sheetSyncMode,
            termSheetTabMap: cleanMap,
            updatedByUid: user.uid,
            updatedAt: serverTimestamp(),
          });
        }
        if (schoolConfigRef.current) {
          schoolConfigRef.current = {
            ...schoolConfigRef.current,
            sheetSyncMode: settings.sheetSyncMode,
            termSheetTabMap: cleanMap,
          };
        }
      } catch (error) {
        handleFirestoreError(error, OperationType.WRITE, path);
      }
    },
    [isVerifiedSignedIn, user]
  );

  const saveSchoolSpreadsheet = useCallback(
    async (meta: {
      spreadsheetId: string;
      spreadsheetTitle: string;
      spreadsheetUrl: string;
      sheetSyncMode?: SheetSyncMode;
      termSheetTabMap?: Record<string, string>;
    }): Promise<void> => {
      if (!user) throw new Error('សូមចូលគណនីជាមុនសិន');
      assertFirestoreWriteAllowed();
      const configRef = doc(db, 'school_config', SCHOOL_ID);
      const path = `school_config/${SCHOOL_ID}`;
      const safeId = meta.spreadsheetId.trim().slice(0, 120);
      const safeTitle = meta.spreadsheetTitle.trim().slice(0, 200);
      const safeUrl = meta.spreadsheetUrl.trim().slice(0, 300);

      try {
        const existingSnap = await getDoc(configRef);
        if (!existingSnap.exists()) {
          const newConfigData = {
            schoolId: SCHOOL_ID,
            schoolName: DEFAULT_SCHOOL_NAME,
            schoolSubtitle: DEFAULT_SCHOOL_SUBTITLE,
            schoolLocation: DEFAULT_SCHOOL_LOCATION,
            academicYear: '2026-2027',
            activeTerm: DEFAULT_TERM_ID,
            spreadsheetId: safeId,
            spreadsheetTitle: safeTitle,
            spreadsheetUrl: safeUrl,
            sheetSyncMode: meta.sheetSyncMode ?? 'month_tabs',
            termSheetTabMap: meta.termSheetTabMap ?? {},
            liveSyncEnabled: true,
            liveWebhookUrl: '',
            lastSyncedAt: '',
            lastSyncedBy: '',
            updatedByUid: user.uid,
            updatedAt: serverTimestamp(),
          };
          await setDoc(configRef, newConfigData);
          schoolConfigRef.current = {
            ...(newConfigData as unknown as SchoolConfig),
            updatedAt: null,
          };
        } else {
          const existingData = existingSnap.data() as SchoolConfig;
          const isSwitchingSheet = Boolean(
            existingData.spreadsheetId && existingData.spreadsheetId !== safeId
          );
          if (isSwitchingSheet) {
            publicWorkbookCacheRef.current = null;
          }
          const updates: Record<string, unknown> = {
            spreadsheetId: safeId,
            spreadsheetTitle: safeTitle,
            spreadsheetUrl: safeUrl,
            updatedByUid: user.uid,
            updatedAt: serverTimestamp(),
          };
          if (meta.sheetSyncMode !== undefined) {
            updates.sheetSyncMode = meta.sheetSyncMode;
          }
          if (meta.termSheetTabMap !== undefined) {
            updates.termSheetTabMap = meta.termSheetTabMap;
          } else if (isSwitchingSheet) {
            updates.termSheetTabMap = {};
          }
          if (isAdmin && existingData.liveSyncEnabled === undefined) {
            updates.liveSyncEnabled = true;
          }
          await updateDoc(configRef, updates);
          schoolConfigRef.current = {
            ...existingData,
            spreadsheetId: safeId,
            spreadsheetTitle: safeTitle,
            spreadsheetUrl: safeUrl,
            sheetSyncMode: meta.sheetSyncMode ?? existingData.sheetSyncMode ?? 'month_tabs',
            termSheetTabMap:
              meta.termSheetTabMap !== undefined
                ? meta.termSheetTabMap
                : isSwitchingSheet
                ? {}
                : existingData.termSheetTabMap,
            liveSyncEnabled:
              isAdmin && existingData.liveSyncEnabled === undefined
                ? true
                : existingData.liveSyncEnabled,
          };
        }
      } catch (error) {
        handleFirestoreError(error, OperationType.WRITE, path);
      }
    },
    [isAdmin, user]
  );

  const pullStudentsFromLinkedSheet = useCallback(
    async (params?: {
      spreadsheetId?: string;
      allowOAuthPrompt?: boolean;
      defaultGrade?: GradeLevel;
      defaultSection?: string;
      targetTab?: string;
      autoImportNew?: boolean;
      reconcileExactWithSheet?: boolean;
      replaceAllExisting?: boolean;
      customToken?: string | null;
      existingTitle?: string;
    }): Promise<{
      status: 'imported' | 'already_synced' | 'empty' | 'needs_oauth' | 'preview';
      title: string;
      sheetTitles: string[];
      sourceTabs: string[];
      rows: ParsedSheetStudentRow[];
      skippedRows?: SkippedSheetStudentRow[];
      extraInDbStudents?: {
        id: string;
        fullName: string;
        grade: GradeLevel;
        section: string;
        studentCode: string;
      }[];
      importedCount: number;
      extraInDbCount: number;
      removedExtraCount: number;
      autoMappedTabs: Record<string, string>;
    }> => {
      const activeUser = userRef.current;
      if (!activeUser || !isVerifiedSignedInRef.current) {
        throw new Error('សូមចូលគណនី Google ជាមុនសិន។');
      }
      if (params?.replaceAllExisting && !isAdminRef.current) {
        throw new Error('មានតែរដ្ឋបាលសាលារៀនប៉ុណ្ណោះដែលអាចសម្អាត និងជំនួសបញ្ជីឈ្មោះសិស្សទាំងអស់បាន។');
      }

      const cfg = schoolConfigRef.current;
      const sheetId = (params?.spreadsheetId || cfg?.spreadsheetId || '').trim();
      if (!sheetId) {
        throw new Error('មិនទាន់មានលីង Google Sheet ដែលបានភ្ជាប់នៅឡើយទេ។');
      }

      let token =
        params?.customToken !== undefined ? params.customToken : googleAccessTokenRef.current;
      let sheetTitle = params?.existingTitle || cfg?.spreadsheetTitle || '';
      let sheetUrl = cfg?.spreadsheetUrl || buildSpreadsheetUrl(sheetId);
      let sheetTitles: string[] = [];
      let sourceTabs: string[] = [];
      let tabData: { title: string; rows: string[][] }[] = [];
      const targetTab = (params?.targetTab || '__AUTO__').trim();

      const loadViaOAuthToken = async (oauthToken: string) => {
        const meta = await fetchSpreadsheetMeta(sheetId, oauthToken);
        sheetTitle = meta.title;
        sheetUrl = meta.spreadsheetUrl;
        sheetTitles = meta.sheetTitles;
        const chosenTabs = resolveRequestedStudentTabs(meta.sheetTitles, targetTab);
        sourceTabs = chosenTabs;
        const loaded: { title: string; rows: string[][] }[] = [];
        for (const tabTitle of chosenTabs) {
          const rows = await fetchSheetTabValues(sheetId, oauthToken, tabTitle);
          loaded.push({ title: tabTitle, rows });
        }
        return loaded;
      };

      if (token) {
        try {
          tabData = await loadViaOAuthToken(token);
        } catch (err) {
          if (err instanceof SheetsAuthExpiredError) {
            clearGoogleToken();
            token = null;
          } else {
            throw err;
          }
        }
      }

      if (!token && tabData.length === 0) {
        const idToken = await activeUser.getIdToken();
        const pub = await fetchPublicSpreadsheetWorkbook(sheetId, idToken);
        if (pub.ok && Array.isArray(pub.tabs)) {
          if (pub.title) sheetTitle = pub.title;
          sheetTitles = pub.sheetTitles ?? pub.tabs.map((t) => t.title);
          const chosenTabs = resolveRequestedStudentTabs(sheetTitles, targetTab);
          const chosenSet = new Set(chosenTabs);
          tabData = pub.tabs.filter((t) => chosenSet.has(t.title));
          sourceTabs = tabData.map((t) => t.title);
        } else if (pub.error && !pub.requiresOAuth) {
          throw new Error(pub.error);
        } else {
          if (!params?.allowOAuthPrompt) {
            return {
              status: 'needs_oauth',
              title: sheetTitle,
              sheetTitles: [],
              sourceTabs: [],
              rows: [],
              importedCount: 0,
              extraInDbCount: 0,
              removedExtraCount: 0,
              autoMappedTabs: {},
            };
          }
          let promptedToken: string | null = null;
          try {
            promptedToken = await connectGoogleSheets();
          } catch (oauthErr) {
            const oauthMsg = oauthErr instanceof Error ? oauthErr.message : String(oauthErr);
            if (oauthMsg.includes('Popup') || oauthMsg.includes('popup-blocked')) {
              return {
                status: 'needs_oauth',
                title: sheetTitle,
                sheetTitles: [],
                sourceTabs: [],
                rows: [],
                importedCount: 0,
                extraInDbCount: 0,
                removedExtraCount: 0,
                autoMappedTabs: {},
              };
            }
            throw oauthErr;
          }
          if (!promptedToken) {
            return {
              status: 'needs_oauth',
              title: sheetTitle,
              sheetTitles: [],
              sourceTabs: [],
              rows: [],
              importedCount: 0,
              extraInDbCount: 0,
              removedExtraCount: 0,
              autoMappedTabs: {},
            };
          }
          tabData = await loadViaOAuthToken(promptedToken);
        }
      }

      const autoMappedTabs = autoMapTermsToSheetTabs(sheetTitles);
      const existingTermMap = cfg?.termSheetTabMap ?? {};
      const hasNewAutoMapping = Object.entries(autoMappedTabs).some(
        ([k, v]) => Boolean(v) && !existingTermMap[k]
      );
      const spreadsheetTitleChanged = Boolean(
        sheetTitle && sheetTitle !== (cfg?.spreadsheetTitle || '')
      );
      if (
        sheetTitles.length > 0 &&
        (hasNewAutoMapping || spreadsheetTitleChanged) &&
        !isFirestoreQuotaExceeded()
      ) {
        const mergedMap = { ...autoMappedTabs, ...existingTermMap };
        try {
          await saveSchoolSpreadsheet({
            spreadsheetId: sheetId,
            spreadsheetTitle: sheetTitle || `ពិន្ទុសិស្ស — ${cfg?.schoolName || DEFAULT_SCHOOL_NAME}`,
            spreadsheetUrl: sheetUrl,
            sheetSyncMode: cfg?.sheetSyncMode ?? 'month_tabs',
            termSheetTabMap: mergedMap,
          });
        } catch {
          // Non-fatal metadata update
        }
      }

      const willReplaceAll = Boolean(
        params?.replaceAllExisting && params?.autoImportNew !== false && isAdminRef.current
      );

      const parsedPerTab = tabData.map((tab) => {
        const report = parseStudentsFromSheetValuesWithReport({
          rows: tab.rows,
          defaultGrade: params?.defaultGrade ?? '7',
          defaultSection: params?.defaultSection ?? 'A',
          tabTitle: tab.title,
          existingStudents: studentsRef.current,
        });
        const uniqueClasses = new Set(
          report.rows.map((r) => `${r.grade}__${normalizeSection(r.section)}`)
        );
        return {
          title: tab.title,
          parsed: report.rows,
          skipped: report.skippedRows,
          classCount: uniqueClasses.size,
        };
      });

      const isExplicitAllTabs = targetTab === '__ALL_TABS__';
      let tabsToMerge = parsedPerTab;
      if (!isExplicitAllTabs && parsedPerTab.length > 1) {
        const nonEmptyTabs = parsedPerTab
          .filter((t) => t.parsed.length > 0)
          .sort((a, b) => b.parsed.length - a.parsed.length);
        if (nonEmptyTabs.length > 0) {
          const picked: typeof nonEmptyTabs = [];
          const coveredClasses = new Set<string>();
          for (const tab of nonEmptyTabs) {
            const tabClasses = new Set(
              tab.parsed.map((r) => `${r.grade}__${normalizeSection(r.section)}`)
            );
            if (picked.length === 0) {
              picked.push(tab);
              for (const clsKey of tabClasses) coveredClasses.add(clsKey);
              continue;
            }
            let overlapCount = 0;
            for (const clsKey of tabClasses) {
              if (coveredClasses.has(clsKey)) overlapCount += 1;
            }
            const overlapThreshold = Math.max(1, Math.ceil(tabClasses.size * 0.4));
            if (overlapCount < overlapThreshold) {
              picked.push(tab);
              for (const clsKey of tabClasses) coveredClasses.add(clsKey);
            }
          }
          tabsToMerge = picked;
          sourceTabs = picked.map((t) => t.title);
        }
      }

      const merged: ParsedSheetStudentRow[] = [];
      const mergedSkipped: SkippedSheetStudentRow[] = [];
      const seenKeys = new Set<string>();
      for (const tab of tabsToMerge) {
        mergedSkipped.push(...tab.skipped);
        const tabBaseKeys = new Set<string>();
        for (const row of tab.parsed) {
          const key = `${normalizeSheetMatchText(row.fullName)}__${row.grade}__${normalizeSection(row.section)}`;
          if (seenKeys.has(key)) continue;
          tabBaseKeys.add(key);
          merged.push(row);
        }
        for (const k of tabBaseKeys) seenKeys.add(k);
      }

      if (merged.length === 0) {
        return {
          status: 'empty',
          title: sheetTitle,
          sheetTitles,
          sourceTabs,
          rows: [],
          skippedRows: mergedSkipped,
          extraInDbStudents: [],
          importedCount: 0,
          extraInDbCount: 0,
          removedExtraCount: 0,
          autoMappedTabs,
        };
      }

      const remainingSheetCounts = new Map<string, number>();
      for (const r of merged) {
        const key = `${normalizeSheetMatchText(r.fullName)}__${r.grade}__${normalizeSection(r.section)}`;
        remainingSheetCounts.set(key, (remainingSheetCounts.get(key) ?? 0) + 1);
      }
      const extraInDb: Student[] = [];
      for (const st of studentsRef.current) {
        const key = `${normalizeSheetMatchText(st.fullName)}__${st.grade}__${normalizeSection(st.section)}`;
        const remaining = remainingSheetCounts.get(key) ?? 0;
        if (remaining > 0) {
          remainingSheetCounts.set(key, remaining - 1);
        } else {
          extraInDb.push(st);
        }
      }

      const extraInDbSummary = extraInDb.map((st) => ({
        id: st.id,
        fullName: st.fullName,
        grade: st.grade,
        section: st.section,
        studentCode: st.studentCode,
      }));

      if (params?.autoImportNew === false) {
        return {
          status: 'preview',
          title: sheetTitle,
          sheetTitles,
          sourceTabs,
          rows: merged,
          skippedRows: mergedSkipped,
          extraInDbStudents: extraInDbSummary,
          importedCount: 0,
          extraInDbCount: extraInDb.length,
          removedExtraCount: 0,
          autoMappedTabs,
        };
      }

      if (isFirestoreQuotaExceeded()) {
        throw new Error(
          'ប្រព័ន្ធបានប្រើប្រាស់ចំនួនការសរសេរទិន្នន័យប្រចាំថ្ងៃរបស់ Firestore (Free Tier) អស់កំណត់ហើយ។ សូមរង់ចាំថ្ងៃស្អែក (ម៉ោងអធ្រាត្រ Pacific) ឬបើក Blaze Plan ដើម្បីរក្សាទុកទិន្នន័យ។'
        );
      }

      let removedExtraCount = 0;
      let updatedMatchedCount = 0;
      let remainingExtraCount = extraInDb.length;
      let rowsToImport = merged.filter((r) => !r.isDuplicate);

      if (willReplaceAll) {
        // Smart Diff Reconcile: keep unchanged students & their scores intact to save Firestore write quota
        const poolByKey = new Map<string, Student[]>();
        for (const st of studentsRef.current) {
          const key = `${normalizeSheetMatchText(st.fullName)}__${st.grade}__${normalizeSection(st.section)}`;
          const arr = poolByKey.get(key);
          if (arr) arr.push(st);
          else poolByKey.set(key, [st]);
        }

        const matchedIds = new Set<string>();
        const updatesToApply: { id: string; data: Partial<StudentInput> }[] = [];
        const missingFromDb: ParsedSheetStudentRow[] = [];

        for (const row of merged) {
          const key = `${normalizeSheetMatchText(row.fullName)}__${row.grade}__${normalizeSection(row.section)}`;
          const candidates = poolByKey.get(key);
          let matched: Student | undefined;
          if (candidates && candidates.length > 0) {
            const normRowCode = normalizeSheetMatchText(row.studentCode);
            const codeIdx = normRowCode
              ? candidates.findIndex(
                  (c) => normalizeSheetMatchText(c.studentCode) === normRowCode
                )
              : -1;
            const pickIdx = codeIdx !== -1 ? codeIdx : 0;
            matched = candidates.splice(pickIdx, 1)[0];
          }
          if (matched) {
            matchedIds.add(matched.id);
            const nextCode = row.studentCode.trim().slice(0, VALIDATION_LIMITS.studentCodeMax);
            const nextDob = row.dob.trim().slice(0, VALIDATION_LIMITS.dobMax);
            const nextGender = !row.genderInferred ? row.gender : matched.gender;
            const changedFields: Partial<StudentInput> = {};
            if (nextCode && nextCode !== matched.studentCode) changedFields.studentCode = nextCode;
            if (nextDob && nextDob !== matched.dob) changedFields.dob = nextDob;
            if (nextGender !== matched.gender) changedFields.gender = nextGender;
            if (Object.keys(changedFields).length > 0) {
              updatesToApply.push({ id: matched.id, data: changedFields });
            }
          } else {
            missingFromDb.push(row);
          }
        }

        const studentsToDelete = rawStudentsRef.current.filter(
          (st) => !matchedIds.has(st.id) || isLikelyBogusImportedStudent(st)
        );
        if (studentsToDelete.length > 0) {
          const deleteIds = new Set(studentsToDelete.map((st) => st.id));
          const deleteScores = Array.from(scoresByDocIdRef.current.values()).filter((sc) =>
            deleteIds.has(sc.studentId)
          );
          type DeleteOp = { col: 'students' | 'scores'; id: string };
          const ops: DeleteOp[] = [
            ...deleteScores.map((sc) => ({ col: 'scores' as const, id: sc.id })),
            ...studentsToDelete.map((st) => ({ col: 'students' as const, id: st.id })),
          ];
          const chunkSize = 350;
          for (let i = 0; i < ops.length; i += chunkSize) {
            const chunk = ops.slice(i, i + chunkSize);
            const batch = writeBatch(db);
            for (const op of chunk) {
              batch.delete(doc(db, op.col, op.id));
            }
            try {
              await batch.commit();
            } catch (error) {
              handleFirestoreError(error, OperationType.DELETE, 'students');
            }
          }
          removedExtraCount = studentsToDelete.length;
        }

        if (updatesToApply.length > 0) {
          const chunkSize = 350;
          for (let i = 0; i < updatesToApply.length; i += chunkSize) {
            const chunk = updatesToApply.slice(i, i + chunkSize);
            const batch = writeBatch(db);
            for (const item of chunk) {
              batch.update(doc(db, 'students', item.id), {
                ...item.data,
                updatedAt: serverTimestamp(),
              });
            }
            try {
              await batch.commit();
            } catch (error) {
              handleFirestoreError(error, OperationType.UPDATE, 'students');
            }
          }
          updatedMatchedCount = updatesToApply.length;
        }

        remainingExtraCount = 0;
        rowsToImport = missingFromDb;
      } else {
        const hasAnyBogusStudents = rawStudentsRef.current.some(isLikelyBogusImportedStudent);
        if (hasAnyBogusStudents && isAdminRef.current) {
          try {
            await cleanupBogusStudents();
          } catch {
            // Non-fatal: still import any non-duplicate real rows
          }
        }

        if (params?.reconcileExactWithSheet && isAdminRef.current && extraInDb.length > 0) {
          const extraIds = new Set(extraInDb.map((st) => st.id));
          const extraScores = Array.from(scoresByDocIdRef.current.values()).filter((sc) =>
            extraIds.has(sc.studentId)
          );
          type DeleteOp = { col: 'students' | 'scores'; id: string };
          const ops: DeleteOp[] = [
            ...extraScores.map((sc) => ({ col: 'scores' as const, id: sc.id })),
            ...extraInDb.map((st) => ({ col: 'students' as const, id: st.id })),
          ];
          const chunkSize = 350;
          for (let i = 0; i < ops.length; i += chunkSize) {
            const chunk = ops.slice(i, i + chunkSize);
            const batch = writeBatch(db);
            for (const op of chunk) {
              batch.delete(doc(db, op.col, op.id));
            }
            try {
              await batch.commit();
            } catch (error) {
              handleFirestoreError(error, OperationType.DELETE, 'students');
            }
          }
          removedExtraCount = extraInDb.length;
          remainingExtraCount = 0;
        }
      }

      if (rowsToImport.length === 0) {
        return {
          status: updatedMatchedCount > 0 ? 'imported' : 'already_synced',
          title: sheetTitle,
          sheetTitles,
          sourceTabs,
          rows: merged,
          skippedRows: mergedSkipped,
          extraInDbStudents: remainingExtraCount > 0 ? extraInDbSummary : [],
          importedCount: updatedMatchedCount,
          extraInDbCount: remainingExtraCount,
          removedExtraCount,
          autoMappedTabs,
        };
      }

      const importedCount = await importStudentsBatch(
        rowsToImport.map((r) => ({
          studentCode: r.studentCode,
          fullName: r.fullName,
          gender: r.gender,
          dob: r.dob,
          grade: r.grade,
          section: r.section,
        }))
      );

      return {
        status: 'imported',
        title: sheetTitle,
        sheetTitles,
        sourceTabs,
        rows: merged,
        skippedRows: mergedSkipped,
        extraInDbStudents: remainingExtraCount > 0 ? extraInDbSummary : [],
        importedCount: importedCount + updatedMatchedCount,
        extraInDbCount: remainingExtraCount,
        removedExtraCount,
        autoMappedTabs,
      };
    },
    [
      cleanupBogusStudents,
      clearGoogleToken,
      connectGoogleSheets,
      importStudentsBatch,
      saveSchoolSpreadsheet,
    ]
  );

  const saveLiveSyncSettings = useCallback(
    async (settings: { liveSyncEnabled: boolean; liveWebhookUrl?: string }): Promise<void> => {
      if (!user) throw new Error('សូមចូលគណនីជាមុនសិន');
      assertFirestoreWriteAllowed();
      const configRef = doc(db, 'school_config', SCHOOL_ID);
      const path = `school_config/${SCHOOL_ID}`;

      const nextWebhook =
        settings.liveWebhookUrl !== undefined
          ? settings.liveWebhookUrl.trim().slice(0, 500)
          : undefined;

      if (nextWebhook && !isValidAppsScriptWebhookUrl(nextWebhook)) {
        throw new Error(
          'តំណលីង Google Apps Script Web App មិនត្រឹមត្រូវទេ (ត្រូវផ្តើមដោយ https://script.google.com/macros/s/... និងបញ្ចប់ដោយ /exec)។'
        );
      }

      try {
        const existingSnap = await getDoc(configRef);
        if (!existingSnap.exists()) {
          await setDoc(configRef, {
            schoolId: SCHOOL_ID,
            academicYear: '2026-2027',
            activeTerm: DEFAULT_TERM_ID,
            spreadsheetId: '',
            spreadsheetTitle: '',
            spreadsheetUrl: '',
            sheetSyncMode: 'month_tabs',
            termSheetTabMap: {},
            liveSyncEnabled: settings.liveSyncEnabled,
            liveWebhookUrl: nextWebhook ?? '',
            lastSyncedAt: '',
            lastSyncedBy: '',
            updatedByUid: user.uid,
            updatedAt: serverTimestamp(),
          });
        } else {
          const updates: Record<string, unknown> = {
            liveSyncEnabled: settings.liveSyncEnabled,
            updatedByUid: user.uid,
            updatedAt: serverTimestamp(),
          };
          if (nextWebhook !== undefined) {
            updates.liveWebhookUrl = nextWebhook;
          }
          await updateDoc(configRef, updates);
        }
        if (schoolConfigRef.current) {
          schoolConfigRef.current = {
            ...schoolConfigRef.current,
            liveSyncEnabled: settings.liveSyncEnabled,
            ...(nextWebhook !== undefined ? { liveWebhookUrl: nextWebhook } : {}),
          };
        }
      } catch (error) {
        handleFirestoreError(error, OperationType.WRITE, path);
      }
    },
    [user]
  );

  const saveDisabledSubjectsByGrade = useCallback(
    async (
      nextMap: Partial<Record<GradeLevel, SubjectId[]>>
    ): Promise<void> => {
      if (!user) throw new Error('សូមចូលគណនីជាមុនសិន');
      assertFirestoreWriteAllowed();
      const configRef = doc(db, 'school_config', SCHOOL_ID);
      const path = `school_config/${SCHOOL_ID}`;

      const sanitized: Partial<Record<GradeLevel, SubjectId[]>> = {};
      for (const grade of GRADES) {
        const list = nextMap[grade];
        if (!Array.isArray(list)) continue;
        const cleanSet = new Set<SubjectId>();
        for (const id of list) {
          if (typeof id === 'string' && isValidSubjectId(id)) {
            cleanSet.add(id);
          }
        }
        if (cleanSet.size > 0) {
          sanitized[grade] = Array.from(cleanSet);
        }
      }

      try {
        const existingSnap = await getDoc(configRef);
        if (!existingSnap.exists()) {
          await setDoc(configRef, {
            schoolId: SCHOOL_ID,
            academicYear: '2025-2026',
            activeTerm: DEFAULT_TERM_ID,
            spreadsheetId: '',
            spreadsheetTitle: '',
            spreadsheetUrl: '',
            liveSyncEnabled: true,
            liveWebhookUrl: '',
            disabledSubjectsByGrade: sanitized,
            lastSyncedAt: '',
            lastSyncedBy: '',
            updatedByUid: user.uid,
            updatedAt: serverTimestamp(),
          });
        } else {
          await updateDoc(configRef, {
            disabledSubjectsByGrade: sanitized,
            updatedByUid: user.uid,
            updatedAt: serverTimestamp(),
          });
        }
        scheduleLiveSync({
          syncAll: true,
          includeSummary: true,
        });
      } catch (error) {
        handleFirestoreError(error, OperationType.WRITE, path);
      }
    },
    [scheduleLiveSync, user]
  );

  const saveScoreEntryControl = useCallback(
    async (settings: {
      locked: boolean;
      autoLockEnabled: boolean;
      deadlineAt: string;
    }): Promise<void> => {
      if (!user || !isVerifiedSignedIn) throw new Error('សូមចូលគណនីរដ្ឋបាលជាមុនសិន');
      if (!isAdmin) throw new Error('មានតែរដ្ឋបាលសាលារៀនប៉ុណ្ណោះដែលអាចបិទ/បើកការបញ្ចូលពិន្ទុបាន។');
      assertFirestoreWriteAllowed();

      const cleanDeadline = settings.deadlineAt.trim().slice(0, 64);
      let parsedDate: Date | null = null;
      if (settings.autoLockEnabled) {
        if (!cleanDeadline) {
          throw new Error('សូមជ្រើសរើសថ្ងៃ និងម៉ោងកំណត់បិទការបញ្ចូលពិន្ទុជាមុនសិន។');
        }
        parsedDate = new Date(cleanDeadline);
        if (Number.isNaN(parsedDate.getTime())) {
          throw new Error('ទម្រង់ថ្ងៃ និងម៉ោងកំណត់មិនត្រឹមត្រូវទេ។');
        }
        if (!settings.locked && parsedDate.getTime() <= Date.now()) {
          throw new Error('ពេលវេលាកំណត់បិទត្រូវតែនៅខាងមុខម៉ោងបច្ចុប្បន្ន។');
        }
      }

      const deadlineTs = parsedDate ? Timestamp.fromDate(parsedDate) : null;
      const isoDeadline = parsedDate ? parsedDate.toISOString() : '';
      const configRef = doc(db, 'school_config', SCHOOL_ID);
      const path = `school_config/${SCHOOL_ID}`;

      try {
        const existingSnap = await getDoc(configRef);
        if (!existingSnap.exists()) {
          await setDoc(configRef, {
            schoolId: SCHOOL_ID,
            academicYear: '2025-2026',
            activeTerm: DEFAULT_TERM_ID,
            spreadsheetId: '',
            spreadsheetTitle: '',
            spreadsheetUrl: '',
            liveSyncEnabled: true,
            liveWebhookUrl: '',
            scoreEntryLocked: settings.locked,
            scoreEntryAutoLockEnabled: settings.autoLockEnabled,
            scoreEntryDeadlineAt: isoDeadline,
            scoreEntryDeadlineTimestamp: deadlineTs,
            lastSyncedAt: '',
            lastSyncedBy: '',
            updatedByUid: user.uid,
            updatedAt: serverTimestamp(),
          });
        } else {
          await updateDoc(configRef, {
            scoreEntryLocked: settings.locked,
            scoreEntryAutoLockEnabled: settings.autoLockEnabled,
            scoreEntryDeadlineAt: isoDeadline,
            scoreEntryDeadlineTimestamp: deadlineTs,
            updatedByUid: user.uid,
            updatedAt: serverTimestamp(),
          });
        }
        setClockMs(Date.now());
      } catch (error) {
        handleFirestoreError(error, OperationType.WRITE, path);
      }
    },
    [isAdmin, isVerifiedSignedIn, user]
  );

  const refreshTelegramStatus = useCallback(async (): Promise<TelegramServerStatus | null> => {
    const activeUser = userRef.current;
    if (!activeUser || !isVerifiedSignedInRef.current || !isAdmin) return null;
    try {
      const idToken = await activeUser.getIdToken();
      const status = await fetchTelegramStatus(idToken);
      setTelegramStatus(status);
      return status;
    } catch {
      return null;
    }
  }, [isAdmin]);

  useEffect(() => {
    if (!isAdmin || !isVerifiedSignedIn || !user) {
      setTelegramStatus(null);
      return;
    }
    void refreshTelegramStatus();
  }, [isAdmin, isVerifiedSignedIn, refreshTelegramStatus, user]);

  const saveTelegramSchedule = useCallback(
    async (settings: {
      enabled: boolean;
      scheduleTime: string;
      reportTerm: string;
    }): Promise<void> => {
      if (!user || !isVerifiedSignedIn) throw new Error('សូមចូលគណនីរដ្ឋបាលជាមុនសិន');
      if (!isAdmin) throw new Error('មានតែរដ្ឋបាលសាលារៀនប៉ុណ្ណោះដែលអាចកំណត់ការផ្ញើ Telegram បាន។');
      assertFirestoreWriteAllowed();

      const cleanTime = settings.scheduleTime.trim();
      if (cleanTime && !/^([01][0-9]|2[0-3]):[0-5][0-9]$/.test(cleanTime)) {
        throw new Error('ទម្រង់ម៉ោងមិនត្រឹមត្រូវទេ (ឧ. 17:00)។');
      }
      const cleanTerm = settings.reportTerm.trim().slice(0, 20) || 'active';

      const configRef = doc(db, 'school_config', SCHOOL_ID);
      const path = `school_config/${SCHOOL_ID}`;

      try {
        const existingSnap = await getDoc(configRef);
        if (!existingSnap.exists()) {
          await setDoc(configRef, {
            schoolId: SCHOOL_ID,
            academicYear: '2025-2026',
            activeTerm: DEFAULT_TERM_ID,
            spreadsheetId: '',
            spreadsheetTitle: '',
            spreadsheetUrl: '',
            liveSyncEnabled: true,
            liveWebhookUrl: '',
            telegramAutoEnabled: settings.enabled,
            telegramScheduleTime: cleanTime,
            telegramReportTerm: cleanTerm,
            telegramLastSentDate: '',
            telegramLastSentAt: '',
            telegramLastStatus: '',
            lastSyncedAt: '',
            lastSyncedBy: '',
            updatedByUid: user.uid,
            updatedAt: serverTimestamp(),
          });
        } else {
          await updateDoc(configRef, {
            telegramAutoEnabled: settings.enabled,
            telegramScheduleTime: cleanTime,
            telegramReportTerm: cleanTerm,
            updatedByUid: user.uid,
            updatedAt: serverTimestamp(),
          });
        }
      } catch (error) {
        handleFirestoreError(error, OperationType.WRITE, path);
      }
    },
    [isAdmin, isVerifiedSignedIn, user]
  );

  const saveTeacherPortalSettings = useCallback(
    async (settings: {
      activeTerm: string;
      autoSyncTeacherLink: boolean;
      teacherPortalNotice: string;
      bumpRevision?: boolean;
    }): Promise<void> => {
      if (!user || !isVerifiedSignedIn) throw new Error('សូមចូលគណនីរដ្ឋបាលជាមុនសិន');
      if (!isAdmin) throw new Error('មានតែរដ្ឋបាលសាលារៀនប៉ុណ្ណោះដែលអាចកំណត់ការអាប់ដេតលីងគ្រូបាន។');
      assertFirestoreWriteAllowed();

      const cleanTerm = settings.activeTerm.trim();
      if (!VALIDATION_LIMITS.termPattern.test(cleanTerm)) {
        throw new Error('សម័យកាលមិនត្រឹមត្រូវទេ។');
      }
      const cleanNotice = settings.teacherPortalNotice.trim().slice(0, 280);
      const configRef = doc(db, 'school_config', SCHOOL_ID);
      const path = `school_config/${SCHOOL_ID}`;
      const nowIso = new Date().toISOString().slice(0, 64);

      try {
        const existingSnap = await getDoc(configRef);
        const currentRev = existingSnap.exists()
          ? Number((existingSnap.data() as SchoolConfig).portalRevision ?? 0)
          : 0;
        const safeRev =
          Number.isFinite(currentRev) && currentRev >= 0 ? Math.floor(currentRev) : 0;
        const nextRev =
          settings.bumpRevision === false
            ? safeRev
            : Math.min(safeRev + 1, 1_000_000_000);

        if (!existingSnap.exists()) {
          await setDoc(configRef, {
            schoolId: SCHOOL_ID,
            academicYear: '2026-2027',
            activeTerm: cleanTerm,
            spreadsheetId: '',
            spreadsheetTitle: '',
            spreadsheetUrl: '',
            liveSyncEnabled: true,
            liveWebhookUrl: '',
            autoSyncTeacherLink: settings.autoSyncTeacherLink,
            teacherPortalNotice: cleanNotice,
            portalRevision: nextRev,
            portalUpdatedAt: nowIso,
            lastSyncedAt: '',
            lastSyncedBy: '',
            updatedByUid: user.uid,
            updatedAt: serverTimestamp(),
          });
        } else {
          await updateDoc(configRef, {
            activeTerm: cleanTerm,
            autoSyncTeacherLink: settings.autoSyncTeacherLink,
            teacherPortalNotice: cleanNotice,
            portalRevision: nextRev,
            portalUpdatedAt: nowIso,
            updatedByUid: user.uid,
            updatedAt: serverTimestamp(),
          });
        }
      } catch (error) {
        handleFirestoreError(error, OperationType.WRITE, path);
      }
    },
    [isAdmin, isVerifiedSignedIn, user]
  );

  const persistTelegramDeliveryMeta = useCallback(
    async (meta: {
      lastSentDate?: string;
      lastSentAt?: string;
      lastStatus: string;
    }): Promise<void> => {
      const activeUser = userRef.current;
      if (!activeUser || !isVerifiedSignedInRef.current || isFirestoreQuotaExceeded()) return;
      const configRef = doc(db, 'school_config', SCHOOL_ID);
      try {
        const snap = await getDoc(configRef);
        const updates: Record<string, unknown> = {
          telegramLastStatus: meta.lastStatus.slice(0, 200),
          updatedByUid: activeUser.uid,
          updatedAt: serverTimestamp(),
        };
        if (meta.lastSentDate !== undefined) {
          updates.telegramLastSentDate = meta.lastSentDate.slice(0, 16);
        }
        if (meta.lastSentAt !== undefined) {
          updates.telegramLastSentAt = meta.lastSentAt.slice(0, 64);
        }
        if (!snap.exists()) {
          await setDoc(configRef, {
            schoolId: SCHOOL_ID,
            academicYear: '2025-2026',
            activeTerm: DEFAULT_TERM_ID,
            spreadsheetId: '',
            spreadsheetTitle: '',
            spreadsheetUrl: '',
            liveSyncEnabled: true,
            liveWebhookUrl: '',
            telegramLastSentDate: meta.lastSentDate ?? '',
            telegramLastSentAt: meta.lastSentAt ?? '',
            telegramLastStatus: meta.lastStatus.slice(0, 200),
            lastSyncedAt: '',
            lastSyncedBy: '',
            updatedByUid: activeUser.uid,
            updatedAt: serverTimestamp(),
          });
        } else {
          await updateDoc(configRef, updates);
        }
      } catch (err) {
        reportFirestoreWarning('Persist Telegram delivery status warning:', err);
      }
    },
    []
  );

  const telegramSendInFlightRef = useRef(false);

  const sendTelegramIncompleteReport = useCallback(
    async (opts?: {
      termId?: string;
      autoTrigger?: boolean;
    }): Promise<{ sent: boolean; message: string }> => {
      const activeUser = userRef.current;
      if (!activeUser || !isVerifiedSignedInRef.current) {
        throw new Error('សូមចូលគណនីរដ្ឋបាលជាមុនសិន');
      }
      if (!isAdmin) {
        throw new Error('មានតែរដ្ឋបាលសាលារៀនប៉ុណ្ណោះដែលអាចផ្ញើរបាយការណ៍ទៅ Telegram បាន។');
      }
      if (telegramSendInFlightRef.current) {
        return { sent: false, message: 'កំពុងដំណើរការផ្ញើទៅ Telegram សូមរង់ចាំបន្តិច។' };
      }

      const cfg = schoolConfigRef.current;
      const resolvedTerm =
        opts?.termId && opts.termId !== 'active'
          ? opts.termId
          : cfg?.telegramReportTerm && cfg.telegramReportTerm !== 'active'
          ? cfg.telegramReportTerm
          : activeSyncTermRef.current || cfg?.activeTerm || DEFAULT_TERM_ID;

      const summary = buildIncompleteTelegramReport({
        classGroups: classGroupsRef.current,
        scoresByDocId: scoresByDocIdRef.current,
        teacherAssignmentsByDocId: teacherAssignmentsByDocIdRef.current,
        termId: resolvedTerm,
        disabledSubjectsByGrade: cfg?.disabledSubjectsByGrade,
        schoolName: cfg?.schoolName || DEFAULT_SCHOOL_NAME,
      });

      const todayDate = getPhnomPenhClock().dateStr;

      if (opts?.autoTrigger && summary.incompleteClassCount === 0) {
        const msg = 'គ្រប់ថ្នាក់បានបញ្ចូលពិន្ទុគ្រប់ ១០០% ហើយ (មិនចាំបាច់ផ្ញើដាស់តឿនទេ)';
        await persistTelegramDeliveryMeta({
          lastSentDate: todayDate,
          lastStatus: msg,
        });
        return { sent: false, message: msg };
      }

      telegramSendInFlightRef.current = true;
      try {
        const idToken = await activeUser.getIdToken();
        const result = await sendTelegramReportApi(idToken, {
          text: summary.reportText,
          autoTrigger: opts?.autoTrigger,
          dateKey: todayDate,
        });

        if (result.alreadySent) {
          await persistTelegramDeliveryMeta({
            lastSentDate: result.sentDate,
            lastSentAt: result.sentAt,
            lastStatus: 'បានផ្ញើរបាយការណ៍ថ្ងៃនេះរួចហើយ',
          });
          return { sent: false, message: 'បានផ្ញើរបាយការណ៍ប្រចាំថ្ងៃនេះរួចហើយ។' };
        }

        const successMsg =
          summary.incompleteClassCount > 0
            ? `បានផ្ញើរបាយការណ៍ថ្នាក់ខ្វះពិន្ទុ (${summary.incompleteClassCount} ថ្នាក់) ទៅ Telegram រួចរាល់`
            : 'បានផ្ញើរបាយការណ៍បញ្ជាក់ការបញ្ចូលគ្រប់ ១០០% ទៅ Telegram រួចរាល់';

        await persistTelegramDeliveryMeta({
          lastSentDate: opts?.autoTrigger ? todayDate : cfg?.telegramLastSentDate,
          lastSentAt: result.sentAt,
          lastStatus: successMsg,
        });
        void refreshTelegramStatus();
        return { sent: true, message: successMsg };
      } catch (err) {
        const errMsg =
          err instanceof Error ? err.message : 'មិនអាចផ្ញើរបាយការណ៍ទៅ Telegram បានទេ។';
        await persistTelegramDeliveryMeta({
          lastStatus: errMsg,
        });
        throw err;
      } finally {
        telegramSendInFlightRef.current = false;
      }
    },
    [isAdmin, persistTelegramDeliveryMeta, refreshTelegramStatus]
  );

  // Keep server-side schedule cache in sync with current incomplete classes report
  useEffect(() => {
    if (!isAdmin || !isVerifiedSignedIn || !user || loadingData) return;

    const timer = setTimeout(() => {
      const cfg = schoolConfigRef.current;
      const enabled = Boolean(cfg?.telegramAutoEnabled);
      const scheduleTime = cfg?.telegramScheduleTime || '17:00';
      const targetTerm =
        cfg?.telegramReportTerm && cfg.telegramReportTerm !== 'active'
          ? cfg.telegramReportTerm
          : activeSyncTermRef.current || cfg?.activeTerm || DEFAULT_TERM_ID;

      const summary = buildIncompleteTelegramReport({
        classGroups: classGroupsRef.current,
        scoresByDocId: scoresByDocIdRef.current,
        teacherAssignmentsByDocId: teacherAssignmentsByDocIdRef.current,
        termId: targetTerm,
        disabledSubjectsByGrade: cfg?.disabledSubjectsByGrade,
        schoolName: cfg?.schoolName || DEFAULT_SCHOOL_NAME,
      });

      void user
        .getIdToken()
        .then((idToken) =>
          syncTelegramScheduleToServer(idToken, {
            enabled,
            scheduleTime,
            reportText: summary.reportText,
            incompleteCount: summary.incompleteClassCount,
            lastSentDate: cfg?.telegramLastSentDate || undefined,
          })
        )
        .catch(() => {
          // Ignore transient background sync errors
        });
    }, 1200);

    return () => clearTimeout(timer);
  }, [
    classGroups,
    isAdmin,
    isVerifiedSignedIn,
    loadingData,
    schoolConfig?.activeTerm,
    schoolConfig?.disabledSubjectsByGrade,
    schoolConfig?.telegramAutoEnabled,
    schoolConfig?.telegramLastSentDate,
    schoolConfig?.telegramReportTerm,
    schoolConfig?.telegramScheduleTime,
    scoresByDocId,
    teacherAssignmentsByDocId,
    user,
  ]);

  // Client-side scheduler watcher for automatic Telegram report at configured Cambodia time
  useEffect(() => {
    if (
      !isAdmin ||
      !isVerifiedSignedIn ||
      !user ||
      loadingData ||
      !schoolConfig?.telegramAutoEnabled ||
      !schoolConfig?.telegramScheduleTime ||
      !telegramStatus?.configured
    ) {
      return;
    }

    const checkAndDispatch = () => {
      const cfg = schoolConfigRef.current;
      if (!cfg?.telegramAutoEnabled || !cfg?.telegramScheduleTime) return;
      if (telegramSendInFlightRef.current) return;

      const { dateStr, timeStr } = getPhnomPenhClock();
      if (cfg.telegramLastSentDate === dateStr) return;
      if (timeStr < cfg.telegramScheduleTime) return;

      void sendTelegramIncompleteReport({ autoTrigger: true }).catch(() => {
        // Delivery status error is already persisted on schoolConfig
      });
    };

    checkAndDispatch();
    const intervalId = setInterval(checkAndDispatch, 15_000);
    return () => clearInterval(intervalId);
  }, [
    isAdmin,
    isVerifiedSignedIn,
    loadingData,
    schoolConfig?.telegramAutoEnabled,
    schoolConfig?.telegramLastSentDate,
    schoolConfig?.telegramScheduleTime,
    sendTelegramIncompleteReport,
    telegramStatus?.configured,
    user,
  ]);

  return {
    user,
    authReady,
    isAdmin,
    authError,
    signingIn,
    students: scopedStudents,
    bogusStudentCount,
    scores: scopedScores,
    scoresByDocId,
    teacherAssignments: mergedTeacherAssignments,
    teacherAssignmentsByDocId,
    teacherRoster,
    uniqueTeacherNames,
    guestTeacherScope,
    schoolConfig,
    isScoreEntryClosed,
    scoreEntryDeadlineMs,
    telegramStatus,
    googleAccessToken,
    liveSyncState,
    classGroups,
    availableSectionsByGrade,
    loadingData,
    dataError,
    signInWithGoogle,
    connectGoogleSheets,
    clearGoogleToken,
    logout,
    addStudent,
    updateStudent,
    deleteStudent,
    deleteAllStudents,
    cleanupBogusStudents,
    importStudentsBatch,
    saveScore,
    clearScoresBatch,
    saveTeacherAssignment,
    saveSchoolProfile,
    saveSheetTabMapping,
    saveSchoolSpreadsheet,
    pullStudentsFromLinkedSheet,
    saveLiveSyncSettings,
    saveDisabledSubjectsByGrade,
    saveScoreEntryControl,
    saveTelegramSchedule,
    saveTeacherPortalSettings,
    refreshTelegramStatus,
    sendTelegramIncompleteReport,
    setLiveSyncTerm,
    triggerLiveSyncAll,
    recordSheetSync,
  };
}
