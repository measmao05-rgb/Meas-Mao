import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Copy,
  ExternalLink,
  FilePlus2,
  FileSpreadsheet,
  Link2,
  Loader2,
  Radio,
  RefreshCw,
  Sparkles,
  Table2,
  Trash2,
  UploadCloud,
  Users,
  X,
} from 'lucide-react';
import {
  buildScoreDocId,
  DEFAULT_SCHOOL_NAME,
  formatClassLabel,
  formatGradeOptionLabel,
  getActiveSubjectsForGrade,
  getDefaultSectionForGrade,
  getSectionOptionsForGrade,
  GRADES,
  TERMS,
} from '../constants/school';
import type { LiveSyncState } from '../hooks/useSchoolData';
import { auth } from '../lib/firebase';
import {
  applyMonthTabScorePatches,
  autoMapTermsToSheetTabs,
  buildAppsScriptBridgeCode,
  buildClassScoreTsv,
  buildLiveTabsForTargets,
  buildSmartMonthPatches,
  buildSpreadsheetUrl,
  createSchoolSpreadsheet,
  extractSpreadsheetId,
  fetchSheetTabValues,
  fetchSpreadsheetMeta,
  findPreferredStudentSourceTab,
  getGradeTabTitle,
  isLikelyBogusImportedStudent,
  isPublishedSpreadsheetLink,
  isValidAppsScriptWebhookUrl,
  type MonthTabPatchPlan,
  type ParsedSheetStudentRow,
  planMonthTabScorePatches,
  PREFERRED_STUDENT_SOURCE_TAB,
  SheetsAuthExpiredError,
  summarizeClassCountMismatches,
  syncAllClassesToGoogleSheet,
  syncGradeToGoogleSheet,
  syncMonthPatchesViaWebhook,
  syncTabsViaWebhook,
  type SyncResult,
  verifyAppsScriptWebhookAccess,
} from '../lib/googleSheets';
import { copyTextToClipboard } from '../lib/links';
import type {
  ClassGroup,
  GradeLevel,
  SchoolConfig,
  ScoreRecord,
  SheetSyncMode,
  Student,
  StudentInput,
  TeacherAssignment,
} from '../types/school';

interface GoogleSheetsHubProps {
  students: Student[];
  classGroups: ClassGroup[];
  scoresByDocId: Map<string, ScoreRecord>;
  teacherAssignmentsByDocId: Map<string, TeacherAssignment>;
  totalStudents: number;
  selectedTerm: string;
  onChangeTerm: (term: string) => void;
  schoolConfig: SchoolConfig | null;
  googleAccessToken: string | null;
  liveSyncState: LiveSyncState;
  isAdmin: boolean;
  signingIn: boolean;
  onConnectGoogleSheets: () => Promise<string | null>;
  onClearGoogleToken: () => void;
  onSaveSchoolSpreadsheet: (meta: {
    spreadsheetId: string;
    spreadsheetTitle: string;
    spreadsheetUrl: string;
    sheetSyncMode?: SheetSyncMode;
    termSheetTabMap?: Record<string, string>;
  }) => Promise<void>;
  onSaveSheetTabMapping: (settings: {
    sheetSyncMode: SheetSyncMode;
    termSheetTabMap: Record<string, string>;
  }) => Promise<void>;
  onImportStudents: (
    inputs: StudentInput[],
    onProgress?: (done: number, total: number) => void
  ) => Promise<number>;
  onDeleteAllStudents?: (options?: {
    grade?: string;
    section?: string;
    alsoDeleteScores?: boolean;
    onProgress?: (done: number, total: number) => void;
  }) => Promise<{ deletedStudents: number; deletedScores: number }>;
  onPullStudentsFromLinkedSheet: (params?: {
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
  }) => Promise<{
    status: 'imported' | 'already_synced' | 'empty' | 'needs_oauth' | 'preview';
    title: string;
    sheetTitles: string[];
    sourceTabs: string[];
    rows: ParsedSheetStudentRow[];
    importedCount: number;
    extraInDbCount?: number;
    removedExtraCount?: number;
    autoMappedTabs: Record<string, string>;
  }>;
  onSaveLiveSyncSettings: (settings: {
    liveSyncEnabled: boolean;
    liveWebhookUrl?: string;
  }) => Promise<void>;
  onTriggerLiveSyncAll: (termId?: string, customWebhookUrl?: string) => Promise<boolean>;
  onRecordSheetSync: () => Promise<void>;
}

type PendingConfirmation =
  | { type: 'create'; title: string }
  | { type: 'sync_all'; termLabel: string; tabCount: number; classCount: number }
  | {
      type: 'sync_class';
      cls: ClassGroup;
      tabTitle: string;
      scoredSubjects: number;
    }
  | {
      type: 'month_patch';
      plan: MonthTabPatchPlan;
      classLabel?: string;
    };

function GoogleGIcon() {
  return (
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
  );
}

function formatSyncTimestamp(iso: string | null | undefined): string {
  if (!iso) return 'មិនទាន់មាន';
  try {
    const d = new Date(iso);
    if (Number.isNaN(d.getTime())) return iso;
    return d.toLocaleString('km-KH', {
      year: 'numeric',
      month: 'short',
      day: 'numeric',
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
    });
  } catch {
    return iso;
  }
}

export function GoogleSheetsHub({
  students,
  classGroups,
  scoresByDocId,
  teacherAssignmentsByDocId,
  totalStudents,
  selectedTerm,
  onChangeTerm,
  schoolConfig,
  googleAccessToken,
  liveSyncState,
  isAdmin,
  signingIn,
  onConnectGoogleSheets,
  onClearGoogleToken,
  onSaveSchoolSpreadsheet,
  onSaveSheetTabMapping,
  onImportStudents,
  onDeleteAllStudents,
  onPullStudentsFromLinkedSheet,
  onSaveLiveSyncSettings,
  onTriggerLiveSyncAll,
  onRecordSheetSync,
}: GoogleSheetsHubProps) {
  const activeSchoolName = schoolConfig?.schoolName?.trim() || DEFAULT_SCHOOL_NAME;
  const [newSheetTitle, setNewSheetTitle] = useState(`ពិន្ទុសិស្ស — ${activeSchoolName}`);
  const [linkInput, setLinkInput] = useState('');
  const [linkingExisting, setLinkingExisting] = useState(false);
  const linkingLockRef = useRef(false);

  const [webhookInput, setWebhookInput] = useState(schoolConfig?.liveWebhookUrl ?? '');
  const [savingWebhook, setSavingWebhook] = useState(false);
  const webhookLockRef = useRef(false);
  const [showScriptGuide, setShowScriptGuide] = useState(false);
  const [copiedScriptCode, setCopiedScriptCode] = useState(false);
  const [webhookCheckState, setWebhookCheckState] = useState<{
    status: 'idle' | 'checking' | 'ok' | 'error';
    message?: string;
    bridgeVersion?: number;
  }>({ status: 'idle' });
  const lastVerifiedWebhookRef = useRef<string>('');

  // Month-tab mapping & direct student extraction state
  const [sheetSyncMode, setSheetSyncMode] = useState<SheetSyncMode>(
    schoolConfig?.sheetSyncMode ?? 'month_tabs'
  );
  const [termTabMap, setTermTabMap] = useState<Record<string, string>>(
    schoolConfig?.termSheetTabMap ?? {}
  );
  const [detectedTabs, setDetectedTabs] = useState<string[]>([]);
  const [loadingTabs, setLoadingTabs] = useState(false);
  const [savingMapping, setSavingMapping] = useState(false);
  const [extractSourceTab, setExtractSourceTab] = useState<string>(PREFERRED_STUDENT_SOURCE_TAB);
  const [extractDefaultGrade, setExtractDefaultGrade] = useState<GradeLevel>('7');
  const [extractDefaultSection, setExtractDefaultSection] = useState<string>('A');
  const [extractingStudents, setExtractingStudents] = useState(false);
  const [needsGoogleAuthForStudents, setNeedsGoogleAuthForStudents] = useState(false);
  const [pendingSwitchReplace, setPendingSwitchReplace] = useState(false);
  const [sheetImportRows, setSheetImportRows] = useState<ParsedSheetStudentRow[] | null>(null);
  const [skipDuplicates, setSkipDuplicates] = useState(true);
  const [replaceAllBeforeImport, setReplaceAllBeforeImport] = useState(false);
  const [replaceConfirmOpen, setReplaceConfirmOpen] = useState(false);
  const [importingFromSheet, setImportingFromSheet] = useState(false);
  const [sheetImportProgress, setSheetImportProgress] = useState<{
    done: number;
    total: number;
  } | null>(null);
  const sheetPreviewMismatches = useMemo(() => {
    if (!sheetImportRows) return [];
    return summarizeClassCountMismatches(sheetImportRows, students);
  }, [sheetImportRows, students]);
  const lastFetchedTabsSheetIdRef = useRef<string>('');
  const autoAttemptedPullSheetIdRef = useRef<string>('');

  const [pendingConfirm, setPendingConfirm] = useState<PendingConfirmation | null>(null);
  const [executing, setExecuting] = useState(false);
  const [copiedClassKey, setCopiedClassKey] = useState<string | null>(null);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [successInfo, setSuccessInfo] = useState<{
    message: string;
    url?: string;
    tabs?: string[];
  } | null>(null);

  useEffect(() => {
    setWebhookInput(schoolConfig?.liveWebhookUrl ?? '');
  }, [schoolConfig?.liveWebhookUrl]);

  const runWebhookAccessCheck = useCallback(async (targetUrl: string, openGuideOnError = false) => {
    const clean = targetUrl.trim();
    if (!clean || !isValidAppsScriptWebhookUrl(clean)) {
      setWebhookCheckState({ status: 'idle' });
      return false;
    }
    setWebhookCheckState({ status: 'checking' });
    try {
      const idToken = await auth.currentUser?.getIdToken().catch(() => undefined);
      const res = await verifyAppsScriptWebhookAccess(
        clean,
        idToken,
        schoolConfig?.spreadsheetId
      );
      setWebhookCheckState({
        status: 'ok',
        bridgeVersion: res.bridgeVersion,
      });
      return true;
    } catch (err) {
      const msg =
        err instanceof Error
          ? err.message
          : 'តំណលីង Apps Script មិនទាន់បើកសិទ្ធិ "Anyone" នៅពេល Deploy ទេ។';
      setWebhookCheckState({
        status: 'error',
        message: msg,
      });
      if (openGuideOnError) {
        setShowScriptGuide(true);
      }
      return false;
    }
  }, [schoolConfig?.spreadsheetId]);

  useEffect(() => {
    const url = schoolConfig?.liveWebhookUrl?.trim() || '';
    const key = `${url}__${schoolConfig?.spreadsheetId ?? ''}`;
    if (!url || !isValidAppsScriptWebhookUrl(url)) {
      lastVerifiedWebhookRef.current = '';
      setWebhookCheckState({ status: 'idle' });
      return;
    }
    if (lastVerifiedWebhookRef.current === key) return;
    lastVerifiedWebhookRef.current = key;
    void runWebhookAccessCheck(url, false);
  }, [schoolConfig?.liveWebhookUrl, schoolConfig?.spreadsheetId, runWebhookAccessCheck]);

  useEffect(() => {
    if (schoolConfig?.sheetSyncMode) {
      setSheetSyncMode(schoolConfig.sheetSyncMode);
    }
    if (schoolConfig?.termSheetTabMap) {
      setTermTabMap(schoolConfig.termSheetTabMap);
    }
  }, [schoolConfig?.sheetSyncMode, schoolConfig?.termSheetTabMap]);

  useEffect(() => {
    setExtractSourceTab((prev) => {
      const preferred = findPreferredStudentSourceTab(detectedTabs);
      if (prev === '__ALL_TABS__') return prev;
      if (prev && detectedTabs.includes(prev)) return prev;
      if (preferred) return preferred;
      if (detectedTabs.length > 0) return '__ALL_TABS__';
      return PREFERRED_STUDENT_SOURCE_TAB;
    });
  }, [detectedTabs]);

  useEffect(() => {
    if (!googleAccessToken || !schoolConfig?.spreadsheetId) return;
    if (lastFetchedTabsSheetIdRef.current === schoolConfig.spreadsheetId && detectedTabs.length > 0) {
      return;
    }
    let cancelled = false;
    setLoadingTabs(true);
    void fetchSpreadsheetMeta(schoolConfig.spreadsheetId, googleAccessToken)
      .then((meta) => {
        if (cancelled) return;
        lastFetchedTabsSheetIdRef.current = meta.spreadsheetId;
        setDetectedTabs(meta.sheetTitles);
        if (meta.sheetTitles.length > 0) {
          setTermTabMap((prev) =>
            Object.keys(prev).length > 0 ? prev : autoMapTermsToSheetTabs(meta.sheetTitles)
          );
        }
      })
      .catch((err) => {
        if (cancelled) return;
        if (err instanceof SheetsAuthExpiredError) {
          onClearGoogleToken();
        }
      })
      .finally(() => {
        if (!cancelled) setLoadingTabs(false);
      });
    return () => {
      cancelled = true;
    };
  }, [detectedTabs.length, googleAccessToken, onClearGoogleToken, schoolConfig?.spreadsheetId]);

  const canConfigureSheet = isAdmin || !schoolConfig || !schoolConfig.spreadsheetId;
  const hasLinkedSheet = Boolean(schoolConfig?.spreadsheetId);
  const hasValidWebhook = Boolean(
    schoolConfig?.liveWebhookUrl && isValidAppsScriptWebhookUrl(schoolConfig.liveWebhookUrl)
  );
  const isLiveEnabled = schoolConfig?.liveSyncEnabled !== false;
  const activeTermLabel = TERMS.find((t) => t.id === selectedTerm)?.label ?? selectedTerm;
  const hasOnlyBogusStudents = useMemo(
    () =>
      classGroups.length > 0 &&
      classGroups.every((g) => g.students.every(isLikelyBogusImportedStudent)),
    [classGroups]
  );

  useEffect(() => {
    const shouldAutoPull =
      pendingSwitchReplace || totalStudents === 0 || (isAdmin && hasOnlyBogusStudents);
    if (!hasLinkedSheet || !schoolConfig?.spreadsheetId || !shouldAutoPull) {
      if (totalStudents > 0 && !hasOnlyBogusStudents && !pendingSwitchReplace) {
        setNeedsGoogleAuthForStudents(false);
      }
      return;
    }
    const targetId = schoolConfig.spreadsheetId;
    const modeTag = pendingSwitchReplace
      ? 'switch'
      : hasOnlyBogusStudents
      ? 'bogus'
      : 'empty';
    const attemptKey = `${targetId}__${googleAccessToken ? 'oauth' : 'pub'}__${modeTag}`;
    if (autoAttemptedPullSheetIdRef.current === attemptKey) return;
    autoAttemptedPullSheetIdRef.current = attemptKey;

    let cancelled = false;
    const replaceForSwitch = pendingSwitchReplace && isAdmin;
    setExtractingStudents(true);
    void onPullStudentsFromLinkedSheet({
      spreadsheetId: targetId,
      allowOAuthPrompt: false,
      defaultGrade: extractDefaultGrade,
      defaultSection: extractDefaultSection,
      targetTab: '__AUTO__',
      autoImportNew: true,
      replaceAllExisting: replaceForSwitch,
      existingTitle: schoolConfig.spreadsheetTitle,
    })
      .then((res) => {
        if (cancelled) return;
        if (res.sheetTitles.length > 0) {
          lastFetchedTabsSheetIdRef.current = targetId;
          setDetectedTabs(res.sheetTitles);
          setTermTabMap((prev) => ({ ...res.autoMappedTabs, ...prev }));
        }
        const sourceLabel =
          res.sourceTabs.length > 0
            ? `Tab «${res.sourceTabs.join(', ')}»`
            : `Google Sheet "${res.title || 'សាលារៀន'}"`;
        if (res.status === 'imported' || res.status === 'already_synced') {
          setNeedsGoogleAuthForStudents(false);
          setPendingSwitchReplace(false);
          const removedSuffix =
            (res.removedExtraCount ?? 0) > 0
              ? ` (បានសម្អាតសិស្សសាលាចាស់ ${res.removedExtraCount} នាក់ចេញ)`
              : '';
          setSuccessInfo({
            message:
              res.status === 'imported'
                ? `បានទាញបញ្ជីឈ្មោះសិស្សចំនួន ${res.rows.length} នាក់ពី ${sourceLabel} ចូលប្រព័ន្ធដោយស្វ័យប្រវត្តិ${removedSuffix}។`
                : `បានផ្ទៀងផ្ទាត់សិស្សទាំង ${res.rows.length} នាក់ពី ${sourceLabel} រួចរាល់${removedSuffix}។`,
            url: schoolConfig.spreadsheetUrl || undefined,
          });
        } else if (res.status === 'needs_oauth') {
          setNeedsGoogleAuthForStudents(true);
        } else if (res.status === 'empty') {
          setNeedsGoogleAuthForStudents(false);
          setPendingSwitchReplace(false);
          setErrorMsg(
            `បានភ្ជាប់ Google Sheet ប៉ុន្តែរកមិនឃើញឈ្មោះសិស្សក្នុង ${sourceLabel} ទេ — សូមពិនិត្យថាជួរក្បាលតារាងមានពាក្យ «គោត្តនាម និងនាម» ឬ «ឈ្មោះ»។`
          );
        }
      })
      .catch((err) => {
        if (cancelled) return;
        setErrorMsg(
          err instanceof Error ? err.message : 'មិនអាចអានឈ្មោះសិស្សពី Google Sheet បានទេ។'
        );
      })
      .finally(() => {
        if (!cancelled) setExtractingStudents(false);
      });

    return () => {
      cancelled = true;
    };
  }, [
    extractDefaultGrade,
    extractDefaultSection,
    googleAccessToken,
    hasLinkedSheet,
    hasOnlyBogusStudents,
    isAdmin,
    onPullStudentsFromLinkedSheet,
    pendingSwitchReplace,
    schoolConfig?.spreadsheetId,
    schoolConfig?.spreadsheetTitle,
    schoolConfig?.spreadsheetUrl,
    totalStudents,
  ]);
  const uniqueGradeCount = useMemo(
    () => new Set(classGroups.map((g) => g.grade)).size,
    [classGroups]
  );

  const classStats = useMemo(() => {
    return classGroups.map((cls) => {
      const activeSubjects = getActiveSubjectsForGrade(
        cls.grade,
        schoolConfig?.disabledSubjectsByGrade
      );
      let scoredSubjects = 0;
      let totalEnteredScores = 0;
      for (const subj of activeSubjects) {
        let count = 0;
        for (const st of cls.students) {
          const rec = scoresByDocId.get(buildScoreDocId(selectedTerm, subj.id, st.id));
          if (rec && rec.score !== null && rec.score !== undefined) {
            count += 1;
            totalEnteredScores += 1;
          }
        }
        if (count > 0) scoredSubjects += 1;
      }
      return {
        cls,
        scoredSubjects,
        activeSubjectCount: activeSubjects.length,
        totalEnteredScores,
      };
    });
  }, [classGroups, schoolConfig?.disabledSubjectsByGrade, scoresByDocId, selectedTerm]);

  const ensureToken = async (): Promise<string | null> => {
    if (googleAccessToken) return googleAccessToken;
    setErrorMsg(null);
    try {
      const token = await onConnectGoogleSheets();
      if (!token) {
        setErrorMsg(
          'សូមចុចជ្រើសរើសគណនី Google និងអនុញ្ញាតសិទ្ធិ Google Sheets នៅក្នុងផ្ទាំង Popup ដើម្បីបន្ត។'
        );
        return null;
      }
      return token;
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'មិនអាចភ្ជាប់គណនី Google បានទេ។');
      return null;
    }
  };

  const handleConnect = async () => {
    const token = await ensureToken();
    if (token && hasLinkedSheet && isLiveEnabled) {
      try {
        await onTriggerLiveSyncAll(selectedTerm);
      } catch {
        // Non-fatal initial sync
      }
    }
  };

  const handleRequestCreate = async () => {
    setErrorMsg(null);
    setSuccessInfo(null);
    const token = await ensureToken();
    if (!token) return;
    setPendingConfirm({
      type: 'create',
      title: newSheetTitle.trim() || `ពិន្ទុសិស្ស — ${activeSchoolName}`,
    });
  };

  const handleLoadSpreadsheetTabs = async () => {
    if (!schoolConfig?.spreadsheetId) return;
    setErrorMsg(null);
    const token = await ensureToken();
    if (!token) return;
    setLoadingTabs(true);
    try {
      const meta = await fetchSpreadsheetMeta(schoolConfig.spreadsheetId, token);
      lastFetchedTabsSheetIdRef.current = meta.spreadsheetId;
      setDetectedTabs(meta.sheetTitles);
      const autoMapped = autoMapTermsToSheetTabs(meta.sheetTitles);
      setTermTabMap((prev) => ({ ...autoMapped, ...prev }));
      const preferred = findPreferredStudentSourceTab(meta.sheetTitles);
      if (preferred) {
        setExtractSourceTab(preferred);
      } else if (!extractSourceTab && meta.sheetTitles.length > 0) {
        setExtractSourceTab(autoMapped[selectedTerm] || meta.sheetTitles[0]);
      }
      setSuccessInfo({
        message: `បានរកឃើញ Tab ចំនួន ${meta.sheetTitles.length} ក្នុង Google Sheet «${meta.title}»។`,
        url: meta.spreadsheetUrl,
      });
    } catch (err) {
      if (err instanceof SheetsAuthExpiredError) {
        onClearGoogleToken();
      }
      setErrorMsg(err instanceof Error ? err.message : 'មិនអាចទាញបញ្ជី Tab ពី Google Sheet បានទេ។');
    } finally {
      setLoadingTabs(false);
    }
  };

  const handleAutoMapTabs = () => {
    if (detectedTabs.length === 0) return;
    const autoMapped = autoMapTermsToSheetTabs(detectedTabs);
    setTermTabMap((prev) => ({ ...prev, ...autoMapped }));
  };

  const handleSaveTabMapping = async () => {
    setSavingMapping(true);
    setErrorMsg(null);
    setSuccessInfo(null);
    try {
      await onSaveSheetTabMapping({
        sheetSyncMode,
        termSheetTabMap: termTabMap,
      });
      setSuccessInfo({
        message: 'បានរក្សាទុកការផ្គូផ្គងខែ និងទម្រង់ Google Sheet រួចរាល់។',
        url: schoolConfig?.spreadsheetUrl || undefined,
      });
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : 'មិនអាចរក្សាទុកការផ្គូផ្គងខែបានទេ។'
      );
    } finally {
      setSavingMapping(false);
    }
  };

  const handleQuickPullStudents = async (mode: 'merge' | 'reconcile' | 'replace' = 'merge') => {
    if (!schoolConfig?.spreadsheetId) {
      setErrorMsg('សូមភ្ជាប់ Google Sheet ជាមុនសិន។');
      return;
    }
    setErrorMsg(null);
    setSuccessInfo(null);
    setExtractingStudents(true);
    try {
      let activeToken = googleAccessToken;
      if (!activeToken && needsGoogleAuthForStudents) {
        // Call synchronously on user click before any async fetch so browser does not block Google Popup
        activeToken = await onConnectGoogleSheets();
        if (!activeToken) {
          setErrorMsg(
            'សូមចុចជ្រើសរើសគណនី Google និងអនុញ្ញាតសិទ្ធិ Google Sheets ក្នុងផ្ទាំង Popup ដើម្បីទាញឈ្មោះសិស្ស។'
          );
          return;
        }
      }

      const shouldReplaceSwitch = mode === 'replace' || (pendingSwitchReplace && isAdmin);
      const rawChoice = extractSourceTab.trim();
      const selectedChoice =
        mode === 'replace' && rawChoice
          ? rawChoice === PREFERRED_STUDENT_SOURCE_TAB && detectedTabs.length === 0
            ? '__AUTO__'
            : rawChoice
          : '__AUTO__';
      const res = await onPullStudentsFromLinkedSheet({
        spreadsheetId: schoolConfig.spreadsheetId,
        allowOAuthPrompt: false,
        defaultGrade: extractDefaultGrade,
        defaultSection: extractDefaultSection,
        targetTab: selectedChoice,
        autoImportNew: true,
        reconcileExactWithSheet: mode === 'reconcile',
        replaceAllExisting: shouldReplaceSwitch,
        customToken: activeToken ?? undefined,
        existingTitle: schoolConfig.spreadsheetTitle,
      });
      if (res.sheetTitles.length > 0) {
        lastFetchedTabsSheetIdRef.current = schoolConfig.spreadsheetId;
        setDetectedTabs(res.sheetTitles);
        setTermTabMap((prev) => ({ ...res.autoMappedTabs, ...prev }));
      }
      if (res.status === 'needs_oauth') {
        setNeedsGoogleAuthForStudents(true);
        setErrorMsg(
          'សូមចុចប៊ូតុង «ភ្ជាប់សិទ្ធិ Google ដើម្បីទាញឈ្មោះសិស្ស» ម្តងទៀតដើម្បីបើកផ្ទាំងអនុញ្ញាត Google Sheets ដោយផ្ទាល់។'
        );
        return;
      }
      setNeedsGoogleAuthForStudents(false);
      setPendingSwitchReplace(false);
      const sourceLabel =
        res.sourceTabs.length > 0
          ? `Tab «${res.sourceTabs.join(', ')}»`
          : `Google Sheet "${res.title || 'សាលារៀន'}"`;
      const removedSuffix =
        (res.removedExtraCount ?? 0) > 0
          ? shouldReplaceSwitch
            ? ` (បានសម្អាតបញ្ជីចាស់ ${res.removedExtraCount} នាក់ចេញជាមុន)`
            : ` និងបានលុបជួរខុសគ្នាចំនួន ${res.removedExtraCount} ជួរចេញ`
          : '';
      if (res.status === 'imported') {
        setSuccessInfo({
          message: `បានទាញបញ្ជីឈ្មោះសិស្សចំនួន ${res.importedCount} នាក់ពី ${sourceLabel} (ឈ្មោះ C17:D · ថ្នាក់ E17:E) ចូលប្រព័ន្ធដោយជោគជ័យ${removedSuffix}។`,
          url: schoolConfig.spreadsheetUrl || undefined,
        });
      } else if (res.status === 'already_synced') {
        setSuccessInfo({
          message: `បានពិនិត្យ ${sourceLabel} (C17:D · E17:E) រួចរាល់ — សិស្សទាំង ${res.rows.length} នាក់មានក្នុងប្រព័ន្ធរួចហើយ${removedSuffix}។`,
          url: schoolConfig.spreadsheetUrl || undefined,
        });
      } else if (res.status === 'empty') {
        setErrorMsg(
          `រកមិនឃើញបញ្ជីឈ្មោះសិស្សនៅជួរ C17:D ក្នុង ${sourceLabel} ទេ — សូមពិនិត្យតារាងក្នុង Tab «${PREFERRED_STUDENT_SOURCE_TAB}»។`
        );
      }
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : 'មិនអាចអានឈ្មោះសិស្សពី Google Sheet បានទេ។'
      );
    } finally {
      setExtractingStudents(false);
      setReplaceConfirmOpen(false);
    }
  };

  const handleExtractStudentsFromSheet = async () => {
    if (!schoolConfig?.spreadsheetId) {
      setErrorMsg('សូមភ្ជាប់ Google Sheet ជាមុនសិន។');
      return;
    }

    setErrorMsg(null);
    setSuccessInfo(null);
    setExtractingStudents(true);
    try {
      const rawChoice = extractSourceTab.trim();
      const selectedChoice =
        !rawChoice || (detectedTabs.length === 0 && rawChoice === PREFERRED_STUDENT_SOURCE_TAB)
          ? '__AUTO__'
          : rawChoice;
      const res = await onPullStudentsFromLinkedSheet({
        spreadsheetId: schoolConfig.spreadsheetId,
        allowOAuthPrompt: true,
        defaultGrade: extractDefaultGrade,
        defaultSection: extractDefaultSection,
        targetTab: selectedChoice,
        autoImportNew: false,
        existingTitle: schoolConfig.spreadsheetTitle,
      });

      if (res.sheetTitles.length > 0) {
        lastFetchedTabsSheetIdRef.current = schoolConfig.spreadsheetId;
        setDetectedTabs(res.sheetTitles);
        setTermTabMap((prev) => ({ ...res.autoMappedTabs, ...prev }));
      }

      if (res.status === 'needs_oauth') {
        setNeedsGoogleAuthForStudents(true);
        setErrorMsg(
          'សូមចុចជ្រើសរើសគណនី Google និងអនុញ្ញាតសិទ្ធិ Google Sheets ក្នុងផ្ទាំង Popup ដើម្បីអានឈ្មោះសិស្ស។'
        );
        return;
      }

      setNeedsGoogleAuthForStudents(false);
      if (res.rows.length === 0) {
        setErrorMsg(
          `រកមិនឃើញបញ្ជីឈ្មោះសិស្សក្នុង ${
            res.sourceTabs.length > 0
              ? `Tab «${res.sourceTabs.join(', ')}»`
              : selectedChoice === '__ALL_TABS__'
              ? `${res.sheetTitles.length} Tab`
              : `Tab «${selectedChoice}»`
          } ទេ — សូមពិនិត្យថាជួរ C17:D មានឈ្មោះសិស្ស និងជួរ E17:E មានថ្នាក់រៀន។`
        );
        return;
      }
      setSkipDuplicates(true);
      setReplaceAllBeforeImport(false);
      setSheetImportRows(res.rows);
    } catch (err) {
      if (err instanceof SheetsAuthExpiredError) {
        onClearGoogleToken();
      }
      setErrorMsg(
        err instanceof Error ? err.message : 'មិនអាចអានឈ្មោះសិស្សពី Google Sheet បានទេ។'
      );
    } finally {
      setExtractingStudents(false);
    }
  };

  const handleConfirmImportFromSheet = async () => {
    if (!sheetImportRows) return;
    const rowsToImport =
      replaceAllBeforeImport || !skipDuplicates
        ? sheetImportRows
        : sheetImportRows.filter((r) => !r.isDuplicate);
    if (rowsToImport.length === 0) {
      setSheetImportRows(null);
      return;
    }
    setImportingFromSheet(true);
    setSheetImportProgress({ done: 0, total: rowsToImport.length });
    setErrorMsg(null);
    try {
      if (replaceAllBeforeImport && isAdmin && schoolConfig?.spreadsheetId) {
        const rawChoice = extractSourceTab.trim();
        const selectedChoice =
          !rawChoice || (detectedTabs.length === 0 && rawChoice === PREFERRED_STUDENT_SOURCE_TAB)
            ? '__AUTO__'
            : rawChoice;
        const res = await onPullStudentsFromLinkedSheet({
          spreadsheetId: schoolConfig.spreadsheetId,
          allowOAuthPrompt: true,
          defaultGrade: extractDefaultGrade,
          defaultSection: extractDefaultSection,
          targetTab: selectedChoice,
          autoImportNew: true,
          replaceAllExisting: true,
          existingTitle: schoolConfig.spreadsheetTitle,
        });
        setSheetImportRows(null);
        setReplaceAllBeforeImport(false);
        const removedCnt = res.removedExtraCount ?? 0;
        setSuccessInfo({
          message:
            removedCnt > 0 || res.importedCount > 0
              ? `បានសម្អាតទិន្នន័យលើស/ចាស់ ${removedCnt} នាក់ និងបន្ថែម/កែតម្រូវសិស្សថ្មី ${res.importedCount} នាក់ (សរុបក្នុង Sheet ${res.rows.length} នាក់ · C17:D · E17:E) ដោយជោគជ័យ។`
              : `បញ្ជីឈ្មោះសិស្សទាំង ${res.rows.length} នាក់ត្រូវគ្នាជាមួយ Google Sheet រួចរាល់ហើយ។`,
          url: schoolConfig?.spreadsheetUrl || undefined,
        });
        return;
      }

      let clearedCount = 0;
      if (replaceAllBeforeImport && isAdmin && onDeleteAllStudents && totalStudents > 0) {
        const delRes = await onDeleteAllStudents({ alsoDeleteScores: true });
        clearedCount = delRes.deletedStudents;
      }
      const count = await onImportStudents(
        rowsToImport.map((r) => ({
          studentCode: r.studentCode,
          fullName: r.fullName,
          gender: r.gender,
          dob: r.dob,
          grade: r.grade,
          section: r.section,
        })),
        (done, total) => setSheetImportProgress({ done, total })
      );
      setSheetImportRows(null);
      setReplaceAllBeforeImport(false);
      setSuccessInfo({
        message:
          clearedCount > 0
            ? `បានសម្អាតឈ្មោះចាស់ទាំង ${clearedCount} នាក់ និងទាញបញ្ជីសិស្សថ្មីចំនួន ${count} នាក់ (C17:D · ថ្នាក់ E17:E) ចូលប្រព័ន្ធដោយជោគជ័យ។`
            : `បានទាញបញ្ជីឈ្មោះសិស្សចំនួន ${count} នាក់ (ឈ្មោះ C17:D · ថ្នាក់ E17:E) ពី Google Sheet ចូលប្រព័ន្ធដោយជោគជ័យ។`,
        url: schoolConfig?.spreadsheetUrl || undefined,
      });
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : 'មិនអាចនាំចូលឈ្មោះសិស្សពី Google Sheet បានទេ។'
      );
    } finally {
      setImportingFromSheet(false);
      setSheetImportProgress(null);
    }
  };

  const handleRequestMonthPatch = async (cls?: ClassGroup) => {
    if (!schoolConfig?.spreadsheetId && !hasValidWebhook) {
      setErrorMsg('សូមភ្ជាប់ Google Sheet ជាមុនសិន។');
      return;
    }

    let targetTab = (termTabMap[selectedTerm] || schoolConfig?.termSheetTabMap?.[selectedTerm] || '').trim();

    if (!googleAccessToken && hasValidWebhook && schoolConfig?.liveWebhookUrl) {
      setExecuting(true);
      try {
        if (cls) {
          const idToken = await auth.currentUser?.getIdToken().catch(() => undefined);
          const smartPatches = buildSmartMonthPatches({
            tabTitle: targetTab,
            termId: selectedTerm,
            students,
            scoresByDocId,
            targetClasses: [{ grade: cls.grade, section: cls.section }],
            includeNullClears: true,
          });
          if (smartPatches.length === 0) {
            setErrorMsg(
              `មិនទាន់មានពិន្ទុក្នុងថ្នាក់ ${cls.label} សម្រាប់ «${activeTermLabel}» ដើម្បីបញ្ជូនទេ។`
            );
            return;
          }
          const res = await syncMonthPatchesViaWebhook(
            schoolConfig.liveWebhookUrl,
            { smartPatches },
            idToken,
            schoolConfig.spreadsheetId
          );
          if (res.verifiedViaProxy && res.totalCellsWritten === 0) {
            setErrorMsg(
              `រកមិនឃើញក្រឡាសិស្ស ឬមុខវិជ្ជាត្រូវគ្នាក្នុង Tab «${targetTab || activeTermLabel}» នៃ Google Sheet ទេ។`
            );
            return;
          }
          await onRecordSheetSync();
          setSuccessInfo({
            message: `បានបញ្ជូនពិន្ទុថ្នាក់ ${cls.label} ចូល Tab «${res.updatedTabs[0] || targetTab || activeTermLabel}» តាម Live ដោយជោគជ័យ។`,
            url: schoolConfig.spreadsheetUrl || undefined,
            tabs: res.updatedTabs,
          });
        } else {
          await onTriggerLiveSyncAll(selectedTerm);
          setSuccessInfo({
            message: `បានបញ្ជូនពិន្ទុគ្រប់ថ្នាក់ (${classGroups.length} ថ្នាក់) ចូល Tab «${targetTab || activeTermLabel}» តាម Live ដោយជោគជ័យ។`,
            url: schoolConfig?.spreadsheetUrl || undefined,
          });
        }
      } catch (err) {
        setErrorMsg(
          err instanceof Error ? err.message : 'មិនអាចបញ្ជូនពិន្ទុទៅ Google Sheets បានទេ។'
        );
      } finally {
        setExecuting(false);
      }
      return;
    }

    if (!schoolConfig?.spreadsheetId) {
      setErrorMsg('សូមភ្ជាប់ Google Sheet ជាមុនសិន។');
      return;
    }

    const token = await ensureToken();
    if (!token) return;

    setExecuting(true);
    try {
      if (!targetTab) {
        const meta = await fetchSpreadsheetMeta(schoolConfig.spreadsheetId, token);
        lastFetchedTabsSheetIdRef.current = meta.spreadsheetId;
        setDetectedTabs(meta.sheetTitles);
        const autoMapped = autoMapTermsToSheetTabs(meta.sheetTitles);
        setTermTabMap((prev) => ({ ...autoMapped, ...prev }));
        targetTab = (autoMapped[selectedTerm] || '').trim();
        if (targetTab) {
          await onSaveSheetTabMapping({
            sheetSyncMode: 'month_tabs',
            termSheetTabMap: { ...autoMapped, ...termTabMap, [selectedTerm]: targetTab },
          }).catch(() => {});
        }
      }

      if (!targetTab) {
        setErrorMsg(
          `មិនទាន់បានកំណត់ឈ្មោះ Tab សម្រាប់ «${activeTermLabel}» ទេ។ សូមជ្រើសរើស Tab ក្នុងផ្នែក «ផ្គូផ្គងខែទៅ Google Sheet Tab» ខាងលើជាមុនសិន។`
        );
        return;
      }

      const rows = await fetchSheetTabValues(schoolConfig.spreadsheetId, token, targetTab);
      const plan = planMonthTabScorePatches({
        tabTitle: targetTab,
        rows,
        students,
        scoresByDocId,
        termId: selectedTerm,
        filterGrade: cls?.grade,
        filterSection: cls?.section,
      });

      if (plan.patches.length === 0) {
        setErrorMsg(
          `មិនមានក្រឡាពិន្ទុត្រូវបញ្ជូនទៅ Tab «${targetTab}» ទេ (សូមពិនិត្យថាបានបញ្ចូលពិន្ទុក្នុងខែនេះ ហើយឈ្មោះសិស្ស និងជួរមុខវិជ្ជាត្រូវគ្នាជាមួយ Google Sheet)។`
        );
        return;
      }

      setPendingConfirm({
        type: 'month_patch',
        plan,
        classLabel: cls?.label,
      });
    } catch (err) {
      if (err instanceof SheetsAuthExpiredError) {
        onClearGoogleToken();
      }
      setErrorMsg(
        err instanceof Error ? err.message : 'មិនអាចអានទម្រង់ Google Sheet ដើម្បីរៀបចំការបញ្ជូនពិន្ទុបានទេ។'
      );
    } finally {
      setExecuting(false);
    }
  };

  const handleRequestSyncAll = async () => {
    setErrorMsg(null);
    setSuccessInfo(null);

    if (sheetSyncMode === 'month_tabs') {
      await handleRequestMonthPatch();
      return;
    }

    // If OAuth token isn't active but Apps Script Webhook is configured, sync immediately without popup
    if (!googleAccessToken && hasValidWebhook) {
      setExecuting(true);
      try {
        await onTriggerLiveSyncAll(selectedTerm);
        setSuccessInfo({
          message: `បានបញ្ជូនពិន្ទុគ្រប់ថ្នាក់ (${classGroups.length} ថ្នាក់) ទៅ Google Sheet តាម Live ដោយជោគជ័យ។`,
          url: schoolConfig?.spreadsheetUrl || undefined,
        });
      } catch (err) {
        setErrorMsg(
          err instanceof Error ? err.message : 'មិនអាចបញ្ជូនទិន្នន័យទៅ Google Sheets បានទេ។'
        );
      } finally {
        setExecuting(false);
      }
      return;
    }

    const token = await ensureToken();
    if (!token) return;
    setPendingConfirm({
      type: 'sync_all',
      termLabel: activeTermLabel,
      classCount: classGroups.length,
      tabCount: uniqueGradeCount + 2,
    });
  };

  const handleRequestSyncClass = async (
    cls: ClassGroup,
    tabTitle: string,
    scoredSubjects: number
  ) => {
    setErrorMsg(null);
    setSuccessInfo(null);

    if (sheetSyncMode === 'month_tabs') {
      await handleRequestMonthPatch(cls);
      return;
    }

    if (!googleAccessToken && hasValidWebhook && schoolConfig?.liveWebhookUrl) {
      setExecuting(true);
      try {
        const tabsPayload = buildLiveTabsForTargets({
          classGroups,
          targetClasses: [{ grade: cls.grade, section: cls.section }],
          scoresByDocId,
          teacherAssignmentsByDocId,
          termId: selectedTerm,
          includeSummaryTabs: true,
          disabledSubjectsByGrade: schoolConfig?.disabledSubjectsByGrade,
          schoolName: activeSchoolName,
        });
        const idToken = await auth.currentUser?.getIdToken().catch(() => undefined);
        await syncTabsViaWebhook(
          schoolConfig.liveWebhookUrl,
          tabsPayload,
          idToken,
          schoolConfig.spreadsheetId
        );
        await onRecordSheetSync();
        setSuccessInfo({
          message: `បានបញ្ជូនពិន្ទុថ្នាក់ ${cls.label} ចូលសន្លឹក "${tabTitle}" (រួមគ្រប់ផ្នែក និងលោតខែចុះក្រោម) តាម Live ដោយជោគជ័យ។`,
          url: schoolConfig.spreadsheetUrl || undefined,
          tabs: tabsPayload.map((t) => t.tabTitle),
        });
      } catch (err) {
        setErrorMsg(
          err instanceof Error ? err.message : 'មិនអាចបញ្ជូនថ្នាក់នេះទៅ Google Sheets បានទេ។'
        );
      } finally {
        setExecuting(false);
      }
      return;
    }

    const token = await ensureToken();
    if (!token) return;
    setPendingConfirm({
      type: 'sync_class',
      cls,
      tabTitle,
      scoredSubjects,
    });
  };

  const saveWebhookFromInput = async (rawValue: string) => {
    if (webhookLockRef.current) return;
    const trimmed = rawValue.trim();

    if (!trimmed) {
      setErrorMsg('សូមបិទភ្ជាប់តំណលីង Google Apps Script Web App (/exec) ជាមុនសិន។');
      return;
    }
    if (!isValidAppsScriptWebhookUrl(trimmed)) {
      setErrorMsg(
        'តំណលីង Apps Script មិនត្រឹមត្រូវទេ — ត្រូវផ្តើមដោយ https://script.google.com/macros/s/... និងបញ្ចប់ដោយ /exec។'
      );
      return;
    }

    webhookLockRef.current = true;
    setSavingWebhook(true);
    setErrorMsg(null);
    setSuccessInfo(null);

    try {
      const idToken = await auth.currentUser?.getIdToken().catch(() => undefined);
      const checkRes = await verifyAppsScriptWebhookAccess(
        trimmed,
        idToken,
        schoolConfig?.spreadsheetId
      );
      setWebhookCheckState({
        status: 'ok',
        bridgeVersion: checkRes.bridgeVersion,
      });
      lastVerifiedWebhookRef.current = `${trimmed}__${schoolConfig?.spreadsheetId ?? ''}`;

      await onSaveLiveSyncSettings({
        liveSyncEnabled: true,
        liveWebhookUrl: trimmed,
      });

      if (classGroups.length > 0) {
        await onTriggerLiveSyncAll(selectedTerm, trimmed);
      }

      setSuccessInfo({
        message:
          'បានភ្ជាប់ Live ស្វ័យប្រវត្តិ (Apps Script) ដោយជោគជ័យ! រាល់ការបន្ថែម កែ ឬលុបពិន្ទុ និងសិស្សនឹងលោតទៅ Google Sheet ស្វ័យប្រវត្តិភ្លាមៗ។',
        url: schoolConfig?.spreadsheetUrl || undefined,
      });
    } catch (err) {
      const msg =
        err instanceof Error ? err.message : 'មិនអាចរក្សាទុកតំណលីង Live ស្វ័យប្រវត្តិបានទេ។';
      setWebhookCheckState({ status: 'error', message: msg });
      setShowScriptGuide(true);
      setErrorMsg(msg);
    } finally {
      webhookLockRef.current = false;
      setSavingWebhook(false);
    }
  };

  const handleWebhookInputChange = (nextVal: string) => {
    setWebhookInput(nextVal);
    if (errorMsg) setErrorMsg(null);
    if (isValidAppsScriptWebhookUrl(nextVal)) {
      void saveWebhookFromInput(nextVal);
    }
  };

  const handleRemoveWebhook = async () => {
    setSavingWebhook(true);
    setErrorMsg(null);
    try {
      await onSaveLiveSyncSettings({
        liveSyncEnabled: isLiveEnabled,
        liveWebhookUrl: '',
      });
      setWebhookInput('');
      setSuccessInfo({
        message: 'បានដកតំណលីង Apps Script Live Webhook ចេញហើយ។',
      });
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : 'មិនអាចដកតំណលីងចេញបានទេ។'
      );
    } finally {
      setSavingWebhook(false);
    }
  };

  const handleToggleLiveSync = async () => {
    setErrorMsg(null);
    setSuccessInfo(null);
    const nextEnabled = !isLiveEnabled;
    try {
      await onSaveLiveSyncSettings({
        liveSyncEnabled: nextEnabled,
      });
      if (nextEnabled && (googleAccessToken || hasValidWebhook) && classGroups.length > 0) {
        await onTriggerLiveSyncAll(selectedTerm);
        setSuccessInfo({
          message: 'បានបើកដំណើរការបញ្ជូន Live ស្វ័យប្រវត្តិទៅ Google Sheet ហើយ។',
          url: schoolConfig?.spreadsheetUrl || undefined,
        });
      }
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : 'មិនអាចផ្លាស់ប្តូរការកំណត់ Live Sync បានទេ។'
      );
    }
  };

  const linkSpreadsheetFromInput = async (rawValue: string) => {
    if (linkingLockRef.current) return;

    setErrorMsg(null);
    setSuccessInfo(null);

    if (isPublishedSpreadsheetLink(rawValue)) {
      setErrorMsg(
        'លីងនេះជាលីង Publish (អានតែប៉ុណ្ណោះ)។ សូមចម្លងលីងធម្មតាពីរបារអាសយដ្ឋាន Google Sheet (មាន /spreadsheets/d/.../edit)។'
      );
      return;
    }

    const extractedId = extractSpreadsheetId(rawValue);
    if (!extractedId) {
      setErrorMsg('តំណលីង ឬលេខសម្គាល់ (Spreadsheet ID) របស់ Google Sheet មិនត្រឹមត្រូវទេ។');
      return;
    }

    linkingLockRef.current = true;
    setLinkingExisting(true);
    try {
      const previousSpreadsheetId = (schoolConfig?.spreadsheetId ?? '').trim();
      let resolvedId = extractedId;
      let resolvedTitle = `ពិន្ទុសិស្ស — ${activeSchoolName}`;
      let resolvedUrl = buildSpreadsheetUrl(extractedId);
      let autoMappedTabs: Record<string, string> | undefined;
      let activeToken = googleAccessToken;

      const isSwitchingSchoolSheet = Boolean(
        previousSpreadsheetId && previousSpreadsheetId !== extractedId
      );
      if (isSwitchingSchoolSheet) {
        setDetectedTabs([]);
        setTermTabMap({});
        setSheetImportRows(null);
      }

      // If Google OAuth token is already active, fetch the exact Sheet title + existing tabs
      if (activeToken) {
        try {
          const meta = await fetchSpreadsheetMeta(extractedId, activeToken);
          resolvedId = meta.spreadsheetId;
          resolvedTitle = meta.title;
          resolvedUrl = meta.spreadsheetUrl;
          lastFetchedTabsSheetIdRef.current = meta.spreadsheetId;
          setDetectedTabs(meta.sheetTitles);
          if (meta.sheetTitles.length > 0) {
            autoMappedTabs = autoMapTermsToSheetTabs(meta.sheetTitles);
            setTermTabMap(autoMappedTabs);
          }
        } catch (metaErr) {
          if (metaErr instanceof SheetsAuthExpiredError) {
            onClearGoogleToken();
            activeToken = null;
          }
        }
      }

      await onSaveSchoolSpreadsheet({
        spreadsheetId: resolvedId,
        spreadsheetTitle: resolvedTitle,
        spreadsheetUrl: resolvedUrl,
        sheetSyncMode,
        termSheetTabMap: isSwitchingSchoolSheet ? (autoMappedTabs ?? {}) : autoMappedTabs,
      });

      setLinkInput('');
      const modeTag = isSwitchingSchoolSheet
        ? 'switch'
        : hasOnlyBogusStudents
        ? 'bogus'
        : 'empty';
      autoAttemptedPullSheetIdRef.current = `${resolvedId}__${
        activeToken ? 'oauth' : 'pub'
      }__${modeTag}`;

      const pullRes = await onPullStudentsFromLinkedSheet({
        spreadsheetId: resolvedId,
        allowOAuthPrompt: false,
        defaultGrade: extractDefaultGrade,
        defaultSection: extractDefaultSection,
        targetTab: '__AUTO__',
        autoImportNew: true,
        replaceAllExisting: isSwitchingSchoolSheet && isAdmin,
        customToken: activeToken ?? undefined,
        existingTitle: resolvedTitle,
      });

      if (pullRes.sheetTitles.length > 0) {
        lastFetchedTabsSheetIdRef.current = resolvedId;
        setDetectedTabs(pullRes.sheetTitles);
        setTermTabMap((prev) => ({ ...pullRes.autoMappedTabs, ...prev }));
      }

      const finalTitle = pullRes.title || resolvedTitle;
      const sourceLabel =
        pullRes.sourceTabs.length > 0
          ? `Tab «${pullRes.sourceTabs.join(', ')}»`
          : `${pullRes.sheetTitles.length} Tab`;
      if (pullRes.status === 'imported') {
        setNeedsGoogleAuthForStudents(false);
        setPendingSwitchReplace(false);
        const removedPart =
          (pullRes.removedExtraCount ?? 0) > 0
            ? ` (បានសម្អាតសិស្សសាលាចាស់ ${pullRes.removedExtraCount} នាក់ចេញ)`
            : '';
        setSuccessInfo({
          message: `បានភ្ជាប់ Google Sheet "${finalTitle}" និងបង្ហាញសិស្សសាលានេះចំនួន ${pullRes.rows.length} នាក់ពី ${sourceLabel} រួចរាល់${removedPart}។`,
          url: resolvedUrl,
        });
      } else if (pullRes.status === 'already_synced') {
        setNeedsGoogleAuthForStudents(false);
        setPendingSwitchReplace(false);
        const removedPart =
          (pullRes.removedExtraCount ?? 0) > 0
            ? ` (បានសម្អាតសិស្សសាលាចាស់ ${pullRes.removedExtraCount} នាក់ចេញ)`
            : '';
        setSuccessInfo({
          message: `បានភ្ជាប់ Google Sheet "${finalTitle}" រួចរាល់ — សិស្សទាំង ${pullRes.rows.length} នាក់ពី ${sourceLabel} ត្រូវគ្នាក្នុងប្រព័ន្ធហើយ${removedPart}។`,
          url: resolvedUrl,
        });
      } else if (pullRes.status === 'needs_oauth') {
        setNeedsGoogleAuthForStudents(true);
        setPendingSwitchReplace(isSwitchingSchoolSheet);
        setSuccessInfo({
          message: `បានប្តូរទៅលីង Google Sheet "${finalTitle}" រួចហើយ — សូមចុចប៊ូតុង «ភ្ជាប់សិទ្ធិ Google ដើម្បីទាញឈ្មោះសិស្ស» ខាងក្រោមដើម្បីទាញសិស្សសាលានេះចូលជំនួស។`,
          url: resolvedUrl,
        });
      } else {
        setNeedsGoogleAuthForStudents(false);
        setPendingSwitchReplace(isSwitchingSchoolSheet);
        setSuccessInfo({
          message: `បានភ្ជាប់ Google Sheet "${finalTitle}" រួចរាល់ ប៉ុន្តែរកមិនឃើញឈ្មោះសិស្សក្នុង ${sourceLabel} ទេ។`,
          url: resolvedUrl,
        });
      }
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : 'មិនអាចរក្សាទុកការភ្ជាប់ Google Sheet បានទេ។'
      );
    } finally {
      linkingLockRef.current = false;
      setLinkingExisting(false);
    }
  };

  const handleLinkExisting = async () => {
    await linkSpreadsheetFromInput(linkInput);
  };

  const handleLinkInputChange = (nextValue: string) => {
    setLinkInput(nextValue);
    if (errorMsg) setErrorMsg(null);
    // Auto-connect immediately when a complete Google Sheets URL is pasted/inserted
    if (
      /docs\.google\.com\/spreadsheets\//i.test(nextValue) &&
      extractSpreadsheetId(nextValue)
    ) {
      void linkSpreadsheetFromInput(nextValue);
    }
  };

  const handleExecuteConfirmedAction = async () => {
    if (!pendingConfirm) return;
    if (!googleAccessToken) {
      setPendingConfirm(null);
      setErrorMsg('សិទ្ធិតភ្ជាប់ Google Sheets មិនទាន់មានទេ។ សូមភ្ជាប់ម្តងទៀត។');
      return;
    }

    setExecuting(true);
    setErrorMsg(null);
    setSuccessInfo(null);

    try {
      if (pendingConfirm.type === 'create') {
        const created = await createSchoolSpreadsheet(
          googleAccessToken,
          pendingConfirm.title,
          activeSchoolName
        );
        await onSaveSchoolSpreadsheet({
          spreadsheetId: created.spreadsheetId,
          spreadsheetTitle: created.title,
          spreadsheetUrl: created.spreadsheetUrl,
          sheetSyncMode: 'grade_tabs',
        });
        setSheetSyncMode('grade_tabs');
        setSuccessInfo({
          message: `បានបង្កើត និងភ្ជាប់ Google Sheet ថ្មី "${created.title}" ដោយជោគជ័យ។`,
          url: created.spreadsheetUrl,
        });
      } else if (pendingConfirm.type === 'sync_all' && schoolConfig?.spreadsheetId) {
        const result: SyncResult = await syncAllClassesToGoogleSheet({
          spreadsheetId: schoolConfig.spreadsheetId,
          accessToken: googleAccessToken,
          classGroups,
          scoresByDocId,
          teacherAssignmentsByDocId,
          termId: selectedTerm,
          disabledSubjectsByGrade: schoolConfig.disabledSubjectsByGrade,
          schoolName: activeSchoolName,
        });
        await onRecordSheetSync();
        setSuccessInfo({
          message: `បានបញ្ជូនពិន្ទុគ្រប់ថ្នាក់ (${classGroups.length} ថ្នាក់ · ${result.updatedTabs.length} សន្លឹក) ទៅក្នុង Google Sheet ដោយជោគជ័យ។`,
          url: result.spreadsheetUrl,
          tabs: result.updatedTabs,
        });
      } else if (pendingConfirm.type === 'sync_class' && schoolConfig?.spreadsheetId) {
        const gradeClasses = classGroups.filter(
          (g) => g.grade === pendingConfirm.cls.grade
        );
        const result: SyncResult = await syncGradeToGoogleSheet({
          spreadsheetId: schoolConfig.spreadsheetId,
          accessToken: googleAccessToken,
          grade: pendingConfirm.cls.grade,
          gradeClasses,
          scoresByDocId,
          teacherAssignmentsByDocId,
          termId: selectedTerm,
          schoolName: activeSchoolName,
        });
        await onRecordSheetSync();
        setSuccessInfo({
          message: `បានបញ្ជូនតារាងពិន្ទុថ្នាក់ ${pendingConfirm.cls.label} ចូលសន្លឹក "${pendingConfirm.tabTitle}" (រួមគ្រប់ផ្នែក និងខែលោតចុះក្រោម) ដោយជោគជ័យ។`,
          url: result.spreadsheetUrl,
          tabs: result.updatedTabs,
        });
      } else if (pendingConfirm.type === 'month_patch' && schoolConfig?.spreadsheetId) {
        const patchResult = await applyMonthTabScorePatches(
          schoolConfig.spreadsheetId,
          googleAccessToken,
          pendingConfirm.plan.patches
        );
        await onRecordSheetSync();
        setSuccessInfo({
          message: `បានបំពេញពិន្ទុ ${patchResult.updatedCells} ក្រឡា (${pendingConfirm.plan.matchedStudentsCount} សិស្ស) ចូល Tab «${pendingConfirm.plan.tabTitle}» ដោយរក្សាឈ្មោះសិស្ស និងរូបមន្តដើមទាំងស្រុង។`,
          url: schoolConfig.spreadsheetUrl || undefined,
          tabs: patchResult.updatedTabs,
        });
      }
    } catch (err) {
      if (err instanceof SheetsAuthExpiredError) {
        onClearGoogleToken();
      }
      setErrorMsg(
        err instanceof Error ? err.message : 'មានបញ្ហាក្នុងការបញ្ជូនទិន្នន័យទៅ Google Sheets។'
      );
    } finally {
      setExecuting(false);
      setPendingConfirm(null);
    }
  };

  return (
    <div className="space-y-6">
      {/* Feedback Banners */}
      {errorMsg && (
        <div className="p-4 rounded-xl bg-rose-50 border border-rose-200 flex items-start justify-between gap-3">
          <div className="flex items-start gap-2.5 text-sm text-rose-800">
            <AlertCircle className="w-4 h-4 mt-0.5 shrink-0 text-rose-600" />
            <span>{errorMsg}</span>
          </div>
          <button
            type="button"
            onClick={() => setErrorMsg(null)}
            className="text-rose-500 hover:text-rose-800 cursor-pointer"
            aria-label="បិទសារកំហុស"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      )}

      {successInfo && (
        <div className="p-4 rounded-xl bg-emerald-50 border border-emerald-200 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-start gap-2.5 text-sm text-emerald-900">
            <CheckCircle2 className="w-4 h-4 mt-0.5 shrink-0 text-emerald-600" />
            <div className="space-y-0.5">
              <div className="font-medium">{successInfo.message}</div>
              {successInfo.tabs && successInfo.tabs.length > 0 && (
                <div className="text-xs text-emerald-700">
                  សន្លឹកដែលបានធ្វើបច្ចុប្បន្នភាព៖ {successInfo.tabs.slice(0, 6).join(', ')}
                  {successInfo.tabs.length > 6 ? ` និង ${successInfo.tabs.length - 6} សន្លឹកទៀត` : ''}
                </div>
              )}
            </div>
          </div>
          {successInfo.url && (
            <a
              href={successInfo.url}
              target="_blank"
              rel="noopener noreferrer"
              className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 transition-colors whitespace-nowrap"
            >
              <ExternalLink className="w-3.5 h-3.5" />
              បើកមើលក្នុង Google Sheet
            </a>
          )}
        </div>
      )}

      {hasLinkedSheet &&
        (needsGoogleAuthForStudents ||
          pendingSwitchReplace ||
          totalStudents === 0 ||
          (isAdmin && hasOnlyBogusStudents)) && (
          <div className="p-4 sm:p-5 rounded-2xl bg-amber-50 border border-amber-300 flex flex-wrap items-center justify-between gap-4">
            <div className="flex items-start gap-3 text-sm text-amber-950">
              <Users className="w-5 h-5 mt-0.5 shrink-0 text-amber-700" />
              <div className="space-y-0.5">
                <div className="font-bold">
                  {needsGoogleAuthForStudents
                    ? pendingSwitchReplace
                      ? 'បានប្តូរលីងសាលាថ្មី — សូមភ្ជាប់សិទ្ធិ Google ដើម្បីបង្ហាញសិស្សសាលានេះ'
                      : 'បានភ្ជាប់លីង Google Sheet រួចហើយ — សូមភ្ជាប់សិទ្ធិ Google ដើម្បីទាញឈ្មោះសិស្ស'
                    : hasOnlyBogusStudents
                    ? `រកឃើញទិន្នន័យមិនមែនជាឈ្មោះសិស្ស — សូមទាញបញ្ជីឈ្មោះសិស្សថ្មីពី Tab «${PREFERRED_STUDENT_SOURCE_TAB}»`
                    : pendingSwitchReplace
                    ? 'បានប្តូរលីង Google Sheet ថ្មី — សូមចុចទាញដើម្បីបង្ហាញសិស្សសាលានេះ'
                    : 'Google Sheet ត្រូវបានភ្ជាប់រួចហើយ ប៉ុន្តែមិនទាន់មានសិស្សក្នុងប្រព័ន្ធនៅឡើយទេ'}
                </div>
                <p className="text-xs text-amber-900 leading-relaxed">
                  {needsGoogleAuthForStudents
                    ? `ឯកសារ Google Sheet នេះជាឯកសារឯកជន (Private)។ សូមចុចប៊ូតុងខាងស្តាំដើម្បីអនុញ្ញាតសិទ្ធិ Google រួចប្រព័ន្ធនឹងទាញបញ្ជីឈ្មោះសិស្ស${pendingSwitchReplace ? 'របស់សាលានេះមកជំនួស' : `ពី Tab «${PREFERRED_STUDENT_SOURCE_TAB}»`}ដោយស្វ័យប្រវត្តិ។`
                    : `ចុចប៊ូតុងខាងស្តាំដើម្បីអាន និងទាញបញ្ជីឈ្មោះសិស្សពី Tab «${PREFERRED_STUDENT_SOURCE_TAB}» ចូលប្រព័ន្ធដោយស្វ័យប្រវត្តិ។`}
                </p>
              </div>
            </div>
            <button
              type="button"
              disabled={extractingStudents || signingIn}
              onClick={() => void handleQuickPullStudents()}
              className="inline-flex items-center gap-2 h-10 px-4 text-xs sm:text-sm font-semibold text-white bg-emerald-700 rounded-xl hover:bg-emerald-800 disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
            >
              {extractingStudents ? (
                <Loader2 className="w-4 h-4 animate-spin" />
              ) : (
                <Users className="w-4 h-4" />
              )}
              {needsGoogleAuthForStudents
                ? 'ភ្ជាប់សិទ្ធិ Google ដើម្បីទាញឈ្មោះសិស្ស'
                : 'ទាញបញ្ជីឈ្មោះសិស្សឥឡូវនេះ'}
            </button>
          </div>
        )}

      {/* Top Grid: Google Connection + Linked School Spreadsheet */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
        {/* Connection Card */}
        <section className="lg:col-span-5 surface-card rounded-2xl p-6 flex flex-col justify-between space-y-5">
          <div className="space-y-2">
            <div className="flex items-center gap-2.5 text-[#142B63]">
              <FileSpreadsheet className="w-5 h-5" />
              <h2 className="font-khmer-heading text-base font-bold text-[#102454]">
                ការតភ្ជាប់គណនី Google Sheets
              </h2>
            </div>
            <p className="text-sm text-slate-600 leading-relaxed">
              នៅពេលគ្រូមុខវិជ្ជាបញ្ចូលពិន្ទុរួច អាចបញ្ជូនពិន្ទុដោយផ្ទាល់ចូលទៅក្នុងឯកសារ Google Sheet រួមរបស់សាលា ដោយរក្សាទុកទាំងតារាងតាមថ្នាក់ និងរបាយការណ៍សរុប។
            </p>
          </div>

          <div className="pt-4 border-t border-slate-100 space-y-3">
            <div className="flex items-center justify-between text-xs">
              <span className="text-slate-500">ស្ថានភាពសិទ្ធិ Google Sheets</span>
              <span
                className={`font-semibold ${
                  googleAccessToken ? 'text-emerald-700' : 'text-amber-700'
                }`}
              >
                {googleAccessToken ? 'បានភ្ជាប់រួចរាល់' : 'មិនទាន់ភ្ជាប់ក្នុងវគ្គនេះ'}
              </span>
            </div>

            {googleAccessToken ? (
              <button
                type="button"
                disabled={signingIn}
                onClick={handleConnect}
                className="w-full inline-flex items-center justify-center gap-2.5 h-10 px-4 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors cursor-pointer whitespace-nowrap"
              >
                <RefreshCw className={`w-3.5 h-3.5 ${signingIn ? 'animate-spin' : ''}`} />
                ភ្ជាប់សិទ្ធិ Google ម្តងទៀត
              </button>
            ) : (
              <button
                type="button"
                disabled={signingIn}
                onClick={handleConnect}
                className="w-full inline-flex items-center justify-center gap-2.5 h-10 px-4 text-sm font-medium text-slate-800 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 shadow-xs transition-colors cursor-pointer whitespace-nowrap"
              >
                <GoogleGIcon />
                {signingIn ? 'កំពុងភ្ជាប់គណនី Google...' : 'ភ្ជាប់គណនី Google Sheets'}
              </button>
            )}
          </div>
        </section>

        {/* Linked Spreadsheet Card */}
        <section className="lg:col-span-7 surface-card rounded-2xl p-6 space-y-5">
          <div className="flex flex-wrap items-start justify-between gap-3">
            <div className="space-y-1">
              <h2 className="font-khmer-heading text-base font-bold text-[#102454]">
                ឯកសារ Google Sheet ផ្ទុកពិន្ទុរបស់សាលា
              </h2>
              <p className="text-xs text-slate-500">
                រាល់គ្រូមុខវិជ្ជានឹងបញ្ជូនពិន្ទុចូលទៅក្នុងឯកសារតែមួយនេះតាមសន្លឹកថ្នាក់នីមួយៗ
              </p>
            </div>
            {hasLinkedSheet && schoolConfig?.spreadsheetUrl && (
              <a
                href={schoolConfig.spreadsheetUrl}
                target="_blank"
                rel="noopener noreferrer"
                className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] shadow-xs transition-colors whitespace-nowrap"
              >
                <ExternalLink className="w-3.5 h-3.5 text-[#FDE68A]" />
                បើក Google Sheet
              </a>
            )}
          </div>

          {hasLinkedSheet && schoolConfig ? (
            <div className="p-4 rounded-lg bg-slate-50 border border-slate-200 space-y-2 text-xs">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <span className="text-sm font-semibold text-slate-900">
                  {schoolConfig.spreadsheetTitle || 'Google Sheet ពិន្ទុសិស្ស'}
                </span>
                <span className="font-numeric text-slate-500">
                  ID: {schoolConfig.spreadsheetId.slice(0, 18)}...
                </span>
              </div>
              <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-slate-600">
                <span>
                  បញ្ជូនចុងក្រោយ៖{' '}
                  <strong className="font-medium text-slate-800">
                    {formatSyncTimestamp(schoolConfig.lastSyncedAt)}
                  </strong>
                </span>
                {schoolConfig.lastSyncedBy && (
                  <>
                    <span aria-hidden="true" className="text-slate-300">
                      ·
                    </span>
                    <span>
                      ដោយ៖ <strong className="font-medium text-slate-800">{schoolConfig.lastSyncedBy}</strong>
                    </span>
                  </>
                )}
              </div>
            </div>
          ) : (
            <div className="p-4 rounded-lg bg-amber-50 border border-amber-200 text-xs text-amber-900 leading-relaxed">
              មិនទាន់បានភ្ជាប់ Google Sheet នៅឡើយទេ។ សូមបង្កើត Google Sheet ថ្មីស្វ័យប្រវត្តិ ឬបិទភ្ជាប់តំណលីង Google Sheet ដែលមានស្រាប់ខាងក្រោម។
            </div>
          )}

          {canConfigureSheet ? (
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4 pt-2 border-t border-slate-100">
              {/* Option 1: Auto-create */}
              <div className="space-y-2.5">
                <label htmlFor="new-sheet-title" className="block text-xs font-medium text-slate-700">
                  ១. បង្កើត Google Sheet ថ្មីស្វ័យប្រវត្តិ
                </label>
                <input
                  id="new-sheet-title"
                  type="text"
                  maxLength={180}
                  value={newSheetTitle}
                  onChange={(e) => setNewSheetTitle(e.target.value)}
                  placeholder="ឈ្មោះឯកសារ Google Sheet..."
                  className="w-full h-9 px-3 text-xs bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-[#1E3A8A]"
                />
                <button
                  type="button"
                  disabled={executing || signingIn}
                  onClick={() => void handleRequestCreate()}
                  className="w-full inline-flex items-center justify-center gap-1.5 h-9 px-3 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
                >
                  <FilePlus2 className="w-3.5 h-3.5" />
                  បង្កើត Google Sheet ថ្មី
                </button>
              </div>

              {/* Option 2: Link existing */}
              <div className="space-y-2.5">
                <label htmlFor="existing-sheet-url" className="block text-sm font-medium text-slate-800">
                  ២. បិទភ្ជាប់លីង Google Sheet (ភ្ជាប់ភ្លាមៗស្វ័យប្រវត្តិ)
                </label>
                <input
                  id="existing-sheet-url"
                  type="text"
                  value={linkInput}
                  disabled={linkingExisting}
                  onChange={(e) => handleLinkInputChange(e.target.value)}
                  onPaste={(e) => {
                    const pasted = e.clipboardData.getData('text');
                    if (pasted && extractSpreadsheetId(pasted)) {
                      e.preventDefault();
                      setLinkInput(pasted);
                      void linkSpreadsheetFromInput(pasted);
                    }
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter' && linkInput.trim()) {
                      e.preventDefault();
                      void handleLinkExisting();
                    }
                  }}
                  placeholder="បិទភ្ជាប់លីង https://docs.google.com/spreadsheets/d/..."
                  className="w-full h-10 px-3 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#1E3A8A]/20 focus:border-[#1E3A8A]"
                />
                <button
                  type="button"
                  disabled={linkingExisting || !linkInput.trim()}
                  onClick={() => void handleLinkExisting()}
                  className="w-full inline-flex items-center justify-center gap-1.5 h-10 px-3 text-sm font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
                >
                  {linkingExisting ? (
                    <Loader2 className="w-4 h-4 animate-spin" />
                  ) : (
                    <Link2 className="w-4 h-4 text-[#FDE68A]" />
                  )}
                  {linkingExisting ? 'កំពុងភ្ជាប់ Google Sheet...' : 'ភ្ជាប់ Google Sheet នេះ'}
                </button>
              </div>
            </div>
          ) : (
            <p className="text-xs text-slate-500 pt-2 border-t border-slate-100">
              ការផ្លាស់ប្តូរឯកសារ Google Sheet គោលត្រូវបានកំណត់ដោយរដ្ឋបាលសាលារៀន។ លោកគ្រូ អ្នកគ្រូអាចបញ្ជូនពិន្ទុថ្នាក់របស់ខ្លួនចូលទៅក្នុងឯកសារនេះបានភ្លាមៗ។
            </p>
          )}
        </section>
      </div>

      {/* Existing Month-Tab Google Sheets Mapping & Direct Student Extraction */}
      {hasLinkedSheet && (
        <section className="surface-card rounded-2xl p-6 space-y-6 border-2 border-emerald-700/15">
          <div className="flex flex-wrap items-start justify-between gap-4">
            <div className="space-y-1 max-w-2xl">
              <div className="flex items-center gap-2">
                <Table2 className="w-5 h-5 text-emerald-700" />
                <h2 className="font-khmer-heading text-base sm:text-lg font-bold text-[#102454]">
                  ប្រើ Google Sheet មានខែនីមួយៗ និងឈ្មោះសិស្សស្រេច (មិនលុបទម្រង់ដើម)
                </h2>
              </div>
              <p className="text-xs sm:text-sm text-slate-600 leading-relaxed">
                ប្រសិនបើឯកសារ Google Sheet របស់សាលាមាន Tab តាមខែ និងឈ្មោះសិស្សរួចជាស្រេច សូមផ្ទុកបញ្ជី Tab ដើម្បីទាញឈ្មោះសិស្សចូលប្រព័ន្ធ និងបញ្ជូនពិន្ទុចូលតែក្រឡាមុខវិជ្ជាតាមខែនីមួយៗដោយមិនលុបឈ្មោះ ឬរូបមន្តដើមឡើយ។
              </p>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                disabled={loadingTabs || signingIn}
                onClick={() => void handleLoadSpreadsheetTabs()}
                className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
              >
                {loadingTabs ? (
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <RefreshCw className="w-3.5 h-3.5 text-[#FDE68A]" />
                )}
                ផ្ទុកបញ្ជី Tab ពី Google Sheet
              </button>

              {detectedTabs.length > 0 && (
                <button
                  type="button"
                  onClick={handleAutoMapTabs}
                  className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-medium text-[#142B63] bg-slate-50 border border-slate-300 rounded-xl hover:bg-slate-100 transition-colors cursor-pointer whitespace-nowrap"
                >
                  <Sparkles className="w-3.5 h-3.5 text-amber-600" />
                  ផ្គូផ្គងខែស្វ័យប្រវត្តិ
                </button>
              )}
            </div>
          </div>

          {/* Sync Mode Selector */}
          <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
            <label
              className={`flex items-start gap-3 p-3.5 rounded-xl border cursor-pointer transition-colors ${
                sheetSyncMode === 'month_tabs'
                  ? 'bg-emerald-50/70 border-emerald-400'
                  : 'bg-white border-slate-200 hover:bg-slate-50'
              }`}
            >
              <input
                type="radio"
                name="sheetSyncMode"
                checked={sheetSyncMode === 'month_tabs'}
                onChange={() => setSheetSyncMode('month_tabs')}
                className="mt-1 text-emerald-700 focus:ring-emerald-700"
              />
              <div className="space-y-0.5 text-xs">
                <div className="font-bold text-slate-900">
                  ប្រើ Sheet មានខែនីមួយៗស្រេច (Update តែក្រឡាពិន្ទុ)
                </div>
                <p className="text-slate-600 leading-relaxed">
                  រក្សាឈ្មោះសិស្ស លេខរៀង និងរូបមន្តដើមក្នុង Google Sheet ទាំងស្រុង ដោយគ្រាន់តែបំពេញពិន្ទុចូលក្រឡាមុខវិជ្ជាត្រូវគ្នា។
                </p>
              </div>
            </label>

            <label
              className={`flex items-start gap-3 p-3.5 rounded-xl border cursor-pointer transition-colors ${
                sheetSyncMode === 'grade_tabs'
                  ? 'bg-blue-50/70 border-[#142B63]'
                  : 'bg-white border-slate-200 hover:bg-slate-50'
              }`}
            >
              <input
                type="radio"
                name="sheetSyncMode"
                checked={sheetSyncMode === 'grade_tabs'}
                onChange={() => setSheetSyncMode('grade_tabs')}
                className="mt-1 text-[#142B63] focus:ring-[#142B63]"
              />
              <div className="space-y-0.5 text-xs">
                <div className="font-bold text-slate-900">
                  បង្កើតតារាងថ្មីតាមកម្រិតថ្នាក់ (7–12) ស្វ័យប្រវត្តិ
                </div>
                <p className="text-slate-600 leading-relaxed">
                  បង្កើតសន្លឹកថ្មីតាមកម្រិតថ្នាក់ និងរបាយការណ៍រដ្ឋបាលដោយស្វ័យប្រវត្តិ (សមរម្យសម្រាប់ Sheet ថ្មីទទេ)។
                </p>
              </div>
            </label>
          </div>

          {/* Direct Student Extraction from Google Sheet */}
          <div className="p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-2 text-sm font-bold text-[#102454]">
                <Users className="w-4 h-4 text-emerald-700" />
                <span>ទាញបញ្ជីឈ្មោះសិស្ស និងថ្នាក់ពី Google Sheet (C17:D · E17:E)</span>
              </div>
              <span className="text-[11px] text-slate-500">
                ចាប់យកឈ្មោះសិស្សពី C17:D និងថ្នាក់រៀនពីជួរ E17:E
              </span>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-4 gap-3 items-end">
              <div className="sm:col-span-2 space-y-1">
                <label className="block text-xs font-medium text-slate-700">
                  ជ្រើសរើស Tab មានឈ្មោះសិស្ស
                </label>
                {detectedTabs.length > 0 ? (
                  <select
                    value={extractSourceTab}
                    onChange={(e) => setExtractSourceTab(e.target.value)}
                    className="w-full h-9 px-3 text-xs font-medium bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-[#142B63]"
                  >
                    {detectedTabs.map((tab) => (
                      <option key={tab} value={tab}>
                        {tab}
                      </option>
                    ))}
                    <option value="__ALL_TABS__">
                      ស្វែងរកគ្រប់ Tab ទាំងអស់ ({detectedTabs.length} Tab)
                    </option>
                  </select>
                ) : (
                  <input
                    type="text"
                    value={extractSourceTab}
                    onChange={(e) => setExtractSourceTab(e.target.value)}
                    placeholder={`លំនាំដើម៖ ${PREFERRED_STUDENT_SOURCE_TAB}`}
                    className="w-full h-9 px-3 text-xs bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-[#142B63]"
                  />
                )}
              </div>

              <div className="space-y-1">
                <label className="block text-xs font-medium text-slate-700">
                  ថ្នាក់លំនាំដើម (បើ E17:E ទទេ)
                </label>
                <div className="flex items-center gap-1.5">
                  <select
                    aria-label="ថ្នាក់លំនាំដើម"
                    value={extractDefaultGrade}
                    onChange={(e) => {
                      const nextGrade = e.target.value as GradeLevel;
                      setExtractDefaultGrade(nextGrade);
                      setExtractDefaultSection((prev) => getDefaultSectionForGrade(nextGrade, prev));
                    }}
                    className="flex-1 h-9 px-2 text-xs bg-white border border-slate-300 rounded-lg"
                  >
                    {GRADES.map((g) => (
                      <option key={g} value={g}>
                        {formatGradeOptionLabel(g)}
                      </option>
                    ))}
                  </select>
                  <select
                    aria-label="ផ្នែកលំនាំដើម"
                    value={extractDefaultSection}
                    onChange={(e) => setExtractDefaultSection(e.target.value)}
                    className="w-16 h-9 px-2 text-xs bg-white border border-slate-300 rounded-lg"
                  >
                    {getSectionOptionsForGrade(extractDefaultGrade).map((sec) => (
                      <option key={sec} value={sec}>
                        {sec}
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  disabled={extractingStudents || signingIn}
                  onClick={() => void handleExtractStudentsFromSheet()}
                  className="flex-1 inline-flex items-center justify-center gap-1.5 h-9 px-3 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
                >
                  {extractingStudents ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <Users className="w-3.5 h-3.5" />
                  )}
                  ពិនិត្យ & អានឈ្មោះ
                </button>

                {isAdmin && totalStudents > 0 && (
                  <button
                    type="button"
                    disabled={extractingStudents || signingIn}
                    onClick={() => setReplaceConfirmOpen(true)}
                    className="inline-flex items-center justify-center gap-1.5 h-9 px-3 text-xs font-semibold text-amber-950 bg-amber-100 border border-amber-300 rounded-lg hover:bg-amber-200 disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
                  >
                    <RefreshCw className="w-3.5 h-3.5" />
                    សម្អាតទាំងអស់ & ទាញថ្មី
                  </button>
                )}
              </div>
            </div>
          </div>

          {/* Month -> Tab Mapping Grid */}
          {sheetSyncMode === 'month_tabs' && (
            <div className="space-y-3 pt-1 border-t border-slate-100">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="text-xs font-bold text-slate-800">
                  ផ្គូផ្គងខែនីមួយៗទៅ Tab ក្នុង Google Sheet ({detectedTabs.length} Tab បានរកឃើញ)
                </div>
                <button
                  type="button"
                  disabled={savingMapping}
                  onClick={() => void handleSaveTabMapping()}
                  className="inline-flex items-center gap-1.5 h-9 px-4 text-xs font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
                >
                  {savingMapping ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <Check className="w-3.5 h-3.5 text-[#FDE68A]" />
                  )}
                  រក្សាទុកការផ្គូផ្គងខែ
                </button>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2.5">
                {TERMS.map((term) => {
                  const mappedVal = termTabMap[term.id] ?? '';
                  return (
                    <div
                      key={term.id}
                      className="p-2.5 rounded-xl bg-white border border-slate-200 space-y-1"
                    >
                      <div className="text-xs font-semibold text-slate-800">{term.label}</div>
                      {detectedTabs.length > 0 ? (
                        <select
                          aria-label={`Tab សម្រាប់ ${term.label}`}
                          value={mappedVal}
                          onChange={(e) =>
                            setTermTabMap((prev) => ({
                              ...prev,
                              [term.id]: e.target.value,
                            }))
                          }
                          className="w-full h-8 px-2.5 text-xs bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:border-[#142B63]"
                        >
                          <option value="">-- មិនទាន់ផ្គូផ្គង --</option>
                          {detectedTabs.map((tab) => (
                            <option key={tab} value={tab}>
                              {tab}
                            </option>
                          ))}
                        </select>
                      ) : (
                        <input
                          type="text"
                          value={mappedVal}
                          onChange={(e) =>
                            setTermTabMap((prev) => ({
                              ...prev,
                              [term.id]: e.target.value,
                            }))
                          }
                          placeholder="ឈ្មោះ Tab សម្រាប់ខែនេះ..."
                          className="w-full h-8 px-2.5 text-xs bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:border-[#142B63]"
                        />
                      )}
                    </div>
                  );
                })}
              </div>
            </div>
          )}

          {sheetSyncMode === 'grade_tabs' && (
            <div className="flex justify-end pt-1 border-t border-slate-100">
              <button
                type="button"
                disabled={savingMapping}
                onClick={() => void handleSaveTabMapping()}
                className="inline-flex items-center gap-1.5 h-9 px-4 text-xs font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
              >
                {savingMapping ? (
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <Check className="w-3.5 h-3.5 text-[#FDE68A]" />
                )}
                រក្សាទុកទម្រង់បង្កើតតាមថ្នាក់
              </button>
            </div>
          )}
        </section>
      )}

      {/* Live Auto-Sync Section */}
      <section className="surface-card rounded-2xl p-6 space-y-5">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div className="space-y-1.5 max-w-2xl">
            <div className="flex flex-wrap items-center gap-2.5">
              <Radio
                className={`w-5 h-5 shrink-0 ${
                  liveSyncState.status === 'error' ||
                  (liveSyncState.mode === 'webhook' && webhookCheckState.status === 'error')
                    ? 'text-rose-600'
                    : liveSyncState.mode !== 'none' && isLiveEnabled
                    ? 'text-emerald-600'
                    : 'text-slate-400'
                }`}
              />
              <h2 className="font-khmer-heading text-base sm:text-lg font-bold text-[#102454]">
                តភ្ជាប់ Live ស្វ័យប្រវត្តិជាមួយ Google Sheet
              </h2>
              {liveSyncState.status === 'syncing' && (
                <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-amber-700">
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  កំពុងបញ្ជូន Live...
                </span>
              )}
              {liveSyncState.status !== 'syncing' && liveSyncState.mode !== 'none' && isLiveEnabled && (
                liveSyncState.status === 'error' ||
                (liveSyncState.mode === 'webhook' && webhookCheckState.status === 'error') ? (
                  <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-rose-700">
                    <AlertCircle className="w-3.5 h-3.5" />
                    Live មានបញ្ហា — ត្រូវកែ Apps Script ឬភ្ជាប់ Google
                  </span>
                ) : liveSyncState.mode === 'webhook' && webhookCheckState.status === 'checking' ? (
                  <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-amber-700">
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                    កំពុងផ្ទៀងផ្ទាត់តំណលីង Apps Script...
                  </span>
                ) : liveSyncState.mode === 'oauth' ||
                  liveSyncState.status === 'synced' ||
                  webhookCheckState.status === 'ok' ? (
                  <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-emerald-700">
                    <CheckCircle2 className="w-3.5 h-3.5" />
                    {liveSyncState.mode === 'webhook'
                      ? 'កំពុងដំណើរការ Live (Apps Script · ២៤/៧)'
                      : 'កំពុងដំណើរការ Live (គណនី Google)'}
                  </span>
                ) : (
                  <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-amber-700">
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                    កំពុងពិនិត្យការតភ្ជាប់ Live...
                  </span>
                )
              )}
            </div>
            <p className="text-sm text-slate-600 leading-relaxed">
              ពេលបើក Live ស្វ័យប្រវត្តិ រាល់ការបន្ថែម កែ ឬលុបពិន្ទុ និងឈ្មោះសិស្ស នឹងលោតចូលទៅក្នុង Google Sheet ដោយស្វ័យប្រវត្តិក្នុងរយៈពេល ~១–២ វិនាទី ដោយមិនចាំបាច់ចុចបញ្ជូនម្តងហើយម្តងទៀតទេ។
            </p>
            <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-xs text-slate-500">
              <span>
                ធ្វើបច្ចុប្បន្នភាព Live ចុងក្រោយ៖{' '}
                <strong className="font-medium text-slate-800">
                  {formatSyncTimestamp(liveSyncState.lastSyncedAt || schoolConfig?.lastSyncedAt)}
                </strong>
              </span>
              {liveSyncState.error && (
                <>
                  <span aria-hidden="true" className="text-slate-300">
                    ·
                  </span>
                  <span className="text-rose-700 font-medium">{liveSyncState.error}</span>
                </>
              )}
            </div>
          </div>

          {canConfigureSheet && (
            <div className="flex flex-wrap items-center gap-2.5">
              <button
                type="button"
                disabled={savingWebhook || executing}
                onClick={() => void handleToggleLiveSync()}
                className={`inline-flex items-center gap-2 h-10 px-4 text-xs sm:text-sm font-semibold rounded-lg border transition-colors cursor-pointer whitespace-nowrap ${
                  isLiveEnabled
                    ? 'bg-emerald-50 text-emerald-800 border-emerald-300 hover:bg-emerald-100'
                    : 'bg-slate-100 text-slate-700 border-slate-300 hover:bg-slate-200'
                }`}
              >
                {isLiveEnabled ? 'កំពុងបើក Live ស្វ័យប្រវត្តិ (ចុចដើម្បីផ្អាក)' : 'បើក Live ស្វ័យប្រវត្តិ'}
              </button>
            </div>
          )}
        </div>

        {/* Apps Script Webhook Bridge for 24/7 Popup-Free Live Sync */}
        {canConfigureSheet && (
          <div className="p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <label
                htmlFor="live-webhook-url"
                className="text-sm font-semibold text-slate-900"
              >
                លីង Live Apps Script Web App (បញ្ជូនស្វ័យប្រវត្តិគ្រប់គ្រូ មិនបាច់ Login Google)
              </label>
              <button
                type="button"
                onClick={() => setShowScriptGuide((v) => !v)}
                className="inline-flex items-center gap-1 text-xs font-semibold text-[#1E3A8A] hover:underline cursor-pointer"
              >
                {showScriptGuide ? (
                  <>
                    <ChevronUp className="w-3.5 h-3.5" />
                    លាក់របៀបដំឡើង (ធ្វើតែម្តង)
                  </>
                ) : (
                  <>
                    <ChevronDown className="w-3.5 h-3.5" />
                    មើលរបៀបបង្កើតលីង Live (ធ្វើតែម្តង)
                  </>
                )}
              </button>
            </div>

            <div className="flex flex-col sm:flex-row gap-2.5">
              <input
                id="live-webhook-url"
                type="text"
                value={webhookInput}
                disabled={savingWebhook}
                onChange={(e) => handleWebhookInputChange(e.target.value)}
                onPaste={(e) => {
                  const pasted = e.clipboardData.getData('text');
                  if (pasted && isValidAppsScriptWebhookUrl(pasted)) {
                    e.preventDefault();
                    setWebhookInput(pasted);
                    void saveWebhookFromInput(pasted);
                  }
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' && webhookInput.trim()) {
                    e.preventDefault();
                    void saveWebhookFromInput(webhookInput);
                  }
                }}
                placeholder="បិទភ្ជាប់លីង https://script.google.com/macros/s/.../exec"
                className="flex-1 h-10 px-3 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#1E3A8A]/20 focus:border-[#1E3A8A]"
              />
              <button
                type="button"
                disabled={savingWebhook || !webhookInput.trim()}
                onClick={() => void saveWebhookFromInput(webhookInput)}
                className="inline-flex items-center justify-center gap-1.5 h-10 px-4 text-sm font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
              >
                {savingWebhook ? (
                  <Loader2 className="w-4 h-4 animate-spin" />
                ) : (
                  <Link2 className="w-4 h-4 text-[#FDE68A]" />
                )}
                ភ្ជាប់ Live ភ្លាមៗ
              </button>
              {hasValidWebhook && (
                <>
                  <button
                    type="button"
                    disabled={savingWebhook || webhookCheckState.status === 'checking'}
                    onClick={() => void runWebhookAccessCheck(webhookInput || schoolConfig?.liveWebhookUrl || '', true)}
                    className="inline-flex items-center justify-center gap-1.5 h-10 px-3 text-xs font-semibold text-[#1E3A8A] bg-white border border-blue-200 rounded-lg hover:bg-blue-50 disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
                  >
                    {webhookCheckState.status === 'checking' ? (
                      <Loader2 className="w-3.5 h-3.5 animate-spin" />
                    ) : (
                      <RefreshCw className="w-3.5 h-3.5" />
                    )}
                    តេស្តការតភ្ជាប់
                  </button>
                  <button
                    type="button"
                    disabled={savingWebhook}
                    onClick={() => void handleRemoveWebhook()}
                    title="ដកតំណលីង Apps Script ចេញ"
                    className="inline-flex items-center justify-center gap-1.5 h-10 px-3 text-xs font-medium text-rose-700 bg-white border border-rose-200 rounded-lg hover:bg-rose-50 disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                    ដកចេញ
                  </button>
                </>
              )}
            </div>

            {webhookCheckState.status === 'error' && webhookCheckState.message && (
              <div className="p-3.5 rounded-xl bg-rose-50 border border-rose-200 text-xs sm:text-sm text-rose-900 space-y-2.5">
                <div className="flex items-start gap-2 font-semibold text-rose-800">
                  <AlertCircle className="w-4 h-4 shrink-0 mt-0.5 text-rose-600" />
                  <span>{webhookCheckState.message}</span>
                </div>
                <div className="text-xs text-rose-800 pl-6 space-y-1.5 leading-relaxed">
                  <p>
                    <strong>មូលហេតុញឹកញាប់បំផុត ២ យ៉ាង៖</strong>
                  </p>
                  <ul className="list-disc list-inside space-y-1">
                    <li>
                      ជ្រើសខុសត្រង់ <strong>Who has access</strong> ទៅយក{' '}
                      <span className="underline">Anyone with Google account</span> ឬ{' '}
                      <span className="underline">Only myself</span> — ត្រូវរំកិលចុះក្រោមបំផុត ហើយជ្រើសយក{' '}
                      <strong className="text-rose-950">Anyone (អ្នកណាក៏បាន)</strong> ដាច់ខាត!
                    </li>
                    <li>
                      <strong>ប្រសិនបើ Sheet មកពីគណនីសាលា/MoEYS ឬជាប់សិទ្ធិអង្គភាព (រកមិនឃើញ Anyone ឬ Deploy ហើយនៅតែ 401)៖</strong>{' '}
                      សូមចែករំលែក (Share) Sheet នេះជា <strong>Editor</strong> ទៅអ៊ីមែល <strong>@gmail.com</strong> ផ្ទាល់ខ្លួនរបស់លោកអ្នក រួចបើក{' '}
                      <a
                        href="https://script.google.com/home/start"
                        target="_blank"
                        rel="noopener noreferrer"
                        className="underline font-semibold text-rose-950"
                      >
                        script.google.com
                      </a>{' '}
                      ដោយគណនី <strong>@gmail.com</strong> → ចុច <strong>New project</strong> → Paste កូដខាងក្រោម (មានលេខសម្គាល់ Sheet រួចជាស្រេច) →{' '}
                      <strong>Deploy → New deployment → Web app → Execute as: Me · Who has access: Anyone</strong>!
                    </li>
                    <li>
                      <strong>ចំណាំពេលតេស្តលើទូរសព្ទ/Browser ផ្ទាល់ខ្លួន៖</strong>{' '}
                      តំណ <span className="font-mono">/exec</span> ជាលីងបញ្ជូនទិន្នន័យខាងក្រោយ (មិនមែនលីងបើកកម្មវិធីសម្រាប់គ្រូទេ) — ទោះបើកលើទូរសព្ទឃើញ{' '}
                      <span className="font-mono">{'{"ok":true...}'}</span> ក៏ដោយ នោះដោយសារ Browser របស់អ្នកបាន Login Google រួច (ហើយបើគ្មានពាក្យ <span className="font-mono">&quot;bridgeVersion&quot;:3</span> ទេ គឺនៅជាកំណែចាស់ v1 ដែលមិនទាន់បើក <strong>Anyone</strong> ទេ)។
                    </li>
                  </ul>
                  <p>
                    ឬប្រសិនបើប្រើ @gmail.com ក្នុង Sheet ផ្ទាល់៖ បើក Google Sheet → <strong>Extensions → Apps Script</strong> →{' '}
                    <strong>Deploy → Manage deployments</strong> → ចុចរូបខ្មៅដៃ <strong>Edit</strong> →{' '}
                    <strong>Version: New version</strong> → <strong>Who has access: Anyone</strong> →{' '}
                    <strong>Deploy</strong> (បើ Google សួរ <em>Review permissions</em> សូមចុច{' '}
                    <strong>Advanced → Go to ... (unsafe) → Allow</strong>) → រួចចុច{' '}
                    <strong>«តេស្តការតភ្ជាប់»</strong> ខាងលើ។
                  </p>
                </div>
                {!googleAccessToken && hasLinkedSheet && (
                  <div className="pl-6 pt-1">
                    <button
                      type="button"
                      disabled={signingIn || executing}
                      onClick={() => void handleConnect()}
                      className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 disabled:opacity-50 transition-colors cursor-pointer"
                    >
                      {signingIn ? (
                        <Loader2 className="w-3.5 h-3.5 animate-spin" />
                      ) : (
                        <UploadCloud className="w-3.5 h-3.5" />
                      )}
                      ឬភ្ជាប់គណនី Google Sheets ផ្ទាល់ & បញ្ជូនពិន្ទុឥឡូវ
                    </button>
                  </div>
                )}
              </div>
            )}

            {webhookCheckState.status === 'ok' && (
              <div className="p-3 rounded-xl bg-emerald-50 border border-emerald-200 text-xs text-emerald-900 flex items-center gap-2">
                <CheckCircle2 className="w-4 h-4 shrink-0 text-emerald-600" />
                <span>
                  តំណលីង Apps Script ដំណើរការល្អ (បើកសិទ្ធិ Anyone រួចរាល់
                  {webhookCheckState.bridgeVersion ? ` · កំណែ v${webhookCheckState.bridgeVersion}` : ' · កំណែចាស់'}
                  )។
                </span>
              </div>
            )}

            {showScriptGuide && (
              <div className="pt-3 border-t border-slate-200 space-y-3 text-xs sm:text-sm text-slate-700">
                <div className="p-3 rounded-lg bg-blue-50/80 border border-blue-200 text-xs text-blue-950 leading-relaxed">
                  <strong>វិធីលឿនបំផុត (សម្រាប់គណនី @gmail.com · មិនជាប់កម្រិតអង្គភាព)៖</strong>{' '}
                  បើ Google Sheet ជាឯកសារគំរូសាលា/ក្រសួង សូម Share ឯកសារជា <strong>Editor</strong> ទៅអ៊ីមែល <strong>@gmail.com</strong> របស់អ្នក រួចបើក{' '}
                  <a
                    href="https://script.google.com/home/start"
                    target="_blank"
                    rel="noopener noreferrer"
                    className="underline font-semibold"
                  >
                    https://script.google.com
                  </a>{' '}
                  → ចុច <strong>New project</strong> ហើយធ្វើតាមជំហានទី ២–៥ ខាងក្រោម (កូដដែលចម្លងខាងក្រោមមានលេខសម្គាល់ Sheet របស់អ្នករួចជាស្រេច)។
                </div>
                <ol className="list-decimal list-inside space-y-1.5 leading-relaxed">
                  <li>
                    បើក{' '}
                    <a
                      href="https://script.google.com/home/start"
                      target="_blank"
                      rel="noopener noreferrer"
                      className="underline font-semibold text-[#1E3A8A]"
                    >
                      script.google.com
                    </a>{' '}
                    (ឬបើកក្នុង Sheet ផ្ទាល់តាម <strong className="text-slate-900">Extensions → Apps Script</strong> ដោយប្រើគណនី <strong>@gmail.com</strong> ធម្មតា)
                  </li>
                  <li>
                    លុបកូដចាស់ចោល រួចចុចប៊ូតុង <strong className="text-slate-900">"ចម្លងកូដ Apps Script"</strong> ខាងក្រោម ហើយ Paste ចូល និងចុច Save (Ctrl+S)
                  </li>
                  <li>
                    ចុច <strong className="text-slate-900">Deploy → New deployment → Web app</strong> · ត្រង់{' '}
                    <strong className="text-slate-900">Execute as</strong> យក{' '}
                    <strong className="text-slate-900">Me</strong> និងត្រង់{' '}
                    <strong className="text-slate-900">Who has access</strong> ត្រូវជ្រើសយកជម្រើសក្រោមបំផុត{' '}
                    <strong className="text-rose-700">Anyone (អ្នកណាក៏បាន)</strong> (ហាមយក Anyone with Google account) រួចចុច Deploy
                  </li>
                  <li>
                    បើ Google សួរ <em>Authorization required / Google hasn&apos;t verified this app</em> សូមចុច{' '}
                    <strong className="text-slate-900">Review permissions → Advanced → Go to ... (unsafe) → Allow</strong> ដើម្បីទទួលបាន Web app URL
                  </li>
                  <li>
                    ចម្លង <strong className="text-slate-900">Web app URL</strong> (ផ្តើមដោយ{' '}
                    <span className="font-numeric">https://script.google.com/macros/s/.../exec</span>) មក Paste ក្នុងប្រអប់ខាងលើ ហើយចុច{' '}
                    <strong className="text-slate-900">«តេស្តការតភ្ជាប់»</strong> ឱ្យចេញពណ៌បៃតង!
                  </li>
                </ol>

                <div className="flex flex-wrap items-center gap-3">
                  <button
                    type="button"
                    onClick={async () => {
                      const code = buildAppsScriptBridgeCode(schoolConfig?.spreadsheetId);
                      const ok = await copyTextToClipboard(code);
                      if (ok) {
                        setCopiedScriptCode(true);
                        setTimeout(() => setCopiedScriptCode(false), 3000);
                      }
                    }}
                    className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 transition-colors cursor-pointer whitespace-nowrap"
                  >
                    {copiedScriptCode ? (
                      <>
                        <Check className="w-3.5 h-3.5" />
                        បានចម្លងកូដ Apps Script រួចរាល់!
                      </>
                    ) : (
                      <>
                        <Copy className="w-3.5 h-3.5" />
                        ចម្លងកូដ Apps Script
                      </>
                    )}
                  </button>
                  <span className="text-xs text-slate-500">
                    {schoolConfig?.spreadsheetId
                      ? 'កូដនេះភ្ជាប់លេខសម្គាល់ Google Sheet របស់សាលារួចជាស្រេច — ដំណើរការទាំងក្នុង script.google.com និង Extensions → Apps Script។'
                      : 'គាំទ្រទាំង Sheet តាមខែ និងលីងគ្រូមុខវិជ្ជា (បើធ្លាប់ដំឡើងកូដចាស់ សូមចម្លងកូដថ្មីនេះទៅ Paste & New deployment ម្តងទៀត)'}
                  </span>
                </div>
              </div>
            )}
          </div>
        )}
      </section>

      {/* Sync Controls Section */}
      <section className="surface-card rounded-2xl overflow-hidden">
        <div className="p-5 border-b border-slate-200/80 bg-slate-50/50 flex flex-wrap items-center justify-between gap-4">
          <div className="space-y-1">
            <h2 className="font-khmer-heading text-base font-bold text-[#102454]">
              បញ្ជូនទិន្នន័យពិន្ទុទៅ Google Sheets
            </h2>
            <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-xs text-slate-600">
              <span className="font-numeric">{classGroups.length} ថ្នាក់</span>
              <span aria-hidden="true" className="text-slate-300">
                ·
              </span>
              <span className="font-numeric">{uniqueGradeCount} សន្លឹកកម្រិតថ្នាក់</span>
              <span aria-hidden="true" className="text-slate-300">
                ·
              </span>
              <span className="font-numeric">{totalStudents} សិស្ស</span>
              <span aria-hidden="true" className="text-slate-300">
                ·
              </span>
              <span>រួមបញ្ចូលគ្រប់ផ្នែក (A–F) ក្នុងសន្លឹកកម្រិតថ្នាក់តែមួយ និងលោតខែចុះក្រោមបន្តបន្ទាប់</span>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-3">
            <select
              aria-label="ជ្រើសរើសសម័យកាល"
              value={selectedTerm}
              onChange={(e) => onChangeTerm(e.target.value)}
              className="h-9 px-3 text-xs font-medium bg-white border border-slate-300 rounded-xl focus:outline-none focus:border-[#142B63]"
            >
              {TERMS.map((t) => (
                <option key={t.id} value={t.id}>
                  {t.label}
                </option>
              ))}
            </select>

            <button
              type="button"
              disabled={(!hasLinkedSheet && !hasValidWebhook) || classGroups.length === 0 || executing || signingIn}
              onClick={() => void handleRequestSyncAll()}
              className="inline-flex items-center gap-2 h-9 px-4 text-xs font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] shadow-xs disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
            >
              <UploadCloud className="w-4 h-4 text-[#FDE68A]" />
              បញ្ជូនពិន្ទុគ្រប់ថ្នាក់ទាំងអស់
            </button>
          </div>
        </div>

        {classGroups.length === 0 ? (
          <div className="p-10 text-center text-sm text-slate-500">
            មិនទាន់មានបញ្ជីឈ្មោះសិស្ស និងថ្នាក់រៀនដើម្បីបញ្ជូនទៅ Google Sheets នៅឡើយទេ។
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="bg-slate-50 border-b border-slate-200 text-xs font-bold text-[#102454]">
                  <th className="py-2.5 pl-5 pr-3 w-12 text-center">ល.រ</th>
                  <th className="py-2.5 px-3">ថ្នាក់រៀន</th>
                  <th className="py-2.5 px-3">
                    {sheetSyncMode === 'month_tabs'
                      ? 'Tab ខែគោលដៅ (Update តែពិន្ទុ)'
                      : 'សន្លឹករួមក្នុង Google Sheet (A–F · ខែចុះក្រោម)'}
                  </th>
                  <th className="py-2.5 px-3 text-right">ចំនួនសិស្ស</th>
                  <th className="py-2.5 px-3 text-right">មុខវិជ្ជាមានពិន្ទុ</th>
                  <th className="py-2.5 pl-3 pr-5 text-right">សកម្មភាព</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-sm">
                {classStats.map(({ cls, scoredSubjects, activeSubjectCount }, idx) => {
                  const tabTitle =
                    sheetSyncMode === 'month_tabs'
                      ? termTabMap[selectedTerm] || 'មិនទាន់កំណត់ Tab ខែ'
                      : getGradeTabTitle(cls.grade);
                  return (
                    <tr key={cls.key} className="hover:bg-slate-50/70 transition-colors">
                      <td className="py-2.5 pl-5 pr-3 text-center text-xs font-numeric text-slate-500">
                        {idx + 1}
                      </td>
                      <td className="py-2.5 px-3 font-medium text-slate-900 whitespace-nowrap">
                        ថ្នាក់ {cls.label}
                      </td>
                      <td className="py-2.5 px-3 text-xs font-numeric text-slate-600 whitespace-nowrap">
                        {tabTitle}
                      </td>
                      <td className="py-2.5 px-3 text-right text-xs font-numeric text-slate-700">
                        {cls.students.length} នាក់
                      </td>
                      <td className="py-2.5 px-3 text-right text-xs font-numeric text-slate-700">
                        {scoredSubjects}/{activeSubjectCount} មុខវិជ្ជា
                      </td>
                      <td className="py-2.5 pl-3 pr-5 text-right whitespace-nowrap">
                        <div className="inline-flex items-center justify-end gap-2">
                          <button
                            type="button"
                            onClick={async () => {
                              const tsv = buildClassScoreTsv({
                                grade: cls.grade,
                                section: cls.section,
                                students: cls.students,
                                scoresByDocId,
                                teacherAssignmentsByDocId,
                                termId: selectedTerm,
                                schoolName: activeSchoolName,
                              });
                              const ok = await copyTextToClipboard(tsv);
                              if (ok) {
                                setCopiedClassKey(cls.key);
                                setSuccessInfo({
                                  message: `បានចម្លងតារាងពិន្ទុថ្នាក់ ${cls.label} រួចរាល់ — សូមបើក Google Sheet រួចចុច Ctrl+V ក្នុងក្រឡា A1។`,
                                  url: schoolConfig?.spreadsheetUrl,
                                });
                                setTimeout(() => setCopiedClassKey(null), 2500);
                              }
                            }}
                            className="inline-flex items-center gap-1.5 h-8 px-3 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors cursor-pointer whitespace-nowrap"
                          >
                            {copiedClassKey === cls.key ? (
                              <>
                                <Check className="w-3.5 h-3.5 text-emerald-600" />
                                បានចម្លង
                              </>
                            ) : (
                              <>
                                <Copy className="w-3.5 h-3.5" />
                                ចម្លង Paste
                              </>
                            )}
                          </button>

                          <button
                            type="button"
                            disabled={(!hasLinkedSheet && !hasValidWebhook) || executing || signingIn}
                            onClick={() => void handleRequestSyncClass(cls, tabTitle, scoredSubjects)}
                            className="inline-flex items-center gap-1.5 h-8 px-3 text-xs font-medium text-[#1E3A8A] bg-white border border-slate-300 rounded-lg hover:bg-slate-50 disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
                          >
                            <UploadCloud className="w-3.5 h-3.5" />
                            បញ្ជូនថ្នាក់នេះ
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </section>

      {/* Mandatory Confirmation Modal before writing to Google Sheets */}
      {pendingConfirm && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-[2px] p-4"
          role="dialog"
          aria-modal="true"
          aria-labelledby="sheets-confirm-title"
        >
          <div className="bg-white border border-slate-200 rounded-2xl max-w-md w-full p-6 space-y-5 shadow-2xl">
            <div className="flex items-start justify-between gap-3">
              <div className="space-y-1">
                <h3 id="sheets-confirm-title" className="text-base font-semibold text-slate-900">
                  {pendingConfirm.type === 'create'
                    ? 'បញ្ជាក់ការបង្កើត Google Sheet ថ្មី'
                    : 'បញ្ជាក់ការបញ្ជូនពិន្ទុទៅ Google Sheets'}
                </h3>
                <p className="text-xs text-slate-500">
                  សូមពិនិត្យព័ត៌មានខាងក្រោមមុនពេលកែប្រែឯកសារក្នុង Google Drive របស់អ្នក
                </p>
              </div>
              <button
                type="button"
                disabled={executing}
                onClick={() => setPendingConfirm(null)}
                className="text-slate-400 hover:text-slate-700 cursor-pointer"
                aria-label="បិទ"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {pendingConfirm.type === 'create' && (
              <div className="p-4 rounded-lg bg-slate-50 border border-slate-200 space-y-1.5 text-xs text-slate-700">
                <div>
                  ឈ្មោះឯកសារថ្មី៖{' '}
                  <strong className="text-slate-900">{pendingConfirm.title}</strong>
                </div>
                <div>សន្លឹកដំបូង៖ របាយការណ៍រដ្ឋបាល, ទិន្នន័យពិន្ទុទាំងអស់</div>
                <div className="text-slate-500 pt-1">
                  ឯកសារនេះនឹងត្រូវបានបង្កើតក្នុង Google Drive របស់អ្នក ហើយភ្ជាប់ជាកន្លែងផ្ទុកពិន្ទុគោលសម្រាប់សាលា។
                </div>
              </div>
            )}

            {pendingConfirm.type === 'sync_all' && (
              <div className="p-4 rounded-lg bg-slate-50 border border-slate-200 space-y-1.5 text-xs text-slate-700">
                <div>
                  ឯកសារគោល៖{' '}
                  <strong className="text-slate-900">
                    {schoolConfig?.spreadsheetTitle || schoolConfig?.spreadsheetId}
                  </strong>
                </div>
                <div>
                  សម័យកាល៖ <strong className="text-slate-900">{pendingConfirm.termLabel}</strong>
                </div>
                <div className="font-numeric">
                  សន្លឹកដែលនឹងធ្វើបច្ចុប្បន្នភាព៖ {pendingConfirm.tabCount} សន្លឹក (របាយការណ៍រដ្ឋបាល + ទិន្នន័យពិន្ទុទាំងអស់ + {uniqueGradeCount} សន្លឹកកម្រិតថ្នាក់ · {totalStudents} សិស្ស)
                </div>
                <div className="text-amber-800 pt-1">
                  គ្រប់ផ្នែក (A–F) ក្នុងកម្រិតថ្នាក់នីមួយៗ នឹងនៅក្នុងសន្លឹកតែមួយ ហើយខែនីមួយៗនឹងលោតបន្តគ្នាមកខាងក្រោម។
                </div>
              </div>
            )}

            {pendingConfirm.type === 'sync_class' && (
              <div className="p-4 rounded-lg bg-slate-50 border border-slate-200 space-y-1.5 text-xs text-slate-700">
                <div>
                  ឯកសារគោល៖{' '}
                  <strong className="text-slate-900">
                    {schoolConfig?.spreadsheetTitle || schoolConfig?.spreadsheetId}
                  </strong>
                </div>
                <div>
                  ថ្នាក់រៀន៖ <strong className="text-slate-900">ថ្នាក់ {pendingConfirm.cls.label}</strong> ({activeTermLabel})
                </div>
                <div>
                  ឈ្មោះសន្លឹក៖ <strong className="font-numeric text-slate-900">{pendingConfirm.tabTitle}</strong>
                </div>
                <div className="font-numeric">
                  ទិន្នន័យ៖ {pendingConfirm.cls.students.length} សិស្ស · {pendingConfirm.scoredSubjects}/{getActiveSubjectsForGrade(pendingConfirm.cls.grade, schoolConfig?.disabledSubjectsByGrade).length} មុខវិជ្ជាមានពិន្ទុ
                </div>
                <div className="text-amber-800 pt-1">
                  ទិន្នន័យចាស់ក្នុងសន្លឹក "{pendingConfirm.tabTitle}" នឹងត្រូវបានធ្វើបច្ចុប្បន្នភាពដោយតារាងពិន្ទុចុងក្រោយ។
                </div>
              </div>
            )}

            {pendingConfirm.type === 'month_patch' && (
              <div className="p-4 rounded-lg bg-emerald-50/70 border border-emerald-200 space-y-1.5 text-xs text-slate-700">
                <div>
                  Tab គោលដៅ៖{' '}
                  <strong className="text-[#102454]">{pendingConfirm.plan.tabTitle}</strong>
                  {pendingConfirm.classLabel ? ` (ថ្នាក់ ${pendingConfirm.classLabel})` : ''}
                </div>
                <div className="font-numeric">
                  សិស្សផ្គូផ្គងបាន៖ <strong>{pendingConfirm.plan.matchedStudentsCount}</strong> នាក់ ·{' '}
                  មុខវិជ្ជា៖ <strong>{pendingConfirm.plan.matchedSubjects.length}</strong> ·{' '}
                  ក្រឡាពិន្ទុត្រូវបំពេញ៖ <strong>{pendingConfirm.plan.patches.length}</strong> ក្រឡា
                </div>
                {pendingConfirm.plan.unmatchedStudentsCount > 0 && (
                  <div className="text-amber-800 font-numeric">
                    សម្គាល់៖ មានសិស្ស {pendingConfirm.plan.unmatchedStudentsCount} នាក់ក្នុងប្រព័ន្ធមិនទាន់រកឃើញឈ្មោះក្នុង Tab នេះទេ។
                  </div>
                )}
                <div className="text-emerald-800 pt-1">
                  ប្រព័ន្ធនឹង Update តែក្រឡាពិន្ទុមុខវិជ្ជាប៉ុណ្ណោះ — ឈ្មោះសិស្ស លេខរៀង និងរូបមន្តដើមក្នុង Google Sheet នឹងរក្សាទុកដដែល។
                </div>
              </div>
            )}

            <div className="flex items-center justify-end gap-2.5 pt-2">
              <button
                type="button"
                disabled={executing}
                onClick={() => setPendingConfirm(null)}
                className="h-9 px-4 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
              >
                បោះបង់
              </button>
              <button
                type="button"
                disabled={executing}
                onClick={handleExecuteConfirmedAction}
                className="inline-flex items-center gap-2 h-9 px-4 text-xs font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] disabled:opacity-60 cursor-pointer"
              >
                {executing && <Loader2 className="w-3.5 h-3.5 animate-spin" />}
                {pendingConfirm.type === 'create' ? 'បញ្ជាក់បង្កើត' : 'បញ្ជាក់បញ្ជូន'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Sheet Student Extraction Preview Modal */}
      {sheetImportRows && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/55 backdrop-blur-[2px] flex items-center justify-center p-4"
          role="dialog"
          aria-modal="true"
        >
          <div className="bg-white border border-slate-200 rounded-2xl shadow-2xl w-full max-w-4xl max-h-[86vh] flex flex-col overflow-hidden">
            <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between">
              <div className="space-y-0.5">
                <h3 className="font-khmer-heading text-base font-bold text-[#102454]">
                  ពិនិត្យបញ្ជីឈ្មោះសិស្ស (C17:D) និងថ្នាក់ (E17:E) ពី Google Sheet{' '}
                  {(() => {
                    const actualTabs = Array.from(
                      new Set(sheetImportRows.map((r) => r.sourceTab).filter(Boolean))
                    );
                    if (actualTabs.length > 0) return `«${actualTabs.join(', ')}»`;
                    return extractSourceTab === '__ALL_TABS__' || !extractSourceTab
                      ? '(គ្រប់ Tab)'
                      : `«${extractSourceTab}»`;
                  })()}
                </h3>
                <p className="text-xs text-slate-600 font-numeric">
                  ក្នុង Sheet៖ <strong className="text-[#142B63]">{sheetImportRows.length}</strong> នាក់
                  {totalStudents > 0 && (
                    <>
                      {' · '}ក្នុង App បច្ចុប្បន្ន៖{' '}
                      <strong className={totalStudents !== sheetImportRows.length ? 'text-rose-700' : 'text-slate-800'}>
                        {totalStudents}
                      </strong>{' '}
                      នាក់
                    </>
                  )}
                  {' · '}ចំនួនថ្នាក់{' '}
                  <strong className="text-[#142B63]">
                    {
                      new Set(
                        sheetImportRows.map((r) => formatClassLabel(r.grade, r.section))
                      ).size
                    }
                  </strong>{' '}
                  ថ្នាក់ · ថ្មី{' '}
                  <strong className="text-emerald-700">
                    {sheetImportRows.filter((r) => !r.isDuplicate).length}
                  </strong>{' '}
                  នាក់ · មានរួចហើយ{' '}
                  <strong className="text-amber-700">
                    {sheetImportRows.filter((r) => r.isDuplicate).length}
                  </strong>{' '}
                  នាក់
                </p>
              </div>
              <button
                type="button"
                disabled={importingFromSheet}
                onClick={() => setSheetImportRows(null)}
                className="p-1.5 text-slate-500 hover:text-slate-900 rounded-lg hover:bg-slate-100 cursor-pointer"
                aria-label="បិទ"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {totalStudents > 0 &&
              (totalStudents !== sheetImportRows.length || sheetPreviewMismatches.length > 0) && (
                <div className="px-6 py-2.5 bg-amber-50 border-b border-amber-200 text-xs text-amber-950 flex flex-wrap items-center justify-between gap-2">
                  <div className="leading-relaxed">
                    <strong>ចំនួនមិនត្រូវគ្នា៖</strong> ក្នុង Sheet មាន{' '}
                    <strong className="font-numeric">{sheetImportRows.length}</strong> នាក់ vs ក្នុង App បច្ចុប្បន្ន{' '}
                    <strong className="font-numeric text-rose-700">{totalStudents}</strong> នាក់
                    {sheetPreviewMismatches.length > 0 && (
                      <>
                        {' · ថ្នាក់ខុសគ្នា៖ '}
                        <span className="font-numeric">
                          {sheetPreviewMismatches
                            .slice(0, 6)
                            .map((m) => `${m.label} (Sheet ${m.sheetCount} / App ${m.appCount})`)
                            .join(', ')}
                          {sheetPreviewMismatches.length > 6
                            ? ` (+${sheetPreviewMismatches.length - 6})`
                            : ''}
                        </span>
                      </>
                    )}
                  </div>
                  {isAdmin && onDeleteAllStudents && !replaceAllBeforeImport && (
                    <button
                      type="button"
                      disabled={importingFromSheet}
                      onClick={() => setReplaceAllBeforeImport(true)}
                      className="px-2.5 py-1 rounded-lg bg-rose-600 text-white font-semibold hover:bg-rose-700 transition-colors cursor-pointer shrink-0"
                    >
                      ជ្រើសរើស «សម្អាតឈ្មោះចាស់ & ទាញថ្មី»
                    </button>
                  )}
                </div>
              )}

            <div className="px-6 py-2.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3 text-xs">
              <div className="flex flex-wrap items-center gap-4">
                {isAdmin && onDeleteAllStudents && totalStudents > 0 && (
                  <label className="inline-flex items-center gap-2 text-rose-800 font-semibold cursor-pointer select-none">
                    <input
                      type="checkbox"
                      checked={replaceAllBeforeImport}
                      disabled={importingFromSheet}
                      onChange={(e) => setReplaceAllBeforeImport(e.target.checked)}
                      className="rounded border-rose-300 text-rose-600 focus:ring-rose-600"
                    />
                    <span>
                      សម្អាតឈ្មោះចាស់ទាំងអស់ ({totalStudents} នាក់) ចេញជាមុន រួចទាញថ្មីទាំងស្រុង
                    </span>
                  </label>
                )}
                {!replaceAllBeforeImport && (
                  <label className="inline-flex items-center gap-2 text-slate-700 cursor-pointer select-none">
                    <input
                      type="checkbox"
                      checked={skipDuplicates}
                      disabled={importingFromSheet}
                      onChange={(e) => setSkipDuplicates(e.target.checked)}
                      className="rounded border-slate-300 text-[#142B63] focus:ring-[#142B63]"
                    />
                    <span>រំលងឈ្មោះសិស្សដែលមានក្នុងប្រព័ន្ធរួចហើយ (Duplicate)</span>
                  </label>
                )}
              </div>
              <span className="text-slate-500">
                បង្ហាញ {Math.min(sheetImportRows.length, 250)} / {sheetImportRows.length} នាក់
              </span>
            </div>

            <div className="flex-1 overflow-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead className="sticky top-0 bg-slate-50 border-b border-slate-200 text-slate-600">
                  <tr>
                    <th className="py-2.5 pl-6 pr-2 w-14">ជួរ</th>
                    <th className="py-2.5 px-2">អត្តលេខ</th>
                    <th className="py-2.5 px-2">គោត្តនាម និងនាម</th>
                    <th className="py-2.5 px-2">ភេទ</th>
                    <th className="py-2.5 px-2">ថ្នាក់</th>
                    <th className="py-2.5 pl-2 pr-6">ស្ថានភាព</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {sheetImportRows.slice(0, 250).map((row, idx) => (
                    <tr
                      key={`${row.sourceTab ?? ''}_${row.sheetRowNumber}_${row.fullName}_${idx}`}
                      className={
                        !replaceAllBeforeImport && row.isDuplicate && skipDuplicates
                          ? 'bg-amber-50/40 text-slate-500'
                          : ''
                      }
                    >
                      <td className="py-2 pl-6 pr-2 font-numeric text-slate-500">
                        {row.sheetRowNumber}
                      </td>
                      <td className="py-2 px-2 font-numeric">{row.studentCode || '—'}</td>
                      <td className="py-2 px-2 font-medium text-slate-900">{row.fullName}</td>
                      <td className="py-2 px-2">
                        {row.gender}
                        {row.genderInferred ? ' (ស្វ័យប្រវត្តិ)' : ''}
                      </td>
                      <td className="py-2 px-2 font-semibold whitespace-nowrap">
                        {formatClassLabel(row.grade, row.section)}
                      </td>
                      <td className="py-2 pl-2 pr-6">
                        {replaceAllBeforeImport ? (
                          <span className="text-emerald-700 font-medium">ជំនួសថ្មី</span>
                        ) : row.isDuplicate ? (
                          <span className="text-amber-700 font-medium">
                            {skipDuplicates ? 'មានរួចហើយ (រំលង)' : 'មានរួចហើយ (បន្ថែម)'}
                          </span>
                        ) : (
                          <span className="text-emerald-700 font-medium">សិស្សថ្មី</span>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <div className="px-6 py-4 border-t border-slate-200 flex flex-wrap items-center justify-between gap-4 bg-slate-50/50">
              <div className="text-xs text-slate-600 font-numeric">
                {sheetImportProgress
                  ? `កំពុងនាំចូល ${sheetImportProgress.done} / ${sheetImportProgress.total} សិស្ស...`
                  : `ត្រៀមនាំចូលសិស្សចំនួន ${
                      (replaceAllBeforeImport || !skipDuplicates
                        ? sheetImportRows
                        : sheetImportRows.filter((r) => !r.isDuplicate)
                      ).length
                    } នាក់`}
              </div>
              <div className="flex items-center gap-2.5">
                <button
                  type="button"
                  disabled={importingFromSheet}
                  onClick={() => setSheetImportRows(null)}
                  className="h-9 px-4 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 cursor-pointer"
                >
                  បោះបង់
                </button>
                <button
                  type="button"
                  disabled={
                    importingFromSheet ||
                    (replaceAllBeforeImport || !skipDuplicates
                      ? sheetImportRows.length === 0
                      : sheetImportRows.filter((r) => !r.isDuplicate).length === 0)
                  }
                  onClick={() => void handleConfirmImportFromSheet()}
                  className="inline-flex items-center gap-1.5 h-9 px-4 text-xs font-semibold text-white bg-emerald-700 rounded-xl hover:bg-emerald-800 disabled:opacity-50 cursor-pointer"
                >
                  {importingFromSheet && <Loader2 className="w-3.5 h-3.5 animate-spin" />}
                  {replaceAllBeforeImport ? 'សម្អាតចាស់ & នាំចូលថ្មី' : 'បញ្ជាក់នាំចូលសិស្ស'}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Confirm Clear All & Re-Pull From Sheet */}
      {replaceConfirmOpen && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-[2px] p-4"
          role="dialog"
          aria-modal="true"
        >
          <div className="bg-white border border-slate-200 rounded-2xl max-w-md w-full p-6 space-y-5 shadow-2xl">
            <div className="flex items-start justify-between gap-3">
              <div className="space-y-1">
                <h3 className="text-base font-semibold text-[#102454]">
                  សម្អាតឈ្មោះសិស្សទាំងអស់ និងទាញថ្មីពី Google Sheet
                </h3>
                <p className="text-xs text-slate-500">
                  ចាប់យកឈ្មោះសិស្ស C17:D និងថ្នាក់រៀន E17:E
                </p>
              </div>
              <button
                type="button"
                disabled={extractingStudents}
                onClick={() => setReplaceConfirmOpen(false)}
                className="text-slate-400 hover:text-slate-700 cursor-pointer"
                aria-label="បិទ"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-4 rounded-lg bg-amber-50 border border-amber-200 text-xs sm:text-sm text-amber-950 leading-relaxed">
              ប្រព័ន្ធនឹងសម្អាតបញ្ជីឈ្មោះសិស្សចាស់ទាំង <strong>{totalStudents}</strong> នាក់ចេញជាមុន រួចចាប់យកឈ្មោះសិស្ស (<strong>C17:D</strong>) និងថ្នាក់ (<strong>E17:E</strong>) ថ្មីពី Google Sheet មកជំនួស។
            </div>
            <div className="flex items-center justify-end gap-2.5">
              <button
                type="button"
                disabled={extractingStudents}
                onClick={() => setReplaceConfirmOpen(false)}
                className="h-9 px-4 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
              >
                បោះបង់
              </button>
              <button
                type="button"
                disabled={extractingStudents}
                onClick={() => void handleQuickPullStudents('replace')}
                className="inline-flex items-center gap-1.5 h-9 px-4 text-xs font-semibold text-white bg-emerald-700 rounded-xl hover:bg-emerald-800 disabled:opacity-60 cursor-pointer"
              >
                {extractingStudents && <Loader2 className="w-3.5 h-3.5 animate-spin" />}
                បញ្ជាក់សម្អាត & ទាញថ្មី
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
