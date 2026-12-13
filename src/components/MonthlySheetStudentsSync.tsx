import { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  CalendarDays,
  CheckCircle2,
  ExternalLink,
  FileSpreadsheet,
  Link2,
  Loader2,
  RefreshCw,
  Search,
  UserPlus,
  Users,
  X,
} from 'lucide-react';
import {
  DEFAULT_SCHOOL_NAME,
  formatClassLabel,
  formatGradeOptionLabel,
  getDefaultSectionForGrade,
  getSectionOptionsForGrade,
  GRADES,
  TERMS,
} from '../constants/school';
import {
  autoMapTermsToSheetTabs,
  buildSpreadsheetUrl,
  extractSpreadsheetId,
  fetchSpreadsheetMeta,
  findPreferredStudentSourceTab,
  isPublishedSpreadsheetLink,
  type ParsedSheetStudentRow,
  PREFERRED_STUDENT_SOURCE_TAB,
  SheetsAuthExpiredError,
  type SkippedSheetStudentRow,
  summarizeClassCountMismatches,
} from '../lib/googleSheets';
import type {
  GradeLevel,
  SchoolConfig,
  SheetSyncMode,
  Student,
  StudentInput,
} from '../types/school';

const BASELINE_MONTH_ID = '__BASELINE__';

interface MonthlySheetStudentsSyncProps {
  students: Student[];
  selectedTerm: string;
  onChangeTerm: (term: string) => void;
  schoolConfig: SchoolConfig | null;
  googleAccessToken: string | null;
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
    skippedRows?: SkippedSheetStudentRow[];
    extraInDbStudents?: {
      id: string;
      fullName: string;
      grade: GradeLevel;
      section: string;
      studentCode: string;
    }[];
    importedCount: number;
    extraInDbCount?: number;
    removedExtraCount?: number;
    autoMappedTabs: Record<string, string>;
  }>;
  onOpenSheetsTab: () => void;
}

type StatusFilter = 'all' | 'new' | 'existing';

export function MonthlySheetStudentsSync({
  students,
  selectedTerm,
  onChangeTerm,
  schoolConfig,
  googleAccessToken,
  isAdmin,
  signingIn,
  onConnectGoogleSheets,
  onClearGoogleToken,
  onSaveSchoolSpreadsheet,
  onSaveSheetTabMapping,
  onImportStudents,
  onPullStudentsFromLinkedSheet,
  onOpenSheetsTab,
}: MonthlySheetStudentsSyncProps) {
  const [activeMonthId, setActiveMonthId] = useState<string>(
    selectedTerm || TERMS[0]?.id || BASELINE_MONTH_ID
  );
  const [sheetTitles, setSheetTitles] = useState<string[]>(() =>
    Object.values(schoolConfig?.termSheetTabMap ?? {}).filter(Boolean)
  );
  const [selectedTabOverride, setSelectedTabOverride] = useState<string>('');
  const [defaultGrade, setDefaultGrade] = useState<GradeLevel>('7');
  const [defaultSection, setDefaultSection] = useState<string>('A');

  const [linkInput, setLinkInput] = useState('');
  const [linkingSheet, setLinkingSheet] = useState(false);
  const [showChangeLinkBar, setShowChangeLinkBar] = useState(false);

  const [loadingTabs, setLoadingTabs] = useState(false);
  const [loadingPreview, setLoadingPreview] = useState(false);
  const [importingAction, setImportingAction] = useState<'new' | 'sync' | null>(null);
  const [importProgress, setImportProgress] = useState<{ done: number; total: number } | null>(
    null
  );
  const [savingMapping, setSavingMapping] = useState(false);
  const [confirmExactSync, setConfirmExactSync] = useState(false);

  const [previewRows, setPreviewRows] = useState<ParsedSheetStudentRow[]>([]);
  const [previewSkippedRows, setPreviewSkippedRows] = useState<SkippedSheetStudentRow[]>([]);
  const [previewExtraInDbStudents, setPreviewExtraInDbStudents] = useState<
    { id: string; fullName: string; grade: GradeLevel; section: string; studentCode: string }[]
  >([]);
  const [previewMonthId, setPreviewMonthId] = useState<string | null>(null);
  const [previewSourceTabs, setPreviewSourceTabs] = useState<string[]>([]);
  const [previewExtraInDbCount, setPreviewExtraInDbCount] = useState<number>(0);
  const [showDiscrepancyDetails, setShowDiscrepancyDetails] = useState<boolean>(false);

  const [classFilter, setClassFilter] = useState<string>('ALL');
  const [statusFilter, setStatusFilter] = useState<StatusFilter>('all');
  const [searchQuery, setSearchQuery] = useState<string>('');

  const [statusNotice, setStatusNotice] = useState<string | null>(null);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [pendingOAuthAction, setPendingOAuthAction] = useState<
    'preview' | 'new' | 'sync' | 'switch_replace' | null
  >(null);

  const lastSpreadsheetIdRef = useRef<string>(schoolConfig?.spreadsheetId ?? '');

  const monthOptions = useMemo(
    () => [
      { id: BASELINE_MONTH_ID, label: PREFERRED_STUDENT_SOURCE_TAB },
      ...TERMS.map((t) => ({ id: t.id, label: t.label })),
    ],
    []
  );

  // Reset cached tabs & preview rows whenever linked spreadsheetId changes
  useEffect(() => {
    const currentId = (schoolConfig?.spreadsheetId ?? '').trim();
    if (currentId !== lastSpreadsheetIdRef.current) {
      lastSpreadsheetIdRef.current = currentId;
      setSheetTitles(Object.values(schoolConfig?.termSheetTabMap ?? {}).filter(Boolean));
      setSelectedTabOverride('');
      setPreviewRows([]);
      setPreviewSkippedRows([]);
      setPreviewExtraInDbStudents([]);
      setPreviewMonthId(null);
      setPreviewSourceTabs([]);
      setPreviewExtraInDbCount(0);
      setShowDiscrepancyDetails(false);
      setClassFilter('ALL');
      setStatusFilter('all');
      setConfirmExactSync(false);
      setPendingOAuthAction(null);
      setShowChangeLinkBar(false);
      return;
    }
    const mappedValues = Object.values(schoolConfig?.termSheetTabMap ?? {}).filter(Boolean);
    if (mappedValues.length === 0) return;
    setSheetTitles((prev) => {
      const merged = Array.from(new Set([...prev, ...mappedValues]));
      return merged.length === prev.length ? prev : merged;
    });
  }, [schoolConfig?.spreadsheetId, schoolConfig?.termSheetTabMap]);

  const autoTabMap = useMemo(() => autoMapTermsToSheetTabs(sheetTitles), [sheetTitles]);

  const resolvedMonthOption = useMemo(
    () => monthOptions.find((m) => m.id === activeMonthId) ?? monthOptions[0],
    [activeMonthId, monthOptions]
  );

  const resolvedTabForActiveMonth = useMemo(() => {
    if (selectedTabOverride.trim()) return selectedTabOverride.trim();
    if (activeMonthId === BASELINE_MONTH_ID) {
      return findPreferredStudentSourceTab(sheetTitles) ?? PREFERRED_STUDENT_SOURCE_TAB;
    }
    const saved = schoolConfig?.termSheetTabMap?.[activeMonthId]?.trim();
    if (saved) return saved;
    const auto = autoTabMap[activeMonthId]?.trim();
    if (auto) return auto;
    const termLabel = TERMS.find((t) => t.id === activeMonthId)?.label ?? '';
    if (termLabel) {
      const exactTitle = sheetTitles.find((t) => t.trim() === termLabel);
      if (exactTitle) return exactTitle;
      const partialTitle = sheetTitles.find((t) => t.includes(termLabel));
      if (partialTitle) return partialTitle;
    }
    return termLabel || PREFERRED_STUDENT_SOURCE_TAB;
  }, [
    activeMonthId,
    autoTabMap,
    schoolConfig?.termSheetTabMap,
    selectedTabOverride,
    sheetTitles,
  ]);

  const knownTabOptions = useMemo(() => {
    const set = new Set<string>(sheetTitles);
    if (resolvedTabForActiveMonth) {
      set.add(resolvedTabForActiveMonth);
    }
    return Array.from(set);
  }, [resolvedTabForActiveMonth, sheetTitles]);

  const sectionOptions = useMemo(
    () => getSectionOptionsForGrade(defaultGrade),
    [defaultGrade]
  );

  const handleSelectMonth = (monthId: string) => {
    setActiveMonthId(monthId);
    setSelectedTabOverride('');
    setConfirmExactSync(false);
    setPendingOAuthAction(null);
    setErrorMsg(null);
    setStatusNotice(null);
    if (monthId !== BASELINE_MONTH_ID) {
      onChangeTerm(monthId);
    }
  };

  const handleLoadTabs = async () => {
    const sheetId = schoolConfig?.spreadsheetId?.trim();
    if (!sheetId) return;
    setLoadingTabs(true);
    setErrorMsg(null);
    setStatusNotice(null);
    try {
      let token = googleAccessToken;
      if (!token) {
        token = await onConnectGoogleSheets();
      }
      if (token) {
        try {
          const meta = await fetchSpreadsheetMeta(sheetId, token);
          setSheetTitles(meta.sheetTitles);
          const autoMapped = autoMapTermsToSheetTabs(meta.sheetTitles);
          const mergedMap = {
            ...autoMapped,
            ...(schoolConfig?.termSheetTabMap ?? {}),
          };
          await onSaveSchoolSpreadsheet({
            spreadsheetId: meta.spreadsheetId,
            spreadsheetTitle:
              meta.title || `ពិន្ទុសិស្ស — ${schoolConfig?.schoolName || DEFAULT_SCHOOL_NAME}`,
            spreadsheetUrl: meta.spreadsheetUrl,
            sheetSyncMode: schoolConfig?.sheetSyncMode ?? 'month_tabs',
            termSheetTabMap: mergedMap,
          });
          setStatusNotice(
            `បានផ្ទុកឈ្មោះ Tab ចំនួន ${meta.sheetTitles.length} ពី Google Sheet រួចរាល់។`
          );
          return;
        } catch (err) {
          if (err instanceof SheetsAuthExpiredError) {
            onClearGoogleToken();
          } else {
            throw err;
          }
        }
      }

      // Fallback via public preview loader
      const res = await onPullStudentsFromLinkedSheet({
        allowOAuthPrompt: false,
        defaultGrade,
        defaultSection,
        targetTab: resolvedTabForActiveMonth,
        autoImportNew: false,
      });
      if (res.sheetTitles.length > 0) {
        setSheetTitles(res.sheetTitles);
        setStatusNotice(
          `បានផ្ទុកឈ្មោះ Tab ចំនួន ${res.sheetTitles.length} ពី Google Sheet រួចរាល់។`
        );
      } else if (res.status === 'needs_oauth') {
        setErrorMsg('សូមចុច «ភ្ជាប់ Google Sheets» ដើម្បីអានបញ្ជី Tab ក្នុង Sheet ឯកជននេះ។');
      }
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'មិនអាចផ្ទុក Tab ពី Google Sheet បានទេ។');
    } finally {
      setLoadingTabs(false);
    }
  };

  const applySwitchPullResult = (
    pullRes: Awaited<ReturnType<typeof onPullStudentsFromLinkedSheet>>,
    options: {
      finalTitle: string;
      isSwitchingSchoolSheet: boolean;
      replacedExisting: boolean;
    }
  ) => {
    if (pullRes.sheetTitles.length > 0) {
      setSheetTitles(pullRes.sheetTitles);
    }

    if (pullRes.status === 'needs_oauth') {
      setPendingOAuthAction(options.isSwitchingSchoolSheet ? 'switch_replace' : 'new');
      setShowChangeLinkBar(false);
      setLinkInput('');
      setStatusNotice(
        `បានប្តូរទៅលីង Google Sheet «${options.finalTitle}» រួចហើយ — សូមចុច «ភ្ជាប់ Google Sheets & បន្តឥឡូវ» ដើម្បីទាញឈ្មោះសិស្សសាលានេះមកបង្ហាញ។`
      );
      return;
    }

    const firstSourceTab = pullRes.sourceTabs[0] ?? '';
    const preferredBaseline = findPreferredStudentSourceTab(pullRes.sheetTitles);
    let nextMonthId = BASELINE_MONTH_ID;
    let nextTabOverride = '';

    if (firstSourceTab && preferredBaseline && firstSourceTab === preferredBaseline) {
      nextMonthId = BASELINE_MONTH_ID;
    } else if (firstSourceTab) {
      const termMatch = Object.entries(pullRes.autoMappedTabs ?? {}).find(
        ([, tabTitle]) => tabTitle === firstSourceTab
      );
      if (termMatch) {
        nextMonthId = termMatch[0];
        onChangeTerm(termMatch[0]);
      } else {
        nextMonthId = BASELINE_MONTH_ID;
        nextTabOverride = firstSourceTab;
      }
    }

    setActiveMonthId(nextMonthId);
    setSelectedTabOverride(nextTabOverride);
    setClassFilter('ALL');
    setStatusFilter('all');
    setShowDiscrepancyDetails(false);
    setShowChangeLinkBar(false);
    setLinkInput('');

    if (pullRes.status === 'empty') {
      setPreviewRows([]);
      setPreviewSkippedRows(pullRes.skippedRows ?? []);
      setPreviewExtraInDbStudents([]);
      setPreviewMonthId(nextMonthId);
      setPreviewSourceTabs(pullRes.sourceTabs);
      setPreviewExtraInDbCount(0);
      setStatusNotice(
        `បានភ្ជាប់ Google Sheet «${options.finalTitle}» រួចរាល់ ប៉ុន្តែរកមិនឃើញទិន្នន័យសិស្សក្នុងជួរ C17:D ទេ។`
      );
      return;
    }

    setPreviewRows(pullRes.rows.map((r) => ({ ...r, isDuplicate: true })));
    setPreviewSkippedRows(pullRes.skippedRows ?? []);
    setPreviewExtraInDbStudents(
      options.replacedExisting ? [] : (pullRes.extraInDbStudents ?? [])
    );
    setPreviewMonthId(nextMonthId);
    setPreviewSourceTabs(pullRes.sourceTabs);
    setPreviewExtraInDbCount(options.replacedExisting ? 0 : (pullRes.extraInDbCount ?? 0));

    const sourceLabel =
      pullRes.sourceTabs.length > 0
        ? `Tab «${pullRes.sourceTabs.join(', ')}»`
        : options.finalTitle;
    const removedPart =
      (pullRes.removedExtraCount ?? 0) > 0
        ? ` (បានសម្អាតសិស្សសាលាចាស់ ${pullRes.removedExtraCount} នាក់ចេញ)`
        : '';
    setStatusNotice(
      `បានភ្ជាប់ Google Sheet «${options.finalTitle}» និងទាញឈ្មោះសិស្សសាលានេះចំនួន ${pullRes.rows.length} នាក់ពី ${sourceLabel} ចូលប្រព័ន្ធរួចរាល់${removedPart}។`
    );
  };

  const handleLinkSheetInline = async (e: React.FormEvent) => {
    e.preventDefault();
    setErrorMsg(null);
    setStatusNotice(null);
    if (isPublishedSpreadsheetLink(linkInput)) {
      setErrorMsg(
        'តំណលីងប្រភេទ «Publish to web» (/d/e/2PACX-...) មិនអាចអាន Tab តាម API បានទេ។ សូមចម្លងតំណលីងកែសម្រួលធម្មតា (/spreadsheets/d/.../edit)។'
      );
      return;
    }
    const id = extractSpreadsheetId(linkInput);
    if (!id) {
      setErrorMsg('តំណលីង Google Sheet មិនត្រឹមត្រូវទេ។ សូមពិនិត្យម្តងទៀត។');
      return;
    }

    const previousSpreadsheetId = (schoolConfig?.spreadsheetId ?? '').trim();
    const isSwitchingSchoolSheet = Boolean(
      previousSpreadsheetId && previousSpreadsheetId !== id
    );

    setLinkingSheet(true);
    setConfirmExactSync(false);
    setPendingOAuthAction(null);
    try {
      let token = googleAccessToken;
      let resolvedId = id;
      let resolvedTitle = `ពិន្ទុសិស្ស — ${schoolConfig?.schoolName || DEFAULT_SCHOOL_NAME}`;
      let resolvedUrl = buildSpreadsheetUrl(id);
      let autoMapped: Record<string, string> | undefined;

      if (token) {
        try {
          const meta = await fetchSpreadsheetMeta(id, token);
          resolvedId = meta.spreadsheetId;
          resolvedTitle = meta.title || resolvedTitle;
          resolvedUrl = meta.spreadsheetUrl;
          autoMapped = autoMapTermsToSheetTabs(meta.sheetTitles);
          setSheetTitles(meta.sheetTitles);
        } catch (metaErr) {
          if (metaErr instanceof SheetsAuthExpiredError) {
            onClearGoogleToken();
            token = null;
          }
        }
      }

      if (isSwitchingSchoolSheet) {
        setSheetTitles(autoMapped ? Object.values(autoMapped).filter(Boolean) : []);
        setSelectedTabOverride('');
        setPreviewRows([]);
        setPreviewSkippedRows([]);
        setPreviewExtraInDbStudents([]);
        setPreviewMonthId(null);
        setPreviewSourceTabs([]);
        setPreviewExtraInDbCount(0);
        setShowDiscrepancyDetails(false);
        setClassFilter('ALL');
        setStatusFilter('all');
      }

      lastSpreadsheetIdRef.current = resolvedId;
      await onSaveSchoolSpreadsheet({
        spreadsheetId: resolvedId,
        spreadsheetTitle: resolvedTitle,
        spreadsheetUrl: resolvedUrl,
        sheetSyncMode: 'month_tabs',
        termSheetTabMap: isSwitchingSchoolSheet ? (autoMapped ?? {}) : autoMapped,
      });

      const pullRes = await onPullStudentsFromLinkedSheet({
        spreadsheetId: resolvedId,
        allowOAuthPrompt: false,
        defaultGrade,
        defaultSection,
        targetTab: '__AUTO__',
        autoImportNew: true,
        replaceAllExisting: isSwitchingSchoolSheet && isAdmin,
        customToken: token ?? undefined,
        existingTitle: resolvedTitle,
      });

      applySwitchPullResult(pullRes, {
        finalTitle: pullRes.title || resolvedTitle,
        isSwitchingSchoolSheet,
        replacedExisting: isSwitchingSchoolSheet && isAdmin,
      });
    } catch (err) {
      lastSpreadsheetIdRef.current = previousSpreadsheetId;
      setErrorMsg(err instanceof Error ? err.message : 'មិនអាចភ្ជាប់ Google Sheet បានទេ។');
    } finally {
      setLinkingSheet(false);
    }
  };

  const handleSaveTabMapping = async () => {
    if (activeMonthId === BASELINE_MONTH_ID || !resolvedTabForActiveMonth) return;
    setSavingMapping(true);
    setErrorMsg(null);
    try {
      const nextMap = {
        ...(schoolConfig?.termSheetTabMap ?? {}),
        [activeMonthId]: resolvedTabForActiveMonth,
      };
      await onSaveSheetTabMapping({
        sheetSyncMode: schoolConfig?.sheetSyncMode ?? 'month_tabs',
        termSheetTabMap: nextMap,
      });
      setSelectedTabOverride('');
      setStatusNotice(
        `បានរក្សាទុកការផ្គូផ្គងខែ «${resolvedMonthOption.label}» ទៅ Tab «${resolvedTabForActiveMonth}»។`
      );
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'មិនអាចរក្សាទុកការផ្គូផ្គង Tab បានទេ។');
    } finally {
      setSavingMapping(false);
    }
  };

  const handlePreviewMonthStudents = async (overrideToken?: string | null) => {
    setErrorMsg(null);
    setStatusNotice(null);
    setConfirmExactSync(false);
    setPendingOAuthAction(null);
    setLoadingPreview(true);
    try {
      const res = await onPullStudentsFromLinkedSheet({
        allowOAuthPrompt: false,
        defaultGrade,
        defaultSection,
        targetTab: resolvedTabForActiveMonth,
        autoImportNew: false,
        customToken: overrideToken,
      });

      if (res.sheetTitles.length > 0) {
        setSheetTitles(res.sheetTitles);
      }

      if (res.status === 'needs_oauth') {
        setPendingOAuthAction('preview');
        return;
      }

      setPreviewRows(res.rows);
      setPreviewSkippedRows(res.skippedRows ?? []);
      setPreviewExtraInDbStudents(res.extraInDbStudents ?? []);
      setPreviewMonthId(activeMonthId);
      setPreviewSourceTabs(res.sourceTabs);
      setPreviewExtraInDbCount(res.extraInDbCount ?? 0);
      setShowDiscrepancyDetails(false);
      setClassFilter('ALL');
      setStatusFilter('all');

      if (res.rows.length === 0) {
        setStatusNotice(
          `រកមិនឃើញទិន្នន័យសិស្សក្នុង Tab «${resolvedTabForActiveMonth}» ទេ (ជួរ C17:D)។ សូមពិនិត្យឈ្មោះ Tab ឬជ្រើស Tab ផ្សេង។`
        );
      } else {
        const newCount = res.rows.filter((r) => !r.isDuplicate).length;
        const skippedCount = res.skippedRows?.length ?? 0;
        setStatusNotice(
          `ទាញបាន ${res.rows.length} នាក់ពី Tab «${res.sourceTabs.join(', ') || resolvedTabForActiveMonth}» (ថ្មី ${newCount} នាក់ · មានរួចហើយ ${res.rows.length - newCount} នាក់${skippedCount > 0 ? ` · រំលង ${skippedCount} ជួរ` : ''})។`
        );
      }
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : 'មិនអាចទាញឈ្មោះសិស្សពី Tab ខែនេះបានទេ។'
      );
    } finally {
      setLoadingPreview(false);
    }
  };

  const handleImportNewStudents = async (overrideToken?: string | null) => {
    setErrorMsg(null);
    setStatusNotice(null);
    setConfirmExactSync(false);
    setPendingOAuthAction(null);
    setImportingAction('new');
    setImportProgress(null);

    try {
      const isCurrentPreview = previewMonthId === activeMonthId && previewRows.length > 0;
      if (isCurrentPreview) {
        const newRows = previewRows.filter((r) => !r.isDuplicate);
        if (newRows.length === 0) {
          setStatusNotice('សិស្សទាំងអស់ក្នុងខែនេះមាននៅក្នុងប្រព័ន្ធរួចហើយ។');
          return;
        }
        const inputs: StudentInput[] = newRows.map((r) => ({
          studentCode: r.studentCode,
          fullName: r.fullName,
          gender: r.gender,
          dob: r.dob,
          grade: r.grade,
          section: r.section,
        }));
        const count = await onImportStudents(inputs, (done, total) => {
          setImportProgress({ done, total });
        });
        setPreviewRows((prev) => prev.map((r) => ({ ...r, isDuplicate: true })));
        setStatusNotice(
          `បានបន្ថែមសិស្សថ្មីចំនួន ${count} នាក់ពីខែ «${resolvedMonthOption.label}» ចូលប្រព័ន្ធរួចរាល់។`
        );
      } else {
        const res = await onPullStudentsFromLinkedSheet({
          allowOAuthPrompt: false,
          defaultGrade,
          defaultSection,
          targetTab: resolvedTabForActiveMonth,
          autoImportNew: true,
          customToken: overrideToken,
        });
        if (res.sheetTitles.length > 0) setSheetTitles(res.sheetTitles);
        if (res.status === 'needs_oauth') {
          setPendingOAuthAction('new');
          return;
        }
        setPreviewRows(res.rows.map((r) => ({ ...r, isDuplicate: true })));
        setPreviewSkippedRows(res.skippedRows ?? []);
        setPreviewExtraInDbStudents(res.extraInDbStudents ?? []);
        setPreviewMonthId(activeMonthId);
        setPreviewSourceTabs(res.sourceTabs);
        setPreviewExtraInDbCount(res.extraInDbCount ?? 0);
        if (res.status === 'empty') {
          setStatusNotice(`រកមិនឃើញទិន្នន័យសិស្សក្នុង Tab «${resolvedTabForActiveMonth}» ទេ។`);
        } else if (res.importedCount === 0) {
          setStatusNotice(
            `សិស្សទាំង ${res.rows.length} នាក់ក្នុង Tab «${resolvedTabForActiveMonth}» មានក្នុងប្រព័ន្ធរួចហើយ។`
          );
        } else {
          setStatusNotice(
            `បានបន្ថែមសិស្សថ្មីចំនួន ${res.importedCount} នាក់ពី Tab «${resolvedTabForActiveMonth}» ចូលប្រព័ន្ធរួចរាល់។`
          );
        }
      }
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : 'មិនអាចបន្ថែមសិស្សចូលប្រព័ន្ធបានទេ។'
      );
    } finally {
      setImportingAction(null);
      setImportProgress(null);
    }
  };

  const handleExactSyncMonth = async (overrideToken?: string | null) => {
    setErrorMsg(null);
    setStatusNotice(null);
    setConfirmExactSync(false);
    setPendingOAuthAction(null);
    setImportingAction('sync');

    try {
      const res = await onPullStudentsFromLinkedSheet({
        allowOAuthPrompt: false,
        defaultGrade,
        defaultSection,
        targetTab: resolvedTabForActiveMonth,
        autoImportNew: true,
        replaceAllExisting: true,
        customToken: overrideToken,
      });

      if (res.sheetTitles.length > 0) setSheetTitles(res.sheetTitles);
      if (res.status === 'needs_oauth') {
        setPendingOAuthAction('sync');
        return;
      }

      setPreviewRows(res.rows.map((r) => ({ ...r, isDuplicate: true })));
      setPreviewSkippedRows(res.skippedRows ?? []);
      setPreviewExtraInDbStudents([]);
      setPreviewMonthId(activeMonthId);
      setPreviewSourceTabs(res.sourceTabs);
      setPreviewExtraInDbCount(0);

      if (res.status === 'empty') {
        setStatusNotice(`Tab «${resolvedTabForActiveMonth}» មិនមានទិន្នន័យសិស្សទេ — មិនបានផ្លាស់ប្តូរទិន្នន័យក្នុងប្រព័ន្ធឡើយ។`);
      } else {
        const removedPart =
          res.removedExtraCount && res.removedExtraCount > 0
            ? ` · បានសម្អាតឈ្មោះលើស ${res.removedExtraCount} នាក់`
            : '';
        setStatusNotice(
          `បានផ្ទៀងផ្ទាត់បញ្ជីសិស្សក្នុង App ឱ្យស្មើនឹង Tab «${resolvedTabForActiveMonth}» (${res.rows.length} នាក់${removedPart}) ដោយរក្សាពិន្ទុដែលមានស្រាប់ទុកដដែល។`
        );
      }
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : 'មិនអាចផ្ទៀងផ្ទាត់បញ្ជីសិស្សតាមខែនេះបានទេ។'
      );
    } finally {
      setImportingAction(null);
    }
  };

  const handleSwitchSchoolPull = async (overrideToken?: string | null) => {
    setErrorMsg(null);
    setStatusNotice(null);
    setConfirmExactSync(false);
    setPendingOAuthAction(null);
    setImportingAction('sync');

    try {
      const res = await onPullStudentsFromLinkedSheet({
        spreadsheetId: schoolConfig?.spreadsheetId,
        allowOAuthPrompt: false,
        defaultGrade,
        defaultSection,
        targetTab: '__AUTO__',
        autoImportNew: true,
        replaceAllExisting: isAdmin,
        customToken: overrideToken,
        existingTitle: schoolConfig?.spreadsheetTitle,
      });
      applySwitchPullResult(res, {
        finalTitle: res.title || schoolConfig?.spreadsheetTitle || 'Google Sheet',
        isSwitchingSchoolSheet: true,
        replacedExisting: isAdmin,
      });
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : 'មិនអាចទាញឈ្មោះសិស្សពី Google Sheet ថ្មីបានទេ។'
      );
    } finally {
      setImportingAction(null);
    }
  };

  const handleConnectAndRunPending = async () => {
    setErrorMsg(null);
    const actionToRun = pendingOAuthAction ?? 'preview';
    try {
      // Must be the first await inside click handler so browser allows Google Popup synchronously
      const token = await onConnectGoogleSheets();
      if (!token) return;
      setPendingOAuthAction(null);
      if (actionToRun === 'switch_replace') {
        await handleSwitchSchoolPull(token);
      } else if (actionToRun === 'new') {
        await handleImportNewStudents(token);
      } else if (actionToRun === 'sync') {
        await handleExactSyncMonth(token);
      } else {
        await handlePreviewMonthStudents(token);
      }
    } catch (err) {
      setErrorMsg(
        err instanceof Error ? err.message : 'មិនអាចភ្ជាប់គណនី Google Sheets បានទេ។'
      );
    }
  };

  const isPreviewCurrent = previewMonthId === activeMonthId;
  const displayedRows = useMemo(
    () => (isPreviewCurrent ? previewRows : []),
    [isPreviewCurrent, previewRows]
  );

  const newRowsCount = useMemo(
    () => displayedRows.filter((r) => !r.isDuplicate).length,
    [displayedRows]
  );

  const classSummaryRows = useMemo(() => {
    const sheetCounts = new Map<string, number>();
    const appCounts = new Map<string, number>();
    for (const r of displayedRows) {
      const label = formatClassLabel(r.grade, r.section);
      sheetCounts.set(label, (sheetCounts.get(label) ?? 0) + 1);
    }
    for (const st of students) {
      const label = formatClassLabel(st.grade, st.section);
      appCounts.set(label, (appCounts.get(label) ?? 0) + 1);
    }
    const labels = Array.from(sheetCounts.keys()).sort((a, b) => a.localeCompare(b, 'km'));
    return labels.map((label) => ({
      label,
      sheetCount: sheetCounts.get(label) ?? 0,
      appCount: appCounts.get(label) ?? 0,
    }));
  }, [displayedRows, students]);

  const classMismatches = useMemo(
    () =>
      displayedRows.length > 0 ? summarizeClassCountMismatches(displayedRows, students) : [],
    [displayedRows, students]
  );

  const filteredRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return displayedRows.filter((row) => {
      if (classFilter !== 'ALL') {
        const label = formatClassLabel(row.grade, row.section);
        if (label !== classFilter) return false;
      }
      if (statusFilter === 'new' && row.isDuplicate) return false;
      if (statusFilter === 'existing' && !row.isDuplicate) return false;
      if (q) {
        const hitName = row.fullName.toLowerCase().includes(q);
        const hitCode = row.studentCode.toLowerCase().includes(q);
        if (!hitName && !hitCode) return false;
      }
      return true;
    });
  }, [classFilter, displayedRows, searchQuery, statusFilter]);

  const activeMappingDiffers =
    activeMonthId !== BASELINE_MONTH_ID &&
    Boolean(selectedTabOverride.trim()) &&
    selectedTabOverride.trim() !== (schoolConfig?.termSheetTabMap?.[activeMonthId] ?? '');

  // No linked spreadsheet yet — clean empty-state onboarding
  if (!schoolConfig?.spreadsheetId) {
    return (
      <section className="mx-2.5 sm:mx-0 bg-white border border-slate-200 rounded-2xl p-6 sm:p-8 max-w-2xl">
        <div className="flex items-start gap-3.5">
          <div className="w-10 h-10 rounded-xl bg-slate-100 border border-slate-200 flex items-center justify-center shrink-0">
            <FileSpreadsheet className="w-5 h-5 text-[#142B63]" />
          </div>
          <div className="space-y-1">
            <h2 className="font-khmer-heading text-lg font-bold text-[#102454]">
              ទាញឈ្មោះសិស្សពី Google Sheet តាមខែ
            </h2>
            <p className="text-sm text-slate-600">
              មិនទាន់មានតំណលីង Google Sheet របស់សាលារៀននៅឡើយទេ។ សូមបិទភ្ជាប់តំណលីង Sheet ខាងក្រោមដើម្បីចាប់ផ្តើមទាញឈ្មោះសិស្សតាមខែ។
            </p>
          </div>
        </div>

        <form onSubmit={handleLinkSheetInline} className="mt-5 flex flex-col sm:flex-row gap-2.5">
          <input
            type="text"
            value={linkInput}
            onChange={(e) => setLinkInput(e.target.value)}
            placeholder="https://docs.google.com/spreadsheets/d/.../edit"
            className="flex-1 h-10 px-3.5 text-sm bg-white border border-slate-300 rounded-xl focus:outline-none focus:border-[#142B63]"
          />
          <button
            type="submit"
            disabled={linkingSheet || !linkInput.trim()}
            className="inline-flex items-center justify-center gap-2 h-10 px-4 text-sm font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] disabled:opacity-50 cursor-pointer whitespace-nowrap shrink-0"
          >
            {linkingSheet ? (
              <Loader2 className="w-4 h-4 animate-spin" />
            ) : (
              <Link2 className="w-4 h-4" />
            )}
            ភ្ជាប់ Google Sheet
          </button>
          <button
            type="button"
            onClick={onOpenSheetsTab}
            className="inline-flex items-center justify-center h-10 px-4 text-sm font-semibold text-[#142B63] bg-white border border-slate-300 rounded-xl hover:bg-slate-50 cursor-pointer whitespace-nowrap shrink-0"
          >
            ការកំណត់ Sheets
          </button>
        </form>

        {errorMsg && (
          <div className="mt-4 px-3.5 py-2.5 rounded-xl bg-rose-50 border border-rose-200 text-xs text-rose-800 flex items-center gap-2">
            <AlertCircle className="w-4 h-4 shrink-0" />
            <span>{errorMsg}</span>
          </div>
        )}
      </section>
    );
  }

  return (
    <div className="mx-2.5 sm:mx-0 space-y-5">
      {/* Main Unified Single-Panel Workspace */}
      <section className="bg-white border border-slate-200 rounded-2xl overflow-hidden">
        {/* Top Sheet Identity & Connection Header */}
        <div className="px-5 py-4 sm:px-6 border-b border-slate-200 flex flex-col lg:flex-row lg:items-center justify-between gap-3.5">
          <div className="min-w-0 space-y-1">
            <div className="flex items-center gap-2">
              <CalendarDays className="w-4 h-4 text-[#142B63] shrink-0" />
              <h2 className="font-khmer-heading text-base sm:text-lg font-bold text-[#102454] truncate">
                ទាញឈ្មោះសិស្សពី Google Sheet តាមខែ
              </h2>
            </div>
            <p className="text-xs sm:text-sm text-slate-600 truncate">
              {schoolConfig.spreadsheetTitle || 'Google Sheet'} · ចាប់យកឈ្មោះសិស្សជួរ C17:D និងថ្នាក់ E17:E
              {sheetTitles.length > 0 ? ` · មាន ${sheetTitles.length} Tabs` : ''}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <a
              href={schoolConfig.spreadsheetUrl}
              target="_blank"
              rel="noopener noreferrer"
              className="inline-flex items-center gap-1.5 h-9 px-3 text-xs sm:text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 whitespace-nowrap shrink-0"
            >
              <ExternalLink className="w-3.5 h-3.5" />
              បើក Google Sheet
            </a>

            <button
              type="button"
              onClick={handleLoadTabs}
              disabled={loadingTabs}
              className="inline-flex items-center gap-1.5 h-9 px-3 text-xs sm:text-sm font-medium text-[#142B63] bg-white border border-slate-300 rounded-xl hover:bg-slate-50 disabled:opacity-50 cursor-pointer whitespace-nowrap shrink-0"
            >
              {loadingTabs ? (
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
              ) : (
                <RefreshCw className="w-3.5 h-3.5" />
              )}
              ផ្ទុក Tab ឡើងវិញ
            </button>

            {isAdmin && (
              <button
                type="button"
                onClick={() => {
                  setShowChangeLinkBar((prev) => !prev);
                  setErrorMsg(null);
                }}
                className="inline-flex items-center gap-1.5 h-9 px-3 text-xs sm:text-sm font-medium text-[#142B63] bg-white border border-slate-300 rounded-xl hover:bg-slate-50 cursor-pointer whitespace-nowrap shrink-0"
              >
                {showChangeLinkBar ? (
                  <X className="w-3.5 h-3.5" />
                ) : (
                  <Link2 className="w-3.5 h-3.5" />
                )}
                ប្តូរលីង Sheet
              </button>
            )}

            {!googleAccessToken && (
              <button
                type="button"
                onClick={() =>
                  pendingOAuthAction
                    ? void handleConnectAndRunPending()
                    : void onConnectGoogleSheets()
                }
                disabled={signingIn}
                className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs sm:text-sm font-semibold text-[#142B63] bg-amber-50 border border-amber-300 rounded-xl hover:bg-amber-100/80 disabled:opacity-50 cursor-pointer whitespace-nowrap shrink-0"
              >
                {signingIn ? (
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <Link2 className="w-3.5 h-3.5" />
                )}
                ភ្ជាប់ Google Sheets
              </button>
            )}
          </div>
        </div>

        {/* Inline Switch School Google Sheet Bar */}
        {isAdmin && showChangeLinkBar && (
          <form
            onSubmit={handleLinkSheetInline}
            className="px-5 py-3.5 sm:px-6 bg-slate-50 border-b border-slate-200 flex flex-col sm:flex-row sm:items-center gap-2.5"
          >
            <input
              type="text"
              value={linkInput}
              onChange={(e) => setLinkInput(e.target.value)}
              placeholder="បិទភ្ជាប់លីង Google Sheet របស់សាលាផ្សេង (https://docs.google.com/spreadsheets/d/.../edit)"
              className="flex-1 h-10 px-3.5 text-sm bg-white border border-slate-300 rounded-xl focus:outline-none focus:border-[#142B63]"
            />
            <div className="flex items-center gap-2 shrink-0">
              <button
                type="submit"
                disabled={linkingSheet || !linkInput.trim()}
                className="inline-flex items-center justify-center gap-2 h-10 px-4 text-sm font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] disabled:opacity-50 cursor-pointer whitespace-nowrap shrink-0"
              >
                {linkingSheet ? (
                  <Loader2 className="w-4 h-4 animate-spin" />
                ) : (
                  <Link2 className="w-4 h-4" />
                )}
                {linkingSheet ? 'កំពុងប្តូរ & ទាញសិស្ស...' : 'ប្តូរ និងទាញសិស្សសាលានេះ'}
              </button>
              <button
                type="button"
                onClick={() => {
                  setShowChangeLinkBar(false);
                  setLinkInput('');
                }}
                className="h-10 px-3 text-sm font-medium text-slate-600 bg-white border border-slate-300 rounded-xl hover:bg-slate-100 cursor-pointer whitespace-nowrap"
              >
                បិទ
              </button>
            </div>
          </form>
        )}

        {/* Month Selector Bar */}
        <div className="px-5 py-4 sm:px-6 bg-slate-50/70 border-b border-slate-200 space-y-4">
          <div className="space-y-2">
            <div className="text-xs font-semibold text-slate-600">
              ជ្រើសរើសខែ ឬតេស្តដែលចង់ទាញឈ្មោះសិស្ស
            </div>
            <div
              className="flex flex-wrap gap-1.5"
              role="tablist"
              aria-label="ជ្រើសខែក្នុង Google Sheet"
            >
              {monthOptions.map((m) => {
                const isSelected = activeMonthId === m.id;
                const mappedName =
                  m.id === BASELINE_MONTH_ID
                    ? findPreferredStudentSourceTab(sheetTitles) ?? PREFERRED_STUDENT_SOURCE_TAB
                    : schoolConfig.termSheetTabMap?.[m.id] || autoTabMap[m.id] || '';
                return (
                  <button
                    key={m.id}
                    type="button"
                    role="tab"
                    aria-selected={isSelected}
                    onClick={() => handleSelectMonth(m.id)}
                    className={`h-9 px-3.5 text-xs sm:text-sm rounded-xl border transition-colors cursor-pointer whitespace-nowrap shrink-0 ${
                      isSelected
                        ? 'bg-[#142B63] text-white border-[#142B63] font-semibold'
                        : 'bg-white text-slate-700 border-slate-300 font-medium hover:bg-slate-100'
                    }`}
                  >
                    <span>{m.label}</span>
                    {mappedName && mappedName !== m.label && (
                      <span
                        className={`ml-1.5 text-[11px] ${
                          isSelected ? 'text-amber-200' : 'text-slate-400'
                        }`}
                      >
                        ({mappedName})
                      </span>
                    )}
                  </button>
                );
              })}
            </div>
          </div>

          {/* Tab Override & Primary Actions Row */}
          <div className="pt-1 flex flex-col xl:flex-row xl:items-end justify-between gap-3">
            <div className="flex flex-wrap items-end gap-3">
              <div>
                <label
                  htmlFor="monthly-tab-select"
                  className="block text-[11px] font-semibold text-slate-600 mb-1"
                >
                  Tab ក្នុង Google Sheet សម្រាប់ «{resolvedMonthOption.label}»
                </label>
                <div className="flex items-center gap-2">
                  <select
                    id="monthly-tab-select"
                    value={resolvedTabForActiveMonth}
                    onChange={(e) => {
                      setSelectedTabOverride(e.target.value);
                      setConfirmExactSync(false);
                    }}
                    className="h-10 px-3 text-sm font-medium text-slate-800 bg-white border border-slate-300 rounded-xl focus:outline-none focus:border-[#142B63] min-w-[190px]"
                  >
                    {knownTabOptions.map((tab) => (
                      <option key={tab} value={tab}>
                        {tab}
                      </option>
                    ))}
                  </select>
                  {isAdmin && activeMappingDiffers && (
                    <button
                      type="button"
                      onClick={handleSaveTabMapping}
                      disabled={savingMapping}
                      className="h-10 px-3 text-xs font-semibold text-[#142B63] bg-white border border-slate-300 rounded-xl hover:bg-slate-50 cursor-pointer whitespace-nowrap shrink-0"
                    >
                      {savingMapping ? 'កំពុងរក្សាទុក...' : 'រក្សាទុក Tab'}
                    </button>
                  )}
                </div>
              </div>

              <div>
                <label
                  htmlFor="monthly-fallback-grade"
                  className="block text-[11px] font-semibold text-slate-600 mb-1"
                >
                  ថ្នាក់បម្រុង (បើ E17 ទទេ)
                </label>
                <div className="flex items-center gap-1.5">
                  <select
                    id="monthly-fallback-grade"
                    value={defaultGrade}
                    onChange={(e) => {
                      const nextGrade = e.target.value as GradeLevel;
                      setDefaultGrade(nextGrade);
                      setDefaultSection((prev) => getDefaultSectionForGrade(nextGrade, prev));
                    }}
                    className="h-10 px-2.5 text-sm font-medium text-slate-800 bg-white border border-slate-300 rounded-xl focus:outline-none focus:border-[#142B63]"
                  >
                    {GRADES.map((g) => (
                      <option key={g} value={g}>
                        {formatGradeOptionLabel(g)}
                      </option>
                    ))}
                  </select>
                  <select
                    aria-label="ផ្នែកថ្នាក់បម្រុង"
                    value={defaultSection}
                    onChange={(e) => setDefaultSection(e.target.value)}
                    className="h-10 px-2.5 text-sm font-medium text-slate-800 bg-white border border-slate-300 rounded-xl focus:outline-none focus:border-[#142B63]"
                  >
                    {sectionOptions.map((s) => (
                      <option key={s} value={s}>
                        {s}
                      </option>
                    ))}
                  </select>
                </div>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2 shrink-0">
              <button
                type="button"
                onClick={() => void handlePreviewMonthStudents()}
                disabled={loadingPreview || importingAction !== null}
                className="inline-flex items-center justify-center gap-2 h-10 px-4 text-sm font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] disabled:opacity-50 cursor-pointer whitespace-nowrap shrink-0"
              >
                {loadingPreview ? (
                  <Loader2 className="w-4 h-4 animate-spin" />
                ) : (
                  <RefreshCw className="w-4 h-4" />
                )}
                ទាញមើលឈ្មោះខែនេះ
              </button>

              <button
                type="button"
                onClick={() => void handleImportNewStudents()}
                disabled={
                  loadingPreview ||
                  importingAction !== null ||
                  (isPreviewCurrent && previewRows.length > 0 && newRowsCount === 0)
                }
                className="inline-flex items-center justify-center gap-2 h-10 px-4 text-sm font-semibold text-white bg-emerald-700 rounded-xl hover:bg-emerald-800 disabled:opacity-50 cursor-pointer whitespace-nowrap shrink-0"
              >
                {importingAction === 'new' ? (
                  <Loader2 className="w-4 h-4 animate-spin" />
                ) : (
                  <UserPlus className="w-4 h-4" />
                )}
                {importProgress
                  ? `កំពុងបន្ថែម (${importProgress.done}/${importProgress.total})`
                  : isPreviewCurrent && previewRows.length > 0
                  ? `បន្ថែមសិស្សថ្មី (${newRowsCount})`
                  : 'ទាញសិស្សថ្មីចូល App'}
              </button>

              {isAdmin && (
                <button
                  type="button"
                  onClick={() => setConfirmExactSync((prev) => !prev)}
                  disabled={loadingPreview || importingAction !== null}
                  className="inline-flex items-center justify-center gap-2 h-10 px-3.5 text-sm font-semibold text-[#142B63] bg-white border border-slate-300 rounded-xl hover:bg-slate-100 disabled:opacity-50 cursor-pointer whitespace-nowrap shrink-0"
                >
                  {importingAction === 'sync' && <Loader2 className="w-4 h-4 animate-spin" />}
                  ធ្វើឱ្យស្មើខែនេះ
                </button>
              )}
            </div>
          </div>

          {/* Inline Admin Confirmation for Exact Reconcile */}
          {confirmExactSync && isAdmin && (
            <div className="p-3.5 rounded-xl bg-amber-50 border border-amber-200 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
              <div className="text-xs sm:text-sm text-amber-950">
                ប្រព័ន្ធនឹងផ្ទៀងផ្ទាត់បញ្ជីឈ្មោះសិស្សក្នុង App ឱ្យស្មើនឹង Tab «{resolvedTabForActiveMonth}» (រក្សាឈ្មោះសិស្ស និងពិន្ទុដែលមានស្រាប់ទុកដដែល បន្ថែមសិស្សថ្មី និងលុបឈ្មោះលើស)។
              </div>
              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={() => setConfirmExactSync(false)}
                  className="h-8 px-3 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer whitespace-nowrap"
                >
                  បោះបង់
                </button>
                <button
                  type="button"
                  onClick={() => void handleExactSyncMonth()}
                  className="h-8 px-3.5 text-xs font-semibold text-white bg-amber-700 rounded-lg hover:bg-amber-800 cursor-pointer whitespace-nowrap"
                >
                  បញ្ជាក់ និងផ្ទៀងផ្ទាត់ឥឡូវ
                </button>
              </div>
            </div>
          )}

          {pendingOAuthAction && (
            <div className="p-3.5 rounded-xl bg-amber-50 border border-amber-300 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
              <div className="text-xs sm:text-sm text-amber-950 space-y-0.5">
                <div className="font-semibold">
                  {pendingOAuthAction === 'switch_replace'
                    ? 'ត្រូវការអនុញ្ញាតសិទ្ធិ Google Sheets ដើម្បីទាញសិស្សសាលាថ្មីនេះមកជំនួស'
                    : 'ត្រូវការអនុញ្ញាតសិទ្ធិ Google Sheets ដើម្បីអានឯកសារឯកជននេះ'}
                </div>
                <div className="text-xs text-amber-900/90">
                  {pendingOAuthAction === 'switch_replace'
                    ? 'សូមចុចប៊ូតុងខាងស្តាំដើម្បីបើកផ្ទាំងអនុញ្ញាត Google រួចប្រព័ន្ធនឹងលោតឈ្មោះសិស្សរបស់សាលានេះចូល App ដោយស្វ័យប្រវត្តិ។'
                    : 'សូមចុចប៊ូតុងខាងស្តាំដើម្បីបើកផ្ទាំងអនុញ្ញាត Google ដោយផ្ទាល់ (ឬកំណត់ Share ក្នុង Google Sheet ជា «Anyone with the link · Viewer» ដើម្បីទាញដោយមិនបាច់ Popup)។'}
                </div>
              </div>
              <button
                type="button"
                onClick={handleConnectAndRunPending}
                disabled={signingIn}
                className="inline-flex items-center justify-center gap-2 h-9 px-4 text-xs sm:text-sm font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] disabled:opacity-50 cursor-pointer whitespace-nowrap shrink-0"
              >
                {signingIn ? (
                  <Loader2 className="w-4 h-4 animate-spin" />
                ) : (
                  <Link2 className="w-4 h-4" />
                )}
                ភ្ជាប់ Google Sheets & បន្តឥឡូវ
              </button>
            </div>
          )}

          {/* Status & Error Feedback */}
          {errorMsg && (
            <div className="px-3.5 py-2.5 rounded-xl bg-rose-50 border border-rose-200 text-xs sm:text-sm text-rose-800 flex items-center gap-2">
              <AlertCircle className="w-4 h-4 shrink-0 text-rose-600" />
              <span>{errorMsg}</span>
            </div>
          )}

          {statusNotice && !errorMsg && (
            <div className="px-3.5 py-2.5 rounded-xl bg-emerald-50 border border-emerald-200 text-xs sm:text-sm text-emerald-900 flex items-center gap-2">
              <CheckCircle2 className="w-4 h-4 shrink-0 text-emerald-700" />
              <span>{statusNotice}</span>
            </div>
          )}
        </div>

        {/* 4-Metric Summary Strip */}
        <div className="grid grid-cols-2 lg:grid-cols-4 divide-y lg:divide-y-0 divide-x divide-slate-200 border-b border-slate-200">
          <div className="px-5 py-3.5">
            <div className="text-xs font-medium text-slate-500">
              សិស្សក្នុង Tab «{resolvedTabForActiveMonth}»
            </div>
            <div className="mt-1 text-xl font-bold font-numeric tabular-nums text-[#102454]">
              {isPreviewCurrent ? displayedRows.length : '—'}
            </div>
          </div>

          <div className="px-5 py-3.5">
            <div className="text-xs font-medium text-slate-500">សិស្សក្នុង App បច្ចុប្បន្ន</div>
            <div className="mt-1 text-xl font-bold font-numeric tabular-nums text-[#102454]">
              {students.length}
            </div>
          </div>

          <div className="px-5 py-3.5">
            <div className="text-xs font-medium text-slate-500">សិស្សថ្មីមិនទាន់មាន</div>
            <div
              className={`mt-1 text-xl font-bold font-numeric tabular-nums ${
                isPreviewCurrent && newRowsCount > 0 ? 'text-emerald-700' : 'text-slate-700'
              }`}
            >
              {isPreviewCurrent ? newRowsCount : '—'}
            </div>
          </div>

          <div className="px-5 py-3.5">
            <div className="text-xs font-medium text-slate-500">ឈ្មោះលើសក្នុង App</div>
            <div
              className={`mt-1 text-xl font-bold font-numeric tabular-nums ${
                isPreviewCurrent && previewExtraInDbCount > 0 ? 'text-amber-700' : 'text-slate-700'
              }`}
            >
              {isPreviewCurrent ? previewExtraInDbCount : '—'}
            </div>
          </div>
        </div>

        {/* Diagnostic Discrepancy Breakdown (Skipped Sheet Rows / Extra App Students) */}
        {isPreviewCurrent &&
          (previewSkippedRows.length > 0 || previewExtraInDbStudents.length > 0) && (
            <div className="px-5 py-3 sm:px-6 border-b border-slate-200 bg-amber-50/50 space-y-2.5">
              <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
                <div className="text-amber-950 font-medium">
                  {previewSkippedRows.length > 0 && (
                    <span>
                      ជួរក្នុង Sheet ដែលប្រព័ន្ធបានរំលង៖{' '}
                      <strong className="font-numeric tabular-nums">
                        {previewSkippedRows.length}
                      </strong>{' '}
                      ជួរ
                    </span>
                  )}
                  {previewSkippedRows.length > 0 && previewExtraInDbStudents.length > 0 && ' · '}
                  {previewExtraInDbStudents.length > 0 && (
                    <span>
                      សិស្សក្នុង App ដែលគ្មានក្នុង Tab នេះ៖{' '}
                      <strong className="font-numeric tabular-nums">
                        {previewExtraInDbStudents.length}
                      </strong>{' '}
                      នាក់
                    </span>
                  )}
                </div>
                <button
                  type="button"
                  onClick={() => setShowDiscrepancyDetails((prev) => !prev)}
                  className="text-xs font-semibold text-[#142B63] underline hover:text-[#0E204D] cursor-pointer whitespace-nowrap"
                >
                  {showDiscrepancyDetails ? 'លាក់បញ្ជីលម្អិត' : 'មើលជួរដែលខុសគ្នាលម្អិត'}
                </button>
              </div>

              {showDiscrepancyDetails && (
                <div className="grid grid-cols-1 lg:grid-cols-2 gap-3 pt-1">
                  {previewSkippedRows.length > 0 && (
                    <div className="border border-slate-200 bg-white rounded-xl overflow-hidden">
                      <div className="px-3.5 py-2 border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-700">
                        ជួរក្នុង Google Sheet ដែលបានរំលង ({previewSkippedRows.length})
                      </div>
                      <div className="max-h-52 overflow-y-auto divide-y divide-slate-100 text-xs">
                        {previewSkippedRows.map((sk, idx) => (
                          <div
                            key={`${sk.sheetRowNumber}-${idx}`}
                            className="px-3.5 py-2 flex items-center justify-between gap-2"
                          >
                            <div className="min-w-0">
                              <span className="font-numeric tabular-nums text-slate-500 mr-2">
                                ជួរ {sk.sheetRowNumber}
                              </span>
                              <span className="font-medium text-slate-900">{sk.rawName}</span>
                              {sk.rawClass && (
                                <span className="text-slate-500 ml-1.5">({sk.rawClass})</span>
                              )}
                            </div>
                            <span className="text-amber-800 shrink-0">{sk.reason}</span>
                          </div>
                        ))}
                      </div>
                    </div>
                  )}

                  {previewExtraInDbStudents.length > 0 && (
                    <div className="border border-slate-200 bg-white rounded-xl overflow-hidden">
                      <div className="px-3.5 py-2 border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-700">
                        សិស្សក្នុង App ដែលគ្មានក្នុង Tab «{resolvedTabForActiveMonth}» (
                        {previewExtraInDbStudents.length})
                      </div>
                      <div className="max-h-52 overflow-y-auto divide-y divide-slate-100 text-xs">
                        {previewExtraInDbStudents.map((st) => (
                          <div
                            key={st.id}
                            className="px-3.5 py-2 flex items-center justify-between gap-2"
                          >
                            <span className="font-medium text-slate-900 truncate">
                              {st.fullName}
                            </span>
                            <span className="text-slate-600 shrink-0">
                              {formatClassLabel(st.grade, st.section)}
                            </span>
                          </div>
                        ))}
                      </div>
                    </div>
                  )}
                </div>
              )}
            </div>
          )}

        {/* Class Breakdown Strip & Discrepancy Note */}
        {isPreviewCurrent && displayedRows.length > 0 && (
          <div className="px-5 py-3.5 sm:px-6 border-b border-slate-200 space-y-2.5 bg-white">
            <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
              <span className="font-semibold text-slate-700">
                ចំនួនតាមថ្នាក់ ({classSummaryRows.length} ថ្នាក់ · ចុចលើថ្នាក់ដើម្បីច្រោះមើលខាងក្រោម)
              </span>
              {classMismatches.length > 0 ? (
                <span className="text-amber-800 font-medium">
                  មាន {classMismatches.length} ថ្នាក់ចំនួនខុសពី App (ឧ.{' '}
                  {classMismatches
                    .slice(0, 3)
                    .map((m) => `${m.label}: Sheet ${m.sheetCount} / App ${m.appCount}`)
                    .join(' · ')}
                  )
                </span>
              ) : (
                <span className="text-emerald-700 font-medium">
                  ចំនួនគ្រប់ថ្នាក់ក្នុង Sheet ត្រូវគ្នានឹង App ហើយ
                </span>
              )}
            </div>

            <div className="flex flex-wrap gap-1.5">
              <button
                type="button"
                onClick={() => setClassFilter('ALL')}
                className={`h-8 px-2.5 text-xs rounded-lg border cursor-pointer whitespace-nowrap font-numeric ${
                  classFilter === 'ALL'
                    ? 'bg-[#142B63] text-white border-[#142B63] font-semibold'
                    : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                }`}
              >
                គ្រប់ថ្នាក់ ({displayedRows.length})
              </button>
              {classSummaryRows.map((c) => {
                const isActive = classFilter === c.label;
                const differs = c.sheetCount !== c.appCount;
                return (
                  <button
                    key={c.label}
                    type="button"
                    onClick={() => setClassFilter(isActive ? 'ALL' : c.label)}
                    className={`h-8 px-2.5 text-xs rounded-lg border cursor-pointer whitespace-nowrap font-numeric tabular-nums ${
                      isActive
                        ? 'bg-[#142B63] text-white border-[#142B63] font-semibold'
                        : differs
                        ? 'bg-amber-50 text-amber-900 border-amber-300 hover:bg-amber-100/70'
                        : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
                    }`}
                  >
                    {c.label}: {c.sheetCount}
                    {differs ? ` / App ${c.appCount}` : ''}
                  </button>
                );
              })}
            </div>
          </div>
        )}

        {/* Search & Filter Toolbar */}
        {isPreviewCurrent && displayedRows.length > 0 && (
          <div className="px-5 py-3 sm:px-6 border-b border-slate-200 flex flex-col sm:flex-row sm:items-center justify-between gap-3 bg-slate-50/40">
            <div className="relative flex-1 max-w-sm">
              <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="ស្វែងរកឈ្មោះ ឬអត្តលេខសិស្ស..."
                className="w-full h-9 pl-9 pr-3 text-sm bg-white border border-slate-300 rounded-xl focus:outline-none focus:border-[#142B63]"
              />
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <select
                aria-label="ច្រោះតាមស្ថានភាព"
                value={statusFilter}
                onChange={(e) => setStatusFilter(e.target.value as StatusFilter)}
                className="h-9 px-3 text-xs sm:text-sm bg-white border border-slate-300 rounded-xl focus:outline-none focus:border-[#142B63]"
              >
                <option value="all">ទាំងអស់ ({displayedRows.length})</option>
                <option value="new">សិស្សថ្មី ({newRowsCount})</option>
                <option value="existing">
                  មានរួចហើយ ({displayedRows.length - newRowsCount})
                </option>
              </select>

              <span className="text-xs text-slate-500 font-numeric tabular-nums whitespace-nowrap">
                បង្ហាញ {filteredRows.length} / {displayedRows.length} នាក់
                {previewSourceTabs.length > 0 ? ` · Tab: ${previewSourceTabs.join(', ')}` : ''}
              </span>
            </div>
          </div>
        )}

        {/* Loading State */}
        {loadingPreview ? (
          <div className="p-6 space-y-2.5">
            {Array.from({ length: 6 }).map((_, idx) => (
              <div
                key={idx}
                className="h-10 rounded-lg bg-slate-100 animate-pulse"
              />
            ))}
          </div>
        ) : !isPreviewCurrent ? (
          /* Prompt State Before First Pull for Selected Month */
          <div className="px-6 py-12 text-center space-y-3">
            <div className="w-11 h-11 rounded-xl bg-slate-100 border border-slate-200 flex items-center justify-center mx-auto">
              <Users className="w-5 h-5 text-[#142B63]" />
            </div>
            <div className="space-y-1 max-w-md mx-auto">
              <h3 className="text-sm sm:text-base font-bold text-[#102454]">
                ត្រៀមទាញឈ្មោះសិស្សសម្រាប់ «{resolvedMonthOption.label}»
              </h3>
              <p className="text-xs sm:text-sm text-slate-600">
                ប្រព័ន្ធនឹងអានឈ្មោះសិស្សពី Tab «{resolvedTabForActiveMonth}» (ជួរ C17:D និងថ្នាក់ E17:E) មកបង្ហាញក្នុងផ្ទាំងនេះតែម្តង។ សូមចុចប៊ូតុង «ទាញមើលឈ្មោះខែនេះ» ខាងលើ។
              </p>
            </div>
          </div>
        ) : displayedRows.length === 0 ? (
          /* Empty Parsed Result */
          <div className="px-6 py-12 text-center space-y-2">
            <p className="text-sm font-semibold text-slate-700">
              មិនមានឈ្មោះសិស្សក្នុង Tab «{resolvedTabForActiveMonth}» ទេ
            </p>
            <p className="text-xs text-slate-500">
              សូមពិនិត្យមើលឈ្មោះ Tab ខាងលើ ឬចុច «ផ្ទុក Tab ឡើងវិញ» ដើម្បីជ្រើស Tab ដែលមានបញ្ជីឈ្មោះសិស្ស។
            </p>
          </div>
        ) : filteredRows.length === 0 ? (
          <div className="px-6 py-10 text-center text-sm text-slate-500">
            មិនមានសិស្សត្រូវនឹងការស្វែងរក ឬការច្រោះថ្នាក់នេះទេ។
          </div>
        ) : (
          /* High-Density Single-Screen Student Table */
          <div className="overflow-x-auto max-h-[60vh]">
            <table className="w-full text-left border-collapse">
              <thead className="sticky top-0 z-10 bg-slate-50 border-b border-slate-200 text-xs font-semibold text-slate-600">
                <tr>
                  <th className="py-2.5 pl-5 pr-3 whitespace-nowrap w-14">ល.រ</th>
                  <th className="py-2.5 px-3 whitespace-nowrap w-20">ជួរ Sheet</th>
                  <th className="py-2.5 px-3 whitespace-nowrap w-28">អត្តលេខ</th>
                  <th className="py-2.5 px-3 whitespace-nowrap min-w-[180px]">គោត្តនាម និងនាម</th>
                  <th className="py-2.5 px-3 whitespace-nowrap w-20">ភេទ</th>
                  <th className="py-2.5 px-3 whitespace-nowrap w-28">ថ្នាក់ (E17)</th>
                  <th className="py-2.5 pl-3 pr-5 whitespace-nowrap w-32 text-right">ស្ថានភាព</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200/80 text-sm">
                {filteredRows.map((row, idx) => (
                  <tr
                    key={`${row.sheetRowNumber}-${row.fullName}-${idx}`}
                    className="hover:bg-slate-50/80 transition-colors"
                  >
                    <td className="py-2.5 pl-5 pr-3 text-slate-500 font-numeric tabular-nums">
                      {idx + 1}
                    </td>
                    <td className="py-2.5 px-3 text-slate-500 font-numeric tabular-nums">
                      {row.sheetRowNumber}
                    </td>
                    <td className="py-2.5 px-3 text-slate-600 font-numeric tabular-nums">
                      {row.studentCode || '—'}
                    </td>
                    <td className="py-2.5 px-3 font-medium text-slate-900">{row.fullName}</td>
                    <td className="py-2.5 px-3 text-slate-700">{row.gender}</td>
                    <td className="py-2.5 px-3 font-medium text-[#142B63] whitespace-nowrap">
                      {formatClassLabel(row.grade, row.section)}
                    </td>
                    <td className="py-2.5 pl-3 pr-5 text-right whitespace-nowrap font-medium text-xs">
                      {row.isDuplicate ? (
                        <span className="text-slate-500">មានរួចហើយ</span>
                      ) : (
                        <span className="text-emerald-700 font-semibold">សិស្សថ្មី</span>
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </section>
    </div>
  );
}
