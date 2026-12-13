import { useEffect, useMemo, useRef, useState } from 'react';
import {
  BookOpenCheck,
  CalendarDays,
  Check,
  CheckCircle2,
  ClipboardCheck,
  Copy,
  FileSpreadsheet,
  Link2,
  Loader2,
  LogOut,
  Menu,
  Pencil,
  QrCode,
  UserCheck,
  Users,
  X,
} from 'lucide-react';
import { AdminReport } from './components/AdminReport';
import { AuthScreen } from './components/AuthScreen';
import { GoogleSheetsHub } from './components/GoogleSheetsHub';
import { LinkShareCenter } from './components/LinkShareCenter';
import { MonthlySheetStudentsSync } from './components/MonthlySheetStudentsSync';
import { StudentManager } from './components/StudentManager';
import { TeacherAssignmentsManager } from './components/TeacherAssignmentsManager';
import { TeacherQrModal } from './components/TeacherQrCode';
import { TeacherScoreSheet } from './components/TeacherScoreSheet';
import {
  DEFAULT_SCHOOL_LOCATION,
  DEFAULT_SCHOOL_NAME,
  DEFAULT_SCHOOL_SUBTITLE,
  getDefaultSectionForGrade,
  TERMS,
  VALIDATION_LIMITS,
} from './constants/school';
import { useSchoolData } from './hooks/useSchoolData';
import { FIRESTORE_UPGRADE_URL } from './lib/firebase';
import {
  buildTeacherShareUrl,
  copyTextToClipboard,
  parseInitialUrlParams,
} from './lib/links';
import schoolLogoImg from './assets/school-logo.jpg';
import type { AppView, GradeLevel, SubjectId } from './types/school';

const NAV_ITEMS: { id: AppView; label: string; icon: typeof BookOpenCheck }[] = [
  { id: 'scores', label: 'បញ្ចូលពិន្ទុតាមមុខវិជ្ជា', icon: BookOpenCheck },
  { id: 'sheets', label: 'ផ្ទុកក្នុង Google Sheets', icon: FileSpreadsheet },
  { id: 'monthly_sheet', label: 'ទាញសិស្សតាមខែ', icon: CalendarDays },
  { id: 'report', label: 'របាយការណ៍រដ្ឋបាល', icon: ClipboardCheck },
  { id: 'students', label: 'បញ្ជីឈ្មោះសិស្ស', icon: Users },
  { id: 'teachers', label: 'គ្រូបង្រៀនតាមថ្នាក់', icon: UserCheck },
  { id: 'links', label: 'ចែករំលែកលីងគ្រូ & រដ្ឋបាល', icon: Link2 },
];

export default function App() {
  const initialLink = useMemo(() => parseInitialUrlParams(), []);

  const isSharedAppHost =
    typeof window !== 'undefined' && window.location.hostname.startsWith('ais-pre-');

  const [teacherGuestMode, setTeacherGuestMode] = useState<boolean>(
    initialLink.isTargetedLink || (isSharedAppHost && !initialLink.isAdminLink)
  );
  const [guestTeacherName, setGuestTeacherName] = useState<string>(() => {
    try {
      return window.localStorage.getItem('school_guest_teacher_name') ?? '';
    } catch {
      return '';
    }
  });
  const [activeView, setActiveView] = useState<AppView>(() =>
    initialLink.isAdminLink ? initialLink.initialView : 'scores'
  );
  const [selectedSubject, setSelectedSubject] = useState<SubjectId>(initialLink.subject);
  const [selectedGrade, setSelectedGrade] = useState<GradeLevel>(initialLink.grade);
  const [selectedSection, setSelectedSection] = useState<string>(initialLink.section);
  const [selectedTerm, setSelectedTerm] = useState<string>(initialLink.term);
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [headerCopied, setHeaderCopied] = useState(false);
  const [headerQrOpen, setHeaderQrOpen] = useState(false);
  const [shareBaseUrlTick, setShareBaseUrlTick] = useState(0);
  const [appUpdateAvailable, setAppUpdateAvailable] = useState(false);
  const [sheetPullNeedsOAuth, setSheetPullNeedsOAuth] = useState(false);

  // School profile edit modal state
  const [schoolProfileOpen, setSchoolProfileOpen] = useState(false);
  const [draftSchoolName, setDraftSchoolName] = useState('');
  const [draftSchoolLocation, setDraftSchoolLocation] = useState('');
  const [draftSchoolSubtitle, setDraftSchoolSubtitle] = useState('');
  const [draftAdminEmails, setDraftAdminEmails] = useState('');
  const [savingProfile, setSavingProfile] = useState(false);
  const [profileError, setProfileError] = useState<string | null>(null);
  const [profileSavedNotice, setProfileSavedNotice] = useState<string | null>(null);

  const teacherManualTermRef = useRef(false);
  const autoPickedClassRef = useRef(false);
  const autoPulledSheetKeyRef = useRef<string>('');
  const cleaningBogusRef = useRef(false);
  const bogusCleanupAttemptedRef = useRef(false);
  const lastSyncedPortalTermRef = useRef<string | null>(null);
  const lastSyncedPortalRevRef = useRef<number | null>(null);

  const {
    user,
    authReady,
    isAdmin,
    authError,
    signingIn,
    students,
    bogusStudentCount,
    scoresByDocId,
    teacherAssignments,
    teacherAssignmentsByDocId,
    teacherRoster,
    uniqueTeacherNames,
    guestTeacherScope,
    schoolConfig,
    isScoreEntryClosed,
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
  } = useSchoolData(teacherGuestMode, guestTeacherName);

  const activeSchoolName = schoolConfig?.schoolName?.trim() || DEFAULT_SCHOOL_NAME;
  const activeSchoolSubtitle =
    schoolConfig?.schoolSubtitle?.trim() || DEFAULT_SCHOOL_SUBTITLE;
  const activeSchoolLocation =
    schoolConfig?.schoolLocation?.trim() || DEFAULT_SCHOOL_LOCATION;

  useEffect(() => {
    document.title = `ប្រព័ន្ធស្រង់ពិន្ទុ — ${activeSchoolName}`;
  }, [activeSchoolName]);

  useEffect(() => {
    setLiveSyncTerm(selectedTerm);
  }, [selectedTerm, setLiveSyncTerm]);

  useEffect(() => {
    const onBaseUrlChanged = () => setShareBaseUrlTick((t) => t + 1);
    window.addEventListener('hsvr-share-base-url-changed', onBaseUrlChanged);
    return () => window.removeEventListener('hsvr-share-base-url-changed', onBaseUrlChanged);
  }, []);

  const handleChangeGuestTeacherName = (nextName: string) => {
    setGuestTeacherName(nextName);
    try {
      if (nextName.trim()) {
        window.localStorage.setItem('school_guest_teacher_name', nextName);
      } else {
        window.localStorage.removeItem('school_guest_teacher_name');
      }
    } catch {
      // Ignore storage errors
    }
  };

  const hasOnlyBogusStudents = bogusStudentCount > 0 && students.length === 0;

  // Automatically delete any leftover school/summary rows from Firestore while keeping all real students intact
  useEffect(() => {
    if (!user?.emailVerified || !isAdmin || loadingData || bogusStudentCount === 0) return;
    if (cleaningBogusRef.current || bogusCleanupAttemptedRef.current) return;
    cleaningBogusRef.current = true;
    bogusCleanupAttemptedRef.current = true;
    void cleanupBogusStudents()
      .catch(() => {
        // Non-fatal: bogus rows remain hidden from UI
      })
      .finally(() => {
        cleaningBogusRef.current = false;
      });
  }, [bogusStudentCount, cleanupBogusStudents, isAdmin, loadingData, user?.emailVerified]);

  // Automatically pull students from linked Google Sheet on open if roster is empty or only contains bogus summary rows
  useEffect(() => {
    if (!user?.emailVerified || loadingData || !schoolConfig?.spreadsheetId) return;
    const needsPull = students.length === 0 || (isAdmin && hasOnlyBogusStudents);
    if (!needsPull) {
      setSheetPullNeedsOAuth(false);
      return;
    }
    const key = `${schoolConfig.spreadsheetId}__${googleAccessToken ? 'oauth' : 'pub'}__${
      hasOnlyBogusStudents ? 'bogus' : 'empty'
    }`;
    if (autoPulledSheetKeyRef.current === key) return;
    autoPulledSheetKeyRef.current = key;

    let cancelled = false;
    void pullStudentsFromLinkedSheet({
      allowOAuthPrompt: false,
      autoImportNew: true,
    })
      .then((res) => {
        if (cancelled) return;
        setSheetPullNeedsOAuth(res.status === 'needs_oauth');
      })
      .catch(() => {
        // Silent auto-pull failure; user can still click manual pull button
      });

    return () => {
      cancelled = true;
    };
  }, [
    googleAccessToken,
    hasOnlyBogusStudents,
    isAdmin,
    loadingData,
    pullStudentsFromLinkedSheet,
    schoolConfig?.spreadsheetId,
    students.length,
    user?.emailVerified,
  ]);

  // When opening without an explicit class link, jump automatically to the first valid populated class
  useEffect(() => {
    if (classGroups.length === 0) {
      autoPickedClassRef.current = false;
      return;
    }
    if (initialLink.hasExplicitClass) {
      return;
    }
    const hasCurrent = classGroups.some(
      (g) => g.grade === selectedGrade && g.section.toUpperCase() === selectedSection.toUpperCase()
    );
    const currentIsBogusArtifact =
      selectedSection === selectedGrade && /^\d+$/.test(selectedSection);
    if (autoPickedClassRef.current && (hasCurrent || !currentIsBogusArtifact)) {
      return;
    }
    autoPickedClassRef.current = true;
    if (!hasCurrent) {
      const preferredGroup = classGroups[0];
      setSelectedGrade(preferredGroup.grade);
      setSelectedSection(preferredGroup.section);
    }
  }, [classGroups, initialLink.hasExplicitClass, selectedGrade, selectedSection]);

  useEffect(() => {
    if (user?.emailVerified && guestTeacherName) {
      setGuestTeacherName('');
    }
  }, [guestTeacherName, user?.emailVerified]);

  // Automatically sync teacher link's active month/term from schoolConfig
  useEffect(() => {
    if (user?.emailVerified || !teacherGuestMode) return;
    const activeSchoolTerm = schoolConfig?.activeTerm;
    if (!activeSchoolTerm || !TERMS.some((t) => t.id === activeSchoolTerm)) return;

    const shouldAutoSync =
      !initialLink.hasExplicitTerm || schoolConfig?.autoSyncTeacherLink !== false;
    if (!shouldAutoSync) return;

    const currentRev = schoolConfig?.portalRevision ?? 0;
    const portalChanged =
      lastSyncedPortalTermRef.current !== activeSchoolTerm ||
      lastSyncedPortalRevRef.current !== currentRev;

    if (!teacherManualTermRef.current || portalChanged) {
      setSelectedTerm(activeSchoolTerm);
      teacherManualTermRef.current = false;
      lastSyncedPortalTermRef.current = activeSchoolTerm;
      lastSyncedPortalRevRef.current = currentRev;
    }
  }, [
    initialLink.hasExplicitTerm,
    schoolConfig?.activeTerm,
    schoolConfig?.autoSyncTeacherLink,
    schoolConfig?.portalRevision,
    teacherGuestMode,
    user?.emailVerified,
  ]);

  // Detect newly deployed app updates automatically so teachers with saved links never need a new URL
  useEffect(() => {
    const localBuildId = (import.meta.env.VITE_APP_BUILD_ID ?? '').trim();
    if (!localBuildId) return;

    let cancelled = false;
    const checkVersion = async () => {
      try {
        const res = await fetch('/api/app-version', { cache: 'no-store' });
        if (!res.ok || cancelled) return;
        const json = (await res.json()) as { buildId?: string };
        const remoteBuildId = (json.buildId ?? '').trim();
        if (!remoteBuildId || remoteBuildId === localBuildId) return;

        setAppUpdateAvailable(true);
        // If guest teacher has not entered a sheet session yet, seamlessly reload once to latest build
        if (
          !user?.emailVerified &&
          teacherGuestMode &&
          !guestTeacherName.trim() &&
          typeof window !== 'undefined'
        ) {
          const reloadKey = 'hsvr_auto_reloaded_build';
          if (window.sessionStorage.getItem(reloadKey) !== remoteBuildId) {
            window.sessionStorage.setItem(reloadKey, remoteBuildId);
            window.location.reload();
          }
        }
      } catch {
        // Ignore transient network errors
      }
    };

    void checkVersion();
    const intervalId = window.setInterval(() => {
      if (document.visibilityState === 'visible') {
        void checkVersion();
      }
    }, 120_000);

    const handleVisible = () => {
      if (document.visibilityState === 'visible') {
        void checkVersion();
      }
    };
    window.addEventListener('focus', handleVisible);
    document.addEventListener('visibilitychange', handleVisible);

    return () => {
      cancelled = true;
      window.clearInterval(intervalId);
      window.removeEventListener('focus', handleVisible);
      document.removeEventListener('visibilitychange', handleVisible);
    };
  }, [
    guestTeacherName,
    schoolConfig?.portalRevision,
    teacherGuestMode,
    user?.emailVerified,
  ]);


  if (!authReady) {
    return (
      <div className="min-h-screen bg-[#F4F6FA] flex items-center justify-center p-6">
        <div className="text-center space-y-3">
          <div className="w-12 h-12 mx-auto rounded-xl bg-[#102454] border border-[#C89B2B]/60 overflow-hidden shadow-xs">
            <img
              src={schoolLogoImg}
              alt={activeSchoolName}
              className="w-full h-full object-cover object-center block"
            />
          </div>
          <p className="text-sm font-medium text-slate-600">កំពុងដំណើរការប្រព័ន្ធ...</p>
        </div>
      </div>
    );
  }

  const handleChangeGrade = (nextGrade: GradeLevel) => {
    setSelectedGrade(nextGrade);
    const existingForGrade = availableSectionsByGrade.get(nextGrade);
    const firstExisting = existingForGrade ? Array.from(existingForGrade).sort((a, b) => a.localeCompare(b, 'en'))[0] : undefined;
    setSelectedSection((prev) =>
      existingForGrade && existingForGrade.size > 0
        ? existingForGrade.has(prev)
          ? prev
          : (firstExisting ?? prev)
        : getDefaultSectionForGrade(nextGrade, prev)
    );
  };

  const handleGuestSubjectChange = (nextSubject: SubjectId) => {
    setSelectedSubject(nextSubject);
  };

  const handleGuestGradeChange = (nextGrade: GradeLevel) => {
    handleChangeGrade(nextGrade);
  };

  const handleGuestSectionChange = (nextSection: string) => {
    setSelectedSection(nextSection);
  };

  const handleSelectSubjectGradeSection = (params: {
    subject: SubjectId;
    grade: GradeLevel;
    section: string;
  }) => {
    setSelectedSubject(params.subject);
    setSelectedGrade(params.grade);
    setSelectedSection(params.section);
  };

  const handleGuestTermChange = (nextTerm: string) => {
    teacherManualTermRef.current = true;
    setSelectedTerm(nextTerm);
  };

  if (!user || !user.emailVerified) {
    if (teacherGuestMode) {
      return (
        <div className="min-h-[100dvh] w-full bg-[#F4F6FA] flex flex-col pt-safe pb-safe px-safe">
          <header className="sticky top-0 z-20 min-h-14 py-2 bg-[#102454] border-b-2 border-[#C89B2B]/70 px-3.5 sm:px-6 flex items-center justify-between gap-3 text-white shadow-xs">
            <div className="flex items-center gap-2.5 min-w-0">
              <div className="w-9 h-9 rounded-xl bg-[#102454] border border-[#C89B2B]/60 overflow-hidden shrink-0">
                <img
                  src={schoolLogoImg}
                  alt={activeSchoolName}
                  className="w-full h-full object-cover object-center block"
                />
              </div>
              <div className="min-w-0">
                <h1 className="font-khmer-heading text-[15px] sm:text-lg font-bold text-white truncate">
                  {activeSchoolName}
                </h1>
                <p className="font-khmer text-xs sm:text-sm font-medium text-emerald-300 truncate">
                  {isScoreEntryClosed
                    ? 'ការបញ្ចូលពិន្ទុត្រូវបានបិទជាបណ្តោះអាសន្ន'
                    : guestTeacherName
                    ? `បង្រៀនដោយ៖ ${guestTeacherName} · រក្សាទុកស្វ័យប្រវត្តិ`
                    : 'បញ្ចូលពិន្ទុតាមមុខវិជ្ជា · រក្សាទុកស្វ័យប្រវត្តិ'}
                </p>
              </div>
            </div>
            {!initialLink.isTargetedLink && (
              <button
                type="button"
                onClick={signInWithGoogle}
                disabled={signingIn}
                className="shrink-0 h-9 px-3 text-xs font-medium text-slate-200 hover:text-white bg-white/10 hover:bg-white/15 border border-white/15 rounded-xl transition-colors cursor-pointer whitespace-nowrap"
              >
                {signingIn ? 'កំពុងភ្ជាប់...' : 'រដ្ឋបាល'}
              </button>
            )}
          </header>

          <main className="flex-1 w-full px-0 sm:px-6 py-2 sm:py-6 max-w-[1440px] mx-auto">
            {dataError && (
              <div className="mb-6 p-4 rounded-xl bg-rose-50 border border-rose-200 text-xs text-rose-800 space-y-1.5">
                <div>{dataError}</div>
                {dataError.includes('Firestore') && (
                  <div>
                    <a
                      href={FIRESTORE_UPGRADE_URL}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="font-semibold underline text-rose-900 hover:text-rose-950"
                    >
                      ពិនិត្យកូតា និងគម្រោង Firestore ក្នុង Firebase Console
                    </a>
                  </div>
                )}
              </div>
            )}

            <TeacherScoreSheet
              students={students}
              classGroups={classGroups}
              scoresByDocId={scoresByDocId}
              teacherAssignmentsByDocId={teacherAssignmentsByDocId}
              uniqueTeacherNames={uniqueTeacherNames}
              teacherRoster={teacherRoster}
              selectedGuestTeacher={guestTeacherName}
              onChangeGuestTeacher={handleChangeGuestTeacherName}
              guestTeacherScope={guestTeacherScope}
              onSelectSubjectGradeSection={handleSelectSubjectGradeSection}
              availableSectionsByGrade={availableSectionsByGrade}
              selectedSubject={selectedSubject}
              selectedGrade={selectedGrade}
              selectedSection={selectedSection}
              selectedTerm={selectedTerm}
              onChangeSubject={handleGuestSubjectChange}
              onChangeGrade={handleGuestGradeChange}
              onChangeSection={handleGuestSectionChange}
              onChangeTerm={handleGuestTermChange}
              onSaveScore={saveScore}
              onClearScoresBatch={clearScoresBatch}
              onSaveTeacherAssignment={saveTeacherAssignment}
              onAddStudent={addStudent}
              schoolConfig={null}
              schoolName={activeSchoolName}
              disabledSubjectsByGrade={schoolConfig?.disabledSubjectsByGrade}
              isScoreEntryClosed={isScoreEntryClosed}
              scoreEntryDeadlineAt={
                schoolConfig?.scoreEntryAutoLockEnabled ? schoolConfig?.scoreEntryDeadlineAt : undefined
              }
              googleAccessToken={null}
              liveSyncState={liveSyncState}
              signingIn={signingIn}
              onConnectGoogleSheets={connectGoogleSheets}
              onClearGoogleToken={clearGoogleToken}
              onRecordSheetSync={recordSheetSync}
              isGuestTeacherMode
              teacherPortalNotice={schoolConfig?.teacherPortalNotice}
              portalActiveTerm={schoolConfig?.activeTerm}
              autoSyncTeacherLink={schoolConfig?.autoSyncTeacherLink !== false}
              appUpdateAvailable={appUpdateAvailable}
              onRefreshApp={() => window.location.reload()}
              loading={loadingData}
            />
          </main>
        </div>
      );
    }

    return (
      <AuthScreen
        initialLink={initialLink}
        signingIn={signingIn}
        authError={authError}
        onSignIn={signInWithGoogle}
        onEnterTeacherMode={() => setTeacherGuestMode(true)}
      />
    );
  }

  const activeNav = NAV_ITEMS.find((item) => item.id === activeView) ?? NAV_ITEMS[0];

  const handleQuickCopyLink = async () => {
    const url = buildTeacherShareUrl({
      autoTerm: true,
    });
    const ok = await copyTextToClipboard(url);
    if (ok) {
      setHeaderCopied(true);
      setTimeout(() => setHeaderCopied(false), 2000);
    }
  };

  const handleJumpToScoreSheet = (params: {
    subject: SubjectId;
    grade: GradeLevel;
    section: string;
    term: string;
  }) => {
    setSelectedSubject(params.subject);
    setSelectedGrade(params.grade);
    setSelectedSection(getDefaultSectionForGrade(params.grade, params.section));
    setSelectedTerm(params.term);
    setActiveView('scores');
  };

  const sidebarContent = (
    <div className="flex flex-col h-full bg-[#102454] text-white border-r border-[#0B193D]">
      <div className="h-[3px] w-full bg-gradient-to-r from-[#C89B2B] via-[#E9C46A] to-[#C89B2B] shrink-0" />
      <div className="h-16 px-4 flex items-center justify-between border-b border-white/10 shrink-0">
        <div className="flex items-center gap-2.5 min-w-0">
          <div className="w-9 h-9 rounded-xl bg-[#102454] border border-[#C89B2B]/65 overflow-hidden shrink-0">
            <img
              src={schoolLogoImg}
              alt={activeSchoolName}
              className="w-full h-full object-cover object-center block"
            />
          </div>
          <span className="font-khmer-heading text-[15px] font-bold text-white truncate">
            {activeSchoolName}
          </span>
        </div>
        <button
          type="button"
          onClick={() => setMobileMenuOpen(false)}
          className="lg:hidden p-1.5 text-slate-300 hover:text-white rounded-lg hover:bg-white/10 cursor-pointer"
          aria-label="បិទម៉ឺនុយ"
        >
          <X className="w-5 h-5" />
        </button>
      </div>

      <nav className="flex-1 p-3 space-y-1 overflow-y-auto" aria-label="ម៉ឺនុយចម្បង">
        {NAV_ITEMS.map((item) => {
          const Icon = item.icon;
          const isActive = activeView === item.id;
          return (
            <button
              key={item.id}
              type="button"
              onClick={() => {
                setActiveView(item.id);
                setMobileMenuOpen(false);
              }}
              className={`w-full flex items-center gap-3 px-3.5 py-2.5 text-[14px] sm:text-[15px] rounded-xl transition-all cursor-pointer text-left whitespace-nowrap ${
                isActive
                  ? 'bg-white text-[#102454] font-semibold shadow-sm'
                  : 'text-slate-200 font-medium hover:bg-white/10 hover:text-white'
              }`}
            >
              <Icon
                className={`w-4 h-4 shrink-0 ${
                  isActive ? 'text-[#142B63]' : 'text-slate-300'
                }`}
              />
              <span className="truncate">{item.label}</span>
            </button>
          );
        })}
      </nav>

      <div className="p-4 border-t border-white/10 bg-[#0B1B42]/70 space-y-3 shrink-0">
        <div className="min-w-0 space-y-0.5">
          <div className="text-xs font-semibold text-white truncate">
            {user.displayName || user.email}
          </div>
          <div className="text-xs font-medium text-[#FDE68A]/90">
            {isAdmin ? 'រដ្ឋបាលសាលារៀន' : 'គ្រូមុខវិជ្ជា'}
          </div>
        </div>
        <button
          type="button"
          onClick={logout}
          className="w-full inline-flex items-center justify-center gap-2 h-9 px-3 text-xs font-medium text-slate-100 bg-white/10 border border-white/15 rounded-xl hover:bg-white/18 transition-colors cursor-pointer whitespace-nowrap"
        >
          <LogOut className="w-3.5 h-3.5" />
          ចាកចេញពីគណនី
        </button>
      </div>
    </div>
  );

  return (
    <div className="min-h-[100dvh] w-full bg-[#F4F6FA] flex pt-safe pb-safe px-safe">
      {/* Desktop Sidebar */}
      <aside className="hidden lg:block w-66 shrink-0 sticky top-0 h-screen">
        {sidebarContent}
      </aside>

      {/* Mobile Drawer */}
      {mobileMenuOpen && (
        <div className="fixed inset-0 z-50 lg:hidden flex">
          <div className="w-68 max-w-[82vw] h-full shadow-2xl">{sidebarContent}</div>
          <div
            className="flex-1 bg-slate-900/50 backdrop-blur-[2px]"
            onClick={() => setMobileMenuOpen(false)}
          />
        </div>
      )}

      {/* Main Content Area */}
      <div className="flex-1 min-w-0 flex flex-col">
        <header className="sticky top-0 z-20 h-16 bg-white/95 backdrop-blur-sm border-b border-slate-200/80 px-4 sm:px-6 flex items-center justify-between gap-4">
          <div className="flex items-center gap-3 min-w-0">
            <button
              type="button"
              onClick={() => setMobileMenuOpen(true)}
              className="lg:hidden p-2 -ml-2 text-slate-600 hover:text-[#102454] rounded-lg hover:bg-slate-100 cursor-pointer"
              aria-label="បើកម៉ឺនុយ"
            >
              <Menu className="w-5 h-5" />
            </button>
            <div className="flex items-center gap-2 text-base min-w-0">
              <span className="text-slate-500 hidden sm:inline whitespace-nowrap shrink-0 text-sm">
                {activeSchoolName}
              </span>
              <span className="text-slate-300 hidden sm:inline" aria-hidden="true">
                /
              </span>
              <h1 className="font-khmer-heading font-bold text-[#102454] truncate">
                {activeNav.label}
              </h1>
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => setHeaderQrOpen(true)}
              className="inline-flex items-center gap-1.5 h-10 px-3 text-sm font-semibold text-[#142B63] bg-white border border-slate-300 rounded-xl hover:bg-slate-50 shadow-xs transition-colors cursor-pointer whitespace-nowrap"
              title="បង្ហាញ QR Code សម្រាប់ផ្ញើគ្រូ"
            >
              <QrCode className="w-4 h-4" />
              <span className="hidden sm:inline">QR ផ្ញើគ្រូ</span>
            </button>

            <button
              type="button"
              onClick={handleQuickCopyLink}
              className="inline-flex items-center gap-2 h-10 px-4 text-sm font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] shadow-xs transition-colors cursor-pointer whitespace-nowrap"
            >
              {headerCopied ? (
                <>
                  <Check className="w-4 h-4 text-[#FDE68A]" />
                  បានចម្លងលីង
                </>
              ) : (
                <>
                  <Copy className="w-4 h-4 text-[#FDE68A]" />
                  ចម្លងលីងផ្ញើគ្រូ
                </>
              )}
            </button>
          </div>
        </header>

        <main className="flex-1 px-0 py-2.5 sm:p-6 max-w-[1440px] w-full mx-auto">
          <section className="mx-2.5 sm:mx-0 mb-4 sm:mb-6 surface-card rounded-2xl overflow-hidden px-5 py-4 sm:px-6 sm:py-5 flex flex-col md:flex-row md:items-center justify-between gap-4">
            <div className="space-y-1 min-w-0">
              <div className="text-xs font-semibold text-amber-700 truncate">
                {activeSchoolLocation}
              </div>
              <div className="flex flex-wrap items-center gap-2.5">
                <h2 className="font-khmer-heading text-lg sm:text-xl font-bold text-[#102454]">
                  {activeSchoolName}
                </h2>
                <button
                  type="button"
                  onClick={() => {
                    setDraftSchoolName(activeSchoolName);
                    setDraftSchoolLocation(activeSchoolLocation);
                    setDraftSchoolSubtitle(activeSchoolSubtitle);
                    setDraftAdminEmails((schoolConfig?.adminEmails ?? []).join(', '));
                    setProfileError(null);
                    setProfileSavedNotice(null);
                    setSchoolProfileOpen(true);
                  }}
                  className="inline-flex items-center gap-1 h-7 px-2.5 text-xs font-semibold text-[#142B63] bg-slate-100 border border-slate-200 rounded-lg hover:bg-slate-200/80 transition-colors cursor-pointer whitespace-nowrap"
                >
                  <Pencil className="w-3 h-3" />
                  ប្តូរឈ្មោះសាលា
                </button>
              </div>
              <p className="text-xs sm:text-sm text-slate-600">{activeSchoolSubtitle}</p>
            </div>

            <div className="flex items-center gap-5 pt-3 md:pt-0 border-t md:border-t-0 md:border-l border-slate-200/80 md:pl-6 shrink-0">
              <div>
                <div className="text-[11px] font-medium text-slate-500">សិស្សសរុប</div>
                <div className="text-lg sm:text-xl font-bold font-numeric text-[#102454]">
                  {students.length}
                </div>
              </div>
              <div className="h-8 w-px bg-slate-200/80" aria-hidden="true" />
              <div>
                <div className="text-[11px] font-medium text-slate-500">ថ្នាក់រៀន</div>
                <div className="text-lg sm:text-xl font-bold font-numeric text-[#102454]">
                  {classGroups.length}
                </div>
              </div>
              <div className="h-8 w-px bg-slate-200/80" aria-hidden="true" />
              <div>
                <div className="text-[11px] font-medium text-slate-500">ស្ថានភាពបញ្ចូលពិន្ទុ</div>
                <div
                  className={`text-sm sm:text-base font-bold ${
                    isScoreEntryClosed ? 'text-rose-700' : 'text-emerald-700'
                  }`}
                >
                  {isScoreEntryClosed ? 'បានបិទ' : 'កំពុងបើក'}
                </div>
              </div>
            </div>
          </section>

          {initialLink.isAdminLink && !isAdmin && !loadingData && (
            <div className="mb-4 mx-2.5 sm:mx-0 p-4 rounded-2xl bg-amber-50 border border-amber-200 text-xs text-amber-900 leading-relaxed">
              គណនី <span className="font-mono font-semibold">{user.email}</span> មិនទាន់ស្ថិតក្នុងបញ្ជីអ៊ីមែលរដ្ឋបាលសាលាទេ — សូមស្នើឱ្យអ្នកគ្រប់គ្រងសាលាចម្បងបន្ថែមអ៊ីមែលរបស់អ្នកក្នុងផ្នែក «ចែករំលែកលីងគ្រូ &amp; រដ្ឋបាល» ឬ «ព័ត៌មានសាលារៀន» ដើម្បីទទួលសិទ្ធិជារដ្ឋបាលពេញលេញ។
            </div>
          )}

          {profileSavedNotice && (
            <div className="mb-4 mx-2.5 sm:mx-0 px-4 py-3 rounded-2xl bg-emerald-50 border border-emerald-200 flex items-center justify-between gap-3 text-xs text-emerald-800">
              <div className="flex items-center gap-2">
                <CheckCircle2 className="w-4 h-4 shrink-0 text-emerald-600" />
                <span>{profileSavedNotice}</span>
              </div>
              <button
                type="button"
                onClick={() => setProfileSavedNotice(null)}
                className="p-1 text-emerald-700 hover:text-emerald-950 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
          )}

          {dataError && (
            <div className="mb-6 mx-2.5 sm:mx-0 p-4 rounded-2xl bg-rose-50 border border-rose-200 text-xs text-rose-800 space-y-1.5">
              <div>{dataError}</div>
              {dataError.includes('Firestore') && (
                <div>
                  <a
                    href={FIRESTORE_UPGRADE_URL}
                    target="_blank"
                    rel="noopener noreferrer"
                    className="font-semibold underline text-rose-900 hover:text-rose-950"
                  >
                    ពិនិត្យកូតា និងគម្រោង Firestore ក្នុង Firebase Console
                  </a>
                </div>
              )}
            </div>
          )}

          {activeView === 'scores' && (
            <TeacherScoreSheet
              students={students}
              classGroups={classGroups}
              scoresByDocId={scoresByDocId}
              teacherAssignmentsByDocId={teacherAssignmentsByDocId}
              uniqueTeacherNames={uniqueTeacherNames}
              teacherRoster={teacherRoster}
              availableSectionsByGrade={availableSectionsByGrade}
              selectedSubject={selectedSubject}
              selectedGrade={selectedGrade}
              selectedSection={selectedSection}
              selectedTerm={selectedTerm}
              onChangeSubject={setSelectedSubject}
              onChangeGrade={handleChangeGrade}
              onChangeSection={setSelectedSection}
              onChangeTerm={setSelectedTerm}
              onSelectSubjectGradeSection={handleSelectSubjectGradeSection}
              onSaveScore={saveScore}
              onClearScoresBatch={clearScoresBatch}
              onSaveTeacherAssignment={saveTeacherAssignment}
              onAddStudent={addStudent}
              onOpenStudentsTab={() => setActiveView('students')}
              onOpenSheetsTab={() => setActiveView('sheets')}
              onPullStudentsFromLinkedSheet={async (opts) => {
                const res = await pullStudentsFromLinkedSheet({
                  allowOAuthPrompt: true,
                  autoImportNew: true,
                  reconcileExactWithSheet: opts?.reconcileExactWithSheet,
                  replaceAllExisting: opts?.replaceAllExisting,
                });
                if (res.status !== 'needs_oauth') {
                  setSheetPullNeedsOAuth(false);
                }
                return res;
              }}
              onDeleteAllStudents={isAdmin ? deleteAllStudents : undefined}
              needsSheetOAuthBanner={sheetPullNeedsOAuth || (isAdmin && hasOnlyBogusStudents)}
              onOpenScoreControlSettings={isAdmin ? () => setActiveView('report') : undefined}
              schoolConfig={schoolConfig}
              schoolName={activeSchoolName}
              disabledSubjectsByGrade={schoolConfig?.disabledSubjectsByGrade}
              isScoreEntryClosed={isScoreEntryClosed}
              scoreEntryDeadlineAt={
                schoolConfig?.scoreEntryAutoLockEnabled ? schoolConfig?.scoreEntryDeadlineAt : undefined
              }
              isAdmin={isAdmin}
              googleAccessToken={googleAccessToken}
              liveSyncState={liveSyncState}
              signingIn={signingIn}
              onConnectGoogleSheets={connectGoogleSheets}
              onClearGoogleToken={clearGoogleToken}
              onTriggerLiveSyncAll={triggerLiveSyncAll}
              onRecordSheetSync={recordSheetSync}
              loading={loadingData}
            />
          )}

          {activeView === 'sheets' && (
            <GoogleSheetsHub
              students={students}
              classGroups={classGroups}
              scoresByDocId={scoresByDocId}
              teacherAssignmentsByDocId={teacherAssignmentsByDocId}
              totalStudents={students.length}
              selectedTerm={selectedTerm}
              onChangeTerm={setSelectedTerm}
              schoolConfig={schoolConfig}
              googleAccessToken={googleAccessToken}
              liveSyncState={liveSyncState}
              isAdmin={isAdmin}
              signingIn={signingIn}
              onConnectGoogleSheets={connectGoogleSheets}
              onClearGoogleToken={clearGoogleToken}
              onSaveSchoolSpreadsheet={saveSchoolSpreadsheet}
              onSaveSheetTabMapping={saveSheetTabMapping}
              onImportStudents={importStudentsBatch}
              onDeleteAllStudents={isAdmin ? deleteAllStudents : undefined}
              onPullStudentsFromLinkedSheet={pullStudentsFromLinkedSheet}
              onSaveLiveSyncSettings={saveLiveSyncSettings}
              onTriggerLiveSyncAll={triggerLiveSyncAll}
              onRecordSheetSync={recordSheetSync}
            />
          )}

          {activeView === 'monthly_sheet' && (
            <MonthlySheetStudentsSync
              students={students}
              selectedTerm={selectedTerm}
              onChangeTerm={setSelectedTerm}
              schoolConfig={schoolConfig}
              googleAccessToken={googleAccessToken}
              isAdmin={isAdmin}
              signingIn={signingIn}
              onConnectGoogleSheets={connectGoogleSheets}
              onClearGoogleToken={clearGoogleToken}
              onSaveSchoolSpreadsheet={saveSchoolSpreadsheet}
              onSaveSheetTabMapping={saveSheetTabMapping}
              onImportStudents={importStudentsBatch}
              onPullStudentsFromLinkedSheet={pullStudentsFromLinkedSheet}
              onOpenSheetsTab={() => setActiveView('sheets')}
            />
          )}

          {activeView === 'report' && (
            <AdminReport
              classGroups={classGroups}
              scoresByDocId={scoresByDocId}
              teacherAssignmentsByDocId={teacherAssignmentsByDocId}
              disabledSubjectsByGrade={schoolConfig?.disabledSubjectsByGrade}
              schoolConfig={schoolConfig}
              isScoreEntryClosed={isScoreEntryClosed}
              telegramStatus={telegramStatus}
              totalStudents={students.length}
              selectedTerm={selectedTerm}
              isAdmin={isAdmin}
              onChangeTerm={setSelectedTerm}
              onJumpToScoreSheet={handleJumpToScoreSheet}
              onSaveDisabledSubjectsByGrade={saveDisabledSubjectsByGrade}
              onSaveScoreEntryControl={saveScoreEntryControl}
              onSaveTelegramSchedule={saveTelegramSchedule}
              onSendTelegramReport={sendTelegramIncompleteReport}
              onRefreshTelegramStatus={refreshTelegramStatus}
              loading={loadingData}
            />
          )}

          {activeView === 'students' && (
            <StudentManager
              students={students}
              schoolName={activeSchoolName}
              isAdmin={isAdmin}
              loading={loadingData}
              onAddStudent={addStudent}
              onUpdateStudent={updateStudent}
              onDeleteStudent={deleteStudent}
              onDeleteAllStudents={deleteAllStudents}
              onImportStudents={importStudentsBatch}
              onOpenSheetsTab={() => setActiveView('sheets')}
            />
          )}

          {activeView === 'teachers' && (
            <TeacherAssignmentsManager
              classGroups={classGroups}
              availableSectionsByGrade={availableSectionsByGrade}
              teacherAssignments={teacherAssignments}
              teacherAssignmentsByDocId={teacherAssignmentsByDocId}
              uniqueTeacherNames={uniqueTeacherNames}
              teacherRoster={teacherRoster}
              selectedTerm={selectedTerm}
              schoolName={activeSchoolName}
              onSaveAssignment={saveTeacherAssignment}
              loading={loadingData}
            />
          )}

          {activeView === 'links' && (
            <LinkShareCenter
              availableSectionsByGrade={availableSectionsByGrade}
              teacherAssignmentsByDocId={teacherAssignmentsByDocId}
              schoolConfig={schoolConfig}
              isAdmin={isAdmin}
              currentUserEmail={user.email ?? ''}
              selectedTerm={selectedTerm}
              onChangeTerm={setSelectedTerm}
              onSaveTeacherPortalSettings={saveTeacherPortalSettings}
              onSaveAdminEmails={
                isAdmin
                  ? async (adminEmails) => {
                      await saveSchoolProfile({
                        schoolName: activeSchoolName,
                        schoolLocation: activeSchoolLocation,
                        schoolSubtitle: activeSchoolSubtitle,
                        adminEmails,
                      });
                    }
                  : undefined
              }
            />
          )}
        </main>
      </div>

      {/* School Profile Edit Modal */}
      {schoolProfileOpen && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/55 backdrop-blur-[2px] flex items-center justify-center p-4"
          role="dialog"
          aria-modal="true"
          aria-labelledby="school-profile-modal-title"
        >
          <div className="bg-white border border-slate-200 rounded-2xl shadow-2xl w-full max-w-lg overflow-hidden">
            <div className="px-6 py-4 bg-[#102454] border-b-2 border-[#C89B2B]/65 text-white flex items-center justify-between">
              <h3
                id="school-profile-modal-title"
                className="font-khmer-heading text-base font-bold text-white"
              >
                កំណត់ឈ្មោះ និងព័ត៌មានសាលារៀន
              </h3>
              <button
                type="button"
                disabled={savingProfile}
                onClick={() => setSchoolProfileOpen(false)}
                className="p-1.5 text-slate-300 hover:text-white rounded-lg hover:bg-white/10 cursor-pointer"
                aria-label="បិទ"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <form
              onSubmit={async (e) => {
                e.preventDefault();
                if (!draftSchoolName.trim()) {
                  setProfileError('សូមបញ្ចូលឈ្មោះសាលារៀន។');
                  return;
                }
                setSavingProfile(true);
                setProfileError(null);
                try {
                  const parsedAdmins = draftAdminEmails
                    .split(/[\s,;]+/)
                    .map((s) => s.trim())
                    .filter(Boolean);
                  await saveSchoolProfile({
                    schoolName: draftSchoolName,
                    schoolLocation: draftSchoolLocation,
                    schoolSubtitle: draftSchoolSubtitle,
                    adminEmails: isAdmin ? parsedAdmins : undefined,
                  });
                  setSchoolProfileOpen(false);
                  setProfileSavedNotice(
                    `បានប្តូរឈ្មោះសាលារៀនទៅ «${draftSchoolName.trim()}» រួចរាល់។`
                  );
                } catch (err) {
                  setProfileError(
                    err instanceof Error ? err.message : 'មិនអាចរក្សាទុកព័ត៌មានសាលាបានទេ។'
                  );
                } finally {
                  setSavingProfile(false);
                }
              }}
              className="p-6 space-y-4"
            >
              {profileError && (
                <div className="p-3 rounded-xl bg-rose-50 border border-rose-200 text-xs text-rose-800">
                  {profileError}
                </div>
              )}

              <div className="space-y-1.5">
                <label className="block text-xs font-semibold text-slate-800">
                  ឈ្មោះសាលារៀន <span className="text-rose-600">*</span>
                </label>
                <input
                  type="text"
                  required
                  autoFocus
                  maxLength={VALIDATION_LIMITS.schoolNameMax}
                  value={draftSchoolName}
                  onChange={(e) => setDraftSchoolName(e.target.value)}
                  placeholder="ឧ. វិទ្យាល័យ ..."
                  className="w-full h-10 px-3 text-sm bg-white border border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-[#142B63]/20 focus:border-[#142B63]"
                />
              </div>

              <div className="space-y-1.5">
                <label className="block text-xs font-semibold text-slate-800">
                  ទីតាំង ឬក្រសួង / មន្ទីរអប់រំ
                </label>
                <input
                  type="text"
                  maxLength={VALIDATION_LIMITS.schoolLocationMax}
                  value={draftSchoolLocation}
                  onChange={(e) => setDraftSchoolLocation(e.target.value)}
                  placeholder="ឧ. ខេត្ត / រាជធានី ..."
                  className="w-full h-10 px-3 text-sm bg-white border border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-[#142B63]/20 focus:border-[#142B63]"
                />
              </div>

              <div className="space-y-1.5">
                <label className="block text-xs font-semibold text-slate-800">
                  ចំណងជើងរង / បរិយាយខ្លី
                </label>
                <input
                  type="text"
                  maxLength={VALIDATION_LIMITS.schoolSubtitleMax}
                  value={draftSchoolSubtitle}
                  onChange={(e) => setDraftSchoolSubtitle(e.target.value)}
                  placeholder="ប្រព័ន្ធស្រង់ពិន្ទុតាមមុខវិជ្ជា និងរបាយការណ៍រដ្ឋបាល"
                  className="w-full h-10 px-3 text-sm bg-white border border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-[#142B63]/20 focus:border-[#142B63]"
                />
              </div>

              {isAdmin && (
                <div className="space-y-1.5">
                  <label className="block text-xs font-semibold text-slate-800">
                    អ៊ីមែលរដ្ឋបាលបន្ថែម (ដក់ឃ្លា ឬក្បៀស)
                  </label>
                  <input
                    type="text"
                    value={draftAdminEmails}
                    onChange={(e) => setDraftAdminEmails(e.target.value)}
                    placeholder="admin1@gmail.com, admin2@gmail.com"
                    className="w-full h-10 px-3 text-xs font-mono bg-white border border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-[#142B63]/20 focus:border-[#142B63]"
                  />
                  <p className="text-[11px] text-slate-500">
                    គណនី Google Email ដែលមានឈ្មោះនៅទីនេះ នឹងមានសិទ្ធិជារដ្ឋបាលពេញលេញ (លុបសិស្សទាំងអស់, ចាក់សោពិន្ទុ, Telegram)។
                  </p>
                </div>
              )}

              <div className="pt-3 border-t border-slate-100 flex items-center justify-end gap-2.5">
                <button
                  type="button"
                  disabled={savingProfile}
                  onClick={() => setSchoolProfileOpen(false)}
                  className="h-10 px-4 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 cursor-pointer"
                >
                  បោះបង់
                </button>
                <button
                  type="submit"
                  disabled={savingProfile}
                  className="inline-flex items-center gap-1.5 h-10 px-5 text-xs font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] disabled:opacity-60 cursor-pointer"
                >
                  {savingProfile && <Loader2 className="w-3.5 h-3.5 animate-spin" />}
                  រក្សាទុកឈ្មោះសាលា
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      <TeacherQrModal
        open={headerQrOpen}
        url={(() => {
          void shareBaseUrlTick;
          return buildTeacherShareUrl({ autoTerm: true });
        })()}
        schoolName={activeSchoolName}
        title="QR Code អចិន្ត្រៃយ៍សម្រាប់គ្រូបង្រៀន"
        subtitle="ស្កេនដើម្បីបើកប្រព័ន្ធបញ្ចូលពិន្ទុ (ប្តូរខែ និងមុខងារថ្មីស្វ័យប្រវត្តិ)"
        fileName="Teacher-Portal-QR.png"
        onClose={() => setHeaderQrOpen(false)}
      />
    </div>
  );
}
