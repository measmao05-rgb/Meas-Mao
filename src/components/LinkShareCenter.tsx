import { useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  Check,
  CheckCircle2,
  Copy,
  ExternalLink,
  Link2,
  Loader2,
  Megaphone,
  MessageSquareText,
  QrCode,
  RefreshCw,
  ShieldCheck,
  Trash2,
  UserPlus,
} from 'lucide-react';
import {
  buildAssignmentDocId,
  DEFAULT_TERM_ID,
  formatClassLabel,
  formatGradeOptionLabel,
  getDefaultSectionForGrade,
  getSectionOptionsForGrade,
  GRADES,
  SUBJECT_MAP,
  SUBJECTS,
  TERMS,
} from '../constants/school';
import {
  ADMIN_SHARE_VIEW_OPTIONS,
  buildAdminShareUrl,
  buildAdminTelegramMessage,
  buildLocalPreviewUrl,
  buildTeacherShareUrl,
  buildTeacherTelegramMessage,
  classifyInvalidShareBaseUrl,
  copyTextToClipboard,
  getCustomTeacherShareBaseUrl,
  isUnreachableTeacherShareUrl,
  isUsingDevPreviewOrigin,
  setCustomTeacherShareBaseUrl,
} from '../lib/links';
import { auth } from '../lib/firebase';
import { TeacherQrCard, TeacherQrModal } from './TeacherQrCode';
import type {
  AppView,
  GradeLevel,
  SchoolConfig,
  SubjectId,
  TeacherAssignment,
} from '../types/school';

interface LinkShareCenterProps {
  availableSectionsByGrade: Map<string, Set<string>>;
  teacherAssignmentsByDocId: Map<string, TeacherAssignment>;
  schoolConfig?: SchoolConfig | null;
  isAdmin?: boolean;
  currentUserEmail?: string;
  selectedTerm: string;
  onChangeTerm: (term: string) => void;
  onSaveTeacherPortalSettings?: (settings: {
    activeTerm: string;
    autoSyncTeacherLink: boolean;
    teacherPortalNotice: string;
    bumpRevision?: boolean;
  }) => Promise<void>;
  onSaveAdminEmails?: (adminEmails: string[]) => Promise<void>;
}

export function LinkShareCenter({
  availableSectionsByGrade,
  teacherAssignmentsByDocId,
  schoolConfig,
  isAdmin = false,
  currentUserEmail = '',
  selectedTerm,
  onChangeTerm,
  onSaveTeacherPortalSettings,
  onSaveAdminEmails,
}: LinkShareCenterProps) {
  const [subject, setSubject] = useState<SubjectId>('khmer');
  const [grade, setGrade] = useState<GradeLevel>('7');
  const [section, setSection] = useState<string>('A');
  const [copiedId, setCopiedId] = useState<string | null>(null);
  const [pinTermInLink, setPinTermInLink] = useState<boolean>(false);
  const [qrModalState, setQrModalState] = useState<{
    url: string;
    title: string;
    subtitle: string;
    fileName: string;
  } | null>(null);
  const [savedCustomBaseUrl, setSavedCustomBaseUrl] = useState<string>(() =>
    getCustomTeacherShareBaseUrl()
  );
  const [customBaseUrl, setCustomBaseUrl] = useState<string>(() =>
    getCustomTeacherShareBaseUrl()
  );
  const [showUrlOverride, setShowUrlOverride] = useState<boolean>(() =>
    Boolean(getCustomTeacherShareBaseUrl())
  );
  const [urlSavedNotice, setUrlSavedNotice] = useState(false);
  const [urlOverrideError, setUrlOverrideError] = useState<string | null>(null);
  const [shareCheck, setShareCheck] = useState<{
    checking: boolean;
    reachableByTeachers: boolean | null;
    reason: string;
  }>({ checking: false, reachableByTeachers: null, reason: '' });

  const [portalActiveTerm, setPortalActiveTerm] = useState<string>(
    schoolConfig?.activeTerm || selectedTerm || DEFAULT_TERM_ID
  );
  const [autoSyncTeacherLink, setAutoSyncTeacherLink] = useState<boolean>(
    schoolConfig?.autoSyncTeacherLink !== false
  );
  const [teacherPortalNotice, setTeacherPortalNotice] = useState<string>(
    schoolConfig?.teacherPortalNotice ?? ''
  );
  const [savingPortal, setSavingPortal] = useState(false);
  const [portalFeedback, setPortalFeedback] = useState<{
    type: 'success' | 'error';
    text: string;
  } | null>(null);

  const [adminStartView, setAdminStartView] = useState<AppView>('report');
  const [newAdminEmail, setNewAdminEmail] = useState<string>('');
  const [savingAdminEmails, setSavingAdminEmails] = useState<boolean>(false);
  const [adminEmailFeedback, setAdminEmailFeedback] = useState<{
    type: 'success' | 'error';
    text: string;
  } | null>(null);

  useEffect(() => {
    if (!schoolConfig) return;
    if (schoolConfig.activeTerm && TERMS.some((t) => t.id === schoolConfig.activeTerm)) {
      setPortalActiveTerm(schoolConfig.activeTerm);
    }
    setAutoSyncTeacherLink(schoolConfig.autoSyncTeacherLink !== false);
    setTeacherPortalNotice(schoolConfig.teacherPortalNotice ?? '');
  }, [schoolConfig]);

  const usingDevOrigin = isUsingDevPreviewOrigin();

  const sectionOptions = useMemo(() => {
    return getSectionOptionsForGrade(grade, availableSectionsByGrade.get(grade));
  }, [availableSectionsByGrade, grade]);

  const handleGradeChange = (nextGrade: GradeLevel) => {
    setGrade(nextGrade);
    setSection((prev) => getDefaultSectionForGrade(nextGrade, prev));
  };

  const effectiveTermForCopy = portalActiveTerm || selectedTerm || DEFAULT_TERM_ID;
  const autoTermMode = !pinTermInLink;

  const generalLink = useMemo(
    () =>
      buildTeacherShareUrl({
        term: effectiveTermForCopy,
        autoTerm: autoTermMode,
        customBaseUrl: savedCustomBaseUrl,
      }),
    [autoTermMode, effectiveTermForCopy, savedCustomBaseUrl]
  );

  const targetedLink = useMemo(
    () =>
      buildTeacherShareUrl({
        subject,
        grade,
        section,
        term: effectiveTermForCopy,
        autoTerm: autoTermMode,
        customBaseUrl: savedCustomBaseUrl,
      }),
    [autoTermMode, effectiveTermForCopy, grade, savedCustomBaseUrl, section, subject]
  );

  const assignedTeacher = useMemo(() => {
    const docId = buildAssignmentDocId(grade, section, subject);
    return teacherAssignmentsByDocId.get(docId)?.teacherName ?? '';
  }, [grade, section, subject, teacherAssignmentsByDocId]);

  const telegramMessage = useMemo(
    () =>
      buildTeacherTelegramMessage({
        subject,
        grade,
        section,
        term: effectiveTermForCopy,
        autoTerm: autoTermMode,
        customBaseUrl: savedCustomBaseUrl,
        teacherName: assignedTeacher,
        schoolName: schoolConfig?.schoolName,
      }),
    [
      assignedTeacher,
      autoTermMode,
      effectiveTermForCopy,
      grade,
      savedCustomBaseUrl,
      schoolConfig?.schoolName,
      section,
      subject,
    ]
  );

  const authorizedAdminEmails = useMemo(
    () => schoolConfig?.adminEmails ?? [],
    [schoolConfig?.adminEmails]
  );

  const selectedAdminViewOption = useMemo(
    () =>
      ADMIN_SHARE_VIEW_OPTIONS.find((opt) => opt.id === adminStartView) ??
      ADMIN_SHARE_VIEW_OPTIONS[0],
    [adminStartView]
  );

  const adminShareLink = useMemo(
    () =>
      buildAdminShareUrl({
        view: adminStartView,
        customBaseUrl: savedCustomBaseUrl,
      }),
    [adminStartView, savedCustomBaseUrl]
  );

  const adminTelegramMessage = useMemo(
    () =>
      buildAdminTelegramMessage({
        view: adminStartView,
        schoolName: schoolConfig?.schoolName,
        adminEmails: authorizedAdminEmails,
        customBaseUrl: savedCustomBaseUrl,
      }),
    [adminStartView, authorizedAdminEmails, savedCustomBaseUrl, schoolConfig?.schoolName]
  );

  const invalidSavedBaseError = useMemo(
    () => classifyInvalidShareBaseUrl(savedCustomBaseUrl),
    [savedCustomBaseUrl]
  );

  const isUsingUnpublishedPreview =
    shareCheck.reachableByTeachers === false ||
    isUnreachableTeacherShareUrl(generalLink) ||
    Boolean(invalidSavedBaseError);

  const adminPreviewUrl = useMemo(
    () =>
      buildLocalPreviewUrl({
        mode: 'admin',
        view: adminStartView,
      }),
    [adminStartView]
  );

  const teacherPreviewUrl = useMemo(
    () =>
      buildLocalPreviewUrl({
        mode: 'teacher',
        term: effectiveTermForCopy,
        autoTerm: autoTermMode,
      }),
    [autoTermMode, effectiveTermForCopy]
  );

  useEffect(() => {
    let active = true;
    const checkUrl = async () => {
      const currentUser = auth.currentUser;
      if (!currentUser || !generalLink) return;
      setShareCheck((prev) => ({ ...prev, checking: true }));
      try {
        const idToken = await currentUser.getIdToken();
        const resp = await fetch(
          `/api/check-share-url?url=${encodeURIComponent(generalLink)}`,
          {
            headers: {
              'X-Firebase-Auth': idToken,
            },
          }
        );
        const data = (await resp.json().catch(() => null)) as {
          ok?: boolean;
          reachableByTeachers?: boolean;
          reason?: string;
        } | null;
        if (!active || !data) return;
        const reachable = Boolean(data.reachableByTeachers);
        const reason = data.reason ?? '';
        setShareCheck({
          checking: false,
          reachableByTeachers: reachable,
          reason,
        });
      } catch {
        if (active) {
          setShareCheck((prev) => ({ ...prev, checking: false }));
        }
      }
    };
    void checkUrl();
    return () => {
      active = false;
    };
  }, [generalLink]);

  const copyWithFeedback = async (id: string, text: string) => {
    const ok = await copyTextToClipboard(text);
    if (ok) {
      setCopiedId(id);
      setTimeout(() => setCopiedId(null), 2200);
    }
  };

  const handleSaveCustomBaseUrl = () => {
    const trimmed = customBaseUrl.trim();
    if (trimmed) {
      const invalidReason = classifyInvalidShareBaseUrl(trimmed);
      if (invalidReason) {
        setUrlOverrideError(invalidReason);
        return;
      }
    }
    setUrlOverrideError(null);
    setCustomTeacherShareBaseUrl(customBaseUrl);
    const saved = getCustomTeacherShareBaseUrl();
    setCustomBaseUrl(saved);
    setSavedCustomBaseUrl(saved);
    setUrlSavedNotice(true);
    setTimeout(() => setUrlSavedNotice(false), 2200);
  };

  const handleClearCustomBaseUrl = () => {
    setUrlOverrideError(null);
    setCustomTeacherShareBaseUrl('');
    setCustomBaseUrl('');
    setSavedCustomBaseUrl('');
  };

  const handleSavePortalSettings = async () => {
    if (!onSaveTeacherPortalSettings) return;
    setSavingPortal(true);
    setPortalFeedback(null);
    try {
      await onSaveTeacherPortalSettings({
        activeTerm: portalActiveTerm,
        autoSyncTeacherLink,
        teacherPortalNotice,
        bumpRevision: true,
      });
      onChangeTerm(portalActiveTerm);
      const termLabel = TERMS.find((t) => t.id === portalActiveTerm)?.label ?? portalActiveTerm;
      setPortalFeedback({
        type: 'success',
        text: `បានអាប់ដេតលីងគ្រូទាំងអស់ទៅ «${termLabel}» ដោយស្វ័យប្រវត្តិរួចរាល់ (គ្រូមិនបាច់ចុចលីងថ្មីទៀតទេ)។`,
      });
    } catch (err) {
      setPortalFeedback({
        type: 'error',
        text:
          err instanceof Error
            ? err.message
            : 'មិនអាចរក្សាទុកការកំណត់លីងស្វ័យប្រវត្តិបានទេ។',
      });
    } finally {
      setSavingPortal(false);
    }
  };

  const handleAddAdminEmail = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!onSaveAdminEmails || !isAdmin) return;
    const normalized = newAdminEmail.trim().toLowerCase();
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(normalized)) {
      setAdminEmailFeedback({
        type: 'error',
        text: 'សូមបញ្ចូលអ៊ីមែល Google ឱ្យបានត្រឹមត្រូវ (ឧ. admin@gmail.com)។',
      });
      return;
    }
    if (authorizedAdminEmails.includes(normalized)) {
      setAdminEmailFeedback({
        type: 'error',
        text: `អ៊ីមែល ${normalized} មាននៅក្នុងបញ្ជីរដ្ឋបាលរួចហើយ។`,
      });
      return;
    }
    if (authorizedAdminEmails.length >= 20) {
      setAdminEmailFeedback({
        type: 'error',
        text: 'អាចបន្ថែមអ៊ីមែលរដ្ឋបាលបានច្រើនបំផុត ២០ គណនី។',
      });
      return;
    }

    setSavingAdminEmails(true);
    setAdminEmailFeedback(null);
    try {
      const nextList = [...authorizedAdminEmails, normalized];
      await onSaveAdminEmails(nextList);
      setNewAdminEmail('');
      setAdminEmailFeedback({
        type: 'success',
        text: `បានបន្ថែមសិទ្ធិរដ្ឋបាលសម្រាប់ ${normalized} រួចរាល់ — គាត់អាចបើកលីងរដ្ឋបាលខាងលើដើម្បីចូលប្រើភ្លាមៗ។`,
      });
    } catch (err) {
      setAdminEmailFeedback({
        type: 'error',
        text:
          err instanceof Error
            ? err.message
            : 'មិនអាចរក្សាទុកអ៊ីមែលរដ្ឋបាលបានទេ។',
      });
    } finally {
      setSavingAdminEmails(false);
    }
  };

  const handleRemoveAdminEmail = async (emailToRemove: string) => {
    if (!onSaveAdminEmails || !isAdmin) return;
    setSavingAdminEmails(true);
    setAdminEmailFeedback(null);
    try {
      const nextList = authorizedAdminEmails.filter((email) => email !== emailToRemove);
      await onSaveAdminEmails(nextList);
      setAdminEmailFeedback({
        type: 'success',
        text: `បានដកសិទ្ធិរដ្ឋបាលពី ${emailToRemove} រួចរាល់។`,
      });
    } catch (err) {
      setAdminEmailFeedback({
        type: 'error',
        text:
          err instanceof Error
            ? err.message
            : 'មិនអាចកែប្រែបញ្ជីអ៊ីមែលរដ្ឋបាលបានទេ។',
      });
    } finally {
      setSavingAdminEmails(false);
    }
  };

  return (
    <div className="space-y-6">
      {/* Automatic Live Link Control Panel */}
      <div className="surface-card rounded-2xl p-6 space-y-5 border-2 border-[#142B63]/15">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div className="space-y-1">
            <div className="flex items-center gap-2">
              <RefreshCw className="w-4 h-4 text-[#142B63]" />
              <h2 className="font-khmer-heading text-base font-bold text-[#102454]">
                គ្រប់គ្រងលីងគ្រូអចិន្ត្រៃយ៍ (ផ្ញើតែម្តង · ប្តូរស្វ័យប្រវត្តិរាល់ខែ & មុខងារថ្មី)
              </h2>
            </div>
            <p className="text-xs text-slate-600 leading-relaxed max-w-3xl">
              គ្រាន់តែផ្ញើលីងអចិន្ត្រៃយ៍ខាងក្រោមម្តងគត់ជូនគ្រូ។ ពេលខែថ្មីមកដល់ ឬពេលលោកគ្រូបន្ថែមមុខងារថ្មីក្នុងកម្មវិធី (រួចចុច Share/Update App) លីងដែលមាននៅលើទូរសព្ទគ្រូនឹងប្តូរខែ និងទទួលមុខងារថ្មីដោយស្វ័យប្រវត្តិ ដោយមិនចាំបាច់ផ្ញើលីងច្រើនដងឡើយ។
            </p>
          </div>
          {schoolConfig?.portalRevision ? (
            <span className="text-[11px] font-medium text-emerald-700 bg-emerald-50 border border-emerald-200 px-2.5 py-1 rounded-lg whitespace-nowrap">
              អាប់ដេតលើកទី {schoolConfig.portalRevision}
            </span>
          ) : null}
        </div>

        <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
          <div className="space-y-1.5">
            <label className="block text-xs font-semibold text-slate-700">
              សម័យកាល / ខែសកម្មសម្រាប់លីងគ្រូទាំងអស់
            </label>
            <select
              aria-label="សម័យកាលសកម្មសម្រាប់លីងគ្រូ"
              value={portalActiveTerm}
              disabled={!isAdmin || savingPortal}
              onChange={(e) => {
                setPortalActiveTerm(e.target.value);
                setPortalFeedback(null);
              }}
              className="w-full h-10 px-3 text-sm font-medium bg-white border border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-[#142B63]/20 focus:border-[#142B63] disabled:bg-slate-100"
            >
              {TERMS.map((t) => (
                <option key={t.id} value={t.id}>
                  {t.label}
                </option>
              ))}
            </select>
          </div>

          <div className="space-y-1.5">
            <label className="flex items-center gap-1.5 text-xs font-semibold text-slate-700">
              <Megaphone className="w-3.5 h-3.5 text-amber-600" />
              សារប្រកាស ឬការណែនាំបង្ហាញលើលីងគ្រូ (បើមាន)
            </label>
            <input
              type="text"
              maxLength={280}
              disabled={!isAdmin || savingPortal}
              value={teacherPortalNotice}
              onChange={(e) => {
                setTeacherPortalNotice(e.target.value);
                setPortalFeedback(null);
              }}
              placeholder="ឧ. សូមបញ្ចូលពិន្ទុប្រចាំខែថ្មី ឬមុខងារថ្មីរួចរាល់..."
              className="w-full h-10 px-3 text-sm bg-white border border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-[#142B63]/20 focus:border-[#142B63] disabled:bg-slate-100"
            />
          </div>
        </div>

        <label className="flex items-start gap-2.5 text-xs text-slate-700 cursor-pointer select-none">
          <input
            type="checkbox"
            checked={autoSyncTeacherLink}
            disabled={!isAdmin || savingPortal}
            onChange={(e) => {
              setAutoSyncTeacherLink(e.target.checked);
              setPortalFeedback(null);
            }}
            className="mt-0.5 rounded border-slate-300 text-[#142B63] focus:ring-[#142B63]"
          />
          <span className="leading-relaxed">
            <strong>ប្តូរខែដោយស្វ័យប្រវត្តិលើលីងចាស់ដែលធ្លាប់ផ្ញើរួចទាំងអស់</strong> — ទោះគ្រូបើកលីងចាស់ដែលផ្ញើពីខែមុនក៏ដោយ ប្រព័ន្ធនឹងប្តូរមកសម័យកាលសកម្មខាងលើដោយស្វ័យប្រវត្តិ (គ្រូនៅតែអាចជ្រើសរើសខែផ្សេងដោយដៃបានបើត្រូវការកែពិន្ទុចាស់)។
          </span>
        </label>

        {portalFeedback && (
          <div
            className={`p-3 rounded-xl border text-xs flex items-center gap-2 ${
              portalFeedback.type === 'success'
                ? 'bg-emerald-50 border-emerald-200 text-emerald-800'
                : 'bg-rose-50 border-rose-200 text-rose-800'
            }`}
          >
            <CheckCircle2 className="w-4 h-4 shrink-0" />
            <span>{portalFeedback.text}</span>
          </div>
        )}

        {isAdmin && onSaveTeacherPortalSettings && (
          <div className="flex flex-wrap items-center justify-between gap-3 pt-1">
            <span className="text-[11px] text-slate-500">
              បន្ទាប់ពីបន្ថែមមុខងារថ្មីក្នុងកម្មវិធី សូមចុច Share / Update App នៅ AI Studio ផងដែរ ដើម្បីឱ្យលីងគ្រូផ្ទុកមុខងារថ្មីភ្លាមៗ។
            </span>
            <button
              type="button"
              disabled={savingPortal}
              onClick={() => void handleSavePortalSettings()}
              className="inline-flex items-center gap-2 h-10 px-4 text-xs font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] disabled:opacity-60 transition-colors cursor-pointer whitespace-nowrap"
            >
              {savingPortal ? (
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
              ) : (
                <RefreshCw className="w-3.5 h-3.5 text-[#FDE68A]" />
              )}
              រក្សាទុក និងអាប់ដេតលីងគ្រូទាំងអស់ឥឡូវនេះ
            </button>
          </div>
        )}
      </div>

      {/* Public Shared URL Status & Override so teachers never see "Page not found / Go to library" */}
      <div
        className={`rounded-2xl border p-4 space-y-3 ${
          shareCheck.reachableByTeachers === false
            ? 'border-rose-300 bg-rose-50/90'
            : shareCheck.reachableByTeachers === true
            ? 'border-emerald-200 bg-emerald-50/80'
            : 'border-amber-200 bg-amber-50/90'
        }`}
      >
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div
            className={`flex items-start gap-2.5 text-xs leading-relaxed ${
              shareCheck.reachableByTeachers === false
                ? 'text-rose-950'
                : shareCheck.reachableByTeachers === true
                ? 'text-emerald-950'
                : 'text-amber-950'
            }`}
          >
            {shareCheck.reachableByTeachers === true ? (
              <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0 mt-0.5" />
            ) : (
              <AlertTriangle
                className={`w-4 h-4 shrink-0 mt-0.5 ${
                  shareCheck.reachableByTeachers === false ? 'text-rose-700' : 'text-amber-700'
                }`}
              />
            )}
            <div className="space-y-1.5">
              <div className="font-semibold flex items-center gap-2">
                {invalidSavedBaseError
                  ? 'មូលហេតុដែលគ្រូបើកទៅចេញ «Google ថាស មិនអាចបើកឯកសារបាន» ឬ «Page not found»៖'
                  : shareCheck.reachableByTeachers === false
                  ? 'មូលហេតុដែលគ្រូបើកទៅចេញ «Page not found» ឬ «Google ថាស មិនអាចបើកឯកសារបាន»៖'
                  : shareCheck.reachableByTeachers === true
                  ? 'តំណសាធារណៈដំណើរការល្អ — គ្រូអាចស្កេន QR និងបើកលីងបានភ្លាមៗ'
                  : 'ការពារកុំឱ្យគ្រូចេញ «Page not found» ឬ «Google ថាស មិនអាចបើកឯកសារបាន»៖'}
                {shareCheck.checking && <Loader2 className="w-3.5 h-3.5 animate-spin" />}
              </div>
              {invalidSavedBaseError ? (
                <div className="space-y-1.5 text-rose-900">
                  <p>{invalidSavedBaseError}</p>
                  <p>
                    សូមចុច <strong>«សម្អាត»</strong> ខាងក្រោម រួចចុចប៊ូតុង <strong>Share</strong> (បើក Anyone with the link) ឬ <strong>Publish</strong> នៅជ្រុងខាងលើស្ដាំនៃ AI Studio (ហាមយកតំណ Google Drive / Apps Script មកផ្ញើឱ្យគ្រូ)។
                  </p>
                </div>
              ) : shareCheck.reachableByTeachers === false ? (
                <div className="space-y-1 text-rose-900">
                  <p>
                    ប្រសិនបើគ្រូបើកលីង <span className="font-mono font-semibold">ais-pre-...</span> ហើយចេញ <strong>Page not found — Go to library</strong> ជាចម្បងដោយសារគម្រោង Remix ថ្មីនេះមិនទាន់បានបើកសិទ្ធិចែករំលែកទេ។
                  </p>
                  <p>
                    <strong>វិធីឥតគិតថ្លៃ (មិនទាមទារកាតធនាគារ)៖</strong> ចុចប៊ូតុង <strong>Share</strong> នៅជ្រុងខាងលើស្ដាំនៃ AI Studio (ក្បែរ Publish) រួចបើកសិទ្ធិឱ្យ <strong>Anyone with the link</strong> (ឬចុច <strong>Publish</strong> បើមានគម្រោង Cloud Billing រួច ហើយយកតំណ <span className="font-mono font-semibold">https://...run.app</span> មកដាក់ខាងក្រោម)។
                  </p>
                </div>
              ) : shareCheck.reachableByTeachers === true ? (
                <p className="text-emerald-900">
                  លីង និង QR Code ខាងក្រោមភ្ជាប់ទៅតំណសាធារណៈពិត ដោយមិនចាំបាច់ចូល AI Studio ទេ។
                </p>
              ) : (
                <p>
                  {usingDevOrigin
                    ? 'ប្រសិនបើតំណ ais-pre-... ចេញ Page not found ពេលគ្រូបើក សូមចុច Share (បើក Anyone with the link) ឬ Publish នៅជ្រុងខាងលើស្ដាំនៃ AI Studio។'
                    : 'ប្រព័ន្ធកំពុងប្រើតំណសាធារណៈអចិន្ត្រៃយ៍សម្រាប់គ្រូ។'}
                </p>
              )}
            </div>
          </div>

          <button
            type="button"
            onClick={() => setShowUrlOverride((prev) => !prev)}
            className="h-8 px-3 text-xs font-medium text-slate-800 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer whitespace-nowrap shrink-0"
          >
            {showUrlOverride ? 'បិទការកែ URL' : 'កែប្រែ Shared URL'}
          </button>
        </div>

        {showUrlOverride && (
          <div className="pt-2.5 border-t border-slate-200/80 space-y-2">
            <div className="flex flex-col sm:flex-row items-stretch sm:items-center gap-2">
              <input
                type="url"
                value={customBaseUrl}
                onChange={(e) => {
                  setCustomBaseUrl(e.target.value);
                  setUrlOverrideError(null);
                }}
                placeholder="បិទភ្ជាប់តំណពី Cloud Run Deploy (ឧ. https://school-score-....run.app)"
                className="flex-1 h-9 px-3 text-xs font-mono bg-white border border-slate-300 rounded-lg text-slate-800 focus:outline-none focus:border-[#142B63]"
              />
              <button
                type="button"
                onClick={handleSaveCustomBaseUrl}
                className="h-9 px-3.5 text-xs font-semibold text-white bg-[#142B63] rounded-lg hover:bg-[#0E204D] cursor-pointer whitespace-nowrap shrink-0"
              >
                {urlSavedNotice ? 'បានរក្សាទុក' : 'រក្សាទុក URL'}
              </button>
              {savedCustomBaseUrl && (
                <button
                  type="button"
                  onClick={handleClearCustomBaseUrl}
                  className="h-9 px-3 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer whitespace-nowrap shrink-0"
                >
                  សម្អាត
                </button>
              )}
            </div>
            {urlOverrideError && (
              <p className="text-xs text-rose-700 font-medium leading-relaxed">
                {urlOverrideError}
              </p>
            )}
          </div>
        )}
      </div>

      {/* Dedicated School Administration Share Link & QR */}
      <div className="surface-card rounded-2xl p-6 space-y-5">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div className="space-y-1">
            <div className="flex items-center gap-2">
              <ShieldCheck className="w-4 h-4 text-[#142B63]" />
              <h2 className="font-khmer-heading text-base font-bold text-[#102454]">
                លីងសម្រាប់រដ្ឋបាលសាលារៀន (Admin)
              </h2>
            </div>
            <p className="text-xs text-slate-600 leading-relaxed max-w-3xl">
              ផ្ញើលីង ឬ QR Code នេះជូននាយក រង ឬមន្ត្រីរដ្ឋបាលសាលា ដើម្បីចូលពិនិត្យរបាយការណ៍ បិទ/បើកការបញ្ចូលពិន្ទុ ទាញឈ្មោះសិស្ស និងភ្ជាប់ Google Sheets តាមគណនី Google Email។
            </p>
          </div>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-12 gap-4 items-end">
          <div className="md:col-span-5 space-y-1.5">
            <label className="block text-xs font-semibold text-slate-700">
              ផ្ទាំងចាប់ផ្តើមពេលរដ្ឋបាលបើកលីង
            </label>
            <select
              aria-label="ផ្ទាំងចាប់ផ្តើមសម្រាប់លីងរដ្ឋបាល"
              value={adminStartView}
              onChange={(e) => setAdminStartView(e.target.value as AppView)}
              className="w-full h-10 px-3 text-sm font-medium bg-white border border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-[#142B63]/20 focus:border-[#142B63]"
            >
              {ADMIN_SHARE_VIEW_OPTIONS.map((opt) => (
                <option key={opt.id} value={opt.id}>
                  {opt.label}
                </option>
              ))}
            </select>
          </div>

          <div className="md:col-span-7 space-y-1.5">
            <div className="text-xs text-slate-500 leading-relaxed">
              {selectedAdminViewOption.description}
            </div>
            <div className="flex flex-col sm:flex-row items-stretch sm:items-center gap-2">
              <input
                type="text"
                readOnly
                value={adminShareLink}
                onFocus={(e) => e.currentTarget.select()}
                className="flex-1 h-10 px-3 text-xs font-mono bg-slate-50 border border-slate-200 rounded-xl text-slate-700"
              />
              <button
                type="button"
                onClick={() => copyWithFeedback('admin-url', adminShareLink)}
                className="inline-flex items-center justify-center gap-2 h-10 px-4 text-xs font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] shadow-xs transition-colors cursor-pointer whitespace-nowrap shrink-0"
              >
                {copiedId === 'admin-url' ? (
                  <>
                    <Check className="w-4 h-4 text-[#FDE68A]" />
                    បានចម្លងលីង
                  </>
                ) : (
                  <>
                    <Copy className="w-4 h-4 text-[#FDE68A]" />
                    ចម្លងលីងរដ្ឋបាល
                  </>
                )}
              </button>
              <a
                href={isUsingUnpublishedPreview && adminPreviewUrl ? adminPreviewUrl : adminShareLink}
                target="_blank"
                rel="noopener noreferrer"
                className="inline-flex items-center justify-center gap-1.5 h-10 px-3.5 text-xs font-medium text-[#142B63] bg-white border border-slate-300 rounded-xl hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
              >
                <ExternalLink className="w-3.5 h-3.5" />
                {isUsingUnpublishedPreview ? 'មើលសាកល្បងក្នុងកម្មវិធី' : 'សាកល្បងបើកលីង'}
              </a>
            </div>
            {isUsingUnpublishedPreview && (
              <p className="text-[11px] text-amber-800 leading-relaxed">
                ប្រសិនបើលីង <span className="font-mono font-semibold">ais-pre-...</span> ចេញ Page not found សូមប្រាកដថាបានចុច <strong>Share → Anyone with the link</strong> (ឥតគិតថ្លៃ) ឬ <strong>Publish</strong> នៅជ្រុងខាងលើស្ដាំនៃ AI Studio រួចបិទភ្ជាប់តំណថ្មីក្នុងប្រអប់ខាងលើ។
              </p>
            )}
          </div>
        </div>

        <div className="p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <span className="text-xs font-medium text-slate-600">
              គម្រូសារសម្រាប់ផ្ញើជូនរដ្ឋបាលសាលាតាម Telegram
            </span>
            <button
              type="button"
              onClick={() => copyWithFeedback('admin-msg', adminTelegramMessage)}
              className="inline-flex items-center gap-1.5 h-8 px-3 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer whitespace-nowrap"
            >
              {copiedId === 'admin-msg' ? (
                <>
                  <Check className="w-3.5 h-3.5 text-emerald-600" />
                  បានចម្លងសារ
                </>
              ) : (
                <>
                  <MessageSquareText className="w-3.5 h-3.5" />
                  ចម្លងសារជាមួយលីង
                </>
              )}
            </button>
          </div>
          <pre className="text-xs text-slate-800 whitespace-pre-wrap font-sans leading-relaxed">
            {adminTelegramMessage}
          </pre>
        </div>

        <TeacherQrCard
          url={adminShareLink}
          schoolName={schoolConfig?.schoolName}
          title={`QR សម្រាប់រដ្ឋបាលសាលា · ${selectedAdminViewOption.label}`}
          subtitle="ស្កេនដើម្បីបើកផ្ទាំងគ្រប់គ្រងរដ្ឋបាលសាលា (ចូលដោយ Google Email ដែលបានអនុញ្ញាត)"
          footerHeadline="ស្កេន QR Code ដើម្បីចូលផ្ទាំងរដ្ឋបាលសាលារៀន"
          footerSubline="សម្រាប់គណនី Google Email ដែលបានអនុញ្ញាតជា Admin"
          fileName={`Admin-Portal-QR-${adminStartView}.png`}
        />

        {/* Authorized Admin Google Emails Management */}
        <div className="pt-4 border-t border-slate-200/80 space-y-3">
          <div className="space-y-1">
            <h3 className="text-sm font-bold text-[#102454]">
              កំណត់គណនី Google Email ដែលមានសិទ្ធិជារដ្ឋបាលសាលា
            </h3>
            <p className="text-xs text-slate-500 leading-relaxed">
              អ្នកទទួលលីងរដ្ឋបាលត្រូវចូលដោយ Google Email ដែលបានបន្ថែមនៅទីនេះ ទើបអាចមើលរបាយការណ៍ កែឈ្មោះសិស្ស និងប្រើមុខងាររដ្ឋបាលពេញលេញ។
              {currentUserEmail && (
                <span className="ml-1 text-slate-700 font-medium">
                  · គណនីកំពុងប្រើ៖ <span className="font-mono">{currentUserEmail}</span>
                </span>
              )}
            </p>
          </div>

          {isAdmin && onSaveAdminEmails ? (
            <>
              <form
                onSubmit={(e) => void handleAddAdminEmail(e)}
                className="flex flex-col sm:flex-row items-stretch sm:items-center gap-2"
              >
                <input
                  type="email"
                  value={newAdminEmail}
                  disabled={savingAdminEmails}
                  onChange={(e) => {
                    setNewAdminEmail(e.target.value);
                    setAdminEmailFeedback(null);
                  }}
                  placeholder="បញ្ចូល Google Email រដ្ឋបាលបន្ថែម (ឧ. director@gmail.com)"
                  className="flex-1 h-10 px-3 text-xs font-mono bg-white border border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-[#142B63]/20 focus:border-[#142B63] disabled:bg-slate-100"
                />
                <button
                  type="submit"
                  disabled={savingAdminEmails || !newAdminEmail.trim()}
                  className="inline-flex items-center justify-center gap-1.5 h-10 px-4 text-xs font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap shrink-0"
                >
                  {savingAdminEmails ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <UserPlus className="w-3.5 h-3.5 text-[#FDE68A]" />
                  )}
                  បន្ថែមសិទ្ធិរដ្ឋបាល
                </button>
              </form>

              {adminEmailFeedback && (
                <div
                  className={`p-3 rounded-xl border text-xs flex items-center gap-2 ${
                    adminEmailFeedback.type === 'success'
                      ? 'bg-emerald-50 border-emerald-200 text-emerald-800'
                      : 'bg-rose-50 border-rose-200 text-rose-800'
                  }`}
                >
                  <CheckCircle2 className="w-4 h-4 shrink-0" />
                  <span>{adminEmailFeedback.text}</span>
                </div>
              )}

              {authorizedAdminEmails.length > 0 ? (
                <div className="divide-y divide-slate-200/80 border border-slate-200 rounded-xl bg-white overflow-hidden">
                  {authorizedAdminEmails.map((email) => (
                    <div
                      key={email}
                      className="px-4 py-2.5 flex items-center justify-between gap-3 text-xs"
                    >
                      <span className="font-mono text-slate-800 truncate">{email}</span>
                      <button
                        type="button"
                        disabled={savingAdminEmails}
                        onClick={() => void handleRemoveAdminEmail(email)}
                        className="inline-flex items-center gap-1 h-7 px-2.5 text-xs font-medium text-rose-700 bg-rose-50 border border-rose-200 rounded-lg hover:bg-rose-100 disabled:opacity-50 cursor-pointer whitespace-nowrap shrink-0"
                      >
                        <Trash2 className="w-3 h-3" />
                        ដកសិទ្ធិ
                      </button>
                    </div>
                  ))}
                </div>
              ) : (
                <p className="text-xs text-slate-500">
                  មិនទាន់មានអ៊ីមែលរដ្ឋបាលបន្ថែមទេ — បច្ចុប្បន្នមានតែគណនីរដ្ឋបាលចម្បងរបស់សាលាប៉ុណ្ណោះ។
                </p>
              )}
            </>
          ) : (
            <p className="text-xs text-amber-800 bg-amber-50 border border-amber-200 rounded-xl p-3">
              មានតែគណនីរដ្ឋបាលសាលាប៉ុណ្ណោះទើបអាចបន្ថែម ឬដកសិទ្ធិអ៊ីមែលរដ្ឋបាលបាន។
            </p>
          )}
        </div>
      </div>

      {/* General Permanent Teacher Link */}
      <div className="surface-card rounded-2xl p-6 space-y-4">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div className="space-y-1">
            <h2 className="font-khmer-heading text-base font-bold text-[#102454]">
              លីងអចិន្ត្រៃយ៍សម្រាប់គ្រូមុខវិជ្ជាទាំងអស់ (ផ្ញើតែម្តង ប្រើបានរហូត)
            </h2>
            <p className="text-xs text-slate-500 leading-relaxed">
              ផ្ញើលីងនេះតែម្តងទៅក្រុម Telegram គ្រូបង្រៀន — ពេលគ្រូបើកលីង គ្រូគ្រាន់តែជ្រើសរើសមុខវិជ្ជា ថ្នាក់ និងបញ្ចូលឈ្មោះខ្លួនឯង «បង្រៀនដោយ» ដើម្បីបំពេញពិន្ទុបានភ្លាមៗ។
            </p>
          </div>

          <label className="inline-flex items-center gap-2 text-xs text-slate-600 cursor-pointer select-none pt-1">
            <input
              type="checkbox"
              checked={pinTermInLink}
              onChange={(e) => setPinTermInLink(e.target.checked)}
              className="rounded border-slate-300 text-[#142B63] focus:ring-[#142B63]"
            />
            <span>ចាក់សោខែជាក់លាក់ក្នុង URL</span>
          </label>
        </div>

        <div className="flex flex-col sm:flex-row items-stretch sm:items-center gap-2">
          <input
            type="text"
            readOnly
            value={generalLink}
            onFocus={(e) => e.currentTarget.select()}
            className="flex-1 h-10 px-3 text-xs font-mono bg-slate-50 border border-slate-200 rounded-xl text-slate-700"
          />
          <button
            type="button"
            onClick={() => copyWithFeedback('general', generalLink)}
            className="inline-flex items-center justify-center gap-2 h-10 px-4 text-xs font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] shadow-xs transition-colors cursor-pointer whitespace-nowrap shrink-0"
          >
            {copiedId === 'general' ? (
              <>
                <Check className="w-4 h-4 text-[#FDE68A]" />
                បានចម្លងលីងអចិន្ត្រៃយ៍
              </>
            ) : (
              <>
                <Copy className="w-4 h-4 text-[#FDE68A]" />
                ចម្លងលីងអចិន្ត្រៃយ៍
              </>
            )}
          </button>
          <a
            href={isUsingUnpublishedPreview && teacherPreviewUrl ? teacherPreviewUrl : generalLink}
            target="_blank"
            rel="noopener noreferrer"
            className="inline-flex items-center justify-center gap-1.5 h-10 px-3.5 text-xs font-medium text-[#142B63] bg-white border border-slate-300 rounded-xl hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
          >
            <ExternalLink className="w-3.5 h-3.5" />
            {isUsingUnpublishedPreview ? 'មើលសាកល្បងក្នុងកម្មវិធី' : 'សាកល្បងបើកលីង'}
          </a>
        </div>

        {isUsingUnpublishedPreview && (
          <p className="text-xs text-amber-900 bg-amber-50 border border-amber-200 rounded-xl px-3.5 py-2.5 leading-relaxed">
            ប្រសិនបើបើកលីង <span className="font-mono font-semibold">ais-pre-...</span> នៅលើទូរសព្ទចេញ Page not found សូមចុចប៊ូតុង <strong>Share</strong> (នៅជាប់ Publish) រួចបើក <strong>Anyone with the link</strong> ជាមុនសិន (ឬប្រសិនបើបាន Publish ទៅ Cloud Run រួច សូមបិទភ្ជាប់តំណ <span className="font-mono">https://...run.app</span> ថ្មីចូលប្រអប់ «កែប្រែ Shared URL» ខាងលើ)។
          </p>
        )}

        <TeacherQrCard
          url={generalLink}
          schoolName={schoolConfig?.schoolName}
          title="QR Code អចិន្ត្រៃយ៍សម្រាប់គ្រូទាំងអស់"
          subtitle="ផ្ញើរូប QR នេះចូលក្រុម Telegram គ្រូម្តងគត់ — គ្រូស្កេនភ្លាមបើកតារាងពិន្ទុដោយស្វ័យប្រវត្តិ"
          fileName="Teacher-Portal-QR.png"
        />
      </div>

      {/* Custom Targeted Link Generator */}
      <div className="surface-card rounded-2xl p-6 space-y-5">
        <div className="space-y-1">
          <h2 className="font-khmer-heading text-base font-bold text-[#102454]">
            បង្កើតលីងជាក់លាក់តាមមុខវិជ្ជា និងថ្នាក់ (ប្តូរខែស្វ័យប្រវត្តិ)
          </h2>
          <p className="text-xs text-slate-500">
            ពេលគ្រូមុខវិជ្ជាចុចបើកលីងនេះ ប្រព័ន្ធនឹងជ្រើសរើសមុខវិជ្ជា ថ្នាក់ និងខែសកម្មចុងក្រោយឱ្យដោយស្វ័យប្រវត្តិ។
          </p>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
          <div className="space-y-1.5">
            <label className="block text-xs font-medium text-slate-600">មុខវិជ្ជា</label>
            <select
              value={subject}
              onChange={(e) => setSubject(e.target.value as SubjectId)}
              className="w-full h-10 px-3 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-[#1E3A8A]"
            >
              {SUBJECTS.map((s, idx) => (
                <option key={s.id} value={s.id}>
                  {idx + 1}. {s.name}
                </option>
              ))}
            </select>
          </div>

          <div className="space-y-1.5">
            <label className="block text-xs font-medium text-slate-600">កម្រិតថ្នាក់</label>
            <select
              value={grade}
              onChange={(e) => handleGradeChange(e.target.value as GradeLevel)}
              className="w-full h-10 px-3 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-[#1E3A8A]"
            >
              {GRADES.map((g) => (
                <option key={g} value={g}>
                  {formatGradeOptionLabel(g)}
                </option>
              ))}
            </select>
          </div>

          <div className="space-y-1.5">
            <label className="block text-xs font-medium text-slate-600">ផ្នែកនៃថ្នាក់</label>
            <select
              value={section}
              onChange={(e) => setSection(e.target.value)}
              className="w-full h-10 px-3 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-[#1E3A8A]"
            >
              {sectionOptions.map((sec) => (
                <option key={sec} value={sec}>
                  ផ្នែក {sec}
                </option>
              ))}
            </select>
          </div>
        </div>

        <div className="p-4 rounded-lg bg-slate-50 border border-slate-200 space-y-3">
          <div className="text-xs font-medium text-slate-600">គម្រូសារសម្រាប់ផ្ញើតាម Telegram</div>
          <pre className="text-xs text-slate-800 whitespace-pre-wrap font-sans leading-relaxed">
            {telegramMessage}
          </pre>
          <div className="flex flex-wrap items-center gap-2 pt-2 border-t border-slate-200">
            <button
              type="button"
              onClick={() => copyWithFeedback('targeted-url', targetedLink)}
              className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] cursor-pointer whitespace-nowrap"
            >
              {copiedId === 'targeted-url' ? (
                <>
                  <Check className="w-3.5 h-3.5 text-[#FDE68A]" />
                  បានចម្លងលីង
                </>
              ) : (
                <>
                  <Link2 className="w-3.5 h-3.5 text-[#FDE68A]" />
                  ចម្លងលីងជាក់លាក់
                </>
              )}
            </button>

            <button
              type="button"
              onClick={() => copyWithFeedback('targeted-msg', telegramMessage)}
              className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 cursor-pointer whitespace-nowrap"
            >
              {copiedId === 'targeted-msg' ? (
                <>
                  <Check className="w-3.5 h-3.5 text-emerald-600" />
                  បានចម្លងសារ
                </>
              ) : (
                <>
                  <MessageSquareText className="w-3.5 h-3.5" />
                  ចម្លងសារជាមួយលីង
                </>
              )}
            </button>
          </div>

          <TeacherQrCard
            compact
            url={targetedLink}
            schoolName={schoolConfig?.schoolName}
            title={`QR · ${SUBJECT_MAP[subject]?.name ?? ''} · ${formatClassLabel(grade, section)}`}
            subtitle={
              assignedTeacher
                ? `គ្រូបង្រៀន៖ ${assignedTeacher} — ស្កេនដើម្បីបើកថ្នាក់ និងមុខវិជ្ជានេះដោយផ្ទាល់`
                : 'ស្កេនដើម្បីបើកថ្នាក់ និងមុខវិជ្ជានេះដោយផ្ទាល់'
            }
            fileName={`Teacher-QR-${subject}-${grade}-${section}.png`}
          />
        </div>
      </div>

      {/* Quick Subject Links Directory (All 20 Subjects) */}
      <div className="surface-card rounded-2xl overflow-hidden">
        <div className="px-6 py-4 border-b border-slate-200/80 bg-slate-50/50">
          <h2 className="font-khmer-heading text-base font-bold text-[#102454]">
            បញ្ជីលីងរហ័សតាមមុខវិជ្ជាទាំង ២០ (លីងអចិន្ត្រៃយ៍)
          </h2>
          <p className="text-xs text-slate-500 mt-0.5">
            ចម្លងលីងតាមមុខវិជ្ជានីមួយៗ ដើម្បីផ្ញើជូនក្រុមបច្ចេកទេស ឬគ្រូមុខវិជ្ជា — ប្តូរខែ និងទទួលមុខងារថ្មីស្វ័យប្រវត្តិ
          </p>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-2 divide-y md:divide-y-0 md:gap-px bg-slate-100">
          {SUBJECTS.map((subj, idx) => {
            const subjUrl = buildTeacherShareUrl({
              subject: subj.id,
              term: effectiveTermForCopy,
              autoTerm: autoTermMode,
              customBaseUrl: savedCustomBaseUrl,
            });
            const rowKey = `subj__${subj.id}`;
            return (
              <div
                key={subj.id}
                className="bg-white px-5 py-3 flex items-center justify-between gap-3"
              >
                <div className="flex items-center gap-3 min-w-0">
                  <span className="text-xs font-numeric text-slate-400 w-5 text-right shrink-0">
                    {idx + 1}.
                  </span>
                  <span className="text-sm font-medium text-slate-900 truncate">
                    {subj.name}
                  </span>
                </div>

                <div className="flex items-center gap-1.5 shrink-0">
                  <button
                    type="button"
                    onClick={() => copyWithFeedback(rowKey, subjUrl)}
                    className="inline-flex items-center gap-1.5 h-8 px-3 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 hover:border-slate-300 transition-colors cursor-pointer whitespace-nowrap"
                  >
                    {copiedId === rowKey ? (
                      <>
                        <Check className="w-3.5 h-3.5 text-emerald-600" />
                        បានចម្លង
                      </>
                    ) : (
                      <>
                        <Copy className="w-3.5 h-3.5" />
                        ចម្លងលីង
                      </>
                    )}
                  </button>

                  <button
                    type="button"
                    onClick={() =>
                      setQrModalState({
                        url: subjUrl,
                        title: `QR · មុខវិជ្ជា ${subj.name}`,
                        subtitle: 'ស្កេនដើម្បីបើកមុខវិជ្ជានេះដោយស្វ័យប្រវត្តិ (ប្តូរខែស្វ័យប្រវត្តិ)',
                        fileName: `Teacher-QR-${subj.id}.png`,
                      })
                    }
                    className="inline-flex items-center gap-1 h-8 px-2.5 text-xs font-semibold text-[#142B63] bg-slate-50 border border-slate-200 rounded-lg hover:bg-slate-100 hover:border-slate-300 transition-colors cursor-pointer whitespace-nowrap"
                    title={`បង្ហាញ QR Code សម្រាប់ ${subj.name}`}
                  >
                    <QrCode className="w-3.5 h-3.5" />
                    QR
                  </button>
                </div>
              </div>
            );
          })}
        </div>
      </div>

      <TeacherQrModal
        open={Boolean(qrModalState)}
        url={qrModalState?.url ?? ''}
        schoolName={schoolConfig?.schoolName}
        title={qrModalState?.title ?? ''}
        subtitle={qrModalState?.subtitle}
        fileName={qrModalState?.fileName}
        onClose={() => setQrModalState(null)}
      />
    </div>
  );
}
