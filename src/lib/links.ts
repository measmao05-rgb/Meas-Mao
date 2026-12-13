import {
  DEFAULT_SCHOOL_NAME,
  DEFAULT_TERM_ID,
  formatClassLabel,
  getDefaultSectionForGrade,
  isValidGradeLevel,
  isValidSubjectId,
  normalizeLegacyGrade,
  normalizeSection,
  SUBJECT_MAP,
  TERMS,
} from '../constants/school';
import type { AppView, GradeLevel, SubjectId } from '../types/school';

export const ADMIN_SHARE_VIEW_OPTIONS: {
  id: AppView;
  label: string;
  description: string;
}[] = [
  {
    id: 'report',
    label: 'របាយការណ៍រដ្ឋបាល',
    description: 'ពិនិត្យថ្នាក់បានបំពេញ បិទ/បើកការបញ្ចូលពិន្ទុ និងរបាយការណ៍ Telegram',
  },
  {
    id: 'sheets',
    label: 'ផ្ទុកក្នុង Google Sheets',
    description: 'ភ្ជាប់ Google Sheet សាលា នាំចូល និងផ្ទុកពិន្ទុតាមថ្នាក់',
  },
  {
    id: 'monthly_sheet',
    label: 'ទាញសិស្សតាមខែ',
    description: 'ទាញឈ្មោះសិស្សប្រចាំខែពី Google Sheet មកឃើញមួយផ្តាំងតែម្តង',
  },
  {
    id: 'students',
    label: 'បញ្ជីឈ្មោះសិស្ស',
    description: 'គ្រប់គ្រង បន្ថែម ឬកែសម្រួលឈ្មោះសិស្សតាមថ្នាក់',
  },
  {
    id: 'teachers',
    label: 'គ្រូបង្រៀនតាមថ្នាក់',
    description: 'កំណត់ឈ្មោះគ្រូបង្រៀនតាមមុខវិជ្ជា និងថ្នាក់',
  },
  {
    id: 'scores',
    label: 'បញ្ចូលពិន្ទុតាមមុខវិជ្ជា',
    description: 'មើល ឬបញ្ចូលពិន្ទុសិស្សគ្រប់មុខវិជ្ជា និងគ្រប់ថ្នាក់',
  },
];

const VALID_APP_VIEWS: AppView[] = [
  'scores',
  'sheets',
  'monthly_sheet',
  'report',
  'students',
  'teachers',
  'links',
];

export interface TeacherLinkParams {
  mode: 'teacher' | 'admin';
  subject: SubjectId;
  grade: GradeLevel;
  section: string;
  term: string;
  hasExplicitTerm: boolean;
  hasExplicitClass: boolean;
  isTargetedLink: boolean;
  isAdminLink: boolean;
  initialView: AppView;
}

export function parseInitialUrlParams(): TeacherLinkParams {
  const params = new URLSearchParams(window.location.search);
  const modeParam = params.get('mode');
  const viewParam = params.get('view');
  const subjectParam = params.get('subject');
  const gradeParam = params.get('grade');
  const sectionParam = params.get('section');
  const termParam = params.get('term');

  const hasExplicitTeacherParams = Boolean(subjectParam || gradeParam || sectionParam);
  const isAdminLink = modeParam === 'admin' && !hasExplicitTeacherParams;
  const isTeacherMode = !isAdminLink && (modeParam === 'teacher' || hasExplicitTeacherParams);
  const subject: SubjectId = isValidSubjectId(subjectParam) ? subjectParam : 'khmer';
  const grade: GradeLevel = gradeParam
    ? isValidGradeLevel(gradeParam)
      ? gradeParam
      : normalizeLegacyGrade(gradeParam, sectionParam ?? undefined)
    : '7';
  const section = getDefaultSectionForGrade(grade, sectionParam ?? undefined);
  const hasExplicitTerm = Boolean(
    termParam && termParam !== 'auto' && TERMS.some((t) => t.id === termParam)
  );
  const validTerm = hasExplicitTerm ? (termParam as string) : DEFAULT_TERM_ID;
  const hasExplicitClass = Boolean(gradeParam || sectionParam);
  const validView: AppView =
    viewParam && VALID_APP_VIEWS.includes(viewParam as AppView)
      ? (viewParam as AppView)
      : 'report';

  return {
    mode: isTeacherMode ? 'teacher' : 'admin',
    subject,
    grade,
    section,
    term: validTerm,
    hasExplicitTerm,
    hasExplicitClass,
    isTargetedLink: isTeacherMode && Boolean(modeParam === 'teacher' || hasExplicitTeacherParams),
    isAdminLink,
    initialView: isAdminLink ? validView : 'scores',
  };
}

const CUSTOM_SHARE_BASE_URL_KEY = 'hsvr_teacher_share_base_url';
export const TEACHER_SHARE_PATH_SLUG = 'Teacher_Portal';

function stripSchoolSlugSuffix(cleanPath: string): string {
  return cleanPath
    .replace(/\/(?:Teacher_Portal|Veal_Renh_High_school)$/i, '')
    .replace(/\/+$/, '');
}

export function getCustomTeacherShareBaseUrl(): string {
  try {
    if (typeof window === 'undefined') return '';
    return (window.localStorage.getItem(CUSTOM_SHARE_BASE_URL_KEY) ?? '').trim();
  } catch {
    return '';
  }
}

export function setCustomTeacherShareBaseUrl(rawUrl: string): void {
  try {
    if (typeof window === 'undefined') return;
    const clean = rawUrl.trim().replace(/\/+$/, '');
    if (!clean) {
      window.localStorage.removeItem(CUSTOM_SHARE_BASE_URL_KEY);
      window.dispatchEvent(new Event('hsvr-share-base-url-changed'));
      return;
    }
    const parsed = new URL(clean);
    const strippedPath =
      parsed.pathname === '/' ? '' : stripSchoolSlugSuffix(parsed.pathname.replace(/\/+$/, ''));
    const normalized = `${parsed.origin}${strippedPath}`;
    window.localStorage.setItem(CUSTOM_SHARE_BASE_URL_KEY, normalized);
    window.dispatchEvent(new Event('hsvr-share-base-url-changed'));
  } catch {
    // Ignore invalid URL storage writes
  }
}

export function isUsingDevPreviewOrigin(): boolean {
  if (typeof window === 'undefined') return false;
  return window.location.hostname.startsWith('ais-dev-');
}

export function isAiStudioPreviewUrl(rawUrl: string): boolean {
  try {
    const parsed = new URL(rawUrl);
    const host = parsed.hostname.toLowerCase();
    return host.startsWith('ais-dev-') || host.startsWith('ais-pre-');
  } catch {
    return false;
  }
}

export function classifyInvalidShareBaseUrl(rawUrl: string): string | null {
  const trimmed = rawUrl.trim();
  if (!trimmed) return null;
  let parsed: URL;
  try {
    parsed = new URL(trimmed);
  } catch {
    return 'ទម្រង់ URL មិនត្រឹមត្រូវទេ (ឧ. https://school-score-....run.app)។';
  }
  if (!/^https?:$/i.test(parsed.protocol)) {
    return 'សូមបញ្ចូលតំណ URL ដែលចាប់ផ្តើមដោយ https:// ។';
  }
  const host = parsed.hostname.toLowerCase();
  if (host.startsWith('ais-dev-') || host.startsWith('ais-pre-')) {
    return 'តំណ ais-dev- / ais-pre- ត្រូវការឱ្យបើក Share (Anyone with the link) ឬប្រើតំណ Cloud Run បន្ទាប់ពីចុច Publish។';
  }
  if (host === 'script.google.com' || host === 'script.googleusercontent.com') {
    return 'នេះជាតំណ Apps Script សម្រាប់បញ្ជូនពិន្ទុ Live នៅខាងក្រោយប៉ុណ្ណោះ មិនមែនជាតំណបើកកម្មវិធីសម្រាប់គ្រូទេ (បើផ្ញើឱ្យគ្រូនឹងចេញ Google ថាស មិនអាចបើកឯកសារបាន)។';
  }
  if (host === 'drive.google.com' || host === 'docs.google.com') {
    return 'នេះជាតំណ Google Drive / Google Sheet មិនមែនជាតំណបើកកម្មវិធីសម្រាប់គ្រូទេ (បើផ្ញើឱ្យគ្រូនឹងចេញ Google ថាស មិនអាចបើកឯកសារបាន)។';
  }
  if (host === 'ai.studio' || host === 'aistudio.google.com') {
    return 'តំណ AI Studio (ai.studio / aistudio.google.com) មិនមែនជាតំណ Shared App URL ផ្ទាល់សម្រាប់ចូលប្រអប់ពិន្ទុទេ — សូមបើកពីតំណ Publish (https://...run.app) ឬទុកប្រអប់នេះទទេ។';
  }
  return null;
}

export function isUnreachableTeacherShareUrl(rawUrl: string): boolean {
  return isAiStudioPreviewUrl(rawUrl) || Boolean(classifyInvalidShareBaseUrl(rawUrl));
}

export function buildLocalPreviewUrl(options: {
  mode: 'teacher' | 'admin';
  view?: AppView;
  subject?: SubjectId;
  grade?: GradeLevel;
  section?: string;
  term?: string;
  autoTerm?: boolean;
}): string {
  if (typeof window === 'undefined') return '';
  const origin = window.location.origin.replace(/\/+$/, '');
  const params = new URLSearchParams();
  params.set('mode', options.mode);
  if (options.mode === 'admin') {
    const targetView: AppView =
      options.view && VALID_APP_VIEWS.includes(options.view) ? options.view : 'report';
    params.set('view', targetView);
  } else {
    if (options.subject) params.set('subject', options.subject);
    if (options.grade) params.set('grade', options.grade);
    if (options.section) params.set('section', normalizeSection(options.section));
    const useAutoTerm = options.autoTerm ?? !options.term;
    if (!useAutoTerm && options.term && options.term !== 'auto') {
      params.set('term', options.term);
    }
  }
  return `${origin}/?${params.toString()}`;
}

export function resolveTeacherShareBaseUrl(customBaseUrl?: string): string {
  const override = (customBaseUrl ?? getCustomTeacherShareBaseUrl()).trim().replace(/\/+$/, '');
  if (override && /^https?:\/\//i.test(override) && !classifyInvalidShareBaseUrl(override)) {
    try {
      const parsed = new URL(override);
      const strippedPath =
        parsed.pathname === '/' ? '' : stripSchoolSlugSuffix(parsed.pathname.replace(/\/+$/, ''));
      return `${parsed.origin}${strippedPath}`;
    } catch {
      // Fall through to window.location resolution
    }
  }

  if (typeof window === 'undefined') return '';

  const { origin, hostname } = window.location;
  const publicOrigin = hostname.startsWith('ais-dev-')
    ? origin.replace('://ais-dev-', '://ais-pre-')
    : origin;
  return publicOrigin.replace(/\/+$/, '');
}

export function buildTeacherShareUrl(options?: {
  subject?: SubjectId;
  grade?: GradeLevel;
  section?: string;
  term?: string;
  autoTerm?: boolean;
  customBaseUrl?: string;
}): string {
  const baseUrl = resolveTeacherShareBaseUrl(options?.customBaseUrl).replace(/\/+$/, '');
  const params = new URLSearchParams();
  params.set('mode', 'teacher');
  if (options?.subject) params.set('subject', options.subject);
  if (options?.grade) params.set('grade', options.grade);
  if (options?.section) params.set('section', normalizeSection(options.section));
  const useAutoTerm = options?.autoTerm ?? !options?.term;
  if (!useAutoTerm && options?.term && options.term !== 'auto') {
    params.set('term', options.term);
  }
  let hasSubPath = false;
  try {
    const parsed = new URL(baseUrl);
    hasSubPath = parsed.pathname.length > 1;
  } catch {
    hasSubPath = false;
  }
  return `${baseUrl}${hasSubPath ? '' : '/'}?${params.toString()}`;
}

export function buildTeacherTelegramMessage(options: {
  subject?: SubjectId;
  grade?: GradeLevel;
  section?: string;
  term?: string;
  autoTerm?: boolean;
  customBaseUrl?: string;
  teacherName?: string;
  schoolName?: string;
}): string {
  const url = buildTeacherShareUrl(options);
  const termLabel = TERMS.find((t) => t.id === options.term)?.label ?? '';
  const useAutoTerm = options.autoTerm ?? !options.term;
  const activeSchoolName = options.schoolName?.trim() || DEFAULT_SCHOOL_NAME;
  const parts: string[] = [`${activeSchoolName} — សូមគោរពអញ្ជើញលោកគ្រូ អ្នកគ្រូបញ្ចូលពិន្ទុ`];
  if (options.teacherName?.trim()) {
    parts.push(`គ្រូបង្រៀន៖ ${options.teacherName.trim()}`);
  }
  if (options.subject) {
    parts.push(`មុខវិជ្ជា៖ ${SUBJECT_MAP[options.subject].name}`);
  }
  if (options.grade && options.section) {
    parts.push(`ថ្នាក់ទី៖ ${formatClassLabel(options.grade, options.section)}`);
  } else if (options.grade) {
    parts.push(`កម្រិតថ្នាក់ទី៖ ${options.grade}`);
  }
  if (termLabel) {
    parts.push(
      useAutoTerm
        ? `សម័យកាល៖ ${termLabel} (ប្តូរខែស្វ័យប្រវត្តិ · រក្សាទុកលីងនេះប្រើបានរហូត)`
        : `សម័យកាល៖ ${termLabel}`
    );
  }
  parts.push(`លីងបញ្ចូលពិន្ទុអចិន្ត្រៃយ៍៖ ${url}`);
  return parts.join('\n');
}

export function buildAdminShareUrl(options?: {
  view?: AppView;
  term?: string;
  customBaseUrl?: string;
}): string {
  const baseUrl = resolveTeacherShareBaseUrl(options?.customBaseUrl).replace(/\/+$/, '');
  const params = new URLSearchParams();
  params.set('mode', 'admin');
  const targetView: AppView =
    options?.view && VALID_APP_VIEWS.includes(options.view) ? options.view : 'report';
  params.set('view', targetView);
  if (options?.term && options.term !== 'auto') {
    params.set('term', options.term);
  }
  let hasSubPath = false;
  try {
    const parsed = new URL(baseUrl);
    hasSubPath = parsed.pathname.length > 1;
  } catch {
    hasSubPath = false;
  }
  return `${baseUrl}${hasSubPath ? '' : '/'}?${params.toString()}`;
}

export function buildAdminTelegramMessage(options: {
  view?: AppView;
  term?: string;
  schoolName?: string;
  adminEmails?: string[];
  customBaseUrl?: string;
}): string {
  const url = buildAdminShareUrl({
    view: options.view,
    term: options.term,
    customBaseUrl: options.customBaseUrl,
  });
  const activeSchoolName = options.schoolName?.trim() || DEFAULT_SCHOOL_NAME;
  const viewOption =
    ADMIN_SHARE_VIEW_OPTIONS.find((item) => item.id === (options.view ?? 'report')) ??
    ADMIN_SHARE_VIEW_OPTIONS[0];
  const parts: string[] = [
    `${activeSchoolName} — សូមគោរពអញ្ជើញគណៈគ្រប់គ្រង និងរដ្ឋបាលសាលាចូលប្រើប្រាស់ប្រព័ន្ធ`,
    `ផ្នែកបើកផ្ទាល់៖ ${viewOption.label}`,
  ];
  const cleanAdmins = (options.adminEmails ?? []).map((e) => e.trim()).filter(Boolean);
  if (cleanAdmins.length > 0) {
    parts.push(`គណនី Google ដែលមានសិទ្ធិ៖ ${cleanAdmins.join(', ')}`);
  }
  parts.push('វិធីចូលប្រើ៖ ចុចលីងខាងក្រោម រួចចុច «ចូលគណនី Google Email»');
  parts.push(`លីងអចិន្ត្រៃយ៍សម្រាប់រដ្ឋបាលសាលា៖ ${url}`);
  return parts.join('\n');
}

export async function copyTextToClipboard(text: string): Promise<boolean> {
  try {
    if (navigator.clipboard && window.isSecureContext) {
      await navigator.clipboard.writeText(text);
      return true;
    }
  } catch {
    // Fallback below
  }
  try {
    const textarea = document.createElement('textarea');
    textarea.value = text;
    textarea.style.position = 'fixed';
    textarea.style.left = '-9999px';
    document.body.appendChild(textarea);
    textarea.focus();
    textarea.select();
    const ok = document.execCommand('copy');
    document.body.removeChild(textarea);
    return ok;
  } catch {
    return false;
  }
}
