import { useEffect, useState } from 'react';
import { doc, getDoc } from 'firebase/firestore';
import { BookOpenCheck, FileSpreadsheet, ClipboardCheck, ShieldCheck } from 'lucide-react';
import {
  DEFAULT_SCHOOL_LOCATION,
  DEFAULT_SCHOOL_NAME,
  DEFAULT_SCHOOL_SUBTITLE,
  formatClassLabel,
  SCHOOL_ID,
  SUBJECT_MAP,
  TERMS,
} from '../constants/school';
import { db } from '../lib/firebase';
import schoolLogoImg from '../assets/school-logo.jpg';
import { ADMIN_SHARE_VIEW_OPTIONS, type TeacherLinkParams } from '../lib/links';
import type { SchoolConfig } from '../types/school';

interface AuthScreenProps {
  initialLink: TeacherLinkParams;
  signingIn: boolean;
  authError: string | null;
  onSignIn: () => void;
  onEnterTeacherMode: () => void;
}

export function AuthScreen({
  initialLink,
  signingIn,
  authError,
  onSignIn,
  onEnterTeacherMode,
}: AuthScreenProps) {
  const [schoolName, setSchoolName] = useState(DEFAULT_SCHOOL_NAME);
  const [schoolSubtitle, setSchoolSubtitle] = useState(DEFAULT_SCHOOL_SUBTITLE);
  const [schoolLocation, setSchoolLocation] = useState(DEFAULT_SCHOOL_LOCATION);

  useEffect(() => {
    let active = true;
    void getDoc(doc(db, 'school_config', SCHOOL_ID))
      .then((snap) => {
        if (!active || !snap.exists()) return;
        const data = snap.data() as Partial<SchoolConfig>;
        if (data.schoolName?.trim()) setSchoolName(data.schoolName.trim());
        if (data.schoolSubtitle?.trim()) setSchoolSubtitle(data.schoolSubtitle.trim());
        if (data.schoolLocation?.trim()) setSchoolLocation(data.schoolLocation.trim());
      })
      .catch(() => {
        // Fallback cleanly to defaults
      });
    return () => {
      active = false;
    };
  }, []);

  const targetSubjectName = SUBJECT_MAP[initialLink.subject]?.name;
  const targetTermLabel = TERMS.find((t) => t.id === initialLink.term)?.label;
  const targetAdminView =
    ADMIN_SHARE_VIEW_OPTIONS.find((opt) => opt.id === initialLink.initialView) ??
    ADMIN_SHARE_VIEW_OPTIONS[0];

  const googleLogoSvg = (
    <svg className="w-5 h-5 shrink-0" viewBox="0 0 24 24" aria-hidden="true">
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

  return (
    <div className="min-h-[100dvh] w-full bg-[#F4F6FA] flex flex-col pt-safe pb-safe px-safe">
      <div className="h-[3px] w-full bg-gradient-to-r from-[#102454] via-[#C89B2B] to-[#102454]" />
      <header className="w-full border-b border-slate-200/80 bg-white">
        <div className="max-w-5xl mx-auto px-4 sm:px-6 h-15 sm:h-16 flex items-center justify-between gap-4">
          <div className="flex items-center gap-3 min-w-0">
            <div className="w-9 h-9 sm:w-10 sm:h-10 rounded-xl bg-[#102454] border border-[#C89B2B]/60 overflow-hidden shrink-0 shadow-xs">
              <img
                src={schoolLogoImg}
                alt={schoolName}
                className="w-full h-full object-cover object-center block"
              />
            </div>
            <div className="min-w-0">
              <span className="font-khmer-heading text-base sm:text-lg font-bold text-[#102454] truncate block leading-tight">
                {schoolName}
              </span>
              <span className="text-[11px] text-slate-500 hidden sm:block truncate">
                {schoolLocation}
              </span>
            </div>
          </div>
          <span className="text-xs sm:text-sm font-medium text-slate-600 whitespace-nowrap shrink-0 hidden sm:inline">
            ប្រព័ន្ធគ្រប់គ្រងពិន្ទុសិស្ស
          </span>
        </div>
      </header>

      <main className="flex-1 flex items-center justify-center px-3.5 py-6 sm:px-6 sm:py-12">
        <div className="max-w-5xl w-full grid grid-cols-1 lg:grid-cols-12 gap-6 sm:gap-8 items-stretch">
          <section className="lg:col-span-7 surface-card rounded-2xl overflow-hidden flex flex-col justify-between">
            <div className="p-5 sm:p-8 space-y-4">
              <div className="inline-flex items-center gap-2 text-xs sm:text-sm font-semibold text-amber-700 tracking-wide">
                <span>វិបផតថលសាលារៀន · ប្រព័ន្ធស្រង់ពិន្ទុឌីជីថល</span>
              </div>
              <h1 className="font-khmer-heading text-2xl sm:text-3xl font-bold text-[#102454] leading-snug text-balance">
                {schoolName}
              </h1>
              <p className="text-xs sm:text-sm font-medium text-slate-500">
                {schoolLocation}
              </p>
              <p className="text-[15px] sm:text-base text-slate-600 leading-relaxed pt-1">
                {schoolSubtitle} — រចនាឡើងសម្រាប់សាលារៀនគ្រប់ទីកន្លែងដើម្បីឱ្យលោកគ្រូ អ្នកគ្រូបញ្ចូលពិន្ទុបានរហ័ស ភ្ជាប់ Google Sheets តាមខែដែលមានស្រាប់ និងប្តូរឈ្មោះសាលាបានភ្លាមៗបន្ទាប់ពីចូលគណនី Google។
              </p>
            </div>

            <div className="px-5 sm:px-8 pb-6 sm:pb-8">
              <div className="grid grid-cols-1 sm:grid-cols-3 pt-5 border-t border-slate-200/80 gap-5 sm:gap-0 sm:divide-x divide-slate-200/80">
                <div className="sm:pr-4 space-y-1.5">
                  <div className="w-8 h-8 rounded-lg bg-[#142B63]/8 text-[#142B63] flex items-center justify-center">
                    <BookOpenCheck className="w-4 h-4" />
                  </div>
                  <div className="text-[15px] font-bold text-slate-900">២០ មុខវិជ្ជាពេញលេញ</div>
                  <p className="text-xs sm:text-sm text-slate-600 leading-relaxed">
                    ជ្រើសរើសមុខវិជ្ជា ថ្នាក់ និងផ្នែក រួចចុច Enter រក្សាទុកស្វ័យប្រវត្តិ
                  </p>
                </div>
                <div className="sm:px-4 space-y-1.5">
                  <div className="w-8 h-8 rounded-lg bg-emerald-50 text-emerald-700 flex items-center justify-center">
                    <FileSpreadsheet className="w-4 h-4" />
                  </div>
                  <div className="text-[15px] font-bold text-slate-900">តភ្ជាប់ Google Sheets</div>
                  <p className="text-xs sm:text-sm text-slate-600 leading-relaxed">
                    បញ្ជូនពិន្ទុ និងនាំចូលបញ្ជីឈ្មោះសិស្សពី Excel បានរហ័ស
                  </p>
                </div>
                <div className="sm:pl-4 space-y-1.5">
                  <div className="w-8 h-8 rounded-lg bg-amber-50 text-amber-700 flex items-center justify-center">
                    <ClipboardCheck className="w-4 h-4" />
                  </div>
                  <div className="text-[15px] font-bold text-slate-900">របាយការណ៍រដ្ឋបាល</div>
                  <p className="text-xs sm:text-sm text-slate-600 leading-relaxed">
                    ពិនិត្យថ្នាក់បានបំពេញ និងថ្នាក់មិនទាន់បំពេញភ្លាមៗ
                  </p>
                </div>
              </div>
            </div>
          </section>

          <section className="lg:col-span-5 surface-card rounded-2xl overflow-hidden flex flex-col justify-between">
            <div>
              <div className="bg-[#102454] px-6 sm:px-7 py-5 border-b-2 border-[#C89B2B]/70 flex items-center gap-3 text-white">
                <div className="w-9 h-9 rounded-xl bg-white/10 border border-[#C89B2B]/40 flex items-center justify-center shrink-0">
                  <ShieldCheck className="w-5 h-5 text-[#FDE68A]" />
                </div>
                <div>
                  <h2 className="font-khmer-heading text-lg sm:text-xl font-bold text-white leading-tight">
                    ចូលប្រើប្រាស់ប្រព័ន្ធ
                  </h2>
                  <p className="text-xs text-slate-300">
                    {initialLink.isAdminLink
                      ? 'សម្រាប់គណៈគ្រប់គ្រង និងរដ្ឋបាលសាលារៀន'
                      : 'សម្រាប់គ្រូមុខវិជ្ជា និងរដ្ឋបាលសាលា'}
                  </p>
                </div>
              </div>

              <div className="p-6 sm:p-7 space-y-4">
                {initialLink.isAdminLink ? (
                  <div className="p-4 rounded-xl bg-slate-50 border border-slate-200/90 space-y-1.5">
                    <div className="text-xs font-semibold text-[#142B63]">
                      អ្នកកំពុងបើកលីងសម្រាប់រដ្ឋបាលសាលារៀន
                    </div>
                    <div className="text-base font-bold text-[#102454]">
                      {targetAdminView.label}
                    </div>
                    <p className="text-xs sm:text-[13px] text-slate-600 leading-relaxed">
                      សូមចុចប៊ូតុង «ចូលគណនី Google Email» ខាងក្រោម ដោយប្រើអ៊ីមែលដែលសាលាបានអនុញ្ញាតជា Admin ដើម្បីចូលគ្រប់គ្រង និងពិនិត្យរបាយការណ៍។
                    </p>
                  </div>
                ) : initialLink.isTargetedLink ? (
                  <div className="p-4 rounded-xl bg-slate-50 border border-slate-200/90 space-y-1.5">
                    <div className="text-xs font-semibold text-amber-700">
                      អ្នកកំពុងបើកលីងបញ្ចូលពិន្ទុសម្រាប់
                    </div>
                    <div className="text-base font-bold text-[#102454]">
                      មុខវិជ្ជា {targetSubjectName} · ថ្នាក់{' '}
                      {formatClassLabel(initialLink.grade, initialLink.section)}
                    </div>
                    {targetTermLabel && (
                      <div className="text-sm text-slate-700">{targetTermLabel}</div>
                    )}
                  </div>
                ) : (
                  <p className="text-[15px] text-slate-600 leading-relaxed">
                    លោកគ្រូ អ្នកគ្រូអាចចុចចូលបញ្ចូលពិន្ទុបានភ្លាមៗដោយមិនបាច់ប្រើ Email ឬចូលគណនី Google សម្រាប់រដ្ឋបាលសាលារៀន។
                  </p>
                )}

                {authError && (
                  <div className="p-3.5 rounded-xl bg-rose-50 border border-rose-200 text-sm text-rose-700 leading-relaxed">
                    {authError}
                  </div>
                )}
              </div>
            </div>

            <div className="px-6 sm:px-7 pb-6 sm:pb-7 space-y-4">
              {initialLink.isAdminLink ? (
                <>
                  <button
                    type="button"
                    disabled={signingIn}
                    onClick={onSignIn}
                    className="w-full min-h-[48px] flex items-center justify-center gap-3 px-4 py-3 text-[15px] sm:text-base font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] active:scale-[0.99] shadow-xs disabled:opacity-60 transition-all cursor-pointer"
                  >
                    <span className="w-7 h-7 rounded-lg bg-white flex items-center justify-center shrink-0">
                      {googleLogoSvg}
                    </span>
                    {signingIn
                      ? 'កំពុងភ្ជាប់គណនី Google...'
                      : 'ចូលគណនី Google Email (រដ្ឋបាលសាលា)'}
                  </button>

                  <div className="flex items-center gap-3 text-xs sm:text-sm text-slate-500">
                    <div className="h-px flex-1 bg-slate-200" />
                    <span>ឬសម្រាប់គ្រូមុខវិជ្ជា</span>
                    <div className="h-px flex-1 bg-slate-200" />
                  </div>

                  <button
                    type="button"
                    onClick={onEnterTeacherMode}
                    className="w-full min-h-[46px] flex items-center justify-center gap-2.5 px-4 py-3 text-[15px] font-medium text-slate-800 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 hover:border-slate-400 shadow-xs transition-all cursor-pointer"
                  >
                    <BookOpenCheck className="w-5 h-5 shrink-0 text-[#142B63]" />
                    ចូលបញ្ចូលពិន្ទុសម្រាប់គ្រូ (មិនបាច់ប្រើ Email)
                  </button>
                </>
              ) : (
                <>
                  <button
                    type="button"
                    onClick={onEnterTeacherMode}
                    className="w-full min-h-[48px] flex items-center justify-center gap-2.5 px-4 py-3 text-[15px] sm:text-base font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] active:scale-[0.99] transition-all shadow-xs cursor-pointer"
                  >
                    <BookOpenCheck className="w-5 h-5 shrink-0 text-[#FDE68A]" />
                    ចូលបញ្ចូលពិន្ទុសម្រាប់គ្រូ (មិនបាច់ប្រើ Email)
                  </button>

                  <div className="flex items-center gap-3 text-xs sm:text-sm text-slate-500">
                    <div className="h-px flex-1 bg-slate-200" />
                    <span>ឬសម្រាប់រដ្ឋបាលសាលា</span>
                    <div className="h-px flex-1 bg-slate-200" />
                  </div>

                  <button
                    type="button"
                    disabled={signingIn}
                    onClick={onSignIn}
                    className="w-full min-h-[46px] flex items-center justify-center gap-3 px-4 py-3 text-[15px] font-medium text-slate-800 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 hover:border-slate-400 shadow-xs disabled:opacity-60 transition-all cursor-pointer"
                  >
                    {googleLogoSvg}
                    {signingIn
                      ? 'កំពុងភ្ជាប់គណនី Google...'
                      : 'ចូលគណនី Google Email (កំណត់ឈ្មោះសាលា / Google Sheets)'}
                  </button>
                </>
              )}

              <p className="text-xs sm:text-sm text-slate-500 text-center leading-relaxed pt-1">
                {initialLink.isAdminLink
                  ? 'គណនី Google Email ដែលបានអនុញ្ញាតជា Admin នឹងចូលដល់ផ្ទាំងគ្រប់គ្រងរដ្ឋបាលភ្លាមៗ — ឬអាចចូលបញ្ចូលពិន្ទុសម្រាប់គ្រូ។'
                  : 'ចូលដោយ Google Email ដើម្បីកំណត់ឈ្មោះសាលារបស់អ្នក និងភ្ជាប់ Google Sheet — ឬចូលបញ្ចូលពិន្ទុសម្រាប់គ្រូដោយមិនបាច់មាន Email។'}
              </p>
            </div>
          </section>
        </div>
      </main>
    </div>
  );
}
