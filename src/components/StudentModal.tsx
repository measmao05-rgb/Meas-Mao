import React, { useEffect, useState } from 'react';
import { X } from 'lucide-react';
import {
  DEFAULT_SECTIONS,
  formatGradeOptionLabel,
  getDefaultSectionForGrade,
  getStrictSectionsForGrade,
  GRADES,
  isSectionAllowedForGrade,
  normalizeSection,
  VALIDATION_LIMITS,
} from '../constants/school';
import type { Gender, GradeLevel, Student, StudentInput } from '../types/school';

interface StudentModalProps {
  open: boolean;
  mode: 'create' | 'edit';
  initialStudent?: Student | null;
  defaultGrade?: GradeLevel;
  defaultSection?: string;
  lockClass?: boolean;
  onClose: () => void;
  onSubmit: (input: StudentInput) => Promise<void>;
}

export function StudentModal({
  open,
  mode,
  initialStudent,
  defaultGrade = '7',
  defaultSection = 'A',
  lockClass = false,
  onClose,
  onSubmit,
}: StudentModalProps) {
  const [studentCode, setStudentCode] = useState('');
  const [fullName, setFullName] = useState('');
  const [gender, setGender] = useState<Gender>('ប្រុស');
  const [dob, setDob] = useState('');
  const [grade, setGrade] = useState<GradeLevel>(defaultGrade);
  const [section, setSection] = useState(defaultSection);
  const [submitting, setSubmitting] = useState(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    if (!open) return;
    setError(null);
    if (mode === 'edit' && initialStudent) {
      setStudentCode(initialStudent.studentCode || '');
      setFullName(initialStudent.fullName);
      setGender(initialStudent.gender);
      setDob(initialStudent.dob || '');
      setGrade(initialStudent.grade);
      setSection(getDefaultSectionForGrade(initialStudent.grade, initialStudent.section));
    } else {
      setStudentCode('');
      setFullName('');
      setGender('ប្រុស');
      setDob('');
      setGrade(defaultGrade);
      setSection(getDefaultSectionForGrade(defaultGrade, defaultSection));
    }
  }, [open, mode, initialStudent, defaultGrade, defaultSection]);

  if (!open) return null;

  const strictSections = getStrictSectionsForGrade(grade);

  const handleGradeChange = (nextGrade: GradeLevel) => {
    setGrade(nextGrade);
    setSection((prev) => getDefaultSectionForGrade(nextGrade, prev));
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    const trimmedName = fullName.trim();
    const cleanSection = normalizeSection(section);

    if (!trimmedName) {
      setError('សូមបញ្ចូលគោត្តនាម និងនាមសិស្ស');
      return;
    }
    if (!cleanSection || !VALIDATION_LIMITS.sectionPattern.test(cleanSection)) {
      setError('សូមបញ្ចូលផ្នែកនៃថ្នាក់ឱ្យបានត្រឹមត្រូវ (ឧ. A, B, C)');
      return;
    }
    if (!isSectionAllowedForGrade(grade, cleanSection)) {
      setError(
        `ថ្នាក់ទី ${grade} អនុញ្ញាតតែផ្នែក ${strictSections ? strictSections.join(', ') : ''} ប៉ុណ្ណោះ`
      );
      return;
    }

    setSubmitting(true);
    setError(null);
    try {
      await onSubmit({
        studentCode: studentCode.trim(),
        fullName: trimmedName,
        gender,
        dob: dob.trim(),
        grade,
        section: cleanSection,
      });
      onClose();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'មិនអាចរក្សាទុកព័ត៌មានសិស្សបានទេ');
    } finally {
      setSubmitting(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-[2px] flex items-end sm:items-center justify-center p-0 sm:p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="student-modal-title"
    >
      <div className="bg-white border border-slate-200 rounded-t-2xl sm:rounded-2xl w-full max-w-lg max-h-[92dvh] overflow-y-auto pb-safe shadow-2xl">
        <div className="px-6 py-4 bg-[#102454] border-b-2 border-[#C89B2B]/65 text-white flex items-center justify-between">
          <h2
            id="student-modal-title"
            className="font-khmer-heading text-lg font-bold text-white"
          >
            {mode === 'create' ? 'បន្ថែមឈ្មោះសិស្សថ្មី' : 'កែសម្រួលព័ត៌មានសិស្ស'}
          </h2>
          <button
            type="button"
            onClick={onClose}
            className="p-2 rounded-lg text-slate-300 hover:text-white hover:bg-white/10 transition-colors cursor-pointer"
            aria-label="បិទ"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="p-6 space-y-5">
          {error && (
            <div className="p-3.5 rounded-lg bg-rose-50 border border-rose-200 text-sm text-rose-700">
              {error}
            </div>
          )}

          <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
            <div className="sm:col-span-2 space-y-1.5">
              <label className="block text-sm font-semibold text-slate-800">
                គោត្តនាម និងនាមសិស្ស <span className="text-rose-600">*</span>
              </label>
              <input
                type="text"
                autoFocus
                required
                maxLength={VALIDATION_LIMITS.fullNameMax}
                value={fullName}
                onChange={(e) => setFullName(e.target.value)}
                placeholder="ឧ. សុខ ដារ៉ា"
                className="w-full h-11 px-3.5 text-base bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#1E3A8A]/20 focus:border-[#1E3A8A]"
              />
            </div>

            <div className="space-y-1.5">
              <label className="block text-sm font-semibold text-slate-800">អត្តលេខ (បើមាន)</label>
              <input
                type="text"
                maxLength={VALIDATION_LIMITS.studentCodeMax}
                value={studentCode}
                onChange={(e) => setStudentCode(e.target.value)}
                placeholder="STD-001"
                className="w-full h-11 px-3.5 text-base font-numeric bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#1E3A8A]/20 focus:border-[#1E3A8A]"
              />
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <div className="space-y-1.5">
              <label className="block text-sm font-semibold text-slate-800">
                ភេទ <span className="text-rose-600">*</span>
              </label>
              <div className="grid grid-cols-2 gap-2 p-1 bg-slate-100 rounded-lg">
                {(['ប្រុស', 'ស្រី'] as Gender[]).map((g) => (
                  <button
                    key={g}
                    type="button"
                    onClick={() => setGender(g)}
                    className={`h-9 text-base font-medium rounded-md transition-colors cursor-pointer ${
                      gender === g
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    {g}
                  </button>
                ))}
              </div>
            </div>

            <div className="space-y-1.5">
              <label className="block text-sm font-semibold text-slate-800">ថ្ងៃខែឆ្នាំកំណើត</label>
              <input
                type="date"
                value={dob}
                onChange={(e) => setDob(e.target.value)}
                className="w-full h-11 px-3.5 text-base font-numeric bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#1E3A8A]/20 focus:border-[#1E3A8A]"
              />
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <div className="space-y-1.5">
              <label className="block text-sm font-semibold text-slate-800">
                កម្រិតថ្នាក់ <span className="text-rose-600">*</span>
              </label>
              <select
                value={grade}
                disabled={lockClass}
                onChange={(e) => handleGradeChange(e.target.value as GradeLevel)}
                className="w-full h-11 px-3.5 text-base bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#1E3A8A]/20 focus:border-[#1E3A8A] disabled:bg-slate-100 disabled:text-slate-600"
              >
                {GRADES.map((g) => (
                  <option key={g} value={g}>
                    {formatGradeOptionLabel(g)}
                  </option>
                ))}
              </select>
            </div>

            <div className="space-y-1.5">
              <label className="block text-sm font-semibold text-slate-800">
                ផ្នែកនៃថ្នាក់ <span className="text-rose-600">*</span>
              </label>
              {strictSections || lockClass ? (
                <select
                  value={section}
                  disabled={lockClass}
                  onChange={(e) => setSection(e.target.value)}
                  className="w-full h-11 px-3.5 text-base uppercase bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#1E3A8A]/20 focus:border-[#1E3A8A] disabled:bg-slate-100 disabled:text-slate-600"
                >
                  {(strictSections ?? [section]).map((sec) => (
                    <option key={sec} value={sec}>
                      ផ្នែក {sec}
                    </option>
                  ))}
                </select>
              ) : (
                <>
                  <input
                    type="text"
                    list="section-suggestions"
                    required
                    maxLength={VALIDATION_LIMITS.sectionMax}
                    value={section}
                    onChange={(e) => setSection(e.target.value.toUpperCase())}
                    placeholder="ឧ. A, B, C"
                    className="w-full h-11 px-3.5 text-base uppercase bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#1E3A8A]/20 focus:border-[#1E3A8A]"
                  />
                  <datalist id="section-suggestions">
                    {DEFAULT_SECTIONS.map((sec) => (
                      <option key={sec} value={sec} />
                    ))}
                  </datalist>
                </>
              )}
            </div>
          </div>

          <div className="pt-4 border-t border-slate-100 flex items-center justify-end gap-3">
            <button
              type="button"
              onClick={onClose}
              className="h-11 px-5 text-base font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors cursor-pointer whitespace-nowrap"
            >
              បោះបង់
            </button>
            <button
              type="submit"
              disabled={submitting}
              className="h-11 px-6 text-base font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] disabled:opacity-60 transition-colors cursor-pointer whitespace-nowrap"
            >
              {submitting
                ? 'កំពុងរក្សាទុក...'
                : mode === 'create'
                ? 'បន្ថែមសិស្ស'
                : 'រក្សាទុកការកែប្រែ'}
            </button>
          </div>
        </form>
      </div>
    </div>
  );
}
