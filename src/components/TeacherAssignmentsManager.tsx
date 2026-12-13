import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  Check,
  Copy,
  Download,
  Keyboard,
  Loader2,
  QrCode,
  Search,
} from 'lucide-react';
import {
  buildAssignmentDocId,
  compareGrades,
  formatClassLabel,
  formatGradeOptionLabel,
  getDefaultSectionForGrade,
  getSectionOptionsForGrade,
  getSubjectMaxScore,
  GRADES,
  SUBJECTS,
  VALIDATION_LIMITS,
} from '../constants/school';
import type { ResolvedTeacherOption } from '../constants/teacherSchedule';
import { exportTeacherAssignmentsExcel } from '../lib/excel';
import { buildTeacherShareUrl, copyTextToClipboard } from '../lib/links';
import { TeacherQrModal } from './TeacherQrCode';
import type {
  ClassGroup,
  GradeLevel,
  SubjectId,
  TeacherAssignment,
} from '../types/school';

interface TeacherAssignmentsManagerProps {
  classGroups: ClassGroup[];
  availableSectionsByGrade: Map<string, Set<string>>;
  teacherAssignments: TeacherAssignment[];
  teacherAssignmentsByDocId: Map<string, TeacherAssignment>;
  uniqueTeacherNames: string[];
  teacherRoster?: ResolvedTeacherOption[];
  selectedTerm: string;
  schoolName?: string;
  onSaveAssignment: (params: {
    grade: GradeLevel;
    section: string;
    subjectId: SubjectId;
    teacherName: string;
  }) => Promise<void>;
  loading: boolean;
}

type SaveStatus = 'idle' | 'saving' | 'saved' | 'error';
type ViewTab = 'by_class' | 'matrix';

export function TeacherAssignmentsManager({
  classGroups,
  availableSectionsByGrade,
  teacherAssignments,
  teacherAssignmentsByDocId,
  uniqueTeacherNames,
  teacherRoster,
  selectedTerm,
  schoolName,
  onSaveAssignment,
  loading,
}: TeacherAssignmentsManagerProps) {
  const [viewTab, setViewTab] = useState<ViewTab>('by_class');
  const [selectedGrade, setSelectedGrade] = useState<GradeLevel>(
    classGroups[0]?.grade ?? '7'
  );
  const [selectedSection, setSelectedSection] = useState<string>(
    classGroups[0]?.section ?? 'A'
  );
  const [searchTeacher, setSearchTeacher] = useState('');
  const [draftNames, setDraftNames] = useState<Record<string, string>>({});
  const [rowStatus, setRowStatus] = useState<Record<string, SaveStatus>>({});
  const [copiedId, setCopiedId] = useState<string | null>(null);
  const [qrModalTarget, setQrModalTarget] = useState<{
    subjectId: SubjectId;
    subjectName: string;
    teacherName: string;
    url: string;
  } | null>(null);

  const inputRefs = useRef<Record<string, HTMLInputElement | null>>({});
  const debounceTimers = useRef<Record<string, ReturnType<typeof setTimeout>>>({});
  const dirtyFlags = useRef<Record<string, boolean>>({});

  useEffect(() => {
    Object.values(debounceTimers.current).forEach((t) => clearTimeout(t));
    debounceTimers.current = {};
    dirtyFlags.current = {};
    setDraftNames({});
    setRowStatus({});
  }, [selectedGrade, selectedSection]);

  const sectionOptions = useMemo(() => {
    return getSectionOptionsForGrade(selectedGrade, availableSectionsByGrade.get(selectedGrade));
  }, [availableSectionsByGrade, selectedGrade]);

  const handleGradeChange = (nextGrade: GradeLevel) => {
    setSelectedGrade(nextGrade);
    setSelectedSection((prev) => getDefaultSectionForGrade(nextGrade, prev));
  };

  // All classes combining student roster classes + any classes with teacher assignments
  const allClasses = useMemo(() => {
    const map = new Map<string, { grade: GradeLevel; section: string; label: string; studentCount: number }>();
    for (const cls of classGroups) {
      map.set(`${cls.grade}__${cls.section}`, {
        grade: cls.grade,
        section: cls.section,
        label: cls.label,
        studentCount: cls.students.length,
      });
    }
    for (const a of teacherAssignments) {
      const key = `${a.grade}__${a.section}`;
      if (!map.has(key)) {
        map.set(key, {
          grade: a.grade,
          section: a.section,
          label: formatClassLabel(a.grade, a.section),
          studentCount: 0,
        });
      }
    }
    return Array.from(map.values()).sort((a, b) => {
      const gDiff = compareGrades(a.grade, b.grade);
      if (gDiff !== 0) return gDiff;
      return a.section.localeCompare(b.section, 'en');
    });
  }, [classGroups, teacherAssignments]);

  const getSavedName = useCallback(
    (subjectId: SubjectId): string => {
      const docId = buildAssignmentDocId(selectedGrade, selectedSection, subjectId);
      return teacherAssignmentsByDocId.get(docId)?.teacherName ?? '';
    },
    [selectedGrade, selectedSection, teacherAssignmentsByDocId]
  );

  const getDisplayName = (subjectId: SubjectId): string => {
    if (subjectId in draftNames) return draftNames[subjectId];
    return getSavedName(subjectId);
  };

  const commitSubject = useCallback(
    async (subjectId: SubjectId, rawName: string) => {
      if (debounceTimers.current[subjectId]) {
        clearTimeout(debounceTimers.current[subjectId]);
        delete debounceTimers.current[subjectId];
      }

      const cleanName = rawName.trim();
      const existing = getSavedName(subjectId);
      const docId = buildAssignmentDocId(selectedGrade, selectedSection, subjectId);
      const docExists = teacherAssignmentsByDocId.has(docId);

      if (cleanName === existing && (docExists || cleanName === '')) {
        dirtyFlags.current[subjectId] = false;
        setRowStatus((prev) => ({
          ...prev,
          [subjectId]: cleanName ? 'saved' : 'idle',
        }));
        return;
      }

      setRowStatus((prev) => ({ ...prev, [subjectId]: 'saving' }));
      dirtyFlags.current[subjectId] = false;
      try {
        await onSaveAssignment({
          grade: selectedGrade,
          section: selectedSection,
          subjectId,
          teacherName: cleanName,
        });
        setRowStatus((prev) => ({
          ...prev,
          [subjectId]: cleanName ? 'saved' : 'idle',
        }));
      } catch {
        setRowStatus((prev) => ({ ...prev, [subjectId]: 'error' }));
      }
    },
    [getSavedName, onSaveAssignment, selectedGrade, selectedSection, teacherAssignmentsByDocId]
  );

  const handleNameChange = (subjectId: SubjectId, value: string) => {
    setDraftNames((prev) => ({ ...prev, [subjectId]: value }));
    dirtyFlags.current[subjectId] = true;
    if (debounceTimers.current[subjectId]) {
      clearTimeout(debounceTimers.current[subjectId]);
    }
    debounceTimers.current[subjectId] = setTimeout(() => {
      void commitSubject(subjectId, value);
    }, 650);
  };

  const focusSubjectInput = (index: number) => {
    const subj = SUBJECTS[index];
    if (!subj) return;
    const el = inputRefs.current[subj.id];
    if (el) {
      el.focus();
      el.select();
    }
  };

  const handleKeyDown = (
    e: React.KeyboardEvent<HTMLInputElement>,
    subjectId: SubjectId,
    index: number
  ) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      void commitSubject(subjectId, getDisplayName(subjectId));
      const next = e.shiftKey ? index - 1 : index + 1;
      if (next >= 0 && next < SUBJECTS.length) {
        focusSubjectInput(next);
      }
    } else if (e.key === 'ArrowDown') {
      e.preventDefault();
      if (index + 1 < SUBJECTS.length) focusSubjectInput(index + 1);
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      if (index - 1 >= 0) focusSubjectInput(index - 1);
    }
  };

  const assignedCountForClass = useMemo(() => {
    return SUBJECTS.filter((s) => Boolean(getSavedName(s.id).trim())).length;
  }, [getSavedName]);

  const totalAssignedAcrossSchool = useMemo(() => {
    return teacherAssignments.filter((a) => Boolean(a.teacherName.trim())).length;
  }, [teacherAssignments]);

  const filteredMatrixClasses = useMemo(() => {
    const q = searchTeacher.trim().toLowerCase();
    if (!q) return allClasses;
    return allClasses.filter((cls) => {
      if (cls.label.toLowerCase().includes(q)) return true;
      return SUBJECTS.some((subj) => {
        const rec = teacherAssignmentsByDocId.get(
          buildAssignmentDocId(cls.grade, cls.section, subj.id)
        );
        return rec?.teacherName.toLowerCase().includes(q);
      });
    });
  }, [allClasses, searchTeacher, teacherAssignmentsByDocId]);

  const handleCopySubjectLink = async (subjectId: SubjectId) => {
    const url = buildTeacherShareUrl({
      subject: subjectId,
      grade: selectedGrade,
      section: selectedSection,
      term: selectedTerm,
      autoTerm: true,
    });
    const ok = await copyTextToClipboard(url);
    if (ok) {
      setCopiedId(subjectId);
      setTimeout(() => setCopiedId(null), 2000);
    }
  };

  return (
    <div className="space-y-6">
      {/* Header & Mode Switcher */}
      <div className="surface-card rounded-2xl p-5 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-4">
          <div className="space-y-1">
            <h2 className="font-khmer-heading text-base font-bold text-[#102454]">
              កំណត់ឈ្មោះគ្រូមុខវិជ្ជាបង្រៀនតាមថ្នាក់នីមួយៗ
            </h2>
            <p className="text-xs text-slate-500">
              គ្រូសរុប{' '}
              <span className="font-numeric font-semibold text-slate-800">
                {teacherRoster ? teacherRoster.length : uniqueTeacherNames.length}
              </span>{' '}
              នាក់
              <span aria-hidden="true"> · </span>
              បានកំណត់{' '}
              <span className="font-numeric font-semibold text-slate-800">
                {totalAssignedAcrossSchool}
              </span>{' '}
              មុខវិជ្ជា-ថ្នាក់
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-xl border border-slate-200/70">
              <button
                type="button"
                onClick={() => setViewTab('by_class')}
                className={`px-3 py-1.5 text-xs font-medium rounded-lg transition-colors cursor-pointer whitespace-nowrap ${
                  viewTab === 'by_class'
                    ? 'bg-white text-[#102454] font-semibold shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                បញ្ចូលតាមថ្នាក់
              </button>
              <button
                type="button"
                onClick={() => setViewTab('matrix')}
                className={`px-3 py-1.5 text-xs font-medium rounded-lg transition-colors cursor-pointer whitespace-nowrap ${
                  viewTab === 'matrix'
                    ? 'bg-white text-[#102454] font-semibold shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                តារាងសរុបគ្រប់ថ្នាក់
              </button>
            </div>

            <button
              type="button"
              disabled={allClasses.length === 0}
              onClick={() =>
                exportTeacherAssignmentsExcel(allClasses, teacherAssignmentsByDocId, schoolName)
              }
              className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" />
              នាំចេញ Excel
            </button>
          </div>
        </div>
      </div>

      {/* Autocomplete datalist of existing teacher names */}
      <datalist id="school-teacher-names">
        {uniqueTeacherNames.map((name) => (
          <option key={name} value={name} />
        ))}
      </datalist>

      {viewTab === 'by_class' ? (
        <div className="space-y-4">
          {/* Class Selector Bar */}
          <div className="surface-card rounded-2xl p-5 space-y-4">
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4 items-end">
              <div className="space-y-1.5">
                <label className="block text-xs font-medium text-slate-600">កម្រិតថ្នាក់</label>
                <select
                  value={selectedGrade}
                  onChange={(e) => handleGradeChange(e.target.value as GradeLevel)}
                  className="w-full h-10 px-3 text-sm font-medium bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#1E3A8A]/20 focus:border-[#1E3A8A]"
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
                  value={selectedSection}
                  onChange={(e) => setSelectedSection(e.target.value)}
                  className="w-full h-10 px-3 text-sm font-medium bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#1E3A8A]/20 focus:border-[#1E3A8A]"
                >
                  {sectionOptions.map((sec) => (
                    <option key={sec} value={sec}>
                      ផ្នែក {sec}
                    </option>
                  ))}
                </select>
              </div>

              <div className="flex flex-wrap items-center justify-between sm:justify-end gap-3 h-10 text-xs text-slate-600">
                <span className="font-semibold text-slate-900">
                  ថ្នាក់ {formatClassLabel(selectedGrade, selectedSection)}
                </span>
                <span aria-hidden="true" className="text-slate-300">
                  ·
                </span>
                <span className="font-numeric">
                  បានបញ្ចូល {assignedCountForClass}/{SUBJECTS.length} មុខវិជ្ជា
                </span>
              </div>
            </div>

            {allClasses.length > 0 && (
              <div className="pt-3 border-t border-slate-100 flex flex-wrap items-center gap-1.5">
                <span className="text-xs text-slate-500 mr-1">ជ្រើសរើសថ្នាក់រហ័ស៖</span>
                {allClasses.map((cls) => {
                  const isActive =
                    cls.grade === selectedGrade && cls.section === selectedSection;
                  return (
                    <button
                      key={`${cls.grade}__${cls.section}`}
                      type="button"
                      onClick={() => {
                        setSelectedGrade(cls.grade);
                        setSelectedSection(cls.section);
                      }}
                      className={`px-2.5 py-1 text-xs font-medium rounded-lg border transition-colors cursor-pointer whitespace-nowrap ${
                        isActive
                          ? 'bg-[#142B63] text-white border-[#142B63]'
                          : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
                      }`}
                    >
                      {cls.label}
                    </button>
                  );
                })}
              </div>
            )}
          </div>

          {/* 20-Subject Teacher Entry Table */}
          <div className="surface-card rounded-2xl overflow-hidden">
            <div className="px-5 py-3 border-b border-slate-200/80 bg-slate-50/50 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-500">
              <span>
                បញ្ចូលឈ្មោះគ្រូបង្រៀនតាមមុខវិជ្ជានីមួយៗសម្រាប់ថ្នាក់{' '}
                <strong className="text-slate-900">
                  {formatClassLabel(selectedGrade, selectedSection)}
                </strong>
              </span>
              <span className="inline-flex items-center gap-1.5">
                <Keyboard className="w-3.5 h-3.5" />
                ចុច Enter ដើម្បីចុះបន្ទាត់ និងរក្សាទុកស្វ័យប្រវត្តិ
              </span>
            </div>

            {loading ? (
              <div className="p-6 space-y-3">
                {Array.from({ length: 6 }).map((_, i) => (
                  <div key={i} className="h-10 bg-slate-100 rounded-lg animate-pulse" />
                ))}
              </div>
            ) : (
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="bg-slate-50 border-b border-slate-200 text-xs font-semibold text-slate-600">
                      <th className="py-2.5 pl-5 pr-3 w-12 text-center">ល.រ</th>
                      <th className="py-2.5 px-3 min-w-[180px]">មុខវិជ្ជា</th>
                      <th className="py-2.5 px-3 w-24 text-right">ពិន្ទុអតិបរមា</th>
                      <th className="py-2.5 px-3 min-w-[260px]">ឈ្មោះគ្រូបង្រៀន</th>
                      <th className="py-2.5 px-3 w-32 text-right">ស្ថានភាព</th>
                      <th className="py-2.5 pl-3 pr-5 w-32 text-right">លីងផ្ញើគ្រូ</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-sm">
                    {SUBJECTS.map((subj, idx) => {
                      const val = getDisplayName(subj.id);
                      const saved = getSavedName(subj.id);
                      const status = rowStatus[subj.id] ?? (saved ? 'saved' : 'idle');
                      const maxVal = getSubjectMaxScore(selectedGrade, subj.id);

                      return (
                        <tr
                          key={subj.id}
                          className="hover:bg-slate-50/80 focus-within:bg-blue-50/40 transition-colors"
                        >
                          <td className="py-2 pl-5 pr-3 text-center text-xs font-numeric text-slate-500">
                            {idx + 1}
                          </td>
                          <td className="py-2 px-3 font-medium text-slate-900 whitespace-nowrap">
                            {subj.name}
                          </td>
                          <td className="py-2 px-3 text-right text-xs font-numeric text-slate-600">
                            {maxVal}
                          </td>
                          <td className="py-2 px-3">
                            <input
                              ref={(el) => {
                                inputRefs.current[subj.id] = el;
                              }}
                              type="text"
                              list="school-teacher-names"
                              maxLength={VALIDATION_LIMITS.displayNameMax}
                              value={val}
                              onChange={(e) => handleNameChange(subj.id, e.target.value)}
                              onKeyDown={(e) => handleKeyDown(e, subj.id, idx)}
                              onBlur={() => {
                                if (dirtyFlags.current[subj.id]) {
                                  void commitSubject(subj.id, val);
                                }
                              }}
                              placeholder="វាយឈ្មោះគ្រូបង្រៀន (ឧ. លោកគ្រូ សុខ វណ្ណៈ)..."
                              className="w-full h-9 px-3 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-[#1E3A8A]/20 focus:border-[#1E3A8A]"
                            />
                          </td>
                          <td className="py-2 px-3 text-right whitespace-nowrap">
                            {status === 'saving' && (
                              <span className="inline-flex items-center gap-1 text-xs text-amber-700">
                                <Loader2 className="w-3.5 h-3.5 animate-spin" />
                                កំពុងរក្សាទុក
                              </span>
                            )}
                            {status === 'saved' && (
                              <span className="inline-flex items-center gap-1 text-xs text-emerald-700">
                                <Check className="w-3.5 h-3.5" />
                                រក្សាទុកហើយ
                              </span>
                            )}
                            {status === 'error' && (
                              <span className="inline-flex items-center gap-1 text-xs text-rose-700">
                                <AlertCircle className="w-3.5 h-3.5" />
                                កំហុស
                              </span>
                            )}
                            {status === 'idle' && (
                              <span className="text-xs text-slate-400">មិនទាន់កំណត់</span>
                            )}
                          </td>
                          <td className="py-2 pl-3 pr-5 text-right whitespace-nowrap">
                            <div className="inline-flex items-center gap-1.5">
                              <button
                                type="button"
                                onClick={() => handleCopySubjectLink(subj.id)}
                                className="inline-flex items-center gap-1 h-8 px-2.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-md hover:bg-slate-50 cursor-pointer"
                              >
                                {copiedId === subj.id ? (
                                  <>
                                    <Check className="w-3 h-3 text-emerald-600" />
                                    បានចម្លង
                                  </>
                                ) : (
                                  <>
                                    <Copy className="w-3 h-3" />
                                    ចម្លងលីង
                                  </>
                                )}
                              </button>

                              <button
                                type="button"
                                onClick={() =>
                                  setQrModalTarget({
                                    subjectId: subj.id,
                                    subjectName: subj.name,
                                    teacherName: val.trim(),
                                    url: buildTeacherShareUrl({
                                      subject: subj.id,
                                      grade: selectedGrade,
                                      section: selectedSection,
                                      term: selectedTerm,
                                      autoTerm: true,
                                    }),
                                  })
                                }
                                className="inline-flex items-center gap-1 h-8 px-2 text-xs font-semibold text-[#142B63] bg-slate-50 border border-slate-200 rounded-md hover:bg-slate-100 cursor-pointer"
                                title={`បង្ហាញ QR Code សម្រាប់ ${subj.name}`}
                              >
                                <QrCode className="w-3.5 h-3.5" />
                                QR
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
          </div>
        </div>
      ) : (
        /* Overview Matrix Across All Classes */
        <div className="surface-card rounded-2xl overflow-hidden">
          <div className="px-5 py-3.5 border-b border-slate-200/80 bg-slate-50/50 flex flex-wrap items-center justify-between gap-3">
            <div className="relative w-full sm:w-80">
              <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchTeacher}
                onChange={(e) => setSearchTeacher(e.target.value)}
                placeholder="ស្វែងរកតាមឈ្មោះគ្រូ ឬថ្នាក់..."
                className="w-full h-9 pl-9 pr-3 text-sm bg-white border border-slate-200 rounded-xl focus:outline-none focus:border-[#142B63]"
              />
            </div>
            <span className="text-xs text-slate-500">
              ចុចលើឈ្មោះថ្នាក់ ដើម្បីចូលកែសម្រួលឈ្មោះគ្រូមុខវិជ្ជា
            </span>
          </div>

          {filteredMatrixClasses.length === 0 ? (
            <div className="px-6 py-16 text-center space-y-2">
              <h3 className="text-base font-semibold text-slate-900">
                មិនទាន់មានទិន្នន័យគ្រូបង្រៀនតាមថ្នាក់
              </h3>
              <p className="text-sm text-slate-500">
                សូមជ្រើសរើសផ្ទាំង «បញ្ចូលតាមថ្នាក់» ដើម្បីចាប់ផ្តើមបញ្ចូលឈ្មោះគ្រូមុខវិជ្ជានីមួយៗ។
              </p>
            </div>
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-slate-50 border-b border-slate-200 text-[#102454]">
                    <th className="sticky left-0 z-10 bg-slate-50 sticky-col-shadow py-3 pl-5 pr-4 font-bold border-r border-slate-200 min-w-[155px] whitespace-nowrap">
                      ថ្នាក់
                    </th>
                    {SUBJECTS.map((subj) => (
                      <th
                        key={subj.id}
                        className="py-3 px-2.5 font-semibold min-w-[130px] whitespace-nowrap"
                      >
                        {subj.shortName}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredMatrixClasses.map((cls) => (
                    <tr key={`${cls.grade}__${cls.section}`} className="hover:bg-slate-50/70">
                      <td className="sticky left-0 z-10 bg-white sticky-col-shadow py-2.5 pl-5 pr-4 border-r border-slate-200 whitespace-nowrap">
                        <button
                          type="button"
                          onClick={() => {
                            setSelectedGrade(cls.grade);
                            setSelectedSection(cls.section);
                            setViewTab('by_class');
                          }}
                          className="font-semibold text-[#1E3A8A] hover:underline cursor-pointer"
                        >
                          {cls.label}
                        </button>
                      </td>
                      {SUBJECTS.map((subj) => {
                        const rec = teacherAssignmentsByDocId.get(
                          buildAssignmentDocId(cls.grade, cls.section, subj.id)
                        );
                        const name = rec?.teacherName?.trim() ?? '';
                        const matchesQuery =
                          searchTeacher.trim() &&
                          name.toLowerCase().includes(searchTeacher.trim().toLowerCase());

                        return (
                          <td
                            key={subj.id}
                            className={`py-2.5 px-2.5 whitespace-nowrap ${
                              matchesQuery
                                ? 'bg-blue-50 font-semibold text-[#1E3A8A]'
                                : name
                                ? 'text-slate-800'
                                : 'text-slate-300'
                            }`}
                          >
                            {name || '—'}
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}

      <TeacherQrModal
        open={Boolean(qrModalTarget)}
        url={qrModalTarget?.url ?? ''}
        schoolName={schoolName}
        title={
          qrModalTarget
            ? `QR · ${qrModalTarget.subjectName} · ${formatClassLabel(selectedGrade, selectedSection)}`
            : ''
        }
        subtitle={
          qrModalTarget?.teacherName
            ? `បង្រៀនដោយ៖ ${qrModalTarget.teacherName} — ស្កេនដើម្បីបើកតារាងពិន្ទុ`
            : 'ស្កេនដើម្បីបើកតារាងពិន្ទុមុខវិជ្ជា និងថ្នាក់នេះ'
        }
        fileName={
          qrModalTarget
            ? `Teacher-QR-${qrModalTarget.subjectId}-${selectedGrade}-${selectedSection}.png`
            : undefined
        }
        onClose={() => setQrModalTarget(null)}
      />
    </div>
  );
}
