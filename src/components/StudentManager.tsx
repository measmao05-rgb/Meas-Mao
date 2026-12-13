import React, { useMemo, useRef, useState } from 'react';
import {
  CheckCircle2,
  Download,
  FileSpreadsheet,
  Pencil,
  Search,
  Trash2,
  Upload,
  UserPlus,
  X,
  AlertTriangle,
} from 'lucide-react';
import { formatClassLabel, GRADES } from '../constants/school';
import {
  downloadStudentTemplate,
  exportStudentsExcel,
  parseStudentsExcel,
} from '../lib/excel';
import type { GradeLevel, ParsedExcelRow, Student, StudentInput } from '../types/school';
import { StudentModal } from './StudentModal';

interface StudentManagerProps {
  students: Student[];
  schoolName?: string;
  isAdmin: boolean;
  loading: boolean;
  onAddStudent: (input: StudentInput) => Promise<string>;
  onUpdateStudent: (studentId: string, input: StudentInput) => Promise<void>;
  onDeleteStudent: (studentId: string) => Promise<void>;
  onDeleteAllStudents?: (options?: {
    grade?: string;
    section?: string;
    alsoDeleteScores?: boolean;
    onProgress?: (done: number, total: number) => void;
  }) => Promise<{ deletedStudents: number; deletedScores: number }>;
  onImportStudents: (
    inputs: StudentInput[],
    onProgress?: (done: number, total: number) => void
  ) => Promise<number>;
  onOpenSheetsTab?: () => void;
}

export function StudentManager({
  students,
  schoolName,
  isAdmin,
  loading,
  onAddStudent,
  onUpdateStudent,
  onDeleteStudent,
  onDeleteAllStudents,
  onImportStudents,
  onOpenSheetsTab,
}: StudentManagerProps) {
  const [gradeFilter, setGradeFilter] = useState<string>('all');
  const [sectionFilter, setSectionFilter] = useState<string>('all');
  const [searchQuery, setSearchQuery] = useState('');

  const [modalOpen, setModalOpen] = useState(false);
  const [modalMode, setModalMode] = useState<'create' | 'edit'>('create');
  const [editingStudent, setEditingStudent] = useState<Student | null>(null);
  const [pendingDeleteId, setPendingDeleteId] = useState<string | null>(null);

  // Bulk delete state
  const [deleteAllOpen, setDeleteAllOpen] = useState(false);
  const [deleteScope, setDeleteScope] = useState<'all' | 'filtered'>('all');
  const [alsoDeleteScores, setAlsoDeleteScores] = useState(true);
  const [deletingAll, setDeletingAll] = useState(false);
  const [deleteProgress, setDeleteProgress] = useState<{ done: number; total: number } | null>(null);

  // Excel import state
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [importRows, setImportRows] = useState<ParsedExcelRow[] | null>(null);
  const [importError, setImportError] = useState<string | null>(null);
  const [importing, setImporting] = useState(false);
  const [importProgress, setImportProgress] = useState<{ done: number; total: number } | null>(null);
  const [importSuccessMsg, setImportSuccessMsg] = useState<string | null>(null);

  const availableSections = useMemo(() => {
    const set = new Set<string>();
    for (const s of students) {
      if (gradeFilter === 'all' || s.grade === gradeFilter) {
        set.add(s.section);
      }
    }
    return Array.from(set).sort((a, b) => a.localeCompare(b, 'en'));
  }, [students, gradeFilter]);

  const filteredStudents = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return students.filter((s) => {
      if (gradeFilter !== 'all' && s.grade !== gradeFilter) return false;
      if (sectionFilter !== 'all' && s.section !== sectionFilter) return false;
      if (
        q &&
        !s.fullName.toLowerCase().includes(q) &&
        !(s.studentCode && s.studentCode.toLowerCase().includes(q)) &&
        !`${s.grade}${s.section}`.toLowerCase().includes(q)
      ) {
        return false;
      }
      return true;
    });
  }, [students, gradeFilter, sectionFilter, searchQuery]);

  const genderCounts = useMemo(() => {
    let female = 0;
    for (const s of filteredStudents) {
      if (s.gender === 'ស្រី') female += 1;
    }
    return {
      total: filteredStudents.length,
      female,
      male: filteredStudents.length - female,
    };
  }, [filteredStudents]);

  const handleFileSelected = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    setImportError(null);
    setImportSuccessMsg(null);
    try {
      const parsed = await parseStudentsExcel(file);
      if (parsed.length === 0) {
        setImportError('មិនមានទិន្នន័យសិស្សក្នុងឯកសារ Excel នេះទេ។ សូមប្រើឯកសារគម្រូ។');
        return;
      }
      setImportRows(parsed);
    } catch {
      setImportError('មិនអាចអានឯកសារ Excel បានទេ។ សូមពិនិត្យទម្រង់ឯកសារ (.xlsx, .xls, .csv)។');
    }
  };

  const validImportRows = useMemo(
    () => (importRows ? importRows.filter((r) => r.errors.length === 0) : []),
    [importRows]
  );

  const invalidImportRows = useMemo(
    () => (importRows ? importRows.filter((r) => r.errors.length > 0) : []),
    [importRows]
  );

  const handleConfirmImport = async () => {
    if (validImportRows.length === 0) return;
    setImporting(true);
    setImportProgress({ done: 0, total: validImportRows.length });
    try {
      const count = await onImportStudents(
        validImportRows.map((r) => ({
          studentCode: r.studentCode,
          fullName: r.fullName,
          gender: r.gender,
          dob: r.dob,
          grade: r.grade,
          section: r.section,
        })),
        (done, total) => setImportProgress({ done, total })
      );
      setImportRows(null);
      setImportSuccessMsg(`បាននាំចូលឈ្មោះសិស្សចំនួន ${count} នាក់ដោយជោគជ័យ។`);
    } catch (err) {
      setImportError(err instanceof Error ? err.message : 'ការនាំចូលមានបញ្ហា');
    } finally {
      setImporting(false);
      setImportProgress(null);
    }
  };

  const openCreateModal = () => {
    setModalMode('create');
    setEditingStudent(null);
    setModalOpen(true);
  };

  const openEditModal = (student: Student) => {
    setModalMode('edit');
    setEditingStudent(student);
    setModalOpen(true);
  };

  return (
    <div className="space-y-6">
      {/* Top Action & Excel Bar */}
      <div className="surface-card rounded-2xl p-5 flex flex-wrap items-center justify-between gap-4">
        <div className="space-y-1">
          <h2 className="font-khmer-heading text-base font-bold text-[#102454]">គ្រប់គ្រងបញ្ជីឈ្មោះសិស្ស</h2>
          <p className="text-xs text-slate-500">
            សរុប <span className="font-numeric font-semibold text-slate-800">{genderCounts.total}</span> នាក់
            <span aria-hidden="true"> · </span>
            ស្រី <span className="font-numeric font-semibold text-slate-800">{genderCounts.female}</span> នាក់
            <span aria-hidden="true"> · </span>
            ប្រុស <span className="font-numeric font-semibold text-slate-800">{genderCounts.male}</span> នាក់
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {onOpenSheetsTab && (
            <button
              type="button"
              onClick={onOpenSheetsTab}
              className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-semibold text-emerald-800 bg-emerald-50 border border-emerald-200 rounded-xl hover:bg-emerald-100 transition-colors cursor-pointer whitespace-nowrap"
            >
              <FileSpreadsheet className="w-4 h-4 text-emerald-700" />
              ទាញឈ្មោះពី Google Sheet
            </button>
          )}

          <button
            type="button"
            onClick={() => downloadStudentTemplate(schoolName)}
            className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 transition-colors cursor-pointer whitespace-nowrap"
          >
            <FileSpreadsheet className="w-4 h-4 text-emerald-700" />
            ទាញយកគម្រូ Excel
          </button>

          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            onChange={handleFileSelected}
            className="hidden"
          />
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 transition-colors cursor-pointer whitespace-nowrap"
          >
            <Upload className="w-4 h-4 text-[#142B63]" />
            នាំចូលពី Excel
          </button>

          <button
            type="button"
            onClick={() => exportStudentsExcel(filteredStudents, schoolName)}
            disabled={filteredStudents.length === 0}
            className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
          >
            <Download className="w-4 h-4" />
            នាំចេញ Excel
          </button>

          {isAdmin && onDeleteAllStudents && students.length > 0 && (
            <button
              type="button"
              onClick={() => {
                setDeleteScope(gradeFilter !== 'all' ? 'filtered' : 'all');
                setAlsoDeleteScores(true);
                setDeleteAllOpen(true);
              }}
              className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-semibold text-rose-700 bg-rose-50 border border-rose-200 rounded-xl hover:bg-rose-100 transition-colors cursor-pointer whitespace-nowrap"
            >
              <Trash2 className="w-4 h-4" />
              លុបឈ្មោះសិស្សទាំងអស់
            </button>
          )}

          <button
            type="button"
            onClick={openCreateModal}
            className="inline-flex items-center gap-1.5 h-9 px-4 text-xs font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] shadow-xs transition-colors cursor-pointer whitespace-nowrap"
          >
            <UserPlus className="w-4 h-4 text-[#FDE68A]" />
            បន្ថែមសិស្សថ្មី
          </button>
        </div>
      </div>

      {importError && (
        <div className="bg-rose-50 border border-rose-200 rounded-xl px-4 py-3 flex items-center justify-between gap-3 text-xs text-rose-800">
          <div className="flex items-center gap-2">
            <AlertTriangle className="w-4 h-4 shrink-0" />
            <span>{importError}</span>
          </div>
          <button
            type="button"
            onClick={() => setImportError(null)}
            className="p-1 text-rose-600 hover:text-rose-900 cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      )}

      {importSuccessMsg && (
        <div className="bg-emerald-50 border border-emerald-200 rounded-xl px-4 py-3 flex items-center justify-between gap-3 text-xs text-emerald-800">
          <div className="flex items-center gap-2">
            <CheckCircle2 className="w-4 h-4 shrink-0" />
            <span>{importSuccessMsg}</span>
          </div>
          <button
            type="button"
            onClick={() => setImportSuccessMsg(null)}
            className="p-1 text-emerald-700 hover:text-emerald-950 cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      )}

      {/* Filter & Roster Table */}
      <div className="surface-card rounded-2xl overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200/80 bg-slate-50/50 flex flex-wrap items-center gap-3">
          <div className="relative flex-1 min-w-[220px]">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="ស្វែងរកតាមឈ្មោះសិស្ស អត្តលេខ ឬថ្នាក់ (ឧ. 7A)..."
              className="w-full h-9 pl-9 pr-3 text-sm bg-slate-50 border border-slate-200 rounded-lg focus:outline-none focus:bg-white focus:border-[#1E3A8A]"
            />
          </div>

          <select
            aria-label="ត្រងតាមកម្រិតថ្នាក់"
            value={gradeFilter}
            onChange={(e) => {
              setGradeFilter(e.target.value);
              setSectionFilter('all');
            }}
            className="h-9 px-3 text-xs font-medium bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-[#1E3A8A]"
          >
            <option value="all">គ្រប់កម្រិតថ្នាក់</option>
            {GRADES.map((g) => (
              <option key={g} value={g}>
                ថ្នាក់ទី {g}
              </option>
            ))}
          </select>

          <select
            aria-label="ត្រងតាមផ្នែកនៃថ្នាក់"
            value={sectionFilter}
            onChange={(e) => setSectionFilter(e.target.value)}
            className="h-9 px-3 text-xs font-medium bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-[#1E3A8A]"
          >
            <option value="all">គ្រប់ផ្នែក</option>
            {availableSections.map((sec) => (
              <option key={sec} value={sec}>
                ផ្នែក {sec}
              </option>
            ))}
          </select>
        </div>

        {loading ? (
          <div className="p-6 space-y-3">
            {Array.from({ length: 6 }).map((_, idx) => (
              <div key={idx} className="h-10 bg-slate-100 rounded-lg animate-pulse" />
            ))}
          </div>
        ) : filteredStudents.length === 0 ? (
          <div className="px-6 py-16 text-center space-y-4">
            <div className="space-y-1">
              <h3 className="text-base font-semibold text-slate-900">មិនទាន់មានទិន្នន័យសិស្ស</h3>
              <p className="text-sm text-slate-500 max-w-md mx-auto">
                លោកគ្រូ អ្នកគ្រូអាចទាញបញ្ជីឈ្មោះសិស្សដោយផ្ទាល់ពី Google Sheet ដែលមានស្រាប់ ឬនាំចូលពី Excel ឬបន្ថែមសិស្សម្តងម្នាក់។
              </p>
            </div>
            <div className="flex flex-wrap items-center justify-center gap-3">
              {onOpenSheetsTab && (
                <button
                  type="button"
                  onClick={onOpenSheetsTab}
                  className="inline-flex items-center gap-2 px-4 py-2 text-sm font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 cursor-pointer"
                >
                  <FileSpreadsheet className="w-4 h-4" />
                  ទាញឈ្មោះសិស្សពី Google Sheet
                </button>
              )}
              <button
                type="button"
                onClick={() => downloadStudentTemplate(schoolName)}
                className="inline-flex items-center gap-2 px-4 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
              >
                <FileSpreadsheet className="w-4 h-4 text-emerald-700" />
                ទាញយកគម្រូ Excel
              </button>
              <button
                type="button"
                onClick={openCreateModal}
                className="inline-flex items-center gap-2 px-4 py-2 text-sm font-semibold text-white bg-[#1E3A8A] rounded-lg hover:bg-[#172554] cursor-pointer"
              >
                <UserPlus className="w-4 h-4" />
                បន្ថែមសិស្សដំបូង
              </button>
            </div>
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="bg-slate-50 border-b border-slate-200 text-xs font-bold text-[#102454]">
                  <th className="py-2.5 pl-5 pr-3 w-12 text-center">ល.រ</th>
                  <th className="py-2.5 px-3 w-32">អត្តលេខ</th>
                  <th className="py-2.5 px-3 min-w-[200px]">គោត្តនាម និងនាម</th>
                  <th className="py-2.5 px-3 w-20">ភេទ</th>
                  <th className="py-2.5 px-3 w-36">ថ្ងៃខែឆ្នាំកំណើត</th>
                  <th className="py-2.5 px-3 w-28">ថ្នាក់ / ផ្នែក</th>
                  {isAdmin && <th className="py-2.5 pl-3 pr-5 w-32 text-right">សកម្មភាព</th>}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-sm">
                {filteredStudents.map((student, idx) => (
                  <tr key={student.id} className="hover:bg-slate-50/80 transition-colors">
                    <td className="py-2.5 pl-5 pr-3 text-center text-xs font-numeric text-slate-500">
                      {idx + 1}
                    </td>
                    <td className="py-2.5 px-3 text-xs font-numeric text-slate-600">
                      {student.studentCode || '—'}
                    </td>
                    <td className="py-2.5 px-3 font-medium text-slate-900">{student.fullName}</td>
                    <td className="py-2.5 px-3 text-xs text-slate-700">{student.gender}</td>
                    <td className="py-2.5 px-3 text-xs font-numeric text-slate-600">
                      {student.dob || '—'}
                    </td>
                    <td className="py-2.5 px-3 text-xs font-semibold text-slate-900 whitespace-nowrap">
                      {formatClassLabel(student.grade, student.section)}
                    </td>
                    {isAdmin && (
                      <td className="py-2.5 pl-3 pr-5 text-right whitespace-nowrap">
                        {pendingDeleteId === student.id ? (
                          <div className="inline-flex items-center gap-1.5">
                            <button
                              type="button"
                              onClick={async () => {
                                await onDeleteStudent(student.id);
                                setPendingDeleteId(null);
                              }}
                              className="px-2 py-1 text-xs font-semibold text-white bg-rose-600 rounded hover:bg-rose-700 cursor-pointer"
                            >
                              លុប
                            </button>
                            <button
                              type="button"
                              onClick={() => setPendingDeleteId(null)}
                              className="px-2 py-1 text-xs text-slate-600 hover:text-slate-900 cursor-pointer"
                            >
                              ទេ
                            </button>
                          </div>
                        ) : (
                          <div className="inline-flex items-center gap-1">
                            <button
                              type="button"
                              onClick={() => openEditModal(student)}
                              className="p-1.5 text-slate-500 hover:text-[#1E3A8A] hover:bg-slate-100 rounded-md transition-colors cursor-pointer"
                              aria-label={`កែសម្រួល ${student.fullName}`}
                            >
                              <Pencil className="w-3.5 h-3.5" />
                            </button>
                            <button
                              type="button"
                              onClick={() => setPendingDeleteId(student.id)}
                              className="p-1.5 text-slate-500 hover:text-rose-600 hover:bg-rose-50 rounded-md transition-colors cursor-pointer"
                              aria-label={`លុប ${student.fullName}`}
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          </div>
                        )}
                      </td>
                    )}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {/* Excel Import Preview Modal */}
      {importRows && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-[2px] flex items-center justify-center p-4"
          role="dialog"
          aria-modal="true"
        >
          <div className="bg-white border border-slate-200 rounded-2xl shadow-2xl w-full max-w-4xl max-h-[85vh] flex flex-col overflow-hidden">
            <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between">
              <div>
                <h3 className="text-base font-semibold text-slate-900">
                  ពិនិត្យទិន្នន័យមុនពេលនាំចូលពី Excel
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  ត្រឹមត្រូវ{' '}
                  <span className="font-numeric font-semibold text-emerald-700">
                    {validImportRows.length}
                  </span>{' '}
                  ជួរ
                  {invalidImportRows.length > 0 && (
                    <>
                      {' · '}មិនត្រឹមត្រូវ{' '}
                      <span className="font-numeric font-semibold text-rose-700">
                        {invalidImportRows.length}
                      </span>{' '}
                      ជួរ (នឹងត្រូវរំលង)
                    </>
                  )}
                </p>
              </div>
              <button
                type="button"
                disabled={importing}
                onClick={() => setImportRows(null)}
                className="p-1.5 text-slate-500 hover:text-slate-900 rounded-lg hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="flex-1 overflow-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead className="sticky top-0 bg-slate-50 border-b border-slate-200 text-slate-600">
                  <tr>
                    <th className="py-2.5 pl-6 pr-2 w-14">ជួរ</th>
                    <th className="py-2.5 px-2">អត្តលេខ</th>
                    <th className="py-2.5 px-2">គោត្តនាម និងនាម</th>
                    <th className="py-2.5 px-2">ភេទ</th>
                    <th className="py-2.5 px-2">ថ្ងៃកំណើត</th>
                    <th className="py-2.5 px-2">ថ្នាក់</th>
                    <th className="py-2.5 pl-2 pr-6">ស្ថានភាព</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {importRows.slice(0, 200).map((row) => (
                    <tr
                      key={row.rowIndex}
                      className={row.errors.length > 0 ? 'bg-rose-50/60' : ''}
                    >
                      <td className="py-2 pl-6 pr-2 font-numeric text-slate-500">
                        {row.rowIndex}
                      </td>
                      <td className="py-2 px-2 font-numeric text-slate-600">
                        {row.studentCode || '—'}
                      </td>
                      <td className="py-2 px-2 font-medium text-slate-900">
                        {row.fullName || '—'}
                      </td>
                      <td className="py-2 px-2">{row.gender}</td>
                      <td className="py-2 px-2 font-numeric">{row.dob || '—'}</td>
                      <td className="py-2 px-2 font-semibold whitespace-nowrap">
                        {formatClassLabel(row.grade, row.section)}
                      </td>
                      <td className="py-2 pl-2 pr-6">
                        {row.errors.length === 0 ? (
                          <span className="text-emerald-700 font-medium">ត្រឹមត្រូវ</span>
                        ) : (
                          <span className="text-rose-700">{row.errors.join(', ')}</span>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
              {importRows.length > 200 && (
                <div className="px-6 py-3 text-xs text-slate-500 bg-slate-50 border-t border-slate-100">
                  បង្ហាញ 200 ជួរដំបូងក្នុងចំណោម {importRows.length} ជួរ។
                </div>
              )}
            </div>

            <div className="px-6 py-4 border-t border-slate-200 flex flex-wrap items-center justify-between gap-4 bg-slate-50/50">
              <div className="text-xs text-slate-600">
                {importProgress
                  ? `កំពុងនាំចូល ${importProgress.done} / ${importProgress.total} សិស្ស...`
                  : `ត្រៀមនាំចូលសិស្សចំនួន ${validImportRows.length} នាក់`}
              </div>
              <div className="flex items-center gap-3">
                <button
                  type="button"
                  disabled={importing}
                  onClick={() => setImportRows(null)}
                  className="px-4 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
                >
                  បោះបង់
                </button>
                <button
                  type="button"
                  disabled={importing || validImportRows.length === 0}
                  onClick={handleConfirmImport}
                  className="px-4 py-2 text-xs font-semibold text-white bg-[#1E3A8A] rounded-lg hover:bg-[#172554] disabled:opacity-50 cursor-pointer"
                >
                  {importing
                    ? 'កំពុងនាំចូល...'
                    : `បញ្ជាក់នាំចូល (${validImportRows.length} នាក់)`}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Bulk Delete All Students Confirmation Modal */}
      {deleteAllOpen && onDeleteAllStudents && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/55 backdrop-blur-[2px] flex items-center justify-center p-4"
          role="dialog"
          aria-modal="true"
          aria-labelledby="delete-all-students-title"
        >
          <div className="bg-white border border-slate-200 rounded-2xl shadow-2xl w-full max-w-md overflow-hidden">
            <div className="px-6 py-4 bg-rose-700 text-white flex items-center justify-between">
              <div className="flex items-center gap-2.5">
                <AlertTriangle className="w-5 h-5 text-amber-200 shrink-0" />
                <h3
                  id="delete-all-students-title"
                  className="font-khmer-heading text-base font-bold text-white"
                >
                  បញ្ជាក់ការលុបបញ្ជីឈ្មោះសិស្ស
                </h3>
              </div>
              <button
                type="button"
                disabled={deletingAll}
                onClick={() => setDeleteAllOpen(false)}
                className="p-1 text-rose-100 hover:text-white rounded-lg hover:bg-white/10 cursor-pointer"
                aria-label="បិទ"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-6 space-y-4">
              <div className="p-3.5 rounded-xl bg-rose-50 border border-rose-200 text-xs text-rose-900 leading-relaxed">
                មុខងារនេះសម្រាប់សម្អាតឈ្មោះសិស្សចាស់ចេញពីប្រព័ន្ធមុនពេលប្រើសម្រាប់សាលាថ្មី ឬនាំចូលបញ្ជីឈ្មោះថ្មីពី Google Sheet។ ទិន្នន័យដែលលុបហើយមិនអាចស្តារវិញបានទេ។
              </div>

              <div className="space-y-2 text-xs">
                <label className="flex items-center gap-2.5 p-3 rounded-xl border border-slate-200 hover:bg-slate-50 cursor-pointer">
                  <input
                    type="radio"
                    name="deleteScope"
                    checked={deleteScope === 'all'}
                    disabled={deletingAll}
                    onChange={() => setDeleteScope('all')}
                    className="text-rose-600 focus:ring-rose-600"
                  />
                  <span className="font-medium text-slate-900">
                    លុបសិស្សទាំងអស់ក្នុងប្រព័ន្ធ (
                    <strong className="font-numeric">{students.length}</strong> នាក់)
                  </span>
                </label>

                {gradeFilter !== 'all' && (
                  <label className="flex items-center gap-2.5 p-3 rounded-xl border border-slate-200 hover:bg-slate-50 cursor-pointer">
                    <input
                      type="radio"
                      name="deleteScope"
                      checked={deleteScope === 'filtered'}
                      disabled={deletingAll}
                      onChange={() => setDeleteScope('filtered')}
                      className="text-rose-600 focus:ring-rose-600"
                    />
                    <span className="font-medium text-slate-900">
                      លុបតែថ្នាក់ទី {gradeFilter}
                      {sectionFilter !== 'all' ? ` ផ្នែក ${sectionFilter}` : ''} (
                      <strong className="font-numeric">
                        {
                          students.filter(
                            (s) =>
                              s.grade === gradeFilter &&
                              (sectionFilter === 'all' || s.section === sectionFilter)
                          ).length
                        }
                      </strong>{' '}
                      នាក់)
                    </span>
                  </label>
                )}
              </div>

              <label className="flex items-start gap-2.5 text-xs text-slate-700 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={alsoDeleteScores}
                  disabled={deletingAll}
                  onChange={(e) => setAlsoDeleteScores(e.target.checked)}
                  className="mt-0.5 rounded border-slate-300 text-rose-600 focus:ring-rose-600"
                />
                <span className="leading-relaxed">
                  <strong>សម្អាតទិន្នន័យពិន្ទុរបស់សិស្សទាំងនេះចេញពីប្រព័ន្ធផងដែរ</strong> (មិនប៉ះពាល់ទិន្នន័យក្នុង Google Sheet ទេ)
                </span>
              </label>

              {deleteProgress && (
                <div className="text-xs font-medium text-rose-700 font-numeric">
                  កំពុងសម្អាត {deleteProgress.done} / {deleteProgress.total} កំណត់ត្រា...
                </div>
              )}

              <div className="pt-2 border-t border-slate-100 flex items-center justify-end gap-2.5">
                <button
                  type="button"
                  disabled={deletingAll}
                  onClick={() => setDeleteAllOpen(false)}
                  className="h-10 px-4 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 cursor-pointer"
                >
                  បោះបង់
                </button>
                <button
                  type="button"
                  disabled={deletingAll}
                  onClick={async () => {
                    setDeletingAll(true);
                    setImportError(null);
                    setImportSuccessMsg(null);
                    try {
                      const useFiltered = deleteScope === 'filtered' && gradeFilter !== 'all';
                      const result = await onDeleteAllStudents({
                        grade: useFiltered ? gradeFilter : undefined,
                        section:
                          useFiltered && sectionFilter !== 'all' ? sectionFilter : undefined,
                        alsoDeleteScores,
                        onProgress: (done, total) => setDeleteProgress({ done, total }),
                      });
                      setDeleteAllOpen(false);
                      setImportSuccessMsg(
                        `បានលុបឈ្មោះសិស្ស ${result.deletedStudents} នាក់${
                          result.deletedScores > 0 ? ` និងពិន្ទុ ${result.deletedScores} កំណត់ត្រា` : ''
                        } ចេញពីប្រព័ន្ធរួចរាល់។`
                      );
                    } catch (err) {
                      setDeleteAllOpen(false);
                      setImportError(
                        err instanceof Error ? err.message : 'មិនអាចលុបបញ្ជីឈ្មោះសិស្សបានទេ។'
                      );
                    } finally {
                      setDeletingAll(false);
                      setDeleteProgress(null);
                    }
                  }}
                  className="inline-flex items-center gap-1.5 h-10 px-4 text-xs font-semibold text-white bg-rose-600 rounded-xl hover:bg-rose-700 disabled:opacity-60 cursor-pointer"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                  {deletingAll ? 'កំពុងលុប...' : 'បញ្ជាក់លុបទាំងអស់'}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      <StudentModal
        open={modalOpen}
        mode={modalMode}
        initialStudent={editingStudent}
        defaultGrade={gradeFilter !== 'all' ? (gradeFilter as GradeLevel) : '7'}
        defaultSection={sectionFilter !== 'all' ? sectionFilter : 'A'}
        onClose={() => setModalOpen(false)}
        onSubmit={async (input) => {
          if (modalMode === 'edit' && editingStudent) {
            await onUpdateStudent(editingStudent.id, input);
          } else {
            await onAddStudent(input);
          }
        }}
      />
    </div>
  );
}
