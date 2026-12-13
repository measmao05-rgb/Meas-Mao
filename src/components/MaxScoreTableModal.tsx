import { X } from 'lucide-react';
import { GRADES, MAX_SCORE_MATRIX, SUBJECTS } from '../constants/school';
import type { GradeLevel, SubjectId } from '../types/school';

interface MaxScoreTableModalProps {
  open: boolean;
  highlightGrade?: GradeLevel;
  highlightSubject?: SubjectId;
  onClose: () => void;
}

export function MaxScoreTableModal({
  open,
  highlightGrade,
  highlightSubject,
  onClose,
}: MaxScoreTableModalProps) {
  if (!open) return null;

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-[2px] flex items-center justify-center p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="max-score-modal-title"
    >
      <div className="bg-white border border-slate-200 rounded-2xl w-full max-w-6xl max-h-[88vh] flex flex-col overflow-hidden shadow-2xl">
        <div className="px-6 py-4 bg-[#102454] border-b-2 border-[#C89B2B]/65 text-white flex items-center justify-between gap-4">
          <div>
            <h2 id="max-score-modal-title" className="font-khmer-heading text-base font-bold text-white">
              តារាងពិន្ទុអតិបរមាប្រចាំមុខវិជ្ជា តាមកម្រិតថ្នាក់នីមួយៗ
            </h2>
            <p className="text-xs text-slate-300 mt-0.5">
              ប្រព័ន្ធកំណត់ពិន្ទុអតិបរមាដោយស្វ័យប្រវត្តិនៅពេលជ្រើសរើសមុខវិជ្ជា និងកម្រិតថ្នាក់
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded-lg text-slate-300 hover:text-white hover:bg-white/10 transition-colors cursor-pointer"
            aria-label="បិទ"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="flex-1 overflow-auto">
          <table className="w-full text-left border-collapse text-xs">
            <thead className="sticky top-0 z-20 bg-slate-50 border-b border-slate-200 text-[#102454]">
              <tr>
                <th className="sticky left-0 z-30 bg-slate-50 sticky-col-shadow py-3 pl-5 pr-4 font-bold border-r border-slate-200 min-w-[165px] whitespace-nowrap">
                  កម្រិតថ្នាក់
                </th>
                {SUBJECTS.map((subj) => {
                  const isColHighlighted = highlightSubject === subj.id;
                  return (
                    <th
                      key={subj.id}
                      className={`py-3 px-2.5 text-center font-semibold min-w-[82px] whitespace-nowrap ${
                        isColHighlighted ? 'bg-[#1E3A8A]/10 text-[#1E3A8A]' : ''
                      }`}
                    >
                      {subj.shortName}
                    </th>
                  );
                })}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {GRADES.map((grade) => {
                const isRowHighlighted = highlightGrade === grade;
                return (
                  <tr
                    key={grade}
                    className={isRowHighlighted ? 'bg-blue-50/40' : 'hover:bg-slate-50/70'}
                  >
                    <td
                      className={`sticky left-0 z-10 sticky-col-shadow py-2.5 pl-5 pr-4 font-semibold border-r border-slate-200 whitespace-nowrap ${
                        isRowHighlighted
                          ? 'bg-blue-50 text-[#142B63]'
                          : 'bg-white text-slate-900'
                      }`}
                    >
                      ថ្នាក់ទី {grade}
                    </td>
                    {SUBJECTS.map((subj) => {
                      const val = MAX_SCORE_MATRIX[grade][subj.id];
                      const isTarget = isRowHighlighted && highlightSubject === subj.id;
                      const isColHighlighted = highlightSubject === subj.id;
                      return (
                        <td
                          key={subj.id}
                          className={`py-2.5 px-2.5 text-center font-numeric ${
                            isTarget
                              ? 'bg-[#142B63] text-white font-bold'
                              : isColHighlighted
                              ? 'bg-[#142B63]/5 text-slate-900 font-semibold'
                              : 'text-slate-700'
                          }`}
                        >
                          {val}
                        </td>
                      );
                    })}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>

        <div className="px-6 py-3 border-t border-slate-200 bg-slate-50/50 flex justify-end">
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-2 text-xs font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] cursor-pointer"
          >
            បិទតារាង
          </button>
        </div>
      </div>
    </div>
  );
}
