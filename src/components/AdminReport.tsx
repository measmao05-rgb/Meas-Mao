import { useEffect, useMemo, useState } from 'react';
import {
  AlertCircle,
  ArrowUpRight,
  Ban,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Clock,
  Copy,
  Download,
  Eye,
  Link2,
  Loader2,
  Lock,
  LockOpen,
  Minus,
  RefreshCw,
  Send,
  SlidersHorizontal,
  Table2,
  X,
} from 'lucide-react';
import {
  buildAssignmentDocId,
  buildScoreDocId,
  compareGrades,
  DEFAULT_SCHOOL_NAME,
  formatClassLabel,
  getActiveSubjectsForGrade,
  getDisabledSubjectsForGrade,
  getSubjectMaxScore,
  GRADES,
  SUBJECT_MAP,
  SUBJECTS,
  TERMS,
} from '../constants/school';
import { exportCompletionReportExcel } from '../lib/excel';
import { buildTeacherShareUrl, copyTextToClipboard } from '../lib/links';
import {
  buildIncompleteTelegramReport,
  formatPhnomPenhDateTime,
  fromPhnomPenhDatetimeLocalValue,
  getPhnomPenhClock,
  toPhnomPenhDatetimeLocalValue,
  type TelegramServerStatus,
} from '../lib/telegramReport';
import { MaxScoreTableModal } from './MaxScoreTableModal';
import type {
  CellCompletion,
  ClassGroup,
  CompletionState,
  GradeLevel,
  SchoolConfig,
  ScoreRecord,
  SubjectDefinition,
  SubjectId,
  TeacherAssignment,
} from '../types/school';

interface AdminReportProps {
  classGroups: ClassGroup[];
  scoresByDocId: Map<string, ScoreRecord>;
  teacherAssignmentsByDocId: Map<string, TeacherAssignment>;
  disabledSubjectsByGrade?: Partial<Record<GradeLevel, SubjectId[]>> | null;
  schoolConfig?: SchoolConfig | null;
  isScoreEntryClosed?: boolean;
  telegramStatus?: TelegramServerStatus | null;
  totalStudents: number;
  selectedTerm: string;
  isAdmin?: boolean;
  onChangeTerm: (term: string) => void;
  onJumpToScoreSheet: (params: {
    subject: SubjectId;
    grade: GradeLevel;
    section: string;
    term: string;
  }) => void;
  onSaveDisabledSubjectsByGrade?: (
    nextMap: Partial<Record<GradeLevel, SubjectId[]>>
  ) => Promise<void>;
  onSaveScoreEntryControl?: (settings: {
    locked: boolean;
    autoLockEnabled: boolean;
    deadlineAt: string;
  }) => Promise<void>;
  onSaveTelegramSchedule?: (settings: {
    enabled: boolean;
    scheduleTime: string;
    reportTerm: string;
  }) => Promise<void>;
  onSendTelegramReport?: (opts?: {
    termId?: string;
    autoTrigger?: boolean;
  }) => Promise<{ sent: boolean; message: string }>;
  onRefreshTelegramStatus?: () => Promise<TelegramServerStatus | null>;
  loading: boolean;
}

type StatusFilter = 'all' | 'completed' | 'partial' | 'empty';
type ReportViewMode = 'grade' | 'matrix' | 'checklist';

interface PendingReportGroup {
  key: string;
  teacherName: string;
  sections: string[];
  subjectIds: SubjectId[];
  subjectNames: string[];
  cells: CellCompletion[];
  emptyCount: number;
  partialCount: number;
  completedCount: number;
}

interface GradeReportBlock {
  grade: GradeLevel;
  classes: ClassGroup[];
  totalStudents: number;
  activeSubjectCount: number;
  disabledSubjectIds: SubjectId[];
  pendingSubjects: SubjectDefinition[];
  incompleteCountBySubject: Map<SubjectId, number>;
  totalActiveCells: number;
  completedCount: number;
  partialCount: number;
  emptyCount: number;
  completionRate: number;
  groups: PendingReportGroup[];
}

function formatGradeAndSections(grade: string, sections: string[]): string {
  const uniqueSections = Array.from(new Set(sections)).sort((a, b) =>
    a.localeCompare(b, 'en')
  );
  const parts = grade.trim().split(' ');
  const compact =
    uniqueSections.length > 0 && uniqueSections.every((s) => s.length === 1)
      ? uniqueSections.join('')
      : uniqueSections.join(', ');

  if (parts.length > 1) {
    const num = parts[0];
    const stream = parts.slice(1).join(' ');
    return `ថ្នាក់ទី ${num}${compact} (${stream})`;
  }
  return `ថ្នាក់ទី ${grade}${compact}`;
}

function getGroupStatusLabel(group: PendingReportGroup): string {
  if (group.completedCount === group.cells.length && group.cells.length > 0) {
    return 'បានបញ្ចូលពិន្ទុគ្រប់ហើយ';
  }
  if (group.partialCount > 0 && group.emptyCount === 0) {
    return 'មិនទាន់បានបញ្ចូលពិន្ទុគ្រប់';
  }
  if (group.partialCount > 0 && group.emptyCount > 0) {
    return 'មិនទាន់បានបញ្ចូលពិន្ទុ / មិនទាន់គ្រប់';
  }
  return 'មិនទាន់បានបញ្ចូលពិន្ទុ';
}

export function AdminReport({
  classGroups,
  scoresByDocId,
  teacherAssignmentsByDocId,
  disabledSubjectsByGrade,
  schoolConfig,
  isScoreEntryClosed = false,
  telegramStatus,
  totalStudents,
  selectedTerm,
  isAdmin = false,
  onChangeTerm,
  onJumpToScoreSheet,
  onSaveDisabledSubjectsByGrade,
  onSaveScoreEntryControl,
  onSaveTelegramSchedule,
  onSendTelegramReport,
  onRefreshTelegramStatus,
  loading,
}: AdminReportProps) {
  const [gradeFilter, setGradeFilter] = useState<string>('all');
  const [statusFilter, setStatusFilter] = useState<StatusFilter>('all');
  const [viewMode, setViewMode] = useState<ReportViewMode>('grade');
  const [activeCell, setActiveCell] = useState<CellCompletion | null>(null);
  const [copiedKey, setCopiedKey] = useState<string | null>(null);
  const [maxScoreTableOpen, setMaxScoreTableOpen] = useState(false);
  const [expandedTeacherSummaryGrades, setExpandedTeacherSummaryGrades] = useState<
    Record<string, boolean>
  >({});

  const [subjectSettingsOpen, setSubjectSettingsOpen] = useState(false);
  const [selectedSettingsGrades, setSelectedSettingsGrades] = useState<GradeLevel[]>(['7']);
  const [draftDisabledMap, setDraftDisabledMap] = useState<
    Partial<Record<GradeLevel, SubjectId[]>>
  >({});
  const [savingSettings, setSavingSettings] = useState(false);
  const [settingsError, setSettingsError] = useState<string | null>(null);

  // Score entry lock schedule controls
  const [draftAutoLockEnabled, setDraftAutoLockEnabled] = useState<boolean>(false);
  const [draftDeadlineLocal, setDraftDeadlineLocal] = useState<string>('');
  const [savingLockControl, setSavingLockControl] = useState(false);
  const [lockControlFeedback, setLockControlFeedback] = useState<{
    type: 'success' | 'error';
    message: string;
  } | null>(null);

  // Telegram auto-report controls
  const [draftTelegramEnabled, setDraftTelegramEnabled] = useState<boolean>(false);
  const [draftTelegramTime, setDraftTelegramTime] = useState<string>('17:00');
  const [draftTelegramTerm, setDraftTelegramTerm] = useState<string>('active');
  const [savingTelegramConfig, setSavingTelegramConfig] = useState(false);
  const [sendingTelegramNow, setSendingTelegramNow] = useState(false);
  const [refreshingTelegramStatus, setRefreshingTelegramStatus] = useState(false);
  const [telegramPreviewOpen, setTelegramPreviewOpen] = useState(false);
  const [telegramFeedback, setTelegramFeedback] = useState<{
    type: 'success' | 'error';
    message: string;
  } | null>(null);

  useEffect(() => {
    setDraftAutoLockEnabled(Boolean(schoolConfig?.scoreEntryAutoLockEnabled));
    setDraftDeadlineLocal(toPhnomPenhDatetimeLocalValue(schoolConfig?.scoreEntryDeadlineAt));
  }, [schoolConfig?.scoreEntryAutoLockEnabled, schoolConfig?.scoreEntryDeadlineAt]);

  useEffect(() => {
    setDraftTelegramEnabled(Boolean(schoolConfig?.telegramAutoEnabled));
    setDraftTelegramTime(schoolConfig?.telegramScheduleTime || '17:00');
    setDraftTelegramTerm(schoolConfig?.telegramReportTerm || 'active');
  }, [
    schoolConfig?.telegramAutoEnabled,
    schoolConfig?.telegramReportTerm,
    schoolConfig?.telegramScheduleTime,
  ]);

  const filteredClasses = useMemo(() => {
    if (gradeFilter === 'all') return classGroups;
    return classGroups.filter((c) => c.grade === gradeFilter);
  }, [classGroups, gradeFilter]);

  const totalDisabledAssignments = useMemo(() => {
    if (!disabledSubjectsByGrade) return 0;
    let count = 0;
    for (const grade of GRADES) {
      count += getDisabledSubjectsForGrade(grade, disabledSubjectsByGrade).size;
    }
    return count;
  }, [disabledSubjectsByGrade]);

  const { cellMap, summary } = useMemo(() => {
    const map = new Map<string, CellCompletion>();
    let completed = 0;
    let partial = 0;
    let empty = 0;
    let totalCells = 0;

    for (const cls of filteredClasses) {
      const total = cls.students.length;
      const disabledSet = getDisabledSubjectsForGrade(cls.grade, disabledSubjectsByGrade);

      for (const subj of SUBJECTS) {
        let scoredCount = 0;
        let lastUpdatedBy = '';
        let lastUpdatedMs = 0;

        for (const st of cls.students) {
          const rec = scoresByDocId.get(buildScoreDocId(selectedTerm, subj.id, st.id));
          if (rec && rec.score !== null && rec.score !== undefined) {
            scoredCount += 1;
            const ms = rec.updatedAt?.toMillis?.() ?? 0;
            if (ms >= lastUpdatedMs) {
              lastUpdatedMs = ms;
              lastUpdatedBy = rec.updatedByName || '';
            }
          }
        }

        let state: CompletionState = 'empty';
        if (total > 0 && scoredCount === total) {
          state = 'completed';
        } else if (scoredCount > 0) {
          state = 'partial';
        } else {
          state = 'empty';
        }

        if (!disabledSet.has(subj.id)) {
          totalCells += 1;
          if (state === 'completed') completed += 1;
          else if (state === 'partial') partial += 1;
          else empty += 1;
        }

        const cell: CellCompletion = {
          classKey: cls.key,
          grade: cls.grade,
          section: cls.section,
          subjectId: subj.id,
          totalStudents: total,
          scoredCount,
          percent: total > 0 ? Math.round((scoredCount / total) * 100) : 0,
          state,
          lastUpdatedBy,
          lastUpdatedAt: lastUpdatedMs > 0 ? new Date(lastUpdatedMs) : null,
        };
        map.set(`${cls.key}__${subj.id}`, cell);
      }
    }

    return {
      cellMap: map,
      summary: {
        totalCells,
        completed,
        partial,
        empty,
        incomplete: partial + empty,
        completionRate: totalCells > 0 ? Math.round((completed / totalCells) * 100) : 0,
      },
    };
  }, [disabledSubjectsByGrade, filteredClasses, scoresByDocId, selectedTerm]);

  const gradeReports = useMemo<GradeReportBlock[]>(() => {
    const byGrade = new Map<GradeLevel, ClassGroup[]>();
    for (const cls of filteredClasses) {
      const list = byGrade.get(cls.grade) ?? [];
      list.push(cls);
      byGrade.set(cls.grade, list);
    }

    const orderedGrades = Array.from(byGrade.keys()).sort(compareGrades);
    const subjectOrder = new Map<SubjectId, number>(SUBJECTS.map((s, idx) => [s.id, idx]));

    return orderedGrades.map((grade) => {
      const gradeClasses = [...(byGrade.get(grade) ?? [])].sort((a, b) =>
        a.section.localeCompare(b.section, 'en')
      );
      const disabledSet = getDisabledSubjectsForGrade(grade, disabledSubjectsByGrade);
      const activeSubjects = getActiveSubjectsForGrade(grade, disabledSubjectsByGrade);

      let gradeStudents = 0;
      let completedCount = 0;
      let partialCount = 0;
      let emptyCount = 0;
      let totalActiveCells = 0;
      const targetCells: CellCompletion[] = [];
      const pendingSubjectSet = new Set<SubjectId>();
      const incompleteCountBySubject = new Map<SubjectId, number>();

      for (const cls of gradeClasses) {
        gradeStudents += cls.students.length;
        for (const subj of activeSubjects) {
          const cell = cellMap.get(`${cls.key}__${subj.id}`);
          if (!cell) continue;
          totalActiveCells += 1;
          if (cell.state === 'completed') completedCount += 1;
          else if (cell.state === 'partial') partialCount += 1;
          else emptyCount += 1;

          const matchesFilter =
            statusFilter === 'completed'
              ? cell.state === 'completed'
              : statusFilter === 'partial'
              ? cell.state === 'partial'
              : statusFilter === 'empty'
              ? cell.state === 'empty'
              : cell.state !== 'completed';

          if (matchesFilter) {
            targetCells.push(cell);
            pendingSubjectSet.add(subj.id);
            incompleteCountBySubject.set(
              subj.id,
              (incompleteCountBySubject.get(subj.id) ?? 0) + 1
            );
          }
        }
      }

      const pendingSubjects = activeSubjects.filter((s) => pendingSubjectSet.has(s.id));

      const groupMap = new Map<
        string,
        {
          teacherName: string;
          sections: Set<string>;
          subjectIds: Set<SubjectId>;
          cells: CellCompletion[];
          emptyCount: number;
          partialCount: number;
          completedCount: number;
        }
      >();

      for (const cell of targetCells) {
        const assignedTeacher =
          teacherAssignmentsByDocId
            .get(buildAssignmentDocId(cell.grade, cell.section, cell.subjectId))
            ?.teacherName?.trim() || '';
        const groupKey = assignedTeacher
          ? `teacher::${assignedTeacher}`
          : `unassigned::${cell.subjectId}`;

        let entry = groupMap.get(groupKey);
        if (!entry) {
          entry = {
            teacherName: assignedTeacher,
            sections: new Set<string>(),
            subjectIds: new Set<SubjectId>(),
            cells: [],
            emptyCount: 0,
            partialCount: 0,
            completedCount: 0,
          };
          groupMap.set(groupKey, entry);
        }
        entry.sections.add(cell.section);
        entry.subjectIds.add(cell.subjectId);
        entry.cells.push(cell);
        if (cell.state === 'completed') entry.completedCount += 1;
        else if (cell.state === 'partial') entry.partialCount += 1;
        else entry.emptyCount += 1;
      }

      const groups: PendingReportGroup[] = Array.from(groupMap.entries())
        .map(([key, entry]) => {
          const sortedSubjectIds = Array.from(entry.subjectIds).sort(
            (a, b) => (subjectOrder.get(a) ?? 0) - (subjectOrder.get(b) ?? 0)
          );
          const sortedCells = [...entry.cells].sort((a, b) => {
            const secDiff = a.section.localeCompare(b.section, 'en');
            if (secDiff !== 0) return secDiff;
            return (subjectOrder.get(a.subjectId) ?? 0) - (subjectOrder.get(b.subjectId) ?? 0);
          });
          return {
            key,
            teacherName: entry.teacherName,
            sections: Array.from(entry.sections).sort((a, b) => a.localeCompare(b, 'en')),
            subjectIds: sortedSubjectIds,
            subjectNames: sortedSubjectIds.map((id) => SUBJECT_MAP[id].name),
            cells: sortedCells,
            emptyCount: entry.emptyCount,
            partialCount: entry.partialCount,
            completedCount: entry.completedCount,
          };
        })
        .sort((a, b) => {
          if (a.teacherName && !b.teacherName) return -1;
          if (!a.teacherName && b.teacherName) return 1;
          if (a.teacherName && b.teacherName) {
            return a.teacherName.localeCompare(b.teacherName, 'km');
          }
          return (subjectOrder.get(a.subjectIds[0]) ?? 0) - (subjectOrder.get(b.subjectIds[0]) ?? 0);
        });

      return {
        grade,
        classes: gradeClasses,
        totalStudents: gradeStudents,
        activeSubjectCount: activeSubjects.length,
        disabledSubjectIds: Array.from(disabledSet),
        pendingSubjects,
        incompleteCountBySubject,
        totalActiveCells,
        completedCount,
        partialCount,
        emptyCount,
        completionRate:
          totalActiveCells > 0 ? Math.round((completedCount / totalActiveCells) * 100) : 0,
        groups,
      };
    });
  }, [cellMap, disabledSubjectsByGrade, filteredClasses, statusFilter, teacherAssignmentsByDocId]);

  const activeTermLabel = TERMS.find((t) => t.id === selectedTerm)?.label ?? selectedTerm;

  const activeSchoolName = schoolConfig?.schoolName?.trim() || DEFAULT_SCHOOL_NAME;

  const buildGradeReportText = (blocks: GradeReportBlock[]): string => {
    const lines: string[] = [
      `📋 របាយការណ៍តាមដានការបញ្ចូលពិន្ទុ — ${activeTermLabel}`,
      `🏫 ${activeSchoolName}`,
    ];

    for (const block of blocks) {
      lines.push('');
      lines.push(
        `📌 ថ្នាក់ទី ${block.grade} (${block.classes.length} ថ្នាក់ · ${block.totalStudents} សិស្ស · សម្រេច ${block.completionRate}%)`
      );
      if (block.disabledSubjectIds.length > 0) {
        const disabledNames = block.disabledSubjectIds
          .map((id) => SUBJECT_MAP[id]?.name)
          .filter(Boolean)
          .join(', ');
        lines.push(`   (មុខវិជ្ជាគ្មានម៉ោងបង្រៀន៖ ${disabledNames})`);
      }

      if (block.groups.length === 0) {
        lines.push(
          statusFilter === 'completed'
            ? '   - មិនទាន់មានមុខវិជ្ជាបញ្ចូលពិន្ទុគ្រប់ទេ'
            : '   ✅ គ្រប់មុខវិជ្ជាដំណើរការបានបញ្ចូលពិន្ទុគ្រប់ ១០០% ហើយ'
        );
        continue;
      }

      for (const group of block.groups) {
        const classText = formatGradeAndSections(block.grade, group.sections);
        const subjectText = group.subjectNames.join(', ');
        const teacherText = group.teacherName
          ? `គ្រូបង្រៀនឈ្មោះ៖ ${group.teacherName}`
          : 'មិនទាន់កំណត់ឈ្មោះគ្រូ';
        lines.push(
          `   - ${classText} · មុខវិជ្ជា៖ ${subjectText} · ${teacherText} — ${getGroupStatusLabel(group)}`
        );
      }
    }

    return lines.join('\n');
  };

  const handleCopyText = async (text: string, key: string) => {
    const ok = await copyTextToClipboard(text);
    if (ok) {
      setCopiedKey(key);
      setTimeout(() => setCopiedKey(null), 2200);
    }
  };

  const handleCopyCellLink = async (
    grade: GradeLevel,
    section: string,
    subjectId: SubjectId,
    key: string
  ) => {
    const url = buildTeacherShareUrl({
      subject: subjectId,
      grade,
      section,
      term: selectedTerm,
    });
    await handleCopyText(url, key);
  };

  const handleExportReport = () => {
    exportCompletionReportExcel(
      filteredClasses,
      cellMap,
      activeTermLabel,
      disabledSubjectsByGrade
    );
  };

  const openSubjectSettings = () => {
    const initialMap: Partial<Record<GradeLevel, SubjectId[]>> = {};
    for (const g of GRADES) {
      const set = getDisabledSubjectsForGrade(g, disabledSubjectsByGrade);
      if (set.size > 0) {
        initialMap[g] = Array.from(set);
      }
    }
    setDraftDisabledMap(initialMap);
    const defaultGrade: GradeLevel =
      gradeFilter !== 'all' && GRADES.includes(gradeFilter as GradeLevel)
        ? (gradeFilter as GradeLevel)
        : '7';
    setSelectedSettingsGrades([defaultGrade]);
    setSettingsError(null);
    setSubjectSettingsOpen(true);
  };

  const toggleSettingsGradeSelection = (grade: GradeLevel) => {
    setSelectedSettingsGrades((prev) => {
      if (prev.includes(grade)) {
        return prev.filter((g) => g !== grade);
      }
      return [...prev, grade].sort(compareGrades);
    });
  };

  const toggleDraftSubjectForSelectedGrades = (subjectId: SubjectId) => {
    if (selectedSettingsGrades.length === 0) return;
    setDraftDisabledMap((prev) => {
      const disabledInAllSelected = selectedSettingsGrades.every((g) =>
        (prev[g] ?? []).includes(subjectId)
      );
      const next = { ...prev };
      for (const g of selectedSettingsGrades) {
        const current = new Set<SubjectId>(next[g] ?? []);
        if (disabledInAllSelected) {
          current.delete(subjectId);
        } else {
          current.add(subjectId);
        }
        if (current.size > 0) {
          next[g] = Array.from(current);
        } else {
          delete next[g];
        }
      }
      return next;
    });
  };

  const enableAllDraftForSelectedGrades = () => {
    if (selectedSettingsGrades.length === 0) return;
    setDraftDisabledMap((prev) => {
      const next = { ...prev };
      for (const g of selectedSettingsGrades) {
        delete next[g];
      }
      return next;
    });
  };

  const handleSaveSubjectSettings = async () => {
    if (!onSaveDisabledSubjectsByGrade || !isAdmin) {
      setSubjectSettingsOpen(false);
      return;
    }
    setSavingSettings(true);
    setSettingsError(null);
    try {
      await onSaveDisabledSubjectsByGrade(draftDisabledMap);
      setSubjectSettingsOpen(false);
    } catch (err) {
      setSettingsError(
        err instanceof Error ? err.message : 'មិនអាចរក្សាទុកការកំណត់មុខវិជ្ជាបានទេ។'
      );
    } finally {
      setSavingSettings(false);
    }
  };

  const selectedGradeCount = selectedSettingsGrades.length;

  const resolvedTelegramTerm =
    draftTelegramTerm && draftTelegramTerm !== 'active' ? draftTelegramTerm : selectedTerm;

  const telegramPreviewSummary = useMemo(
    () =>
      buildIncompleteTelegramReport({
        classGroups,
        scoresByDocId,
        teacherAssignmentsByDocId,
        termId: resolvedTelegramTerm,
        disabledSubjectsByGrade,
        schoolName: activeSchoolName,
      }),
    [
      activeSchoolName,
      classGroups,
      disabledSubjectsByGrade,
      resolvedTelegramTerm,
      scoresByDocId,
      teacherAssignmentsByDocId,
    ]
  );

  const formattedDeadline = useMemo(
    () =>
      schoolConfig?.scoreEntryAutoLockEnabled
        ? formatPhnomPenhDateTime(schoolConfig?.scoreEntryDeadlineAt)
        : '',
    [schoolConfig?.scoreEntryAutoLockEnabled, schoolConfig?.scoreEntryDeadlineAt]
  );

  const handleToggleAutoLockDraft = (checked: boolean) => {
    setDraftAutoLockEnabled(checked);
    setLockControlFeedback(null);
    if (checked && !draftDeadlineLocal) {
      const today = getPhnomPenhClock().dateStr;
      setDraftDeadlineLocal(`${today}T17:00`);
    }
  };

  const handleSaveScoreDeadline = async () => {
    if (!onSaveScoreEntryControl || !isAdmin) return;
    setLockControlFeedback(null);

    if (draftAutoLockEnabled) {
      const parsed = fromPhnomPenhDatetimeLocalValue(draftDeadlineLocal);
      if (!parsed) {
        setLockControlFeedback({
          type: 'error',
          message: 'សូមជ្រើសរើសថ្ងៃ និងម៉ោងកំណត់បិទឱ្យបានត្រឹមត្រូវ។',
        });
        return;
      }
      if (parsed.getTime() <= Date.now()) {
        setLockControlFeedback({
          type: 'error',
          message: 'ពេលវេលាកំណត់បិទស្វ័យប្រវត្តិត្រូវតែនៅខាងមុខពេលវេលាបច្ចុប្បន្ន។',
        });
        return;
      }
      setSavingLockControl(true);
      try {
        await onSaveScoreEntryControl({
          locked: false,
          autoLockEnabled: true,
          deadlineAt: parsed.toISOString(),
        });
        setLockControlFeedback({
          type: 'success',
          message: 'បានរក្សាទុកពេលវេលាកំណត់បិទការបញ្ចូលពិន្ទុស្វ័យប្រវត្តិរួចរាល់។',
        });
      } catch (err) {
        setLockControlFeedback({
          type: 'error',
          message:
            err instanceof Error ? err.message : 'មិនអាចរក្សាទុកការកំណត់បិទស្វ័យប្រវត្តិបានទេ។',
        });
      } finally {
        setSavingLockControl(false);
      }
    } else {
      setSavingLockControl(true);
      try {
        await onSaveScoreEntryControl({
          locked: false,
          autoLockEnabled: false,
          deadlineAt: '',
        });
        setLockControlFeedback({
          type: 'success',
          message: 'បានបើកការបញ្ចូលពិន្ទុ និងដកម៉ោងកំណត់បិទស្វ័យប្រវត្តិចេញ។',
        });
      } catch (err) {
        setLockControlFeedback({
          type: 'error',
          message: err instanceof Error ? err.message : 'មិនអាចរក្សាទុកការកំណត់បានទេ។',
        });
      } finally {
        setSavingLockControl(false);
      }
    }
  };

  const handleLockImmediately = async () => {
    if (!onSaveScoreEntryControl || !isAdmin) return;
    setSavingLockControl(true);
    setLockControlFeedback(null);
    try {
      await onSaveScoreEntryControl({
        locked: true,
        autoLockEnabled: false,
        deadlineAt: '',
      });
      setLockControlFeedback({
        type: 'success',
        message: 'បានបិទការបញ្ចូលពិន្ទុភ្លាមៗ (គ្រូមិនអាចកែពិន្ទុបានទេ រហូតទាល់តែបើកវិញ)។',
      });
    } catch (err) {
      setLockControlFeedback({
        type: 'error',
        message: err instanceof Error ? err.message : 'មិនអាចបិទការបញ្ចូលពិន្ទុបានទេ។',
      });
    } finally {
      setSavingLockControl(false);
    }
  };

  const handleReopenScoreEntry = async () => {
    if (!onSaveScoreEntryControl || !isAdmin) return;
    setSavingLockControl(true);
    setLockControlFeedback(null);
    try {
      await onSaveScoreEntryControl({
        locked: false,
        autoLockEnabled: false,
        deadlineAt: '',
      });
      setDraftAutoLockEnabled(false);
      setDraftDeadlineLocal('');
      setLockControlFeedback({
        type: 'success',
        message: 'បានបើកដំណើរការបញ្ចូលពិន្ទុឡើងវិញហើយ។',
      });
    } catch (err) {
      setLockControlFeedback({
        type: 'error',
        message: err instanceof Error ? err.message : 'មិនអាចបើកការបញ្ចូលពិន្ទុវិញបានទេ។',
      });
    } finally {
      setSavingLockControl(false);
    }
  };

  const handleSaveTelegramSchedule = async () => {
    if (!onSaveTelegramSchedule || !isAdmin) return;
    setSavingTelegramConfig(true);
    setTelegramFeedback(null);
    try {
      await onSaveTelegramSchedule({
        enabled: draftTelegramEnabled,
        scheduleTime: draftTelegramTime,
        reportTerm: draftTelegramTerm,
      });
      if (onRefreshTelegramStatus) {
        await onRefreshTelegramStatus();
      }
      setTelegramFeedback({
        type: 'success',
        message: draftTelegramEnabled
          ? `បានរក្សាទុកកាលវិភាគផ្ញើ Telegram ស្វ័យប្រវត្តិម៉ោង ${draftTelegramTime} រៀងរាល់ថ្ងៃ។`
          : 'បានបិទការផ្ញើ Telegram ស្វ័យប្រវត្តិ។',
      });
    } catch (err) {
      setTelegramFeedback({
        type: 'error',
        message: err instanceof Error ? err.message : 'មិនអាចរក្សាទុកកាលវិភាគ Telegram បានទេ។',
      });
    } finally {
      setSavingTelegramConfig(false);
    }
  };

  const handleSendTelegramNow = async () => {
    if (!onSendTelegramReport || !isAdmin) return;
    setSendingTelegramNow(true);
    setTelegramFeedback(null);
    try {
      const result = await onSendTelegramReport({
        termId: resolvedTelegramTerm,
        autoTrigger: false,
      });
      setTelegramFeedback({
        type: 'success',
        message: result.message,
      });
    } catch (err) {
      setTelegramFeedback({
        type: 'error',
        message: err instanceof Error ? err.message : 'មិនអាចផ្ញើរបាយការណ៍ទៅ Telegram បានទេ។',
      });
    } finally {
      setSendingTelegramNow(false);
    }
  };

  const handleRefreshTelegramStatus = async () => {
    if (!onRefreshTelegramStatus || !isAdmin) return;
    setRefreshingTelegramStatus(true);
    setTelegramFeedback(null);
    try {
      const latest = await onRefreshTelegramStatus();
      if (latest?.configured) {
        setTelegramFeedback({
          type: 'success',
          message: 'TELEGRAM_BOT_TOKEN និង TELEGRAM_CHAT_ID បានភ្ជាប់រួចរាល់ និងអាចផ្ញើទៅ Telegram បានហើយ។',
        });
      } else {
        setTelegramFeedback({
          type: 'error',
          message: 'មិនទាន់មានតម្លៃគ្រប់គ្រាន់ក្នុង AI Studio Secrets ទេ (សូមបញ្ចូលតម្លៃ Value នៅក្នុង Secrets រួចចុចពិនិត្យម្តងទៀត)។',
        });
      }
    } catch (err) {
      setTelegramFeedback({
        type: 'error',
        message: err instanceof Error ? err.message : 'មិនអាចផ្ទៀងផ្ទាត់ស្ថានភាព Telegram បានទេ។',
      });
    } finally {
      setRefreshingTelegramStatus(false);
    }
  };

  return (
    <div className="space-y-6">
      {/* 4-Column Architectural KPI Summary Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-4 surface-card rounded-2xl overflow-hidden divide-y lg:divide-y-0 lg:divide-x divide-slate-200/80">
        <div className="p-5 space-y-1.5">
          <div className="text-xs font-medium text-slate-500">សិស្សសរុបក្នុងប្រព័ន្ធ</div>
          <div className="text-2xl sm:text-3xl font-bold font-numeric text-[#102454]">
            {totalStudents}
          </div>
          <div className="text-xs text-slate-500">
            ចែកចេញជា <span className="font-numeric font-semibold text-slate-700">{classGroups.length}</span> ថ្នាក់
          </div>
        </div>

        <div className="p-5 space-y-1.5">
          <div className="text-xs font-medium text-slate-500 flex items-center gap-1.5">
            <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
            មុខវិជ្ជាដំណើរការបានបញ្ចូល
          </div>
          <div className="text-2xl sm:text-3xl font-bold font-numeric text-emerald-700">
            {summary.completed}
            <span className="text-sm font-normal text-slate-400">/{summary.totalCells}</span>
          </div>
          <div className="flex items-center gap-2 text-xs text-emerald-700 font-numeric font-semibold">
            <span>សម្រេចបាន {summary.completionRate}%</span>
            <span className="w-16 h-1.5 bg-emerald-100 rounded-full overflow-hidden" aria-hidden="true">
              <span
                className="block h-full bg-emerald-600 rounded-full"
                style={{ width: `${summary.completionRate}%` }}
              />
            </span>
          </div>
        </div>

        <div className="p-5 space-y-1.5">
          <div className="text-xs font-medium text-slate-500 flex items-center gap-1.5">
            <Clock className="w-3.5 h-3.5 text-amber-600 shrink-0" />
            កំពុងបញ្ចូលមិនទាន់គ្រប់
          </div>
          <div className="text-2xl sm:text-3xl font-bold font-numeric text-amber-700">
            {summary.partial}
          </div>
          <div className="text-xs text-slate-500">មានសិស្សខ្លះមិនទាន់មានពិន្ទុ</div>
        </div>

        <div className="p-5 space-y-1.5">
          <div className="text-xs font-medium text-slate-500 flex items-center gap-1.5">
            <Minus className="w-3.5 h-3.5 text-rose-600 shrink-0" />
            មិនទាន់បានបញ្ចូល
          </div>
          <div className="text-2xl sm:text-3xl font-bold font-numeric text-rose-700">
            {summary.empty}
          </div>
          <div className="text-xs text-slate-500">
            {totalDisabledAssignments > 0
              ? `បានដកមុខវិជ្ជាគ្មានម៉ោង (${totalDisabledAssignments}) ចេញ`
              : 'អាចចម្លងរបាយការណ៍ ឬលីងផ្ញើគ្រូភ្លាមៗ'}
          </div>
        </div>
      </div>

      {/* Automation & Governance Controls: Score-Entry Auto-Lock + Telegram Auto-Report */}
      <div className="grid grid-cols-1 xl:grid-cols-2 gap-5">
        {/* Card 1: Score Entry Auto-Lock Control */}
        <section className="surface-card rounded-2xl p-5 space-y-4 flex flex-col justify-between">
          <div className="space-y-3">
            <div className="flex flex-wrap items-start justify-between gap-3">
              <div className="flex items-start gap-3">
                <div
                  className={`w-10 h-10 rounded-xl flex items-center justify-center shrink-0 border ${
                    isScoreEntryClosed
                      ? 'bg-rose-50 text-rose-700 border-rose-200'
                      : 'bg-emerald-50 text-emerald-700 border-emerald-200'
                  }`}
                >
                  {isScoreEntryClosed ? (
                    <Lock className="w-5 h-5" />
                  ) : (
                    <LockOpen className="w-5 h-5" />
                  )}
                </div>
                <div className="space-y-0.5">
                  <h3 className="font-khmer-heading text-base font-bold text-[#102454]">
                    កំណត់ការបិទ/បើកបញ្ចូលពិន្ទុស្វ័យប្រវត្តិ
                  </h3>
                  <p className="text-xs text-slate-500 leading-relaxed">
                    ដល់ម៉ោងកំណត់ ប្រព័ន្ធនឹងបិទការបញ្ចូលពិន្ទុស្វ័យប្រវត្តិ រហូតទាល់តែរដ្ឋបាលបើកវិញ
                  </p>
                </div>
              </div>

              <span
                className={`px-2.5 py-1 rounded-md text-xs font-semibold border whitespace-nowrap ${
                  isScoreEntryClosed
                    ? 'bg-rose-50 text-rose-800 border-rose-200'
                    : 'bg-emerald-50 text-emerald-800 border-emerald-200'
                }`}
              >
                {isScoreEntryClosed ? 'បានបិទការបញ្ចូលពិន្ទុ' : 'កំពុងបើកឱ្យបញ្ចូល'}
              </span>
            </div>

            {formattedDeadline && !isScoreEntryClosed && (
              <div className="px-3.5 py-2.5 rounded-xl bg-amber-50/80 border border-amber-200 text-xs text-amber-900">
                ម៉ោងកំណត់បិទស្វ័យប្រវត្តិបន្ទាប់៖{' '}
                <strong className="font-numeric">{formattedDeadline}</strong> (ម៉ោងកម្ពុជា)
              </div>
            )}

            {lockControlFeedback && (
              <div
                className={`p-3 rounded-xl border text-xs flex items-start gap-2 ${
                  lockControlFeedback.type === 'success'
                    ? 'bg-emerald-50 border-emerald-200 text-emerald-800'
                    : 'bg-rose-50 border-rose-200 text-rose-800'
                }`}
              >
                {lockControlFeedback.type === 'success' ? (
                  <CheckCircle2 className="w-4 h-4 shrink-0 mt-0.5" />
                ) : (
                  <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                )}
                <span>{lockControlFeedback.message}</span>
              </div>
            )}

            <div className="space-y-3 pt-1">
              <label className="flex items-center gap-2.5 text-xs sm:text-sm font-medium text-slate-800 cursor-pointer select-none">
                <input
                  type="checkbox"
                  disabled={!isAdmin || savingLockControl}
                  checked={draftAutoLockEnabled}
                  onChange={(e) => handleToggleAutoLockDraft(e.target.checked)}
                  className="w-4 h-4 rounded-sm border-slate-300 text-[#142B63] focus:ring-[#142B63]"
                />
                <span>កំណត់ថ្ងៃ និងម៉ោងបិទការបញ្ចូលពិន្ទុស្វ័យប្រវត្តិ (ម៉ោងកម្ពុជា UTC+7)</span>
              </label>

              {draftAutoLockEnabled && (
                <div className="pl-6">
                  <input
                    type="datetime-local"
                    disabled={!isAdmin || savingLockControl}
                    value={draftDeadlineLocal}
                    onChange={(e) => {
                      setDraftDeadlineLocal(e.target.value);
                      setLockControlFeedback(null);
                    }}
                    aria-label="ថ្ងៃ និងម៉ោងកំណត់បិទការបញ្ចូលពិន្ទុ"
                    className="w-full sm:w-72 h-10 px-3 text-sm font-numeric bg-white border border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-[#142B63]/20 focus:border-[#142B63] disabled:bg-slate-100"
                  />
                </div>
              )}
            </div>
          </div>

          <div className="pt-3 border-t border-slate-100 flex flex-wrap items-center justify-between gap-2.5">
            {!isAdmin ? (
              <span className="text-xs text-slate-500">
                មានតែរដ្ឋបាលសាលារៀនប៉ុណ្ណោះដែលអាចបិទ ឬបើកការបញ្ចូលពិន្ទុបាន។
              </span>
            ) : (
              <>
                <div className="flex flex-wrap items-center gap-2">
                  {isScoreEntryClosed ? (
                    <button
                      type="button"
                      disabled={savingLockControl}
                      onClick={() => void handleReopenScoreEntry()}
                      className="inline-flex items-center gap-1.5 h-9 px-4 text-xs font-semibold text-white bg-emerald-700 rounded-xl hover:bg-emerald-800 disabled:opacity-60 transition-colors cursor-pointer whitespace-nowrap"
                    >
                      {savingLockControl ? (
                        <Loader2 className="w-3.5 h-3.5 animate-spin" />
                      ) : (
                        <LockOpen className="w-3.5 h-3.5" />
                      )}
                      បើកការបញ្ចូលពិន្ទុវិញ
                    </button>
                  ) : (
                    <button
                      type="button"
                      disabled={savingLockControl}
                      onClick={() => void handleLockImmediately()}
                      className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-semibold text-rose-700 bg-rose-50 border border-rose-200 rounded-xl hover:bg-rose-100 disabled:opacity-60 transition-colors cursor-pointer whitespace-nowrap"
                    >
                      <Lock className="w-3.5 h-3.5" />
                      បិទភ្លាមឥឡូវនេះ
                    </button>
                  )}
                </div>

                <button
                  type="button"
                  disabled={savingLockControl || (isScoreEntryClosed && !draftAutoLockEnabled)}
                  onClick={() => void handleSaveScoreDeadline()}
                  className="inline-flex items-center gap-1.5 h-9 px-4 text-xs font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] disabled:opacity-45 transition-colors cursor-pointer whitespace-nowrap"
                >
                  {savingLockControl && <Loader2 className="w-3.5 h-3.5 animate-spin" />}
                  រក្សាទុកម៉ោងកំណត់បិទ
                </button>
              </>
            )}
          </div>
        </section>

        {/* Card 2: Scheduled Telegram Auto-Report for Incomplete Classes */}
        <section className="surface-card rounded-2xl p-5 space-y-4 flex flex-col justify-between">
          <div className="space-y-3">
            <div className="flex flex-wrap items-start justify-between gap-3">
              <div className="flex items-start gap-3">
                <div className="w-10 h-10 rounded-xl bg-sky-50 text-sky-700 border border-sky-200 flex items-center justify-center shrink-0">
                  <Send className="w-5 h-5" />
                </div>
                <div className="space-y-0.5">
                  <h3 className="font-khmer-heading text-base font-bold text-[#102454]">
                    ផ្ញើរបាយការណ៍ស្វ័យប្រវត្តិទៅ Telegram សាលា
                  </h3>
                  <p className="text-xs text-slate-500 leading-relaxed">
                    ផ្ញើបញ្ជីថ្នាក់ និងមុខវិជ្ជាមិនទាន់បានបញ្ចូលពិន្ទុ ទៅកាន់ Telegram តាមម៉ោងកំណត់
                  </p>
                </div>
              </div>

              <span
                className={`px-2.5 py-1 rounded-md text-xs font-semibold font-numeric border whitespace-nowrap ${
                  telegramPreviewSummary.incompleteClassCount > 0
                    ? 'bg-amber-50 text-amber-900 border-amber-200'
                    : 'bg-emerald-50 text-emerald-800 border-emerald-200'
                }`}
              >
                {telegramPreviewSummary.incompleteClassCount > 0
                  ? `ខ្វះ ${telegramPreviewSummary.incompleteClassCount}/${telegramPreviewSummary.totalClassCount} ថ្នាក់`
                  : 'គ្រប់ថ្នាក់ ១០០%'}
              </span>
            </div>

            {isAdmin && (
              <div
                className={`p-3 rounded-xl border text-xs space-y-2 ${
                  telegramStatus?.configured
                    ? 'bg-emerald-50/70 border-emerald-200 text-emerald-950'
                    : 'bg-amber-50 border-amber-200 text-amber-950'
                }`}
              >
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <span className="font-semibold">
                    ស្ថានភាព Telegram Secrets (កំណត់ក្នុង AI Studio Secrets)៖
                  </span>
                  <button
                    type="button"
                    disabled={refreshingTelegramStatus}
                    onClick={() => void handleRefreshTelegramStatus()}
                    className="inline-flex items-center gap-1 h-7 px-2.5 text-[11px] font-medium bg-white border border-slate-300 rounded-lg text-slate-700 hover:bg-slate-50 disabled:opacity-60 cursor-pointer"
                  >
                    <RefreshCw
                      className={`w-3 h-3 ${refreshingTelegramStatus ? 'animate-spin' : ''}`}
                    />
                    ពិនិត្យម្តងទៀត
                  </button>
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-1.5 font-mono text-[11px]">
                  <div className="flex items-center justify-between gap-2 px-2.5 py-1.5 rounded-lg bg-white/85 border border-slate-200/80">
                    <span className="font-semibold text-slate-700">TELEGRAM_BOT_TOKEN</span>
                    <span
                      className={`font-sans font-semibold ${
                        telegramStatus?.hasToken ? 'text-emerald-700' : 'text-amber-700'
                      }`}
                    >
                      {telegramStatus?.hasToken ? 'រួចរាល់' : 'មិនទាន់មានតម្លៃ'}
                    </span>
                  </div>
                  <div className="flex items-center justify-between gap-2 px-2.5 py-1.5 rounded-lg bg-white/85 border border-slate-200/80">
                    <span className="font-semibold text-slate-700">TELEGRAM_CHAT_ID</span>
                    <span
                      className={`font-sans font-semibold ${
                        telegramStatus?.hasChatId ? 'text-emerald-700' : 'text-amber-700'
                      }`}
                    >
                      {telegramStatus?.hasChatId ? 'រួចរាល់' : 'មិនទាន់មានតម្លៃ'}
                    </span>
                  </div>
                </div>

                {!telegramStatus?.configured && (
                  <p className="text-[11px] leading-relaxed text-amber-900">
                    ដើម្បីសុវត្ថិភាព Bot Token សូមបញ្ចូលតម្លៃក្នុងប្រអប់ <strong>Secret value</strong> នៃ AI Studio Secrets សម្រាប់ <span className="font-mono font-semibold">TELEGRAM_BOT_TOKEN</span> (ពី @BotFather) និង <span className="font-mono font-semibold">TELEGRAM_CHAT_ID</span> (លេខ ID ក្រុម Telegram សាលា ឧ. -100...)។
                  </p>
                )}
              </div>
            )}

            {/* Shared Teacher Entry URL included in automated Telegram reports */}
            <div className="p-2.5 rounded-xl bg-slate-50 border border-slate-200/80 flex flex-wrap items-center justify-between gap-2 text-xs">
              <div className="flex items-center gap-2 min-w-0">
                <Link2 className="w-3.5 h-3.5 text-[#142B63] shrink-0" />
                <span className="text-slate-600 shrink-0">លីងគ្រូក្នុងរបាយការណ៍៖</span>
                <span className="font-mono text-[11px] text-slate-800 truncate">
                  {buildTeacherShareUrl({ term: resolvedTelegramTerm })}
                </span>
              </div>
              <button
                type="button"
                onClick={() =>
                  void handleCopyText(
                    buildTeacherShareUrl({ term: resolvedTelegramTerm }),
                    'copy_auto_report_teacher_link'
                  )
                }
                className="inline-flex items-center gap-1 h-7 px-2.5 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-100 cursor-pointer shrink-0"
              >
                {copiedKey === 'copy_auto_report_teacher_link' ? (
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
            </div>

            {telegramFeedback && (
              <div
                className={`p-3 rounded-xl border text-xs flex items-start gap-2 ${
                  telegramFeedback.type === 'success'
                    ? 'bg-emerald-50 border-emerald-200 text-emerald-800'
                    : 'bg-rose-50 border-rose-200 text-rose-800'
                }`}
              >
                {telegramFeedback.type === 'success' ? (
                  <CheckCircle2 className="w-4 h-4 shrink-0 mt-0.5" />
                ) : (
                  <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                )}
                <span>{telegramFeedback.message}</span>
              </div>
            )}

            <div className="space-y-3 pt-1">
              <label className="flex items-center gap-2.5 text-xs sm:text-sm font-medium text-slate-800 cursor-pointer select-none">
                <input
                  type="checkbox"
                  disabled={!isAdmin || savingTelegramConfig}
                  checked={draftTelegramEnabled}
                  onChange={(e) => {
                    setDraftTelegramEnabled(e.target.checked);
                    setTelegramFeedback(null);
                  }}
                  className="w-4 h-4 rounded-sm border-slate-300 text-[#142B63] focus:ring-[#142B63]"
                />
                <span>បើកការផ្ញើស្វ័យប្រវត្តិរៀងរាល់ថ្ងៃ (ចំពោះថ្នាក់នៅខ្វះពិន្ទុ)</span>
              </label>

              <div className="pl-6 flex flex-wrap items-center gap-3">
                <div className="flex items-center gap-2">
                  <span className="text-xs text-slate-600 whitespace-nowrap">ម៉ោងផ្ញើ៖</span>
                  <input
                    type="time"
                    disabled={!isAdmin || savingTelegramConfig}
                    value={draftTelegramTime}
                    onChange={(e) => setDraftTelegramTime(e.target.value)}
                    aria-label="ម៉ោងផ្ញើរបាយការណ៍ទៅ Telegram"
                    className="h-9 px-2.5 text-sm font-numeric bg-white border border-slate-300 rounded-xl focus:outline-none focus:ring-2 focus:ring-[#142B63]/20 focus:border-[#142B63] disabled:bg-slate-100"
                  />
                </div>

                <div className="flex items-center gap-2">
                  <span className="text-xs text-slate-600 whitespace-nowrap">សម័យកាល៖</span>
                  <select
                    disabled={!isAdmin || savingTelegramConfig}
                    value={draftTelegramTerm}
                    onChange={(e) => setDraftTelegramTerm(e.target.value)}
                    aria-label="សម័យកាលសម្រាប់របាយការណ៍ Telegram"
                    className="h-9 px-2.5 text-xs font-medium bg-white border border-slate-300 rounded-xl focus:outline-none focus:border-[#142B63] disabled:bg-slate-100"
                  >
                    <option value="active">ប្រើសម័យកាលកំពុងមើល</option>
                    {TERMS.map((t) => (
                      <option key={t.id} value={t.id}>
                        {t.label}
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              {(schoolConfig?.telegramLastSentAt || schoolConfig?.telegramLastStatus) && (
                <div className="text-xs text-slate-500 pl-6 space-y-0.5">
                  {schoolConfig?.telegramLastSentAt && (
                    <div>
                      ផ្ញើចុងក្រោយ៖{' '}
                      <span className="font-numeric font-medium text-slate-700">
                        {formatPhnomPenhDateTime(schoolConfig.telegramLastSentAt)}
                      </span>
                    </div>
                  )}
                  {schoolConfig?.telegramLastStatus && (
                    <div className="text-slate-600">{schoolConfig.telegramLastStatus}</div>
                  )}
                </div>
              )}

              {telegramPreviewOpen && (
                <div className="rounded-xl border border-slate-200 bg-slate-50 p-3 space-y-2">
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-xs font-semibold text-slate-700">
                      គំរូសារដែលនឹងផ្ញើទៅ Telegram៖
                    </span>
                    <button
                      type="button"
                      onClick={() =>
                        void handleCopyText(
                          telegramPreviewSummary.reportText,
                          'copy_telegram_preview'
                        )
                      }
                      className="inline-flex items-center gap-1 h-7 px-2.5 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-100 cursor-pointer"
                    >
                      {copiedKey === 'copy_telegram_preview' ? (
                        <>
                          <Check className="w-3 h-3 text-emerald-600" />
                          បានចម្លង
                        </>
                      ) : (
                        <>
                          <Copy className="w-3 h-3" />
                          ចម្លងសារ
                        </>
                      )}
                    </button>
                  </div>
                  <pre className="text-xs text-slate-700 whitespace-pre-wrap font-khmer max-h-44 overflow-y-auto leading-relaxed">
                    {telegramPreviewSummary.reportText}
                  </pre>
                </div>
              )}
            </div>
          </div>

          <div className="pt-3 border-t border-slate-100 flex flex-wrap items-center justify-between gap-2">
            <button
              type="button"
              onClick={() => setTelegramPreviewOpen((prev) => !prev)}
              className="inline-flex items-center gap-1.5 h-9 px-3 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 cursor-pointer whitespace-nowrap"
            >
              <Eye className="w-3.5 h-3.5" />
              {telegramPreviewOpen ? 'លាក់គំរូសារ' : 'មើលគំរូសារ'}
            </button>

            {isAdmin && (
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  disabled={savingTelegramConfig}
                  onClick={() => void handleSaveTelegramSchedule()}
                  className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-medium text-[#102454] bg-slate-100 border border-slate-300 rounded-xl hover:bg-slate-200 disabled:opacity-60 cursor-pointer whitespace-nowrap"
                >
                  {savingTelegramConfig && <Loader2 className="w-3.5 h-3.5 animate-spin" />}
                  រក្សាទុកកាលវិភាគ
                </button>
                <button
                  type="button"
                  disabled={sendingTelegramNow}
                  onClick={() => void handleSendTelegramNow()}
                  className="inline-flex items-center gap-1.5 h-9 px-4 text-xs font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] disabled:opacity-60 cursor-pointer whitespace-nowrap"
                >
                  {sendingTelegramNow ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <Send className="w-3.5 h-3.5 text-[#FDE68A]" />
                  )}
                  ផ្ញើទៅ Telegram ឥឡូវនេះ
                </button>
              </div>
            )}
          </div>
        </section>
      </div>

      {/* Controls Bar */}
      <div className="surface-card rounded-2xl p-4 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-3">
          <select
            aria-label="សម័យកាល"
            value={selectedTerm}
            onChange={(e) => onChangeTerm(e.target.value)}
            className="h-9 px-3 text-xs font-medium bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-[#1E3A8A]"
          >
            {TERMS.map((t) => (
              <option key={t.id} value={t.id}>
                {t.label}
              </option>
            ))}
          </select>

          <select
            aria-label="កម្រិតថ្នាក់"
            value={gradeFilter}
            onChange={(e) => setGradeFilter(e.target.value)}
            className="h-9 px-3 text-xs font-medium bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-[#1E3A8A]"
          >
            <option value="all">គ្រប់កម្រិតថ្នាក់ (7–12)</option>
            {GRADES.map((g) => (
              <option key={g} value={g}>
                ថ្នាក់ទី {g}
              </option>
            ))}
          </select>

          <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-xl border border-slate-200/70">
            {(
              [
                { id: 'all', label: 'មិនទាន់គ្រប់ + ទទេ' },
                { id: 'empty', label: 'មិនទាន់បញ្ចូល' },
                { id: 'partial', label: 'មិនទាន់គ្រប់' },
                { id: 'completed', label: 'បានបញ្ចូល' },
              ] as { id: StatusFilter; label: string }[]
            ).map((tab) => (
              <button
                key={tab.id}
                type="button"
                onClick={() => setStatusFilter(tab.id)}
                className={`px-2.5 py-1.5 text-xs font-medium rounded-lg transition-colors cursor-pointer whitespace-nowrap ${
                  statusFilter === tab.id
                    ? 'bg-white text-[#102454] font-semibold shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {tab.label}
              </button>
            ))}
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-xl border border-slate-200/70">
            <button
              type="button"
              onClick={() => setViewMode('grade')}
              className={`px-3 py-1.5 text-xs font-medium rounded-lg transition-colors cursor-pointer whitespace-nowrap ${
                viewMode === 'grade'
                  ? 'bg-white text-[#142B63] font-semibold shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              តាមកម្រិតថ្នាក់
            </button>
            <button
              type="button"
              onClick={() => setViewMode('matrix')}
              className={`px-3 py-1.5 text-xs font-medium rounded-lg transition-colors cursor-pointer whitespace-nowrap ${
                viewMode === 'matrix'
                  ? 'bg-white text-[#102454] font-semibold shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              តារាងទាំងអស់
            </button>
            <button
              type="button"
              onClick={() => setViewMode('checklist')}
              className={`px-3 py-1.5 text-xs font-medium rounded-lg transition-colors cursor-pointer whitespace-nowrap ${
                viewMode === 'checklist'
                  ? 'bg-white text-[#102454] font-semibold shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              បញ្ជីតាមថ្នាក់
            </button>
          </div>

          <button
            type="button"
            onClick={openSubjectSettings}
            className={`inline-flex items-center gap-1.5 h-9 px-3 text-xs font-medium rounded-xl border transition-colors cursor-pointer whitespace-nowrap ${
              totalDisabledAssignments > 0
                ? 'bg-amber-50 text-amber-900 border-amber-300 hover:bg-amber-100'
                : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
            }`}
          >
            <SlidersHorizontal className="w-3.5 h-3.5 text-amber-700" />
            កំណត់មុខវិជ្ជាមិនដំណើរការ
            {totalDisabledAssignments > 0 && (
              <span className="font-numeric font-bold text-amber-800">
                ({totalDisabledAssignments})
              </span>
            )}
          </button>

          {viewMode === 'grade' && gradeReports.length > 0 && (
            <button
              type="button"
              onClick={() =>
                void handleCopyText(buildGradeReportText(gradeReports), 'copy_all_grades_report')
              }
              className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] shadow-xs transition-colors cursor-pointer whitespace-nowrap"
            >
              {copiedKey === 'copy_all_grades_report' ? (
                <>
                  <Check className="w-3.5 h-3.5 text-[#FDE68A]" />
                  បានចម្លងរបាយការណ៍
                </>
              ) : (
                <>
                  <Copy className="w-3.5 h-3.5 text-[#FDE68A]" />
                  ចម្លងរបាយការណ៍ទាំងអស់
                </>
              )}
            </button>
          )}

          <button
            type="button"
            onClick={() => setMaxScoreTableOpen(true)}
            className="inline-flex items-center gap-1.5 h-9 px-3 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 transition-colors cursor-pointer whitespace-nowrap"
          >
            <Table2 className="w-3.5 h-3.5 text-[#142B63]" />
            ពិន្ទុអតិបរមា
          </button>

          <button
            type="button"
            onClick={handleExportReport}
            disabled={filteredClasses.length === 0}
            className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 disabled:opacity-50 transition-colors cursor-pointer whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" />
            នាំចេញ Excel
          </button>
        </div>
      </div>

      {/* Selected Cell Action Banner */}
      {activeCell && (
        <div className="bg-white border border-[#1E3A8A]/30 rounded-xl p-4 flex flex-wrap items-center justify-between gap-4">
          <div className="space-y-1">
            <div className="text-sm font-semibold text-slate-900">
              ថ្នាក់ {formatClassLabel(activeCell.grade, activeCell.section)} ·{' '}
              {SUBJECT_MAP[activeCell.subjectId].name} (អតិបរមា{' '}
              <span className="font-numeric">
                {getSubjectMaxScore(activeCell.grade, activeCell.subjectId)}
              </span>
              )
            </div>
            <div className="text-xs text-slate-600 flex flex-wrap items-center gap-2">
              {(() => {
                const assigned = teacherAssignmentsByDocId.get(
                  buildAssignmentDocId(activeCell.grade, activeCell.section, activeCell.subjectId)
                )?.teacherName;
                return assigned ? (
                  <>
                    <span className="font-semibold text-[#1E3A8A]">
                      គ្រូបង្រៀន៖ {assigned}
                    </span>
                    <span aria-hidden="true">·</span>
                  </>
                ) : null;
              })()}
              <span className="font-numeric font-medium">
                បានបញ្ចូល {activeCell.scoredCount}/{activeCell.totalStudents} សិស្ស ({activeCell.percent}%)
              </span>
              {activeCell.lastUpdatedBy && (
                <>
                  <span aria-hidden="true">·</span>
                  <span>កែប្រែចុងក្រោយដោយ {activeCell.lastUpdatedBy}</span>
                </>
              )}
              {activeCell.lastUpdatedAt && (
                <>
                  <span aria-hidden="true">·</span>
                  <span className="font-numeric">
                    {activeCell.lastUpdatedAt.toLocaleString('km-KH')}
                  </span>
                </>
              )}
            </div>
          </div>

          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() =>
                handleCopyCellLink(
                  activeCell.grade,
                  activeCell.section,
                  activeCell.subjectId,
                  `detail__${activeCell.classKey}__${activeCell.subjectId}`
                )
              }
              className="inline-flex items-center gap-1.5 h-9 px-3 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer whitespace-nowrap"
            >
              {copiedKey === `detail__${activeCell.classKey}__${activeCell.subjectId}` ? (
                <>
                  <Check className="w-3.5 h-3.5 text-emerald-600" />
                  បានចម្លងលីង
                </>
              ) : (
                <>
                  <Copy className="w-3.5 h-3.5" />
                  ចម្លងលីងផ្ញើគ្រូ
                </>
              )}
            </button>

            <button
              type="button"
              onClick={() =>
                onJumpToScoreSheet({
                  subject: activeCell.subjectId,
                  grade: activeCell.grade,
                  section: activeCell.section,
                  term: selectedTerm,
                })
              }
              className="inline-flex items-center gap-1.5 h-9 px-3.5 text-xs font-semibold text-white bg-[#1E3A8A] rounded-lg hover:bg-[#172554] cursor-pointer whitespace-nowrap"
            >
              បើកតារាងពិន្ទុ
              <ArrowUpRight className="w-3.5 h-3.5" />
            </button>

            <button
              type="button"
              onClick={() => setActiveCell(null)}
              className="p-2 text-slate-400 hover:text-slate-700 cursor-pointer"
              aria-label="បិទ"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>
      )}

      {/* Report Content */}
      {loading ? (
        <div className="bg-white border border-slate-200 rounded-xl p-6 space-y-3">
          {Array.from({ length: 5 }).map((_, i) => (
            <div key={i} className="h-10 bg-slate-100 rounded-lg animate-pulse" />
          ))}
        </div>
      ) : filteredClasses.length === 0 ? (
        <div className="bg-white border border-slate-200 rounded-xl px-6 py-16 text-center space-y-2">
          <h3 className="text-base font-semibold text-slate-900">
            មិនទាន់មានទិន្នន័យថ្នាក់រៀនសម្រាប់បង្ហាញរបាយការណ៍
          </h3>
          <p className="text-sm text-slate-500">
            សូមនាំចូលបញ្ជីឈ្មោះសិស្សជាមុនសិន ដើម្បីឱ្យរដ្ឋបាលអាចតាមដានស្ថានភាពបំពេញពិន្ទុតាមកម្រិតថ្នាក់។
          </p>
        </div>
      ) : viewMode === 'grade' ? (
        /* Grade-Level Report: Classes as Rows, Unentered/Incomplete Subjects as Columns */
        <div className="space-y-5">
          {gradeReports.map((block) => {
            const copyGradeKey = `grade_rpt__${block.grade}`;
            const pendingTotal = block.partialCount + block.emptyCount;
            const teacherSummaryExpanded = Boolean(expandedTeacherSummaryGrades[block.grade]);

            return (
              <section
                key={block.grade}
                className="surface-card rounded-2xl overflow-hidden"
              >
                <div className="px-5 py-4 border-b border-slate-200/80 bg-slate-50/75 flex flex-wrap items-center justify-between gap-3">
                  <div className="space-y-1.5">
                    <div className="flex flex-wrap items-center gap-2.5">
                      <h3 className="font-khmer-heading text-base font-bold text-[#102454]">
                        កម្រិតថ្នាក់ទី {block.grade}
                      </h3>
                      <span className="text-xs font-numeric text-slate-600">
                        ({block.classes.length} ថ្នាក់ · {block.totalStudents} សិស្ស)
                      </span>
                      <span className="text-xs font-numeric font-semibold text-[#142B63]">
                        មុខវិជ្ជាដំណើរការ {block.activeSubjectCount}/{SUBJECTS.length}
                      </span>
                    </div>

                    <div className="flex flex-wrap items-center gap-x-3 gap-y-1.5 text-xs">
                      <span className="inline-flex items-center gap-2 font-numeric font-semibold text-emerald-700">
                        <span>
                          បានបំពេញ {block.completedCount}/{block.totalActiveCells} ({block.completionRate}%)
                        </span>
                        <span
                          className="w-20 h-1.5 bg-slate-200 rounded-full overflow-hidden"
                          aria-hidden="true"
                        >
                          <span
                            className={`block h-full rounded-full transition-all duration-300 ${
                              block.completionRate === 100 ? 'bg-emerald-600' : 'bg-[#142B63]'
                            }`}
                            style={{ width: `${block.completionRate}%` }}
                          />
                        </span>
                      </span>
                      <span aria-hidden="true" className="text-slate-300">
                        ·
                      </span>
                      <span className="font-numeric font-medium text-rose-700">
                        នៅសល់មិនទាន់គ្រប់ {pendingTotal} មុខវិជ្ជា-ថ្នាក់ ({block.pendingSubjects.length} មុខវិជ្ជា)
                      </span>
                      {block.disabledSubjectIds.length > 0 && (
                        <>
                          <span aria-hidden="true" className="text-slate-300">
                            ·
                          </span>
                          <span className="text-amber-800">
                            មិនដំណើរការ {block.disabledSubjectIds.length} មុខវិជ្ជា (
                            {block.disabledSubjectIds
                              .map((id) => SUBJECT_MAP[id]?.shortName)
                              .join(', ')}
                            )
                          </span>
                        </>
                      )}
                    </div>
                  </div>

                  <div className="flex flex-wrap items-center gap-2">
                    {block.groups.length > 0 && (
                      <button
                        type="button"
                        onClick={() =>
                          setExpandedTeacherSummaryGrades((prev) => ({
                            ...prev,
                            [block.grade]: !prev[block.grade],
                          }))
                        }
                        className="inline-flex items-center gap-1 h-9 px-3 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 transition-colors cursor-pointer whitespace-nowrap"
                      >
                        {teacherSummaryExpanded ? (
                          <>
                            <ChevronUp className="w-3.5 h-3.5" />
                            លាក់សង្ខេបតាមគ្រូ
                          </>
                        ) : (
                          <>
                            <ChevronDown className="w-3.5 h-3.5" />
                            សង្ខេបតាមគ្រូ ({block.groups.length})
                          </>
                        )}
                      </button>
                    )}

                    <button
                      type="button"
                      onClick={() => void handleCopyText(buildGradeReportText([block]), copyGradeKey)}
                      className="inline-flex items-center gap-1.5 h-9 px-3 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-xl hover:bg-slate-50 transition-colors cursor-pointer whitespace-nowrap"
                    >
                      {copiedKey === copyGradeKey ? (
                        <>
                          <Check className="w-3.5 h-3.5 text-emerald-600" />
                          បានចម្លងរបាយការណ៍
                        </>
                      ) : (
                        <>
                          <Copy className="w-3.5 h-3.5" />
                          ចម្លងរបាយការណ៍ថ្នាក់នេះ
                        </>
                      )}
                    </button>
                  </div>
                </div>

                {block.pendingSubjects.length === 0 ? (
                  <div className="px-5 py-6 flex items-center gap-2.5 text-sm text-emerald-800 bg-emerald-50/40">
                    <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
                    <span>
                      {statusFilter === 'completed'
                        ? 'មិនទាន់មានមុខវិជ្ជាបញ្ចូលពិន្ទុគ្រប់ ១០០% ក្នុងកម្រិតថ្នាក់នេះទេ។'
                        : statusFilter === 'partial'
                        ? 'មិនមានមុខវិជ្ជាកំពុងបំពេញមិនទាន់គ្រប់ក្នុងកម្រិតថ្នាក់នេះទេ។'
                        : statusFilter === 'empty'
                        ? 'មិនមានមុខវិជ្ជាទទេក្នុងកម្រិតថ្នាក់នេះទេ។'
                        : 'គ្រប់ថ្នាក់ និងគ្រប់មុខវិជ្ជាដំណើរការក្នុងកម្រិតថ្នាក់នេះ បានបញ្ចូលពិន្ទុគ្រប់ ១០០% ហើយ។'}
                    </span>
                  </div>
                ) : (
                  <>
                    {/* Classes as Rows, Unentered/Filtered Subjects as Columns */}
                    <div className="overflow-x-auto">
                      <table className="w-full text-left border-collapse text-xs">
                        <thead>
                          <tr className="bg-slate-50 border-b border-slate-200 text-[#102454]">
                            <th className="sticky left-0 z-10 bg-slate-50 sticky-col-shadow py-3 pl-5 pr-4 font-bold border-r border-slate-200 min-w-[140px] whitespace-nowrap">
                              ថ្នាក់រៀន (ជួរដេក)
                            </th>
                            {block.pendingSubjects.map((subj) => {
                              const matchCount = block.incompleteCountBySubject.get(subj.id) ?? 0;
                              return (
                                <th
                                  key={subj.id}
                                  className="py-2.5 px-3 text-center font-semibold min-w-[165px] border-r border-slate-100 last:border-r-0"
                                >
                                  <div className="text-slate-900 whitespace-nowrap">{subj.name}</div>
                                  <div className="text-[11px] font-normal font-numeric text-slate-500 mt-0.5">
                                    {statusFilter === 'completed'
                                      ? `គ្រប់ ${matchCount}/${block.classes.length} ថ្នាក់`
                                      : `នៅសល់ ${matchCount}/${block.classes.length} ថ្នាក់`}
                                  </div>
                                </th>
                              );
                            })}
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {block.classes.map((cls) => {
                            let rowMissingCount = 0;
                            for (const subj of block.pendingSubjects) {
                              const c = cellMap.get(`${cls.key}__${subj.id}`);
                              if (c && c.state !== 'completed') {
                                rowMissingCount += 1;
                              }
                            }

                            return (
                              <tr key={cls.key} className="hover:bg-slate-50/70">
                                <td className="sticky left-0 z-10 bg-white sticky-col-shadow py-3 pl-5 pr-4 border-r border-slate-200 whitespace-nowrap align-middle">
                                  <div className="font-bold font-numeric text-[#102454] text-sm">
                                    ថ្នាក់ {cls.label}
                                  </div>
                                  <div className="text-[11px] font-numeric text-slate-500 mt-0.5">
                                    {cls.students.length} សិស្ស
                                    {rowMissingCount > 0 ? (
                                      <span className="text-rose-700 font-medium">
                                        {' '}
                                        · ខ្វះ {rowMissingCount} មុខវិជ្ជា
                                      </span>
                                    ) : (
                                      <span className="text-emerald-700 font-medium">
                                        {' '}
                                        · គ្រប់ហើយ
                                      </span>
                                    )}
                                  </div>
                                </td>

                                {block.pendingSubjects.map((subj) => {
                                  const cell = cellMap.get(`${cls.key}__${subj.id}`);
                                  if (!cell) {
                                    return <td key={subj.id} className="p-2" />;
                                  }

                                  const teacherName =
                                    teacherAssignmentsByDocId
                                      .get(buildAssignmentDocId(cls.grade, cls.section, subj.id))
                                      ?.teacherName?.trim() || '';

                                  const isSelected =
                                    activeCell?.classKey === cell.classKey &&
                                    activeCell?.subjectId === cell.subjectId;

                                  const cellMatchesFilter =
                                    statusFilter === 'completed'
                                      ? cell.state === 'completed'
                                      : statusFilter === 'partial'
                                      ? cell.state === 'partial'
                                      : statusFilter === 'empty'
                                      ? cell.state === 'empty'
                                      : cell.state !== 'completed';

                                  const cellStatusLabel =
                                    cell.state === 'completed'
                                      ? 'បានបញ្ចូល'
                                      : cell.state === 'partial'
                                      ? 'មិនទាន់គ្រប់'
                                      : 'មិនទាន់បញ្ចូល';

                                  return (
                                    <td
                                      key={subj.id}
                                      className="p-1.5 text-center align-middle border-r border-slate-100 last:border-r-0"
                                    >
                                      <button
                                        type="button"
                                        onClick={() => setActiveCell(cell)}
                                        className={`w-full py-2 px-2.5 rounded-lg transition-all cursor-pointer text-center space-y-0.5 ${
                                          !cellMatchesFilter ? 'opacity-45' : 'opacity-100'
                                        } ${
                                          isSelected ? 'ring-2 ring-[#1E3A8A] ring-offset-1' : ''
                                        } ${
                                          cell.state === 'completed'
                                            ? 'bg-emerald-50 text-emerald-800 hover:bg-emerald-100'
                                            : cell.state === 'partial'
                                            ? 'bg-amber-50 text-amber-900 hover:bg-amber-100 border border-amber-200/80'
                                            : 'bg-rose-50/80 text-rose-800 hover:bg-rose-100 border border-rose-200/70'
                                        }`}
                                      >
                                        <div className="inline-flex items-center justify-center gap-1 whitespace-nowrap">
                                          {cell.state === 'completed' && (
                                            <Check className="w-3 h-3 shrink-0" />
                                          )}
                                          {cell.state === 'partial' && (
                                            <Clock className="w-3 h-3 shrink-0" />
                                          )}
                                          {cell.state === 'empty' && (
                                            <Minus className="w-3 h-3 shrink-0" />
                                          )}
                                          <span className="font-numeric font-semibold">
                                            {cell.scoredCount}/{cell.totalStudents}
                                          </span>
                                          <span className="text-[11px] font-medium">
                                            ({cellStatusLabel})
                                          </span>
                                        </div>
                                        <div
                                          className={`text-[11px] truncate max-w-[160px] mx-auto ${
                                            teacherName
                                              ? 'font-medium text-slate-700'
                                              : 'text-slate-400'
                                          }`}
                                          title={teacherName || 'មិនទាន់កំណត់ឈ្មោះគ្រូ'}
                                        >
                                          {teacherName || 'គ្មានឈ្មោះគ្រូ'}
                                        </div>
                                      </button>
                                    </td>
                                  );
                                })}
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>

                    {/* Optional Expandable Teacher Summary List */}
                    {teacherSummaryExpanded && block.groups.length > 0 && (
                      <div className="border-t border-slate-200 bg-slate-50/50 divide-y divide-slate-100">
                        <div className="px-5 py-2.5 text-xs font-semibold text-slate-600">
                          សង្ខេបតាមឈ្មោះគ្រូបង្រៀន (កម្រិតថ្នាក់ទី {block.grade})
                        </div>
                        {block.groups.map((group) => {
                          const classLabel = formatGradeAndSections(block.grade, group.sections);
                          const statusLabel = getGroupStatusLabel(group);
                          const firstCell = group.cells[0];
                          const groupCopyKey = `grp_link__${block.grade}__${group.key}`;

                          return (
                            <div
                              key={group.key}
                              className="px-5 py-3 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-2.5"
                            >
                              <div className="flex flex-wrap items-center gap-x-2.5 gap-y-1 text-xs sm:text-sm min-w-0">
                                <span className="font-khmer-heading font-bold text-[#1E3A8A]">
                                  {classLabel}
                                </span>
                                <span aria-hidden="true" className="text-slate-300">
                                  ·
                                </span>
                                <span className="font-medium text-slate-900">
                                  មុខវិជ្ជា៖ {group.subjectNames.join(', ')}
                                </span>
                                <span aria-hidden="true" className="text-slate-300">
                                  ·
                                </span>
                                <span
                                  className={
                                    group.teacherName
                                      ? 'font-semibold text-slate-800'
                                      : 'text-slate-400 italic'
                                  }
                                >
                                  {group.teacherName
                                    ? `គ្រូបង្រៀនឈ្មោះ៖ ${group.teacherName}`
                                    : 'មិនទាន់កំណត់ឈ្មោះគ្រូ'}
                                </span>
                                <span aria-hidden="true" className="text-slate-300">
                                  ·
                                </span>
                                <span
                                  className={`text-xs font-semibold ${
                                    group.completedCount === group.cells.length
                                      ? 'text-emerald-700'
                                      : group.partialCount > 0 && group.emptyCount === 0
                                      ? 'text-amber-700'
                                      : 'text-rose-700'
                                  }`}
                                >
                                  {statusLabel}
                                </span>
                              </div>

                              {firstCell && (
                                <div className="flex items-center gap-2 shrink-0">
                                  <button
                                    type="button"
                                    onClick={() =>
                                      void handleCopyCellLink(
                                        firstCell.grade,
                                        firstCell.section,
                                        firstCell.subjectId,
                                        groupCopyKey
                                      )
                                    }
                                    className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-md hover:bg-slate-100 cursor-pointer whitespace-nowrap"
                                  >
                                    {copiedKey === groupCopyKey ? (
                                      <>
                                        <Check className="w-3 h-3 text-emerald-600" />
                                        បានចម្លងលីង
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
                                      onJumpToScoreSheet({
                                        subject: firstCell.subjectId,
                                        grade: firstCell.grade,
                                        section: firstCell.section,
                                        term: selectedTerm,
                                      })
                                    }
                                    className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-semibold text-[#1E3A8A] bg-white border border-blue-200 rounded-md hover:bg-blue-50 cursor-pointer whitespace-nowrap"
                                  >
                                    បើកតារាង
                                    <ArrowUpRight className="w-3 h-3" />
                                  </button>
                                </div>
                              )}
                            </div>
                          );
                        })}
                      </div>
                    )}
                  </>
                )}
              </section>
            );
          })}
        </div>
      ) : viewMode === 'matrix' ? (
        <div className="surface-card rounded-2xl overflow-hidden">
          <div className="px-5 py-3.5 border-b border-slate-200/80 bg-slate-50/60 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
            <span>ចុចលើប្រអប់ថ្នាក់ និងមុខវិជ្ជាណាមួយ ដើម្បីចម្លងលីងផ្ញើគ្រូ ឬចូលពិនិត្យពិន្ទុ</span>
            <div className="flex flex-wrap items-center gap-4">
              <span className="inline-flex items-center gap-1 text-emerald-700 font-medium">
                <Check className="w-3.5 h-3.5" /> បានបំពេញគ្រប់
              </span>
              <span className="inline-flex items-center gap-1 text-amber-700 font-medium">
                <Clock className="w-3.5 h-3.5" /> មិនទាន់គ្រប់
              </span>
              <span className="inline-flex items-center gap-1 text-rose-700 font-medium">
                <Minus className="w-3.5 h-3.5" /> មិនទាន់បំពេញ
              </span>
              <span className="inline-flex items-center gap-1 text-slate-500 font-medium">
                <Ban className="w-3.5 h-3.5" /> មិនដំណើរការ
              </span>
            </div>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="bg-slate-50 border-b border-slate-200 text-[#102454]">
                  <th className="sticky left-0 z-10 bg-slate-50 sticky-col-shadow py-3 pl-5 pr-4 font-bold border-r border-slate-200 min-w-[115px]">
                    ថ្នាក់ (សិស្ស)
                  </th>
                  {SUBJECTS.map((subj) => (
                    <th
                      key={subj.id}
                      className="py-3 px-2.5 text-center font-semibold min-w-[100px] whitespace-nowrap"
                    >
                      {subj.shortName}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {filteredClasses.map((cls) => {
                  const disabledSet = getDisabledSubjectsForGrade(
                    cls.grade,
                    disabledSubjectsByGrade
                  );
                  return (
                    <tr key={cls.key} className="hover:bg-slate-50/50">
                      <td className="sticky left-0 z-10 bg-white sticky-col-shadow py-2.5 pl-5 pr-4 border-r border-slate-200 whitespace-nowrap">
                        <span className="font-bold font-numeric text-[#102454] text-sm">
                          {cls.label}
                        </span>
                        <span className="text-slate-400 font-numeric ml-1.5">
                          ({cls.students.length})
                        </span>
                      </td>

                      {SUBJECTS.map((subj) => {
                        if (disabledSet.has(subj.id)) {
                          return (
                            <td key={subj.id} className="p-1.5 text-center">
                              <div className="w-full py-1.5 px-2 rounded-lg bg-slate-100 text-slate-400 text-[11px] font-medium whitespace-nowrap">
                                គ្មានម៉ោង
                              </div>
                            </td>
                          );
                        }

                        const cell = cellMap.get(`${cls.key}__${subj.id}`);
                        if (!cell) return <td key={subj.id} />;

                        const dimmed = statusFilter !== 'all' && cell.state !== statusFilter;
                        const isSelected =
                          activeCell?.classKey === cell.classKey &&
                          activeCell?.subjectId === cell.subjectId;

                        return (
                          <td key={subj.id} className="p-1.5 text-center">
                            <button
                              type="button"
                              onClick={() => setActiveCell(cell)}
                              className={`w-full py-1.5 px-2 rounded-lg font-numeric transition-all cursor-pointer flex items-center justify-center gap-1 ${
                                dimmed ? 'opacity-20' : 'opacity-100'
                              } ${
                                isSelected ? 'ring-2 ring-[#1E3A8A] ring-offset-1' : ''
                              } ${
                                cell.state === 'completed'
                                  ? 'bg-emerald-50 text-emerald-800 hover:bg-emerald-100 font-semibold'
                                  : cell.state === 'partial'
                                  ? 'bg-amber-50 text-amber-800 hover:bg-amber-100 font-medium'
                                  : 'bg-rose-50/70 text-rose-700 hover:bg-rose-100/80'
                              }`}
                            >
                              {cell.state === 'completed' && <Check className="w-3 h-3 shrink-0" />}
                              {cell.state === 'partial' && <Clock className="w-3 h-3 shrink-0" />}
                              {cell.state === 'empty' && <Minus className="w-3 h-3 shrink-0" />}
                              <span>
                                {cell.scoredCount}/{cell.totalStudents}
                              </span>
                            </button>
                          </td>
                        );
                      })}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      ) : (
        /* Checklist View Grouped by Class */
        <div className="space-y-4">
          {filteredClasses.map((cls) => {
            const activeSubjects = getActiveSubjectsForGrade(cls.grade, disabledSubjectsByGrade);
            const disabledCount = SUBJECTS.length - activeSubjects.length;
            const cells = activeSubjects
              .map((s) => cellMap.get(`${cls.key}__${s.id}`)!)
              .filter(Boolean);
            const completedList = cells.filter((c) => c.state === 'completed');
            const pendingList = cells.filter((c) => c.state !== 'completed');
            const visibleCells =
              statusFilter === 'all'
                ? cells
                : cells.filter((c) => c.state === statusFilter);

            if (visibleCells.length === 0) return null;

            return (
              <div
                key={cls.key}
                className="surface-card rounded-2xl overflow-hidden"
              >
                <div className="px-5 py-3.5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/60">
                  <div className="flex items-center gap-3">
                    <span className="text-base font-bold font-numeric text-slate-900">
                      ថ្នាក់ទី {cls.label}
                    </span>
                    <span className="text-xs text-slate-500 font-numeric">
                      {cls.students.length} សិស្ស
                    </span>
                  </div>
                  <div className="flex flex-wrap items-center gap-3 text-xs">
                    <span className="text-emerald-700 font-medium font-numeric">
                      បានបំពេញ {completedList.length}/{activeSubjects.length}
                    </span>
                    <span aria-hidden="true" className="text-slate-300">
                      ·
                    </span>
                    <span className="text-rose-700 font-medium font-numeric">
                      នៅសល់ {pendingList.length} មុខវិជ្ជា
                    </span>
                    {disabledCount > 0 && (
                      <>
                        <span aria-hidden="true" className="text-slate-300">
                          ·
                        </span>
                        <span className="text-slate-500 font-numeric">
                          មិនដំណើរការ {disabledCount}
                        </span>
                      </>
                    )}
                  </div>
                </div>

                <div className="divide-y divide-slate-100">
                  {visibleCells.map((cell) => {
                    const copyId = `chk__${cell.classKey}__${cell.subjectId}`;
                    const assignedTeacher = teacherAssignmentsByDocId.get(
                      buildAssignmentDocId(cls.grade, cls.section, cell.subjectId)
                    )?.teacherName;
                    return (
                      <div
                        key={cell.subjectId}
                        className="px-5 py-2.5 flex flex-wrap items-center justify-between gap-3 hover:bg-slate-50/70"
                      >
                        <div className="flex flex-wrap items-center gap-x-3 gap-y-1 min-w-[220px]">
                          <span className="text-sm font-medium text-slate-900">
                            {SUBJECT_MAP[cell.subjectId].name}
                          </span>
                          <span className="text-xs font-numeric text-slate-500">
                            {cell.scoredCount}/{cell.totalStudents} ({cell.percent}%)
                          </span>
                          <span aria-hidden="true" className="text-slate-300">
                            ·
                          </span>
                          <span
                            className={`text-xs ${
                              assignedTeacher ? 'text-slate-700 font-medium' : 'text-slate-400'
                            }`}
                          >
                            {assignedTeacher ? `គ្រូ៖ ${assignedTeacher}` : 'មិនទាន់កំណត់គ្រូ'}
                          </span>
                        </div>

                        <div className="flex items-center gap-3">
                          {cell.state === 'completed' ? (
                            <span className="inline-flex items-center gap-1 text-xs font-medium text-emerald-700">
                              <Check className="w-3.5 h-3.5" />
                              បានបំពេញគ្រប់
                            </span>
                          ) : cell.state === 'partial' ? (
                            <span className="inline-flex items-center gap-1 text-xs font-medium text-amber-700">
                              <Clock className="w-3.5 h-3.5" />
                              កំពុងបំពេញ
                            </span>
                          ) : (
                            <span className="inline-flex items-center gap-1 text-xs font-medium text-rose-700">
                              <Minus className="w-3.5 h-3.5" />
                              មិនទាន់បំពេញ
                            </span>
                          )}

                          <button
                            type="button"
                            onClick={() =>
                              handleCopyCellLink(cls.grade, cls.section, cell.subjectId, copyId)
                            }
                            className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-slate-700 border border-slate-200 rounded-md hover:bg-slate-100 cursor-pointer whitespace-nowrap"
                          >
                            {copiedKey === copyId ? (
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
                              onJumpToScoreSheet({
                                subject: cell.subjectId,
                                grade: cls.grade,
                                section: cls.section,
                                term: selectedTerm,
                              })
                            }
                            className="text-xs font-medium text-[#1E3A8A] hover:underline cursor-pointer whitespace-nowrap"
                          >
                            ពិនិត្យ
                          </button>
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            );
          })}
        </div>
      )}

      {/* Disabled / Inactive Subjects Settings Modal (Multi-Select Grades + Multi-Select Subjects) */}
      {subjectSettingsOpen && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-[2px] p-4"
          role="dialog"
          aria-modal="true"
          aria-labelledby="disabled-subjects-modal-title"
        >
          <div className="bg-white border border-slate-200 rounded-2xl max-w-3xl w-full max-h-[90vh] flex flex-col shadow-2xl overflow-hidden">
            <div className="px-5 py-4 bg-[#102454] border-b-2 border-[#C89B2B]/65 text-white flex items-start justify-between gap-3 shrink-0">
              <div className="space-y-1">
                <h3
                  id="disabled-subjects-modal-title"
                  className="font-khmer-heading text-base sm:text-lg font-bold text-white"
                >
                  កំណត់មុខវិជ្ជាមិនដំណើរការ (គ្មានម៉ោងបង្រៀន)
                </h3>
                <p className="text-xs text-slate-300 leading-relaxed">
                  អាចជ្រើសរើសកម្រិតថ្នាក់បានច្រើនជាងមួយក្នុងពេលតែមួយ រួចចុចជ្រើសរើសមុខវិជ្ជាដែលមិនមានម៉ោងបង្រៀនដើម្បីដកចេញពីរបាយការណ៍។
                </p>
              </div>
              <button
                type="button"
                disabled={savingSettings}
                onClick={() => setSubjectSettingsOpen(false)}
                className="p-1.5 text-slate-300 hover:text-white rounded-lg hover:bg-white/10 cursor-pointer"
                aria-label="បិទ"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="p-5 overflow-y-auto space-y-5 flex-1">
              {settingsError && (
                <div className="p-3 rounded-lg bg-rose-50 border border-rose-200 text-xs text-rose-800">
                  {settingsError}
                </div>
              )}

              {!isAdmin && (
                <div className="p-3 rounded-lg bg-amber-50 border border-amber-200 text-xs text-amber-900">
                  មានតែរដ្ឋបាលសាលារៀនប៉ុណ្ណោះដែលអាចកែប្រែ និងរក្សាទុកការកំណត់មុខវិជ្ជាមិនដំណើរការបាន។
                </div>
              )}

              {/* Multi-Select Grade Level Selector */}
              <div className="space-y-2.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="text-xs font-semibold text-slate-800">
                    ១. ជ្រើសរើសកម្រិតថ្នាក់ (អាចគូសធីកជ្រើសបានច្រើនថ្នាក់) · កំពុងជ្រើស{' '}
                    <span className="font-numeric text-[#1E3A8A]">{selectedGradeCount}</span> ថ្នាក់៖
                  </div>

                  <div className="flex flex-wrap items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => setSelectedSettingsGrades([...GRADES])}
                      className="h-7 px-2 text-[11px] font-medium text-[#1E3A8A] bg-blue-50 border border-blue-200 rounded-md hover:bg-blue-100 cursor-pointer"
                    >
                      ជ្រើសទាំងអស់
                    </button>
                    <button
                      type="button"
                      onClick={() => setSelectedSettingsGrades(['7', '8', '9'])}
                      className="h-7 px-2 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 rounded-md hover:bg-slate-50 cursor-pointer"
                    >
                      ថ្នាក់ទី 7–9
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        setSelectedSettingsGrades([
                          '10',
                          '11 វិទ្យាសាស្ត្រសង្គម',
                          '11 វិទ្យាសាស្ត្រ',
                          '12 វិទ្យាសាស្ត្រសង្គម',
                          '12 វិទ្យាសាស្ត្រ',
                        ])
                      }
                      className="h-7 px-2 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 rounded-md hover:bg-slate-50 cursor-pointer"
                    >
                      ថ្នាក់ទី 10–12
                    </button>
                    <button
                      type="button"
                      disabled={selectedGradeCount === 0}
                      onClick={() => setSelectedSettingsGrades([])}
                      className="h-7 px-2 text-[11px] font-medium text-slate-500 bg-white border border-slate-200 rounded-md hover:bg-slate-50 disabled:opacity-40 cursor-pointer"
                    >
                      ដកចេញទាំងអស់
                    </button>
                  </div>
                </div>

                <div className="grid grid-cols-2 sm:grid-cols-4 gap-2">
                  {GRADES.map((g) => {
                    const disabledCountForGrade = (draftDisabledMap[g] ?? []).length;
                    const isChecked = selectedSettingsGrades.includes(g);
                    return (
                      <button
                        key={g}
                        type="button"
                        onClick={() => toggleSettingsGradeSelection(g)}
                        className={`px-3 py-2 text-left text-xs rounded-lg border transition-colors cursor-pointer flex items-start gap-2 ${
                          isChecked
                            ? 'bg-[#1E3A8A] text-white border-[#1E3A8A] font-semibold'
                            : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50 font-medium'
                        }`}
                      >
                        <span
                          className={`mt-0.5 w-4 h-4 rounded-sm border flex items-center justify-center shrink-0 ${
                            isChecked
                              ? 'bg-white text-[#1E3A8A] border-white'
                              : 'bg-white border-slate-300'
                          }`}
                        >
                          {isChecked && <Check className="w-3 h-3 stroke-[3]" />}
                        </span>
                        <span className="min-w-0">
                          <span className="block truncate">ថ្នាក់ទី {g}</span>
                          <span
                            className={`block text-[11px] font-numeric mt-0.5 ${
                              isChecked
                                ? 'text-blue-100'
                                : disabledCountForGrade > 0
                                ? 'text-amber-700'
                                : 'text-slate-400'
                            }`}
                          >
                            {disabledCountForGrade > 0
                              ? `មិនដំណើរការ ${disabledCountForGrade}`
                              : 'ដំណើរការទាំង ២០'}
                          </span>
                        </span>
                      </button>
                    );
                  })}
                </div>
              </div>

              {/* Bulk Actions for Selected Grades */}
              <div className="flex flex-wrap items-center justify-between gap-2 pt-3 border-t border-slate-100">
                <div className="text-xs text-slate-700">
                  {selectedGradeCount === 0 ? (
                    <span className="text-rose-700 font-medium">
                      សូមជ្រើសរើសកម្រិតថ្នាក់យ៉ាងតិច ១ ខាងលើ ដើម្បីកំណត់មុខវិជ្ជាមិនដំណើរការ។
                    </span>
                  ) : (
                    <span>
                      ២. ជ្រើសរើសមុខវិជ្ជាមិនដំណើរការ (អនុវត្តចំពោះ៖{' '}
                      <strong className="text-[#1E3A8A]">
                        ថ្នាក់ទី {selectedSettingsGrades.join(', ')}
                      </strong>
                      )
                    </span>
                  )}
                </div>

                {isAdmin && selectedGradeCount > 0 && (
                  <button
                    type="button"
                    onClick={enableAllDraftForSelectedGrades}
                    className="h-8 px-2.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-md hover:bg-slate-50 cursor-pointer whitespace-nowrap"
                  >
                    បើកដំណើរការទាំង ២០ មុខវិជ្ជា
                  </button>
                )}
              </div>

              {/* Multi-Select 20 Subjects Grid */}
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                {SUBJECTS.map((subj, idx) => {
                  const disabledInCount = selectedSettingsGrades.filter((g) =>
                    (draftDisabledMap[g] ?? []).includes(subj.id)
                  ).length;
                  const isDisabledAll =
                    selectedGradeCount > 0 && disabledInCount === selectedGradeCount;
                  const isDisabledPartial =
                    selectedGradeCount > 1 &&
                    disabledInCount > 0 &&
                    disabledInCount < selectedGradeCount;

                  const maxScores = Array.from(
                    new Set(
                      (selectedGradeCount > 0 ? selectedSettingsGrades : [GRADES[0]]).map((g) =>
                        getSubjectMaxScore(g, subj.id)
                      )
                    )
                  ).sort((a, b) => a - b);
                  const maxLabel =
                    maxScores.length === 1
                      ? `${maxScores[0]}`
                      : `${maxScores[0]}–${maxScores[maxScores.length - 1]}`;

                  const canToggle = isAdmin && selectedGradeCount > 0;

                  return (
                    <button
                      key={subj.id}
                      type="button"
                      disabled={!canToggle}
                      onClick={() => toggleDraftSubjectForSelectedGrades(subj.id)}
                      className={`p-3 rounded-lg border text-left flex items-center justify-between gap-3 transition-colors ${
                        canToggle ? 'cursor-pointer' : 'cursor-not-allowed opacity-60'
                      } ${
                        isDisabledAll
                          ? 'bg-rose-50/70 border-rose-200 hover:bg-rose-100/70'
                          : isDisabledPartial
                          ? 'bg-amber-50/70 border-amber-200 hover:bg-amber-100/70'
                          : 'bg-white border-slate-200 hover:bg-slate-50'
                      }`}
                    >
                      <div className="flex items-center gap-2.5 min-w-0">
                        <span
                          className={`w-4 h-4 rounded-sm border flex items-center justify-center shrink-0 ${
                            isDisabledAll
                              ? 'bg-rose-600 text-white border-rose-600'
                              : isDisabledPartial
                              ? 'bg-amber-500 text-white border-amber-500'
                              : 'bg-white border-slate-300'
                          }`}
                        >
                          {isDisabledAll && <Check className="w-3 h-3 stroke-[3]" />}
                          {isDisabledPartial && <Minus className="w-3 h-3 stroke-[3]" />}
                        </span>
                        <div className="min-w-0">
                          <div
                            className={`text-sm font-medium truncate ${
                              isDisabledAll ? 'text-rose-900 line-through' : 'text-slate-900'
                            }`}
                          >
                            {idx + 1}. {subj.name}
                          </div>
                          <div className="text-[11px] font-numeric text-slate-500">
                            ពិន្ទុអតិបរមា {maxLabel}
                          </div>
                        </div>
                      </div>

                      <span
                        className={`inline-flex items-center gap-1 px-2 py-1 rounded-md text-[11px] font-semibold shrink-0 whitespace-nowrap ${
                          isDisabledAll
                            ? 'bg-rose-100 text-rose-800 border border-rose-200'
                            : isDisabledPartial
                            ? 'bg-amber-100 text-amber-800 border border-amber-200'
                            : 'bg-emerald-50 text-emerald-700 border border-emerald-200'
                        }`}
                      >
                        {isDisabledAll ? (
                          <>
                            <Ban className="w-3 h-3" />
                            មិនដំណើរការ
                          </>
                        ) : isDisabledPartial ? (
                          <>
                            <Clock className="w-3 h-3" />
                            មិនដំណើរការ {disabledInCount}/{selectedGradeCount}
                          </>
                        ) : (
                          <>
                            <Check className="w-3 h-3" />
                            ដំណើរការ
                          </>
                        )}
                      </span>
                    </button>
                  );
                })}
              </div>
            </div>

            <div className="px-5 py-3.5 border-t border-slate-200 bg-slate-50 flex items-center justify-end gap-2.5 shrink-0">
              <button
                type="button"
                disabled={savingSettings}
                onClick={() => setSubjectSettingsOpen(false)}
                className="h-9 px-4 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 cursor-pointer"
              >
                {isAdmin ? 'បោះបង់' : 'បិទ'}
              </button>
              {isAdmin && (
                <button
                  type="button"
                  disabled={savingSettings}
                  onClick={() => void handleSaveSubjectSettings()}
                  className="inline-flex items-center gap-2 h-9 px-4 text-xs font-semibold text-white bg-[#142B63] rounded-xl hover:bg-[#0E204D] disabled:opacity-60 cursor-pointer"
                >
                  {savingSettings && <Loader2 className="w-3.5 h-3.5 animate-spin" />}
                  រក្សាទុកការកំណត់
                </button>
              )}
            </div>
          </div>
        </div>
      )}

      <MaxScoreTableModal
        open={maxScoreTableOpen}
        highlightGrade={activeCell?.grade}
        highlightSubject={activeCell?.subjectId}
        onClose={() => setMaxScoreTableOpen(false)}
      />
    </div>
  );
}
