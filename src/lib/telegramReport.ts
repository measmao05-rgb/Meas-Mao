import {
  buildAssignmentDocId,
  buildScoreDocId,
  compareGrades,
  DEFAULT_SCHOOL_NAME,
  getActiveSubjectsForGrade,
  TERMS,
} from '../constants/school';
import { buildTeacherShareUrl } from './links';
import type {
  ClassGroup,
  ScoreRecord,
  SubjectId,
  TeacherAssignment,
} from '../types/school';

export interface TelegramIncompleteReportSummary {
  reportText: string;
  incompleteClassCount: number;
  incompleteSubjectCellCount: number;
  totalClassCount: number;
}

export interface TelegramServerStatus {
  configured: boolean;
  hasToken: boolean;
  hasChatId: boolean;
  scheduledSyncActive: boolean;
  scheduleTime: string | null;
  serverLastSentDate: string | null;
  serverLastSentAt: string | null;
  serverLastStatus: string | null;
  currentPhnomPenhDate: string;
  currentPhnomPenhTime: string;
}

export function getPhnomPenhClock(now = new Date()): { dateStr: string; timeStr: string } {
  const dateFmt = new Intl.DateTimeFormat('en-CA', {
    timeZone: 'Asia/Phnom_Penh',
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
  });
  const timeFmt = new Intl.DateTimeFormat('en-GB', {
    timeZone: 'Asia/Phnom_Penh',
    hour: '2-digit',
    minute: '2-digit',
    hour12: false,
  });
  return {
    dateStr: dateFmt.format(now),
    timeStr: timeFmt.format(now),
  };
}

export function toPhnomPenhDatetimeLocalValue(isoStr?: string | null): string {
  if (!isoStr) return '';
  const date = new Date(isoStr);
  if (Number.isNaN(date.getTime())) return '';
  const parts = new Intl.DateTimeFormat('en-CA', {
    timeZone: 'Asia/Phnom_Penh',
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
    hour12: false,
  }).formatToParts(date);

  const map: Record<string, string> = {};
  for (const p of parts) {
    if (p.type !== 'literal') map[p.type] = p.value;
  }
  const hour = map.hour === '24' ? '00' : map.hour;
  return `${map.year}-${map.month}-${map.day}T${hour}:${map.minute}`;
}

export function fromPhnomPenhDatetimeLocalValue(localValue: string): Date | null {
  const clean = localValue.trim();
  if (!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(clean)) return null;
  const parsed = new Date(`${clean}:00+07:00`);
  return Number.isNaN(parsed.getTime()) ? null : parsed;
}

export function formatPhnomPenhDateTime(isoStr?: string | null): string {
  if (!isoStr) return '';
  const date = new Date(isoStr);
  if (Number.isNaN(date.getTime())) return '';
  return new Intl.DateTimeFormat('km-KH', {
    timeZone: 'Asia/Phnom_Penh',
    year: 'numeric',
    month: 'short',
    day: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
    hour12: false,
  }).format(date);
}

export function buildIncompleteTelegramReport(params: {
  classGroups: ClassGroup[];
  scoresByDocId: Map<string, ScoreRecord>;
  teacherAssignmentsByDocId: Map<string, TeacherAssignment>;
  termId: string;
  disabledSubjectsByGrade?: Partial<Record<string, SubjectId[]>> | null;
  schoolName?: string;
}): TelegramIncompleteReportSummary {
  const termLabel = TERMS.find((t) => t.id === params.termId)?.label ?? params.termId;
  const clock = getPhnomPenhClock();
  const activeSchoolName = params.schoolName?.trim() || DEFAULT_SCHOOL_NAME;

  interface IncompleteClassEntry {
    cls: ClassGroup;
    missingItems: {
      subjectName: string;
      scored: number;
      total: number;
      teacherName: string;
    }[];
  }

  const byGrade = new Map<string, IncompleteClassEntry[]>();
  let incompleteClassCount = 0;
  let incompleteSubjectCellCount = 0;

  for (const cls of params.classGroups) {
    const total = cls.students.length;
    if (total === 0) continue;

    const activeSubjects = getActiveSubjectsForGrade(
      cls.grade,
      params.disabledSubjectsByGrade
    );
    const missingItems: IncompleteClassEntry['missingItems'] = [];

    for (const subj of activeSubjects) {
      let scored = 0;
      for (const st of cls.students) {
        const rec = params.scoresByDocId.get(buildScoreDocId(params.termId, subj.id, st.id));
        if (rec && rec.score !== null && rec.score !== undefined) {
          scored += 1;
        }
      }

      if (scored < total) {
        incompleteSubjectCellCount += 1;
        const teacherName =
          params.teacherAssignmentsByDocId
            .get(buildAssignmentDocId(cls.grade, cls.section, subj.id))
            ?.teacherName?.trim() || '';
        missingItems.push({
          subjectName: subj.name,
          scored,
          total,
          teacherName,
        });
      }
    }

    if (missingItems.length > 0) {
      incompleteClassCount += 1;
      const list = byGrade.get(cls.grade) ?? [];
      list.push({ cls, missingItems });
      byGrade.set(cls.grade, list);
    }
  }

  const lines: string[] = [
    `🏫 ${activeSchoolName}`,
    `📢 របាយការណ៍ថ្នាក់មិនទាន់បញ្ចូលពិន្ទុ (${termLabel})`,
    `🕒 កាលបរិច្ឆេទ៖ ${clock.dateStr} ម៉ោង ${clock.timeStr}`,
  ];

  if (params.classGroups.length === 0) {
    lines.push('');
    lines.push('មិនទាន់មានទិន្នន័យថ្នាក់រៀនក្នុងប្រព័ន្ធនៅឡើយទេ។');
    return {
      reportText: lines.join('\n'),
      incompleteClassCount: 0,
      incompleteSubjectCellCount: 0,
      totalClassCount: 0,
    };
  }

  if (incompleteClassCount === 0) {
    lines.push('');
    lines.push(
      `✅ គ្រប់ថ្នាក់ទាំងអស់ (${params.classGroups.length} ថ្នាក់) បានបញ្ចូលពិន្ទុគ្រប់ ១០០% ហើយ។`
    );
    return {
      reportText: lines.join('\n'),
      incompleteClassCount: 0,
      incompleteSubjectCellCount: 0,
      totalClassCount: params.classGroups.length,
    };
  }

  lines.push(
    `📊 សង្ខេប៖ ថ្នាក់ខ្វះពិន្ទុ ${incompleteClassCount}/${params.classGroups.length} ថ្នាក់ (${incompleteSubjectCellCount} មុខវិជ្ជា-ថ្នាក់)`
  );

  const orderedGrades = Array.from(byGrade.keys()).sort(compareGrades);
  for (const grade of orderedGrades) {
    const entries = [...(byGrade.get(grade) ?? [])].sort((a, b) =>
      a.cls.section.localeCompare(b.cls.section, 'en')
    );
    lines.push('');
    lines.push(`📌 កម្រិតថ្នាក់ទី ${grade}`);

    for (const entry of entries) {
      lines.push(
        `• ថ្នាក់ ${entry.cls.label} (ខ្វះ ${entry.missingItems.length} មុខវិជ្ជា)៖`
      );
      for (const item of entry.missingItems) {
        const statusText = item.scored === 0 ? 'មិនទាន់បញ្ចូល' : 'មិនទាន់គ្រប់';
        const teacherPart = item.teacherName ? ` · គ្រូ៖ ${item.teacherName}` : '';
        lines.push(
          `   - ${item.subjectName} (${item.scored}/${item.total} · ${statusText}${teacherPart})`
        );
      }
    }
  }

  lines.push('');
  lines.push(
    `🔗 លីងបញ្ចូលពិន្ទុសម្រាប់គ្រូ៖ ${buildTeacherShareUrl({ term: params.termId })}`
  );

  return {
    reportText: lines.join('\n'),
    incompleteClassCount,
    incompleteSubjectCellCount,
    totalClassCount: params.classGroups.length,
  };
}

export async function fetchTelegramStatus(idToken: string): Promise<TelegramServerStatus> {
  const res = await fetch('/api/telegram/status', {
    headers: {
      'X-Firebase-Auth': idToken,
    },
  });
  const data = (await res.json()) as Partial<TelegramServerStatus> & {
    ok?: boolean;
    error?: string;
  };
  if (!res.ok || !data.ok) {
    throw new Error(data.error || `HTTP ${res.status}`);
  }
  return {
    configured: Boolean(data.configured),
    hasToken: Boolean(data.hasToken),
    hasChatId: Boolean(data.hasChatId),
    scheduledSyncActive: Boolean(data.scheduledSyncActive),
    scheduleTime: data.scheduleTime ?? null,
    serverLastSentDate: data.serverLastSentDate ?? null,
    serverLastSentAt: data.serverLastSentAt ?? null,
    serverLastStatus: data.serverLastStatus ?? null,
    currentPhnomPenhDate: data.currentPhnomPenhDate ?? getPhnomPenhClock().dateStr,
    currentPhnomPenhTime: data.currentPhnomPenhTime ?? getPhnomPenhClock().timeStr,
  };
}

export async function syncTelegramScheduleToServer(
  idToken: string,
  payload: {
    enabled: boolean;
    scheduleTime: string;
    reportText: string;
    incompleteCount: number;
    lastSentDate?: string;
  }
): Promise<void> {
  const res = await fetch('/api/telegram/schedule-sync', {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      'X-Firebase-Auth': idToken,
    },
    body: JSON.stringify(payload),
  });
  if (!res.ok) {
    const data = (await res.json().catch(() => ({}))) as { error?: string };
    throw new Error(data.error || `HTTP ${res.status}`);
  }
}

export async function sendTelegramReportApi(
  idToken: string,
  payload: {
    text: string;
    autoTrigger?: boolean;
    dateKey?: string;
  }
): Promise<{
  alreadySent: boolean;
  chunksSent: number;
  sentDate: string;
  sentAt: string;
}> {
  const res = await fetch('/api/telegram/send-report', {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      'X-Firebase-Auth': idToken,
    },
    body: JSON.stringify(payload),
  });
  const data = (await res.json().catch(() => ({}))) as {
    ok?: boolean;
    alreadySent?: boolean;
    chunksSent?: number;
    sentDate?: string;
    sentAt?: string;
    error?: string;
  };
  if (!res.ok || !data.ok) {
    throw new Error(data.error || `មិនអាចផ្ញើរបាយការណ៍ទៅ Telegram បានទេ (HTTP ${res.status})`);
  }
  return {
    alreadySent: Boolean(data.alreadySent),
    chunksSent: data.chunksSent ?? 1,
    sentDate: data.sentDate ?? getPhnomPenhClock().dateStr,
    sentAt: data.sentAt ?? new Date().toISOString(),
  };
}
