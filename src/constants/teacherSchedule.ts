import {
  buildAssignmentDocId,
  compareGrades,
  getDisabledSubjectsForGrade,
  normalizeLegacyGrade,
  normalizeSection,
  SUBJECT_MAP,
  SUBJECTS,
} from './school';
import type { GradeLevel, SubjectId, TeacherAssignment } from '../types/school';

export interface OfficialTeacherSeed {
  order: number;
  teacherName: string;
  primarySubjectId: SubjectId;
  primarySubjectLabel: string;
  homeroom: string;
  phone: string;
  tokens: string[];
}

export interface TeacherScopeEntry {
  subjectId: SubjectId;
  grade: GradeLevel;
  section: string;
}

export interface ResolvedTeacherOption {
  order: number | null;
  teacherName: string;
  primarySubjectId: SubjectId;
  primarySubjectLabel: string;
  homeroom: string;
  assignmentCount: number;
}

export interface TeacherAccessScope {
  teacherName: string;
  assignments: TeacherScopeEntry[];
  allowedSubjects: SubjectId[];
  allowedClassKeys: Set<string>;
  getAllowedGradesForSubject: (subjectId: SubjectId) => GradeLevel[];
  getAllowedSectionsForSubjectGrade: (subjectId: SubjectId, grade: GradeLevel) => string[];
  canAccess: (subjectId: SubjectId, grade: GradeLevel, section: string) => boolean;
}

const PREFIX_SUBJECT_MAP: { prefix: string; subjectId: SubjectId }[] = [
  { prefix: 'ពលរដ្ឋ', subjectId: 'morality' },
  { prefix: 'ប្រវត្តិ', subjectId: 'history' },
  { prefix: 'គេហៈ', subjectId: 'home_economics' },
  { prefix: 'ដី', subjectId: 'earth_science' },
];

function expandScheduleToken(
  rawToken: string,
  primarySubjectId: SubjectId
): TeacherScopeEntry[] {
  const token = rawToken.trim();
  if (!token) return [];

  let subjectId = primarySubjectId;
  let rest = token;

  for (const mapping of PREFIX_SUBJECT_MAP) {
    if (rest.startsWith(mapping.prefix)) {
      subjectId = mapping.subjectId;
      rest = rest.slice(mapping.prefix.length).trim();
      break;
    }
  }

  const match = rest.match(/^(7|8|9|10|11|12)\s*([A-Za-z]+)$/);
  if (!match) return [];

  const gradeNum = match[1];
  const letters = match[2].toUpperCase();
  const entries: TeacherScopeEntry[] = [];

  for (const ch of letters) {
    const section = normalizeSection(ch);
    if (!section) continue;
    const grade = normalizeLegacyGrade(gradeNum, section);
    entries.push({ subjectId, grade, section });
  }

  return entries;
}

/**
 * តារាងកាលវិភាគបង្រៀនរួមប្រចាំសប្តាហ៍ ឆ្នាំសិក្សា ២០២៦–២០២៧ (៨២ នាក់)
 * វិទ្យាល័យ ហ៊ុន សែន វាលរេញ
 */
export const OFFICIAL_TEACHER_SCHEDULE_2026_2027: OfficialTeacherSeed[] = [
  {
    order: 1,
    teacherName: 'ចាន់ ជីណុច',
    primarySubjectId: 'ict',
    primarySubjectLabel: 'កុំព្យូទ័រ',
    homeroom: '',
    phone: '096 940 8194',
    tokens: ['12F', '10H', '11E', '11H', '12H', '11D'],
  },
  {
    order: 2,
    teacherName: 'រឹម សិលា',
    primarySubjectId: 'ict',
    primarySubjectLabel: 'កុំព្យូទ័រ',
    homeroom: '',
    phone: '070 650 340',
    tokens: ['12D', '10B', '12C', '12G', '11G', '10E'],
  },
  {
    order: 3,
    teacherName: 'ភឺន អាត',
    primarySubjectId: 'ict',
    primarySubjectLabel: 'កុំព្យូទ័រ',
    homeroom: '',
    phone: '08771 3683',
    tokens: ['11B', '10C', '11C', '10G', '12B', '11F', '10D', '10F', '11A', '10A'],
  },
  {
    order: 4,
    teacherName: 'ធី រស្មី',
    primarySubjectId: 'agriculture',
    primarySubjectLabel: 'កសិកម្ម',
    homeroom: '10D',
    phone: '015 947 488',
    tokens: ['10AD', '10A', '10FGH', '10BCE'],
  },
  {
    order: 5,
    teacherName: 'យ៉ាន់ គា',
    primarySubjectId: 'math',
    primarySubjectLabel: 'គណិត',
    homeroom: '',
    phone: '016 286 175',
    tokens: ['10G', '10H', '12H', '12G'],
  },
  {
    order: 6,
    teacherName: 'ខឹម មុនី',
    primarySubjectId: 'math',
    primarySubjectLabel: 'គណិត',
    homeroom: '11A',
    phone: '012 597 074',
    tokens: ['11B', '11A', '11H', '11G'],
  },
  {
    order: 7,
    teacherName: 'ស៊ឹប ទិត្យ',
    primarySubjectId: 'math',
    primarySubjectLabel: 'គណិត',
    homeroom: '',
    phone: '069 224 781',
    tokens: ['12E', '12F', '12A', '12B', '12D', '12C'],
  },
  {
    order: 8,
    teacherName: 'ម៉េង សុវណ្ណ',
    primarySubjectId: 'math',
    primarySubjectLabel: 'គណិត',
    homeroom: '',
    phone: '081 315 558',
    tokens: ['10D', '10F'],
  },
  {
    order: 9,
    teacherName: 'សៅ ភី',
    primarySubjectId: 'math',
    primarySubjectLabel: 'គណិត',
    homeroom: '',
    phone: '017 501 493',
    tokens: ['10A', '10B', '11E', '11D', '11F'],
  },
  {
    order: 10,
    teacherName: 'គង់ សំអឿន',
    primarySubjectId: 'math',
    primarySubjectLabel: 'គណិត',
    homeroom: '',
    phone: '016 570 490',
    tokens: ['8A', '9C', '9D', '9A'],
  },
  {
    order: 11,
    teacherName: 'យ៉ុក សារ៉េត',
    primarySubjectId: 'math',
    primarySubjectLabel: 'គណិត',
    homeroom: '8B',
    phone: '015 285 186',
    tokens: ['8B', '9E', '9B'],
  },
  {
    order: 12,
    teacherName: 'គុយ គិច',
    primarySubjectId: 'math',
    primarySubjectLabel: 'គណិត',
    homeroom: '',
    phone: '093 576 368',
    tokens: ['8C', '8D', '8E', '8F'],
  },
  {
    order: 13,
    teacherName: 'ឃី សុម៉េង',
    primarySubjectId: 'math',
    primarySubjectLabel: 'គណិត',
    homeroom: '7C',
    phone: '015 961 638',
    tokens: ['7B', '7F', '7C'],
  },
  {
    order: 14,
    teacherName: 'ប៊ុណ្ណា ស្រីនាង',
    primarySubjectId: 'math',
    primarySubjectLabel: 'គណិត',
    homeroom: '7D',
    phone: '092 709 443',
    tokens: ['7D', '7A', '7E'],
  },
  {
    order: 15,
    teacherName: 'ជិន រដ្ឋា',
    primarySubjectId: 'math',
    primarySubjectLabel: 'គណិត',
    homeroom: '',
    phone: '098 998 975',
    tokens: [],
  },
  {
    order: 16,
    teacherName: 'កុល សួន',
    primarySubjectId: 'chemistry',
    primarySubjectLabel: 'គីមីវិទ្យា',
    homeroom: '12G',
    phone: '016 656 759',
    tokens: ['12G', '12E', '11H', '12F'],
  },
  {
    order: 17,
    teacherName: 'អ៊ូច ធា',
    primarySubjectId: 'chemistry',
    primarySubjectLabel: 'គីមីវិទ្យា',
    homeroom: '10H',
    phone: '071 373 8333',
    tokens: ['12H', '12B', '12A', '10H', '12D', '12C'],
  },
  {
    order: 18,
    teacherName: 'ស៊ិត តៀប',
    primarySubjectId: 'chemistry',
    primarySubjectLabel: 'គីមីវិទ្យា',
    homeroom: '10B',
    phone: '081 641 103',
    tokens: ['ដី10F', 'ដី10E', '10E', 'ដី10C', '10C', 'ដី10D'],
  },
  {
    order: 19,
    teacherName: 'សំ ចាន់ធី',
    primarySubjectId: 'chemistry',
    primarySubjectLabel: 'គីមីវិទ្យា',
    homeroom: '11G',
    phone: '070 402 386',
    tokens: ['10G', '11G', '11F', '11B', '11D', 'ដី10H'],
  },
  {
    order: 20,
    teacherName: 'ទាវ សេង',
    primarySubjectId: 'chemistry',
    primarySubjectLabel: 'គីមីវិទ្យា',
    homeroom: '',
    phone: '012 601 747',
    tokens: ['គេហៈ9C', 'គេហៈ9D', '8A', '8E', '8D', 'គេហៈ9E', '8C', '8B', '8F'],
  },
  {
    order: 21,
    teacherName: 'ញឹប សុវណ្ណឌី',
    primarySubjectId: 'chemistry',
    primarySubjectLabel: 'គីមីវិទ្យា',
    homeroom: '',
    phone: '096 733 9317',
    tokens: ['7A', '7B', '9E', '7D', '7C', '9B', '7F', '7E', '9D', '9C', '9A'],
  },
  {
    order: 22,
    teacherName: 'ជិន ពិសិដ្ឋ',
    primarySubjectId: 'biology',
    primarySubjectLabel: 'ជីវវិទ្យា',
    homeroom: '',
    phone: '016 234 141',
    tokens: ['11G', '12G', '12F', '12E', '12C', '12D', '12B', '12A'],
  },
  {
    order: 23,
    teacherName: 'សាន់ អាណាន់',
    primarySubjectId: 'biology',
    primarySubjectLabel: 'ជីវវិទ្យា',
    homeroom: '',
    phone: '097 621 6053',
    tokens: ['11C', '11D', '11F', '11H', '10H', '12H', '11E', '11B', '11A'],
  },
  {
    order: 24,
    teacherName: 'ឡាច នារីផល',
    primarySubjectId: 'biology',
    primarySubjectLabel: 'ជីវវិទ្យា',
    homeroom: '10E',
    phone: '096 962 0707',
    tokens: ['10A', '10B', '10G', '10E', '10F', '10C', '10D'],
  },
  {
    order: 25,
    teacherName: 'ទៀង សុគន្ធី',
    primarySubjectId: 'biology',
    primarySubjectLabel: 'ជីវវិទ្យា',
    homeroom: '7F',
    phone: '096 398 1768',
    tokens: ['7E', '7F', '9D', '9C', '9B', '7D', '9A', '9E'],
  },
  {
    order: 26,
    teacherName: 'ប៊ុង សុវុធ',
    primarySubjectId: 'biology',
    primarySubjectLabel: 'ជីវវិទ្យា',
    homeroom: '8F',
    phone: '097 462 7397',
    tokens: ['ដី8C', 'ដី8B', '8E', '8F', 'ដី8A', '8D', '8C', '8B', '8A'],
  },
  {
    order: 27,
    teacherName: 'ហុង ប៉ា',
    primarySubjectId: 'history',
    primarySubjectLabel: 'ប្រវត្តិវិទ្យា',
    homeroom: '12F',
    phone: '096 524 4489',
    tokens: ['12G', '12H', '12F', '12D', '12E'],
  },
  {
    order: 28,
    teacherName: 'ប៊ុត រិទ្ធ',
    primarySubjectId: 'history',
    primarySubjectLabel: 'ប្រវត្តិវិទ្យា',
    homeroom: '12A',
    phone: '015 320 278',
    tokens: ['12B', '12A', '12C'],
  },
  {
    order: 29,
    teacherName: 'ហេង កោសល្យ',
    primarySubjectId: 'history',
    primarySubjectLabel: 'ប្រវត្តិវិទ្យា',
    homeroom: '11C',
    phone: '016 835 986',
    tokens: ['10H', '10G', '11D', '11C', '11E', '11F'],
  },
  {
    order: 30,
    teacherName: 'អ៊ុក ដេត',
    primarySubjectId: 'history',
    primarySubjectLabel: 'ប្រវត្តិវិទ្យា',
    homeroom: '10F',
    phone: '096 775 3996',
    tokens: ['10F', '10E', '10C', '10D', '10A', '10B'],
  },
  {
    order: 31,
    teacherName: 'ណាំ អូន',
    primarySubjectId: 'history',
    primarySubjectLabel: 'ប្រវត្តិវិទ្យា',
    homeroom: '9D',
    phone: '016 623 454',
    tokens: ['9D', '9C', '9B', '9A', 'គេហៈ9A', 'គេហៈ9B', '9E'],
  },
  {
    order: 32,
    teacherName: 'ប៉ែន សុភាព',
    primarySubjectId: 'history',
    primarySubjectLabel: 'ប្រវត្តិវិទ្យា',
    homeroom: '',
    phone: '096 365 5700',
    tokens: [],
  },
  {
    order: 33,
    teacherName: 'មុច រី',
    primarySubjectId: 'history',
    primarySubjectLabel: 'ប្រវត្តិវិទ្យា',
    homeroom: '8E',
    phone: '016 708 701',
    tokens: ['7B', '7A', '7C', '7D', '7E', '7F', '8F', '8E'],
  },
  {
    order: 34,
    teacherName: 'សយ សុខា',
    primarySubjectId: 'home_economics',
    primarySubjectLabel: 'គេហកិច្ច',
    homeroom: '',
    phone: '081 464 668',
    tokens: ['8E', '7C', '8D', '8A', '8B', '7F', '7B', '7A', '8C', '8F'],
  },
  {
    order: 35,
    teacherName: 'ហោ ស្រីអូន',
    primarySubjectId: 'home_economics',
    primarySubjectLabel: 'គេហកិច្ច',
    homeroom: '',
    phone: '015 346 345',
    tokens: ['ពលរដ្ឋ7B', 'ពលរដ្ឋ7C', 'ពលរដ្ឋ7A', '7D', '7E'],
  },
  {
    order: 36,
    teacherName: 'យន ពណ្ណារិទ្ធ',
    primarySubjectId: 'earth_science',
    primarySubjectLabel: 'ផែនដីវិទ្យា',
    homeroom: '12D',
    phone: '015 285 282',
    tokens: ['12C', '12A', '10G', '10A', '10B', '12E', '12F', '12D', '12B'],
  },
  {
    order: 37,
    teacherName: 'ទួន សុវណ្ណារិទ្ធ',
    primarySubjectId: 'earth_science',
    primarySubjectLabel: 'ផែនដីវិទ្យា',
    homeroom: '',
    phone: '010 271 507',
    tokens: ['11F', '11D', '11E', '11B', '11A', '11G', '12G', '11C', '11H', '12H'],
  },
  {
    order: 38,
    teacherName: 'មូល ក្រេង',
    primarySubjectId: 'earth_science',
    primarySubjectLabel: 'ផែនដីវិទ្យា',
    homeroom: '7B',
    phone: '016 774 144',
    tokens: ['7F', '7E', '7B', '8D', '8F', '8E', '7C', '7A', '7D'],
  },
  {
    order: 39,
    teacherName: 'ហាន ថានិន',
    primarySubjectId: 'morality',
    primarySubjectLabel: 'សីលធម៌',
    homeroom: '',
    phone: '070 429 117',
    tokens: ['12A', '12B', '12G', '12H', '12F', '12E', '12D', '12C'],
  },
  {
    order: 40,
    teacherName: 'កេត ចន្ទ្រា',
    primarySubjectId: 'morality',
    primarySubjectLabel: 'សីលធម៌',
    homeroom: '',
    phone: '016 322 694',
    tokens: ['11A', '11B', '11G', '11H', '11F', '11E', '11D', '11C'],
  },
  {
    order: 41,
    teacherName: 'សុខ ចាន់ថា',
    primarySubjectId: 'morality',
    primarySubjectLabel: 'សីលធម៌',
    homeroom: '10G',
    phone: '098 426 270',
    tokens: ['10B', '10A', '10D', '10C', '10H', '10E', '10F', '10G'],
  },
  {
    order: 42,
    teacherName: 'ឈុន មុនី',
    primarySubjectId: 'morality',
    primarySubjectLabel: 'សីលធម៌',
    homeroom: '9E',
    phone: '016 625 240',
    tokens: ['9A', '9D', '9C', '8B', '9B', '9E', '8A'],
  },
  {
    order: 43,
    teacherName: 'ជិន វ៉ាន់ថា',
    primarySubjectId: 'khmer',
    primarySubjectLabel: 'ភាសាខ្មែរ',
    homeroom: '12B',
    phone: '015 522 264 / 096 326 6480',
    tokens: ['12B', '12C', '12D'],
  },
  {
    order: 44,
    teacherName: 'ឡាយ ប៉ូ',
    primarySubjectId: 'khmer',
    primarySubjectLabel: 'ភាសាខ្មែរ',
    homeroom: '',
    phone: '016 711 512',
    tokens: ['10E', '10F', '12A'],
  },
  {
    order: 45,
    teacherName: 'ឡៃ ពុទ្រី',
    primarySubjectId: 'khmer',
    primarySubjectLabel: 'ភាសាខ្មែរ',
    homeroom: '12H',
    phone: '069 857 665',
    tokens: ['12E', '12H', '12G'],
  },
  {
    order: 46,
    teacherName: 'សាយ រុ',
    primarySubjectId: 'khmer',
    primarySubjectLabel: 'ភាសាខ្មែរ',
    homeroom: '11D',
    phone: '096 788 9010',
    tokens: ['11D', '11E', '10D'],
  },
  {
    order: 47,
    teacherName: 'ហួត តាវ',
    primarySubjectId: 'khmer',
    primarySubjectLabel: 'ភាសាខ្មែរ',
    homeroom: '10C',
    phone: '096 962 0707',
    tokens: ['10B', '10A', '10C'],
  },
  {
    order: 48,
    teacherName: 'រតនា វិចិត្រ',
    primarySubjectId: 'khmer',
    primarySubjectLabel: 'ភាសាខ្មែរ',
    homeroom: '',
    phone: '097 995 1947',
    tokens: ['8D', '8E'],
  },
  {
    order: 49,
    teacherName: 'ស៊ិន សិន',
    primarySubjectId: 'khmer',
    primarySubjectLabel: 'ភាសាខ្មែរ',
    homeroom: '',
    phone: '016 708 663',
    tokens: ['9A', '9B', '10G'],
  },
  {
    order: 50,
    teacherName: 'ប៉ក់ សូដាំ',
    primarySubjectId: 'khmer',
    primarySubjectLabel: 'ភាសាខ្មែរ',
    homeroom: '',
    phone: '070 828 446',
    tokens: ['9E', '9D', '9C'],
  },
  {
    order: 51,
    teacherName: 'សៅ និមល',
    primarySubjectId: 'khmer',
    primarySubjectLabel: 'ភាសាខ្មែរ',
    homeroom: '8C',
    phone: '096 888 3650',
    tokens: ['8C', '7D', '7C'],
  },
  {
    order: 52,
    teacherName: 'ញឹប ណាវីន',
    primarySubjectId: 'khmer',
    primarySubjectLabel: 'ភាសាខ្មែរ',
    homeroom: '8D',
    phone: '015 984 297',
    tokens: ['8F', '7E', '7F', '8D', '8C', '8E'],
  },
  {
    order: 53,
    teacherName: 'សំ សាសឿន',
    primarySubjectId: 'khmer',
    primarySubjectLabel: 'ភាសាខ្មែរ',
    homeroom: '7A',
    phone: '015 553 493',
    tokens: ['ពលរដ្ឋ7D', 'ពលរដ្ឋ7E', 'ពលរដ្ឋ7F', '7A', '7B'],
  },
  {
    order: 54,
    teacherName: 'គឹម ចាន់ផល្លី',
    primarySubjectId: 'khmer',
    primarySubjectLabel: 'ភាសាខ្មែរ',
    homeroom: '',
    phone: '096 217 3812',
    tokens: ['11A', '12F', '11B'],
  },
  {
    order: 55,
    teacherName: 'សែម ភា',
    primarySubjectId: 'khmer',
    primarySubjectLabel: 'ភាសាខ្មែរ',
    homeroom: '8A',
    phone: '015 311 677',
    tokens: ['8A', 'ប្រវត្តិ8C', 'ប្រវត្តិ8D'],
  },
  {
    order: 56,
    teacherName: 'ជិន សារ៉ាន់',
    primarySubjectId: 'geography',
    primarySubjectLabel: 'ភូមិវិទ្យា',
    homeroom: '',
    phone: '015 661 287',
    tokens: ['11F', '11E', '11A', '11D', '11H', '11G', '11C', '11B'],
  },
  {
    order: 57,
    teacherName: 'ហ៊ិន គឹមវិច្ឆិកា',
    primarySubjectId: 'geography',
    primarySubjectLabel: 'ភូមិវិទ្យា',
    homeroom: '',
    phone: '097 894 7176',
    tokens: ['12F', '12E', '12H', '12G', '12A', '12C', '12B', '12D'],
  },
  {
    order: 58,
    teacherName: 'ណុប សាខន',
    primarySubjectId: 'geography',
    primarySubjectLabel: 'ភូមិវិទ្យា',
    homeroom: '',
    phone: '070 320 131',
    tokens: ['10C', '10D', '10H', '10A', '10E', '10F', '10B', '10G'],
  },
  {
    order: 59,
    teacherName: 'កង ច័ន្ទផល្លា',
    primarySubjectId: 'geography',
    primarySubjectLabel: 'ភូមិវិទ្យា',
    homeroom: '9B',
    phone: '097 905 8508',
    tokens: ['9B', '9A', '9C', '9D', '9E', '8A', '8B', '8C'],
  },
  {
    order: 60,
    teacherName: 'ម៉ែ ធីតា',
    primarySubjectId: 'geography',
    primarySubjectLabel: 'ភូមិវិទ្យា',
    homeroom: '',
    phone: '096 569 0269',
    tokens: ['7A', '8F', '7D', '8E', '7C', '8D', '7B', '7E', '7F'],
  },
  {
    order: 61,
    teacherName: 'ទាវ ចន្ថា',
    primarySubjectId: 'physics',
    primarySubjectLabel: 'រូបវិទ្យា',
    homeroom: '',
    phone: '016 902 210',
    tokens: ['12H', '11D', '12B', '12A', '11F', '11E'],
  },
  {
    order: 62,
    teacherName: 'សាយ សីហា',
    primarySubjectId: 'physics',
    primarySubjectLabel: 'រូបវិទ្យា',
    homeroom: '11H',
    phone: '016 588 335',
    tokens: ['11H', '11A', '12E', '12F', '11G'],
  },
  {
    order: 63,
    teacherName: 'ប៉ុក ដារ៉ា',
    primarySubjectId: 'physics',
    primarySubjectLabel: 'រូបវិទ្យា',
    homeroom: '12C',
    phone: '012 368 655',
    tokens: ['12D', '11B', '11C', '12C', '12G'],
  },
  {
    order: 64,
    teacherName: 'ធីម ឌន់',
    primarySubjectId: 'physics',
    primarySubjectLabel: 'រូបវិទ្យា',
    homeroom: '10A',
    phone: '081 822 825',
    tokens: ['10D', '10C', '10F', '10H', '10G', '10A', '10E', '10B'],
  },
  {
    order: 65,
    teacherName: 'ឌី លីសេង',
    primarySubjectId: 'physics',
    primarySubjectLabel: 'រូបវិទ្យា',
    homeroom: '9A',
    phone: '010 868 196',
    tokens: ['7F', '7C', '7A', '9E', '9A', '9B', '9D', '9C'],
  },
  {
    order: 66,
    teacherName: 'ឌឹន ចិន្តា',
    primarySubjectId: 'physics',
    primarySubjectLabel: 'រូបវិទ្យា',
    homeroom: '',
    phone: '081 514 545',
    tokens: ['7C', '7B', '8F', '8E', '7A', '8C', '8D', '8A', '8B'],
  },
  {
    order: 67,
    teacherName: 'គី ប៊ុនឈាង',
    primarySubjectId: 'physics',
    primarySubjectLabel: 'រូបវិទ្យា',
    homeroom: '7E',
    phone: '016 573 935',
    tokens: ['7D', '9E', '9C', '7B', '7E', '9A', '9D', '9B'],
  },
  {
    order: 68,
    teacherName: 'ម៉ុក ផេង',
    primarySubjectId: 'foreign_language',
    primarySubjectLabel: 'ភាសាអង់គ្លេស',
    homeroom: '11E',
    phone: '016 770 056',
    tokens: ['12G', '10F', '12C', '11E', '10H', '10G', '12B', '11G'],
  },
  {
    order: 69,
    teacherName: 'សេង វុទ្ធី',
    primarySubjectId: 'foreign_language',
    primarySubjectLabel: 'ភាសាអង់គ្លេស',
    homeroom: '',
    phone: '096 689 9456',
    tokens: ['12H', '12E', '12D', '10E', '12F', '11H', '10A'],
  },
  {
    order: 70,
    teacherName: 'សាក់ ធូ',
    primarySubjectId: 'foreign_language',
    primarySubjectLabel: 'ភាសាអង់គ្លេស',
    homeroom: '11B',
    phone: '087 455 599',
    tokens: ['11B', '10D', '10C'],
  },
  {
    order: 71,
    teacherName: 'សុខ សារុំ',
    primarySubjectId: 'foreign_language',
    primarySubjectLabel: 'ភាសាអង់គ្លេស',
    homeroom: '9C',
    phone: '017 500 177',
    tokens: ['7C', '7A', '9A', '7B', '9D', '9E', '9C', '9B'],
  },
  {
    order: 72,
    teacherName: 'ឈុន ដារីដែត',
    primarySubjectId: 'foreign_language',
    primarySubjectLabel: 'ភាសាអង់គ្លេស',
    homeroom: '',
    phone: '097 712 4077',
    tokens: ['7E', '7F', '8A', '8C', '8D', '8E', '8B', '8F', '7D'],
  },
  {
    order: 73,
    teacherName: 'អ៊ុត មុន្នីរិន',
    primarySubjectId: 'chinese_skills',
    primarySubjectLabel: 'ភាសាចិន',
    homeroom: '',
    phone: '086 855 868',
    tokens: ['8C', '9D', '8B', '9B', '8A', '8F', '9A', '9C', '9E', '8D', '8E'],
  },
  {
    order: 74,
    teacherName: 'សាន ណាវី',
    primarySubjectId: 'chemistry',
    primarySubjectLabel: 'គីមីវិទ្យា',
    homeroom: '',
    phone: '070650419',
    tokens: ['11E', '11C', '10D', '10B', '11A', '10F', '10A'],
  },
  {
    order: 75,
    teacherName: 'កាន់ បញ្ញា',
    primarySubjectId: 'khmer',
    primarySubjectLabel: 'ភាសាខ្មែរ',
    homeroom: '',
    phone: '0965366442',
    tokens: ['8B', '8F'],
  },
  {
    order: 76,
    teacherName: 'មាស ស្រីប៉ុច',
    primarySubjectId: 'khmer',
    primarySubjectLabel: 'ភាសាខ្មែរ',
    homeroom: '',
    phone: '093981918',
    tokens: ['10H', '11G', '11H'],
  },
  {
    order: 77,
    teacherName: 'វី វេហា',
    primarySubjectId: 'khmer',
    primarySubjectLabel: 'ភាសាខ្មែរ',
    homeroom: '',
    phone: '0978892524',
    tokens: ['11F', '11C'],
  },
  {
    order: 78,
    teacherName: 'រឿន ស្រីតូចចំណាន',
    primarySubjectId: 'foreign_language',
    primarySubjectLabel: 'ភាសាអង់គ្លេស',
    homeroom: '11F',
    phone: '017788102',
    tokens: ['11A', '12A', '11F', '11D', '11C', '10B'],
  },
  {
    order: 79,
    teacherName: 'មាស ម៉ៅ',
    primarySubjectId: 'ict',
    primarySubjectLabel: 'កុំព្យូទ័រ',
    homeroom: '',
    phone: '081 722 699',
    tokens: ['12A', '12E'],
  },
  {
    order: 80,
    teacherName: 'សាន រ៉ាឌី',
    primarySubjectId: 'math',
    primarySubjectLabel: 'គណិត',
    homeroom: '',
    phone: '0886364055',
    tokens: ['10E', '10C', '11C'],
  },
  {
    order: 81,
    teacherName: 'កែវ យន',
    primarySubjectId: 'history',
    primarySubjectLabel: 'ប្រវត្តិវិទ្យា',
    homeroom: '',
    phone: '0978368377',
    tokens: ['8C', '8D', '8A', '8B'],
  },
  {
    order: 82,
    teacherName: 'សាក់យ៉ាន រិទ្ធវ៉ាន',
    primarySubjectId: 'history',
    primarySubjectLabel: 'ប្រវត្តិវិទ្យា',
    homeroom: '',
    phone: '0962186471',
    tokens: ['11H', '11G', '11B', '11A'],
  },
];

export interface OfficialExpandedAssignment extends TeacherScopeEntry {
  docId: string;
  teacherName: string;
}

const OFFICIAL_PROFILE_BY_NAME = new Map<string, OfficialTeacherSeed>();
const OFFICIAL_ENTRIES_LIST: OfficialExpandedAssignment[] = [];
const OFFICIAL_MAP_BY_DOC_ID = new Map<string, OfficialExpandedAssignment>();

for (const seed of OFFICIAL_TEACHER_SCHEDULE_2026_2027) {
  const cleanName = seed.teacherName.trim();
  OFFICIAL_PROFILE_BY_NAME.set(cleanName, seed);

  const seenForTeacher = new Set<string>();
  for (const token of seed.tokens) {
    const expanded = expandScheduleToken(token, seed.primarySubjectId);
    for (const item of expanded) {
      const docId = buildAssignmentDocId(item.grade, item.section, item.subjectId);
      if (seenForTeacher.has(docId)) continue;
      seenForTeacher.add(docId);

      const entry: OfficialExpandedAssignment = {
        ...item,
        docId,
        teacherName: cleanName,
      };
      OFFICIAL_ENTRIES_LIST.push(entry);
      if (!OFFICIAL_MAP_BY_DOC_ID.has(docId)) {
        OFFICIAL_MAP_BY_DOC_ID.set(docId, entry);
      }
    }
  }
}

export const OFFICIAL_EXPANDED_ASSIGNMENTS: OfficialExpandedAssignment[] = OFFICIAL_ENTRIES_LIST;
export const OFFICIAL_ASSIGNMENTS_BY_DOC_ID: Map<string, OfficialExpandedAssignment> =
  OFFICIAL_MAP_BY_DOC_ID;

const SUBJECT_ORDER_MAP = new Map<SubjectId, number>(SUBJECTS.map((s, idx) => [s.id, idx]));

/**
 * Builds the active teacher assignment map strictly from Firestore records for the current school.
 */
export function buildMergedAssignmentsByDocId(
  firestoreByDocId: Map<string, TeacherAssignment>
): Map<string, TeacherAssignment> {
  const merged = new Map<string, TeacherAssignment>();

  for (const [docId, fsRecord] of firestoreByDocId.entries()) {
    merged.set(docId, fsRecord);
  }

  return merged;
}

export function getMergedTeacherRoster(
  mergedByDocId: Map<string, TeacherAssignment>
): ResolvedTeacherOption[] {
  const counts = new Map<string, number>();
  const firstSubject = new Map<string, SubjectId>();

  for (const a of mergedByDocId.values()) {
    const clean = a.teacherName.trim();
    if (!clean) continue;
    counts.set(clean, (counts.get(clean) ?? 0) + 1);
    if (!firstSubject.has(clean)) {
      firstSubject.set(clean, a.subjectId);
    }
  }

  const roster: ResolvedTeacherOption[] = [];
  for (const [name, count] of counts.entries()) {
    const subjId = firstSubject.get(name) ?? 'khmer';
    roster.push({
      order: null,
      teacherName: name,
      primarySubjectId: subjId,
      primarySubjectLabel: SUBJECT_MAP[subjId]?.name ?? subjId,
      homeroom: '',
      assignmentCount: count,
    });
  }
  roster.sort((a, b) => a.teacherName.localeCompare(b.teacherName, 'km'));

  return roster;
}

const LOWER_SECONDARY_KHMER_GRADES = new Set<GradeLevel>(['7', '8', '9']);
const KHMER_SUB_SUBJECTS: SubjectId[] = ['dictation', 'essay', 'reading_speed'];

export function resolveTeacherAccessScope(params: {
  teacherName: string;
  mergedAssignmentsByDocId: Map<string, TeacherAssignment>;
  disabledSubjectsByGrade?: Partial<Record<GradeLevel, SubjectId[]>> | null;
}): TeacherAccessScope {
  const targetName = params.teacherName.trim();
  const entryMap = new Map<string, TeacherScopeEntry>();

  if (targetName) {
    const khmerClasses: { grade: GradeLevel; section: string }[] = [];

    for (const assignment of params.mergedAssignmentsByDocId.values()) {
      if (assignment.teacherName.trim() !== targetName) continue;
      const grade = normalizeLegacyGrade(assignment.grade, assignment.section);
      const section = normalizeSection(assignment.section) || 'A';
      const docId = buildAssignmentDocId(grade, section, assignment.subjectId);
      entryMap.set(docId, {
        subjectId: assignment.subjectId,
        grade,
        section,
      });

      if (assignment.subjectId === 'khmer' && LOWER_SECONDARY_KHMER_GRADES.has(grade)) {
        khmerClasses.push({ grade, section });
      }
    }

    // For Grades 7–9 Khmer teachers, also allow non-disabled Khmer sub-components
    // (សរសេរតាមអាន, តែងសេចក្តី, ល្បឿនអំណាន) for their own assigned classes
    // unless explicitly assigned to a different teacher.
    for (const cls of khmerClasses) {
      const disabledForGrade = getDisabledSubjectsForGrade(
        cls.grade,
        params.disabledSubjectsByGrade
      );
      for (const subId of KHMER_SUB_SUBJECTS) {
        if (disabledForGrade.has(subId)) continue;
        const subDocId = buildAssignmentDocId(cls.grade, cls.section, subId);
        const existing = params.mergedAssignmentsByDocId.get(subDocId);
        if (existing && existing.teacherName.trim() && existing.teacherName.trim() !== targetName) {
          continue;
        }
        entryMap.set(subDocId, {
          subjectId: subId,
          grade: cls.grade,
          section: cls.section,
        });
      }
    }
  }

  const assignments = Array.from(entryMap.values()).sort((a, b) => {
    const subjDiff = (SUBJECT_ORDER_MAP.get(a.subjectId) ?? 99) - (SUBJECT_ORDER_MAP.get(b.subjectId) ?? 99);
    if (subjDiff !== 0) return subjDiff;
    const gDiff = compareGrades(a.grade, b.grade);
    if (gDiff !== 0) return gDiff;
    return a.section.localeCompare(b.section, 'en');
  });

  const allowedSubjects = Array.from(new Set(assignments.map((a) => a.subjectId))).sort(
    (a, b) => (SUBJECT_ORDER_MAP.get(a) ?? 99) - (SUBJECT_ORDER_MAP.get(b) ?? 99)
  );

  const allowedClassKeys = new Set(assignments.map((a) => `${a.grade}__${a.section}`));

  const getAllowedGradesForSubject = (subjectId: SubjectId): GradeLevel[] => {
    const grades = new Set<GradeLevel>();
    for (const item of assignments) {
      if (item.subjectId === subjectId) grades.add(item.grade);
    }
    return Array.from(grades).sort(compareGrades);
  };

  const getAllowedSectionsForSubjectGrade = (
    subjectId: SubjectId,
    grade: GradeLevel
  ): string[] => {
    const sections = new Set<string>();
    for (const item of assignments) {
      if (item.subjectId === subjectId && item.grade === grade) {
        sections.add(item.section);
      }
    }
    return Array.from(sections).sort((a, b) => a.localeCompare(b, 'en'));
  };

  const canAccess = (subjectId: SubjectId, grade: GradeLevel, section: string): boolean => {
    const normalizedGrade = normalizeLegacyGrade(grade, section);
    const normalizedSec = normalizeSection(section);
    return assignments.some(
      (a) =>
        a.subjectId === subjectId &&
        a.grade === normalizedGrade &&
        a.section === normalizedSec
    );
  };

  return {
    teacherName: targetName,
    assignments,
    allowedSubjects,
    allowedClassKeys,
    getAllowedGradesForSubject,
    getAllowedSectionsForSubjectGrade,
    canAccess,
  };
}
