# Security Specification — Multi-School Score Management System

## 1. Data Invariants

1. **Authenticated & Verified Identity**: Admin/profile writes require a signed-in user with `request.auth.token.email_verified == true`.
2. **PII Isolation**: User email addresses exist exclusively inside `/users/{userId}` and are readable only by `isOwner(userId)` or `isAdmin()`. Shared collections (`students`, `scores`, `admins`, `school_config`) never store user emails or phone numbers, except optional `adminEmails` allowlist on `school_config/hsvr` managed strictly by admins.
3. **Referential Integrity on Scores**: A `/scores/{scoreId}` document cannot be created unless its deterministic ID matches `${term}__${subjectId}__${studentId}` and `/students/${studentId}` actually exists.
4. **Tiered Role Isolation**:
   - Regular verified teachers can read school rosters/scores (scoped to `schoolId == 'hsvr'`), create missing students, and create/update subject scores.
   - Regular teachers CANNOT self-assign `role: 'admin'`, CANNOT edit or delete existing student records, CANNOT delete scores, and CANNOT modify lock/Telegram/admin settings in `school_config` or `admins`.
   - Admins (the first verified user claiming an uninitialized school, UIDs in `/admins/{uid}`, `primaryAdminUid`, or emails in `adminEmails`) can perform full student roster CRUD, delete scores, manage admins, and update all `school_config` fields.
5. **Temporal & Author Integrity**: `createdAt` and `updatedAt` must strictly equal `request.time`; `createdByUid` and `updatedByUid` must strictly match `request.auth.uid`; immutable fields (`schoolId`, `createdAt`, `createdByUid`, `studentId`, `subjectId`, `term`) cannot be mutated on update.
6. **Strict Schema & Bounds**: Every document write validates exact key sets (`hasAll`/`hasOnly` on create, `affectedKeys().hasOnly` on update), valid enums (20 subjects, grades `7`–`12`, gender `ប្រុស`/`ស្រី`), numeric score range (`0 <= score <= 200` or `null`), and explicit `.size()` bounds on every string.
7. **Score Entry Auto-Lock & Admin-Only Scheduling**: Writes to `/scores/{scoreId}` are rejected when `/school_config/hsvr` has `scoreEntryLocked == true` or when `scoreEntryAutoLockEnabled == true && request.time >= scoreEntryDeadlineTimestamp`, until an admin explicitly re-opens score entry. Only admins may modify score lock or Telegram scheduling fields in `/school_config/hsvr` (and no Telegram secrets are ever stored in Firestore).

## 2. The "Dirty Dozen" Adversarial Payloads

1. **Unverified Email Spoof**: User with `email: "admin@school.edu.kh"` and `email_verified: false` attempts to write `/school_config/hsvr` -> **MUST DENY**.
2. **Self-Assigned Admin Escalation**: Regular user creates `/users/{uid}` with `{"role": "admin", ...}` -> **MUST DENY**.
3. **Role Mutation on Profile Update**: Regular user updates `/users/{uid}` changing `role` from `"teacher"` to `"admin"` -> **MUST DENY**.
4. **Cross-User PII Read**: Teacher A attempts `get` on `/users/{teacherB_uid}` -> **MUST DENY**.
5. **Shadow / Ghost Field Injection on Student**: Teacher creates `/students/stu_1` with valid fields plus `"isAdmin": true` -> **MUST DENY**.
6. **Unauthorized Student Delete by Teacher**: Non-admin teacher attempts `delete` on `/students/stu_1` -> **MUST DENY**.
7. **Orphaned Score Creation**: Teacher creates `/scores/2026-12__math__nonexistent_student` referencing a non-existent student -> **MUST DENY**.
8. **Score Value Poisoning (Out of Range / Wrong Type)**: Teacher updates `/scores/2026-12__math__stu_1` with `{"score": 9999}` or `{"score": "A+"}` -> **MUST DENY**.
9. **Immutable Key Tampering on Score Update**: Teacher updates `/scores/2026-12__math__stu_1` attempting to alter `studentId` or `createdByUid` -> **MUST DENY**.
10. **Client-Forged Timestamp**: Teacher creates student or score with a backdated timestamp instead of `request.time` -> **MUST DENY**.
11. **Path ID Poisoning**: User attempts to write `/students/../../evil$$$...` (invalid characters or >128 chars) -> **MUST DENY**.
12. **Unscoped List Query Scraping**: Client attempts `list` on `/students` or `/scores` without filtering `schoolId == 'hsvr'`, or attempts `list` on `/users` -> **MUST DENY**.
