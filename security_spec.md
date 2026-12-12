# Security Specification — Shared Real-Time HR Attendance Firestore

## 1. Data Invariants
1. **Default-Deny Catch-All**: Any path outside `/workspace/roster`, `/workspace/settings`, `/dailySnapshots/{dateKey}`, and `/plannedLeaves/{leaveId}` is unconditionally denied for both read and write.
2. **Strict Document Keys & Anti-Shadow-Fields**: Every document write must satisfy `hasAll(...)` and `hasOnly(...)` matching `firebase-blueprint.json`, rejecting any unknown/ghost keys.
3. **Strict Path & ID Validation**:
   - `/workspace/{docId}` only permits `docId == 'roster'` or `docId == 'settings'`.
   - `/dailySnapshots/{dateKey}` requires `dateKey` to match `^\d{4}-\d{2}-\d{2}$` AND match `incoming().dateKey == dateKey`.
   - `/plannedLeaves/{leaveId}` requires `isValidId(leaveId)` (`^[a-zA-Z0-9_\-]+$`, max 128 chars) AND `incoming().id == leaveId`.
4. **Volumetric & Type Boundaries (Denial-of-Wallet Prevention)**:
   - Every string field has an explicit `.size() <= MAX` limit matching `firebase-blueprint.json`.
   - Every array field (`employees`, `records`, `holidays`) is strictly bounded (`employees.size() <= 500`, `records.size() <= 500`, `holidays.size() <= 100`) and verifies element map type when non-empty.
5. **Temporal Integrity**: Every `create` and `update` requires `incoming().updatedAt == request.time`.
6. **Zero PII Exposure**: No personal email addresses, phone numbers, home addresses, or national ID numbers are stored in these shared HR attendance collections.
7. **Immutable Identity Fields on Update**: `dailySnapshots.dateKey` and `plannedLeaves.id` / `plannedLeaves.createdAt` cannot be altered during updates.

## 2. The "Dirty Dozen" Attack Payloads (Must All Return PERMISSION_DENIED)
1. **Unknown Collection Write**: `setDoc('/secrets/hack', { ok: true })` -> Denied by catch-all.
2. **Invalid Workspace Doc ID**: `setDoc('/workspace/evil', { ... })` -> Denied (`docId` not `roster` or `settings`).
3. **Shadow Field Injection on PlannedLeave**: Valid `PlannedLeave` + `{ isAdmin: true }` -> Denied by `keys().hasOnly(...)`.
4. **Shadow Field Injection on DailySnapshot**: Valid `DailyAttendanceSnapshot` + `{ tampered: true }` -> Denied by `keys().hasOnly(...)`.
5. **ID Poisoning on PlannedLeave**: `leaveId = '../admin'` or 200-char string -> Denied by `isValidId(leaveId)`.
6. **Mismatched Date Key**: Path `/dailySnapshots/2026-12-08` with `data.dateKey = '2026-12-09'` -> Denied by `incoming().dateKey == dateKey`.
7. **Unbounded Array / Resource Exhaustion**: `employees` array with `501` elements -> Denied by `data.employees.size() <= 500`.
8. **Oversized String Poisoning**: `plannedLeaves.note` with `500` characters (> 300) -> Denied by `data.note.size() <= 300`.
9. **Client-Forged Timestamp**: `updatedAt: '2026-01-01T00:00:00Z'` (string instead of `request.time`) -> Denied by `incoming().updatedAt == request.time`.
10. **Invalid Date Pattern**: `plannedLeaves.startDateKey = 'invalid-date'` -> Denied by regex `^\d{4}-\d{2}-\d{2}$`.
11. **Immutable Field Tampering on Update**: Updating `plannedLeaves/{leaveId}` with changed `createdAt` or `id` -> Denied by `incoming().createdAt == existing().createdAt && incoming().id == existing().id`.
12. **Type Poisoning on Update**: Updating `plannedLeaves.reason` to a number `12345` or empty string `""` -> Denied by `isValidPlannedLeave(incoming())`.
