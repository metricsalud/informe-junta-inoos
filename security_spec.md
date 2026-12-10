# INOOS Firestore Security Specification (Phase 0 TDD)

## 1. Data Invariants

1. **Strict Per-User Isolation (Zero-Trust PII Boundary)**:
   - Every user profile (`/users/{userId}`), monthly clinical snapshot (`/users/{userId}/monthlySnapshots/{periodKey}`), and PPTX report record (`/users/{userId}/reportHistory/{reportId}`) is strictly private to the owning user (`request.auth.uid == userId`).
   - No unauthenticated user and no other authenticated user may read, list, create, update, or delete another user's documents.
2. **Verified Identity & Master Gate**:
   - All write operations require `request.auth != null && request.auth.token.email_verified == true`.
   - A `MonthlySnapshot` or `ReportHistory` document cannot be created or updated unless the parent `/users/{userId}` document exists (Master Gate via `exists()`).
3. **Immutable Ownership & Temporal Integrity**:
   - `uid`, `ownerId`, `periodKey`, `reportId`, and `createdAt` are immutable after creation.
   - `createdAt` must equal `request.time` on create; `updatedAt` must equal `request.time` on create and update.
4. **Immutable Audit History**:
   - `ReportHistory` documents are append-only audit entries (`allow update: if false`).
5. **No Shadow Fields, No Patient PII, Strict Size Bounds**:
   - Every create enforces `keys().hasAll(...) && keys().hasOnly(...)`.
   - Every update enforces `isValid[Entity](incoming())` AND `incoming().diff(existing()).affectedKeys().hasOnly(...)`.
   - Every string field enforces `.size()` limits; document IDs enforce `^[a-zA-Z0-9_\-]+$` (<= 128 chars).

## 2. The "Dirty Dozen" Adversarial Payloads

| # | Attack Vector | Target Path | Malicious Payload / Operation | Expected Result |
|---|---|---|---|---|
| 1 | Cross-User Profile Read (PII Leak) | `/users/victimUid` | `get` as `attackerUid` | `PERMISSION_DENIED` |
| 2 | Unverified Email Write (Spoof) | `/users/u1` | `create` with `email_verified: false` | `PERMISSION_DENIED` |
| 3 | Shadow Field Injection | `/users/u1` | `create` with extra field `isAdmin: true` | `PERMISSION_DENIED` |
| 4 | Owner Hijack on Snapshot Create | `/users/u1/monthlySnapshots/2026_octubre` | `create` with `ownerId: "otherUid"` | `PERMISSION_DENIED` |
| 5 | Orphaned Subcollection Write | `/users/u_no_profile/monthlySnapshots/2026_octubre` | `create` when `/users/u_no_profile` does not exist | `PERMISSION_DENIED` |
| 6 | ID Poisoning (1.5 KB Doc ID) | `/users/u1/monthlySnapshots/<1500-char-id>` | `create` / `get` with oversized or invalid-char ID | `PERMISSION_DENIED` |
| 7 | Client Timestamp Backdating | `/users/u1/monthlySnapshots/2026_octubre` | `create` with `createdAt: "2020-01-01T00:00:00Z"` instead of `request.time` | `PERMISSION_DENIED` |
| 8 | Immutable Field Tampering | `/users/u1/monthlySnapshots/2026_octubre` | `update` modifying `ownerId` or `createdAt` | `PERMISSION_DENIED` |
| 9 | Value Poisoning on Allowed Update Key | `/users/u1/monthlySnapshots/2026_octubre` | `update` setting `filename` to a 500-char string or boolean | `PERMISSION_DENIED` |
| 10 | Tampering with Audit History | `/users/u1/reportHistory/rep_1` | `update` changing `slidesCount` on existing report | `PERMISSION_DENIED` |
| 11 | Cross-User List Scraping | `/users/victimUid/monthlySnapshots` | `list` query as `attackerUid` | `PERMISSION_DENIED` |
| 12 | Unprotected Catch-All Collection Write | `/randomCollection/doc1` | `create` or `get` on undeclared path | `PERMISSION_DENIED` |
