/**
 * Phase 0 Security TDD Specification for INOOS Firestore Rules
 * Verifies the 12 "Dirty Dozen" adversarial payloads against the Eight Pillars invariants.
 */

export interface DirtyDozenCase {
  id: number;
  name: string;
  operation: 'get' | 'list' | 'create' | 'update' | 'delete';
  path: string;
  auth: { uid: string; email_verified: boolean } | null;
  payload?: Record<string, unknown>;
  expected: 'PERMISSION_DENIED';
  guardEnforced: string;
}

export const DIRTY_DOZEN_CASES: DirtyDozenCase[] = [
  {
    id: 1,
    name: 'Cross-User Profile PII Read',
    operation: 'get',
    path: '/users/victim_uid',
    auth: { uid: 'attacker_uid', email_verified: true },
    expected: 'PERMISSION_DENIED',
    guardEnforced: 'isOwner(userId)',
  },
  {
    id: 2,
    name: 'Unverified Email Profile Create',
    operation: 'create',
    path: '/users/u1',
    auth: { uid: 'u1', email_verified: false },
    payload: {
      uid: 'u1',
      displayName: 'Test',
      email: 'spoof@inoos.org',
      lastActivePeriodKey: '',
    },
    expected: 'PERMISSION_DENIED',
    guardEnforced: 'isVerifiedUser()',
  },
  {
    id: 3,
    name: 'Shadow Field Injection (isAdmin)',
    operation: 'create',
    path: '/users/u1',
    auth: { uid: 'u1', email_verified: true },
    payload: {
      uid: 'u1',
      displayName: 'User',
      email: 'u1@inoos.org',
      lastActivePeriodKey: '',
      isAdmin: true,
    },
    expected: 'PERMISSION_DENIED',
    guardEnforced: 'keys().hasOnly(...)',
  },
  {
    id: 4,
    name: 'Owner Identity Spoofing on Snapshot',
    operation: 'create',
    path: '/users/u1/monthlySnapshots/2026_octubre',
    auth: { uid: 'u1', email_verified: true },
    payload: {
      periodKey: '2026_octubre',
      mes: 'Octubre',
      ano: 2026,
      filename: 'base.xlsx',
      totalRegistros: 100,
      ownerId: 'other_uid',
    },
    expected: 'PERMISSION_DENIED',
    guardEnforced: 'data.ownerId == request.auth.uid',
  },
  {
    id: 5,
    name: 'Orphaned Subcollection Snapshot Without Parent User',
    operation: 'create',
    path: '/users/u_orphan/monthlySnapshots/2026_octubre',
    auth: { uid: 'u_orphan', email_verified: true },
    payload: {
      periodKey: '2026_octubre',
      mes: 'Octubre',
      ano: 2026,
      filename: 'base.xlsx',
      totalRegistros: 100,
      ownerId: 'u_orphan',
    },
    expected: 'PERMISSION_DENIED',
    guardEnforced: 'parentUserExists(userId)',
  },
  {
    id: 6,
    name: 'ID Poisoning (Oversized Path Variable)',
    operation: 'create',
    path: `/users/u1/monthlySnapshots/${'a'.repeat(200)}`,
    auth: { uid: 'u1', email_verified: true },
    payload: { periodKey: '2026_octubre', ownerId: 'u1' },
    expected: 'PERMISSION_DENIED',
    guardEnforced: 'isValidPeriodKey(periodKey) && isValidId(periodKey)',
  },
  {
    id: 7,
    name: 'Client Timestamp Backdating',
    operation: 'create',
    path: '/users/u1/monthlySnapshots/2026_octubre',
    auth: { uid: 'u1', email_verified: true },
    payload: {
      periodKey: '2026_octubre',
      createdAt: '2020-01-01T00:00:00Z',
      updatedAt: '2020-01-01T00:00:00Z',
    },
    expected: 'PERMISSION_DENIED',
    guardEnforced: 'incoming().createdAt == request.time',
  },
  {
    id: 8,
    name: 'Immutable Field Tampering (createdAt / ownerId)',
    operation: 'update',
    path: '/users/u1/monthlySnapshots/2026_octubre',
    auth: { uid: 'u1', email_verified: true },
    payload: {
      ownerId: 'u2',
    },
    expected: 'PERMISSION_DENIED',
    guardEnforced: 'affectedKeys().hasOnly(...) && incoming().ownerId == existing().ownerId',
  },
  {
    id: 9,
    name: 'Value Poisoning on Allowed Update Field',
    operation: 'update',
    path: '/users/u1/monthlySnapshots/2026_octubre',
    auth: { uid: 'u1', email_verified: true },
    payload: {
      filename: 'x'.repeat(500),
    },
    expected: 'PERMISSION_DENIED',
    guardEnforced: 'isValidMonthlySnapshot(incoming(), userId, periodKey)',
  },
  {
    id: 10,
    name: 'Audit Trail Mutation on Report History',
    operation: 'update',
    path: '/users/u1/reportHistory/rep_2026_1',
    auth: { uid: 'u1', email_verified: true },
    payload: {
      slidesCount: 999,
    },
    expected: 'PERMISSION_DENIED',
    guardEnforced: 'allow update: if false',
  },
  {
    id: 11,
    name: 'Cross-User Collection List Scraping',
    operation: 'list',
    path: '/users/victim_uid/monthlySnapshots',
    auth: { uid: 'attacker_uid', email_verified: true },
    expected: 'PERMISSION_DENIED',
    guardEnforced: 'isOwner(userId) && resource.data.ownerId == request.auth.uid',
  },
  {
    id: 12,
    name: 'Undeclared Collection Access',
    operation: 'get',
    path: '/unprotectedCollection/doc1',
    auth: { uid: 'u1', email_verified: true },
    expected: 'PERMISSION_DENIED',
    guardEnforced: 'match /{document=**} { allow read, write: if false; }',
  },
];
