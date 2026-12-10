// ======================================================================
// INOOS - Integración Cloud Firebase (Auth Google + Firestore Privado)
// Persistencia privada por usuario con manejo estructurado de errores,
// validación de conectividad inicial y consultas acotadas eficientes.
// ======================================================================

import { initializeApp, getApps, getApp } from 'https://www.gstatic.com/firebasejs/11.4.0/firebase-app.js';
import {
  getAuth,
  GoogleAuthProvider,
  onAuthStateChanged,
  signInWithPopup,
  signOut,
} from 'https://www.gstatic.com/firebasejs/11.4.0/firebase-auth.js';
import {
  getFirestore,
  doc,
  getDoc,
  getDocFromServer,
  getDocs,
  setDoc,
  updateDoc,
  deleteDoc,
  collection,
  query,
  where,
  limit,
  serverTimestamp,
} from 'https://www.gstatic.com/firebasejs/11.4.0/firebase-firestore.js';

export const OperationType = Object.freeze({
  CREATE: 'create',
  UPDATE: 'update',
  DELETE: 'delete',
  LIST: 'list',
  GET: 'get',
  WRITE: 'write',
});

let firebaseApp = null;
let auth = null;
let db = null;
let googleProvider = null;
let currentUser = null;
let authReady = false;
let initPromise = null;
let authReadyResolve = null;
const authReadyPromise = new Promise((resolve) => {
  authReadyResolve = resolve;
});

function handleFirestoreError(error, operationType, path) {
  const errInfo = {
    error: error instanceof Error ? error.message : String(error),
    authInfo: {
      userId: auth?.currentUser?.uid ?? null,
      email: auth?.currentUser?.email ?? null,
      emailVerified: auth?.currentUser?.emailVerified ?? null,
      isAnonymous: auth?.currentUser?.isAnonymous ?? null,
      tenantId: auth?.currentUser?.tenantId ?? null,
      providerInfo:
        auth?.currentUser?.providerData?.map((provider) => ({
          providerId: provider.providerId,
          email: provider.email,
        })) || [],
    },
    operationType,
    path,
  };
  console.error('Firestore Error: ', JSON.stringify(errInfo));
  throw new Error(JSON.stringify(errInfo));
}

function normalizePeriodKey(mes, ano) {
  const cleanMes = String(mes || 'septiembre')
    .normalize('NFKD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z]/g, '');
  const cleanAno = Math.min(2040, Math.max(2020, Math.trunc(Number(ano) || 2026)));
  const key = `${cleanAno}_${cleanMes || 'septiembre'}`;
  return key.slice(0, 40);
}

function sanitizeForFirestore(value) {
  if (value === undefined || value === null) return null;
  if (typeof value === 'number') {
    return Number.isFinite(value) ? value : null;
  }
  if (typeof value === 'string' || typeof value === 'boolean') {
    return value;
  }
  if (Array.isArray(value)) {
    return value.map((item) => sanitizeForFirestore(item));
  }
  if (typeof value === 'object') {
    const out = {};
    for (const [k, v] of Object.entries(value)) {
      if (v !== undefined) {
        out[String(k)] = sanitizeForFirestore(v);
      }
    }
    return out;
  }
  return null;
}

function clampString(val, maxLen, fallback = '') {
  const s = String(val ?? fallback).trim();
  return s.length > maxLen ? s.slice(0, maxLen) : s;
}

async function testConnection() {
  if (!db) return;
  try {
    await getDocFromServer(doc(db, 'test', 'connection'));
  } catch (error) {
    if (error instanceof Error && error.message.includes('the client is offline')) {
      console.error('Please check your Firebase configuration.');
    }
  }
}

async function ensureUserProfile(user, lastActivePeriodKey = null) {
  if (!db || !user?.uid) return;
  const uid = user.uid;
  const profilePath = `users/${uid}`;
  const profileRef = doc(db, 'users', uid);

  let existingSnap = null;
  try {
    existingSnap = await getDoc(profileRef);
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, profilePath);
  }

  const safeDisplayName = clampString(user.displayName || '', 120);
  const safeEmail = clampString(user.email || '', 254);
  const validPeriod =
    lastActivePeriodKey && /^[0-9]{4}_[a-z]+$/.test(lastActivePeriodKey)
      ? lastActivePeriodKey.slice(0, 40)
      : '';

  if (!existingSnap.exists()) {
    try {
      await setDoc(profileRef, {
        uid: clampString(uid, 128),
        displayName: safeDisplayName,
        email: safeEmail,
        lastActivePeriodKey: validPeriod,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    } catch (error) {
      handleFirestoreError(error, OperationType.CREATE, profilePath);
    }
  } else {
    const updatePayload = {
      displayName: safeDisplayName,
      email: safeEmail,
      updatedAt: serverTimestamp(),
    };
    if (lastActivePeriodKey !== null) {
      updatePayload.lastActivePeriodKey = validPeriod;
    }
    try {
      await updateDoc(profileRef, updatePayload);
    } catch (error) {
      handleFirestoreError(error, OperationType.UPDATE, profilePath);
    }
  }
}

async function updateLastActivePeriod(periodKey) {
  if (!db || !auth?.currentUser?.uid) return;
  const uid = auth.currentUser.uid;
  const validPeriod =
    periodKey && /^[0-9]{4}_[a-z]+$/.test(periodKey) ? periodKey.slice(0, 40) : '';
  const profilePath = `users/${uid}`;
  try {
    await ensureUserProfile(auth.currentUser, validPeriod);
  } catch (error) {
    console.warn('[INOOS Cloud] No se pudo actualizar periodo activo:', error);
  }
}

async function loadUserProfile() {
  if (!db || !auth?.currentUser?.uid) return null;
  const uid = auth.currentUser.uid;
  const profilePath = `users/${uid}`;
  try {
    const snap = await getDoc(doc(db, 'users', uid));
    return snap.exists() ? snap.data() : null;
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, profilePath);
  }
}

async function loadMonthlySnapshots() {
  if (!db || !auth?.currentUser?.uid) return {};
  const uid = auth.currentUser.uid;
  const colPath = `users/${uid}/monthlySnapshots`;
  try {
    const q = query(
      collection(db, 'users', uid, 'monthlySnapshots'),
      where('ownerId', '==', uid),
      limit(50)
    );
    const snap = await getDocs(q);
    const result = {};
    snap.forEach((docSnap) => {
      const data = docSnap.data();
      const updatedIso = data.updatedAt?.toDate ? data.updatedAt.toDate().toISOString() : new Date().toISOString();
      result[docSnap.id] = {
        ...data,
        key: docSnap.id,
        updated_at: updatedIso,
        source: 'firestore',
      };
    });
    return result;
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, colPath);
  }
}

async function saveMonthlySnapshot({
  mes,
  ano,
  filename,
  totalRegistros,
  kpisSummary,
  filterOptions,
  dashboardMetrics,
}) {
  if (!db || !auth?.currentUser?.uid) return null;
  const uid = auth.currentUser.uid;
  const periodKey = normalizePeriodKey(mes, ano);

  // Garantizar Master Gate (perfil padre existe antes de escribir en subcolección)
  await ensureUserProfile(auth.currentUser, periodKey);

  // Eliminar pacientes_sample (PII) antes de persistir en la nube
  const cleanMetrics = { ...(dashboardMetrics || {}) };
  delete cleanMetrics.pacientes_sample;

  const cleanKpisSummary = sanitizeForFirestore({
    total_registros: Math.trunc(Number(kpisSummary?.total_registros ?? totalRegistros) || 0),
    eps_distribucion: kpisSummary?.eps_distribucion || {},
    prioridad_distribucion: kpisSummary?.prioridad_distribucion || { Priorizados: 0, 'No Priorizados': 0 },
    top_tumores: kpisSummary?.top_tumores || {},
    poblaciones: kpisSummary?.poblaciones || {},
    corte_display: clampString(kpisSummary?.corte_display || `Corte: ${mes} ${ano}`, 80),
  });

  const cleanFilterOptions = sanitizeForFirestore(filterOptions || {});
  const cleanDashboardMetrics = sanitizeForFirestore(cleanMetrics);

  const safeMes = clampString(mes || 'Septiembre', 20, 'Septiembre');
  const safeAno = Math.min(2040, Math.max(2020, Math.trunc(Number(ano) || 2026)));
  const safeFilename = clampString(filename || 'base_oncologica.xlsx', 200, 'base_oncologica.xlsx');
  const safeTotal = Math.min(500000, Math.max(0, Math.trunc(Number(totalRegistros) || 0)));

  const docPath = `users/${uid}/monthlySnapshots/${periodKey}`;
  const docRef = doc(db, 'users', uid, 'monthlySnapshots', periodKey);

  let existsDoc = false;
  try {
    const prev = await getDoc(docRef);
    existsDoc = prev.exists();
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, docPath);
  }

  if (existsDoc) {
    try {
      await updateDoc(docRef, {
        mes: safeMes,
        ano: safeAno,
        filename: safeFilename,
        totalRegistros: safeTotal,
        kpisSummary: cleanKpisSummary,
        filterOptions: cleanFilterOptions,
        dashboardMetrics: cleanDashboardMetrics,
        updatedAt: serverTimestamp(),
      });
    } catch (error) {
      handleFirestoreError(error, OperationType.UPDATE, docPath);
    }
  } else {
    try {
      await setDoc(docRef, {
        periodKey,
        mes: safeMes,
        ano: safeAno,
        filename: safeFilename,
        totalRegistros: safeTotal,
        ownerId: clampString(uid, 128),
        kpisSummary: cleanKpisSummary,
        filterOptions: cleanFilterOptions,
        dashboardMetrics: cleanDashboardMetrics,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    } catch (error) {
      handleFirestoreError(error, OperationType.CREATE, docPath);
    }
  }

  return periodKey;
}

async function deleteMonthlySnapshot(periodKey) {
  if (!db || !auth?.currentUser?.uid || !periodKey) return false;
  const uid = auth.currentUser.uid;
  const docPath = `users/${uid}/monthlySnapshots/${periodKey}`;
  try {
    await deleteDoc(doc(db, 'users', uid, 'monthlySnapshots', periodKey));
    return true;
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, docPath);
  }
}

async function loadReportHistory() {
  if (!db || !auth?.currentUser?.uid) return [];
  const uid = auth.currentUser.uid;
  const colPath = `users/${uid}/reportHistory`;
  try {
    const q = query(
      collection(db, 'users', uid, 'reportHistory'),
      where('ownerId', '==', uid),
      limit(50)
    );
    const snap = await getDocs(q);
    const items = [];
    snap.forEach((docSnap) => {
      const data = docSnap.data();
      const createdDate = data.createdAt?.toDate ? data.createdAt.toDate() : new Date(0);
      items.push({
        ...data,
        id: docSnap.id,
        createdAtMs: createdDate.getTime(),
        createdAtIso: createdDate.toISOString(),
      });
    });
    items.sort((a, b) => b.createdAtMs - a.createdAtMs);
    return items;
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, colPath);
  }
}

async function addReportHistory({
  mes,
  ano,
  outputFilename,
  sourceFilename,
  slidesCount,
  fileSizeMb,
  durationSeconds,
  totalRegistros,
}) {
  if (!db || !auth?.currentUser?.uid) return null;
  const uid = auth.currentUser.uid;
  const periodKey = normalizePeriodKey(mes, ano);

  await ensureUserProfile(auth.currentUser, periodKey);

  const reportId = `rep_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
  const docPath = `users/${uid}/reportHistory/${reportId}`;

  const payload = {
    reportId,
    periodKey,
    mes: clampString(mes || 'Septiembre', 20, 'Septiembre'),
    ano: Math.min(2040, Math.max(2020, Math.trunc(Number(ano) || 2026))),
    outputFilename: clampString(outputFilename || 'Informe_Junta.pptx', 200, 'Informe_Junta.pptx'),
    sourceFilename: clampString(sourceFilename || 'base_oncologica.xlsx', 200, 'base_oncologica.xlsx'),
    slidesCount: Math.min(500, Math.max(1, Math.trunc(Number(slidesCount) || 1))),
    fileSizeMb: Math.min(500, Math.max(0, Number(fileSizeMb) || 0)),
    durationSeconds: Math.min(3600, Math.max(0, Number(durationSeconds) || 0)),
    totalRegistros: Math.min(500000, Math.max(0, Math.trunc(Number(totalRegistros) || 0))),
    ownerId: clampString(uid, 128),
    createdAt: serverTimestamp(),
  };

  try {
    await setDoc(doc(db, 'users', uid, 'reportHistory', reportId), payload);
    return reportId;
  } catch (error) {
    handleFirestoreError(error, OperationType.CREATE, docPath);
  }
}

async function deleteReportHistory(reportId) {
  if (!db || !auth?.currentUser?.uid || !reportId) return false;
  const uid = auth.currentUser.uid;
  const docPath = `users/${uid}/reportHistory/${reportId}`;
  try {
    await deleteDoc(doc(db, 'users', uid, 'reportHistory', reportId));
    return true;
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, docPath);
  }
}

async function signInWithGoogle() {
  await initFirebaseCloud();
  if (!auth || !googleProvider) {
    throw new Error('Firebase no está configurado todavía.');
  }
  const result = await signInWithPopup(auth, googleProvider);
  if (result.user) {
    await ensureUserProfile(result.user);
  }
  return result.user;
}

async function signOutUser() {
  if (!auth) return;
  await signOut(auth);
}

function renderAuthWidget() {
  const container = document.getElementById('cloud-auth-widget');
  if (!container) return;

  if (!authReady) {
    container.innerHTML = `<span class="cloud-loading-pill"><i class="fa-solid fa-spinner fa-spin"></i> Nube...</span>`;
    return;
  }

  if (!currentUser) {
    container.innerHTML = `
      <button type="button" id="btn-google-signin" class="btn-google-auth" title="Inicia sesión con Google para guardar y sincronizar tus cortes y reportes en Firestore">
        <i class="fa-brands fa-google"></i>
        <span>Conectar Nube</span>
      </button>
    `;
    const btnIn = document.getElementById('btn-google-signin');
    if (btnIn) {
      btnIn.addEventListener('click', async () => {
        btnIn.disabled = true;
        btnIn.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Conectando...`;
        try {
          await signInWithGoogle();
        } catch (err) {
          console.error('[INOOS Cloud] Error iniciando sesión con Google:', err);
          renderAuthWidget();
        }
      });
    }
    return;
  }

  const displayName = currentUser.displayName || currentUser.email || 'Usuario';
  const shortName = displayName.split(' ')[0];
  const initial = shortName.charAt(0).toUpperCase();
  const avatarHtml = currentUser.photoURL
    ? `<img src="${currentUser.photoURL}" alt="${shortName}" class="cloud-user-avatar" referrerpolicy="no-referrer">`
    : `<span class="cloud-user-initial">${initial}</span>`;

  container.innerHTML = `
    <div class="cloud-user-chip" title="Sincronizado en Firestore como ${currentUser.email || displayName}">
      ${avatarHtml}
      <span class="cloud-user-name">${shortName}</span>
      <i class="fa-solid fa-cloud-check cloud-sync-icon"></i>
      <button type="button" id="btn-google-signout" class="cloud-signout-btn" title="Cerrar sesión">
        <i class="fa-solid fa-right-from-bracket"></i>
      </button>
    </div>
  `;

  const btnOut = document.getElementById('btn-google-signout');
  if (btnOut) {
    btnOut.addEventListener('click', async () => {
      try {
        await signOutUser();
      } catch (err) {
        console.error('[INOOS Cloud] Error cerrando sesión:', err);
      }
    });
  }
}

async function initFirebaseCloud() {
  if (initPromise) return initPromise;
  initPromise = (async () => {
    try {
      const res = await fetch('/firebase-applet-config.json', { cache: 'no-store' });
      if (!res.ok) {
        console.warn('[INOOS Cloud] firebase-applet-config.json no disponible.');
        authReady = true;
        authReadyResolve(null);
        renderAuthWidget();
        return;
      }
      const cfg = await res.json();
      firebaseApp = getApps().length ? getApp() : initializeApp(cfg);
      auth = getAuth(firebaseApp);
      db = getFirestore(firebaseApp, cfg.firestoreDatabaseId);
      googleProvider = new GoogleAuthProvider();

      // Verificación inicial obligatoria de conectividad contra el servidor de Firestore
      testConnection();

      onAuthStateChanged(auth, async (user) => {
        currentUser = user || null;
        if (!authReady) {
          authReady = true;
          authReadyResolve(currentUser);
        }
        renderAuthWidget();

        if (currentUser) {
          try {
            await ensureUserProfile(currentUser);
          } catch (err) {
            console.warn('[INOOS Cloud] Aviso asegurando perfil de usuario:', err);
          }
        }

        window.dispatchEvent(
          new CustomEvent('inoos-auth-changed', {
            detail: { user: currentUser, isAuthenticated: Boolean(currentUser) },
          })
        );
      });
    } catch (err) {
      console.error('[INOOS Cloud] Error inicializando Firebase:', err);
      authReady = true;
      authReadyResolve(null);
      renderAuthWidget();
    }
  })();
  return initPromise;
}

window.InoosCloud = {
  init: initFirebaseCloud,
  waitForAuthReady: async () => {
    await initFirebaseCloud();
    return authReadyPromise;
  },
  getCurrentUser: () => currentUser,
  isAuthenticated: () => Boolean(currentUser),
  signInWithGoogle,
  signOutUser,
  normalizePeriodKey,
  loadUserProfile,
  updateLastActivePeriod,
  loadMonthlySnapshots,
  saveMonthlySnapshot,
  deleteMonthlySnapshot,
  loadReportHistory,
  addReportHistory,
  deleteReportHistory,
};

document.addEventListener('DOMContentLoaded', () => {
  renderAuthWidget();
  initFirebaseCloud();
});
