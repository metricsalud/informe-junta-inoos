// ======================================================================
// INOOS - Motor de Persistencia Local del Cliente (IndexedDB)
// Garantiza que las bases de datos cargadas por mes persistan aunque se
// cierre la página, el navegador o el contenedor de Render se reinicie.
// ======================================================================

const INOOS_DB_NAME = 'INOOS_DATA_STORE';
const INOOS_DB_VERSION = 2;
const INOOS_STORE_NAME = 'excel_files';

function openInoosDB() {
  return new Promise((resolve) => {
    if (!window.indexedDB) {
      console.warn('[INOOS Storage] IndexedDB no soportado en este navegador.');
      resolve(null);
      return;
    }
    const request = indexedDB.open(INOOS_DB_NAME, INOOS_DB_VERSION);
    request.onupgradeneeded = (e) => {
      const db = e.target.result;
      if (!db.objectStoreNames.contains(INOOS_STORE_NAME)) {
        db.createObjectStore(INOOS_STORE_NAME, { keyPath: 'name' });
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => {
      console.error('[INOOS Storage] Error abriendo IndexedDB:', request.error);
      resolve(null);
    };
  });
}

// Guardar archivo Excel en el almacenamiento local del navegador asociado al mes/año
async function saveFileToClientStorage(file, mes, ano) {
  try {
    const db = await openInoosDB();
    if (!db) return;
    const tx = db.transaction(INOOS_STORE_NAME, 'readwrite');
    const store = tx.objectStore(INOOS_STORE_NAME);

    const buffer = await file.arrayBuffer();
    const monthKey = (mes && ano) ? `${ano}_${mes.toLowerCase()}` : null;

    const item = {
      name: file.name,
      mes: mes || null,
      ano: ano ? parseInt(ano) : null,
      monthKey: monthKey,
      size: file.size,
      lastModified: file.lastModified,
      savedAt: new Date().toISOString(),
      buffer: buffer
    };

    store.put(item);
    await new Promise((resolve, reject) => {
      tx.oncomplete = resolve;
      tx.onerror = reject;
    });

    localStorage.setItem('inoos_last_active_filename', file.name);
    if (monthKey) localStorage.setItem('inoos_last_active_month_key', monthKey);
    console.log(`[INOOS Storage] Base de ${mes || ''} ${ano || ''} (${file.name}) guardada exitosamente en el navegador.`);
  } catch (err) {
    console.warn('[INOOS Storage] Error guardando archivo en IndexedDB:', err);
  }
}

// Obtener un archivo por nombre desde IndexedDB
async function getFileFromClientStorage(name) {
  try {
    const db = await openInoosDB();
    if (!db) return null;
    const tx = db.transaction(INOOS_STORE_NAME, 'readonly');
    const store = tx.objectStore(INOOS_STORE_NAME);
    const req = store.get(name);
    return await new Promise((resolve) => {
      req.onsuccess = () => resolve(req.result || null);
      req.onerror = () => resolve(null);
    });
  } catch (err) {
    console.warn('[INOOS Storage] Error leyendo de IndexedDB:', err);
    return null;
  }
}

// Obtener todos los archivos guardados localmente
async function getAllFilesFromClientStorage() {
  try {
    const db = await openInoosDB();
    if (!db) return [];
    const tx = db.transaction(INOOS_STORE_NAME, 'readonly');
    const store = tx.objectStore(INOOS_STORE_NAME);
    const req = store.getAll();
    return await new Promise((resolve) => {
      req.onsuccess = () => resolve(req.result || []);
      req.onerror = () => resolve([]);
    });
  } catch (err) {
    return [];
  }
}

// Auto-restaurar archivo al servidor enviándolo a /api/upload
async function restoreFileToServer(item, onProgress) {
  if (!item || !item.buffer) return null;
  try {
    const blob = new Blob([item.buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const file = new File([blob], item.name, {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      lastModified: item.lastModified || Date.now()
    });

    const formData = new FormData();
    formData.append('file', file);
    if (item.mes) formData.append('mes', item.mes);
    if (item.ano) formData.append('ano', item.ano.toString());

    if (onProgress) onProgress(`Restaurando "${item.name}" (${item.mes || ''} ${item.ano || ''}) en el servidor...`);
    const res = await fetch('/api/upload', {
      method: 'POST',
      body: formData
    });
    return await res.json();
  } catch (err) {
    console.error('[INOOS Storage] Error restaurando base al servidor:', err);
    return null;
  }
}

// Eliminar un archivo del almacenamiento del cliente si el usuario solicita modificar/borrar
async function removeFileFromClientStorage(name) {
  try {
    const db = await openInoosDB();
    if (!db) return;
    const tx = db.transaction(INOOS_STORE_NAME, 'readwrite');
    const store = tx.objectStore(INOOS_STORE_NAME);
    store.delete(name);
    await new Promise((resolve) => {
      tx.oncomplete = resolve;
      tx.onerror = resolve;
    });
    console.log(`[INOOS Storage] Archivo ${name} eliminado del almacenamiento local.`);
  } catch (err) {
    console.warn('[INOOS Storage] Error eliminando archivo:', err);
  }
}
