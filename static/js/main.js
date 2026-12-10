document.addEventListener('DOMContentLoaded', () => {
  const dropZone = document.getElementById('drop-zone');
  const fileInput = document.getElementById('file-input');
  const fileDisplayName = document.getElementById('file-display-name');
  const selectActiveFile = document.getElementById('select-active-file');
  const filesBadge = document.getElementById('files-badge');
  const selectMes = document.getElementById('select-mes');
  const inputAno = document.getElementById('input-ano');
  const lastUpdate = document.getElementById('last-update');
  const btnGenerate = document.getElementById('btn-generate');
  const btnDownload = document.getElementById('btn-download');
  const btnVerify = document.getElementById('btn-verify');
  const terminal = document.getElementById('terminal-console');
  const progressContainer = document.getElementById('progress-container');
  const progressFill = document.getElementById('progress-fill');

  let currentExcelPath = null;
  let currentPeriodKey = null;
  let lastGeneratedFilename = null;
  let monthlyRegistry = {};
  let cloudSnapshots = {};
  let lastTotalRegistros = 0;

  const reportHistoryList = document.getElementById('report-history-list');
  const reportHistoryBadge = document.getElementById('report-history-badge');

  // Referencias a los elementos dinámicos de gestión mensual
  const monthStatusCard = document.getElementById('month-status-card');
  const monthCardBadgeStatus = document.getElementById('month-card-badge-status');
  const monthCardTitle = document.getElementById('month-card-title');
  const monthRecordsBadge = document.getElementById('month-records-badge');
  const monthFilenameText = document.getElementById('month-filename-text');
  const monthActionsBar = document.getElementById('month-actions-bar');
  const btnModifyBase = document.getElementById('btn-modify-base');
  const btnDeleteBase = document.getElementById('btn-delete-base');
  const fileDisplayDesc = document.getElementById('file-display-desc');

  function logTerminal(message, type = 'info') {
    const line = document.createElement('div');
    line.className = `term-line ${type}`;
    const timestamp = new Date().toLocaleTimeString();
    line.textContent = `[${timestamp}] ${message}`;
    terminal.appendChild(line);
    terminal.scrollTop = terminal.scrollHeight;
  }

  // 0. Manejo de Tema (Claro / Oscuro) - Predeterminado Claro
  function initThemeToggle() {
    const themeBtn = document.getElementById('theme-toggle-btn');
    const themeIcon = document.getElementById('theme-icon');
    const themeLabel = document.getElementById('theme-label');

    function applyTheme(theme) {
      document.documentElement.setAttribute('data-theme', theme);
      localStorage.setItem('inoos-theme', theme);
      const isDark = theme === 'dark';
      if (themeIcon) themeIcon.className = isDark ? 'fa-solid fa-sun' : 'fa-solid fa-moon';
      if (themeLabel) themeLabel.textContent = isDark ? 'Modo Claro' : 'Modo Oscuro';
    }

    const currentTheme = localStorage.getItem('inoos-theme') || 'light';
    applyTheme(currentTheme);

    if (themeBtn) {
      themeBtn.addEventListener('click', () => {
        const nextTheme = document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
        applyTheme(nextTheme);
      });
    }
  }
  initThemeToggle();

  // Renderizar KPIs desde un objeto de métricas (servidor o snapshot de Firestore)
  function renderKPIsData(data) {
    if (!data) return;
    if (lastUpdate && data.corte_display) lastUpdate.textContent = data.corte_display;
    lastTotalRegistros = Number(data.total_registros) || 0;

    const elTotal = document.getElementById('kpi-total');
    const elPrio = document.getElementById('kpi-priorizados');
    const elNoPrio = document.getElementById('kpi-no-priorizados');

    if (elTotal) elTotal.textContent = Number(data.total_registros || 0).toLocaleString();
    if (elPrio && data.prioridad_distribucion) {
      elPrio.textContent = Number(data.prioridad_distribucion['Priorizados'] || 0).toLocaleString();
    }
    if (elNoPrio && data.prioridad_distribucion) {
      elNoPrio.textContent = Number(data.prioridad_distribucion['No Priorizados'] || 0).toLocaleString();
    }

    const tbody = document.getElementById('table-eps-body');
    if (tbody) {
      tbody.innerHTML = '';
      const total = data.total_registros || 1;
      for (const [eps, count] of Object.entries(data.eps_distribucion || {})) {
        const pob = (data.poblaciones && data.poblaciones[eps]) || 0;
        const tasa = pob > 0 ? ((count / pob) * 100000).toFixed(1) : '-';
        const pct = ((count / total) * 100).toFixed(1);

        const tr = document.createElement('tr');
        tr.innerHTML = `
          <td><span class="badge-eps">${eps}</span></td>
          <td><strong>${Number(count).toLocaleString()}</strong></td>
          <td>${pob > 0 ? Number(pob).toLocaleString() : 'N/A'}</td>
          <td>${tasa !== '-' ? `${tasa} x 100k` : 'N/A'}</td>
          <td>${pct}%</td>
        `;
        tbody.appendChild(tr);
      }
    }

    const topList = document.getElementById('top-cancers-list');
    if (topList) {
      topList.innerHTML = '';
      const colors = ['#34D399', '#60A5FA', '#F472B6', '#FBBF24', '#A78BFA'];
      let colorIdx = 0;
      for (const [cancer, count] of Object.entries(data.top_tumores || {})) {
        const item = document.createElement('div');
        item.style = 'background: rgba(255,255,255,0.03); padding: 10px 14px; border-radius: var(--radius-md); border: 1px solid var(--card-border); display: flex; justify-content: space-between; align-items: center;';
        item.innerHTML = `
          <span style="font-size: 0.85rem; max-width: 200px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;" title="${cancer}">${cancer}</span>
          <strong style="color: ${colors[colorIdx % colors.length]};">${Number(count).toLocaleString()} casos</strong>
        `;
        topList.appendChild(item);
        colorIdx++;
      }
    }
  }

  // Cargar y renderizar historial de informes PPTX desde Firestore
  async function loadCloudReportHistory() {
    if (!reportHistoryList) return;
    if (!window.InoosCloud || !window.InoosCloud.isAuthenticated()) {
      if (reportHistoryBadge) reportHistoryBadge.textContent = 'Sin sesión';
      reportHistoryList.innerHTML = `
        <div class="report-history-empty">
          <i class="fa-brands fa-google"></i> Conecta tu cuenta de Google arriba para guardar y consultar tu historial privado de informes PPTX en Firestore.
        </div>
      `;
      return;
    }

    try {
      const history = await window.InoosCloud.loadReportHistory();
      if (reportHistoryBadge) {
        reportHistoryBadge.textContent = `${history.length} informe${history.length !== 1 ? 's' : ''}`;
      }
      if (!history.length) {
        reportHistoryList.innerHTML = `
          <div class="report-history-empty">
            <i class="fa-solid fa-file-powerpoint"></i> Aún no has generado informes con tu cuenta conectada. Cada PPTX generado aparecerá aquí automáticamente.
          </div>
        `;
        return;
      }

      reportHistoryList.innerHTML = '';
      history.forEach((rep) => {
        const row = document.createElement('div');
        row.className = 'report-history-item';
        const fechaStr = rep.createdAtMs
          ? new Date(rep.createdAtMs).toLocaleString('es-CO', { dateStyle: 'short', timeStyle: 'short' })
          : '';
        row.innerHTML = `
          <div class="report-history-meta">
            <div class="report-history-title" title="${rep.outputFilename}">
              <i class="fa-solid fa-file-powerpoint" style="color: var(--accent); margin-right: 6px;"></i>
              ${rep.outputFilename}
            </div>
            <div class="report-history-sub">
              ${rep.mes} ${rep.ano} · ${Number(rep.totalRegistros || 0).toLocaleString()} pac. · ${rep.slidesCount} slides · ${rep.fileSizeMb} MB${fechaStr ? ' · ' + fechaStr : ''}
            </div>
          </div>
          <button type="button" class="report-history-delete" data-report-id="${rep.id}" title="Eliminar del historial">
            <i class="fa-solid fa-trash-can"></i>
          </button>
        `;
        const delBtn = row.querySelector('.report-history-delete');
        if (delBtn) {
          delBtn.addEventListener('click', async () => {
            try {
              await window.InoosCloud.deleteReportHistory(rep.id);
              logTerminal(`[NUBE] Registro de informe eliminado del historial.`, 'info');
              await loadCloudReportHistory();
            } catch (err) {
              logTerminal(`Error eliminando registro en Firestore: ${err.message}`, 'error');
            }
          });
        }
        reportHistoryList.appendChild(row);
      });
    } catch (err) {
      logTerminal(`[NUBE] Error consultando historial en Firestore: ${err.message}`, 'error');
    }
  }

  // Función para actualizar la tarjeta de estado del mes seleccionado
  function updateMonthCard(mes, ano) {
    if (!monthStatusCard) return;
    if (dropZone) dropZone.classList.remove('upload-error');
    const safeMes = mes || (selectMes ? selectMes.value : 'Octubre');
    const safeAno = ano || (inputAno ? parseInt(inputAno.value, 10) || 2026 : 2026);
    const key = `${safeAno}_${safeMes.toLowerCase()}`;
    currentPeriodKey = key;
    const base = monthlyRegistry[key];
    const cloudSnap = cloudSnapshots[key];

    if (monthCardTitle) monthCardTitle.textContent = `${safeMes} ${safeAno}`;

    if (base && base.filepath) {
      monthStatusCard.className = 'month-status-card loaded';
      if (monthCardBadgeStatus) {
        const cloudTag = cloudSnap ? ' <span style="font-size:0.72rem;opacity:0.85;">(☁️ Nube)</span>' : '';
        monthCardBadgeStatus.innerHTML = `<i class="fa-solid fa-circle-check"></i> Base registrada para <span id="month-card-title">${safeMes} ${safeAno}</span>${cloudTag}`;
        monthCardBadgeStatus.style.color = '#10B981';
      }
      if (monthRecordsBadge) {
        monthRecordsBadge.style.display = 'inline-block';
        monthRecordsBadge.textContent = base.total_registros ? `${Number(base.total_registros).toLocaleString()} pacientes` : 'Cargada';
      }
      if (monthFilenameText) monthFilenameText.textContent = base.filename;
      if (monthActionsBar) monthActionsBar.style.display = 'flex';
      if (fileDisplayName) fileDisplayName.textContent = base.filename;
      if (fileDisplayDesc) fileDisplayDesc.textContent = `Para modificar o reemplazar la base de ${safeMes} ${safeAno}, arrastra un nuevo archivo o haz clic en examinar.`;
      currentExcelPath = base.filepath;
    } else if (cloudSnap) {
      monthStatusCard.className = 'month-status-card loaded';
      if (monthCardBadgeStatus) {
        monthCardBadgeStatus.innerHTML = `<i class="fa-solid fa-cloud"></i> Snapshot en la nube para <span id="month-card-title">${safeMes} ${safeAno}</span>`;
        monthCardBadgeStatus.style.color = '#2E8B83';
      }
      if (monthRecordsBadge) {
        monthRecordsBadge.style.display = 'inline-block';
        monthRecordsBadge.textContent = cloudSnap.totalRegistros
          ? `${Number(cloudSnap.totalRegistros).toLocaleString()} pacientes`
          : 'En la nube';
      }
      if (monthFilenameText) monthFilenameText.textContent = `${cloudSnap.filename} (solo lectura desde Firestore)`;
      if (monthActionsBar) monthActionsBar.style.display = 'flex';
      if (fileDisplayName) fileDisplayName.textContent = `Adjuntar Excel de ${safeMes} ${safeAno} para emitir PPTX`;
      if (fileDisplayDesc) fileDisplayDesc.textContent = `Métricas y tablero ya cargados desde Firestore. Adjunta el Excel si deseas regenerar el PPTX.`;
      currentExcelPath = null;
    } else {
      monthStatusCard.className = 'month-status-card empty';
      if (monthCardBadgeStatus) {
        monthCardBadgeStatus.innerHTML = `<i class="fa-solid fa-circle-info"></i> No hay base registrada para <span id="month-card-title">${safeMes} ${safeAno}</span>`;
        monthCardBadgeStatus.style.color = '#F59E0B';
      }
      if (monthRecordsBadge) monthRecordsBadge.style.display = 'none';
      if (monthFilenameText) monthFilenameText.textContent = `Sin archivo registrado aún para este periodo`;
      if (monthActionsBar) monthActionsBar.style.display = 'none';
      if (fileDisplayName) fileDisplayName.textContent = `Cargar base para ${safeMes} ${safeAno}`;
      if (fileDisplayDesc) fileDisplayDesc.textContent = `Arrastra el archivo Excel (.xlsx) de ${safeMes} ${safeAno} o haz clic para examinar.`;
      currentExcelPath = null;
    }
  }

  // 1. Cargar lista de archivos y catálogo mensual (Servidor + IndexedDB + Firestore)
  async function loadAvailableFiles() {
    try {
      let res = await fetch('/api/files');
      let data = await res.json();

      // Si el servidor no tiene archivos tras reinicio, restaurar desde IndexedDB local
      if ((!data.files || data.files.length === 0) && typeof getAllFilesFromClientStorage === 'function') {
        const localFiles = await getAllFilesFromClientStorage();
        if (localFiles && localFiles.length > 0) {
          logTerminal(`Restaurando ${localFiles.length} base(s) previamente cargadas en este navegador...`, 'info');
          for (const item of localFiles) {
            await restoreFileToServer(item, (m) => logTerminal(m, 'info'));
          }
          res = await fetch('/api/files');
          data = await res.json();
          logTerminal(`[OK] Bases restauradas con éxito en el servidor.`, 'success');
        }
      }

      // Cargar snapshots mensuales desde Firestore si hay sesión Google activa
      cloudSnapshots = {};
      if (window.InoosCloud && window.InoosCloud.isAuthenticated()) {
        try {
          cloudSnapshots = await window.InoosCloud.loadMonthlySnapshots();
          const cloudCount = Object.keys(cloudSnapshots).length;
          if (cloudCount > 0) {
            logTerminal(`[NUBE] ${cloudCount} corte(s) mensual(es) sincronizado(s) desde Firestore.`, 'success');
          }
        } catch (err) {
          logTerminal(`[NUBE] Aviso consultando Firestore: ${err.message}`, 'warning');
        }
      }

      if (data.status === 'success') {
        monthlyRegistry = data.monthly_registry || {};

        // Construir catálogo unificado (servidor + snapshots solo en la nube)
        const combinedMap = new Map();
        (data.files || []).forEach((f) => {
          const k = f.key || `${f.ano}_${String(f.mes || '').toLowerCase()}`;
          combinedMap.set(k, { ...f, key: k, inCloud: Boolean(cloudSnapshots[k]), cloudOnly: false });
        });
        Object.entries(cloudSnapshots).forEach(([k, snap]) => {
          if (!combinedMap.has(k)) {
            combinedMap.set(k, {
              key: k,
              filename: snap.filename,
              filepath: `cloud:${k}`,
              mes: snap.mes,
              ano: snap.ano,
              total_registros: snap.totalRegistros || 0,
              inCloud: true,
              cloudOnly: true,
            });
          }
        });

        const combinedList = Array.from(combinedMap.values()).sort((a, b) => (b.ano || 0) - (a.ano || 0));

        if (selectActiveFile) {
          selectActiveFile.innerHTML = '';
          if (filesBadge) {
            filesBadge.textContent = `${combinedList.length} mes${combinedList.length !== 1 ? 'es' : ''} registrado${combinedList.length !== 1 ? 's' : ''}`;
          }

          if (combinedList.length === 0) {
            const emptyOpt = document.createElement('option');
            emptyOpt.value = '';
            emptyOpt.textContent = 'Sin cortes registrados aún';
            selectActiveFile.appendChild(emptyOpt);
          } else {
            combinedList.forEach((f) => {
              const opt = document.createElement('option');
              opt.value = f.filepath;
              opt.dataset.mes = f.mes;
              opt.dataset.ano = f.ano;
              opt.dataset.key = f.key;
              const regCount = f.total_registros ? ` (${Number(f.total_registros).toLocaleString()} pac.)` : '';
              const icon = f.inCloud ? '☁️' : '📅';
              opt.textContent = `${icon} ${f.mes} ${f.ano}: ${f.filename}${regCount}`;
              if (currentExcelPath && f.filepath === currentExcelPath) {
                opt.selected = true;
              }
              selectActiveFile.appendChild(opt);
            });
          }
        }

        const curMes = selectMes ? selectMes.value : (data.active ? data.active.mes : 'Octubre');
        const curAno = inputAno ? (parseInt(inputAno.value, 10) || 2026) : (data.active ? data.active.ano : 2026);
        const curKey = `${curAno}_${curMes.toLowerCase()}`;

        if (monthlyRegistry[curKey]) {
          currentExcelPath = monthlyRegistry[curKey].filepath;
          updateMonthCard(curMes, curAno);
        } else if (cloudSnapshots[curKey]) {
          currentExcelPath = null;
          updateMonthCard(curMes, curAno);
        } else if (data.active && data.active.filepath) {
          currentExcelPath = data.active.filepath;
          if (selectMes && data.active.mes) selectMes.value = data.active.mes;
          if (inputAno && data.active.ano) inputAno.value = data.active.ano;
          updateMonthCard(data.active.mes, data.active.ano);
        } else if (combinedList.length > 0) {
          const first = combinedList[0];
          if (selectMes && first.mes) selectMes.value = first.mes;
          if (inputAno && first.ano) inputAno.value = first.ano;
          currentExcelPath = first.cloudOnly ? null : first.filepath;
          updateMonthCard(first.mes, first.ano);
          if (selectActiveFile) selectActiveFile.value = first.filepath;
        } else {
          updateMonthCard(curMes, curAno);
        }
      }
      return data;
    } catch (err) {
      console.warn('No se pudo listar archivos:', err);
      return null;
    }
  }

  // Evento al cambiar Mes o Año en los selectores
  async function onPeriodChanged() {
    const mes = selectMes ? selectMes.value : 'Octubre';
    const ano = inputAno ? (parseInt(inputAno.value, 10) || 2026) : 2026;
    updateMonthCard(mes, ano);

    const key = `${ano}_${mes.toLowerCase()}`;
    const base = monthlyRegistry[key];
    const cloudSnap = cloudSnapshots[key];

    if (base && base.filepath) {
      logTerminal(`Periodo cambiado a: ${mes} ${ano}. Base: ${base.filename}`, 'info');
      currentExcelPath = base.filepath;
      localStorage.setItem('inoos_last_active_filename', base.filename);
      localStorage.setItem('inoos_last_active_month_key', key);
      if (window.InoosCloud && window.InoosCloud.isAuthenticated()) {
        window.InoosCloud.updateLastActivePeriod(key);
      }
      try {
        await fetch('/api/set_active_file', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ filepath: base.filepath, mes: mes, ano: ano })
        });
      } catch (e) {}
      await loadKPIs();
      if (selectActiveFile) selectActiveFile.value = base.filepath;
    } else if (cloudSnap && cloudSnap.kpisSummary) {
      logTerminal(`[NUBE] Mostrando snapshot guardado en Firestore para ${mes} ${ano} (${cloudSnap.filename}).`, 'success');
      currentExcelPath = null;
      localStorage.setItem('inoos_last_active_month_key', key);
      if (window.InoosCloud && window.InoosCloud.isAuthenticated()) {
        window.InoosCloud.updateLastActivePeriod(key);
      }
      renderKPIsData(cloudSnap.kpisSummary);
      if (selectActiveFile) selectActiveFile.value = `cloud:${key}`;
    } else {
      logTerminal(`No hay base registrada para ${mes} ${ano}. Arrastra o selecciona el archivo para este mes.`, 'warning');
      currentExcelPath = null;
      const elTotal = document.getElementById('kpi-total');
      const elPrio = document.getElementById('kpi-priorizados');
      const elNoPrio = document.getElementById('kpi-no-priorizados');
      if (elTotal) elTotal.textContent = '-';
      if (elPrio) elPrio.textContent = '-';
      if (elNoPrio) elNoPrio.textContent = '-';
      const tbody = document.getElementById('table-eps-body');
      if (tbody) tbody.innerHTML = '<tr><td colspan="5" style="text-align:center;color:var(--text-muted);padding:1rem;">Sin base cargada para este periodo</td></tr>';
      const topList = document.getElementById('top-cancers-list');
      if (topList) topList.innerHTML = '<div style="color:var(--text-muted);font-size:0.85rem;padding:0.5rem;">Sin neoplasias para mostrar</div>';
    }
  }

  if (selectMes) selectMes.addEventListener('change', onPeriodChanged);
  if (inputAno) inputAno.addEventListener('change', onPeriodChanged);

  // Botón Modificar / Reemplazar base del mes
  if (btnModifyBase) {
    btnModifyBase.addEventListener('click', (e) => {
      e.stopPropagation();
      logTerminal(`Modificando base de datos para ${selectMes ? selectMes.value : ''} ${inputAno ? inputAno.value : ''}. Selecciona el archivo nuevo...`, 'info');
      fileInput.click();
    });
  }

  // Botón Eliminar base del mes actual (Servidor + IndexedDB + Firestore)
  if (btnDeleteBase) {
    btnDeleteBase.addEventListener('click', async (e) => {
      e.stopPropagation();
      const mes = selectMes ? selectMes.value : '';
      const ano = inputAno ? inputAno.value : '';
      const key = `${ano}_${mes.toLowerCase()}`;

      logTerminal(`Eliminando base de ${mes} ${ano}...`, 'info');
      try {
        if (monthlyRegistry[key]) {
          const res = await fetch('/api/delete_monthly_base', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ mes: mes, ano: ano })
          });
          const data = await res.json();
          if (data.status === 'success') {
            logTerminal(`[OK] ${data.message}`, 'success');
          }
          const oldBase = monthlyRegistry[key];
          if (oldBase && typeof removeFileFromClientStorage === 'function') {
            await removeFileFromClientStorage(oldBase.filename);
          }
        }

        if (cloudSnapshots[key] && window.InoosCloud && window.InoosCloud.isAuthenticated()) {
          await window.InoosCloud.deleteMonthlySnapshot(key);
          logTerminal(`[NUBE] Snapshot de ${mes} ${ano} eliminado de Firestore.`, 'success');
        }

        await loadAvailableFiles();
        await onPeriodChanged();
      } catch (err) {
        logTerminal(`Error eliminando base: ${err.message}`, 'error');
      }
    });
  }

  // 2. Cargar y reflejar métricas en toda la pantalla principal (Servidor o Fallback Firestore)
  async function loadKPIs() {
    try {
      const mesVal = selectMes ? selectMes.value : 'Octubre';
      const anoVal = inputAno ? inputAno.value : '2026';
      const key = `${anoVal}_${mesVal.toLowerCase()}`;

      if (!currentExcelPath && cloudSnapshots[key] && cloudSnapshots[key].kpisSummary) {
        renderKPIsData(cloudSnapshots[key].kpisSummary);
        return cloudSnapshots[key].kpisSummary;
      }

      const excelParam = currentExcelPath ? `&excel=${encodeURIComponent(currentExcelPath)}` : '';
      const url = `/api/kpis?mes=${encodeURIComponent(mesVal)}&ano=${encodeURIComponent(anoVal)}${excelParam}`;

      const res = await fetch(url);
      if (!res.ok) {
        if (cloudSnapshots[key] && cloudSnapshots[key].kpisSummary) {
          renderKPIsData(cloudSnapshots[key].kpisSummary);
          return cloudSnapshots[key].kpisSummary;
        }
        return null;
      }

      const data = await res.json();
      if (data.status === 'success') {
        if (data.active_filename) {
          localStorage.setItem('inoos_last_active_filename', data.active_filename);
        }
        renderKPIsData(data);
        return data;
      }
      return null;
    } catch (err) {
      logTerminal(`Error de conexión al cargar métricas: ${err.message}`, 'error');
      return null;
    }
  }

  // 3. Subida de Archivo (asociado al mes correspondiente)
  async function uploadFile(file) {
    if (!file) return;

    const targetMes = selectMes ? selectMes.value : 'Octubre';
    const targetAno = inputAno ? inputAno.value : '2026';

    dropZone.classList.remove('upload-error');
    logTerminal(`Subiendo y analizando cohorte clínica para ${targetMes} ${targetAno}: ${file.name}...`, 'info');
    if (fileDisplayName) {
      fileDisplayName.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Procesando ${file.name}...`;
    }
    if (fileDisplayDesc) {
      fileDisplayDesc.textContent = `Validando hojas y columnas clínicas de ${file.name}...`;
    }
    dropZone.style.opacity = '0.7';
    dropZone.style.pointerEvents = 'none';

    const formData = new FormData();
    formData.append('file', file);
    formData.append('mes', targetMes);
    formData.append('ano', targetAno);

    try {
      const res = await fetch('/api/upload', {
        method: 'POST',
        body: formData
      });
      const rawText = await res.text();
      let data = null;
      try {
        data = rawText ? JSON.parse(rawText) : null;
      } catch {
        data = null;
      }

      if (res.ok && data && data.status === 'success') {
        // Respaldar en IndexedDB local únicamente después de validar exitosamente en servidor
        if (typeof saveFileToClientStorage === 'function') {
          try {
            await saveFileToClientStorage(file, data.detected_mes || targetMes, data.detected_ano || targetAno);
          } catch (e) {
            console.warn('Error guardando en IndexedDB:', e);
          }
        }

        currentExcelPath = data.filepath;
        localStorage.setItem('inoos_last_active_filename', data.filename);
        localStorage.setItem('inoos_last_active_filepath', data.filepath);
        if (fileDisplayName) fileDisplayName.textContent = data.filename;

        const sheetInfo = data.sheet_name ? ` | Hoja: "${data.sheet_name}" (fila ${data.header_row || 1})` : '';
        logTerminal(`[ÉXITO] Base de ${targetMes} ${targetAno} cargada e indexada: ${data.filename}`, 'success');
        logTerminal(`Total registros auditados: ${Number(data.total_registros).toLocaleString()} | Periodo: ${data.detected_mes} ${data.detected_ano}${sheetInfo}`, 'success');

        const kpisData = await loadKPIs();

        // Sincronizar snapshot completo en Firestore si el usuario inició sesión con Google
        if (window.InoosCloud && window.InoosCloud.isAuthenticated()) {
          try {
            logTerminal(`[NUBE] Guardando KPIs y tablero completo de ${data.detected_mes} ${data.detected_ano} en Firestore...`, 'info');
            const [filtersRes, dashRes] = await Promise.all([
              fetch(`/api/dashboard/filters?excel=${encodeURIComponent(data.filepath)}`),
              fetch('/api/dashboard/data', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ excel: data.filepath, filters: {} })
              })
            ]);
            const filtersPayload = filtersRes.ok ? await filtersRes.json() : {};
            const dashPayload = dashRes.ok ? await dashRes.json() : {};

            await window.InoosCloud.saveMonthlySnapshot({
              mes: data.detected_mes,
              ano: data.detected_ano,
              filename: data.filename,
              totalRegistros: data.total_registros,
              kpisSummary: kpisData || {},
              filterOptions: filtersPayload.options || {},
              dashboardMetrics: dashPayload || {}
            });
            logTerminal(`[NUBE] Corte ${data.detected_mes} ${data.detected_ano} sincronizado exitosamente en Firestore.`, 'success');
          } catch (cloudErr) {
            logTerminal(`[NUBE] No se pudo sincronizar con Firestore: ${cloudErr.message}`, 'warning');
          }
        }

        await loadAvailableFiles();
      } else {
        const fallbackHttpError =
          res.status === 413
            ? 'El archivo es demasiado grande para el límite del servidor.'
            : `El servidor respondió con código HTTP ${res.status} al procesar el archivo.`;
        const errorMsg = (data && data.error) ? data.error : fallbackHttpError;
        dropZone.classList.add('upload-error');
        if (fileDisplayName) fileDisplayName.textContent = 'Error al procesar archivo';
        if (fileDisplayDesc) fileDisplayDesc.textContent = errorMsg;
        logTerminal(`[ERROR] ${errorMsg}`, 'error');
      }
    } catch (err) {
      dropZone.classList.add('upload-error');
      if (fileDisplayName) fileDisplayName.textContent = 'Error de conexión';
      if (fileDisplayDesc) {
        fileDisplayDesc.textContent = `No se pudo comunicar con el servidor (${err.message}). Verifica tu conexión e intenta nuevamente.`;
      }
      logTerminal(`Error de red al subir archivo: ${err.message}`, 'error');
    } finally {
      dropZone.style.opacity = '1';
      dropZone.style.pointerEvents = 'auto';
      fileInput.value = '';
    }
  }

  // Eventos de Drag & Drop y Selección
  dropZone.addEventListener('click', () => fileInput.click());

  dropZone.addEventListener('dragover', (e) => {
    e.preventDefault();
    dropZone.classList.add('dragover');
  });

  dropZone.addEventListener('dragleave', () => {
    dropZone.classList.remove('dragover');
  });

  dropZone.addEventListener('drop', (e) => {
    e.preventDefault();
    dropZone.classList.remove('dragover');
    if (e.dataTransfer.files.length > 0) {
      uploadFile(e.dataTransfer.files[0]);
    }
  });

  fileInput.addEventListener('change', () => {
    if (fileInput.files.length > 0) {
      uploadFile(fileInput.files[0]);
    }
  });

  // Selector de bases disponibles ya cargadas (servidor o Firestore)
  if (selectActiveFile) {
    selectActiveFile.addEventListener('change', async () => {
      const selectedPath = selectActiveFile.value;
      if (!selectedPath) return;

      const selectedOpt = selectActiveFile.options[selectActiveFile.selectedIndex];
      const optMes = selectedOpt?.dataset?.mes;
      const optAno = selectedOpt?.dataset?.ano;
      const optKey = selectedOpt?.dataset?.key;

      if (selectedPath.startsWith('cloud:')) {
        const key = optKey || selectedPath.replace('cloud:', '');
        const snap = cloudSnapshots[key];
        if (snap) {
          currentExcelPath = null;
          if (selectMes && snap.mes) selectMes.value = snap.mes;
          if (inputAno && snap.ano) inputAno.value = snap.ano;
          updateMonthCard(snap.mes, snap.ano);
          renderKPIsData(snap.kpisSummary);
          logTerminal(`[NUBE] Visualizando corte guardado en Firestore: ${snap.mes} ${snap.ano} (${snap.filename}).`, 'success');
        }
        return;
      }

      logTerminal(`Cambiando base activa a: ${selectedOpt ? selectedOpt.text : selectedPath}...`, 'info');
      try {
        const res = await fetch('/api/set_active_file', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ filepath: selectedPath, mes: optMes, ano: optAno })
        });
        const data = await res.json();
        if (data.status === 'success') {
          currentExcelPath = data.active.filepath;
          if (fileDisplayName) fileDisplayName.textContent = data.active.filename;
          if (selectMes && data.active.mes) selectMes.value = data.active.mes;
          if (inputAno && data.active.ano) inputAno.value = data.active.ano;
          updateMonthCard(data.active.mes, data.active.ano);

          logTerminal(`[OK] Base activa establecida: ${data.active.filename} (${data.total_registros} registros)`, 'success');
          await loadKPIs();
        } else {
          logTerminal(`[ERROR] ${data.error}`, 'error');
        }
      } catch (err) {
        logTerminal(`Error al cambiar base activa: ${err.message}`, 'error');
      }
    });
  }

  // 4. Generar Informe PPTX
  btnGenerate.addEventListener('click', async () => {
    const mes = selectMes.value;
    const ano = inputAno.value;

    btnGenerate.disabled = true;
    btnGenerate.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Generando 115 láminas (${mes} ${ano})...`;
    progressContainer.style.display = 'block';
    progressFill.style.width = '15%';

    logTerminal(`Iniciando generación de informe para ${mes} ${ano}...`, 'info');
    logTerminal(`Base fuente: ${currentExcelPath}`, 'info');

    const t1 = setTimeout(() => { progressFill.style.width = '45%'; }, 800);
    const t2 = setTimeout(() => { progressFill.style.width = '75%'; }, 2000);

    try {
      const res = await fetch('/api/generate', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          mes: mes,
          ano: parseInt(ano),
          excel_path: currentExcelPath
        })
      });

      clearTimeout(t1);
      clearTimeout(t2);
      const data = await res.json();
      progressFill.style.width = '100%';

      if (data.status === 'success') {
        lastGeneratedFilename = data.output_filename;
        logTerminal(`[ÉXITO] ${data.message}`, 'success');
        logTerminal(`Archivo: ${data.output_filename} | ${data.file_size_mb} MB | ${data.slides_count} slides en ${data.duration_seconds}s`, 'success');
        
        btnDownload.style.display = 'inline-flex';
        btnDownload.innerHTML = `<i class="fa-solid fa-download"></i> Descargar ${data.output_filename}`;

        // Guardar registro del informe en Firestore si el usuario inició sesión
        if (window.InoosCloud && window.InoosCloud.isAuthenticated()) {
          try {
            const key = `${ano}_${mes.toLowerCase()}`;
            const sourceName =
              (monthlyRegistry[key] && monthlyRegistry[key].filename) ||
              (fileDisplayName ? fileDisplayName.textContent : 'base_oncologica.xlsx');
            await window.InoosCloud.addReportHistory({
              mes,
              ano: parseInt(ano, 10) || 2026,
              outputFilename: data.output_filename,
              sourceFilename: sourceName,
              slidesCount: data.slides_count,
              fileSizeMb: data.file_size_mb,
              durationSeconds: data.duration_seconds,
              totalRegistros: lastTotalRegistros || (monthlyRegistry[key]?.total_registros ?? 0)
            });
            logTerminal(`[NUBE] Informe registrado en el historial privado de Firestore.`, 'success');
            await loadCloudReportHistory();
          } catch (cloudErr) {
            logTerminal(`[NUBE] No se pudo guardar el historial en Firestore: ${cloudErr.message}`, 'warning');
          }
        }
      } else {
        logTerminal(`[FALLO] ${data.error}`, 'error');
      }
    } catch (err) {
      logTerminal(`Error de conexión al generar: ${err.message}`, 'error');
    } finally {
      btnGenerate.disabled = false;
      btnGenerate.innerHTML = `<i class="fa-solid fa-bolt"></i> Generar Informe PPTX`;
      setTimeout(() => { progressContainer.style.display = 'none'; }, 2500);
    }
  });

  // 5. Descargar Informe PPTX
  btnDownload.addEventListener('click', () => {
    if (lastGeneratedFilename) {
      window.location.href = `/api/download/${encodeURIComponent(lastGeneratedFilename)}`;
    }
  });

  // 6. Ejecutar Auditoría
  btnVerify.addEventListener('click', async () => {
    btnVerify.disabled = true;
    btnVerify.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Auditando concordancia clínica...`;
    logTerminal(`Ejecutando suite de validación clínica de concordancia...`, 'info');

    try {
      const res = await fetch('/api/test');
      const data = await res.json();
      if (data.status === 'success') {
        logTerminal(`[AUDITORÍA COMPLETADA]`, 'success');
        logTerminal(`Puntos Evaluados: ${data.total_pruebas} | Coincidentes: ${data.exitosas} (${data.porcentaje_concordancia}%)`, 'success');
        logTerminal(`Discrepancias marginales: ${data.discrepancias}`, 'warning');
      } else {
        logTerminal(`Error en auditoría: ${data.error}`, 'error');
      }
    } catch (err) {
      logTerminal(`Error al ejecutar auditoría: ${err.message}`, 'error');
    } finally {
      btnVerify.disabled = false;
      btnVerify.innerHTML = `<i class="fa-solid fa-stethoscope"></i> Ejecutar Auditoría de Concordancia`;
    }
  });

  // Inicialización secuencial y segura (esperando Firebase Auth Gate si existe)
  async function init() {
    if (window.InoosCloud && typeof window.InoosCloud.waitForAuthReady === 'function') {
      await window.InoosCloud.waitForAuthReady();
    }
    await loadAvailableFiles();
    await loadKPIs();
    await loadCloudReportHistory();
  }

  window.addEventListener('inoos-auth-changed', async () => {
    await loadAvailableFiles();
    await loadKPIs();
    await loadCloudReportHistory();
  });

  init();
});
