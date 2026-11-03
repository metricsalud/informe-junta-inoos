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
  let lastGeneratedFilename = null;
  let monthlyRegistry = {};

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

  // Función para actualizar la tarjeta de estado del mes seleccionado
  function updateMonthCard(mes, ano) {
    if (!monthStatusCard) return;
    const key = `${ano}_${mes.toLowerCase()}`;
    const base = monthlyRegistry[key];

    if (monthCardTitle) monthCardTitle.textContent = `${mes} ${ano}`;

    if (base && base.filepath) {
      monthStatusCard.className = 'month-status-card loaded';
      if (monthCardBadgeStatus) {
        monthCardBadgeStatus.innerHTML = `<i class="fa-solid fa-circle-check"></i> Base registrada para <span id="month-card-title">${mes} ${ano}</span>`;
        monthCardBadgeStatus.style.color = '#10B981';
      }
      if (monthRecordsBadge) {
        monthRecordsBadge.style.display = 'inline-block';
        monthRecordsBadge.textContent = base.total_registros ? `${Number(base.total_registros).toLocaleString()} pacientes` : 'Cargada';
      }
      if (monthFilenameText) monthFilenameText.textContent = base.filename;
      if (monthActionsBar) monthActionsBar.style.display = 'flex';
      if (fileDisplayName) fileDisplayName.textContent = base.filename;
      if (fileDisplayDesc) fileDisplayDesc.textContent = `Para modificar o reemplazar la base de ${mes} ${ano}, arrastra un nuevo archivo o haz clic en examinar.`;
      currentExcelPath = base.filepath;
    } else {
      monthStatusCard.className = 'month-status-card empty';
      if (monthCardBadgeStatus) {
        monthCardBadgeStatus.innerHTML = `<i class="fa-solid fa-circle-info"></i> No hay base registrada para <span id="month-card-title">${mes} ${ano}</span>`;
        monthCardBadgeStatus.style.color = '#F59E0B';
      }
      if (monthRecordsBadge) monthRecordsBadge.style.display = 'none';
      if (monthFilenameText) monthFilenameText.textContent = `Sin archivo registrado aún para este periodo`;
      if (monthActionsBar) monthActionsBar.style.display = 'none';
      if (fileDisplayName) fileDisplayName.textContent = `Cargar base para ${mes} ${ano}`;
      if (fileDisplayDesc) fileDisplayDesc.textContent = `Arrastra el archivo Excel (.xlsx) de ${mes} ${ano} o haz clic para examinar.`;
      currentExcelPath = null;
    }
  }

  // 1. Cargar lista de archivos y catálogo mensual (con auto-restauración desde IndexedDB)
  async function loadAvailableFiles() {
    try {
      let res = await fetch('/api/files');
      let data = await res.json();
      
      // Si el servidor no tiene archivos (p. ej. tras reinicio en Render),
      // restaurar todas las bases guardadas en el IndexedDB del navegador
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

      if (data.status === 'success') {
        monthlyRegistry = data.monthly_registry || {};

        if (selectActiveFile) {
          selectActiveFile.innerHTML = '';
          if (filesBadge) {
            filesBadge.textContent = `${data.files.length} mes${data.files.length !== 1 ? 'es' : ''} registrado${data.files.length !== 1 ? 's' : ''}`;
          }

          data.files.forEach(f => {
            const opt = document.createElement('option');
            opt.value = f.filepath;
            opt.dataset.mes = f.mes;
            opt.dataset.ano = f.ano;
            const regCount = f.total_registros ? ` (${Number(f.total_registros).toLocaleString()} pac.)` : '';
            opt.textContent = `📅 ${f.mes} ${f.ano}: ${f.filename}${regCount}`;
            if (currentExcelPath && f.filepath === currentExcelPath) {
              opt.selected = true;
            }
            selectActiveFile.appendChild(opt);
          });
        }

        // Determinar qué mes y archivo activar
        const curMes = selectMes ? selectMes.value : (data.active ? data.active.mes : 'Octubre');
        const curAno = inputAno ? (parseInt(inputAno.value) || 2026) : (data.active ? data.active.ano : 2026);
        const curKey = `${curAno}_${curMes.toLowerCase()}`;

        if (monthlyRegistry[curKey]) {
          const item = monthlyRegistry[curKey];
          currentExcelPath = item.filepath;
          updateMonthCard(curMes, curAno);
        } else if (data.active && data.active.filepath) {
          currentExcelPath = data.active.filepath;
          if (selectMes && data.active.mes) selectMes.value = data.active.mes;
          if (inputAno && data.active.ano) inputAno.value = data.active.ano;
          updateMonthCard(data.active.mes, data.active.ano);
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
    const ano = inputAno ? (parseInt(inputAno.value) || 2026) : 2026;
    updateMonthCard(mes, ano);

    const key = `${ano}_${mes.toLowerCase()}`;
    const base = monthlyRegistry[key];
    if (base && base.filepath) {
      logTerminal(`Periodo cambiado a: ${mes} ${ano}. Base: ${base.filename}`, 'info');
      currentExcelPath = base.filepath;
      localStorage.setItem('inoos_last_active_filename', base.filename);
      localStorage.setItem('inoos_last_active_month_key', key);
      try {
        await fetch('/api/set_active_file', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ filepath: base.filepath, mes: mes, ano: ano })
        });
      } catch (e) {}
      await loadKPIs();
      if (selectActiveFile) selectActiveFile.value = base.filepath;
    } else {
      logTerminal(`No hay base registrada para ${mes} ${ano}. Arrastra o selecciona el archivo para este mes.`, 'warning');
      currentExcelPath = null;
      // Limpiar tarjetas de KPI para reflejar que no hay base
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

  // Botón Eliminar base del mes actual
  if (btnDeleteBase) {
    btnDeleteBase.addEventListener('click', async (e) => {
      e.stopPropagation();
      const mes = selectMes ? selectMes.value : '';
      const ano = inputAno ? inputAno.value : '';
      if (!confirm(`¿Estás seguro de eliminar la base de datos de ${mes} ${ano}?`)) return;

      logTerminal(`Eliminando base de ${mes} ${ano}...`, 'info');
      try {
        const res = await fetch('/api/delete_monthly_base', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ mes: mes, ano: ano })
        });
        const data = await res.json();
        if (data.status === 'success') {
          logTerminal(`[OK] ${data.message}`, 'success');
          // Eliminar también de IndexedDB
          const key = `${ano}_${mes.toLowerCase()}`;
          const oldBase = monthlyRegistry[key];
          if (oldBase && typeof removeFileFromClientStorage === 'function') {
            await removeFileFromClientStorage(oldBase.filename);
          }
          await loadAvailableFiles();
          await onPeriodChanged();
        } else {
          logTerminal(`[ERROR] ${data.error}`, 'error');
        }
      } catch (err) {
        logTerminal(`Error eliminando base: ${err.message}`, 'error');
      }
    });
  }

  // 2. Cargar y reflejar métricas en toda la pantalla principal
  async function loadKPIs() {
    try {
      const mesVal = selectMes ? selectMes.value : 'Octubre';
      const anoVal = inputAno ? inputAno.value : '2026';
      const excelParam = currentExcelPath ? `&excel=${encodeURIComponent(currentExcelPath)}` : '';
      const url = `/api/kpis?mes=${encodeURIComponent(mesVal)}&ano=${encodeURIComponent(anoVal)}${excelParam}`;
      
      const res = await fetch(url);
      const data = await res.json();
      
      if (data.status === 'success') {
        if (data.active_filename) {
          localStorage.setItem('inoos_last_active_filename', data.active_filename);
        }
        if (lastUpdate) lastUpdate.textContent = data.corte_display;

        // Actualizar tarjetas de KPI
        const elTotal = document.getElementById('kpi-total');
        const elPrio = document.getElementById('kpi-priorizados');
        const elNoPrio = document.getElementById('kpi-no-priorizados');

        if (elTotal) elTotal.textContent = Number(data.total_registros).toLocaleString();
        if (elPrio) elPrio.textContent = Number(data.prioridad_distribucion['Priorizados']).toLocaleString();
        if (elNoPrio) elNoPrio.textContent = Number(data.prioridad_distribucion['No Priorizados']).toLocaleString();

        // Actualizar tabla de Aseguradoras (EPS)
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

        // Actualizar Top 5 Neoplasias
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
    } catch (err) {
      logTerminal(`Error de conexión al cargar métricas: ${err.message}`, 'error');
    }
  }

  // 3. Subida de Archivo (asociado al mes correspondiente)
  async function uploadFile(file) {
    if (!file) return;

    const targetMes = selectMes ? selectMes.value : 'Octubre';
    const targetAno = inputAno ? inputAno.value : '2026';

    // Guardar inmediatamente en IndexedDB del navegador con mes y año para persistencia
    if (typeof saveFileToClientStorage === 'function') {
      try {
        await saveFileToClientStorage(file, targetMes, targetAno);
      } catch (e) {
        console.warn('Error guardando en IndexedDB:', e);
      }
    }
    
    logTerminal(`Subiendo y analizando cohorte clínica para ${targetMes} ${targetAno}: ${file.name}...`, 'info');
    if (fileDisplayName) {
      fileDisplayName.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Procesando ${file.name}...`;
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
      const data = await res.json();
      
      if (data.status === 'success') {
        currentExcelPath = data.filepath;
        localStorage.setItem('inoos_last_active_filename', data.filename);
        localStorage.setItem('inoos_last_active_filepath', data.filepath);
        if (fileDisplayName) fileDisplayName.textContent = data.filename;
        
        logTerminal(`[ÉXITO] Base de ${targetMes} ${targetAno} cargada e indexada: ${data.filename}`, 'success');
        logTerminal(`Total registros auditados: ${Number(data.total_registros).toLocaleString()} | Periodo: ${data.detected_mes} ${data.detected_ano}`, 'success');
        
        await loadAvailableFiles();
        await loadKPIs();
      } else {
        if (fileDisplayName) fileDisplayName.textContent = "Error al procesar archivo";
        logTerminal(`[ERROR] ${data.error}`, 'error');
      }
    } catch (err) {
      if (fileDisplayName) fileDisplayName.textContent = "Error de conexión";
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

  // Selector de bases disponibles ya cargadas
  if (selectActiveFile) {
    selectActiveFile.addEventListener('change', async () => {
      const selectedPath = selectActiveFile.value;
      if (!selectedPath) return;
      
      logTerminal(`Cambiando base activa a: ${selectActiveFile.options[selectActiveFile.selectedIndex].text}...`, 'info');
      try {
        const res = await fetch('/api/set_active_file', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ filepath: selectedPath })
        });
        const data = await res.json();
        if (data.status === 'success') {
          currentExcelPath = data.active.filepath;
          if (fileDisplayName) fileDisplayName.textContent = data.active.filename;
          if (selectMes && data.active.mes) selectMes.value = data.active.mes;
          if (inputAno && data.active.ano) inputAno.value = data.active.ano;
          updateMonthCard();
          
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

  // Inicialización secuencial y segura de la pantalla al cargar
  async function init() {
    await loadAvailableFiles();
    await loadKPIs();
  }
  init();
});
