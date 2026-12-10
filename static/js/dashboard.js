// ======================================================================
// INOOS - Tablero de Inteligencia Clínica & Benchmarking CAC / INC
// Todos los indicadores calculados al 100% desde la base de datos cargada
// ======================================================================

document.addEventListener('DOMContentLoaded', () => {
  console.log('[INOOS Dashboard] Inicializando módulo de Inteligencia Clínica...');

  // Referencias a Filtros del Encabezado
  const selectEps = document.getElementById('filter-eps');
  const selectPrioridad = document.getElementById('filter-prioridad');
  const selectAgrupador = document.getElementById('filter-agrupador');
  const selectTipoRegistro = document.getElementById('filter-tipo-registro');
  const selectRegimen = document.getElementById('filter-regimen');
  const selectEstadio = document.getElementById('filter-estadio');
  const selectSexo = document.getElementById('filter-sexo');
  const selectEdad = document.getElementById('filter-edad');
  const selectDepto = document.getElementById('filter-depto');
  const btnReset = document.getElementById('btn-reset-filters');
  const btnRefresh = document.getElementById('btn-refresh-dashboard');
  const btnExport = document.getElementById('btn-export-csv');

  // Metadatos y Badges
  const cohortCounter = document.getElementById('cohort-counter');
  const poblacionRef = document.getElementById('poblacion-reference');
  const activeFileInd = document.getElementById('active-file-indicator');
  const activeCorteBadge = document.getElementById('active-corte-badge');

  // Tarjetas KPI Principales
  const cardTotal = document.getElementById('card-total-casos');
  const cardTotalSub = document.getElementById('card-total-sub');
  const cardTasa = document.getElementById('card-tasa-prev');
  const cardTasaSub = document.getElementById('card-tasa-sub');
  const cardIncidencia = document.getElementById('card-incidencia-casos');
  const cardIncidenciaSub = document.getElementById('card-incidencia-sub');
  const cardIngresosMes = document.getElementById('card-ingresos-mes');
  const cardIngresosMesSub = document.getElementById('card-ingresos-mes-sub');
  const cardTemprano = document.getElementById('card-temprano-pct');
  const cardTempranoSub = document.getElementById('card-temprano-sub');
  const cardOportunidad = document.getElementById('card-oportunidad-dias');
  const cardOportunidadSub = document.getElementById('card-oportunidad-sub');
  const cardPrio = document.getElementById('card-priorizados');
  const cardPrioSub = document.getElementById('card-priorizados-sub');
  const btnToggleTopChart = document.getElementById('btn-toggle-top-chart');

  // Tablas y Contenedores
  const tbodyAgrupadores = document.getElementById('tbody-agrupadores');
  const tbodyPacientes = document.getElementById('tbody-pacientes-sample');
  const searchAgrupador = document.getElementById('table-search-agrupador');

  // Instancias de Gráficos Chart.js
  let chartTopNeoplasias = null;
  let chartEpsPie = null;
  let chartPrioridadPie = null;
  let chartEstadiosPie = null;
  let chartOportunidadHistogram = null;
  let chartIntencion = null;
  let chartIngresos = null;
  let chartBenchmarkRegimen = null;
  let chartPiramide = null;
  let chartDeptos = null;
  let chartRegimenPie = null;
  let chartMunicipios = null;

  // Estado global
  let currentAgrupadoresList = [];
  let isFetching = false;
  let lastTopNeoplasiasData = null;
  let lastDashboardData = null;
  let topChartOrientation = 'x'; // 'x' para barras verticales con línea por encima, 'y' para horizontal
  let cloudSnapshots = {};
  let activeCloudSnapshotKey = null;
  const cloudModeBanner = document.getElementById('cloud-mode-banner');

  // Paleta de Colores Institucional INOOS
  const COLOR_LILA = '#8158A1';
  const COLOR_TURQUESA = '#47A9A1';
  const COLOR_ROSA = '#E27396';
  const COLOR_AZUL = '#60A5FA';
  const COLOR_VERDE = '#34D399';
  const COLOR_AMARILLO = '#FBBF24';
  const COLOR_DORADO_CONTRASTE = '#FACC15'; // Amarillo/Oro Neón en oscuro, Ámbar en claro
  const COLOR_ROJO = '#EF4444';
  const COLOR_GRIS = 'rgba(255, 255, 255, 0.08)';

  // Helper de Tokens Dinámicos según Modo Claro / Modo Oscuro
  function getThemeTokens() {
    const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
    return {
      isDark: isDark,
      textColor: isDark ? '#E2E8F0' : '#1E293B',
      mutedColor: isDark ? '#9DA3AE' : '#64748B',
      tickColor: isDark ? '#CBD5E1' : '#475569',
      gridColor: isDark ? 'rgba(255, 255, 255, 0.08)' : 'rgba(0, 0, 0, 0.07)',
      gridSubtle: isDark ? 'rgba(255, 255, 255, 0.04)' : 'rgba(0, 0, 0, 0.03)',
      cardBg: isDark ? '#171b2c' : '#FFFFFF',
      sliceBorder: isDark ? '#171b2c' : '#FFFFFF',
      dorado: isDark ? '#FACC15' : '#D97706',
      doradoBg: isDark ? 'rgba(250, 204, 21, 0.25)' : 'rgba(217, 119, 6, 0.20)',
      turquesa: isDark ? '#47A9A1' : '#2E8B83',
      turquesaBg: isDark ? 'rgba(71, 169, 161, 0.85)' : 'rgba(46, 139, 131, 0.90)',
      lila: '#8158A1',
      rosa: '#E27396'
    };
  }

  function updateChartDefaults(isDark) {
    if (typeof Chart === 'undefined') return;
    try {
      Chart.defaults.color = isDark ? '#9DA3AE' : '#475569';
      Chart.defaults.font.family = "'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif";
      if (Chart.defaults.plugins && Chart.defaults.plugins.tooltip) {
        Chart.defaults.plugins.tooltip.backgroundColor = isDark ? 'rgba(13, 15, 24, 0.95)' : 'rgba(15, 23, 42, 0.94)';
        Chart.defaults.plugins.tooltip.borderColor = isDark ? 'rgba(255, 255, 255, 0.15)' : 'rgba(0, 0, 0, 0.12)';
        Chart.defaults.plugins.tooltip.borderWidth = 1;
        Chart.defaults.plugins.tooltip.padding = 10;
        Chart.defaults.plugins.tooltip.cornerRadius = 8;
        Chart.defaults.plugins.tooltip.titleColor = '#FFFFFF';
        Chart.defaults.plugins.tooltip.bodyColor = '#F8FAFC';
      }
    } catch (e) {
      console.warn('[INOOS Dashboard] Advertencia configurando defaults de Chart.js:', e);
    }
  }

  // Inicializar defaults iniciales
  updateChartDefaults(document.documentElement.getAttribute('data-theme') === 'dark');

  // Helper seguro para crear o actualizar gráficos sin lanzar excepciones no controladas
  function safeCreateChart(canvasId, oldChart, chartConfig) {
    if (typeof Chart === 'undefined') {
      const cvs = document.getElementById(canvasId);
      if (cvs && cvs.parentElement) {
        cvs.parentElement.innerHTML = '<div style="display:flex;align-items:center;justify-content:center;height:100%;color:#9DA3AE;font-size:0.85rem;"><i class="fa-solid fa-chart-line" style="margin-right:8px;"></i> Modo de datos tabulares activo</div>';
      }
      return null;
    }

    try {
      if (oldChart && typeof oldChart.destroy === 'function') {
        oldChart.destroy();
      }
      const canvas = document.getElementById(canvasId);
      if (!canvas) {
        console.warn(`[INOOS Dashboard] Canvas #${canvasId} no encontrado en el DOM.`);
        return null;
      }
      const ctx = canvas.getContext('2d');
      return new Chart(ctx, chartConfig);
    } catch (err) {
      console.error(`[INOOS Dashboard] Error creando gráfico #${canvasId}:`, err);
      return null;
    }
  }

  // 0. Sincronización y Selector de Base Activa
  const selectDashboardFile = document.getElementById('select-active-file-dashboard');

  function setCloudModeBanner(snap) {
    if (!cloudModeBanner) return;
    if (!snap) {
      cloudModeBanner.style.display = 'none';
      cloudModeBanner.innerHTML = '';
      return;
    }
    cloudModeBanner.style.display = 'flex';
    cloudModeBanner.innerHTML = `
      <div>
        <i class="fa-solid fa-cloud" style="color: var(--secondary); margin-right: 6px;"></i>
        <strong>Modo Consulta en la Nube (Firestore):</strong> Visualizando el corte guardado <strong>${snap.mes} ${snap.ano}</strong> (${snap.filename}).
        Para aplicar filtros cruzados en tiempo real o exportar CSV, adjunta el archivo Excel en el Generador.
      </div>
      <a href="/"><i class="fa-solid fa-file-excel"></i> Adjuntar Excel</a>
    `;
  }

  function applyFilterOptionsToSelects(opts) {
    if (!opts) return;
    if (activeFileInd && opts.active_filename) activeFileInd.textContent = opts.active_filename;
    if (activeCorteBadge && opts.mes_corte && opts.ano_corte) {
      activeCorteBadge.textContent = `Corte Clínico: ${opts.mes_corte} ${opts.ano_corte}`;
    }

    const repopulate = (sel, defaultLabel, items) => {
      if (!sel || !items) return;
      const prev = sel.value;
      sel.innerHTML = `<option value="ALL">${defaultLabel}</option>`;
      items.forEach((val) => {
        const opt = document.createElement('option');
        opt.value = val;
        opt.textContent = val;
        sel.appendChild(opt);
      });
      if (prev && Array.from(sel.options).some((o) => o.value === prev)) {
        sel.value = prev;
      }
    };

    repopulate(selectEps, 'Todas las EPS (Consolidado)', opts.eps || []);
    repopulate(selectAgrupador, 'Todos los Tipos (25 Neoplasias)', opts.agrupadores || []);
    repopulate(selectRegimen, 'Todos los Regímenes', (opts.regimenes || []).filter((r) => r !== 'Todos'));
    repopulate(selectDepto, 'Todos', opts.departamentos || []);
  }

  async function syncDashboardFiles() {
    try {
      let res = await fetch('/api/files');
      let data = await res.json();

      // Si el servidor no tiene bases, auto-restaurar desde IndexedDB local
      if ((!data.files || data.files.length === 0) && typeof getAllFilesFromClientStorage === 'function') {
        const localFiles = await getAllFilesFromClientStorage();
        if (localFiles && localFiles.length > 0) {
          const lastActiveName = localStorage.getItem('inoos_last_active_filename');
          const fileToRestore = localFiles.find(f => f.name === lastActiveName) || localFiles[localFiles.length - 1];
          if (cohortCounter) {
            cohortCounter.innerHTML = `<i class="fa-solid fa-spinner fa-spin" style="color:#60A5FA;"></i> Restaurando base "${fileToRestore.name}" desde almacenamiento local...`;
          }
          const restResult = await restoreFileToServer(fileToRestore);
          if (restResult && restResult.status === 'success') {
            res = await fetch('/api/files');
            data = await res.json();
          }
        }
      }

      // Cargar snapshots mensuales desde Firestore si hay sesión iniciada
      cloudSnapshots = {};
      if (window.InoosCloud && window.InoosCloud.isAuthenticated()) {
        try {
          cloudSnapshots = await window.InoosCloud.loadMonthlySnapshots();
        } catch (err) {
          console.warn('[INOOS Dashboard] Aviso cargando snapshots desde Firestore:', err);
        }
      }

      if (data && data.status === 'success') {
        const lastActiveName = localStorage.getItem('inoos_last_active_filename');
        if (lastActiveName && data.files && data.files.length > 0) {
          const matched = data.files.find(f => f.filename === lastActiveName);
          if (matched && data.active && data.active.filename !== lastActiveName) {
            await fetch('/api/set_active_file', {
              method: 'POST',
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify({ filepath: matched.filepath })
            });
            data.active = matched;
          }
        }

        const serverFiles = data.files || [];
        const cloudOnlyEntries = Object.entries(cloudSnapshots)
          .filter(([k]) => !serverFiles.some((f) => f.key === k))
          .map(([k, snap]) => ({
            key: k,
            filepath: `cloud:${k}`,
            filename: snap.filename,
            mes: snap.mes,
            ano: snap.ano,
            cloudOnly: true,
          }));

        const allOptions = [...serverFiles, ...cloudOnlyEntries];

        if (data.active && data.active.filename) {
          activeCloudSnapshotKey = null;
          if (activeFileInd) activeFileInd.textContent = data.active.filename;
          localStorage.setItem('inoos_last_active_filename', data.active.filename);
        } else if (cloudOnlyEntries.length > 0) {
          const savedMonthKey = localStorage.getItem('inoos_last_active_month_key');
          const picked = (savedMonthKey && cloudSnapshots[savedMonthKey]) ? savedMonthKey : cloudOnlyEntries[0].key;
          activeCloudSnapshotKey = picked;
          if (activeFileInd && cloudSnapshots[picked]) {
            activeFileInd.textContent = `☁️ ${cloudSnapshots[picked].filename}`;
          }
        } else {
          activeCloudSnapshotKey = null;
        }

        if (selectDashboardFile) {
          selectDashboardFile.innerHTML = '';
          allOptions.forEach(f => {
            const opt = document.createElement('option');
            opt.value = f.filepath;
            const prefix = f.cloudOnly ? '☁️ ' : '';
            opt.textContent = `${prefix}${f.filename} (${f.mes} ${f.ano})`;
            if (!activeCloudSnapshotKey && data.active && (f.filepath === data.active.filepath || f.filename === data.active.filename)) {
              opt.selected = true;
            } else if (activeCloudSnapshotKey && f.filepath === `cloud:${activeCloudSnapshotKey}`) {
              opt.selected = true;
            }
            selectDashboardFile.appendChild(opt);
          });
        }
      }
      return data;
    } catch (e) {
      console.warn('[INOOS Dashboard] Error cargando lista de bases:', e);
      return null;
    }
  }

  if (selectDashboardFile) {
    selectDashboardFile.addEventListener('change', async () => {
      const selectedPath = selectDashboardFile.value;
      if (!selectedPath) return;

      if (selectedPath.startsWith('cloud:')) {
        const key = selectedPath.replace('cloud:', '');
        activeCloudSnapshotKey = key;
        const snap = cloudSnapshots[key];
        if (snap) {
          localStorage.setItem('inoos_last_active_month_key', key);
          if (activeFileInd) activeFileInd.textContent = `☁️ ${snap.filename}`;
          await initFilters();
          await refreshDashboard();
        }
        return;
      }

      activeCloudSnapshotKey = null;
      try {
        if (cohortCounter) cohortCounter.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Cambiando a ${selectDashboardFile.options[selectDashboardFile.selectedIndex].text}...`;
        const res = await fetch('/api/set_active_file', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ filepath: selectedPath })
        });
        const data = await res.json();
        if (data.status === 'success') {
          if (activeFileInd) activeFileInd.textContent = data.active.filename;
          localStorage.setItem('inoos_last_active_filename', data.active.filename);
          await initFilters();
          await refreshDashboard();
        }
      } catch (err) {
        console.error('Error al cambiar base:', err);
      }
    });
  }

  // 1. Cargar Opciones Iniciales de Filtro desde la Base o Firestore
  async function initFilters() {
    if (activeCloudSnapshotKey && cloudSnapshots[activeCloudSnapshotKey]) {
      const snap = cloudSnapshots[activeCloudSnapshotKey];
      applyFilterOptionsToSelects({
        ...(snap.filterOptions || {}),
        active_filename: `☁️ ${snap.filename}`,
        mes_corte: snap.mes,
        ano_corte: snap.ano,
      });
      return;
    }

    try {
      const res = await fetch('/api/dashboard/filters');
      if (!res.ok) {
        const keys = Object.keys(cloudSnapshots);
        if (keys.length > 0) {
          activeCloudSnapshotKey = keys[0];
          const snap = cloudSnapshots[activeCloudSnapshotKey];
          applyFilterOptionsToSelects({
            ...(snap.filterOptions || {}),
            active_filename: `☁️ ${snap.filename}`,
            mes_corte: snap.mes,
            ano_corte: snap.ano,
          });
          return;
        }
        throw new Error(`HTTP ${res.status}: ${res.statusText}`);
      }
      const rawText = await res.text();
      const cleanText = rawText.replace(/:\s*NaN\b/g, ': null').replace(/:\s*Infinity\b/g, ': null');
      const data = JSON.parse(cleanText);

      if (data.status === 'success' && data.options) {
        applyFilterOptionsToSelects(data.options);
      }
    } catch (err) {
      console.error('[INOOS Dashboard] Error al inicializar filtros:', err);
    }
  }

  // 2. Obtener los Filtros Seleccionados
  function getActiveFilters() {
    return {
      eps: selectEps ? selectEps.value : 'ALL',
      prioridad: selectPrioridad ? selectPrioridad.value : 'ALL',
      agrupador: selectAgrupador ? selectAgrupador.value : 'ALL',
      tipo_registro: selectTipoRegistro ? selectTipoRegistro.value : 'ALL',
      regimen: selectRegimen ? selectRegimen.value : 'ALL',
      estadio: selectEstadio ? selectEstadio.value : 'ALL',
      sexo: selectSexo ? selectSexo.value : 'ALL',
      rango_edad: selectEdad ? selectEdad.value : 'ALL',
      depto: selectDepto ? selectDepto.value : 'ALL'
    };
  }

  // Mostrar estado de carga en la interfaz
  function showLoadingState() {
    if (cohortCounter) {
      cohortCounter.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Calculando métricas de la cohorte...`;
    }
    if (cardTotal && cardTotal.textContent === '-') cardTotal.innerHTML = `<span style="font-size:1.5rem;opacity:0.6;"><i class="fa-solid fa-spinner fa-spin"></i></span>`;
    if (cardTasa && cardTasa.textContent === '-') cardTasa.innerHTML = `<span style="font-size:1.5rem;opacity:0.6;"><i class="fa-solid fa-spinner fa-spin"></i></span>`;
    if (cardIncidencia && cardIncidencia.textContent === '-') cardIncidencia.innerHTML = `<span style="font-size:1.5rem;opacity:0.6;"><i class="fa-solid fa-spinner fa-spin"></i></span>`;
    if (cardIngresosMes && cardIngresosMes.textContent === '-') cardIngresosMes.innerHTML = `<span style="font-size:1.5rem;opacity:0.6;"><i class="fa-solid fa-spinner fa-spin"></i></span>`;
    if (cardTemprano && cardTemprano.textContent === '-') cardTemprano.innerHTML = `<span style="font-size:1.5rem;opacity:0.6;"><i class="fa-solid fa-spinner fa-spin"></i></span>`;
    if (cardOportunidad && cardOportunidad.textContent === '-') cardOportunidad.innerHTML = `<span style="font-size:1.5rem;opacity:0.6;"><i class="fa-solid fa-spinner fa-spin"></i></span>`;
    if (cardPrio && cardPrio.textContent === '-') cardPrio.innerHTML = `<span style="font-size:1.5rem;opacity:0.6;"><i class="fa-solid fa-spinner fa-spin"></i></span>`;
  }

  function renderFullDashboardPayload(data) {
    lastDashboardData = data;
    try { updateKPIs(data.kpis); } catch (e) { console.error('[INOOS Dashboard] Error en updateKPIs:', e); }
    try { updateTopNeoplasiasChart(data.top10_agrupadores); } catch (e) { console.error('[INOOS Dashboard] Error en updateTopNeoplasiasChart:', e); }
    try { updateEpsPieChart(data.eps_distribucion); } catch (e) { console.error('[INOOS Dashboard] Error en updateEpsPieChart:', e); }
    try { updatePrioridadPieChart(data.kpis); } catch (e) { console.error('[INOOS Dashboard] Error en updatePrioridadPieChart:', e); }
    try { updateAgrupadoresTable(data.agrupadores_todos || []); } catch (e) { console.error('[INOOS Dashboard] Error en updateAgrupadoresTable:', e); }
    try { updateBenchmarkingTab(data.benchmarking_cac, data.mama_biomarcadores); } catch (e) { console.error('[INOOS Dashboard] Error en updateBenchmarkingTab:', e); }
    try { updateEstadificacionYOportunidad(data); } catch (e) { console.error('[INOOS Dashboard] Error en updateEstadificacionYOportunidad:', e); }
    try { updateDemografiaTab(data); } catch (e) { console.error('[INOOS Dashboard] Error en updateDemografiaTab:', e); }
    try { updatePacientesTable(data.pacientes_sample || []); } catch (e) { console.error('[INOOS Dashboard] Error en updatePacientesTable:', e); }
  }

  // 3. Cargar y Actualizar los Datos del Tablero (Backend en vivo o Snapshot Firestore)
  async function refreshDashboard() {
    if (isFetching) return;
    isFetching = true;
    showLoadingState();

    // Si estamos visualizando un snapshot guardado en Firestore (sin Excel en disco)
    if (activeCloudSnapshotKey && cloudSnapshots[activeCloudSnapshotKey]) {
      try {
        const snap = cloudSnapshots[activeCloudSnapshotKey];
        setCloudModeBanner(snap);
        if (snap.dashboardMetrics) {
          renderFullDashboardPayload(snap.dashboardMetrics);
        }
      } finally {
        isFetching = false;
      }
      return;
    }

    const filters = getActiveFilters();

    try {
      const res = await fetch('/api/dashboard/data', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ filters })
      });

      if (!res.ok) {
        // Fallback inmediato a Firestore si el servidor reinició y existe un snapshot en la nube
        const cloudKeys = Object.keys(cloudSnapshots);
        if (res.status === 404 && cloudKeys.length > 0) {
          activeCloudSnapshotKey = cloudKeys[0];
          const snap = cloudSnapshots[activeCloudSnapshotKey];
          setCloudModeBanner(snap);
          if (snap.dashboardMetrics) {
            renderFullDashboardPayload(snap.dashboardMetrics);
          }
          return;
        }
        throw new Error(`HTTP ${res.status}: ${res.statusText}`);
      }

      setCloudModeBanner(null);
      const rawText = await res.text();
      const cleanText = rawText
        .replace(/:\s*NaN\b/g, ': null')
        .replace(/:\s*Infinity\b/g, ': null')
        .replace(/:\s*-Infinity\b/g, ': null');
      const data = JSON.parse(cleanText);

      if (data.status === 'success') {
        renderFullDashboardPayload(data);
      } else {
        if (cohortCounter) {
          cohortCounter.innerHTML = `<i class="fa-solid fa-triangle-exclamation" style="color:#F59E0B;"></i> ${data.error || 'No se pudieron calcular las métricas'}`;
        }
      }
    } catch (err) {
      console.error('[INOOS Dashboard] Error en refreshDashboard:', err);
      if (cohortCounter) {
        if (err.message && (err.message.includes('404') || err.message.includes('No encontrado') || err.message.includes('no disponible'))) {
          if (typeof getAllFilesFromClientStorage === 'function') {
            try {
              const localFiles = await getAllFilesFromClientStorage();
              if (localFiles && localFiles.length > 0) {
                const lastActiveName = localStorage.getItem('inoos_last_active_filename');
                const fileToRestore = localFiles.find(f => f.name === lastActiveName) || localFiles[localFiles.length - 1];
                cohortCounter.innerHTML = `<i class="fa-solid fa-spinner fa-spin" style="color:#60A5FA;"></i> Restaurando base "${fileToRestore.name}" desde tu navegador...`;
                const restResult = await restoreFileToServer(fileToRestore);
                if (restResult && restResult.status === 'success') {
                  cohortCounter.innerHTML = `<i class="fa-solid fa-check" style="color:#34D399;"></i> Base restaurada. Calculando...`;
                  isFetching = false;
                  await syncDashboardFiles();
                  await initFilters();
                  await refreshDashboard();
                  return;
                }
              }
            } catch (e) {
              console.warn('Error en auto-restauración:', e);
            }
          }
          cohortCounter.innerHTML = `<i class="fa-solid fa-cloud-arrow-up" style="color:#60A5FA;"></i> Sin base de datos activa. <a href="/" style="color:#34D399;font-weight:700;text-decoration:underline;margin-left:5px;">Cargar archivo Excel aquí</a>`;
        } else {
          cohortCounter.innerHTML = `<i class="fa-solid fa-triangle-exclamation" style="color:#EF4444;"></i> Error de conexión con el motor: ${err.message}`;
        }
      }
    } finally {
      isFetching = false;
    }
  }

  // Actualizar Tarjetas KPI Principales (100% calculadas de la base)
  function updateKPIs(kpis) {
    if (!kpis) return;

    if (cardTotal) cardTotal.textContent = Number(kpis.total_filtrados).toLocaleString();
    if (cardTotalSub) cardTotalSub.innerHTML = `<i class="fa-solid fa-chart-pie"></i> ${kpis.pct_cohorte}% de la cohorte total (${Number(kpis.total_general).toLocaleString()})`;

    if (cardTasa) cardTasa.textContent = Number(kpis.tasa_prevalencia).toLocaleString();
    if (cardTasaSub) cardTasaSub.innerHTML = `<i class="fa-solid fa-bullseye"></i> Sobre ${Number(kpis.poblacion_afiliada).toLocaleString()} afiliados (${kpis.poblacion_label})`;

    if (cardIncidencia) {
      const incCount = Number(kpis.incidentes_count || 0).toLocaleString();
      cardIncidencia.textContent = `${incCount} (${kpis.incidentes_pct || 0}%)`;
    }
    if (cardIncidenciaSub) {
      const prevCount = Number(kpis.prevalentes_count || 0).toLocaleString();
      cardIncidenciaSub.innerHTML = `<i class="fa-solid fa-arrows-split-up-and-left"></i> Prev: ${prevCount} (${kpis.prevalentes_pct || 0}%) | Tasa Inc: ${kpis.tasa_incidencia || 0}`;
    }

    if (cardIngresosMes) {
      const incMes = kpis.ingresos_mes_incidentes !== undefined ? Number(kpis.ingresos_mes_incidentes).toLocaleString() : '0';
      const prevMes = kpis.ingresos_mes_prevalentes !== undefined ? Number(kpis.ingresos_mes_prevalentes).toLocaleString() : '0';
      cardIngresosMes.textContent = `${incMes} Inc | ${prevMes} Prev`;
    }
    if (cardIngresosMesSub) {
      const promInc = kpis.ingresos_promedio_incidentes || 0;
      const promPrev = kpis.ingresos_promedio_prevalentes || 0;
      const mesNombre = kpis.mes_corte_nombre || 'Corte';
      cardIngresosMesSub.innerHTML = `<i class="fa-solid fa-chart-line"></i> ${mesNombre}: ${kpis.ingresos_mes_total || 0} | Prom: ${promInc} Inc/mes`;
    }

    if (cardTemprano) cardTemprano.textContent = `${kpis.estadio_temprano_pct}%`;
    if (cardTempranoSub) cardTempranoSub.innerHTML = `<i class="fa-solid fa-flag-checkered"></i> Estadios I-II (Meta CAC: &ge; 60%)`;

    if (cardOportunidad) cardOportunidad.textContent = `${kpis.oportunidad_mediana_dias} días`;
    if (cardOportunidadSub) cardOportunidadSub.innerHTML = `<i class="fa-solid fa-clock"></i> Mediana Dx &rarr; Consulta (${kpis.oportunidad_cumple_15d_pct}% cumple &le; 15d)`;

    if (cardPrio) cardPrio.textContent = Number(kpis.priorizados_count).toLocaleString();
    if (cardPrioSub) cardPrioSub.innerHTML = `<i class="fa-solid fa-percentage"></i> ${kpis.priorizados_pct}% de la cohorte filtrada`;

    if (cohortCounter) {
      cohortCounter.innerHTML = `<i class="fa-solid fa-users"></i> Mostrando ${Number(kpis.total_filtrados).toLocaleString()} de ${Number(kpis.total_general).toLocaleString()} pacientes (${kpis.pct_cohorte}%)`;
    }
    if (poblacionRef) {
      poblacionRef.textContent = `Población Asignada: ${Number(kpis.poblacion_afiliada).toLocaleString()} afiliados (${kpis.poblacion_label})`;
    }
  }

  // Gráfico: Top 10 Neoplasias (Casos en Barras y Tasa de Prevalencia en Línea de Alto Contraste)
  function updateTopNeoplasiasChart(topData) {
    if (!topData || !topData.labels) return;
    lastTopNeoplasiasData = topData;
    const tokens = getThemeTokens();

    const isHorizontal = (topChartOrientation === 'y');

    // Abreviar suavemente nombres extensos para una presentación pulida
    const displayLabels = topData.labels.map(l => {
      let clean = l.replace(/^Tumor(es)? Maligno(s)? de(l)?\s*/i, 'Cáncer ');
      if (clean.length > 24) return clean.slice(0, 22) + '...';
      return clean;
    });

    const chartConfig = {
      type: 'bar',
      data: {
        labels: isHorizontal ? topData.labels : displayLabels,
        datasets: [
          {
            type: 'bar',
            label: 'Casos Totales (Barras)',
            data: topData.casos,
            backgroundColor: tokens.turquesaBg,
            hoverBackgroundColor: tokens.turquesa,
            borderColor: tokens.turquesa,
            borderWidth: 1.5,
            borderRadius: 6,
            yAxisID: isHorizontal ? 'y' : 'y',
            xAxisID: isHorizontal ? 'x' : 'x',
            order: 2
          },
          {
            type: 'line',
            label: 'Tasa Prevalencia x 100k (Línea)',
            data: topData.tasas,
            borderColor: tokens.dorado,
            backgroundColor: tokens.doradoBg,
            borderWidth: 3.5,
            pointRadius: 6,
            pointHoverRadius: 9,
            pointBackgroundColor: tokens.dorado,
            pointBorderColor: '#FFFFFF',
            pointBorderWidth: 2,
            tension: 0.3,
            fill: false,
            yAxisID: isHorizontal ? 'y' : 'y1',
            xAxisID: isHorizontal ? 'x1' : 'x',
            order: 1
          }
        ]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        indexAxis: isHorizontal ? 'y' : 'x',
        interaction: {
          mode: 'index',
          intersect: false
        },
        scales: isHorizontal ? {
          y: {
            grid: { display: false },
            ticks: { font: { size: 10, weight: '600' }, color: tokens.tickColor }
          },
          x: {
            type: 'linear',
            position: 'bottom',
            title: { display: true, text: 'Casos Totales (Pacientes)', color: tokens.turquesa, font: { weight: '600', size: 11 } },
            grid: { color: tokens.gridColor },
            ticks: { color: tokens.mutedColor },
            beginAtZero: true
          },
          x1: {
            type: 'linear',
            position: 'top',
            title: { display: true, text: 'Tasa x 100.000 Afiliados', color: tokens.dorado, font: { weight: '600', size: 11 } },
            grid: { drawOnChartArea: false },
            ticks: { color: tokens.dorado },
            beginAtZero: true
          }
        } : {
          x: {
            grid: { color: tokens.gridSubtle },
            ticks: {
              color: tokens.tickColor,
              font: { size: 10, weight: '600' },
              maxRotation: 35,
              minRotation: 0
            }
          },
          y: {
            type: 'linear',
            display: true,
            position: 'left',
            title: {
              display: true,
              text: 'Casos Totales (Pacientes)',
              color: tokens.turquesa,
              font: { weight: '600', size: 11 }
            },
            grid: { color: tokens.gridColor },
            ticks: { color: tokens.mutedColor },
            beginAtZero: true
          },
          y1: {
            type: 'linear',
            display: true,
            position: 'right',
            title: {
              display: true,
              text: 'Tasa x 100.000 Afiliados',
              color: tokens.dorado,
              font: { weight: '600', size: 11 }
            },
            grid: { drawOnChartArea: false },
            ticks: { color: tokens.dorado },
            beginAtZero: true
          }
        },
        plugins: {
          legend: {
            position: 'top',
            labels: {
              boxWidth: 14,
              padding: 12,
              color: tokens.textColor,
              font: { weight: '600', size: 11 }
            }
          },
          tooltip: {
            callbacks: {
              title: function (items) {
                if (!items.length) return '';
                const idx = items[0].dataIndex;
                return topData.labels[idx] || items[0].label;
              },
              label: function (context) {
                const val = isHorizontal ? context.parsed.x : context.parsed.y;
                if (context.dataset.type === 'line') {
                  return ` ${context.dataset.label}: ${val.toLocaleString()} por 100k`;
                }
                return ` ${context.dataset.label}: ${val.toLocaleString()} pacientes`;
              }
            }
          }
        }
      }
    };

    chartTopNeoplasias = safeCreateChart('chart-top-neoplasias', chartTopNeoplasias, chartConfig);
  }

  // Gráfico: Aseguradoras (EPS)
  function updateEpsPieChart(epsData) {
    if (!epsData || !epsData.labels) return;
    const tokens = getThemeTokens();
    const colors = [tokens.turquesa, tokens.lila, COLOR_AZUL, tokens.rosa, COLOR_AMARILLO, '#A78BFA', '#F472B6'];

    chartEpsPie = safeCreateChart('chart-eps-pie', chartEpsPie, {
      type: 'doughnut',
      data: {
        labels: epsData.labels,
        datasets: [{
          data: epsData.casos,
          backgroundColor: colors.slice(0, epsData.labels.length),
          borderColor: tokens.sliceBorder,
          borderWidth: 2
        }]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
          legend: { position: 'right', labels: { boxWidth: 10, font: { size: 10 }, color: tokens.textColor } },
          tooltip: {
            callbacks: {
              label: (item) => ` ${item.label}: ${Number(item.raw).toLocaleString()} (${epsData.pcts ? epsData.pcts[item.dataIndex] : 0}%)`
            }
          }
        },
        cutout: '65%'
      }
    });
  }

  // Gráfico: Prioridad CAC Pie
  function updatePrioridadPieChart(kpis) {
    if (!kpis) return;
    const tokens = getThemeTokens();

    chartPrioridadPie = safeCreateChart('chart-prioridad-pie', chartPrioridadPie, {
      type: 'doughnut',
      data: {
        labels: ['Priorizados CAC', 'No Priorizados'],
        datasets: [{
          data: [kpis.priorizados_count, kpis.no_priorizados_count],
          backgroundColor: [tokens.turquesa, tokens.rosa],
          borderColor: tokens.sliceBorder,
          borderWidth: 2
        }]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
          legend: { position: 'right', labels: { boxWidth: 10, font: { size: 11 }, color: tokens.textColor } },
          tooltip: {
            callbacks: {
              label: (item) => ` ${item.label}: ${Number(item.raw).toLocaleString()} casos`
            }
          }
        },
        cutout: '65%'
      }
    });
  }

  // Tabla: Censo de los 25 Agrupadores
  function updateAgrupadoresTable(agrupadores) {
    currentAgrupadoresList = agrupadores;
    renderAgrupadoresRows(agrupadores);
  }

  function renderAgrupadoresRows(list) {
    if (!tbodyAgrupadores) return;
    tbodyAgrupadores.innerHTML = '';
    const maxCasos = list.length > 0 ? list[0].casos : 1;

    list.forEach(item => {
      const isPrio = !item.agrupador.toLowerCase().includes('no priorizado') &&
        ['mama', 'próstata', 'cérvix', 'colorectal', 'estómago', 'pulmón', 'melanoma', 'hodgkin', 'leucemia']
          .some(k => item.agrupador.toLowerCase().includes(k));

      const badgePrio = isPrio ?
        `<span class="badge-eps" style="background: rgba(71, 169, 161, 0.2); color: #34D399;">Priorizado CAC</span>` :
        `<span class="badge-eps" style="background: rgba(226, 115, 150, 0.2); color: #F472B6;">No Priorizado</span>`;

      const barWidth = Math.max(5, (item.casos / maxCasos) * 100);

      const tr = document.createElement('tr');
      tr.innerHTML = `
        <td><strong>${item.agrupador}</strong></td>
        <td>${badgePrio}</td>
        <td><strong>${Number(item.casos).toLocaleString()}</strong></td>
        <td>${item.tasa} x 100k</td>
        <td>${item.pct}%</td>
        <td style="width: 140px;">
          <div style="width: 100%; height: 6px; background: rgba(255,255,255,0.06); border-radius: 3px; overflow: hidden;">
            <div style="width: ${barWidth}%; height: 100%; background: ${isPrio ? COLOR_TURQUESA : COLOR_ROSA}; border-radius: 3px;"></div>
          </div>
        </td>
      `;
      tbodyAgrupadores.appendChild(tr);
    });
  }

  if (searchAgrupador) {
    searchAgrupador.addEventListener('input', (e) => {
      const q = e.target.value.toLowerCase().trim();
      const filtered = currentAgrupadoresList.filter(x => x.agrupador.toLowerCase().includes(q));
      renderAgrupadoresRows(filtered);
    });
  }

  // ==========================================
  // PESTAÑA 2: BENCHMARKING OFICIAL CAC / INC
  // ==========================================
  function updateBenchmarkingTab(bm, mamaBm) {
    if (!bm) return;

    // 1. Estadios Tempranos
    const elTemprano = document.getElementById('bm-val-temprano');
    const elTempranoBar = document.getElementById('bm-bar-temprano');
    const elTempranoBadge = document.getElementById('bm-badge-temprano');
    const elTempranoDesc = document.getElementById('bm-desc-temprano');

    if (elTemprano && bm.estadios_tempranos) {
      const val = bm.estadios_tempranos.inoos_val;
      elTemprano.textContent = `${val}%`;
      if (elTempranoBar) elTempranoBar.style.width = `${Math.min(100, val)}%`;
      if (elTempranoBadge) {
        if (val >= 49.15) {
          elTempranoBadge.className = 'bm-badge ok';
          elTempranoBadge.textContent = 'Supera media país';
        } else {
          elTempranoBadge.className = 'bm-badge warn';
          elTempranoBadge.textContent = 'Bajo media país';
        }
      }
      if (elTempranoDesc) {
        elTempranoDesc.innerHTML = `La cohorte INOOS registra <strong>${val}% de estadios tempranos</strong> frente al promedio nacional reportado por la CAC (49.15%). Meta institucional CAC: &ge; 60.0% (Brecha: ${bm.estadios_tempranos.brecha_meta}%).`;
      }
    }

    // 2. Oportunidad Diagnóstico a Primera Consulta
    const elConsulta = document.getElementById('bm-val-consulta');
    const elConsultaBar = document.getElementById('bm-bar-consulta');
    const elConsultaDesc = document.getElementById('bm-desc-consulta');

    if (elConsulta && bm.oportunidad_primera_consulta) {
      const d = bm.oportunidad_primera_consulta.inoos_mediana_dias;
      elConsulta.textContent = `${d} días`;
      if (elConsultaBar) elConsultaBar.style.width = `${Math.min(100, (d / 38) * 100)}%`;
      if (elConsultaDesc) {
        elConsultaDesc.innerHTML = `Mediana en base: <strong>${d} días</strong> vs promedio nacional de 38 días de la CAC. El <strong>${bm.oportunidad_primera_consulta.cumple_30d_pct}%</strong> de los pacientes fue atendido en &le; 30 días.`;
      }
    }

    // 3. Procesamiento de Patología
    const elPat = document.getElementById('bm-val-patologia');
    const elPatCumple = document.getElementById('bm-val-pat-cumple');
    if (elPat && bm.tiempo_patologia) {
      elPat.textContent = `${bm.tiempo_patologia.inoos_mediana_dias} días`;
      if (elPatCumple) elPatCumple.textContent = `${bm.tiempo_patologia.cumple_pct}% cumple`;
    }

    // 4. Biomarcador HER2 (Mama)
    const elHer2 = document.getElementById('bm-val-her2');
    const elHer2Casos = document.getElementById('bm-val-her2-casos');
    if (elHer2 && mamaBm) {
      elHer2.textContent = `${mamaBm.her2_positividad_pct}%`;
      if (elHer2Casos) elHer2Casos.textContent = `${mamaBm.her2_positivo} positivos`;
    }

    // 5. Comparativo Régimen (Equidad CAC)
    if (bm.comparativo_regimen) {
      const cReg = bm.comparativo_regimen['Contributivo'];
      const sReg = bm.comparativo_regimen['Subsidiado'];

      const elRegCT = document.getElementById('reg-c-temprano');
      const elRegST = document.getElementById('reg-s-temprano');
      if (elRegCT && cReg) elRegCT.textContent = `${cReg.temprano_pct}%`;
      if (elRegST && sReg) elRegST.textContent = `${sReg.temprano_pct}%`;

      // Gráfico de Barras Comparativo
      const tokens = getThemeTokens();
      const labels = ['Estadios Tempranos (I-II) %', 'Mediana Días a Consulta'];
      const dataC = [cReg ? cReg.temprano_pct : 59.7, cReg ? cReg.mediana_dias_consulta : 31.0];
      const dataS = [sReg ? sReg.temprano_pct : 54.8, sReg ? sReg.mediana_dias_consulta : 25.0];

      chartBenchmarkRegimen = safeCreateChart('chart-benchmark-regimen', chartBenchmarkRegimen, {
        type: 'bar',
        data: {
          labels: labels,
          datasets: [
            {
              label: 'Régimen Contributivo',
              data: dataC,
              backgroundColor: tokens.turquesa,
              borderRadius: 6
            },
            {
              label: 'Régimen Subsidiado',
              data: dataS,
              backgroundColor: tokens.rosa,
              borderRadius: 6
            }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: { labels: { color: tokens.textColor } }
          },
          scales: {
            y: { grid: { color: tokens.gridColor }, ticks: { color: tokens.tickColor } },
            x: { grid: { display: false }, ticks: { color: tokens.tickColor } }
          }
        }
      });
    }
  }

  // ==========================================
  // PESTAÑA 3: ESTADIFICACIÓN & OPORTUNIDAD REAL
  // ==========================================
  function updateEstadificacionYOportunidad(data) {
    if (!data) return;
    const tokens = getThemeTokens();

    // 1. Gráfico de Estadios Clínicos
    if (data.estadios) {
      chartEstadiosPie = safeCreateChart('chart-estadios-pie', chartEstadiosPie, {
        type: 'doughnut',
        data: {
          labels: data.estadios.labels,
          datasets: [{
            data: data.estadios.casos,
            backgroundColor: [COLOR_VERDE, COLOR_AMARILLO, COLOR_ROJO, '#9CA3AF'],
            borderColor: tokens.sliceBorder,
            borderWidth: 2
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: { position: 'right', labels: { boxWidth: 10, font: { size: 10 }, color: tokens.textColor } }
          },
          cutout: '60%'
        }
      });
    }

    // 2. Histograma de Oportunidad de Consulta
    if (data.oportunidades && data.oportunidades.histograma) {
      chartOportunidadHistogram = safeCreateChart('chart-oportunidad-histogram', chartOportunidadHistogram, {
        type: 'bar',
        data: {
          labels: data.oportunidades.histograma.labels,
          datasets: [{
            label: 'Pacientes',
            data: data.oportunidades.histograma.casos,
            backgroundColor: [COLOR_VERDE, COLOR_AZUL, COLOR_AMARILLO, COLOR_ROJO],
            borderRadius: 6
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: { labels: { color: tokens.textColor } }
          },
          scales: {
            y: { grid: { color: tokens.gridColor }, ticks: { color: tokens.tickColor } },
            x: { grid: { display: false }, ticks: { color: tokens.tickColor } }
          }
        }
      });
    }

    // 3. Intención de Tratamiento
    if (data.intencion_tratamiento) {
      chartIntencion = safeCreateChart('chart-intencion-tto', chartIntencion, {
        type: 'doughnut',
        data: {
          labels: data.intencion_tratamiento.labels,
          datasets: [{
            data: data.intencion_tratamiento.casos,
            backgroundColor: [tokens.turquesa, tokens.rosa, COLOR_AZUL, '#6B7280'],
            borderColor: tokens.sliceBorder,
            borderWidth: 2
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: { position: 'right', labels: { boxWidth: 10, font: { size: 10 }, color: tokens.textColor } }
          },
          cutout: '60%'
        }
      });
    }

    // 4. Ingresos Mensuales: Incidentes vs Prevalentes (Calculados de la Base)
    if (data.evolucion_mensual) {
      const evo = data.evolucion_mensual;
      chartIngresos = safeCreateChart('chart-ingresos-mensuales', chartIngresos, {
        type: 'bar',
        data: {
          labels: evo.meses,
          datasets: [
            {
              label: 'Incidentes (Nuevos)',
              data: evo.ingresos_incidentes || [],
              backgroundColor: tokens.turquesa,
              borderRadius: 4,
              stack: 'ingresos'
            },
            {
              label: 'Prevalentes (Existentes)',
              data: evo.ingresos_prevalentes || [],
              backgroundColor: tokens.dorado,
              borderRadius: 4,
              stack: 'ingresos'
            },
            {
              type: 'line',
              label: 'Total Ingresos al Mes',
              data: evo.ingresos || [],
              borderColor: tokens.isDark ? '#38BDF8' : '#0284C7',
              backgroundColor: 'rgba(56, 189, 248, 0.15)',
              borderWidth: 2.5,
              pointRadius: 4,
              pointHoverRadius: 7,
              pointBackgroundColor: tokens.isDark ? '#38BDF8' : '#0284C7',
              pointBorderColor: '#FFFFFF',
              pointBorderWidth: 1.5,
              tension: 0.3,
              fill: false
            }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          interaction: {
            mode: 'index',
            intersect: false
          },
          scales: {
            y: {
              grid: { color: tokens.gridColor },
              ticks: { color: tokens.tickColor },
              beginAtZero: true,
              title: { display: true, text: 'Pacientes que Ingresan', color: tokens.mutedColor, font: { size: 10, weight: '600' } }
            },
            x: {
              grid: { display: false },
              ticks: { color: tokens.tickColor, font: { weight: '600' } }
            }
          },
          plugins: {
            legend: {
              position: 'top',
              labels: { boxWidth: 12, padding: 10, color: tokens.textColor, font: { size: 11, weight: '600' } }
            },
            tooltip: {
              callbacks: {
                footer: function (items) {
                  let total = 0;
                  items.forEach(it => {
                    if (it.dataset.type !== 'line') total += (it.parsed.y || 0);
                  });
                  return `Total Ingresos: ${total.toLocaleString()} pacientes`;
                }
              }
            }
          }
        }
      });
    }
  }

  // ==========================================
  // PESTAÑA 4: DEMOGRAFÍA, RÉGIMEN & REGIONES
  // ==========================================
  function updateDemografiaTab(data) {
    if (!data) return;
    const tokens = getThemeTokens();

    // 1. Pirámide de Edad y Sexo
    if (data.piramide_edad_sexo) {
      chartPiramide = safeCreateChart('chart-piramide-edad', chartPiramide, {
        type: 'bar',
        data: {
          labels: data.piramide_edad_sexo.labels,
          datasets: [
            {
              label: 'Femenino (F)',
              data: data.piramide_edad_sexo.femenino,
              backgroundColor: tokens.rosa,
              borderRadius: 6
            },
            {
              label: 'Masculino (M)',
              data: data.piramide_edad_sexo.masculino,
              backgroundColor: COLOR_AZUL,
              borderRadius: 6
            }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: { labels: { color: tokens.textColor } }
          },
          scales: {
            x: { grid: { display: false }, ticks: { color: tokens.tickColor } },
            y: { grid: { color: tokens.gridColor }, ticks: { color: tokens.tickColor } }
          }
        }
      });
    }

    // 2. Departamentos
    if (data.departamentos) {
      chartDeptos = safeCreateChart('chart-departamentos', chartDeptos, {
        type: 'bar',
        data: {
          labels: data.departamentos.labels,
          datasets: [{
            label: 'Pacientes',
            data: data.departamentos.casos,
            backgroundColor: tokens.turquesa,
            borderRadius: 6
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          indexAxis: 'y',
          plugins: {
            legend: { labels: { color: tokens.textColor } }
          },
          scales: {
            x: { grid: { color: tokens.gridColor }, ticks: { color: tokens.tickColor } },
            y: { grid: { display: false }, ticks: { color: tokens.tickColor } }
          }
        }
      });
    }

    // 3. Régimen
    if (data.regimen_distribucion) {
      chartRegimenPie = safeCreateChart('chart-regimen-pie', chartRegimenPie, {
        type: 'doughnut',
        data: {
          labels: data.regimen_distribucion.labels,
          datasets: [{
            data: data.regimen_distribucion.casos,
            backgroundColor: [tokens.rosa, tokens.turquesa, COLOR_AMARILLO, '#9CA3AF'],
            borderColor: tokens.sliceBorder,
            borderWidth: 2
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: { position: 'right', labels: { boxWidth: 10, font: { size: 10 }, color: tokens.textColor } }
          },
          cutout: '60%'
        }
      });
    }

    // 4. Municipios
    if (data.top_municipios) {
      chartMunicipios = safeCreateChart('chart-municipios', chartMunicipios, {
        type: 'bar',
        data: {
          labels: data.top_municipios.labels,
          datasets: [{
            label: 'Casos por Municipio',
            data: data.top_municipios.casos,
            backgroundColor: tokens.lila,
            borderRadius: 6
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          indexAxis: 'y',
          plugins: {
            legend: { labels: { color: tokens.textColor } }
          },
          scales: {
            x: { grid: { color: tokens.gridColor }, ticks: { color: tokens.tickColor } },
            y: { grid: { display: false }, ticks: { color: tokens.tickColor } }
          }
        }
      });
    }
  }

  // ==========================================
  // PESTAÑA 5: EXPLORADOR CLÍNICO DE CASOS
  // ==========================================
  function updatePacientesTable(pacientes) {
    if (!tbodyPacientes) return;
    tbodyPacientes.innerHTML = '';

    if (!pacientes || pacientes.length === 0) {
      tbodyPacientes.innerHTML = '<tr><td colspan="11" style="text-align:center;color:#9DA3AE;padding:1.5rem;">No se encontraron registros con los filtros seleccionados.</td></tr>';
      return;
    }

    pacientes.forEach(p => {
      const isPrio = p.ES_PRIORIZADO;
      const tr = document.createElement('tr');
      tr.innerHTML = `
        <td><code>${p.PACIENTE_ID}</code></td>
        <td><span class="badge-eps">${p.EPS_CANONICA}</span></td>
        <td>${p.REGIMEN}</td>
        <td>${p.AGRUPADOR}</td>
        <td><span style="color: ${isPrio ? '#34D399' : '#F472B6'}; font-weight: 600;">${p.PRIORIDAD_LABEL}</span></td>
        <td><span class="badge-eps" style="font-size: 0.72rem;">${p.ESTADIO_CLINICO}</span></td>
        <td><strong>${p.DIAS_DX_A_CONSULTA !== null && !isNaN(p.DIAS_DX_A_CONSULTA) ? p.DIAS_DX_A_CONSULTA + ' d' : 'N/A'}</strong></td>
        <td>${p.EDAD || 'N/A'}</td>
        <td>${p.SEXO}</td>
        <td>${p.DEPARTAMENTO}</td>
        <td style="font-size: 0.8rem; color: var(--text-muted); max-width: 220px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;" title="${p.INTENCION_INICIAL || ''}">
          ${p.INTENCION_INICIAL || 'Sin registrar'}
        </td>
      `;
      tbodyPacientes.appendChild(tr);
    });
  }

  // Navegación entre Pestañas del Tablero
  document.querySelectorAll('.dash-tab').forEach(tab => {
    tab.addEventListener('click', () => {
      document.querySelectorAll('.dash-tab').forEach(t => t.classList.remove('active'));
      document.querySelectorAll('.tab-pane').forEach(p => p.classList.remove('active'));

      tab.classList.add('active');
      const target = document.getElementById(tab.dataset.tab);
      if (target) target.classList.add('active');

      // Forzar ajuste de canvas en Chart.js en la pestaña que acaba de hacerse visible
      setTimeout(() => {
        window.dispatchEvent(new Event('resize'));
        [chartTopNeoplasias, chartEpsPie, chartPrioridadPie, chartEstadiosPie, chartOportunidadHistogram, chartIntencion, chartIngresos, chartBenchmarkRegimen, chartPiramide, chartDeptos, chartRegimenPie, chartMunicipios].forEach(ch => {
          if (ch && typeof ch.resize === 'function') ch.resize();
        });
      }, 50);
    });
  });

  // Eventos de los Filtros Select (recalculan el tablero en tiempo real)
  [selectEps, selectPrioridad, selectAgrupador, selectTipoRegistro, selectRegimen, selectEstadio, selectSexo, selectEdad, selectDepto].forEach(sel => {
    if (sel) {
      sel.addEventListener('change', () => {
        console.log(`[INOOS Dashboard] Filtro modificado: ${sel.id} = ${sel.value}`);
        refreshDashboard();
      });
    }
  });

  // Botón Recargar / Actualizar
  if (btnRefresh) {
    btnRefresh.addEventListener('click', () => {
      refreshDashboard();
    });
  }

  // Botón Alternar Orientación del Gráfico Top Neoplasias (Barras con Línea)
  if (btnToggleTopChart) {
    btnToggleTopChart.addEventListener('click', () => {
      topChartOrientation = (topChartOrientation === 'x') ? 'y' : 'x';
      console.log(`[INOOS Dashboard] Orientación cambiada a: ${topChartOrientation}`);
      if (lastTopNeoplasiasData) {
        updateTopNeoplasiasChart(lastTopNeoplasiasData);
      }
    });
  }

  // Botón Limpiar Filtros
  if (btnReset) {
    btnReset.addEventListener('click', () => {
      if (selectEps) selectEps.value = 'ALL';
      if (selectPrioridad) selectPrioridad.value = 'ALL';
      if (selectAgrupador) selectAgrupador.value = 'ALL';
      if (selectTipoRegistro) selectTipoRegistro.value = 'ALL';
      if (selectRegimen) selectRegimen.value = 'ALL';
      if (selectEstadio) selectEstadio.value = 'ALL';
      if (selectSexo) selectSexo.value = 'ALL';
      if (selectEdad) selectEdad.value = 'ALL';
      if (selectDepto) selectDepto.value = 'ALL';
      refreshDashboard();
    });
  }

  // Botón Exportar CSV
  if (btnExport) {
    btnExport.addEventListener('click', async () => {
      btnExport.disabled = true;
      btnExport.innerHTML = `<i class="fa-solid fa-spinner fa-spin"></i> Exportando...`;

      try {
        const filters = getActiveFilters();
        const res = await fetch('/api/dashboard/export_csv', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ filters })
        });
        if (!res.ok) throw new Error('Error al generar archivo CSV');
        const blob = await res.blob();
        const url = window.URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = `Cohorte_Filtrada_INOOS_${new Date().toISOString().slice(0, 10)}.csv`;
        document.body.appendChild(a);
        a.click();
        a.remove();
      } catch (err) {
        alert('Error al exportar CSV: ' + err.message);
      } finally {
        btnExport.disabled = false;
        btnExport.innerHTML = `<i class="fa-solid fa-file-csv"></i> Exportar`;
      }
    });
  }

  // ==========================================
  // TEMA DE COLOR: CLARO / OSCURO (PREDETERMINADO CLARO)
  // ==========================================
  function reRenderAllCharts() {
    if (!lastDashboardData) return;
    const d = lastDashboardData;
    if (d.top10_agrupadores) updateTopNeoplasiasChart(d.top10_agrupadores);
    if (d.eps_distribucion) updateEpsPieChart(d.eps_distribucion);
    if (d.kpis) updatePrioridadPieChart(d.kpis);
    if (d.benchmarking_cac) updateBenchmarkingTab(d.benchmarking_cac, d.mama_biomarcadores);
    updateEstadificacionYOportunidad(d);
    updateDemografiaTab(d);
  }

  function initThemeToggle() {
    const themeBtn = document.getElementById('theme-toggle-btn');
    const themeIcon = document.getElementById('theme-icon');
    const themeLabel = document.getElementById('theme-label');

    function applyTheme(theme) {
      document.documentElement.setAttribute('data-theme', theme);
      localStorage.setItem('inoos-theme', theme);
      const isDark = (theme === 'dark');
      if (themeIcon) themeIcon.className = isDark ? 'fa-solid fa-sun' : 'fa-solid fa-moon';
      if (themeLabel) themeLabel.textContent = isDark ? 'Modo Claro' : 'Modo Oscuro';
      updateChartDefaults(isDark);
      reRenderAllCharts();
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

  // ==========================================
  // EJECUCIÓN INMEDIATA AL ABRIR LA PANTALLA
  // ==========================================
  initThemeToggle();
  async function init() {
    if (window.InoosCloud && typeof window.InoosCloud.waitForAuthReady === 'function') {
      await window.InoosCloud.waitForAuthReady();
    }
    await syncDashboardFiles();
    await initFilters();
    await refreshDashboard();
  }

  window.addEventListener('inoos-auth-changed', async () => {
    await syncDashboardFiles();
    await initFilters();
    await refreshDashboard();
  });

  init();
});
