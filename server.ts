import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import express, { type Request, type Response } from 'express';
import multer from 'multer';
import {
  ClinicalDataEngine,
  MESES_NOMBRES,
  detectarMesAnoArchivo,
} from './src/dataEngine.ts';
import {
  DashboardEngine,
  sanitizeForJson,
  type DashboardFilters,
} from './src/dashboardEngine.ts';
import { generateBoardReportPptx } from './src/reportGenerator.ts';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const UPLOAD_FOLDER = path.join(__dirname, 'uploads');
const REPORTS_FOLDER = path.join(UPLOAD_FOLDER, 'reports');
fs.mkdirSync(UPLOAD_FOLDER, { recursive: true });
fs.mkdirSync(REPORTS_FOLDER, { recursive: true });

const DEFAULT_EXCEL = 'BD pacientes Inoos SEPTIEMBRE 2026 .xlsx';
const DEFAULT_OUTPUT = 'Informe_Junta_Directiva_Generado.pptx';

const ACTIVE_STATE_FILE = path.join(UPLOAD_FOLDER, 'active_state.json');
const MONTHLY_REGISTRY_FILE = path.join(UPLOAD_FOLDER, 'monthly_registry.json');

interface ActiveState {
  filepath: string | null;
  filename: string | null;
  mes: string;
  ano: number;
  is_default: boolean;
  sin_base: boolean;
}

interface MonthlyEntry {
  key: string;
  mes: string;
  ano: number;
  filename: string;
  filepath: string;
  is_default: boolean;
  updated_at: string;
  total_registros?: number;
}

type MonthlyRegistry = Record<string, MonthlyEntry>;

const CURRENT_ACTIVE: ActiveState = {
  filepath: null,
  filename: null,
  mes: 'Septiembre',
  ano: 2026,
  is_default: false,
  sin_base: true,
};

const ENGINE_CACHE = new Map<string, ClinicalDataEngine>();
const DASHBOARD_ENGINE_CACHE = new Map<string, DashboardEngine>();

function saveActiveState(state: ActiveState): void {
  try {
    fs.mkdirSync(UPLOAD_FOLDER, { recursive: true });
    fs.writeFileSync(ACTIVE_STATE_FILE, JSON.stringify(state, null, 2), 'utf-8');
  } catch (err) {
    console.warn('[WARN] No se pudo guardar active_state.json:', err);
  }
}

function saveMonthlyRegistry(registry: MonthlyRegistry): void {
  try {
    fs.mkdirSync(UPLOAD_FOLDER, { recursive: true });
    fs.writeFileSync(MONTHLY_REGISTRY_FILE, JSON.stringify(registry, null, 2), 'utf-8');
  } catch (err) {
    console.warn('[WARN] Error guardando monthly_registry.json:', err);
  }
}

const SUPPORTED_EXCEL_EXTS = ['.xlsx', '.xlsm', '.xls', '.xlsb'];

function isSupportedExcelFilename(name: string): boolean {
  const lower = String(name || '').toLowerCase();
  return SUPPORTED_EXCEL_EXTS.some((ext) => lower.endsWith(ext));
}

function sanitizeUploadFilename(rawName: string): string {
  const base = path.basename(rawName || 'base_oncologica.xlsx').replace(/[\r\n<>:"/\\|?*]/g, '_').trim();
  return base || 'base_oncologica.xlsx';
}

function loadMonthlyRegistry(): MonthlyRegistry {
  let registry: MonthlyRegistry = {};
  if (fs.existsSync(MONTHLY_REGISTRY_FILE)) {
    try {
      registry = JSON.parse(fs.readFileSync(MONTHLY_REGISTRY_FILE, 'utf-8')) as MonthlyRegistry;
    } catch (err) {
      console.warn('[WARN] Error leyendo monthly_registry.json:', err);
    }
  }

  let updated = false;

  // 1. Base default en raíz si existe
  const defaultExcelPath = path.join(__dirname, DEFAULT_EXCEL);
  if (fs.existsSync(defaultExcelPath)) {
    const { mes, ano } = detectarMesAnoArchivo(DEFAULT_EXCEL);
    const k = `${ano}_${mes.toLowerCase()}`;
    if (!registry[k]) {
      const stat = fs.statSync(defaultExcelPath);
      registry[k] = {
        key: k,
        mes,
        ano,
        filename: DEFAULT_EXCEL,
        filepath: path.resolve(defaultExcelPath),
        is_default: true,
        updated_at: stat.mtime.toISOString(),
      };
      updated = true;
    }
  }

  // 2. Archivos presentes en uploads/
  if (fs.existsSync(UPLOAD_FOLDER)) {
    for (const f of fs.readdirSync(UPLOAD_FOLDER)) {
      if (isSupportedExcelFilename(f) && !f.startsWith('~$') && !f.startsWith('__tmp_')) {
        const fpath = path.join(UPLOAD_FOLDER, f);
        const { mes, ano } = detectarMesAnoArchivo(f);
        const k = `${ano}_${mes.toLowerCase()}`;
        if (!registry[k] || !fs.existsSync(registry[k].filepath)) {
          const stat = fs.statSync(fpath);
          registry[k] = {
            key: k,
            mes,
            ano,
            filename: f,
            filepath: path.resolve(fpath),
            is_default: false,
            updated_at: stat.mtime.toISOString(),
          };
          updated = true;
        }
      }
    }
  }

  // 3. Limpiar entradas de archivos borrados
  for (const [k, v] of Object.entries(registry)) {
    if (!v.filepath || !fs.existsSync(v.filepath)) {
      delete registry[k];
      updated = true;
    }
  }

  if (updated) {
    saveMonthlyRegistry(registry);
  }
  return registry;
}

function getActiveState(): ActiveState {
  if (fs.existsSync(ACTIVE_STATE_FILE)) {
    try {
      const state = JSON.parse(fs.readFileSync(ACTIVE_STATE_FILE, 'utf-8')) as ActiveState;
      if (state.filepath && fs.existsSync(state.filepath)) {
        Object.assign(CURRENT_ACTIVE, state);
        return state;
      }
    } catch (err) {
      console.warn('[WARN] Error leyendo active_state.json:', err);
    }
  }

  const registry = loadMonthlyRegistry();
  const entries = Object.values(registry);
  if (entries.length > 0) {
    entries.sort((a, b) => {
      if (b.ano !== a.ano) return b.ano - a.ano;
      return (b.updated_at || '').localeCompare(a.updated_at || '');
    });
    const best = entries[0];
    const state: ActiveState = {
      filepath: best.filepath,
      filename: best.filename,
      mes: best.mes,
      ano: best.ano,
      is_default: Boolean(best.is_default),
      sin_base: false,
    };
    saveActiveState(state);
    Object.assign(CURRENT_ACTIVE, state);
    return state;
  }

  const defaultExcelPath = path.join(__dirname, DEFAULT_EXCEL);
  if (fs.existsSync(defaultExcelPath)) {
    const { mes, ano } = detectarMesAnoArchivo(DEFAULT_EXCEL);
    const state: ActiveState = {
      filepath: path.resolve(defaultExcelPath),
      filename: DEFAULT_EXCEL,
      mes,
      ano,
      is_default: true,
      sin_base: false,
    };
    saveActiveState(state);
    Object.assign(CURRENT_ACTIVE, state);
    return state;
  }

  const emptyState: ActiveState = {
    filepath: null,
    filename: null,
    mes: 'Septiembre',
    ano: 2026,
    is_default: false,
    sin_base: true,
  };
  Object.assign(CURRENT_ACTIVE, emptyState);
  return emptyState;
}

function resolveAllowedExcelPath(inputPath?: string | null): string | null {
  if (!inputPath) return null;
  const resolved = path.isAbsolute(inputPath) ? path.resolve(inputPath) : null;
  const allowedRoots = [path.resolve(UPLOAD_FOLDER), path.resolve(__dirname)];

  if (resolved && fs.existsSync(resolved)) {
    if (allowedRoots.some((root) => resolved === root || resolved.startsWith(root + path.sep))) {
      return resolved;
    }
    return null;
  }

  const baseName = path.basename(inputPath);
  const pUploads = path.join(UPLOAD_FOLDER, baseName);
  if (fs.existsSync(pUploads)) return path.resolve(pUploads);

  const pRoot = path.join(__dirname, baseName);
  if (fs.existsSync(pRoot)) return path.resolve(pRoot);

  return null;
}

function getEngine(excelPath?: string | null, mesCorte?: string | null, anoCorte?: number | null): ClinicalDataEngine | null {
  const active = getActiveState();
  const rawPath = excelPath || active.filepath;
  const resolvedPath = resolveAllowedExcelPath(rawPath);
  if (!resolvedPath) return null;

  const detected = detectarMesAnoArchivo(path.basename(resolvedPath));
  const mes = mesCorte || active.mes || detected.mes || 'Septiembre';
  const ano = Number(anoCorte || active.ano || detected.ano || 2026);

  const stat = fs.statSync(resolvedPath);
  const key = `${resolvedPath}_${stat.mtimeMs}_${mes}_${ano}`;
  let engine = ENGINE_CACHE.get(key);
  if (!engine) {
    engine = new ClinicalDataEngine(resolvedPath, mes, ano);
    ENGINE_CACHE.set(key, engine);
  }
  return engine;
}

function getDashboardEngine(excelPath?: string | null): DashboardEngine | null {
  const active = getActiveState();
  const resolvedPath = resolveAllowedExcelPath(excelPath || active.filepath);
  if (!resolvedPath) return null;

  const engine = getEngine(resolvedPath, active.mes, active.ano);
  if (!engine) return null;

  const stat = fs.statSync(resolvedPath);
  const cacheKey = `${resolvedPath}_${stat.mtimeMs}_${active.mes}_${active.ano}`;
  let dash = DASHBOARD_ENGINE_CACHE.get(cacheKey);
  if (!dash) {
    dash = new DashboardEngine(engine);
    DASHBOARD_ENGINE_CACHE.set(cacheKey, dash);
  }
  return dash;
}

function clearCachesForPath(targetPath: string): void {
  for (const key of ENGINE_CACHE.keys()) {
    if (key.includes(targetPath)) ENGINE_CACHE.delete(key);
  }
  for (const key of DASHBOARD_ENGINE_CACHE.keys()) {
    if (key.includes(targetPath)) DASHBOARD_ENGINE_CACHE.delete(key);
  }
}

// Configure Multer for Excel uploads
const storage = multer.diskStorage({
  destination: (_req, _file, cb) => {
    fs.mkdirSync(UPLOAD_FOLDER, { recursive: true });
    cb(null, UPLOAD_FOLDER);
  },
  filename: (_req, file, cb) => {
    const safeName = sanitizeUploadFilename(file.originalname || 'base_oncologica.xlsx');
    cb(null, `__tmp_${Date.now()}_${safeName}`);
  },
});

const upload = multer({
  storage,
  limits: { fileSize: 200 * 1024 * 1024 },
});

const app = express();
app.set('view engine', 'ejs');
app.set('views', path.join(__dirname, 'views'));

app.use(express.json({ limit: '50mb' }));
app.use(express.urlencoded({ extended: true }));
app.use('/static', express.static(path.join(__dirname, 'static')));

app.get('/firebase-applet-config.json', (_req: Request, res: Response) => {
  const cfgPath = path.join(__dirname, 'firebase-applet-config.json');
  if (!fs.existsSync(cfgPath)) {
    res.status(404).json({ error: 'Firebase configuration not found' });
    return;
  }
  res.setHeader('Cache-Control', 'no-cache');
  res.sendFile(cfgPath);
});

// ==========================================
// VISTAS HTML (EJS)
// ==========================================
app.get('/', (_req: Request, res: Response) => {
  const active = getActiveState();
  const displayName = active.filename || 'Ningún archivo cargado aún';
  res.render('index', { default_excel: displayName, active_state: active });
});

app.get('/dashboard', (_req: Request, res: Response) => {
  const active = getActiveState();
  const displayName = active.filename || 'Ningún archivo cargado aún';
  res.render('dashboard', { default_excel: displayName, active_state: active });
});

// ==========================================
// API REST DE GESTIÓN DE BASES Y REPORTES
// ==========================================
app.get('/api/files', (_req: Request, res: Response) => {
  const registry = loadMonthlyRegistry();
  const active = getActiveState();

  const files = Object.entries(registry)
    .sort((a, b) => {
      if (b[1].ano !== a[1].ano) return b[1].ano - a[1].ano;
      return (b[1].updated_at || '').localeCompare(a[1].updated_at || '');
    })
    .map(([k, item]) => ({
      key: k,
      filename: item.filename,
      filepath: item.filepath,
      mes: item.mes,
      ano: item.ano,
      is_default: Boolean(item.is_default),
      is_active: active.filepath === item.filepath,
      total_registros: item.total_registros || 0,
    }));

  res.json({
    status: 'success',
    active,
    files,
    monthly_registry: registry,
  });
});

app.post('/api/set_active_file', (req: Request, res: Response) => {
  const data = (req.body || {}) as Record<string, unknown>;
  let reqFilepath = (data.filepath || data.filename) as string | undefined;
  const reqMes = data.mes as string | undefined;
  const reqAno = data.ano as number | string | undefined;

  const registry = loadMonthlyRegistry();
  if (reqMes && reqAno && !reqFilepath) {
    const k = `${reqAno}_${reqMes.toLowerCase()}`;
    if (registry[k]) reqFilepath = registry[k].filepath;
  }

  if (!reqFilepath) {
    res.status(400).json({ error: 'Ruta o periodo no especificado' });
    return;
  }

  const resolved = resolveAllowedExcelPath(reqFilepath);
  if (!resolved) {
    res.status(404).json({ error: `Archivo no existe: ${reqFilepath}` });
    return;
  }

  const filename = path.basename(resolved);
  const detected = detectarMesAnoArchivo(filename);
  const mesFinal = reqMes || detected.mes;
  const anoFinal = reqAno ? parseInt(String(reqAno), 10) || detected.ano : detected.ano;

  const newState: ActiveState = {
    filepath: resolved,
    filename,
    mes: mesFinal,
    ano: anoFinal,
    is_default: filename === DEFAULT_EXCEL,
    sin_base: false,
  };
  saveActiveState(newState);
  Object.assign(CURRENT_ACTIVE, newState);

  try {
    const engine = getEngine(resolved, mesFinal, anoFinal);
    res.json({
      status: 'success',
      active: newState,
      total_registros: engine ? engine.records.length : 0,
    });
  } catch (err) {
    res.status(500).json({ error: `Error al indexar archivo: ${(err as Error).message}` });
  }
});

app.post('/api/delete_monthly_base', (req: Request, res: Response) => {
  const data = (req.body || {}) as Record<string, unknown>;
  const key = data.key as string | undefined;
  const filepath = data.filepath as string | undefined;
  const mes = data.mes as string | undefined;
  const ano = data.ano as number | string | undefined;

  const registry = loadMonthlyRegistry();
  let targetKey: string | null = null;

  if (key && registry[key]) {
    targetKey = key;
  } else if (mes && ano) {
    const k = `${ano}_${mes.toLowerCase()}`;
    if (registry[k]) targetKey = k;
  } else if (filepath) {
    for (const [k, v] of Object.entries(registry)) {
      if (v.filepath === filepath || v.filename === filepath) {
        targetKey = k;
        break;
      }
    }
  }

  if (!targetKey || !registry[targetKey]) {
    res.status(404).json({ error: 'Base de datos no encontrada para este periodo' });
    return;
  }

  const item = registry[targetKey];
  const targetFile = item.filepath;

  if (targetFile && fs.existsSync(targetFile) && !item.is_default) {
    try {
      fs.unlinkSync(targetFile);
    } catch (err) {
      console.warn('[WARN] Error eliminando archivo físico:', err);
    }
  }

  delete registry[targetKey];
  saveMonthlyRegistry(registry);

  if (targetFile) {
    clearCachesForPath(targetFile);
  }

  const activePath = CURRENT_ACTIVE.filepath;
  if (targetFile && activePath && path.resolve(targetFile) === path.resolve(activePath)) {
    if (fs.existsSync(ACTIVE_STATE_FILE)) {
      fs.unlinkSync(ACTIVE_STATE_FILE);
    }
  }

  const newActive = getActiveState();
  res.json({
    status: 'success',
    message: `Base de ${item.mes} ${item.ano} eliminada. Puedes cargar un archivo nuevo para este mes.`,
    active: newActive,
    monthly_registry: registry,
  });
});

app.get('/api/kpis', (req: Request, res: Response) => {
  const active = getActiveState();
  const queryExcel = typeof req.query.excel === 'string' ? req.query.excel : undefined;
  const excelPath = resolveAllowedExcelPath(queryExcel || active.filepath);

  if (!excelPath) {
    res.status(404).json({ error: 'No hay base de datos activa cargada', status: 'no_file' });
    return;
  }

  const mes = (typeof req.query.mes === 'string' && req.query.mes) || active.mes || 'Septiembre';
  const ano = parseInt(String(req.query.ano || active.ano || 2026), 10) || 2026;

  try {
    const engine = getEngine(excelPath, mes, ano);
    if (!engine) {
      res.status(404).json({ error: `Archivo Excel no encontrado: ${excelPath}` });
      return;
    }

    const totalRegistros = engine.records.length;
    const epsCounts: Record<string, number> = {};
    let priorizados = 0;
    const tumorCounts = new Map<string, number>();

    for (const r of engine.records) {
      epsCounts[r.EPS_CANONICA] = (epsCounts[r.EPS_CANONICA] || 0) + 1;
      if (r.ES_PRIORIZADO) priorizados++;
      tumorCounts.set(r.AGRUPADOR, (tumorCounts.get(r.AGRUPADOR) || 0) + 1);
    }

    // Sort epsCounts descending
    const sortedEps: Record<string, number> = {};
    for (const [k, v] of Object.entries(epsCounts).sort((a, b) => b[1] - a[1])) {
      sortedEps[k] = v;
    }

    const topTumores: Record<string, number> = {};
    for (const [k, v] of Array.from(tumorCounts.entries()).sort((a, b) => b[1] - a[1]).slice(0, 5)) {
      topTumores[k] = v;
    }

    res.json({
      status: 'success',
      active_filename: path.basename(excelPath),
      active_filepath: excelPath,
      mes,
      ano,
      corte_display: `Corte: ${mes} ${ano}`,
      total_registros: totalRegistros,
      duplicados_preservados: true,
      eps_distribucion: sortedEps,
      prioridad_distribucion: {
        Priorizados: priorizados,
        'No Priorizados': totalRegistros - priorizados,
      },
      top_tumores: topTumores,
      poblaciones: engine.poblaciones,
    });
  } catch (err) {
    res.status(500).json({ error: `Error calculando KPIs: ${(err as Error).message}` });
  }
});

app.post('/api/upload', (req: Request, res: Response) => {
  upload.single('file')(req, res, (uploadErr: unknown) => {
    if (uploadErr) {
      const errObj = uploadErr as { code?: string; message?: string };
      if (errObj.code === 'LIMIT_FILE_SIZE') {
        res.status(413).json({
          status: 'error',
          error: 'El archivo supera el límite máximo permitido de 200 MB.',
        });
        return;
      }
      res.status(400).json({
        status: 'error',
        error: `Error al recibir el archivo en el servidor: ${errObj.message || 'fallo en la subida multiparte'}`,
      });
      return;
    }

    const file = req.file;
    if (!file) {
      res.status(400).json({ status: 'error', error: 'No se envió ningún archivo.' });
      return;
    }

    const cleanupTempFile = (targetPath: string) => {
      try {
        if (targetPath && fs.existsSync(targetPath)) fs.unlinkSync(targetPath);
      } catch {
        // ignore cleanup errors
      }
    };

    const tempPathAbs = path.resolve(file.path);
    const cleanOrigName = sanitizeUploadFilename(file.originalname);

    if (!isSupportedExcelFilename(cleanOrigName)) {
      cleanupTempFile(tempPathAbs);
      res.status(400).json({
        status: 'error',
        error: `Formato no soportado ("${cleanOrigName}"). Sube un archivo Excel válido (.xlsx, .xlsm, .xls o .xlsb).`,
      });
      return;
    }

    const reqMes = typeof req.body?.mes === 'string' ? req.body.mes : undefined;
    const reqAno = req.body?.ano;
    const detected = detectarMesAnoArchivo(cleanOrigName);

    const mesFinal = reqMes && MESES_NOMBRES.includes(reqMes) ? reqMes : detected.mes;
    const parsedAno = reqAno ? parseInt(String(reqAno), 10) : NaN;
    const anoFinal = Number.isFinite(parsedAno) ? parsedAno : detected.ano;

    // 1. Validar y parsear el archivo temporal ANTES de modificar el estado activo o el catálogo
    let engine: ClinicalDataEngine;
    try {
      engine = new ClinicalDataEngine(tempPathAbs, mesFinal, anoFinal);
    } catch (err) {
      console.error('[INOOS] Error al procesar Excel:', err);
      cleanupTempFile(tempPathAbs);
      res.status(422).json({
        status: 'error',
        error: (err as Error).message || 'Error desconocido al analizar el archivo Excel.',
      });
      return;
    }

    // 2. Promover archivo temporal validado al nombre definitivo en uploads/
    const finalPathAbs = path.resolve(path.join(UPLOAD_FOLDER, cleanOrigName));
    try {
      clearCachesForPath(finalPathAbs);
      if (fs.existsSync(finalPathAbs) && finalPathAbs !== tempPathAbs) {
        fs.unlinkSync(finalPathAbs);
      }
      fs.renameSync(tempPathAbs, finalPathAbs);
    } catch (moveErr) {
      console.error('[INOOS] Error moviendo archivo validado:', moveErr);
      cleanupTempFile(tempPathAbs);
      res.status(500).json({
        status: 'error',
        error: `No se pudo almacenar el archivo validado en el servidor: ${(moveErr as Error).message}`,
      });
      return;
    }

    const stat = fs.statSync(finalPathAbs);
    const cacheKey = `${finalPathAbs}_${stat.mtimeMs}_${mesFinal}_${anoFinal}`;
    ENGINE_CACHE.set(cacheKey, engine);

    const totalReg = engine.records.length;
    const registry = loadMonthlyRegistry();
    const monthKey = `${anoFinal}_${mesFinal.toLowerCase()}`;
    registry[monthKey] = {
      key: monthKey,
      mes: mesFinal,
      ano: anoFinal,
      filename: cleanOrigName,
      filepath: finalPathAbs,
      is_default: false,
      updated_at: new Date().toISOString(),
      total_registros: totalReg,
    };
    saveMonthlyRegistry(registry);

    const newState: ActiveState = {
      filepath: finalPathAbs,
      filename: cleanOrigName,
      mes: mesFinal,
      ano: anoFinal,
      is_default: false,
      sin_base: false,
    };
    saveActiveState(newState);
    Object.assign(CURRENT_ACTIVE, newState);

    res.json({
      status: 'success',
      message: `Base de ${mesFinal} ${anoFinal} cargada e indexada correctamente`,
      filename: cleanOrigName,
      filepath: finalPathAbs,
      detected_mes: mesFinal,
      detected_ano: anoFinal,
      corte_display: `Corte: ${mesFinal} ${anoFinal}`,
      total_registros: totalReg,
      sheet_name: engine.targetSheetName,
      header_row: engine.headerRowNumber,
      month_key: monthKey,
      monthly_registry: registry,
    });
  });
});

app.post('/api/generate', async (req: Request, res: Response) => {
  const data = (req.body || {}) as Record<string, unknown>;
  const active = getActiveState();
  const mes = (data.mes as string) || active.mes || 'Septiembre';
  const ano = parseInt(String(data.ano || active.ano || 2026), 10) || 2026;
  const excelPath = resolveAllowedExcelPath((data.excel_path as string | undefined) || active.filepath);

  if (!excelPath) {
    res.status(404).json({ error: 'No hay base de datos activa cargada para generar el informe' });
    return;
  }

  const safeMes = mes.replace(/[^a-zA-Z0-9_-]/g, '');
  const outName = `Informe_Junta_Directiva_${safeMes}_${ano}.pptx`;
  const outputPath = path.join(REPORTS_FOLDER, outName);

  try {
    const engine = getEngine(excelPath, mes, ano);
    if (!engine) {
      res.status(404).json({ error: `Base de datos no encontrada: ${excelPath}` });
      return;
    }

    const result = await generateBoardReportPptx(engine, outputPath, mes, ano);
    res.json({
      status: 'success',
      message: 'Informe de Junta Directiva generado con éxito',
      output_filename: outName,
      duration_seconds: result.durationSeconds,
      file_size_mb: result.fileSizeMb,
      slides_count: result.slidesCount,
    });
  } catch (err) {
    console.error('[INOOS] Error generando PPTX:', err);
    res.status(500).json({ error: `Fallo en la generación: ${(err as Error).message}` });
  }
});

app.get('/api/download/:filename', (req: Request, res: Response) => {
  const safeName = path.basename(String(req.params.filename || DEFAULT_OUTPUT));
  let filePath = path.join(REPORTS_FOLDER, safeName);
  if (!fs.existsSync(filePath)) {
    filePath = path.join(__dirname, safeName);
  }
  if (!fs.existsSync(filePath)) {
    filePath = path.join(REPORTS_FOLDER, DEFAULT_OUTPUT);
  }
  if (!fs.existsSync(filePath)) {
    res.status(404).send('Archivo no encontrado');
    return;
  }
  res.download(filePath, safeName);
});

app.get('/api/test', (_req: Request, res: Response) => {
  const active = getActiveState();
  const engine = getEngine(active.filepath, active.mes, active.ano);
  if (!engine) {
    res.status(404).json({ error: 'No hay base de datos cargada para auditar' });
    return;
  }

  const dash = new DashboardEngine(engine);
  const metrics = dash.calculateDashboardMetrics({}) as Record<string, any>;
  const kpis = metrics.kpis || {};
  const total = engine.records.length;

  const checks: boolean[] = [
    total > 0,
    kpis.total_filtrados === total,
    kpis.priorizados_count + kpis.no_priorizados_count === total,
    kpis.prevalentes_count + kpis.incidentes_count === total,
    (metrics.eps_distribucion?.casos || []).reduce((a: number, b: number) => a + b, 0) === total,
    (metrics.regimen_distribucion?.casos || []).reduce((a: number, b: number) => a + b, 0) === total,
    (metrics.estadios?.casos || []).reduce((a: number, b: number) => a + b, 0) === total,
    (metrics.agrupadores_todos || []).reduce((a: number, b: { casos: number }) => a + b.casos, 0) === total,
    typeof kpis.tasa_prevalencia === 'number' && Number.isFinite(kpis.tasa_prevalencia),
    typeof kpis.estadio_temprano_pct === 'number' && kpis.estadio_temprano_pct >= 0 && kpis.estadio_temprano_pct <= 100,
    typeof kpis.oportunidad_mediana_dias === 'number' && kpis.oportunidad_mediana_dias >= 0,
    Array.isArray(metrics.pacientes_sample) && metrics.pacientes_sample.length <= 100,
  ];

  const totalPruebas = checks.length;
  const exitosas = checks.filter(Boolean).length;
  const discrepancias = totalPruebas - exitosas;
  const porcentajeConcordancia = Number(((exitosas / totalPruebas) * 100).toFixed(2));

  res.json({
    status: 'success',
    total_pruebas: totalPruebas,
    exitosas,
    discrepancias,
    porcentaje_concordancia: porcentajeConcordancia,
  });
});

// ==========================================
// RUTAS DEL TABLERO DE MANDO (DASHBOARD)
// ==========================================
app.get('/api/dashboard/filters', (req: Request, res: Response) => {
  const active = getActiveState();
  const queryExcel = typeof req.query.excel === 'string' ? req.query.excel : undefined;
  const excelPath = resolveAllowedExcelPath(queryExcel || active.filepath);
  if (!excelPath) {
    res.status(404).json({ error: 'No hay base de datos activa cargada', sin_base: true });
    return;
  }

  try {
    const dash = getDashboardEngine(excelPath);
    if (!dash) {
      res.status(404).json({ error: 'Motor de datos no disponible para este archivo', sin_base: true });
      return;
    }
    const opts = {
      ...dash.getFilterOptions(),
      active_filename: path.basename(excelPath),
    };
    const cleanPayload = sanitizeForJson({ status: 'success', options: opts });
    res.json(cleanPayload);
  } catch (err) {
    res.status(500).json({ error: `Error cargando filtros: ${(err as Error).message}` });
  }
});

app.post('/api/dashboard/data', (req: Request, res: Response) => {
  const body = (req.body || {}) as { excel?: string; filters?: DashboardFilters };
  const active = getActiveState();
  const excelPath = resolveAllowedExcelPath(body.excel || active.filepath);

  if (!excelPath) {
    res.status(404).json({ error: 'No hay base de datos activa cargada', sin_base: true });
    return;
  }

  try {
    const dash = getDashboardEngine(excelPath);
    if (!dash) {
      res.status(404).json({ error: 'Motor de datos no disponible para este archivo', sin_base: true });
      return;
    }

    const data = dash.calculateDashboardMetrics(body.filters || {});
    data.active_filename = path.basename(excelPath);
    res.json(sanitizeForJson(data));
  } catch (err) {
    console.error('[INOOS] Error calculando métricas del dashboard:', err);
    res.status(500).json({ error: `Error calculando métricas: ${(err as Error).message}` });
  }
});

app.post('/api/dashboard/export_csv', (req: Request, res: Response) => {
  const body = (req.body || {}) as { excel?: string; filters?: DashboardFilters };
  const active = getActiveState();
  const excelPath = resolveAllowedExcelPath(body.excel || active.filepath);

  if (!excelPath) {
    res.status(404).json({ error: 'No hay base de datos activa cargada' });
    return;
  }

  try {
    const dash = getDashboardEngine(excelPath);
    if (!dash) {
      res.status(404).json({ error: 'Motor de datos no disponible para este archivo' });
      return;
    }

    const csv = dash.exportFilteredCsv(body.filters || {});
    const filename = `Cohorte_Filtrada_${active.mes || 'Corte'}_${active.ano || 2026}.csv`;
    res.setHeader('Content-Type', 'text/csv; charset=utf-8');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    res.send(csv);
  } catch (err) {
    res.status(500).json({ error: `Error exportando CSV: ${(err as Error).message}` });
  }
});

const PORT = Number(process.env.PORT) || 3000;
const HOST = '0.0.0.0';

app.listen(PORT, HOST, () => {
  console.log(`\n============================================================`);
  console.log(` [INOOS] Servidor Web INOOS Iniciado Exitosamente (Node.js)`);
  console.log(` Accede desde tu navegador en: http://localhost:${PORT}`);
  console.log(`============================================================\n`);

  try {
    const active = getActiveState();
    if (active.filepath && fs.existsSync(active.filepath)) {
      console.log(`[*] Pre-calentando base de datos (${active.filename})...`);
      getDashboardEngine(active.filepath);
      console.log(`[OK] Motor clínico listo en memoria.`);
    } else {
      console.log(`[*] Servidor iniciado listo para recibir cargue de base de datos.`);
    }
  } catch (err) {
    console.warn('[Aviso] Pre-calentamiento diferido:', (err as Error).message);
  }
});
