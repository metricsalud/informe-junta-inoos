import fs from 'node:fs';
import path from 'node:path';
import * as XLSXModule from 'xlsx';

const XLSX = (
  (XLSXModule as unknown as { default?: typeof XLSXModule }).default ?? XLSXModule
) as typeof XLSXModule;

export const MESES_NOMBRES = [
  'Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio',
  'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre',
];

export const EDAD_LABELS = ['< 18', '18 - 35', '36 - 55', '56 - 70', '> 70'] as const;

export interface ClinicalRecord {
  PACIENTE_ID: string;
  FECHA_INGRESO: string | null;
  ANO_INGRESO: number;
  MES_INGRESO: number;
  EPS_CANONICA: string;
  AGRUPADOR: string;
  ES_PRIORIZADO: boolean;
  FECHA_DX: string | null;
  ANO_DX: number | null;
  MES_DX: number | null;
  EDAD: number | null;
  SEXO: string;
  DEPARTAMENTO: string;
  OBJETIVO_TTO: string;
  REGIMEN: string;
  ESTADIO_CLINICO: string;
  TIPO_REGISTRO: string;
  INTENCION_INICIAL: string;
  DIAS_DX_A_CONSULTA: number | null;
  DIAS_PATOLOGIA: number | null;
  HER2_STATUS: string;
  MUNICIPIO: string;
  RANGO_EDAD: string;
}

export interface PoblacionesMap {
  NACIONAL: number;
  EMSSANAR: number;
  'SALUD TOTAL': number;
  'SANITAS EPS': number;
  FOMAG: number;
  'EPS FAMILIAR': number;
  [key: string]: number;
}

export function stripAccents(str: string): string {
  return str.normalize('NFKD').replace(/[\u0300-\u036f]/g, '');
}

export function detectarMesAnoArchivo(nombreArchivo: string): { mes: string; ano: number } {
  const nombreLimpio = stripAccents(String(nombreArchivo || '')).toUpperCase();
  let mesDetectado: string | null = null;
  for (const m of MESES_NOMBRES) {
    const mAscii = stripAccents(m).toUpperCase();
    if (nombreLimpio.includes(mAscii)) {
      mesDetectado = m;
      break;
    }
  }
  const matchAno = nombreLimpio.match(/\b(202[0-9]|203[0-9])\b/);
  const anoDetectado = matchAno ? parseInt(matchAno[1], 10) : 2026;
  return {
    mes: mesDetectado || 'Septiembre',
    ano: anoDetectado,
  };
}

export function cleanAndDedupColumns(cols: unknown[]): string[] {
  const seen = new Map<string, number>();
  const newCols: string[] = [];

  for (const c of cols) {
    let cClean = String(c ?? '').trim();
    cClean = stripAccents(cClean);
    cClean = cClean.replace(/[^a-zA-Z0-9_]/g, '_');
    cClean = cClean.replace(/_+/g, '_').replace(/^_+|_+$/g, '').toUpperCase();
    if (!cClean) cClean = 'COL';

    const count = seen.get(cClean);
    if (count !== undefined) {
      const nextCount = count + 1;
      seen.set(cClean, nextCount);
      newCols.push(`${cClean}_${nextCount}`);
    } else {
      seen.set(cClean, 0);
      newCols.push(cClean);
    }
  }
  return newCols;
}

export function parseExcelDate(val: unknown): Date | null {
  if (val === null || val === undefined || val === '') return null;
  if (val instanceof Date) {
    return Number.isNaN(val.getTime()) ? null : val;
  }
  if (typeof val === 'number' && Number.isFinite(val)) {
    // Excel serial date (days since 1899-12-30)
    if (val > 1000 && val < 100000) {
      const utcMs = Math.round((val - 25569) * 86400 * 1000);
      const d = new Date(utcMs);
      return Number.isNaN(d.getTime()) ? null : d;
    }
    return null;
  }
  const s = String(val).trim();
  if (!s || s.toUpperCase() === 'NAN' || s.toUpperCase() === 'NAT') return null;

  // Handle DD/MM/YYYY or DD-MM-YYYY
  const dmy = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (dmy) {
    const day = parseInt(dmy[1], 10);
    const month = parseInt(dmy[2], 10);
    const year = parseInt(dmy[3], 10);
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      const d = new Date(Date.UTC(year, month - 1, day));
      return Number.isNaN(d.getTime()) ? null : d;
    }
  }

  const parsed = new Date(s);
  return Number.isNaN(parsed.getTime()) ? null : parsed;
}

function toNumber(val: unknown): number | null {
  if (val === null || val === undefined || val === '') return null;
  if (typeof val === 'number') {
    return Number.isFinite(val) ? val : null;
  }
  const s = String(val).trim().replace(/,/g, '.');
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}

function toIsoDate(d: Date | null): string | null {
  if (!d || Number.isNaN(d.getTime())) return null;
  try {
    return d.toISOString().slice(0, 10);
  } catch {
    return null;
  }
}

function parseMesNumber(val: unknown): number | null {
  const num = toNumber(val);
  if (num !== null && num >= 1 && num <= 12) return Math.trunc(num);
  if (val === null || val === undefined) return null;
  const s = stripAccents(String(val)).trim().toUpperCase();
  if (!s) return null;
  const idx = MESES_NOMBRES.findIndex((m) => {
    const clean = stripAccents(m).toUpperCase();
    return clean === s || clean.startsWith(s.slice(0, 3));
  });
  return idx >= 0 ? idx + 1 : null;
}

function diffDays(later: Date | null, earlier: Date | null): number | null {
  if (!later || !earlier) return null;
  const ms = later.getTime() - earlier.getTime();
  return Math.floor(ms / 86400000);
}

function mapEps(val: string): string {
  const valU = String(val || '').toUpperCase();
  if (valU.includes('SALUD TOTAL')) return 'SALUD TOTAL';
  if (valU.includes('SANITAS')) return 'SANITAS EPS';
  if (valU.includes('EMSSANAR')) return 'EMSSANAR';
  if (valU.includes('FOMAG')) return 'FOMAG';
  if (valU.includes('FAMILIAR')) return 'EPS FAMILIAR';
  if (valU.includes('UNICAUCA')) return 'UNICAUCA';
  if (valU.includes('PARTICULAR')) return 'PARTICULAR';
  return val || 'SIN ASIGNAR';
}

function cleanRegimen(val: unknown): string {
  const v = String(val ?? '').toUpperCase().trim();
  if (!v || v === 'NAN') return 'Otro';
  if (v.includes('SUBSIDIADO') || v.startsWith('S')) return 'Subsidiado';
  if (v.includes('CONTRIBUTIVO') || v.startsWith('C')) return 'Contributivo';
  if (v.includes('ESPECIAL') || v.startsWith('E')) return 'Especial (FOMAG)';
  if (v.includes('PARTICULAR') || v.startsWith('P')) return 'Particular';
  return 'Otro';
}

function cleanEstadio(val: unknown): string {
  const v = stripAccents(String(val ?? '')).toUpperCase().trim();
  if (v.includes('TEMPRANO')) return 'Temprano (Estadios I-II)';
  if (v.includes('TARDIO')) return 'Tardío (Estadio III)';
  if (v.includes('METASTASICO')) return 'Metastásico (Estadio IV)';
  return 'No Estadificado / Otro';
}

function cleanTipoRegistro(val: unknown): string {
  const v = stripAccents(String(val ?? '')).toUpperCase().trim();
  if (v.includes('INCIDENCIA')) return 'Incidencia (Casos Nuevos)';
  return 'Prevalencia (Casos Existentes)';
}

function cleanIntencionInicial(val: unknown): string {
  const v = stripAccents(String(val ?? '')).toUpperCase().trim();
  if (v.includes('CURACION') || v.includes('CURATIV')) return 'Tratamiento Curativo';
  if (v.includes('PALIACION') || v.includes('PALIATIV')) return 'Tratamiento Paliativo';
  if (v.includes('EXPECTANTE') || v.includes('OBSERVACION')) return 'Manejo Expectante / Seguimiento';
  return 'Sin registrar / Desconocido';
}

function cleanHer2(val: unknown): string {
  const v = stripAccents(String(val ?? '')).toUpperCase().trim();
  if (v.includes('+++') || v.includes('POSITIVO') || v.startsWith('1=')) return 'HER2 Positivo (+++)';
  if (v.includes('CERO') || v.includes('NEGATIVO') || v.startsWith('4=') || v.startsWith('3=')) return 'HER2 Negativo';
  if (v.includes('EQUIVOCO') || v.includes('INDETERMINADO') || v.startsWith('2=')) return 'HER2 Equívoco / Indeterminado';
  if (v.includes('NO APLICA') || v.startsWith('98=')) return 'No aplica (No es mama)';
  return 'Desconocido / Sin realizar';
}

function classifyRangoEdad(edad: number | null): string {
  if (edad === null || !Number.isFinite(edad) || edad < 0) return 'Sin dato';
  if (edad < 18) return '< 18';
  if (edad < 36) return '18 - 35';
  if (edad < 56) return '36 - 55';
  if (edad < 71) return '56 - 70';
  if (edad < 150) return '> 70';
  return 'Sin dato';
}

export class ClinicalDataEngine {
  public readonly excelPath: string;
  public readonly mesCorte: string;
  public readonly anoCorte: number;
  public sheetNames: string[] = [];
  public poblaciones: PoblacionesMap = {
    NACIONAL: 623321.0,
    EMSSANAR: 292704.0,
    'SALUD TOTAL': 205650.0,
    'SANITAS EPS': 90503.0,
    FOMAG: 25471.0,
    'EPS FAMILIAR': 8993.0,
  };
  public records: ClinicalRecord[] = [];
  public columns: string[] = [];
  public targetSheetName = '';
  public headerRowNumber = 1;

  constructor(excelPath: string, mesCorte = 'Septiembre', anoCorte = 2026) {
    this.excelPath = excelPath;
    this.mesCorte = mesCorte;
    this.anoCorte = Number(anoCorte) || 2026;
    this.loadData();
  }

  private scoreHeaderColumns(cols: string[]): number {
    const groups = this.getCriticalColumnGroups();
    let score = 0;
    for (const [kwList] of groups) {
      if (kwList.some((kw) => cols.some((c) => c.includes(kw)))) {
        score++;
      }
    }
    return score;
  }

  private getCriticalColumnGroups(): Array<[string[], string]> {
    return [
      [['IDENTIFICACION', 'DOCUMENTO', 'PACIENTE', 'CEDULA', 'NUMERO_ID', 'ID'], 'IDENTIFICACION'],
      [['FECHADEINGRESO', 'FECHA_INGRESO', 'INGRESO', 'FECHA'], 'FECHA_INGRESO'],
      [['ANO', 'ANIO', 'YEAR'], 'ANO'],
      [['MES', 'MONTH'], 'MES'],
      [['NOMBREEPS', 'NOMBRE_EPS', 'EPS', 'ASEGURADOR', 'ENTIDAD'], 'NOMBREEPS'],
      [['AGRUPADOR', 'DIAGNOSTICO', 'TUMOR', 'CIE10', 'NEOPLASIA', 'CANCER'], 'AGRUPADOR'],
    ];
  }

  private loadData(): void {
    if (!fs.existsSync(this.excelPath)) {
      throw new Error(`Archivo Excel no encontrado: ${this.excelPath}`);
    }

    const t0 = Date.now();
    let workbook: XLSXModule.WorkBook;
    try {
      const fileBuffer = fs.readFileSync(this.excelPath);
      workbook = XLSX.read(fileBuffer, { type: 'buffer', cellDates: true });
    } catch (err) {
      throw new Error(
        `No se pudo abrir el libro Excel (verifique que el archivo .xlsx no esté dañado ni protegido con contraseña): ${(err as Error).message}`
      );
    }

    this.sheetNames = workbook.SheetNames || [];
    if (this.sheetNames.length === 0) {
      throw new Error('El libro Excel no contiene hojas válidas.');
    }

    // 1. Cargar hoja Poblacion si existe (insensible a mayúsculas y tildes)
    const pobSheetName = this.sheetNames.find(
      (s) => stripAccents(s).toLowerCase().trim() === 'poblacion'
    );
    if (pobSheetName) {
      try {
        const pobSheet = workbook.Sheets[pobSheetName];
        const pobRows = XLSX.utils.sheet_to_json<unknown[]>(pobSheet, { header: 1, defval: null });
        for (let r = 1; r < pobRows.length; r++) {
          const row = pobRows[r] || [];
          const epsName = row.length > 1 && row[1] != null ? String(row[1]).trim().toUpperCase() : '';
          const afiliadosRaw = row.length > 2 ? row[2] : null;
          if (afiliadosRaw !== null && afiliadosRaw !== undefined && afiliadosRaw !== '') {
            let val: number | null = null;
            if (typeof afiliadosRaw === 'number' && Number.isFinite(afiliadosRaw)) {
              val = afiliadosRaw;
            } else {
              const cleaned = String(afiliadosRaw).replace(/,/g, '').replace(/\./g, '').trim();
              const parsed = Number(cleaned);
              if (Number.isFinite(parsed) && parsed > 0) val = parsed;
            }
            if (val && val > 0) {
              if (epsName.includes('EMSSANAR')) this.poblaciones['EMSSANAR'] = val;
              else if (epsName.includes('SALUD TOTAL')) this.poblaciones['SALUD TOTAL'] = val;
              else if (epsName.includes('SANITAS')) this.poblaciones['SANITAS EPS'] = val;
              else if (epsName.includes('FOMAG')) this.poblaciones['FOMAG'] = val;
              else if (epsName.includes('FAMILIAR')) this.poblaciones['EPS FAMILIAR'] = val;
              else if (epsName.includes('TOTAL')) this.poblaciones['NACIONAL'] = val;
            }
          }
        }
      } catch (err) {
        console.warn('[INOOS] Aviso al cargar hoja Poblacion:', err);
      }
    }

    // 2. Selección flexible de hoja clínica principal y fila real de encabezados
    const preferredNames = [
      'base completa (modificada)',
      'base completa',
      'base_completa',
      'pacientes',
      'base completa sin duplicados',
      'cohorte',
      'oncologia',
      'data',
      'datos',
    ];

    const sheetCandidates = this.sheetNames.filter(
      (s) => stripAccents(s).toLowerCase().trim() !== 'poblacion'
    );
    const sheetsToScan = sheetCandidates.length > 0 ? sheetCandidates : this.sheetNames;

    let bestChoice: {
      sheetName: string;
      rows: unknown[][];
      headerRowIdx: number;
      columns: string[];
      colScore: number;
      totalScore: number;
    } | null = null;

    for (const sName of sheetsToScan) {
      const sheet = workbook.Sheets[sName];
      if (!sheet) continue;
      const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: null });
      if (rows.length < 2) continue;

      const sNorm = stripAccents(sName).toLowerCase().trim();
      const nameBonus =
        preferredNames.includes(sNorm)
          ? 2.5
          : sNorm.includes('base') || sNorm.includes('completa') || sNorm.includes('paciente') || sNorm.includes('cohorte')
            ? 1.5
            : 0;

      const maxScanRows = Math.min(15, rows.length - 1);
      for (let rIdx = 0; rIdx < maxScanRows; rIdx++) {
        const candidateRow = rows[rIdx];
        if (!Array.isArray(candidateRow)) continue;
        const nonEmpty = candidateRow.filter(
          (cell) => cell !== null && cell !== undefined && String(cell).trim() !== ''
        ).length;
        if (nonEmpty < 3) continue;

        const cols = cleanAndDedupColumns(candidateRow);
        const colScore = this.scoreHeaderColumns(cols);
        const totalScore = colScore * 10 + nameBonus + Math.min(rows.length - rIdx, 50000) / 100000 - rIdx * 0.05;

        if (!bestChoice || totalScore > bestChoice.totalScore) {
          bestChoice = {
            sheetName: sName,
            rows,
            headerRowIdx: rIdx,
            columns: cols,
            colScore,
            totalScore,
          };
        }
      }
    }

    if (!bestChoice) {
      throw new Error(
        `Ninguna hoja del archivo (${this.sheetNames.join(', ')}) contiene encabezados y registros clínicos válidos.`
      );
    }

    const targetSheet = bestChoice.sheetName;
    const rows = bestChoice.rows;
    const headerRowIdx = bestChoice.headerRowIdx;
    this.targetSheetName = targetSheet;
    this.headerRowNumber = headerRowIdx + 1;
    this.columns = bestChoice.columns;
    this.validateSchema();

    const findColIdx = (keywords: string[], defaultIdx?: number): number => {
      for (const kw of keywords) {
        const idx = this.columns.findIndex((c) => c.includes(kw));
        if (idx !== -1) return idx;
      }
      if (defaultIdx !== undefined && defaultIdx < this.columns.length) {
        return defaultIdx;
      }
      return -1;
    };

    const idxPacienteId = findColIdx(['IDENTIFICACION', 'DOCUMENTO', 'CEDULA', 'PACIENTE', 'NUMERO_ID', 'ID'], 0);
    const idxFechaIng = findColIdx(['FECHADEINGRESO', 'FECHA_INGRESO', 'FECHA_ING', 'INGRESO'], 1);
    const idxAno = findColIdx(['ANO_INGRESO', 'ANOINGRESO', 'ANIO_INGRESO', 'ANO', 'ANIO', 'YEAR'], 2);
    const idxMes = findColIdx(['MES_INGRESO', 'MESINGRESO', 'MES', 'MONTH'], 3);
    const idxEps = findColIdx(['11NOMBREEPS', 'NOMBREEPS', 'NOMBRE_EPS', 'EPS', 'ASEGURADOR', 'ENTIDAD'], 4);
    const idxAgrup = findColIdx(['AGRUPADOR', 'DIAGNOSTICO', 'TUMOR', 'CIE10', 'NEOPLASIA', 'CANCER'], 5);
    const idxPrio = findColIdx(['PRIORIDAD', 'PRIORIZADO', 'PRIO']);
    const idxDx = findColIdx(['18FECHACONFIRMACION', 'CONFIRMACION', 'FECHA_DX', 'FECHADX']);
    const idxEdad = findColIdx(['EDAD']);
    const idxSexo = findColIdx(['SEXO', 'GENERO']);
    const idxDepto = findColIdx(['DEPARTAMENTO', 'DEPTO', 'DPTO']);
    const idxObj = findColIdx(['41OBEJTIVO', '41OBJETIVO', 'OBJETIVO', 'INTENCION']);
    const idxRegimen = this.columns.findIndex((c) => c === 'REGIMEN' || c.includes('REGIMEN'));
    const idxEstadio = this.columns.findIndex(
      (c) => c === 'CLASIFICACION_DEL_ESTADIO' || (c.includes('CLASIFICACION') && c.includes('ESTADIO')) || c.includes('ESTADIO')
    );
    const idxTipoReg = this.columns.findIndex(
      (c) => (c.includes('INC') && c.includes('PREV')) || c.includes('INCIDENCIA') || c.includes('INCENCIA_O_PREVALENCIA')
    );
    const idx40 = this.columns.findIndex((c) => c.includes('40OBJETIVO') || c.includes('40'));
    const idxPrimerConsulta = this.columns.findIndex(
      (c) => c.includes('26FECHAPRIMERCONSULTA') || c.includes('PRIMERCONSULTA')
    );
    const idxRecol = this.columns.findIndex((c) => c.includes('23FECHARECOLECCION') || c.includes('RECOLECCION'));
    const idxRepo = this.columns.findIndex((c) => c.includes('24FECHAREPORTE') || c.includes('REPORTEMALIGNIDAD'));
    const idxHer2 = this.columns.findIndex((c) => c.includes('33RESULTADOULTIMOHER2') || c.includes('RESULTADOULTIMOHER2') || c.includes('HER2'));
    const idxMun = this.columns.findIndex((c) => c.includes('MUNICIPIO'));

    const records: ClinicalRecord[] = [];
    for (let i = headerRowIdx + 1; i < rows.length; i++) {
      const row = rows[i];
      if (!row || row.every((cell) => cell === null || cell === undefined || String(cell).trim() === '')) {
        continue;
      }

      const pacienteId = idxPacienteId >= 0 ? String(row[idxPacienteId] ?? '').trim() : String(row[0] ?? '').trim();
      const fechaIngDate = idxFechaIng >= 0 ? parseExcelDate(row[idxFechaIng]) : null;
      const anoNum = idxAno >= 0 ? toNumber(row[idxAno]) : null;
      const mesNum = idxMes >= 0 ? parseMesNumber(row[idxMes]) : null;

      const anoIngreso = anoNum !== null ? Math.trunc(anoNum) : fechaIngDate ? fechaIngDate.getUTCFullYear() : 0;
      const mesIngreso = mesNum !== null ? mesNum : fechaIngDate ? fechaIngDate.getUTCMonth() + 1 : 0;

      const rawEps = idxEps >= 0 && row[idxEps] != null ? String(row[idxEps]).trim().toUpperCase() : 'SIN ASIGNAR';
      const epsCanonica = mapEps(rawEps);

      const agrupador = idxAgrup >= 0 && row[idxAgrup] != null ? String(row[idxAgrup]).trim() : 'Sin clasificar';

      let esPriorizado = false;
      if (idxPrio >= 0 && row[idxPrio] != null) {
        const prioStr = String(row[idxPrio]).toLowerCase();
        esPriorizado = prioStr.includes('priorizado') && !prioStr.includes('no priorizado');
      }

      const fechaDxDate = idxDx >= 0 ? parseExcelDate(row[idxDx]) : null;
      const anoDx = fechaDxDate ? fechaDxDate.getUTCFullYear() : null;
      const mesDx = fechaDxDate ? fechaDxDate.getUTCMonth() + 1 : null;

      const edad = idxEdad >= 0 ? toNumber(row[idxEdad]) : null;
      const sexo = idxSexo >= 0 && row[idxSexo] != null ? String(row[idxSexo]).trim().toUpperCase() : 'DESCONOCIDO';
      const depto = idxDepto >= 0 && row[idxDepto] != null ? String(row[idxDepto]).trim().toUpperCase() : 'VALLE';
      const objetivoTto = idxObj >= 0 && row[idxObj] != null ? String(row[idxObj]).trim() : '';

      const regimen = idxRegimen >= 0 ? cleanRegimen(row[idxRegimen]) : 'Sin dato';
      const estadioClinico = idxEstadio >= 0 ? cleanEstadio(row[idxEstadio]) : 'No Estadificado / Otro';
      const tipoRegistro = idxTipoReg >= 0 ? cleanTipoRegistro(row[idxTipoReg]) : 'Prevalencia (Casos Existentes)';
      const intencionInicial = idx40 >= 0 ? cleanIntencionInicial(row[idx40]) : 'Sin registrar';

      let diasDxAConsulta: number | null = null;
      if (idxPrimerConsulta >= 0) {
        const fechaCons = parseExcelDate(row[idxPrimerConsulta]);
        const d = diffDays(fechaCons, fechaDxDate);
        if (d !== null && d >= 0 && d <= 365) {
          diasDxAConsulta = d;
        }
      }

      let diasPatologia: number | null = null;
      if (idxRecol >= 0 && idxRepo >= 0) {
        const fRecol = parseExcelDate(row[idxRecol]);
        const fRepo = parseExcelDate(row[idxRepo]);
        const d = diffDays(fRepo, fRecol);
        if (d !== null && d >= 0 && d <= 180) {
          diasPatologia = d;
        }
      }

      const her2Status = idxHer2 >= 0 ? cleanHer2(row[idxHer2]) : 'No aplica';
      const municipio = idxMun >= 0 && row[idxMun] != null ? String(row[idxMun]).trim().toUpperCase() : 'CALI';
      const rangoEdad = classifyRangoEdad(edad);

      records.push({
        PACIENTE_ID: pacienteId,
        FECHA_INGRESO: toIsoDate(fechaIngDate),
        ANO_INGRESO: anoIngreso,
        MES_INGRESO: mesIngreso,
        EPS_CANONICA: epsCanonica,
        AGRUPADOR: agrupador,
        ES_PRIORIZADO: esPriorizado,
        FECHA_DX: toIsoDate(fechaDxDate),
        ANO_DX: anoDx,
        MES_DX: mesDx,
        EDAD: edad,
        SEXO: sexo,
        DEPARTAMENTO: depto,
        OBJETIVO_TTO: objetivoTto,
        REGIMEN: regimen,
        ESTADIO_CLINICO: estadioClinico,
        TIPO_REGISTRO: tipoRegistro,
        INTENCION_INICIAL: intencionInicial,
        DIAS_DX_A_CONSULTA: diasDxAConsulta,
        DIAS_PATOLOGIA: diasPatologia,
        HER2_STATUS: her2Status,
        MUNICIPIO: municipio,
        RANGO_EDAD: rangoEdad,
      });
    }

    if (records.length === 0) {
      throw new Error(
        `La hoja "${targetSheet}" (encabezado en fila ${this.headerRowNumber}) no contiene filas de pacientes con datos.`
      );
    }

    this.records = records;
    const elapsed = ((Date.now() - t0) / 1000).toFixed(2);
    console.log(
      `[INOOS] Base "${path.basename(this.excelPath)}" (hoja "${targetSheet}", fila encabezado ${this.headerRowNumber}) cargada: ${records.length} registros en ${elapsed}s.`
    );
  }

  private validateSchema(): void {
    const criticalGroups = this.getCriticalColumnGroups();

    const missing: string[] = [];
    for (const [kwList, label] of criticalGroups) {
      const found = kwList.some((kw) => this.columns.some((c) => c.includes(kw)));
      if (!found) missing.push(label);
    }
    if (missing.length >= 4) {
      const previewCols = this.columns.slice(0, 8).join(', ') || 'ninguna';
      throw new Error(
        `Validación fallida en hoja "${this.targetSheetName}" (fila ${this.headerRowNumber}): faltan columnas críticas (${missing.join(', ')}). Hojas encontradas: ${this.sheetNames.join(', ')}. Columnas detectadas: ${previewCols}.`
      );
    }
  }

  public mesToNum(mes: string): number {
    const idx = MESES_NOMBRES.findIndex((m) => m.toLowerCase() === String(mes || '').trim().toLowerCase());
    return idx >= 0 ? idx + 1 : 9;
  }

  public getDistribucionAgrupador(eps?: string, prioridad?: 'priorizados' | 'no_priorizados') {
    let sub = this.records;
    if (eps) sub = sub.filter((r) => r.EPS_CANONICA === eps);
    if (prioridad === 'priorizados') sub = sub.filter((r) => r.ES_PRIORIZADO);
    else if (prioridad === 'no_priorizados') sub = sub.filter((r) => !r.ES_PRIORIZADO);

    const pobKey = eps && this.poblaciones[eps] ? eps : 'NACIONAL';
    const denominador = this.poblaciones[pobKey] || 623321.0;

    const counts = new Map<string, number>();
    for (const r of sub) {
      counts.set(r.AGRUPADOR, (counts.get(r.AGRUPADOR) || 0) + 1);
    }

    const sorted = Array.from(counts.entries()).sort((a, b) => {
      if (b[1] !== a[1]) return b[1] - a[1];
      const numA = a[0].includes('=') ? parseInt(a[0].split('=')[0].trim(), 10) || 0 : 0;
      const numB = b[0].includes('=') ? parseInt(b[0].split('=')[0].trim(), 10) || 0 : 0;
      return numB - numA;
    });

    const categorias = sorted.map((it) => it[0]);
    const casos = sorted.map((it) => it[1]);
    const tasas = casos.map((c) => Number(((c / denominador) * 100000).toFixed(2)));
    return { categorias, casos, tasas };
  }
}
