import { ClinicalDataEngine, type ClinicalRecord, EDAD_LABELS } from './dataEngine.ts';

export interface DashboardFilters {
  eps?: string;
  prioridad?: string;
  agrupador?: string;
  regimen?: string;
  estadio?: string;
  sexo?: string;
  rango_edad?: string;
  depto?: string;
  tipo_registro?: string;
}

export function sanitizeForJson(obj: unknown): unknown {
  if (obj === null || obj === undefined) return null;
  if (typeof obj === 'number') {
    if (!Number.isFinite(obj)) return null;
    return Number(obj.toFixed(4));
  }
  if (typeof obj === 'boolean' || typeof obj === 'string') return obj;
  if (obj instanceof Date) return Number.isNaN(obj.getTime()) ? null : obj.toISOString();
  if (Array.isArray(obj)) return obj.map((item) => sanitizeForJson(item));
  if (typeof obj === 'object') {
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(obj as Record<string, unknown>)) {
      out[k] = sanitizeForJson(v);
    }
    return out;
  }
  return obj;
}

function roundTo(val: number, decimals: number): number {
  if (!Number.isFinite(val)) return 0;
  const factor = Math.pow(10, decimals);
  return Math.round(val * factor) / factor;
}

function calcMedian(values: number[]): number {
  if (values.length === 0) return 0;
  const sorted = [...values].sort((a, b) => a - b);
  const mid = Math.floor(sorted.length / 2);
  if (sorted.length % 2 === 0) {
    return (sorted[mid - 1] + sorted[mid]) / 2;
  }
  return sorted[mid];
}

function calcMean(values: number[]): number {
  if (values.length === 0) return 0;
  let sum = 0;
  for (const v of values) sum += v;
  return sum / values.length;
}

function valueCounts(items: string[]): Array<[string, number]> {
  const map = new Map<string, number>();
  for (const it of items) {
    map.set(it, (map.get(it) || 0) + 1);
  }
  return Array.from(map.entries()).sort((a, b) => b[1] - a[1]);
}

function valueCountsMap(items: string[]): Record<string, number> {
  const out: Record<string, number> = {};
  for (const [k, v] of valueCounts(items)) {
    out[k] = v;
  }
  return out;
}

export class DashboardEngine {
  public readonly engine: ClinicalDataEngine;

  constructor(clinicalEngine: ClinicalDataEngine) {
    this.engine = clinicalEngine;
  }

  public getFilterOptions() {
    const records = this.engine.records;
    const epsSet = new Set<string>();
    const agrupSet = new Set<string>();
    const regSet = new Set<string>();
    const deptoSet = new Set<string>();

    for (const r of records) {
      if (r.EPS_CANONICA && r.EPS_CANONICA !== 'SIN ASIGNAR') epsSet.add(r.EPS_CANONICA);
      if (r.AGRUPADOR) agrupSet.add(r.AGRUPADOR);
      if (r.REGIMEN) regSet.add(r.REGIMEN);
      if (r.DEPARTAMENTO && r.DEPARTAMENTO !== 'NAN') deptoSet.add(r.DEPARTAMENTO);
    }

    return {
      eps: Array.from(epsSet).sort(),
      agrupadores: Array.from(agrupSet).sort(),
      prioridades: ['Todos', 'Priorizados CAC', 'No Priorizados'],
      tipos_registro: [
        'Todos (Prevalencia + Incidencia)',
        'Prevalencia (Casos Existentes)',
        'Incidencia (Casos Nuevos)',
      ],
      regimenes: ['Todos', ...Array.from(regSet).sort()],
      estadios: [
        'Todos',
        'Temprano (Estadios I-II)',
        'Tardío (Estadio III)',
        'Metastásico (Estadio IV)',
        'No Estadificado / Otro',
      ],
      sexos: ['Todos', 'Femenino (F)', 'Masculino (M)'],
      rangos_edad: ['Todos', ...EDAD_LABELS],
      departamentos: Array.from(deptoSet).sort(),
      mes_corte: this.engine.mesCorte,
      ano_corte: this.engine.anoCorte,
      poblaciones: this.engine.poblaciones,
    };
  }

  public filterRecords(filters?: DashboardFilters): ClinicalRecord[] {
    if (!filters) return this.engine.records;

    return this.engine.records.filter((r) => {
      if (filters.eps && filters.eps !== 'ALL' && filters.eps !== 'Todos') {
        if (r.EPS_CANONICA !== filters.eps) return false;
      }

      if (filters.prioridad === 'priorizados' || filters.prioridad === 'Priorizados CAC') {
        if (!r.ES_PRIORIZADO) return false;
      } else if (filters.prioridad === 'no_priorizados' || filters.prioridad === 'No Priorizados') {
        if (r.ES_PRIORIZADO) return false;
      }

      if (filters.agrupador && filters.agrupador !== 'ALL' && filters.agrupador !== 'Todos') {
        if (r.AGRUPADOR !== filters.agrupador) return false;
      }

      if (filters.regimen && filters.regimen !== 'ALL' && filters.regimen !== 'Todos') {
        if (r.REGIMEN !== filters.regimen) return false;
      }

      if (filters.estadio && filters.estadio !== 'ALL' && filters.estadio !== 'Todos') {
        if (r.ESTADIO_CLINICO !== filters.estadio) return false;
      }

      if (filters.sexo && filters.sexo !== 'ALL' && filters.sexo !== 'Todos') {
        const codSexo = String(filters.sexo).toUpperCase().includes('F') ? 'F' : 'M';
        if (r.SEXO !== codSexo) return false;
      }

      if (filters.rango_edad && filters.rango_edad !== 'ALL' && filters.rango_edad !== 'Todos') {
        if (r.RANGO_EDAD !== filters.rango_edad) return false;
      }

      if (filters.depto && filters.depto !== 'ALL' && filters.depto !== 'Todos') {
        if (r.DEPARTAMENTO !== filters.depto) return false;
      }

      if (filters.tipo_registro && filters.tipo_registro !== 'ALL' && filters.tipo_registro !== 'Todos') {
        const lower = filters.tipo_registro.toLowerCase();
        if (lower.includes('incidencia') || lower.includes('nuevo')) {
          if (!r.TIPO_REGISTRO.toLowerCase().includes('incidencia')) return false;
        } else if (lower.includes('prevalencia') || lower.includes('existente')) {
          if (!r.TIPO_REGISTRO.toLowerCase().includes('prevalencia')) return false;
        }
      }

      return true;
    });
  }

  public calculateDashboardMetrics(filters?: DashboardFilters) {
    const sub = this.filterRecords(filters);
    const totalCohorteCompleta = this.engine.records.length;
    const totalFiltrados = sub.length;

    const epsSelected = filters?.eps;
    let poblacion = this.engine.poblaciones.NACIONAL || 623321.0;
    let epsLabel = 'Nacional Consolidado';
    if (epsSelected && this.engine.poblaciones[epsSelected]) {
      poblacion = Number(this.engine.poblaciones[epsSelected]);
      epsLabel = epsSelected;
    }

    const tasaPrevalencia = poblacion > 0 ? roundTo((totalFiltrados / poblacion) * 100000, 2) : 0;
    const pctCohorte = totalCohorteCompleta > 0 ? roundTo((totalFiltrados / totalCohorteCompleta) * 100, 1) : 0;

    let prioCount = 0;
    let prevalentesCount = 0;
    let incidentesCount = 0;
    let femCount = 0;
    let mascCount = 0;
    const edades: number[] = [];
    const diasConsulta: number[] = [];
    const diasPatologia: number[] = [];

    let cTemprano = 0;
    let cTardio = 0;
    let cMetastasico = 0;
    let cNoEst = 0;

    for (const r of sub) {
      if (r.ES_PRIORIZADO) prioCount++;
      if (r.TIPO_REGISTRO === 'Prevalencia (Casos Existentes)') prevalentesCount++;
      else if (r.TIPO_REGISTRO === 'Incidencia (Casos Nuevos)') incidentesCount++;

      if (r.SEXO === 'F') femCount++;
      else if (r.SEXO === 'M') mascCount++;

      if (r.EDAD !== null && Number.isFinite(r.EDAD)) edades.push(r.EDAD);
      if (r.DIAS_DX_A_CONSULTA !== null && Number.isFinite(r.DIAS_DX_A_CONSULTA)) {
        diasConsulta.push(r.DIAS_DX_A_CONSULTA);
      }
      if (r.DIAS_PATOLOGIA !== null && Number.isFinite(r.DIAS_PATOLOGIA)) {
        diasPatologia.push(r.DIAS_PATOLOGIA);
      }

      if (r.ESTADIO_CLINICO === 'Temprano (Estadios I-II)') cTemprano++;
      else if (r.ESTADIO_CLINICO === 'Tardío (Estadio III)') cTardio++;
      else if (r.ESTADIO_CLINICO === 'Metastásico (Estadio IV)') cMetastasico++;
      else cNoEst++;
    }

    const noprioCount = totalFiltrados - prioCount;
    const prioPct = totalFiltrados > 0 ? roundTo((prioCount / totalFiltrados) * 100, 1) : 0;
    const noprioPct = totalFiltrados > 0 ? roundTo((noprioCount / totalFiltrados) * 100, 1) : 0;

    const prevalentesPct = totalFiltrados > 0 ? roundTo((prevalentesCount / totalFiltrados) * 100, 1) : 0;
    const incidentesPct = totalFiltrados > 0 ? roundTo((incidentesCount / totalFiltrados) * 100, 1) : 0;
    const tasaIncidencia = poblacion > 0 ? roundTo((incidentesCount / poblacion) * 100000, 2) : 0;

    const femPct = totalFiltrados > 0 ? roundTo((femCount / totalFiltrados) * 100, 1) : 0;
    const mascPct = totalFiltrados > 0 ? roundTo((mascCount / totalFiltrados) * 100, 1) : 0;

    const edadProm = edades.length > 0 ? roundTo(calcMean(edades), 1) : 0;
    const edadMin = edades.length > 0 ? Math.trunc(Math.min(...edades)) : 0;
    const edadMax = edades.length > 0 ? Math.trunc(Math.max(...edades)) : 0;

    const totalEstadificados = cTemprano + cTardio + cMetastasico;
    const pctTemprano = totalEstadificados > 0 ? roundTo((cTemprano / totalEstadificados) * 100, 1) : 0;
    const pctTardio = totalEstadificados > 0 ? roundTo((cTardio / totalEstadificados) * 100, 1) : 0;
    const pctMetastasico = totalEstadificados > 0 ? roundTo((cMetastasico / totalEstadificados) * 100, 1) : 0;

    const estadiosData = {
      labels: ['Temprano (Estadios I-II)', 'Tardío (Estadio III)', 'Metastásico (Estadio IV)', 'No Estadificado / Otro'],
      casos: [cTemprano, cTardio, cMetastasico, cNoEst],
      pcts_estadificados: [pctTemprano, pctTardio, pctMetastasico, 0.0],
    };

    const medianaConsulta = diasConsulta.length > 0 ? roundTo(calcMedian(diasConsulta), 1) : 0;
    const mediaConsulta = diasConsulta.length > 0 ? roundTo(calcMean(diasConsulta), 1) : 0;
    const cumple15dPct =
      diasConsulta.length > 0 ? roundTo((diasConsulta.filter((d) => d <= 15).length / diasConsulta.length) * 100, 1) : 0;
    const cumple30dPct =
      diasConsulta.length > 0 ? roundTo((diasConsulta.filter((d) => d <= 30).length / diasConsulta.length) * 100, 1) : 0;

    const medianaPat = diasPatologia.length > 0 ? roundTo(calcMedian(diasPatologia), 1) : 0;
    const mediaPat = diasPatologia.length > 0 ? roundTo(calcMean(diasPatologia), 1) : 0;
    const cumplePat10d =
      diasPatologia.length > 0 ? roundTo((diasPatologia.filter((d) => d <= 10).length / diasPatologia.length) * 100, 1) : 0;

    const oportunidadHistogram = {
      labels: ['<= 15 días (Meta CAC)', '16 - 30 días', '31 - 60 días', '> 60 días'],
      casos: [
        diasConsulta.filter((d) => d <= 15).length,
        diasConsulta.filter((d) => d > 15 && d <= 30).length,
        diasConsulta.filter((d) => d > 30 && d <= 60).length,
        diasConsulta.filter((d) => d > 60).length,
      ],
    };

    const comparativoRegimen: Record<string, { casos: number; temprano_pct: number; mediana_dias_consulta: number }> = {};
    for (const regNombre of ['Contributivo', 'Subsidiado']) {
      const regRows = sub.filter((r) => r.REGIMEN === regNombre);
      if (regRows.length > 0) {
        const regEst = regRows.filter((r) =>
          ['Temprano (Estadios I-II)', 'Tardío (Estadio III)', 'Metastásico (Estadio IV)'].includes(r.ESTADIO_CLINICO)
        );
        const regTempranoPct =
          regEst.length > 0
            ? roundTo((regEst.filter((r) => r.ESTADIO_CLINICO === 'Temprano (Estadios I-II)').length / regEst.length) * 100, 1)
            : 0;
        const regDias = regRows
          .map((r) => r.DIAS_DX_A_CONSULTA)
          .filter((d): d is number => d !== null && Number.isFinite(d));
        const regMedianaDias = regDias.length > 0 ? roundTo(calcMedian(regDias), 1) : 0;
        comparativoRegimen[regNombre] = {
          casos: regRows.length,
          temprano_pct: regTempranoPct,
          mediana_dias_consulta: regMedianaDias,
        };
      }
    }

    const benchmarking = {
      estadios_tempranos: {
        inoos_val: pctTemprano,
        meta_cac: 60.0,
        promedio_nacional: 49.15,
        brecha_meta: roundTo(pctTemprano - 60.0, 1),
        supera_promedio: pctTemprano >= 49.15,
      },
      oportunidad_primera_consulta: {
        inoos_mediana_dias: medianaConsulta,
        meta_cac_dias: 15.0,
        meta_intermedia_dias: 30.0,
        promedio_nacional_cac: 38.0,
        cumple_15d_pct: cumple15dPct,
        cumple_30d_pct: cumple30dPct,
      },
      tiempo_patologia: {
        inoos_mediana_dias: medianaPat,
        meta_inc_dias: 10.0,
        cumple_pct: cumplePat10d,
      },
      comparativo_regimen: comparativoRegimen,
    };

    // HER2 Mama
    const mamaRows = sub.filter((r) => r.AGRUPADOR.toLowerCase().includes('mama'));
    const her2Map = valueCountsMap(mamaRows.map((r) => r.HER2_STATUS));
    const her2Pos = her2Map['HER2 Positivo (+++)'] || 0;
    const her2Neg = her2Map['HER2 Negativo'] || 0;
    const her2Eval = her2Pos + her2Neg;
    const her2PosPct = her2Eval > 0 ? roundTo((her2Pos / her2Eval) * 100, 1) : 0;

    const mamaBiomarcadores = {
      total_mama: mamaRows.length,
      her2_positivo: her2Pos,
      her2_negativo: her2Neg,
      her2_desconocido: her2Map['Desconocido / Sin realizar'] || 0,
      her2_positividad_pct: her2PosPct,
      rango_esperado_inc: '15% - 25%',
    };

    // Agrupadores
    const vcAgrup = valueCounts(sub.map((r) => r.AGRUPADOR));
    const agrupadoresData = vcAgrup.map(([ag, cnt]) => ({
      agrupador: ag,
      casos: cnt,
      tasa: poblacion > 0 ? roundTo((cnt / poblacion) * 100000, 2) : 0,
      pct: totalFiltrados > 0 ? roundTo((cnt / totalFiltrados) * 100, 1) : 0,
    }));

    const top10Agrupadores = {
      labels: agrupadoresData.slice(0, 10).map((x) => x.agrupador),
      casos: agrupadoresData.slice(0, 10).map((x) => x.casos),
      tasas: agrupadoresData.slice(0, 10).map((x) => x.tasa),
    };

    // EPS
    const vcEps = valueCounts(sub.map((r) => r.EPS_CANONICA));
    const epsChartData = {
      labels: vcEps.map((x) => x[0]),
      casos: vcEps.map((x) => x[1]),
      pcts: vcEps.map((x) => (totalFiltrados > 0 ? roundTo((x[1] / totalFiltrados) * 100, 1) : 0)),
    };

    // Regimen
    const vcReg = valueCounts(sub.map((r) => r.REGIMEN));
    const regimenChartData = {
      labels: vcReg.map((x) => x[0]),
      casos: vcReg.map((x) => x[1]),
      pcts: vcReg.map((x) => (totalFiltrados > 0 ? roundTo((x[1] / totalFiltrados) * 100, 1) : 0)),
    };

    // Pirámide Edad x Sexo
    const edadSexoData = {
      labels: [...EDAD_LABELS],
      femenino: EDAD_LABELS.map((lbl) => sub.filter((r) => r.RANGO_EDAD === lbl && r.SEXO === 'F').length),
      masculino: EDAD_LABELS.map((lbl) => sub.filter((r) => r.RANGO_EDAD === lbl && r.SEXO === 'M').length),
    };

    // Geografía
    const vcDept = valueCounts(sub.map((r) => r.DEPARTAMENTO).filter((d) => d && d !== 'NAN')).slice(0, 6);
    const deptData = {
      labels: vcDept.map((x) => x[0]),
      casos: vcDept.map((x) => x[1]),
    };

    const vcMun = valueCounts(sub.map((r) => r.MUNICIPIO).filter((m) => m && m !== 'NAN')).slice(0, 8);
    const topMunicipios = {
      labels: vcMun.map((x) => x[0]),
      casos: vcMun.map((x) => x[1]),
    };

    // Evolución mensual
    const mesesNombres = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'];
    const ingMesCounts = new Array<number>(12).fill(0);
    const incMesCounts = new Array<number>(12).fill(0);
    const prevMesCounts = new Array<number>(12).fill(0);
    const dxMesCounts = new Array<number>(12).fill(0);

    for (const r of sub) {
      if (r.ANO_INGRESO === this.engine.anoCorte && r.MES_INGRESO >= 1 && r.MES_INGRESO <= 12) {
        const idx = r.MES_INGRESO - 1;
        ingMesCounts[idx]++;
        if (r.TIPO_REGISTRO.toLowerCase().includes('incidencia')) incMesCounts[idx]++;
        else prevMesCounts[idx]++;
      }
      if (r.ANO_DX === this.engine.anoCorte && r.MES_DX && r.MES_DX >= 1 && r.MES_DX <= 12) {
        dxMesCounts[r.MES_DX - 1]++;
      }
    }

    const mesesActivos = ingMesCounts.filter((c) => c > 0).length || 1;
    const totalIngAno = ingMesCounts.reduce((a, b) => a + b, 0);
    const totalIncAno = incMesCounts.reduce((a, b) => a + b, 0);
    const totalPrevAno = prevMesCounts.reduce((a, b) => a + b, 0);

    const promIngMensual = roundTo(totalIngAno / mesesActivos, 1);
    const promIncMensual = roundTo(totalIncAno / mesesActivos, 1);
    const promPrevMensual = roundTo(totalPrevAno / mesesActivos, 1);

    const mesCorteNum = this.engine.mesToNum(this.engine.mesCorte);
    const corteIdx = Math.max(0, Math.min(11, mesCorteNum - 1));
    const corteIngTotal = ingMesCounts[corteIdx];
    const corteIngInc = incMesCounts[corteIdx];
    const corteIngPrev = prevMesCounts[corteIdx];

    const incidenciaTasas = dxMesCounts.map((c) => (poblacion > 0 ? roundTo((c / poblacion) * 100000, 2) : 0));

    // Intención inicial
    const vcIntencion = valueCounts(sub.map((r) => r.INTENCION_INICIAL));
    const intencionData = {
      labels: vcIntencion.map((x) => x[0]),
      casos: vcIntencion.map((x) => x[1]),
      pcts: vcIntencion.map((x) => (totalFiltrados > 0 ? roundTo((x[1] / totalFiltrados) * 100, 1) : 0)),
    };

    // Muestra de pacientes (primeros 100)
    const pacientesSample = sub.slice(0, 100).map((r) => ({
      PACIENTE_ID: r.PACIENTE_ID,
      EPS_CANONICA: r.EPS_CANONICA,
      REGIMEN: r.REGIMEN,
      AGRUPADOR: r.AGRUPADOR,
      ES_PRIORIZADO: r.ES_PRIORIZADO,
      PRIORIDAD_LABEL: r.ES_PRIORIZADO ? 'Priorizado CAC' : 'No Priorizado',
      ESTADIO_CLINICO: r.ESTADIO_CLINICO,
      EDAD: r.EDAD,
      SEXO: r.SEXO,
      DEPARTAMENTO: r.DEPARTAMENTO,
      DIAS_DX_A_CONSULTA: r.DIAS_DX_A_CONSULTA,
      INTENCION_INICIAL: r.INTENCION_INICIAL,
    }));

    return sanitizeForJson({
      status: 'success',
      filtros_aplicados: filters || {},
      kpis: {
        total_filtrados: totalFiltrados,
        total_general: totalCohorteCompleta,
        pct_cohorte: pctCohorte,
        poblacion_afiliada: Math.trunc(poblacion),
        poblacion_label: epsLabel,
        tasa_prevalencia: tasaPrevalencia,
        tasa_incidencia: tasaIncidencia,
        priorizados_count: prioCount,
        priorizados_pct: prioPct,
        no_priorizados_count: noprioCount,
        no_priorizados_pct: noprioPct,
        prevalentes_count: prevalentesCount,
        prevalentes_pct: prevalentesPct,
        incidentes_count: incidentesCount,
        incidentes_pct: incidentesPct,
        ingresos_mes_incidentes: corteIngInc,
        ingresos_mes_prevalentes: corteIngPrev,
        ingresos_mes_total: corteIngTotal,
        ingresos_promedio_incidentes: promIncMensual,
        ingresos_promedio_prevalentes: promPrevMensual,
        ingresos_promedio_total: promIngMensual,
        mes_corte_nombre: this.engine.mesCorte,
        ano_corte: this.engine.anoCorte,
        estadio_temprano_pct: pctTemprano,
        estadio_tardio_pct: pctTardio,
        estadio_metastasico_pct: pctMetastasico,
        oportunidad_mediana_dias: medianaConsulta,
        oportunidad_cumple_15d_pct: cumple15dPct,
        oportunidad_cumple_30d_pct: cumple30dPct,
        patologia_mediana_dias: medianaPat,
        femenino_count: femCount,
        femenino_pct: femPct,
        masculino_count: mascCount,
        masculino_pct: mascPct,
        edad_promedio: edadProm,
        edad_min: edadMin,
        edad_max: edadMax,
      },
      estadios: estadiosData,
      oportunidades: {
        mediana_consulta: medianaConsulta,
        media_consulta: mediaConsulta,
        cumple_15d_pct: cumple15dPct,
        cumple_30d_pct: cumple30dPct,
        mediana_patologia: medianaPat,
        histograma: oportunidadHistogram,
      },
      benchmarking_cac: benchmarking,
      mama_biomarcadores: mamaBiomarcadores,
      agrupadores_todos: agrupadoresData,
      top10_agrupadores: top10Agrupadores,
      top_neoplasias: top10Agrupadores,
      eps_distribucion: epsChartData,
      regimen_distribucion: regimenChartData,
      piramide_edad_sexo: edadSexoData,
      departamentos: deptData,
      top_municipios: topMunicipios,
      evolucion_mensual: {
        meses: mesesNombres,
        ingresos: ingMesCounts,
        ingresos_incidentes: incMesCounts,
        ingresos_prevalentes: prevMesCounts,
        promedios: {
          incidentes: promIncMensual,
          prevalentes: promPrevMensual,
          total: promIngMensual,
        },
        mes_corte: {
          mes: this.engine.mesCorte,
          incidentes: corteIngInc,
          prevalentes: corteIngPrev,
          total: corteIngTotal,
        },
        incidencia_casos: dxMesCounts,
        incidencia_tasas: incidenciaTasas,
      },
      intencion_tratamiento: intencionData,
      pacientes_sample: pacientesSample,
    }) as Record<string, unknown>;
  }

  public exportFilteredCsv(filters?: DashboardFilters): string {
    const rows = this.filterRecords(filters);
    const headers: Array<keyof ClinicalRecord> = [
      'PACIENTE_ID',
      'EPS_CANONICA',
      'REGIMEN',
      'TIPO_REGISTRO',
      'AGRUPADOR',
      'ES_PRIORIZADO',
      'ESTADIO_CLINICO',
      'EDAD',
      'SEXO',
      'DEPARTAMENTO',
      'DIAS_DX_A_CONSULTA',
      'INTENCION_INICIAL',
      'FECHA_INGRESO',
      'FECHA_DX',
    ];

    const escapeCsv = (val: unknown): string => {
      if (val === null || val === undefined) return '';
      const str = String(val);
      if (str.includes(';') || str.includes('"') || str.includes('\n')) {
        return `"${str.replace(/"/g, '""')}"`;
      }
      return str;
    };

    const lines = [headers.join(';')];
    for (const r of rows) {
      lines.push(headers.map((h) => escapeCsv(r[h])).join(';'));
    }
    return '\uFEFF' + lines.join('\r\n');
  }
}
