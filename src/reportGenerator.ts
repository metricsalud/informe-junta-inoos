import fs from 'node:fs';
import PptxGenJSModule from 'pptxgenjs';
import { ClinicalDataEngine } from './dataEngine.ts';
import { DashboardEngine } from './dashboardEngine.ts';

type PptxInstance = InstanceType<typeof PptxGenJSModule.default>;
type TableRow = Parameters<ReturnType<PptxInstance['addSlide']>['addTable']>[0][number];

const COLOR_LILA = '8158A1';
const COLOR_TURQUESA = '47A9A1';
const COLOR_ROSA = 'E27396';
const COLOR_DARK = '1E293B';
const COLOR_MUTED = '64748B';
const COLOR_BG = 'F8FAFC';

export interface ReportGenerationResult {
  slidesCount: number;
  fileSizeMb: number;
  durationSeconds: number;
}

export async function generateBoardReportPptx(
  engine: ClinicalDataEngine,
  outputPath: string,
  mesCorte: string,
  anoCorte: number
): Promise<ReportGenerationResult> {
  const startTime = Date.now();
  const dash = new DashboardEngine(engine);
  const metrics = dash.calculateDashboardMetrics({}) as Record<string, any>;
  const kpis = metrics.kpis || {};
  const epsDist = metrics.eps_distribucion || { labels: [], casos: [], pcts: [] };
  const top10 = metrics.top10_agrupadores || { labels: [], casos: [], tasas: [] };
  const estadios = metrics.estadios || { labels: [], casos: [], pcts_estadificados: [] };
  const bm = metrics.benchmarking_cac || {};
  const mama = metrics.mama_biomarcadores || {};
  const deptos = metrics.departamentos || { labels: [], casos: [] };

  const PptxConstructor =
    (PptxGenJSModule as unknown as { default?: new () => PptxInstance }).default ||
    (PptxGenJSModule as unknown as new () => PptxInstance);
  const pptx = new PptxConstructor();
  pptx.layout = 'LAYOUT_16x9';
  pptx.author = 'INOOS - Instituto Oncológico Ospedale';
  pptx.company = 'INOOS';
  pptx.subject = `Informe de Junta Directiva ${mesCorte} ${anoCorte}`;
  pptx.title = `Informe Junta Directiva INOOS - ${mesCorte} ${anoCorte}`;

  let slidesCount = 0;

  // Slide 1: Portada Institucional
  {
    const slide = pptx.addSlide();
    slidesCount++;
    slide.background = { color: COLOR_LILA };
    slide.addShape(pptx.ShapeType.rect, { x: 0, y: 4.8, w: 13.33, h: 2.7, fill: { color: COLOR_TURQUESA } });
    slide.addText('INSTITUTO ONCOLÓGICO OSPEDALE — INOOS', {
      x: 0.8,
      y: 1.0,
      w: 11.7,
      h: 0.6,
      fontSize: 16,
      bold: true,
      color: 'E2E8F0',
    });
    slide.addText('INFORME DE JUNTA DIRECTIVA', {
      x: 0.8,
      y: 1.8,
      w: 11.7,
      h: 1.1,
      fontSize: 40,
      bold: true,
      color: 'FFFFFF',
    });
    slide.addText(`Corte Clínico: ${mesCorte} ${anoCorte}`, {
      x: 0.8,
      y: 3.1,
      w: 11.7,
      h: 0.7,
      fontSize: 24,
      color: 'F1F5F9',
    });
    slide.addText(
      `Cohorte Activa: ${Number(kpis.total_general || 0).toLocaleString()} registros clínicos | Población Asignada: ${Number(
        kpis.poblacion_afiliada || 0
      ).toLocaleString()} afiliados`,
      {
        x: 0.8,
        y: 5.4,
        w: 11.7,
        h: 0.8,
        fontSize: 16,
        bold: true,
        color: 'FFFFFF',
      }
    );
  }

  // Slide 2: Resumen Ejecutivo de KPIs Nacionales
  {
    const slide = pptx.addSlide();
    slidesCount++;
    slide.background = { color: COLOR_BG };
    slide.addText(`Resumen Ejecutivo de la Cohorte — ${mesCorte} ${anoCorte}`, {
      x: 0.6,
      y: 0.4,
      w: 12.1,
      h: 0.6,
      fontSize: 24,
      bold: true,
      color: COLOR_LILA,
    });

    const cards = [
      { label: 'Cohorte Activa Total', value: Number(kpis.total_general || 0).toLocaleString(), sub: '100% registros preservados', color: COLOR_LILA },
      { label: 'Tasa Prevalencia x 100k', value: `${kpis.tasa_prevalencia || 0}`, sub: `Pob: ${Number(kpis.poblacion_afiliada || 0).toLocaleString()}`, color: COLOR_TURQUESA },
      { label: 'Priorizados CAC', value: `${Number(kpis.priorizados_count || 0).toLocaleString()} (${kpis.priorizados_pct || 0}%)`, sub: `No Priorizados: ${kpis.no_priorizados_pct || 0}%`, color: COLOR_ROSA },
      { label: 'Detección Temprana (I-II)', value: `${kpis.estadio_temprano_pct || 0}%`, sub: 'Meta Consenso CAC: >= 60%', color: '059669' },
      { label: 'Mediana Dx -> Consulta', value: `${kpis.oportunidad_mediana_dias || 0} días`, sub: `<= 15d: ${kpis.oportunidad_cumple_15d_pct || 0}% | <= 30d: ${kpis.oportunidad_cumple_30d_pct || 0}%`, color: '2563EB' },
      { label: 'Incidencia (Casos Nuevos)', value: `${Number(kpis.incidentes_count || 0).toLocaleString()} (${kpis.incidentes_pct || 0}%)`, sub: `Tasa Inc: ${kpis.tasa_incidencia || 0} x 100k`, color: 'D97706' },
    ];

    cards.forEach((c, idx) => {
      const col = idx % 3;
      const row = Math.floor(idx / 3);
      const x = 0.6 + col * 4.15;
      const y = 1.4 + row * 2.6;
      slide.addShape(pptx.ShapeType.roundRect, {
        x,
        y,
        w: 3.9,
        h: 2.2,
        fill: { color: 'FFFFFF' },
        line: { color: c.color, width: 2 },
      });
      slide.addText(c.label, { x: x + 0.2, y: y + 0.2, w: 3.5, h: 0.4, fontSize: 12, bold: true, color: COLOR_MUTED });
      slide.addText(c.value, { x: x + 0.2, y: y + 0.7, w: 3.5, h: 0.7, fontSize: 24, bold: true, color: c.color });
      slide.addText(c.sub, { x: x + 0.2, y: y + 1.55, w: 3.5, h: 0.45, fontSize: 11, color: COLOR_DARK });
    });
  }

  // Slide 3: Distribución por Asegurador (EPS)
  {
    const slide = pptx.addSlide();
    slidesCount++;
    slide.background = { color: COLOR_BG };
    slide.addText('Distribución por Asegurador (EPS)', {
      x: 0.6,
      y: 0.4,
      w: 12.1,
      h: 0.6,
      fontSize: 24,
      bold: true,
      color: COLOR_LILA,
    });

    const tableRows: TableRow[] = [
      [
        { text: 'Asegurador (EPS)', options: { bold: true, fill: { color: COLOR_LILA }, color: 'FFFFFF' } },
        { text: 'Pacientes / Casos', options: { bold: true, fill: { color: COLOR_LILA }, color: 'FFFFFF', align: 'right' } },
        { text: 'Población Asignada', options: { bold: true, fill: { color: COLOR_LILA }, color: 'FFFFFF', align: 'right' } },
        { text: 'Tasa x 100k', options: { bold: true, fill: { color: COLOR_LILA }, color: 'FFFFFF', align: 'right' } },
        { text: '% Cohorte', options: { bold: true, fill: { color: COLOR_LILA }, color: 'FFFFFF', align: 'right' } },
      ],
    ];

    (epsDist.labels as string[]).slice(0, 10).forEach((eps, idx) => {
      const casos = Number(epsDist.casos[idx] || 0);
      const pct = Number(epsDist.pcts[idx] || 0);
      const pob = engine.poblaciones[eps] || 0;
      const tasa = pob > 0 ? ((casos / pob) * 100000).toFixed(1) : 'N/A';
      const fillColor = idx % 2 === 0 ? 'FFFFFF' : 'F1F5F9';
      tableRows.push([
        { text: eps, options: { fill: { color: fillColor }, bold: true, color: COLOR_DARK } },
        { text: casos.toLocaleString(), options: { fill: { color: fillColor }, align: 'right', color: COLOR_DARK } },
        { text: pob > 0 ? pob.toLocaleString() : 'N/A', options: { fill: { color: fillColor }, align: 'right', color: COLOR_MUTED } },
        { text: tasa, options: { fill: { color: fillColor }, align: 'right', color: COLOR_TURQUESA, bold: true } },
        { text: `${pct}%`, options: { fill: { color: fillColor }, align: 'right', color: COLOR_DARK } },
      ]);
    });

    slide.addTable(tableRows, {
      x: 0.6,
      y: 1.3,
      w: 12.1,
      fontSize: 12,
      border: { pt: 1, color: 'CBD5E1' },
      rowH: 0.48,
    });
  }

  // Slide 4: Top 10 Neoplasias Más Frecuentes
  {
    const slide = pptx.addSlide();
    slidesCount++;
    slide.background = { color: COLOR_BG };
    slide.addText('Top 10 Neoplasias Más Frecuentes en la Cohorte', {
      x: 0.6,
      y: 0.4,
      w: 12.1,
      h: 0.6,
      fontSize: 24,
      bold: true,
      color: COLOR_LILA,
    });

    const tableRows: TableRow[] = [
      [
        { text: '#', options: { bold: true, fill: { color: COLOR_TURQUESA }, color: 'FFFFFF', align: 'center' } },
        { text: 'Agrupador Tumoral (Neoplasia)', options: { bold: true, fill: { color: COLOR_TURQUESA }, color: 'FFFFFF' } },
        { text: 'Casos', options: { bold: true, fill: { color: COLOR_TURQUESA }, color: 'FFFFFF', align: 'right' } },
        { text: 'Tasa x 100k', options: { bold: true, fill: { color: COLOR_TURQUESA }, color: 'FFFFFF', align: 'right' } },
      ],
    ];

    (top10.labels as string[]).forEach((lbl, idx) => {
      const fillColor = idx % 2 === 0 ? 'FFFFFF' : 'F1F5F9';
      tableRows.push([
        { text: String(idx + 1), options: { fill: { color: fillColor }, align: 'center', color: COLOR_MUTED } },
        { text: lbl, options: { fill: { color: fillColor }, color: COLOR_DARK, bold: idx < 3 } },
        { text: Number(top10.casos[idx] || 0).toLocaleString(), options: { fill: { color: fillColor }, align: 'right', bold: true, color: COLOR_LILA } },
        { text: `${top10.tasas[idx] || 0}`, options: { fill: { color: fillColor }, align: 'right', color: COLOR_DARK } },
      ]);
    });

    slide.addTable(tableRows, {
      x: 0.6,
      y: 1.25,
      w: 12.1,
      colW: [0.7, 7.6, 1.9, 1.9],
      fontSize: 11,
      border: { pt: 1, color: 'CBD5E1' },
      rowH: 0.46,
    });
  }

  // Slide 5: Estadificación Clínica & Benchmarking CAC / INC
  {
    const slide = pptx.addSlide();
    slidesCount++;
    slide.background = { color: COLOR_BG };
    slide.addText('Estadificación Clínica & Benchmarking Oficial CAC / INC', {
      x: 0.6,
      y: 0.4,
      w: 12.1,
      h: 0.6,
      fontSize: 24,
      bold: true,
      color: COLOR_LILA,
    });

    const estRows: TableRow[] = [
      [
        { text: 'Estadio Clínico', options: { bold: true, fill: { color: COLOR_LILA }, color: 'FFFFFF' } },
        { text: 'Casos', options: { bold: true, fill: { color: COLOR_LILA }, color: 'FFFFFF', align: 'right' } },
        { text: '% Estadificados', options: { bold: true, fill: { color: COLOR_LILA }, color: 'FFFFFF', align: 'right' } },
      ],
    ];
    (estadios.labels as string[]).forEach((lbl, i) => {
      estRows.push([
        { text: lbl, options: { color: COLOR_DARK } },
        { text: Number(estadios.casos[i] || 0).toLocaleString(), options: { align: 'right', bold: true, color: COLOR_DARK } },
        { text: i < 3 ? `${estadios.pcts_estadificados[i] || 0}%` : 'N/A', options: { align: 'right', color: COLOR_TURQUESA } },
      ]);
    });
    slide.addTable(estRows, { x: 0.6, y: 1.3, w: 6.0, fontSize: 12, border: { pt: 1, color: 'CBD5E1' }, rowH: 0.52 });

    const bmLines = [
      `• Estadios Tempranos (I-II): ${bm.estadios_tempranos?.inoos_val ?? 0}% (Media Colombia CAC: 49.15% | Meta: >= 60%)`,
      `• Oportunidad Dx -> Consulta: ${bm.oportunidad_primera_consulta?.inoos_mediana_dias ?? 0} días (Media CAC: 38 días | Meta: <= 15d)`,
      `• Oportunidad Reporte Patología: ${bm.tiempo_patologia?.inoos_mediana_dias ?? 0} días (Estándar INC: <= 10 días)`,
      `• Biomarcador HER2 Mama (+++): ${mama.her2_positividad_pct ?? 0}% (${mama.her2_positivo ?? 0} positivos | Rango INC: 15%-25%)`,
    ];

    slide.addShape(pptx.ShapeType.roundRect, {
      x: 7.0,
      y: 1.3,
      w: 5.7,
      h: 4.5,
      fill: { color: 'FFFFFF' },
      line: { color: COLOR_TURQUESA, width: 1.5 },
    });
    slide.addText('Contraste vs Estándares Nacionales', {
      x: 7.2,
      y: 1.5,
      w: 5.3,
      h: 0.45,
      fontSize: 15,
      bold: true,
      color: COLOR_TURQUESA,
    });
    slide.addText(bmLines.join('\n\n'), {
      x: 7.2,
      y: 2.1,
      w: 5.3,
      h: 3.5,
      fontSize: 12,
      color: COLOR_DARK,
      valign: 'top',
    });
  }

  // Slide 6: Demografía & Distribución Territorial
  {
    const slide = pptx.addSlide();
    slidesCount++;
    slide.background = { color: COLOR_BG };
    slide.addText('Perfil Demográfico y Distribución Territorial', {
      x: 0.6,
      y: 0.4,
      w: 12.1,
      h: 0.6,
      fontSize: 24,
      bold: true,
      color: COLOR_LILA,
    });

    slide.addText(
      `Edad Promedio: ${kpis.edad_promedio || 0} años (Rango: ${kpis.edad_min || 0} - ${kpis.edad_max || 0} años)\n` +
        `Sexo Femenino: ${Number(kpis.femenino_count || 0).toLocaleString()} (${kpis.femenino_pct || 0}%)  |  ` +
        `Sexo Masculino: ${Number(kpis.masculino_count || 0).toLocaleString()} (${kpis.masculino_pct || 0}%)`,
      {
        x: 0.6,
        y: 1.2,
        w: 12.1,
        h: 1.0,
        fontSize: 14,
        bold: true,
        color: COLOR_DARK,
      }
    );

    const deptRows: TableRow[] = [
      [
        { text: 'Departamento de Residencia', options: { bold: true, fill: { color: COLOR_ROSA }, color: 'FFFFFF' } },
        { text: 'Pacientes', options: { bold: true, fill: { color: COLOR_ROSA }, color: 'FFFFFF', align: 'right' } },
      ],
    ];
    (deptos.labels as string[]).forEach((d, idx) => {
      deptRows.push([
        { text: d, options: { color: COLOR_DARK } },
        { text: Number(deptos.casos[idx] || 0).toLocaleString(), options: { align: 'right', bold: true, color: COLOR_DARK } },
      ]);
    });
    slide.addTable(deptRows, { x: 0.6, y: 2.4, w: 12.1, fontSize: 12, border: { pt: 1, color: 'CBD5E1' }, rowH: 0.5 });
  }

  // Slides por EPS Principal
  const majorEps = ['EMSSANAR', 'SALUD TOTAL', 'SANITAS EPS', 'FOMAG', 'EPS FAMILIAR'];
  for (const epsName of majorEps) {
    const epsRecords = engine.records.filter((r) => r.EPS_CANONICA === epsName);
    if (epsRecords.length === 0) continue;

    const epsMetrics = dash.calculateDashboardMetrics({ eps: epsName }) as Record<string, any>;
    const eKpi = epsMetrics.kpis || {};
    const eTop = epsMetrics.top10_agrupadores || { labels: [], casos: [], tasas: [] };

    const slide = pptx.addSlide();
    slidesCount++;
    slide.background = { color: COLOR_BG };
    slide.addText(`Cohorte Oncológica — ${epsName} (${mesCorte} ${anoCorte})`, {
      x: 0.6,
      y: 0.4,
      w: 12.1,
      h: 0.6,
      fontSize: 22,
      bold: true,
      color: COLOR_LILA,
    });

    slide.addText(
      `Pacientes: ${Number(eKpi.total_filtrados || 0).toLocaleString()}  |  Tasa Prevalencia: ${eKpi.tasa_prevalencia || 0} x 100k  |  Priorizados CAC: ${eKpi.priorizados_pct || 0}%  |  Detección Temprana: ${eKpi.estadio_temprano_pct || 0}%`,
      {
        x: 0.6,
        y: 1.1,
        w: 12.1,
        h: 0.5,
        fontSize: 13,
        bold: true,
        color: COLOR_TURQUESA,
      }
    );

    const rows: TableRow[] = [
      [
        { text: 'Top Neoplasias en ' + epsName, options: { bold: true, fill: { color: COLOR_LILA }, color: 'FFFFFF' } },
        { text: 'Casos', options: { bold: true, fill: { color: COLOR_LILA }, color: 'FFFFFF', align: 'right' } },
        { text: 'Tasa x 100k', options: { bold: true, fill: { color: COLOR_LILA }, color: 'FFFFFF', align: 'right' } },
      ],
    ];
    (eTop.labels as string[]).slice(0, 8).forEach((lbl, idx) => {
      rows.push([
        { text: lbl, options: { color: COLOR_DARK } },
        { text: Number(eTop.casos[idx] || 0).toLocaleString(), options: { align: 'right', bold: true, color: COLOR_DARK } },
        { text: `${eTop.tasas[idx] || 0}`, options: { align: 'right', color: COLOR_TURQUESA } },
      ]);
    });

    slide.addTable(rows, { x: 0.6, y: 1.8, w: 12.1, fontSize: 12, border: { pt: 1, color: 'CBD5E1' }, rowH: 0.5 });
  }

  await pptx.writeFile({ fileName: outputPath });
  const stat = fs.statSync(outputPath);
  const fileSizeMb = Number((stat.size / (1024 * 1024)).toFixed(2));
  const durationSeconds = Number(((Date.now() - startTime) / 1000).toFixed(2));

  return {
    slidesCount,
    fileSizeMb,
    durationSeconds,
  };
}
