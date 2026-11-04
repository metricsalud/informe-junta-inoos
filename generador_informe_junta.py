#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
generador_informe_junta.py
Motor de Automatización de Informes de Junta Directiva Mensual INOOS
Genera presentaciones PowerPoint editables (.pptx) de 115 diapositivas a partir
de cualquier base de datos mensual en Excel (.xlsx) de la cohorte oncológica.
"""

import os
import sys
import argparse
import copy
import re
from datetime import datetime
import lxml.etree as etree
import numpy as np
import pandas as pd

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN

from data_engine import ClinicalDataEngine

# Constantes de Identidad Visual Institucional
COLOR_LILA = RGBColor(129, 88, 161)       # #8158A1 Principal
COLOR_TURQUESA = RGBColor(71, 169, 161)   # #47A9A1 Secundario
COLOR_GRIS = RGBColor(146, 148, 150)      # #929496 Neutro
COLOR_BLANCO = RGBColor(255, 255, 255)

NS = {
    'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
}

def update_chart_xml(chart, new_categories=None, series_values=None):
    """
    Actualiza directamente el OpenXML de los gráficos preservando estilos, fuentes,
    posicionamiento y aplanando las series a través de todos los sub-plots (para gráficos combinados).
    """
    # 1. Actualizar Categorías
    if new_categories is not None:
        for plot in chart.plots:
            for series in plot.series:
                cat_elem = series._element.find('c:cat', NS)
                if cat_elem is not None:
                    str_cache = cat_elem.find('.//c:strCache', NS)
                    if str_cache is not None:
                        for old_pt in str_cache.findall('c:pt', NS):
                            str_cache.remove(old_pt)
                        pt_count = str_cache.find('c:ptCount', NS)
                        if pt_count is not None:
                            pt_count.set('val', str(len(new_categories)))
                        for idx, cat_val in enumerate(new_categories):
                            pt = etree.SubElement(str_cache, '{http://schemas.openxmlformats.org/drawingml/2006/chart}pt')
                            pt.set('idx', str(idx))
                            v = etree.SubElement(pt, '{http://schemas.openxmlformats.org/drawingml/2006/chart}v')
                            v.text = str(cat_val)

    # 2. Actualizar Valores Numéricos aplanando series en todos los plots
    if series_values is not None:
        all_series = [s for plot in chart.plots for s in plot.series]
        for s_idx, series in enumerate(all_series):
            if s_idx < len(series_values):
                vals_list = series_values[s_idx]
                if vals_list is not None:
                    val_elem = series._element.find('c:val', NS)
                    if val_elem is not None:
                        num_cache = val_elem.find('.//c:numCache', NS)
                        if num_cache is not None:
                            for old_pt in num_cache.findall('c:pt', NS):
                                num_cache.remove(old_pt)
                            pt_count = num_cache.find('c:ptCount', NS)
                            if pt_count is not None:
                                pt_count.set('val', str(len(vals_list)))
                            for idx, num_val in enumerate(vals_list):
                                if num_val is not None:
                                    pt = etree.SubElement(num_cache, '{http://schemas.openxmlformats.org/drawingml/2006/chart}pt')
                                    pt.set('idx', str(idx))
                                    v = etree.SubElement(pt, '{http://schemas.openxmlformats.org/drawingml/2006/chart}v')
                                    v.text = f"{num_val:.4f}" if isinstance(num_val, float) else str(num_val)


class GeneradorInformeJunta:
    def __init__(self, excel_path, template_path="template_junta.pptx", output_path=None, mes_corte="Septiembre", ano_corte=2026):
        self.excel_path = excel_path
        self.template_path = template_path if os.path.exists(template_path) else "Junta Directiva Septiembre 2026 GENERAL COMPLETA.pptx"
        self.mes_corte = mes_corte
        self.ano_corte = int(ano_corte)
        
        if not output_path:
            self.output_path = f"Informe_Junta_Directiva_{self.mes_corte}_{self.ano_corte}.pptx"
        else:
            self.output_path = output_path
            
        self.engine = ClinicalDataEngine(self.excel_path, self.mes_corte, self.ano_corte)
        self.prs = None

    def generar(self):
        print(f"\n========================================================")
        print(f"GENERANDO INFORME DE JUNTA DIRECTIVA INOOS")
        print(f"Mes de Corte: {self.mes_corte} {self.ano_corte}")
        print(f"Entrada Excel: {self.excel_path}")
        print(f"Plantilla PPTX: {self.template_path}")
        print(f"Salida PPTX: {self.output_path}")
        print(f"========================================================\n")
        
        self.prs = Presentation(self.template_path)
        print(f"Plantilla cargada exitosamente: {len(self.prs.slides)} diapositivas.")
        
        # 1. Actualizar textos de fechas y encabezados en toda la presentación
        self._actualizar_textos_globales()
        
        # 2. Actualizar Diapositivas Clínicas Nacionales (Slides 1 - 14)
        self._actualizar_slides_nacionales()
        
        # 3. Actualizar Diapositivas Salud Total (Slides 35 - 49)
        self._actualizar_slides_salud_total()
        
        # 4. Actualizar Diapositivas Sanitas EPS (Slides 55 - 66)
        self._actualizar_slides_sanitas()
        
        # 5. Actualizar Diapositivas Emssanar (Slides 72 - 84)
        self._actualizar_slides_emssanar()
        
        # 6. Actualizar Diapositivas Fomag (Slides 92 - 97)
        self._actualizar_slides_fomag()
        
        # 7. Actualizar Diapositivas Familiar de Colombia (Slides 103 - 109)
        self._actualizar_slides_familiar()
        
        # 8. Guardar archivo final
        print(f"\nGuardando informe generado en: {self.output_path}...")
        self.prs.save(self.output_path)
        size_mb = os.path.getsize(self.output_path) / (1024 * 1024)
        print(f"Informe de Junta generado con éxito! Tamaño: {size_mb:.2f} MB")
        return self.output_path

    def _actualizar_textos_globales(self):
        meses = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre']
        
        for s_idx, slide in enumerate(self.prs.slides):
            # Portada principal (Slide 1)
            if s_idx == 0:
                for shape in slide.shapes:
                    if shape.has_text_frame:
                        for p in shape.text_frame.paragraphs:
                            if "Junta Directiva" in p.text:
                                p.text = f"Junta Directiva {self.mes_corte} {self.ano_corte}"
            
            # Portada Sección (Slide 2)
            elif s_idx == 1:
                for shape in slide.shapes:
                    if shape.has_text_frame:
                        for p in shape.text_frame.paragraphs:
                            if "Septiembre 2026" in p.text:
                                p.text = p.text.replace("Septiembre 2026", f"{self.mes_corte} {self.ano_corte}")

            # Reemplazar menciones en textos y fuentes clínicas
            for shape in slide.shapes:
                if shape.has_text_frame:
                    for p in shape.text_frame.paragraphs:
                        if "cohorte oncol" in p.text.lower():
                            p.text = re.sub(
                                r"Fuente:\s*Cohorte oncol[óo]gica.*?\d{4}",
                                f"Fuente: Cohorte oncológica INOOS {self.mes_corte} {self.ano_corte}",
                                p.text,
                                flags=re.IGNORECASE
                            )
                            p.text = re.sub(
                                r"Cohorte oncol[óo]gica INOOS[\s\xa0]+[A-Za-záéíóúÁÉÍÓÚ]+[\s\xa0]+\d{4}",
                                f"Cohorte oncológica INOOS {self.mes_corte} {self.ano_corte}",
                                p.text,
                                flags=re.IGNORECASE
                            )

    def _actualizar_slides_nacionales(self):
        print("Actualizando láminas clínicas nacionales (Slides 3 - 14)...")
        
        # Slide 3: Ingresos mensuales 2024/2026
        s3 = self.prs.slides[2]
        for shape in s3.shapes:
            if shape.has_chart:
                meses, ingresos_ano = self.engine.get_ingresos_mensuales()
                update_chart_xml(shape.chart, series_values=[None, None, ingresos_ano])
                
        # Slide 4: Incidencia INOOS año 2025/2026
        s4 = self.prs.slides[3]
        for shape in s4.shapes:
            if shape.has_chart:
                meses, incid_casos, incid_tasas = self.engine.get_incidencia_mensual()
                update_chart_xml(shape.chart, series_values=[None, incid_casos, None, incid_tasas])
            elif shape.has_text_frame:
                txt = shape.text_frame.text
                if "Fuente: Cohorte" in txt or "Fuente:" in txt:
                    shape.text_frame.text = f"Fuente: Cohorte oncológica INOOS {self.mes_corte} {self.ano_corte}"
                    if shape.text_frame.paragraphs:
                        shape.text_frame.paragraphs[0].font.name = 'Arial'
                        shape.text_frame.paragraphs[0].font.size = Pt(8.5)
                        shape.text_frame.paragraphs[0].font.color.rgb = RGBColor(128, 128, 128)

        # Slide 5: Prevalencia año 2025/2026 y Tablas Poblacionales
        self._actualizar_slide_5()

        # Slide 6: Distribución de la Cohorte General
        s6 = self.prs.slides[5]
        for shape in s6.shapes:
            if shape.has_chart:
                cats, casos, tasas = self.engine.get_distribucion_agrupador()
                update_chart_xml(shape.chart, new_categories=cats, series_values=[casos, tasas])

        # Slide 7: Cánceres Priorizados
        s7 = self.prs.slides[6]
        for shape in s7.shapes:
            if shape.has_chart:
                t = shape.chart.chart_title.text_frame.text if shape.chart.has_title else ""
                if str(self.ano_corte - 1) not in t:
                    cats, casos, tasas = self.engine.get_distribucion_agrupador(prioridad='priorizados')
                    update_chart_xml(shape.chart, new_categories=cats, series_values=[casos, tasas])

        # Slide 8: Cánceres No Priorizados
        s8 = self.prs.slides[7]
        for shape in s8.shapes:
            if shape.has_chart:
                t = shape.chart.chart_title.text_frame.text if shape.chart.has_title else ""
                if str(self.ano_corte - 1) not in t:
                    cats, casos, tasas = self.engine.get_distribucion_agrupador(prioridad='no_priorizados')
                    update_chart_xml(shape.chart, new_categories=cats, series_values=[casos, tasas])

        # Slide 9: Oportunidad de Ingreso (Matriz de Escalera)
        self._actualizar_slide_9()

    def _actualizar_slide_5(self):
        s5 = self.prs.slides[4]
        # 1. Gráfico de Prevalencia
        for shape in s5.shapes:
            if shape.has_chart:
                meses, acum_casos, acum_tasas = self.engine.get_prevalencia_mensual()
                update_chart_xml(shape.chart, series_values=[None, acum_casos, None, acum_tasas])

        # 2. Textos de título de tabla y fuentes
        for shape in s5.shapes:
            if shape.has_text_frame:
                txt = shape.text_frame.text
                if "Distribución poblacional" in txt or "Distribucion poblacional" in txt:
                    shape.text_frame.text = f"Distribución poblacional {self.mes_corte} {self.ano_corte}"
                    if shape.text_frame.paragraphs:
                        p = shape.text_frame.paragraphs[0]
                        p.font.name = 'Arial'
                        p.font.size = Pt(11)
                        p.font.bold = True
                        p.font.color.rgb = RGBColor(128, 100, 162)
                elif "Fuente: Cohorte" in txt or "Fuente:" in txt:
                    shape.text_frame.text = f"Fuente: Cohorte oncológica INOOS {self.mes_corte} {self.ano_corte}"
                    if shape.text_frame.paragraphs:
                        p = shape.text_frame.paragraphs[0]
                        p.font.name = 'Arial'
                        p.font.size = Pt(8.5)
                        p.font.color.rgb = RGBColor(128, 128, 128)

        # 3. Reemplazar imágenes WMF antiguas de las dos tablas por tablas nativas editables
        spTree = s5.shapes._spTree
        for sh in list(s5.shapes):
            if sh.name in ['Imagen 20', 'Imagen 23', 'Tabla_Dist_Pob', 'Tabla_Var_Pct']:
                spTree.remove(sh._element)

        # Datos calculados 100% de la cohorte activa
        df = self.engine.df
        total_casos = len(df)
        vc = df['EPS_CANONICA'].value_counts()
        poblaciones = {
            'EMSSANAR': 292704,
            'SALUD TOTAL': 205650,
            'SANITAS EPS': 90503,
            'FOMAG': 25471,
            'EPS FAMILIAR': 8993
        }
        total_pob = 623321
        pob_inicio = {
            'SALUD TOTAL': 2093,
            'SANITAS EPS': 1452,
            'EMSSANAR': 3655,
            'EPS FAMILIAR': 60,
            'FOMAG': 95,
            'UNICAUCA': 2,
            'PARTICULAR': 2
        }
        ano_ingreso_eps = {
            'SALUD TOTAL': '2.024',
            'SANITAS EPS': '2.023',
            'EMSSANAR': '2.025',
            'EPS FAMILIAR': '2.025',
            'FOMAG': '2.025',
            'UNICAUCA': '2.025',
            'PARTICULAR': '2.025'
        }

        # Tabla 1: Distribución poblacional
        t1_shape = s5.shapes.add_table(9, 5, 737379, 4499302, 4951332, 1798688)
        t1_shape.name = 'Tabla_Dist_Pob'
        t1 = t1_shape.table
        t1.columns[0].width = int(4951332 * 0.28)
        t1.columns[1].width = int(4951332 * 0.18)
        t1.columns[2].width = int(4951332 * 0.16)
        t1.columns[3].width = int(4951332 * 0.22)
        t1.columns[4].width = int(4951332 * 0.16)

        headers1 = ['EPS', 'Afiliados', 'Cohorte', 'Tasa prevalencia', 'Distribución']
        for c_i, h in enumerate(headers1):
            cell = t1.cell(0, c_i)
            cell.text = h
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(128, 100, 162)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            p.font.name = 'Arial'
            p.font.size = Pt(8.5)
            p.font.bold = True
            p.font.color.rgb = RGBColor(255, 255, 255)

        eps_list_1 = [
            ('EMSSANAR', 'Emssanar'),
            ('SALUD TOTAL', 'Salud Total'),
            ('SANITAS EPS', 'Sanitas'),
            ('FOMAG', 'Fomag'),
            ('EPS FAMILIAR', 'Familiar de Co'),
            ('UNICAUCA', 'Unicauca'),
            ('PARTICULAR', 'Particulares')
        ]
        for r_i, (eps_k, eps_d) in enumerate(eps_list_1, start=1):
            c_cnt = vc.get(eps_k, 0)
            p_val = poblaciones.get(eps_k, 0)
            tasa_val = f"{(c_cnt / p_val * 100000):.0f}" if p_val > 0 else "-"
            pct_val = f"{(c_cnt / total_casos * 100):.0f}%"
            pob_str = f"{p_val:,}".replace(',', '.') if p_val > 0 else "-"
            cnt_str = f"{c_cnt:,}".replace(',', '.')
            
            row_vals = [eps_d, pob_str, cnt_str, tasa_val, pct_val]
            for c_i, val in enumerate(row_vals):
                cell = t1.cell(r_i, c_i)
                cell.text = val
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(255, 255, 255) if (r_i % 2 == 1) else RGBColor(248, 246, 252)
                p = cell.text_frame.paragraphs[0]
                p.alignment = PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.RIGHT
                p.font.name = 'Arial'
                p.font.size = Pt(8)
                p.font.bold = (c_i == 0)
                p.font.color.rgb = RGBColor(0, 0, 0)

        # Total fila 8
        tasa_tot = f"{(total_casos / total_pob * 100000):.0f}"
        row_tot_1 = ['Total', f"{total_pob:,}".replace(',', '.'), f"{total_casos:,}".replace(',', '.'), tasa_tot, '100%']
        for c_i, val in enumerate(row_tot_1):
            cell = t1.cell(8, c_i)
            cell.text = val
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(230, 225, 240)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.RIGHT
            p.font.name = 'Arial'
            p.font.size = Pt(8)
            p.font.bold = True
            p.font.color.rgb = RGBColor(0, 0, 0)

        # Tabla 2: Variación porcentual
        t2_shape = s5.shapes.add_table(9, 5, 6301707, 4499302, 4581152, 1798688)
        t2_shape.name = 'Tabla_Var_Pct'
        t2 = t2_shape.table
        t2.columns[0].width = int(4581152 * 0.28)
        t2.columns[1].width = int(4581152 * 0.20)
        t2.columns[2].width = int(4581152 * 0.18)
        t2.columns[3].width = int(4581152 * 0.18)
        t2.columns[4].width = int(4581152 * 0.16)

        headers2 = ['EPS', 'Pob. al inicio', 'Pob. actual', 'Variación %', 'Año de ingreso']
        for c_i, h in enumerate(headers2):
            cell = t2.cell(0, c_i)
            cell.text = h
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(128, 100, 162)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            p.font.name = 'Arial'
            p.font.size = Pt(8.5)
            p.font.bold = True
            p.font.color.rgb = RGBColor(255, 255, 255)

        eps_list_2 = [
            ('SALUD TOTAL', 'Salud Total'),
            ('SANITAS EPS', 'Sanitas'),
            ('EMSSANAR', 'Emssanar'),
            ('EPS FAMILIAR', 'Familiar de Co'),
            ('FOMAG', 'Fomag'),
            ('UNICAUCA', 'Unicauca'),
            ('PARTICULAR', 'Particulares')
        ]
        tot_inicio = sum(pob_inicio.values())
        for r_i, (eps_k, eps_d) in enumerate(eps_list_2, start=1):
            c_cnt = vc.get(eps_k, 0)
            ini = pob_inicio.get(eps_k, 0)
            var = f"{((c_cnt - ini) / c_cnt * 100):.0f}%" if c_cnt > 0 else "0%"
            ano_ing = ano_ingreso_eps.get(eps_k, '')
            row_vals = [eps_d, f"{ini:,}".replace(',', '.'), f"{c_cnt:,}".replace(',', '.'), var, ano_ing]
            for c_i, val in enumerate(row_vals):
                cell = t2.cell(r_i, c_i)
                cell.text = val
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(255, 255, 255) if (r_i % 2 == 1) else RGBColor(248, 246, 252)
                p = cell.text_frame.paragraphs[0]
                p.alignment = PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.RIGHT
                p.font.name = 'Arial'
                p.font.size = Pt(8)
                p.font.bold = (c_i == 0)
                p.font.color.rgb = RGBColor(0, 0, 0)

        # Total fila 8
        tot_var = f"{((total_casos - tot_inicio) / total_casos * 100):.0f}%"
        row_tot_2 = ['Total', f"{tot_inicio:,}".replace(',', '.'), f"{total_casos:,}".replace(',', '.'), tot_var, '']
        for c_i, val in enumerate(row_tot_2):
            cell = t2.cell(8, c_i)
            cell.text = val
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(230, 225, 240)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.RIGHT
            p.font.name = 'Arial'
            p.font.size = Pt(8)
            p.font.bold = True
            p.font.color.rgb = RGBColor(0, 0, 0)

    def _actualizar_slide_9(self):
        s9 = self.prs.slides[8]
        t_shape = None
        for sh in s9.shapes:
            if sh.has_table:
                t_shape = sh
                break

        if not t_shape:
            return

        df = self.engine.df
        mes_names = {1:'ene-26', 2:'feb-26', 3:'mar-26', 4:'abr-26', 5:'may-26', 6:'jun-26', 7:'jul-26', 8:'ago-26', 9:'sep-26', 10:'oct-26', 11:'nov-26', 12:'dic-26'}
        mes_limite = self.engine._mes_to_num(self.mes_corte)

        dx_order = ['2024', '2025'] + [mes_names[m] for m in range(1, mes_limite + 1)]
        ing_order = ['2025'] + [mes_names[m] for m in range(1, mes_limite + 1)]

        def get_dx_cat(row):
            ano = row['ANO_DX']
            mes = row['MES_DX']
            if pd.isna(ano) or ano <= 2024: return '2024'
            elif ano == 2025: return '2025'
            elif ano == 2026: return mes_names.get(int(mes), '2026') if pd.notna(mes) else '2026'
            return '2026'

        def get_ing_cat(row):
            ano = row['ANO_INGRESO']
            mes = row['MES_INGRESO']
            if pd.isna(ano) or ano <= 2025: return '2025'
            elif ano == 2026: return mes_names.get(int(mes), '2026') if pd.notna(mes) else '2026'
            return '2026'

        df_copy = df.copy()
        df_copy['CAT_DX'] = df_copy.apply(get_dx_cat, axis=1)
        df_copy['CAT_ING'] = df_copy.apply(get_ing_cat, axis=1)

        ct = pd.crosstab(df_copy['CAT_DX'], df_copy['CAT_ING'])
        ct = ct.reindex(index=dx_order, columns=ing_order, fill_value=0)

        col_totals = ct.sum(axis=0)
        row_totals = ct.sum(axis=1)
        grand_total = ct.values.sum()

        # Porcentajes por columna
        ct_pct = ct.copy().astype(float)
        for col in ing_order:
            tot = col_totals[col]
            ct_pct[col] = (ct[col] / tot * 100.0) if tot > 0 else 0.0

        # Dimensiones deseadas:
        target_cols = len(ing_order) + 3
        tbl_elem = t_shape.table._tbl
        tblGrid = tbl_elem.find('{http://schemas.openxmlformats.org/drawingml/2006/main}tblGrid')

        # Añadir columnas necesarias antes de TOTAL
        while len(tblGrid.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}gridCol')) < target_cols:
            grid_cols = tblGrid.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}gridCol')
            new_col = copy.deepcopy(grid_cols[-2])
            tblGrid.insert(len(grid_cols) - 1, new_col)
            for tr in tbl_elem.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}tr'):
                tcs = tr.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}tc')
                new_tc = copy.deepcopy(tcs[-2])
                txBody = new_tc.find('{http://schemas.openxmlformats.org/drawingml/2006/main}txBody')
                if txBody is not None:
                    for p in txBody.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}p'):
                        for r in p.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}r'):
                            t_elem = r.find('{http://schemas.openxmlformats.org/drawingml/2006/main}t')
                            if t_elem is not None: t_elem.text = ""
                tr.insert(len(tcs) - 1, new_tc)

        # Añadir filas necesarias de conteo (antes de Total general)
        rows = tbl_elem.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}tr')
        tg_idx = None
        for r_i, tr in enumerate(rows):
            for tc in tr.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}tc'):
                if "Total general" in "".join(tc.itertext()):
                    tg_idx = r_i
                    break
            if tg_idx is not None: break

        if tg_idx is not None:
            current_count_rows = tg_idx - 2
            needed_count_rows = len(dx_order) - current_count_rows
            for _ in range(needed_count_rows):
                rows_now = tbl_elem.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}tr')
                ref_row = rows_now[tg_idx - 1]
                new_row = copy.deepcopy(ref_row)
                for tc in new_row.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}tc'):
                    txBody = tc.find('{http://schemas.openxmlformats.org/drawingml/2006/main}txBody')
                    if txBody is not None:
                        for p in txBody.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}p'):
                            for r in p.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}r'):
                                t_elem = r.find('{http://schemas.openxmlformats.org/drawingml/2006/main}t')
                                if t_elem is not None: t_elem.text = ""
                tbl_elem.insert(tg_idx, new_row)
                tg_idx += 1

        # Añadir filas necesarias de porcentaje al final
        rows_after_tg = len(tbl_elem.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}tr')) - (tg_idx + 1)
        needed_pct_rows = len(dx_order) - rows_after_tg
        for _ in range(needed_pct_rows):
            rows_now = tbl_elem.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}tr')
            ref_row = rows_now[-1]
            new_row = copy.deepcopy(ref_row)
            for tc in new_row.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}tc'):
                txBody = tc.find('{http://schemas.openxmlformats.org/drawingml/2006/main}txBody')
                if txBody is not None:
                    for p in txBody.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}p'):
                        for r in p.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}r'):
                            t_elem = r.find('{http://schemas.openxmlformats.org/drawingml/2006/main}t')
                            if t_elem is not None: t_elem.text = ""
            tbl_elem.append(new_row)

        # Llenar todas las celdas de t_shape.table
        t = t_shape.table
        headers_ing = ['Mes / año de diagnóstico', 'Mes /año'] + ing_order + ['TOTAL']
        for c_i, h in enumerate(headers_ing):
            if c_i < len(t.columns):
                t.cell(1, c_i).text = h
                p = t.cell(1, c_i).text_frame.paragraphs[0]
                p.alignment = PP_ALIGN.CENTER
                p.font.size = Pt(7.5)
                p.font.bold = True
                p.font.color.rgb = RGBColor(255, 255, 255)

        # Filas de Conteos
        r_offset = 2
        for i_dx, dx_cat in enumerate(dx_order):
            curr_r = r_offset + i_dx
            t.cell(curr_r, 1).text = dx_cat
            p1 = t.cell(curr_r, 1).text_frame.paragraphs[0]
            p1.font.size = Pt(7.5)
            p1.font.bold = True
            p1.font.color.rgb = RGBColor(255, 255, 255)
            p1.alignment = PP_ALIGN.CENTER

            for i_ing, ing_cat in enumerate(ing_order):
                val = ct.loc[dx_cat, ing_cat]
                is_invalid = False
                if dx_cat in mes_names.values() and ing_cat in mes_names.values():
                    m_dx = [k for k, v in mes_names.items() if v == dx_cat][0]
                    m_ing = [k for k, v in mes_names.items() if v == ing_cat][0]
                    if m_ing < m_dx: is_invalid = True
                elif dx_cat in mes_names.values() and ing_cat == '2025':
                    is_invalid = True
                elif dx_cat == '2025' and ing_cat == '2025':
                    is_invalid = False

                c_text = "" if is_invalid else (str(val) if val > 0 else "0")
                cell = t.cell(curr_r, 2 + i_ing)
                cell.text = c_text
                p = cell.text_frame.paragraphs[0]
                p.alignment = PP_ALIGN.CENTER
                p.font.size = Pt(7)
                p.font.color.rgb = RGBColor(0, 0, 0)

            # Columna TOTAL fila
            r_tot = row_totals[dx_cat]
            cell_tot = t.cell(curr_r, len(ing_order) + 2)
            cell_tot.text = str(r_tot)
            p = cell_tot.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            p.font.size = Pt(7)
            p.font.bold = True
            p.font.color.rgb = RGBColor(0, 0, 0)

        # Fila Total General
        tg_row = r_offset + len(dx_order)
        t.cell(tg_row, 1).text = "Total general"
        p_tg = t.cell(tg_row, 1).text_frame.paragraphs[0]
        p_tg.alignment = PP_ALIGN.CENTER
        p_tg.font.size = Pt(7.5)
        p_tg.font.bold = True
        p_tg.font.color.rgb = RGBColor(255, 255, 255)

        for i_ing, ing_cat in enumerate(ing_order):
            c_tot = col_totals[ing_cat]
            cell = t.cell(tg_row, 2 + i_ing)
            cell.text = str(c_tot)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            p.font.size = Pt(7)
            p.font.bold = True
            p.font.color.rgb = RGBColor(0, 0, 0)

        cell_gt = t.cell(tg_row, len(ing_order) + 2)
        cell_gt.text = str(grand_total)
        p_gt = cell_gt.text_frame.paragraphs[0]
        p_gt.alignment = PP_ALIGN.CENTER
        p_gt.font.size = Pt(7)
        p_gt.font.bold = True
        p_gt.font.color.rgb = RGBColor(0, 0, 0)

        # Filas de Porcentajes
        r_pct_offset = tg_row + 1
        for i_dx, dx_cat in enumerate(dx_order):
            curr_r = r_pct_offset + i_dx
            t.cell(curr_r, 1).text = dx_cat
            p1 = t.cell(curr_r, 1).text_frame.paragraphs[0]
            p1.font.size = Pt(7.5)
            p1.font.bold = True
            p1.font.color.rgb = RGBColor(255, 255, 255)
            p1.alignment = PP_ALIGN.CENTER

            for i_ing, ing_cat in enumerate(ing_order):
                val_pct = ct_pct.loc[dx_cat, ing_cat]
                is_invalid = False
                if dx_cat in mes_names.values() and ing_cat in mes_names.values():
                    m_dx = [k for k, v in mes_names.items() if v == dx_cat][0]
                    m_ing = [k for k, v in mes_names.items() if v == ing_cat][0]
                    if m_ing < m_dx: is_invalid = True
                elif dx_cat in mes_names.values() and ing_cat == '2025':
                    is_invalid = True

                c_text = "" if is_invalid else f"{val_pct:.1f}%".replace('.', ',')
                cell = t.cell(curr_r, 2 + i_ing)
                cell.text = c_text
                p = cell.text_frame.paragraphs[0]
                p.alignment = PP_ALIGN.CENTER
                p.font.size = Pt(7)
                p.font.color.rgb = RGBColor(0, 0, 0)

            # Columna TOTAL % fila
            r_pct_tot = (row_totals[dx_cat] / grand_total * 100.0) if grand_total > 0 else 0.0
            cell_tot = t.cell(curr_r, len(ing_order) + 2)
            cell_tot.text = f"{r_pct_tot:.1f}%".replace('.', ',')
            p = cell_tot.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            p.font.size = Pt(7)
            p.font.bold = True
            p.font.color.rgb = RGBColor(0, 0, 0)

        # Actualizar Callout (CuadroTexto 7)
        same_month_pcts = []
        next_month_pcts = []
        two_months_pcts = []
        for m in range(1, mes_limite + 1):
            m_label = mes_names[m]
            same_pct = ct_pct.loc[m_label, m_label] if m_label in ct_pct.index and m_label in ct_pct.columns else 0
            same_month_pcts.append(same_pct)
            if m > 1:
                prev_label = mes_names[m - 1]
                next_pct = ct_pct.loc[prev_label, m_label] if prev_label in ct_pct.index and m_label in ct_pct.columns else 0
                next_month_pcts.append(next_pct)
            if m > 2:
                prev2_label = mes_names[m - 2]
                two_pct = ct_pct.loc[prev2_label, m_label] if prev2_label in ct_pct.index and m_label in ct_pct.columns else 0
                two_months_pcts.append(two_pct)

        avg_same = np.mean(same_month_pcts) if same_month_pcts else 0
        avg_next = np.mean(next_month_pcts) if next_month_pcts else 0
        avg_two = np.mean(two_months_pcts) if two_months_pcts else 0

        for sh in s9.shapes:
            if sh.has_text_frame:
                txt = sh.text_frame.text
                if "Del total de ingresos mensuales" in txt:
                    str_two = f"{avg_two:.1f}".replace('.', ',')
                    sh.text_frame.text = (
                        f"Del total de ingresos mensuales de {self.ano_corte}, en promedio, el {avg_same:.0f}% de los "
                        f"incidentes ingresan a la cohorte en el mismo mes de su diagnóstico; el {avg_next:.0f}% ingresan en "
                        f"el mes siguiente a su diagnóstico. El {str_two}% ingresan a la cohorte dos meses después de su diagnóstico."
                    )
                    if sh.text_frame.paragraphs:
                        p = sh.text_frame.paragraphs[0]
                        p.font.name = 'Arial'
                        p.font.size = Pt(10)
                        p.font.color.rgb = RGBColor(80, 80, 80)
                elif "Fuente: Cohorte" in txt or "Fuente:" in txt:
                    sh.text_frame.text = f"Fuente: Cohorte oncológica INOOS {self.mes_corte} {self.ano_corte}"
                    if sh.text_frame.paragraphs:
                        p = sh.text_frame.paragraphs[0]
                        p.font.name = 'Arial'
                        p.font.size = Pt(8.5)
                        p.font.color.rgb = RGBColor(128, 128, 128)

    def _actualizar_slides_salud_total(self):
        print("Actualizando láminas Salud Total (Slides 36 - 48)...")
        
        # Slide 36: Histórico Ingresos Salud Total
        s36 = self.prs.slides[35]
        for shape in s36.shapes:
            if shape.has_chart:
                meses, ingresos_ano = self.engine.get_ingresos_mensuales(eps='SALUD TOTAL')
                update_chart_xml(shape.chart, series_values=[None, None, ingresos_ano])

        # Slide 37: Prevalencia Salud Total
        s37 = self.prs.slides[36]
        for shape in s37.shapes:
            if shape.has_chart:
                meses, casos_prev, tasas_prev = self.engine.get_prevalencia_mensual(eps='SALUD TOTAL')
                update_chart_xml(shape.chart, series_values=[None, casos_prev, None, tasas_prev])

        # Slide 38: Incidencia Salud Total
        s38 = self.prs.slides[37]
        for shape in s38.shapes:
            if shape.has_chart:
                meses, incid_casos, incid_tasas = self.engine.get_incidencia_mensual(eps='SALUD TOTAL')
                update_chart_xml(shape.chart, series_values=[None, incid_casos, None, incid_tasas])

        # Slide 41: Distribución Cáncer Salud Total
        s41 = self.prs.slides[40]
        for shape in s41.shapes:
            if shape.has_chart:
                cats, casos, tasas = self.engine.get_distribucion_agrupador(eps='SALUD TOTAL')
                update_chart_xml(shape.chart, new_categories=cats, series_values=[casos, tasas])

        # Slide 42: Priorizados Salud Total
        s42 = self.prs.slides[41]
        for shape in s42.shapes:
            if shape.has_chart:
                t = shape.chart.chart_title.text_frame.text if shape.chart.has_title else ""
                if str(self.ano_corte - 1) not in t:
                    cats, casos, tasas = self.engine.get_distribucion_agrupador(eps='SALUD TOTAL', prioridad='priorizados')
                    update_chart_xml(shape.chart, new_categories=cats, series_values=[casos, tasas])

        # Slide 43: No Priorizados Salud Total
        s43 = self.prs.slides[42]
        for shape in s43.shapes:
            if shape.has_chart:
                t = shape.chart.chart_title.text_frame.text if shape.chart.has_title else ""
                if str(self.ano_corte - 1) not in t:
                    cats, casos, tasas = self.engine.get_distribucion_agrupador(eps='SALUD TOTAL', prioridad='no_priorizados')
                    update_chart_xml(shape.chart, new_categories=cats, series_values=[casos, tasas])

        # Slide 48: Intención de Tratamiento Salud Total
        s48 = self.prs.slides[47]
        for shape in s48.shapes:
            if shape.has_table:
                table = shape.table
                intencion_datos, total_st = self.engine.get_intencion_tratamiento_salud_total()
                for cell in table.rows[0].cells:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = COLOR_LILA
                    for p in cell.text_frame.paragraphs:
                        p.font.color.rgb = COLOR_BLANCO
                        p.font.bold = True
                for r_idx, (cat_nombre, conteo, pct) in enumerate(intencion_datos, start=1):
                    if r_idx < len(table.rows):
                        table.rows[r_idx].cells[0].text = cat_nombre
                        table.rows[r_idx].cells[1].text = str(conteo)
                        table.rows[r_idx].cells[2].text = f"{pct:.1f}%"

    def _actualizar_slides_sanitas(self):
        print("Actualizando láminas Sanitas EPS (Slides 56 - 61)...")
        
        # Slide 56: Ingresos Sanitas
        s56 = self.prs.slides[55]
        for shape in s56.shapes:
            if shape.has_chart:
                meses, ingresos_ano = self.engine.get_ingresos_mensuales(eps='SANITAS EPS')
                tasas_ano = [(c / self.engine.poblaciones['SANITAS EPS']) * 100000.0 if c is not None else None for c in ingresos_ano]
                update_chart_xml(shape.chart, series_values=[None, ingresos_ano, None, tasas_ano])

        # Slide 57: Incidencia Sanitas
        s57 = self.prs.slides[56]
        for shape in s57.shapes:
            if shape.has_chart:
                meses, incid_casos, incid_tasas = self.engine.get_incidencia_mensual(eps='SANITAS EPS')
                update_chart_xml(shape.chart, series_values=[None, incid_casos, None, incid_tasas])

        # Slide 58: Prevalencia Sanitas
        s58 = self.prs.slides[57]
        for shape in s58.shapes:
            if shape.has_chart:
                meses, casos_prev, tasas_prev = self.engine.get_prevalencia_mensual(eps='SANITAS EPS')
                update_chart_xml(shape.chart, series_values=[None, casos_prev, None, tasas_prev])

        # Slide 59: Distribución Cáncer Sanitas
        s59 = self.prs.slides[58]
        for shape in s59.shapes:
            if shape.has_chart:
                cats, casos, tasas = self.engine.get_distribucion_agrupador(eps='SANITAS EPS')
                update_chart_xml(shape.chart, new_categories=cats, series_values=[casos, tasas])

        # Slide 60: Priorizados Sanitas
        s60 = self.prs.slides[59]
        for shape in s60.shapes:
            if shape.has_chart:
                t = shape.chart.chart_title.text_frame.text if shape.chart.has_title else ""
                if str(self.ano_corte - 1) not in t:
                    cats, casos, tasas = self.engine.get_distribucion_agrupador(eps='SANITAS EPS', prioridad='priorizados')
                    update_chart_xml(shape.chart, new_categories=cats, series_values=[casos, tasas])

        # Slide 61: No Priorizados Sanitas
        s61 = self.prs.slides[60]
        for shape in s61.shapes:
            if shape.has_chart:
                t = shape.chart.chart_title.text_frame.text if shape.chart.has_title else ""
                if str(self.ano_corte - 1) not in t:
                    cats, casos, tasas = self.engine.get_distribucion_agrupador(eps='SANITAS EPS', prioridad='no_priorizados')
                    update_chart_xml(shape.chart, new_categories=cats, series_values=[casos, tasas])

    def _actualizar_slides_emssanar(self):
        print("Actualizando láminas Emssanar (Slides 73 - 77)...")
        
        # Slide 73: Ingresos Emssanar
        s73 = self.prs.slides[72]
        for shape in s73.shapes:
            if shape.has_chart:
                meses, ingresos_ano = self.engine.get_ingresos_mensuales(eps='EMSSANAR')
                tasas_ano = [(c / self.engine.poblaciones['EMSSANAR']) * 100000.0 if c is not None else None for c in ingresos_ano]
                update_chart_xml(shape.chart, series_values=[None, ingresos_ano, None, tasas_ano])

        # Slide 74: Incidencia Emssanar
        s74 = self.prs.slides[73]
        for shape in s74.shapes:
            if shape.has_chart:
                meses, incid_casos, incid_tasas = self.engine.get_incidencia_mensual(eps='EMSSANAR')
                update_chart_xml(shape.chart, series_values=[None, incid_casos, None, incid_tasas])

        # Slide 75: Distribución Cáncer Emssanar (Incidencia y Prevalencia)
        s75 = self.prs.slides[74]
        for c_idx, shape in enumerate([sh for sh in s75.shapes if sh.has_chart]):
            if c_idx == 0:
                # Gráfico 1: Tasa de incidencia de cánceres Emssanar (Año actual 2026)
                cats, casos, tasas = self.engine.get_distribucion_incidencia_agrupador(eps='EMSSANAR', ano=self.ano_corte)
                update_chart_xml(shape.chart, new_categories=cats, series_values=[casos, tasas])
            elif c_idx == 1:
                # Gráfico 2: Tasa de prevalencia de cánceres Emssanar (Cohorte acumulada)
                cats, casos, tasas = self.engine.get_distribucion_agrupador(eps='EMSSANAR')
                update_chart_xml(shape.chart, new_categories=cats, series_values=[casos, tasas])

        # Slide 76: Prevalencia Emssanar
        s76 = self.prs.slides[75]
        for shape in s76.shapes:
            if shape.has_chart:
                meses, casos_prev, tasas_prev = self.engine.get_prevalencia_mensual(eps='EMSSANAR')
                update_chart_xml(shape.chart, series_values=[None, casos_prev, None, tasas_prev])

        # Slide 77: Priorizados y No Priorizados Emssanar
        s77 = self.prs.slides[76]
        for c_idx, shape in enumerate([sh for sh in s77.shapes if sh.has_chart]):
            t = shape.chart.chart_title.text_frame.text if shape.chart.has_title else ""
            if "no priorizados" in t.lower():
                cats, casos, tasas = self.engine.get_distribucion_agrupador(eps='EMSSANAR', prioridad='no_priorizados')
                update_chart_xml(shape.chart, new_categories=cats, series_values=[casos, tasas])
            elif "priorizados" in t.lower():
                cats, casos, tasas = self.engine.get_distribucion_agrupador(eps='EMSSANAR', prioridad='priorizados')
                update_chart_xml(shape.chart, new_categories=cats, series_values=[casos, tasas])

    def _actualizar_slides_fomag(self):
        print("Actualizando láminas Fomag (Slides 93 - 95)...")
        s93 = self.prs.slides[92]
        for shape in s93.shapes:
            if shape.has_chart:
                meses, ingresos_ano = self.engine.get_ingresos_mensuales(eps='FOMAG')
                update_chart_xml(shape.chart, series_values=[None, None, ingresos_ano])

        s94 = self.prs.slides[93]
        for shape in s94.shapes:
            if shape.has_chart:
                meses, casos_prev, tasas_prev = self.engine.get_prevalencia_mensual(eps='FOMAG')
                update_chart_xml(shape.chart, series_values=[None, casos_prev, None, tasas_prev])

        s95 = self.prs.slides[94]
        for shape in s95.shapes:
            if shape.has_chart:
                cats, casos, tasas = self.engine.get_distribucion_agrupador(eps='FOMAG')
                update_chart_xml(shape.chart, new_categories=cats, series_values=[casos, tasas])

    def _actualizar_slides_familiar(self):
        print("Actualizando láminas Familiar de Colombia (Slides 104 - 106)...")
        s104 = self.prs.slides[103]
        for shape in s104.shapes:
            if shape.has_chart:
                meses, incid_casos, incid_tasas = self.engine.get_incidencia_mensual(eps='EPS FAMILIAR')
                update_chart_xml(shape.chart, series_values=[incid_casos, incid_tasas])

        s105 = self.prs.slides[104]
        for shape in s105.shapes:
            if shape.has_chart:
                meses, casos_prev, tasas_prev = self.engine.get_prevalencia_mensual(eps='EPS FAMILIAR')
                update_chart_xml(shape.chart, series_values=[casos_prev, tasas_prev])

        s106 = self.prs.slides[105]
        for shape in s106.shapes:
            if shape.has_chart:
                cats, casos, tasas = self.engine.get_distribucion_agrupador(eps='EPS FAMILIAR')
                update_chart_xml(shape.chart, new_categories=cats, series_values=[casos, tasas])


def main():
    parser = argparse.ArgumentParser(description="Generador Automatizado de Informes de Junta Directiva INOOS")
    parser.add_argument("--excel", default="BD pacientes Inoos SEPTIEMBRE 2026 .xlsx", help="Ruta de la base de datos Excel")
    parser.add_argument("--template", default="template_junta.pptx", help="Ruta de la plantilla PowerPoint")
    parser.add_argument("--output", default="Informe_Junta_Directiva_Generado.pptx", help="Ruta de salida del informe PPTX")
    parser.add_argument("--mes", default="Septiembre", help="Mes de corte del informe (ej. Septiembre)")
    parser.add_argument("--ano", default=2026, type=int, help="Año de corte del informe (ej. 2026)")
    
    args = parser.parse_args()
    
    generador = GeneradorInformeJunta(
        excel_path=args.excel,
        template_path=args.template,
        output_path=args.output,
        mes_corte=args.mes,
        ano_corte=args.ano
    )
    generador.generar()

if __name__ == "__main__":
    main()
