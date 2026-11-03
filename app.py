import os
import sys
import site
import time
import json
import traceback
import socket
import argparse
import webbrowser
import unicodedata
import re
from datetime import datetime

# Asegurar que librerías en .venv estén disponibles
venv_site = os.path.join(os.path.dirname(__file__), '.venv', 'Lib', 'site-packages')
if os.path.exists(venv_site):
    site.addsitedir(venv_site)

import json
from flask import Flask, render_template, request, jsonify, send_file, Response
from data_engine import ClinicalDataEngine
from dashboard_engine import DashboardEngine, sanitize_for_json
from generador_informe_junta import GeneradorInformeJunta

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = os.path.join(os.path.dirname(__file__), 'uploads')
app.config['MAX_CONTENT_LENGTH'] = 200 * 1024 * 1024  # 200 MB
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

DEFAULT_EXCEL = "BD pacientes Inoos SEPTIEMBRE 2026 .xlsx"
DEFAULT_TEMPLATE = "template_junta.pptx"
DEFAULT_OUTPUT = "Informe_Junta_Directiva_Generado.pptx"

MESES_NOMBRES = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre']

def detectar_mes_ano_archivo(nombre_archivo):
    """Detecta el mes y año analizado a partir del nombre del archivo Excel."""
    nombre_limpio = unicodedata.normalize('NFKD', str(nombre_archivo)).encode('ASCII', 'ignore').decode('ASCII').upper()
    mes_detectado = None
    for m in MESES_NOMBRES:
        m_ascii = unicodedata.normalize('NFKD', m).encode('ASCII', 'ignore').decode('ASCII').upper()
        if m_ascii in nombre_limpio:
            mes_detectado = m
            break
            
    match_ano = re.search(r'\b(202[0-9]|203[0-9])\b', nombre_limpio)
    ano_detectado = int(match_ano.group(1)) if match_ano else 2026
    
    return mes_detectado or "Septiembre", ano_detectado

# Estado de la base de datos activa y persistencia entre sesiones / reinicios
ACTIVE_STATE_FILE = os.path.join(app.config['UPLOAD_FOLDER'], 'active_state.json')
MONTHLY_REGISTRY_FILE = os.path.join(app.config['UPLOAD_FOLDER'], 'monthly_registry.json')

def save_active_state(state):
    """Guarda el estado activo en disco para que persista entre reinicios y múltiples workers."""
    try:
        os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
        with open(ACTIVE_STATE_FILE, 'w', encoding='utf-8') as f:
            json.dump(state, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"[WARN] No se pudo guardar active_state.json: {e}")

def load_monthly_registry():
    """Carga y sincroniza el catálogo de bases de datos registradas por mes y año."""
    registry = {}
    if os.path.exists(MONTHLY_REGISTRY_FILE):
        try:
            with open(MONTHLY_REGISTRY_FILE, 'r', encoding='utf-8') as f:
                registry = json.load(f)
        except Exception as e:
            print(f"[WARN] Error leyendo monthly_registry.json: {e}")

    updated = False

    # 1. Base default en raíz si existe físicamente
    if os.path.exists(DEFAULT_EXCEL):
        mes_d, ano_d = detectar_mes_ano_archivo(DEFAULT_EXCEL)
        k = f"{ano_d}_{mes_d.lower()}"
        if k not in registry:
            registry[k] = {
                'key': k,
                'mes': mes_d,
                'ano': ano_d,
                'filename': DEFAULT_EXCEL,
                'filepath': os.path.abspath(DEFAULT_EXCEL),
                'is_default': True,
                'updated_at': datetime.fromtimestamp(os.path.getmtime(DEFAULT_EXCEL)).isoformat()
            }
            updated = True

    # 2. Archivos presentes en uploads/
    uploads_dir = app.config['UPLOAD_FOLDER']
    if os.path.exists(uploads_dir):
        for f in os.listdir(uploads_dir):
            if f.endswith(('.xlsx', '.xlsm')) and not f.startswith('~$'):
                fpath = os.path.join(uploads_dir, f)
                mes_d, ano_d = detectar_mes_ano_archivo(f)
                k = f"{ano_d}_{mes_d.lower()}"
                if k not in registry or not os.path.exists(registry[k].get('filepath', '')):
                    registry[k] = {
                        'key': k,
                        'mes': mes_d,
                        'ano': ano_d,
                        'filename': f,
                        'filepath': os.path.abspath(fpath),
                        'is_default': False,
                        'updated_at': datetime.fromtimestamp(os.path.getmtime(fpath)).isoformat()
                    }
                    updated = True

    # 3. Limpiar entradas de archivos borrados
    to_del = [k for k, v in registry.items() if not os.path.exists(v.get('filepath', ''))]
    for k in to_del:
        del registry[k]
        updated = True

    if updated:
        save_monthly_registry(registry)

    return registry

def save_monthly_registry(registry):
    """Guarda el catálogo persistente de bases en disco."""
    try:
        os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
        with open(MONTHLY_REGISTRY_FILE, 'w', encoding='utf-8') as f:
            json.dump(registry, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"[WARN] Error guardando monthly_registry.json: {e}")

def get_active_state():
    """
    Recupera el estado de la base activa de forma persistente y sincronizada.
    1. Si existe active_state.json y el archivo referenciado existe en disco, se utiliza.
    2. Si no, busca en el catálogo mensual el mes más reciente.
    3. Si no, verifica si DEFAULT_EXCEL existe en la raíz del proyecto.
    4. Si no existe ningún archivo en disco, retorna un estado 'sin_base' seguro.
    """
    # 1. Intentar leer active_state.json
    if os.path.exists(ACTIVE_STATE_FILE):
        try:
            with open(ACTIVE_STATE_FILE, 'r', encoding='utf-8') as f:
                state = json.load(f)
                fpath = state.get('filepath')
                if fpath and os.path.exists(fpath):
                    CURRENT_ACTIVE.update(state)
                    return state
        except Exception as e:
            print(f"[WARN] Error leyendo active_state.json: {e}")

    # 2. Buscar en el catálogo mensual
    registry = load_monthly_registry()
    if registry:
        sorted_keys = sorted(
            registry.keys(),
            key=lambda k: (
                registry[k].get('ano', 0),
                registry[k].get('updated_at', '')
            ),
            reverse=True
        )
        best = registry[sorted_keys[0]]
        state = {
            'filepath': best['filepath'],
            'filename': best['filename'],
            'mes': best['mes'],
            'ano': best['ano'],
            'is_default': best.get('is_default', False),
            'sin_base': False
        }
        save_active_state(state)
        CURRENT_ACTIVE.update(state)
        return state

    # 3. Fallback a DEFAULT_EXCEL si existe en el disco
    if os.path.exists(DEFAULT_EXCEL):
        mes_d, ano_d = detectar_mes_ano_archivo(DEFAULT_EXCEL)
        state = {
            'filepath': os.path.abspath(DEFAULT_EXCEL),
            'filename': DEFAULT_EXCEL,
            'mes': mes_d,
            'ano': ano_d,
            'is_default': True,
            'sin_base': False
        }
        save_active_state(state)
        CURRENT_ACTIVE.update(state)
        return state

    # 4. Sin base disponible en el servidor (p. ej. en contenedor limpio de Render)
    state = {
        'filepath': None,
        'filename': None,
        'mes': 'Septiembre',
        'ano': 2026,
        'is_default': False,
        'sin_base': True
    }
    CURRENT_ACTIVE.update(state)
    return state

# Inicializar diccionario global
CURRENT_ACTIVE = {
    'filepath': None,
    'filename': None,
    'mes': 'Septiembre',
    'ano': 2026,
    'is_default': False,
    'sin_base': True
}
get_active_state()

# Cache de motor para no recargar Excel en cada consulta si no cambia
ENGINE_CACHE = {}

def get_engine(excel_path=None, mes_corte=None, ano_corte=None):
    if not excel_path:
        active = get_active_state()
        excel_path = active.get('filepath')
        if not mes_corte: mes_corte = active.get('mes') or "Septiembre"
        if not ano_corte: ano_corte = active.get('ano') or 2026

    if not excel_path:
        return None

    if not os.path.isabs(excel_path):
        p_uploads = os.path.join(app.config['UPLOAD_FOLDER'], excel_path)
        p_root = os.path.join(os.path.dirname(__file__), excel_path)
        if os.path.exists(p_uploads):
            excel_path = p_uploads
        elif os.path.exists(p_root):
            excel_path = p_root

    if not os.path.exists(excel_path):
        return None

    if not mes_corte or not ano_corte:
        m, a = detectar_mes_ano_archivo(os.path.basename(excel_path))
        mes_corte = mes_corte or m
        ano_corte = ano_corte or a

    key = f"{excel_path}_{mes_corte}_{ano_corte}"
    if key not in ENGINE_CACHE:
        ENGINE_CACHE[key] = ClinicalDataEngine(excel_path, mes_corte=mes_corte, ano_corte=ano_corte)
    return ENGINE_CACHE[key]

@app.route('/')
def index():
    active = get_active_state()
    display_name = active['filename'] or "Ningún archivo cargado aún"
    return render_template('index.html', default_excel=display_name, active_state=active)

@app.route('/api/files', methods=['GET'])
def list_files():
    """Lista las bases de datos registradas por mes y disponibles para alternar al instante."""
    registry = load_monthly_registry()
    active = get_active_state()

    # Formato plano para compatibilidad y dropdowns
    files = []
    for k, item in sorted(registry.items(), key=lambda x: (x[1].get('ano', 0), x[1].get('updated_at', '')), reverse=True):
        files.append({
            'key': k,
            'filename': item['filename'],
            'filepath': item['filepath'],
            'mes': item['mes'],
            'ano': item['ano'],
            'is_default': item.get('is_default', False),
            'is_active': (active.get('filepath') == item['filepath']),
            'total_registros': item.get('total_registros', 0)
        })

    return jsonify({
        'status': 'success',
        'active': active,
        'files': files,
        'monthly_registry': registry
    })

@app.route('/api/set_active_file', methods=['POST'])
def set_active_file():
    """Permite seleccionar un archivo ya cargado o cambiar de mes."""
    data = request.json or {}
    filepath = data.get('filepath') or data.get('filename')
    req_mes = data.get('mes')
    req_ano = data.get('ano')
    
    registry = load_monthly_registry()
    
    # Si viene mes y año, buscar en registry
    if req_mes and req_ano and not filepath:
        k = f"{req_ano}_{req_mes.lower()}"
        if k in registry:
            filepath = registry[k]['filepath']

    if not filepath:
        return jsonify({"error": "Ruta o periodo no especificado"}), 400
        
    if not os.path.isabs(filepath):
        p1 = os.path.join(app.config['UPLOAD_FOLDER'], filepath)
        p2 = os.path.join(os.path.dirname(__file__), filepath)
        if os.path.exists(p1):
            filepath = p1
        elif os.path.exists(p2):
            filepath = p2
            
    if not os.path.exists(filepath):
        return jsonify({"error": f"Archivo no existe: {filepath}"}), 404
        
    filename = os.path.basename(filepath)
    mes_det, ano_det = detectar_mes_ano_archivo(filename)
    mes_final = req_mes or mes_det
    ano_final = int(req_ano) if req_ano else ano_det
    
    new_state = {
        'filepath': os.path.abspath(filepath),
        'filename': filename,
        'mes': mes_final,
        'ano': ano_final,
        'is_default': (filename == DEFAULT_EXCEL),
        'sin_base': False
    }
    save_active_state(new_state)
    CURRENT_ACTIVE.update(new_state)
    
    try:
        engine = get_engine(filepath, mes_final, ano_final)
        return jsonify({
            "status": "success",
            "active": new_state,
            "total_registros": len(engine.df) if engine else 0
        })
    except Exception as e:
        return jsonify({"error": f"Error al indexar archivo: {str(e)}"}), 500

@app.route('/api/delete_monthly_base', methods=['POST'])
def delete_monthly_base():
    """Permite eliminar o reemplazar la base de un mes específico cuando el usuario requiere modificarla."""
    data = request.json or {}
    key = data.get('key')
    filepath = data.get('filepath')
    mes = data.get('mes')
    ano = data.get('ano')
    
    registry = load_monthly_registry()
    target_key = None
    if key and key in registry:
        target_key = key
    elif mes and ano:
        k = f"{ano}_{mes.lower()}"
        if k in registry: target_key = k
    elif filepath:
        for k, v in registry.items():
            if v.get('filepath') == filepath or v.get('filename') == filepath:
                target_key = k
                break
                
    if not target_key or target_key not in registry:
        return jsonify({"error": "Base de datos no encontrada para este periodo"}), 404
        
    item = registry[target_key]
    target_file = item.get('filepath')
    
    # Si no es la base de solo lectura predeterminada de la raíz, borrarla de uploads
    if target_file and os.path.exists(target_file) and not item.get('is_default', False):
        try:
            os.remove(target_file)
        except Exception as e:
            print(f"[WARN] Error eliminando archivo físico: {e}")
            
    del registry[target_key]
    save_monthly_registry(registry)
    
    # Limpiar caché
    if target_file:
        keys_to_del = [k for k in ENGINE_CACHE if target_file in k]
        for k in keys_to_del:
            del ENGINE_CACHE[k]
            
    # Si la base eliminada era la activa, seleccionar la siguiente
    active_path = CURRENT_ACTIVE.get('filepath')
    if target_file and active_path and os.path.abspath(target_file) == os.path.abspath(active_path):
        if os.path.exists(ACTIVE_STATE_FILE):
            os.remove(ACTIVE_STATE_FILE)
            
    new_active = get_active_state()
    return jsonify({
        "status": "success",
        "message": f"Base de {item.get('mes')} {item.get('ano')} eliminada. Puedes cargar un archivo nuevo para este mes.",
        "active": new_active,
        "monthly_registry": registry
    })

@app.route('/api/kpis', methods=['GET'])
def get_kpis():
    active = get_active_state()
    excel_file = request.args.get('excel') or active.get('filepath')
    if not excel_file:
        return jsonify({"error": "No hay base de datos activa cargada", "status": "no_file"}), 404

    if not os.path.isabs(excel_file):
        p1 = os.path.join(app.config['UPLOAD_FOLDER'], excel_file)
        p2 = os.path.join(os.path.dirname(__file__), excel_file)
        if os.path.exists(p1):
            excel_file = p1
        elif os.path.exists(p2):
            excel_file = p2

    if not os.path.exists(excel_file):
        return jsonify({"error": f"Archivo no encontrado: {excel_file}", "status": "no_file"}), 404
        
    mes = request.args.get('mes') or active.get('mes') or 'Septiembre'
    ano = int(request.args.get('ano') or active.get('ano') or 2026)
    
    engine = get_engine(excel_file, mes, ano)
    if not engine:
        return jsonify({"error": f"Archivo Excel no encontrado: {excel_file}"}), 404
        
    df = engine.df
    total_registros = len(df)
    
    # Distribución por EPS
    eps_counts = df['EPS_CANONICA'].value_counts().to_dict()
    
    # Priorizados vs No Priorizados
    prio_counts = {
        "Priorizados": int(df['ES_PRIORIZADO'].sum()),
        "No Priorizados": int((~df['ES_PRIORIZADO']).sum())
    }
    
    # Top 5 tumores generales
    top_tumores = df['AGRUPADOR'].value_counts().head(5).to_dict()
    
    # Denominadores
    poblaciones = engine.poblaciones
    
    return jsonify({
        "status": "success",
        "active_filename": os.path.basename(excel_file),
        "active_filepath": excel_file,
        "mes": mes,
        "ano": ano,
        "corte_display": f"Corte: {mes} {ano}",
        "total_registros": total_registros,
        "duplicados_preservados": True,
        "eps_distribucion": eps_counts,
        "prioridad_distribucion": prio_counts,
        "top_tumores": top_tumores,
        "poblaciones": poblaciones
    })

@app.route('/api/upload', methods=['POST'])
def upload_file():
    if 'file' not in request.files:
        return jsonify({"error": "No se envió ningún archivo"}), 400
    file = request.files['file']
    if file.filename == '':
        return jsonify({"error": "Nombre de archivo vacío"}), 400
        
    if not file.filename.endswith(('.xlsx', '.xlsm')):
        return jsonify({"error": "El archivo debe ser un Excel (.xlsx o .xlsm)"}), 400

    # Mes y año especificados por el usuario o detectados automáticamente
    req_mes = request.form.get('mes')
    req_ano = request.form.get('ano')
    mes_det, ano_det = detectar_mes_ano_archivo(file.filename)
    
    mes_final = req_mes if (req_mes and req_mes in MESES_NOMBRES) else mes_det
    try:
        ano_final = int(req_ano) if req_ano else ano_det
    except Exception:
        ano_final = ano_det

    save_path = os.path.join(app.config['UPLOAD_FOLDER'], file.filename)
    file.save(save_path)
    save_path_abs = os.path.abspath(save_path)
    
    # Invalidar cache anterior si existía
    keys_to_del = [k for k in ENGINE_CACHE if save_path_abs in k or save_path in k]
    for k in keys_to_del:
        del ENGINE_CACHE[k]

    # Registrar en catálogo mensual persistente
    registry = load_monthly_registry()
    month_key = f"{ano_final}_{mes_final.lower()}"
    registry[month_key] = {
        'key': month_key,
        'mes': mes_final,
        'ano': ano_final,
        'filename': file.filename,
        'filepath': save_path_abs,
        'is_default': False,
        'updated_at': datetime.now().isoformat()
    }
        
    # Guardar estado activo persistente
    new_state = {
        'filepath': save_path_abs,
        'filename': file.filename,
        'mes': mes_final,
        'ano': ano_final,
        'is_default': False,
        'sin_base': False
    }
    save_active_state(new_state)
    CURRENT_ACTIVE.update(new_state)
        
    try:
        engine = get_engine(save_path_abs, mes_final, ano_final)
        total_reg = len(engine.df) if engine else 0
        registry[month_key]['total_registros'] = total_reg
        save_monthly_registry(registry)

        return jsonify({
            "status": "success",
            "message": f"Base de {mes_final} {ano_final} cargada e indexada correctamente",
            "filename": file.filename,
            "filepath": save_path_abs,
            "detected_mes": mes_final,
            "detected_ano": ano_final,
            "corte_display": f"Corte: {mes_final} {ano_final}",
            "total_registros": total_reg,
            "month_key": month_key,
            "monthly_registry": registry
        })
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": f"Error al procesar el Excel: {str(e)}"}), 500

@app.route('/api/generate', methods=['POST'])
def generate_report():
    data = request.json or {}
    active = get_active_state()
    mes = data.get('mes') or active.get('mes') or 'Septiembre'
    ano = int(data.get('ano') or active.get('ano') or 2026)
    excel_path = data.get('excel_path') or active.get('filepath')

    if not excel_path:
        return jsonify({"error": "No hay base de datos activa cargada para generar el informe"}), 404
    
    if not os.path.isabs(excel_path):
        p1 = os.path.join(app.config['UPLOAD_FOLDER'], excel_path)
        p2 = os.path.join(os.path.dirname(__file__), excel_path)
        if os.path.exists(p1):
            excel_path = p1
        elif os.path.exists(p2):
            excel_path = p2
        
    if not os.path.exists(excel_path):
        return jsonify({"error": f"Base de datos no encontrada: {excel_path}"}), 404
        
    template_path = os.path.join(os.path.dirname(__file__), DEFAULT_TEMPLATE)
    if not os.path.exists(template_path):
        return jsonify({"error": f"Plantilla maestra no encontrada: {template_path}"}), 404
        
    out_name = f"Informe_Junta_Directiva_{mes}_{ano}.pptx"
    output_path = os.path.join(os.path.dirname(__file__), out_name)
    
    start_time = time.time()
    try:
        generador = GeneradorInformeJunta(
            excel_path=excel_path,
            template_path=template_path,
            output_path=output_path,
            mes_corte=mes,
            ano_corte=ano
        )
        generador.generar()
        duration = round(time.time() - start_time, 2)
        size_mb = round(os.path.getsize(output_path) / (1024 * 1024), 2)
        
        return jsonify({
            "status": "success",
            "message": "Informe de Junta Directiva generado con éxito",
            "output_filename": out_name,
            "duration_seconds": duration,
            "file_size_mb": size_mb,
            "slides_count": len(generador.prs.slides)
        })
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": f"Fallo en la generación: {str(e)}"}), 500

@app.route('/api/download/<filename>')
def download_file(filename):
    file_path = os.path.join(os.path.dirname(__file__), filename)
    if not os.path.exists(file_path):
        file_path = os.path.join(os.path.dirname(__file__), DEFAULT_OUTPUT)
    if not os.path.exists(file_path):
        return "Archivo no encontrado", 404
        
    return send_file(file_path, as_attachment=True, download_name=filename)

@app.route('/api/test', methods=['GET'])
def run_tests():
    from test_verificacion import VerificadorConcordancia
    active = get_active_state()
    fpath = active.get('filepath')
    if not fpath or not os.path.exists(fpath):
        return jsonify({"error": "No hay base de datos cargada para auditar"}), 404
    try:
        verificador = VerificadorConcordancia(
            excel_path=fpath,
            pptx_ref_path="INFORME JUNTA SEPTIEMBRE 2026 V3.pptx",
            pptx_gen_path=DEFAULT_OUTPUT
        )
        res = verificador.ejecutar_todas()
        return jsonify({
            "status": "success",
            "total_pruebas": res["total_pruebas"],
            "exitosas": res["exitosas"],
            "discrepancias": res["discrepancias"],
            "porcentaje_concordancia": res["porcentaje_concordancia"]
        })
    except Exception as e:
        return jsonify({"error": str(e)}), 500

# ==========================================
# RUTAS DEL TABLERO DE MANDO (DASHBOARD)
# ==========================================

DASHBOARD_ENGINE_CACHE = {}

def get_dashboard_engine(excel_path=None):
    active = get_active_state()
    if not excel_path:
        excel_path = active.get('filepath')
    if not excel_path:
        return None
    if not os.path.isabs(excel_path):
        p1 = os.path.join(app.config['UPLOAD_FOLDER'], excel_path)
        p2 = os.path.join(os.path.dirname(__file__), excel_path)
        if os.path.exists(p1): excel_path = p1
        elif os.path.exists(p2): excel_path = p2
        else: excel_path = os.path.join(os.path.dirname(__file__), excel_path)
        
    if not os.path.exists(excel_path):
        return None
        
    engine = get_engine(excel_path, active.get('mes'), active.get('ano'))
    if not engine:
        return None
    mtime = os.path.getmtime(excel_path) if os.path.exists(excel_path) else 0
    cache_key = f"{excel_path}_{mtime}"
    if cache_key not in DASHBOARD_ENGINE_CACHE:
        DASHBOARD_ENGINE_CACHE[cache_key] = DashboardEngine(engine)
    return DASHBOARD_ENGINE_CACHE[cache_key]

@app.route('/dashboard')
def dashboard_view():
    active = get_active_state()
    display_name = active['filename'] or "Ningún archivo cargado aún"
    return render_template('dashboard.html', default_excel=display_name, active_state=active)

@app.route('/api/dashboard/filters', methods=['GET'])
def get_dashboard_filters():
    active = get_active_state()
    excel_path = request.args.get('excel') or active.get('filepath')
    if not excel_path:
        return jsonify({"error": "No hay base de datos activa cargada", "sin_base": True}), 404
    dash = get_dashboard_engine(excel_path)
    if not dash:
        return jsonify({"error": "Motor de datos no disponible para este archivo", "sin_base": True}), 404
    opts = dash.get_filter_options()
    opts['active_filename'] = os.path.basename(excel_path)
    clean_payload = sanitize_for_json({'status': 'success', 'options': opts})
    return Response(json.dumps(clean_payload, ensure_ascii=False, allow_nan=False), mimetype='application/json')

@app.route('/api/dashboard/data', methods=['POST'])
def get_dashboard_data():
    body = request.json or {}
    active = get_active_state()
    excel_path = body.get('excel') or active.get('filepath')
    if not excel_path:
        return jsonify({"error": "No hay base de datos activa cargada", "sin_base": True}), 404
    dash = get_dashboard_engine(excel_path)
    if not dash:
        return jsonify({"error": "Motor de datos no disponible para este archivo", "sin_base": True}), 404
    filters = body.get('filters', {})
    data = dash.calculate_dashboard_metrics(filters)
    data['active_filename'] = os.path.basename(excel_path)
    if 'top10_agrupadores' in data and 'top_neoplasias' not in data:
        data['top_neoplasias'] = data['top10_agrupadores']
    
    # Sanitización estricta para garantizar cumplimiento RFC-8259 sin tokens NaN
    clean_data = sanitize_for_json(data)
    json_bytes = json.dumps(clean_data, ensure_ascii=False, allow_nan=False)
    return Response(json_bytes, mimetype='application/json')

@app.route('/api/dashboard/export_csv', methods=['POST'])
def export_dashboard_csv():
    body = request.json or {}
    active = get_active_state()
    excel_path = body.get('excel') or active.get('filepath')
    if not excel_path:
        return jsonify({"error": "No hay base de datos activa cargada"}), 404
    dash = get_dashboard_engine(excel_path)
    if not dash:
        return jsonify({"error": "Motor de datos no disponible para este archivo"}), 404
    filters = body.get('filters', {})
    df_filtered = dash.filter_dataframe(filters)
    
    import io
    output = io.StringIO()
    cols_to_export = [c for c in ['PACIENTE_ID', 'EPS_CANONICA', 'REGIMEN', 'TIPO_REGISTRO', 'AGRUPADOR', 'ES_PRIORIZADO', 'ESTADIO_CLINICO', 'EDAD', 'SEXO', 'DEPARTAMENTO', 'DIAS_DX_A_CONSULTA', 'INTENCION_INICIAL', 'FECHA_INGRESO', 'FECHA_DX'] if c in df_filtered.columns]
    df_filtered[cols_to_export].to_csv(output, index=False, sep=';', encoding='utf-8-sig')
    
    mem = io.BytesIO()
    mem.write(output.getvalue().encode('utf-8-sig'))
    mem.seek(0)
    
    filename = f"Cohorte_Filtrada_{active.get('mes', 'Corte')}_{active.get('ano', '2026')}.csv"
    return send_file(mem, as_attachment=True, download_name=filename, mimetype='text/csv')


def find_available_port(start_port=5050, max_tries=50):
    """Busca automáticamente el primer puerto TCP libre para evitar colisiones."""
    for p in range(start_port, start_port + max_tries):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(('0.0.0.0', p))
                return p
            except OSError:
                continue
    return start_port

if __name__ == '__main__':
    parser = argparse.ArgumentParser(description="Servidor Web INOOS - Informe Junta Directiva")
    parser.add_argument("--port", "-p", type=int, default=int(os.environ.get('PORT', 5050)), help="Puerto para el servidor web (por defecto 5050)")
    parser.add_argument("--host", default="0.0.0.0", help="Host de enlace")
    parser.add_argument("--open", "-o", action="store_true", help="Abrir navegador automáticamente al iniciar")
    args, _ = parser.parse_known_args()

    # Comprobar si el puerto pedido está ocupado
    port = args.port
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        try:
            s.bind(('0.0.0.0', port))
        except OSError:
            print(f"[AVISO] El puerto {port} está ocupado por otra aplicación.")
            port = find_available_port(start_port=port + 1)
            print(f"[AUTO-ASIGNACIÓN] Usando puerto disponible: {port}")

    url = f"http://localhost:{port}"
    print(f"\n" + "="*60)
    print(f" [INOOS] Servidor Web INOOS Iniciado Exitosamente")
    print(f" Accede desde tu navegador en:")
    print(f" --> {url}")
    print(f"="*60 + "\n")

    # Pre-calentar motor clínico en memoria para respuestas instantáneas (< 0.05s)
    try:
        active = get_active_state()
        if active.get('filepath') and os.path.exists(active['filepath']):
            print(f"[*] Pre-calentando base de datos ({active['filename']}) e índices analíticos...")
            t_pre = time.time()
            get_dashboard_engine(active['filepath'])
            print(f"[OK] Motor clínico listo en memoria ({time.time()-t_pre:.3f}s). El Tablero responderá de forma instantánea.\n")
        else:
            print("[*] Servidor iniciado listo para recibir cargue de base de datos.\n")
    except Exception as e:
        print(f"[Aviso] Pre-calentamiento diferido: {e}\n")

    if args.open:
        try:
            webbrowser.open(url)
        except Exception:
            pass

    app.run(host=args.host, port=port, debug=False)
