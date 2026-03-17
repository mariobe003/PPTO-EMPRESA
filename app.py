"""
Servidor Web - Presupuesto Proyectado Agrícola
Python 3.8-3.13 compatible (sin módulo cgi)
"""
import http.server, json, os, sys, traceback
from pathlib import Path
from urllib.parse import urlparse, parse_qs
import io

sys.path.insert(0, str(Path(__file__).parent))
from engine import (load_rol_mol, load_data, calcular_campos,
                    generar_reporte_solha, exportar_excel,
                    resumen_dashboard, ROL_MOL_COLS, DATA_COLS, clean_numeric)
from auth import login, verify_token, logout, change_password

import pandas as pd

import os
PORT = int(os.environ.get('PORT', 8080))
UPLOAD_DIR = Path(__file__).parent / 'uploads'
UPLOAD_DIR.mkdir(exist_ok=True)

STATE = {
    'rol_mol': None,
    'data_raw': None,
    'data_calculada': None,
    'reporte': None,
}


def json_resp(data, status=200):
    return status, 'application/json', json.dumps(data, default=str).encode('utf-8')


def parse_multipart(body: bytes, boundary: str):
    """Parser multipart sin depender del módulo cgi"""
    fields = {}
    files  = {}
    sep = f'--{boundary}'.encode()
    parts = body.split(sep)
    for part in parts[1:]:
        if part in (b'--\r\n', b'--', b'--\r\n--'):
            continue
        if b'\r\n\r\n' not in part:
            continue
        header_raw, content = part.split(b'\r\n\r\n', 1)
        content = content.rstrip(b'\r\n--')
        headers = {}
        for line in header_raw.decode('utf-8', errors='ignore').strip().split('\r\n'):
            if ':' in line:
                k, v = line.split(':', 1)
                headers[k.strip().lower()] = v.strip()
        cd = headers.get('content-disposition', '')
        name = filename = ''
        for item in cd.split(';'):
            item = item.strip()
            if item.startswith('name='):
                name = item[5:].strip('"')
            elif item.startswith('filename='):
                filename = item[9:].strip('"')
        if filename:
            files[name] = (filename, content)
        else:
            fields[name] = content.decode('utf-8', errors='ignore')
    return fields, files


def handle_login(body):
    d = json.loads(body)
    token, err = login(d.get('username', ''), d.get('password', ''))
    if err:
        return json_resp({'ok': False, 'error': err}, 401)
    sess = verify_token(token)
    return json_resp({'ok': True, 'token': token,
                      'role': sess['role'], 'nombre': sess['nombre']})


def handle_upload(body, content_type, token):
    sess = verify_token(token)
    if not sess or sess['role'] != 'admin':
        return json_resp({'ok': False, 'error': 'Sin permisos'}, 403)

    boundary = ''
    for part in content_type.split(';'):
        part = part.strip()
        if part.startswith('boundary='):
            boundary = part[9:].strip('"')

    if not boundary:
        return json_resp({'ok': False, 'error': 'No boundary en multipart'}, 400)

    fields, files = parse_multipart(body, boundary)
    file_type = fields.get('type', '')

    # El archivo puede venir con clave = file_type o 'file'
    file_entry = files.get(file_type) or files.get('file')
    if not file_entry:
        return json_resp({'ok': False, 'error': f'No se recibió archivo (tipo={file_type})'}, 400)

    fname, fbytes = file_entry

    try:
        print(f"📥 Archivo recibido: {fname}, tipo: {file_type}, tamaño: {len(fbytes)} bytes")
        if file_type == 'rol_mol':
            # Intentar leer como Excel
            try:
                df = pd.read_excel(io.BytesIO(fbytes), header=0, dtype=str)
            except Exception:
                df = pd.read_csv(io.BytesIO(fbytes), sep=None, engine='python',
                                 header=0, dtype=str)

            print(f"   ROL MOL columnas detectadas: {len(df.columns)} → {list(df.columns)}")
            df = df.iloc[:, :len(ROL_MOL_COLS)]
            df.columns = ROL_MOL_COLS
            df['AREA_NETA']    = clean_numeric(df['AREA_NETA'])
            df['TCH']          = clean_numeric(df['TCH'])
            df['TCB']          = clean_numeric(df['TCB'])
            df['EDAD']         = clean_numeric(df['EDAD'])
            df['N_CORTE']      = clean_numeric(df['N_CORTE'])
            df['EDAD_COSECHA'] = clean_numeric(df['EDAD_COSECHA'])
            df['MES']          = clean_numeric(df['MES']).astype(int)
            df['ANO']          = clean_numeric(df['ANO']).astype(int)
            df['FECHA_CORTE']  = pd.to_datetime(df['FECHA_CORTE'],
                                                dayfirst=True, errors='coerce')
            df['OBJETO']       = df['OBJETO'].astype(str).str.strip()
            STATE['rol_mol']   = df
            return json_resp({'ok': True, 'filas': len(df), 'tipo': 'ROL MOL'})

        elif file_type == 'data':
            import time
            t0 = time.time()
            # Detectar si es CSV por los primeros bytes
            magic = fbytes[:4]
            is_csv = magic[:2] != b'PK' and magic[:4] != b'\xd0\xcf\x11\xe0'
            try:
                if is_csv:
                    print("📄 Leyendo DATA como CSV (modo rápido)...")
                    try:
                        df = pd.read_csv(io.BytesIO(fbytes), header=0, dtype=str,
                                        encoding='utf-8', sep=None, engine='python')
                    except UnicodeDecodeError:
                        df = pd.read_csv(io.BytesIO(fbytes), header=0, dtype=str,
                                        encoding='latin-1', sep=None, engine='python')
                else:
                    print("📊 Leyendo DATA como Excel... (exporta como CSV para mayor velocidad)")
                    df = pd.read_excel(io.BytesIO(fbytes), header=0, dtype=str,
                                      engine='openpyxl')
            except Exception as ex:
                return json_resp({'ok': False, 'error': f'Error leyendo archivo: {str(ex)}'}, 400)

            n = min(len(df.columns), len(DATA_COLS))
            df = df.iloc[:, :n]
            df.columns = DATA_COLS[:n]
            df['VAL_SOLES'] = clean_numeric(df['VAL_SOLES'])
            df['CANTIDAD']  = clean_numeric(df['CANTIDAD'])
            df['BLOQUE']    = df['BLOQUE'].astype(str).str.strip()
            df['CAMPO']     = df['CAMPO'].astype(str).str.strip()
            STATE['data_raw'] = df
            elapsed = time.time() - t0
            print(f"   ✅ DATA cargada: {len(df):,} filas en {elapsed:.1f}s")
            return json_resp({'ok': True, 'filas': len(df), 'tipo': 'DATA'})

        else:
            return json_resp({'ok': False,
                              'error': f'Tipo desconocido: "{file_type}". Usa "rol_mol" o "data"'}, 400)

    except Exception as e:
        traceback.print_exc()
        return json_resp({'ok': False, 'error': str(e)}, 500)


def handle_calcular(token):
    sess = verify_token(token)
    if not sess or sess['role'] != 'admin':
        return json_resp({'ok': False, 'error': 'Sin permisos'}, 403)
    if STATE['rol_mol'] is None:
        return json_resp({'ok': False, 'error': 'Falta cargar ROL MOL'}, 400)
    if STATE['data_raw'] is None:
        return json_resp({'ok': False, 'error': 'Falta cargar DATA'}, 400)
    try:
        print("⚙️  Calculando campos...")
        data_calc = calcular_campos(STATE['data_raw'], STATE['rol_mol'])
        STATE['data_calculada'] = data_calc
        print("📊 Generando reporte SOLHA...")
        STATE['reporte'] = generar_reporte_solha(data_calc)
        kpis = resumen_dashboard(data_calc)
        print(f"✅ Reporte listo: {len(STATE['reporte'])} filas")
        return json_resp({'ok': True, 'kpis': kpis})
    except Exception as e:
        traceback.print_exc()
        return json_resp({'ok': False, 'error': str(e)}, 500)


def handle_reporte(token, params):
    sess = verify_token(token)
    if not sess:
        return json_resp({'ok': False, 'error': 'No autenticado'}, 401)
    if STATE['reporte'] is None:
        return json_resp({'ok': False, 'error': 'Primero ejecuta el cálculo'}, 400)

    rep = STATE['reporte']
    division   = params.get('division',   [None])[0]
    componente = params.get('componente', [None])[0]
    if division   and 'DIVISION'   in rep.columns: rep = rep[rep['DIVISION']   == division]
    if componente and 'COMPONENTE' in rep.columns: rep = rep[rep['COMPONENTE'] == componente]

    page     = int(params.get('page',     [1])[0])
    per_page = int(params.get('per_page', [50])[0])
    total    = len(rep)
    start    = (page - 1) * per_page
    records  = rep.iloc[start:start + per_page].to_dict(orient='records')

    rep_full = STATE['reporte']
    def uniq(col):
        if col not in rep_full: return []
        return sorted(rep_full[col].dropna().unique().tolist())

    return json_resp({'ok': True, 'total': total, 'page': page,
                      'per_page': per_page, 'records': records,
                      'descripciones': uniq('DESCRIPCION'),
                      'divisiones':    uniq('DIVISION'),
                      'procesos':      uniq('PROCESO'),
                      'componentes':   uniq('COMPONENTE'),
                      'riegos':        uniq('TIPO_RIEGO'),
                      'condiciones':   uniq('CONDICION'),
                      'canas':         uniq('CANA')})


def handle_export(token):
    sess = verify_token(token)
    if not sess:
        return 401, 'text/plain', b'No autenticado'
    if STATE['reporte'] is None:
        return 400, 'text/plain', b'Sin reporte generado'
    try:
        excel_bytes = exportar_excel(STATE['reporte'], STATE['data_calculada'])
        return (200,
                'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                excel_bytes)
    except Exception as e:
        return 500, 'text/plain', str(e).encode()


def handle_kpis(token):
    sess = verify_token(token)
    if not sess:
        return json_resp({'ok': False, 'error': 'No autenticado'}, 401)
    if STATE['data_calculada'] is None:
        return json_resp({'ok': False, 'error': 'Sin datos calculados'}, 400)
    return json_resp({'ok': True, 'kpis': resumen_dashboard(STATE['data_calculada'])})


class Handler(http.server.BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass  # silenciar log por defecto

    def get_token(self):
        auth = self.headers.get('Authorization', '')
        return auth[7:] if auth.startswith('Bearer ') else ''

    def send_data(self, status, ctype, body):
        self.send_response(status)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Headers', 'Authorization, Content-Type')
        self.send_header('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
        if 'spreadsheetml' in ctype:
            self.send_header('Content-Disposition',
                             'attachment; filename="reporte_solha.xlsx"')
        self.end_headers()
        self.wfile.write(body)

    def do_OPTIONS(self):
        self.send_response(200)
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Headers', 'Authorization, Content-Type')
        self.send_header('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
        self.end_headers()

    def do_GET(self):
        parsed = urlparse(self.path)
        params = parse_qs(parsed.query)
        token  = self.get_token()

        if   parsed.path == '/api/reporte': s, c, b = handle_reporte(token, params)
        elif parsed.path == '/api/kpis':    s, c, b = handle_kpis(token)
        elif parsed.path == '/api/export':  s, c, b = handle_export(token)
        elif parsed.path == '/api/estado':
            s, c, b = json_resp({
                'rol_mol_cargado': STATE['rol_mol']  is not None,
                'data_cargada':    STATE['data_raw'] is not None,
                'calculado':       STATE['reporte']  is not None,
                'filas_rol_mol':   len(STATE['rol_mol'])  if STATE['rol_mol']  is not None else 0,
                'filas_data':      len(STATE['data_raw']) if STATE['data_raw'] is not None else 0,
            })
        else:
            frontend = Path(__file__).parent / 'index.html'
            if frontend.exists():
                s, c, b = 200, 'text/html; charset=utf-8', frontend.read_bytes()
            else:
                s, c, b = 404, 'text/plain', b'index.html no encontrado'

        self.send_data(s, c, b)

    def do_POST(self):
        parsed  = urlparse(self.path)
        token   = self.get_token()
        length  = int(self.headers.get('Content-Length', 0))
        body    = self.rfile.read(length)
        ctype   = self.headers.get('Content-Type', '')

        if   parsed.path == '/api/login':    s, c, b = handle_login(body)
        elif parsed.path == '/api/upload':   s, c, b = handle_upload(body, ctype, token)
        elif parsed.path == '/api/calcular': s, c, b = handle_calcular(token)
        elif parsed.path == '/api/logout':
            logout(token)
            s, c, b = json_resp({'ok': True})
        elif parsed.path == '/api/cambiar_password':
            d = json.loads(body)
            sess = verify_token(token)
            if not sess:
                s, c, b = json_resp({'ok': False, 'error': 'No autenticado'}, 401)
            else:
                ok, msg = change_password(token, d.get('old_pw', ''), d.get('new_pw', ''))
                s, c, b = json_resp({'ok': ok, 'msg': msg})
        else:
            s, c, b = json_resp({'error': 'Ruta no encontrada'}, 404)

        self.send_data(s, c, b)


if __name__ == '__main__':
    print(f"\n🌿 Servidor iniciado en http://localhost:{PORT}")
    print(f"   Usuario admin:    admin    / Admin2026!")
    print(f"   Usuario gerencia: gerencia / Gerencia2026!")
    print(f"\n   Deja esta ventana abierta mientras usas el sistema.\n")
    server = http.server.HTTPServer(('0.0.0.0', PORT), Handler)
    server.serve_forever()
