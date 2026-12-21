# -*- coding: utf-8 -*-
"""Lee el programa de costura de PCP (pestana DESTINO) para publicarlo en la base, como la pantalla
programas/subir.html?solo=corte (recuadro «Programa de Costura» de Luisa). Es la sexta carga de
«actualiza reportes» (decision de Christian, 21/12/2026).

Lee el archivo con la MISMA funcion de la pantalla (leerPrograma de subir.html, en un navegador oculto),
asi que las reglas no se duplican: si la pantalla cambia, esta carga cambia con ella.

Uso (lo corre Claude en la PC; el Excel nunca va a GitHub):
  python -I cargar_programa_costura.py                 -> toma el mas reciente de \\\\serverfs\\mejoras\\PCP\\PROG.COSTURA
  python -I cargar_programa_costura.py "<ruta .xlsm>"  -> un archivo puntual
Deja en AD\\datos\\PCP\\programa_costura_listo.json los parametros exactos de prog_publicar y muestra
el resumen (filas, OPs, fecha, si ya estaba publicado, que cambia frente a lo publicado).
Claude lo publica desde su conexion a la base firmando como ctalepcio (superusuario), igual que BD04:
  select set_config('request.jwt.claims', (select json_build_object('sub',user_id,'role','authenticated')::text
         from perfiles where usuario='ctalepcio'), true);
  select prog_publicar(p_tipo, p_cols, p_filas, p_total, p_archivo, p_fecha_programa, p_ops_distintas,
         p_ops_sin_maestro, p_observacion, p_token)   -- con los valores del json
Al publicar corren solas las alertas de cambios de Corte (Pg01), como cuando publica Luisa.
"""
import sys, os, re, json, glob, shutil, hashlib, datetime, urllib.request
from playwright.sync_api import sync_playwright
try: sys.stdout.reconfigure(encoding="utf-8")
except Exception: pass

SB = 'https://xxfufpddgoyhbotjmaiy.supabase.co'
KEY = 'sb_publishable_1g-n6UT70EUlNAo8Lyc04w_jKR4LpXZ'
CARPETA = r'\\serverfs\mejoras\PCP\PROG.COSTURA'
AQUI = os.path.dirname(os.path.abspath(__file__))
SUBIR = os.path.join(AQUI, '..', 'programas', 'subir.html')
SALIDA = os.path.join(os.path.expanduser('~'), 'Desktop', 'AD', 'datos', 'PCP')

def mas_reciente():
    xs = [f for f in glob.glob(os.path.join(CARPETA, 'PROGRAMA DE COSTURA*.xls*')) if not os.path.basename(f).startswith('~$')]
    if not xs: sys.exit('No hay «PROGRAMA DE COSTURA …» en ' + CARPETA)
    return max(xs, key=os.path.getmtime)

def rpc(nombre, cuerpo):
    req = urllib.request.Request(SB + '/rest/v1/rpc/' + nombre, data=json.dumps(cuerpo).encode('utf-8'),
          headers={'apikey': KEY, 'Authorization': 'Bearer ' + KEY, 'Content-Type': 'application/json'})
    with urllib.request.urlopen(req, timeout=60) as r: return json.loads(r.read().decode('utf-8'))

def get(ruta):
    req = urllib.request.Request(SB + '/rest/v1/' + ruta, headers={'apikey': KEY, 'Authorization': 'Bearer ' + KEY})
    with urllib.request.urlopen(req, timeout=60) as r: return json.loads(r.read().decode('utf-8'))

def leer(ruta):
    os.makedirs(SALIDA, exist_ok=True)
    copia = os.path.join(SALIDA, os.path.basename(ruta))
    shutil.copy2(ruta, copia)               # se lee la copia: el original de PCP no se toca
    with sync_playwright() as pw:
        b = pw.chromium.launch(headless=True)
        pg = b.new_page()
        # la pantalla no debe hablar con la base aqui: solo se usa su lector de Excel
        pg.route('**/*supabase.co/**', lambda r: r.fulfill(status=200, content_type='application/json', body='null'))
        pg.goto('file:///' + os.path.abspath(SUBIR).replace('\\', '/') + '?solo=corte&usuario=ctalepcio')
        pg.wait_for_function('typeof XLSX!=="undefined" && typeof leerPrograma==="function"', timeout=60000)
        pg.set_input_files('#fileDESTINO', copia)
        pg.wait_for_function('LEIDO.DESTINO && LEIDO.DESTINO.filas', timeout=120000)
        out = pg.evaluate('''() => { const o=LEIDO.DESTINO, d=DEF.DESTINO;
            return {cols:d.orden, filas:o.filas.map(f=>d.orden.map(c=>(f[c]===undefined||f[c]===null)?'':f[c])),
                    fecha:o.fechaArchivo||'', ops:o.opsDistintas||0, faltan:(o.faltan||[]), hoja:o.hoja,
                    opsLista:[...new Set(o.filas.map(f=>String(f.OP||'')).filter(Boolean))]}; }''')
        b.close()
    return copia, out

def main():
    ruta = sys.argv[1] if len(sys.argv) > 1 else mas_reciente()
    nombre = os.path.basename(ruta)
    mod = datetime.datetime.fromtimestamp(os.path.getmtime(ruta))
    print('Archivo :', nombre, '· guardado', mod.strftime('%d/%m/%Y %H:%M'))
    if mod.date() != datetime.date.today(): print('AVISO   : el archivo NO es de hoy.')
    copia, o = leer(ruta)
    if not o['filas']: sys.exit('El archivo no trae filas con OP en la pestaña DESTINO.')
    fecha = o['fecha'] or datetime.date.today().isoformat()
    v = rpc('prog_validar_ops', {'p_ops': o['opsLista']}) or {}
    falt = len(v.get('faltantes') or [])
    est = get('publico_programas_estado?tipo=eq.DESTINO&select=*')
    est = est[0] if est else {}
    token = 'claude-' + hashlib.sha1(open(copia, 'rb').read()).hexdigest()[:16]
    param = {'p_tipo': 'DESTINO', 'p_cols': o['cols'], 'p_filas': o['filas'], 'p_total': len(o['filas']),
             'p_archivo': nombre, 'p_fecha_programa': fecha, 'p_ops_distintas': o['ops'],
             'p_ops_sin_maestro': falt, 'p_observacion': 'Publicado por Claude con «actualiza reportes»', 'p_token': token}
    dest = os.path.join(SALIDA, 'programa_costura_listo.json')
    json.dump(param, open(dest, 'w', encoding='utf-8'), ensure_ascii=False)
    ic = o['cols'].index('DESTINO') if 'DESTINO' in o['cols'] else None
    print('Leído   :', len(o['filas']), 'filas ·', o['ops'], 'OPs · fecha del programa', fecha)
    print('Base    :', est.get('filas'), 'filas publicadas ·', est.get('archivo'), '·', str(est.get('actualizado') or '')[:16])
    print('Mismo archivo ya publicado' if est.get('archivo') == nombre and est.get('filas') == len(o['filas']) else 'Archivo nuevo para publicar')
    print('OPs que no están en la base de OPs:', falt)
    if o['faltan']: print('Columnas que faltan:', o['faltan'])
    print('Listo para publicar:', dest)

if __name__ == '__main__':
    main()
