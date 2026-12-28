# -*- coding: utf-8 -*-
"""Lee el programa de costura de PCP (pestana DESTINO) para publicarlo en la base, como la pantalla
programas/subir.html?solo=corte (recuadro «Programa de Costura» de Luisa). Es la sexta carga de
«actualiza reportes» (decision de Christian, 21/12/2026).

Lee el archivo con la MISMA funcion de la pantalla (leerPrograma de subir.html, en un navegador oculto),
asi que las reglas no se duplican: si la pantalla cambia, esta carga cambia con ella.

Uso (lo corre Claude en la PC; el Excel nunca va a GitHub):
  python -I cargar_programa_costura.py                 -> toma el mas reciente de \\\\serverfs\\mejoras\\PCP\\PROG.COSTURA
  python -I cargar_programa_costura.py "<ruta .xlsm>"  -> un archivo puntual
  ... --enviar  -> si corresponde publicar, deja las filas en sync_carga_archivo (tabla 'programa_costura', Pg03)
Cuando se publica (decision de Christian, 22/12/2026): solo si el archivo de la red trae algo distinto a lo que se ve
y es posterior a la ultima subida de Luisa o de Luz. Si es igual, o si lo de ellas es mas nuevo, no se publica.
Las lineas de la planta (pestana LIVES, Ce09, 28/12/2026) van con la misma publicacion: si DESTINO es igual pero cambiaron
las lineas, tambien se publica. Se envian justo despues, con el mismo token y la misma sesion:
  select prog_lineas_publicar(<filas de la fila de espera de lineas>, p_token)
Una sola publicacion pone al dia las dos pantallas, Calidad y Corte (Pg03): se publica DESTINO y la base iguala COSTURA.
Deja en AD\\datos\\PCP\\programa_costura_listo.json los parametros exactos de prog_publicar y muestra
el resumen (filas, OPs, fecha, si ya estaba publicado, que cambia frente a lo publicado).
Claude lo publica desde su conexion a la base firmando como ctalepcio (superusuario), igual que BD04:
  select set_config('request.jwt.claims', (select json_build_object('sub',user_id,'role','authenticated')::text
         from perfiles where usuario='ctalepcio'), true);
  select prog_publicar(p_tipo, p_cols, p_filas, p_total, p_archivo, p_fecha_programa, p_ops_distintas,
         p_ops_sin_maestro, p_observacion, p_token)   -- p_cols: programas_cols; p_filas: la fila de espera; lo demas, del json
  y borra la fila de espera.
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

def publicadas(tipo):
    out = []
    while True:
        lote = get('publico_programas?tipo=eq.%s&select=n,fila&order=n&limit=1000&offset=%d' % (tipo, len(out)))
        out += lote
        if len(lote) < 1000: return [f['fila'] for f in out]

def lineas_iguales(filas):
    c = get('cest_pcp_cargas?select=id&order=id.desc&limit=1')
    if not c: return False
    k = ['linea_pcp','estilo','grupo','color','cantidad','inicio','fin','entrada','orden']
    b = get('cest_pcp_filas?carga_id=eq.%d&select=%s&order=orden' % (c[0]['id'], ','.join(k)))
    return [[x[i] for i in k] for x in b] == [[f['linea' if i == 'linea_pcp' else i] for i in k] for f in filas]

def en_espera(nombre, filas):
    req = urllib.request.Request(SB + '/rest/v1/sync_carga_archivo?select=id', headers={'apikey': KEY, 'Authorization': 'Bearer ' + KEY,
          'Content-Type': 'application/json', 'Prefer': 'return=representation'},
          data=json.dumps({'tabla': 'programa_costura', 'archivo': nombre, 'filas': filas, 'usuario': 'ctalepcio'}).encode('utf-8'))
    with urllib.request.urlopen(req, timeout=60) as r: return json.loads(r.read().decode('utf-8'))[0]['id']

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
                    fecha:o.fechaArchivo||'', lineas:o.lineas||null, ops:o.opsDistintas||0, faltan:(o.faltan||[]), hoja:o.hoja,
                    opsLista:[...new Set(o.filas.map(f=>String(f.OP||'')).filter(Boolean))]}; }''')
        b.close()
    return copia, out

def main():
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    ruta = args[0] if args else mas_reciente()
    nombre = os.path.basename(ruta)
    mod = datetime.datetime.fromtimestamp(os.path.getmtime(ruta))
    print('Archivo :', nombre, '· guardado', mod.strftime('%d/%m/%Y %H:%M'))
    if mod.date() != datetime.date.today(): print('AVISO   : el archivo NO es de hoy.')
    copia, o = leer(ruta)
    if not o['filas']: sys.exit('El archivo no trae filas con OP en la pestaña DESTINO.')
    fecha = o['fecha'] or datetime.date.today().isoformat()
    v = rpc('prog_validar_ops', {'p_ops': o['opsLista']}) or {}
    falt = len(v.get('faltantes') or [])
    est = {e['tipo']: e for e in get('publico_programas_estado?tipo=in.(DESTINO,COSTURA)&select=*')}
    token = 'claude-' + hashlib.sha1(open(copia, 'rb').read()).hexdigest()[:16]
    param = {'p_tipo': 'DESTINO', 'p_cols': o['cols'], 'p_filas': o['filas'], 'p_total': len(o['filas']),
             'p_archivo': nombre, 'p_fecha_programa': fecha, 'p_ops_distintas': o['ops'],
             'p_ops_sin_maestro': falt, 'p_observacion': 'Publicado por Claude con «actualiza reportes»', 'p_token': token}
    dest = os.path.join(SALIDA, 'programa_costura_listo.json')
    json.dump(param, open(dest, 'w', encoding='utf-8'), ensure_ascii=False)
    print('Leído   :', len(o['filas']), 'filas ·', o['ops'], 'OPs · fecha del programa', fecha)
    iguales, ultima = {}, None
    for tipo, pantalla in (('DESTINO', 'Corte  '), ('COSTURA', 'Calidad')):
        e = est.get(tipo) or {}
        iguales[tipo] = publicadas(tipo) == o['filas']
        print(pantalla + ' :', e.get('filas'), 'filas ·', e.get('usuario'), '·', e.get('fechaHora'), '·',
              'IGUAL al archivo' if iguales[tipo] else 'distinto al archivo')
        if e.get('actualizado'):
            f = datetime.datetime.fromisoformat(e['actualizado'].replace('Z', '+00:00'))
            ultima = max(ultima, f) if ultima else f
    print('OPs que no están en la base de OPs:', falt)
    L = o['lineas'] or {}
    if L.get('filas'):
        iguales['LINEAS'] = lineas_iguales(L['filas'])
        print('Líneas  :', L['lineas'], 'líneas ·', len(L['filas']), 'filas ·', 'IGUAL al archivo' if iguales['LINEAS'] else 'distinto al archivo')
    else: print('AVISO   : no se leyeron las líneas de la planta:', L.get('error'))
    if o['faltan']: print('Columnas que faltan:', o['faltan'])
    if all(iguales.values()):
        print('NO SE PUBLICA: las dos pantallas y las líneas ya tienen este programa.'); return
    if not any(iguales.values()) and ultima and mod.astimezone() <= ultima:
        print('NO SE PUBLICA: la última subida es posterior a este archivo.'); return
    print('CORRESPONDE PUBLICAR. Parámetros:', dest)
    if '--enviar' in sys.argv:
        print('Filas en espera, id', en_espera(nombre, o['filas']))
        if L.get('filas'): print('Líneas en espera, id', en_espera(nombre + ' · LINEAS', L['filas']))

if __name__ == '__main__':
    main()
