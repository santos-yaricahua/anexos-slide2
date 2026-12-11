"""Agente local: conecta Slide2 (API + capturas) con el generador de anexos.
Uso (modo paquete, recomendado):  python agente.py            -> abre un selector de modelos .slmd
                                  python agente.py --paquete A.slmd B.slmd
  Genera Paquete_Slide2.zip (datos + capturas) para subirlo a la web.
Uso (modo servidor, opcional):  python agente.py --server https://TU-DOMINIO --code ABCD2345
Funciona con cualquier Python 3.9+ en Windows: instala solo lo que falte (Slide2Scripting, pywinauto, pillow).
"""
import os, sys, re, json, time, glob, socket, argparse, uuid, urllib.request, urllib.error, traceback

P = argparse.ArgumentParser()
P.add_argument('--server', default=''); P.add_argument('--code', default='')
P.add_argument('--folder', default=os.path.join(os.path.expanduser('~'), 'Downloads'))
P.add_argument('--interpret-port', type=int, default=60075); P.add_argument('--modeler-port', type=int, default=60074)
P.add_argument('--paquete', nargs='*', default=None, help='modelos .slmd; sin valores abre un selector')
P.add_argument('--dryrun', help='sin servidor: procesa el .slmd indicado y guarda JSON y PNG junto a él')
P.add_argument('--capture-only', action='store_true', help='con --dryrun: omite la lectura por API')
P.add_argument('--no-capture', action='store_true', help='solo API, sin capturas')
A = P.parse_args()

def _asegurar_dependencias():
    """Instala lo que falte y relanza el agente (pywin32 solo se carga bien en un proceso nuevo)."""
    falta = []
    for mod, pk in (('Slide2Scripting', 'Slide2Scripting'), ('win32api', 'pywin32'), ('comtypes', 'comtypes'),
                    ('pywinauto', 'pywinauto'), ('PIL', 'pillow')):
        try: __import__(mod)
        except ImportError: falta.append(pk)
    if not falta: return
    if os.environ.get('AGENTE_REINTENTO'):
        print('No se pudo instalar: ' + ', '.join(falta)); sys.exit(1)
    import subprocess
    print('Instalando componentes (solo la primera vez): ' + ', '.join(falta) + '…', flush=True)
    subprocess.check_call([sys.executable, '-m', 'pip', 'install', *falta])
    print('Reiniciando el agente…', flush=True)
    sys.exit(subprocess.call([sys.executable] + sys.argv, env=dict(os.environ, AGENTE_REINTENTO='1')))

_asegurar_dependencias()
BASE = A.server.rstrip('/') + '/api/agent/' + A.code

def call(path, data=None, files=None, method=None):
    if A.dryrun or not A.server: return {}
    url = BASE + path
    if files:
        b = uuid.uuid4().hex; body = b''
        for name, (fn, content) in files.items():
            body += (f'--{b}\r\nContent-Disposition: form-data; name="{name}"; filename="{fn}"\r\n'
                     'Content-Type: application/octet-stream\r\n\r\n').encode() + content + b'\r\n'
        body += f'--{b}--\r\n'.encode()
        req = urllib.request.Request(url, body, {'Content-Type': f'multipart/form-data; boundary={b}'})
    elif data is not None:
        req = urllib.request.Request(url, json.dumps(data).encode(), {'Content-Type': 'application/json'})
    else:
        req = urllib.request.Request(url)
    with urllib.request.urlopen(req, timeout=60) as r: return json.loads(r.read())

def say(msg):
    print(msg, flush=True)
    if not A.server and not A.dryrun: return
    if A.dryrun:
        open(os.path.join(os.path.dirname(os.path.abspath(A.dryrun)), 'agente_log.txt'), 'a', encoding='utf8').write(msg + '\n'); return
    try: call('/log', {'msg': msg})
    except Exception: pass

def port_open(p):
    s = socket.socket(); s.settimeout(1)
    try: return s.connect_ex(('127.0.0.1', p)) == 0
    finally: s.close()

def scan(folder):
    fs = sorted(glob.glob(os.path.join(folder, '**', '*.slmd'), recursive=True))
    call('/hello', {'folder': folder, 'files': fs}); say(f'{len(fs)} modelos en {folder}')

# ---------------------------------------------------------------- API de Slide2
def start_servers():
    try: import Slide2Scripting
    except ImportError:
        import subprocess
        say('Instalando Slide2Scripting (solo la primera vez)…')
        subprocess.check_call([sys.executable, '-m', 'pip', 'install', 'Slide2Scripting'])
        import importlib; importlib.invalidate_caches()
    from Slide2Scripting.Slide2Interpreter import Slide2Interpreter
    from Slide2Scripting.Slide2Modeler import Slide2Modeler
    if not port_open(A.interpret_port): Slide2Interpreter.startApplication(port=A.interpret_port)
    if not port_open(A.modeler_port): Slide2Modeler.startApplication(port=A.modeler_port)
    return Slide2Interpreter(port=A.interpret_port), Slide2Modeler(port=A.modeler_port)

def read_model(slmd, interp, modeler):
    """Devuelve lista de dicts por (grupo, escenario): fs, superficie crítica, kh."""
    im = interp.openFile(slmd); mm = modeler.openFile(slmd)
    imds, mmds = im.getMultiDocScenarioModel(), mm.getMultiDocScenarioModel()
    res = []
    for g in imds.getStructure().getModelGroups():
        for sc in g.getScenarios():
            imds.setActiveScenario(sc)
            recs = im.getInterpretData().getAllSurfaces()
            ok = [r for r in recs if r.valid] or recs
            m = min(ok, key=lambda r: r.fs)
            res.append(dict(group=g.getDisplayName(), scen=sc.getDisplayName(), fs=m.fs, x1=m.x1, y1=m.y1, x2=m.x2, y2=m.y2,
                            xc=m.xc, yc=m.yc, r=m.r, n=len(recs)))
    for g in mmds.getStructure().getModelGroups():
        for sc in g.getScenarios():
            mmds.setActiveScenario(sc)
            kh = mm.getSeismicLoadSettings().getHorizontalCoefficient()
            for d in res:
                if d['group'] == g.getDisplayName() and d['scen'] == sc.getDisplayName(): d['kh'] = kh
    return res

# ---------------------------------------------------------------- capturas

def ajustar_vista(main, w):
    """Zoom Slope (botón de Slide2): encuadra el talud sin incluir centros de rotación lejanos. Respaldo: Zoom All (F2)."""
    from pywinauto import Desktop
    w.set_focus()
    try:
        u = Desktop(backend='uia').window(handle=main.handle)
        u.child_window(title='Zoom Slope', control_type='Button').invoke()
    except Exception:
        w.type_keys('{F2}')
    time.sleep(1.0)

def _safe(n): return re.sub(r'[<>:"/\\|?*]', '_', n).strip()

def _txt(w):
    """Texto de una ventana; algunas ventanas hijas devuelven longitudes inválidas y hacen fallar pywinauto."""
    try: return w.window_text() or ''
    except Exception: return ''

def capture_all(outdir, data=None):
    """Recorre las ventanas de escenario de Slide2 Interpret y guarda 'Group N - Scenario M.png'."""
    try:
        from pywinauto import Desktop
    except ImportError:
        import subprocess, importlib
        say('Instalando pywinauto y pillow (solo la primera vez)…')
        subprocess.check_call([sys.executable, '-m', 'pip', 'install', 'pywinauto', 'pywin32', 'comtypes', 'pillow'])
        importlib.invalidate_caches()
        from pywinauto import Desktop
    os.makedirs(outdir, exist_ok=True)
    cands = Desktop(backend='win32').windows(title_re='.*Slide2 Interpret.*')
    best = None
    for c in cands:
        ws = [w for w in c.descendants() if 'Spencer method' in _txt(w)]
        if best is None or len(ws) > len(best[1]): best = (c, ws)
    if best is None or not best[1]: raise RuntimeError('No hay ventanas de escenario abiertas en Slide2 Interpret')
    main, wins = best
    main.set_focus()
    say(f'{len(wins)} ventanas de escenario encontradas')
    if data and len(wins) < len({(d['group'], d['scen']) for d in data}): say('AVISO: hay menos ventanas que escenarios; abre todos los escenarios en Slide2 Interpret')
    saved = []; done = set()
    names = sorted({f"{d['group']} - {d['scen']}" for d in (data or [])}, key=len, reverse=True)
    for w in wins:
        t = _txt(w)
        key = next((n for n in names if n in t), None)
        if key is None:
            m0 = re.search(r'(Group \d+ - (?:Master Scenario|Scenario \d+))', t)
            key = m0.group(1) if m0 else None
        if not key or key in done:
            if not key: say('Ventana sin identificar: ' + t[:90])
            continue
        class m: pass
        m.group = lambda i, k=key: k
        done.add(key)
        try: w.maximize()
        except Exception: pass
        time.sleep(0.4)
        try: ajustar_vista(main, w)
        except Exception as e: say('vista: ' + repr(e)[:150])
        img = w.capture_as_image(); fp = os.path.join(outdir, _safe(m.group(1)) + '.png'); img.save(fp); saved.append(fp)
    return saved

def run(cmd):
    interp, modeler = start_servers()
    for slmd in cmd['files']:
        name = os.path.splitext(os.path.basename(slmd))[0]
        say(f'Leyendo {name} por API…')
        data = [] if A.capture_only else read_model(slmd, interp, modeler)
        if not A.capture_only: call(f'/section/{name}/data', data)
        if A.dryrun and not A.capture_only: json.dump(data, open(os.path.join(os.path.dirname(os.path.abspath(slmd)), name + '_api.json'), 'w'), indent=1)
        if not A.no_capture:
            say(f'Capturando {name}…')
            tmp = os.path.join(os.path.dirname(os.path.abspath(slmd)), 'capturas_' + name) if A.dryrun else os.path.join(os.environ.get('TEMP', '.'), 'anexos_caps', name)
            for fp in capture_all(tmp, data):
                call(f'/section/{name}/image', files={'file': (os.path.basename(fp), open(fp, 'rb').read())})
        say(f'{name}: listo')
    call('/done', {'cmd_id': cmd['id']})

def paquete(files):
    import zipfile, datetime
    interp, modeler = start_servers()
    out = os.path.join(os.path.dirname(os.path.abspath(files[0])), 'Paquete_Slide2_' + datetime.datetime.now().strftime('%Y%m%d_%H%M') + '.zip')
    tmpb = os.path.join(os.environ.get('TEMP', '.'), 'anexos_caps')
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
        for slmd in files:
            name = os.path.splitext(os.path.basename(slmd))[0]
            say(f'Leyendo {name} por API…')
            data = read_model(slmd, interp, modeler)
            z.writestr(f'{name}/data.json', json.dumps(data))
            if not A.no_capture:
                say(f'Capturando {name}…')
                for fp in capture_all(os.path.join(tmpb, name), data): z.write(fp, f'{name}/img/' + os.path.basename(fp))
            say(f'{name}: listo')
    say('PAQUETE LISTO: ' + out); return out

def elegir():
    import tkinter as tk
    from tkinter import filedialog
    r = tk.Tk(); r.withdraw(); r.attributes('-topmost', True)
    return list(filedialog.askopenfilenames(title='Elige los modelos Slide2 (.slmd) del anexo', filetypes=[('Slide2', '*.slmd')]))

def main():
    if not A.server and not A.dryrun:
        files = [os.path.abspath(f) for f in (A.paquete or [])] or elegir()
        if not files: print('No se eligió ningún modelo.'); return
        try: paquete(files)
        except Exception: print('ERROR: ' + traceback.format_exc())
        input('Enter para cerrar…'); return
    if A.dryrun:
        try: run(dict(files=[A.dryrun], id=0))
        except Exception: say('ERROR: ' + traceback.format_exc())
        say('FIN'); return
    say('Agente conectado'); scan(A.folder); last = 0
    while True:
        try:
            r = call(f'/poll?last={last}')
            c = r.get('cmd')
            if c:
                last = c['id']
                try:
                    if c['type'] == 'scan': scan(c['folder'])
                    elif c['type'] == 'run': run(c)
                except Exception:
                    say('ERROR: ' + traceback.format_exc()[-400:]); call('/done', {'cmd_id': c['id']})
        except urllib.error.URLError as e:
            print('sin conexión con el servidor:', e)
        time.sleep(2)

if __name__ == '__main__': main()
