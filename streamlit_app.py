import os, sys, io, json, shutil, tempfile, zipfile, glob
import streamlit as st, pandas as pd
sys.path.insert(0, os.path.dirname(__file__))
import process, anexgen

HERE = os.path.dirname(__file__); DEF = HERE
st.set_page_config(page_title='Anexos de estabilidad - Slide2', layout='wide')
st.title('Generador de anexos de estabilidad física de taludes')

if 'work' not in st.session_state: st.session_state.work = tempfile.mkdtemp(prefix='anexos_')
W = st.session_state.work

with st.sidebar:
    st.header('1. Agente local')
    st.caption('Ejecútalo en el equipo con Slide2: elige los modelos .slmd y genera un paquete .zip.')
    st.download_button('Descargar agente (agente.py)', open(os.path.join(HERE, 'agente.py'), 'rb').read(), 'agente.py')
    st.code('python agente.py', language=None)
    st.caption('Usa el Python de Rocscience (con Slide2Scripting). Instala solo lo que falte (pywinauto, pillow).')
    if st.button('Terminar sesión y borrar datos'):
        shutil.rmtree(W, ignore_errors=True); st.session_state.clear(); st.rerun()

st.subheader('2. Formatos')
c1, c2 = st.columns(2)
with c1:
    tipo = st.radio('Plantilla del anexo', ['Operación', 'Cierre', 'Subir otra'], horizontal=True)
    up_t = st.file_uploader('Plantilla .docx', type='docx') if tipo == 'Subir otra' else None
with c2:
    mat_opt = st.radio('Tabla de materiales', ['Anddes (por defecto)', 'Subir otra'], horizontal=True)
    up_m = st.file_uploader('Materiales .xlsx', type='xlsx') if mat_opt == 'Subir otra' else None
    up_m2 = st.file_uploader('2.ª tabla de materiales (opcional, p. ej. análisis post sismo)', type='xlsx')
titulo = st.text_input('Título del anexo', 'Análisis de estabilidad de taludes')

st.subheader('3. Paquete del agente')
ups = st.file_uploader('Paquete(s) .zip generados por el agente', type='zip', accept_multiple_files=True)
sections = {}
for u in ups or []:
    d = os.path.join(W, 'pk_' + os.path.splitext(u.name)[0]); 
    if not os.path.isdir(d):
        os.makedirs(d); zipfile.ZipFile(io.BytesIO(u.getvalue())).extractall(d)
    for dj in glob.glob(os.path.join(d, '*', 'data.json')):
        sec = os.path.basename(os.path.dirname(dj))
        sections[sec] = dict(data=json.load(open(dj, encoding='utf8')), img_dir=os.path.join(os.path.dirname(dj), 'img'))

if sections:
    st.success('Secciones: ' + ', '.join(sections))
    labels = {}
    st.caption('Etiqueta de la sección en los subtítulos (ej.: 1-1’)')
    for i, k in enumerate(sections): labels[k] = st.text_input(k, f'{i+1}-{i+1}’', key=f'lab{k}')
    st.subheader('4. Revisar tipo de falla')
    color = st.radio('Color de la línea de falla en tus capturas', ['Automático', 'Rojo', 'Azul', 'Negro'], horizontal=True,
                     help='Solo afecta a la medición que propone el tipo de falla cuando el nombre del escenario no lo indica (Global / Int / Local).')
    key = (tuple(sorted(sections)), color)
    if st.session_state.get('rows_for') != key:
        st.session_state.rows = process.propose(sections, color.lower() if color != 'Automático' else 'auto'); st.session_state.rows_for = key
    base = pd.DataFrame(st.session_state.rows)
    base.insert(0, 'incluir', True)
    base['tabla'] = 'Tabla 1'
    st.caption('Marca en «incluir» los escenarios que irán al anexo (por ejemplo, desmarca el Master Scenario si no lo usas).')
    df = st.data_editor(base, disabled=[c for c in base.columns if c not in ('tipo', 'incluir', 'tabla')], hide_index=True,
                        column_config={'incluir': st.column_config.CheckboxColumn('incluir'),
                                       'tabla': st.column_config.SelectboxColumn('tabla', options=['Tabla 1', 'Tabla 2'], help='Tabla de materiales que lleva este escenario (estático y pseudoestático)'),
                                       'tipo': st.column_config.SelectboxColumn('tipo', options=['local', 'intermedio', 'global'])})
    sel = df[df['incluir']].drop(columns='incluir')
    if not up_m2 and (sel['tabla'] == 'Tabla 2').any(): st.warning('Hay escenarios con «Tabla 2» pero no subiste la 2.ª tabla de materiales (arriba, en Formatos): usarán la Tabla 1.')
    st.caption(f'{len(sel)} de {len(df)} escenarios incluidos ({2 * len(sel)} páginas).')
    faltan = [r for r in sel.to_dict('records') if 'FALTA' in (r.get('aviso') or '')]
    if faltan:
        st.error(f'Faltan capturas en {len(faltan)} escenarios incluidos. Vuelve a ejecutar el agente (versión actual) y sube el paquete nuevo.')
    if sel.empty: st.warning('Marca al menos un escenario.')
    if st.button('Generar anexo (.docx)', disabled=bool(faltan) or sel.empty):
        tpl = os.path.join(DEF, 'Plantilla_Operacion.docx' if tipo == 'Operación' else 'Plantilla_Cierre.docx')
        w = tempfile.mkdtemp(dir=W)
        if up_t: tpl = os.path.join(w, 't.docx'); open(tpl, 'wb').write(up_t.getvalue())
        mx = os.path.join(DEF, 'Materiales.xlsx')
        if up_m: mx = os.path.join(w, 'm.xlsx'); open(mx, 'wb').write(up_m.getvalue())
        mx2 = None
        if up_m2: mx2 = os.path.join(w, 'm2.xlsx'); open(mx2, 'wb').write(up_m2.getvalue())
        cases = process.build_cases(sections, sel.to_dict('records'), labels)
        out = os.path.join(w, 'anexo.docx')
        with st.spinner('Generando…'):
            rep = anexgen.generate(tpl, mx, cases, titulo, out, work=w, log=lambda m: None, materials2_xlsx=mx2)
        st.success(f"{rep['paginas']} páginas para {rep['casos']} casos")
        if rep.get('aviso'): st.warning(rep['aviso'])
        st.download_button('Descargar .docx', open(out, 'rb').read(), 'Anexo.docx')
        if rep.get('pdf') and os.path.exists(rep['pdf']): st.download_button('Descargar PDF de verificación', open(rep['pdf'], 'rb').read(), 'Anexo.pdf')
else:
    st.info('Sube el paquete .zip generado por el agente.')
