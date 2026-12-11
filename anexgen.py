"""Generador de anexos de estabilidad (Word) a partir de plantilla, Excel de materiales y capturas."""
import copy, io, os, re, subprocess, tempfile, shutil
import numpy as np
from PIL import Image
from scipy import ndimage as ndi
import openpyxl
from docx import Document
from docx.shared import Emu, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

EMU = 914400

# ---------------------------------------------------------------- capturas
def axis_box(a):
    """Detecta el recuadro de reglas (azul) de una captura de Slide. a: array RGB int."""
    nav = (a[..., 2] > 90) & (a[..., 0] < 60) & (a[..., 1] < 60)
    cs = nav.sum(0).astype(float); cs2 = cs + np.roll(cs, 1)
    W = a.shape[1]
    L = int(np.argmax(cs2[:W // 2])); R = int(W // 2 + np.argmax(cs2[W // 2:]))
    L = L - 1 if cs[L - 1] > cs[L] else L
    col = nav[:, R] | nav[:, R - 1]
    # tramo continuo más largo de la regla vertical (evita el marco/regla inferior de la ventana)
    best = (0, 0, 0); i = 0; n = len(col)
    while i < n:
        if col[i]:
            j = i
            while j + 1 < n and (col[j + 1] or (j + 3 < n and col[j + 2:j + 4].any())): j += 1
            if j - i > best[0]: best = (j - i, i, j)
            i = j + 1
        else: i += 1
    return L, int(best[1]), R, int(best[2])

def _rulers_ok(a):
    L, T, R, B = axis_box(a)
    return (B - T) > 0.4 * a.shape[0] and (R - L) > 0.5 * a.shape[1]

def _axes_box(a, sym):
    """Capturas con barra de herramientas y reglas externas de Slide2: ubica el dibujo por sus colores y
    por sus ejes (línea negra a la izquierda y abajo) y devuelve el recuadro con las etiquetas de los ejes."""
    H, W = a.shape[:2]
    a2 = a.copy()
    if sym: a2[sym[1]:sym[3], sym[0]:sym[2]] = 255
    reg = a2[48:int(H * 0.95), :int(W * 0.985)]
    sat = (reg.max(2) - reg.min(2)) > 60
    sat = ndi.binary_opening(sat, structure=np.ones((5, 5)))
    cn, rn = np.where(sat.sum(0) > 2)[0], np.where(sat.sum(1) > 2)[0]
    if len(cn) < 50 or len(rn) < 50: return None
    cx0, cx1, cy0, cy1 = int(cn.min()), int(cn.max()), int(rn.min()) + 48, int(rn.max()) + 48
    dark = a2.sum(2) < 200
    # eje inferior: fila oscura más larga justo bajo el dibujo
    rr = range(max(cy1 - 4, 0), min(cy1 + 45, H))
    dk2 = a2.sum(2) < 420
    cnt = [dk2[y, cx0:cx1].sum() for y in rr]
    if not cnt or max(cnt) < 0.6 * (cx1 - cx0): return None
    yax = list(rr)[int(np.argmax(cnt))]
    cc = range(max(cx0 - 45, 0), cx0 + 3)
    cnt = [dark[cy0:cy1, x].sum() for x in cc]
    if max(cnt) < 0.5 * (cy1 - cy0): return None
    xax = list(cc)[int(np.argmax(cnt))]
    pre = (a2[48:cy0, xax + 3:cx1].sum(2) < 650).sum(1)
    up = np.where(pre > 2)[0]
    if len(up): cy0 = min(cy0, 48 + int(up.min()) - 0)
    nonw = a2.sum(2) < 650
    zone = nonw[yax + 2:min(yax + 60, H), xax:]
    zc = np.where(zone.sum(0) > 1)[0]; zr = np.where(zone.sum(1) > 1)[0]
    right = xax + (zc.max() if len(zc) else cx1 - xax) + 8
    bottom = yax + 2 + (zr.max() if len(zr) else 20) + 8
    colh = (a2[48:int(H * 0.95), :max(xax - 15, 1)].sum(2) < 560).sum(0)
    outer = np.where(colh > 0.5 * (int(H * 0.95) - 48))[0]
    left = max(xax - 62, 15, (int(outer.max()) + 4) if len(outer) else 0)
    return (left, max(cy0 - 12, 0), min(max(right, cx1 + 20), cx1 + 40, W), min(bottom, H))

def plot_layout(a):
    """Captura sin recuadro azul de reglas (otra versión/tema de Slide2): ubica el lienzo, el gráfico (con sus ejes
    rotulados) y el símbolo sísmico. Devuelve dict(box=(l,t,r,b), symbol=(x0,y0,x1,y1)|None)."""
    H, W = a.shape[:2]
    dark = a.sum(2) < 500
    cs, rs = dark.sum(0), dark.sum(1)
    lc = [i for i in range(int(W * 0.1)) if cs[i] > 0.8 * H]
    left = (max(lc) if lc else 0) + 2
    tr = [i for i in range(int(H * 0.12)) if rs[i] > 0.9 * W]
    top = (max(tr) if tr else 0) + 2
    gray = (a.sum(2) < 750).sum(1)   # la franja inferior de la ventana puede ser gris claro
    br = [i for i in range(int(H * 0.85), H) if gray[i] > 0.9 * W]
    bottom = (min(br) if br else H) - 2
    rc = [i for i in range(int(W * 0.95), W) if cs[i] > 0.9 * H]
    right = (min(rc) if rc else W) - 2
    inner = a[top:bottom, left:right].copy()
    # símbolo sísmico: rojo oscuro arriba a la derecha (no es la línea roja de falla, que es rojo puro)
    dr = (inner[..., 0] > 90) & (inner[..., 0] < 200) & (inner[..., 1] < 60) & (inner[..., 2] < 60)
    ys, xs = np.where(dr[: int(inner.shape[0] * 0.3), int(inner.shape[1] * 0.8):])
    sym = None
    if len(xs) > 20:
        x0, x1 = xs.min() + int(inner.shape[1] * 0.8), xs.max() + int(inner.shape[1] * 0.8)
        y0, y1 = ys.min(), ys.max()
        sym = (left + x0 - 6, top + y0 - 6, left + x1 + 8, top + y1 + 6)
        inner[max(y0 - 8, 0):y1 + 9, max(x0 - 8, 0):x1 + 9] = 255
    ax = _axes_box(a, sym)
    if ax: return dict(box=ax, symbol=sym)
    nonw = inner.sum(2) < 720
    cols = np.where(nonw.sum(0) > 3)[0]; rows = np.where(nonw.sum(1) > 3)[0]
    if len(cols) == 0 or len(rows) == 0: return dict(box=(left, top, right, bottom), symbol=sym)
    box = (left + cols.min() - 10, top + rows.min() - 10, left + cols.max() + 12, top + rows.max() + 10)
    return dict(box=(max(box[0], 0), max(box[1], 0), min(box[2], W), min(box[3], H)), symbol=sym)

def crop_figure(path):
    """Recorta la captura para que se vean las reglas; ajusta el borde superior al contenido."""
    im = Image.open(path).convert('RGB'); a = np.array(im).astype(int)
    if not _rulers_ok(a): return im.crop(plot_layout(a)['box'])
    L, T, R, B = axis_box(a)
    L0, T0, R0, B0 = max(L - 48, 0), max(T - 12, 0), min(R + 46, a.shape[1]), min(B + 26, a.shape[0])
    inner = a[T0 + 14:B0 - 30, L0 + 70:R0 - 60]
    rows = np.where((inner.sum(2) < 720).sum(1) > 3)[0]
    top = max(T0, T0 + 14 + rows.min() - 30) if len(rows) else T0
    if top - T0 < 45: top = T0
    return im.crop((L0, top, R0, B0))

def crop_symbol(path):
    """Recorta el símbolo sísmico (rojo) ubicado sobre el recuadro de reglas, arriba a la derecha."""
    im = Image.open(path).convert('RGB'); a = np.array(im).astype(int)
    if not _rulers_ok(a):
        sy = plot_layout(a)['symbol']
        return im.crop(sy) if sy else None
    L, T, R, B = axis_box(a)
    sub = a[:T, R - 250:]
    dr = (sub[..., 0] > 100) & (sub[..., 1] < 60) & (sub[..., 2] < 60)
    ys, xs = np.where(dr)
    if len(xs) < 20: return None
    return im.crop((int(R - 250 + xs.min() - 6), int(ys.min() - 6), int(R - 250 + xs.max() + 8), int(ys.max() + 6)))

# ---------------------------------------------------------------- materiales (Excel)
def _num(v):
    if isinstance(v, bool): return str(v)
    if isinstance(v, int): return str(v)
    if isinstance(v, float): return str(int(v)) if v.is_integer() else ('%.6g' % v)
    return str(v)

def read_materials(xlsx, sheet=None):
    """Lee la hoja de materiales conservando celdas combinadas, color, negrita y cursiva."""
    ws = openpyxl.load_workbook(xlsx)[sheet] if sheet else openpyxl.load_workbook(xlsx).active
    nrow, ncol = ws.max_row, ws.max_column
    merges = [(r.min_row, r.min_col, r.max_row, r.max_col) for r in ws.merged_cells.ranges]
    cover = {}  # (r,c) -> ('origin', span) | ('skip',) | ('vcont', cs)
    for r0, c0, r1, c1 in merges:
        for r in range(r0, r1 + 1):
            for c in range(c0, c1 + 1):
                if r == r0 and c == c0: cover[(r, c)] = ('origin', r1 - r0 + 1, c1 - c0 + 1)
                elif c == c0: cover[(r, c)] = ('vcont', c1 - c0 + 1)
                else: cover[(r, c)] = ('skip',)
    cells = {}
    for r in range(1, nrow + 1):
        for c in range(1, ncol + 1):
            x = ws.cell(r, c); fill = None
            if x.fill.fill_type and x.fill.fgColor.type == 'rgb':
                h = x.fill.fgColor.rgb[-6:]
                if h.upper() != 'FFFFFF': fill = h
            v = x.value
            txt = '' if v is None else _num(v)
            txt = txt.replace('m3)', 'm³)')
            cells[(r, c)] = dict(text=txt, bold=bool(x.font.b), italic=bool(x.font.i),
                                 size=float(x.font.sz or 7), fill=fill)
    # ancho de columnas heurístico (dxa)
    widths = []
    for c in range(1, ncol + 1):
        mx = max((len(cells[(r, c)]['text']) for r in range(1, nrow + 1)
                  if cover.get((r, c), ('x',))[0] == 'x' or cover.get((r, c), ('x',))[0] == 'origin' and cover[(r, c)][2] == 1), default=0)
        widths.append(mx)
    return dict(nrow=nrow, ncol=ncol, cells=cells, cover=cover, widthchars=widths)

def table_xml(mat, scale=1.0, row_twips=227):
    """Genera el XML de la tabla de materiales. scale reduce letra y alto de fila."""
    n, m = mat['nrow'], mat['ncol']
    ch = mat['widthchars']
    w = []
    for c in range(m):
        if c == 0: w.append(max(1900, int(ch[0] * 85 + 400)))
        elif ch[c] == 0: w.append(418)
        else: w.append(max(620, int(ch[c] * 85 + 250)))
    w = [int(x * scale) for x in w]
    rh = int(row_twips * scale)
    rows = []
    for r in range(1, n + 1):
        tcs = []
        for c in range(1, m + 1):
            cv = mat['cover'].get((r, c))
            if cv and cv[0] == 'skip': continue
            x = mat['cells'][(r, c)]
            span = 1; vm = ''
            if cv and cv[0] == 'origin':
                span = cv[2]; vm = '<w:vMerge w:val="restart"/>' if cv[1] > 1 else ''
            elif cv and cv[0] == 'vcont':
                span = cv[1]; vm = '<w:vMerge/>'
            width = sum(w[c - 1:c - 1 + span])
            gs = f'<w:gridSpan w:val="{span}"/>' if span > 1 else ''
            shd = f'<w:shd w:val="clear" w:color="auto" w:fill="{x["fill"]}"/>' if x['fill'] else ''
            sz = max(8, int(round(x['size'] * 2 * scale)))
            rpr = ('<w:b/><w:bCs/>' if x['bold'] else '') + ('<w:i/><w:iCs/>' if x['italic'] else '') + f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>'
            run = f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{_esc(x["text"])}</w:t></w:r>' if x['text'] else ''
            tcs.append(f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>{gs}{vm}{shd}<w:noWrap/><w:vAlign w:val="center"/></w:tcPr>'
                       f'<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/><w:rPr>{rpr}</w:rPr></w:pPr>{run}</w:p></w:tc>')
        rows.append(f'<w:tr><w:trPr><w:trHeight w:val="{rh}"/><w:jc w:val="center"/></w:trPr>{"".join(tcs)}</w:tr>')
    grid = ''.join(f'<w:gridCol w:w="{x}"/>' for x in w)
    xml = (f'<w:tbl {nsdecls("w")}><w:tblPr><w:tblW w:w="{sum(w)}" w:type="dxa"/><w:jc w:val="center"/>'
           '<w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
           '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders>'
           '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="70" w:type="dxa"/><w:right w:w="70" w:type="dxa"/></w:tblCellMar></w:tblPr>'
           f'<w:tblGrid>{grid}</w:tblGrid>{"".join(rows)}</w:tbl>')
    return xml, n * rh / 1440.0   # alto en pulgadas (mínimo)

def _esc(s): return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')

# ---------------------------------------------------------------- Word
def open_template(path):
    d = Document(path)
    body = d.element.body
    for ch in list(body):
        if ch.tag != qn('w:sectPr'): body.remove(ch)
    return d

def _para(d, text='', bold=False, size=None, align='center', before=0, after=0, page_break=False, keep=False):
    p = d.add_paragraph()
    p.alignment = {'center': WD_ALIGN_PARAGRAPH.CENTER, 'left': WD_ALIGN_PARAGRAPH.LEFT}[align]
    pf = p.paragraph_format; pf.space_before = Pt(before); pf.space_after = Pt(after)
    pf.page_break_before = page_break; pf.line_spacing = 1.0
    if text:
        r = p.add_run(text); r.bold = bold
        if size: r.font.size = Pt(size)
    return p

def _anchor_from_inline(run, x_emu, y_emu):
    inline = run._r.xpath('.//wp:inline')[0]
    ext = inline.find(qn('wp:extent')); cx, cy = ext.get('cx'), ext.get('cy')
    graphic = inline.find(qn('a:graphic'))
    docpr = inline.find(qn('wp:docPr'))
    anchor = parse_xml(
        f'<wp:anchor {nsdecls("wp","a","pic","r")} distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="251658240" '
        f'behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="column"><wp:posOffset>{int(x_emu)}</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="paragraph"><wp:posOffset>{int(y_emu)}</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>'
        f'<wp:docPr id="{docpr.get("id")}" name="{docpr.get("name")}"/><wp:cNvGraphicFramePr/></wp:anchor>')
    anchor.append(copy.deepcopy(graphic))
    inline.getparent().replace(inline, anchor)

def measure_body(template, tmp):
    """Mide (con LibreOffice) el alto útil de cuerpo de la plantilla: de la 1.ª línea a la última de la pág. 1."""
    d = open_template(template)
    for i in range(1, 80):
        p = _para(d, f'LINEA{i:02d}', size=10, align='left')
    f = os.path.join(tmp, 'medida.docx'); d.save(f)
    pdf = to_pdf(f, tmp)
    out = subprocess.run(['pdftotext', '-f', '1', '-l', '1', '-bbox', pdf, '-'], capture_output=True, text=True).stdout
    ys = [(float(m.group(2)), float(m.group(3)), m.group(4)) for m in
          re.finditer(r'<word xMin="([\d.]+)" yMin="([\d.]+)" yMax="([\d.]+)" xMax="[\d.]+">(LINEA\d+)</word>', out)] if False else \
         [(float(a), float(b), t) for a, b, t in re.findall(r'yMin="([\d.]+)" xMax="[\d.]+" yMax="([\d.]+)">(LINEA\d+)<', out)]
    top = ys[0][0]; bot = ys[-1][1]
    line = (ys[1][0] - ys[0][0])
    sec = d.sections[0]
    return dict(top_in=top / 72.0, height_in=(bot - top + (line - (ys[0][1] - ys[0][0]))) / 72.0,
                width_in=(sec.page_width - sec.left_margin - sec.right_margin) / EMU)

def to_pdf(docx_path, outdir):
    subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', outdir, docx_path],
                   capture_output=True, timeout=240)
    return os.path.join(outdir, os.path.splitext(os.path.basename(docx_path))[0] + '.pdf')

def generate(template, materials_xlsx, cases, title, out_path, work=None, sym_height_in=0.44,
             min_scale=0.6, log=print, materials2_xlsx=None):
    """cases: lista de dicts(img=ruta, subtitle=str, pseudo=bool). Devuelve dict con el informe de ajuste."""
    work = work or tempfile.mkdtemp()
    mats = {1: read_materials(materials_xlsx)}
    if materials2_xlsx: mats[2] = read_materials(materials2_xlsx)
    body = measure_body(template, work)
    TITLE_H = 12.65 / 72; SPACER_H = 4.5 / 72
    SAFETY_IN = 0.30   # margen: Word reparte las líneas distinto a LibreOffice; evita que la figura salte de página
    W = body['width_in'] * 0.98
    figs = [crop_figure(c['img']) for c in cases]
    syms = [crop_symbol(c['img']) if c.get('pseudo') else None for c in cases]
    nat_h = W * max(f.height / f.width for f in figs)   # alto de la figura a ancho completo
    tscale = None
    for ts in (1.0, 0.85, 0.7):                          # primero se compacta la tabla (la más alta manda)
        tx, th, bh = {}, {}, {}
        for k, m_ in mats.items():
            tx[k], th[k] = table_xml(m_, ts); th[k] *= 1.08
            bh[k] = body['height_in'] - (TITLE_H * 2 + SPACER_H * 2 + th[k])
        tscale = ts
        if all(bh[k] - 0.06 - SAFETY_IN >= 0.85 * nat_h for k in mats): break
    tbl_h = max(th.values())
    shrink = 1.0; report = {}
    for attempt in range(8):
        d = open_template(template)
        sizes = []
        for i, (c, im) in enumerate(zip(cases, figs)):
            _para(d, title, bold=True, page_break=(i > 0))
            _para(d, c['subtitle'])
            _para(d, size=4.5)
            tk = c.get('mat', 1) if c.get('mat', 1) in mats else 1
            d.element.body.insert(len(d.element.body) - 1, parse_xml(tx[tk]))
            if c.get('pseudo') and syms[i] is not None:
                sp = _para(d, size=4.5)
                sy = syms[i]; h = int(sym_height_in * EMU); w = int(h * sy.width / sy.height)
                buf = os.path.join(work, f'sym{i}.png'); sy.save(buf)
                run = sp.add_run(); run.add_picture(buf, width=Emu(w), height=Emu(h))
                _anchor_from_inline(run, W * EMU * 0.93 - w, -0.10 * EMU)
            else:
                _para(d, size=4.5)
            maxh = (bh[tk] - 0.06 - SAFETY_IN) * shrink
            cx = W; cy = cx * im.height / im.width
            if cy > maxh: cy = maxh; cx = cy * im.width / im.height
            fp = _para(d, before=0)
            buf = os.path.join(work, f'fig{i}.png'); im.save(buf)
            fp.add_run().add_picture(buf, width=Emu(int(cx * EMU)), height=Emu(int(cy * EMU)))
            sizes.append((round(cx, 2), round(cy, 2)))
        d.save(out_path)
        pdf = to_pdf(out_path, work)
        n = int(re.search(r'Pages:\s+(\d+)', subprocess.run(['pdfinfo', pdf], capture_output=True, text=True).stdout).group(1))
        report = dict(paginas=n, casos=len(cases), tamano_in=sizes, factor=shrink, escala_tabla=tscale, alto_cuerpo=body['height_in'], alto_tabla=tbl_h)
        log(f'intento {attempt}: factor {shrink:.2f} -> {n} páginas para {len(cases)} casos')
        if n == len(cases): break
        shrink *= 0.94
        if shrink < min_scale: report['aviso'] = 'La figura quedaría demasiado pequeña; reducir la tabla.'; break
    if min(h for _, h in sizes) < 2.4: report['aviso'] = 'Tabla de materiales muy alta: las figuras salen pequenas (menos de 2.4 in de alto).'
    report['pdf'] = pdf
    return report

# ---------------------------------------------------------------- clasificación de fallas
def classify_failure(ratio, t_local=0.07, t_global=0.27):
    """ratio = ancho horizontal de la falla / ancho horizontal del terreno de la sección.
    Umbrales calibrados con 34 casos clasificados a mano (OPE y CRR, secciones 1-3):
    local < 0.07 <= intermedio < 0.27 <= global."""
    return 'local' if ratio < t_local else ('intermedio' if ratio < t_global else 'global')

SLIP_COLORS = {'rojo': (255, 0, 0), 'azul': (0, 0, 255), 'negro': (0, 0, 0)}

def _slip_pixels(sub, rgb, tol=70):
    """Píxeles de la línea de falla del color dado. Para azul/negro (que también usan textos, ejes y contornos) se
    conservan solo los que tienen relleno de material arriba y abajo y se elige el trazo conectado más ancho."""
    from scipy import ndimage as ndi
    d = np.abs(sub - np.array(rgb)).max(2)
    m = d < tol
    if rgb[0] > 200 and rgb[1] < 60 and rgb[2] < 60:      # rojo puro: no hay confusión posible
        return m
    white = sub.sum(2) > 740
    keep = m & ~ndi.binary_dilation(white, iterations=4)     # textos, ejes y marcos están pegados a blanco; la línea de falla, no
    lab, n = ndi.label(keep, structure=np.ones((3, 3)))
    if n == 0: return keep
    best, bw = 0, 0
    for i, sl in enumerate(ndi.find_objects(lab), 1):
        w = sl[1].stop - sl[1].start
        if w > bw: best, bw = i, w
    core = lab == best
    return ndi.binary_dilation(core, iterations=14) & m      # recupera los extremos que tocan el borde del talud

def slip_ratio_from_image(path, color='auto'):
    """Ancho horizontal de la línea de falla / ancho del terreno visible, medido en la captura.
    color: 'rojo' | 'azul' | 'negro' | 'auto' (prueba rojo y, si no hay, azul y negro). None si no se detecta."""
    a = np.array(Image.open(path).convert('RGB')).astype(int)
    if _rulers_ok(a):
        L, T, R, B = axis_box(a)
    else:
        L, T, R, B = plot_layout(a)['box']
    sub = a[T + 2:B - 2, L + 2:R - 2]
    orden = ['rojo', 'azul', 'negro'] if color == 'auto' else [color]
    for c in orden:
        m = _slip_pixels(sub, SLIP_COLORS[c])
        ys, xs = np.where(m)
        if len(xs) < 12: continue
        nonw = (sub.sum(2) < 700) & ~m
        cols = np.where(nonw.any(0))[0]
        if len(cols) < 2: continue
        return float((xs.max() - xs.min()) / (cols.max() - cols.min()))
    return None
