"""Une los datos que envía el agente (JSON por API + capturas) y arma los casos del anexo."""
import os, re, json
import anexgen

def scen_key(name):
    return 'M' if 'Master' in name else int(re.search(r'(\d+)', name).group(1))

def img_path(img_dir, group, scen):
    nm = f'{group} - ' + ('Master Scenario' if 'Master' in scen else scen) + '.png'
    return os.path.join(img_dir, nm)

def pair_scenarios(data):
    """data: lista de dicts (group, scen, fs, kh, ...). Grupo con kh==0 -> estático, kh>0 -> pseudoestático."""
    by = {}
    for d in data:
        by.setdefault(d['scen'], {})['pseudo' if (d.get('kh') or 0) > 0 else 'static'] = d
    out = []
    for scen, v in by.items():
        if 'static' in v and 'pseudo' in v: out.append((scen, v['static'], v['pseudo']))
    return sorted(out, key=lambda t: 0 if scen_key(t[0]) == 'M' else scen_key(t[0]))

def propose(sections):
    """sections: {nombre: {data:[...], img_dir:str}}. Devuelve filas editables con el tipo de falla propuesto."""
    rows = []
    for sname, s in sections.items():
        for scen, st, ps in pair_scenarios(s['data']):
            f = img_path(s['img_dir'], st['group'], st['scen'])
            r = anexgen.slip_ratio_from_image(f) if os.path.exists(f) else None
            rows.append(dict(seccion=sname, escenario=scen, fs_estatico=round(st['fs'], 2), fs_pseudo=round(ps['fs'], 2),
                             ks=round(ps['kh'], 3), razon=None if r is None else round(r, 3),
                             tipo=('local' if r is None else anexgen.classify_failure(r)),
                             aviso='sin línea roja detectable' if r is None else ''))
    return rows

def build_cases(sections, rows, labels=None):
    """rows: filas (posiblemente editadas) con 'tipo'. labels: {seccion: '1-1’'}"""
    cases = []; cnt = {}
    for r in rows:
        s = sections[r['seccion']]
        lab = (labels or {}).get(r['seccion'], r['seccion'])
        t = r['tipo']; cnt[(r['seccion'], t)] = cnt.get((r['seccion'], t), 0) + 1; n = cnt[(r['seccion'], t)]
        pair = {x[0]: x for x in pair_scenarios(s['data'])}[r['escenario']]
        _, st, ps = pair
        base = f'Sección de análisis {lab} - Falla circular del talud {t} {n}'
        cases.append(dict(img=img_path(s['img_dir'], st['group'], st['scen']), pseudo=False,
                          subtitle=f"{base} - Análisis estático - F.S. = {st['fs']:.2f}"))
        cases.append(dict(img=img_path(s['img_dir'], ps['group'], ps['scen']), pseudo=True,
                          subtitle=f"{base} - Análisis pseudoestático - ks = {ps['kh']:g} - F.S. = {ps['fs']:.2f}"))
    return cases
