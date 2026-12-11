"""Suma al resumen los leads de correos nuevos de formularios.

Uso: python3 -I scripts/ingest.py CARPETA_ADJUNTOS

CARPETA_ADJUNTOS contiene:
  - asuntos.tsv: una línea por correo, "<id_mensaje_gmail>\t<asunto>".
  - los adjuntos, nombrados "<id_mensaje_gmail>_<n>.<extensión>".

Solo guarda conteos agregados (sin nombres, correos, teléfonos ni RUT).
Los correos ya procesados (datos/correos_procesados.txt) se ignoran, y los
leads Meta ya vistos (datos/ids_meta.txt, ids con hash) no se cuentan dos veces.
"""
import collections, csv, datetime, glob, hashlib, io, os, re, sys, unicodedata
from zoneinfo import ZoneInfo

import openpyxl

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
D = os.path.join(RAIZ, 'datos')
TZ = ZoneInfo('America/Santiago')


def leer_lista(nombre):
    p = os.path.join(D, nombre)
    return set(l.strip() for l in open(p, encoding='utf-8') if l.strip()) if os.path.exists(p) else set()


def h_id(v):
    v = str(v).strip()
    if v.startswith('l:'):
        v = v[2:]
    return hashlib.sha256(v.encode()).hexdigest()[:20]


CIUDADES = leer_lista('ciudades.txt')


def ciudad(c):
    c = str(c or '').strip()
    if not c:
        return 'Sin ciudad' if 'Sin ciudad' in CIUDADES else 'Otras'
    s = ''.join(ch for ch in unicodedata.normalize('NFD', c.lower()) if unicodedata.category(ch) != 'Mn')
    s = re.sub(r'[^a-z ]', '', s).strip().title()
    return s if s in CIUDADES else 'Otras'


PLAT = {'fb': 'Facebook', 'ig': 'Instagram', 'facebook': 'Facebook', 'instagram': 'Instagram'}


def plataforma(p):
    p = str(p or '').strip()
    return PLAT.get(p.lower(), p or 'Sin dato')


def envio(mid):
    return datetime.datetime.fromtimestamp((int(mid, 16) >> 20) / 1000, TZ)


def fecha_turno(mid, asunto):
    t = envio(mid)
    m = re.search(r'(\d{1,2})\s*/\s*(\d{1,2})', asunto)
    tm = re.search(r'\b(AM|PM)\b', asunto, re.I)
    fecha = t.date()
    if m:
        d, mo = int(m.group(1)), int(m.group(2))
        y = t.year
        if mo == 12 and t.month == 1:
            y -= 1
        if mo == 1 and t.month == 12:
            y += 1
        try:
            fecha = datetime.date(y, mo, d)
        except ValueError:
            pass
    turno = tm.group(1).upper() if tm else ('AM' if t.hour < 13 else 'PM')
    return fecha.isoformat(), turno


def decode(b):
    for enc in ('utf-16', 'utf-8-sig', 'latin-1'):
        try:
            t = b.decode(enc)
            if '\t' in t or ',' in t:
                return t
        except Exception:
            pass
    return b.decode('latin-1')


def filas_xlsx(f):
    ws = openpyxl.load_workbook(f, read_only=True, data_only=True).worksheets[0]
    return [list(r) for r in ws.iter_rows(values_only=True)]


def leer_archivo(f, asunto):
    """Devuelve lista de dicts: fuente, plataforma, ciudad, id (Meta), creado (datetime o None)."""
    ext = f.rsplit('.', 1)[-1].lower()
    out = []
    if ext in ('xlsx', 'xlsm'):
        rows = filas_xlsx(f)
        hi = next((i for i, r in enumerate(rows) if r and r[0] == 'id'), None)
        if hi is not None:  # Meta en xlsx
            hdr = [str(x) if x else '' for x in rows[hi]]
            return [meta(dict(zip(hdr, r))) for r in rows[hi + 1:] if r and r[0]]
        es_pda = 'pan de az' in asunto.lower()
        hdr = None
        for r in rows:
            vals = [v for v in r if v not in (None, '')]
            if not vals:
                continue
            up = [str(v).strip().upper() for v in r]
            if 'NOMBRE' in up and not hdr:
                hdr = up
                es_pda = True
                continue
            if hdr:
                d = dict(zip(hdr, r))
                if d.get('NOMBRE') or d.get('CORREO'):
                    out.append(dict(fuente='Pan de Azúcar', plataforma='Sin dato', ciudad=ciudad(''), id=None, creado=None))
                continue
            if es_pda and len(vals) >= 10 and '@' in str(vals[6]):
                out.append(dict(fuente='Pan de Azúcar', plataforma='Sin dato', ciudad=ciudad(vals[9]), id=None, creado=None))
                continue
            pos = next((i for i, v in enumerate(r) if isinstance(v, datetime.datetime)), None)
            if pos is not None:  # Google Ads: fecha, campaña, grupo, nombre, email, teléfono, ciudad
                v = r[pos:pos + 7] + [None] * 7
                if v[3] or v[4]:
                    out.append(dict(fuente='Google', plataforma='Google Ads', ciudad=ciudad(v[6]), id=None, creado=None))
        return out
    if ext not in ('csv', 'tsv', 'txt'):
        return None  # formato no legible (ej. Apple Numbers)
    t = decode(open(f, 'rb').read())
    first = t.split('\n', 1)[0]
    if first.startswith('Fecha de creación'):  # exportación CRM
        return [dict(fuente='Meta', plataforma='Sin dato', ciudad=ciudad(''), id=None, creado=None)
                for _ in csv.DictReader(io.StringIO(t))]
    delim = '\t' if first.count('\t') > first.count(',') else ','
    hdr = [x.strip() for x in first.split(delim)]
    if 'id' in hdr or 'created_time' in hdr:
        return [meta(r) for r in csv.DictReader(io.StringIO(t), delimiter=delim) if r.get('id') or r.get('email')]
    for line in t.splitlines():  # Google en texto sin encabezado
        c = [x.strip() for x in line.split('\t') if x.strip()]
        if len(c) >= 2 and '@' in ''.join(c):
            out.append(dict(fuente='Google', plataforma='Google Ads', ciudad=ciudad(c[3] if len(c) > 3 else ''), id=None, creado=None))
    return out


def meta(r):
    r = {(k or '').strip(): ('' if v is None else str(v).strip()) for k, v in r.items()}
    c = r.get('ciudad') or r.get('city') or ''
    creado = None
    try:
        creado = datetime.datetime.fromisoformat(r.get('created_time', '')).replace(tzinfo=None)
    except Exception:
        pass
    return dict(fuente='Meta', plataforma=plataforma(r.get('platform')), ciudad=ciudad(c),
                id=r.get('id') or None, creado=creado)


def main(carpeta):
    asuntos = {}
    p = os.path.join(carpeta, 'asuntos.tsv')
    if os.path.exists(p):
        for l in open(p, encoding='utf-8'):
            a = l.rstrip('\n').split('\t', 1)
            if len(a) == 2:
                asuntos[a[0].strip()] = a[1].strip()
    procesados = leer_lista('correos_procesados.txt')
    vistos = leer_lista('ids_meta.txt')
    resumen = collections.Counter()
    with open(os.path.join(D, 'leads_resumen.csv'), encoding='utf-8') as fh:
        for r in csv.DictReader(fh):
            resumen[(r['fecha_correo'], r['fuente'], r['turno'], r['plataforma'], r['ciudad'])] += int(r['leads'])
    horas = collections.Counter()
    with open(os.path.join(D, 'leads_por_hora.csv'), encoding='utf-8') as fh:
        for r in csv.DictReader(fh):
            horas[(int(r['dia_num']), int(r['hora']))] += int(r['leads'])

    por_correo = collections.defaultdict(list)
    for f in sorted(glob.glob(os.path.join(carpeta, '*_*.*'))):
        mid = os.path.basename(f).split('_', 1)[0]
        if re.fullmatch(r'[0-9a-f]{12,20}', mid):
            por_correo[mid].append(f)
    mids = sorted(set(por_correo) | set(asuntos), key=lambda m: int(m, 16))

    nuevos, problemas, total = [], [], 0
    for mid in mids:
        if mid in procesados:
            continue
        asunto = asuntos.get(mid, '')
        fecha, turno = fecha_turno(mid, asunto)
        n = 0
        for f in por_correo.get(mid, []):
            leads = leer_archivo(f, asunto)
            if leads is None:
                problemas.append(f'{fecha} {turno}: no se pudo leer {os.path.basename(f)}')
                continue
            for d in leads:
                if d['id']:
                    k = h_id(d['id'])
                    if k in vistos:
                        continue
                    vistos.add(k)
                resumen[(fecha, d['fuente'], turno, d['plataforma'], d['ciudad'])] += 1
                if d['creado']:
                    horas[(d['creado'].weekday() + 1, d['creado'].hour)] += 1
                n += 1
        if not por_correo.get(mid):
            problemas.append(f'{fecha} {turno}: correo sin adjuntos')
        procesados.add(mid)
        nuevos.append(f'{fecha} {turno}: {n} leads nuevos ({asunto})')
        total += n

    with open(os.path.join(D, 'leads_resumen.csv'), 'w', newline='', encoding='utf-8') as fh:
        w = csv.writer(fh)
        w.writerow(['fecha_correo', 'fuente', 'turno', 'plataforma', 'ciudad', 'leads'])
        for k in sorted(resumen):
            w.writerow(list(k) + [resumen[k]])
    with open(os.path.join(D, 'leads_por_hora.csv'), 'w', newline='', encoding='utf-8') as fh:
        w = csv.writer(fh)
        w.writerow(['dia_num', 'hora', 'leads'])
        for dn in range(1, 8):
            for hh in range(24):
                w.writerow([dn, hh, horas[(dn, hh)]])
    open(os.path.join(D, 'correos_procesados.txt'), 'w').write('\n'.join(sorted(procesados)) + '\n')
    open(os.path.join(D, 'ids_meta.txt'), 'w').write('\n'.join(sorted(vistos)) + '\n')

    print(f'Correos nuevos: {len(nuevos)}. Leads sumados: {total}.')
    for l in nuevos:
        print('  ' + l)
    for l in problemas:
        print('  AVISO ' + l)


if __name__ == '__main__':
    main(sys.argv[1])
