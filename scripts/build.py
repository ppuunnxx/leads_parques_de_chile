"""Regenera index.html desde scripts/plantilla.html y los datos agregados.

Uso: python3 -I scripts/build.py
"""
import csv, datetime, json, os
from zoneinfo import ZoneInfo

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
D = os.path.join(RAIZ, 'datos')
MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto',
         'septiembre', 'octubre', 'noviembre', 'diciembre']

leads = []
with open(os.path.join(D, 'leads_resumen.csv'), encoding='utf-8') as fh:
    for r in csv.DictReader(fh):
        leads.append([r['fecha_correo'], r['fuente'], r['turno'], r['plataforma'], r['ciudad'], int(r['leads'])])
leads.sort()
horas = []
with open(os.path.join(D, 'leads_por_hora.csv'), encoding='utf-8') as fh:
    for r in csv.DictReader(fh):
        horas.append([int(r['dia_num']), int(r['hora']), int(r['leads'])])

ultima = max(r[0] for r in leads)
y, m, d = map(int, ultima.split('-'))
fecha = f'{d} de {MESES[m - 1]} de {y}'

t = open(os.path.join(RAIZ, 'scripts', 'plantilla.html'), encoding='utf-8').read()
t = (t.replace('__LEADS__', json.dumps(leads, ensure_ascii=False, separators=(',', ':')))
      .replace('__HORAS__', json.dumps(horas, separators=(',', ':')))
      .replace('__FECHA__', fecha))
open(os.path.join(RAIZ, 'index.html'), 'w', encoding='utf-8').write(t)
print(f'index.html regenerado: {sum(r[5] for r in leads)} leads, datos al {fecha}.')
