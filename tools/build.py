"""Genera productos.json de la tienda.
Uso: python3 -I build.py <precios_sheet.txt> <catalogo.xlsx> <salida.json> [live.json]
live.json = {codigo: costo} de la web de Shangai; si falta, usa la columna Stock de la planilla."""
import sys, json, os, datetime, openpyxl
precios, xlsx, out = sys.argv[1:4]
live = json.load(open(sys.argv[4])) if len(sys.argv) > 4 and os.path.exists(sys.argv[4]) else None
sheet = {}
for l in open(precios):
    c, p, s = l.split(); sheet[c] = (int(p), s == 'S')
wb = openpyxl.load_workbook(xlsx)
CAT = {'Sets y maletines':'Sets y maletines','Herramientas eléctricas':'Eléctricas','Jardín y motor':'Jardín',
 'Llaves, tubos y puntas':'Llaves, tubos y puntas','Escaleras':'Escaleras','Medición':'Medición',
 'Pinzas, martillos y manuales':'Pinzas, martillos y manuales','Moto, auto y seguridad':'Moto, auto y seguridad'}
OVR = {}
def put(cat, codes):
    for c in codes.split(): OVR[c] = cat
put('Electricidad','12553 99189 785278 999574 06326 999587 999586 999956 5102 EC-18 31505')
put('Mechas, discos y brocas','99199 98328 875674 6088 999742 4205 999831 2112')
put('Cosas chicas','99061 999932 999591 24171 999590 999798 999695 36524 999871 999619 486234')
put('Plomería','78608 999725 03369 999666')
put('Pintura','6082 65228 062040 486269')
put('Aceites y gas','223344 98701 999724 90548 98700 999933')
put('Protección','999970 999792 999665 866433')
ORDER = ['Combos','Sets y maletines','Eléctricas','Jardín','Llaves, tubos y puntas','Pinzas, martillos y manuales',
 'Cosas chicas','Electricidad','Mechas, discos y brocas','Plomería','Pintura','Aceites y gas','Protección',
 'Medición','Moto, auto y seguridad','Escaleras']
def desc(d, nombre):
    ls = [x.strip() for x in (d or '').split('\n') if x.strip()]
    ls = [x for x in ls if not x.startswith(('📦','🚚')) and nombre not in x]
    return ' '.join(ls)
fotos = set(f[:-4] for f in os.listdir(os.path.join(os.path.dirname(out), 'img'))) if os.path.isdir(os.path.join(os.path.dirname(out), 'img')) else set()
def en_stock(c):
    if c not in sheet: return False
    return (c in live) if live is not None else sheet[c][1]
prods = []
for r in wb['Catálogo'].iter_rows(min_row=2, values_only=True):
    c = str(r[0] or '')
    if not c or r[1] == 'No publicar' or c not in sheet: continue
    prods.append({'id': c, 'nombre': r[2], 'cat': OVR.get(c, CAT.get(r[1], 'Cosas chicas')),
                  'precio': sheet[c][0], 'desc': desc(r[3], r[2]), 'stock': en_stock(c),
                  'foto': c in fotos})
byid = {p['id']: p for p in prods}
for r in wb['Combos'].iter_rows(min_row=2, values_only=True):
    if not r[0]: continue
    codes = [x.strip() for x in str(r[9]).split(',')]
    prods.append({'id': r[0], 'nombre': r[1], 'cat': 'Combos', 'precio': int(r[6]),
                  'desc': 'Incluye: ' + r[2] + '.' + (lambda a: f' Ahorrás ${a:,} contra comprarlos por separado.'.replace(',', '.') if a > 0 else '')(sum(sheet[x][0] for x in codes if x in sheet) - int(r[6])),
                  'stock': all(en_stock(x) for x in codes), 'foto': False,
                  'fotos': [x for x in codes if byid.get(x, {}).get('foto')], 'incluye': codes})
# Electrónica oculta desde 23/12 a pedido de ger (la tienda queda solo de herramientas). Para volver a mostrarla: True.
MOSTRAR_ELECTRONICA = False
ECATS = ['Combos regalo', 'Auriculares', 'Audio', 'Relojes', 'Gamer y tecnología', 'Celular y carga', 'Linternas', 'Cocina']
import os as _os
for c, n, cat, precio, d in ([] if not MOSTRAR_ELECTRONICA else json.load(open(_os.path.join(_os.path.dirname(_os.path.abspath(__file__)), 'electronica.json')))):
    prods.append({'id': c, 'nombre': n, 'cat': cat, 'precio': precio, 'desc': d, 'stock': (c in live) if live is not None else True, 'foto': c in fotos, 'sec': 'e'})
HCATS = list(ORDER)
if not MOSTRAR_ELECTRONICA: ECATS = []
ORDER = HCATS + ECATS
prods.sort(key=lambda p: (ORDER.index(p['cat']), -p['precio']))
data = {'actualizado': datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=-3))).strftime('%d/%m/%Y %H:%M'),
        'fuente_stock': 'web' if live is not None else 'planilla', 'categorias': ORDER, 'secciones': {'Herramientas': HCATS, 'Electrónica y regalos': ECATS} if ECATS else {'Herramientas': HCATS}, 'productos': prods}
json.dump(data, open(out, 'w'), ensure_ascii=False, separators=(',', ':'))
print(len(prods), 'productos,', sum(p['stock'] for p in prods), 'en stock,', sum(p['foto'] for p in prods), 'con foto')
