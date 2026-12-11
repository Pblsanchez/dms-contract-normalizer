"""T-029 E7b (2026-12-11): en la hoja Contrato el SLA va con el nombre que usa DMS (D-197).

Damian (11/12, 351007256): el Excel llego con "SLA 1 Estandar" en la columna SLA de la hoja Contrato y
"el correcto es SLA 1, que usamos siempre"; lo corrigio a mano. El modelo V10 (D-186) muestra nombres
descriptivos en la lista del Formulario, pero DMS espera los de siempre:
  SLA 1 Estandar -> SLA 1 · SLA 2 Acordado -> SLA 2 · SLA 3 Urgente -> SLA 3
  (SLA 4 - Logistica Asegurada V2, SLA BIGGER, SLA PALLETS, SLA IRREGULARES y SLA SMALLER quedan igual).
La validacion del Formulario (E7a) no cambia: se siguen aceptando los nombres de D-186.

Cambio: automatizacion/normalizador_dms.py (al copiar el SLA del Formulario a Contrato) y
normalizeWorkbook de js/normalizador-2.js y masivo/masivo-reglas.js (columna SLA de la hoja Contrato);
se suben los ?v=. Lo corre .github/workflows/parches.yml (prueba antes, aplica idempotente, prueba despues,
informe .github/parches/resultado-e7b.md). Sin datos reales (D-003).
"""
import datetime
import importlib.util
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import traceback

import openpyxl

RAIZ = os.environ.get('RAIZ_PARCHE') or os.path.abspath(os.path.join(os.path.dirname(__file__), '..', '..'))
SALIDA = os.path.join(RAIZ, '.github', 'parches', 'resultado-e7b.md')
MARCA = 'T-029 E7b'

PY_DICT = ("SLA_A_DMS = {'SLA 1 Estandar': 'SLA 1', 'SLA 2 Acordado': 'SLA 2', 'SLA 3 Urgente': 'SLA 3'}"
           f"  # {MARCA} (D-197): en la hoja Contrato, el nombre que usa DMS")
PY_USO = (f"                if campo == 'SLA' and v in SLA_A_DMS:  # {MARCA} (D-197)\n"
          "                    v = SLA_A_DMS[v]\n")

JS_BLOQUE = (
    "\n                    // " + MARCA + " (D-197): en la hoja Contrato el SLA va con el nombre que usa DMS\n"
    "                    const slaDms = { 'sla 1 estandar': 'SLA 1', 'sla 1 est\u00e1ndar': 'SLA 1', 'sla 2 acordado': 'SLA 2', 'sla 3 urgente': 'SLA 3' };\n"
    "                    const iSla = (data[0] || []).map(x => String(x).trim()).indexOf('SLA');\n"
    "                    if (iSla >= 0 && data[rowIndex]) {\n"
    "                        const slaTxt = String(data[rowIndex][iSla] || '').trim();\n"
    "                        if (slaDms[slaTxt.toLowerCase()]) {\n"
    "                            data[rowIndex][iSla] = slaDms[slaTxt.toLowerCase()];\n"
    "                            log(`   \u2192 SLA en hoja \"Contrato\": \"${slaTxt}\" \u2192 \"${data[rowIndex][iSla]}\" (nombre de DMS)`, 'info');\n"
    "                        }\n"
    "                    }")

R_PY = [
    ('diccionario SLA_A_DMS',
     r"(SLAS_VALIDOS = SLAS_D186 \+ \[[^\n]*\n)",
     lambda m: m.group(1) + PY_DICT + "\n",
     'SLA_A_DMS = {'),
    ('SLA con nombre de DMS al copiar a Contrato',
     r"(                v = finales\.get\(campo, ''\)\n)",
     lambda m: m.group(1) + PY_USO,
     f"if campo == 'SLA' and v in SLA_A_DMS:  # {MARCA}"),
    ('nota en el encabezado',
     re.escape('Uso: python3 normalizador_dms.py'),
     lambda m: ('Regla E7b de T-029 (D-197, 2026-12-11): en la hoja Contrato el SLA va con el nombre de DMS\n'
                '(SLA 1 Estandar -> SLA 1, SLA 2 Acordado -> SLA 2, SLA 3 Urgente -> SLA 3; el resto igual).\n\n'
                'Uso: python3 normalizador_dms.py'),
     'Regla E7b de T-029'),
]
R_JS = [
    ('SLA con nombre de DMS en normalizeWorkbook',
     r"(AllowsStorage forzado a \"false\" en hoja \"Contrato\"`, 'info'\);\s*\})",
     lambda m: m.group(1) + JS_BLOQUE,
     f"// {MARCA} (D-197): en la hoja Contrato"),
]
R_HTML = [
    ('?v= de normalizador-2.js', re.escape('js/normalizador-2.js?v=2.4"'),
     lambda m: 'js/normalizador-2.js?v=2.5"', 'js/normalizador-2.js?v=2.5"'),
]
R_HTML_MASIVO = [
    ('?v= de masivo-reglas.js', re.escape('masivo-reglas.js?v=1.3"'),
     lambda m: 'masivo-reglas.js?v=1.4"', 'masivo-reglas.js?v=1.4"'),
]
REEMPLAZOS = {
    'automatizacion/normalizador_dms.py': R_PY,
    'js/normalizador-2.js': R_JS,
    'masivo/masivo-reglas.js': R_JS,
    'index.html': R_HTML,
    'masivo/index.html': R_HTML_MASIVO,
}


def aplicar():
    """Calcula todo en memoria; si una regla no cuadra no escribe ningun archivo."""
    cambios, nuevos = [], {}
    for archivo, reglas in REEMPLAZOS.items():
        ruta = os.path.join(RAIZ, archivo)
        with open(ruta, encoding='utf-8', newline='') as fh:
            txt = fh.read()
        orig = txt
        for desc, patron, fn, ya in reglas:
            if ya in txt:
                cambios.append(f'- `{archivo}`: ya estaba aplicado ({desc})')
                continue
            n = len(re.findall(patron, txt))
            if n != 1:
                raise RuntimeError(f'{archivo}: "{desc}" aparece {n} veces; no se toca nada')
            txt = re.sub(patron, fn, txt)
            cambios.append(f'- `{archivo}`: aplicado ({desc})')
        if txt != orig:
            nuevos[ruta] = txt
    for ruta, txt in nuevos.items():
        with open(ruta, 'w', encoding='utf-8', newline='') as fh:
            fh.write(txt)
    return cambios


# ---------------------------------------------------------------- pruebas sinteticas
BOOLS = [('AllowRescue', 'true'), ('AllowWithdrawPartialValues', 'false'), ('ObligatoryGauge', 'false'),
         ('AllowPartialDelivery', 'true'), ('IsCentralizedReturn', 'true'), ('HasCollectionManagement', 'false'),
         ('HasDeliveryNote', 'CON_REMITO'), ('AllowPrintDocumentationReturn', 'true')]
CONTRATO_HDR = ['NombreContratoDMS', 'CodigoContratoERP', 'DescripcionContratoERP', 'CodigoSolicitanteERP',
                'IDSociedadSAP', 'TipoDeEnvio', 'CondicionDeEntrega', 'Habilitado', 'TipoEntrega',
                'FechaHabilitado', 'ValidoDesde', 'ValidoHasta', 'ClientName', 'SLA', 'AllowRescue',
                'AllowWithdrawPartialValues', 'ObligatoryGauge', 'AllowPartialDelivery', 'IsCentralizedReturn',
                'HasCollectionManagement', 'DeliveryNote', 'AllowPrintDocumentationReturn', 'MotiveStateMap',
                'AutomaticAdmission', 'AllowsStorage', 'HasChange']


def filas_formulario(continente, sla):
    filas = [('Campos a Completar', 'Campos a Completar', 'Completar'), ('NombreContratoDMS', '', ''),
             ('CodigoContratoERP', '', '351000001'), ('DescripcionContratoERP', '', 'PRUEBA SINTETICA'),
             ('CodigoSolicitanteERP', '', '100001'), ('IDSociedadSAP', '', '1100'),
             ('TipoDeEnvio', '', 'Paqueter\u00eda'), ('CondicionDeEntrega', '', ''), ('Habilitado', '', '1'),
             ('TipoEntrega', '', 'Domicilio'), ('FechaHabilitado', '', '12/11/26'),
             ('ValidoDesde', '', '1/1/25'), ('ValidoHasta', '', '12/8/99'),
             ('ClientName', '', 'CLIENTE PRUEBA SA'), ('SLA', '', sla)]
    filas += [(a, '', b) for a, b in BOOLS]
    filas += [('', '\u00bfEs recambio?', 'false'), ('', '', ''), ('', 'Niveles de esfuerzo', 'Seleccionar Opci\u00f3n'),
              ('', 'Log\u00edstica Solicitada', 'Entrega'), ('', 'Continente', continente),
              ('', 'Plazo', sla), ('', 'FormularioMobileB2B', 'Formulario B2B 1')]
    return filas


def fila_contrato(sla):
    return ['x', '351000001', 'PRUEBA SINTETICA', '100001', '1100', 'Paqueter\u00eda', '', '1', 'Domicilio',
            '', '', '', 'CLIENTE PRUEBA SA', sla, 'true', 'false', 'false', 'true', 'true', 'false',
            'CON_REMITO', 'true', 'ALERTRAN ESTANDAR MOTIVES V4', 'false', 'false', 'false']


def libro_sintetico(continente, sla, ruta):
    wb = openpyxl.Workbook()
    f = wb.active
    f.title = 'Formulario'
    for i, (a, b, c) in enumerate(filas_formulario(continente, sla), start=1):
        f.cell(i, 1, a or None)
        f.cell(i, 2, b or None)
        f.cell(i, 3, c if c != '' else None)
    c = wb.create_sheet('Contrato')
    c.append(CONTRATO_HDR)
    c.append(fila_contrato(sla))
    d = wb.create_sheet('Direcciones')
    d.append(['Street', 'Number', 'Floor', 'Department', 'City', 'PostalCode', 'State', 'Country', 'Phone',
              'MailBox', 'AddressType'])
    d.append(['Calle Falsa', '123', '0', '0', 'CABA', '1000', 'BUENOS AIRES', 'ARGENTINA', '1100000000', '0', '1'])
    r = wb.create_sheet('Referencias')
    r['E1'] = 'Continente'
    r['F1'] = 'C\u00f3digo DMS'
    for k, (n, cod) in enumerate([('Bulto/Paquete', '3'), ('Pallet', '4'), ('Bultos Bigger', '10'),
                                  ('Pallets irregulares', '12')], start=2):
        r.cell(k, 5, n)
        r.cell(k, 6, cod)
    wb.save(ruta)


# (nombre, continente, SLA en el Excel, SLA esperado en Contrato (Python), SLA esperado en Contrato (JS))
CASOS = [
    ('SLA 1 Estandar', 'Bulto/Paquete', 'SLA 1 Estandar', 'SLA 1', 'SLA 1'),
    ('SLA 2 Acordado', 'Bulto/Paquete', 'SLA 2 Acordado', 'SLA 2', 'SLA 2'),
    ('SLA 3 Urgente', 'Bulto/Paquete', 'SLA 3 Urgente', 'SLA 3', 'SLA 3'),
    ('sla 1 est\u00e1ndar (variante)', 'Bulto/Paquete', 'sla 1 est\u00e1ndar', 'SLA 1', 'SLA 1'),
    ('SLA 4 - Logistica Asegurada V2 (igual)', 'Bulto/Paquete', 'SLA 4 - Logistica Asegurada V2',
     'SLA 4 - Logistica Asegurada V2', 'SLA 4 - Logistica Asegurada V2'),
    ('SLA IRREGULARES (igual)', 'Bulto/Paquete', 'SLA IRREGULARES', 'SLA IRREGULARES', 'SLA IRREGULARES'),
    ('SLA SMALLER (igual)', 'Bulto/Paquete', 'SLA SMALLER', 'SLA SMALLER', 'SLA SMALLER'),
    ('SLA 1 (modelo viejo)', 'Bulto/Paquete', 'SLA 1', 'SLA 1', 'SLA 1'),
    # la web/masivo no corrigen por Continente con el V10 (Continente en la columna B, pendiente E7b+)
    ('Pallet con SLA 1 Estandar', 'Pallet', 'SLA 1 Estandar', 'SLA PALLETS', 'SLA 1'),
]


def probar_py():
    spec = importlib.util.spec_from_file_location('norm', os.path.join(RAIZ, 'automatizacion', 'normalizador_dms.py'))
    norm = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(norm)
    out, todos = [], True
    with tempfile.TemporaryDirectory() as tmp:
        for i, (nombre, cont, sla, esp, _) in enumerate(CASOS):
            ruta = os.path.join(tmp, f'caso{i}.xlsx')
            libro_sintetico(cont, sla, ruta)
            res = norm.procesar(ruta, os.path.join(tmp, f'sal{i}'))
            final = None
            if res['ok']:
                ws = openpyxl.load_workbook(res['archivo'])['Contrato']
                hdr = [x.value for x in ws[1]]
                final = ws.cell(2, hdr.index('SLA') + 1).value
            ok = res['ok'] and final == esp
            todos = todos and ok
            errs = '; '.join(res['errores'])[:160].replace('|', '/')
            out.append(f"| Python | {nombre} | {'OK' if ok else 'FALLA'} | {esp} | {final} | {errs} |")
    return todos, out


HARNESS_JS = r"""
const fs = require('fs');
const casos = JSON.parse(fs.readFileSync(process.argv[3], 'utf8'));
global.XLSX = { utils: {
  sheet_to_json: (s) => s.d.map(r => r.slice()),
  aoa_to_sheet: (d) => ({ d: d.map(r => r.slice()) }),
  book_new: () => ({ SheetNames: [], Sheets: {} }),
  book_append_sheet: (wb, s, n) => { wb.SheetNames.push(n); wb.Sheets[n] = s; } } };
const REGLAS = require(process.argv[2]);
const res = [];
for (const c of casos) {
  const wb = { SheetNames: ['Formulario', 'Contrato'],
               Sheets: { Formulario: { d: c.filas }, Contrato: { d: [c.hdr, c.fila] } } };
  const out = REGLAS.normalizeWorkbook(wb);
  res.push(String(out.Sheets.Contrato.d[1][13]));
}
console.log(JSON.stringify(res));
"""


def probar_js():
    node = shutil.which('node')
    if not node:
        return True, ['| JS masivo | sin Node en el runner: no se probo | - | - | - |']
    datos = [{'filas': [list(x) for x in filas_formulario(cont, sla)], 'hdr': CONTRATO_HDR, 'fila': fila_contrato(sla)}
             for _, cont, sla, _, _ in CASOS]
    with tempfile.TemporaryDirectory() as tmp:
        h = os.path.join(tmp, 'h.js')
        cj = os.path.join(tmp, 'casos.json')
        with open(h, 'w', encoding='utf-8') as fh:
            fh.write(HARNESS_JS)
        with open(cj, 'w', encoding='utf-8') as fh:
            json.dump(datos, fh, ensure_ascii=False)
        p = subprocess.run([node, h, os.path.join(RAIZ, 'masivo', 'masivo-reglas.js'), cj],
                           capture_output=True, text=True, timeout=60)
        if p.returncode != 0:
            return False, [f"| JS masivo | error de Node: {p.stderr[:200].replace('|', '/')} | - | - | - |"]
        res = json.loads(p.stdout)
    out, todos = [], True
    for (nombre, _, _, _, esp), final in zip(CASOS, res):
        ok = final == esp
        todos = todos and ok
        out.append(f"| JS masivo | {nombre} | {'OK' if ok else 'FALLA'} | {esp} | {final} | |")
    return todos, out


def igualdad_js():
    faltan = []
    for archivo in ('js/normalizador-2.js', 'masivo/masivo-reglas.js'):
        with open(os.path.join(RAIZ, archivo), encoding='utf-8') as fh:
            t = fh.read()
        if R_JS[0][3] not in t:
            faltan.append(f'{archivo}: falta el bloque de {MARCA}')
    return not faltan, faltan


if __name__ == '__main__':
    hdr = ['| Normalizador | Caso | Resultado | SLA esperado en Contrato | SLA obtenido | Errores |',
           '|---|---|---|---|---|---|']
    md = ['# T-029 E7b - SLA con el nombre de DMS en la hoja Contrato (D-197)', '',
          f'Corrida: {datetime.datetime.utcnow().isoformat()}Z', '']
    final_ok = False
    try:
        _, antes_py = probar_py()
        _, antes_js = probar_js()
        md += ['## Antes del cambio', ''] + hdr + antes_py + antes_js
        cambios = aplicar()
        md += ['', '## Cambios', ''] + cambios
        d_py, despues_py = probar_py()
        d_js, despues_js = probar_js()
        iguales, faltan = igualdad_js()
        md += ['', '## Despues del cambio', ''] + hdr + despues_py + despues_js
        md += ['', f'Web (normalizador-2.js) con el mismo bloque que masivo: {"OK" if iguales else "FALLA"}']
        md += [f'- {x}' for x in faltan]
        final_ok = d_py and d_js and iguales
    except Exception:
        md += ['', '## Error', '', '```', traceback.format_exc()[-1500:], '```']
    md += ['', f'**Resultado final: {"OK" if final_ok else "FALLA"}**', '']
    with open(SALIDA, 'w', encoding='utf-8') as fh:
        fh.write('\n'.join(md))
    print('\n'.join(md))
    sys.exit(0 if final_ok else 1)
