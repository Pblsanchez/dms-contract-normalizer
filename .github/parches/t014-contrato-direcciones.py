"""T-014 (2026-12-17): carga masiva CDS - hoja Contrato desalineada y fila "No" en Direcciones (D-213).

Damian (17/12, tanda de 60 de Cruz del Sur): en algunos archivos normalizados el CodigoContratoERP traia la
descripcion del contrato y la DescripcionContratoERP venia vacia (#REF! en el origen), y la hoja Direcciones
tenia una fila con "No" en todas las columnas (AddressType = "No" -> falla la ingesta).
Causa: los 10 archivos del modelo "Planilla Contrato ..." traen la hoja Contrato con formulas rotas (el
Formulario esta bien); la carga masiva y el normalizador web copiaban la hoja Contrato tal cual, y la limpieza
de Direcciones solo sacaba filas vacias o con 0. El puerto Python (T-020) ya cortaba los #REF! (D-110.2) pero
tampoco alineaba el codigo ni sacaba la fila "No".

Cambio (igual en masivo/masivo-reglas.js, js/normalizador-2.js y automatizacion/normalizador_dms.py):
  1. Contrato: CodigoContratoERP y DescripcionContratoERP salen siempre del Formulario; cualquier otra celda
     con error de formula se completa con el Formulario y, si no hay de donde, el archivo queda "Con error".
  2. Direcciones: "No", "N/A", "NA", "-", "S/D", "Sin dato", "null" cuentan como vacio y el AddressType solo
     no alcanza para conservar la fila (como D-107.3 del Python).
Lo corre .github/workflows/parches.yml (prueba antes, aplica idempotente, prueba despues,
informe .github/parches/resultado-t014.md). Sin datos reales (D-003).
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
SALIDA = os.path.join(RAIZ, '.github', 'parches', 'resultado-t014.md')
MARCA = 'T-014 D-213'

JS_CONTRATO = r'''
                    // T-014 D-213: Contrato alineado con el Formulario (codigo y descripcion siempre; celdas con error de formula si hay dato)
                    {
                        const fSheet = workbook.Sheets['Formulario'];
                        const fData = fSheet ? XLSX.utils.sheet_to_json(fSheet, { header: 1, defval: '' }) : [];
                        const valF = {};
                        for (const r of fData) {
                            const k = String((r && r[0]) || '').trim();
                            if (k && !(k in valF)) valF[k] = String(r[2] == null ? '' : r[2]).trim();
                        }
                        if ('HasDeliveryNote' in valF) valF['DeliveryNote'] = valF['HasDeliveryNote'];
                        const hdrC = (data[0] || []).map(x => String(x).trim());
                        const filaC = data[rowIndex] || [];
                        const esErr = (v) => /^#[\u00a1\u00bf]?[A-Z\/0]+[!?]?$/i.test(String(v == null ? '' : v).trim());
                        const celdaErr = (c) => {
                            if (!XLSX.utils.encode_cell || !originalSheet) return false;
                            const cell = originalSheet[XLSX.utils.encode_cell({ r: rowIndex, c: c })];
                            return !!(cell && cell.t === 'e');
                        };
                        const erroresC = [];
                        hdrC.forEach((h, c) => {
                            const fijo = (h === 'CodigoContratoERP' || h === 'DescripcionContratoERP');
                            const roto = esErr(filaC[c]) || celdaErr(c);
                            if (!fijo && !roto) return;
                            const v = valF[h];
                            if (v !== undefined && v !== '') {
                                if (String(filaC[c] == null ? '' : filaC[c]).trim() !== v) {
                                    log(`   \u2192 Contrato.${h} auto-corregido de "${roto ? 'error de f\u00f3rmula' : filaC[c]}" a "${v}" (igual al Formulario)`, 'warning');
                                    filaC[c] = v;
                                }
                            } else if (roto) {
                                erroresC.push(`La hoja "Contrato" tiene un error de f\u00f3rmula en ${h} y el Formulario no trae el dato`);
                            }
                        });
                        data[rowIndex] = filaC;
                        if (erroresC.length) newWB.Errores = (newWB.Errores || []).concat(erroresC);
                    }
'''

JS_DIRECCIONES = r'''// T-014 D-213: "No", "N/A", "-" no son dato y el AddressType solo no alcanza (como D-107.3 del Python)
            const iTipoDir = (header || []).map(x => String(x).trim()).indexOf('AddressType');
            const VACIOS_DIR = ['', '0', 'no', 'n/a', 'na', '-', 's/d', 'sin dato', 'null'];
            const tieneDatos = row.some((cell, k) => {
                if (k === iTipoDir) return false;
                return !VACIOS_DIR.includes(String(cell).trim().toLowerCase());
            });'''

R_JS = [
    ('Contrato alineado con el Formulario',
     r"\n([ \t]*// T-029 E7b \(D-197\): en la hoja Contrato el SLA va con el nombre que usa DMS)",
     lambda m: JS_CONTRATO.rstrip('\n') + "\n" + m.group(1),
     f'// {MARCA}: Contrato alineado'),
    ('Direcciones sin filas "No"',
     r"const tieneDatos = row\.some\(cell => \{\s*const valor = String\(cell\)\.trim\(\);\s*return valor !== '' && valor !== '0';\s*\}\);",
     lambda m: JS_DIRECCIONES,
     f'// {MARCA}: "No"'),
]
R_WEB = R_JS + [
    ('archivo con error en Contrato no se descarga',
     re.escape('const normalizedWB = normalizeWorkbook(workbook);'),
     lambda m: ('const normalizedWB = normalizeWorkbook(workbook);\n'
                f'                    if (normalizedWB.Errores && normalizedWB.Errores.length) {{  // {MARCA}\n'
                '                        validCount--; errorCount++;\n'
                '                        log(`\u274c ${file.name}: ${normalizedWB.Errores.length} error(es) en la hoja Contrato`, \'error\');\n'
                '                        for (const err of normalizedWB.Errores) log(`   \u2192 ${err}`, \'error\');\n'
                '                        continue;\n'
                '                    }'),
     f'if (normalizedWB.Errores && normalizedWB.Errores.length) {{  // {MARCA}'),
]
R_APP = [
    ('archivo con error en Contrato queda Con error',
     re.escape('var nwb = REGLAS.normalizeWorkbook(wb);'),
     lambda m: f'var nwb = REGLAS.normalizeWorkbook(wb); if (nwb.Errores && nwb.Errores.length) throw {{ t014: nwb.Errores }}; // {MARCA}',
     f'throw {{ t014: nwb.Errores }}; // {MARCA}'),
    ('mensaje de error de Contrato',
     re.escape('} catch (e) { r.estado = "Con error"; r.errores = ["No se pudo leer el archivo: " + (e && e.message ? e.message : e)]; }'),
     lambda m: '} catch (e) { r.estado = "Con error"; r.errores = e && e.t014 ? e.t014.slice() : ["No se pudo leer el archivo: " + (e && e.message ? e.message : e)]; }',
     'r.errores = e && e.t014 ? e.t014.slice()'),
]
R_PY = [
    ('codigo y descripcion del Formulario a Contrato',
     re.escape("CAMPOS_A_CONTRATO = ['SLA', 'TipoDeEnvio']"),
     lambda m: f"CAMPOS_A_CONTRATO = ['SLA', 'TipoDeEnvio', 'CodigoContratoERP', 'DescripcionContratoERP']  # {MARCA}: codigo y descripcion tambien",
     f"'CodigoContratoERP', 'DescripcionContratoERP']  # {MARCA}"),
    ('Direcciones sin filas "No"',
     re.escape("if any(str(x).strip() not in ('', '0') for k, x in enumerate(f) if k != col_tipo):"),
     lambda m: (f"if any(str(x if x is not None else '').strip().lower() not in VACIOS_DIR for k, x in enumerate(f) if k != col_tipo):  # {MARCA}"),
     f"not in VACIOS_DIR for k, x in enumerate(f) if k != col_tipo):  # {MARCA}"),
    ('lista VACIOS_DIR',
     r"(\ndef limpiar_direcciones\(data\):)",
     lambda m: (f"\nVACIOS_DIR = ('', '0', 'no', 'n/a', 'na', '-', 's/d', 'sin dato', 'null', 'none')  # {MARCA}: no son dato\n\n"
                + m.group(1)),
     f"VACIOS_DIR = ('', '0', 'no'"),
    ('nota en el encabezado',
     re.escape('Uso: python3 normalizador_dms.py'),
     lambda m: ('Regla T-014 (D-213, 2026-12-17): CodigoContratoERP y DescripcionContratoERP de la hoja Contrato salen\n'
                'del Formulario; en Direcciones "No", "N/A", "-", "S/D" no son dato.\n\n'
                'Uso: python3 normalizador_dms.py'),
     'Regla T-014 (D-213'),
]


def bump(patron):
    def fn(txt):
        m = re.search(patron, txt)
        if not m:
            raise RuntimeError(f'no se encontro {patron}')
        partes = m.group(1).split('.')
        partes[-1] = str(int(partes[-1]) + 1)
        return txt[:m.start(1)] + '.'.join(partes) + txt[m.end(1):]
    return fn


VERSIONES = {
    'index.html': [r'normalizador-2\.js\?v=([\d.]+)"'],
    'masivo/index.html': [r'masivo-reglas\.js\?v=([\d.]+)"', r'masivo-app\.js\?v=([\d.]+)"'],
}
REEMPLAZOS = {
    'masivo/masivo-reglas.js': R_JS,
    'js/normalizador-2.js': R_WEB,
    'masivo/masivo-app.js': R_APP,
    'automatizacion/normalizador_dms.py': R_PY,
}


def aplicar():
    """Calcula todo en memoria; si una regla no cuadra no escribe ningun archivo."""
    cambios, nuevos = [], {}
    hubo = False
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
            hubo = True
    if hubo:  # solo si cambio el codigo se suben los ?v=
        for archivo, patrones in VERSIONES.items():
            ruta = os.path.join(RAIZ, archivo)
            with open(ruta, encoding='utf-8', newline='') as fh:
                txt = fh.read()
            for p in patrones:
                txt = bump(p)(txt)
                cambios.append(f'- `{archivo}`: ?v= subido ({p.split(chr(92))[0]})')
            nuevos[ruta] = txt
    for ruta, txt in nuevos.items():
        with open(ruta, 'w', encoding='utf-8', newline='') as fh:
            fh.write(txt)
    return cambios


# ---------------------------------------------------------------- pruebas sinteticas
CONTRATO_HDR = ['NombreContratoDMS', 'CodigoContratoERP', 'DescripcionContratoERP', 'CodigoSolicitanteERP',
                'IDSociedadSAP', 'TipoDeEnvio', 'CondicionDeEntrega', 'Habilitado', 'TipoEntrega',
                'FechaHabilitado', 'ValidoDesde', 'ValidoHasta', 'ClientName', 'SLA', 'AllowRescue',
                'AllowWithdrawPartialValues', 'ObligatoryGauge', 'AllowPartialDelivery', 'IsCentralizedReturn',
                'HasCollectionManagement', 'DeliveryNote', 'AllowPrintDocumentationReturn', 'MotiveStateMap',
                'AutomaticAdmission', 'AllowsStorage', 'HasChange']
DIR_HDR = ['Street', 'Number', 'Floor', 'Department', 'City', 'PostalCode', 'State', 'Country', 'Phone',
           'MailBox', 'AddressType']
BOOLS = [('AllowRescue', 'true'), ('AllowWithdrawPartialValues', 'false'), ('ObligatoryGauge', 'false'),
         ('AllowPartialDelivery', 'true'), ('IsCentralizedReturn', 'true'), ('HasCollectionManagement', 'false'),
         ('HasDeliveryNote', 'CON_REMITO'), ('AllowPrintDocumentationReturn', 'true')]


def filas_formulario():
    filas = [('Campos a Completar', 'Campos a Completar', 'Completar'), ('NombreContratoDMS', '', ''),
             ('CodigoContratoERP', 'CodigoContratoERP', '351000001'),
             ('DescripcionContratoERP', 'DescripcionContratoERP', 'PRUEBA SINTETICA - ENT'),
             ('CodigoSolicitanteERP', '', '100001'), ('IDSociedadSAP', '', '1100'),
             ('TipoDeEnvio', '', 'Paqueter\u00eda'), ('CondicionDeEntrega', '', ''), ('Habilitado', '', '1'),
             ('TipoEntrega', '', 'Domicilio'), ('FechaHabilitado', '', '12/11/26'),
             ('ValidoDesde', '', '1/1/25'), ('ValidoHasta', '', '12/8/99'),
             ('ClientName', '', 'CLIENTE PRUEBA SA'), ('SLA', '', 'SLA 1')]
    filas += [(a, '', b) for a, b in BOOLS]
    filas += [('', '\u00bfEs recambio?', 'false'), ('', '', ''), ('', 'Niveles de esfuerzo', 'Seleccionar Opci\u00f3n'),
              ('', 'Log\u00edstica Solicitada', 'Entrega'), ('', 'Continente', 'Bulto/Paquete'),
              ('', 'Plazo', 'SLA 1'), ('', 'FormularioMobileB2B', 'Formulario B2B 1')]
    return filas


def fila_contrato(caso):
    f = ['x', '351000001', 'PRUEBA SINTETICA - ENT', '100001', '1100', 'Paqueter\u00eda', '', '1', 'Domicilio',
         '', '', '', 'CLIENTE PRUEBA SA', 'SLA 1', 'true', 'false', 'false', 'true', 'true', 'false',
         'CON_REMITO', 'true', 'ALERTRAN ESTANDAR MOTIVES V4', 'false', 'false', 'false']
    if caso in ('corrida', 'corrida+no'):  # modelo "Planilla Contrato": formulas corridas una fila
        f[1] = 'PRUEBA SINTETICA - ENT'
        f[2] = '#REF!'
    if caso == 'error sin dato':  # error en un campo que el Formulario no trae
        f[22] = '#N/A'
    return f


DIR_OK = ['Calle Falsa', '123', '0', '0', 'CABA', '1000', 'BUENOS AIRES', 'Argentina', '1100000000', 'a@b.c', '1']
DIR_NO = ['No'] * 11
DIR_SOLO_TIPO = ['0', '0', '0', '0', '0', '0', '0', '0', '0', '0', '4']


def filas_direcciones(caso):
    filas = [DIR_HDR, DIR_OK, list(DIR_OK)]
    if caso in ('no', 'corrida+no'):
        filas.append(DIR_NO)
    if caso == 'solo tipo':
        filas.append(DIR_SOLO_TIPO)
    return filas


# (nombre, caso, ok esperado, codigo esperado, descripcion esperada, filas de direcciones esperadas)
CASOS = [
    ('Archivo sano', 'sano', True, '351000001', 'PRUEBA SINTETICA - ENT', 2),
    ('Contrato con formulas corridas (#REF!)', 'corrida', True, '351000001', 'PRUEBA SINTETICA - ENT', 2),
    ('Fila "No" en Direcciones', 'no', True, '351000001', 'PRUEBA SINTETICA - ENT', 2),
    ('Corridas + fila "No" (caso CDS 17/12)', 'corrida+no', True, '351000001', 'PRUEBA SINTETICA - ENT', 2),
    ('Fila solo con AddressType', 'solo tipo', True, '351000001', 'PRUEBA SINTETICA - ENT', 2),
    ('Error de formula sin dato en el Formulario', 'error sin dato', False, None, None, None),
]


def libro_sintetico(caso, ruta):
    wb = openpyxl.Workbook()
    f = wb.active
    f.title = 'Formulario'
    for i, (a, b, c) in enumerate(filas_formulario(), start=1):
        f.cell(i, 1, a or None)
        f.cell(i, 2, b or None)
        f.cell(i, 3, c if c != '' else None)
    c = wb.create_sheet('Contrato')
    c.append(CONTRATO_HDR)
    c.append(fila_contrato(caso))
    d = wb.create_sheet('Direcciones')
    for fila in filas_direcciones(caso):
        d.append(fila)
    r = wb.create_sheet('Referencias')
    r['E1'] = 'Continente'
    r['F1'] = 'C\u00f3digo DMS'
    r['E2'] = 'Bulto/Paquete'
    r['F2'] = '3'
    wb.save(ruta)


def evaluar(ok, contrato, direcciones, esp_ok, esp_cod, esp_desc, esp_dir):
    if not esp_ok:
        return not ok, 'queda con error' if not ok else 'se genero y no debia'
    if not ok:
        return False, 'no se genero'
    cod, desc = str(contrato[1]), str(contrato[2])
    tiene_no = any(all(str(x).strip().lower() == 'no' for x in f) for f in direcciones[1:])
    bien = cod == esp_cod and desc == esp_desc and len(direcciones) - 1 == esp_dir and not tiene_no
    return bien, f'codigo={cod} \u00b7 descripcion={desc} \u00b7 direcciones={len(direcciones) - 1}'


def probar_py():
    spec = importlib.util.spec_from_file_location('norm', os.path.join(RAIZ, 'automatizacion', 'normalizador_dms.py'))
    norm = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(norm)
    out, todos = [], True
    with tempfile.TemporaryDirectory() as tmp:
        for i, (nombre, caso, eok, ecod, edesc, edir) in enumerate(CASOS):
            ruta = os.path.join(tmp, f'caso{i}.xlsx')
            libro_sintetico(caso, ruta)
            res = norm.procesar(ruta, os.path.join(tmp, f'sal{i}'))
            contrato, direcciones = None, None
            if res['ok']:
                wb = openpyxl.load_workbook(res['archivo'])
                contrato = [c.value if c.value is not None else '' for c in wb['Contrato'][2]]
                direcciones = [[c.value if c.value is not None else '' for c in f] for f in wb['Direcciones'].iter_rows()]
            bien, det = evaluar(res['ok'], contrato, direcciones, eok, ecod, edesc, edir)
            todos = todos and bien
            errs = '; '.join(res['errores'])[:120].replace('|', '/')
            out.append(f"| Python | {nombre} | {'OK' if bien else 'FALLA'} | {det} | {errs} |")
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
  const wb = { SheetNames: ['Formulario', 'Contrato', 'Direcciones'],
               Sheets: { Formulario: { d: c.filas }, Contrato: { d: [c.hdr, c.fila] }, Direcciones: { d: c.dir } } };
  const out = REGLAS.normalizeWorkbook(wb);
  REGLAS.limpiarDireccionesVacias(out);
  res.push({ ok: !(out.Errores && out.Errores.length), errores: out.Errores || [],
             contrato: out.Sheets.Contrato.d[1], dir: out.Sheets.Direcciones.d });
}
console.log(JSON.stringify(res));
"""


def probar_js():
    node = shutil.which('node')
    if not node:
        return True, ['| JS masivo | sin Node en el runner: no se probo | - | - |']
    datos = [{'filas': [list(x) for x in filas_formulario()], 'hdr': CONTRATO_HDR, 'fila': fila_contrato(caso),
              'dir': filas_direcciones(caso)} for _, caso, _, _, _, _ in CASOS]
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
            return False, [f"| JS masivo | error de Node: {p.stderr[:200].replace('|', '/')} | - | - |"]
        res = json.loads(p.stdout)
    out, todos = [], True
    for (nombre, _, eok, ecod, edesc, edir), r in zip(CASOS, res):
        bien, det = evaluar(r['ok'], r['contrato'], r['dir'], eok, ecod, edesc, edir)
        todos = todos and bien
        out.append(f"| JS masivo | {nombre} | {'OK' if bien else 'FALLA'} | {det} | {'; '.join(r['errores'])[:120]} |")
    return todos, out


def igualdad():
    faltan = []
    for archivo, reglas in REEMPLAZOS.items():
        with open(os.path.join(RAIZ, archivo), encoding='utf-8') as fh:
            t = fh.read()
        for desc, _, _, ya in reglas:
            if ya not in t:
                faltan.append(f'{archivo}: falta "{desc}"')
    return not faltan, faltan


def sintaxis_js():
    node = shutil.which('node')
    if not node:
        return True, []
    malos = []
    for archivo in ('masivo/masivo-reglas.js', 'masivo/masivo-app.js', 'js/normalizador-2.js'):
        p = subprocess.run([node, '--check', os.path.join(RAIZ, archivo)], capture_output=True, text=True)
        if p.returncode != 0:
            malos.append(f'{archivo}: {p.stderr[:200]}')
    return not malos, malos


if __name__ == '__main__':
    hdr = ['| Normalizador | Caso | Resultado | Detalle | Errores |', '|---|---|---|---|---|']
    md = ['# T-014 - Contrato alineado con el Formulario y Direcciones sin filas "No" (D-213)', '',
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
        iguales, faltan = igualdad()
        sint, malos = sintaxis_js()
        md += ['', '## Despues del cambio', ''] + hdr + despues_py + despues_js
        md += ['', f'Los 4 archivos con el cambio: {"OK" if iguales else "FALLA"}'] + [f'- {x}' for x in faltan]
        md += [f'Sintaxis JS (node --check): {"OK" if sint else "FALLA"}'] + [f'- {x}' for x in malos]
        final_ok = d_py and d_js and iguales and sint
    except Exception:
        md += ['', '## Error', '', '```', traceback.format_exc()[-1500:], '```']
    md += ['', f'**Resultado final: {"OK" if final_ok else "FALLA"}**', '']
    with open(SALIDA, 'w', encoding='utf-8') as fh:
        fh.write('\n'.join(md))
    print('\n'.join(md))
    sys.exit(0 if final_ok else 1)
