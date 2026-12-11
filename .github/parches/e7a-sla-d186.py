"""T-029 E7a (2026-12-11): SLA del modelo V10 (D-186) en el normalizador.

El modelo V10 trae en la fila 15 (SLA) las 8 opciones de D-186: SLA 1 Estandar, SLA 2 Acordado,
SLA 3 Urgente, SLA 4 - Logistica Asegurada V2, SLA BIGGER, SLA IRREGULARES, SLA PALLETS y SLA SMALLER.
El normalizador solo aceptaba SLA 1, SLA 2, SLA 3, SLA 4 - Logistica Asegurada V2, SLA PALLETS y
SLA BIGGER: el primer Excel del modelo nuevo (11/12) se rechazo con "SLA 1 Estandar no es valido".

Cambio (en el Python, en js/normalizador-2.js y en masivo/masivo-reglas.js, D-147):
  - se aceptan los 8 SLA de D-186 y se siguen aceptando SLA 1 / 2 / 3 (Excel del modelo viejo);
  - variantes de escritura (minusculas, tilde, guion) se llevan al nombre exacto de D-186;
  - los mensajes de error del SLA y del Plazo listan los 8 nombres de D-186;
  - js/normalizador-1.js: textos de ayuda de la plantilla; se suben los ?v= de los index.html.
Damian toma solo el codigo numerico del SLA (Pablo, 11/12): el texto que viaja en Contrato.SLA no le
genera problema.

Lo corre .github/workflows/parches.yml: prueba antes, aplica (idempotente), prueba despues y deja
.github/parches/resultado-e7a.md. Sin datos reales (D-003).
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
SALIDA = os.path.join(RAIZ, '.github', 'parches', 'resultado-e7a.md')

D186 = ['SLA 1 Estandar', 'SLA 2 Acordado', 'SLA 3 Urgente', 'SLA 4 - Logistica Asegurada V2',
        'SLA BIGGER', 'SLA IRREGULARES', 'SLA PALLETS', 'SLA SMALLER']
VIEJOS = ['SLA 1', 'SLA 2', 'SLA 3']
VARIANTES = [
    ('sla 1 estandar', 'SLA 1 Estandar'), ('sla 1 est\u00e1ndar', 'SLA 1 Estandar'),
    ('sla 1 - estandar', 'SLA 1 Estandar'), ('sla 1 - est\u00e1ndar', 'SLA 1 Estandar'),
    ('sla1 estandar', 'SLA 1 Estandar'),
    ('sla 2 acordado', 'SLA 2 Acordado'), ('sla 2 - acordado', 'SLA 2 Acordado'),
    ('sla2 acordado', 'SLA 2 Acordado'),
    ('sla 3 urgente', 'SLA 3 Urgente'), ('sla 3 - urgente', 'SLA 3 Urgente'),
    ('sla3 urgente', 'SLA 3 Urgente'),
    ('sla irregulares', 'SLA IRREGULARES'), ('sla irregular', 'SLA IRREGULARES'),
    ('slairregulares', 'SLA IRREGULARES'),
    ('sla smaller', 'SLA SMALLER'), ('sla small', 'SLA SMALLER'), ('slasmaller', 'SLA SMALLER'),
]


def esc_py(s):
    """Literal de Python con escapes \\uXXXX (asi esta escrito normalizador_dms.py)."""
    return "'" + ''.join(c if ord(c) < 128 else '\\u%04x' % ord(c) for c in s) + "'"


def lista_py(xs):
    return '[' + ', '.join(esc_py(x) for x in xs) + ']'


def lista_js(xs):
    return '[' + ', '.join("'" + x + "'" for x in xs) + ']'


DIC_PY = ', '.join(f'{esc_py(k)}: {esc_py(v)}' for k, v in VARIANTES)
DIC_JS = ', '.join(f"'{k}': '{v}'" for k, v in VARIANTES)
MARCA = 'T-029 E7a'

# Cada regla: (descripcion, patron regex, reemplazo (texto o funcion), texto que prueba que ya esta aplicado)
R_PY = [
    ('SLAS_VALIDOS con D-186',
     re.escape("SLAS_VALIDOS = ['SLA 1', 'SLA 2', 'SLA 3', 'SLA 4 - Logistica Asegurada V2', 'SLA PALLETS', 'SLA BIGGER']"),
     f"SLAS_D186 = {lista_py(D186)}  # D-186 (modelo V10, fila 15)\n"
     f"SLAS_VALIDOS = SLAS_D186 + {lista_py(VIEJOS)}  # {MARCA}: se siguen aceptando los del modelo viejo",
     'SLAS_VALIDOS = SLAS_D186 +'),
    ('variantes de escritura del SLA',
     r"'slabigger': 'SLA BIGGER'\}",
     f"'slabigger': 'SLA BIGGER',\n        # {MARCA}: variantes de los nombres de D-186\n        {DIC_PY}}}",
     f'# {MARCA}: variantes de los nombres de D-186'),
    ('mensaje de error del SLA',
     re.escape("                elif campo == 'SLA':\n                    vv = SLAS_VALIDOS\n"),
     "                elif campo == 'SLA':\n                    vv = SLAS_D186\n",
     "elif campo == 'SLA':\n                    vv = SLAS_D186\n"),
    ('mensaje de error del Plazo',
     re.escape(r"vv = ['SLA 1 - Est\u00e1ndar B2B', 'SLA 2 - Acordado con cliente', 'SLA 3 - Urgente']"),
     f"vv = SLAS_D186  # {MARCA}: en el V10 el Plazo es =C15 (el mismo SLA)",
     f"vv = SLAS_D186  # {MARCA}"),
    ('nota en el encabezado',
     re.escape('Uso: python3 normalizador_dms.py'),
     'Regla E7a de T-029 (2026-12-11): SLA con los 8 nombres de D-186 (modelo V10) mas SLA 1/2/3 del modelo viejo;\n'
     'variantes de escritura -> nombre exacto; los errores de SLA y Plazo listan los de D-186.\n\n'
     'Uso: python3 normalizador_dms.py',
     'Regla E7a de T-029'),
]

R_JS = [  # js/normalizador-2.js y masivo/masivo-reglas.js (misma logica, distinta sangria)
    ('slasValidos con D-186',
     r"const slasValidos = \[\s*'SLA 1',\s*'SLA 2',\s*'SLA 3',\s*'SLA 4 - Logistica Asegurada V2',\s*'SLA PALLETS',\s*'SLA BIGGER'\s*\];",
     f"const slasValidos = {lista_js(D186 + VIEJOS)}; // {MARCA}: D-186 + los del modelo viejo",
     f"// {MARCA}: D-186 + los del modelo viejo"),
    ('mensaje de error del SLA',
     r"valoresValidos = \[\s*'SLA 1',\s*'SLA 2',\s*'SLA 3',\s*'SLA 4 - Logistica Asegurada V2',\s*'SLA PALLETS',\s*'SLA BIGGER'\s*\];",
     f"valoresValidos = {lista_js(D186)}; // {MARCA}: D-186",
     f"; // {MARCA}: D-186\n"),
    ('mensaje de error del Plazo',
     "valoresValidos = \\[\\s*'SLA 1 - Est\u00e1ndar B2B',\\s*'SLA 2 - Acordado con cliente',\\s*'SLA 3 - Urgente'\\s*\\];",
     f"valoresValidos = {lista_js(D186)}; // {MARCA}: en el V10 el Plazo es =C15 (el mismo SLA)",
     f"// {MARCA}: en el V10 el Plazo es =C15"),
    ('variantes de escritura del SLA',
     r"'slabigger': 'SLA BIGGER'(\s*)\}",
     lambda m: f"'slabigger': 'SLA BIGGER', // {MARCA}: variantes de D-186\n                {DIC_JS}{m.group(1)}}}",
     f"// {MARCA}: variantes de D-186"),
]

AYUDA_SLA = "'" + ', '.join(D186) + "'"
R_JS1 = [
    ('ayuda del SLA en la plantilla',
     re.escape("'SLA 1, SLA 2, SLA 3, SLA 4 - Logistica Asegurada V2, SLA PALLETS, SLA BIGGER'"),
     AYUDA_SLA, AYUDA_SLA),
    ('ayuda del Plazo en la plantilla',
     re.escape("'SLA 1 - Est\u00e1ndar B2B, SLA 2 - Acordado con cliente, SLA 3 - Urgente, SLA 4 - Logistica Asegurada V2, SLA PALLETS, SLA BIGGER'"),
     "'Sale del SLA (D-186): SLA 1 \u2192 1, SLA 2 \u2192 2, SLA 3 y SLA 4 \u2192 3, el resto \u2192 2'",
     "'Sale del SLA (D-186)"),
]

R_HTML = [
    ('?v= de normalizador-1.js', re.escape('js/normalizador-1.js?v=2.2"'), 'js/normalizador-1.js?v=2.3"',
     'js/normalizador-1.js?v=2.3"'),
    ('?v= de normalizador-2.js', re.escape('js/normalizador-2.js?v=2.3"'), 'js/normalizador-2.js?v=2.4"',
     'js/normalizador-2.js?v=2.4"'),
]
R_HTML_MASIVO = [
    ('?v= de masivo-reglas.js', re.escape('masivo-reglas.js?v=1.2"'), 'masivo-reglas.js?v=1.3"',
     'masivo-reglas.js?v=1.3"'),
]

REEMPLAZOS = {
    'automatizacion/normalizador_dms.py': R_PY,
    'js/normalizador-2.js': R_JS,
    'masivo/masivo-reglas.js': R_JS,
    'js/normalizador-1.js': R_JS1,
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
        for desc, patron, repl, ya in reglas:
            n = len(re.findall(patron, txt))
            if ya in txt:
                cambios.append(f'- `{archivo}`: ya estaba aplicado ({desc})')
            elif n == 1:
                fn = repl if callable(repl) else (lambda m, r=repl: r)
                txt = re.sub(patron, fn, txt)
                cambios.append(f'- `{archivo}`: aplicado ({desc})')
            else:
                raise RuntimeError(f'{archivo}: "{desc}" aparece {n} veces; no se toca nada')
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
    """Formulario con la estructura del modelo V10 y datos inventados (Plazo = SLA, como C29 = C15)."""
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
    c.append(['x', '351000001', 'PRUEBA SINTETICA', '100001', '1100', 'Paqueter\u00eda', '', '1', 'Domicilio',
              '', '', '', 'CLIENTE PRUEBA SA', sla, 'true', 'false', 'false', 'true', 'true', 'false',
              'CON_REMITO', 'true', 'ALERTRAN ESTANDAR MOTIVES V4', 'false', 'false', 'false'])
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


# (nombre, continente, SLA en el Excel, ok esperado, SLA esperado o texto esperado en el error)
CASOS = [
    ('SLA 1 Estandar', 'Bulto/Paquete', 'SLA 1 Estandar', True, 'SLA 1 Estandar'),
    ('SLA 2 Acordado', 'Bulto/Paquete', 'SLA 2 Acordado', True, 'SLA 2 Acordado'),
    ('SLA 3 Urgente', 'Bulto/Paquete', 'SLA 3 Urgente', True, 'SLA 3 Urgente'),
    ('SLA IRREGULARES', 'Bulto/Paquete', 'SLA IRREGULARES', True, 'SLA IRREGULARES'),
    ('SLA SMALLER', 'Bulto/Paquete', 'SLA SMALLER', True, 'SLA SMALLER'),
    ('sla 1 est\u00e1ndar (variante)', 'Bulto/Paquete', 'sla 1 est\u00e1ndar', True, 'SLA 1 Estandar'),
    ('SLA 1 (modelo viejo)', 'Bulto/Paquete', 'SLA 1', True, 'SLA 1'),
    ('Pallet con SLA 1 Estandar (regla Continente)', 'Pallet', 'SLA 1 Estandar', True, 'SLA PALLETS'),
    ('SLA 9 (invalido, el error lista D-186)', 'Bulto/Paquete', 'SLA 9', False, 'SLA SMALLER'),
]

# Limitacion previa de la web/masivo (pendiente de E3, no de este parche): lee el nombre del campo solo de la
# columna A, y en el V10 "Continente" esta en la B, asi que la regla Continente -> SLA no corre ahi.
JS_DISTINTO = {'Pallet con SLA 1 Estandar (regla Continente)': 'SLA 1 Estandar'}


def evaluar(ok_esp, esperado, ok, sla, errs):
    if ok_esp:
        return ok and sla == esperado
    return (not ok) and esperado in errs and 'SLA 1 Estandar' in errs


def probar_py():
    spec = importlib.util.spec_from_file_location('norm', os.path.join(RAIZ, 'automatizacion', 'normalizador_dms.py'))
    norm = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(norm)
    out, todos = [], True
    with tempfile.TemporaryDirectory() as tmp:
        for i, (nombre, cont, sla, ok_esp, esperado) in enumerate(CASOS):
            ruta = os.path.join(tmp, f'caso{i}.xlsx')
            libro_sintetico(cont, sla, ruta)
            res = norm.procesar(ruta, os.path.join(tmp, f'sal{i}'))
            sla_final = None
            if res['ok']:
                ws = openpyxl.load_workbook(res['archivo'])['Contrato']
                hdr = [x.value for x in ws[1]]
                sla_final = ws.cell(2, hdr.index('SLA') + 1).value
            errs = '; '.join(res['errores'])
            ok = evaluar(ok_esp, esperado, res['ok'], sla_final, errs)
            todos = todos and ok
            out.append(f"| Python | {nombre} | {'OK' if ok else 'FALLA'} | {res['ok']} | {sla_final} | "
                       f"{errs[:180].replace('|', '/')} |")
    return todos, out


HARNESS_JS = r"""
const fs = require('fs');
const casos = JSON.parse(fs.readFileSync(process.argv[3], 'utf8'));
global.XLSX = { utils: {
  sheet_to_json: (s) => s.d.map(r => r.slice()),
  aoa_to_sheet: (d) => ({ d: d.map(r => r.slice()) }) } };
const REGLAS = require(process.argv[2]);
const res = [];
for (const c of casos) {
  const wb = { Sheets: { Formulario: { d: c.filas }, Referencias: { d: c.refs } } };
  const v = REGLAS.validateFormulario(wb, 'x.xlsx');
  const f = wb.Sheets.Formulario.d;
  res.push({ ok: !v.hasErrors, errores: v.errors, sla: String(f[14][2]) });
}
console.log(JSON.stringify(res));
"""


def probar_js():
    node = shutil.which('node')
    if not node:
        return True, ['| JS masivo | sin Node en el runner: no se probo | - | - | - | - |']
    refs = [['', '', '', '', 'Continente', 'C\u00f3digo DMS']] + [
        ['', '', '', '', n, cod] for n, cod in [('Bulto/Paquete', '3'), ('Pallet', '4'), ('Bultos Bigger', '10'),
                                               ('Pallets irregulares', '12')]]
    datos = [{'filas': [list(x) for x in filas_formulario(cont, sla)], 'refs': refs}
             for _, cont, sla, _, _ in CASOS]
    out, todos = [], True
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
            return False, [f"| JS masivo | error al correr Node: {p.stderr[:200].replace('|', '/')} | - | - | - | - |"]
        res = json.loads(p.stdout)
    for (nombre, _, _, ok_esp, esperado), r in zip(CASOS, res):
        errs = '; '.join(r['errores'])
        esperado = JS_DISTINTO.get(nombre, esperado)
        ok = evaluar(ok_esp, esperado, r['ok'], r['sla'], errs)
        todos = todos and ok
        out.append(f"| JS masivo | {nombre} | {'OK' if ok else 'FALLA'} | {r['ok']} | {r['sla']} | "
                   f"{errs[:180].replace('|', '/')} |")
    return todos, out


def igualdad_js():
    """normalizador-2.js es copia textual de masivo-reglas.js: las reglas nuevas tienen que estar en los dos."""
    faltan = []
    for archivo in ('js/normalizador-2.js', 'masivo/masivo-reglas.js'):
        with open(os.path.join(RAIZ, archivo), encoding='utf-8') as fh:
            t = fh.read()
        for _, _, _, ya in R_JS:
            if ya not in t:
                faltan.append(f'{archivo}: falta "{ya.strip()}"')
    return not faltan, faltan


if __name__ == '__main__':
    hdr = ['| Normalizador | Caso | Resultado | ok | SLA final | Errores |', '|---|---|---|---|---|---|']
    md = ['# T-029 E7a - SLA del modelo V10 (D-186) en el normalizador', '',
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
        md += ['', f'Web (normalizador-2.js) con las mismas reglas que masivo: {"OK" if iguales else "FALLA"}']
        md += [f'- {x}' for x in faltan]
        final_ok = d_py and d_js and iguales
    except Exception:
        md += ['', '## Error', '', '```', traceback.format_exc()[-1500:], '```']
    md += ['', f'**Resultado final: {"OK" if final_ok else "FALLA"}**', '']
    with open(SALIDA, 'w', encoding='utf-8') as fh:
        fh.write('\n'.join(md))
    print('\n'.join(md))
    sys.exit(0 if final_ok else 1)
