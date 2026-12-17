# T-014 - Contrato alineado con el Formulario y Direcciones sin filas "No" (D-213)

Corrida: 2026-12-17T17:37:29.499890Z

## Antes del cambio

| Normalizador | Caso | Resultado | Detalle | Errores |
|---|---|---|---|---|
| Python | Archivo sano | OK | codigo=351000001 · descripcion=PRUEBA SINTETICA - ENT · direcciones=2 |  |
| Python | Contrato con formulas corridas (#REF!) | FALLA | no se genero | La hoja "Contrato" tiene errores de fórmula de Excel (#¡REF!, #N/A, ...) |
| Python | Fila "No" en Direcciones | FALLA | codigo=351000001 · descripcion=PRUEBA SINTETICA - ENT · direcciones=3 |  |
| Python | Corridas + fila "No" (caso CDS 17/12) | FALLA | no se genero | La hoja "Contrato" tiene errores de fórmula de Excel (#¡REF!, #N/A, ...) |
| Python | Fila solo con AddressType | OK | codigo=351000001 · descripcion=PRUEBA SINTETICA - ENT · direcciones=2 |  |
| Python | Error de formula sin dato en el Formulario | OK | queda con error | La hoja "Contrato" tiene errores de fórmula de Excel (#¡REF!, #N/A, ...) |
| JS masivo | Archivo sano | OK | codigo=351000001 · descripcion=PRUEBA SINTETICA - ENT · direcciones=2 |  |
| JS masivo | Contrato con formulas corridas (#REF!) | FALLA | codigo=PRUEBA SINTETICA - ENT · descripcion=#REF! · direcciones=2 |  |
| JS masivo | Fila "No" en Direcciones | FALLA | codigo=351000001 · descripcion=PRUEBA SINTETICA - ENT · direcciones=3 |  |
| JS masivo | Corridas + fila "No" (caso CDS 17/12) | FALLA | codigo=PRUEBA SINTETICA - ENT · descripcion=#REF! · direcciones=3 |  |
| JS masivo | Fila solo con AddressType | FALLA | codigo=351000001 · descripcion=PRUEBA SINTETICA - ENT · direcciones=3 |  |
| JS masivo | Error de formula sin dato en el Formulario | FALLA | se genero y no debia |  |

## Cambios

- `masivo/masivo-reglas.js`: aplicado (Contrato alineado con el Formulario)
- `masivo/masivo-reglas.js`: aplicado (Direcciones sin filas "No")
- `js/normalizador-2.js`: aplicado (Contrato alineado con el Formulario)
- `js/normalizador-2.js`: aplicado (Direcciones sin filas "No")
- `js/normalizador-2.js`: aplicado (archivo con error en Contrato no se descarga)
- `masivo/masivo-app.js`: aplicado (archivo con error en Contrato queda Con error)
- `masivo/masivo-app.js`: aplicado (mensaje de error de Contrato)
- `automatizacion/normalizador_dms.py`: aplicado (codigo y descripcion del Formulario a Contrato)
- `automatizacion/normalizador_dms.py`: aplicado (Direcciones sin filas "No")
- `automatizacion/normalizador_dms.py`: aplicado (lista VACIOS_DIR)
- `automatizacion/normalizador_dms.py`: aplicado (nota en el encabezado)
- `index.html`: ?v= subido (normalizador-2)
- `masivo/index.html`: ?v= subido (masivo-reglas)
- `masivo/index.html`: ?v= subido (masivo-app)

## Despues del cambio

| Normalizador | Caso | Resultado | Detalle | Errores |
|---|---|---|---|---|
| Python | Archivo sano | OK | codigo=351000001 · descripcion=PRUEBA SINTETICA - ENT · direcciones=2 |  |
| Python | Contrato con formulas corridas (#REF!) | OK | codigo=351000001 · descripcion=PRUEBA SINTETICA - ENT · direcciones=2 |  |
| Python | Fila "No" en Direcciones | OK | codigo=351000001 · descripcion=PRUEBA SINTETICA - ENT · direcciones=2 |  |
| Python | Corridas + fila "No" (caso CDS 17/12) | OK | codigo=351000001 · descripcion=PRUEBA SINTETICA - ENT · direcciones=2 |  |
| Python | Fila solo con AddressType | OK | codigo=351000001 · descripcion=PRUEBA SINTETICA - ENT · direcciones=2 |  |
| Python | Error de formula sin dato en el Formulario | OK | queda con error | La hoja "Contrato" tiene errores de fórmula de Excel (#¡REF!, #N/A, ...) |
| JS masivo | Archivo sano | OK | codigo=351000001 · descripcion=PRUEBA SINTETICA - ENT · direcciones=2 |  |
| JS masivo | Contrato con formulas corridas (#REF!) | OK | codigo=351000001 · descripcion=PRUEBA SINTETICA - ENT · direcciones=2 |  |
| JS masivo | Fila "No" en Direcciones | OK | codigo=351000001 · descripcion=PRUEBA SINTETICA - ENT · direcciones=2 |  |
| JS masivo | Corridas + fila "No" (caso CDS 17/12) | OK | codigo=351000001 · descripcion=PRUEBA SINTETICA - ENT · direcciones=2 |  |
| JS masivo | Fila solo con AddressType | OK | codigo=351000001 · descripcion=PRUEBA SINTETICA - ENT · direcciones=2 |  |
| JS masivo | Error de formula sin dato en el Formulario | OK | queda con error | La hoja "Contrato" tiene un error de fórmula en MotiveStateMap y el Formulario no trae el dato |

Los 4 archivos con el cambio: OK
Sintaxis JS (node --check): OK

**Resultado final: OK**
