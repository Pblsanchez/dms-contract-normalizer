# T-029 E7b - SLA con el nombre de DMS en la hoja Contrato (D-197)

Corrida: 2026-12-11T17:02:18.381448Z

## Antes del cambio

| Normalizador | Caso | Resultado | SLA esperado en Contrato | SLA obtenido | Errores |
|---|---|---|---|---|---|
| Python | SLA 1 Estandar | FALLA | SLA 1 | SLA 1 Estandar |  |
| Python | SLA 2 Acordado | FALLA | SLA 2 | SLA 2 Acordado |  |
| Python | SLA 3 Urgente | FALLA | SLA 3 | SLA 3 Urgente |  |
| Python | sla 1 estándar (variante) | FALLA | SLA 1 | SLA 1 Estandar |  |
| Python | SLA 4 - Logistica Asegurada V2 (igual) | OK | SLA 4 - Logistica Asegurada V2 | SLA 4 - Logistica Asegurada V2 |  |
| Python | SLA IRREGULARES (igual) | OK | SLA IRREGULARES | SLA IRREGULARES |  |
| Python | SLA SMALLER (igual) | OK | SLA SMALLER | SLA SMALLER |  |
| Python | SLA 1 (modelo viejo) | OK | SLA 1 | SLA 1 |  |
| Python | Pallet con SLA 1 Estandar | OK | SLA PALLETS | SLA PALLETS |  |
| JS masivo | SLA 1 Estandar | FALLA | SLA 1 | SLA 1 Estandar | |
| JS masivo | SLA 2 Acordado | FALLA | SLA 2 | SLA 2 Acordado | |
| JS masivo | SLA 3 Urgente | FALLA | SLA 3 | SLA 3 Urgente | |
| JS masivo | sla 1 estándar (variante) | FALLA | SLA 1 | sla 1 estándar | |
| JS masivo | SLA 4 - Logistica Asegurada V2 (igual) | OK | SLA 4 - Logistica Asegurada V2 | SLA 4 - Logistica Asegurada V2 | |
| JS masivo | SLA IRREGULARES (igual) | OK | SLA IRREGULARES | SLA IRREGULARES | |
| JS masivo | SLA SMALLER (igual) | OK | SLA SMALLER | SLA SMALLER | |
| JS masivo | SLA 1 (modelo viejo) | OK | SLA 1 | SLA 1 | |
| JS masivo | Pallet con SLA 1 Estandar | FALLA | SLA 1 | SLA 1 Estandar | |

## Cambios

- `automatizacion/normalizador_dms.py`: aplicado (diccionario SLA_A_DMS)
- `automatizacion/normalizador_dms.py`: aplicado (SLA con nombre de DMS al copiar a Contrato)
- `automatizacion/normalizador_dms.py`: aplicado (nota en el encabezado)
- `js/normalizador-2.js`: aplicado (SLA con nombre de DMS en normalizeWorkbook)
- `masivo/masivo-reglas.js`: aplicado (SLA con nombre de DMS en normalizeWorkbook)
- `index.html`: aplicado (?v= de normalizador-2.js)
- `masivo/index.html`: aplicado (?v= de masivo-reglas.js)

## Despues del cambio

| Normalizador | Caso | Resultado | SLA esperado en Contrato | SLA obtenido | Errores |
|---|---|---|---|---|---|
| Python | SLA 1 Estandar | OK | SLA 1 | SLA 1 |  |
| Python | SLA 2 Acordado | OK | SLA 2 | SLA 2 |  |
| Python | SLA 3 Urgente | OK | SLA 3 | SLA 3 |  |
| Python | sla 1 estándar (variante) | OK | SLA 1 | SLA 1 |  |
| Python | SLA 4 - Logistica Asegurada V2 (igual) | OK | SLA 4 - Logistica Asegurada V2 | SLA 4 - Logistica Asegurada V2 |  |
| Python | SLA IRREGULARES (igual) | OK | SLA IRREGULARES | SLA IRREGULARES |  |
| Python | SLA SMALLER (igual) | OK | SLA SMALLER | SLA SMALLER |  |
| Python | SLA 1 (modelo viejo) | OK | SLA 1 | SLA 1 |  |
| Python | Pallet con SLA 1 Estandar | OK | SLA PALLETS | SLA PALLETS |  |
| JS masivo | SLA 1 Estandar | OK | SLA 1 | SLA 1 | |
| JS masivo | SLA 2 Acordado | OK | SLA 2 | SLA 2 | |
| JS masivo | SLA 3 Urgente | OK | SLA 3 | SLA 3 | |
| JS masivo | sla 1 estándar (variante) | OK | SLA 1 | SLA 1 | |
| JS masivo | SLA 4 - Logistica Asegurada V2 (igual) | OK | SLA 4 - Logistica Asegurada V2 | SLA 4 - Logistica Asegurada V2 | |
| JS masivo | SLA IRREGULARES (igual) | OK | SLA IRREGULARES | SLA IRREGULARES | |
| JS masivo | SLA SMALLER (igual) | OK | SLA SMALLER | SLA SMALLER | |
| JS masivo | SLA 1 (modelo viejo) | OK | SLA 1 | SLA 1 | |
| JS masivo | Pallet con SLA 1 Estandar | OK | SLA 1 | SLA 1 | |

Web (normalizador-2.js) con el mismo bloque que masivo: OK

**Resultado final: OK**
