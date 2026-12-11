# T-029 E7a - SLA del modelo V10 (D-186) en el normalizador

Corrida: 2026-12-11T16:17:51.867268Z

## Antes del cambio

| Normalizador | Caso | Resultado | ok | SLA final | Errores |
|---|---|---|---|---|---|
| Python | SLA 1 Estandar | FALLA | False | None | Campo "SLA" = "SLA 1 Estandar" no es válido. Valores válidos: SLA 1, SLA 2, SLA 3, SLA 4 - Logistica Asegurada V2, SLA PALLETS, SLA BIGGER |
| Python | SLA 2 Acordado | FALLA | False | None | Campo "SLA" = "SLA 2 Acordado" no es válido. Valores válidos: SLA 1, SLA 2, SLA 3, SLA 4 - Logistica Asegurada V2, SLA PALLETS, SLA BIGGER |
| Python | SLA 3 Urgente | FALLA | False | None | Campo "SLA" = "SLA 3 Urgente" no es válido. Valores válidos: SLA 1, SLA 2, SLA 3, SLA 4 - Logistica Asegurada V2, SLA PALLETS, SLA BIGGER |
| Python | SLA IRREGULARES | FALLA | False | None | Campo "SLA" = "SLA IRREGULARES" no es válido. Valores válidos: SLA 1, SLA 2, SLA 3, SLA 4 - Logistica Asegurada V2, SLA PALLETS, SLA BIGGER |
| Python | SLA SMALLER | FALLA | False | None | Campo "SLA" = "SLA SMALLER" no es válido. Valores válidos: SLA 1, SLA 2, SLA 3, SLA 4 - Logistica Asegurada V2, SLA PALLETS, SLA BIGGER |
| Python | sla 1 estándar (variante) | FALLA | False | None | Campo "SLA" = "sla 1 estándar" no es válido. Valores válidos: SLA 1, SLA 2, SLA 3, SLA 4 - Logistica Asegurada V2, SLA PALLETS, SLA BIGGER |
| Python | SLA 1 (modelo viejo) | OK | True | SLA 1 |  |
| Python | Pallet con SLA 1 Estandar (regla Continente) | FALLA | False | None | Campo "SLA" = "SLA 1 Estandar" no es válido. Valores válidos: SLA 1, SLA 2, SLA 3, SLA 4 - Logistica Asegurada V2, SLA PALLETS, SLA BIGGER |
| Python | SLA 9 (invalido, el error lista D-186) | FALLA | False | None | Campo "SLA" = "SLA 9" no es válido. Valores válidos: SLA 1, SLA 2, SLA 3, SLA 4 - Logistica Asegurada V2, SLA PALLETS, SLA BIGGER |
| JS masivo | SLA 1 Estandar | FALLA | False | SLA 1 Estandar | Campo "SLA" = "SLA 1 Estandar" no es válido. Valores válidos: SLA 1, SLA 2, SLA 3, SLA 4 - Logistica Asegurada V2, SLA PALLETS, SLA BIGGER |
| JS masivo | SLA 2 Acordado | FALLA | False | SLA 2 Acordado | Campo "SLA" = "SLA 2 Acordado" no es válido. Valores válidos: SLA 1, SLA 2, SLA 3, SLA 4 - Logistica Asegurada V2, SLA PALLETS, SLA BIGGER |
| JS masivo | SLA 3 Urgente | FALLA | False | SLA 3 Urgente | Campo "SLA" = "SLA 3 Urgente" no es válido. Valores válidos: SLA 1, SLA 2, SLA 3, SLA 4 - Logistica Asegurada V2, SLA PALLETS, SLA BIGGER |
| JS masivo | SLA IRREGULARES | FALLA | False | SLA IRREGULARES | Campo "SLA" = "SLA IRREGULARES" no es válido. Valores válidos: SLA 1, SLA 2, SLA 3, SLA 4 - Logistica Asegurada V2, SLA PALLETS, SLA BIGGER |
| JS masivo | SLA SMALLER | FALLA | False | SLA SMALLER | Campo "SLA" = "SLA SMALLER" no es válido. Valores válidos: SLA 1, SLA 2, SLA 3, SLA 4 - Logistica Asegurada V2, SLA PALLETS, SLA BIGGER |
| JS masivo | sla 1 estándar (variante) | FALLA | False | sla 1 estándar | Campo "SLA" = "sla 1 estándar" no es válido. Valores válidos: SLA 1, SLA 2, SLA 3, SLA 4 - Logistica Asegurada V2, SLA PALLETS, SLA BIGGER |
| JS masivo | SLA 1 (modelo viejo) | OK | True | SLA 1 |  |
| JS masivo | Pallet con SLA 1 Estandar (regla Continente) | FALLA | False | SLA 1 Estandar | Campo "SLA" = "SLA 1 Estandar" no es válido. Valores válidos: SLA 1, SLA 2, SLA 3, SLA 4 - Logistica Asegurada V2, SLA PALLETS, SLA BIGGER |
| JS masivo | SLA 9 (invalido, el error lista D-186) | FALLA | False | SLA 9 | Campo "SLA" = "SLA 9" no es válido. Valores válidos: SLA 1, SLA 2, SLA 3, SLA 4 - Logistica Asegurada V2, SLA PALLETS, SLA BIGGER |

## Cambios

- `automatizacion/normalizador_dms.py`: aplicado (SLAS_VALIDOS con D-186)
- `automatizacion/normalizador_dms.py`: aplicado (variantes de escritura del SLA)
- `automatizacion/normalizador_dms.py`: aplicado (mensaje de error del SLA)
- `automatizacion/normalizador_dms.py`: aplicado (mensaje de error del Plazo)
- `automatizacion/normalizador_dms.py`: aplicado (nota en el encabezado)
- `js/normalizador-2.js`: aplicado (slasValidos con D-186)
- `js/normalizador-2.js`: aplicado (mensaje de error del SLA)
- `js/normalizador-2.js`: aplicado (mensaje de error del Plazo)
- `js/normalizador-2.js`: aplicado (variantes de escritura del SLA)
- `masivo/masivo-reglas.js`: aplicado (slasValidos con D-186)
- `masivo/masivo-reglas.js`: aplicado (mensaje de error del SLA)
- `masivo/masivo-reglas.js`: aplicado (mensaje de error del Plazo)
- `masivo/masivo-reglas.js`: aplicado (variantes de escritura del SLA)
- `js/normalizador-1.js`: aplicado (ayuda del SLA en la plantilla)
- `js/normalizador-1.js`: aplicado (ayuda del Plazo en la plantilla)
- `index.html`: aplicado (?v= de normalizador-1.js)
- `index.html`: aplicado (?v= de normalizador-2.js)
- `masivo/index.html`: aplicado (?v= de masivo-reglas.js)

## Despues del cambio

| Normalizador | Caso | Resultado | ok | SLA final | Errores |
|---|---|---|---|---|---|
| Python | SLA 1 Estandar | OK | True | SLA 1 Estandar |  |
| Python | SLA 2 Acordado | OK | True | SLA 2 Acordado |  |
| Python | SLA 3 Urgente | OK | True | SLA 3 Urgente |  |
| Python | SLA IRREGULARES | OK | True | SLA IRREGULARES |  |
| Python | SLA SMALLER | OK | True | SLA SMALLER |  |
| Python | sla 1 estándar (variante) | OK | True | SLA 1 Estandar |  |
| Python | SLA 1 (modelo viejo) | OK | True | SLA 1 |  |
| Python | Pallet con SLA 1 Estandar (regla Continente) | OK | True | SLA PALLETS |  |
| Python | SLA 9 (invalido, el error lista D-186) | OK | False | None | Campo "SLA" = "SLA 9" no es válido. Valores válidos: SLA 1 Estandar, SLA 2 Acordado, SLA 3 Urgente, SLA 4 - Logistica Asegurada V2, SLA BIGGER, SLA IRREGULARES, SLA PALLETS, SLA SM |
| JS masivo | SLA 1 Estandar | OK | True | SLA 1 Estandar |  |
| JS masivo | SLA 2 Acordado | OK | True | SLA 2 Acordado |  |
| JS masivo | SLA 3 Urgente | OK | True | SLA 3 Urgente |  |
| JS masivo | SLA IRREGULARES | OK | True | SLA IRREGULARES |  |
| JS masivo | SLA SMALLER | OK | True | SLA SMALLER |  |
| JS masivo | sla 1 estándar (variante) | OK | True | SLA 1 Estandar |  |
| JS masivo | SLA 1 (modelo viejo) | OK | True | SLA 1 |  |
| JS masivo | Pallet con SLA 1 Estandar (regla Continente) | FALLA | True | SLA 1 Estandar |  |
| JS masivo | SLA 9 (invalido, el error lista D-186) | OK | False | SLA 9 | Campo "SLA" = "SLA 9" no es válido. Valores válidos: SLA 1 Estandar, SLA 2 Acordado, SLA 3 Urgente, SLA 4 - Logistica Asegurada V2, SLA BIGGER, SLA IRREGULARES, SLA PALLETS, SLA SM |

Web (normalizador-2.js) con las mismas reglas que masivo: OK

**Resultado final: FALLA**
