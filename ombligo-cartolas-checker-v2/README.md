# Conciliación de Cuotas y Cartolas — Ombligo 2027 (v2)

Aplicación web en **Streamlit** para revisar persona por persona las cartolas mensuales bancarias (`.xls`, `.xlsx`, `.csv`) contra el listado oficial de participantes y generar un Excel formateado de **12 columnas** (`ID`, `Nombre`, `Cuota 1..8`, `Estado`, `Monto Total Pagado` con fórmula `=SUM(C:J)`).

## 3 métodos de pago soportados
| Método | Interno | Externo |
| :--- | :---: | :---: |
| **1. Al contado (pago único)** | `$128.000` | `$144.000` |
| **2. 1 cuota (mes 1) + diferencia al contado (mes 2)** | `$17.500` + `$110.500` = `$128.000` | `$19.500` + `$124.500` = `$144.000` |
| **3. 8 cuotas mensuales** | 8 × `$17.500` = `$140.000` | 8 × `$19.500` = `$156.000` |

*Los archivos `Pago cuota interno` y `Pago cuota externo` solo listan a quienes optaron por **8 cuotas**; quienes no figuran allí se evalúan conservadoramente por sus montos reales para detectar pago al contado directo, método 2 o cuotas externas sin falsificar pagos completos.*

## Cómo subir a GitHub y desplegar en Streamlit Community Cloud
1. Crea un **nuevo repositorio** en GitHub (idealmente privado) y sube los 6 archivos (`app.py`, `conciliador.py`, `excel_export.py`, `requirements.txt`, `.gitignore`, `README.md`).
2. Entra a [share.streamlit.io](https://share.streamlit.io), haz clic en **New app**, selecciona el repo, rama `main` y archivo principal `app.py`.
3. Haz clic en **Deploy** y sube tus archivos desde el navegador cada vez que necesites correr la conciliación.
