"""Generador de reporte Excel (.xlsx) formateado con openpyxl.

Hoja principal 'Resumen Pagos': exactamente 12 columnas:
ID | Nombre | Cuota 1 ... Cuota 8 | Estado | Monto Total Pagado (=SUM(C:J))
"""

from __future__ import annotations

import io
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from conciliador import ResultadoConciliacion


HEADER_FILL = PatternFill("solid", fgColor="128EFF")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=10)
SUB_HEADER_FILL = PatternFill("solid", fgColor="0B3D6B")

ESTADO_STYLES = {
    "Entrada pagada completamente al contado": PatternFill("solid", fgColor="D9EAD3"),
    "Entrada pagada completamente en cuotas": PatternFill("solid", fgColor="C9DAF8"),
    "Entrada pagada parcialmente": PatternFill("solid", fgColor="FFF2CC"),
    "Participante no encontrado": PatternFill("solid", fgColor="F4CCCC"),
}

THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)

CLP_FORMAT = '"$"#,##0'


def _auto_fit_columns(ws, min_w: int = 10, max_w: int = 46) -> None:
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        max_len = 0
        for row_idx in range(1, min(ws.max_row + 1, 250)):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None and not (isinstance(val, str) and val.startswith("=")):
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[letter].width = max(min_w, min(max_w, max_len + 3))


def _write_generic_sheet(ws, df: pd.DataFrame, header_color: str = "128EFF", money_cols: set[str] | None = None) -> None:
    money_cols = money_cols or set()
    fill = PatternFill("solid", fgColor=header_color)
    if df is None or df.empty:
        ws.append(["Sin registros"])
        ws["A1"].font = Font(italic=True, color="666666")
        return

    cols = list(df.columns)
    ws.append(cols)
    for col_idx in range(1, len(cols) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = fill
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER

    for r_idx, row in enumerate(df.itertuples(index=False, name=None), start=2):
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.border = THIN_BORDER
            if cols[c_idx - 1] in money_cols and isinstance(val, (int, float)):
                cell.number_format = CLP_FORMAT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(vertical="center")

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{ws.max_row}"
    _auto_fit_columns(ws)


def generar_excel_bytes(resultado: ResultadoConciliacion, alertas_listado: pd.DataFrame | None = None) -> bytes:
    """Genera el libro Excel completo en memoria listo para st.download_button."""
    wb = Workbook()

    # 1. Hoja principal: Resumen Pagos (exactamente 12 columnas)
    ws = wb.active
    ws.title = "Resumen Pagos"
    df_res = resultado.resumen_df
    cols = list(df_res.columns)
    ws.append(cols)

    for c_idx in range(1, len(cols) + 1):
        cell = ws.cell(row=1, column=c_idx)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    ws.row_dimensions[1].height = 28

    for r_idx, row in enumerate(df_res.itertuples(index=False, name=None), start=2):
        estado = row[10]  # columna 11 (índice 10)
        row_fill = ESTADO_STYLES.get(estado)
        for c_idx, val in enumerate(row, start=1):
            if c_idx == 12:
                # Fórmula dinámica =SUM(C{r}:J{r}) para el Monto Total Pagado
                cell = ws.cell(row=r_idx, column=c_idx, value=f"=SUM(C{r_idx}:J{r_idx})")
                cell.number_format = CLP_FORMAT
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif 3 <= c_idx <= 10:
                cell = ws.cell(row=r_idx, column=c_idx, value=int(val) if pd.notna(val) else 0)
                cell.number_format = CLP_FORMAT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 1:
                cell = ws.cell(row=r_idx, column=c_idx, value=int(val))
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx == 11:
                cell = ws.cell(row=r_idx, column=c_idx, value=str(val))
                cell.alignment = Alignment(horizontal="left", vertical="center")
                if row_fill:
                    cell.fill = row_fill
            else:
                cell = ws.cell(row=r_idx, column=c_idx, value=str(val))
                cell.alignment = Alignment(horizontal="left", vertical="center")
            cell.border = THIN_BORDER

    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{ws.max_row}"
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 36
    for i in range(3, 11):
        ws.column_dimensions[get_column_letter(i)].width = 13
    ws.column_dimensions["K"].width = 40
    ws.column_dimensions["L"].width = 19

    # 2. Auditoria Participantes
    ws_aud = wb.create_sheet("Auditoria Participantes")
    _write_generic_sheet(
        ws_aud,
        resultado.auditoria_participantes_df,
        header_color="0B3D6B",
        money_cols={
            "Valor Cuota",
            "Total Requerido (Cuotas)",
            "Total Requerido (Contado)",
            "Multa Estimada",
            "Monto Base Est.",
            "Total Pagado (Bruto)",
        },
    )

    # 3. Detalle Movimientos
    ws_det = wb.create_sheet("Detalle Movimientos")
    _write_generic_sheet(
        ws_det,
        resultado.detalle_movimientos_df,
        header_color="128EFF",
        money_cols={"Monto", "Multa Est."},
    )

    # 4. Revision Manual (matches dudosos / ambiguos — NO sumados aún)
    ws_rev = wb.create_sheet("Revision Manual")
    rev_export = resultado.revision_manual_df.drop(columns=["CleanName"], errors="ignore")
    _write_generic_sheet(
        ws_rev,
        rev_export,
        header_color="FFAD29",
        money_cols={"Monto"},
    )

    # 5. Abonos No Identificados (terceros / Sin Informacion)
    ws_nid = wb.create_sheet("Abonos No Identificados")
    _write_generic_sheet(
        ws_nid,
        resultado.no_identificados_df,
        header_color="CC3333",
        money_cols={"Monto"},
    )

    # 6. Alertas Listado
    if alertas_listado is not None and not alertas_listado.empty:
        ws_al = wb.create_sheet("Alertas Listado")
        _write_generic_sheet(ws_al, alertas_listado, header_color="666666")

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio.getvalue()
