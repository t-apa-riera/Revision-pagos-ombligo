"""Motor de lectura, normalización y conciliación rigurosa de cartolas bancarias (v2).

Soporta los 3 métodos de pago del evento (Interno y Externo):
  1. Al contado desde el inicio:
       - Interno: $128.000
       - Externo: $144.000
  2. 1 cuota en el mes 1 + diferencia al contado en el mes 2:
       - Interno: $17.500 + $110.500 = $128.000 (más multa si hubo atraso)
       - Externo: $19.500 + $124.500 = $144.000 (más multa si hubo atraso)
  3. 8 cuotas mensuales:
       - Interno: 8 × $17.500 = $140.000 (más multa $1.000/día de atraso)
       - Externo: 8 × $19.500 = $156.000 (más multa $1.000/día de atraso)

Nota: Los archivos 'Pago cuota interno' y 'Pago cuota externo' listan únicamente
a quienes optaron por 8 cuotas; quienes no aparecen allí suelen haber pagado al
contado (método 1 o 2), por lo que su tipo se infiere de manera conservadora a
partir de sus montos reales sin falsificar pagos completos.
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from typing import Any

import pandas as pd


STOPWORDS = {
    "de", "del", "la", "las", "los", "y", "e", "da", "di", "do",
    "van", "von", "san", "santa", "mc",
}

GENERIC_GLOSAS = {
    "sin informacion",
    "sin info",
    "deposito en efectivo",
    "deposito",
    "abono",
    "traspaso",
    "transferencia",
}

_HTML_ENTITY_MAP = [
    (r"\?ntilde\?", "n"),
    (r"\?aacute\?", "a"),
    (r"\?eacute\?", "e"),
    (r"\?iacute\?", "i"),
    (r"\?oacute\?", "o"),
    (r"\?uacute\?", "u"),
    (r"\?uuml\?", "u"),
    (r"\?ntil\w*", "n"),
    (r"\?aacu\w*", "a"),
    (r"\?eacu\w*", "e"),
    (r"\?iacu\w*", "i"),
    (r"\?oacu\w*", "o"),
    (r"\?uacu\w*", "u"),
    (r"\?uum\w*", "u"),
    (r"#", "n"),
]

TRANSFER_PREFIX_RE = re.compile(
    r"^(?:TRASPASO|TRANSFERENCIA|TEF|PAGO)\s+(?:DE|DESDE)\s*:\s*",
    flags=re.IGNORECASE,
)


@dataclass
class ConfigPagos:
    cuota_interno: int = 17_500
    contado_interno: int = 128_000
    cuota_externo: int = 19_500
    contado_externo: int = 144_000
    num_cuotas: int = 8
    multa_diaria: int = 1_000
    max_dias_multa_auto: int = 30
    umbral_auto: float = 90.0
    umbral_revision: float = 72.0
    margen_ambiguedad: float = 5.0
    min_tokens_fuertes: int = 2
    max_mes_dif_contado: int = 2

    def params_para(self, tipo: str) -> tuple[int, int, int, int]:
        if tipo.lower() == "externo":
            return (
                self.cuota_externo,
                self.cuota_externo * self.num_cuotas,
                self.contado_externo,
                self.contado_externo - self.cuota_externo,
            )
        return (
            self.cuota_interno,
            self.cuota_interno * self.num_cuotas,
            self.contado_interno,
            self.contado_interno - self.cuota_interno,
        )


@dataclass
class ResultadoConciliacion:
    resumen_df: pd.DataFrame
    auditoria_participantes_df: pd.DataFrame
    detalle_movimientos_df: pd.DataFrame
    revision_manual_df: pd.DataFrame
    no_identificados_df: pd.DataFrame
    alertas_df: pd.DataFrame
    stats: dict[str, Any] = field(default_factory=dict)


def _read_excel_any(source: Any, sheet_name: Any = 0, header: Any = 0) -> pd.DataFrame:
    name = getattr(source, "name", str(source)).lower()
    if hasattr(source, "seek"):
        source.seek(0)
    if name.endswith(".csv"):
        try:
            return pd.read_csv(source, header=header, sep=None, engine="python")
        except Exception:
            if hasattr(source, "seek"):
                source.seek(0)
            return pd.read_csv(source, header=header, sep=";", encoding="latin-1")
    engine = "xlrd" if name.endswith(".xls") else "openpyxl"
    try:
        return pd.read_excel(source, sheet_name=sheet_name, header=header, engine=engine)
    except Exception:
        if hasattr(source, "seek"):
            source.seek(0)
        return pd.read_excel(source, sheet_name=sheet_name, header=header)


def _sheet_names_any(source: Any) -> list[str]:
    name = getattr(source, "name", str(source)).lower()
    if name.endswith(".csv"):
        return ["CSV"]
    if hasattr(source, "seek"):
        source.seek(0)
    engine = "xlrd" if name.endswith(".xls") else "openpyxl"
    xls = pd.ExcelFile(source, engine=engine)
    return list(xls.sheet_names)


def decode_banco_chile(text: str) -> str:
    if not isinstance(text, str):
        return ""
    s = TRANSFER_PREFIX_RE.sub("", text.strip())
    for pat, rep in _HTML_ENTITY_MAP:
        s = re.sub(pat, rep, s, flags=re.IGNORECASE)
    s = re.sub(r"\?+", "?", s)
    return s.strip()


def normalize_text(text: str, for_bank: bool = False) -> str:
    if not isinstance(text, str):
        return ""
    s = decode_banco_chile(text) if for_bank else text.strip()
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode("ascii")
    s = s.lower()
    if for_bank:
        s = re.sub(r"[^a-z0-9\s\?]", " ", s)
    else:
        s = re.sub(r"[^a-z0-9\s]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def key_tokens(norm_str: str) -> list[str]:
    return [t for t in norm_str.split() if t not in STOPWORDS and len(t) >= 1]


def normalize_rut(rut: Any) -> str:
    if pd.isna(rut):
        return ""
    s = str(rut).strip().upper()
    s = re.sub(r"[^0-9K]", "", s)
    if len(s) < 2:
        return ""
    return f"{s[:-1]}-{s[-1]}"


def _find_header_row(df_raw: pd.DataFrame, required_keywords: list[str], max_scan: int = 40) -> tuple[int, int]:
    limit = min(len(df_raw), max_scan)
    for r in range(limit):
        row_vals = [normalize_text(str(v)) if pd.notna(v) else "" for v in df_raw.iloc[r].tolist()]
        joined = " | ".join(row_vals)
        if all(kw in joined for kw in required_keywords):
            first_col = next((i for i, v in enumerate(row_vals) if v != ""), 0)
            return r, first_col
    return -1, 0


def cargar_listado_participantes(
    archivo_cupos: Any,
    archivo_internos: Any = None,
    archivo_externos: Any = None,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    alertas: list[dict[str, str]] = []

    raw = _read_excel_any(archivo_cupos, sheet_name=0, header=None)
    hrow, _ = _find_header_row(raw, ["id", "nombre"])
    if hrow == -1:
        raise ValueError(
            "No se encontró la fila de encabezados con columnas 'ID' y 'NOMBRE' en el listado de cupos."
        )
    df_cupos = raw.iloc[hrow + 1 :].copy()
    df_cupos.columns = [str(c).strip() for c in raw.iloc[hrow].tolist()]

    id_col = next((c for c in df_cupos.columns if normalize_text(c) == "id"), None)
    name_col = next((c for c in df_cupos.columns if "nombre" in normalize_text(c)), None)
    if id_col is None or name_col is None:
        raise ValueError("El listado de cupos debe contener al menos las columnas 'ID' y 'NOMBRE'.")

    df_cupos = df_cupos[[id_col, name_col]].copy()
    df_cupos.columns = ["ID", "NOMBRE"]
    df_cupos = df_cupos.dropna(subset=["ID", "NOMBRE"])
    df_cupos["ID"] = pd.to_numeric(df_cupos["ID"], errors="coerce")
    df_cupos = df_cupos.dropna(subset=["ID"])
    df_cupos["ID"] = df_cupos["ID"].astype(int)
    df_cupos["NOMBRE"] = df_cupos["NOMBRE"].astype(str).str.strip()

    dup_ids = df_cupos[df_cupos["ID"].duplicated(keep=False)]
    if not dup_ids.empty:
        for pid, grp in dup_ids.groupby("ID"):
            alertas.append(
                {
                    "Tipo Alerta": "ID duplicado en Cupos",
                    "ID": str(pid),
                    "Detalle": f"Aparece {len(grp)} veces: {', '.join(grp['NOMBRE'].tolist())}. Se conservó la primera fila.",
                }
            )
        df_cupos = df_cupos.drop_duplicates(subset=["ID"], keep="first").copy()

    def _load_form(src: Any, label: str) -> pd.DataFrame:
        if src is None:
            return pd.DataFrame(columns=["ID", "NOMBRE_FORM", "RUT", "TIPO"])
        f_raw = _read_excel_any(src, sheet_name=0, header=None)
        fh, _ = _find_header_row(f_raw, ["id", "nombre"])
        if fh == -1:
            alertas.append(
                {
                    "Tipo Alerta": f"Formato inesperado en {label}",
                    "ID": "-",
                    "Detalle": "No se detectaron columnas 'Id' y 'Nombre'. Se omitió este archivo.",
                }
            )
            return pd.DataFrame(columns=["ID", "NOMBRE_FORM", "RUT", "TIPO"])
        fdf = f_raw.iloc[fh + 1 :].copy()
        fdf.columns = [
            str(c).strip() if pd.notna(c) else f"Unnamed_{i}"
            for i, c in enumerate(f_raw.iloc[fh].tolist())
        ]
        fid = next((c for c in fdf.columns if normalize_text(c) == "id"), None)
        fname = next((c for c in fdf.columns if normalize_text(c) == "nombre completo"), None)
        if fname is None:
            fname = next((c for c in fdf.columns if "nombre" in normalize_text(c)), None)
        frut = next((c for c in fdf.columns if "rut" in normalize_text(c)), None)

        out = pd.DataFrame()
        out["ID"] = pd.to_numeric(fdf[fid], errors="coerce") if fid else pd.Series(dtype="float")
        out["NOMBRE_FORM"] = fdf[fname].astype(str).str.strip() if fname else ""
        out["RUT"] = fdf[frut].apply(normalize_rut) if frut else ""
        out["TIPO"] = label
        out = out.dropna(subset=["ID"]).copy()
        out["ID"] = out["ID"].astype(int)
        out = out[~out["NOMBRE_FORM"].isin(["", "nan", "None"])].copy()
        out = out.drop_duplicates(subset=["ID"], keep="first")
        return out

    df_int = _load_form(archivo_internos, "Interno")
    df_ext = _load_form(archivo_externos, "Externo")

    ids_cupos = set(df_cupos["ID"])
    ids_int = set(df_int["ID"])
    ids_ext = set(df_ext["ID"])

    for oid in sorted(ids_int & ids_ext):
        alertas.append(
            {
                "Tipo Alerta": "ID en Internos y Externos",
                "ID": str(oid),
                "Detalle": "El mismo ID aparece con datos en ambos archivos de 8 cuotas. Se priorizó 'Externo'.",
            }
        )

    for oid in sorted(ids_int - ids_cupos):
        nm = df_int.loc[df_int["ID"] == oid, "NOMBRE_FORM"].iloc[0]
        alertas.append(
            {
                "Tipo Alerta": "En Internos (8 cuotas) pero no en Cupos",
                "ID": str(oid),
                "Detalle": f"{nm} no aparece en el listado oficial de Cupos.",
            }
        )
    for oid in sorted(ids_ext - ids_cupos):
        nm = df_ext.loc[df_ext["ID"] == oid, "NOMBRE_FORM"].iloc[0]
        alertas.append(
            {
                "Tipo Alerta": "En Externos (8 cuotas) pero no en Cupos",
                "ID": str(oid),
                "Detalle": f"{nm} no aparece en el listado oficial de Cupos.",
            }
        )

    meta = pd.concat([df_int, df_ext], ignore_index=True)
    if not meta.empty:
        meta = meta.drop_duplicates(subset=["ID"], keep="last")
        df_cupos = df_cupos.merge(meta, on="ID", how="left")
    else:
        df_cupos["NOMBRE_FORM"] = ""
        df_cupos["RUT"] = ""
        df_cupos["TIPO"] = pd.NA

    df_cupos["TIPO_DETECTADO"] = df_cupos["TIPO"].notna()
    df_cupos["TIPO"] = df_cupos["TIPO"].fillna("No especificado")
    df_cupos["RUT"] = df_cupos["RUT"].fillna("")
    df_cupos["NOMBRE_FORM"] = df_cupos["NOMBRE_FORM"].fillna("")

    sin_lista_cuotas = int((~df_cupos["TIPO_DETECTADO"]).sum())
    if sin_lista_cuotas > 0 and (archivo_internos is not None or archivo_externos is not None):
        alertas.append(
            {
                "Tipo Alerta": "Posibles al contado / fuera de listas 8 cuotas",
                "ID": "-",
                "Detalle": (
                    f"{sin_lista_cuotas} IDs de Cupos no están en las planillas de 8 cuotas "
                    "(Internos/Externos). Se evaluarán sus montos reales para detectar pago al contado "
                    "(directo o 1 cuota + diferencia) o cuotas."
                ),
            }
        )

    df_cupos["norm_cupos"] = df_cupos["NOMBRE"].apply(lambda x: normalize_text(x, for_bank=False))
    df_cupos["norm_form_raw"] = df_cupos["NOMBRE_FORM"].apply(lambda x: normalize_text(x, for_bank=False))

    safe_norm_forms = []
    for _, r in df_cupos.iterrows():
        nc = r["norm_cupos"]
        nf = r["norm_form_raw"]
        if not nf:
            safe_norm_forms.append("")
            continue
        tc = set(t for t in key_tokens(nc) if len(t) >= 3)
        tf = set(t for t in key_tokens(nf) if len(t) >= 3)
        if tc and tf and len(tc & tf) == 0:
            alertas.append(
                {
                    "Tipo Alerta": "Conflicto de nombre en mismo ID",
                    "ID": str(r["ID"]),
                    "Detalle": (
                        f"Cupos dice '{r['NOMBRE']}' pero el formulario dice '{r['NOMBRE_FORM']}'. "
                        "Se usó solo el nombre de Cupos para evitar cruces erróneos."
                    ),
                }
            )
            safe_norm_forms.append("")
        else:
            safe_norm_forms.append(nf)
    df_cupos["norm_form"] = safe_norm_forms
    df_cupos["norm_best"] = df_cupos.apply(
        lambda r: r["norm_form"] if len(r["norm_form"]) > len(r["norm_cupos"]) else r["norm_cupos"],
        axis=1,
    )

    df_cupos = df_cupos.sort_values("ID").reset_index(drop=True)
    return df_cupos, pd.DataFrame(alertas)


def cargar_cartola(archivo_cartola: Any, etiqueta_mes: str) -> pd.DataFrame:
    nombre_archivo = getattr(archivo_cartola, "name", str(archivo_cartola))
    sheets = _sheet_names_any(archivo_cartola)

    df_raw = None
    hrow = -1
    for sh in sheets:
        cand = _read_excel_any(archivo_cartola, sheet_name=sh, header=None)
        if cand.empty:
            continue
        r, _ = _find_header_row(cand, ["fecha", "abono"])
        if r == -1:
            r, _ = _find_header_row(cand, ["fecha", "monto"])
        if r != -1:
            df_raw = cand
            hrow = r
            break

    if df_raw is None or hrow == -1:
        raise ValueError(
            f"No se pudo detectar el encabezado (Fecha / Descripción / Abonos) en '{nombre_archivo}'."
        )

    headers = [str(v).strip() if pd.notna(v) else f"col_{i}" for i, v in enumerate(df_raw.iloc[hrow].tolist())]
    df = df_raw.iloc[hrow + 1 :].copy()
    df.columns = headers

    fecha_col = next((c for c in df.columns if "fecha" in normalize_text(c)), None)
    desc_col = next(
        (c for c in df.columns if any(k in normalize_text(c) for k in ["descripcion", "detalle", "glosa"])),
        None,
    )
    abono_col = next((c for c in df.columns if "abono" in normalize_text(c)), None)
    if abono_col is None:
        abono_col = next((c for c in df.columns if "monto" in normalize_text(c)), None)

    if fecha_col is None or desc_col is None or abono_col is None:
        raise ValueError(f"Faltan columnas requeridas en '{nombre_archivo}' (Fecha, Descripción, Abonos).")

    out = pd.DataFrame()
    out["Fecha"] = df[fecha_col].astype(str).str.strip()
    out["Descripcion"] = df[desc_col].astype(str).str.strip()

    def _parse_monto(val: Any) -> float:
        if pd.isna(val):
            return 0.0
        if isinstance(val, (int, float)):
            return float(val)
        s = str(val).strip()
        s = re.sub(r"[^0-9,\.-]", "", s)
        if not s:
            return 0.0
        if "." in s and "," not in s:
            parts = s.split(".")
            if len(parts[-1]) == 3:
                s = s.replace(".", "")
        elif "," in s and "." in s:
            s = s.replace(".", "").replace(",", ".")
        elif "," in s:
            parts = s.split(",")
            s = s.replace(",", "") if len(parts[-1]) == 3 else s.replace(",", ".")
        try:
            return float(s)
        except ValueError:
            return 0.0

    out["Monto"] = df[abono_col].apply(_parse_monto)

    mask_valid = (
        (out["Monto"] > 0)
        & (~out["Descripcion"].str.upper().isin(["SALDO INICIAL", "SALDO FINAL", "NAN", ""]))
        & (~out["Fecha"].str.contains("garant|banco|informate", case=False, na=False))
    )
    out = out[mask_valid].copy().reset_index(drop=True)
    out["RawName"] = out["Descripcion"].apply(lambda d: TRANSFER_PREFIX_RE.sub("", d).strip())
    out["CleanName"] = out["RawName"].apply(lambda d: normalize_text(d, for_bank=True))
    out["EsTruncado"] = out["RawName"].str.len() >= 20
    out["Archivo"] = nombre_archivo
    out["EtiquetaMes"] = etiqueta_mes
    out["Monto"] = out["Monto"].round().astype(int)
    return out


def _wildcard_eq(bank_tok: str, part_tok: str) -> bool:
    if len(bank_tok) != len(part_tok):
        return False
    return all(a == b or a == "?" for a, b in zip(bank_tok, part_tok))


def _wildcard_prefix_eq(bank_tok: str, part_tok: str) -> bool:
    if len(bank_tok) > len(part_tok):
        return False
    return all(a == b or a == "?" for a, b in zip(bank_tok, part_tok[: len(bank_tok)]))


def _token_score(bank_tok: str, part_tok: str, allow_prefix: bool) -> float:
    if bank_tok == part_tok:
        return 1.0
    if "?" in bank_tok:
        if _wildcard_eq(bank_tok, part_tok):
            return 0.98
        if allow_prefix and len(bank_tok) >= 2 and _wildcard_prefix_eq(bank_tok, part_tok):
            return 0.94
        clean_bt = bank_tok.replace("?", "")
        if len(clean_bt) >= 3:
            return SequenceMatcher(None, clean_bt, part_tok).ratio()
        return 0.0
    if allow_prefix and part_tok.startswith(bank_tok):
        if len(bank_tok) >= 3:
            return 0.97
        if len(bank_tok) == 2:
            return 0.92
        return 0.85
    min_len = min(len(bank_tok), len(part_tok))
    if min_len >= 5:
        ratio = SequenceMatcher(None, bank_tok, part_tok).ratio()
        if ratio >= 0.84:
            return ratio
    return 0.0


def _check_concatenated_token(bank_tok: str, unmatched_part_toks: list[str]) -> list[str]:
    if len(bank_tok) < 8 or "?" in bank_tok:
        return []
    hits = []
    for pt in unmatched_part_toks:
        if len(pt) >= 4 and pt in bank_tok:
            hits.append(pt)
    if len(hits) >= 2 and sum(len(h) for h in hits) >= len(bank_tok) - 2:
        return hits
    return []


def evaluar_match(
    bank_clean: str,
    es_truncado: bool,
    part_clean: str,
) -> dict[str, Any]:
    if not bank_clean or bank_clean in GENERIC_GLOSAS or not part_clean:
        return {"score": 0.0, "strong_tokens": 0, "matched_full": 0, "conflicts": 99}

    b_toks = key_tokens(bank_clean)
    p_toks = key_tokens(part_clean)
    if not b_toks or not p_toks:
        return {"score": 0.0, "strong_tokens": 0, "matched_full": 0, "conflicts": 99}

    pairs: list[tuple[float, int, int, bool]] = []
    for i, bt in enumerate(b_toks):
        is_last_trunc = es_truncado and (i == len(b_toks) - 1)
        for j, pt in enumerate(p_toks):
            sc = _token_score(bt, pt, allow_prefix=is_last_trunc)
            if sc >= 0.84:
                is_strong = (sc >= 0.90) and (len(bt.replace("?", "")) >= 2)
                pairs.append((sc, i, j, is_strong))

    pairs.sort(key=lambda x: x[0], reverse=True)
    used_b: set[int] = set()
    used_p: set[int] = set()
    matched_scores: list[float] = []
    strong_count = 0
    matched_full_count = 0

    for sc, i, j, is_strong in pairs:
        if i in used_b or j in used_p:
            continue
        used_b.add(i)
        used_p.add(j)
        matched_scores.append(sc)
        if is_strong:
            strong_count += 1
            if len(b_toks[i].replace("?", "")) >= 3:
                matched_full_count += 1

    for i, bt in enumerate(b_toks):
        if i in used_b:
            continue
        rem_p = [p_toks[j] for j in range(len(p_toks)) if j not in used_p]
        concat_hits = _check_concatenated_token(bt, rem_p)
        if concat_hits:
            used_b.add(i)
            matched_scores.append(0.95)
            for h in concat_hits:
                for j, pt in enumerate(p_toks):
                    if j not in used_p and pt == h:
                        used_p.add(j)
                        break
            strong_count += len(concat_hits)
            matched_full_count += len(concat_hits)

    if strong_count == 0:
        return {"score": 0.0, "strong_tokens": 0, "matched_full": 0, "conflicts": len(b_toks)}

    unmatched_b = [b_toks[i] for i in range(len(b_toks)) if i not in used_b]
    unmatched_p = [p_toks[j] for j in range(len(p_toks)) if j not in used_p]

    conflicts = 0
    if len(unmatched_b) > 0 and len(unmatched_p) > 0:
        real_ub = [t for t in unmatched_b if len(t.replace("?", "")) >= 2]
        real_up = [t for t in unmatched_p if len(t) >= 2]
        if real_ub and real_up:
            conflicts = min(len(real_ub), len(real_up))

    cov_bank = sum(matched_scores) / len(b_toks)
    cov_part = sum(matched_scores) / len(p_toks)

    base_score = 0.65 * max(cov_bank, cov_part) + 0.35 * min(cov_bank, cov_part)
    if len(unmatched_b) == 0 or len(unmatched_p) == 0:
        base_score = max(base_score, 0.96 * (sum(matched_scores) / max(len(matched_scores), 1)))
    if conflicts >= 1 and matched_full_count < 3:
        base_score *= 0.86

    final_pct = round(min(100.0, base_score * 100.0), 1)
    return {
        "score": final_pct,
        "strong_tokens": strong_count,
        "matched_full": matched_full_count,
        "conflicts": conflicts,
        "matched_pairs": len(used_p),
        "unmatched_bank": unmatched_b,
        "unmatched_part": unmatched_p,
    }


def _fmt_clp(monto: int) -> str:
    return f"${monto:,}".replace(",", ".")


def _es_con_multa(monto: int, base: int, cfg: ConfigPagos) -> int | None:
    if monto < base:
        return None
    diff = monto - base
    if diff == 0:
        return 0
    if (
        cfg.multa_diaria > 0
        and diff <= cfg.max_dias_multa_auto * cfg.multa_diaria
        and diff % cfg.multa_diaria == 0
    ):
        return diff
    return None


def _clasificar_monto_abono(monto: int, tipo: str, cfg: ConfigPagos) -> dict[str, Any]:
    cuota_val, total_cuotas, contado_val, dif_contado = cfg.params_para(tipo)

    if monto >= contado_val:
        multa_c = _es_con_multa(monto, contado_val, cfg)
        if multa_c is not None and multa_c > 0:
            dias = multa_c // cfg.multa_diaria
            return {
                "cuotas_eq": cfg.num_cuotas,
                "multa_est": multa_c,
                "es_contado": True,
                "es_dif_contado": False,
                "es_parcial": False,
                "nota": f"Pago al contado + {_fmt_clp(multa_c)} multa ({dias}d)",
            }
        return {
            "cuotas_eq": cfg.num_cuotas,
            "multa_est": 0,
            "es_contado": True,
            "es_dif_contado": False,
            "es_parcial": False,
            "nota": f"Pago único >= monto al contado ({_fmt_clp(contado_val)})",
        }

    # Diferencia al contado (método 2: $110.500 interno / $124.500 externo)
    # Evaluada ANTES que N cuotas para no confundirla con 5 cuotas + multa de 23-27 días.
    multa_dif = _es_con_multa(monto, dif_contado, cfg)
    if multa_dif is not None:
        dias = multa_dif // cfg.multa_diaria if cfg.multa_diaria > 0 else 0
        nota = (
            f"Diferencia al contado ({_fmt_clp(dif_contado)})"
            if multa_dif == 0
            else f"Diferencia al contado + {_fmt_clp(multa_dif)} multa ({dias}d)"
        )
        return {
            "cuotas_eq": 0,
            "multa_est": multa_dif,
            "es_contado": False,
            "es_dif_contado": True,
            "es_parcial": False,
            "nota": nota,
        }

    multa_1 = _es_con_multa(monto, cuota_val, cfg)
    if multa_1 is not None:
        dias = multa_1 // cfg.multa_diaria if cfg.multa_diaria > 0 else 0
        nota = (
            "1 cuota exacta"
            if multa_1 == 0
            else f"1 cuota + {_fmt_clp(multa_1)} multa ({dias}d)"
        )
        return {
            "cuotas_eq": 1,
            "multa_est": multa_1,
            "es_contado": False,
            "es_dif_contado": False,
            "es_parcial": False,
            "nota": nota,
        }

    if monto >= 2 * cuota_val:
        max_n = min(cfg.num_cuotas, monto // cuota_val)
        for n in range(max_n, 1, -1):
            multa_n = _es_con_multa(monto, n * cuota_val, cfg)
            if multa_n is not None:
                dias = multa_n // cfg.multa_diaria if cfg.multa_diaria > 0 else 0
                nota = (
                    f"{n} cuotas exactas"
                    if multa_n == 0
                    else f"{n} cuotas + {_fmt_clp(multa_n)} multa ({dias}d)"
                )
                return {
                    "cuotas_eq": n,
                    "multa_est": multa_n,
                    "es_contado": False,
                    "es_dif_contado": False,
                    "es_parcial": False,
                    "nota": nota,
                }

    return {
        "cuotas_eq": 0,
        "multa_est": 0,
        "es_contado": False,
        "es_dif_contado": False,
        "es_parcial": True,
        "nota": "Monto no estándar / parcial",
    }


def _evaluar_participante_como_tipo(
    grp: pd.DataFrame,
    tipo: str,
    cfg: ConfigPagos,
) -> dict[str, Any]:
    cuota_val, total_cuotas_req, contado_val, dif_contado = cfg.params_para(tipo)

    montos = grp["Monto"].astype(int).tolist()
    meses = grp["Cuota Mes"].astype(int).tolist()
    n_movs = len(montos)
    total_pagado = sum(montos)

    clasificaciones = [_clasificar_monto_abono(m, tipo, cfg) for m in montos]
    hubo_contado_directo = any(c["es_contado"] for c in clasificaciones)

    indices_dif = [i for i, c in enumerate(clasificaciones) if c["es_dif_contado"]]
    hubo_metodo_2 = False
    metodo_2_tardio = False
    if indices_dif:
        idx_d = indices_dif[0]
        otros_indices = [i for i in range(n_movs) if i != idx_d]
        multa_dif = clasificaciones[idx_d]["multa_est"]
        otros_clas = [clasificaciones[i] for i in otros_indices]
        otras_cuotas = sum(c["cuotas_eq"] for c in otros_clas)
        otras_multas = sum(c["multa_est"] for c in otros_clas)
        otros_parcial_sum = sum(montos[i] for i, c in enumerate(clasificaciones) if i != idx_d and c["es_parcial"])
        if otras_cuotas == 0 and otros_parcial_sum >= cuota_val:
            extra_c = _clasificar_monto_abono(otros_parcial_sum, tipo, cfg)
            otras_cuotas += extra_c["cuotas_eq"]
            otras_multas += extra_c["multa_est"]

        base_combinada = total_pagado - (multa_dif + otras_multas)
        if otras_cuotas >= 1 and base_combinada >= contado_val:
            hubo_metodo_2 = True
            if meses[idx_d] > cfg.max_mes_dif_contado:
                metodo_2_tardio = True

    multa_total_override = None
    if not hubo_metodo_2 and not hubo_contado_directo and n_movs >= 2:
        meses_unicos = sorted(set(meses))
        if meses_unicos and max(meses_unicos) <= cfg.max_mes_dif_contado and len(meses_unicos) >= 2:
            m1_sum = sum(m for m, mes in zip(montos, meses) if mes == meses_unicos[0])
            resto_sum = total_pagado - m1_sum
            multa_m1 = _es_con_multa(m1_sum, cuota_val, cfg)
            multa_r = _es_con_multa(resto_sum, dif_contado, cfg)
            if multa_m1 is not None and multa_r is not None:
                hubo_metodo_2 = True
                clasificaciones = [
                    {
                        "cuotas_eq": 1 if mes == meses_unicos[0] else 0,
                        "multa_est": multa_m1 if mes == meses_unicos[0] else 0,
                        "es_contado": False,
                        "es_dif_contado": mes != meses_unicos[0],
                        "es_parcial": False,
                        "nota": (
                            "1 cuota (suma mes 1)"
                            if mes == meses_unicos[0]
                            else f"Diferencia al contado (suma mes {mes})"
                        ),
                    }
                    for mes in meses
                ]
                multa_total_override = multa_m1 + multa_r

    if multa_total_override is not None:
        multa_total = multa_total_override
    else:
        multa_total = sum(c["multa_est"] for c in clasificaciones)

    cuotas_eq_direct = sum(c["cuotas_eq"] for c in clasificaciones)
    parcial_sum = sum(m for m, c in zip(montos, clasificaciones) if c["es_parcial"])
    cuotas_extra_parcial = 0
    if not hubo_metodo_2 and not hubo_contado_directo and parcial_sum >= cuota_val:
        res_p = _clasificar_monto_abono(parcial_sum, tipo, cfg)
        cuotas_extra_parcial = res_p["cuotas_eq"]
        multa_total += res_p["multa_est"]
        if res_p["es_contado"]:
            hubo_contado_directo = True

    cuotas_cubiertas = cuotas_eq_direct + cuotas_extra_parcial
    monto_base_sin_multa = max(0, total_pagado - multa_total)

    if hubo_contado_directo:
        estado_final = "Entrada pagada completamente al contado"
        modalidad = "Al contado (pago único)"
        cuotas_cubiertas = cfg.num_cuotas
    elif hubo_metodo_2:
        estado_final = "Entrada pagada completamente al contado"
        modalidad = "1 cuota + diferencia al contado"
        cuotas_cubiertas = cfg.num_cuotas
    elif cuotas_cubiertas >= cfg.num_cuotas and monto_base_sin_multa >= total_cuotas_req:
        estado_final = "Entrada pagada completamente en cuotas"
        modalidad = "8 cuotas"
    else:
        estado_final = "Entrada pagada parcialmente"
        if indices_dif:
            modalidad = "Diferencia al contado sin cuota 1"
        elif cuotas_cubiertas > 0 or parcial_sum > 0:
            modalidad = "Cuotas / pago parcial"
        else:
            modalidad = "Pago parcial no estándar"

    exact_fit = sum(1 for c in clasificaciones if not c["es_parcial"] and c["multa_est"] == 0)
    clean_fit = sum(1 for c in clasificaciones if not c["es_parcial"])

    return {
        "tipo": tipo,
        "cuota_val": cuota_val,
        "total_cuotas_req": total_cuotas_req,
        "contado_val": contado_val,
        "dif_contado": dif_contado,
        "clasificaciones": clasificaciones,
        "estado_final": estado_final,
        "modalidad": modalidad,
        "metodo_2_tardio": metodo_2_tardio,
        "cuotas_cubiertas": cuotas_cubiertas,
        "multa_total": multa_total,
        "monto_base": monto_base_sin_multa,
        "total_pagado": total_pagado,
        "parcial_sum": parcial_sum,
        "n_movs": n_movs,
        "exact_fit": exact_fit,
        "clean_fit": clean_fit,
        "hubo_contado_directo": hubo_contado_directo,
        "hubo_metodo_2": hubo_metodo_2,
    }


def _inferir_y_evaluar(
    grp: pd.DataFrame,
    tipo_conocido: str,
    tipo_detectado: bool,
    cfg: ConfigPagos,
) -> tuple[dict[str, Any], list[str]]:
    obs_extra: list[str] = []

    if tipo_detectado and tipo_conocido in ("Interno", "Externo"):
        ev = _evaluar_participante_como_tipo(grp, tipo_conocido, cfg)
        if ev["metodo_2_tardio"]:
            obs_extra.append(f"Diferencia al contado recibida después del mes {cfg.max_mes_dif_contado} (verificar)")
        return ev, obs_extra

    ev_i = _evaluar_participante_como_tipo(grp, "Interno", cfg)
    ev_e = _evaluar_participante_como_tipo(grp, "Externo", cfg)

    montos = grp["Monto"].astype(int).tolist()
    n_movs = len(montos)
    max_m = max(montos)

    if ev_e["hubo_contado_directo"]:
        ev_e["tipo"] = "Externo (inferido)"
        obs_extra.append("No estaba en listas de 8 cuotas; monto >= contado Externo")
        return ev_e, obs_extra

    if ev_e["hubo_metodo_2"]:
        ev_e["tipo"] = "Externo (inferido)"
        obs_extra.append("No estaba en listas de 8 cuotas; patrón 1 cuota + dif. al contado Externo")
        if ev_e["metodo_2_tardio"]:
            obs_extra.append(f"Diferencia al contado recibida después del mes {cfg.max_mes_dif_contado} (verificar)")
        return ev_e, obs_extra

    if ev_i["hubo_metodo_2"]:
        ev_i["tipo"] = "Interno (inferido)"
        obs_extra.append("No estaba en listas de 8 cuotas; patrón 1 cuota + dif. al contado Interno")
        if ev_i["metodo_2_tardio"]:
            obs_extra.append(f"Diferencia al contado recibida después del mes {cfg.max_mes_dif_contado} (verificar)")
        return ev_i, obs_extra

    if ev_i["hubo_contado_directo"]:
        ev_i["tipo"] = "Interno (inferido)"
        if max_m == cfg.contado_interno:
            obs_extra.append("No estaba en listas de 8 cuotas; monto exacto contado Interno")
        else:
            obs_extra.append(
                f"Pago único {_fmt_clp(max_m)} entre contado Interno y Externo; verificar que no sea Externo con saldo pendiente"
            )
        return ev_i, obs_extra

    if n_movs >= 2 and ev_e["exact_fit"] > ev_i["exact_fit"] and ev_e["clean_fit"] >= ev_i["clean_fit"]:
        ev_e["tipo"] = "Externo (inferido)"
        obs_extra.append("No estaba en listas de 8 cuotas; montos calzan exacto con cuota Externo")
        return ev_e, obs_extra

    ev_i["tipo"] = "Interno (asumido)"
    obs_extra.append("No figura en listas de 8 cuotas (Interno/Externo); tarifario Interno asumido")
    if ev_i["metodo_2_tardio"]:
        obs_extra.append(f"Diferencia al contado recibida después del mes {cfg.max_mes_dif_contado} (verificar)")
    return ev_i, obs_extra


def conciliar(
    df_participantes: pd.DataFrame,
    cartolas_asignadas: list[tuple[int, pd.DataFrame]],
    cfg: ConfigPagos | None = None,
    aprobaciones_manuales: dict[str, int] | None = None,
) -> ResultadoConciliacion:
    cfg = cfg or ConfigPagos()
    aprobaciones_manuales = aprobaciones_manuales or {}

    if not cartolas_asignadas:
        raise ValueError("Debes cargar al menos una cartola mensual.")

    part_records = df_participantes.to_dict("records")
    id_to_part = {r["ID"]: r for r in part_records}

    all_abonos_list = []
    for cuota_num, cdf in cartolas_asignadas:
        tmp = cdf.copy()
        tmp["CuotaNum"] = int(cuota_num)
        all_abonos_list.append(tmp)
    all_abonos = pd.concat(all_abonos_list, ignore_index=True)

    match_cache: dict[tuple[str, bool], dict[str, Any]] = {}
    unique_payers = all_abonos[["RawName", "CleanName", "EsTruncado"]].drop_duplicates(subset=["CleanName", "EsTruncado"])

    for _, prow in unique_payers.iterrows():
        cn = prow["CleanName"]
        trunc = bool(prow["EsTruncado"])

        if cn in aprobaciones_manuales:
            pid = aprobaciones_manuales[cn]
            if pid in id_to_part:
                match_cache[(cn, trunc)] = {
                    "estado_match": "MANUAL",
                    "participant_id": pid,
                    "score": 100.0,
                    "razon": "Aprobado manualmente",
                    "candidatos": [],
                }
                continue
            elif pid == -1:
                match_cache[(cn, trunc)] = {
                    "estado_match": "DESCARTADO",
                    "participant_id": None,
                    "score": 0.0,
                    "razon": "Descartado manualmente (tercero)",
                    "candidatos": [],
                }
                continue

        if not cn or cn in GENERIC_GLOSAS:
            match_cache[(cn, trunc)] = {
                "estado_match": "NO_IDENTIFICADO",
                "participant_id": None,
                "score": 0.0,
                "razon": "Glosa genérica sin nombre",
                "candidatos": [],
            }
            continue

        scored = []
        for p in part_records:
            r1 = evaluar_match(cn, trunc, p["norm_cupos"])
            r_best = r1
            if p["norm_form"] and p["norm_form"] != p["norm_cupos"]:
                r2 = evaluar_match(cn, trunc, p["norm_form"])
                if r2["score"] > r1["score"]:
                    r_best = r2
            if r_best["score"] >= max(55.0, cfg.umbral_revision - 15.0) or r_best["matched_full"] >= 2:
                scored.append((r_best, p))

        scored.sort(
            key=lambda x: (x[0]["score"], x[0]["matched_full"], x[0]["strong_tokens"], -x[0]["conflicts"]),
            reverse=True,
        )

        if not scored:
            match_cache[(cn, trunc)] = {
                "estado_match": "NO_IDENTIFICADO",
                "participant_id": None,
                "score": 0.0,
                "razon": "Sin coincidencias en el listado",
                "candidatos": [],
            }
            continue

        top_r, top_p = scored[0]
        runner = scored[1] if len(scored) > 1 else None
        es_ambiguo = (
            runner is not None
            and runner[0]["score"] >= 80.0
            and abs(top_r["score"] - runner[0]["score"]) <= cfg.margen_ambiguedad
        )

        cumple_auto = (
            top_r["score"] >= cfg.umbral_auto
            and top_r["strong_tokens"] >= cfg.min_tokens_fuertes
            and top_r["matched_full"] >= 2
            and not es_ambiguo
            and (top_r["conflicts"] == 0 or top_r["matched_full"] >= 3)
        )

        top_cands_str = [f"ID {pp['ID']} - {pp['NOMBRE']} ({rr['score']}%)" for rr, pp in scored[:3]]

        if cumple_auto:
            razon = "Coincidencia exacta/alta sin ambigüedad"
            if top_r["conflicts"] > 0:
                razon = "3+ tokens completos coincidentes (con segundo nombre/apellido adicional)"
            match_cache[(cn, trunc)] = {
                "estado_match": "AUTO",
                "participant_id": top_p["ID"],
                "score": top_r["score"],
                "razon": razon,
                "candidatos": top_cands_str,
            }
        elif (
            (top_r["score"] >= cfg.umbral_revision and top_r["strong_tokens"] >= 2)
            or (top_r["matched_full"] >= 2 and top_r["score"] >= 50.0)
        ):
            if es_ambiguo:
                razon = "Ambiguo: 2+ participantes con puntaje muy cercano"
            elif top_r["conflicts"] > 0:
                razon = "Tokens sobrantes en ambos lados (posible distinto segundo nombre/apellido)"
            elif top_r["matched_full"] < 2:
                razon = "Un token quedó demasiado corto por truncado"
            else:
                razon = f"Puntaje bajo umbral automático ({top_r['score']}% < {cfg.umbral_auto}%)"
            match_cache[(cn, trunc)] = {
                "estado_match": "REVISAR",
                "participant_id": top_p["ID"],
                "score": top_r["score"],
                "razon": razon,
                "candidatos": top_cands_str,
            }
        else:
            match_cache[(cn, trunc)] = {
                "estado_match": "NO_IDENTIFICADO",
                "participant_id": None,
                "score": top_r["score"],
                "razon": "Puntaje insuficiente (posible pago de tercero)",
                "candidatos": top_cands_str,
            }

    confirmed_temp_rows = []
    revision_rows = []
    no_id_rows = []

    for _, row in all_abonos.iterrows():
        key = (row["CleanName"], bool(row["EsTruncado"]))
        m = match_cache[key]
        estado_m = m["estado_match"]

        if estado_m in ("AUTO", "MANUAL"):
            p = id_to_part[m["participant_id"]]
            confirmed_temp_rows.append(
                {
                    "ID": int(p["ID"]),
                    "Nombre": p["NOMBRE"],
                    "Cuota Mes": int(row["CuotaNum"]),
                    "Etiqueta Cartola": row["EtiquetaMes"],
                    "Fecha": row["Fecha"],
                    "Glosa Original": row["Descripcion"],
                    "Monto": int(row["Monto"]),
                    "Match %": m["score"],
                    "Metodo Match": estado_m,
                    "Archivo": row["Archivo"],
                }
            )
        elif estado_m == "REVISAR":
            p = id_to_part[m["participant_id"]]
            revision_rows.append(
                {
                    "Cuota Mes": int(row["CuotaNum"]),
                    "Etiqueta Cartola": row["EtiquetaMes"],
                    "Fecha": row["Fecha"],
                    "Nombre en Cartola": row["RawName"],
                    "CleanName": row["CleanName"],
                    "Monto": int(row["Monto"]),
                    "Sugerido ID": p["ID"],
                    "Sugerido Nombre": p["NOMBRE"],
                    "Puntaje %": m["score"],
                    "Motivo Revision": m["razon"],
                    "Otros Candidatos": " | ".join(m["candidatos"][1:]),
                    "Archivo": row["Archivo"],
                }
            )
        else:
            no_id_rows.append(
                {
                    "Cuota Mes": int(row["CuotaNum"]),
                    "Etiqueta Cartola": row["EtiquetaMes"],
                    "Fecha": row["Fecha"],
                    "Nombre en Cartola": row["RawName"],
                    "Glosa Original": row["Descripcion"],
                    "Monto": int(row["Monto"]),
                    "Motivo": m["razon"],
                    "Mejor Sugerencia": m["candidatos"][0] if m["candidatos"] else "-",
                    "Archivo": row["Archivo"],
                }
            )

    confirmed_df = pd.DataFrame(confirmed_temp_rows)
    revision_df = pd.DataFrame(revision_rows)
    no_id_df = pd.DataFrame(no_id_rows)

    movs_by_id: dict[int, pd.DataFrame] = {}
    if not confirmed_df.empty:
        for pid, grp in confirmed_df.groupby("ID"):
            movs_by_id[int(pid)] = grp.sort_values(["Cuota Mes", "Fecha"]).reset_index(drop=True)

    detalle_rows = []
    resumen_rows = []
    auditoria_rows = []
    modalidades_count: dict[str, int] = {}

    for p in part_records:
        pid = int(p["ID"])
        tipo_conocido = p["TIPO"]
        tipo_detectado = bool(p["TIPO_DETECTADO"])
        cuotas_dict = {f"Cuota {i}": 0 for i in range(1, cfg.num_cuotas + 1)}
        grp = movs_by_id.get(pid)

        if grp is None or grp.empty:
            estado_final = "Participante no encontrado"
            modalidad = "Sin abonos"
            tipo_report = tipo_conocido if tipo_detectado else "No especificado"
            cuota_val, total_cuotas_req, contado_val, _ = cfg.params_para(
                tipo_conocido if tipo_detectado else "Interno"
            )
            total_pagado = 0
            multa_total = 0
            cuotas_cubiertas = 0
            monto_base = 0
            n_movs = 0
            obs = "Sin abonos confirmados en las cartolas cargadas"
        else:
            ev, obs_parts = _inferir_y_evaluar(grp, tipo_conocido, tipo_detectado, cfg)
            estado_final = ev["estado_final"]
            modalidad = ev["modalidad"]
            tipo_report = ev["tipo"]
            cuota_val = ev["cuota_val"]
            total_cuotas_req = ev["total_cuotas_req"]
            contado_val = ev["contado_val"]
            total_pagado = ev["total_pagado"]
            multa_total = ev["multa_total"]
            cuotas_cubiertas = ev["cuotas_cubiertas"]
            monto_base = ev["monto_base"]
            n_movs = ev["n_movs"]

            for c_num, c_grp in grp.groupby("Cuota Mes"):
                if 1 <= int(c_num) <= cfg.num_cuotas:
                    cuotas_dict[f"Cuota {int(c_num)}"] = int(c_grp["Monto"].sum())

            for (_, mrow), cl in zip(grp.iterrows(), ev["clasificaciones"]):
                detalle_rows.append(
                    {
                        "ID": pid,
                        "Nombre": p["NOMBRE"],
                        "Tipo": tipo_report,
                        "Modalidad": modalidad,
                        "Cuota Mes": int(mrow["Cuota Mes"]),
                        "Etiqueta Cartola": mrow["Etiqueta Cartola"],
                        "Fecha": mrow["Fecha"],
                        "Glosa Original": mrow["Glosa Original"],
                        "Monto": int(mrow["Monto"]),
                        "Cuotas Est.": cl["cuotas_eq"],
                        "Multa Est.": cl["multa_est"],
                        "Es Contado": cl["es_contado"],
                        "Es Dif. Contado": cl["es_dif_contado"],
                        "Es Parcial": cl["es_parcial"],
                        "Nota Monto": cl["nota"],
                        "Match %": mrow["Match %"],
                        "Metodo Match": mrow["Metodo Match"],
                        "Archivo": mrow["Archivo"],
                    }
                )

            if n_movs > grp["Cuota Mes"].nunique():
                obs_parts.append(f"{n_movs} transferencias (múltiples en un mes)")
            if ev["parcial_sum"] > 0:
                obs_parts.append(f"Abonos no estándar por {_fmt_clp(ev['parcial_sum'])}")
            if (
                not ev["hubo_contado_directo"]
                and not ev["hubo_metodo_2"]
                and total_pagado > total_cuotas_req + multa_total
            ):
                obs_parts.append("Sobrepago detectado")

            obs = " | ".join(obs_parts) if obs_parts else "OK"

        modalidades_count[modalidad] = modalidades_count.get(modalidad, 0) + 1

        fila_res = {"ID": pid, "Nombre": p["NOMBRE"]}
        fila_res.update(cuotas_dict)
        fila_res["Estado"] = estado_final
        fila_res["Monto Total Pagado"] = total_pagado
        resumen_rows.append(fila_res)

        auditoria_rows.append(
            {
                "ID": pid,
                "Nombre": p["NOMBRE"],
                "RUT": p["RUT"],
                "Tipo": tipo_report,
                "Modalidad Detectada": modalidad,
                "Valor Cuota": cuota_val,
                "Total Requerido (Cuotas)": total_cuotas_req,
                "Total Requerido (Contado)": contado_val,
                "N° Abonos": n_movs,
                "Cuotas Cubiertas (sin multa)": cuotas_cubiertas,
                "Multa Estimada": multa_total,
                "Monto Base Est.": monto_base,
                "Total Pagado (Bruto)": total_pagado,
                "Estado": estado_final,
                "Observaciones": obs,
            }
        )

    detalle_df = pd.DataFrame(detalle_rows)
    resumen_df = pd.DataFrame(resumen_rows)
    auditoria_df = pd.DataFrame(auditoria_rows)

    conteo_estados = resumen_df["Estado"].value_counts().to_dict()
    stats = {
        "total_participantes": len(resumen_df),
        "total_abonos_cartolas": len(all_abonos),
        "abonos_confirmados": len(detalle_df),
        "abonos_por_revisar": len(revision_df),
        "abonos_no_identificados": len(no_id_df),
        "monto_confirmado": int(detalle_df["Monto"].sum()) if not detalle_df.empty else 0,
        "monto_por_revisar": int(revision_df["Monto"].sum()) if not revision_df.empty else 0,
        "monto_no_identificado": int(no_id_df["Monto"].sum()) if not no_id_df.empty else 0,
        "conteo_estados": conteo_estados,
        "conteo_modalidades": modalidades_count,
    }

    return ResultadoConciliacion(
        resumen_df=resumen_df,
        auditoria_participantes_df=auditoria_df,
        detalle_movimientos_df=detalle_df,
        revision_manual_df=revision_df,
        no_identificados_df=no_id_df,
        alertas_df=pd.DataFrame(),
        stats=stats,
    )
