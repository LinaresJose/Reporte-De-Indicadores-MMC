"""maintenance/budget_loader.py — LYNX Report System.

Handles the monthly Presupuestos (budget) maintenance workflow.

The sales manager delivers a new Excel file each month with updated budget
targets per vendor (VENTAS, ACTIVACIÓN, SKUs).  This module loads that file
and persists the data to ``data/presupuestos.xlsx`` so the main application
can re-load it on subsequent runs without requiring the manager's file again.

The manager's file format (e.g. ``NOVIEMBRE_2026.xlsx``) contains two sheets:

* **Hoja1**: Historical vs. current comparison (not used for budget loading).
* **Hoja2**: Clean budget table for the current month with columns:
    ``Nombre``, ``Zona``, ``Región``, ``<MES>`` (columna D, meta de ventas del vendedor),
    ``NETO <MES>``, ``Presup. Activación``, ``Presup. SKUs``.

La columna del mes (Columna D, e.g. ``NOVIEMBRE``) es la meta de ventas que debe
cumplir el vendedor (``presup_ventas``).

Typical usage::

    from maintenance.budget_loader import load_presupuestos, save_presupuestos_config

    presupuestos = load_presupuestos(manager_file_path)
    save_presupuestos_config(presupuestos, Path("data/presupuestos.xlsx"))
"""

from __future__ import annotations

import logging
import re
from pathlib import Path
from typing import Dict, List, Optional

import pandas as pd

from core.exceptions import LynxBaseError, MaintenanceError
from core.models import BudgetRecord

logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Column detection aliases
# ---------------------------------------------------------------------------

_COL_NOMBRE = "Nombre"

# "NETO NOV", "NETO ENE", "NETO DIC", etc.  — the 60% net ventas target
_NETO_MES_PATTERN = re.compile(r"^NETO\s+\w+$", re.IGNORECASE)

# Gross month column: "NOVIEMBRE", "ENERO", "DICIEMBRE", etc.
_MES_NAMES = {
    "ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
    "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE",
}

# Canonical column aliases (from data/presupuestos.xlsx saved by this module)
_COL_VENTAS_ALIASES: List[str] = [
    "VENTAS", "Ventas", "ventas", "Meta Ventas", "PRESUPUESTO VENTAS",
    "NETO NOV", "NETO ENE", "NETO FEB", "NETO MAR", "NETO ABR",
    "NETO MAY", "NETO JUN", "NETO JUL", "NETO AGO", "NETO SEP",
    "NETO OCT", "NETO DIC",
]
_COL_ACTIVACION_ALIASES: List[str] = [
    "ACTIVACIÓN", "ACTIVACION", "Activación", "activacion",
    "CLIENTES", "Clientes", "clientes",
    "Meta Activación", "Presup. Activación", "Presup. Activacion",
    "ACT OCTUBRE", "ACT NOV", "ACT NOVIEMBRE", "ACT ENE", "ACT FEB",
    "ACT MAR", "ACT ABR", "ACT MAY", "ACT JUN", "ACT JUL", "ACT AGO",
    "ACT SEP", "ACT DIC", "ACT DICIEMBRE",
]
_COL_SKUS_ALIASES: List[str] = [
    "SKU", "SKUs", "SKUS", "sku", "Meta SKUs",
    "PRESUPUESTO SKU", "Presup. SKUs", "Presup. SKU",
    "SKU OCTUBRE", "SKU NOV", "SKU NOVIEMBRE", "SKU ENE", "SKU FEB",
    "SKU MAR", "SKU ABR", "SKU MAY", "SKU JUN", "SKU JUL", "SKU AGO",
    "SKU SEP", "SKU DIC", "SKU DICIEMBRE",
]
_COL_REGION_ALIASES: List[str] = [
    "Region", "REGION", "Región", "REGIÓN", "region", "Regi\u00f3n",
]


# ---------------------------------------------------------------------------
# Private helpers
# ---------------------------------------------------------------------------


def _find_column(df: pd.DataFrame, aliases: List[str]) -> Optional[str]:
    """Return the first column name from *aliases* that exists in *df*.

    Args:
        df: DataFrame whose columns are searched.
        aliases: Candidate column name strings, tried in order.

    Returns:
        Matching column name, or ``None`` if none found.
    """
    for alias in aliases:
        if alias in df.columns:
            return alias
    return None


def _find_neto_column(df: pd.DataFrame) -> Optional[str]:
    """Detect the ``NETO <MES>`` column automatically from column names.

    Looks for a column whose name matches the pattern ``NETO <word>``
    (case-insensitive), which the manager uses for the 60% net target.

    Args:
        df: DataFrame to search.

    Returns:
        Column name if found, else ``None``.
    """
    for col in df.columns:
        if _NETO_MES_PATTERN.match(str(col)):
            return col
    return None


def _find_mes_column(df: pd.DataFrame) -> Optional[str]:
    """Detect the gross-month column (e.g. ``NOVIEMBRE``) from column names.

    Args:
        df: DataFrame to search.

    Returns:
        Column name if found, else ``None``.
    """
    for col in df.columns:
        if str(col).strip().upper() in _MES_NAMES:
            return col
    return None


_IGNORED_NAMES = {"NOMBRE", "TOTAL", "TOTALES", "TOTAL GENERAL", "NAN"}


def _detect_budget_sheet(xl: pd.ExcelFile) -> tuple[str, bool]:
    """Dynamically locate the budget sheet inside an Excel workbook.

    Checks ``Hoja2`` first for backward compatibility with manager workbooks,
    then scans all sheets in ``xl.sheet_names`` for a table containing a
    ``Nombre`` column and a ventas/month target column.

    Returns:
        Tuple ``(sheet_name, is_manager_format)``.
    """
    def _classify_sheet(sheet_name: str) -> Optional[bool]:
        try:
            probe = xl.parse(sheet_name, header=0, nrows=5)
        except Exception:
            return None
        if probe.empty and len(probe.columns) == 0:
            return None

        cols = [str(c).strip() for c in probe.columns]
        has_nombre = any(c.upper() == "NOMBRE" for c in cols)
        if not has_nombre:
            return None

        has_canonical = (
            _find_column(probe, _COL_VENTAS_ALIASES) is not None
            and _find_column(probe, _COL_ACTIVACION_ALIASES) is not None
            and _find_column(probe, _COL_SKUS_ALIASES) is not None
        )
        if has_canonical:
            return False  # canonical format

        has_manager = (
            _find_mes_column(probe) is not None
            or _find_neto_column(probe) is not None
            or _find_column(probe, _COL_VENTAS_ALIASES) is not None
        )
        if has_manager:
            return True  # manager format

        return None

    if "Hoja2" in xl.sheet_names:
        kind = _classify_sheet("Hoja2")
        if kind is not None:
            return "Hoja2", kind

    for sheet_name in xl.sheet_names:
        kind = _classify_sheet(sheet_name)
        if kind is not None:
            return sheet_name, kind

    raise MaintenanceError(
        f"No se encontró ninguna hoja válida de presupuestos. Hojas disponibles: {xl.sheet_names}",
        detail="load_presupuestos",
    )


def _parse_manager_sheet(df: pd.DataFrame) -> Dict[str, BudgetRecord]:
    """Parse a DataFrame from the manager's monthly budget sheet (Hoja2).

    Expects columns: ``Nombre``, ``Zona``, ``Región``, a gross-month column
    (e.g. ``NOVIEMBRE``), a ``NETO <MES>`` column, ``Presup. Activación``,
    ``Presup. SKUs``.

    The ``NETO <MES>`` value is used as ``presup_ventas`` (the 60% net target
    used in all KPI computations).  If that column is missing, falls back to
    the gross-month column.

    Args:
        df: DataFrame read from the manager's budget sheet.

    Returns:
        Dictionary mapping upper-cased stripped vendor name → BudgetRecord.

    Raises:
        MaintenanceError: If neither a ventas nor region column can be found.
    """
    # --- Nombre column --------------------------------------------------
    col_nombre: Optional[str] = _COL_NOMBRE if _COL_NOMBRE in df.columns else df.columns[0]

    # --- Ventas: prefer columna del mes (columna D, e.g. NOVIEMBRE) ------
    # Prioridad: 1) Nombre del mes (e.g. 'NOVIEMBRE') o columna D (índice 3)
    col_ventas: Optional[str] = _find_mes_column(df)
    if col_ventas is None and len(df.columns) > 3:
        # Columna D directa
        col_ventas = df.columns[3]
    if col_ventas is None:
        col_ventas = _find_neto_column(df)
    if col_ventas is None:
        col_ventas = _find_column(df, _COL_VENTAS_ALIASES)
    if col_ventas is None:
        raise MaintenanceError(
            "No se encontró columna de ventas/presupuesto en la hoja del gerente. "
            "Se esperaba un nombre de mes (e.g. 'NOVIEMBRE') en la columna D.",
            detail="load_presupuestos",
        )

    # --- Activación -----------------------------------------------------
    col_activacion: Optional[str] = _find_column(df, _COL_ACTIVACION_ALIASES)
    # --- SKUs -----------------------------------------------------------
    col_skus: Optional[str] = _find_column(df, _COL_SKUS_ALIASES)
    # --- Region ---------------------------------------------------------
    col_region: Optional[str] = _find_column(df, _COL_REGION_ALIASES)
    # --- Zona -----------------------------------------------------------
    col_zona: Optional[str] = _find_column(df, ["Zona", "ZONA", "zona", "zona_comercial"])

    logger.info(
        "Manager budget sheet columns detected → ventas='%s', activacion='%s', "
        "skus='%s', region='%s', zona='%s'",
        col_ventas, col_activacion, col_skus, col_region, col_zona,
    )

    # Drop rows where Nombre is blank / NaN (includes the totals footer row)
    df = df.copy()
    df[col_nombre] = df[col_nombre].astype(str).str.strip()
    df = df[df[col_nombre].notna() & (df[col_nombre] != "") & (df[col_nombre].str.lower() != "nan")]

    # Coerce numerics
    for col in filter(None, [col_ventas, col_activacion, col_skus]):
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)

    result: Dict[str, BudgetRecord] = {}
    for _, row in df.iterrows():
        name = str(row[col_nombre]).strip()
        if not name or name.upper() in _IGNORED_NAMES:
            continue

        # Normalización de alias conocidos entre presupuesto y Odoo ERP
        if name.upper().strip() == "AMILCAR LEON":
            name = "AMILCAR LEON(BOLIVAR)"

        key = name.upper().strip()
        region_val = str(row[col_region]).strip().upper() if col_region and pd.notna(row.get(col_region)) else ""
        zona_val = str(row[col_zona]).strip() if col_zona and pd.notna(row.get(col_zona)) and str(row[col_zona]).strip().lower() != "nan" else ""
        result[key] = BudgetRecord(
            vendor_name=name,
            presup_ventas=float(row[col_ventas]) if col_ventas else 0.0,
            presup_activacion=float(row[col_activacion]) if col_activacion else 0.0,
            presup_skus=float(row[col_skus]) if col_skus else 0.0,
            region=region_val,
            zona=zona_val,
        )

    logger.info("Manager budget sheet parsed: %d vendors.", len(result))
    return result


def _parse_canonical_sheet(df: pd.DataFrame) -> Dict[str, BudgetRecord]:
    """Parse a DataFrame in the canonical presupuestos format.

    The canonical format is the one saved by :func:`save_presupuestos_config`
    with columns: ``Nombre``, ``VENTAS``, ``ACTIVACIÓN``, ``SKU``, ``Region``.

    Args:
        df: DataFrame from the canonical budget file.

    Returns:
        Dictionary mapping upper-cased stripped vendor name → BudgetRecord.

    Raises:
        MaintenanceError: If required columns are missing.
    """
    col_nombre: Optional[str] = _COL_NOMBRE if _COL_NOMBRE in df.columns else None
    if col_nombre is None:
        raise MaintenanceError(
            "Columna 'Nombre' no encontrada en el archivo canónico de presupuestos.",
            detail="load_presupuestos",
        )

    col_ventas = _find_column(df, _COL_VENTAS_ALIASES)
    col_activacion = _find_column(df, _COL_ACTIVACION_ALIASES)
    col_skus = _find_column(df, _COL_SKUS_ALIASES)
    col_region = _find_column(df, _COL_REGION_ALIASES)
    col_zona = _find_column(df, ["Zona", "ZONA", "zona", "zona_comercial"])

    missing = [n for n, c in [("VENTAS", col_ventas), ("ACTIVACION", col_activacion), ("SKU", col_skus)] if c is None]
    if missing:
        raise MaintenanceError(
            f"Columnas no encontradas en presupuestos canónico: {missing}",
            detail="load_presupuestos",
        )

    df = df.copy()
    df[col_nombre] = df[col_nombre].astype(str).str.strip()
    df = df[df[col_nombre].notna() & (df[col_nombre] != "") & (df[col_nombre].str.lower() != "nan")]

    for col in filter(None, [col_ventas, col_activacion, col_skus]):
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)

    result: Dict[str, BudgetRecord] = {}
    for _, row in df.iterrows():
        name = str(row[col_nombre]).strip()
        if not name or name.upper() in _IGNORED_NAMES:
            continue
        key = name.upper()
        region_val = str(row[col_region]).strip().upper() if col_region and pd.notna(row.get(col_region)) else ""
        zona_val = str(row[col_zona]).strip() if col_zona and pd.notna(row.get(col_zona)) and str(row[col_zona]).strip().lower() != "nan" else ""
        result[key] = BudgetRecord(
            vendor_name=name,
            presup_ventas=float(row[col_ventas]),
            presup_activacion=float(row[col_activacion]),
            presup_skus=float(row[col_skus]),
            region=region_val,
            zona=zona_val,
        )

    return result


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------


def load_presupuestos(path: str | Path) -> Dict[str, BudgetRecord]:
    """Load vendor budget targets from the manager's monthly Excel file.

    Automatically detects the file format:

    * **Manager format** (e.g. ``NOVIEMBRE_2026.xlsx``): Contains a ``Hoja2``
      sheet with columns ``Nombre``, ``Zona``, ``Región``, ``NOVIEMBRE``,
      ``NETO NOV``, ``Presup. Activación``, ``Presup. SKUs``.  The
      ``NETO NOV`` (60 % net) value is used as ``presup_ventas``.

    * **Canonical format** (``data/presupuestos.xlsx`` saved by this module):
      Columns ``Nombre``, ``VENTAS``, ``ACTIVACIÓN``, ``SKU``, ``Region``.

    Args:
        path: Path to the Excel file (any ``.xlsx``).

    Returns:
        Dictionary mapping normalised vendor name (stripped, upper-cased) to a
        :class:`~core.models.BudgetRecord`.

    Raises:
        MaintenanceError: If the file cannot be parsed or mandatory columns are
            missing after format detection.

    Example::

        budgets = load_presupuestos("/mnt/shares/NOVIEMBRE_2026.xlsx")
        print(budgets["MARIA GARCIA"].presup_ventas)
    """
    path = Path(path)
    logger.info("Loading Presupuestos from: %s", path)

    if not path.exists():
        raise MaintenanceError(
            f"El archivo de presupuestos no existe: {path}",
            detail="load_presupuestos",
        )

    try:
        xl = pd.ExcelFile(path, engine="openpyxl")
    except Exception as exc:
        raise MaintenanceError(
            f"No se pudo abrir el archivo '{path.name}': {exc}",
            detail="load_presupuestos",
        ) from exc

    sheet_name, is_manager = _detect_budget_sheet(xl)
    logger.info("Detected %s format; reading sheet '%s'.", "manager" if is_manager else "canonical", sheet_name)
    try:
        df = xl.parse(sheet_name, header=0)
    except Exception as exc:
        raise MaintenanceError(
            f"Error leyendo hoja '{sheet_name}' de '{path.name}': {exc}",
            detail="load_presupuestos",
        ) from exc

    if is_manager:
        return _parse_manager_sheet(df)
    return _parse_canonical_sheet(df)


def save_presupuestos_config(
    presupuestos: Dict[str, BudgetRecord],
    config_path: Path,
) -> None:
    """Persist the loaded budget dictionary to an Excel file.

    The saved file uses the canonical column names expected by
    :func:`core.etl.read_presupuestos`, so it can be re-loaded on the next
    run without requiring the manager's file.

    Args:
        presupuestos: Mapping from vendor key (upper-cased nombre) to
            :class:`~core.models.BudgetRecord`, as returned by
            :func:`load_presupuestos`.
        config_path: Destination ``.xlsx`` file path.  Parent directory is
            created if it does not exist.

    Raises:
        MaintenanceError: If the file cannot be written.

    Example::

        save_presupuestos_config(budgets, Path("data/presupuestos.xlsx"))
    """
    config_path = Path(config_path)
    config_path.parent.mkdir(parents=True, exist_ok=True)

    rows = [
        {
            "Nombre": rec.vendor_name,
            "Zona": getattr(rec, "zona", ""),
            "VENTAS": rec.presup_ventas,
            "ACTIVACIÓN": rec.presup_activacion,
            "SKU": rec.presup_skus,
            "Region": rec.region,
        }
        for rec in presupuestos.values()
    ]

    df = pd.DataFrame(rows)
    try:
        df.to_excel(config_path, index=False, engine="openpyxl")
        logger.info(
            "Presupuestos config saved: %s (%d vendors)", config_path, len(rows)
        )
    except Exception as exc:
        raise MaintenanceError(
            f"No se pudo guardar la configuración de presupuestos: {exc}",
            detail="save_presupuestos_config",
        ) from exc


def load_presupuestos_from_config(config_path: Path) -> Dict[str, BudgetRecord]:
    """Load vendor budgets from the application's persisted configuration file.

    This is the fast-path for subsequent runs: instead of asking the user to
    provide the manager's file again, the application reads the canonically
    formatted file saved by :func:`save_presupuestos_config`.

    Args:
        config_path: Path to ``data/presupuestos.xlsx`` (or equivalent).

    Returns:
        Dictionary mapping upper-cased vendor name to
        :class:`~core.models.BudgetRecord`, or an empty dict if the file does
        not exist.

    Raises:
        MaintenanceError: If the file exists but cannot be parsed.

    Example::

        budgets = load_presupuestos_from_config(Path("data/presupuestos.xlsx"))
        if not budgets:
            budgets = load_presupuestos(manager_file)
    """
    config_path = Path(config_path)

    if not config_path.exists():
        logger.info(
            "Presupuestos config not found at '%s'; returning empty dict.", config_path
        )
        return {}

    try:
        result = load_presupuestos(str(config_path))
        logger.info(
            "Presupuestos loaded from config: %d vendors", len(result)
        )
        return result
    except MaintenanceError as exc:
        raise MaintenanceError(
            f"Error leyendo presupuestos de configuración '{config_path.name}': {exc}",
            detail="load_presupuestos_from_config",
        ) from exc


def sync_zonas_with_presupuestos_detailed(
    zonas_path: Path | str,
    presupuestos: Dict[str, BudgetRecord],
) -> Dict[str, List[str]]:
    """Synchronise ``data/zonas.xlsx`` with the loaded monthly budgets.

    Performs three actions:
    1. **Updates** ``Zona`` and ``Región`` for existing vendors when they
       changed in the new budget file.
    2. **Adds** new vendors present in the budget that are not yet in
       ``zonas.xlsx`` (and not covered by ``VENDOR_ALIAS``).
    3. **Detects** vendors registered in ``zonas.xlsx`` (excluding Gerencia)
       that are no longer present in the new budget file.

    Returns:
        Dictionary with keys ``"added"``, ``"updated"``, and ``"removed"``,
        each mapping to a list of human-readable strings.
    """
    import config

    summary: Dict[str, List[str]] = {"added": [], "updated": [], "removed": []}
    zonas_path = Path(zonas_path)
    if not zonas_path.exists():
        logger.warning("sync_zonas_with_presupuestos: Archivo '%s' no existe.", zonas_path)
        return summary

    try:
        df_zonas = pd.read_excel(zonas_path)
    except Exception as exc:
        logger.warning("No se pudo leer '%s' para sincronización: %s", zonas_path, exc)
        return summary

    if config.COL_ZONA_NOMBRE not in df_zonas.columns:
        logger.warning("Columna '%s' no encontrada en '%s'.", config.COL_ZONA_NOMBRE, zonas_path)
        return summary

    for _col in (config.COL_ZONA_ZONA, config.COL_ZONA_REGION):
        if _col in df_zonas.columns:
            df_zonas[_col] = df_zonas[_col].astype(object)

    # Build lookup from canonical upper-cased name -> BudgetRecord (resolving aliases)
    alias_upper = {k.upper().strip(): v.upper().strip() for k, v in config.VENDOR_ALIAS.items()}
    pres_by_canonical: Dict[str, BudgetRecord] = {}
    for k, rec in presupuestos.items():
        norm_k = k.upper().strip()
        canonical_k = alias_upper.get(norm_k, norm_k)
        pres_by_canonical[canonical_k] = rec

    existing_names: set[str] = set()
    modified = False

    def _clean_str(val: object) -> str:
        if val is None or (isinstance(val, float) and pd.isna(val)):
            return ""
        s = str(val).strip()
        return "" if s.lower() == "nan" else s

    # 1. Inspect existing rows in zonas.xlsx for updates & missing vendors
    for idx, row in df_zonas.iterrows():
        raw_name = _clean_str(row.get(config.COL_ZONA_NOMBRE))
        if not raw_name:
            continue
        norm_name = raw_name.upper()
        canonical_name = alias_upper.get(norm_name, norm_name)
        existing_names.add(norm_name)
        existing_names.add(canonical_name)

        rec = pres_by_canonical.get(canonical_name)
        if rec is None:
            # Check if this is Gerencia/Dirección (excluded from budget comparison)
            cur_reg = _clean_str(row.get(config.COL_ZONA_REGION)).upper()
            cur_cod = _clean_str(row.get(config.COL_ZONA_CODIGO)).upper()
            if "GERENCIA" not in norm_name and cur_reg != "GERENCIA" and not cur_cod.startswith("GMMC"):
                summary["removed"].append(raw_name)
            continue

        changes: list[str] = []

        # Update Zona if changed
        new_zona = _clean_str(getattr(rec, "zona", ""))
        if new_zona and config.COL_ZONA_ZONA in df_zonas.columns:
            cur_zona = _clean_str(row.get(config.COL_ZONA_ZONA))
            if new_zona.lstrip("0") != cur_zona.lstrip("0") or (not cur_zona and new_zona):
                df_zonas.at[idx, config.COL_ZONA_ZONA] = new_zona
                changes.append(f"Zona: {cur_zona or '—'} → {new_zona}")
                modified = True

        # Update Región if changed and valid
        new_region = _clean_str(rec.region).upper()
        if new_region and new_region in config.REGIONES and config.COL_ZONA_REGION in df_zonas.columns:
            cur_region = _clean_str(row.get(config.COL_ZONA_REGION)).upper()
            if new_region != cur_region:
                df_zonas.at[idx, config.COL_ZONA_REGION] = new_region
                changes.append(f"Región: {cur_region or '—'} → {new_region}")
                modified = True

        if changes:
            summary["updated"].append(f"{raw_name} ({', '.join(changes)})")

    # Also treat aliases as covered if their canonical target is present
    for alias_src, canonical in config.VENDOR_ALIAS.items():
        if canonical.upper().strip() in existing_names:
            existing_names.add(alias_src.upper().strip())

    max_code_num = 0
    if config.COL_ZONA_CODIGO in df_zonas.columns:
        for c in df_zonas[config.COL_ZONA_CODIGO].dropna():
            m = re.search(r"(\d+)", str(c))
            if m:
                max_code_num = max(max_code_num, int(m.group(1)))

    new_rows: list[dict] = []

    for key, budget_rec in presupuestos.items():
        norm_key = key.upper().strip()
        canonical_target = (
            config.VENDOR_ALIAS.get(budget_rec.vendor_name)
            or config.VENDOR_ALIAS.get(norm_key)
        )
        if norm_key in existing_names or (
            canonical_target and canonical_target.upper().strip() in existing_names
        ):
            continue

        # Found a new vendor!
        max_code_num += 1
        new_code = f"VMMC-{max_code_num:02d}"
        v_name = budget_rec.vendor_name
        v_zona = getattr(budget_rec, "zona", "") or ""
        v_region = (budget_rec.region or config.DEFAULT_REGION).upper().strip()
        if v_region not in config.REGIONES:
            v_region = config.DEFAULT_REGION

        new_rows.append(
            {
                config.COL_ZONA_NOMBRE: v_name,
                config.COL_ZONA_ZONA: v_zona,
                config.COL_ZONA_CORREO: "",
                config.COL_ZONA_CODIGO: new_code,
                config.COL_ZONA_REGION: v_region,
            }
        )
        existing_names.add(norm_key)
        summary["added"].append(v_name)

    if new_rows or modified:
        try:
            if new_rows:
                df_new = pd.DataFrame(new_rows)
                df_updated = pd.concat([df_zonas, df_new], ignore_index=True)
            else:
                df_updated = df_zonas
            df_updated.to_excel(zonas_path, index=False, engine="openpyxl")
            logger.info(
                "sync_zonas_with_presupuestos: %d agregados, %d actualizados, %d ya no están en presupuesto.",
                len(summary["added"]),
                len(summary["updated"]),
                len(summary["removed"]),
            )
        except Exception as exc:
            logger.warning(
                "No se pudo escribir en '%s' al sincronizar vendedores: %s",
                zonas_path,
                exc,
            )

    return summary


def sync_zonas_with_presupuestos(
    zonas_path: Path | str,
    presupuestos: Dict[str, BudgetRecord],
) -> List[str]:
    """Synchronise ``data/zonas.xlsx`` with presupuestos and return added names."""
    return sync_zonas_with_presupuestos_detailed(zonas_path, presupuestos)["added"]

