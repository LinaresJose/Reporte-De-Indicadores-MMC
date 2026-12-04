"""tests/test_budget_loader.py — Tests for maintenance/budget_loader.py."""
from __future__ import annotations

import tempfile
from pathlib import Path
import pandas as pd
import pytest

from core.models import BudgetRecord
from maintenance.budget_loader import (
    sync_zonas_with_presupuestos,
    sync_zonas_with_presupuestos_detailed,
    save_presupuestos_config,
    load_presupuestos,
)


class TestSyncZonasWithPresupuestos:
    def test_adds_new_vendor_to_zonas(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp_zonas = Path(tmpdir) / "zonas.xlsx"
            df_init = pd.DataFrame([
                {
                    "Nombre": "VENDEDOR A",
                    "Zona": "100",
                    "Correo": "a@empresa.com",
                    "Codigo": "VMMC-01",
                    "Región": "CAPITAL",
                }
            ])
            df_init.to_excel(tmp_zonas, index=False)

            pres = {
                "VENDEDOR A": BudgetRecord(
                    vendor_name="VENDEDOR A",
                    presup_activacion=10,
                    presup_skus=50,
                    presup_ventas=10000,
                    region="CAPITAL",
                    zona="100",
                ),
                "NUEVO VENDEDOR": BudgetRecord(
                    vendor_name="NUEVO VENDEDOR",
                    presup_activacion=15,
                    presup_skus=80,
                    presup_ventas=20000,
                    region="OCCIDENTE",
                    zona="200",
                ),
            }

            added = sync_zonas_with_presupuestos(tmp_zonas, pres)
            assert added == ["NUEVO VENDEDOR"]

            df_updated = pd.read_excel(tmp_zonas)
            assert len(df_updated) == 2
            row_new = df_updated[df_updated["Nombre"] == "NUEVO VENDEDOR"].iloc[0]
            assert row_new["Zona"] == 200 or str(row_new["Zona"]) == "200"
            assert row_new["Región"] == "OCCIDENTE"
            assert row_new["Codigo"] == "VMMC-02"

    def test_does_not_duplicate_existing_vendors(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp_zonas = Path(tmpdir) / "zonas.xlsx"
            df_init = pd.DataFrame([
                {
                    "Nombre": "VENDEDOR A",
                    "Zona": "100",
                    "Correo": "a@empresa.com",
                    "Codigo": "VMMC-01",
                    "Región": "CAPITAL",
                }
            ])
            df_init.to_excel(tmp_zonas, index=False)

            pres = {
                "VENDEDOR A": BudgetRecord(
                    vendor_name="VENDEDOR A",
                    presup_activacion=10,
                    presup_skus=50,
                    presup_ventas=10000,
                    region="CAPITAL",
                ),
            }

            added = sync_zonas_with_presupuestos(tmp_zonas, pres)
            assert added == []

            df_check = pd.read_excel(tmp_zonas)
            assert len(df_check) == 1

    def test_updates_zona_region_and_reports_removed(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp_zonas = Path(tmpdir) / "zonas.xlsx"
            df_init = pd.DataFrame([
                {
                    "Nombre": "VENDEDOR A",
                    "Zona": "100",
                    "Correo": "a@empresa.com",
                    "Codigo": "VMMC-01",
                    "Región": "CAPITAL",
                },
                {
                    "Nombre": "VENDEDOR B",
                    "Zona": "200",
                    "Correo": "b@empresa.com",
                    "Codigo": "VMMC-02",
                    "Región": "OCCIDENTE",
                },
            ])
            df_init.to_excel(tmp_zonas, index=False)

            pres = {
                "VENDEDOR A": BudgetRecord(
                    vendor_name="VENDEDOR A",
                    presup_activacion=10,
                    presup_skus=50,
                    presup_ventas=10000,
                    region="CENTRO",
                    zona="107",
                ),
                "VENDEDOR C": BudgetRecord(
                    vendor_name="VENDEDOR C",
                    presup_activacion=12,
                    presup_skus=60,
                    presup_ventas=15000,
                    region="ANDES",
                    zona="211",
                ),
            }

            res = sync_zonas_with_presupuestos_detailed(tmp_zonas, pres)
            assert res["added"] == ["VENDEDOR C"]
            assert len(res["updated"]) == 1
            assert "VENDEDOR A" in res["updated"][0]
            assert res["removed"] == ["VENDEDOR B"]

            df_check = pd.read_excel(tmp_zonas)
            row_a = df_check[df_check["Nombre"] == "VENDEDOR A"].iloc[0]
            assert str(row_a["Zona"]) == "107"
            assert row_a["Región"] == "CENTRO"
