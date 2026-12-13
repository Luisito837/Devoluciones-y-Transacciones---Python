"""Pruebas unitarias e integración para la Fase 1."""

from __future__ import annotations

from datetime import date, datetime, timedelta
from pathlib import Path

import openpyxl
import pytest

from src.fase1.comparator import (
    ESTADO_ANULADO,
    ESTADO_DISCREPANCIA,
    ESTADO_PENDIENTE,
    ESTADO_TRASLADADA,
    compare_three_excels,
    extract_comment_display_and_key,
    normalize_rif,
    parse_amount,
)
from src.fase1.config_manager import ConfigManager, ContextConfig
from src.fase1.excel_reader import ExcelFormatError, read_mobilvendor_excel
from src.fase1.exporter import export_comparison_to_excel


MOBILVENDOR_HEADERS = [
    "Id",
    "Concept code",
    "Concept origin",
    "Concepto",
    "Código",
    "Comentario",
    "Fecha de creación",
    "Tipo",
    "Estatus",
    "Cliente",
    "Cliente (Nombre)",
    "Cliente (Identificación)",
    "Dirección",
    "Lista de precios",
    "Lista de precios (Nombre)",
    "Bodega de destino",
    "Bodega de destino (Nombre)",
    "Canal de venta",
    "Canal de venta (Nombre)",
    "Usuario",
    "Usuario (Nombre)",
    "Oficina",
    "Oficina (Nombre)",
    "Base de IVA 16%",
    "Valor de IVA 16%",
    "Subtotal",
    "Descuento, %",
    "Descuento",
    "Impuestos",
    "Total",
    "Numero de Control",
    "Referencia",
    "Fecha de ingreso",
    "Características",
    "Razón",
    "Reporte Tributario",
    "Ruta",
    "Referencia (Datos)",
    "Estatus de proceso",
]


def _build_mobilvendor_excel(path: Path, rows: list[dict], metadata_rows: int = 8) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    for i in range(metadata_rows):
        if i == 0:
            ws.append(["Salida: Reporte Excel"])
        elif i == 1:
            ws.append(["Título: * Devoluciones Mobilvendor"])
        else:
            ws.append([f"Meta línea {i + 1}"])

    ws.append(MOBILVENDOR_HEADERS)
    for row_data in rows:
        ws.append([row_data.get(col, "") for col in MOBILVENDOR_HEADERS])

    wb.save(path)
    return path


def test_config_manager_persistence(tmp_path: Path) -> None:
    cfg_path = tmp_path / "config_contextos.json"
    mgr = ConfigManager(cfg_path)
    assert not mgr.is_configured()

    contexts = [
        ContextConfig(1, "Empresa A", "USER_A", "PASS_A"),
        ContextConfig(2, "Empresa B", "USER_B", "PASS_B"),
        ContextConfig(3, "Empresa C", "USER_C", "PASS_C"),
    ]
    mgr.save(contexts)
    assert mgr.is_configured()

    loaded = mgr.load()
    assert [c.nombre for c in loaded] == ["Empresa A", "Empresa B", "Empresa C"]
    assert [c.usuario for c in loaded] == ["USER_A", "USER_B", "USER_C"]
    assert [c.clave for c in loaded] == ["PASS_A", "PASS_B", "PASS_C"]

    with pytest.raises(ValueError):
        mgr.save([ContextConfig(1, "Empresa A", "", "123")] + contexts[1:])


def test_normalizations() -> None:
    assert normalize_rif("050326175") == "50326175"
    assert normalize_rif("V-05032617-5") == "50326175"
    assert normalize_rif("J-00012345-9") == "123459"
    assert normalize_rif("E-0010") == "10"

    disp, key = extract_comment_display_and_key(
        "SERIE B00001865&/ /@ error de serie en facturacion.",
        "REF-99",
    )
    assert disp == "@ error de serie en facturacion."
    _, key2 = extract_comment_display_and_key("@error de serie en facturación", "")
    assert key == key2

    _, key_ref = extract_comment_display_and_key("", "FAC-00123")
    assert key_ref == "fac-00123"

    assert parse_amount("1.234,56") == pytest.approx(1234.56)
    assert parse_amount("1,234.56") == pytest.approx(1234.56)
    assert parse_amount(250.5) == pytest.approx(250.5)


def test_dynamic_header_detection_and_invalid_excel(tmp_path: Path) -> None:
    # Encabezado en fila 12 (metadata_rows=11) en vez de fila 9
    xlsx = _build_mobilvendor_excel(
        tmp_path / "shifted.xlsx",
        [
            {
                "Id": 1,
                "Código": "DEV-001",
                "Fecha de creación": "11/12/2026 16:39:03",
                "Estatus": "Completo",
                "Cliente": "050326175",
                "Cliente (Identificación)": "050326175",
                "Total": 100.0,
            }
        ],
        metadata_rows=11,
    )
    df, header_idx = read_mobilvendor_excel(xlsx)
    assert header_idx == 11
    assert len(df) == 1
    assert df.loc[0, "Cliente (Identificación)"] == "050326175"

    bad_wb = openpyxl.Workbook()
    bad_ws = bad_wb.active
    bad_ws.append(["Columna A", "Columna B"])
    bad_path = tmp_path / "bad.xlsx"
    bad_wb.save(bad_path)
    with pytest.raises(ExcelFormatError):
        read_mobilvendor_excel(bad_path)


def test_strict_filters_and_three_context_comparison(tmp_path: Path) -> None:
    # Domingo 13/12/2026 -> Semana actual sin hoy: Lunes 07/12/2026 al Sábado 12/12/2026
    hoy = date(2026, 12, 13)
    lunes_semana = date(2026, 12, 7)
    miercoles_semana = date(2026, 12, 9)
    ayer = hoy - timedelta(days=1)          # Sábado 12/12/2026
    semana_pasada = date(2026, 12, 6)       # Domingo anterior (debe excluirse)

    lunes_str = lunes_semana.strftime("%d/%m/%Y") + " 08:30:00"
    miercoles_str = miercoles_semana.strftime("%d/%m/%Y") + " 11:00:00"
    ayer_str = ayer.strftime("%d/%m/%Y") + " 10:15:00"
    hoy_str = hoy.strftime("%d/%m/%Y") + " 09:00:00"
    semana_pasada_str = semana_pasada.strftime("%d/%m/%Y") + " 18:45:00"

    contexts = [
        ContextConfig(1, "Contexto 1", "u1", "p1"),
        ContextConfig(2, "Contexto 2", "u2", "p2"),
        ContextConfig(3, "Contexto 3", "u3", "p3"),
    ]

    excel1 = _build_mobilvendor_excel(
        tmp_path / "c1.xlsx",
        [
            # 1. YA TRASLADADA creada el LUNES y trasladada en c2 el MIÉRCOLES (cruce en la semana)
            {
                "Id": 101,
                "Código": "DEV-101",
                "Comentario": "SERIE B00001865&/ /@ error de serie en facturacion.",
                "Concepto": "DEVOLUCION EN VENTA",
                "Fecha de creación": lunes_str,
                "Estatus": "Completo",
                "Cliente": "050326175",
                "Cliente (Nombre)": "COMERCIAL FLORES",
                "Cliente (Identificación)": "050326175",
                "Canal de venta": "APP",
                "Total": 150.00,
                "Razón": "DEVOLUCION",
            },
            # 2. PENDIENTE POR TRASLADAR (ayer sábado, APP, DEVOLUCION, Completo, sin cruce)
            {
                "Id": 102,
                "Código": "DEV-102",
                "Comentario": "FAC 991 @ mercancia dañada",
                "Concepto": "DEVOLUCION EN VENTA",
                "Fecha de creación": datetime(ayer.year, ayer.month, ayer.day, 14, 20, 0),
                "Estatus": "Completo",
                "Cliente": "J-12345678-9",
                "Cliente (Nombre)": "INVERSIONES NORTE",
                "Cliente (Identificación)": "J-12345678-9",
                "Canal de venta": "APP",
                "Total": 85.50,
                "Razón": "DEVOLUCION",
            },
            # 3. DESCUENTO FINANCIERO por Razón -> debe descartarse
            {
                "Id": 103,
                "Código": "NC-103",
                "Comentario": "Descuento financiero cliente",
                "Concepto": "NOTA CREDITO",
                "Fecha de creación": ayer_str,
                "Estatus": "Completo",
                "Cliente": "050326175",
                "Total": 20.00,
                "Razón": "DESCFINANCIERO",
            },
            # 4. DESCUENTO por Comentario (PRONTO PAGO) aunque Razón == DEVOLUCION -> debe descartarse
            {
                "Id": 104,
                "Código": "NC-104",
                "Comentario": "DESCUENTO PRONTO PAGO FACTURA 88",
                "Concepto": "DEVOLUCION",
                "Fecha de creación": miercoles_str,
                "Estatus": "Completo",
                "Cliente": "050326175",
                "Total": 12.00,
                "Razón": "DEVOLUCION",
            },
            # 5. DEVOLUCION REAL con "error de facturacion" -> NO debe descartarse
            {
                "Id": 105,
                "Código": "DEV-105",
                "Comentario": "@ error de facturacion en unidades",
                "Concepto": "DEVOLUCION EN VENTA",
                "Fecha de creación": ayer_str,
                "Estatus": "Completo",
                "Cliente": "V-99887766-1",
                "Cliente (Nombre)": "BODEGON SUR",
                "Cliente (Identificación)": "V-99887766-1",
                "Canal de venta": "APP",
                "Total": 40.00,
                "Razón": "DEVOLUCION",
            },
            # 6. Registro de HOY -> debe ignorarse completamente
            {
                "Id": 106,
                "Código": "DEV-106",
                "Comentario": "@ hoy no entra",
                "Fecha de creación": hoy_str,
                "Estatus": "Completo",
                "Cliente": "050326175",
                "Canal de venta": "APP",
                "Total": 500.00,
                "Razón": "DEVOLUCION",
            },
            # 7. Registro de SEMANA PASADA -> debe ignorarse completamente
            {
                "Id": 107,
                "Código": "DEV-107",
                "Comentario": "@ semana pasada no entra",
                "Fecha de creación": semana_pasada_str,
                "Estatus": "Completo",
                "Cliente": "050326175",
                "Canal de venta": "APP",
                "Total": 300.00,
                "Razón": "DEVOLUCION",
            },
        ],
    )

    excel2 = _build_mobilvendor_excel(
        tmp_path / "c2.xlsx",
        [
            # Equivalente de DEV-101 registrado el MIÉRCOLES con diferencia de 0.03 -> YA TRASLADADA
            {
                "Id": 201,
                "Código": "DEV-201",
                "Comentario": "@ error de serie en facturacion.",
                "Fecha de creación": miercoles_str,
                "Estatus": "Completo",
                "Cliente": "V-05032617-5",
                "Cliente (Nombre)": "COMERCIAL FLORES",
                "Cliente (Identificación)": "V-05032617-5",
                "Canal de venta": "WEB",
                "Total": 150.03,
                "Razón": "DEVOLUCION",
            },
            # Coincide con DEV-105 pero difiere en monto (> 0.05) -> REVISAR DISCREPANCIA
            {
                "Id": 202,
                "Código": "DEV-202",
                "Comentario": "@ error de facturacion en unidades",
                "Fecha de creación": ayer_str,
                "Estatus": "Completo",
                "Cliente": "998877661",
                "Cliente (Nombre)": "BODEGON SUR",
                "Cliente (Identificación)": "998877661",
                "Canal de venta": "WEB",
                "Total": 45.00,
                "Razón": "DEVOLUCION",
            },
        ],
    )

    excel3 = _build_mobilvendor_excel(
        tmp_path / "c3.xlsx",
        [
            # ANULADO EN ORIGEN
            {
                "Id": 301,
                "Código": "DEV-301",
                "Comentario": "@ producto vencido",
                "Fecha de creación": lunes_str,
                "Estatus": "Anulado",
                "Cliente": "E-00445566",
                "Cliente (Nombre)": "ABASTO CENTRAL",
                "Cliente (Identificación)": "E-00445566",
                "Canal de venta": "APP",
                "Total": 60.00,
                "Razón": "DEVOLUCION",
            },
        ],
    )

    result = compare_three_excels(contexts, [excel1, excel2, excel3], reference_today=hoy)
    s = result.summary

    assert s.fecha_inicio == lunes_semana
    assert s.fecha_fin == ayer
    assert s.fecha_hoy == hoy
    # Semana sin hoy: c1 tiene 5 filas (3 válidas + 2 descuentos), c2 tiene 2 válidas, c3 tiene 1 válida -> 8
    assert s.total_leidos_semana == 8
    assert s.descuentos_descartados == 2
    assert s.devoluciones_validas == 6
    assert s.pendientes_por_trasladar == 1  # DEV-102
    assert s.ya_trasladadas == 2            # DEV-101 y DEV-201
    assert s.discrepancias == 2             # DEV-105 y DEV-202
    assert s.anulados_en_origen == 1        # DEV-301

    by_code = {r.codigo: r for r in result.rows}
    assert by_code["DEV-101"].estado == ESTADO_TRASLADADA
    assert by_code["DEV-201"].estado == ESTADO_TRASLADADA
    assert by_code["DEV-102"].estado == ESTADO_PENDIENTE
    assert by_code["DEV-105"].estado == ESTADO_DISCREPANCIA
    assert by_code["DEV-202"].estado == ESTADO_DISCREPANCIA
    assert by_code["DEV-301"].estado == ESTADO_ANULADO
    assert "DEV-106" not in by_code
    assert "DEV-107" not in by_code

    # Caso borde Lunes: semana actual sin hoy no tiene días previos aún
    lunes_sig = date(2026, 12, 14)
    res_lunes = compare_three_excels(contexts, [excel1, excel2, excel3], reference_today=lunes_sig)
    assert res_lunes.summary.total_leidos_semana == 0
    assert res_lunes.rows == []

    # Exportar a Excel y verificar estructura
    out_xlsx = tmp_path / "salida.xlsx"
    export_comparison_to_excel(result, out_xlsx)
    assert out_xlsx.is_file()

    wb = openpyxl.load_workbook(out_xlsx)
    assert wb.sheetnames == ["Comparación", "Resumen"]
    ws_comp = wb["Comparación"]
    assert ws_comp.max_row == 7  # 1 header + 6 rows
    wb.close()
