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
    resolve_origin_context,
)
from src.fase1.config_manager import ConfigManager, ContextConfig
from src.fase1.excel_reader import ExcelFormatError, read_mobilvendor_excel
from src.fase1.exporter import export_comparison_to_excel
from src.fase1.filters import (
    RANGO_AYER,
    RANGO_MES,
    RANGO_SEMANA,
    RANGO_TODOS,
    get_date_range,
)
from src.fase1.pending_store import PendingOriginStore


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
        ContextConfig(1, "flores", "u1", "p1"),
        ContextConfig(2, "Roco 2013", "u2", "p2"),
        ContextConfig(3, "Agrofer", "u3", "p3"),
    ]

    excel1 = _build_mobilvendor_excel(
        tmp_path / "c1_flores.xlsx",
        [
            # 1. YA TRASLADADA creada el LUNES en flores y trasladada en Roco 2013 el MIÉRCOLES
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
            # 5. DEVOLUCION REAL con "error de facturacion" -> coincide con Roco 2013 pero monto difiere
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
            # 8. YA TRASLADADA contra Agrofer
            {
                "Id": 108,
                "Código": "DEV-108",
                "Comentario": "@ cambio por caja rota",
                "Fecha de creación": miercoles_str,
                "Estatus": "Completo",
                "Cliente": "J-55443322-0",
                "Cliente (Nombre)": "DISTRIBUIDORA ESTE",
                "Cliente (Identificación)": "J-55443322-0",
                "Canal de venta": "APP",
                "Total": 210.00,
                "Razón": "DEVOLUCION",
            },
            # 9. ANULADO EN ORIGEN (en flores)
            {
                "Id": 109,
                "Código": "DEV-109",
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

    excel2 = _build_mobilvendor_excel(
        tmp_path / "c2_roco.xlsx",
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
            # Devolución exclusiva de Roco 2013 (no existe en flores) -> NO debe aparecer en la tabla
            {
                "Id": 203,
                "Código": "DEV-203",
                "Comentario": "@ solo en roco y agrofer",
                "Fecha de creación": ayer_str,
                "Estatus": "Completo",
                "Cliente": "J-77778888-1",
                "Cliente (Nombre)": "CLIENTE ROCO",
                "Cliente (Identificación)": "J-77778888-1",
                "Canal de venta": "APP",
                "Total": 75.00,
                "Razón": "DEVOLUCION",
            },
        ],
    )

    excel3 = _build_mobilvendor_excel(
        tmp_path / "c3_agrofer.xlsx",
        [
            # Equivalente de DEV-108 en Agrofer -> YA TRASLADADA
            {
                "Id": 301,
                "Código": "DEV-301",
                "Comentario": "@ cambio por caja rota",
                "Fecha de creación": ayer_str,
                "Estatus": "Completo",
                "Cliente": "J-55443322-0",
                "Cliente (Nombre)": "DISTRIBUIDORA ESTE",
                "Cliente (Identificación)": "J-55443322-0",
                "Canal de venta": "WEB",
                "Total": 210.00,
                "Razón": "DEVOLUCION",
            },
            # Coincide con DEV-203 de Roco 2013, pero ninguno está en flores -> NO debe cruzarse ni mostrarse
            {
                "Id": 302,
                "Código": "DEV-302",
                "Comentario": "@ solo en roco y agrofer",
                "Fecha de creación": ayer_str,
                "Estatus": "Completo",
                "Cliente": "J-77778888-1",
                "Cliente (Nombre)": "CLIENTE ROCO",
                "Cliente (Identificación)": "J-77778888-1",
                "Canal de venta": "WEB",
                "Total": 75.00,
                "Razón": "DEVOLUCION",
            },
        ],
    )

    result = compare_three_excels(contexts, [excel1, excel2, excel3], reference_today=hoy)
    s = result.summary

    assert s.fecha_inicio == lunes_semana
    assert s.fecha_fin == ayer
    assert s.fecha_hoy == hoy
    assert s.contexto_origen_nombre == "flores"
    assert s.contextos_destino_nombres == ["Roco 2013", "Agrofer"]
    # Semana sin hoy: flores tiene 7 filas (5 válidas + 2 descuentos), Roco 3 válidas, Agrofer 2 válidas -> 12
    assert s.total_leidos_semana == 12
    assert s.descuentos_descartados == 2
    # Solo se comparan las devoluciones válidas de flores (5)
    assert s.devoluciones_validas == 5
    assert s.pendientes_por_trasladar == 1  # DEV-102
    assert s.ya_trasladadas == 2            # DEV-101 (vs Roco 2013) y DEV-108 (vs Agrofer)
    assert s.discrepancias == 1             # DEV-105 (vs Roco 2013)
    assert s.anulados_en_origen == 1        # DEV-109
    assert s.sin_cruce_destinos == 2        # DEV-203 (Roco 2013) y DEV-302 (Agrofer)

    unmatched_by_code = {r.codigo: r for r in result.unmatched_targets}
    assert set(unmatched_by_code.keys()) == {"DEV-203", "DEV-302"}
    assert unmatched_by_code["DEV-203"].contexto_nombre == "Roco 2013"
    assert unmatched_by_code["DEV-302"].contexto_nombre == "Agrofer"

    # Registros de flores sin coincidencia en Roco 2013 ni Agrofer (excluye anulados)
    assert [r.codigo for r in result.unmatched_origin] == ["DEV-102"]
    origin_unm = result.unmatched_origin[0]
    assert origin_unm.contexto_origen == "flores"
    assert origin_unm.estado == ESTADO_PENDIENTE
    assert origin_unm.cliente_codigo == "J-12345678-9"
    assert origin_unm.datos_excel.get("Código") == "DEV-102"
    assert origin_unm.datos_excel.get("Total") == 85.5

    store = PendingOriginStore(tmp_path / "flores_sin_coincidencia.json")
    saved_json = store.save(result)
    assert saved_json.is_file()
    payload = store.load_payload()
    assert payload["contexto_origen"] == "flores"
    assert payload["total_registros"] == 1
    assert payload["total_pendientes"] == 1
    loaded_origin = store.load()
    assert len(loaded_origin) == 1
    assert loaded_origin[0].codigo == "DEV-102"
    assert loaded_origin[0].datos_excel.get("Cliente (Nombre)") == "INVERSIONES NORTE"

    by_code = {r.codigo: r for r in result.rows}
    assert len(result.rows) == 5
    assert all(r.contexto_origen == "flores" for r in result.rows)
    assert by_code["DEV-101"].estado == ESTADO_TRASLADADA
    assert "Roco 2013 (DEV-201)" in by_code["DEV-101"].contextos_cruce
    assert by_code["DEV-108"].estado == ESTADO_TRASLADADA
    assert "Agrofer (DEV-301)" in by_code["DEV-108"].contextos_cruce
    assert by_code["DEV-102"].estado == ESTADO_PENDIENTE
    assert by_code["DEV-105"].estado == ESTADO_DISCREPANCIA
    assert by_code["DEV-109"].estado == ESTADO_ANULADO
    # Registros de otros días o exclusivos de Roco/Agrofer no aparecen en la tabla
    assert "DEV-106" not in by_code
    assert "DEV-107" not in by_code
    assert "DEV-201" not in by_code
    assert "DEV-203" not in by_code
    assert "DEV-302" not in by_code

    # Caso borde: incluso si 'flores' no está en la posición 1, sigue siendo el origen
    reordered_contexts = [
        ContextConfig(1, "Agrofer", "u3", "p3"),
        ContextConfig(2, "Flores", "u1", "p1"),
        ContextConfig(3, "Roco 2013", "u2", "p2"),
    ]
    assert resolve_origin_context(reordered_contexts).nombre == "Flores"
    res_reordered = compare_three_excels(reordered_contexts, [excel3, excel1, excel2], reference_today=hoy)
    assert res_reordered.summary.contexto_origen_nombre == "Flores"
    assert len(res_reordered.rows) == 5
    assert all(r.contexto_origen == "Flores" for r in res_reordered.rows)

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
    assert wb.sheetnames == ["Comparación", "Sin cruce en origen", "Resumen"]
    ws_comp = wb["Comparación"]
    assert ws_comp.max_row == 6  # 1 header + 5 rows (solo origen flores)
    ws_unm = wb["Sin cruce en origen"]
    assert ws_unm.max_row == 3   # 1 header + 2 rows (DEV-203 y DEV-302)
    wb.close()


def test_date_range_modes_ayer_semana_mes_todos(tmp_path: Path) -> None:
    # Lunes 14/12/2026:
    # - 'semana' -> lunes 14 a domingo 13 (sin días cerrados)
    # - 'ayer' -> domingo 13 únicamente
    # - 'mes' -> últimos 30 días cerrando ayer (14/11/2026 al 13/12/2026)
    # - 'todos' -> todos los registros del archivo (incluye hoy 14/12 y fechas viejas)
    hoy = date(2026, 12, 14)
    ayer = date(2026, 12, 13)
    hace_10_dias = date(2026, 12, 4)
    hace_30_dias = date(2026, 11, 14)   # Límite exacto de últimos 30 días
    hace_31_dias = date(2026, 11, 13)   # Fuera de últimos 30 días

    assert get_date_range(RANGO_AYER, hoy) == (ayer, ayer, hoy)
    assert get_date_range(RANGO_SEMANA, hoy) == (hoy, ayer, hoy)
    assert get_date_range(RANGO_MES, hoy) == (hace_30_dias, ayer, hoy)
    assert get_date_range(RANGO_TODOS, hoy) == (None, None, hoy)

    with pytest.raises(ValueError):
        get_date_range("invalido", hoy)

    contexts = [
        ContextConfig(1, "flores", "u1", "p1"),
        ContextConfig(2, "Roco 2013", "u2", "p2"),
        ContextConfig(3, "Agrofer", "u3", "p3"),
    ]

    def _row(codigo: str, fecha: date, rif: str, comentario: str, total: float = 100.0) -> dict:
        return {
            "Id": codigo,
            "Código": codigo,
            "Comentario": comentario,
            "Concepto": "DEVOLUCION EN VENTA",
            "Fecha de creación": fecha.strftime("%d/%m/%Y") + " 10:00:00",
            "Estatus": "Completo",
            "Cliente": rif,
            "Cliente (Nombre)": f"Cliente {codigo}",
            "Cliente (Identificación)": rif,
            "Canal de venta": "APP",
            "Total": total,
            "Razón": "DEVOLUCION",
        }

    excel1 = _build_mobilvendor_excel(
        tmp_path / "f1.xlsx",
        [
            _row("DEV-HOY", hoy, "J-1001", "@ de hoy"),
            _row("DEV-AYER", ayer, "J-1002", "@ de ayer"),
            _row("DEV-10D", hace_10_dias, "J-1003", "@ hace 10 dias"),
            _row("DEV-30D", hace_30_dias, "J-1004", "@ limite 30 dias"),
            _row("DEV-31D", hace_31_dias, "J-1005", "@ hace 31 dias"),
        ],
    )
    excel2 = _build_mobilvendor_excel(
        tmp_path / "f2.xlsx",
        [
            _row("ROC-AYER", ayer, "J-1002", "@ de ayer"),
        ],
    )
    excel3 = _build_mobilvendor_excel(
        tmp_path / "f3.xlsx",
        [
            _row("AGR-HOY", hoy, "J-1001", "@ de hoy"),
        ],
    )

    # 1. Hasta ayer -> solo DEV-AYER (y se cruza con ROC-AYER)
    res_ayer = compare_three_excels(contexts, [excel1, excel2, excel3], reference_today=hoy, date_range_mode=RANGO_AYER)
    assert res_ayer.summary.fecha_inicio == ayer
    assert res_ayer.summary.fecha_fin == ayer
    assert res_ayer.summary.date_range_mode == RANGO_AYER
    assert [r.codigo for r in res_ayer.rows] == ["DEV-AYER"]
    assert res_ayer.rows[0].estado == ESTADO_TRASLADADA

    # 2. Hasta la semana (lunes sin días cerrados previos) -> 0
    res_sem = compare_three_excels(contexts, [excel1, excel2, excel3], reference_today=hoy, date_range_mode=RANGO_SEMANA)
    assert res_sem.summary.total_leidos_semana == 0
    assert res_sem.rows == []

    # 3. Hasta el mes completo (últimos 30 días sin hoy) -> DEV-AYER, DEV-10D, DEV-30D
    res_mes = compare_three_excels(contexts, [excel1, excel2, excel3], reference_today=hoy, date_range_mode=RANGO_MES)
    assert res_mes.summary.fecha_inicio == hace_30_dias
    assert res_mes.summary.fecha_fin == ayer
    assert {r.codigo for r in res_mes.rows} == {"DEV-AYER", "DEV-10D", "DEV-30D"}

    # 4. Revisar todos -> los 5 registros de flores (incluyendo DEV-HOY y DEV-31D)
    res_todos = compare_three_excels(contexts, [excel1, excel2, excel3], reference_today=hoy, date_range_mode=RANGO_TODOS)
    assert res_todos.summary.fecha_inicio is None
    assert res_todos.summary.fecha_fin is None
    assert res_todos.summary.date_range_mode == RANGO_TODOS
    assert {r.codigo for r in res_todos.rows} == {"DEV-HOY", "DEV-AYER", "DEV-10D", "DEV-30D", "DEV-31D"}
    by_code_todos = {r.codigo: r for r in res_todos.rows}
    assert by_code_todos["DEV-HOY"].estado == ESTADO_TRASLADADA

    # Verificar exportación con modo 'todos' (sin fecha_inicio/fecha_fin)
    out_todos = tmp_path / "salida_todos.xlsx"
    export_comparison_to_excel(res_todos, out_todos)
    assert out_todos.is_file()
    wb_todos = openpyxl.load_workbook(out_todos)
    assert wb_todos["Comparación"].max_row == 6
    assert "Todos los registros del Excel" in str(wb_todos["Resumen"]["B4"].value)
    wb_todos.close()
