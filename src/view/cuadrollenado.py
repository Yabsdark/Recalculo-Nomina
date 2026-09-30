from __future__ import annotations
from pathlib import Path
from decimal import Decimal, ROUND_HALF_UP
import sys
import xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell


def _project_root() -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS).resolve()  # type: ignore[attr-defined]
    return Path(__file__).resolve().parents[2]


def _norm(s: object) -> str:
    return str(s or "").strip().casefold()


def _norm_periodo(p: object) -> str:
    s = str(p or "").strip().casefold()
    s = s.replace("días", "dias")
    s = " ".join(s.split())
    if not s:
        return ""
    if "quincenal" in s:
        return "QUINCENAL"
    if "semanal" in s:
        return "SEMANAL"
    if "mensual" in s:
        return "MENSUAL"
    if "anual" in s:
        return "ANUAL"
    if "10" in s and "dia" in s:
        return "10 días"
    return s.upper()


def _to_float(v: object) -> float | None:
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "")
    try:
        return float(s)
    except Exception:
        return None


def _leer_tabla_isr_bloque(ws, header_row: int, base_col: int) -> list[list[float]]:
    """Lee un bloque ISR desde una hoja abierta (openpyxl worksheet)."""
    filas: list[list[float]] = []
    r = header_row + 1

    while r <= ws.max_row:
        v_lim_inf = ws.cell(row=r, column=base_col).value
        v_lim_sup = ws.cell(row=r, column=base_col + 1).value
        v_cuota = ws.cell(row=r, column=base_col + 2).value
        v_porc = ws.cell(row=r, column=base_col + 3).value

        lim_inf = _to_float(v_lim_inf)
        cuota = _to_float(v_cuota)
        porc = _to_float(v_porc)

        # En algunos Excel, el porcentaje puede venir como fracción (ej. 0.0192)
        # pero en la tabla impresa se muestra como 1.92.
        if porc is not None and 0 < porc < 1:
            porc = porc * 100

        lim_sup = _to_float(v_lim_sup)
        if lim_sup is None and isinstance(v_lim_sup, str) and "en adelante" in _norm(v_lim_sup):
            lim_sup = 99999999.0

        # Saltar filas de símbolos ($, %) u otras
        if lim_inf is None or lim_sup is None or cuota is None or porc is None:
            if filas:
                break
            r += 1
            continue

        filas.append([lim_inf, lim_sup, cuota, porc])
        r += 1

    return filas


def _encontrar_bloques_isr(ws) -> dict[str, tuple[int, int]]:
    """Encuentra los bloques ISR por periodo.

    Regresa: {PERIODO: (header_row, base_col)} donde header_row es la fila del
    encabezado "Límite inferior" y base_col su columna.
    """
    periodos = ["SEMANAL", "10 días", "QUINCENAL", "MENSUAL", "ANUAL"]
    found: dict[str, tuple[int, int]] = {}

    for row in range(1, min(250, ws.max_row) + 1):
        for col in range(1, ws.max_column + 1):
            if _norm(ws.cell(row=row, column=col).value) != _norm("Límite inferior"):
                continue

            # Buscar hacia arriba si hay un titulo de periodo
            for up in range(max(1, row - 15), row):
                val = ws.cell(row=up, column=col).value
                n = _norm(val)
                for p in periodos:
                    if n == _norm(p):
                        # Normaliza "10 días" a la forma mostrada
                        key = p
                        if key not in found:
                            found[key] = (row, col)
                        break
                if any(_norm(p) == n for p in periodos):
                    break
    return found


def _leer_tablas_isr_desde_tabla_xlsx() -> dict[str, list[list[float]]]:
    """Lee todas las tablas ISR desde TABLA.xlsx (si existe).

    Devuelve: {PERIODO: [[Lim Inf, Cuota Fija, Porcent, Lim Sup], ...]}
    """
    excel_path = _project_root() / "TABLA.xlsx"
    if not excel_path.exists():
        return {}

    try:
        import openpyxl
    except Exception:
        return {}

    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    try:
        ws = wb["TABLA"] if "TABLA" in wb.sheetnames else wb.active
        bloques = _encontrar_bloques_isr(ws)

        out: dict[str, list[list[float]]] = {}
        for periodo, (header_row, base_col) in bloques.items():
            filas = _leer_tabla_isr_bloque(ws, header_row, base_col)
            if filas:
                out[periodo] = filas
        return out
    finally:
        try:
            wb.close()
        except Exception:
            pass


def _leer_subsidio_empleo_desde_tabla_xlsx() -> list[list[object]]:
    """Lee la tabla de 'SUBSIDIO PARA EL EMPLEO' desde TABLA.xlsx (si existe).

    Devuelve filas: [[desde, hasta, subsidio], ...]
    (hasta puede ser str 'En adelante')
    """
    excel_path = _project_root() / "TABLA.xlsx"
    if not excel_path.exists():
        return []

    try:
        import openpyxl
    except Exception:
        return []

    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    try:
        ws = wb["TABLA"] if "TABLA" in wb.sheetnames else wb.active

        title_cell = None
        for r in range(1, min(400, ws.max_row) + 1):
            for c in range(1, ws.max_column + 1):
                v = ws.cell(r, c).value
                if isinstance(v, str) and "subsidio" in v.casefold() and "empleo" in v.casefold():
                    title_cell = (r, c)
                    break
            if title_cell:
                break

        if not title_cell:
            return []

        r0, c0 = title_cell
        # Los datos empiezan típicamente 3 filas abajo y 0-2 columnas a la derecha.
        rows: list[list[object]] = []
        for r in range(r0 + 3, min(r0 + 40, ws.max_row) + 1):
            desde = ws.cell(r, c0).value
            hasta = ws.cell(r, c0 + 1).value
            sub = ws.cell(r, c0 + 2).value
            if desde is None and hasta is None and sub is None:
                if rows:
                    break
                continue
            if desde is None:
                continue
            rows.append([desde, hasta, sub])

        return rows
    finally:
        try:
            wb.close()
        except Exception:
            pass

def q2(x):
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))

def generar_excel_consolidado(datos_empleados: list, output_path: Path, sheet_name: str = "70-2-4"):
    """
        Genera un solo Excel con todos los empleados en la hoja "CalculoISR".
        - 4 cuadros por fila (se apilan hacia abajo).
        - Separación: 3 columnas y 3 filas.
        - Percepciones dinámicas: usa data["percepciones"] si existe.
            Cada percepción debe traer: concepto, gravado, exento.
        - Fórmulas en INGLÉS (OOXML) para evitar #NOMBRE? en Excel.
    """
    wb = xlsxwriter.Workbook(str(output_path))
    ws = wb.add_worksheet(sheet_name)
    
    # ---------------------------
    # HOJA TABLAS (Datos Globales)
    # ---------------------------
    ws_tbl = wb.add_worksheet("TABLAS")

    # ===========================
    # TABLAS ISR (bonito para imprimir)
    # ===========================
    tablas = _leer_tablas_isr_desde_tabla_xlsx()
    if not tablas:
        # Fallback mínimo si no existe TABLA.xlsx
        tablas = {
            "QUINCENAL": [
                [0.01, 368.10, 0.00, 1.92],
                [368.11, 3124.35, 7.05, 6.40],
                [3124.36, 5490.75, 183.45, 10.88],
                [5490.76, 6382.80, 441.00, 16.00],
                [6382.81, 7641.90, 583.65, 17.92],
                [7641.91, 15412.80, 809.25, 21.36],
                [15412.81, 24292.65, 2469.15, 23.52],
                [24292.66, 46378.50, 4557.75, 30.00],
                [46378.51, 61838.10, 11183.40, 32.00],
                [61838.11, 185514.30, 16130.55, 34.00],
                [185514.31, 99999999.00, 58180.35, 35.00],
            ]
        }

    # Formatos para TABLAS (impresión)
    hdr_box = wb.add_format({"font_name": "Arial", "font_size": 10, "bold": True, "border": 1, "align": "center", "valign": "vcenter"})
    hdr_isr = wb.add_format({"font_name": "Arial", "font_size": 10, "bold": True, "italic": True})
    hdr_periodo = wb.add_format({"font_name": "Arial", "font_size": 10, "bold": True})
    hdr_wrap = wb.add_format({"font_name": "Arial", "font_size": 9, "border": 1, "align": "center", "valign": "vcenter", "text_wrap": True})
    sym_fmt = wb.add_format({"font_name": "Arial", "font_size": 9, "border": 1, "align": "center", "valign": "vcenter"})
    money_fmt = wb.add_format({"font_name": "Arial", "font_size": 9, "border": 1, "num_format": "#,##0.00", "align": "right", "valign": "vcenter"})
    pct_fmt = wb.add_format({"font_name": "Arial", "font_size": 9, "border": 1, "num_format": "0.00", "align": "right", "valign": "vcenter"})
    text_cell = wb.add_format({"font_name": "Arial", "font_size": 9, "border": 1, "align": "left", "valign": "vcenter"})

    # Ajustes de página (para que al imprimir se vea similar)
    ws_tbl.set_landscape()
    ws_tbl.fit_to_pages(1, 0)
    ws_tbl.set_print_scale(100)
    ws_tbl.center_horizontally()
    ws_tbl.hide_gridlines(2)

    # Column widths base (los bloques ajustan sus columnas explícitamente)
    for col in range(0, 80):
        ws_tbl.set_column(col, col, 2.2)

    def _write_isr_block(periodo: str, col0: int, filas: list[list[float]]) -> tuple[int, int]:
        # Ajuste de anchos (por bloque)
        ws_tbl.set_column(col0 + 0, col0 + 0, 12)
        ws_tbl.set_column(col0 + 1, col0 + 1, 12)
        ws_tbl.set_column(col0 + 2, col0 + 2, 10)
        ws_tbl.set_column(col0 + 3, col0 + 3, 13)

        # Alturas para encabezados
        ws_tbl.set_row(5, 42)
        ws_tbl.set_row(6, 42)
        ws_tbl.set_row(7, 16)

        # Estructura visual:
        # row 0: año
        # row 2: periodo
        # row 4: ISR
        # row 5-6: headers (percent header merged)
        # row 7: symbols
        # row 8..: data
        ws_tbl.write(2, col0, periodo, hdr_periodo)
        ws_tbl.write(4, col0, "ISR", hdr_isr)

        # Encabezados (2 filas)
        ws_tbl.merge_range(5, col0 + 0, 6, col0 + 0, "Límite inferior", hdr_wrap)
        ws_tbl.merge_range(5, col0 + 1, 6, col0 + 1, "Límite superior", hdr_wrap)
        ws_tbl.merge_range(5, col0 + 2, 6, col0 + 2, "Cuota fija", hdr_wrap)
        ws_tbl.merge_range(
            5,
            col0 + 3,
            6,
            col0 + 3,
            "Por ciento\npara aplicarse\nsobre\nel excedente\ndel límite\ninferior",
            hdr_wrap,
        )

        # Símbolos
        ws_tbl.write(7, col0 + 0, "$", sym_fmt)
        ws_tbl.write(7, col0 + 1, "$", sym_fmt)
        ws_tbl.write(7, col0 + 2, "$", sym_fmt)
        ws_tbl.write(7, col0 + 3, "%", sym_fmt)

        # Datos
        first = 8
        for i, (lim_inf, lim_sup, cuota, porc) in enumerate(filas):
            r = first + i
            ws_tbl.write_number(r, col0 + 0, float(lim_inf), money_fmt)

            # Mostrar "En adelante" si viene el tope artificial
            if float(lim_sup) >= 99999999.0:
                ws_tbl.write(r, col0 + 1, "En adelante", text_cell)
            else:
                ws_tbl.write_number(r, col0 + 1, float(lim_sup), money_fmt)

            ws_tbl.write_number(r, col0 + 2, float(cuota), money_fmt)
            ws_tbl.write_number(r, col0 + 3, float(porc), pct_fmt)

        last_row = first + len(filas) - 1
        return first, last_row

    # Año (caja)
    ws_tbl.merge_range(0, 1, 0, 2, "2025", hdr_box)

    # Mapa de columnas para que se vea como en tu imagen
    # (dejando espacios entre bloques para que no queden "pegados")
    colmap = {
        "SEMANAL": 1,     # B
        "10 días": 8,     # I
        "QUINCENAL": 15,  # P
        "MENSUAL": 22,    # W
        "ANUAL": 29,      # AD
    }

    # Escribir todos los bloques disponibles
    block_ranges: dict[str, tuple[int, int, int]] = {}
    for periodo, col0 in colmap.items():
        filas = tablas.get(periodo)
        if not filas:
            continue
        r1, r2 = _write_isr_block(periodo, col0, filas)
        block_ranges[periodo] = (r1, r2, col0)

    # Definir un área de impresión que incluya tablas y subsidio
    if block_ranges:
        max_r = max(r2 for (_r1, r2, _c0) in block_ranges.values())
        max_c = max(c0 + 3 for (_r1, _r2, c0) in block_ranges.values())
        # un poco de margen hacia abajo para encabezados
        ws_tbl.print_area(0, 0, max_r + 2, max_c + 2)

    # Subsidio para el empleo (si existe en TABLA.xlsx)
    subsidio_rows = _leer_subsidio_empleo_desde_tabla_xlsx()
    if subsidio_rows:
        # Ubicación: debajo de ANUAL
        sub_row0 = 24
        sub_col0 = colmap.get("ANUAL", 26)
        ws_tbl.merge_range(sub_row0, sub_col0, sub_row0, sub_col0 + 2, "SUBSIDIO  PARA EL EMPLEO", hdr_periodo)
        ws_tbl.write_row(sub_row0 + 1, sub_col0, ["PARA INGRESOS DE", "HASTA INGRESOS DE", "CANTIDAD DE SUBSIDIO AL EMPLEO SEMANAL"], hdr_wrap)
        ws_tbl.write_row(sub_row0 + 2, sub_col0, ["$", "$", "$"], sym_fmt)
        for i, (desde, hasta, sub) in enumerate(subsidio_rows):
            r = sub_row0 + 3 + i
            d = _to_float(desde)
            h = _to_float(hasta)
            s = _to_float(sub)
            if d is not None:
                ws_tbl.write_number(r, sub_col0 + 0, float(d), money_fmt)
            else:
                ws_tbl.write(r, sub_col0 + 0, str(desde), text_cell)
            if isinstance(hasta, str) and "en adelante" in _norm(hasta):
                ws_tbl.write(r, sub_col0 + 1, "En adelante", text_cell)
            elif h is not None:
                ws_tbl.write_number(r, sub_col0 + 1, float(h), money_fmt)
            else:
                ws_tbl.write(r, sub_col0 + 1, str(hasta or ""), text_cell)
            if s is not None:
                ws_tbl.write_number(r, sub_col0 + 2, float(s), money_fmt)
            else:
                ws_tbl.write(r, sub_col0 + 2, str(sub or ""), text_cell)

    # Rangos por periodo (para fórmulas por empleado)
    tabla_ranges: dict[str, str] = {}
    for periodo, (p_first, p_last, p_col0) in block_ranges.items():
        tabla_ranges[periodo] = (
            f"TABLAS!{xl_rowcol_to_cell(p_first, p_col0, True, True)}:"
            f"{xl_rowcol_to_cell(p_last, p_col0 + 3, True, True)}"
        )

    default_periodo = "QUINCENAL" if "QUINCENAL" in tabla_ranges else (next(iter(tabla_ranges.keys())) if tabla_ranges else "")
    default_range = tabla_ranges.get(default_periodo, "")

    # ---------------------------
    # FORMATOS
    # ---------------------------
    ACC2 = r"_" + "(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)"
    ACC4 = r"_" + "(* #,##0.0000_);_(* (#,##0.0000);_(* \"-\"??_);_(@_)"
    ACC2_ALT = r"_-* #,##0.00_-;\-* #,##0.00_-;_-* \"-\"??_-;_-@_-"

    base = wb.add_format({"font_name": "Arial", "font_size": 9})
    bold = wb.add_format({"font_name": "Arial", "font_size": 9, "bold": True})
    bold_center = wb.add_format({"font_name": "Arial", "font_size": 9, "bold": True, "align": "center", "valign": "vcenter"})
    center = wb.add_format({"font_name": "Arial", "font_size": 9, "align": "center", "valign": "vcenter"})
    
    right_acc2 = wb.add_format({"font_name": "Arial", "font_size": 9, "num_format": ACC2, "align": "right", "valign": "vcenter", "text_wrap": True})
    right_acc2_alt = wb.add_format({"font_name": "Arial", "font_size": 9, "num_format": ACC2_ALT, "align": "right", "valign": "vcenter", "text_wrap": True})
    right_acc4 = wb.add_format({"font_name": "Arial", "font_size": 9, "num_format": ACC4, "align": "right", "valign": "vcenter", "text_wrap": True})
    right_acc2_bold = wb.add_format({"font_name": "Arial", "font_size": 9, "bold": True, "num_format": ACC2, "align": "right", "valign": "vcenter"})
    
    b4_fmt = wb.add_format({"font_name": "Arial", "font_size": 9, "border": 1})
    
    name_hdr = wb.add_format({
        "font_name": "Arial", "font_size": 9, "bold": True,
        "bg_color": "#FFFF00", "border": 1,
        "align": "center", "valign": "vcenter", "text_wrap": True
    })
    
    hdr_sub = wb.add_format({"font_name": "Arial", "font_size": 9, "align": "center", "valign": "vcenter", "text_wrap": True})
    
    # Azul para TOTAL (mantiene formato contable con "-" en ceros)
    input_blue_total = wb.add_format({
        "font_name": "Arial", "font_size": 9,
        "num_format": ACC2, "align": "right", "valign": "vcenter",
        "bg_color": "#83CCEB", "text_wrap": True
    })
    # Azul para EXENTO (muestra 0.00 en ceros, como lo pides)
    ACC2_SHOW_ZERO = r"#,##0.00;(#,##0.00);0.00;@"
    input_blue_exento = wb.add_format({
        "font_name": "Arial", "font_size": 9,
        "num_format": ACC2_SHOW_ZERO, "align": "right", "valign": "vcenter",
        "bg_color": "#83CCEB", "text_wrap": True
    })
    
    top_acc2_bold = wb.add_format({"font_name": "Arial", "font_size": 9, "bold": True, "num_format": ACC2, "align": "right", "valign": "vcenter", "top": 1})
    top_acc2 = wb.add_format({"font_name": "Arial", "font_size": 9, "num_format": ACC2, "align": "right", "valign": "vcenter", "top": 1})
    
    bottom_acc2 = wb.add_format({"font_name": "Arial", "font_size": 9, "num_format": ACC2, "align": "right", "valign": "vcenter", "bottom": 1})
    bottom_acc4 = wb.add_format({"font_name": "Arial", "font_size": 9, "num_format": ACC4, "align": "right", "valign": "vcenter", "bottom": 1})
    
    red_bold_right = wb.add_format({"font_name": "Arial", "font_size": 9, "bold": True, "font_color": "#FF0000", "align": "right", "valign": "vcenter"})
    red_bold_left  = wb.add_format({"font_name": "Arial", "font_size": 9, "bold": True, "font_color": "#FF0000", "align": "left", "valign": "vcenter"})
    blue_bold_center = wb.add_format({"font_name": "Arial", "font_size": 9, "bold": True, "font_color": "#0070C0", "align": "center", "valign": "vcenter"})

    # ---------------------------
    # Layout (cuadrícula)
    # ---------------------------
    BLOCKS_PER_ROW = 4
    GAP_COLS = 3
    GAP_ROWS = 3
    BLOCK_WIDTH_COLS = 7  # A..G
    MIN_PERCEPCIONES_LINES = 4  # conserva el "look" de la cédula; si hay más conceptos, crece

    current_row_base = 0
    max_height_in_row = 0

    for idx_emp, data in enumerate(datos_empleados):
        if idx_emp > 0 and (idx_emp % BLOCKS_PER_ROW) == 0:
            current_row_base += max_height_in_row + GAP_ROWS
            max_height_in_row = 0

        row_base = current_row_base
        col_offset = (idx_emp % BLOCKS_PER_ROW) * (BLOCK_WIDTH_COLS + GAP_COLS)

        no_empleado = str(data.get("no_empleado", ""))
        nombre = str(data.get("nombre", ""))
        isr_retenido = float(data.get("isr_retenido", 0.0))
        ref_str = str(data.get("ref_str", ""))

        periodo_emp = _norm_periodo(data.get("periodo_isr") or data.get("periodo") or "")
        _tabla_isr_range = tabla_ranges.get(periodo_emp) or default_range

        # Fallback legacy (por si no llega percepciones)
        sueldo = float(data.get("sueldo", 0.0))
        vacaciones = float(data.get("vacaciones", 0.0))
        exento_sueldo = float(data.get("exento_sueldo", 0.0))
        exento_vac = float(data.get("exento_vac", 0.0))

        def a1(row_idx: int, col_idx: int) -> str:
            return xl_rowcol_to_cell(row_idx, col_idx)

        def a1_rel(r_rel: int, c_rel: int) -> str:
            return xl_rowcol_to_cell(row_base + r_rel, col_offset + c_rel)

        # Column widths del bloque
        ws.set_column(col_offset + 0, col_offset + 0, 27.44)
        ws.set_column(col_offset + 1, col_offset + 1, 10)
        ws.set_column(col_offset + 2, col_offset + 2, 4)
        ws.set_column(col_offset + 3, col_offset + 4, 12)
        ws.set_column(col_offset + 5, col_offset + 5, 4)
        ws.set_column(col_offset + 6, col_offset + 6, 12)

        # Percepciones dinámicas
        perceps_in = data.get("percepciones")
        perceps = []
        if isinstance(perceps_in, list):
            for p in perceps_in:
                if not isinstance(p, dict):
                    continue
                concepto = str(p.get("concepto") or p.get("Concepto") or "").strip()
                gravado = float(p.get("gravado") or p.get("Gravado") or 0.0)
                exento = float(p.get("exento") or p.get("Exento") or 0.0)
                perceps.append({"concepto": concepto, "gravado": gravado, "exento": exento})

        if not perceps:
            perceps = [
                {"concepto": "Sueldo", "gravado": sueldo, "exento": exento_sueldo},
                {"concepto": "Vacaciones a tiempo", "gravado": vacaciones, "exento": exento_vac},
            ]

        # Padding mínimo para conservar formato
        while len(perceps) < MIN_PERCEPCIONES_LINES:
            perceps.append({"concepto": "", "gravado": 0.0, "exento": 0.0})

        n_lines = len(perceps)
        start_perc_row = row_base + 6  # (A7)
        end_perc_row = start_perc_row + n_lines - 1
        total_row = start_perc_row + n_lines  # Total remuneraciones

        # Excel-calculations rows (offsets conservados vs plantilla original)
        row_lim_inf = total_row + 1
        row_excedente = total_row + 2
        row_tasa = total_row + 3
        row_imp_exc = total_row + 4
        row_cuota = total_row + 5
        row_total_tarifa = total_row + 6
        row_eq_1 = total_row + 7
        row_subsidio = total_row + 8
        row_impuesto_cargo = total_row + 10
        row_subsidio_empleo = total_row + 11
        row_eq_2 = total_row + 12
        row_isr_retenido = total_row + 14
        row_subsidio_pagar = total_row + 15
        row_diferencia = total_row + 16

        # Altura requerida para no encimar filas
        required_height = (row_diferencia - row_base) + 1
        if required_height > max_height_in_row:
            max_height_in_row = required_height

        # Encabezados
        ws.write(row_base + 1, col_offset + 0, "Concepto", bold_center)
        ws.write(row_base + 2, col_offset + 1, "No. Empleado", bold)
        ws.write(row_base + 3, col_offset + 1, no_empleado, b4_fmt)
        ws.merge_range(row_base + 3, col_offset + 3, row_base + 3, col_offset + 6, nombre, name_hdr)

        ws.write(row_base + 4, col_offset + 3, "Total", hdr_sub)
        ws.write(row_base + 4, col_offset + 4, "Gravado", hdr_sub)
        ws.write(row_base + 4, col_offset + 6, "Exento", hdr_sub)

        # Percepciones
        suma_total = 0.0
        suma_grav = 0.0
        suma_exen = 0.0
        for i, p in enumerate(perceps):
            r = start_perc_row + i
            concepto = str(p.get("concepto", ""))
            gravado = float(p.get("gravado", 0.0))
            exento = float(p.get("exento", 0.0))
            suma_grav += gravado
            suma_exen += exento
            suma_total += (gravado + exento)

            ws.write(r, col_offset + 0, concepto, base)
            ws.write_number(r, col_offset + 4, gravado, right_acc2)
            # Exento siempre numérico (si es 0, mostrar 0)
            ws.write_number(r, col_offset + 6, exento, input_blue_exento)
            cell_E = a1(r, col_offset + 4)
            cell_G = a1(r, col_offset + 6)
            ws.write_formula(r, col_offset + 3, f"=+{cell_E}+{cell_G}", input_blue_total, gravado + exento)

        # Rangos SUM dinámicos
        r_D = f"{a1(start_perc_row, col_offset + 3)}:{a1(end_perc_row, col_offset + 3)}"
        r_E = f"{a1(start_perc_row, col_offset + 4)}:{a1(end_perc_row, col_offset + 4)}"
        r_G = f"{a1(start_perc_row, col_offset + 6)}:{a1(end_perc_row, col_offset + 6)}"

        total_rem = q2(suma_total)
        total_grav = q2(suma_grav)
        total_exen = q2(suma_exen)

        # Total remuneraciones
        ws.write(total_row, col_offset + 0, "Total remuneraciones ", base)
        ws.write(total_row, col_offset + 1, ref_str, red_bold_right)
        ws.write_number(total_row, col_offset + 2, 1, blue_bold_center)
        ws.write_formula(total_row, col_offset + 3, f"=SUM({r_D})", top_acc2_bold, total_rem)
        ws.write_formula(total_row, col_offset + 4, f"=SUM({r_E})", top_acc2_bold, total_grav)
        ws.write_formula(total_row, col_offset + 6, f"=SUM({r_G})", top_acc2, total_exen)

        # Fórmulas en inglés (OOXML)
        val_buscado_ref = a1(total_row, col_offset + 4)
        limite_inferior = (
            f"=IF(ISERROR(VLOOKUP({val_buscado_ref},{_tabla_isr_range},1,TRUE)),0,"
            f"VLOOKUP({val_buscado_ref},{_tabla_isr_range},1,TRUE))"
        )
        # Rango ISR en TABLAS: [Lim Inf, Lim Sup, Cuota Fija, Porc]
        tasa_excedente_f = (
            f"=IF(ISERROR(VLOOKUP({val_buscado_ref},{_tabla_isr_range},4,TRUE)),0,"
            f"VLOOKUP({val_buscado_ref},{_tabla_isr_range},4,TRUE)/100)"
        )
        cuota_fija_f = (
            f"=IF(ISERROR(VLOOKUP({val_buscado_ref},{_tabla_isr_range},3,TRUE)),0,"
            f"VLOOKUP({val_buscado_ref},{_tabla_isr_range},3,TRUE))"
        )

        # Referencias E-col dentro del bloque
        cell_E_total = a1(total_row, col_offset + 4)
        cell_E_lim = a1(row_lim_inf, col_offset + 4)
        cell_E_exc = a1(row_excedente, col_offset + 4)
        cell_E_tasa = a1(row_tasa, col_offset + 4)
        cell_E_imp_exc = a1(row_imp_exc, col_offset + 4)
        cell_E_cuota = a1(row_cuota, col_offset + 4)
        cell_E_total_tarifa = a1(row_total_tarifa, col_offset + 4)
        cell_E_subsidio = a1(row_subsidio, col_offset + 4)
        cell_E_impuesto_cargo = a1(row_impuesto_cargo, col_offset + 4)
        cell_E_isr_ret = a1(row_isr_retenido, col_offset + 4)

        # Cálculo ISR
        ws.write(row_lim_inf, col_offset + 0, "Menos límite inferior", base)
        ws.write_formula(row_lim_inf, col_offset + 4, limite_inferior, bottom_acc2)

        ws.write(row_excedente, col_offset + 0, "Excedente del límite inferior", base)
        ws.write_formula(row_excedente, col_offset + 4, f"={cell_E_total}-{cell_E_lim}", right_acc2)

        ws.write(row_tasa, col_offset + 0, "Porcentaje sobre el excedente", base)
        ws.write_formula(row_tasa, col_offset + 4, tasa_excedente_f, bottom_acc4)

        ws.write(row_imp_exc, col_offset + 0, "Impuesto sobre el excedente", base)
        ws.write_formula(row_imp_exc, col_offset + 4, f"={cell_E_exc}*{cell_E_tasa}", right_acc2)

        ws.write(row_cuota, col_offset + 0, "Cuota fija", base)
        ws.write_formula(row_cuota, col_offset + 4, cuota_fija_f, bottom_acc2)

        ws.write(row_total_tarifa, col_offset + 0, "Total impuesto tarifa artículo", bold)
        ws.write_formula(row_total_tarifa, col_offset + 4, f"={cell_E_imp_exc}+{cell_E_cuota}", right_acc2_alt)

        ws.write(row_eq_1, col_offset + 4, "=", center)

        ws.write(row_subsidio, col_offset + 0, "Subsidio para el empleo", base)
        ws.write_number(row_subsidio, col_offset + 4, 0.0, right_acc2_alt)

        ws.write(row_impuesto_cargo, col_offset + 0, "Impuesto a cargo", bold)
        ws.write_formula(row_impuesto_cargo, col_offset + 4, f"={cell_E_total_tarifa}-{cell_E_subsidio}", right_acc2_alt)

        ws.write(row_subsidio_empleo, col_offset + 0, "Subsidio al empleo", base)
        ws.write_formula(
            row_subsidio_empleo,
            col_offset + 4,
            f"=IF({cell_E_subsidio}>{cell_E_total_tarifa},{cell_E_subsidio}-{cell_E_total_tarifa},0)",
            right_acc2,
            0,
        )

        ws.write(row_eq_2, col_offset + 4, "=", center)

        # Retención
        ws.write(row_isr_retenido, col_offset + 0, "ISR Retenido por la CÍA", bold)
        ws.write_number(row_isr_retenido, col_offset + 4, isr_retenido, right_acc2_bold)
        ws.write_number(row_isr_retenido, col_offset + 5, 2, blue_bold_center)
        ws.write(row_isr_retenido, col_offset + 6, ref_str, red_bold_left)

        ws.write(row_subsidio_pagar, col_offset + 0, "Subsidio para el empleo a pagar", base)

        ws.write(row_diferencia, col_offset + 0, "Diferencia", bold)
        ws.write_formula(row_diferencia, col_offset + 4, f"={cell_E_impuesto_cargo}-{cell_E_isr_ret}", right_acc2)

    try:
        wb.close()
    except Exception as e:
        # Si el archivo está abierto en Excel, Windows bloquea la escritura.
        raise RuntimeError(
            f"No se pudo guardar el Excel (¿está abierto?). Ruta: {output_path}. Detalle: {e}"
        )

