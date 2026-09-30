from __future__ import annotations

from pathlib import Path
from typing import Iterable
import importlib.util
import re
import sys

import xlsxwriter
from xlsxwriter.utility import xl_cell_to_rowcol
from xlsxwriter.utility import xl_rowcol_to_cell


def _project_root() -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS).resolve()  # type: ignore[attr-defined]
    return Path(__file__).resolve().parents[2]


def _resolve_path(p: str | Path) -> Path:
    p = Path(p).expanduser()
    if not p.is_absolute():
        p = (_project_root() / p).resolve()
    return p


def _safe_sheet_title(title: str, existing: set[str]) -> str:
    base = " ".join(str(title or "").strip().split())
    if not base:
        base = "Empleado"
    base = base[:31]
    if base not in existing:
        return base
    for i in range(2, 200):
        suf = f" ({i})"
        cand = (base[: 31 - len(suf)] + suf) if len(base) + len(suf) > 31 else (base + suf)
        if cand not in existing:
            return cand
    j = 1
    while True:
        cand = f"Emp{j}"[:31]
        if cand not in existing:
            return cand
        j += 1


def _load_layout_module() -> object:
    """Carga el layout desde src/view/70-2_7.py (nombre no importable por el guion)."""
    candidates = [
        Path(__file__).resolve().parent / "70-2_7.py",
        _project_root() / "src" / "view" / "70-2_7.py",
    ]
    layout_path = next((p for p in candidates if p.exists()), None)
    if not layout_path:
        raise FileNotFoundError(
            "No se encontró el layout 70-2_7.py. Se buscó en: " + ", ".join(str(p) for p in candidates)
        )

    spec = importlib.util.spec_from_file_location("layout_70_2_7", str(layout_path))
    if not spec or not spec.loader:
        raise RuntimeError("No se pudo cargar el layout 70-2_7.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)  # type: ignore[attr-defined]
    return mod


_RE_A1 = re.compile(r"(\$?[A-Z]{1,3})(\$?\d+)")


def _shift_a1(a1: str, *, row_off: int, col_off: int) -> str:
    """Desplaza una referencia A1 conservando $ absolutos.

    Ejemplos:
    - J5  + (0,14) -> X5
    - $L$11 + (24,14) -> $Z$35
    """

    m = _RE_A1.fullmatch(a1)
    if not m:
        return a1

    col_part, row_part = m.group(1), m.group(2)
    col_abs = col_part.startswith("$")
    row_abs = row_part.startswith("$")
    col_letters = col_part[1:] if col_abs else col_part
    row_digits = row_part[1:] if row_abs else row_part

    # Convertir a 0-based
    r0, c0 = xl_cell_to_rowcol(f"{col_letters}{row_digits}")
    r1 = r0 + row_off
    c1 = c0 + col_off
    return xl_rowcol_to_cell(r1, c1, row_abs=row_abs, col_abs=col_abs)


def _shift_formula(formula: str, *, row_off: int, col_off: int) -> str:
    """Desplaza referencias/rangos A1 dentro de una fórmula."""

    if not isinstance(formula, str) or not formula:
        return formula

    # Asegura que empieza con '=' (xlsxwriter lo espera así)
    f = formula

    # 1) Ranges A1:B2
    def repl_range(m: re.Match) -> str:
        left = m.group(1)
        right = m.group(2)
        return f"{_shift_a1(left, row_off=row_off, col_off=col_off)}:{_shift_a1(right, row_off=row_off, col_off=col_off)}"

    f = re.sub(
        r"(\$?[A-Z]{1,3}\$?\d+)\s*:\s*(\$?[A-Z]{1,3}\$?\d+)",
        repl_range,
        f,
    )

    # 2) Single refs
    def repl_single(m: re.Match) -> str:
        return _shift_a1(m.group(0), row_off=row_off, col_off=col_off)

    f = re.sub(r"\$?[A-Z]{1,3}\$?\d+", repl_single, f)
    return f


def _shift_formula_protect(formula: str, *, row_off: int, col_off: int, protect: dict[str, str]) -> str:
    """Desplaza fórmulas, protegiendo literales (p.ej. refs globales) de ser desplazadas."""

    if not isinstance(formula, str) or not formula:
        return formula

    f = formula
    # 1) Sustituye refs protegidas por tokens
    for needle, token in protect.items():
        f = f.replace(needle, token)
    # 2) Desplaza
    f = _shift_formula(f, row_off=row_off, col_off=col_off)
    # 3) Restaura tokens
    for needle, token in protect.items():
        f = f.replace(token, needle)
    return f


def _render_layout(
    ws: xlsxwriter.worksheet.Worksheet,
    fmt_objs: list,
    cells: list[dict],
    *,
    row_off: int = 0,
    col_off: int = 0,
) -> dict[str, int]:
    """Dibuja el layout base usando CELLS con un offset.

    Regresa un mapa {A1_original: fmt_id} para poder re-escribir sin perder formato.
    """

    fmt_by_cell: dict[str, int] = {}
    for item in cells:
        a1 = str(item.get("cell"))
        if not a1:
            continue
        fmt_id = int(item.get("fmt", 0))
        fmt_by_cell[a1] = fmt_id

        r0, c0 = xl_cell_to_rowcol(a1)
        r = r0 + row_off
        c = c0 + col_off
        fmt = fmt_objs[fmt_id]
        t = item.get("type")

        if t == "blank":
            ws.write_blank(r, c, None, fmt)
        elif t == "string":
            ws.write_string(r, c, str(item.get("value", "")), fmt)
        elif t == "number":
            try:
                ws.write_number(r, c, float(item.get("value", 0.0)), fmt)
            except Exception:
                ws.write_number(r, c, 0.0, fmt)
        elif t == "formula":
            raw = str(item.get("value", ""))
            ws.write_formula(r, c, _shift_formula(raw, row_off=row_off, col_off=col_off), fmt)
        else:
            ws.write_blank(r, c, None, fmt)

    return fmt_by_cell


def _write_override(
    ws: xlsxwriter.worksheet.Worksheet,
    fmt_objs: list,
    fmt_by_cell: dict[str, int],
    a1: str,
    value,
    kind: str,
    *,
    row_off: int = 0,
    col_off: int = 0,
    shift_formula: bool = True,
) -> None:
    r0, c0 = xl_cell_to_rowcol(a1)
    r = r0 + row_off
    c = c0 + col_off
    fmt_id = fmt_by_cell.get(a1, 0)
    fmt = fmt_objs[fmt_id]
    if kind == "string":
        ws.write_string(r, c, str(value), fmt)
    elif kind == "number":
        ws.write_number(r, c, float(value), fmt)
    elif kind == "formula":
        if shift_formula:
            ws.write_formula(r, c, _shift_formula(str(value), row_off=row_off, col_off=col_off), fmt)
        else:
            ws.write_formula(r, c, str(value), fmt)
    else:
        ws.write(r, c, value, fmt)


def generar_nomina_tal_cual(
    *,
    plantilla: str | Path = "Libro2.xlsx",
    salida: str | Path = "Calculo_Nomina.xlsx",
    nombre_trabajador: str = "",
    salario_diario: float = 0.0,
    dias_trabajados: float = 0.0,
    uma: float = 108.57,
    hoja: str = "Hoja2",
    descontado: float = 0.0,
) -> str:
    """Genera un Excel (1 hoja) usando el layout del código 70-2_7.py.

    Nota: `plantilla` y `hoja` se aceptan para compatibilidad, pero no se usan.
    """
    _ = (plantilla, hoja)
    salida_path = _resolve_path(salida)
    salida_path.parent.mkdir(parents=True, exist_ok=True)

    mod = _load_layout_module()
    formats = list(getattr(mod, "FORMATS"))
    cells = list(getattr(mod, "CELLS"))

    wb = xlsxwriter.Workbook(str(salida_path))
    ws = wb.add_worksheet("Hoja2")
    fmt_objs = [wb.add_format(f) for f in formats]

    fmt_by_cell = _render_layout(ws, fmt_objs, cells)
    _write_override(ws, fmt_objs, fmt_by_cell, "B4", nombre_trabajador, "string")
    _write_override(ws, fmt_objs, fmt_by_cell, "J5", salario_diario, "number")
    _write_override(ws, fmt_objs, fmt_by_cell, "G17", dias_trabajados, "number")
    _write_override(ws, fmt_objs, fmt_by_cell, "L11", uma, "number")
    _write_override(ws, fmt_objs, fmt_by_cell, "G19", descontado, "number")
    ws.write_formula(45, 9, "=J6")  # J46
    wb.close()
    return str(salida_path)


def generar_nomina_consolidada(
    datos_empleados: Iterable[dict],
    output_path: Path,
    *,
    plantilla: str | Path = "Libro2.xlsx",
    hoja: str = "Hoja2",
    uma_default: float = 108.57,
) -> Path:
    """Genera un Excel consolidado para opción 2 (70-2_7) *tal cual el código* de 70-2_7.py.

    - Usa xlsxwriter para renderizar el layout desde FORMATS/CELLS.
    - Crea una hoja por empleado.
    - Crea una hoja INDEX con links relativos al PDF y links internos a cada hoja.

    Nota: `plantilla` y `hoja` se aceptan para compatibilidad, pero no se usan.
    """
    _ = (plantilla, hoja)

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    mod = _load_layout_module()
    formats = list(getattr(mod, "FORMATS"))
    cells = list(getattr(mod, "CELLS"))

    wb = xlsxwriter.Workbook(str(output_path))

    fmt_objs = [wb.add_format(f) for f in formats]

    # Formatos extra para la tablita UMA (como tu imagen)
    fmt_uma_title = wb.add_format(
        {
            "font_name": "Arial",
            "font_size": 10,
            "bold": True,
            "align": "center",
            "valign": "vcenter",
            "bg_color": "#D9D9D9",
            "border": 1,
        }
    )
    fmt_uma_hdr = wb.add_format(
        {
            "font_name": "Arial",
            "font_size": 10,
            "bold": True,
            "align": "center",
            "valign": "vcenter",
            "bg_color": "#EFEFEF",
            "border": 1,
        }
    )
    fmt_uma_val = wb.add_format(
        {
            "font_name": "Arial",
            "font_size": 10,
            "align": "center",
            "valign": "vcenter",
            "border": 1,
        }
    )
    fmt_uma_money = wb.add_format(
        {
            "font_name": "Arial",
            "font_size": 10,
            "align": "center",
            "valign": "vcenter",
            "border": 1,
            "num_format": "$#,##0.00",
        }
    )

    # Formato para celdas auxiliares (no mostrar valor)
    fmt_hidden = wb.add_format({"num_format": ";;;"})

    # Una sola hoja, como lo necesitas
    page_ws = wb.add_worksheet("70-2-7")
    try:
        page_ws.hide_gridlines(2)
    except Exception:
        pass
    try:
        page_ws.set_landscape()
        page_ws.set_paper(9)  # A4
        page_ws.set_margins(0.3, 0.3, 0.3, 0.3)
    except Exception:
        pass

    # Materializa para poder auto-ajustar anchos (basado en la palabra/cadena más larga)
    datos_list = list(datos_empleados)

    def _cell_a1_to_col_index(a1: str) -> int | None:
        try:
            _r, c = xl_cell_to_rowcol(a1)
            return int(c)
        except Exception:
            return None

    def _autofit_block_widths(*, min_widths: list[float]) -> list[float]:
        # Calcula el ancho por columna A-L (0..11) en "caracteres" aproximados.
        max_len = [0] * 12

        # 1) Texto fijo del layout (CELLS)
        for item in cells:
            if item.get("type") != "string":
                continue
            a1 = str(item.get("cell") or "")
            c = _cell_a1_to_col_index(a1)
            if c is None or c < 0 or c > 11:
                continue
            s = str(item.get("value") or "")
            if s:
                max_len[c] = max(max_len[c], max(len(part) for part in s.splitlines()))

        # 2) Overrides variables (nombres pueden ser largos)
        max_name = 0
        for d in datos_list:
            name = str((d or {}).get("nombre") or "")
            if name:
                max_name = max(max_name, len(name))
        # B4 está en col B (1)
        max_len[1] = max(max_len[1], max_name)

        # 3) Tablita UMA (solo una vez) - headers/label
        uma_strings = ["UMA 2024 INEGI", "Año", "Diario", "Mensual", "Anual"]
        # I-L son cols 8..11
        max_len[8] = max(max_len[8], len("Año"))
        max_len[9] = max(max_len[9], len("Diario"))
        max_len[10] = max(max_len[10], len("Mensual"))
        max_len[11] = max(max_len[11], len("Anual"), len("$39,606.34"))
        # El título es merge I-L; lo usamos para asegurar anchura mínima en I-L
        title_len = len("UMA 2024 INEGI")
        avg = (title_len // 4) + 1
        for j in range(8, 12):
            max_len[j] = max(max_len[j], avg)

        # Convertir longitud a ancho con padding
        widths: list[float] = []
        for i in range(12):
            # padding: +2 y ligera holgura
            w = float(max_len[i] + 2)
            # límites razonables
            if i == 0:
                w = min(60.0, max(w, min_widths[i]))
            else:
                w = min(30.0, max(w, min_widths[i]))
            widths.append(w)
        return widths

    # Mínimos para que el diseño no se deforme
    min_block_widths = [
        38,  # A: conceptos
        11,  # B
        9,   # C
        7,   # D
        11,  # E
        11,  # F
        16,  # G
        5,   # H
        9,   # I
        11,  # J
        16,  # K
        16,  # L
    ]

    block_widths = _autofit_block_widths(min_widths=min_block_widths)

    def apply_block_columns(col_base: int) -> None:
        for i, w in enumerate(block_widths):
            page_ws.set_column(col_base + i, col_base + i, w)

    # Bloque izquierdo (A-L)
    apply_block_columns(0)
    # Gap entre bloques (M-N) más amplio para que se vea "más separado"
    page_ws.set_column(12, 13, 10)
    # Bloque derecho (O-Z) (offset col 14)
    apply_block_columns(14)

    # Layout por página: 2x2 bloques. Se repite hacia abajo en la MISMA hoja.
    # Cada bloque es A1:L21 (21 filas, 12 cols). Dejamos gaps.
    positions = [
        (0, 0),
        (0, 14),
        (30, 0),
        (30, 14),
    ]
    page_height = 60  # 2 bloques verticales + gaps (más separación)

    # Toma UMA global (solo una tablita en toda la hoja)
    global_uma = uma_default
    global_year = 2025
    for d in datos_list:
        if d is None:
            continue
        if d.get("uma"):
            try:
                global_uma = float(d.get("uma"))
            except Exception:
                pass
        if d.get("uma_year"):
            try:
                global_year = int(d.get("uma_year"))
            except Exception:
                pass
        # con el primero que tenga valor nos basta
        if (d.get("uma") is not None) or (d.get("uma_year") is not None):
            break

    for idx, data in enumerate(datos_list):
        page = idx // 4
        slot = idx % 4
        base_row = page * page_height
        row_off = base_row + positions[slot][0]
        col_off = positions[slot][1]

        no_emp = str(data.get("no_empleado", "") or "")
        nombre = str(data.get("nombre", "") or "")
        salario_diario = float(data.get("salario_diario", 0.0) or 0.0)
        sbc = float(data.get("sbc", 0.0) or 0.0)
        dias = float(data.get("dias_trabajados", 0.0) or 0.0)
        descontado = float(data.get("descontado", 0.0) or 0.0)
        # UMA se toma de la tablita global ($J$3)
        ref = str(data.get("ref_str", "") or "")
        pdf_name = str(data.get("pdf_name") or "")

        # Dibuja layout base con fórmulas desplazadas
        fmt_by_cell = _render_layout(page_ws, fmt_objs, cells, row_off=row_off, col_off=col_off)

        # Capturas
        _write_override(page_ws, fmt_objs, fmt_by_cell, "B4", nombre, "string", row_off=row_off, col_off=col_off)
        _write_override(page_ws, fmt_objs, fmt_by_cell, "J5", salario_diario, "number", row_off=row_off, col_off=col_off)
        _write_override(page_ws, fmt_objs, fmt_by_cell, "G17", dias, "number", row_off=row_off, col_off=col_off)
        # Evita que se vea el valor "108.57" suelto dentro de cada cuadro.
        # Si se requiere una celda auxiliar por compatibilidad, la dejamos oculta.
        try:
            r_l11, c_l11 = xl_cell_to_rowcol("L11")
            page_ws.write_formula(r_l11 + row_off, c_l11 + col_off, "=$J$3", fmt_hidden)
        except Exception:
            pass

        # Asegura que SBC TOPADO y TRES SALARIOS siempre referencien la UMA global ($J$3)
        # sin perder la referencia al salario del bloque (J5/X5/...).
        protect = {"$J$3": "__UMA_DIARIO__"}
        f_topado = _shift_formula_protect(
            "=IF(J5>(__UMA_DIARIO__*25),(__UMA_DIARIO__*25),J5)",
            row_off=row_off,
            col_off=col_off,
            protect=protect,
        ).replace("__UMA_DIARIO__", "$J$3")
        f_tres = _shift_formula_protect(
            "=3*__UMA_DIARIO__",
            row_off=row_off,
            col_off=col_off,
            protect=protect,
        ).replace("__UMA_DIARIO__", "$J$3")

        _write_override(
            page_ws,
            fmt_objs,
            fmt_by_cell,
            "J6",
            f_topado,
            "formula",
            row_off=row_off,
            col_off=col_off,
            shift_formula=False,
        )
        _write_override(
            page_ws,
            fmt_objs,
            fmt_by_cell,
            "J7",
            f_tres,
            "formula",
            row_off=row_off,
            col_off=col_off,
            shift_formula=False,
        )
        _write_override(page_ws, fmt_objs, fmt_by_cell, "G19", descontado, "number", row_off=row_off, col_off=col_off)
        if ref:
            _write_override(page_ws, fmt_objs, fmt_by_cell, "L5", ref, "string", row_off=row_off, col_off=col_off)
            _write_override(page_ws, fmt_objs, fmt_by_cell, "I19", ref, "string", row_off=row_off, col_off=col_off)

        # J46 = J6 (desplazado)
        rj46 = 45 + row_off
        cj46 = 9 + col_off
        page_ws.write_formula(rj46, cj46, _shift_formula("=J6", row_off=row_off, col_off=col_off))

    # UNA sola tablita UMA (como tu imagen). Se escribe AL FINAL para que el layout base
    # (que llena I1:L3 con blanks en el bloque 1) no la borre.
    try:
        r_title = 0
        c_i = 8  # I
        page_ws.merge_range(r_title, c_i, r_title, c_i + 3, "UMA 2024 INEGI", fmt_uma_title)

        r_hdr = 1
        page_ws.write_string(r_hdr, c_i + 0, "Año", fmt_uma_hdr)
        page_ws.write_string(r_hdr, c_i + 1, "Diario", fmt_uma_hdr)
        page_ws.write_string(r_hdr, c_i + 2, "Mensual", fmt_uma_hdr)
        page_ws.write_string(r_hdr, c_i + 3, "Anual", fmt_uma_hdr)

        r_val = 2
        page_ws.write_number(r_val, c_i + 0, float(global_year), fmt_uma_val)
        page_ws.write_number(r_val, c_i + 1, float(global_uma), fmt_uma_money)
        # Mensual: Diario * 30.4
        page_ws.write_formula(r_val, c_i + 2, "=J3*30.4", fmt_uma_money)
        # Anual: Mensual * 12
        page_ws.write_formula(r_val, c_i + 3, "=K3*12", fmt_uma_money)
    except Exception:
        pass

    wb.close()
    return output_path
