from __future__ import annotations

from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import xlsxwriter

try:
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
except Exception:  # pragma: no cover
    load_workbook = None
    Alignment = Border = Font = PatternFill = Side = None

try:
    from xlsxwriter.exceptions import FileCreateError
except Exception:  # pragma: no cover
    FileCreateError = Exception

def q2(x):
    """Redondeo a 2 decimales tipo contable."""
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def _project_root() -> Path:
    # .../src/view/cuadrollenado.py -> .../ (raíz del proyecto)
    return Path(__file__).resolve().parents[2]


def _default_output_dir() -> Path:
    return _project_root() / "salida_excel"


def _unique_xlsx_path(out_dir: Path, base_name: str) -> Path:
    """Genera una ruta única para evitar bloqueo por Excel o sobreescritura."""

    out_dir.mkdir(parents=True, exist_ok=True)
    base = out_dir / base_name
    if not base.exists():
        return base

    stem = base.stem
    suffix = base.suffix or ".xlsx"
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate = out_dir / f"{stem}_{ts}{suffix}"
    if not candidate.exists():
        return candidate

    for i in range(1, 500):
        c = out_dir / f"{stem}_{ts}_{i}{suffix}"
        if not c.exists():
            return c

    # Último recurso
    return out_dir / f"{stem}_{ts}_{datetime.now().microsecond}{suffix}"


def _set_cell(ws, addr: str, value, *, font=None, fill=None, alignment=None, border=None, number_format=None):
    cell = ws[addr]
    # En celdas combinadas (MergedCell), solo la esquina superior izquierda
    # permite asignar value; las demás son read-only.
    try:
        cell.value = value
    except AttributeError:
        # Solo ignoramos si era un "placeholder" (None) para poder aplicar estilo.
        if value is not None:
            raise
    if font is not None:
        cell.font = font
    if fill is not None:
        cell.fill = fill
    if alignment is not None:
        cell.alignment = alignment
    if border is not None:
        cell.border = border
    if number_format is not None:
        cell.number_format = number_format
    return cell


def _crear_con_openpyxl(template_path: Path) -> Path:
    if load_workbook is None:
        raise RuntimeError(
            "openpyxl no está disponible. Instálalo con: pip install openpyxl"
        )

    wb = load_workbook(template_path)

    # Reemplaza (sin tocar otras hojas como TABLAS)
    if "CalculoISR" in wb.sheetnames:
        ws_old = wb["CalculoISR"]
        wb.remove(ws_old)
    ws = wb.create_sheet("CalculoISR")

    # Columnas
    ws.column_dimensions["A"].width = 27.44
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 4
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 12
    ws.column_dimensions["F"].width = 4
    ws.column_dimensions["G"].width = 12

    # Formatos
    ACC2 = r'_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)'
    ACC4 = r'_(* #,##0.0000_);_(* (#,##0.0000);_(* "-"??_);_(@_)'
    ACC2_ALT = r'_-* #,##0.00_-;\-* #,##0.00_-;_-* "-"??_-;_-@_-'

    font_base = Font(name="Arial", size=9)
    font_bold = Font(name="Arial", size=9, bold=True)
    font_red_bold = Font(name="Arial", size=9, bold=True, color="00FF0000")
    font_blue_bold = Font(name="Arial", size=9, bold=True, color="000070C0")

    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_right = Alignment(horizontal="right", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)

    fill_yellow = PatternFill("solid", fgColor="00FFFF00")
    fill_blue = PatternFill("solid", fgColor="0083CCEB")

    thin = Side(style="thin", color="000000")
    border_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_top = Border(top=thin)
    border_bottom = Border(bottom=thin)

    # ---------------------------
    # Datos (edita aquí)
    # ---------------------------
    no_empleado = "026"
    nombre = "NOMBRE DE LA PERSONA"

    sueldo = 7036.00
    vacaciones = 1759.05
    exento_sueldo = 0.0
    exento_vac = 0.0

    # Importante: esto depende de la hoja TABLAS del mismo workbook.
    # Nota: en archivos .xlsx la fórmula se guarda con funciones en INGLÉS (OOXML);
    # Excel la muestra en español al abrir, y así evitamos avisos/convertidores.
    limite_inferior = (
        "=IF(ISERROR(VLOOKUP(F61,TABLAS!$L$8:$O$21,1,TRUE)),0,"
        "VLOOKUP(F61,TABLAS!$L$8:$O$21,1,TRUE))"
    )
    tasa_excedente = (
        "=IF(ISERROR(VLOOKUP(F61,TABLAS!$L$8:$O$21,4,TRUE)),0,"
        "VLOOKUP(F61,TABLAS!$L$8:$O$21,4,TRUE)/100)"
    )
    cuota_fija = (
        "=IF(ISERROR(VLOOKUP(F61,TABLAS!$L$8:$N$21,3,TRUE)),0,"
        "VLOOKUP(F61,TABLAS!$L$8:$N$21,3,TRUE))"
    )
    subsidio = 0.0
    isr_retenido = 1055.64

    total_rem = q2(sueldo + vacaciones + exento_sueldo + exento_vac)

    # ---------------------------
    # Escritura de celdas
    # ---------------------------
    _set_cell(ws, "A2", "Concepto", font=font_bold, alignment=align_center)
    _set_cell(ws, "B3", "No. Empleado", font=font_bold)
    _set_cell(ws, "B4", no_empleado, font=font_base, border=border_thin)

    ws.merge_cells("D4:G4")
    _set_cell(
        ws,
        "D4",
        nombre,
        font=font_bold,
        fill=fill_yellow,
        border=border_thin,
        alignment=align_center,
    )
    # El merge no copia estilo automáticamente a todas las celdas
    for addr in ["E4", "F4", "G4"]:
        _set_cell(ws, addr, None, font=font_bold, fill=fill_yellow, border=border_thin, alignment=align_center)

    _set_cell(ws, "D5", "Total", font=font_base, alignment=align_center)
    _set_cell(ws, "E5", "Gravado", font=font_base, alignment=align_center)
    _set_cell(ws, "G5", "Exento", font=font_base, alignment=align_center)

    _set_cell(ws, "A7", "Sueldo ", font=font_base)
    _set_cell(ws, "E7", sueldo, font=font_base, alignment=align_right, number_format=ACC2)
    if exento_sueldo:
        _set_cell(ws, "G7", exento_sueldo, font=font_base, alignment=align_right, fill=fill_blue, number_format=ACC2)
    else:
        _set_cell(ws, "G7", None, font=font_base, alignment=align_right, fill=fill_blue, number_format=ACC2)
    _set_cell(ws, "D7", "=+E7+G7", font=font_base, alignment=align_right, fill=fill_blue, number_format=ACC2)

    _set_cell(ws, "A8", "Vacaciones a tiempo", font=font_base)
    _set_cell(ws, "E8", vacaciones, font=font_base, alignment=align_right, number_format=ACC2)
    if exento_vac:
        _set_cell(ws, "G8", exento_vac, font=font_base, alignment=align_right, fill=fill_blue, number_format=ACC2)
    else:
        _set_cell(ws, "G8", None, font=font_base, alignment=align_right, fill=fill_blue, number_format=ACC2)
    _set_cell(ws, "D8", "=+E8+G8", font=font_base, alignment=align_right, fill=fill_blue, number_format=ACC2)

    for r in [9, 10]:
        _set_cell(ws, f"E{r}", None, font=font_base, alignment=align_right, number_format=ACC2)
        _set_cell(ws, f"G{r}", None, font=font_base, alignment=align_right, fill=fill_blue, number_format=ACC2)
        _set_cell(ws, f"D{r}", f"=+E{r}+G{r}", font=font_base, alignment=align_right, fill=fill_blue, number_format=ACC2)

    _set_cell(ws, "A11", "Total remuneraciones ", font=font_base)
    _set_cell(ws, "B11", "70-2/4-5", font=font_red_bold, alignment=align_right)
    _set_cell(ws, "C11", 1, font=font_blue_bold, alignment=align_center)
    _set_cell(ws, "D11", "=SUM(D7:D10)", font=font_bold, alignment=align_right, border=border_top, number_format=ACC2)
    _set_cell(ws, "E11", "=SUM(E7:E10)", font=font_bold, alignment=align_right, border=border_top, number_format=ACC2)
    _set_cell(ws, "G11", "=SUM(G7:G10)", font=font_base, alignment=align_right, border=border_top, number_format=ACC2)

    # Clave para que el BUSCARV(F61, TABLAS!...) funcione
    _set_cell(ws, "F61", "=E11", font=font_base, alignment=align_right, number_format=ACC2)

    _set_cell(ws, "A12", "Menos límite inferior", font=font_base)
    _set_cell(ws, "E12", limite_inferior, font=font_base, alignment=align_right, border=border_bottom, number_format=ACC2)

    _set_cell(ws, "A13", "Excedente del límite inferior", font=font_base)
    _set_cell(ws, "E13", "=E11-E12", font=font_base, alignment=align_right, number_format=ACC2)

    _set_cell(ws, "A14", "Porcentaje sobre el excedente", font=font_base)
    _set_cell(ws, "E14", tasa_excedente, font=font_base, alignment=align_right, border=border_bottom, number_format=ACC4)

    _set_cell(ws, "A15", "Impuesto sobre el excedente", font=font_base)
    _set_cell(ws, "E15", "=E13*E14", font=font_base, alignment=align_right, number_format=ACC2)

    _set_cell(ws, "A16", "Cuota fija", font=font_base)
    _set_cell(ws, "E16", cuota_fija, font=font_base, alignment=align_right, border=border_bottom, number_format=ACC2)

    _set_cell(ws, "A17", "Total impuesto tarifa artículo", font=font_bold)
    _set_cell(ws, "E17", "=E15+E16", font=font_base, alignment=align_right, number_format=ACC2_ALT)

    _set_cell(ws, "E18", "=", font=font_base, alignment=align_center)
    _set_cell(ws, "A19", "Subsidio para el empleo", font=font_base)
    _set_cell(ws, "E19", subsidio, font=font_base, alignment=align_right, number_format=ACC2_ALT)

    _set_cell(ws, "A21", "Impuesto a cargo", font=font_bold)
    _set_cell(ws, "E21", "=+E17-E19", font=font_base, alignment=align_right, number_format=ACC2_ALT)

    _set_cell(ws, "A22", "Subsidio al empleo", font=font_base)
    _set_cell(ws, "E22", "=+IF(E19>E17,E19-E17,0)", font=font_base, alignment=align_right, number_format=ACC2)
    _set_cell(ws, "E23", "=", font=font_base, alignment=align_center)

    _set_cell(ws, "A25", "ISR Retenido por la CÍA", font=font_bold)
    _set_cell(ws, "E25", isr_retenido, font=font_bold, alignment=align_right, number_format=ACC2)
    _set_cell(ws, "F25", 2, font=font_blue_bold, alignment=align_center)
    _set_cell(ws, "G25", "70-2/4-5", font=font_red_bold, alignment=align_left)

    _set_cell(ws, "A26", "Subsidio para el empleo a pagar", font=font_base)
    _set_cell(ws, "A27", "Diferencia", font=font_bold)
    _set_cell(ws, "E27", "=+E21-E25", font=font_base, alignment=align_right, number_format=ACC2)

    # Guardado (si está abierto, crea copia)
    try:
        wb.save(template_path)
        return template_path
    except PermissionError:
        out_path = _unique_xlsx_path(template_path.parent, template_path.name)
        wb.save(out_path)
        return out_path


def _crear_con_xlsxwriter(out_path: Path) -> Path:
    wb = xlsxwriter.Workbook(str(out_path))
    ws = wb.add_worksheet("CalculoISR")

    # ---------------------------
    # 1) Anchos (muy similares a tu layout)
    # ---------------------------
    ws.set_column("A:A", 27.44)
    ws.set_column("B:B", 10)
    ws.set_column("C:C", 4)
    ws.set_column("D:E", 12)
    ws.set_column("F:F", 4)
    ws.set_column("G:G", 12)

    # ---------------------------
    # 2) Formatos (igual a la captura)
    # ---------------------------
    # Formato contable SIN $ (muestra "-" cuando es 0)
    ACC2 = r'_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)'
    ACC4 = r'_(* #,##0.0000_);_(* (#,##0.0000);_(* "-"??_);_(@_)'
    ACC2_ALT = r'_-* #,##0.00_-;\-* #,##0.00_-;_-* "-"??_-;_-@_-'

    base = wb.add_format({"font_name": "Arial", "font_size": 9})
    bold = wb.add_format({"font_name": "Arial", "font_size": 9, "bold": True})
    bold_center = wb.add_format({"font_name": "Arial", "font_size": 9, "bold": True, "align": "center", "valign": "vcenter"})
    center = wb.add_format({"font_name": "Arial", "font_size": 9, "align": "center", "valign": "vcenter"})

    right_acc2 = wb.add_format({"font_name": "Arial", "font_size": 9, "num_format": ACC2, "align": "right", "valign": "vcenter", "text_wrap": True})
    right_acc2_alt = wb.add_format({"font_name": "Arial", "font_size": 9, "num_format": ACC2_ALT, "align": "right", "valign": "vcenter", "text_wrap": True})
    right_acc4 = wb.add_format({"font_name": "Arial", "font_size": 9, "num_format": ACC4, "align": "right", "valign": "vcenter", "text_wrap": True})
    right_acc2_bold = wb.add_format({"font_name": "Arial", "font_size": 9, "bold": True, "num_format": ACC2, "align": "right", "valign": "vcenter"})

    # B4 con borde fino
    b4_fmt = wb.add_format({"font_name": "Arial", "font_size": 9, "border": 1})

    # Encabezado nombre (amarillo + borde + combinado)
    name_hdr = wb.add_format({
        "font_name": "Arial", "font_size": 9, "bold": True,
        "bg_color": "#FFFF00", "border": 1,
        "align": "center", "valign": "vcenter", "text_wrap": True
    })

    # Encabezados Total/Gravado/Exento
    hdr_sub = wb.add_format({"font_name": "Arial", "font_size": 9, "align": "center", "valign": "vcenter", "text_wrap": True})

    # Azul SOLO para col D (Total) y col G (Exento)
    input_blue = wb.add_format({
        "font_name": "Arial", "font_size": 9,
        "num_format": ACC2, "align": "right", "valign": "vcenter",
        "bg_color": "#83CCEB", "text_wrap": True
    })

    # Borde superior en fila 11 (valores de total remuneraciones)
    top_acc2_bold = wb.add_format({"font_name": "Arial", "font_size": 9, "bold": True, "num_format": ACC2, "align": "right", "valign": "vcenter", "top": 1})
    top_acc2 = wb.add_format({"font_name": "Arial", "font_size": 9, "num_format": ACC2, "align": "right", "valign": "vcenter", "top": 1})

    # Bordes inferiores en E12 / E14 / E16
    bottom_acc2 = wb.add_format({"font_name": "Arial", "font_size": 9, "num_format": ACC2, "align": "right", "valign": "vcenter", "bottom": 1})
    bottom_acc4 = wb.add_format({"font_name": "Arial", "font_size": 9, "num_format": ACC4, "align": "right", "valign": "vcenter", "bottom": 1})

    # Colores de referencia
    red_bold_right = wb.add_format({"font_name": "Arial", "font_size": 9, "bold": True, "font_color": "#FF0000", "align": "right", "valign": "vcenter"})
    red_bold_left  = wb.add_format({"font_name": "Arial", "font_size": 9, "bold": True, "font_color": "#FF0000", "align": "left", "valign": "vcenter"})
    blue_bold_center = wb.add_format({"font_name": "Arial", "font_size": 9, "bold": True, "font_color": "#0070C0", "align": "center", "valign": "vcenter"})

    # ---------------------------
    # 3) Datos (edita aquí)
    # ---------------------------
    no_empleado = "026"
    nombre = "NOMBRE DE LA PERSONA"  # <- cambia por el nombre real si quieres

    sueldo = 7036.00
    vacaciones = 1759.05
    exento_sueldo = 0.0
    exento_vac = 0.0

    limite_inferior = (
        "=SI(ESERROR(BUSCARV(F61,TABLAS!$L$8:$O$21,1,1)),0,"
        "BUSCARV(F61,TABLAS!$L$8:$O$21,1,1))"
    )
    tasa_excedente = 0.2136
    cuota_fija = 809.25
    subsidio = 0.0

    isr_retenido = 1055.64

    # ---------------------------
    # 4) Escritura EXACTA de celdas (misma posición que tu imagen)
    # ---------------------------
    ws.write("A2", "Concepto", bold_center)
    ws.write("B3", "No. Empleado", bold)
    ws.write("B4", no_empleado, b4_fmt)

    ws.merge_range("D4:G4", nombre, name_hdr)

    ws.write("D5", "Total", hdr_sub)
    ws.write("E5", "Gravado", hdr_sub)
    ws.write("G5", "Exento", hdr_sub)

    # --- Filas 7-10 (bloque percepciones) ---
    ws.write("A7", "Sueldo ", base)
    ws.write_number("E7", sueldo, right_acc2)
    ws.write_blank("G7", None, input_blue) if not exento_sueldo else ws.write_number("G7", exento_sueldo, input_blue)
    ws.write_formula("D7", "=+E7+G7", input_blue, sueldo + exento_sueldo)

    ws.write("A8", "Vacaciones a tiempo", base)
    ws.write_number("E8", vacaciones, right_acc2)
    ws.write_blank("G8", None, input_blue) if not exento_vac else ws.write_number("G8", exento_vac, input_blue)
    ws.write_formula("D8", "=+E8+G8", input_blue, vacaciones + exento_vac)

    # Líneas vacías 9-10 (Total en azul con “-”, Gravado en blanco, Exento azul en blanco)
    for r in [9, 10]:
        ws.write_blank(f"E{r}", None, right_acc2)   # blanco
        ws.write_blank(f"G{r}", None, input_blue)   # azul
        ws.write_formula(f"D{r}", f"=+E{r}+G{r}", input_blue, 0)

    total_rem = q2(sueldo + vacaciones + exento_sueldo + exento_vac)

    # --- Total remuneraciones ---
    ws.write("A11", "Total remuneraciones ", base)
    ws.write("B11", "70-2/4-5", red_bold_right)
    ws.write_number("C11", 1, blue_bold_center)

    ws.write_formula("D11", "=SUM(D7:D10)", top_acc2_bold, total_rem)
    ws.write_formula("E11", "=SUM(E7:E10)", top_acc2_bold, total_rem)
    ws.write_formula("G11", "=SUM(G7:G10)", top_acc2, 0)

    # --- Cálculo ISR ---
    ws.write("A12", "Menos límite inferior", base)
    limite_es_formula = isinstance(limite_inferior, str) and limite_inferior.strip().startswith("=")
    if limite_es_formula:
        ws.write_formula("E12", limite_inferior, bottom_acc2, 0)
    else:
        ws.write_number("E12", float(limite_inferior), bottom_acc2)

    excedente = q2(total_rem - float(limite_inferior)) if not limite_es_formula else 0
    ws.write("A13", "Excedente del límite inferior", base)
    ws.write_formula("E13", "=E11-E12", right_acc2, excedente)

    ws.write("A14", "Porcentaje sobre el excedente", base)
    ws.write_number("E14", tasa_excedente, bottom_acc4)

    imp_excedente = q2(excedente * tasa_excedente) if not limite_es_formula else 0
    ws.write("A15", "Impuesto sobre el excedente", base)
    ws.write_formula("E15", "=E13*E14", right_acc2, imp_excedente)

    ws.write("A16", "Cuota fija", base)
    ws.write_number("E16", cuota_fija, bottom_acc2)

    total_impuesto = q2(imp_excedente + cuota_fija) if not limite_es_formula else 0
    ws.write("A17", "Total impuesto tarifa artículo", bold)
    ws.write_formula("E17", "=E15+E16", right_acc2_alt, total_impuesto)

    ws.write("E18", "=", center)

    ws.write("A19", "Subsidio para el empleo", base)
    ws.write_number("E19", subsidio, right_acc2_alt)

    impuesto_cargo = q2(total_impuesto - subsidio) if not limite_es_formula else 0
    ws.write("A21", "Impuesto a cargo", bold)
    ws.write_formula("E21", "=+E17-E19", right_acc2_alt, impuesto_cargo)

    ws.write("A22", "Subsidio al empleo", base)
    ws.write_formula("E22", "=+IF(E19>E17,E19-E17,0)", right_acc2, 0)

    ws.write("E23", "=", center)

    # --- Retención ---
    ws.write("A25", "ISR Retenido por la CÍA", bold)
    ws.write_number("E25", isr_retenido, right_acc2_bold)
    ws.write_number("F25", 2, blue_bold_center)
    ws.write("G25", "70-2/4-5", red_bold_left)

    ws.write("A26", "Subsidio para el empleo a pagar", base)

    diferencia = q2(impuesto_cargo - isr_retenido) if not limite_es_formula else 0
    ws.write("A27", "Diferencia", bold)
    ws.write_formula("E27", "=+E21-E25", right_acc2, diferencia)

    try:
        wb.close()
    except (PermissionError, FileCreateError) as exc:
        # Esto suele pasar si se está intentando escribir en un archivo abierto por Excel
        # o en una ruta sin permisos.
        raise RuntimeError(
            "No se pudo crear el archivo Excel (permiso denegado). "
            "Cierra el Excel si estaba abierto y vuelve a intentar. "
            f"Ruta de salida intentada: {out_path}"
        ) from exc

    print(f"Archivo generado: {out_path}")
    return out_path


def crear_nomina_excel() -> None:
    """Crea/reemplaza la hoja CalculoISR dentro de Calculo_Nomina_Formateado.xlsx.

    - Si existe el archivo (con TABLAS), lo edita en el mismo workbook.
    - Si NO existe, genera un archivo nuevo como respaldo (sin TABLAS).
    """

    nombre_archivo = "Calculo_Nomina_Formateado.xlsx"
    out_dir = _default_output_dir()
    out_dir.mkdir(parents=True, exist_ok=True)
    template_path = out_dir / nombre_archivo

    if template_path.exists():
        out_path = _crear_con_openpyxl(template_path)
        print(f"Archivo actualizado: {out_path}")
        return

    # Respaldo: no hay plantilla, se crea uno nuevo.
    out_path = _unique_xlsx_path(out_dir, nombre_archivo)
    out_path = _crear_con_xlsxwriter(out_path)
    print(
        "Aviso: no se encontró un Excel existente con la hoja TABLAS. "
        "Se creó un archivo nuevo (sin TABLAS)."
    )

if __name__ == "__main__":
    crear_nomina_excel()