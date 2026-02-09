from __future__ import annotations

from pathlib import Path
import re
from typing import Iterable

import fitz  # PyMuPDF


_NUM_DEC_2 = r"[0-9]{1,3}(?:,[0-9]{3})*\.[0-9]{2}"


def _patron_etiqueta_flexible(etiqueta: str) -> str:
    r"""Convierte una etiqueta a un patrón regex tolerante a espacios/saltos de línea.

    Ej:
        "Retenciones $" -> r"Retenciones\s*\$"
        "I.S.R. mes"   -> r"I\.S\.R\.\s*mes"
    """

    tokens = [t for t in (etiqueta or "").strip().split() if t]
    if not tokens:
        return re.escape(etiqueta or "")
    return r"\s*".join(re.escape(t) for t in tokens)


def extraer_no_empleado_y_nombre(texto: str) -> tuple[str | None, str | None]:
    """Extrae No. empleado y nombre tomando la línea anterior a 'Ejercicio:'.

    Patrón esperado (ejemplo):
        006 - HUGO CAMARENA CORNEJO
        Ejercicio:

    Retorna:
        ("006", "HUGO CAMARENA CORNEJO") o (None, None) si no encuentra.
    """

    if not texto:
        return None, None

    t = texto.replace("\r\n", "\n").replace("\r", "\n")

    # Ubica la primera aparición de 'Ejercicio:' (en línea o en cualquier posición)
    m = re.search(r"(?im)\bEjercicio\s*:\s*", t)
    if not m:
        return None, None

    prev = t[: m.start()]
    for line in reversed(prev.split("\n")):
        line = line.strip()
        if not line:
            continue

        # Caso típico: 006 - NOMBRE
        m1 = re.match(r"^(\d{1,10})\s*-\s*(.+?)\s*$", line)
        if m1:
            return m1.group(1), m1.group(2).strip()

        # Fallback: 006  NOMBRE
        m2 = re.match(r"^(\d{1,10})\s+(.+?)\s*$", line)
        if m2:
            return m2.group(1), m2.group(2).strip()

        # Si la línea no parece la de nombre, sigue buscando hacia arriba.

    return None, None


def obtener_total_segundo_monto(texto: str) -> str | None:
    """Extrae el 2do monto del bloque que empieza con 'Total $'.

    Ejemplo esperado en el texto extraído:
        Total $
        19,488.00
        28,500.00

    Retorna: "28,500.00"
    """

    patron = rf"Total\s*\$\s*{_NUM_DEC_2}\s*(?:\r?\n)+\s*({_NUM_DEC_2})"
    m = re.search(patron, texto, flags=re.IGNORECASE)
    if not m:
        return None
    return m.group(1)


def extraer_texto_pagina(pagina: fitz.Page) -> str:
    return pagina.get_text("text")


def obtener_monto(
    etiqueta: str,
    texto: str,
    *,
    usar_metodo_simple: bool = True,
    usar_metodo_total_segundo_monto: bool = True,
) -> str | None:
    """Busca un monto numérico que aparezca después de la etiqueta.

    Ejemplos típicos en el PDF:
    - "I.M.S.S.\n821.43"
    - "I.S.R. mes\n5,819.89"
    """

    # Caso especial: bloque "Total $" (queremos el segundo monto debajo).
    etiqueta_norm = re.sub(r"\s+", "", etiqueta.strip().casefold())
    if usar_metodo_total_segundo_monto and etiqueta_norm == "total$":
        return obtener_total_segundo_monto(texto)

    if not usar_metodo_simple:
        return None

    # Caso general: Permite espacios/saltos de línea y un $ opcional.
    # Captura números con comas y punto decimal.
    etiqueta_pat = _patron_etiqueta_flexible(etiqueta)
    patron = rf"{etiqueta_pat}\s*\$?\s*([0-9][0-9,]*\.?[0-9]*)"
    coincidencia = re.search(patron, texto)
    if not coincidencia:
        return None
    return coincidencia.group(1)


def extraer_montos_de_pagina(
    pagina: fitz.Page,
    etiquetas: Iterable[str],
    *,
    usar_metodo_simple: bool = True,
    usar_metodo_total_segundo_monto: bool = True,
) -> dict[str, str | None]:
    texto = extraer_texto_pagina(pagina)
    return {
        et: obtener_monto(
            et,
            texto,
            usar_metodo_simple=usar_metodo_simple,
            usar_metodo_total_segundo_monto=usar_metodo_total_segundo_monto,
        )
        for et in etiquetas
    }


def volcar_pdf_a_txt(pdf_path: Path, txt_path: Path) -> None:
    doc = fitz.open(str(pdf_path))
    try:
        with open(txt_path, "w", encoding="utf-8") as f:
            for i, pagina in enumerate(doc):
                f.write(f"\n{'=' * 20} PÁGINA {i + 1} {'=' * 20}\n\n")
                f.write(extraer_texto_pagina(pagina))
    finally:
        doc.close()


if __name__ == "__main__":
    base_dir = Path(__file__).resolve().parent
    pdf = base_dir / "70-2_4-1.pdf"
    txt = base_dir / "contenido_pdf.txt"
    if not pdf.exists():
        raise FileNotFoundError(f"No existe el PDF en: {pdf}")
    volcar_pdf_a_txt(pdf, txt)
    print(f"Listo. El texto se guardó en: {txt}")