from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import csv

import fitz  # PyMuPDF

from config.settings import PdfJobSettings
from extraer_texto import extraer_no_empleado_y_nombre, extraer_texto_pagina, obtener_monto
from dibujar import (
    insertar_texto_fijo_abajo_de_valor,
    insertar_texto_fijo_derecha_de_valor,
    insertar_texto_fijo_junto_a_valor,
)


@dataclass(frozen=True)
class PdfRowResult:
    pdf_path: Path
    output_pdf_path: Path | None
    no_empleado: str | None
    nombre: str | None
    montos: dict[str, str | None]


def iter_pdfs_in_folders(folders: list[Path], *, recursive: bool = True) -> list[Path]:
    pdfs: list[Path] = []
    for folder in folders:
        if not folder.exists() or not folder.is_dir():
            continue
        it = folder.rglob("*.pdf") if recursive else folder.glob("*.pdf")
        for p in it:
            if p.is_file():
                pdfs.append(p)
    # dedupe, keep stable-ish ordering
    seen: set[Path] = set()
    out: list[Path] = []
    for p in sorted(pdfs):
        rp = p.resolve()
        if rp in seen:
            continue
        seen.add(rp)
        out.append(p)
    return out


def _marcar_en_pagina(
    pagina: fitz.Page,
    *,
    etiqueta: str,
    monto: str,
    idx: int,
    settings: PdfJobSettings,
) -> None:
    prefer = "bottom" if etiqueta == "Sueldo" else "top"

    if settings.clave_abajo:
        insertar_texto_fijo_abajo_de_valor(
            pagina,
            etiqueta=etiqueta,
            valor=monto,
            texto=settings.texto_clave,
            prefer_etiqueta=prefer,
            dx=settings.dx_clave_abajo,
            dy=settings.dy_clave_abajo,
            fontsize=settings.fontsize_clave,
            fontname=settings.fontname_clave or settings.fontname,
            color=settings.color_clave,
            negrita=settings.clave_negrita,
            negrita_pases=settings.negrita_pases,
        )
    else:
        insertar_texto_fijo_junto_a_valor(
            pagina,
            etiqueta=etiqueta,
            valor=monto,
            texto=settings.texto_clave,
            prefer_etiqueta=prefer,
            dx=settings.dx_clave,
            dy=settings.dy,
            fontsize=settings.fontsize_clave,
            fontname=settings.fontname_clave or settings.fontname,
            color=settings.color_clave,
            negrita=settings.clave_negrita,
            negrita_pases=settings.negrita_pases,
        )

    insertar_texto_fijo_derecha_de_valor(
        pagina,
        etiqueta=etiqueta,
        valor=monto,
        texto=str(idx),
        prefer_etiqueta=prefer,
        dx=settings.dx_indice,
        dy=settings.dy,
        fontsize=settings.fontsize_indice,
        fontname=settings.fontname_indice or settings.fontname,
        color=settings.color_indice,
        negrita=settings.indice_negrita,
        negrita_pases=settings.negrita_pases,
    )


def procesar_pdf(
    pdf_path: Path,
    *,
    settings: PdfJobSettings,
    output_dir: Path,
) -> PdfRowResult:
    montos: dict[str, str | None] = {e: None for e in settings.etiquetas}

    no_empleado: str | None = None
    nombre: str | None = None

    # Guardamos dónde se encontró cada etiqueta para marcar en la página correcta
    where_page: dict[str, int] = {}

    doc = fitz.open(str(pdf_path))
    try:
        for page_index in range(len(doc)):
            pagina = doc[page_index]
            texto = extraer_texto_pagina(pagina)

            if (no_empleado is None) and (nombre is None):
                ne, nom = extraer_no_empleado_y_nombre(texto)
                if ne or nom:
                    no_empleado, nombre = ne, nom

            for etiqueta in settings.etiquetas:
                if montos.get(etiqueta):
                    continue
                monto = obtener_monto(
                    etiqueta,
                    texto,
                    usar_metodo_simple=settings.usar_metodo_simple,
                    usar_metodo_total_segundo_monto=settings.usar_metodo_total_segundo_monto,
                )
                if monto:
                    montos[etiqueta] = monto
                    where_page[etiqueta] = page_index

            if (no_empleado or nombre) and all(montos.get(e) for e in settings.etiquetas):
                break

        # Marcar
        any_found = any(v for v in montos.values())
        output_pdf: Path | None = None
        if any_found:
            output_dir.mkdir(parents=True, exist_ok=True)
            output_pdf = output_dir / f"{pdf_path.stem}_marcado.pdf"

            for idx, etiqueta in enumerate(settings.etiquetas, start=1):
                monto = montos.get(etiqueta)
                if not monto:
                    continue
                pi = where_page.get(etiqueta, 0)
                pagina = doc[pi]
                _marcar_en_pagina(pagina, etiqueta=etiqueta, monto=monto, idx=idx, settings=settings)

            doc.save(str(output_pdf))

        return PdfRowResult(
            pdf_path=pdf_path,
            output_pdf_path=output_pdf,
            no_empleado=no_empleado,
            nombre=nombre,
            montos=montos,
        )
    finally:
        doc.close()


def escribir_csv_resultados(
    results: list[PdfRowResult],
    *,
    etiquetas: tuple[str, ...],
    csv_path: Path,
) -> None:
    csv_path.parent.mkdir(parents=True, exist_ok=True)

    headers = ["pdf", "output_pdf", "no_empleado", "nombre", *etiquetas]
    with open(csv_path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=headers)
        w.writeheader()
        for r in results:
            row: dict[str, str] = {
                "pdf": str(r.pdf_path),
                "output_pdf": str(r.output_pdf_path) if r.output_pdf_path else "",
                "no_empleado": r.no_empleado or "",
                "nombre": r.nombre or "",
            }
            for e in etiquetas:
                row[e] = r.montos.get(e) or ""
            w.writerow(row)


def procesar_folders(
    folders: list[Path],
    *,
    settings: PdfJobSettings,
    output_dir: Path,
    recursive: bool = True,
) -> tuple[list[PdfRowResult], Path]:
    pdfs = iter_pdfs_in_folders(folders, recursive=recursive)
    return procesar_pdfs(pdfs, settings=settings, output_dir=output_dir)


def procesar_pdfs(
    pdfs: list[Path],
    *,
    settings: PdfJobSettings,
    output_dir: Path,
) -> tuple[list[PdfRowResult], Path]:
    results: list[PdfRowResult] = []

    for p in pdfs:
        if not p.exists() or not p.is_file() or p.suffix.lower() != ".pdf":
            continue
        results.append(procesar_pdf(p, settings=settings, output_dir=output_dir))

    csv_path = output_dir / "resultados.csv"
    escribir_csv_resultados(results, etiquetas=settings.etiquetas, csv_path=csv_path)
    return results, csv_path
