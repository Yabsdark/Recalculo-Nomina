from __future__ import annotations

import argparse
import fitz  # PyMuPDF

from extraer_texto import extraer_montos_de_pagina, extraer_no_empleado_y_nombre, extraer_texto_pagina
from dibujar import (
    insertar_texto_fijo_abajo_de_valor,
    insertar_texto_fijo_derecha_de_valor,
    insertar_texto_fijo_junto_a_valor,
)
from config.settings import PdfJobSettings, input_pdf_path, output_pdf_path


def _es_total_dolar(etiqueta: str) -> bool:
    import re

    return re.sub(r"\s+", "", etiqueta.strip().casefold()) == "total$"
def main() -> int:
    parser = argparse.ArgumentParser(add_help=True)
    parser.add_argument(
        "--cli",
        action="store_true",
        help="Ejecuta el flujo de consola (un solo PDF) en lugar de abrir el formulario.",
    )
    parser.add_argument(
        "--flet",
        action="store_true",
        help="Abre el formulario en Flet (batch) en lugar del formulario Tk.",
    )
    args = parser.parse_args()

    if args.flet:
        from view.formulario_flet import run_app as run_app_flet

        run_app_flet()
        return 0

    if not args.cli:
        from view.formulario import run_app

        run_app()
        return 0

    return _run_cli()


def _run_cli() -> int:
    settings = PdfJobSettings()
    pdf_entrada = input_pdf_path(settings)
    pdf_salida = output_pdf_path(settings)

    if not pdf_entrada.exists():
        print(f"No existe el PDF: {pdf_entrada}")
        return 2

    doc = fitz.open(str(pdf_entrada))
    try:
        pagina = doc[0]

        # Extrae No. empleado y nombre (anclado a 'Ejercicio:')
        no_empleado = None
        nombre = None
        for i in range(len(doc)):
            texto = extraer_texto_pagina(doc[i])
            ne, nom = extraer_no_empleado_y_nombre(texto)
            if ne or nom:
                no_empleado, nombre = ne, nom
                break
        if no_empleado or nombre:
            print(f"EMPLEADO: {no_empleado or ''} - {nombre or ''}".strip())
        else:
            print("EMPLEADO: NO ENCONTRADO (no se ubicó 'Ejercicio:')")

        # Validación de colocación del texto rojo
        if settings.clave_abajo and settings.clave_a_la_izquierda:
            print("AVISO: `clave_abajo=True` y `clave_a_la_izquierda=True`. Se priorizará 'abajo'.")
        if (not settings.clave_abajo) and (not settings.clave_a_la_izquierda):
            print("AVISO: `clave_abajo=False` y `clave_a_la_izquierda=False`. Se usará 'a la izquierda' por defecto.")

        modo_clave = "abajo" if settings.clave_abajo else "izquierda"
        print(f"Modo texto rojo (texto_clave): {modo_clave}")

        # Validaciones de configuración (para evitar "no imprimió nada / no dibujó nada")
        etiquetas_no_total = [e for e in settings.etiquetas if not _es_total_dolar(e)]
        if not settings.usar_metodo_simple and etiquetas_no_total:
            print(
                "AVISO: `usar_metodo_simple=False` y tus etiquetas NO son 'Total $'. "
                "Entonces esas etiquetas no van a encontrar monto y no se dibujará nada para ellas."
            )
            print("Etiquetas afectadas:", ", ".join(etiquetas_no_total))

        if settings.usar_metodo_total_segundo_monto and not any(_es_total_dolar(e) for e in settings.etiquetas):
            print(
                "AVISO: `usar_metodo_total_segundo_monto=True` pero no tienes 'Total $' en `etiquetas`. "
                "Ese método solo se aplica cuando la etiqueta es exactamente 'Total $'."
            )

        montos = extraer_montos_de_pagina(
            pagina,
            settings.etiquetas,
            usar_metodo_simple=settings.usar_metodo_simple,
            usar_metodo_total_segundo_monto=settings.usar_metodo_total_segundo_monto,
        )

        # Reporte claro de extracción (siempre verás qué se encontró y qué no)
        for etiqueta in settings.etiquetas:
            monto = montos.get(etiqueta)
            if monto:
                print(f"ENCONTRADO: {etiqueta} -> {monto}")
                continue

            if _es_total_dolar(etiqueta):
                metodo = "método 2 (Total $ segundo monto)" if settings.usar_metodo_total_segundo_monto else "método 2 DESACTIVADO"
            else:
                metodo = "método 1 (simple)" if settings.usar_metodo_simple else "método 1 DESACTIVADO"
            print(f"NO ENCONTRADO: {etiqueta} ({metodo})")

        if not any(v for v in montos.values()):
            print("No se encontró ningún monto con los métodos actuales.")
            print("Tip rápido: pon `usar_metodo_simple=True` para Sueldo / I.M.S.S. / I.S.R. mes.")
            print("Tip rápido: agrega 'Total $' a `etiquetas` si quieres activar el método 2.")

        for idx, etiqueta in enumerate(settings.etiquetas, start=1):
            monto = montos.get(etiqueta)
            if not monto:
                print(f"Omitiendo '{etiqueta}' porque no se encontró monto.")
                continue

            prefer = "bottom" if etiqueta == "Sueldo" else "top"

            # Texto rojo: izquierda o abajo
            if settings.clave_abajo:
                ok = insertar_texto_fijo_abajo_de_valor(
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
                # default: izquierda
                ok = insertar_texto_fijo_junto_a_valor(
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
            if not ok:
                print(f"No pude ubicar el monto de '{etiqueta}' para insertar el campo.")

            ok_num = insertar_texto_fijo_derecha_de_valor(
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
            if not ok_num:
                print(f"No pude ubicar el monto de '{etiqueta}' para insertar el índice.")

        doc.save(str(pdf_salida))
        print(f"PDF guardado: {pdf_salida}")
        return 0
    finally:
        doc.close()


if __name__ == "__main__":
    raise SystemExit(main())