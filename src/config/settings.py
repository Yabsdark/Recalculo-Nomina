from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

@dataclass(frozen=True)
class PdfJobSettings:
    # Rutas (relativas a la carpeta src/)
    input_pdf_name: str = "70-2_4-1.pdf"
    output_pdf_name: str = "resultado_busqueda.pdf"

    # Etiquetas a buscar (orden importa para el índice 1..n)
    # Para tu caso: quieres marcar el GRAVADO de "Sueldo" con el índice azul "1",
    # por eso "Sueldo" va primero.
    etiquetas: tuple[str, ...] = ("Sueldo", "Total $", "I.S.R. mes")



    # # Etiquetas a buscar (orden importa para el índice 1..n)
    # etiquetas: tuple[str, ...] = ("Total $","Sueldo", "I.M.S.S.", "I.S.R. mes","Retenciones $" )


    # Extracción: elige qué método usar (True/False)
    # Método 1 (simple): etiqueta + número después
    usar_metodo_simple: bool = True
    # Método 2 (especial): bloque "Total $" y extraer el 2do monto
    usar_metodo_total_segundo_monto: bool = True

    # Texto fijo a insertar a la izquierda del monto
    texto_clave: str = "70-2_4-1"

    # Colocación del texto rojo (texto_clave)
    # - Si lo quieres a la izquierda del número: pon `clave_a_la_izquierda=True`
    # - Si lo quieres abajo del número: pon `clave_abajo=True`
    # Nota: si ambos quedan True, se prioriza "abajo".
    clave_a_la_izquierda: bool = True
    clave_abajo: bool = False

    # Posicionamiento (prueba/error)
    dx_clave: float = -55  # negativo = más a la izquierda del número
    dx_indice: float = 6   # positivo = a la derecha del número
    dy: float = -2         # negativo = sube, positivo = baja

    # Offsets cuando `clave_abajo=True`
    dx_clave_abajo: float = 0
    dy_clave_abajo: float = 2

    # Estilo
    # Nota: en algunas versiones de PyMuPDF, variantes como "helvB" pueden requerir archivo de fuente.
    # Por compatibilidad, por defecto usamos "helv" y simulamos negrita dibujando varias pasadas.
    fontname: str = "helv"          # fuente base segura
    fontname_clave: str = "helv"    # si pones otra, podría requerir archivo de fuente
    fontname_indice: str = "helv"

    clave_negrita: bool = True
    indice_negrita: bool = True
    negrita_pases: int = 2
    fontsize_clave: float = 10
    fontsize_indice: float = 10
    color_clave: tuple[float, float, float] = (1, 0, 0)   # rojo
    color_indice: tuple[float, float, float] = (0, 0, 1)  # azul


def src_dir() -> Path:
    # settings.py -> config/ -> src/
    return Path(__file__).resolve().parents[1]


def input_pdf_path(settings: PdfJobSettings) -> Path:
    return src_dir() / settings.input_pdf_name


def output_pdf_path(settings: PdfJobSettings) -> Path:
    return src_dir() / settings.output_pdf_name
