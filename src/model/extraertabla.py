from __future__ import annotations

import argparse
from pathlib import Path
import re
import sys
import unicodedata
import tkinter as tk
from tkinter import filedialog

def _excel_salida_disponible(base_path: Path, max_tries: int = 50) -> Path:
    """Devuelve un path disponible para guardar.

    Si el archivo está abierto/bloqueado (PermissionError), se genera un nombre alterno:
    Respaldo_Calculos (1).xlsx, Respaldo_Calculos (2).xlsx, ...
    """

    def _is_writable(p: Path) -> bool:
        try:
            # Si existe y está abierto en Excel, esto típicamente lanza PermissionError en Windows.
            if p.exists():
                with open(p, "ab"):
                    return True
            # Si no existe, probar crear/borrar un stub rápido en el mismo folder.
            p.parent.mkdir(parents=True, exist_ok=True)
            with open(p, "wb"):
                pass
            try:
                p.unlink(missing_ok=True)
            except Exception:
                pass
            return True
        except PermissionError:
            return False
        except Exception:
            # Si por alguna razón no se puede validar, intentamos usar el nombre alterno.
            return False

    if _is_writable(base_path):
        return base_path

    stem = base_path.stem
    suffix = base_path.suffix
    for i in range(1, max_tries + 1):
        candidate = base_path.with_name(f"{stem} ({i}){suffix}")
        if _is_writable(candidate):
            return candidate

    return base_path

import pdfplumber
import pandas as pd
import fitz  # PyMuPDF para dibujar

# Add project root to path to allow imports from src
def _project_root() -> Path:
    # Soporta ejecución normal y "frozen" (PyInstaller)
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS).resolve()  # type: ignore[attr-defined]
    return Path(__file__).resolve().parents[2]

sys.path.append(str(_project_root()))

try:
    from src.view.cuadrollenado import generar_excel_consolidado
except ImportError:
    # Fallback/Debug if path fails
    print("Advertencia: No se pudo importar generar_excel_consolidado. Verifica PYTHONPATH.")
    generar_excel_consolidado = None

try:
    from src.view.excel_70_2_7 import generar_nomina_consolidada as generar_excel_imss_consolidado
except ImportError:
    print("Advertencia: No se pudo importar generar_nomina_consolidada (70-2_7).")
    generar_excel_imss_consolidado = None


_RE_MONTO_TOKEN = re.compile(r"^[\d,]+\.\d{2}$")


def _strip_accents(s: str) -> str:
    s = s or ""
    return "".join(ch for ch in unicodedata.normalize("NFD", s) if unicodedata.category(ch) != "Mn")


def _extraer_periodo_cfdi(texto: str) -> str:
    """Detecta el periodo (frecuencia) desde el CFDI.

    Regresa una clave compatible con TABLAS (cuadrollenado):
    'SEMANAL' | '10 días' | 'QUINCENAL' | 'MENSUAL' | 'ANUAL' | ''
    """

    t = _strip_accents(texto or "").casefold()

    # Búsqueda directa por keywords (suele aparecer en la línea de "Periodo:")
    if "quincenal" in t:
        return "QUINCENAL"
    if "semanal" in t:
        return "SEMANAL"
    if "mensual" in t:
        return "MENSUAL"
    if "anual" in t:
        return "ANUAL"
    if re.search(r"\b10\s*dias\b", t):
        return "10 días"

    # Fallback: intenta localizar una línea con "Periodo" y deducir a partir de ahí
    for line in (texto or "").splitlines():
        n = _strip_accents(line).casefold()
        if "periodo" not in n:
            continue
        if "quincenal" in n:
            return "QUINCENAL"
        if "semanal" in n:
            return "SEMANAL"
        if "mensual" in n:
            return "MENSUAL"
        if "anual" in n:
            return "ANUAL"
        if re.search(r"\b10\s*dias\b", n):
            return "10 días"

    return ""


def _extraer_monto_por_etiqueta(texto: str, etiquetas: list[str]) -> float | None:
    """Busca montos tipo 123.45 después de una etiqueta dentro del texto."""
    t = _strip_accents(texto or "")
    for et in etiquetas:
        # tolera ':' y '$'
        m = re.search(rf"{et}\s*:?\s*\$?\s*([\d,]+\.\d{{2,4}})", t, flags=re.IGNORECASE)
        if m:
            try:
                return float(m.group(1).replace(",", ""))
            except Exception:
                return None
    return None


def _extraer_dias_trabajados(texto: str) -> float | None:
    t = _strip_accents(texto or "")
    # Ejemplos típicos: "Días pagados 15", "Días Pagados: 15.0"
    m = re.search(r"Dias\s+(?:pagados|trabajados)\s*:?\s*(\d+(?:\.\d+)?)", t, flags=re.IGNORECASE)
    if not m:
        return None
    try:
        return float(m.group(1))
    except Exception:
        return None


_STOPWORDS_TITULO = {
    "a",
    "al",
    "con",
    "de",
    "del",
    "e",
    "el",
    "en",
    "la",
    "las",
    "los",
    "o",
    "por",
    "para",
    "y",
}


_PALABRAS_NOMINA = (
    "aguinald",
    "reportad",
    "vacacion",
    "prima",
    "subsid",
    "empleo",
    "sueldo",
    "imss",
    "isr",
)


def _titulo_es(texto: str) -> str:
    partes = [p for p in re.split(r"\s+", (texto or "").strip()) if p]
    if not partes:
        return ""
    out: list[str] = []
    for i, p in enumerate(partes):
        # Mantener abreviaturas con puntos (ej. I.S.R.) y tokens con dígitos tal cual
        if "." in p:
            out.append(p.upper())
            continue
        if any(ch.isdigit() for ch in p):
            out.append(p)
            continue

        low = p.lower()
        if i > 0 and low in _STOPWORDS_TITULO:
            out.append(low)
        else:
            out.append(low[:1].upper() + low[1:])
    return " ".join(out)


def _parece_intercalado_por_pdf(s: str) -> bool:
    if not s or " " in s:
        return False
    if not s.isalpha() or len(s) < 14:
        return False
    if len(s) % 2 != 0:
        return False

    a = s[0::2].lower()
    b = s[1::2].lower()
    score_a = sum(1 for w in _PALABRAS_NOMINA if w in a)
    score_b = sum(1 for w in _PALABRAS_NOMINA if w in b)
    return (score_a + score_b) >= 2 and score_a >= 1 and score_b >= 1


def _normalizar_concepto(concepto: str) -> str:
    """Normaliza conceptos cuando el texto viene "ensuciado" por extracción del PDF.

    Ejemplos vistos:
    - "sP rima de vacaciones" -> "Prima de vacaciones"
    - "rAegpuoirntaalddao" -> "Aguinaldo reportado" (letras intercaladas)
    """
    s = (concepto or "").strip()
    s = re.sub(r"\s+", " ", s)
    if not s:
        return s

    # Caso 1: token inicial pegado tipo 'sP' + 'rima' => 'Prima'
    toks = s.split(" ")
    if len(toks) >= 2 and re.fullmatch(r"[a-z][A-Z]", toks[0]) and re.fullmatch(r"[a-záéíóúñ].+", toks[1], flags=re.IGNORECASE):
        toks[1] = f"{toks[0][1]}{toks[1]}"
        toks = toks[1:]
        s = " ".join(toks)
        s = re.sub(r"\s+", " ", s).strip()

    # Caso 2: palabra con letras intercaladas (sin espacios) => deinterleave
    if _parece_intercalado_por_pdf(s) and len(s) % 2 == 0:
        a = s[0::2]
        b = s[1::2]
        a_low = a.lower()
        b_low = b.lower()

        # Heurística específica: si aparecen 'aguinaldo' y 'reportado', reordenar
        if ("aguinald" in a_low and "report" in b_low) or ("aguinald" in b_low and "report" in a_low):
            # En estos PDFs el concepto real es solo 'Aguinaldo'
            s = "Aguinaldo"
        else:
            # Fallback: escoge el que parezca más "palabras" (más vocales)
            def _score(x: str) -> int:
                xl = x.lower()
                return sum(xl.count(v) for v in "aeiouáéíóú")

            s = a if _score(a) >= _score(b) else b

    # Limpieza final y formato de título (sin afectar abreviaturas con puntos)
    s = re.sub(r"\s+", " ", s).strip()
    return _titulo_es(s)


def _limpiar_linea_para_parseo(linea: str) -> str:
    """Limpia marcas que nosotros insertamos al PDF para no romper los regex.

    - Referencias rojas: 70-2/4-X, 70-2_7-X, 70-2_8-X
    - Índices azules: 1 / 2 (cuando aparecen pegados a montos)
    - Artefacto histórico: 70-2/7-2 (sin underscore)
    """
    s = linea or ""

    # 1) Quitar el artefacto sin underscore (aparece pegado al monto: 70-2/7-22,613.59)
    #    Ejemplo: elimina '70-2/7-2' dejando el '2,613.59'
    s = re.sub(r"\d{2}-\d/\d-\d", "", s)

    # 2) Quitar refs rojas con '_' o '/' cuando estén separadas como token
    #    (si está pegada al monto, NO la quitamos aquí para no comernos dígitos)
    s = re.sub(r"\b70-2(?:[_/]\d+){1,2}-\d+(?=\s|$)", "", s)

    # Normaliza espacios antes del filtrado por tokens
    s = re.sub(r"\s+", " ", s).strip()
    if not s:
        return s

    tokens = s.split(" ")
    out: list[str] = []
    for i, tok in enumerate(tokens):
        # Quitar índices azules 1/2 cuando van junto a montos
        if tok in {"1", "2"}:
            prev = out[-1] if out else ""
            nxt = tokens[i + 1] if (i + 1) < len(tokens) else ""
            if _RE_MONTO_TOKEN.match(prev) and (not nxt or _RE_MONTO_TOKEN.match(nxt)):
                continue
        out.append(tok)

    return " ".join(out)


def extraer_datos_nomina(ruta_pdf):
    data_percepciones = []
    data_deducciones = []
    empleado = {"Numero": "", "Nombre": "", "SBC": "", "Periodo": "", "SalarioDiario": "", "DiasTrabajados": ""}
    
    # Regex Empleado: "009 - HUGO..." (y opcionalmente termina en Ejercicio:)
    patron_empleado = re.compile(r"^\s*(\d+)\s+-\s+(.+?)(?:\s+Ejercicio:|\s*$)")
    
    # Regex SBC: "SBC: $ 123.45"
    # Acepta 2+ decimales porque al extraer de PDFs marcados a veces quedan 3
    patron_sbc = re.compile(r"SBC:\s*\$\s*([\d,]+\.\d{2,4})")

    # Regex Percepciones (P/OP)
    # Captura: (1) Tipo, (2) Concepto, (3) Gravado, (4) Exento, (5) Total
    patron_p = re.compile(r"(P|OP)\s+\d+\s+\d+\s+(.+?)\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})")
    
    # Regex Deducciones (D) flexible (sin anchor ^) para buscar multiples en linea
    # Captura: (1) Agrup, (2) No, (3) Concepto, (4) Total
    patron_d = re.compile(r"(\d{3})\s+(\d{3})\s+(.+?)\s+([\d,]+\.\d{2})")

    with pdfplumber.open(ruta_pdf) as pdf:
        pagina = pdf.pages[0] 
        texto = pagina.extract_text() or ""

        # Periodo (SEMANAL/QUINCENAL/10 días/MENSUAL/ANUAL)
        if not empleado.get("Periodo"):
            empleado["Periodo"] = _extraer_periodo_cfdi(texto)

        # Para opción 2 (70-2_7): extraer salario diario y días trabajados/pagados si vienen en el CFDI
        if not empleado.get("SalarioDiario"):
            sd = _extraer_monto_por_etiqueta(texto, [
                r"Salario\s+Diario",
                r"Salario\s+diario",
                r"Salario\s+Diario\s+Integrado",
                r"Salario\s+diario\s+integrado",
                r"Salario\s+Base\s+de\s+Cotizaci(?:o|ó)n",
                r"Salario\s+Base\s+de\s+Cotizacion",
            ])
            if sd is not None:
                empleado["SalarioDiario"] = sd

        if not empleado.get("DiasTrabajados"):
            dd = _extraer_dias_trabajados(texto)
            if dd is not None:
                empleado["DiasTrabajados"] = dd

        for linea in texto.split('\n'):
            # Limpieza de marcas/artefactos (si el PDF ya viene marcado)
            linea_clean = _limpiar_linea_para_parseo(linea)
            
            # --- 0. Buscar datos del Empleado (si no están) ---
            if not empleado["Numero"]:
                match_e = patron_empleado.search(linea)
                # Validamos que parezca un nombre capturado (longitud minima y no palabras reservadas de la estructura)
                if match_e and "percepciones" not in match_e.group(2).lower():
                     empleado["Numero"] = match_e.group(1)
                     empleado["Nombre"] = match_e.group(2).strip()

            # --- 0.1 Buscar SBC ---
            if not empleado["SBC"]:
                match_sbc = patron_sbc.search(linea_clean)
                if match_sbc:
                    # Normaliza a 2 decimales
                    try:
                        empleado["SBC"] = f"{float(match_sbc.group(1).replace(',', '')):,.2f}"
                    except Exception:
                        empleado["SBC"] = match_sbc.group(1)

            # --- 1. Intentar Percepciones (fallback por regex si tabla no trajo nada) ---
            offset = 0
            match_p = patron_p.search(linea_clean)
            if match_p:
                tipo = match_p.group(1)     # P o OP
                concepto = match_p.group(2) # Concepto
                concepto = _normalizar_concepto(concepto)

                # Ignorar Subsidio solo para P/OP (pero permitir continuar para buscar deducciones)
                if "subs al empleo" not in concepto.lower():
                    gravado_str = match_p.group(3)
                    exento_str = match_p.group(4)
                    total_str = match_p.group(5)

                    try:
                        gravado_float = float(gravado_str.replace(',', ''))
                        exento_float = float(exento_str.replace(',', ''))
                        total_float = float(total_str.replace(',', ''))

                        data_percepciones.append({
                            "Tipo": tipo,
                            "Concepto": concepto,
                            "Gravado": gravado_float,
                            "Exento": exento_float,
                            "Total": total_float,
                            "Gravado_Str": gravado_str,
                            "Exento_Str": exento_str,
                            "Total_Str": total_str,
                        })
                    except ValueError:
                        pass

                # Avanzamos el offset para buscar deducciones en el resto de la linea
                offset = match_p.end()

            # --- 2. Intentar Deducciones (en el resto de la línea) ---
            # Si hubo match_p, buscamos DESPUES. 
            # Si no hubo match_p, buscamos en toda la linea (offset=0).
            remainder = linea_clean[offset:]
            
            # Usamos finditer para encontrar todas las posibles deducciones en el resto de la línea
            for match_d in patron_d.finditer(remainder):
                # Deducción detectada
                # Captura: (1)=Agrup, (2)=No, (3)=Concepto, (4)=Total
                concepto_d = _normalizar_concepto(match_d.group(3))
                total_str_d = match_d.group(4)
                
                # HEURISTICA: Si capturamos "Subs al Empleo" aquí, es una Percepción (OP) 
                # que falló en patron_p (probalemente por faltar columnas) -> IGNORAR como deducción
                if "subs al empleo" in concepto_d.lower():
                    continue

                try:
                    total_float_d = float(total_str_d.replace(',', ''))
                    
                    data_deducciones.append({
                        "Tipo": "D", # Deducción
                        "Concepto": concepto_d,
                        "Total": total_float_d,
                        "Total_Str": total_str_d
                    })
                except ValueError:
                    pass

    df_p = pd.DataFrame(data_percepciones)
    df_d = pd.DataFrame(data_deducciones)
    return df_p, df_d, empleado

def buscar_y_marcar_linea(page, concepto_texto, monto_texto, texto_rojo, texto_azul, ajuste_y=-3, resaltar=False):
    """
    Busca una línea por concepto y monto, y la marca (Rojo izq, Azul der).
    Retorna True si marcó, False si no encontró.
    """
    # 1. Buscar concepto
    concept_instances = page.search_for(concepto_texto)
    if not concept_instances:
        print(f"No pude ubicar el texto del concepto: {concepto_texto}")
        return False
        
    monto_rect = None
    
    # Estrategia 1: Búsqueda exacta del monto (Intento rápido)
    valor_instances = page.search_for(monto_texto)
    if valor_instances:
        # Emparejar por cercanía vertical
        min_dist_y = 5.0 
        for c_rect in concept_instances:
            for v_rect in valor_instances:
                dist = abs(c_rect.y1 - v_rect.y1)
                if dist < min_dist_y: 
                    if c_rect.x1 < v_rect.x0: # Concepto debe estar a la izquierda
                        monto_rect = v_rect
                        min_dist_y = dist

    # Estrategia 2: Si falla exacto, buscar cualquier número a la derecha del concepto ALINEADO VERTICALMENTE
    if not monto_rect:
        print(f"Búsqueda exacta de monto '{monto_texto}' falló. Intentando buscar número a la derecha...")
        for c_rect in concept_instances:
            # Area a la derecha del concepto (con margen amplio, luego filtraremos)
            clip_rect = fitz.Rect(c_rect.x1, c_rect.y0 - 5, page.rect.width, c_rect.y1 + 5)
            words = page.get_text("words", clip=clip_rect)
            # Ordenamos por X para tomar el más cercano a la derecha
            words.sort(key=lambda w: w[0]) 
            
            c_mid_y = (c_rect.y0 + c_rect.y1) / 2
            
            for w in words:
                text = w[4]
                w_mid_y = (w[1] + w[3]) / 2
                
                # FILTRO DE ALINEACION VERTICAL ESTRICTO
                if abs(w_mid_y - c_mid_y) > 2: # Solo palabras en la misma linea visual (+/- 2 pt)
                    continue
                
                # Regex simple de monto (números, comas, punto, 2 decimales)
                if re.match(r"[\d,]+\.\d{2}", text):
                    monto_rect = fitz.Rect(w[:4])
                    print(f"Encontrado monto alternativo visual (alineado): '{text}' para concepto '{concepto_texto}'")
                    break
            if monto_rect:
                break
    
    if monto_rect:
        # Opción de Resaltado
        if resaltar:
            annot = page.add_highlight_annot(monto_rect)
            annot.set_colors(stroke=(1, 1, 0)) # Amarillo
            annot.update()

        # Rojo a la izquierda
        ancho_rojo = fitz.get_text_length(texto_rojo, fontname="helv", fontsize=9)
        x_rojo = monto_rect.x0 - ancho_rojo - 4
        page.insert_text((x_rojo, monto_rect.y1 + ajuste_y), texto_rojo, color=(1, 0, 0), fontsize=9, fontname="helv")
        
        # Azul a la derecha
        x_azul = monto_rect.x1 + 4
        page.insert_text((x_azul, monto_rect.y1 + ajuste_y), texto_azul, color=(0, 0, 1), fontsize=9, fontname="helv")
        
        print(f"MARCADO: '{concepto_texto}' -> Rojo: {texto_rojo}, Azul: {texto_azul}")
        return True
    
    print(f"No encontré ubicación gráfica para '{concepto_texto}'.")
    return False

def marcar_pdf(ruta_origen: Path, ruta_salida: Path, df_percepciones: pd.DataFrame, df_deducciones: pd.DataFrame, opcion: int = 1, indice: int = 1, emp_data: dict = None):
    """
    Busca los montos extraídos en el PDF y dibuja marcas.
    Parametros:
      - opcion: Configuración de marcado (1, 2 o 3).
      - indice: Número consecutivo para el texto rojo (70-2/4-{indice}).
    """
    doc = fitz.open(ruta_origen)
    page = doc[0]  # Trabajamos en la página 1
    
    # Configuración del texto rojo según opción
    if opcion == 2:
        # Mantener el formato visual del layout Excel 70-2_7 (usa slash)
        texto_rojo = f"70-2/7-{indice}"
    elif opcion == 3:
        texto_rojo = f"70-2_8-{indice}"
    else:
        texto_rojo = f"70-2/4-{indice}"
    
    if opcion == 1 or opcion == 3:
        # A: MARCAR TOTAL o SUELDO (Azul "1")
        texto_azul_1 = "1"
        
        # Decidimos modo de operacion (igual que antes)
        modo_total = len(df_percepciones) > 1

        if modo_total:
            print(f"Detectados {len(df_percepciones)} conceptos (> 1). Modo 'Total' activado.")
            
            key_phrase = "Total Percepc. más Otros Pagos"
            instances = page.search_for(key_phrase)
            if not instances:
                key_phrase = "Total Percepc."
                instances = page.search_for(key_phrase)
                
            if instances:
                label_rect = instances[0]
                # Clip rect hacia la derecha
                clip_rect = fitz.Rect(label_rect.x1, label_rect.y0 - 5, page.rect.width, label_rect.y1 + 5)
                words = page.get_text("words", clip=clip_rect)
                words.sort(key=lambda w: w[0])
                
                monto_rect = None
                monto_text = ""
                for w in words:
                    text = w[4]
                    if re.match(r"[\d,]+\.\d{2}", text):
                        monto_rect = fitz.Rect(w[:4])
                        monto_text = text
                        break
                
                if monto_rect:
                    # 1. Resaltar en Amarillo (Highlight)
                    annot = page.add_highlight_annot(monto_rect)
                    annot.set_colors(stroke=(1, 1, 0)) # Amarillo
                    annot.update()

                    # Ajuste visual para modo TOTAL (Arriba)
                    ajuste_y_total = -20# Más arriba (era -11)
                    
                    # Rojo sobre el número (alineado a x0)
                    x_rojo = monto_rect.x0
                    page.insert_text((x_rojo, monto_rect.y1 + ajuste_y_total), texto_rojo, color=(1, 0, 0), fontsize=9, fontname="helv")
                    
                    # Azul sobre el número (a la derecha)
                    x_azul = monto_rect.x1 + 4
                    page.insert_text((x_azul, monto_rect.y1 + ajuste_y_total), texto_azul_1, color=(0, 0, 1), fontsize=9, fontname="helv")
                    
                    print(f"MARCADO (Modo Total con Resaltado): '{key_phrase}' ({monto_text}) -> Rojo: {texto_rojo}, Azul: {texto_azul_1}")
                else:
                    print(f"Encontré '{key_phrase}' pero no vi monto válido.")
            else:
                print("No se encontró la frase de Total Percepciones.")

        else:
            # Modo SUELDO
            print(f"Detectados {len(df_percepciones)} conceptos (<= 2). Modo 'Sueldo' activado.")
            
            # En opción 1, se marca Sueldo con Azul 1
            row_sueldo = None
            for _, row in df_percepciones.iterrows():
                if "sueldo" in row["Concepto"].lower():
                    row_sueldo = row
                    break
            
            if row_sueldo is not None:
                buscar_y_marcar_linea(page, row_sueldo["Concepto"], row_sueldo["Gravado_Str"], texto_rojo, texto_azul_1, resaltar=True)
            else:
                print("No encontré el concepto 'Sueldo' en la tabla extraída.")

        # ---------------------------------------------------------
        # PARTE B: MARCAR ISR (Azul "2") - Solo si Opción es 1 o 3
        # ---------------------------------------------------------
        texto_azul_2 = "2"
        
        # Buscar ISR en deducciones
        row_isr = None
        for _, row in df_deducciones.iterrows():
            # Buscar "I.S.R." o "ISR"
            if "i.s.r." in row["Concepto"].lower() or "isr" in row["Concepto"].lower():
                row_isr = row
                break
        
        if row_isr is not None:
             buscar_y_marcar_linea(page, row_isr["Concepto"], row_isr["Total_Str"], texto_rojo, texto_azul_2, resaltar=True)
        else:
             print("No se encontró concepto de ISR en deducciones.")

    # ---------------------------------------------------------
    # OPCION 2: SBC + IMSS
    # ---------------------------------------------------------
    elif opcion == 2:
        print("Modo Opción 2: SBC + IMSS con resaltado amarillo.")
        
        # A: MARCAR SBC (Azul "1")
        # El SBC suele estar en el encabezado. Lo buscamos usando el valor extraído si existe, o el texto "SBC:".
        sbc_val = emp_data.get("SBC") if emp_data else None
        
        if sbc_val:
            # Buscamos la etiqueta "SBC:" y el valor
            # Pasamos "SBC:" como concepto y sbc_val como monto. Forzamos resaltado.
            buscar_y_marcar_linea(page, "SBC:", sbc_val, texto_rojo, "1", resaltar=True)
        else:
            print("No se encontró valor de SBC en la extracción.")
            
        # B: MARCAR IMSS (Azul "2")
        row_imss = None
        for _, row in df_deducciones.iterrows():
            if "i.m.s.s." in row["Concepto"].lower() or "imss" in row["Concepto"].lower():
                row_imss = row
                break
        
        if row_imss is not None:
            buscar_y_marcar_linea(page, row_imss["Concepto"], row_imss["Total_Str"], texto_rojo, "2", resaltar=True)
        else:
             print("No se encontró concepto de IMSS en deducciones.")

    # Guardar manejando posible coincidencia de archivos
    if ruta_origen.resolve() == ruta_salida.resolve():
        print("Guardando incrementalmente en el mismo archivo...")
        doc.save(doc.name, incremental=True, encryption=fitz.PDF_ENCRYPT_KEEP)
    else:
        doc.save(ruta_salida)
        
    print(f"PDF Marcado guardado en: {ruta_salida}")


def _project_root() -> Path:
    return Path(__file__).resolve().parents[2]

def _default_pdf_path() -> Path:
    return _project_root() / "src" / "70-2_4-13.pdf"


def procesar_batch(
    rutas_pdfs: list[Path] | None = None,
    *,
    input_dir: Path | None = None,
    recursive: bool = True,
    opcion: int = 1,
    indice: int | None = None,
    output_root: Path | None = None,
    mostrar_orden: bool = True,
    uma_param: float = 108.57,
) -> int:
    """Procesa una lista de PDFs o una carpeta, marca PDFs y genera Excels consolidados.

    Pensada para ser llamada desde UI (por ejemplo Flet) sin depender de argparse/input().

    - Si `output_root` es None: la salida se crea junto a cada PDF (ruta.parent).
    - Si `output_root` existe: la salida se crea dentro de esa carpeta.
    """

    rutas: list[Path] = []
    if rutas_pdfs:
        for p in rutas_pdfs:
            try:
                path = Path(p).expanduser()
            except Exception:
                continue
            if not path.is_absolute():
                path = (_project_root() / path).resolve()
            if path.exists() and path.is_file():
                rutas.append(path)
            else:
                print(f"Advertencia: Archivo no encontrado: {path}")
    elif input_dir:
        base = Path(input_dir).expanduser()
        if not base.is_absolute():
            base = (_project_root() / base).resolve()
        if not base.exists() or not base.is_dir():
            print(f"La carpeta no existe: {base}")
            return 2
        it = base.rglob("*.pdf") if recursive else base.glob("*.pdf")
        rutas = [p for p in it if p.is_file()]
    else:
        print("No se proporcionaron PDFs ni carpeta de entrada.")
        return 0

    if not rutas:
        print("No se seleccionaron archivos para procesar.")
        return 0

    out_root: Path | None = None
    if output_root:
        out_root = Path(output_root).expanduser()
        if not out_root.is_absolute():
            out_root = (_project_root() / out_root).resolve()
        out_root.mkdir(parents=True, exist_ok=True)

    print(f"Se procesarán {len(rutas)} archivos. Leyendo datos para ordenamiento...")

    # 2. Leer datos preliminares para ordenar
    batch_data = []

    for ruta in rutas:
        try:
            df_p, df_d, emp = extraer_datos_nomina(str(ruta))

            # Intentar parsear numero de empleado para orden
            num_emp = 999999
            try:
                if emp.get("Numero"):
                    num_emp = int(emp["Numero"])
            except Exception:
                pass

            batch_data.append({
                "ruta": ruta,
                "df_p": df_p,
                "df_d": df_d,
                "emp": emp,
                "num_emp": num_emp,
            })
        except Exception as e:
            print(f"Error leyendo {ruta.name}: {e}")

    if not batch_data:
        print("No se pudo leer ningún PDF correctamente.")
        return 1

    # 3. Ordenar por numero de empleado (menor a mayor)
    batch_data.sort(key=lambda x: x["num_emp"])

    if mostrar_orden:
        print("\nOrden de procesamiento (por No. Empleado):")
        for item in batch_data:
            print(f" - {item['emp'].get('Numero','')} {item['emp'].get('Nombre','')} ({item['ruta'].name})")
        print("-" * 40)

    opcion_user = int(opcion or 1)
    print(f"Procesando con Opción {opcion_user}...\n")

    trabajos = []

    cfg_op1 = (1, "70-2_4", "70-2_4")
    cfg_op2 = (2, "70-2_7", "70-2_7")
    cfg_op3 = (3, "70-2_8", "70-2_8")

    if opcion_user == 1:
        trabajos.append(cfg_op1)
    elif opcion_user == 2:
        trabajos.append(cfg_op2)
    elif opcion_user == 3:
        trabajos.append(cfg_op3)
    elif opcion_user == 4:
        trabajos = [cfg_op1, cfg_op2, cfg_op3]
    else:
        print("Opción no válida. Se usará opción 1 por defecto.")
        trabajos.append(cfg_op1)

    start_index = int(indice) if indice is not None else 1

    datos_excel_consolidados: dict[str, list[dict]] = {}
    datos_excel_consolidados_imss: dict[str, list[dict]] = {}

    for i, item in enumerate(batch_data):
        current_index = start_index + i
        ruta = item["ruta"]
        df_p = item["df_p"]
        df_d = item["df_d"]
        emp = item["emp"]

        print(f"[{current_index}] Procesando: {emp.get('Nombre','')} (ID: {emp.get('Numero','')})")

        for op_logic, folder_name, file_prefix in trabajos:
            try:
                # Crear carpeta de salida
                if out_root is None:
                    output_dir = ruta.parent / folder_name
                else:
                    output_dir = out_root / folder_name
                output_dir.mkdir(parents=True, exist_ok=True)

                # Nombre de archivo: prefijo-{indice}.pdf
                output_name = f"{file_prefix}-{current_index}.pdf"
                output_path = output_dir / output_name

                print(f"   -> Generando {folder_name}/{output_name} ...")
                marcar_pdf(ruta, output_path, df_p, df_d, opcion=op_logic, indice=current_index, emp_data=emp)

                # Generacion de Excel para opciones 1 y 3 (Calculo ISR)
                if (op_logic == 1 or op_logic == 3) and generar_excel_consolidado:
                    try:
                        sueldo_grav = 0.0
                        sueldo_exen = 0.0
                        vac_grav = 0.0
                        vac_exen = 0.0
                        isr_ret = 0.0

                        if not df_p.empty:
                            percepciones_list = []
                            for _, row in df_p.iterrows():
                                c_low = str(row["Concepto"]).lower()
                                try:
                                    percepciones_list.append({
                                        "concepto": str(row["Concepto"]),
                                        "gravado": float(row["Gravado"]),
                                        "exento": float(row["Exento"]),
                                    })
                                except Exception:
                                    pass
                                if "vacaciones" in c_low or "prima vac" in c_low:
                                    vac_grav += float(row["Gravado"])
                                    vac_exen += float(row["Exento"])
                                else:
                                    sueldo_grav += float(row["Gravado"])
                                    sueldo_exen += float(row["Exento"])
                        else:
                            percepciones_list = []

                        if not df_d.empty:
                            for _, row in df_d.iterrows():
                                if "isr" in str(row["Concepto"]).lower() or "i.s.r." in str(row["Concepto"]).lower():
                                    isr_ret += float(row["Total"])

                        ref_excel = f"70-2/4-{current_index}" if op_logic == 1 else f"70-2_8-{current_index}"

                        key = str(output_dir)
                        if key not in datos_excel_consolidados:
                            datos_excel_consolidados[key] = []

                        datos_excel_consolidados[key].append({
                            "nombre": emp.get("Nombre") or "DESCONOCIDO",
                            "no_empleado": emp.get("Numero") or "000",
                            "periodo_isr": emp.get("Periodo", ""),
                            "percepciones": percepciones_list,
                            "sueldo": sueldo_grav,
                            "vacaciones": vac_grav,
                            "exento_sueldo": sueldo_exen,
                            "exento_vac": vac_exen,
                            "isr_retenido": isr_ret,
                            "ref_str": ref_excel,
                        })
                    except Exception as ex_excel:
                        print(f"      Error preparando datos Excel: {ex_excel}")

                # Generación de Excel para opción 2 (IMSS / 70-2_7)
                if op_logic == 2 and generar_excel_imss_consolidado:
                    try:
                        imss_desc = 0.0
                        if not df_d.empty:
                            for _, row in df_d.iterrows():
                                c = str(row.get("Concepto", "") or "").lower()
                                if "imss" in c or "i.m.s.s." in c:
                                    try:
                                        imss_desc += float(row.get("Total") or 0.0)
                                    except Exception:
                                        pass

                        try:
                            salario_diario = float(emp.get("SalarioDiario") or 0.0)
                        except Exception:
                            salario_diario = 0.0

                        try:
                            dias_trab = float(emp.get("DiasTrabajados") or 0.0)
                        except Exception:
                            dias_trab = 0.0

                        sbc = 0.0
                        try:
                            sbc = float(str(emp.get("SBC") or "0").replace(",", ""))
                        except Exception:
                            sbc = 0.0

                        salario_para_excel = sbc or salario_diario

                        if not dias_trab:
                            per = str(emp.get("Periodo") or "").strip().upper()
                            if per == "QUINCENAL":
                                dias_trab = 15.0
                            elif per == "SEMANAL":
                                dias_trab = 7.0
                            elif per == "10 DÍAS" or per == "10 DIAS":
                                dias_trab = 10.0
                            elif per == "MENSUAL":
                                dias_trab = 30.0
                            elif per == "ANUAL":
                                dias_trab = 365.0

                        ref_excel = f"70-2/7-{current_index}"
                        key = str(output_dir)
                        if key not in datos_excel_consolidados_imss:
                            datos_excel_consolidados_imss[key] = []

                        datos_excel_consolidados_imss[key].append({
                            "nombre": emp.get("Nombre") or "DESCONOCIDO",
                            "no_empleado": emp.get("Numero") or "000",
                            "salario_diario": salario_para_excel,
                            "sbc": sbc,
                            "dias_trabajados": dias_trab,
                            "descontado": imss_desc,
                            "uma": uma_param,
                            "ref_str": ref_excel,
                            "pdf_name": output_name,
                        })
                    except Exception as ex_excel2:
                        print(f"      Error preparando datos Excel (70-2_7): {ex_excel2}")

            except Exception as e:
                print(f"   Error al generar {folder_name}: {e}")

    if generar_excel_consolidado and datos_excel_consolidados:
        print("\nGenerando archivos Excel consolidados...")
        for out_dir_str, lista_datos in datos_excel_consolidados.items():
            try:
                out_dir = Path(out_dir_str)
                excel_path_base = out_dir / "Respaldo_Calculos.xlsx"
                excel_path = _excel_salida_disponible(excel_path_base)
                if excel_path != excel_path_base:
                    print(f" -> Aviso: {excel_path_base.name} está abierto/bloqueado; guardando como {excel_path.name}")
                print(f" -> Creando {excel_path.name} en {out_dir.name} ({len(lista_datos)} emp)...")
                generar_excel_consolidado(lista_datos, excel_path)
            except Exception as e:
                print(f"    Error generando Excel consolidado: {e}")
            else:
                print("    [OK]")

    if generar_excel_imss_consolidado and datos_excel_consolidados_imss:
        print("\nGenerando archivos Excel consolidados (70-2_7)...")
        for out_dir_str, lista_datos in datos_excel_consolidados_imss.items():
            try:
                out_dir = Path(out_dir_str)
                excel_path_base = out_dir / "Respaldo_IMSS.xlsx"
                excel_path = _excel_salida_disponible(excel_path_base)
                if excel_path != excel_path_base:
                    print(f" -> Aviso: {excel_path_base.name} está abierto/bloqueado; guardando como {excel_path.name}")
                print(f" -> Creando {excel_path.name} en {out_dir.name} ({len(lista_datos)} emp)...")
                generar_excel_imss_consolidado(lista_datos, excel_path, plantilla="Libro2.xlsx", hoja="Hoja2")
            except Exception as e:
                print(f"    Error generando Excel consolidado (70-2_7): {e}")
            else:
                print("    [OK]")

    return 0

def main() -> int:
    parser = argparse.ArgumentParser(description="Extrae conceptos, gravado, exento y total desde PDF")
    parser.add_argument(
        "pdfs",
        nargs="*",
        help="Ruta de los PDFs (opcional, si se omite abre diálogo)",
    )
    parser.add_argument(
        "--input-dir",
        dest="input_dir",
        default=None,
        help="Carpeta con PDFs a procesar (alternativa a pasar archivos).",
    )
    parser.add_argument(
        "--recursive",
        action="store_true",
        help="Si usas --input-dir, incluye subcarpetas.",
    )
    # Argumentos adicionales para el marcado
    parser.add_argument("--opcion", type=int, default=1, help="Opcion de marcado (1, 2, 3, 4)")
    # indice opcional: Si se procesa batch, el indice es automático. Si se pasa 1 archivo, se puede forzar.
    parser.add_argument("--indice", type=int, default=None, help="Indice inicial (opcional)")
    parser.add_argument(
        "--no-prompt",
        action="store_true",
        help="No pide input() para la opción; usa --opcion directamente.",
    )

    args = parser.parse_args()
    
    rutas_pdfs = []
    
    # 1. Obtener archivos
    if args.pdfs:
        for p in args.pdfs:
            path = Path(p).expanduser()
            if not path.is_absolute():
                path = (_project_root() / path).resolve()
            if path.exists():
                rutas_pdfs.append(path)
            else:
                print(f"Advertencia: Archivo no encontrado: {path}")
    elif args.input_dir:
        input_dir = Path(args.input_dir).expanduser()
        if not input_dir.is_absolute():
            input_dir = (_project_root() / input_dir).resolve()
        if not input_dir.exists() or not input_dir.is_dir():
            print(f"La carpeta no existe: {input_dir}")
            return 2

        it = input_dir.rglob("*.pdf") if args.recursive else input_dir.glob("*.pdf")
        rutas_pdfs = [p for p in it if p.is_file()]
    else:
        # Modo Interactivo (Diálogo)
        print("Abriendo diálogo de selección de archivos...")
        try:
            root = tk.Tk()
            root.withdraw() # Ocultar ventana principal
            root.attributes('-topmost', True) # Asegurar que aparezca al frente
            
            # Usar ruta default inicial si existe
            init_dir = _project_root() / "src"
            if not init_dir.exists():
                init_dir = _project_root()

            files = filedialog.askopenfilenames(
                title="Seleccionar nóminas PDF",
                initialdir=str(init_dir),
                filetypes=[("PDF Files", "*.pdf")]
            )
            rutas_pdfs = [Path(f) for f in files]
            root.destroy()
        except Exception as e:
            print(f"Error al abrir diálogo: {e}")
            # Fallback a archivo default para pruebas si falla todo
            default = _default_pdf_path()
            if default.exists():
                print(f"Usando archivo por defecto: {default}")
                rutas_pdfs = [default]

    # Preguntar opción de marcado (o usar modo no interactivo)
    if args.no_prompt:
        opcion_user = args.opcion
    else:
        print("\nSeleccione la opción de marcado a aplicar:")
        print(" 1. Marcar 'Total Percepciones' y 'ISR' (Ref: 70-2/4-X) -> Carpeta '70-2_4'")
        print(" 2. Marcar 'SBC' y 'IMSS' (Ref: 70-2_7-X) -> Carpeta '70-2_7'")
        print(" 3. Marcar 'Total Percepciones' y 'ISR' (Ref: 70-2_8-X) -> Carpeta '70-2_8'")
        print(" 4. Generar TODAS las opciones (1, 2 y 3) en sus respectivas carpetas")

        op_input = input(f"Ingrese opción [{args.opcion}]: ").strip()
        if op_input.isdigit():
            opcion_user = int(op_input)
        else:
            opcion_user = args.opcion

    return procesar_batch(
        rutas_pdfs=rutas_pdfs,
        input_dir=Path(args.input_dir) if args.input_dir else None,
        recursive=bool(args.recursive),
        opcion=opcion_user,
        indice=args.indice,
        output_root=None,
    )

if __name__ == "__main__":
    raise SystemExit(main())