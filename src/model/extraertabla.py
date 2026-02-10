from __future__ import annotations

import argparse
from pathlib import Path
import re
import tkinter as tk
from tkinter import filedialog

import pdfplumber
import pandas as pd
import fitz  # PyMuPDF para dibujar

def extraer_datos_nomina(ruta_pdf):
    data_percepciones = []
    data_deducciones = []
    empleado = {"Numero": "", "Nombre": "", "SBC": ""}
    
    # Regex Empleado: "009 - HUGO..." (y opcionalmente termina en Ejercicio:)
    patron_empleado = re.compile(r"^\s*(\d+)\s+-\s+(.+?)(?:\s+Ejercicio:|\s*$)")
    
    # Regex SBC: "SBC: $ 123.45"
    patron_sbc = re.compile(r"SBC:\s*\$\s*([\d,]+\.\d{2})")

    # Regex Percepciones (P/OP)
    # Captura: (1) Tipo, (2) Concepto, (3) Gravado, (4) Exento, (5) Total
    patron_p = re.compile(r"(P|OP)\s+\d+\s+\d+\s+(.+?)\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})")
    
    # Regex Deducciones (D) flexible (sin anchor ^) para buscar multiples en linea
    # Captura: (1) Agrup, (2) No, (3) Concepto, (4) Total
    patron_d = re.compile(r"(\d{3})\s+(\d{3})\s+(.+?)\s+([\d,]+\.\d{2})")

    with pdfplumber.open(ruta_pdf) as pdf:
        pagina = pdf.pages[0] 
        texto = pagina.extract_text()

        for linea in texto.split('\n'):
            # Limpieza de artefacto visual común en estos PDFs (ej. 70-2/7-2)
            linea_clean = re.sub(r"\d{2}-\d/\d-\d", "", linea)
            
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
                    empleado["SBC"] = match_sbc.group(1)

            # --- 1. Intentar Percepciones ---
            match_p = patron_p.search(linea_clean)
            offset = 0
            
            if match_p:
                tipo = match_p.group(1)     # P o OP
                concepto = match_p.group(2) # Concepto
                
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
                            "Concepto": concepto.strip(),
                            "Gravado": gravado_float,
                            "Exento": exento_float,
                            "Total": total_float,
                            "Gravado_Str": gravado_str,
                            "Exento_Str": exento_str,
                            "Total_Str": total_str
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
                concepto_d = match_d.group(3).strip()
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
        texto_rojo = f"70-2_7-{indice}"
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

def main() -> int:
    parser = argparse.ArgumentParser(description="Extrae conceptos, gravado, exento y total desde PDF")
    parser.add_argument(
        "pdfs",
        nargs="*",
        help="Ruta de los PDFs (opcional, si se omite abre diálogo)",
    )
    # Argumentos adicionales para el marcado
    parser.add_argument("--opcion", type=int, default=1, help="Opcion de marcado (1, 2, 3)")
    # indice opcional: Si se procesa batch, el indice es automático. Si se pasa 1 archivo, se puede forzar.
    parser.add_argument("--indice", type=int, default=None, help="Indice inicial (opcional)")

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

    if not rutas_pdfs:
        print("No se seleccionaron archivos para procesar.")
        return 0

    print(f"Se procesarán {len(rutas_pdfs)} archivos. Leyendo datos para ordenamiento...")

    # 2. Leer datos preliminares para ordenar
    # Estructura: List of dicts
    batch_data = []

    for ruta in rutas_pdfs:
        try:
            df_p, df_d, emp = extraer_datos_nomina(str(ruta))
            
            # Intentar parsear numero de empleado para orden
            num_emp = 999999
            try:
                if emp["Numero"]:
                    num_emp = int(emp["Numero"])
            except:
                pass
            
            batch_data.append({
                "ruta": ruta,
                "df_p": df_p,
                "df_d": df_d,
                "emp": emp,
                "num_emp": num_emp
            })
        except Exception as e:
            print(f"Error leyendo {ruta.name}: {e}")

    # 3. Ordenar por numero de empleado (menor a mayor)
    batch_data.sort(key=lambda x: x["num_emp"])
    
    print("\nOrden de procesamiento (por No. Empleado):")
    for item in batch_data:
        print(f" - {item['emp']['Numero']} {item['emp']['Nombre']} ({item['ruta'].name})")
    print("-" * 40)

    # Preguntar opción de marcado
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
        
    print(f"Procesando con Opción {opcion_user}...\n")

    # Definir lista de trabajos: (opcion_logica, nombre_carpeta, prefijo_archivo)
    # Nota: Usamos guion bajo en lugar de barra para nombres de carpeta seguros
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

    # 4. Procesar y Marcar
    start_index = args.indice if args.indice is not None else 1
    
    for i, item in enumerate(batch_data):
        current_index = start_index + i
        ruta = item["ruta"]
        df_p = item["df_p"]
        df_d = item["df_d"]
        emp = item["emp"]
        
        print(f"[{current_index}] Procesando: {emp['Nombre']} (ID: {emp['Numero']})")
        
        for op_logic, folder_name, file_prefix in trabajos:
            try:
                # Crear carpeta de salida
                output_dir = ruta.parent / folder_name
                output_dir.mkdir(parents=True, exist_ok=True)
                
                # Nombre de archivo: prefijo-{indice}.pdf
                output_name = f"{file_prefix}-{current_index}.pdf"
                output_path = output_dir / output_name
                
                # Llamada a marcar_pdf con la opción específica de esta iteración
                print(f"   -> Generando {folder_name}/{output_name} ...")
                marcar_pdf(ruta, output_path, df_p, df_d, opcion=op_logic, indice=current_index, emp_data=emp)
                
            except Exception as e:
                print(f"   Error al generar {folder_name}: {e}")

    return 0

if __name__ == "__main__":
    raise SystemExit(main())