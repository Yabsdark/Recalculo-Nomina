from __future__ import annotations

import argparse
from pathlib import Path
import re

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
    
    # Regex Deducciones (D)
    # Captura: (1) Agrup, (2) No, (3) Concepto, (4) Total
    # Usamos anchor ^\s* para validar que sea inicio de cadena (tras posible limpieza)
    patron_d = re.compile(r"^\s*(\d{3})\s+(\d{3})\s+(.+?)\s+([\d,]+\.\d{2})")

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
                
                # Ignorar Subsidio solo para P/OP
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
            match_d = patron_d.search(remainder)
            
            if match_d:
                # Deducción detectada
                # Captura: (1)=Agrup, (2)=No, (3)=Concepto, (4)=Total
                concepto_d = match_d.group(3)
                total_str_d = match_d.group(4)
                
                try:
                    total_float_d = float(total_str_d.replace(',', ''))
                    
                    data_deducciones.append({
                        "Tipo": "D", # Deducción
                        "Concepto": concepto_d.strip(),
                        "Total": total_float_d,
                        "Total_Str": total_str_d
                    })
                except ValueError:
                    pass

    df_p = pd.DataFrame(data_percepciones)
    df_d = pd.DataFrame(data_deducciones)
    return df_p, df_d, empleado

def marcar_pdf(ruta_origen: Path, ruta_salida: Path, df_percepciones: pd.DataFrame):
    """
    Busca los montos extraídos en el PDF y dibuja marcas.
    Ahora recibe solo el DataFrame de Percepciones para decidir qué marcar.
    """
    doc = fitz.open(ruta_origen)
    page = doc[0]  # Trabajamos en la página 1
    
    # AJUSTE VERTICAL común
    # Negativo = sube (ej. -2), Positivo = baja (ej. 2)
    ajuste_y = -3 
    
    # Decidimos modo de operacion
    # Si hay > 1 concepto de TIPO P o OP (ya filtrado)
    modo_total = len(df_percepciones) > 1
    
    if modo_total:
        print(f"Detectados {len(df_percepciones)} conceptos (> 1). Modo 'Total' activado.")
        
        # Frase objetivo y claves
        key_phrase = "Total Percepc. más Otros Pagos"
        texto_rojo = "70-2_4-1"
        texto_azul = "1"
        
        instances = page.search_for(key_phrase)
        if not instances:
            # Intento sin el " más Otros Pagos" por si acaso cambia ligeramente
            key_phrase = "Total Percepc."
            instances = page.search_for(key_phrase)
            
        if instances:
            # Tomamos la primera instancia encontrada
            label_rect = instances[0]
            
            # Buscar palabras a la derecha dentro de la misma linea visual
            # Definimos clip rect: desde donde termina la etiqueta hasta el fin de página
            clip_rect = fitz.Rect(label_rect.x1, label_rect.y0 - 5, page.rect.width, label_rect.y1 + 5)
            words = page.get_text("words", clip=clip_rect)
            # Ordenamos por posición X (izquierda a derecha) para tomar el primer número
            words.sort(key=lambda w: w[0])
            
            monto_rect = None
            monto_text = ""
            
            for w in words:
                text = w[4]
                # Buscamos patron de monto: digitos, coma opcional, punto, 2 digitos
                if re.match(r"[\d,]+\.\d{2}", text):
                    monto_rect = fitz.Rect(w[:4])
                    monto_text = text
                    break
            
            if monto_rect:
                # DIBUJAR
                
                # AJUSTE PARA MODO TOTAL:
                # El usuario pidió "más arriba" para evitar chocar con el texto "Total Percepc..."
                # Usaremos un ajuste Y mayor (negativo sube) y alinearemos el rojo 
                # al inicio del número (x0) en vez de a su izquierda, para que quede encima del valor.
                ajuste_y_total = -11 
                
                # Rojo: alineado con el inicio del número (x0), pero arriba
                x_rojo = monto_rect.x0
                page.insert_text((x_rojo, monto_rect.y1 + ajuste_y_total), texto_rojo, color=(1, 0, 0), fontsize=9, fontname="helv")
                
                # Azul: a la derecha del número, también arriba
                x_azul = monto_rect.x1 + 4
                page.insert_text((x_azul, monto_rect.y1 + ajuste_y_total), texto_azul, color=(0, 0, 1), fontsize=9, fontname="helv")
                
                print(f"MARCADO (Modo Total): '{key_phrase}' ({monto_text}) -> Rojo: {texto_rojo}, Azul: {texto_azul}")
            else:
                print(f"Encontré '{key_phrase}' pero no vi monto válido numérico a su derecha.")
        else:
            print("No se encontró la frase 'Total Percepc. más Otros Pagos' en el PDF.")

    else:
        # MODO NORMAL (<= 2 conceptos): Marcar conceptos específicos (ej. Sueldo)
        print(f"Detectados {len(df_percepciones)} conceptos (<= 2). Modo 'Sueldo' activado.")
        
        marcas_deseadas = {
            "Sueldo": ("70-2_4-1", "1"),
        }
    
        for index, row in df_percepciones.iterrows():
            concepto = row["Concepto"]
            regla = None
            for key in marcas_deseadas:
                if key.lower() in concepto.lower():
                    regla = marcas_deseadas[key]
                    break
            
            if not regla:
                continue
                
            texto_rojo, texto_azul = regla
            monto_texto = row["Gravado_Str"]
            
            # 1. Buscar concepto
            concept_instances = page.search_for(concepto)
            if not concept_instances:
                print(f"No pude ubicar el texto del concepto: {concepto}")
                continue
                
            # 2. Buscar monto
            valor_instances = page.search_for(monto_texto)
            if not valor_instances:
                print(f"No encontré el texto del monto '{monto_texto}'.")
                continue

            # 3. Emparejar
            match_pair = None
            min_dist_y = 9999.0
            
            for c_rect in concept_instances:
                for v_rect in valor_instances:
                    dist = abs(c_rect.y1 - v_rect.y1)
                    if dist < 10:
                        if c_rect.x1 < v_rect.x0:
                            if dist < min_dist_y:
                                min_dist_y = dist
                                match_pair = (c_rect, v_rect)
            
            if match_pair:
                _, monto_rect = match_pair
                
                # Rojo a la izquierda
                ancho_rojo = fitz.get_text_length(texto_rojo, fontname="helv", fontsize=9)
                x_rojo = monto_rect.x0 - ancho_rojo - 4
                page.insert_text((x_rojo, monto_rect.y1 + ajuste_y), texto_rojo, color=(1, 0, 0), fontsize=9, fontname="helv")
                
                # Azul a la derecha
                x_azul = monto_rect.x1 + 4
                page.insert_text((x_azul, monto_rect.y1 + ajuste_y), texto_azul, color=(0, 0, 1), fontsize=9, fontname="helv")
                
                print(f"MARCADO: '{concepto}' ({monto_texto}) -> Rojo: {texto_rojo}, Azul: {texto_azul}")
            else:
                print(f"No encontré alineación para '{concepto}' y '{monto_texto}'.")

    doc.save(ruta_salida)
    print(f"PDF Marcado guardado en: {ruta_salida}")

def _project_root() -> Path:
    return Path(__file__).resolve().parents[2]

def _default_pdf_path() -> Path:
    return _project_root() / "src" / "70-2_7-2.pdf"

def main() -> int:
    parser = argparse.ArgumentParser(description="Extrae conceptos, gravado, exento y total desde PDF")
    parser.add_argument(
        "pdf",
        nargs="?",
        default=str(_default_pdf_path()),
        help="Ruta del PDF",
    )
    args = parser.parse_args()

    pdf_path = Path(args.pdf).expanduser()
    if not pdf_path.is_absolute():
        pdf_path = (_project_root() / pdf_path).resolve()

    if not pdf_path.exists():
        print(f"No se encontró el PDF: {pdf_path}")
        return 2

    try:
        # 1. Extraer datos (lectura)
        df_percepciones, df_deducciones, emp = extraer_datos_nomina(str(pdf_path))
        print("Datos extraídos exitosamente:")
        
        print(f"\n--- EMPLEADO: {emp['Numero']} - {emp['Nombre']} ---")
        if emp.get("SBC"):
            print(f"SBC: {emp['SBC']}")

        # Ajustamos las opciones de pandas
        pd.set_option('display.max_columns', None)
        pd.set_option('display.width', 1000)
        
        print("\n--- PERCEPCIONES ---")
        # Mostramos limpio (sin las columnas auxiliares _Str que usamos para búsqueda)
        cols_p = [c for c in df_percepciones.columns if not c.endswith('_Str')]
        print(df_percepciones[cols_p] if not df_percepciones.empty else "No se encontraron percepciones")
        
        print("\n--- DEDUCCIONES ---")
        cols_d = [c for c in df_deducciones.columns if not c.endswith('_Str')]
        print(df_deducciones[cols_d] if not df_deducciones.empty else "No se encontraron deducciones")
        
        # 2. Marcar PDF (escritura)
        # Generamos nombre de salida: original_marcado.pdf
        output_name = pdf_path.stem + "_marcado" + pdf_path.suffix
        output_path = pdf_path.parent / output_name
        
        # Ahora pasamos solo percepciones a marcar_pdf
        marcar_pdf(pdf_path, output_path, df_percepciones)

        return 0
    except Exception as e:
        print(f"Ocurrió un error: {e}")
        return 1

if __name__ == "__main__":
    raise SystemExit(main())