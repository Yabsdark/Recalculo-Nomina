from __future__ import annotations

import json
import os
import re
from pathlib import Path
from typing import Any

import fitz  # PyMuPDF — solo para leer texto/imagen; la extracción la hace Gemini
import pandas as pd
from dotenv import load_dotenv

# Carga .env desde la raíz del proyecto (local / CasaOS con env_file)
_ROOT = Path(__file__).resolve().parents[1]
load_dotenv(_ROOT / ".env")

_MIN_TEXT_CHARS = 80

_PROMPT = """Eres un extractor de datos de recibos de nómina / CFDI de México.
Devuelve SOLO un JSON válido (sin markdown) con esta forma exacta:

{
  "empleado": {
    "Numero": "006",
    "Nombre": "NOMBRE COMPLETO",
    "SBC": "123.45",
    "Periodo": "QUINCENAL",
    "SalarioDiario": "100.00",
    "DiasTrabajados": "15"
  },
  "percepciones": [
    {
      "Tipo": "P",
      "Concepto": "Sueldo",
      "Gravado": 19488.00,
      "Exento": 0.00,
      "Total": 19488.00
    }
  ],
  "deducciones": [
    {
      "Tipo": "D",
      "Concepto": "I.S.R. mes",
      "Total": 5819.89
    }
  ]
}

Reglas:
- Periodo debe ser una de: SEMANAL, QUINCENAL, 10 días, MENSUAL, ANUAL (o "" si no aparece).
- Tipo de percepción: "P" u "OP". Tipo de deducción: "D".
- Números como float (sin comas). Si falta un dato usa "" o 0.
- Incluye todas las percepciones y deducciones visibles (ISR, IMSS, sueldo, vacaciones, etc.).
- No inventes montos que no estén en el documento.
"""


class GeminiConfigError(RuntimeError):
    """Falta o es inválida la configuración de Gemini."""


def gemini_api_key() -> str:
    key = (os.getenv("GEMINI_API_KEY") or "").strip()
    return key


def gemini_model() -> str:
    return (os.getenv("GEMINI_MODEL") or "gemini-2.0-flash").strip()


def require_gemini_key() -> str:
    key = gemini_api_key()
    if not key:
        raise GeminiConfigError(
            "Falta GEMINI_API_KEY. Crea un archivo .env (copia .env.example) "
            "o define la variable en CasaOS / Docker."
        )
    return key


def _fmt_money(value: float) -> str:
    return f"{value:,.2f}"


def _to_float(value: Any) -> float:
    if value is None or value == "":
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).strip().replace(",", "").replace("$", "")
    try:
        return float(s)
    except ValueError:
        return 0.0


def _periodo_norm(raw: Any) -> str:
    t = str(raw or "").strip()
    if not t:
        return ""
    u = t.casefold()
    if "quincen" in u:
        return "QUINCENAL"
    if "seman" in u:
        return "SEMANAL"
    if "10" in u and "d" in u:
        return "10 días"
    if "mensual" in u:
        return "MENSUAL"
    if "anual" in u:
        return "ANUAL"
    return t


def _pdf_text_and_maybe_image(ruta_pdf: Path) -> tuple[str, bytes | None]:
    doc = fitz.open(str(ruta_pdf))
    try:
        texts: list[str] = []
        for i in range(min(len(doc), 3)):
            texts.append(doc[i].get_text("text") or "")
        full = "\n".join(texts).strip()
        if len(full) >= _MIN_TEXT_CHARS:
            return full, None
        # PDF escaneado / sin texto útil: imagen de la 1ª página
        page = doc[0]
        pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
        return full, pix.tobytes("png")
    finally:
        doc.close()


def _parse_json_payload(raw: str) -> dict[str, Any]:
    text = (raw or "").strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*", "", text)
        text = re.sub(r"\s*```$", "", text)
    data = json.loads(text)
    if not isinstance(data, dict):
        raise ValueError("Gemini no devolvió un objeto JSON.")
    return data


def _normalize_result(data: dict[str, Any]) -> tuple[pd.DataFrame, pd.DataFrame, dict[str, str]]:
    emp_raw = data.get("empleado") or {}
    if not isinstance(emp_raw, dict):
        emp_raw = {}

    empleado = {
        "Numero": str(emp_raw.get("Numero") or "").strip(),
        "Nombre": str(emp_raw.get("Nombre") or "").strip(),
        "SBC": str(emp_raw.get("SBC") or "").strip(),
        "Periodo": _periodo_norm(emp_raw.get("Periodo")),
        "SalarioDiario": str(emp_raw.get("SalarioDiario") or "").strip(),
        "DiasTrabajados": str(emp_raw.get("DiasTrabajados") or "").strip(),
    }

    # Normaliza SBC / salarios a string con 2 decimales si son numéricos
    for key in ("SBC", "SalarioDiario"):
        if empleado[key]:
            try:
                empleado[key] = _fmt_money(_to_float(empleado[key]))
            except Exception:
                pass

    data_percepciones: list[dict[str, Any]] = []
    for row in data.get("percepciones") or []:
        if not isinstance(row, dict):
            continue
        concepto = str(row.get("Concepto") or "").strip()
        if not concepto:
            continue
        if "subs al empleo" in concepto.casefold():
            continue
        gravado = _to_float(row.get("Gravado"))
        exento = _to_float(row.get("Exento"))
        total = _to_float(row.get("Total"))
        if total == 0 and (gravado or exento):
            total = gravado + exento
        tipo = str(row.get("Tipo") or "P").strip().upper()
        if tipo not in {"P", "OP"}:
            tipo = "P"
        data_percepciones.append(
            {
                "Tipo": tipo,
                "Concepto": concepto,
                "Gravado": gravado,
                "Exento": exento,
                "Total": total,
                "Gravado_Str": _fmt_money(gravado),
                "Exento_Str": _fmt_money(exento),
                "Total_Str": _fmt_money(total),
            }
        )

    data_deducciones: list[dict[str, Any]] = []
    for row in data.get("deducciones") or []:
        if not isinstance(row, dict):
            continue
        concepto = str(row.get("Concepto") or "").strip()
        if not concepto:
            continue
        if "subs al empleo" in concepto.casefold():
            continue
        total = _to_float(row.get("Total"))
        data_deducciones.append(
            {
                "Tipo": "D",
                "Concepto": concepto,
                "Total": total,
                "Total_Str": _fmt_money(total),
            }
        )

    return pd.DataFrame(data_percepciones), pd.DataFrame(data_deducciones), empleado


def extraer_datos_nomina_gemini(ruta_pdf: str | Path) -> tuple[pd.DataFrame, pd.DataFrame, dict[str, str]]:
    """Extrae empleado, percepciones y deducciones vía Gemini.

    Retorna la misma forma que el extractor anterior (df_p, df_d, empleado)
    para que marcar_pdf / Excel / procesar_batch sigan igual.
    """
    key = require_gemini_key()
    path = Path(ruta_pdf)
    if not path.exists():
        raise FileNotFoundError(f"No existe el PDF: {path}")

    text, png = _pdf_text_and_maybe_image(path)

    from google import genai
    from google.genai import types

    client = genai.Client(api_key=key)
    parts: list[Any] = [_PROMPT]
    if text:
        parts.append(f"Texto extraído del PDF ({path.name}):\n{text[:120000]}")
    else:
        parts.append(f"El PDF {path.name} no tiene texto seleccionable; usa la imagen adjunta.")
    if png:
        parts.append(types.Part.from_bytes(data=png, mime_type="image/png"))

    response = client.models.generate_content(
        model=gemini_model(),
        contents=parts,
        config=types.GenerateContentConfig(
            temperature=0.1,
            response_mime_type="application/json",
        ),
    )
    raw = getattr(response, "text", None) or ""
    if not raw and getattr(response, "candidates", None):
        # Fallback por si text viene vacío
        try:
            raw = response.candidates[0].content.parts[0].text
        except Exception as ex:
            raise RuntimeError(f"Respuesta vacía de Gemini: {ex}") from ex

    data = _parse_json_payload(raw)
    return _normalize_result(data)
