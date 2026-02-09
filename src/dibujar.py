from __future__ import annotations

import fitz  # PyMuPDF
import re


def _insert_text_safe(
    pagina: fitz.Page,
    pos: tuple[float, float],
    texto: str,
    *,
    fontsize: float,
    fontname: str,
    color: tuple[float, float, float],
) -> None:
    """Inserta texto y si la fuente falla, reintenta con 'helv'."""

    try:
        pagina.insert_text(
            pos,
            texto,
            fontsize=fontsize,
            fontname=fontname,
            color=color,
        )
    except Exception as exc:  # PyMuPDF lanza Exception genérica
        msg = str(exc)
        if "need font file or buffer" in msg:
            pagina.insert_text(
                pos,
                texto,
                fontsize=fontsize,
                fontname="helv",
                color=color,
            )
            return
        raise


def _insert_text_negrita_simulada(
    pagina: fitz.Page,
    pos: tuple[float, float],
    texto: str,
    *,
    fontsize: float,
    fontname: str,
    color: tuple[float, float, float],
    negrita: bool,
    pases: int = 2,
    step: float = 0.25,
) -> None:
    """Simula 'grosor' dibujando el texto varias veces con mini-offset."""

    if not negrita or pases <= 1:
        _insert_text_safe(pagina, pos, texto, fontsize=fontsize, fontname=fontname, color=color)
        return

    x, y = pos
    # offsets pequeños para dar grosor (sin moverlo demasiado)
    offsets = [(0.0, 0.0), (step, 0.0), (0.0, step), (step, step)]
    for i in range(min(pases, len(offsets))):
        ox, oy = offsets[i]
        _insert_text_safe(
            pagina,
            (x + ox, y + oy),
            texto,
            fontsize=fontsize,
            fontname=fontname,
            color=color,
        )


def _normalizar_token(token: str) -> str:
    return token.strip().strip(":" ).casefold()


def _norm_num(s: str) -> str:
    # Normaliza números tipo "5,819.89" -> "5819.89"
    return re.sub(r"[^0-9.]", "", s)


def encontrar_rectangulos_frase(pagina: fitz.Page, frase: str) -> list[fitz.Rect]:
    """Encuentra rectángulos para una frase usando coincidencia exacta por palabras.

    Esto evita coincidencias parciales (ej. 'Sueldo' NO coincide con 'Sueldos').
    """

    tokens = [_normalizar_token(t) for t in frase.split() if t.strip()]
    if not tokens:
        return []

    words = pagina.get_text("words")  # x0,y0,x1,y1,word,block,line,word_no
    if not words:
        return []

    # Agrupar por (block, line) para buscar secuencias dentro de la misma línea.
    grupos: dict[tuple[int, int], list[tuple[float, float, float, float, str, int, int, int]]] = {}
    for w in words:
        key = (int(w[5]), int(w[6]))
        grupos.setdefault(key, []).append(w)

    rects: list[fitz.Rect] = []
    for key, items in grupos.items():
        items.sort(key=lambda it: int(it[7]))
        line_tokens = [_normalizar_token(str(it[4])) for it in items]

        n = len(tokens)
        for i in range(0, len(line_tokens) - n + 1):
            if line_tokens[i : i + n] != tokens:
                continue
            r = fitz.Rect(items[i][:4])
            for j in range(i + 1, i + n):
                r |= fitz.Rect(items[j][:4])
            rects.append(r)

    return rects


def encontrar_rectangulo_valor_en_misma_linea(
    pagina: fitz.Page,
    *,
    etiqueta: str,
    valor: str,
    prefer_etiqueta: str = "bottom",
) -> fitz.Rect | None:
    """Encuentra el rectángulo del `valor` en la misma línea donde aparece `etiqueta`.

    Ideal para casos como: "Sueldo  28,500.00".
    """

    etiqueta_rects = encontrar_rectangulos_frase(pagina, etiqueta)
    etiqueta_rect = elegir_rectangulo(etiqueta_rects, prefer=prefer_etiqueta)
    if not etiqueta_rect:
        return None

    valor_cf = _normalizar_token(valor)
    valor_num = _norm_num(valor)

    words = pagina.get_text("words")
    if not words:
        return None

    # Busca la línea (block,line) que contiene la etiqueta (por intersección con su rect).
    # Si hay varias, elige la que esté más cerca del rect de etiqueta.
    candidatos_linea: list[tuple[float, tuple[int, int]]] = []
    for w in words:
        r = fitz.Rect(w[:4])
        if r.intersects(etiqueta_rect):
            key = (int(w[5]), int(w[6]))
            dist = abs(r.y0 - etiqueta_rect.y0) + abs(r.x0 - etiqueta_rect.x0)
            candidatos_linea.append((dist, key))
    if not candidatos_linea:
        return None

    _, key_linea = min(candidatos_linea, key=lambda t: t[0])

    linea = [w for w in words if (int(w[5]), int(w[6])) == key_linea]
    linea.sort(key=lambda it: int(it[7]))

    # Intenta encontrar el token del valor en esa misma línea.
    rects_valor: list[fitz.Rect] = []
    for w in linea:
        token = str(w[4])
        token_cf = _normalizar_token(token)
        if token_cf == valor_cf:
            rects_valor.append(fitz.Rect(w[:4]))
            continue
        # Comparación numérica por si viene con símbolos o separadores distintos.
        if valor_num and _norm_num(token) == valor_num:
            rects_valor.append(fitz.Rect(w[:4]))

    if rects_valor:
        return elegir_rectangulo(rects_valor, prefer="left")

    # Fallback: busca en toda la página y elige el valor más cercano a la etiqueta.
    instancias = pagina.search_for(valor)
    if not instancias:
        return None

    return min(
        instancias,
        key=lambda r: abs(r.y0 - etiqueta_rect.y0) + abs(r.x0 - etiqueta_rect.x0),
    )


def elegir_rectangulo(rects: list[fitz.Rect], prefer: str = "top") -> fitz.Rect | None:
    if not rects:
        return None

    prefer = (prefer or "top").lower()
    if prefer == "bottom":
        return max(rects, key=lambda r: (r.y0, r.x0))
    if prefer == "left":
        return min(rects, key=lambda r: (r.x0, r.y0))
    if prefer == "right":
        return max(rects, key=lambda r: (r.x1, r.y0))
    # default: top
    return min(rects, key=lambda r: (r.y0, r.x0))


def encontrar_rectangulo_etiqueta(
    pagina: fitz.Page,
    etiqueta: str,
    *,
    prefer: str = "top",
    allow_partial: bool = True,
) -> fitz.Rect | None:
    # 1) Intento exacto por palabras
    exactos = encontrar_rectangulos_frase(pagina, etiqueta)
    rect = elegir_rectangulo(exactos, prefer=prefer)
    if rect:
        return rect

    # 2) Fallback parcial (search_for) si se permite
    if not allow_partial:
        return None

    instancias = pagina.search_for(etiqueta)
    if not instancias:
        return None
    return elegir_rectangulo(list(instancias), prefer=prefer)


def insertar_texto_a_la_izquierda(
    pagina: fitz.Page,
    rect_referencia: fitz.Rect,
    texto: str,
    *,
    fontsize: float = 10,
    fontname: str = "helv",
    color: tuple[float, float, float] = (1, 0, 0),
    padding: float = 4,
    dy: float = 0,
    debug_linea: bool = False,
) -> tuple[float, float]:
    """Inserta `texto` alineado a la izquierda del rectángulo de referencia."""

    # Calcula el ancho del texto para que quede realmente “a la izquierda”.
    ancho_texto = fitz.get_text_length(texto, fontname=fontname, fontsize=fontsize)
    x = max(0.0, rect_referencia.x0 - ancho_texto - padding)
    # insert_text usa punto base; usar y1 da un posicionamiento estable.
    y = rect_referencia.y1 + dy

    pagina.insert_text(
        (x, y),
        texto,
        fontsize=fontsize,
        fontname=fontname,
        color=color,
    )

    if debug_linea:
        pagina.draw_line((x, y), (x + max(60, ancho_texto), y), color=(0, 0, 1), width=0.5)

    return x, y


def insertar_texto_a_la_izquierda_de_etiqueta(
    pagina: fitz.Page,
    etiqueta: str,
    texto: str,
    **kwargs,
) -> bool:
    prefer = kwargs.pop("prefer", "top")
    allow_partial = kwargs.pop("allow_partial", True)
    rect = encontrar_rectangulo_etiqueta(
        pagina,
        etiqueta,
        prefer=prefer,
        allow_partial=allow_partial,
    )
    if not rect:
        return False
    insertar_texto_a_la_izquierda(pagina, rect, texto, **kwargs)
    return True


def insertar_widget_texto_junto_a_valor(
    pagina: fitz.Page,
    *,
    etiqueta: str,
    valor: str,
    field_name: str,
    field_value: str,
    prefer_etiqueta: str = "bottom",
    dx: float = -6,
    width: float = 70,
    height: float | None = None,
    fontsize: float = 10,
    text_color: tuple[float, float, float] = (1, 0, 0),
) -> bool:
    """Crea un campo editable (widget) al lado del `valor` de una etiqueta.

    Por defecto lo coloca a la izquierda del número (dx negativo).
    """

    rect_valor = encontrar_rectangulo_valor_en_misma_linea(
        pagina,
        etiqueta=etiqueta,
        valor=valor,
        prefer_etiqueta=prefer_etiqueta,
    )
    if not rect_valor:
        return False

    h = height if height is not None else max(12.0, rect_valor.height)
    # Coloca el widget justo a la izquierda del valor.
    x1 = rect_valor.x0 + dx
    x0 = max(0.0, x1 - width)
    y0 = rect_valor.y0
    y1 = y0 + h

    widget = fitz.Widget()
    widget.rect = fitz.Rect(x0, y0, x1, y1)
    widget.field_name = field_name
    widget.field_value = field_value
    widget.field_type = fitz.PDF_WIDGET_TYPE_TEXT

    # Estilos (si la versión lo soporta; PyMuPDF suele aceptarlos)
    widget.text_fontsize = fontsize
    widget.text_color = text_color
    widget.border_width = 0

    pagina.add_widget(widget)
    return True


def insertar_texto_fijo_junto_a_valor(
    pagina: fitz.Page,
    *,
    etiqueta: str,
    valor: str,
    texto: str,
    prefer_etiqueta: str = "bottom",
    dx: float = -6,
    dy: float = 0,
    fontsize: float = 10,
    fontname: str = "helv",
    color: tuple[float, float, float] = (1, 0, 0),
    negrita: bool = False,
    negrita_pases: int = 2,
) -> bool:
    """Dibuja texto fijo al lado del `valor` de una etiqueta (no editable)."""

    rect_valor = encontrar_rectangulo_valor_en_misma_linea(
        pagina,
        etiqueta=etiqueta,
        valor=valor,
        prefer_etiqueta=prefer_etiqueta,
    )
    if not rect_valor:
        return False

    # Colocar el texto a la izquierda del número (dx negativo).
    x = max(0.0, rect_valor.x0 + dx)
    y = rect_valor.y1 + dy
    _insert_text_negrita_simulada(
        pagina,
        (x, y),
        texto,
        fontsize=fontsize,
        fontname=fontname,
        color=color,
        negrita=negrita,
        pases=negrita_pases,
    )
    return True


def insertar_texto_fijo_derecha_de_valor(
    pagina: fitz.Page,
    *,
    etiqueta: str,
    valor: str,
    texto: str,
    prefer_etiqueta: str = "bottom",
    dx: float = 6,
    dy: float = 0,
    fontsize: float = 10,
    fontname: str = "helv",
    color: tuple[float, float, float] = (1, 0, 0),
    negrita: bool = False,
    negrita_pases: int = 2,
) -> bool:
    """Dibuja texto fijo a la derecha del `valor` de una etiqueta (no editable)."""

    rect_valor = encontrar_rectangulo_valor_en_misma_linea(
        pagina,
        etiqueta=etiqueta,
        valor=valor,
        prefer_etiqueta=prefer_etiqueta,
    )
    if not rect_valor:
        return False

    x = rect_valor.x1 + dx
    y = rect_valor.y1 + dy
    _insert_text_negrita_simulada(
        pagina,
        (x, y),
        texto,
        fontsize=fontsize,
        fontname=fontname,
        color=color,
        negrita=negrita,
        pases=negrita_pases,
    )
    return True


def insertar_texto_fijo_abajo_de_valor(
    pagina: fitz.Page,
    *,
    etiqueta: str,
    valor: str,
    texto: str,
    prefer_etiqueta: str = "bottom",
    dx: float = 0,
    dy: float = 10,
    fontsize: float = 10,
    fontname: str = "helv",
    color: tuple[float, float, float] = (1, 0, 0),
    negrita: bool = False,
    negrita_pases: int = 2,
) -> bool:
    """Dibuja texto fijo abajo del `valor` de una etiqueta (no editable)."""

    rect_valor = encontrar_rectangulo_valor_en_misma_linea(
        pagina,
        etiqueta=etiqueta,
        valor=valor,
        prefer_etiqueta=prefer_etiqueta,
    )
    if not rect_valor:
        return False

    # Abajo del número: usar y1 como referencia y sumar dy.
    x = max(0.0, rect_valor.x0 + dx)
    # insert_text usa baseline; sumar fontsize ayuda a que quede realmente "abajo".
    y = rect_valor.y1 + dy + max(1.0, fontsize)

    # Evita colocar fuera de la página (por si queda muy abajo)
    page_rect = pagina.rect
    y = min(y, page_rect.y1 - 1)

    _insert_text_negrita_simulada(
        pagina,
        (x, y),
        texto,
        fontsize=fontsize,
        fontname=fontname,
        color=color,
        negrita=negrita,
        pases=negrita_pases,
    )
    return True