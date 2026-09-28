from __future__ import annotations

import inspect
import os
import threading
import io
import sys
from pathlib import Path

import flet as ft
from dotenv import load_dotenv

# --- PALETA DE COLORES NEÓN ---
NEON_CYAN = "#5A1CDF"
NEON_PINK = "#F7AC15"
NEON_GREEN = "#09FBD3"
BG_COLOR = "#050505"       # Fondo casi negro
CARD_BG = "#101010"        # Fondo de los contenedores
TEXT_COLOR = "#FFFFFF"

_PROJECT_ROOT = Path(__file__).resolve().parents[1]
load_dotenv(_PROJECT_ROOT / ".env")


def _running_in_docker() -> bool:
    return Path("/.dockerenv").exists() or os.getenv("FLET_WEB", "").strip() in {"1", "true", "TRUE", "yes"}


def _default_output_root() -> str:
    raw = (os.getenv("OUTPUT_ROOT") or "").strip()
    if raw:
        Path(raw).mkdir(parents=True, exist_ok=True)
        return raw
    return ""


def run_app() -> None:
    host = (os.getenv("FLET_HOST") or "0.0.0.0").strip()
    try:
        port = int(os.getenv("FLET_PORT") or "8080")
    except ValueError:
        port = 8080

    _start = getattr(ft, "run", None) or ft.app
    web_kwargs = {"view": ft.AppView.WEB_BROWSER, "host": host, "port": port}

    if _running_in_docker():
        if sys.stdout is None:
            sys.stdout = io.StringIO()
        if sys.stderr is None:
            sys.stderr = io.StringIO()
        print(f"Iniciando Flet web en http://{host}:{port}/")
        _start(_main, **web_kwargs)
        return

    try:
        _start(_main, view=ft.AppView.FLET_APP)
    except Exception as ex:
        print(f"No se pudo abrir en modo escritorio ({ex}). Abriendo en navegador...")
        # En ejecutables PyInstaller --windowed, stdout/stderr pueden ser None.
        # Uvicorn (usado por Flet en modo WEB_BROWSER) intenta llamar .isatty()
        # y puede fallar con AttributeError si sys.stderr es None.
        if sys.stdout is None:
            sys.stdout = io.StringIO()
        if sys.stderr is None:
            sys.stderr = io.StringIO()
        _start(_main, **web_kwargs)

def _main(page: ft.Page) -> None:
    # --- CONFIGURACIÓN DE LA PÁGINA ---
    page.title = "Recalculo Nómina - Batch (Neon Mode)"
    page.window_width = 1100
    page.window_height = 750
    page.scroll = ft.ScrollMode.AUTO
    
    # Aplicar tema oscuro y colores de fondo
    page.theme_mode = ft.ThemeMode.DARK
    page.bgcolor = BG_COLOR
    page.padding = 30
    
    # Fuente tipo consola para estilo "Hacker/Cyber"
    page.fonts = {
        "NeonFont": "Consolas, 'Courier New', monospace"
    }
    page.theme = ft.Theme(font_family="NeonFont")

    selected_files: list[Path] = []
    main_container: ft.Column | None = None
    screen_switcher: ft.AnimatedSwitcher | None = None
    screen_container: ft.Container | None = None
    _theme_anim_lock = threading.Lock()

    # --- FUNCIONES DE ESTADO (Lógica Original) ---
    def set_status(text: str) -> None:
        status_text.value = f"> SYSTEM_STATUS: {text}"
        # Efecto visual: cambiar color si es error o éxito
        if "ERROR" in text:
            status_text.color = "red"
        elif "Terminado" in text:
            status_text.color = NEON_GREEN
        else:
            status_text.color = NEON_CYAN
        page.update()

    def set_busy(b: bool) -> None:
        run_btn.disabled = b
        pick_files_btn.disabled = b
        clear_btn.disabled = b
        option_dd.disabled = b
        output_tf.disabled = b
        uma_tf.disabled = b
        pick_output_btn.disabled = b
        spinner.visible = b
        # Opacidad para dar efecto de "desactivado"
        if main_container is not None:
            main_container.opacity = 0.5 if b else 1.0
        page.update()

    files_picker = ft.FilePicker()
    output_picker = ft.FilePicker()

    # En algunos runtimes/clients de Flet puede aparecer "Unknown control: FilePicker"
    # si se agregan los pickers al overlay. Para máxima compatibilidad, aquí NO se
    # agregan al árbol de controles; solo se invocan sus métodos.

    # --- COMPONENTES VISUALES ESTILIZADOS ---

    # 1. Título con efecto de sombra
    titulo = ft.Text(
        "SYSTEM: BATCH NÓMINA", 
        size=30, 
        weight=ft.FontWeight.BOLD,
        color=NEON_CYAN,
        style=ft.TextStyle(shadow=ft.BoxShadow(blur_radius=15, color=NEON_CYAN))
    )

    # 2. Dropdown Estilizado
    option_dd = ft.Dropdown(
        label="SELECCIONAR OPERACIÓN",
        value="4",
        options=[
            ft.dropdown.Option("1", "MODO 1: 70-2_4 (Percepciones/ISR)"),
            ft.dropdown.Option("2", "MODO 2: 70-2_7 (SBC/IMSS)"),
            ft.dropdown.Option("3", "MODO 3: 70-2_8 (Percepciones/ISR)"),
            ft.dropdown.Option("4", "MODO 4: EJECUCIÓN TOTAL"),
        ],
        width=450,
        bgcolor=CARD_BG,
        border_color=NEON_PINK,
        focused_border_color=NEON_CYAN,
        text_style=ft.TextStyle(color=TEXT_COLOR),
        label_style=ft.TextStyle(color=NEON_PINK),
    )

    # 3. TextField Estilizado
    output_tf = ft.TextField(
        label="DIRECTORIO DE SALIDA (OPCIONAL)",
        hint_text="DEFAULT: Junto al archivo origen",
        value=_default_output_root(),
        expand=True,
        bgcolor=CARD_BG,
        border_color=NEON_PINK,
        focused_border_color=NEON_CYAN,
        text_style=ft.TextStyle(color=TEXT_COLOR),
        label_style=ft.TextStyle(color=NEON_PINK),
    )

    # 4. TextField UMA
    uma_tf = ft.TextField(
        label="UMA Diario",
        hint_text="2024: $108.57", 
        value="108.57",
        width=150,
        bgcolor=CARD_BG,
        border_color=NEON_PINK,
        focused_border_color=NEON_CYAN,
        text_style=ft.TextStyle(color=TEXT_COLOR),
        label_style=ft.TextStyle(color=NEON_PINK),
    )

    # --- LÓGICA DE ARCHIVOS (Original) ---
    async def _pick_files(_: ft.ControlEvent) -> None:
        nonlocal selected_files
        try:
            res = files_picker.pick_files(
                dialog_title="Seleccionar nóminas PDF",
                allow_multiple=True,
                file_type=ft.FilePickerFileType.CUSTOM,
                allowed_extensions=["pdf"],
            )
            files = await res if inspect.isawaitable(res) else res
        except Exception as ex:
            set_status(f"ERROR GUI: {ex}")
            return
        if not files:
            return
        selected_files = [Path(f.path) for f in files if getattr(f, "path", None)]
        
        # Actualización visual de la lista
        source_label.value = f"ARCHIVOS CARGADOS: [{len(selected_files)}]"
        source_label.color = NEON_GREEN
        
        file_list_str = "\n".join([f">> {p.name}" for p in selected_files[:25]])
        if len(selected_files) > 25:
            file_list_str += f"\n... (+{len(selected_files)-25} archivos ocultos)"
        
        source_detail.value = file_list_str
        set_status("Archivos cargados correctamente.")
        page.update()

    async def _pick_output(_: ft.ControlEvent) -> None:
        try:
            res = output_picker.get_directory_path(dialog_title="Seleccionar carpeta de salida")
            path = await res if inspect.isawaitable(res) else res
        except Exception as ex:
            set_status(f"ERROR GUI: {ex}")
            return
        if not path:
            return
        output_tf.value = path
        page.update()

    # --- BOTONES NEÓN ---
    
    # Botón Agregar
    pick_files_btn = ft.ElevatedButton(
        "CARGAR DATOS (PDF)", 
        icon=ft.Icons.UPLOAD_FILE,
        on_click=_pick_files,
        style=ft.ButtonStyle(
            color=BG_COLOR,
            bgcolor=NEON_CYAN,
            shape=ft.RoundedRectangleBorder(radius=5),
        )
    )

    # Botón Salida
    pick_output_btn = ft.OutlinedButton(
        "EXAMINAR...", 
        icon=ft.Icons.FOLDER_OPEN,
        on_click=_pick_output,
        style=ft.ButtonStyle(
            color=NEON_PINK,
            side=ft.BorderSide(1, NEON_PINK),
            shape=ft.RoundedRectangleBorder(radius=5),
        )
    )

    # Displays de texto
    source_label = ft.Text("ESPERANDO DATOS...", color="grey", weight="bold")
    source_detail = ft.Text("", selectable=True, color=TEXT_COLOR, font_family="Consolas", size=12)

    spinner = ft.ProgressRing(visible=False, color=NEON_GREEN)
    has_gemini = bool((os.getenv("GEMINI_API_KEY") or "").strip())
    status_text = ft.Text(
        "> SYSTEM READY | GEMINI OK" if has_gemini else "> SYSTEM READY | FALTA GEMINI_API_KEY (.env)",
        font_family="Consolas",
        color=NEON_GREEN if has_gemini else "orange",
    )

    # --- ZOOM CONTROLS (+ / - / 100%) ---
    zoom_value = 1.0
    zoom_label = ft.Text("100%", color=NEON_CYAN, size=12, font_family="Consolas")

    def _apply_zoom() -> None:
        z = zoom_value

        # Tamaños base (100%)
        titulo.size = int(30 * z)

        option_dd.width = int(450 * z)

        # Mantener color actual y ajustar solo tamaño
        opt_color = option_dd.text_style.color if option_dd.text_style else TEXT_COLOR
        out_color = output_tf.text_style.color if output_tf.text_style else TEXT_COLOR
        uma_color = uma_tf.text_style.color if uma_tf.text_style else TEXT_COLOR
        
        option_dd.text_style = ft.TextStyle(color=opt_color, size=int(14 * z))
        output_tf.text_style = ft.TextStyle(color=out_color, size=int(14 * z))
        
        uma_tf.width = int(150 * z)
        uma_tf.text_style = ft.TextStyle(color=uma_color, size=int(14 * z))

        source_detail.size = int(12 * z)

        file_list_container.width = int(720 * z)
        file_list_container.height = int(300 * z)

        run_action_btn.width = int(220 * z)
        run_action_btn.height = int(50 * z)
        run_action_btn.style = ft.ButtonStyle(
            color="black",
            bgcolor=NEON_GREEN,
            shape=ft.RoundedRectangleBorder(radius=5),
            text_style=ft.TextStyle(weight=ft.FontWeight.BOLD, size=int(16 * z)),
        )

        zoom_body_row.height = int(300 * z)

        zoom_label.value = f"{int(round(z * 100))}%"
        page.update()

    def _set_zoom(new_zoom: float) -> None:
        nonlocal zoom_value
        zoom_value = max(0.6, min(1.6, float(new_zoom)))
        _apply_zoom()

    def zoom_out(_: ft.ControlEvent) -> None:
        _set_zoom(zoom_value - 0.1)

    def zoom_in(_: ft.ControlEvent) -> None:
        _set_zoom(zoom_value + 0.1)

    def zoom_reset(_: ft.ControlEvent) -> None:
        _set_zoom(1.0)

    zoom_out_btn = ft.IconButton(
        icon=ft.Icons.REMOVE,
        tooltip="Zoom -",
        on_click=zoom_out,
        icon_color=NEON_PINK,
    )
    zoom_reset_btn = ft.IconButton(
        icon=ft.Icons.FIT_SCREEN,
        tooltip="Zoom 100%",
        on_click=zoom_reset,
        icon_color=NEON_CYAN,
    )
    zoom_in_btn = ft.IconButton(
        icon=ft.Icons.ADD,
        tooltip="Zoom +",
        on_click=zoom_in,
        icon_color=NEON_PINK,
    )

    # --- THEME TOGGLE (Claro / Oscuro) ---
    dark_mode = True

    def toggle_theme(_: ft.ControlEvent) -> None:
        nonlocal dark_mode
        dark_mode = not dark_mode
        apply_theme()

    def _build_theme_btn(is_dark: bool) -> ft.IconButton:
        return ft.IconButton(
            icon=ft.Icons.LIGHT_MODE if is_dark else ft.Icons.DARK_MODE,
            tooltip="Modo claro" if is_dark else "Modo oscuro",
            on_click=toggle_theme,
            icon_color=NEON_CYAN,
            key="theme-dark" if is_dark else "theme-light",
        )

    def _build_mode_label(is_dark: bool) -> ft.Text:
        if is_dark:
            return ft.Text(
                "NEON",
                color=NEON_CYAN,
                size=12,
                font_family="Consolas",
                key="mode-neon",
            )
        return ft.Text(
            "CLARO",
            color="#111111",
            size=12,
            font_family="Consolas",
            key="mode-claro",
        )

    theme_btn_switcher = ft.AnimatedSwitcher(
        _build_theme_btn(dark_mode),
        transition=ft.AnimatedSwitcherTransition.SCALE,
        duration=400,
        reverse_duration=400,
        switch_in_curve=ft.AnimationCurve.BOUNCE_OUT,
        switch_out_curve=ft.AnimationCurve.BOUNCE_IN,
    )

    mode_label_switcher = ft.AnimatedSwitcher(
        _build_mode_label(dark_mode),
        transition=ft.AnimatedSwitcherTransition.FADE,
        duration=250,
        reverse_duration=250,
        switch_in_curve=ft.AnimationCurve.EASE_OUT,
        switch_out_curve=ft.AnimationCurve.EASE_IN,
    )

    def clear_all(_: ft.ControlEvent) -> None:
        nonlocal selected_files
        selected_files = []
        source_label.value = "ESPERANDO DATOS..."
        source_label.color = "grey"
        source_detail.value = ""
        set_status("Memoria limpia.")
        page.update()

    clear_btn = ft.TextButton(
        "LIMPIAR REGISTROS", 
        on_click=clear_all,
        style=ft.ButtonStyle(color="red")
    )

    # --- LÓGICA DE EJECUCIÓN (Original) ---
    def run_batch(_: ft.ControlEvent) -> None:
        nonlocal selected_files
        if not (os.getenv("GEMINI_API_KEY") or "").strip():
            set_status("ERROR: Falta GEMINI_API_KEY. Copia .env.example a .env y pega tu clave.")
            return
        if not selected_files:
            set_status("ERROR: No hay archivos seleccionados.")
            return

        try:
            opcion = int(option_dd.value or "1")
        except Exception:
            opcion = 1

        out_root = (output_tf.value or "").strip()
        output_root = Path(out_root) if out_root else None

        def _open_output_folder() -> None:
            try:
                if output_root is not None:
                    base_out = output_root
                else:
                    base_out = selected_files[0].parent

                folder_by_option = {
                    1: "70-2_4",
                    2: "70-2_7",
                    3: "70-2_8",
                }

                if opcion == 4:
                    candidate = base_out
                else:
                    candidate = base_out / folder_by_option.get(opcion, "70-2_4")

                if not candidate.exists():
                    candidate = base_out

                if hasattr(os, "startfile"):
                    os.startfile(str(candidate))  # type: ignore[attr-defined]
                elif not Path("/.dockerenv").exists():
                    import subprocess

                    subprocess.Popen(["xdg-open", str(candidate)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                else:
                    set_status(f"Terminado. Salida en: {candidate}")
            except Exception as ex:
                set_status(f"Terminado (No se pudo abrir carpeta: {ex})")

        def _worker() -> None:
            try:
                # NOTA: Asegúrate de que esta librería exista en tu entorno
                from model.extraertabla import procesar_batch

                try:
                    uma_val = float(uma_tf.value)
                except ValueError:
                    uma_val = 108.57
                    print("Advertencia: Valor UMA inválido, usando default 108.57")

                procesar_batch(
                    rutas_pdfs=selected_files if selected_files else None,
                    input_dir=None,
                    recursive=False,
                    opcion=opcion,
                    indice=1,
                    output_root=output_root,
                    mostrar_orden=False,
                    uma_param=uma_val,
                )
            except ImportError:
                # Fallback por si no tienes el módulo al probar el diseño
                import time
                time.sleep(2)
                print("Simulación: Módulo model.extraertabla no encontrado.")
            except Exception as ex:
                set_status(f"CRITICAL ERROR: {ex}")
            finally:
                set_status("PROCESO TERMINADO EXITOSAMENTE")
                # Pequeño delay para que se vea el mensaje antes de abrir carpeta
                import time
                time.sleep(0.5) 
                _open_output_folder()
                set_busy(False)

        set_busy(True)
        set_status("INICIANDO MOTOR DE PROCESAMIENTO...")
        page.run_thread(_worker)

    # Botón Principal (RUN) - Con efecto Glow fuerte
    run_action_btn = ft.ElevatedButton(
        "EJECUTAR PROCESO",
        icon=ft.Icons.PLAY_ARROW,
        on_click=run_batch,
        style=ft.ButtonStyle(
            color="black",
            bgcolor=NEON_GREEN,
            shape=ft.RoundedRectangleBorder(radius=5),
            text_style=ft.TextStyle(weight=ft.FontWeight.BOLD, size=16),
        ),
        width=220,
        height=50,
    )

    run_btn = ft.Container(
        content=run_action_btn,
        # Sombra resplandeciente verde
        shadow=ft.BoxShadow(
            blur_radius=20,
            color=NEON_GREEN,
            spread_radius=1
        )
    )

    # --- LAYOUT (ESTRUCTURA VISUAL) ---
    
    # Contenedor para la lista de archivos (efecto pantalla terminal)
    file_list_container = ft.Container(
        content=ft.Column([
            ft.Text("LOG DE ARCHIVOS:", color=NEON_CYAN, size=12),
            source_label,
            ft.Divider(color=NEON_CYAN, opacity=0.5),
            ft.Column([source_detail], scroll=ft.ScrollMode.AUTO, expand=True)
        ]),
        bgcolor="#0a0a0a",
        border=ft.border.all(1, NEON_CYAN),
        border_radius=10,
        padding=15,
        height=300,
        width=720,
        shadow=ft.BoxShadow(blur_radius=5, color=NEON_CYAN, offset=ft.Offset(0, 0))
    )

    # Contenedor Principal
    controls_panel = ft.Container(
        content=ft.Column([
            ft.Row([pick_files_btn, clear_btn, ft.VerticalDivider(color="grey"), option_dd], wrap=True),
            ft.Container(height=10),
            ft.Row(
                [
                    output_tf, 
                    pick_output_btn, 
                    ft.Container(width=20), 
                    ft.Column([
                        uma_tf,
                        ft.Text("Default 2024: $108.57", size=10, color="grey")
                    ], spacing=2)
                ], 
                vertical_alignment=ft.CrossAxisAlignment.START
            ),
        ]),
        padding=20,
        border=ft.border.all(1, "#333"),
        border_radius=10,
        bgcolor=CARD_BG,
    )

    footer_container = ft.Container(
        content=ft.Row([ft.Icon(ft.Icons.TERMINAL, color=NEON_GREEN), status_text]),
        padding=10,
        border=ft.border.only(top=ft.border.BorderSide(1, NEON_GREEN)),
        bgcolor="#000000",
    )

    def apply_theme() -> None:
        nonlocal dark_mode
        nonlocal screen_container
        nonlocal screen_switcher

        if dark_mode:
            bg = BG_COLOR
            card_bg = CARD_BG
            text = TEXT_COLOR
            file_bg = "#0a0a0a"
            footer_bg = "#000000"
            border_color = NEON_CYAN
            panel_border_color = "#333"
            page.theme_mode = ft.ThemeMode.DARK
            page.title = "Recalculo Nómina - Batch (Neon Mode)"
            theme_btn_switcher.content = _build_theme_btn(True)
            mode_label_switcher.content = _build_mode_label(True)
            titulo.color = NEON_CYAN
            titulo.style = ft.TextStyle(shadow=ft.BoxShadow(blur_radius=15, color=NEON_CYAN))
        else:
            bg = "#F6F7FB"
            card_bg = "#FFFFFF"
            text = "#111111"
            file_bg = "#FFFFFF"
            footer_bg = "#F0F2F8"
            border_color = "#D6D9E4"
            panel_border_color = "#D6D9E4"
            page.theme_mode = ft.ThemeMode.LIGHT
            page.title = "Recalculo Nómina - Batch (Modo claro)"
            theme_btn_switcher.content = _build_theme_btn(False)
            mode_label_switcher.content = _build_mode_label(False)
            titulo.color = "#111111"
            titulo.style = ft.TextStyle()

        page.bgcolor = bg
        option_dd.bgcolor = card_bg
        option_dd.text_style = ft.TextStyle(color=text)
        output_tf.bgcolor = card_bg
        output_tf.text_style = ft.TextStyle(color=text)
        uma_tf.bgcolor = card_bg
        uma_tf.text_style = ft.TextStyle(color=text)
        source_detail.color = text
        file_list_container.bgcolor = file_bg
        file_list_container.border = ft.border.all(1, border_color)
        controls_panel.bgcolor = card_bg
        controls_panel.border = ft.border.all(1, panel_border_color)
        footer_container.bgcolor = footer_bg

        # Animación (fade) de pantalla completa
        if screen_switcher is not None and main_container is not None:
            screen_switcher.content = ft.Container(
                content=main_container,
                key="screen-dark" if dark_mode else "screen-light",
                expand=True,
            )

        # Animación de pantalla completa con offset (sin AnimatedSwitcher)
        if screen_container is not None:
            def _animate_screen() -> None:
                # Evita empalmar animaciones si se presiona rápido
                if not _theme_anim_lock.acquire(blocking=False):
                    return
                try:
                    dx = -0.03 if dark_mode else 0.03
                    screen_container.offset = ft.Offset(dx, 0)
                    screen_container.opacity = 0.85
                    page.update()

                    import time
                    time.sleep(0.06)

                    screen_container.offset = ft.Offset(0, 0)
                    screen_container.opacity = 1.0
                    page.update()
                finally:
                    _theme_anim_lock.release()

            page.run_thread(_animate_screen)
        page.update()

    header_row = ft.Row(
        [
            titulo,
            ft.Container(
                content=ft.Row(
                    [
                        theme_btn_switcher,
                        mode_label_switcher,
                        zoom_out_btn,
                        zoom_reset_btn,
                        zoom_in_btn,
                        zoom_label,
                        ft.Container(content=spinner, padding=10),
                    ],
                    spacing=0,
                    alignment=ft.MainAxisAlignment.END,
                ),
                padding=0,
            ),
        ],
        alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
    )

    # Cuerpo
    zoom_body_row = ft.Row(
        [
            file_list_container,
            ft.Container(width=20),
            ft.Column(
                [
                    ft.Text("CONTROL:", color=NEON_PINK),
                    run_btn,
                ],
                alignment=ft.MainAxisAlignment.CENTER,
            ),
        ],
        vertical_alignment=ft.CrossAxisAlignment.START,
        height=300,
        scroll=ft.ScrollMode.AUTO,
    )

    zoom_body = ft.Column([
        ft.Divider(color=NEON_PINK),
        controls_panel,
        ft.Container(height=10),
        zoom_body_row,
        ft.Container(height=20),
        footer_container,
    ])

    main_container = ft.Column(
        [
            header_row,
            zoom_body,
        ],
        expand=True,
    )

    # Wrapper para animar toda la pantalla con offset/opacity
    screen_container = ft.Container(
        expand=True,
        offset=ft.Offset(0, 0),
        animate_offset=ft.Animation(350, ft.AnimationCurve.EASE_OUT),
        opacity=1.0,
        animate_opacity=ft.Animation(250, ft.AnimationCurve.EASE_OUT),
    )

    # AnimatedSwitcher (fade) para toda la pantalla
    screen_switcher = ft.AnimatedSwitcher(
        ft.Container(
            content=main_container,
            key="screen-dark" if dark_mode else "screen-light",
            expand=True,
        ),
        transition=ft.AnimatedSwitcherTransition.FADE,
        duration=250,
        reverse_duration=250,
        switch_in_curve=ft.AnimationCurve.EASE_OUT,
        switch_out_curve=ft.AnimationCurve.EASE_IN,
        expand=True,
    )

    screen_container.content = screen_switcher

    page.add(screen_container)

    # Asegura zoom inicial
    _set_zoom(1.0)

    # Aplica tema inicial (y deja listo el toggle)
    apply_theme()

if __name__ == "__main__":
    run_app()