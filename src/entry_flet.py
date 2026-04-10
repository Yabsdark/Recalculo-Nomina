from __future__ import annotations


def main() -> int:
    # Entry-point dedicado para el ejecutable (abre directamente el formulario Flet)
    from view.formulario_flet import run_app

    run_app()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
