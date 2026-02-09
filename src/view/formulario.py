from __future__ import annotations

from dataclasses import replace
from pathlib import Path
import threading

import ttkbootstrap as tb
from ttkbootstrap.constants import *
from ttkbootstrap.dialogs import Messagebox
from ttkbootstrap.tableview import Tableview
import tkinter as tk
from tkinter import filedialog

from config.settings import PdfJobSettings
from control.batch_process import iter_pdfs_in_folders, procesar_pdfs


class App(tb.Window):
    def __init__(self) -> None:
        super().__init__(title="Recalculo Nómina - Procesar PDFs", themename="flatly")
        self.geometry("1100x650")

        self._pdfs: list[Path] = []
        self._output_dir: Path = (Path(__file__).resolve().parents[1] / "salida").resolve()

        self._build_ui()

    def _build_ui(self) -> None:
        root = tb.Frame(self, padding=10)
        root.pack(fill=BOTH, expand=YES)

        top = tb.Labelframe(root, text="Carpetas y opciones", padding=10)
        top.pack(fill=X)

        btns = tb.Frame(top)
        btns.pack(fill=X)

        tb.Button(btns, text="Agregar PDFs", command=self._add_pdfs, bootstyle=PRIMARY).pack(side=LEFT)
        tb.Button(btns, text="Agregar carpeta", command=self._add_folder, bootstyle=SECONDARY).pack(side=LEFT, padx=(8, 0))
        tb.Button(btns, text="Quitar seleccionados", command=self._remove_selected, bootstyle=SECONDARY).pack(
            side=LEFT, padx=(8, 0)
        )
        tb.Button(btns, text="Limpiar", command=self._clear, bootstyle=SECONDARY).pack(side=LEFT, padx=(8, 0))

        self.recursive_var = tk.BooleanVar(value=True)
        tb.Checkbutton(
            btns,
            text="Incluir subcarpetas",
            variable=self.recursive_var,
            bootstyle="info-round-toggle",
        ).pack(side=LEFT, padx=(16, 0))

        out = tb.Frame(top)
        out.pack(fill=X, pady=(10, 0))
        tb.Label(out, text="Salida:").pack(side=LEFT)
        self.out_var = tk.StringVar(value=str(self._output_dir))
        tb.Entry(out, textvariable=self.out_var).pack(side=LEFT, fill=X, expand=YES, padx=(8, 8))
        tb.Button(out, text="Elegir…", command=self._choose_output, bootstyle=INFO).pack(side=LEFT)

        # Toggles
        opts = tb.Frame(top)
        opts.pack(fill=X, pady=(10, 0))

        s = PdfJobSettings()
        self.usar_simple = tk.BooleanVar(value=s.usar_metodo_simple)
        self.usar_total2 = tk.BooleanVar(value=s.usar_metodo_total_segundo_monto)
        self.clave_izq = tk.BooleanVar(value=s.clave_a_la_izquierda)
        self.clave_abajo = tk.BooleanVar(value=s.clave_abajo)
        self.clave_negrita = tk.BooleanVar(value=s.clave_negrita)
        self.indice_negrita = tk.BooleanVar(value=s.indice_negrita)

        tb.Checkbutton(opts, text="Método 1 (simple)", variable=self.usar_simple, bootstyle="success-round-toggle").pack(
            side=LEFT
        )
        tb.Checkbutton(
            opts,
            text="Método 2 (Total $ segundo monto)",
            variable=self.usar_total2,
            bootstyle="success-round-toggle",
        ).pack(side=LEFT, padx=(10, 0))

        tb.Separator(opts, orient=VERTICAL).pack(side=LEFT, fill=Y, padx=12)

        tb.Checkbutton(
            opts,
            text="Rojo a la izquierda",
            variable=self.clave_izq,
            bootstyle="warning-round-toggle",
        ).pack(side=LEFT)
        tb.Checkbutton(
            opts,
            text="Rojo abajo",
            variable=self.clave_abajo,
            bootstyle="warning-round-toggle",
        ).pack(side=LEFT, padx=(10, 0))

        tb.Separator(opts, orient=VERTICAL).pack(side=LEFT, fill=Y, padx=12)

        tb.Checkbutton(
            opts,
            text="Rojo negrita",
            variable=self.clave_negrita,
            bootstyle="primary-round-toggle",
        ).pack(side=LEFT)
        tb.Checkbutton(
            opts,
            text="Índice negrita",
            variable=self.indice_negrita,
            bootstyle="primary-round-toggle",
        ).pack(side=LEFT, padx=(10, 0))

        # List of folders
        mid = tb.Frame(root)
        mid.pack(fill=BOTH, expand=YES, pady=(10, 0))

        left = tb.Labelframe(mid, text="PDFs seleccionados", padding=10)
        left.pack(side=LEFT, fill=Y)
        self.pdfs_list = tk.Listbox(left, height=12, width=60, selectmode=tk.EXTENDED)
        self.pdfs_list.pack(fill=Y, expand=YES)

        self.count_var = tk.StringVar(value="0 PDFs")
        tb.Label(left, textvariable=self.count_var).pack(anchor=W, pady=(8, 0))

        right = tb.Labelframe(mid, text="Resultados", padding=10)
        right.pack(side=LEFT, fill=BOTH, expand=YES, padx=(10, 0))

        # Table
        etiquetas = list(PdfJobSettings().etiquetas)
        coldata = [
            {"text": "PDF", "stretch": True},
            {"text": "Marcado", "stretch": True},
            {"text": "No. Empleado", "stretch": False},
            {"text": "Nombre", "stretch": True},
            *[{"text": e, "stretch": True} for e in etiquetas],
        ]

        self.table = Tableview(
            right,
            coldata=coldata,
            rowdata=[],
            paginated=False,
            searchable=True,
            autofit=True,
            autoalign=True,
            height=18,
            bootstyle=INFO,
        )
        self.table.pack(fill=BOTH, expand=YES)

        bottom = tb.Frame(root)
        bottom.pack(fill=X, pady=(10, 0))

        self.status_var = tk.StringVar(value="Listo")
        tb.Label(bottom, textvariable=self.status_var).pack(side=LEFT)

        self.run_btn = tb.Button(bottom, text="Procesar", command=self._run, bootstyle=SUCCESS)
        self.run_btn.pack(side=RIGHT)

    def _add_folder(self) -> None:
        d = filedialog.askdirectory(title="Selecciona una carpeta con PDFs")
        if not d:
            return
        folder = Path(d)
        pdfs = iter_pdfs_in_folders([folder], recursive=bool(self.recursive_var.get()))
        self._add_pdf_paths(pdfs)

    def _add_pdfs(self) -> None:
        files = filedialog.askopenfilenames(
            title="Selecciona uno o más PDFs",
            filetypes=[("PDF", "*.pdf"), ("Todos", "*.*")],
        )
        if not files:
            return
        self._add_pdf_paths([Path(f) for f in files])

    def _add_pdf_paths(self, paths: list[Path]) -> None:
        added = 0
        for p in paths:
            if not p.exists() or not p.is_file() or p.suffix.lower() != ".pdf":
                continue
            rp = p.resolve()
            if any(x.resolve() == rp for x in self._pdfs):
                continue
            self._pdfs.append(p)
            self.pdfs_list.insert(END, str(p))
            added += 1
        self.count_var.set(f"{len(self._pdfs)} PDFs")
        if added == 0:
            self.status_var.set("No se agregaron PDFs nuevos")

    def _remove_selected(self) -> None:
        sel = list(self.pdfs_list.curselection())
        if not sel:
            return
        for idx in sorted(sel, reverse=True):
            self.pdfs_list.delete(idx)
            self._pdfs.pop(idx)
        self.count_var.set(f"{len(self._pdfs)} PDFs")

    def _clear(self) -> None:
        self._pdfs.clear()
        self.pdfs_list.delete(0, END)
        self.count_var.set("0 PDFs")

    def _choose_output(self) -> None:
        d = filedialog.askdirectory(title="Selecciona carpeta de salida")
        if not d:
            return
        self._output_dir = Path(d)
        self.out_var.set(str(self._output_dir))

    def _build_settings(self) -> PdfJobSettings:
        base = PdfJobSettings()
        return replace(
            base,
            usar_metodo_simple=bool(self.usar_simple.get()),
            usar_metodo_total_segundo_monto=bool(self.usar_total2.get()),
            clave_a_la_izquierda=bool(self.clave_izq.get()),
            clave_abajo=bool(self.clave_abajo.get()),
            clave_negrita=bool(self.clave_negrita.get()),
            indice_negrita=bool(self.indice_negrita.get()),
        )

    def _run(self) -> None:
        if not self._pdfs:
            Messagebox.show_warning("Agrega al menos un PDF o una carpeta.", title="Faltan PDFs")
            return

        outdir = Path(self.out_var.get().strip() or str(self._output_dir))
        self._output_dir = outdir

        settings = self._build_settings()

        # Validación rápida: si eligen ambos modos, prioriza abajo
        if settings.clave_abajo and settings.clave_a_la_izquierda:
            Messagebox.show_info("Tienes ambos (izquierda y abajo). Se prioriza abajo.", title="Aviso")

        self.run_btn.configure(state=DISABLED)
        self.status_var.set("Procesando…")

        def worker() -> None:
            try:
                results, csv_path = procesar_pdfs(self._pdfs, settings=settings, output_dir=outdir)
                self.after(0, lambda: self._show_results(results, csv_path))
            except Exception as exc:
                self.after(0, lambda: Messagebox.show_error(str(exc), title="Error"))
            finally:
                self.after(0, lambda: self.run_btn.configure(state=NORMAL))

        threading.Thread(target=worker, daemon=True).start()

    def _show_results(self, results, csv_path: Path) -> None:
        # Clear and repopulate table
        self.table.delete_rows()
        etiquetas = list(PdfJobSettings().etiquetas)

        for r in results:
            row = [str(r.pdf_path), str(r.output_pdf_path or ""), (r.no_empleado or ""), (r.nombre or "")]
            row.extend([(r.montos.get(e) or "") for e in etiquetas])
            self.table.insert_row(values=row)

        self.status_var.set(f"Listo. CSV: {csv_path}")
        Messagebox.show_info(f"Terminado. CSV: {csv_path}", title="OK")


def run_app() -> None:
    app = App()
    app.mainloop()


if __name__ == "__main__":
    run_app()
