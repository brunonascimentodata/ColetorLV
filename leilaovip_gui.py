#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
GUI do coletor com as colunas exatas:
Leilão | Status | Categoria | Local | UF | Tipo | Visitas | 1º Leilão | 2º Leilão | Lote | Lances
"""
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from typing import Dict
import os, sys, webbrowser
from bs4 import BeautifulSoup

from leilaovip_coletor import fetch_html, parse_event_info, parse_lotes, to_excel, Evento, Lote

HELP_URL = "https://wa.me/5511992058579"

def resource_path(rel: str) -> str:
    base = getattr(sys, "_MEIPASS", os.path.abspath("."))
    return os.path.join(base, rel)

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Leilão VIP – Desenvolvido por Bruno Nascimento - MKT Team")
        self.geometry("1180x680"); self.minsize(980,560)
        try: self.iconphoto(True, tk.PhotoImage(file=resource_path("logolv.png")))
        except Exception: pass

        self.evento: Evento | None = None
        self.lotes: list[Lote] = []
        self._rowmap: Dict[str, Lote] = {}
        self._build_ui()

    def _build_ui(self):
        top = ttk.Frame(self, padding=8); top.pack(side=tk.TOP, fill=tk.X)
        ttk.Label(top, text="URL do evento:").pack(side=tk.LEFT)
        self.var_url = tk.StringVar(value="Cole a URL do evento aqui")
        ttk.Entry(top, textvariable=self.var_url, width=90).pack(side=tk.LEFT, padx=8)
        ttk.Button(top, text="Coletar", command=self.on_collect).pack(side=tk.LEFT)
        ttk.Button(top, text="Exportar Excel", command=self.on_export_excel).pack(side=tk.LEFT, padx=(8,0))
        ttk.Button(top, text="Ajuda", command=lambda: webbrowser.open(HELP_URL)).pack(side=tk.LEFT, padx=(8,0))
        ttk.Separator(self, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=4)

        info = ttk.Frame(self, padding=(8,4)); info.pack(side=tk.TOP, fill=tk.X)
        self.lbl_evt = ttk.Label(info, text="Evento: –  | Data/Hora: –  | Status: –  | Lotes: –  | Visitas: –  | Leiloeiro: –  | Categoria: –")
        self.lbl_evt.pack(side=tk.LEFT)

        cols = ["leilao","status","categoria","local","uf","tipo","visitas","valor1","valor2","lote","lances"]
        self.tree = ttk.Treeview(self, columns=cols, show="headings"); self.tree.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=8, pady=4)
        headers = {"leilao":"Leilão","status":"Status","categoria":"Categoria","local":"Local","uf":"UF","tipo":"Tipo","visitas":"Visitas","valor1":"1º Leilão","valor2":"2º Leilão","lote":"Lote","lances":"Lances"}
        widths = {"leilao":110,"status":90,"categoria":110,"local":180,"uf":50,"tipo":120,"visitas":80,"valor1":120,"valor2":120,"lote":70,"lances":80}
        for c in cols: self.tree.heading(c, text=headers[c]); self.tree.column(c, width=widths[c], anchor=tk.W)
        self.tree.bind("<Double-1>", self.on_open_lote)

        self.var_status = tk.StringVar(value="Pronto."); ttk.Label(self, textvariable=self.var_status, anchor=tk.W, padding=(8,4)).pack(side=tk.BOTTOM, fill=tk.X)

    # ---- ações ----
    def on_collect(self):
        url = self.var_url.get().strip()
        if not url: messagebox.showwarning("Atenção", "Informe a URL do evento."); return
        try:
            self._set_status("Baixando página…")
            html, final_url = fetch_html(url); soup = BeautifulSoup(html, "lxml")
            self._set_status("Lendo evento…"); self.evento = parse_event_info(soup, final_url)
            self._set_status("Coletando lotes…"); self.lotes = parse_lotes(soup, final_url, self.evento.evento_id)
            self._populate_tree(); self._render_event_label(); self._set_status(f"Coleta concluída: {len(self.lotes)} lote(s).")
        except Exception as e:
            messagebox.showerror("Erro na coleta", str(e)); self._set_status("Erro na coleta.")

    def _populate_tree(self):
        self.tree.delete(*self.tree.get_children()); self._rowmap.clear()
        ev = self.evento
        for lt in self.lotes:
            values = [ev.evento_id if ev else "", ev.status if ev else "", ev.categoria if ev else "",
                      lt.local, lt.uf, lt.tipo, lt.visitas, lt.valor1, lt.valor2, lt.lote, lt.lances]
            iid = self.tree.insert("", tk.END, values=values); self._rowmap[iid] = lt

    def _render_event_label(self):
        if not self.evento: return
        ev = self.evento
        txt = (f"Evento: {ev.evento_id or '–'}  | Data/Hora: {ev.data_hora or '–'}  | "
               f"Status: {ev.status or '–'}  | Lotes: {ev.lotes_total or 0}  | "
               f"Visitas: {ev.visitas or 0}  | Leiloeiro: {ev.leiloeiro or '–'}  | Categoria: {ev.categoria or '–'}")
        self.lbl_evt.configure(text=txt)

    def on_open_lote(self, _evt=None):
        sel = self.tree.focus()
        if not sel: return
        lt = self._rowmap.get(sel)
        if lt and lt.url_anuncio: webbrowser.open(lt.url_anuncio)

    def on_export_excel(self):
        if not self.lotes or not self.evento: messagebox.showwarning("Atenção", "Faça a coleta antes de exportar."); return
        base_default = f"leilaovip_{self.evento.evento_id or 'evento'}.xlsx"
        path = filedialog.asksaveasfilename(title="Salvar Excel", defaultextension=".xlsx", initialfile=base_default, filetypes=[("Excel","*.xlsx")])
        if not path: return
        try: to_excel(self.evento, self.lotes, path); self._set_status(f"Excel salvo em: {path}")
        except Exception as e: messagebox.showerror("Erro ao exportar", str(e))

    def _set_status(self, msg: str): self.var_status.set(msg); self.update_idletasks()

def main(): App().mainloop()
if __name__ == "__main__": main()
