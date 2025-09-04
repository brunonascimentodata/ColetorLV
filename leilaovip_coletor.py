#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Leilão VIP — Coletor
Coleta os campos por LOTE (precisos e na ordem pedida):
- Leilão (evento_id), Status, Categoria (dados do evento, repetidos por linha)
- Local, UF, Tipo, Visitas (do card/anúncio)
- 1º Leilão, 2º Leilão
- Lote, Lances

Uso CLI (opcional):
    python leilaovip_coletor.py "https://www.leilaovip.com.br/evento/detalhes/050925af1bra" --excel --outfile saida

Dependências: requests, beautifulsoup4, lxml, pandas, openpyxl
"""
from __future__ import annotations
import argparse, re, requests, pandas as pd
from dataclasses import dataclass, asdict
from typing import List, Tuple, Set
from urllib.parse import urljoin
from bs4 import BeautifulSoup

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")

# ---------- Utils ----------
def fetch_html(url: str) -> Tuple[str, str]:
    r = requests.get(url, headers={"User-Agent": UA}, timeout=30)
    r.raise_for_status()
    return r.text, r.url

def text(el) -> str: return el.get_text(" ", strip=True) if el else ""
def first(sel: str, ctx) -> str: n = ctx.select_one(sel); return text(n)

def brl_to_cents(s: str | None) -> int:
    if not s: return 0
    return int(re.sub(r"[^\d]", "", str(s)) or 0)

def guess_city_uf_from_str(s: str) -> tuple[str,str]:
    # heurística: ... CIDADE  UF (UF=2 letras); aceita acentos
    if not s: return "", ""
    s2 = s.strip().upper()
    m = re.search(r"([A-ZÁÉÍÓÚÂÊÔÃÕÇ0-9\s\-\.,/]+?)\s+([A-Z]{2})$", s2)
    if m:
        cidade = m.group(1).strip(" -").title()
        uf = m.group(2).upper()
        return cidade, uf
    return "", ""

# ---------- Modelos ----------
@dataclass
class Evento:
    url: str; evento_id: str; data_hora: str; lotes_total: int
    status: str; leiloeiro: str; categoria: str; visitas: int

@dataclass
class Lote:
    lote: str; local: str; uf: str; tipo: str
    visitas: int; valor1: str; valor2: str; lances: int
    url_anuncio: str

# ---------- Parse do evento ----------
def parse_event_info(soup: BeautifulSoup, base_url: str) -> Evento:
    data_hora=""; lotes_total=0; leiloeiro=""; categoria=""
    for item in soup.select(".ev-middlehd .ev-item"):
        t = text(item)
        if t.startswith("Data:"): data_hora = text(item.select_one(".ev-hl"))
        elif t.startswith("Lotes:"):
            lotes_txt = text(item.select_one(".ev-hl")); lotes_total = int(re.sub(r"[^\d]", "", lotes_txt) or 0)
        elif t.startswith("Leiloeiro:"): leiloeiro = text(item.select_one(".ev-hl"))
        elif t.startswith("Categoria:"): categoria = text(item.select_one(".ev-hl"))
    status = text(soup.select_one("#situacaoEvento"))
    evento_id=""; visitas=0
    for info in soup.select(".ev-infobox .ev-info"):
        raw = text(info)
        if "Leilão:" in raw:
            span = info.select_one("span")
            if span: evento_id = text(span)
        elif "Visitas:" in raw:
            span = info.select_one("span")
            if span: visitas = int(re.sub(r"[^\d]", "", text(span)) or 0)
    return Evento(base_url, evento_id, data_hora, lotes_total, status, leiloeiro, categoria, visitas)

def split_local(local_txt: str) -> tuple[str, str]:
    """'Local: LAVRAS - MG' -> ('LAVRAS', 'MG')"""
    if not local_txt: return "", ""
    local_txt = re.sub(r"^Local:\s*", "", local_txt, flags=re.I).strip()
    parts = [p.strip() for p in local_txt.split("-")]
    if len(parts) >= 2:
        return "-".join(parts[:-1]).strip(), parts[-1].strip()
    return guess_city_uf_from_str(local_txt)

# ---------- Parse de lotes (cards) ----------
def parse_lotes_from_cards(soup: BeautifulSoup, base_url: str) -> tuple[list[Lote], list[str]]:
    lotes: List[Lote] = []; links: list[str] = []
    cards = soup.select(".card-anuncio.card") or soup.select("[class*='card-anuncio']")
    for card in cards:
        a = card.select_one('a[href*="/evento/anuncio/"]')
        url_anuncio = urljoin(base_url, a.get("href")) if a else ""
        if url_anuncio: links.append(url_anuncio)

        tipo = first(".anc-type", card)
        local_txt = first(".anc-local", card)
        cidade, uf = split_local(local_txt)

        valor1 = first(".anc-row-3 .valor-atual", card)
        valor2 = first(".anc-row-5 .valor-atual", card)
        lances = int(re.sub(r"[^\d]", "", first(".anc-last-row .anc-count-1", card)) or 0)
        visitas = int(re.sub(r"[^\d]", "", first(".anc-row-2 .anc-count", card)) or 0)
        lote_str = first(".anc-last-row .anc-lote", card)
        lote = re.sub(r"[^\d]", "", lote_str) or lote_str or ""

        lotes.append(Lote(lote, cidade, uf, tipo, visitas, valor1, valor2, lances, url_anuncio))
    return lotes, links

# ---------- Fallback: localizar links e abrir anúncios ----------
def find_links_in_html(html: str, base_url: str) -> list[str]:
    links = set()
    for m in re.finditer(r'/(?:evento|Evento)/anuncio/[^"\\\']+', html, re.I):
        links.add(urljoin(base_url, m.group(0)))
    return sorted(links)

def try_ajax_links(evento_id: str, base_url: str) -> list[str]:
    sess = requests.Session()
    sess.headers.update({"User-Agent": UA, "Referer": base_url, "X-Requested-With": "XMLHttpRequest"})
    candidates = [
        f"/evento/anuncios/{evento_id}", f"/evento/Anuncios/{evento_id}",
        f"/evento/anunciosporleilao/{evento_id}", f"/evento/listaranuncios/{evento_id}",
        f"/evento/detalhes/{evento_id}?page=1",
    ]
    links = set()
    for path in candidates:
        url = urljoin(base_url, path)
        try:
            r = sess.get(url, timeout=20)
            if r.status_code == 200 and "/evento/anuncio/" in r.text:
                links.update(find_links_in_html(r.text, base_url))
        except Exception:
            pass
    return sorted(links)

def parse_lote_from_anuncio(url_anuncio: str) -> Lote:
    html, _ = fetch_html(url_anuncio)
    s = BeautifulSoup(html, "lxml")

    # tipo
    tipo = first(".anc-type", s)
    # Local (preferencial)
    local_txt = first(".anc-local", s)
    cidade, uf = split_local(local_txt)
    # Se vazio, tenta inferir do título/h1
    if not cidade or not uf:
        t = first(".anc-title h1", s) or first("h1", s)
        c_try, u_try = guess_city_uf_from_str(t)
        cidade = cidade or c_try; uf = uf or u_try

    # valores
    valor1 = first(".valor-atual", s)
    # 2º valor por regex se não houver seletor
    prices = re.findall(r"R\$\s*[\d\.\,]+", s.get_text(" ", strip=True))
    valor2 = prices[1] if len(prices) >= 2 else ""

    # lances / visitas / nº do lote
    lances = 0
    m_lances = re.search(r"\bLances?\b\s*:?[\s ]*(\d+)", s.get_text(" ", strip=True), re.I)
    if m_lances: lances = int(m_lances.group(1))
    visitas = 0
    m_vis = re.search(r"\bVisitas?\b\s*:?[\s ]*(\d+)", s.get_text(" ", strip=True), re.I)
    if m_vis: visitas = int(m_vis.group(1))
    lote = ""
    m_lote = re.search(r"\bLote\s*(\d+)\b", s.get_text(" ", strip=True), re.I)
    if m_lote: lote = m_lote.group(1)

    return Lote(lote, cidade, uf, tipo, visitas, valor1, valor2, lances, url_anuncio)

def parse_lotes(soup: BeautifulSoup, base_url: str, evento_id: str) -> list[Lote]:
    lotes, links = parse_lotes_from_cards(soup, base_url)
    if lotes: return lotes
    if not links:
        links = find_links_in_html(str(soup), base_url)
    if not links:
        links = try_ajax_links(evento_id, base_url)
    # abre cada anúncio
    out: list[Lote] = []
    for lk in links:
        try:
            out.append(parse_lote_from_anuncio(lk))
        except Exception:
            continue
    return out

# ---------- Export ----------
def to_excel(evento: Evento, lotes: list[Lote], out_xlsx: str) -> None:
    # monta a aba Lotes com as colunas EXATAS
    rows = []
    for lt in lotes:
        rows.append({
            "Leilão": evento.evento_id,
            "Status": evento.status,
            "Categoria": evento.categoria,
            "Local": lt.local,
            "UF": lt.uf,
            "Tipo": lt.tipo,
            "Visitas": lt.visitas,
            "1º Leilão": lt.valor1,
            "2º Leilão": lt.valor2,
            "Lote": lt.lote,
            "Lances": lt.lances,
        })
    df_lotes = pd.DataFrame(rows, columns=["Leilão","Status","Categoria","Local","UF","Tipo","Visitas","1º Leilão","2º Leilão","Lote","Lances"])
    df_evt = pd.DataFrame([asdict(evento)])
    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as wr:
        df_evt.to_excel(wr, index=False, sheet_name="ResumoEvento")
        df_lotes.to_excel(wr, index=False, sheet_name="Lotes")

# ---------- CLI ----------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("url")
    ap.add_argument("--excel", action="store_true")
    ap.add_argument("--outfile", default=None)
    a = ap.parse_args()
    html, final = fetch_html(a.url); soup = BeautifulSoup(html, "lxml")
    ev = parse_event_info(soup, final); lotes = parse_lotes(soup, final, ev.evento_id)
    base = a.outfile or f"leilaovip_{ev.evento_id or 'evento'}"
    if a.excel: to_excel(ev, lotes, f"{base}.xlsx")
    print(f"Evento {ev.evento_id}: {len(lotes)} lote(s)")

if __name__ == "__main__":
    main()
