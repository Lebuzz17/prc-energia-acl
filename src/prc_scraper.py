#!/usr/bin/env python3
"""
PRC Scraper v3 — Preço de Referência Comparável
Coleta automatizada de PRCs de comercializadoras de energia

Uso: python prc_scraper.py
     python prc_scraper.py --mes 2026-04
"""

# ═══════════════════════════════════════════════════════
# AUTO-INSTALAÇÃO DE DEPENDÊNCIAS
# ═══════════════════════════════════════════════════════
import subprocess, sys


def instalar(pacote):
    subprocess.check_call([sys.executable, "-m", "pip", "install", pacote, "-q"])


DEPS = {
    "requests": "requests",
    "bs4": "beautifulsoup4",
    "openpyxl": "openpyxl",
    "pdfplumber": "pdfplumber",
}

for modulo, pip_nome in DEPS.items():
    try:
        __import__(modulo)
    except ImportError:
        print(f"Instalando {pip_nome}...")
        instalar(pip_nome)

# ═══════════════════════════════════════════════════════

import os, re, logging, argparse, io
from datetime import datetime
from dataclasses import dataclass, field
from typing import List, Dict, Tuple
from urllib.parse import urljoin, unquote

import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pdfplumber

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s", datefmt="%Y-%m-%d %H:%M:%S")
log = logging.getLogger("prc")

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "pt-BR,pt;q=0.9,en;q=0.8",
}

SUBMERCADOS = ["SE/CO", "S", "NE", "N"]
PRODUTOS = [
    ("Convencional", "Anual"), ("Convencional", "Trianual"), ("Convencional", "Quinquenal"),
    ("I50", "Anual"), ("I50", "Trianual"), ("I50", "Quinquenal"),
    ("I100", "Anual"), ("I100", "Trianual"), ("I100", "Quinquenal"),
]


# ═══════════════════════════════════════════════════════
@dataclass
class PRC:
    nome: str
    url: str
    sucesso: bool = False
    data_atualizacao: str = ""
    erro: str = ""
    aviso: str = ""
    dados: Dict[str, Dict[Tuple[str, str], float]] = field(default_factory=dict)

    def __post_init__(self):
        if not self.dados:
            for s in SUBMERCADOS:
                self.dados[s] = {p: 0.0 for p in PRODUTOS}

    def set(self, sub, tipo, prazo, val):
        k = (tipo, prazo)
        if sub in self.dados and k in self.dados[sub]:
            self.dados[sub][k] = val

    def count(self):
        return sum(1 for s in self.dados.values() for v in s.values() if v > 0)


# ═══════════════════════════════════════════════════════
# UTILIDADES
# ═══════════════════════════════════════════════════════
def fetch(url, timeout=30):
    try:
        r = requests.get(url, headers=HEADERS, timeout=timeout, verify=True, allow_redirects=True)
        r.raise_for_status()
        return r
    except requests.exceptions.SSLError:
        try:
            r = requests.get(url, headers=HEADERS, timeout=timeout, verify=False, allow_redirects=True)
            r.raise_for_status()
            return r
        except:
            return None
    except:
        return None


def read_pdf(url):
    r = fetch(url)
    if not r:
        return None
    try:
        pdf = pdfplumber.open(io.BytesIO(r.content))
        txt = "\n".join(p.extract_text() or "" for p in pdf.pages)
        pdf.close()
        return txt
    except Exception as e:
        log.debug(f"Erro lendo PDF: {e}")
        return None


def find_date(txt):
    for p in [r'(\d{2}/\d{2}/\d{4})', r'(\d{2}\.\d{2}\.\d{4})']:
        m = re.search(p, txt)
        if m:
            return m.group(1)
    return ""


def clean_val(t):
    if not t:
        return 0.0
    t = re.sub(r'[Rr]\$[\s\xa0]*', '', t.strip()).replace('\xa0', '').replace(' ', '')
    if t in ['-', '–', '—', 'N/A', 'n/a', 'ND', '']:
        return 0.0
    try:
        if ',' in t and '.' in t:
            t = t.replace('.', '').replace(',', '.')
        elif ',' in t:
            t = t.replace(',', '.')
        v = float(t)
        return round(v, 2) if v > 0 else 0.0
    except:
        return 0.0


def find_pdf_link(html, base_url, keywords=None):
    """Encontra link de PDF na página. Prioriza PDFs que contêm mais keywords."""
    if keywords is None:
        keywords = ["prc", "preco", "preço", "referencia", "referência", "padrao", "padrão"]
    soup = BeautifulSoup(html, "html.parser")
    candidates = []
    # Buscar em tags <a>
    for a in soup.find_all("a", href=True):
        href = a["href"]
        if not href.endswith(".pdf"):
            continue
        full = href if href.startswith("http") else urljoin(base_url, href)
        txt = (unquote(full) + " " + a.get_text()).lower()
        score = sum(1 for kw in keywords if kw in txt)
        if score > 0:
            candidates.append((score, full))
    # Fallback: regex no HTML raw (HubSpot, Wix, etc)
    if not candidates:
        matches = re.findall(r'href=["\']([^"\']*\.pdf[^"\']*)["\']', html)
        matches += re.findall(r'https?://[^\s"\'<>]+\.pdf', html)
        for m in set(matches):
            full = m if m.startswith("http") else urljoin(base_url, m)
            txt = unquote(full).lower()
            score = sum(1 for kw in keywords if kw in txt)
            if score > 0:
                candidates.append((score, full))
    if candidates:
        candidates.sort(key=lambda x: x[0], reverse=True)
        return candidates[0][1]
    return None


# ═══════════════════════════════════════════════════════
# PARSER DE PDF GENÉRICO (calibrado com PDFs reais)
# ═══════════════════════════════════════════════════════
NORM_SUB = {
    "se/co": "SE/CO", "seco": "SE/CO", "sudeste/centro-oeste": "SE/CO",
    "sudeste/co": "SE/CO", "sudeste": "SE/CO", "se": "SE/CO",
    "s": "S", "sul": "S",
    "ne": "NE", "nordeste": "NE",
    "n": "N", "norte": "N",
}


def norm_sub(t):
    return NORM_SUB.get(t.strip().lower().replace("  ", " "))


def parse_pdf(txt, res):
    """
    Parser genérico calibrado com os textos REAIS dos PDFs (diagnóstico3):

    Cemig:    NORDESTE 263 254 244 299 287 276  (header MISTO, sub + 6 nums)
    Ecom:     Valor único por prazo, todos submercados iguais (320 / 300 / 280)
    Electra:  Incentivada 50% Anual jan/25 dez/25 186 186 181 181
    Engie:    "Preço 338,00 277,00 251,00" com submercado em linhas anteriores
    Matrix:   "CONV SE/CO 370 305 282 255 219 370 319 286" (cols: anos + resumo)
    Newave:   "2025 327 362 328 363" com submercados em blocos (SE/CO+S, NE+N)
    TC Com:   "ANO 250 250 250 250" / "3 250..." / "5 250..."
    Ultragaz: "2026 362,10 395,00 2026 346,80 346,80" (anos por linha, 2 blocos)
    """
    lines = [l.strip() for l in txt.split("\n") if l.strip()]
    tipo_ctx = None
    sub_ctx = None
    pending_sub = None  # For Cemig: submercado on one line, values on next
    # Para Newave: rastrear blocos de submercados
    newave_subs = []  # [(sub1, sub2)] do bloco atual
    # Para Ultragaz: rastrear bloco atual
    ultra_block = None  # ("SE/CO","S") ou ("NE","N")

    res.data_atualizacao = find_date(txt)

    # ── Pré-scan: detectar formato ──
    full = "\n".join(lines).lower()
    is_matrix = "conv se/co" in full or "conv sul" in full or "ei50 se/co" in full
    is_newave = "submercado: se/co" in full or "submercado: s" in full
    is_ultragaz = "fonte com 50% de desconto" in full or "ultragaz comercializadora" in full
    is_ecom = ("1 ano" in full and "3 anos" in full and "5 anos" in full
               and "submercados atendidos" in full)

    for line in lines:
        ll = line.lower().replace("  ", " ").strip()
        tokens = line.split()
        if not tokens:
            continue

        # ══ FORMATO MATRIX: "CONV SE/CO 370 305 282 255 219 370 319 286" ══
        if is_matrix:
            m = re.match(r'(CONV|EI50|EI100)\s+(SE/CO|SUL|NE|N)\s+(.+)', line, re.IGNORECASE)
            if m:
                tipo_str = m.group(1).upper()
                sub_str = m.group(2)
                tipo = {"CONV": "Convencional", "EI50": "I50", "EI100": "I100"}.get(tipo_str)
                sub = norm_sub(sub_str)
                nums = [clean_val(t) for t in m.group(3).split() if clean_val(t) >= 50]
                # Últimas 3 colunas = Anual, Trianual, Quinquenal
                if len(nums) >= 3 and tipo and sub:
                    res.set(sub, tipo, "Anual", nums[-3])
                    res.set(sub, tipo, "Trianual", nums[-2])
                    res.set(sub, tipo, "Quinquenal", nums[-1])
                    res.sucesso = True
            continue

        # ══ FORMATO NEWAVE: blocos "Submercado: SE/CO  Submercado: S" ══
        if is_newave:
            # Detectar bloco de submercados
            subs_in_line = re.findall(r'submercado:\s*(\S+)', ll)
            if subs_in_line:
                newave_subs = [norm_sub(s) for s in subs_in_line if norm_sub(s)]
                continue
            # Linhas de dados: "2025 327 362 328 363" ou "2025 à 2027 302 337 302 337"
            if newave_subs and re.match(r'\d{4}', tokens[0]):
                # Filtrar números: excluir anos (2020-2035) e pegar só preços
                nums = []
                for t in tokens:
                    v = clean_val(t)
                    if 50 <= v <= 999:  # preços ficam nessa faixa, anos são >2000
                        nums.append(v)
                # Determinar prazo
                if "à" in line or "a " in line[5:]:
                    years = re.findall(r'\d{4}', line)
                    span = int(years[-1]) - int(years[0]) + 1 if len(years) >= 2 else 1
                    prazo = "Quinquenal" if span >= 4 else "Trianual"
                else:
                    prazo = "Anual"
                # nums: conv1, inc1, conv2, inc2 (para 2 subs)
                if len(nums) >= 4 and len(newave_subs) >= 2:
                    res.set(newave_subs[0], "Convencional", prazo, nums[0])
                    res.set(newave_subs[0], "I50", prazo, nums[1])
                    res.set(newave_subs[1], "Convencional", prazo, nums[2])
                    res.set(newave_subs[1], "I50", prazo, nums[3])
                    res.sucesso = True
            continue

        # ══ FORMATO ULTRAGAZ: "2026 362,10 395,00  2026 346,80 346,80" ══
        if is_ultragaz:
            # Detectar bloco: "Sudeste | Sul    Nordeste | Norte"
            if "sudeste" in ll and "sul" in ll and "nordeste" in ll:
                ultra_block = "header"  # 4 submercados na mesma tabela
            elif "sudeste" in ll and "sul" in ll:
                ultra_block = "seco_s"
            elif "nordeste" in ll and "norte" in ll:
                ultra_block = "ne_n"
            # Linhas de dados: "2026 362,10 395,00 2026 346,80 346,80"
            if ultra_block and re.match(r'\d{4}', tokens[0]):
                year = int(tokens[0])
                nums = [clean_val(t) for t in tokens if clean_val(t) >= 50 and clean_val(t) < 999]
                # Mapear ano para prazo: 2026=Anual, 2028=Trianual, 2030=Quinquenal
                prazo = None
                if year == 2026:
                    prazo = "Anual"
                elif year == 2028:
                    prazo = "Trianual"
                elif year == 2030:
                    prazo = "Quinquenal"
                if prazo and len(nums) >= 4:
                    # Ordem: SE/CO, Sul, NE, Norte
                    res.set("SE/CO", "I50", prazo, nums[0])
                    res.set("S", "I50", prazo, nums[1])
                    res.set("NE", "I50", prazo, nums[2])
                    res.set("N", "I50", prazo, nums[3])
                    res.sucesso = True
                elif prazo and len(nums) >= 2:
                    # 2 valores = 2 submercados do bloco atual
                    if ultra_block in ["header", "seco_s"]:
                        res.set("SE/CO", "I50", prazo, nums[0])
                        res.set("S", "I50", prazo, nums[1] if len(nums) > 1 else nums[0])
                    if ultra_block in ["ne_n"] or (ultra_block == "header" and len(nums) >= 4):
                        idx = 2 if len(nums) >= 4 else 0
                        res.set("NE", "I50", prazo, nums[idx])
                        res.set("N", "I50", prazo, nums[idx + 1] if idx + 1 < len(nums) else nums[idx])
                    res.sucesso = True
            continue

        # ══ FORMATO ECOM: valor único para todos os submercados ══
        if is_ecom:
            # Valores podem ser "320 300 280" na mesma linha ou separados
            # Ou "320" sozinho numa linha
            nums_ecom = [clean_val(t) for t in tokens if 50 < clean_val(t) < 999]
            if len(nums_ecom) == 3:
                # 3 valores = Anual, Trianual, Quinquenal (todos submercados iguais)
                for sub in SUBMERCADOS:
                    res.set(sub, "Convencional", "Anual", nums_ecom[0])
                    res.set(sub, "Convencional", "Trianual", nums_ecom[1])
                    res.set(sub, "Convencional", "Quinquenal", nums_ecom[2])
                res.sucesso = True
            elif len(nums_ecom) == 1:
                # Valor isolado — preencher próximo prazo disponível
                for prazo in ["Anual", "Trianual", "Quinquenal"]:
                    if res.dados["SE/CO"].get(("Convencional", prazo), 0) == 0:
                        for sub in SUBMERCADOS:
                            res.set(sub, "Convencional", prazo, nums_ecom[0])
                        res.sucesso = True
                        break
            continue

        # ══ FORMATOS GENÉRICOS (Cemig, Electra, Engie, TC Com) ══

        # Detectar tipo de energia
        has_conv = "convencional" in ll
        has_inc = "incentivada" in ll or "incentiv" in ll
        if has_conv and has_inc:
            tipo_ctx = "MISTO"
        elif has_conv:
            tipo_ctx = "Convencional"
        elif any(x in ll for x in ["incentivada 100", "i100", "i-100"]):
            tipo_ctx = "I100"
        elif any(x in ll for x in ["incentivada 50", "i50", "i-50", "ei50"]):
            tipo_ctx = "I50"
        elif "incentivada" in ll:
            tipo_ctx = "I50"

        # Detectar submercado no contexto (Engie)
        for txt_sub in ["sudeste/centro-oeste", "sudeste/co", "nordeste", "sudeste", "norte", "sul", "se/co"]:
            if txt_sub in ll:
                s = norm_sub(txt_sub)
                if s:
                    sub_ctx = s
                    break

        # Formato Cemig/Libra: "NORDESTE 263 254 244 299 287 276"
        # OR pdfplumber split: "NORDESTE" on one line, "263 254 244 299 287 276" on next
        # Also handles: "Anual - 2026 270,25 270,25 250,25 267,25"
        sub = norm_sub(tokens[0])
        skip = 1
        if not sub and len(tokens) >= 2:
            combined = tokens[0] + tokens[1]
            sub = norm_sub(combined) or norm_sub(tokens[0] + "/" + tokens[1])
            if sub:
                skip = 2
        if sub:
            nums = [clean_val(t) for t in tokens[skip:] if 50 <= clean_val(t) <= 999]
            # Check if this is a header line (all remaining tokens are submercados too)
            remaining_are_subs = all(norm_sub(t) for t in tokens[skip:] if t.strip())
            if remaining_are_subs and len(tokens) > skip:
                # Header line like "SE/CO S NE N" — skip
                continue
            if len(nums) >= 6 and tipo_ctx in ["MISTO", None]:
                for i, prazo in enumerate(["Anual", "Trianual", "Quinquenal"]):
                    res.set(sub, "Convencional", prazo, nums[i])
                    res.set(sub, "I50", prazo, nums[i + 3])
                res.sucesso = True
            elif len(nums) >= 3 and tipo_ctx and tipo_ctx != "MISTO":
                for i, prazo in enumerate(["Anual", "Trianual", "Quinquenal"]):
                    if i < len(nums):
                        res.set(sub, tipo_ctx, prazo, nums[i])
                res.sucesso = True
            elif len(nums) == 0:
                # Submercado sozinho na linha — guardar para a próxima linha de números
                pending_sub = sub
            continue

        # Linha de números SEM submercado — usar pending_sub (Cemig pdfplumber split)
        if pending_sub:
            nums = [clean_val(t) for t in tokens if 50 <= clean_val(t) <= 999]
            if len(nums) >= 6 and tipo_ctx in ["MISTO", None]:
                for i, prazo in enumerate(["Anual", "Trianual", "Quinquenal"]):
                    res.set(pending_sub, "Convencional", prazo, nums[i])
                    res.set(pending_sub, "I50", prazo, nums[i + 3])
                res.sucesso = True
                pending_sub = None
                continue
            elif len(nums) >= 3 and tipo_ctx and tipo_ctx != "MISTO":
                for i, prazo in enumerate(["Anual", "Trianual", "Quinquenal"]):
                    if i < len(nums):
                        res.set(pending_sub, tipo_ctx, prazo, nums[i])
                res.sucesso = True
                pending_sub = None
                continue

        # Formato Electra: "Incentivada 50% Anual jan/25 dez/25 186 186 181 181"
        prazo_found = None
        for token in tokens:
            tl = token.lower()
            if tl == "anual":
                prazo_found = "Anual"
            elif tl in ["trianual", "trienal"]:
                prazo_found = "Trianual"
            elif tl == "quinquenal":
                prazo_found = "Quinquenal"
        if prazo_found and tipo_ctx and tipo_ctx != "MISTO":
            nums = [clean_val(t) for t in tokens if 50 <= clean_val(t) <= 999]
            if len(nums) >= 4:
                res.set("SE/CO", tipo_ctx, prazo_found, nums[0])
                res.set("S", tipo_ctx, prazo_found, nums[1])
                res.set("NE", tipo_ctx, prazo_found, nums[2])
                res.set("N", tipo_ctx, prazo_found, nums[3])
                res.sucesso = True
            continue
        # Same but for MISTO: "Anual 2026 281,90 281,90 246,98 253,58 309,96 309,96 275,04 281,64"
        if prazo_found and tipo_ctx == "MISTO":
            nums = [clean_val(t) for t in tokens if 50 <= clean_val(t) <= 999]
            if len(nums) >= 8:
                # 4 conv + 4 inc (SE/CO, S, NE, N for each)
                for i, sub in enumerate(["SE/CO", "S", "NE", "N"]):
                    res.set(sub, "Convencional", prazo_found, nums[i])
                    res.set(sub, "I50", prazo_found, nums[i + 4])
                res.sucesso = True
            elif len(nums) >= 4:
                # Fallback: just 4 values for whichever type
                for i, sub in enumerate(["SE/CO", "S", "NE", "N"]):
                    res.set(sub, "Convencional", prazo_found, nums[i])
                res.sucesso = True
            continue

        # Linhas com 4 valores SEM prazo (Light Com I50: "309,96 309,96 275,04 281,64")
        if not prazo_found and tipo_ctx and tipo_ctx != "MISTO":
            nums = [clean_val(t) for t in tokens if 50 <= clean_val(t) <= 999]
            if len(nums) == 4:
                for prazo in ["Anual", "Trianual", "Quinquenal"]:
                    if res.dados["SE/CO"].get((tipo_ctx, prazo), 0) == 0:
                        res.set("SE/CO", tipo_ctx, prazo, nums[0])
                        res.set("S", tipo_ctx, prazo, nums[1])
                        res.set("NE", tipo_ctx, prazo, nums[2])
                        res.set("N", tipo_ctx, prazo, nums[3])
                        res.sucesso = True
                        break
                continue

        # Formato Engie: "Preço 407,00 373,00 350,00 Preço 391,00 334,00 321,00"
        # Pode ter 1 ou 2 blocos "Preço" na mesma linha (2 submercados lado a lado)
        if ll.startswith("preço") or ll.startswith("preco"):
            # Detectar submercados das linhas anteriores
            # Engie: "Submercado Sudeste/Centro-Oeste Submercado Nordeste" na mesma linha
            # sub_ctx tem o ÚLTIMO detectado; precisamos rastrear os 2
            nums = [clean_val(t) for t in tokens if 50 <= clean_val(t) <= 999]
            preco_count = ll.count("preço") + ll.count("preco")
            if preco_count >= 2 and len(nums) >= 6:
                # 2 submercados lado a lado: usar _engie_subs
                if hasattr(res, '_engie_subs') and len(res._engie_subs) >= 2:
                    s1, s2 = res._engie_subs[0], res._engie_subs[1]
                    tipo_eff = tipo_ctx if tipo_ctx and tipo_ctx != "MISTO" else "I50"
                    for i, prazo in enumerate(["Anual", "Trianual", "Quinquenal"]):
                        res.set(s1, tipo_eff, prazo, nums[i])
                        res.set(s2, tipo_eff, prazo, nums[i + 3])
                    res.sucesso = True
            elif len(nums) >= 3 and sub_ctx and tipo_ctx and tipo_ctx != "MISTO":
                for i, prazo in enumerate(["Anual", "Trianual", "Quinquenal"]):
                    if i < len(nums):
                        res.set(sub_ctx, tipo_ctx, prazo, nums[i])
                res.sucesso = True
            continue

        # Rastrear submercados para Engie (múltiplos na mesma linha)
        # "Submercado Sudeste/Centro-Oeste Submercado Nordeste"
        if "submercado" in ll:
            subs_in_line = []
            # Split by "submercado" and parse each part
            parts = re.split(r'submercado\s*', ll)
            for part in parts:
                part = part.strip()
                if not part:
                    continue
                for key in ["sudeste/centro-oeste", "nordeste", "norte", "sul", "se/co"]:
                    if part.startswith(key):
                        s = norm_sub(key)
                        if s and s not in subs_in_line:
                            subs_in_line.append(s)
                        break
            if subs_in_line:
                res._engie_subs = subs_in_line

        # Formato TC Com: "ANO 250 250 250 250"
        prazo_tc = None
        if tokens[0].upper() == "ANO":
            prazo_tc = "Anual"
        elif tokens[0] == "3":
            prazo_tc = "Trianual"
        elif tokens[0] == "5":
            prazo_tc = "Quinquenal"
        if prazo_tc:
            nums = [clean_val(t) for t in tokens[1:] if clean_val(t) >= 50]
            eff = tipo_ctx if tipo_ctx and tipo_ctx != "MISTO" else "Convencional"
            if len(nums) >= 4:
                res.set("SE/CO", eff, prazo_tc, nums[0])
                res.set("S", eff, prazo_tc, nums[1])
                res.set("NE", eff, prazo_tc, nums[2])
                res.set("N", eff, prazo_tc, nums[3])
                res.sucesso = True
                if prazo_tc == "Quinquenal" and eff == "Convencional":
                    tipo_ctx = "I50"


# ═══════════════════════════════════════════════════════
# PARSERS POR COMERCIALIZADORA
# ═══════════════════════════════════════════════════════

def _pdf_from_page(res, pdf_keywords=None):
    """Padrão: acessa página → acha PDF → lê PDF → parse."""
    r = fetch(res.url)
    if not r:
        res.erro = f"Não foi possível acessar: {res.url}"
        return
    link = find_pdf_link(r.text, res.url, pdf_keywords)
    if not link:
        res.erro = f"Link do PDF de PRC não encontrado na página"
        return
    log.info(f"    PDF: {link}")
    txt = read_pdf(link)
    if not txt:
        res.erro = f"Não foi possível ler o PDF: {link}"
        return
    parse_pdf(txt, res)


def p_cemig(res):
    log.info("  → Cemig (PDF na página)")
    # Cemig tem 2 PDFs: minuta de contrato e PRC. Priorizar o que tem "comparav" ou "referencia-comparav"
    _pdf_from_page(res, ["comparav", "prc"])


def p_ecom(res):
    log.info("  → Ecom (HubFS PDF)")
    r = fetch(res.url)
    if not r:
        res.erro = f"Não foi possível acessar: {res.url}"
        return
    # Ecom usa HubSpot, PDFs estão no HTML raw mas não em tags <a> normais
    link = find_pdf_link(r.text, res.url, ["prc", "preco", "preço", "referencia", "referência", "compar", "PDC"])
    if not link:
        res.erro = "PDF de PRC não encontrado (HubSpot). Verificar manualmente."
        return
    log.info(f"    PDF: {link}")
    txt = read_pdf(link)
    if not txt:
        res.erro = f"Não foi possível ler o PDF: {link}"
        return
    parse_pdf(txt, res)


def p_electra(res):
    log.info("  → Electra (PDF na página)")
    _pdf_from_page(res, ["preco", "referencia", "padrao"])


def p_energisa(res):
    log.info("  → Energisa (site bloqueia scraping)")
    # Energisa bloqueia requests Python em TODO o domínio (página + PDFs = 403)
    # Tentar mesmo assim
    r = fetch(res.url)
    if r and r.status_code == 200:
        link = find_pdf_link(r.text, res.url, ["prc", "preco", "PRC", "Preco", "referencia"])
        if link:
            if not link.startswith("http"):
                link = urljoin(res.url, link)
            log.info(f"    PDF: {link}")
            txt = read_pdf(link)
            if txt:
                parse_pdf(txt, res)
                return
    res.erro = "Energisa bloqueia acesso automatizado (403). Dados devem ser inseridos manualmente."


def p_engie(res):
    log.info("  → Engie (PDF na página)")
    _pdf_from_page(res, ["preco", "Preco", "Precos", "Padrao", "prc"])


def p_genial(res):
    log.info("  → Genial (página lenta, timeout possível)")
    _pdf_from_page(res, ["prc", "preco", "referencia"])


def p_libra(res):
    log.info("  → Libra (PDF no S3)")
    _pdf_from_page(res, ["prc", "preco", "referencia"])


def p_lightcom(res):
    log.info("  → Light Com (PDF direto)")
    # Light Com: site é 100% JS, mas o PDF está em URL fixa no domínio light.com.br
    pdf_url = "https://www.light.com.br/LightCOM/Documentos/PCR.pdf"
    log.info(f"    PDF: {pdf_url}")
    txt = read_pdf(pdf_url)
    if not txt:
        # Tentar achar na página
        r = fetch(res.url)
        if r:
            link = find_pdf_link(r.text, res.url, ["prc", "preco", "referencia", "PCR"])
            if link:
                txt = read_pdf(link)
    if not txt:
        res.aviso = "PDF de PRC da Light Com não acessível. URL pode ter mudado."
        return
    parse_pdf(txt, res)


def p_matrix(res):
    log.info("  → Matrix (PDF no CDN)")
    _pdf_from_page(res, ["prc", "preco", "Preco", "Precos", "Referencia", "Referência", "Comparav"])


def p_newave(res):
    log.info("  → Newave (PDF na página)")
    _pdf_from_page(res, ["prc", "preco", "Preco", "Referencia"])


def p_safira(res):
    log.info("  → Safira (HTML - só submercado Norte sem JS)")
    url_dados = "https://www.safiraenergia.com.br/valores-contratacao"
    r = fetch(url_dados)
    if not r:
        res.erro = "Não foi possível acessar página de valores da Safira"
        return
    txt = BeautifulSoup(r.text, "html.parser").get_text()
    res.data_atualizacao = find_date(r.text)

    blocos = re.findall(
        r'(Convencional|Incentivada 50%|Incentivada 100%|Cogeração Qualificada 50%)'
        r'Valores em R\$/MWh'
        r'Anual\s*R\$[\s\xa0]*([\d.,]+)'
        r'Tri(?:enal|anual)\s*R\$[\s\xa0]*([\d.,]+)'
        r'Quinquenal\s*R\$[\s\xa0]*([\d.,]+)',
        txt, re.DOTALL
    )
    if not blocos:
        res.aviso = "Safira: nenhum valor extraído. Estrutura HTML pode ter mudado."
        return
    tipo_map = {"Convencional": "Convencional", "Incentivada 50%": "I50",
                "Incentivada 100%": "I100", "Cogeração Qualificada 50%": "I50"}
    for tipo_txt, anual, tri, quinq in blocos:
        tipo = tipo_map.get(tipo_txt)
        if not tipo:
            continue
        res.set("N", tipo, "Anual", clean_val(anual))
        res.set("N", tipo, "Trianual", clean_val(tri))
        res.set("N", tipo, "Quinquenal", clean_val(quinq))
    res.sucesso = True
    res.aviso = "Safira: apenas Norte extraído. NE/Sul/SE precisam ser inseridos manualmente (site usa JS)."


def _parse_safira_nextdata(data, res):
    pass  # não utilizado


def p_tccom(res):
    log.info("  → TC Com (PDF no Wix)")
    r = fetch(res.url)
    if not r:
        res.erro = "Não foi possível acessar TC Com"
        return
    soup = BeautifulSoup(r.text, "html.parser")
    # TC Com tem 2 PDFs no Wix, o segundo é o PRC
    pdfs = []
    for a in soup.find_all("a", href=True):
        if a["href"].endswith(".pdf"):
            pdfs.append(a["href"])
    # Pegar o segundo PDF (PRC), ou tentar todos
    for pdf_url in pdfs:
        txt = read_pdf(pdf_url)
        if txt and "prc" in txt.lower():
            log.info(f"    PDF PRC: {pdf_url}")
            parse_pdf(txt, res)
            return
    if pdfs:
        res.aviso = f"PDFs encontrados ({len(pdfs)}) mas nenhum contém dados de PRC."
    else:
        res.aviso = "Nenhum PDF encontrado. Site pode usar JS (Wix)."


def p_ultragaz(res):
    log.info("  → Ultragaz (PDF na página)")
    _pdf_from_page(res, ["prc", "preco", "Preco", "Precos", "Referencia", "Comparav"])


COMERCIALIZADORAS = [
    {"nome": "Cemig", "url": "https://energialivre.cemig.com.br/modelo-de-contrato/", "fn": p_cemig},
    {"nome": "Ecom", "url": "https://ecomenergia.com.br/termos-ecom-varejista", "fn": p_ecom},
    {"nome": "Electra", "url": "https://electraenergy.com.br/preco-de-referencia/", "fn": p_electra},
    {"nome": "Energisa", "url": "https://www.reenergisa.com.br/mercado-livre-de-energia/consumidor-varejista",
     "fn": p_energisa},
    {"nome": "Engie", "url": "https://www.engie.com.br/atividades/comercializacao-de-energia/", "fn": p_engie},
    {"nome": "Genial",
     "url": "https://analisa.genialinvestimentos.com.br/noticias/energia/obrigacoes-regulatorias-cp-28-2023/",
     "fn": p_genial},
    {"nome": "Libra", "url": "https://libraenergia.com.br/institucional/", "fn": p_libra},
    {"nome": "Light Com", "url": "https://www.lightcom.com.br/", "fn": p_lightcom},
    {"nome": "Matrix", "url": "https://matrixenergia.com/solucoes/#comercio-varejista", "fn": p_matrix},
    {"nome": "Newave", "url": "https://newaveenergia.com.br/obrigacoes-regulatorias/", "fn": p_newave},
    {"nome": "Safira", "url": "https://www.safiraenergia.com.br/condicoes-comerciais", "fn": p_safira},
    {"nome": "TC Com", "url": "https://www.tccomercializadora.com.br/", "fn": p_tccom},
    {"nome": "Ultragaz", "url": "https://www.ultragaz.com.br/energia-eletrica/documentos-tecnicos/", "fn": p_ultragaz},
]

# ═══════════════════════════════════════════════════════
# EXPORTAÇÃO XLSX
# ═══════════════════════════════════════════════════════
AZ_ESC = "1B3A5C"
AZ_MED = "2E5F8A"
AZ_CLR = "4A90C4"
AZ_LT = "6BB3D9"
VRD = "D4EDDA"
AML = "FFF3CD"
VRM = "F8D7DA"
BR = "FFFFFF"
CZ = "F5F8FB"
BF = Side(style="thin", color="B0BEC5")
BD = Border(left=BF, right=BF, top=BF, bottom=BF)


def cell(ws, r, c, val, bold=False, color="000000", bg=None, center=True, wrap=False):
    cl = ws.cell(row=r, column=c, value=val)
    cl.font = Font(name="Arial", size=10, bold=bold, color=color)
    if bg:
        cl.fill = PatternFill("solid", fgColor=bg)
    cl.alignment = Alignment(horizontal="center" if center else "left", vertical="center", wrap_text=wrap)
    cl.border = BD
    return cl


def exportar(resultados: List[PRC], mes: str) -> str:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PRC Consolidado"

    # ── Header linha 1: blocos de tipo de energia ──
    cell(ws, 1, 1, "Comercializadora", bold=True, color=BR, bg=AZ_ESC, wrap=True)
    ws.merge_cells("A1:A2")

    blocos = [("Convencional", AZ_MED, 2, 4), ("Incentivada 50%", AZ_CLR, 5, 7), ("Incentivada 100%", AZ_LT, 8, 10)]
    for label, cor, c1, c2 in blocos:
        for cc in range(c1, c2 + 1):
            cell(ws, 1, cc, "", bg=cor)
        ws.merge_cells(start_row=1, start_column=c1, end_row=1, end_column=c2)
        ws.cell(row=1, column=c1).value = label

    cell(ws, 1, 11, "Data Atualização", bold=True, color=BR, bg=AZ_ESC, wrap=True)
    ws.merge_cells(start_row=1, start_column=11, end_row=2, end_column=11)
    cell(ws, 1, 12, "Subsistema", bold=True, color=BR, bg=AZ_ESC, wrap=True)
    ws.merge_cells(start_row=1, start_column=12, end_row=2, end_column=12)

    # ── Header linha 2: prazos ──
    for i in range(3):
        for j, prazo in enumerate(["Anual", "Trianual", "Quinquenal"]):
            cell(ws, 2, 2 + i * 3 + j, prazo, bold=True, color=BR, bg=AZ_ESC)

    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 22

    # ── Dados ──
    row = 3
    for res in resultados:
        fr = row
        for si, sub in enumerate(SUBMERCADOS):
            bg = BR if si % 2 == 0 else CZ

            # Nome (será merged depois)
            cell(ws, row, 1, res.nome if si == 0 else "", bold=(si == 0), bg=bg, center=False)

            # Valores
            for pi, (tipo, prazo) in enumerate(PRODUTOS):
                v = res.dados.get(sub, {}).get((tipo, prazo), 0.0)
                cell(ws, row, 2 + pi, int(v) if v > 0 else "-", bg=bg)

            # Data
            cell(ws, row, 11, res.data_atualizacao if si == 0 else "", bg=bg)
            # Subsistema
            cell(ws, row, 12, sub, bg=bg)
            row += 1

        # Merge comercializadora e data
        ws.merge_cells(start_row=fr, start_column=1, end_row=fr + 3, end_column=1)
        ws.cell(row=fr, column=1).alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
        ws.merge_cells(start_row=fr, start_column=11, end_row=fr + 3, end_column=11)
        ws.cell(row=fr, column=11).alignment = Alignment(vertical="center", horizontal="center")

    # Larguras
    ws.column_dimensions["A"].width = 20
    for c in range(2, 11):
        ws.column_dimensions[get_column_letter(c)].width = 13
    ws.column_dimensions["K"].width = 17
    ws.column_dimensions["L"].width = 13

    # ── Log ──
    wl = wb.create_sheet("Log de Extração")
    hdrs = ["Comercializadora", "URL", "Status", "Detalhe", "Data PRC", "Valores > 0"]
    for i, h in enumerate(hdrs, 1):
        cell(wl, 1, i, h, bold=True, color=BR, bg=AZ_ESC)
    for ri, res in enumerate(resultados, 2):
        st = "ERRO" if res.erro else ("AVISO" if res.aviso else ("OK" if res.sucesso else "SEM DADOS"))
        bg = VRM if res.erro else (AML if res.aviso and not res.sucesso else (VRD if res.sucesso else AML))
        msg = res.erro or res.aviso or "—"
        for ci, v in enumerate([res.nome, res.url, st, msg, res.data_atualizacao, res.count()], 1):
            cell(wl, ri, ci, v, bg=bg, center=(ci != 4))
    wl.column_dimensions["A"].width = 18
    wl.column_dimensions["B"].width = 55
    wl.column_dimensions["C"].width = 12
    wl.column_dimensions["D"].width = 75
    wl.column_dimensions["E"].width = 16
    wl.column_dimensions["F"].width = 14

    os.makedirs("./resultados", exist_ok=True)
    fp = f"./resultados/PRC_Consolidado_{mes}.xlsx"
    wb.save(fp)
    return fp



# ═══════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════
def main():
    ap = argparse.ArgumentParser(description="PRC Scraper v3")
    ap.add_argument("--mes", default=None, help="Mês alvo no formato YYYY-MM (default: mês atual)")
    ap.add_argument("-v", action="store_true", help="Verbose logging")
    args = ap.parse_args()
    if args.v:
        log.setLevel(logging.DEBUG)

    mes = args.mes or datetime.now().strftime("%Y-%m")
    log.info(f"{'=' * 60}")
    log.info(f"PRC Scraper v3 — {mes} — {len(COMERCIALIZADORAS)} comercializadoras")
    log.info(f"{'=' * 60}")

    results = []
    for c in COMERCIALIZADORAS:
        log.info(f"\n🔄 {c['nome']}")
        r = PRC(nome=c["nome"], url=c["url"])
        try:
            c["fn"](r)
        except Exception as e:
            r.erro = f"Erro: {e}"

        if r.sucesso:
            log.info(f"  ✅ {r.count()} valores")
        elif r.erro:
            log.error(f"  ❌ {r.erro}")
        else:
            log.warning(f"  ⚠️  {r.aviso or 'Sem dados'}")
        results.append(r)

    fp = exportar(results, mes)

    ok = sum(1 for r in results if r.sucesso)
    er = sum(1 for r in results if r.erro)
    av = len(results) - ok - er
    log.info(f"\n{'=' * 60}")
    log.info(f"✅ OK: {ok} | ⚠️ Aviso: {av} | ❌ Erro: {er}")
    log.info(f"📁 {fp}")
    for r in results:
        if r.erro:
            log.warning(f"  ❌ {r.nome}: {r.erro}")
        elif r.aviso and not r.sucesso:
            log.warning(f"  ⚠️  {r.nome}: {r.aviso}")


if __name__ == "__main__":
    main()
