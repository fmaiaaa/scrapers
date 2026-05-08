# -*- coding: utf-8 -*-
"""
Coleta anúncios Airbnb a partir da URL de resultados de busca, pagina até o fim (ou limite),
abre cada imóvel e exporta dados principais para XLSX.

Os preços no painel lateral só aparecem com **datas de check-in/out** (e hóspedes) na URL.
O script reaproveita `checkin`/`checkout` (e `adults`, etc.) da URL de busca e repassa à URL
de cada `/rooms/{id}?check_in=...&check_out=...`.

Requer: playwright (chromium instalado), beautifulsoup4, pandas.

Aviso: uso sujeito aos Termos do Airbnb — use apenas dentro do permitido pela empresa e pela lei.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import time
from pathlib import Path
from typing import Any
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit

import pandas as pd
from bs4 import BeautifulSoup

_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(_DIR))
from baixar_html_airbnb import URL_ARARUAMA  # noqa: E402

_USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
)


def _host_base_da_busca(search_url: str) -> str:
    return f"{urlsplit(search_url).scheme}://{urlsplit(search_url).netloc}"


def _query_string_anuncio_a_partir_da_busca(search_url: str) -> str:
    """
    O painel de preço do anúncio só preenche com datas (e hóspedes) na query string.
    A busca costuma usar checkin/checkout; na página do imóvel o esperado é check_in/check_out.
    """
    q = dict(parse_qsl(urlsplit(search_url).query, keep_blank_values=True))
    out: dict[str, str] = {}
    ci = q.get("checkin") or q.get("check_in")
    co = q.get("checkout") or q.get("check_out")
    if ci:
        out["check_in"] = ci
    if co:
        out["check_out"] = co
    for key in ("adults", "children", "infants", "pets"):
        if key in q:
            out[key] = q[key]
    out.setdefault("adults", q.get("adults", "1"))
    return urlencode(out)


def _url_anuncio_com_contexto_busca(room_url: str, query_anuncio: str) -> str:
    p = urlsplit(room_url)
    return urlunsplit((p.scheme, p.netloc, p.path, query_anuncio, ""))


_JS_COLETAR_ROOMS = r"""() => {
  const base = window.location.origin;
  const paths = [...document.querySelectorAll('a[href*="/rooms/"]')]
    .map(a => new URL(a.href, base))
    .map(u => u.pathname.replace(/\/+$/, ""));
  const re = /^\/rooms\/\d+/;
  return [...new Set(paths.filter(p => re.test(p)))];
}"""


def _tentar_aceitar_cookies(page: Any, timeout_ms: float = 4_000) -> None:
    seletores = (
        '[data-testid="accept-cookies"]',
        '[data-testid="structured-search-web-cookies-banner-accept-button"]',
        'button:has-text("Aceitar todos")',
        'button:has-text("Aceitar tudo")',
    )
    for sel in seletores:
        try:
            loc = page.locator(sel)
            if loc.count() <= 0:
                continue
            first = loc.first
            if first.is_visible(timeout=timeout_ms):
                first.click(timeout=timeout_ms)
                page.wait_for_timeout(800)
                return
        except Exception:
            continue


def _coletar_paths_imoveis_na_pagina(page: Any) -> list[str]:
    return page.evaluate(_JS_COLETAR_ROOMS)


def _tem_proximo(page: Any) -> bool:
    try:
        n = page.get_by_role("link", name=re.compile(r"próximo|next", re.I)).count()
        return n > 0
    except Exception:
        return False


def _clicar_proximo(page: Any) -> bool:
    try:
        alvo = page.get_by_role("link", name=re.compile(r"próximo|next", re.I)).first
        href = alvo.get_attribute("href") or ""
        if not href:
            return False
        alvo.click()
        page.wait_for_timeout(2_800)
        try:
            page.wait_for_selector('a[href*="/rooms/"]', timeout=60_000)
        except Exception:
            pass
        return True
    except Exception:
        return False


def coletar_urls_imoveis(
    playwright_context: Any,
    search_url: str,
    max_pages: int,
) -> list[str]:
    busca_base = _host_base_da_busca(search_url)
    pagina_busca = playwright_context.new_page()
    ids_ordenados: list[str] = []
    ids_visto: set[str] = set()

    try:
        pagina_busca.goto(search_url, wait_until="domcontentloaded", timeout=120_000)
        _tentar_aceitar_cookies(pagina_busca)
        for _pag in range(max(1, max_pages)):
            try:
                pagina_busca.wait_for_selector(
                    'a[href*="/rooms/"]', timeout=120_000
                )
            except Exception:
                break
            pagina_busca.wait_for_timeout(1_600)
            paths = _coletar_paths_imoveis_na_pagina(pagina_busca)

            novos_na_pag = 0
            for path in sorted(paths):
                m = re.search(r"/rooms/(\d+)", path)
                if not m:
                    continue
                lid = m.group(1)
                if lid not in ids_visto:
                    ids_visto.add(lid)
                    ids_ordenados.append(lid)
                    novos_na_pag += 1

            if _pag + 1 >= max_pages:
                break
            if not _tem_proximo(pagina_busca):
                break
            if not _clicar_proximo(pagina_busca):
                break
            if novos_na_pag == 0:
                break
    finally:
        pagina_busca.close()

    host = urlsplit(busca_base).netloc
    scheme = urlsplit(busca_base).scheme or "https"
    return [
        urlunsplit((scheme, host, f"/rooms/{lid}", "", "")) for lid in ids_ordenados
    ]


def _iter_ld_json_objetos(node: Any) -> list[dict[str, Any]]:
    out: list[dict[str, Any]] = []
    if isinstance(node, dict):
        if "@graph" in node:
            for g in node["@graph"]:
                out.extend(_iter_ld_json_objetos(g))
        t = node.get("@type")
        types = t if isinstance(t, list) else ([t] if t else [])
        if types:
            out.append(node)
        for v in node.values():
            out.extend(_iter_ld_json_objetos(v))
    elif isinstance(node, list):
        for x in node:
            out.extend(_iter_ld_json_objetos(x))
    return out


def extrair_parcelas_texto(texto: str) -> tuple[str | None, str | None]:
    """
    Ex.: '12x de R$ 100,00', '12 x R$100', 'Ou 6x R$68 sem juros' (Airbnb BR).
    Prioriza linhas do painel de reserva (ex.: prefixo 'Ou').
    """
    if not texto:
        return None, None
    linhas_relevantes = [
        ln.strip()
        for ln in texto.splitlines()
        if re.search(r"\d\s*x\s*R\$|parcela|sem\s+juros", ln, re.I)
    ]
    blocos = linhas_relevantes + [texto]
    padroes = (
        r"Ou\s+(\d+)\s*x\s*R\$\s*([\d\.\,]+)",
        r"(\d+)\s*x\s*de\s*R\$\s*([\d\.\,]+)",
        r"(\d+)\s*x\s*R\$\s*([\d\.\,]+)\s*(?:sem\s*juros)?",
    )
    for bloco in blocos:
        for pat in padroes:
            m = re.search(pat, bloco, re.IGNORECASE)
            if m:
                q, v = m.group(1), m.group(2)
                try:
                    n = int(q)
                    if 1 <= n <= 96:
                        return q, v
                except ValueError:
                    continue
    return None, None


def _texto_secao_reserva(soup: BeautifulSoup) -> str:
    partes: list[str] = []
    for sid in ("BOOK_IT_SIDEBAR", "BOOK_IT_NAV"):
        el = soup.select_one(f'[data-section-id="{sid}"]')
        if el:
            partes.append(el.get_text("\n", strip=True))
    return "\n".join(partes)


def extrair_preco_total_reserva(texto_reserva: str) -> str | None:
    if not texto_reserva:
        return None
    m = re.search(
        r"Total[:\s\u00a0]+R\$\s*([\d\.\,]+)",
        texto_reserva,
        re.IGNORECASE,
    )
    if m:
        return f"R$ {m.group(1)}"
    m2 = re.search(
        r"R\$\s*([\d\.\,]+)\s*(?:por\s+noite|\/\s*noite|a\s+noite)",
        texto_reserva,
        re.IGNORECASE,
    )
    if m2:
        return f"R$ {m2.group(1)}"
    return None


def extrair_preco_noite_reserva(texto_reserva: str) -> str | None:
    if not texto_reserva:
        return None
    m = re.search(
        r"R\$\s*([\d\.\,]+)\s*(?:por\s+noite|\/\s*noite|a\s+noite)",
        texto_reserva,
        re.IGNORECASE,
    )
    if m:
        return f"R$ {m.group(1)}"
    return None


def _esperar_preco_no_painel(page: Any, timeout_ms: int = 22_000) -> None:
    """Aguarda o painel exibir valor em reais (após hidratação + datas na URL)."""
    sel = '[data-section-id="BOOK_IT_SIDEBAR"]'
    try:
        page.wait_for_selector(sel, timeout=min(timeout_ms, 25_000))
    except Exception:
        return
    fim = time.monotonic() + timeout_ms / 1000.0
    rx = re.compile(r"R\$\s*[\d\.\,]+")
    while time.monotonic() < fim:
        try:
            bloco = page.locator(sel).inner_text(timeout=2_000)
            if rx.search(bloco or ""):
                return
        except Exception:
            pass
        page.wait_for_timeout(450)


def _ints_de_rotulos(texto: str) -> dict[str, int | None]:
    """Tenta capturar português comum do Airbnb: '2 quartos', '3 camas', '2 banheiros'."""
    out: dict[str, int | None] = {
        "quartos_detectado": None,
        "camas_detectado": None,
        "banheiros_detectado": None,
    }
    if not texto:
        return out
    t = texto.lower()
    for pat, key in (
        (r"(\d+)\s*quarto", "quartos_detectado"),
        (r"(\d+)\s*cama", "camas_detectado"),
        (r"(\d+)\s*banheiro", "banheiros_detectado"),
    ):
        m = re.search(pat, t)
        if m:
            out[key] = int(m.group(1))
    return out


def _filtrar_aria_util(texto: str | None, exige_regex: str) -> str | None:
    if not texto or not texto.strip():
        return None
    if not re.search(exige_regex, texto, re.I):
        return None
    return texto.strip()


def parsear_pagina_imoveis(html: str, url: str) -> dict[str, Any]:
    soup = BeautifulSoup(html, "html.parser")
    texto_visivel = soup.get_text("\n", strip=True)
    bloco_reserva = _texto_secao_reserva(soup)
    row: dict[str, Any] = {"url": url}

    preco_total_r = extrair_preco_total_reserva(bloco_reserva)
    preco_noite_r = extrair_preco_noite_reserva(bloco_reserva)
    if preco_total_r:
        row["preco_total_estadia"] = preco_total_r
    if preco_noite_r:
        row["preco_por_noite"] = preco_noite_r

    pq, pv = extrair_parcelas_texto(bloco_reserva)
    if not pq:
        pq, pv = extrair_parcelas_texto(texto_visivel)
    row["parcelas_qtd"] = str(pq) if pq is not None else None
    row["parcelas_valor_texto"] = str(pv) if pv is not None else None

    vacation: dict[str, Any] | None = None
    product: dict[str, Any] | None = None

    for tag in soup.find_all("script", attrs={"type": "application/ld+json"}):
        raw = (tag.string or "").strip()
        if not raw:
            continue
        try:
            data = json.loads(raw)
        except json.JSONDecodeError:
            continue
        objs = _iter_ld_json_objetos(data)
        for o in objs:
            tipo = o.get("@type")
            tipos = {tipo} if isinstance(tipo, str) else set(tipo or [])
            if "VacationRental" in tipos:
                vacation = o
            if "Product" in tipos:
                product = o

    # VacationRental
    if vacation:
        row["titulo"] = vacation.get("name")
        row["descricao"] = vacation.get("description") or ""
        addr = vacation.get("address") or {}
        if isinstance(addr, dict):
            row["rua_endereco"] = addr.get("streetAddress")
            row["localidade"] = addr.get("addressLocality")
            row["regiao"] = addr.get("addressRegion")
            row["pais"] = addr.get("addressCountry")
        geo = vacation.get("geo") or {}
        if isinstance(geo, dict):
            row["latitude"] = geo.get("latitude")
            row["longitude"] = geo.get("longitude")

        agg = vacation.get("aggregateRating") or {}
        if isinstance(agg, dict):
            row["nota_media"] = agg.get("ratingValue")
            row["quantidade_avaliacoes"] = agg.get("ratingCount")

        for k_ml, k_row in (
            ("numberOfRooms", "quartos_jsonld"),
            ("numberOfBedrooms", "numero_quartos_jsonld"),
        ):
            if k_ml in vacation:
                row[k_row] = vacation.get(k_ml)
        oc = vacation.get("occupancy")
        if isinstance(oc, dict):
            row["acomodacao_ocupancia_max"] = oc.get("maxValue")

    # Product — preço
    if product:
        offers = product.get("offers")
        offer0: dict[str, Any] | None = None
        if isinstance(offers, list) and offers:
            offer0 = offers[0] if isinstance(offers[0], dict) else None
        elif isinstance(offers, dict):
            offer0 = offers
        if offer0:
            row["preco_texto"] = offer0.get("price")
            row["preco_moeda"] = offer0.get("priceCurrency")
            row["preco_descricao_curta"] = offer0.get("description")

    if not row.get("preco_total_estadia") and not row.get("preco_por_noite"):
        if not row.get("preco_texto"):
            m_p = None
            bloco = bloco_reserva + "\n" + texto_visivel
            for pat in (
                r"Total[:\s\u00a0]+R\$\s*([\d\.\,]+)",
                r"(?:por|a)\s+noite[^\d]{0,120}R\$\s*([\d\.\,]+)",
                r"Total[^\d]{0,120}R\$\s*([\d\.\,]+)",
                r"\/\s*noite[^\d]{0,120}R\$\s*([\d\.\,]+)",
            ):
                m_p = re.search(pat, bloco, re.IGNORECASE)
                if m_p:
                    break
            if m_p:
                row["preco_detectado_texto"] = f"R$ {m_p.group(1)}"

    if not row.get("parcelas_qtd"):
        pq2, pv2 = extrair_parcelas_texto(bloco_reserva + "\n" + texto_visivel)
        if pq2:
            row["parcelas_qtd"] = str(pq2)
            row["parcelas_valor_texto"] = str(pv2) if pv2 is not None else None
    rotulos = _ints_de_rotulos(texto_visivel)
    row.update(
        {
            "quartos_texto_inferido": rotulos["quartos_detectado"],
            "camas_texto_inferido": rotulos["camas_detectado"],
            "banheiros_texto_inferido": rotulos["banheiros_detectado"],
        }
    )

    camas_sr = soup.find(attrs={"aria-label": re.compile(r"\bcamas?\b", re.I)})
    row["camas_aria_label"] = _filtrar_aria_util(
        camas_sr.get("aria-label") if camas_sr else None, r"\d"
    )
    quartos_sr = soup.find(attrs={"aria-label": re.compile(r"quarto", re.I)})
    row["quartos_aria_label"] = _filtrar_aria_util(
        quartos_sr.get("aria-label") if quartos_sr else None, r"\d\s*quarto"
    )
    banh_sr = soup.find(attrs={"aria-label": re.compile(r"banheiro", re.I)})
    row["banheiros_aria_label"] = _filtrar_aria_util(
        banh_sr.get("aria-label") if banh_sr else None, r"\d"
    )

    titulo_meta = soup.find("title")
    if titulo_meta and titulo_meta.string:
        row["pagina_title"] = titulo_meta.string.strip()

    return row


def main() -> None:
    parser = argparse.ArgumentParser(description="Airbnb → XLSX (busca + detalhes).")
    parser.add_argument("--url", default=URL_ARARUAMA, help="URL de resultados (.com.br)")
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=_DIR / "airbnb_resultados.xlsx",
        help="Planilha de saída.",
    )
    parser.add_argument(
        "--max-pages",
        type=int,
        default=50,
        help="Máximo de páginas de resultados a percorrer (default 50).",
    )
    parser.add_argument(
        "--max-imoveis",
        type=int,
        default=0,
        help="Limita quantos imóveis detalhar (0 = todos coletados).",
    )
    parser.add_argument(
        "--entre-requisicoes-ms",
        type=int,
        default=1_200,
        help="Espera entre carregamentos de páginas de imóveis.",
    )
    args = parser.parse_args()

    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        print(
            "Instale playwright: pip install playwright && playwright install chromium",
            file=sys.stderr,
        )
        sys.exit(1)

    out_path = Path(args.output)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    query_anuncio = _query_string_anuncio_a_partir_da_busca(args.url)
    if "check_in=" not in query_anuncio:
        print(
            "Aviso: a URL de busca não tem checkin/checkout — o painel costuma exibir "
            "'Adicione datas para ver os preços' e os valores podem ficar vazios.",
            file=sys.stderr,
        )

    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=True,
            args=["--disable-blink-features=AutomationControlled"],
        )
        try:
            context = browser.new_context(
                locale="pt-BR",
                viewport={"width": 1366, "height": 900},
                user_agent=_USER_AGENT,
            )
            context.add_init_script(
                "Object.defineProperty(navigator,'webdriver',{get: () => undefined});"
            )
            urls = coletar_urls_imoveis(context, args.url, args.max_pages)
            if args.max_imoveis and args.max_imoveis > 0:
                urls = urls[: args.max_imoveis]

            registros: list[dict[str, Any]] = []
            det_page = context.new_page()
            try:
                for i, u in enumerate(urls, start=1):
                    det_url = _url_anuncio_com_contexto_busca(u, query_anuncio)
                    det_page.goto(
                        det_url, wait_until="domcontentloaded", timeout=120_000
                    )
                    _esperar_preco_no_painel(det_page)
                    det_page.wait_for_timeout(600)
                    html = det_page.content()
                    row = parsear_pagina_imoveis(html, det_url)
                    row["ordem_na_coleta"] = i
                    registros.append(row)
                    if args.entre_requisicoes_ms > 0:
                        det_page.wait_for_timeout(args.entre_requisicoes_ms)
            finally:
                det_page.close()

            context.close()
        finally:
            browser.close()

    if registros:
        todas_chaves = {ch for linha in registros for ch in linha}
        for linha in registros:
            for ch in todas_chaves:
                linha.setdefault(ch, None)

    df = pd.DataFrame(registros)
    cols_pref = [
        "ordem_na_coleta",
        "url",
        "preco_total_estadia",
        "preco_por_noite",
        "parcelas_qtd",
        "parcelas_valor_texto",
        "preco_texto",
        "preco_moeda",
        "preco_detectado_texto",
    ]
    presentes = [c for c in cols_pref if c in df.columns]
    outros = sorted(c for c in df.columns if c not in presentes)
    df = df[presentes + outros]
    df.to_excel(out_path, index=False, sheet_name="imoveis")
    print(f"Imóveis: {len(registros)} | Colunas: {len(df.columns)} | XLSX: {out_path.resolve()}")


if __name__ == "__main__":
    main()
