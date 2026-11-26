import argparse
import concurrent.futures
import html
import json
import os
import re
import subprocess
import sys
import unicodedata
import webbrowser
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent
CONFIG_PATH = BASE_DIR / "config.json"
TELEGRAM_SECRET_PATH = BASE_DIR / "telegram_secret.json"
SEEN_PATH = BASE_DIR / "seen_deals.json"
OFFERS_PATH = BASE_DIR / "ultimas_ofertas.json"
HTML_PATH = BASE_DIR / "painel_viagens.html"
EXCEL_PATH = BASE_DIR / "Relatorio_Viagens_JVS.xlsx"
LOG_PATH = BASE_DIR / "scanner.log"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "pt-BR,pt;q=0.9,en-US;q=0.8,en;q=0.7",
}

AIRLINE_NAMES = {
    "IB": "IBERIA",
    "JJ": "LATAM",
    "LA": "LATAM",
    "G3": "GOL",
    "AD": "AZUL",
    "TP": "TAP Air Portugal",
    "AF": "AIR FRANCE",
    "KL": "KLM",
    "UX": "AIR EUROPA",
    "AZ": "ITA AIRWAYS",
    "LH": "LUFTHANSA",
    "LX": "SWISS",
    "BA": "BRITISH AIRWAYS",
    "QR": "QATAR AIRWAYS",
    "EK": "EMIRATES",
    "TK": "TURKISH AIRLINES",
    "ET": "ETHIOPIAN",
    "AA": "AMERICAN AIRLINES",
    "UA": "UNITED",
    "DL": "DELTA",
    "CM": "COPA AIRLINES",
    "AV": "AVIANCA",
    "CA": "AIR CHINA",
    "MU": "CHINA EASTERN",
    "CZ": "CHINA SOUTHERN",
    "TR": "SCOOT",
}

US_VISA_AIRLINES = {"AA", "UA", "DL", "AMERICAN AIRLINES", "UNITED", "DELTA"}


def normalize_text(value: str) -> str:
    if not value:
        return ""
    nfkd = unicodedata.normalize("NFKD", str(value))
    ascii_only = "".join(c for c in nfkd if not unicodedata.combining(c))
    return ascii_only.lower().strip()


def format_brl(val: float, decimals: bool = False) -> str:
    if decimals:
        s = f"{val:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        return f"R$ {s}"
    return f"R$ {val:,.0f}".replace(",", ".")


def load_config() -> dict[str, Any]:
    with CONFIG_PATH.open("r", encoding="utf-8") as f:
        return json.load(f)


def load_json_file(path: Path, default: Any) -> Any:
    if path.exists():
        try:
            with path.open("r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return default


def save_json_file(path: Path, data: Any) -> None:
    with path.open("w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def log_line(msg: str, quiet: bool = False) -> None:
    stamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{stamp}] {msg}"
    if not quiet:
        print(line)
    try:
        with LOG_PATH.open("a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass


def fetch_text(session: requests.Session, url: str, timeout: int = 12) -> str | None:
    try:
        resp = session.get(url, headers=HEADERS, timeout=timeout)
        if resp.status_code == 200:
            return resp.text
    except Exception:
        pass
    return None


def fetch_json(session: requests.Session, url: str, timeout: int = 12) -> Any:
    try:
        resp = session.get(url, headers=HEADERS, timeout=timeout)
        if resp.status_code == 200:
            return resp.json()
    except Exception:
        pass
    return None


def match_origin(code: Any, name: Any) -> tuple[str | None, str]:
    code_up = str(code or "").upper().strip()
    name_norm = normalize_text(str(name or ""))

    if code_up == "RAO" or "ribeirao preto" in name_norm:
        return "RAO", "Ribeirão Preto (RAO)"
    if code_up in ("SAO", "GRU", "CGH") or any(
        a in name_norm for a in ("sao paulo", "guarulhos", "congonhas")
    ):
        return "SAO", "São Paulo (GRU/SAO)"
    if code_up == "VCP" or any(a in name_norm for a in ("campinas", "viracopos")):
        return "VCP", "Campinas (VCP)"
    return None, str(name or code_up)


def match_strict_target(
    to_code: Any, to_name: Any, origin_group: str, config: dict[str, Any]
) -> tuple[str | None, dict[str, Any] | None]:
    code_up = str(to_code or "").upper().strip()
    name_norm = normalize_text(str(to_name or ""))

    br_domestic_iatas = {
        "POA", "BPS", "REC", "MCZ", "NAT", "FOR", "SSA", "GIG", "SDU", "RIO",
        "FLN", "NVT", "VIX", "JJD", "BSB", "CNF", "BHZ", "CWB", "GYN", "CGB",
        "MAO", "BEL", "SLZ", "AJU", "JPA", "IOS", "PPB", "SJP", "RAO", "UDI",
    }

    for group_key, group_cfg in config["grupos"].items():
        if origin_group not in group_cfg["origens_permitidas"]:
            continue
        if group_key != "LITORAL_RAO" and (
            code_up in br_domestic_iatas
            or "porto alegre" in name_norm
            or "porto seguro" in name_norm
            or "casablanca" in name_norm
        ):
            continue
        for dest in group_cfg["destinos"]:
            iatas = [i.upper() for i in dest.get("iatas", [])]
            if code_up and code_up in iatas:
                return group_key, dest
            for kw in dest.get("keywords", []):
                kw_n = normalize_text(kw)
                if kw_n and len(kw_n) >= 4 and re.search(rf"\b{re.escape(kw_n)}\b", name_norm):
                    return group_key, dest
    return None, None


def match_hub_europe(to_code: Any, to_name: Any, config: dict[str, Any]) -> dict[str, Any] | None:
    code_up = str(to_code or "").upper().strip()
    name_norm = normalize_text(str(to_name or ""))
    for hub in config.get("hubs_intermedio_asia_sem_visto", []):
        iatas = [i.upper() for i in hub.get("iatas_match", [hub["hub_iata"]])]
        if code_up in iatas or normalize_text(hub["hub_nome"]) in name_norm:
            return hub
    return None


def detect_loyalty_program(title: str) -> str:
    t = normalize_text(title)
    if "avios" in t or "iberia" in t:
        return "AVIOS (IBERIA / QATAR)"
    if "qatar" in t:
        return "AVIOS (QATAR)"
    if "flying blue" in t or "air france" in t or "klm" in t:
        return "FLYING BLUE"
    if "smiles" in t:
        return "SMILES"
    if "latam pass" in t or "latam" in t:
        return "LATAM PASS"
    if "azul" in t or "tudoazul" in t:
        return "AZUL FIDELIDADE"
    if "tap" in t or "miles&go" in t:
        return "TAP MILES&GO"
    return "MILHAS"


def convert_miles_to_brl(miles_roundtrip: float, program: str, config: dict[str, Any], intl: bool = True) -> float:
    rates = config.get("custo_milheiro_padrao_brl", {})
    cpm = rates.get("PADRAO", 22.0)
    for k, v in rates.items():
        if k in program.upper():
            cpm = v
            break
    taxes_est = 620.0 if intl else 95.0
    return (miles_roundtrip / 1000.0) * cpm + taxes_est


def is_junk_or_us_url(url: str, title: str = "") -> bool:
    u = normalize_text(f"{url} {title}")
    junk = (
        "seguro-",
        "nomad",
        "aluguel-carro",
        "ingresso",
        "beto-carrero",
        "hopi-hari",
        "oceanic",
        "disney",
        "hoteis-com",
        "cupom-primeira-compra",
        "cartao-",
        "cruzeiro",
        "estados-unidos",
        "nova-york",
        "miami",
        "orlando",
        "los-angeles",
    )
    return any(w in u for w in junk)


def detect_airline_from_title(title: str) -> str:
    t = normalize_text(title)
    for kw, name in (
        ("iberia", "IBERIA"),
        ("latam", "LATAM"),
        ("gol", "GOL"),
        ("azul", "AZUL"),
        ("tap", "TAP Air Portugal"),
        ("air france", "AIR FRANCE"),
        ("klm", "KLM"),
        ("ita airways", "ITA AIRWAYS"),
        ("air europa", "AIR EUROPA"),
        ("qatar", "QATAR AIRWAYS"),
        ("british", "BRITISH AIRWAYS"),
        ("lufthansa", "LUFTHANSA"),
        ("turkish", "TURKISH AIRLINES"),
        ("ethiopian", "ETHIOPIAN"),
        ("air china", "AIR CHINA"),
    ):
        if kw in t:
            return name
    return "Tarifa Promocional"


def enrich_md_exact_dates(session: requests.Session, offer: dict[str, Any]) -> bool:
    """
    Fetches exact Ida/Volta dates, Airline, and Direct Link.
    STRICT MINIMUM STAY: >= 7 days for ALL trips (and prefers ~15 days for Europe/Asia)!
    Returns False if no >= 7-day stay exists within teto_excelente or if operated by US visa airlines.
    """
    key = offer.get("_md_key")
    f_code = offer.get("_from_code")
    t_code = offer.get("_to_code")
    if not key or not f_code or not t_code:
        return True

    base_url = f"https://passagensaereas.melhoresdestinos.com.br/passagens_json/{f_code}/{t_code}/?key={key}"
    meta = fetch_json(session, base_url, timeout=8)
    if not isinstance(meta, dict) or not meta.get("months"):
        return False

    intl = offer["grupo"] != "LITORAL_RAO"
    teto = offer["teto_excelente"]
    is_miles = offer["modalidade"] == "MILHAS"

    sorted_months = sorted(meta["months"], key=lambda m: m.get("price", 9999999))[:3]

    for m_summary in sorted_months:
        dates_link = m_summary.get("dates_link")
        year_val = m_summary.get("year", datetime.now().year)
        if not dates_link:
            continue
        if dates_link.startswith("/"):
            dates_link = "https://passagensaereas.melhoresdestinos.com.br" + dates_link

        detail = fetch_json(session, dates_link, timeout=8)
        if not isinstance(detail, dict):
            continue

        for m_obj in detail.get("months", []):
            dates_list = m_obj.get("dates") or []
            # Filter: non-US airline AND stay >= 7 days!
            valid_7plus = []
            for d in dates_list:
                if str(d.get("airline_code") or "").upper() in US_VISA_AIRLINES:
                    continue
                st = d.get("stay")
                if not isinstance(st, int) or st < 7:
                    continue
                d_price = float(d.get("price", 9999999))
                if not is_miles and d_price > teto:
                    continue
                valid_7plus.append(d)

            if not valid_7plus:
                continue

            chosen = None
            if intl:
                near_15 = [d for d in valid_7plus if 12 <= d["stay"] <= 18]
                if near_15:
                    chosen = min(near_15, key=lambda d: (d.get("price", 999999), abs(d["stay"] - 15)))

            if not chosen:
                chosen = min(valid_7plus, key=lambda d: d.get("price", 9999999))

            dep_raw = chosen.get("departure", "")
            arr_raw = chosen.get("arrival", "")
            stay = chosen.get("stay", 7)
            air_code = str(chosen.get("airline_code") or "").upper()
            airline = AIRLINE_NAMES.get(air_code, chosen.get("provider_name") or air_code or "Cia Aérea")

            if not is_miles and isinstance(chosen.get("price"), (int, float)):
                real_p = float(chosen["price"])
                offer["preco_brl"] = round(real_p, 2)
                offer["preco_trecho_brl"] = round(real_p / 2.0, 2)
                offer["economia_brl"] = max(0.0, round(offer["preco_normal"] - real_p, 2))

            def fmt_dm(dm_str: str, yr: int) -> str:
                parts = dm_str.split("/")
                if len(parts) == 2 and parts[0].isdigit() and parts[1].isdigit():
                    return f"{int(parts[0]):02d}/{int(parts[1]):02d}/{yr}"
                return dm_str

            dep_fmt = fmt_dm(dep_raw, year_val)
            ret_yr = year_val
            if "/" in dep_raw and "/" in arr_raw:
                try:
                    if int(arr_raw.split("/")[1]) < int(dep_raw.split("/")[1]):
                        ret_yr = year_val + 1
                except Exception:
                    pass
            arr_fmt = fmt_dm(arr_raw, ret_yr)

            offer["companhia"] = airline
            offer["data_ida"] = dep_fmt
            offer["data_volta"] = arr_fmt
            offer["dias_estadia"] = f"{stay} dias"
            if chosen.get("link"):
                offer["url_emissao_direta"] = chosen["link"]
            if chosen.get("loyalty_program"):
                offer["programa"] = str(chosen["loyalty_program"]).upper()
            return True

    return False


def scan_melhores_destinos(
    session: requests.Session,
    config: dict[str, Any],
    eu_gateway_best: dict[str, dict[str, Any]],
    quiet: bool = False,
) -> list[dict[str, Any]]:
    """Scans Melhores Destinos keeping ONLY EXCELLENT ('Saiu, Pegou!') non-US-visa deals."""
    offers: list[dict[str, Any]] = []
    candidates: dict[str, str] = {}

    wp_posts = fetch_json(
        session, "https://www.melhoresdestinos.com.br/wp-json/wp/v2/promocao?per_page=55"
    )
    if isinstance(wp_posts, list):
        for post in wp_posts:
            link = post.get("link", "")
            title = html.unescape(post.get("title", {}).get("rendered", ""))
            if link and not is_junk_or_us_url(link, title):
                candidates[link] = title

    for page_url in (
        "https://www.melhoresdestinos.com.br/",
        "https://www.melhoresdestinos.com.br/promocao/passagens-aereas",
    ):
        page_html = fetch_text(session, page_url)
        if not page_html:
            continue
        for u in re.findall(r"https://www\.melhoresdestinos\.com\.br/promocao/[a-z0-9\-]+", page_html):
            if u != "https://www.melhoresdestinos.com.br/promocao/passagens-aereas" and not is_junk_or_us_url(u):
                candidates.setdefault(u, u.rsplit("/", 1)[-1].replace("-", " ").title())

    log_line(f"Melhores Destinos: filtrando APENAS ofertas EXCELENTES em {len(candidates)} posts...", quiet)

    for promo_url, title in list(candidates.items())[:42]:
        page_html = fetch_text(session, promo_url)
        if not page_html:
            continue

        m_title = re.search(r"<title>([^<]+)</title>", page_html, re.IGNORECASE)
        if m_title:
            clean_t = html.unescape(m_title.group(1)).split(" - Melhores Destinos")[0].strip()
            if clean_t:
                title = clean_t

        if is_junk_or_us_url(promo_url, title):
            continue

        m_promo = re.search(r"var\s+promo\s*=\s*(\{.*?\});", page_html, re.DOTALL)
        if not m_promo:
            continue
        try:
            promo_meta = json.loads(m_promo.group(1))
        except Exception:
            continue

        key = promo_meta.get("key")
        if not key or not promo_meta.get("has_prices") or not promo_meta.get("active"):
            continue
        if promo_meta.get("publication_type") == "packages":
            continue

        is_miles_post = "Redemption" in promo_meta.get("itinerary_price_type", "")
        payload = fetch_json(
            session, f"https://passagensaereas.melhoresdestinos.com.br/cheapest_prices_json?key={key}"
        )
        if not isinstance(payload, dict) or not payload.get("ativa"):
            continue

        for item in payload.get("resumo_tarifas_ativas") or []:
            raw_val = item.get("total_price")
            if not isinstance(raw_val, (int, float)) or raw_val <= 0:
                continue

            from_code = str(item.get("from_city_code") or "")
            from_name = str(item.get("from_city_name") or "")
            to_code = str(item.get("to_city_codes") or "")
            to_name = str(item.get("to_city_name") or "")

            origin_group, origin_label = match_origin(from_code, from_name)
            if not origin_group:
                continue

            currency = str(item.get("total_price_currency_display") or "R$")
            is_miles = is_miles_post or ("PTS" in currency.upper())
            route_cal_url = f"https://www.melhoresdestinos.com.br/voos?rota={from_code}/{to_code}/{key}"

            prog = detect_loyalty_program(title) if is_miles else "PAGANTE (R$)"
            group_key, dest = match_strict_target(to_code, to_name, origin_group, config)

            # Record cheap European gateways for Asia combos & 15-day Eurotrips
            if origin_group in ("SAO", "RAO", "VCP"):
                brl_for_hub = (
                    convert_miles_to_brl(float(raw_val), prog, config, intl=True)
                    if is_miles
                    else float(raw_val)
                )
                hub = match_hub_europe(to_code, to_name, config)
                if hub:
                    h_code = hub["hub_iata"]
                    if h_code not in eu_gateway_best or brl_for_hub < eu_gateway_best[h_code]["preco_brl"]:
                        eu_gateway_best[h_code] = {
                            "hub_nome": hub["hub_nome"],
                            "hub_iata": h_code,
                            "origem": origin_label,
                            "preco_brl": brl_for_hub,
                            "programa": prog,
                            "url": route_cal_url,
                        }
                # Also store other European gateways (BCN, ROM, LIS, OPO, AMS, BER) for 15-day Eurotrips
                if to_code in ("MAD", "BCN", "ROM", "FCO", "MIL", "MXP", "LIS", "OPO", "AMS", "BER", "ATH"):
                    norm_c = "ROM" if to_code == "FCO" else ("MIL" if to_code == "MXP" else to_code)
                    if norm_c not in eu_gateway_best or brl_for_hub < eu_gateway_best[norm_c]["preco_brl"]:
                        eu_gateway_best[norm_c] = {
                            "hub_nome": to_name or norm_c,
                            "hub_iata": norm_c,
                            "origem": origin_label,
                            "preco_brl": brl_for_hub,
                            "programa": prog,
                            "url": route_cal_url,
                        }

            if not group_key or not dest:
                continue

            intl = group_key != "LITORAL_RAO"
            price_brl = (
                convert_miles_to_brl(float(raw_val), prog, config, intl=intl)
                if is_miles
                else float(raw_val)
            )

            # STRICT "SAIU, PEGOU!" FILTER: Discard anything above teto_excelente!
            if price_brl > dest["teto_excelente"]:
                continue

            miles_total = int(raw_val) if is_miles else 0
            offers.append(
                {
                    "id": f"md|{key}|{origin_group}|{to_code}|{int(price_brl)}",
                    "grupo": group_key,
                    "bandeira": dest["bandeira"],
                    "destino_grupo": dest["nome"],
                    "destino_id": dest["id"],
                    "cidade_destino": to_name or to_code,
                    "iata_destino": to_code,
                    "origem": origin_label,
                    "origem_codigo": origin_group,
                    "companhia": "Consultando...",
                    "modalidade": "MILHAS" if is_miles else "PAGANTE",
                    "programa": prog,
                    "milhas_total": miles_total,
                    "milhas_trecho": miles_total // 2 if miles_total else 0,
                    "preco_brl": round(price_brl, 2),
                    "preco_trecho_brl": round(price_brl / 2.0, 2),
                    "preco_normal": dest["preco_normal"],
                    "economia_brl": max(0.0, round(dest["preco_normal"] - price_brl, 2)),
                    "teto_excelente": dest["teto_excelente"],
                    "data_ida": "Ver calendário",
                    "data_volta": "Ver calendário",
                    "dias_estadia": "",
                    "fonte": "Melhores Destinos",
                    "titulo": title,
                    "url_calendario": route_cal_url,
                    "url_emissao_direta": route_cal_url,
                    "_md_key": key,
                    "_from_code": from_code,
                    "_to_code": to_code,
                }
            )

    return offers


def extract_pi_json_blocks(page_html: str) -> tuple[dict[str, str], list[dict[str, Any]]]:
    chunks = re.findall(r'self\.__next_f\.push\(\[1,"(.*?)"\]\)</script>', page_html, re.DOTALL)
    combined = ""
    for ch in chunks:
        try:
            combined += json.loads(f'"{ch}"')
        except Exception:
            combined += ch.replace('\\"', '"')

    airport_names: dict[str, str] = {}
    for m in re.finditer(r'"sigla":"([A-Z]{3})".*?"nomeExibicaoSecundario":"([^"]+)"', combined):
        airport_names[m.group(1)] = m.group(2)

    items: list[dict[str, Any]] = []
    marker = '"paginaInicial":{"content":['
    idx = combined.find(marker)
    if idx != -1:
        arr_start = idx + len('"paginaInicial":{"content":')
        depth = 0
        in_str = False
        esc = False
        end_pos = -1
        for pos in range(arr_start, len(combined)):
            c = combined[pos]
            if esc:
                esc = False
                continue
            if c == "\\":
                esc = True
                continue
            if c == '"':
                in_str = not in_str
                continue
            if in_str:
                continue
            if c == "[":
                depth += 1
            elif c == "]":
                depth -= 1
                if depth == 0:
                    end_pos = pos + 1
                    break
        if end_pos != -1:
            try:
                items = json.loads(combined[arr_start:end_pos])
            except Exception:
                items = []
    return airport_names, items


def scan_passagens_imperdiveis(
    session: requests.Session,
    config: dict[str, Any],
    eu_gateway_best: dict[str, dict[str, Any]],
    quiet: bool = False,
) -> list[dict[str, Any]]:
    """Scans Passagens Imperdiveis keeping ONLY EXCELLENT ('Saiu, Pegou!') non-US-visa deals."""
    offers: list[dict[str, Any]] = []
    slugs: dict[str, str] = {}

    for page_url in (
        "https://www.passagensimperdiveis.com.br/",
        "https://www.passagensimperdiveis.com.br/promocoes-recentes/",
    ):
        page_html = fetch_text(session, page_url)
        if not page_html:
            continue
        for slug in re.findall(r'href=["\'](/[a-z0-9\-]+-[0-9]+/?)["\']', page_html):
            if not is_junk_or_us_url(slug):
                full = f"https://www.passagensimperdiveis.com.br{slug}"
                slugs.setdefault(full, slug.strip("/").replace("-", " ").title())

    log_line(f"Passagens Imperdíveis: filtrando APENAS ofertas EXCELENTES em {len(slugs)} posts...", quiet)

    for promo_url in list(slugs.keys())[:28]:
        page_html = fetch_text(session, promo_url)
        if not page_html:
            continue

        m_title = re.search(r"<title>([^<]+)</title>", page_html, re.IGNORECASE)
        title = html.unescape(m_title.group(1)).strip() if m_title else slugs[promo_url]
        airline_guess = detect_airline_from_title(title)
        if airline_guess.upper() in US_VISA_AIRLINES:
            continue

        slug_id = promo_url.rstrip("/").rsplit("/", 1)[-1]
        airport_names, items = extract_pi_json_blocks(page_html)

        for item in items:
            if item.get("status") != "ATIVO":
                continue
            price = item.get("menorValor")
            if not isinstance(price, (int, float)) or price <= 0:
                continue

            orig_code = str(item.get("origem") or "")
            dest_code = str(item.get("destino") or "")
            orig_name = airport_names.get(orig_code, orig_code)
            dest_name = airport_names.get(dest_code, dest_code)

            origin_group, origin_label = match_origin(orig_code, orig_name)
            if not origin_group:
                continue

            price_f = float(price)

            # Record cheap European gateways for Asia combos & 15-day Eurotrips
            if origin_group in ("SAO", "RAO", "VCP") and dest_code in (
                "MAD", "BCN", "ROM", "FCO", "MIL", "MXP", "LIS", "OPO", "AMS", "BER", "ATH", "PAR", "CDG"
            ):
                norm_c = "ROM" if dest_code == "FCO" else ("MIL" if dest_code == "MXP" else ("PAR" if dest_code == "CDG" else dest_code))
                if norm_c not in eu_gateway_best or price_f < eu_gateway_best[norm_c]["preco_brl"]:
                    eu_gateway_best[norm_c] = {
                        "hub_nome": dest_name or norm_c,
                        "hub_iata": norm_c,
                        "origem": origin_label,
                        "preco_brl": price_f,
                        "programa": "PAGANTE",
                        "url": promo_url,
                    }

            group_key, dest = match_strict_target(dest_code, dest_name, origin_group, config)
            if not group_key or not dest:
                continue

            intl = group_key != "LITORAL_RAO"
            teto = dest["teto_excelente"]

            # STRICT >= 7 DAYS MINIMUM STAY FILTER IN PASSAGENS IMPERDIVEIS:
            # Find all options with diasQtd >= 7 and price <= teto_excelente
            candidates_7plus: list[tuple[float, int, str]] = []
            for grp in item.get("filtros", {}).get("datas", {}).get("grupos", []):
                for val_entry in grp.get("valor") or []:
                    iso_dep = val_entry.get("valor", "")
                    if not re.match(r"^\d{4}-\d{2}-\d{2}$", iso_dep):
                        continue
                    for dur in val_entry.get("duracoesDias") or []:
                        dq = int(dur.get("diasQtd") or 0)
                        dv = float((dur.get("menorValor") or {}).get("valor") or 9999999)
                        if dq >= 7 and dv <= teto:
                            candidates_7plus.append((dv, dq, iso_dep))

            if not candidates_7plus:
                continue  # Discard any 2-day / 5-day trip or >=7-day trip above teto_excelente!

            if intl:
                near_15_pi = [c for c in candidates_7plus if 12 <= c[1] <= 18]
                if near_15_pi:
                    best_c = min(near_15_pi, key=lambda c: (c[0], abs(c[1] - 15)))
                else:
                    best_c = min(candidates_7plus, key=lambda c: c[0])
            else:
                best_c = min(candidates_7plus, key=lambda c: c[0])

            price_f, stay_days, iso_dep = best_c
            dt_go = datetime.strptime(iso_dep, "%Y-%m-%d")
            dt_back = dt_go + timedelta(days=stay_days)
            data_ida = dt_go.strftime("%d/%m/%Y")
            data_volta = dt_back.strftime("%d/%m/%Y")
            dias_str = f"{stay_days} dias"

            offers.append(
                {
                    "id": f"pi|{slug_id}|{origin_group}|{dest_code}|{int(price_f)}",
                    "grupo": group_key,
                    "bandeira": dest["bandeira"],
                    "destino_grupo": dest["nome"],
                    "destino_id": dest["id"],
                    "cidade_destino": dest_name,
                    "iata_destino": dest_code,
                    "origem": origin_label,
                    "origem_codigo": origin_group,
                    "companhia": airline_guess,
                    "modalidade": "PAGANTE",
                    "programa": "PAGANTE (R$)",
                    "milhas_total": 0,
                    "milhas_trecho": 0,
                    "preco_brl": round(price_f, 2),
                    "preco_trecho_brl": round(price_f / 2.0, 2),
                    "preco_normal": dest["preco_normal"],
                    "economia_brl": max(0.0, round(dest["preco_normal"] - price_f, 2)),
                    "teto_excelente": dest["teto_excelente"],
                    "data_ida": data_ida,
                    "data_volta": data_volta,
                    "dias_estadia": dias_str,
                    "fonte": "Passagens Imperdíveis",
                    "titulo": title,
                    "url_calendario": promo_url,
                    "url_emissao_direta": promo_url,
                }
            )

    return offers


def scan_excellent_mileage_alerts(
    session: requests.Session, config: dict[str, Any], quiet: bool = False
) -> list[dict[str, Any]]:
    """Only returns mileage emission alerts that have concrete low miles/prices for our non-US targets."""
    alerts: list[dict[str, Any]] = []
    endpoints = [
        ("Passageiro de Primeira", "https://passageirodeprimeira.com/wp-json/wp/v2/posts?per_page=25"),
        ("Pontos pra Voar", "https://www.pontospravoar.com/wp-json/wp/v2/posts?per_page=25"),
    ]

    target_kws: list[tuple[str, dict[str, Any], str]] = []
    for gk, gcfg in config["grupos"].items():
        for d in gcfg["destinos"]:
            for kw in d["keywords"]:
                target_kws.append((gk, d, normalize_text(kw)))

    ignore_words = (
        "casas bahia", "mercado livre", "magalu", "amazon", "celular", "iphone",
        "clube livelo", "cartao", "cartão", "miami", "orlando", "nova york", "estados unidos", "aadvantage"
    )

    for source_name, api_url in endpoints:
        posts = fetch_json(session, api_url, timeout=10)
        if not isinstance(posts, list):
            continue
        for post in posts:
            raw_title = html.unescape(post.get("title", {}).get("rendered", "")).strip()
            link = post.get("link", "")
            date_pub = (post.get("date") or "")[:10]
            t_norm = normalize_text(raw_title)

            if any(ig in t_norm for ig in ignore_words):
                continue

            # Must explicitly mention a miles figure or a concrete R$ fare!
            m_mil = re.search(r"(\d{1,3}(?:\.\d{3})+|\d{2,3}\s*mil)\s*(?:milhas|pontos|avios)", t_norm)
            if not m_mil:
                continue

            matched_dest = None
            matched_gk = None
            for gk, d, kw_n in target_kws:
                if len(kw_n) >= 4 and re.search(rf"\b{re.escape(kw_n)}\b", t_norm):
                    matched_gk = gk
                    matched_dest = d
                    break
            if not matched_dest:
                continue

            raw_num = m_mil.group(1).replace(".", "").strip()
            miles_val = int(re.sub(r"\D", "", raw_num)) * 1000 if "mil" in raw_num else int(raw_num)
            if "trecho" in t_norm:
                miles_val *= 2

            prog = detect_loyalty_program(raw_title)
            est_brl = round(
                convert_miles_to_brl(miles_val, prog, config, intl=(matched_gk != "LITORAL_RAO")), 2
            )
            if est_brl <= matched_dest["teto_excelente"]:
                alerts.append(
                    {
                        "fonte": source_name,
                        "data_pub": date_pub,
                        "destino": f"{matched_dest['bandeira']} {matched_dest['nome']}",
                        "programa": prog,
                        "companhia": detect_airline_from_title(raw_title),
                        "milhas_ida_volta": miles_val,
                        "custo_estimado_brl": est_brl,
                        "titulo": raw_title,
                        "link": link,
                    }
                )

    return alerts


def build_excellent_eurotrips_15d(
    eu_gateway_best: dict[str, dict[str, Any]], config: dict[str, Any]
) -> list[dict[str, Any]]:
    """
    Builds 15-day multi-country Eurotrip opportunities ONLY when a live European gateway flight
    makes the ENTIRE 15-day Eurotrip (Brazil <-> Europe + internal multi-country legs) hit the EXCELLENT ceiling!
    """
    eurotrips: list[dict[str, Any]] = []

    for rot in config.get("roteiros_eurotrip_15_dias", []):
        # Find cheapest live gateway among allowed entry hubs
        avail = [eu_gateway_best[h] for h in rot["hubs_entrada"] if h in eu_gateway_best]
        if not avail:
            continue
        best_gw = min(avail, key=lambda x: x["preco_brl"])
        total_voos_brl = round(best_gw["preco_brl"] + float(rot["custo_interno_estimado_brl"]), 2)

        # STRICT FILTER: Only include if total flight cost <= teto_excelente_total_voos!
        if total_voos_brl > rot["teto_excelente_total_voos"]:
            continue

        eurotrips.append(
            {
                "nome": rot["nome"],
                "porta_entrada": f"{best_gw['origem']} ✈️ {best_gw['hub_nome']} ({best_gw['hub_iata']})",
                "roteiro_15d": rot["roteiro"],
                "voo_principal_brl": round(best_gw["preco_brl"], 2),
                "trechos_internos_brl": float(rot["custo_interno_estimado_brl"]),
                "transporte_interno": rot["transporte_interno"],
                "total_passagens_eurotrip_brl": total_voos_brl,
                "economia_brl": round(5900.0 - total_voos_brl, 2),
                "url_voo_principal": best_gw["url"],
            }
        )

    eurotrips.sort(key=lambda x: x["total_passagens_eurotrip_brl"])
    return eurotrips


def build_excellent_asia_combos_europe_only(
    eu_gateway_best: dict[str, dict[str, Any]], config: dict[str, Any]
) -> list[dict[str, Any]]:
    """
    Builds 100% VISA-FREE (via Europe only, ZERO USA) 2-ticket combinations for Thailand, Japan, Bali, China,
    keeping ONLY combinations that beat `teto_combo_asia_excelente_brl` (<= R$ 5.650 roundtrip)!
    """
    combos: list[dict[str, Any]] = []
    teto_asia = float(config.get("teto_combo_asia_excelente_brl", 5650.0))

    for hub_cfg in config.get("hubs_intermedio_asia_sem_visto", []):
        h_code = hub_cfg["hub_iata"]
        live_hub = eu_gateway_best.get(h_code)
        if not live_hub:
            continue  # Only show REAL LIVE deals, zero theoretical filler!

        leg1_price = live_hub["preco_brl"]
        leg1_origin = live_hub["origem"]
        leg1_url = live_hub["url"]

        for asia_dest_label, leg2_info in hub_cfg["trechos_asia_estimados_brl"].items():
            leg2_price = float(leg2_info["preco_medio_iv"])
            total_combo = round(leg1_price + leg2_price, 2)

            if total_combo > teto_asia:
                continue  # Discard anything that isn't an EXCELLENT ("Saiu, Pegou!") price!

            asia_iata = leg2_info["dest_iata"]
            leg2_gf_url = f"https://www.google.com/travel/flights?q=Flights%20to%20{asia_iata}%20from%20{h_code}"
            baseline_single = 8300.0 if asia_iata in ("NRT", "TYO", "DPS") else 7900.0

            combos.append(
                {
                    "destino_asia": asia_dest_label,
                    "rota_completa": f"{leg1_origin} ✈️ {hub_cfg['hub_nome']} ({h_code}) ✈️ {asia_dest_label}",
                    "hub_nome": f"{hub_cfg['hub_nome']} ({hub_cfg['pais']})",
                    "leg1_preco": round(leg1_price, 2),
                    "leg1_url": leg1_url,
                    "leg2_preco": round(leg2_price, 2),
                    "leg2_cia": leg2_info["cia"],
                    "leg2_url": leg2_gf_url,
                    "total_combo_brl": total_combo,
                    "economia_vs_direto": round(baseline_single - total_combo, 2),
                }
            )

    combos.sort(key=lambda x: x["total_combo_brl"])
    return combos


def deduplicate_and_enrich(
    session: requests.Session, offers: list[dict[str, Any]], quiet: bool = False
) -> list[dict[str, Any]]:
    best_map: dict[tuple[str, str, str, str], dict[str, Any]] = {}
    for o in offers:
        k = (o["grupo"], o["origem_codigo"], o["iata_destino"], o["modalidade"])
        if k not in best_map or o["preco_brl"] < best_map[k]["preco_brl"]:
            best_map[k] = o

    deduped = sorted(best_map.values(), key=lambda x: x["preco_brl"])

    md_targets = [o for o in deduped if o["fonte"] == "Melhores Destinos"]
    valid_ids: set[str] = {o["id"] for o in deduped if o["fonte"] != "Melhores Destinos"}

    if md_targets:
        log_line(f"Confirmando datas (~15 dias p/ Europa) e cias sem visto EUA em {len(md_targets)} ofertas...", quiet)
        with concurrent.futures.ThreadPoolExecutor(max_workers=6) as pool:
            future_map = {pool.submit(enrich_md_exact_dates, session, o): o for o in md_targets}
            for fut in concurrent.futures.as_completed(future_map, timeout=25):
                o_item = future_map[fut]
                try:
                    if fut.result():
                        valid_ids.add(o_item["id"])
                except Exception:
                    valid_ids.add(o_item["id"])

    final_list = []
    for o in deduped:
        if o["id"] not in valid_ids:
            continue
        if o["companhia"] == "Consultando...":
            o["companhia"] = detect_airline_from_title(o["titulo"])
        if o["companhia"].upper() in US_VISA_AIRLINES:
            continue
        o.pop("_md_key", None)
        o.pop("_from_code", None)
        o.pop("_to_code", None)
        final_list.append(o)

    return final_list


def generate_excel_report(
    offers: list[dict[str, Any]],
    eurotrips: list[dict[str, Any]],
    combos_asia: list[dict[str, Any]],
    mileage_alerts: list[dict[str, Any]],
) -> Path:
    wb = Workbook()

    header_fill = PatternFill("solid", fgColor="0F172A")
    header_font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
    banner_fill = PatternFill("solid", fgColor="7F1D1D")
    banner_font = Font(name="Segoe UI", size=12, bold=True, color="FEF08A")
    fill_fire = PatternFill("solid", fgColor="FEE2E2")
    font_fire = Font(name="Segoe UI", size=10, bold=True, color="991B1B")
    font_bold = Font(name="Segoe UI", size=10, bold=True)
    font_reg = Font(name="Segoe UI", size=10)
    font_link = Font(name="Segoe UI", size=10, color="2563EB", underline="single")

    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    now_str = datetime.now().strftime("%d/%m/%Y %H:%M")

    def write_excellent_sheet(ws: Any, banner: str, subset: list[dict[str, Any]]) -> None:
        ws.merge_cells("A1:K1")
        ws["A1"] = f"{banner} — APENAS EXCELENTES ('SAIU, PEGOU!') — {now_str}"
        ws["A1"].fill = banner_fill
        ws["A1"].font = banner_font
        ws.row_dimensions[1].height = 28

        cols = [
            "Selo",
            "Rota (Saída ✈️ Destino)",
            "Companhia (Sem Visto EUA)",
            "Emissão",
            "Preço Ida e Volta",
            "Valor por Trecho",
            "Economia Real",
            "Data Ida",
            "Data Volta",
            "Estadia",
            "Link Direto",
        ]
        ws.append(cols)
        for ci in range(1, len(cols) + 1):
            c = ws.cell(row=2, column=ci)
            c.fill = header_fill
            c.font = header_font
            c.alignment = Alignment(horizontal="center", vertical="center")
        ws.freeze_panes = "A3"

        for ri, o in enumerate(subset, start=3):
            ws.append(
                [
                    "🚨 SAIU, PEGOU!",
                    f"{o['origem']} ✈️ {o['cidade_destino']} {o['bandeira']}",
                    o["companhia"],
                    f"{o['milhas_total']:,} milhas ({o['programa']})".replace(",", ".")
                    if o["milhas_total"]
                    else "Pagante Direto",
                    o["preco_brl"],
                    o["preco_trecho_brl"],
                    o["economia_brl"],
                    o["data_ida"],
                    o["data_volta"],
                    o["dias_estadia"] or "Flexível",
                    o["url_emissao_direta"],
                ]
            )
            for ci in range(1, 12):
                cell = ws.cell(row=ri, column=ci)
                cell.font = font_reg
                cell.border = border
            ws.cell(row=ri, column=1).fill = fill_fire
            ws.cell(row=ri, column=1).font = font_fire
            ws.cell(row=ri, column=2).font = font_bold
            for cc in (5, 6, 7):
                ws.cell(row=ri, column=cc).number_format = "R$ #,##0.00"
            ws.cell(row=ri, column=5).font = font_bold
            lk = ws.cell(row=ri, column=11)
            lk.hyperlink = o["url_emissao_direta"]
            lk.value = "Emitir Agora ↗"
            lk.font = font_link

        ws.auto_filter.ref = f"A2:K{max(2, len(subset) + 2)}"

    # ABA 1: RP -> Litoral & Rio (APENAS EXCELENTES)
    ws1 = wb.active
    ws1.title = "RP -> Rio e Litoral"
    write_excellent_sheet(
        ws1,
        "🏖️ SAÍDA RIBEIRÃO PRETO (RAO) ➔ RIO, JERI & LITORAL",
        [o for o in offers if o["grupo"] == "LITORAL_RAO"],
    )

    # ABA 2: SP -> Europa & Eurotrips 15 Dias
    ws2 = wb.create_sheet(title="Europa + Eurotrips 15d")
    eu_sub = [o for o in offers if o["grupo"] == "EUROPA_JOVEM"]
    write_excellent_sheet(ws2, "🇪🇺 SP ➔ ITÁLIA, ESPANHA & CAPITAIS VIDA NOTURNA", eu_sub)

    start_et = len(eu_sub) + 5
    ws2.cell(row=start_et, column=1, value="🎒 EUROTRIPS DE 15 DIAS ENTRE PAÍSES (ATIVADAS PELO VOO TRONCO EXCELENTE DE HOJE)").font = font_bold
    et_cols = ["Roteiro Eurotrip 15 Dias", "Porta de Entrada Hoje", "Cidades (15 Dias)", "Voo Brasil↔Europa", "Trechos Internos (3-4 países)", "CUSTO TOTAL VOOS", "Economia", "Emitir Voo Principal"]
    for ci, h in enumerate(et_cols, start=1):
        hc = ws2.cell(row=start_et + 1, column=ci, value=h)
        hc.fill = header_fill
        hc.font = header_font
    for idx, et in enumerate(eurotrips, start=start_et + 2):
        vals = [
            et["nome"],
            et["porta_entrada"],
            et["roteiro_15d"],
            et["voo_principal_brl"],
            et["trechos_internos_brl"],
            et["total_passagens_eurotrip_brl"],
            et["economia_brl"],
            et["url_voo_principal"],
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws2.cell(row=idx, column=ci, value=v)
            c.border = border
            c.font = font_bold if ci in (1, 6) else font_reg
        for cc in (4, 5, 6, 7):
            ws2.cell(row=idx, column=cc).number_format = "R$ #,##0"
        ws2.cell(row=idx, column=6).fill = fill_fire
        ws2.cell(row=idx, column=6).font = font_fire
        lk = ws2.cell(row=idx, column=8)
        lk.hyperlink = et["url_voo_principal"]
        lk.value = "Emitir Voo Tronco ↗"
        lk.font = font_link

    # ABA 3: Ásia Sem Visto EUA (Combos via Europa Excelentes)
    ws3 = wb.create_sheet(title="Ásia via Europa (Sem Visto)")
    ws3.merge_cells("A1:I1")
    ws3["A1"] = f"🏯 ÁSIA SEM VISTO EUA (BRASIL ➔ EUROPA ➔ TAILÂNDIA / JAPÃO / BALI / CHINA) — APENAS EXCELENTES — {now_str}"
    ws3["A1"].fill = banner_fill
    ws3["A1"].font = banner_font
    ws3.row_dimensions[1].height = 28

    cols_a = ["Destino Ásia", "Rota via Europa (Zero Visto EUA)", "Trecho 1 (Brasil➔Europa Hoje)", "Trecho 2 (Europa➔Ásia)", "Cia Trecho 2", "TOTAL IDA E VOLTA", "Economia vs Direto", "Link Trecho 1", "Link Trecho 2"]
    ws3.append(cols_a)
    for ci in range(1, len(cols_a) + 1):
        c = ws3.cell(row=2, column=ci)
        c.fill = header_fill
        c.font = header_font
    ws3.freeze_panes = "A3"

    for ri, cb in enumerate(combos_asia, start=3):
        ws3.append([
            cb["destino_asia"],
            cb["rota_completa"],
            cb["leg1_preco"],
            cb["leg2_preco"],
            cb["leg2_cia"],
            cb["total_combo_brl"],
            cb["economia_vs_direto"],
            cb["leg1_url"],
            cb["leg2_url"],
        ])
        for ci in range(1, 10):
            c = ws3.cell(row=ri, column=ci)
            c.border = border
            c.font = font_reg
        ws3.cell(row=ri, column=1).font = font_bold
        ws3.cell(row=ri, column=6).fill = fill_fire
        ws3.cell(row=ri, column=6).font = font_fire
        for cc in (3, 4, 6, 7):
            ws3.cell(row=ri, column=cc).number_format = "R$ #,##0"
        for cc, lbl in ((8, "1º Voo (Europa) ↗"), (9, "2º Voo (Ásia) ↗")):
            lc = ws3.cell(row=ri, column=cc)
            lc.hyperlink = str(lc.value)
            lc.value = lbl
            lc.font = font_link

    for sheet in wb.worksheets:
        for col in sheet.columns:
            col_letter = get_column_letter(col[0].column)
            max_len = 14
            for cell in col[1:]:
                val_str = str(cell.value or "")
                if val_str.startswith("http"):
                    val_str = "Emitir Agora"
                max_len = max(max_len, min(52, len(val_str) + 4))
            sheet.column_dimensions[col_letter].width = max_len

    try:
        wb.save(EXCEL_PATH)
        return EXCEL_PATH
    except PermissionError:
        alt = BASE_DIR / "Relatorio_Viagens_JVS_Atualizado.xlsx"
        wb.save(alt)
        return alt


def render_deal_card_html(o: dict[str, Any], is_new: bool = False) -> str:
    if o["milhas_total"] > 0:
        headline = f"🚨 {html.escape(o['cidade_destino'])} {o['bandeira']} por {o['milhas_total']:,} milhas ou {format_brl(o['preco_brl'], True)} ida e volta?!".replace(",", ".", 1)
        leg_line = f"{o['milhas_trecho']:,} milhas ou <strong>{format_brl(o['preco_trecho_brl'], True)}</strong> (milhas + taxas)".replace(",", ".", 1)
    else:
        headline = f"🚨 {html.escape(o['cidade_destino'])} {o['bandeira']} por {format_brl(o['preco_brl'], True)} ida e volta?!"
        leg_line = f"<strong>{format_brl(o['preco_trecho_brl'], True)}</strong> (taxas inclusas)"

    new_html = '<span class="tag-new">NOVA</span>' if is_new else ""
    stay_txt = f" ({html.escape(o['dias_estadia'])})" if o["dias_estadia"] else ""

    return f"""
    <div class="deal-card">
        <div class="deal-top">
            <span class="tag tag-fire">🔥 EXCELENTE · SAIU, PEGOU!</span>
            {new_html}
            <span class="deal-source">{html.escape(o['fonte'])}</span>
        </div>
        <div class="deal-headline">{headline}</div>
        <div class="deal-route">📍 <strong>{html.escape(o['origem'])}</strong> ✈️ <strong>{html.escape(o['cidade_destino'])} ({html.escape(o['iata_destino'])})</strong> {o['bandeira']}</div>
        <div class="deal-airline">
            <div>Companhia: <strong>{html.escape(o['companhia'])}</strong></div>
            <div>Modalidade: <strong>{html.escape(o['programa'])}</strong></div>
        </div>
        <div class="deal-box">
            <div class="box-label">⭐ PREÇO em R$:</div>
            <div>🛫 <strong>Ida:</strong> {leg_line}</div>
            <div>🛬 <strong>Volta:</strong> {leg_line}</div>
            <div class="econ-line">💰 Economia real de <strong>{format_brl(o['economia_brl'])}</strong> (Média normal: {format_brl(o['preco_normal'])})</div>
        </div>
        <div class="deal-box">
            <div class="box-label">🗓️ Datas:</div>
            <div>🛫 <strong>Ida:</strong> {html.escape(o['data_ida'])}</div>
            <div>🛬 <strong>Volta:</strong> {html.escape(o['data_volta'])}{stay_txt}</div>
        </div>
        <div class="deal-actions">
            <a class="btn-emitir" href="{html.escape(o['url_emissao_direta'])}" target="_blank">✈️ Emitir Agora ↗</a>
            <a class="btn-cal" href="{html.escape(o['url_calendario'])}" target="_blank">🗓️ Outras Datas</a>
        </div>
    </div>
    """


def render_html_dashboard(
    offers: list[dict[str, Any]],
    eurotrips: list[dict[str, Any]],
    combos_asia: list[dict[str, Any]],
    mileage_alerts: list[dict[str, Any]],
    new_ids: set[str],
    excel_path: Path,
) -> None:
    now_str = datetime.now().strftime("%d/%m/%Y %H:%M")
    litoral = [o for o in offers if o["grupo"] == "LITORAL_RAO"]
    europa = [o for o in offers if o["grupo"] == "EUROPA_JOVEM"]
    asia_dir = [o for o in offers if o["grupo"] == "ASIA_ALVO"]

    litoral_html = "".join(render_deal_card_html(o, o["id"] in new_ids) for o in litoral) or '<div class="empty">Nenhuma tarifa abaixo do teto EXCELENTE saindo de RP neste minuto.</div>'
    europa_html = "".join(render_deal_card_html(o, o["id"] in new_ids) for o in europa) or '<div class="empty">Nenhuma tarifa unitária da Europa abaixo do teto EXCELENTE neste minuto.</div>'

    eurotrips_html = ""
    for et in eurotrips:
        eurotrips_html += f"""
        <div class="deal-card">
            <div class="deal-top">
                <span class="tag tag-fire">🎒 EUROTRIP 15 DIAS · SAIU, PEGOU!</span>
                <span class="deal-source">Sem Visto EUA</span>
            </div>
            <div class="deal-headline">{html.escape(et['nome'])}</div>
            <div class="deal-route">📍 Porta de Entrada Hoje: <strong>{html.escape(et['porta_entrada'])}</strong></div>
            <div class="deal-box">
                <div class="box-label">🗺️ Roteiro de 15 Dias (Jovem & Vida Noturna):</div>
                <div><strong>{html.escape(et['roteiro_15d'])}</strong></div>
                <div style="color:#94a3b8; font-size:0.79rem; margin-top:3px;">Deslocamento entre países: {html.escape(et['transporte_interno'])}</div>
            </div>
            <div class="deal-box">
                <div class="box-label">⭐ CUSTO TOTAL DE VOOS + TRENS (15 DIAS):</div>
                <div>🛫 Voo Brasil ↔ Europa hoje: <strong>{format_brl(et['voo_principal_brl'])}</strong> i/v</div>
                <div>🚆 Trechos internos (3–4 países): <strong>~{format_brl(et['trechos_internos_brl'])}</strong></div>
                <div class="econ-line">🔥 Total Passagens Eurotrip: <strong>{format_brl(et['total_passagens_eurotrip_brl'])}</strong> (Economia de {format_brl(et['economia_brl'])})</div>
            </div>
            <div class="deal-actions">
                <a class="btn-emitir" href="{html.escape(et['url_voo_principal'])}" target="_blank">✈️ Garantir Voo Principal ↗</a>
            </div>
        </div>
        """

    asia_html = "".join(render_deal_card_html(o, o["id"] in new_ids) for o in asia_dir)
    for cb in combos_asia:
        asia_html += f"""
        <div class="deal-card">
            <div class="deal-top">
                <span class="tag tag-fire">🏯 ÁSIA VIA EUROPA · SAIU, PEGOU!</span>
                <span class="deal-source">100% Sem Visto EUA</span>
            </div>
            <div class="deal-headline">🚨 {html.escape(cb['destino_asia'])} por {format_brl(cb['total_combo_brl'])} ida e volta!</div>
            <div class="deal-route">📍 {html.escape(cb['rota_completa'])}</div>
            <div class="deal-box">
                <div class="box-label">⭐ PREÇO COMBINADO (2 Bilhetes c/ Parada na Europa):</div>
                <div>1️⃣ <strong>Brasil ↔ {html.escape(cb['hub_nome'])} hoje:</strong> {format_brl(cb['leg1_preco'])} i/v</div>
                <div>2️⃣ <strong>{html.escape(cb['hub_nome'])} ↔ Ásia:</strong> {format_brl(cb['leg2_preco'])} i/v <small class="muted">({html.escape(cb['leg2_cia'])})</small></div>
                <div class="econ-line">💰 Economia real de <strong>{format_brl(cb['economia_vs_direto'])}</strong> vs voo único!</div>
            </div>
            <div class="deal-actions">
                <a class="btn-emitir" href="{html.escape(cb['leg1_url'])}" target="_blank">1️⃣ Emitir Brasil ➔ Europa ↗</a>
                <a class="btn-cal" href="{html.escape(cb['leg2_url'])}" target="_blank">2️⃣ Ver Europa ➔ Ásia ↗</a>
            </div>
        </div>
        """

    doc = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>JVS Alerta de Voos — APENAS EXCELENTES (Saiu, Pegou!)</title>
<style>
    :root {{
        --bg: #090d16; --card: #131b2e; --box: #0b101d; --border: rgba(248,113,113,0.24);
        --text: #f8fafc; --muted: #94a3b8; --red: #ef4444; --green: #10b981; --blue: #3b82f6;
    }}
    * {{ box-sizing: border-box; margin: 0; padding: 0; font-family: 'Segoe UI', system-ui, sans-serif; }}
    body {{ background: var(--bg); color: var(--text); padding: 24px; max-width: 1420px; margin: 0 auto; }}
    header {{ display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 14px; padding-bottom: 18px; margin-bottom: 24px; border-bottom: 1px solid rgba(148,163,184,0.18); }}
    h1 {{ font-size: 1.55rem; }}
    .sub {{ color: var(--muted); font-size: 0.86rem; margin-top: 4px; }}
    .btn-excel {{ background: var(--green); color: #052e16; padding: 10px 16px; border-radius: 9px; text-decoration: none; font-weight: 800; font-size: 0.86rem; }}
    .section {{ margin-bottom: 34px; }}
    .section h2 {{ font-size: 1.18rem; margin-bottom: 14px; color: #fef08a; }}
    .cards-grid {{ display: grid; grid-template-columns: repeat(auto-fill, minmax(365px, 1fr)); gap: 16px; }}
    .deal-card {{ background: var(--card); border: 1px solid var(--border); border-radius: 14px; padding: 18px; display: flex; flex-direction: column; gap: 11px; box-shadow: 0 8px 24px rgba(0,0,0,0.35); }}
    .deal-top {{ display: flex; justify-content: space-between; align-items: center; gap: 8px; }}
    .deal-source {{ font-size: 0.74rem; color: var(--muted); margin-left: auto; }}
    .tag {{ padding: 4px 9px; border-radius: 6px; font-size: 0.72rem; font-weight: 800; }}
    .tag-fire {{ background: rgba(239,68,68,0.22); color: #fca5a5; border: 1px solid rgba(239,68,68,0.5); }}
    .tag-new {{ background: #f59e0b; color: #000; padding: 3px 7px; border-radius: 5px; font-size: 0.68rem; font-weight: 900; }}
    .deal-headline {{ font-size: 1.08rem; font-weight: 800; line-height: 1.35; color: #fff; }}
    .deal-route {{ font-size: 0.92rem; color: #fde047; }}
    .deal-airline {{ font-size: 0.82rem; color: #cbd5e1; display: flex; justify-content: space-between; flex-wrap: wrap; gap: 6px; }}
    .deal-box {{ background: var(--box); border: 1px solid rgba(148,163,184,0.14); border-radius: 10px; padding: 11px 13px; font-size: 0.84rem; line-height: 1.55; }}
    .box-label {{ font-weight: 800; color: #f8fafc; margin-bottom: 3px; }}
    .econ-line {{ margin-top: 5px; color: #34d399; font-size: 0.82rem; font-weight: 600; }}
    .deal-actions {{ display: flex; gap: 8px; margin-top: auto; padding-top: 4px; }}
    .btn-emitir {{ flex: 1; text-align: center; background: var(--red); color: #fff; text-decoration: none; padding: 10px 12px; border-radius: 8px; font-weight: 800; font-size: 0.84rem; }}
    .btn-emitir:hover {{ filter: brightness(1.12); }}
    .btn-cal {{ background: var(--box); color: #cbd5e1; border: 1px solid rgba(148,163,184,0.2); text-decoration: none; padding: 10px 12px; border-radius: 8px; font-weight: 600; font-size: 0.82rem; }}
    .muted {{ color: var(--muted); }}
    .empty {{ color: var(--muted); padding: 18px; background: var(--card); border-radius: 10px; border: 1px dashed rgba(148,163,184,0.2); }}
</style>
</head>
<body>
    <header>
        <div>
            <h1>🔥 JVS Alerta de Voos — Modo "SAIU, PEGOU!" (Apenas Excelentes)</h1>
            <div class="sub">Zero ofertas medianas · Zero conexões nos EUA (100% Sem Visto) · Eurotrips 15 Dias & Ásia via Europa · Atualizado em {now_str}</div>
        </div>
        <a class="btn-excel" href="{html.escape(excel_path.as_uri())}">📊 Abrir Excel (.xlsx)</a>
    </header>

    <section class="section">
        <h2>🏖️ Ribeirão Preto (RAO) ➔ Rio, Jeri & Litoral ({len(litoral)} Achados Excelentes)</h2>
        <div class="cards-grid">{litoral_html}</div>
    </section>

    <section class="section">
        <h2>🇪🇺 Europa: Itália, Espanha & Vida Noturna ({len(europa)} Achados Excelentes)</h2>
        <div class="cards-grid">{europa_html}</div>
    </section>

    <section class="section">
        <h2>🎒 Eurotrips de 15 Dias entre Países ({len(eurotrips)} Combos Excelentes Hoje)</h2>
        <div class="cards-grid">{eurotrips_html or '<div class="empty">Aguardando voo tronco abaixo do teto excelente para destravar as Eurotrips de 15 dias.</div>'}</div>
    </section>

    <section class="section">
        <h2>🏯 Ásia via Europa Sem Visto: Tailândia, Japão, Bali & China ({len(combos_asia) + len(asia_dir)} Achados Excelentes)</h2>
        <div class="cards-grid">{asia_html or '<div class="empty">Nenhuma combinação para Ásia abaixo de R$ 5.650 neste minuto.</div>'}</div>
    </section>
</body>
</html>
"""
    with HTML_PATH.open("w", encoding="utf-8") as f:
        f.write(doc)


def show_windows_notification(title: str, message: str) -> None:
    safe_title = title.replace("'", "''")
    safe_msg = message.replace("'", "''")
    ps_script = f"""
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
$n = New-Object System.Windows.Forms.NotifyIcon
$n.Icon = [System.Drawing.SystemIcons]::Information
$n.BalloonTipIcon = [System.Windows.Forms.ToolTipIcon]::Info
$n.BalloonTipTitle = '{safe_title}'
$n.BalloonTipText = '{safe_msg}'
$n.Visible = $true
$n.ShowBalloonTip(9000)
Start-Sleep -Seconds 6
$n.Dispose()
"""
    try:
        subprocess.Popen(
            ["powershell.exe", "-NoProfile", "-WindowStyle", "Hidden", "-Command", ps_script],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
    except Exception:
        pass


def get_telegram_credentials() -> tuple[str, str]:
    token = os.environ.get("TELEGRAM_BOT_TOKEN", "").strip()
    chat_id = os.environ.get("TELEGRAM_CHAT_ID", "").strip()
    if token and chat_id:
        return token, chat_id
    if TELEGRAM_SECRET_PATH.exists():
        sec = load_json_file(TELEGRAM_SECRET_PATH, {})
        token = token or str(sec.get("bot_token") or "").strip()
        chat_id = chat_id or str(sec.get("chat_id") or "").strip()
    return token, chat_id


def format_telegram_offer_msg(o: dict[str, Any]) -> str:
    if o["milhas_total"] > 0:
        miles_fmt = f"{o['milhas_total']:,}".replace(",", ".")
        miles_leg = f"{o['milhas_trecho']:,}".replace(",", ".")
        head = f"🚨 <b>{html.escape(o['cidade_destino'])} {o['bandeira']} por {miles_fmt} milhas ou {format_brl(o['preco_brl'], True)} ida e volta?!</b>"
        leg_str = f"{miles_leg} milhas ou <b>{format_brl(o['preco_trecho_brl'], True)}</b> (milhas + taxas)"
    else:
        head = f"🚨 <b>{html.escape(o['cidade_destino'])} {o['bandeira']} por {format_brl(o['preco_brl'], True)} ida e volta?!</b>"
        leg_str = f"<b>{format_brl(o['preco_trecho_brl'], True)}</b> (taxas inclusas)"

    stay_str = f" ({html.escape(o['dias_estadia'])})" if o.get("dias_estadia") else ""
    return (
        f"{head}\n\n"
        f"📍 <b>{html.escape(o['origem'])}</b> ✈️ <b>{html.escape(o['cidade_destino'])} ({html.escape(o['iata_destino'])})</b> {o['bandeira']}\n\n"
        f"Companhia: <b>{html.escape(o['companhia'])}</b>\n"
        f"Modalidade: <b>{html.escape(o['programa'])}</b>\n\n"
        f"⭐ <b>PREÇO em R$:</b>\n"
        f"🛫 <b>Ida:</b> {leg_str}\n"
        f"🛬 <b>Volta:</b> {leg_str}\n"
        f"💰 <b>Economia:</b> {format_brl(o['economia_brl'])} abaixo da média ({format_brl(o['preco_normal'])})\n\n"
        f"🗓️ <b>Datas ({html.escape(o['dias_estadia'] or '7+ dias')}):</b>\n"
        f"🛫 <b>Ida:</b> {html.escape(o['data_ida'])}\n"
        f"🛬 <b>Volta:</b> {html.escape(o['data_volta'])}{stay_str}"
    )


def format_telegram_eurotrip_msg(et: dict[str, Any]) -> str:
    return (
        f"🎒 <b>EUROTRIP 15 DIAS · TARIFA 'SAIU, PEGOU!'</b>\n\n"
        f"🌍 <b>{html.escape(et['nome'])}</b>\n\n"
        f"📍 <b>Porta de Entrada:</b> {html.escape(et['porta_entrada'])}\n"
        f"🗺️ <b>Roteiro de 15 Dias:</b>\n"
        f"   └ {html.escape(et['roteiro_15d'])}\n\n"
        f"⭐ <b>CUSTOS DOS VOOS:</b>\n"
        f"🛫 <b>Voo Principal (Brasil ⇄ Europa):</b> {format_brl(et['voo_principal_brl'], True)}\n"
        f"🚆 <b>Voos Internos / Trens:</b> ~{format_brl(et['trechos_internos_brl'], True)} ({html.escape(et.get('transporte_interno', 'Low-cost/Trem'))})\n"
        f"💰 <b>TOTAL DE TODAS AS PASSAGENS:</b> <b>{format_brl(et['total_passagens_eurotrip_brl'], True)}</b>\n"
        f"💥 <b>Economia Real:</b> {format_brl(et['economia_brl'])} abaixo do normal\n\n"
        f"💡 <i>Como emitir: Garanta primeiro o voo principal no link abaixo pelo menor valor; os trechos internos na Europa você emite na Ryanair/EasyJet ou trem sem complicação!</i>"
    )


def format_telegram_asia_msg(cb: dict[str, Any]) -> str:
    return (
        f"🏯 <b>ÁSIA VIA EUROPA · 100% SEM VISTO EUA</b>\n\n"
        f"🌏 <b>{html.escape(cb['destino_asia'])}</b>\n\n"
        f"🗺️ <b>Estratégia 2 Bilhetes:</b>\n"
        f"   └ {html.escape(cb['rota_completa'])}\n\n"
        f"⭐ <b>PREÇO DOS 2 BILHETES:</b>\n"
        f"🎫 <b>Bilhete 1 (Brasil ⇄ Europa):</b> {format_brl(cb['leg1_preco'], True)}\n"
        f"🎫 <b>Bilhete 2 (Europa ⇄ Ásia):</b> ~{format_brl(cb['leg2_preco'], True)} ({html.escape(cb['leg2_cia'])})\n"
        f"💰 <b>TOTAL DOS 2 BILHETES:</b> <b>{format_brl(cb['total_combo_brl'], True)}</b>\n"
        f"💥 <b>Economia vs Voo Direto:</b> {format_brl(cb['economia_vs_direto'])} economizados!\n\n"
        f"💡 <i>Como emitir: Clique nos 2 botões abaixo para emitir os bilhetes separados. Conexão livre na Europa sem precisar de visto americano!</i>"
    )


def send_telegram_alerts(
    session: requests.Session,
    offers: list[dict[str, Any]],
    eurotrips: list[dict[str, Any]],
    combos_asia: list[dict[str, Any]],
    quiet: bool = False,
) -> int:
    token, chat_id = get_telegram_credentials()
    if not token or not chat_id:
        return 0

    sent = 0
    api_url = f"https://api.telegram.org/bot{token}/sendMessage"

    # 1. Enviar voos avulsos 'Saiu, Pegou!'
    for o in offers[:8]:
        msg = format_telegram_offer_msg(o)
        reply_markup = {
            "inline_keyboard": [
                [
                    {"text": "✈️ Emitir Voo Agora ↗", "url": o["url_emissao_direta"]},
                    {"text": "🗓️ Outras Datas", "url": o["url_calendario"]},
                ]
            ]
        }
        try:
            r = session.post(
                api_url,
                json={
                    "chat_id": chat_id,
                    "text": msg,
                    "parse_mode": "HTML",
                    "disable_web_page_preview": True,
                    "reply_markup": reply_markup,
                },
                timeout=10,
            )
            if r.status_code == 200:
                sent += 1
        except Exception:
            pass

    # 2. Enviar Eurotrips de 15 Dias com botão direto de emissão
    for et in eurotrips[:3]:
        msg = format_telegram_eurotrip_msg(et)
        reply_markup = {
            "inline_keyboard": [
                [
                    {"text": "✈️ Emitir Voo Entrada (Brasil ⇄ Europa) ↗", "url": et["url_voo_principal"]},
                ]
            ]
        }
        try:
            r = session.post(
                api_url,
                json={
                    "chat_id": chat_id,
                    "text": msg,
                    "parse_mode": "HTML",
                    "disable_web_page_preview": True,
                    "reply_markup": reply_markup,
                },
                timeout=10,
            )
            if r.status_code == 200:
                sent += 1
        except Exception:
            pass

    # 3. Enviar Combos Ásia via Europa (Sem Visto EUA) com botões para os 2 bilhetes
    for cb in combos_asia[:3]:
        msg = format_telegram_asia_msg(cb)
        reply_markup = {
            "inline_keyboard": [
                [
                    {"text": "✈️ 1. Emitir Brasil ⇄ Europa ↗", "url": cb["leg1_url"]},
                ],
                [
                    {"text": "✈️ 2. Emitir Europa ⇄ Ásia ↗", "url": cb["leg2_url"]},
                ],
            ]
        }
        try:
            r = session.post(
                api_url,
                json={
                    "chat_id": chat_id,
                    "text": msg,
                    "parse_mode": "HTML",
                    "disable_web_page_preview": True,
                    "reply_markup": reply_markup,
                },
                timeout=10,
            )
            if r.status_code == 200:
                sent += 1
        except Exception:
            pass

    if sent > 0:
        log_line(f"Telegram: {sent} alerta(s) 'SAIU, PEGOU!' enviado(s) para o celular!", quiet)
    return sent


def run_scan(background: bool = False, cloud: bool = False, force_telegram: bool = False) -> int:
    config = load_config()
    seen_data = load_json_file(SEEN_PATH, {"seen_keys": {}})
    seen_keys: dict[str, str] = seen_data.get("seen_keys", {})

    session = requests.Session()
    eu_gateway_best: dict[str, dict[str, Any]] = {}

    quiet = background and not cloud
    log_line("Varredura JVS MODO ESTRITO 'SAIU, PEGOU!' (Apenas Excelentes + Zero EUA)...", quiet=quiet)

    md_offers = scan_melhores_destinos(session, config, eu_gateway_best, quiet=quiet)
    pi_offers = scan_passagens_imperdiveis(session, config, eu_gateway_best, quiet=quiet)
    mileage_alerts = scan_excellent_mileage_alerts(session, config, quiet=quiet)

    excellent_offers = deduplicate_and_enrich(session, md_offers + pi_offers, quiet=quiet)
    eurotrips_15d = build_excellent_eurotrips_15d(eu_gateway_best, config)
    combos_asia = build_excellent_asia_combos_europe_only(eu_gateway_best, config)

    new_offers = [o for o in excellent_offers if o["id"] not in seen_keys]
    new_ids = {o["id"] for o in new_offers}

    new_eurotrips = []
    for et in eurotrips_15d:
        et_key = f"et|{et['nome']}|{int(et['total_passagens_eurotrip_brl'])}"
        if et_key not in seen_keys:
            new_eurotrips.append(et)
            seen_keys[et_key] = datetime.now().isoformat(timespec="seconds")

    new_combos_asia = []
    for cb in combos_asia:
        cb_key = f"asia|{cb['destino_asia']}|{int(cb['total_combo_brl'])}"
        if cb_key not in seen_keys:
            new_combos_asia.append(cb)
            seen_keys[cb_key] = datetime.now().isoformat(timespec="seconds")

    now_iso = datetime.now().isoformat(timespec="seconds")
    for o in excellent_offers:
        seen_keys[o["id"]] = now_iso
    seen_data["seen_keys"] = seen_keys
    seen_data["last_run"] = now_iso
    save_json_file(SEEN_PATH, seen_data)

    excel_path = generate_excel_report(excellent_offers, eurotrips_15d, combos_asia, mileage_alerts)
    save_json_file(
        OFFERS_PATH,
        {
            "updated_at": now_iso,
            "excellent_offers": excellent_offers,
            "eurotrips_15d": eurotrips_15d,
            "combos_asia_via_europa": combos_asia,
            "mileage_alerts": mileage_alerts,
        },
    )
    render_html_dashboard(excellent_offers, eurotrips_15d, combos_asia, mileage_alerts, new_ids, excel_path)

    # Dispatch Telegram mobile notifications (always with direct emission links and buttons)
    tg_targets = excellent_offers if force_telegram else new_offers
    tg_eurotrips = eurotrips_15d if force_telegram else new_eurotrips
    tg_asia = combos_asia if force_telegram else new_combos_asia

    if tg_targets or tg_eurotrips or tg_asia:
        send_telegram_alerts(session, tg_targets, tg_eurotrips, tg_asia, quiet=quiet)

    if cloud:
        print(f"[CLOUD 24/7] Concluído: {len(excellent_offers)} excelentes ({len(new_offers)} novas notificadas no Telegram).")
        return 0

    if not background:
        print("\n" + "=" * 88)
        print(f" 🔥 OFERTAS 'SAIU, PEGOU!' ENCONTRADAS AGORA: {len(excellent_offers)}")
        print("=" * 88)
        for o in excellent_offers:
            print(
                f" 🚨 {o['origem']:<20} ✈️ {o['cidade_destino']:<15} | {format_brl(o['preco_brl']):>8} i/v "
                f"| Ida: {o['data_ida']} · Volta: {o['data_volta']} ({o['dias_estadia']})"
            )
        print("\n" + "=" * 88)
        print(f" 🎒 EUROTRIPS DE 15 DIAS EXCELENTES HOJE: {len(eurotrips_15d)}")
        print("=" * 88)
        for et in eurotrips_15d:
            print(f" 🇪🇺 {et['nome']} -> Total Voos: {format_brl(et['total_passagens_eurotrip_brl'])}")
        print("\n" + "=" * 88)
        print(f" 🏯 ÁSIA VIA EUROPA (SEM VISTO EUA) <= R$ 5.650: {len(combos_asia)}")
        print("=" * 88)
        for cb in combos_asia:
            print(f" 🌏 {cb['rota_completa']} -> Total: {format_brl(cb['total_combo_brl'])}")
        print("=" * 88)

    notify_targets = new_offers if background else excellent_offers
    if notify_targets and sys.platform == "win32":
        top = notify_targets[0]
        show_windows_notification(
            f"🚨 SAIU, PEGOU! {top['cidade_destino']} por {format_brl(top['preco_brl'])} i/v!",
            f"📍 {top['origem']} ✈️ {top['cidade_destino']} | {top['data_ida']} a {top['data_volta']}",
        )
        if background:
            webbrowser.open(HTML_PATH.as_uri())

    if not background and not force_telegram:
        webbrowser.open(HTML_PATH.as_uri())

    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="JVS Alerta de Voos - Saiu Pegou")
    parser.add_argument("--background", action="store_true")
    parser.add_argument("--cloud", action="store_true", help="Modo Nuvem 24/7 (GitHub Actions + Telegram)")
    parser.add_argument("--test-telegram", action="store_true", help="Envia agora todas as ofertas excelentes atuais para o Telegram")
    args = parser.parse_args()
    return run_scan(background=args.background, cloud=args.cloud, force_telegram=args.test_telegram)


if __name__ == "__main__":
    sys.exit(main())
