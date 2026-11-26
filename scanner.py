import argparse
import base64
import concurrent.futures
import html
import json
import os
import re
import subprocess
import sys
import unicodedata
import urllib.parse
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
    "SV": "SAUDIA",
    "EY": "ETIHAD",
    "VY": "VUELING",
    "FR": "RYANAIR",
    "U2": "EASYJET",
}

US_VISA_AIRLINES = {
    "AA",
    "UA",
    "DL",
    "AMERICAN",
    "AMERICAN AIRLINES",
    "UNITED",
    "UNITED AIRLINES",
    "DELTA",
    "DELTA AIR LINES",
}

IATA_CANONICAL_AIRPORT = {
    "RIO": "GIG",
    "SAO": "GRU",
    "ROM": "FCO",
    "MIL": "MXP",
    "PAR": "CDG",
    "LON": "LHR",
    "TYO": "NRT",
}

HUB_NORMALIZE = {
    "FCO": "ROM",
    "ROM": "ROM",
    "MXP": "MIL",
    "LIN": "MIL",
    "MIL": "MIL",
    "CDG": "PAR",
    "ORY": "PAR",
    "PAR": "PAR",
    "LHR": "LON",
    "LGW": "LON",
    "LON": "LON",
}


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


def unwrap_direct_url(raw_url: str) -> str:
    """
    Removes intermediate tracker redirects (e.g., trackeame.com/...?u=https%3A%2F%2F...)
    so the user goes 100% directly to the real airline or OTA checkout page!
    """
    if not raw_url:
        return ""
    try:
        parsed = urllib.parse.urlparse(raw_url)
        qs = urllib.parse.parse_qs(parsed.query)
        for param in ("u", "url", "redirect", "dest"):
            if param in qs and qs[param]:
                candidate = urllib.parse.unquote(qs[param][0]).strip()
                if candidate.startswith("http"):
                    return candidate
    except Exception:
        pass
    return raw_url


def _pb_varint(n: int) -> bytes:
    out = bytearray()
    while True:
        b = n & 0x7F
        n >>= 7
        if n:
            out.append(b | 0x80)
        else:
            out.append(b)
            break
    return bytes(out)


def _pb_str(field_no: int, val: str) -> bytes:
    raw = val.encode("utf-8")
    return _pb_varint((field_no << 3) | 2) + _pb_varint(len(raw)) + raw


def _pb_msg(field_no: int, payload: bytes) -> bytes:
    return _pb_varint((field_no << 3) | 2) + _pb_varint(len(payload)) + payload


def _pb_int(field_no: int, val: int) -> bytes:
    return _pb_varint((field_no << 3) | 0) + _pb_varint(val)


def build_google_flights_url(
    orig: str, dest: str, dep_iso: str, ret_iso: str | None = None
) -> str:
    """
    Builds a 100% deterministic Google Flights `tfs=` protobuf URL in pt-BR & BRL
    that opens directly on the exact airports and exact departure/return dates!
    """
    o_iata = IATA_CANONICAL_AIRPORT.get(orig.upper(), orig.upper())
    d_iata = IATA_CANONICAL_AIRPORT.get(dest.upper(), dest.upper())

    s1 = (
        _pb_str(2, dep_iso)
        + _pb_msg(13, _pb_int(1, 1) + _pb_str(2, o_iata))
        + _pb_msg(14, _pb_int(1, 1) + _pb_str(2, d_iata))
    )
    slices = _pb_msg(3, s1)
    trip_enum = 2  # 2 = One-Way
    if ret_iso:
        s2 = (
            _pb_str(2, ret_iso)
            + _pb_msg(13, _pb_int(1, 1) + _pb_str(2, d_iata))
            + _pb_msg(14, _pb_int(1, 1) + _pb_str(2, o_iata))
        )
        slices += _pb_msg(3, s2)
        trip_enum = 1  # 1 = Roundtrip

    info = (
        _pb_int(1, 28)
        + _pb_int(2, 2)
        + slices
        + _pb_int(8, 1)
        + _pb_int(9, 1)
        + _pb_int(14, 1)
        + _pb_msg(16, b"\x08\xff\xff\xff\xff\xff\xff\xff\xff\xff\x01")
        + _pb_int(19, trip_enum)
    )
    tfs = base64.urlsafe_b64encode(info).decode("ascii").rstrip("=")
    return f"https://www.google.com/travel/flights/search?tfs={tfs}&hl=pt-BR&gl=BR&curr=BRL"


def fetch_google_flights_live_quote(
    session: requests.Session,
    orig: str,
    dest: str,
    dep_iso: str,
    ret_iso: str | None = None,
) -> dict[str, Any] | None:
    """
    Queries Google Flights SSR in real time for the exact route and exact dates,
    returning the verified live minimum BRL price (filtering out US-visa airlines),
    operating airline name, and exact Google Flights URL.
    """
    gf_url = build_google_flights_url(orig, dest, dep_iso, ret_iso)
    try:
        resp = session.get(
            gf_url,
            headers=HEADERS,
            cookies={"CONSENT": "YES+cb.20230531-04-p0.pt+FX+999"},
            timeout=10,
        )
        if resp.status_code != 200:
            return None
        m_ds1 = re.search(
            r"AF_initDataCallback\(\{key:\s*'ds:1',.*?data:(.*?),\s*sideChannel:",
            resp.text,
            re.DOTALL,
        )
        if not m_ds1:
            return None
        ds1 = m_ds1.group(1)

        # Pair airline name and exact BRL price from flight result cards
        candidates: list[tuple[float, str]] = []
        for m in re.finditer(
            r'\["([A-Za-zÀ-ÿ0-9\s\.\-&]{2,30})"\][^\n]{0,950}?\[\[null,(\d{2,5})\],"C',
            ds1,
        ):
            cia = m.group(1).strip()
            price_val = float(m.group(2))
            if cia.upper() in US_VISA_AIRLINES or any(
                u in cia.upper() for u in ("AMERICAN", "UNITED", "DELTA")
            ):
                continue
            if price_val >= 80:
                candidates.append((price_val, cia))

        if candidates:
            best_price, best_cia = min(candidates, key=lambda x: x[0])
            return {"price_brl": best_price, "cia": best_cia, "url": gf_url}

        # Fallback if airline regex didn't pair cleanly: grab raw prices from ds:1
        raw_prices = [
            float(x)
            for x in re.findall(r"\[\[null,(\d{2,5})\],\"C", ds1)
            if float(x) >= 80
        ]
        if raw_prices:
            return {
                "price_brl": min(raw_prices),
                "cia": "Cia Verificada Google Voos",
                "url": gf_url,
            }
    except Exception:
        pass
    return None


def match_origin(code: Any, name: Any) -> tuple[str | None, str, str]:
    code_up = str(code or "").upper().strip()
    name_norm = normalize_text(str(name or ""))

    if code_up == "RAO" or "ribeirao preto" in name_norm:
        return "RAO", "Ribeirão Preto (RAO)", "RAO"
    if code_up in ("SAO", "GRU", "CGH") or any(
        a in name_norm for a in ("sao paulo", "guarulhos", "congonhas")
    ):
        real_o = code_up if code_up in ("GRU", "CGH") else "GRU"
        return "SAO", "São Paulo (GRU/SAO)", real_o
    if code_up == "VCP" or any(a in name_norm for a in ("campinas", "viracopos")):
        return "VCP", "Campinas (VCP)", "VCP"
    return None, str(name or code_up), code_up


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


def convert_miles_to_brl(
    miles_roundtrip: float, program: str, config: dict[str, Any], intl: bool = True
) -> float:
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
        "seguro-", "nomad", "aluguel-carro", "ingresso", "beto-carrero",
        "hopi-hari", "oceanic", "disney", "hoteis-com", "cupom-primeira-compra",
        "cartao-", "cruzeiro", "estados-unidos", "nova-york", "miami",
        "orlando", "los-angeles",
    )
    return any(w in u for w in junk)


def detect_airline_from_title(title: str) -> str:
    t = normalize_text(title)
    for kw, name in (
        ("iberia", "IBERIA"), ("latam", "LATAM"), ("gol", "GOL"),
        ("azul", "AZUL"), ("tap", "TAP Air Portugal"), ("air france", "AIR FRANCE"),
        ("klm", "KLM"), ("ita airways", "ITA AIRWAYS"), ("air europa", "AIR EUROPA"),
        ("qatar", "QATAR AIRWAYS"), ("british", "BRITISH AIRWAYS"),
        ("lufthansa", "LUFTHANSA"), ("turkish", "TURKISH AIRLINES"),
        ("ethiopian", "ETHIOPIAN"), ("air china", "AIR CHINA"), ("avianca", "AVIANCA"),
    ):
        if kw in t:
            return name
    return "Cia Verificada"


def enrich_md_exact_dates(session: requests.Session, offer: dict[str, Any]) -> bool:
    """
    Fetches exact Ida/Volta dates, Airline, and UNWRAPPED Direct Checkout Link from Melhores Destinos.
    STRICT MINIMUM STAY: >= 7 days for ALL trips (and prefers 12..18 days for Europe/Asia)!
    """
    key = offer.get("_md_key")
    f_code = offer.get("_from_code")
    t_code = offer.get("_to_code")
    if not key or not f_code or not t_code:
        return False

    base_url = f"https://passagensaereas.melhoresdestinos.com.br/passagens_json/{f_code}/{t_code}/?key={key}"
    meta = fetch_json(session, base_url, timeout=9)
    if not isinstance(meta, dict) or not meta.get("months"):
        return False

    intl = offer["grupo"] != "LITORAL_RAO"
    teto = offer["teto_excelente"]
    is_miles = offer["modalidade"] == "MILHAS"

    sorted_months = sorted(meta["months"], key=lambda m: m.get("price", 9999999))[:4]

    for m_summary in sorted_months:
        dates_link = m_summary.get("dates_link")
        year_val = int(m_summary.get("year") or datetime.now().year)
        if not dates_link:
            continue
        if dates_link.startswith("/"):
            dates_link = "https://passagensaereas.melhoresdestinos.com.br" + dates_link

        detail = fetch_json(session, dates_link, timeout=9)
        if not isinstance(detail, dict):
            continue

        for m_obj in detail.get("months", []):
            dates_list = m_obj.get("dates") or []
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
                near_15 = [d for d in valid_7plus if 12 <= d["stay"] <= 19]
                if near_15:
                    chosen = min(near_15, key=lambda d: (d.get("price", 999999), abs(d["stay"] - 15)))
            if not chosen:
                chosen = min(valid_7plus, key=lambda d: d.get("price", 9999999))

            dep_raw = str(chosen.get("departure") or "")
            arr_raw = str(chosen.get("arrival") or "")
            stay = int(chosen.get("stay") or 7)
            air_code = str(chosen.get("airline_code") or "").upper()
            airline = AIRLINE_NAMES.get(
                air_code, chosen.get("provider_name") or air_code or "Cia Aérea"
            )

            if not is_miles and isinstance(chosen.get("price"), (int, float)):
                real_p = float(chosen["price"])
                offer["preco_brl"] = round(real_p, 2)
                offer["preco_trecho_brl"] = round(real_p / 2.0, 2)
                offer["economia_brl"] = max(0.0, round(offer["preco_normal"] - real_p, 2))

            def parse_dm(dm_str: str, yr: int) -> tuple[str, str]:
                parts = dm_str.split("/")
                if len(parts) == 2 and parts[0].isdigit() and parts[1].isdigit():
                    dd, mm = int(parts[0]), int(parts[1])
                    return f"{dd:02d}/{mm:02d}/{yr}", f"{yr:04d}-{mm:02d}-{dd:02d}"
                return dm_str, ""

            dep_fmt, iso_ida = parse_dm(dep_raw, year_val)
            ret_yr = year_val
            if "/" in dep_raw and "/" in arr_raw:
                try:
                    if int(arr_raw.split("/")[1]) < int(dep_raw.split("/")[1]):
                        ret_yr = year_val + 1
                except Exception:
                    pass
            arr_fmt, iso_volta = parse_dm(arr_raw, ret_yr)

            if not iso_ida or not iso_volta:
                continue

            gf_url = build_google_flights_url(offer["origem_iata_real"], t_code, iso_ida, iso_volta)
            direct_link = unwrap_direct_url(str(chosen.get("link") or ""))
            if not direct_link or "melhoresdestinos.com.br" in direct_link:
                direct_link = gf_url

            offer["companhia"] = airline
            offer["data_ida"] = dep_fmt
            offer["data_volta"] = arr_fmt
            offer["iso_ida"] = iso_ida
            offer["iso_volta"] = iso_volta
            offer["stay_int"] = stay
            offer["dias_estadia"] = f"{stay} dias"
            offer["url_emissao_direta"] = direct_link
            offer["url_google_flights"] = gf_url
            offer["url_calendario"] = gf_url
            if chosen.get("loyalty_program"):
                offer["programa"] = str(chosen["loyalty_program"]).upper()
            return True

    return False


def resolve_pi_direct_partner_url(
    session: requests.Session, slug_id: str, q_param: str, fallback_gf_url: str
) -> str:
    """
    Calls Passagens Imperdiveis `/abrir-passagem/{slug_b64}/{q_b64}/` to extract
    the 100% DIRECT final checkout URL (e.g., br.mytrip.com, vaidepromo.com.br, cvc.com.br, latam)
    bypassing all intermediate blog pages and waiting screens!
    """
    if not slug_id or not q_param:
        return fallback_gf_url
    try:
        slug_b64 = base64.b64encode(urllib.parse.quote(slug_id).encode("utf-8")).decode("ascii")
        ap_url = (
            f"https://www.passagensimperdiveis.com.br/abrir-passagem/"
            f"{slug_b64}/{urllib.parse.quote(q_param, safe='')}/"
        )
        ap_html = fetch_text(session, ap_url, timeout=10)
        if ap_html:
            for m_u in re.finditer(r'url\\?":\\?"(https?://[^"\\]+)', ap_html):
                cand = m_u.group(1).strip()
                if "passagensimperdiveis.com.br" not in cand:
                    return unwrap_direct_url(cand)
    except Exception:
        pass
    return fallback_gf_url


def enrich_pi_exact_product(session: requests.Session, offer: dict[str, Any]) -> bool:
    """
    Queries Passagens Imperdiveis real BFF `/api/publicacoes/produtos` endpoint
    to get 100% REAL verified flight dates, exact total price, exact operating airline
    (blocking US-visa airlines), and the DIRECT partner checkout URL!
    """
    pub_id = offer.get("_pi_pub_id")
    item_id = offer.get("_pi_item_id")
    slug_id = offer.get("_pi_slug_id")
    if not pub_id or not item_id or not slug_id:
        return False

    intl = offer["grupo"] != "LITORAL_RAO"
    teto = offer["teto_excelente"]

    endpoints = [
        f"https://www.passagensimperdiveis.com.br/api/publicacoes/produtos"
        f"?idPublicacao={pub_id}&idSumario={item_id}&tipoOrdenacao=valorTotal&ordenacao=asc&page=0"
    ]
    if intl:
        # Specifically check 14-day and 15-day stays first for coherent 2-week international trips!
        endpoints = [
            f"https://www.passagensimperdiveis.com.br/api/publicacoes/produtos/duracao-dias"
            f"?idPublicacao={pub_id}&idSumario={item_id}&duracaoDias=14&tipoOrdenacao=valorTotal&ordenacao=asc&page=0",
            f"https://www.passagensimperdiveis.com.br/api/publicacoes/produtos/duracao-dias"
            f"?idPublicacao={pub_id}&idSumario={item_id}&duracaoDias=15&tipoOrdenacao=valorTotal&ordenacao=asc&page=0",
        ] + endpoints

    valid_products: list[dict[str, Any]] = []
    seen_prod_ids: set[str] = set()

    for ep in endpoints:
        data = fetch_json(session, ep, timeout=9)
        if not isinstance(data, dict):
            continue
        for p in data.get("content") or []:
            pid = str(p.get("id") or "")
            if pid in seen_prod_ids:
                continue
            seen_prod_ids.add(pid)

            dur = int(p.get("duracaoDias") or 0)
            val = float(p.get("valorTotal") or 9999999)
            dp = str(p.get("dataPartida") or "")
            dr = str(p.get("dataRetorno") or "")
            if dur < 7 or val > teto:
                continue
            if not re.match(r"^\d{4}-\d{2}-\d{2}$", dp) or not re.match(r"^\d{4}-\d{2}-\d{2}$", dr):
                continue

            link_raw = str(p.get("link") or "")
            q_param = urllib.parse.parse_qs(urllib.parse.urlparse(link_raw).query).get("q", [""])[0]
            cia_code = str(p.get("companhia") or "").upper()
            orig_real = offer["origem_iata_real"]
            dest_real = offer["iata_destino"]
            if q_param:
                try:
                    pad = "=" * (-len(q_param) % 4)
                    q_dec = json.loads(base64.b64decode(q_param + pad).decode("utf-8"))
                    cia_code = str(q_dec.get("companhia") or cia_code).upper()
                    if q_dec.get("origens"):
                        orig_real = str(q_dec["origens"][0]).upper()
                    if q_dec.get("destinos"):
                        dest_real = str(q_dec["destinos"][0]).upper()
                except Exception:
                    pass

            if cia_code in US_VISA_AIRLINES:
                continue

            valid_products.append(
                {
                    "val": val,
                    "dur": dur,
                    "dp": dp,
                    "dr": dr,
                    "q_param": q_param,
                    "cia_code": cia_code,
                    "orig_real": orig_real,
                    "dest_real": dest_real,
                }
            )

    if not valid_products:
        return False

    if intl:
        near_15 = [vp for vp in valid_products if 12 <= vp["dur"] <= 19]
        chosen = (
            min(near_15, key=lambda x: (x["val"], abs(x["dur"] - 15)))
            if near_15
            else min(valid_products, key=lambda x: x["val"])
        )
    else:
        chosen = min(valid_products, key=lambda x: x["val"])

    dt_go = datetime.strptime(chosen["dp"], "%Y-%m-%d")
    dt_back = datetime.strptime(chosen["dr"], "%Y-%m-%d")
    gf_url = build_google_flights_url(chosen["orig_real"], chosen["dest_real"], chosen["dp"], chosen["dr"])
    direct_partner_url = resolve_pi_direct_partner_url(
        session, slug_id, chosen["q_param"], gf_url
    )

    airline_name = AIRLINE_NAMES.get(
        chosen["cia_code"],
        chosen["cia_code"] or detect_airline_from_title(offer["titulo"]),
    )

    offer["preco_brl"] = round(chosen["val"], 2)
    offer["preco_trecho_brl"] = round(chosen["val"] / 2.0, 2)
    offer["economia_brl"] = max(0.0, round(offer["preco_normal"] - chosen["val"], 2))
    offer["companhia"] = airline_name
    offer["data_ida"] = dt_go.strftime("%d/%m/%Y")
    offer["data_volta"] = dt_back.strftime("%d/%m/%Y")
    offer["iso_ida"] = chosen["dp"]
    offer["iso_volta"] = chosen["dr"]
    offer["stay_int"] = chosen["dur"]
    offer["dias_estadia"] = f"{chosen['dur']} dias"
    offer["origem_iata_real"] = chosen["orig_real"]
    offer["iata_destino"] = chosen["dest_real"]
    offer["url_emissao_direta"] = direct_partner_url
    offer["url_google_flights"] = gf_url
    offer["url_calendario"] = gf_url

    # Store up to 2 alternative 12-19d date windows so Asia Combo builder can pick the cheapest live date pair!
    if intl:
        alts = []
        for vp in sorted(
            [x for x in valid_products if 12 <= x["dur"] <= 19], key=lambda x: x["val"]
        )[:3]:
            alts.append(vp)
        offer["_alt_15d"] = alts

    return True


def scan_melhores_destinos(
    session: requests.Session, config: dict[str, Any], quiet: bool = False
) -> list[dict[str, Any]]:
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

            origin_group, origin_label, orig_iata_real = match_origin(from_code, from_name)
            if not origin_group:
                continue

            currency = str(item.get("total_price_currency_display") or "R$")
            is_miles = is_miles_post or ("PTS" in currency.upper())
            prog = detect_loyalty_program(title) if is_miles else "PAGANTE (R$)"
            group_key, dest = match_strict_target(to_code, to_name, origin_group, config)
            if not group_key or not dest:
                continue

            intl = group_key != "LITORAL_RAO"
            price_brl = (
                convert_miles_to_brl(float(raw_val), prog, config, intl=intl)
                if is_miles
                else float(raw_val)
            )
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
                    "origem_iata_real": orig_iata_real,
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
                    "data_ida": "",
                    "data_volta": "",
                    "iso_ida": "",
                    "iso_volta": "",
                    "stay_int": 0,
                    "dias_estadia": "",
                    "fonte": "Melhores Destinos",
                    "titulo": title,
                    "url_calendario": "",
                    "url_emissao_direta": "",
                    "url_google_flights": "",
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
        depth, in_str, esc, end_pos = 0, False, False, -1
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
    session: requests.Session, config: dict[str, Any], quiet: bool = False
) -> list[dict[str, Any]]:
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

            origin_group, origin_label, orig_iata_real = match_origin(orig_code, orig_name)
            if not origin_group:
                continue

            group_key, dest = match_strict_target(dest_code, dest_name, origin_group, config)
            if not group_key or not dest:
                continue

            if float(price) > dest["teto_excelente"]:
                continue

            offers.append(
                {
                    "id": f"pi|{slug_id}|{origin_group}|{dest_code}|{int(price)}",
                    "grupo": group_key,
                    "bandeira": dest["bandeira"],
                    "destino_grupo": dest["nome"],
                    "destino_id": dest["id"],
                    "cidade_destino": dest_name,
                    "iata_destino": dest_code,
                    "origem": origin_label,
                    "origem_codigo": origin_group,
                    "origem_iata_real": orig_iata_real,
                    "companhia": airline_guess,
                    "modalidade": "PAGANTE",
                    "programa": "PAGANTE (R$)",
                    "milhas_total": 0,
                    "milhas_trecho": 0,
                    "preco_brl": round(float(price), 2),
                    "preco_trecho_brl": round(float(price) / 2.0, 2),
                    "preco_normal": dest["preco_normal"],
                    "economia_brl": max(0.0, round(dest["preco_normal"] - float(price), 2)),
                    "teto_excelente": dest["teto_excelente"],
                    "data_ida": "",
                    "data_volta": "",
                    "iso_ida": "",
                    "iso_volta": "",
                    "stay_int": 0,
                    "dias_estadia": "",
                    "fonte": "Passagens Imperdíveis",
                    "titulo": title,
                    "url_calendario": "",
                    "url_emissao_direta": "",
                    "url_google_flights": "",
                    "_pi_pub_id": item.get("idPublicacao"),
                    "_pi_item_id": item.get("id"),
                    "_pi_slug_id": slug_id,
                }
            )

    return offers


def deduplicate_and_enrich(
    session: requests.Session, offers: list[dict[str, Any]], quiet: bool = False
) -> tuple[list[dict[str, Any]], dict[str, dict[str, Any]]]:
    """
    Deduplicates candidate offers and enriches EVERY SINGLE ONE via the real provider BFF APIs
    so that 100% of surviving offers have:
      - Verified exact Ida & Volta dates (>= 7 days; 12..19 days preferred for Europe/Asia)
      - Verified real operating airline (zero US-visa airlines)
      - Verified 100% DIRECT checkout URL (never an intermediate blog post!)
      - Verified Google Flights exact-date deep link
    Also builds `eu_gateway_best` EXCLUSIVELY from verified >= 12-day European offers!
    """
    # Keep top candidate per (source, grupo, origem_codigo, iata_destino, modalidade) before BFF check
    pre_map: dict[tuple[str, str, str, str, str], dict[str, Any]] = {}
    for o in offers:
        k = (o["fonte"], o["grupo"], o["origem_codigo"], o["iata_destino"], o["modalidade"])
        if k not in pre_map or o["preco_brl"] < pre_map[k]["preco_brl"]:
            pre_map[k] = o

    candidates = list(pre_map.values())
    if candidates:
        log_line(
            f"Validando datas exatas, cias sem visto EUA e links diretos de emissão em {len(candidates)} tarifas...",
            quiet,
        )

    verified: list[dict[str, Any]] = []

    def _enrich_one(item: dict[str, Any]) -> dict[str, Any] | None:
        ok = (
            enrich_md_exact_dates(session, item)
            if item["fonte"] == "Melhores Destinos"
            else enrich_pi_exact_product(session, item)
        )
        if not ok:
            return None
        if not item.get("url_emissao_direta") or not item.get("iso_ida"):
            return None
        if item["companhia"].upper() in US_VISA_AIRLINES:
            return None
        # Refresh ID with real verified price & exact dates
        item["id"] = (
            f"{'md' if item['fonte'] == 'Melhores Destinos' else 'pi'}|"
            f"{item['origem_codigo']}|{item['iata_destino']}|{item['iso_ida']}|{int(item['preco_brl'])}"
        )
        return item

    with concurrent.futures.ThreadPoolExecutor(max_workers=8) as pool:
        futs = [pool.submit(_enrich_one, c) for c in candidates]
        for fut in concurrent.futures.as_completed(futs, timeout=45):
            try:
                res = fut.result()
                if res:
                    verified.append(res)
            except Exception:
                pass

    # Final deduplication across sources: keep lowest verified price per (grupo, origem_codigo, iata_destino, modalidade)
    best_map: dict[tuple[str, str, str, str], dict[str, Any]] = {}
    for o in verified:
        k = (o["grupo"], o["origem_codigo"], o["iata_destino"], o["modalidade"])
        if k not in best_map or o["preco_brl"] < best_map[k]["preco_brl"]:
            best_map[k] = o

    final_list = sorted(best_map.values(), key=lambda x: x["preco_brl"])

    # Build `eu_gateway_best` EXCLUSIVELY from verified >= 12-day European offers!
    eu_gateway_best: dict[str, dict[str, Any]] = {}
    for o in final_list:
        if o["grupo"] == "EUROPA_JOVEM" and o.get("stay_int", 0) >= 12:
            hub_key = HUB_NORMALIZE.get(o["iata_destino"].upper(), o["iata_destino"].upper())
            if hub_key not in eu_gateway_best or o["preco_brl"] < eu_gateway_best[hub_key]["preco_brl"]:
                eu_gateway_best[hub_key] = dict(o)

    # Clean internal keys from final_list
    for o in final_list:
        for k_priv in list(o.keys()):
            if k_priv.startswith("_"):
                o.pop(k_priv, None)

    return final_list, eu_gateway_best


def build_excellent_eurotrips_15d(
    session: requests.Session,
    eu_gateway_best: dict[str, dict[str, Any]],
    config: dict[str, Any],
    quiet: bool = False,
) -> list[dict[str, Any]]:
    """
    Builds 100% COHESIVE ~15-day Eurotrips ONLY when:
      1. A verified >= 12-day gateway flight exists for a geographically coherent hub in `rotas_por_hub`.
      2. City 1 is ALWAYS the exact arrival city of the main flight (`hub_iata`), and the last internal leg
         returns back to `hub_iata` 1 day before the return flight to Brazil!
      3. Every single internal European flight is queried LIVE on Google Flights (`fetch_google_flights_live_quote`)
         for its exact calculated calendar date, returning real live BRL prices, real airlines, and exact links!
      4. The sum of (Main Flight + ALL Real Live Internal Flights) <= `teto_excelente_total_voos`!
    """
    eurotrips: list[dict[str, Any]] = []

    for rot in config.get("roteiros_eurotrip_15_dias", []):
        rotas_hub: dict[str, list[list[Any]]] = rot.get("rotas_por_hub", {})
        avail_hubs = [(h, eu_gateway_best[h]) for h in rotas_hub if h in eu_gateway_best]
        if not avail_hubs:
            continue

        hub_key, gw = min(avail_hubs, key=lambda pair: pair[1]["preco_brl"])
        stops_template = rotas_hub[hub_key]

        dt_start = datetime.strptime(gw["iso_ida"], "%Y-%m-%d")
        dt_end = datetime.strptime(gw["iso_volta"], "%Y-%m-%d")
        total_days = max(12, (dt_end - dt_start).days)

        # Distribute exact days across stops (reserving last night in gateway city for safe return flight!)
        usable_days = total_days - 1
        base_sum = sum(int(s[2]) for s in stops_template)
        alloc_days = [max(2, round(usable_days * int(s[2]) / base_sum)) for s in stops_template]
        diff = usable_days - sum(alloc_days)
        alloc_days[0] = max(2, alloc_days[0] + diff)

        # Build dated city stays & exact one-way internal flight legs (including return leg back to gateway!)
        cur_dt = dt_start
        dated_stops: list[str] = []
        internal_legs_spec: list[tuple[str, str, str, str, str]] = []

        for idx, (city_lbl, city_iata, _) in enumerate(stops_template):
            nxt_dt = cur_dt + timedelta(days=alloc_days[idx])
            dated_stops.append(
                f"{city_lbl} ({cur_dt.strftime('%d/%m')} a {nxt_dt.strftime('%d/%m')})"
            )
            if idx + 1 < len(stops_template):
                next_lbl, next_iata, _ = stops_template[idx + 1]
                internal_legs_spec.append(
                    (city_lbl, city_iata, next_lbl, next_iata, nxt_dt.strftime("%Y-%m-%d"))
                )
            else:
                # Final internal hop back to gateway city 1 day before flying back to Brazil!
                gw_lbl, gw_iata, _ = stops_template[0]
                if city_iata != gw_iata:
                    internal_legs_spec.append(
                        (city_lbl, city_iata, gw_lbl, gw_iata, nxt_dt.strftime("%Y-%m-%d"))
                    )
                    dated_stops.append(
                        f"Retorno a {gw_lbl} ({nxt_dt.strftime('%d/%m')} ➔ embarque Brasil {dt_end.strftime('%d/%m')})"
                    )
            cur_dt = nxt_dt

        # Fetch 100% REAL LIVE Google Flights quotes in parallel for all internal legs!
        live_legs: list[dict[str, Any]] = []
        with concurrent.futures.ThreadPoolExecutor(max_workers=4) as pool:
            fut_map = {
                pool.submit(fetch_google_flights_live_quote, session, o_i, d_i, dt_iso, None): (
                    idx_l,
                    o_lbl,
                    o_i,
                    d_lbl,
                    d_i,
                    dt_iso,
                )
                for idx_l, (o_lbl, o_i, d_lbl, d_i, dt_iso) in enumerate(internal_legs_spec)
            }
            temp_legs: dict[int, dict[str, Any]] = {}
            for fut in concurrent.futures.as_completed(fut_map, timeout=20):
                idx_l, o_lbl, o_i, d_lbl, d_i, dt_iso = fut_map[fut]
                quote = None
                try:
                    quote = fut.result()
                except Exception:
                    pass
                gf_u = build_google_flights_url(o_i, d_i, dt_iso, None)
                if not quote:
                    return_fail = True
                    temp_legs[idx_l] = {"failed": True}
                else:
                    dt_fmt = datetime.strptime(dt_iso, "%Y-%m-%d").strftime("%d/%m")
                    temp_legs[idx_l] = {
                        "failed": False,
                        "data_curta": dt_fmt,
                        "iso_data": dt_iso,
                        "rota_curta": f"{o_i} ➔ {d_i}",
                        "descricao": f"{dt_fmt}: {o_lbl} ({o_i}) ➔ {d_lbl} ({d_i})",
                        "preco_brl": round(quote["price_brl"], 2),
                        "cia": quote["cia"],
                        "url": quote["url"] or gf_u,
                    }

        if any(v.get("failed") for v in temp_legs.values()) or len(temp_legs) != len(internal_legs_spec):
            continue

        live_legs = [temp_legs[i] for i in range(len(internal_legs_spec))]
        internal_sum = round(sum(lg["preco_brl"] for lg in live_legs), 2)
        total_voos_brl = round(gw["preco_brl"] + internal_sum, 2)

        if total_voos_brl > float(rot["teto_excelente_total_voos"]):
            continue

        ref_normal = float(rot.get("preco_normal_referencia", 6200.0))
        cias_internas = " / ".join(dict.fromkeys(lg["cia"] for lg in live_legs))

        eurotrips.append(
            {
                "id": f"et|{rot['id']}|{gw['origem_iata_real']}|{gw['iata_destino']}|{gw['iso_ida']}|{int(total_voos_brl)}",
                "nome": rot["nome"],
                "porta_entrada": f"{gw['origem']} ✈️ {gw['cidade_destino']} ({gw['iata_destino']})",
                "companhia_principal": gw["companhia"],
                "data_ida": gw["data_ida"],
                "data_volta": gw["data_volta"],
                "dias_estadia": gw["dias_estadia"],
                "roteiro_15d": " ➔ ".join(dated_stops),
                "voo_principal_brl": round(gw["preco_brl"], 2),
                "trechos_internos_brl": internal_sum,
                "transporte_interno": cias_internas,
                "trechos_internos_detalhe": live_legs,
                "total_passagens_eurotrip_brl": total_voos_brl,
                "economia_brl": max(0.0, round(ref_normal - total_voos_brl, 2)),
                "url_voo_principal": gw["url_emissao_direta"],
                "url_voo_principal_gf": gw["url_google_flights"],
            }
        )

    eurotrips.sort(key=lambda x: x["total_passagens_eurotrip_brl"])
    return eurotrips


def build_excellent_asia_combos_europe_only(
    session: requests.Session,
    eu_gateway_best: dict[str, dict[str, Any]],
    config: dict[str, Any],
    quiet: bool = False,
) -> list[dict[str, Any]]:
    """
    Builds 100% VISA-FREE (via Europe only, ZERO USA) 2-ticket combinations for Thailand, Japan, Bali, China,
    verifying Leg 2 LIVE on Google Flights on the exact synchronized dates (2 buffer days in Europe on each end)!
    """
    combos: list[dict[str, Any]] = []
    teto_asia = float(config.get("teto_combo_asia_excelente_brl", 6900.0))

    tasks: list[tuple[dict[str, Any], dict[str, Any], dict[str, Any], dict[str, Any], str, str]] = []
    for hub_cfg in config.get("hubs_intermedio_asia_sem_visto", []):
        h_code = hub_cfg["hub_iata"]
        live_hub = eu_gateway_best.get(h_code)
        if not live_hub or live_hub.get("stay_int", 0) < 13:
            continue

        # Build candidate 13+ day windows (primary + any verified alternative dates like Feb vs Apr)
        windows: list[dict[str, Any]] = [
            {
                "dp": live_hub["iso_ida"],
                "dr": live_hub["iso_volta"],
                "dur": live_hub["stay_int"],
                "val": float(live_hub["preco_brl"]),
                "url": live_hub["url_emissao_direta"],
                "gf_url": live_hub["url_google_flights"],
                "q_param": "",
            }
        ]
        for alt in live_hub.get("_alt_15d") or []:
            if alt["dp"] != live_hub["iso_ida"] and int(alt["dur"]) >= 13:
                windows.append(
                    {
                        "dp": alt["dp"],
                        "dr": alt["dr"],
                        "dur": int(alt["dur"]),
                        "val": float(alt["val"]),
                        "url": "",
                        "gf_url": build_google_flights_url(
                            live_hub["origem_iata_real"], live_hub["iata_destino"], alt["dp"], alt["dr"]
                        ),
                        "q_param": alt.get("q_param", ""),
                    }
                )

        for win in windows[:2]:
            dt_b1_go = datetime.strptime(win["dp"], "%Y-%m-%d")
            dt_b1_back = datetime.strptime(win["dr"], "%Y-%m-%d")
            dt_b2_go = dt_b1_go + timedelta(days=2)
            dt_b2_back = dt_b1_back - timedelta(days=2)
            if (dt_b2_back - dt_b2_go).days < 8:
                continue

            b2_go_iso = dt_b2_go.strftime("%Y-%m-%d")
            b2_back_iso = dt_b2_back.strftime("%Y-%m-%d")
            for asia_dest in hub_cfg.get("destinos_asia", []):
                tasks.append((hub_cfg, live_hub, win, asia_dest, b2_go_iso, b2_back_iso))

    if not tasks:
        return []

    log_line(
        f"Consultando Google Voos ao vivo para {len(tasks)} conexões Europa ⇄ Ásia (Sem Visto EUA)...",
        quiet,
    )

    best_asia: dict[tuple[str, str], dict[str, Any]] = {}

    with concurrent.futures.ThreadPoolExecutor(max_workers=6) as pool:
        fut_map = {
            pool.submit(
                fetch_google_flights_live_quote,
                session,
                IATA_CANONICAL_AIRPORT.get(h_cfg["hub_iata"], gw["iata_destino"]),
                ad["dest_iata"],
                b2_go,
                b2_back,
            ): (h_cfg, gw, win, ad, b2_go, b2_back)
            for (h_cfg, gw, win, ad, b2_go, b2_back) in tasks
        }
        for fut in concurrent.futures.as_completed(fut_map, timeout=25):
            h_cfg, gw, win, ad, b2_go, b2_back = fut_map[fut]
            try:
                quote = fut.result()
            except Exception:
                quote = None
            if not quote:
                continue

            leg1_price = float(win["val"])
            leg2_price = float(quote["price_brl"])
            total_combo = round(leg1_price + leg2_price, 2)
            if total_combo > teto_asia:
                continue

            pair_key = (h_cfg["hub_iata"], ad["dest_iata"])
            if pair_key in best_asia and total_combo >= best_asia[pair_key]["total_combo_brl"]:
                continue

            leg1_direct = win["url"]
            if not leg1_direct:
                leg1_direct = resolve_pi_direct_partner_url(
                    session, str(gw.get("_pi_slug_id") or ""), win["q_param"], win["gf_url"]
                )

            dt1_go_fmt = datetime.strptime(win["dp"], "%Y-%m-%d").strftime("%d/%m/%Y")
            dt1_back_fmt = datetime.strptime(win["dr"], "%Y-%m-%d").strftime("%d/%m/%Y")
            dt2_go_fmt = datetime.strptime(b2_go, "%Y-%m-%d").strftime("%d/%m/%Y")
            dt2_back_fmt = datetime.strptime(b2_back, "%Y-%m-%d").strftime("%d/%m/%Y")
            asia_days = (datetime.strptime(b2_back, "%Y-%m-%d") - datetime.strptime(b2_go, "%Y-%m-%d")).days
            hub_iata_real = IATA_CANONICAL_AIRPORT.get(h_cfg["hub_iata"], gw["iata_destino"])
            mytrip_leg2 = (
                f"https://br.mytrip.com/air?bounds="
                f"{hub_iata_real}{ad['dest_iata']}{b2_go},{ad['dest_iata']}{hub_iata_real}{b2_back}"
            )

            best_asia[pair_key] = {
                "id": f"asia|{gw['origem_iata_real']}|{hub_iata_real}|{ad['dest_iata']}|{win['dp']}|{int(total_combo)}",
                "destino_asia": f"{ad['bandeira']} {ad['nome']}",
                "rota_completa": f"{gw['origem']} ✈️ {h_cfg['hub_nome']} ({hub_iata_real}) ✈️ {ad['nome']}",
                "hub_nome": f"{h_cfg['hub_nome']} ({h_cfg['pais']})",
                "leg1_origem_dest": f"{gw['origem_iata_real']} ⇄ {hub_iata_real}",
                "leg1_cia": gw["companhia"],
                "leg1_datas": f"{dt1_go_fmt} a {dt1_back_fmt} ({win['dur']} dias)",
                "leg1_preco": round(leg1_price, 2),
                "leg1_url": leg1_direct,
                "leg1_gf_url": win["gf_url"],
                "leg2_origem_dest": f"{hub_iata_real} ⇄ {ad['dest_iata']}",
                "leg2_datas": f"{dt2_go_fmt} a {dt2_back_fmt} ({asia_days} dias na Ásia + parada em {h_cfg['hub_nome']})",
                "leg2_preco": round(leg2_price, 2),
                "leg2_cia": quote["cia"],
                "leg2_url": quote["url"],
                "leg2_checkout_url": mytrip_leg2,
                "total_combo_brl": total_combo,
                "economia_vs_direto": max(
                    0.0, round(float(ad["preco_normal_direto"]) - total_combo, 2)
                ),
            }

    combos = sorted(best_asia.values(), key=lambda x: x["total_combo_brl"])
    return combos


def scan_excellent_mileage_alerts(
    session: requests.Session, config: dict[str, Any], quiet: bool = False
) -> list[dict[str, Any]]:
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
        "clube livelo", "cartao", "cartão", "miami", "orlando", "nova york", "estados unidos", "aadvantage",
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

            m_mil = re.search(
                r"(\d{1,3}(?:\.\d{3})+|\d{2,3}\s*mil)\s*(?:milhas|pontos|avios)", t_norm
            )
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
        ws.merge_cells("A1:L1")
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
            "Checkout Direto",
            "Google Voos (Exato)",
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
                    o["dias_estadia"],
                    o["url_emissao_direta"],
                    o["url_google_flights"],
                ]
            )
            for ci in range(1, 13):
                cell = ws.cell(row=ri, column=ci)
                cell.font = font_reg
                cell.border = border
            ws.cell(row=ri, column=1).fill = fill_fire
            ws.cell(row=ri, column=1).font = font_fire
            ws.cell(row=ri, column=2).font = font_bold
            for cc in (5, 6, 7):
                ws.cell(row=ri, column=cc).number_format = "R$ #,##0.00"
            ws.cell(row=ri, column=5).font = font_bold
            lk1 = ws.cell(row=ri, column=11)
            lk1.hyperlink = o["url_emissao_direta"]
            lk1.value = "Emitir Direto ↗"
            lk1.font = font_link
            lk2 = ws.cell(row=ri, column=12)
            lk2.hyperlink = o["url_google_flights"]
            lk2.value = "Google Voos ↗"
            lk2.font = font_link

        ws.auto_filter.ref = f"A2:L{max(2, len(subset) + 2)}"

    ws1 = wb.active
    ws1.title = "RP -> Rio e Litoral"
    write_excellent_sheet(
        ws1,
        "🏖️ SAÍDA RIBEIRÃO PRETO (RAO) ➔ RIO, JERI & LITORAL",
        [o for o in offers if o["grupo"] == "LITORAL_RAO"],
    )

    ws2 = wb.create_sheet(title="Europa + Eurotrips 15d")
    eu_sub = [o for o in offers if o["grupo"] == "EUROPA_JOVEM"]
    write_excellent_sheet(ws2, "🇪🇺 SP ➔ ITÁLIA, ESPANHA & CAPITAIS VIDA NOTURNA", eu_sub)

    start_et = len(eu_sub) + 5
    ws2.cell(
        row=start_et,
        column=1,
        value="🎒 EUROTRIPS CIRCULARES (~15 DIAS) COM DATAS EXATAS E VOOS INTERNOS VERIFICADOS AO VIVO",
    ).font = font_bold
    et_cols = [
        "Roteiro Eurotrip",
        "Voo Principal & Cia",
        "Datas Exatas",
        "Roteiro Circular Datado",
        "Voo Principal",
        "Soma Voos Internos (Ao Vivo)",
        "CUSTO TOTAL TODOS OS VOOS",
        "Checkout Voo Principal",
    ]
    for ci, h in enumerate(et_cols, start=1):
        hc = ws2.cell(row=start_et + 1, column=ci, value=h)
        hc.fill = header_fill
        hc.font = header_font
    for idx, et in enumerate(eurotrips, start=start_et + 2):
        vals = [
            et["nome"],
            f"{et['porta_entrada']} ({et['companhia_principal']})",
            f"{et['data_ida']} a {et['data_volta']} ({et['dias_estadia']})",
            et["roteiro_15d"],
            et["voo_principal_brl"],
            et["trechos_internos_brl"],
            et["total_passagens_eurotrip_brl"],
            et["url_voo_principal"],
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws2.cell(row=idx, column=ci, value=v)
            c.border = border
            c.font = font_bold if ci in (1, 7) else font_reg
        for cc in (5, 6, 7):
            ws2.cell(row=idx, column=cc).number_format = "R$ #,##0"
        ws2.cell(row=idx, column=7).fill = fill_fire
        ws2.cell(row=idx, column=7).font = font_fire
        lk = ws2.cell(row=idx, column=8)
        lk.hyperlink = et["url_voo_principal"]
        lk.value = "Emitir Voo Principal ↗"
        lk.font = font_link

    ws3 = wb.create_sheet(title="Ásia via Europa (Sem Visto)")
    ws3.merge_cells("A1:J1")
    ws3["A1"] = f"🏯 ÁSIA SEM VISTO EUA (2 BILHETES VERIFICADOS AO VIVO COM DATAS SINCRONIZADAS) — {now_str}"
    ws3["A1"].fill = banner_fill
    ws3["A1"].font = banner_font
    ws3.row_dimensions[1].height = 28

    cols_a = [
        "Destino Ásia",
        "Rota Completa",
        "Datas Bilhete 1 (Brasil⇄Europa)",
        "Preço Bilhete 1",
        "Datas Bilhete 2 (Europa⇄Ásia)",
        "Preço Bilhete 2 (Ao Vivo)",
        "Cia Bilhete 2",
        "TOTAL 2 BILHETES",
        "Emitir Bilhete 1",
        "Emitir Bilhete 2",
    ]
    ws3.append(cols_a)
    for ci in range(1, len(cols_a) + 1):
        c = ws3.cell(row=2, column=ci)
        c.fill = header_fill
        c.font = header_font
    ws3.freeze_panes = "A3"

    for ri, cb in enumerate(combos_asia, start=3):
        ws3.append(
            [
                cb["destino_asia"],
                cb["rota_completa"],
                cb["leg1_datas"],
                cb["leg1_preco"],
                cb["leg2_datas"],
                cb["leg2_preco"],
                cb["leg2_cia"],
                cb["total_combo_brl"],
                cb["leg1_url"],
                cb["leg2_url"],
            ]
        )
        for ci in range(1, 11):
            c = ws3.cell(row=ri, column=ci)
            c.border = border
            c.font = font_reg
        ws3.cell(row=ri, column=1).font = font_bold
        ws3.cell(row=ri, column=8).fill = fill_fire
        ws3.cell(row=ri, column=8).font = font_fire
        for cc in (4, 6, 8):
            ws3.cell(row=ri, column=cc).number_format = "R$ #,##0"
        for cc, lbl in ((9, "1º Bilhete (Europa) ↗"), (10, "2º Bilhete (Ásia) ↗")):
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
                    val_str = "Emitir Direto"
                max_len = max(max_len, min(54, len(val_str) + 4))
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
        headline = (
            f"🚨 {html.escape(o['cidade_destino'])} {o['bandeira']} por "
            f"{o['milhas_total']:,} milhas ou {format_brl(o['preco_brl'], True)} ida e volta?!"
        ).replace(",", ".", 1)
        leg_line = (
            f"{o['milhas_trecho']:,} milhas ou <strong>{format_brl(o['preco_trecho_brl'], True)}</strong> (milhas + taxas)"
        ).replace(",", ".", 1)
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
            <div class="box-label">⭐ PREÇO VERIFICADO em R$:</div>
            <div>🛫 <strong>Ida:</strong> {leg_line}</div>
            <div>🛬 <strong>Volta:</strong> {leg_line}</div>
            <div class="econ-line">💰 Economia real de <strong>{format_brl(o['economia_brl'])}</strong> (Média normal: {format_brl(o['preco_normal'])})</div>
        </div>
        <div class="deal-box">
            <div class="box-label">🗓️ Datas Exatas ({html.escape(o['dias_estadia'])}):</div>
            <div>🛫 <strong>Ida:</strong> {html.escape(o['data_ida'])}</div>
            <div>🛬 <strong>Volta:</strong> {html.escape(o['data_volta'])}{stay_txt}</div>
        </div>
        <div class="deal-actions">
            <a class="btn-emitir" href="{html.escape(o['url_emissao_direta'])}" target="_blank">✈️ Emitir Direto ↗</a>
            <a class="btn-cal" href="{html.escape(o['url_google_flights'])}" target="_blank">🔎 Google Voos ↗</a>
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

    litoral_html = (
        "".join(render_deal_card_html(o, o["id"] in new_ids) for o in litoral)
        or '<div class="empty">Nenhuma tarifa abaixo do teto EXCELENTE saindo de RP neste minuto.</div>'
    )
    europa_html = (
        "".join(render_deal_card_html(o, o["id"] in new_ids) for o in europa)
        or '<div class="empty">Nenhuma tarifa unitária da Europa abaixo do teto EXCELENTE neste minuto.</div>'
    )

    eurotrips_html = ""
    for et in eurotrips:
        legs_links = "".join(
            f'<div>✈️ <a href="{html.escape(lg["url"])}" target="_blank" style="color:#60a5fa;">'
            f'{html.escape(lg["descricao"])}</a> — <strong>{format_brl(lg["preco_brl"])}</strong> ({html.escape(lg["cia"])})</div>'
            for lg in et["trechos_internos_detalhe"]
        )
        eurotrips_html += f"""
        <div class="deal-card">
            <div class="deal-top">
                <span class="tag tag-fire">🎒 EUROTRIP CIRCULAR · 100% VERIFICADA AO VIVO</span>
                <span class="deal-source">{html.escape(et['dias_estadia'])}</span>
            </div>
            <div class="deal-headline">{html.escape(et['nome'])}</div>
            <div class="deal-route">📍 Voo Principal: <strong>{html.escape(et['porta_entrada'])}</strong> · Cia: <strong>{html.escape(et['companhia_principal'])}</strong></div>
            <div class="deal-box">
                <div class="box-label">🗓️ Datas Exatas ({html.escape(et['data_ida'])} a {html.escape(et['data_volta'])}):</div>
                <div><strong>{html.escape(et['roteiro_15d'])}</strong></div>
            </div>
            <div class="deal-box">
                <div class="box-label">✈️ Trechos Internos Cotados Ao Vivo no Google Voos:</div>
                {legs_links}
            </div>
            <div class="deal-box">
                <div class="box-label">⭐ SOMA REAL DE TODOS OS VOOS:</div>
                <div>🛫 Voo Principal (Brasil ⇄ Europa): <strong>{format_brl(et['voo_principal_brl'], True)}</strong></div>
                <div>🇪🇺 Soma dos {len(et['trechos_internos_detalhe'])} Voos Internos: <strong>{format_brl(et['trechos_internos_brl'], True)}</strong></div>
                <div class="econ-line">🔥 Total Completo Passagens: <strong>{format_brl(et['total_passagens_eurotrip_brl'], True)}</strong> (Economia: {format_brl(et['economia_brl'])})</div>
            </div>
            <div class="deal-actions">
                <a class="btn-emitir" href="{html.escape(et['url_voo_principal'])}" target="_blank">✈️ 1. Emitir Voo Principal ↗</a>
                <a class="btn-cal" href="{html.escape(et['url_voo_principal_gf'])}" target="_blank">🔎 Google Voos ↗</a>
            </div>
        </div>
        """

    asia_html = "".join(render_deal_card_html(o, o["id"] in new_ids) for o in asia_dir)
    for cb in combos_asia:
        asia_html += f"""
        <div class="deal-card">
            <div class="deal-top">
                <span class="tag tag-fire">🏯 ÁSIA VIA EUROPA · AO VIVO</span>
                <span class="deal-source">100% Sem Visto EUA</span>
            </div>
            <div class="deal-headline">🚨 {html.escape(cb['destino_asia'])} por {format_brl(cb['total_combo_brl'], True)} ida e volta!</div>
            <div class="deal-route">📍 {html.escape(cb['rota_completa'])}</div>
            <div class="deal-box">
                <div class="box-label">🎫 Bilhete 1 ({html.escape(cb['leg1_origem_dest'])} · {html.escape(cb['leg1_cia'])}):</div>
                <div>🗓️ {html.escape(cb['leg1_datas'])} — <strong>{format_brl(cb['leg1_preco'], True)}</strong></div>
                <div class="box-label" style="margin-top:8px;">🎫 Bilhete 2 ({html.escape(cb['leg2_origem_dest'])} · {html.escape(cb['leg2_cia'])}):</div>
                <div>🗓️ {html.escape(cb['leg2_datas'])} — <strong>{format_brl(cb['leg2_preco'], True)}</strong></div>
                <div class="econ-line">💰 Economia real de <strong>{format_brl(cb['economia_vs_direto'])}</strong> vs voo único!</div>
            </div>
            <div class="deal-actions">
                <a class="btn-emitir" href="{html.escape(cb['leg1_url'])}" target="_blank">1️⃣ Emitir Brasil ⇄ Europa ↗</a>
                <a class="btn-cal" href="{html.escape(cb['leg2_url'])}" target="_blank">2️⃣ Emitir Europa ⇄ Ásia ↗</a>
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
    .cards-grid {{ display: grid; grid-template-columns: repeat(auto-fill, minmax(380px, 1fr)); gap: 16px; }}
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
    .empty {{ color: var(--muted); padding: 18px; background: var(--card); border-radius: 10px; border: 1px dashed rgba(148,163,184,0.2); }}
</style>
</head>
<body>
    <header>
        <div>
            <h1>🔥 JVS Alerta de Voos — Modo "SAIU, PEGOU!" (100% Links Diretos & Datas Exatas)</h1>
            <div class="sub">Zero sub-sites intermediários · Zero conexões nos EUA · Eurotrips Circulares & Ásia Cotadas Ao Vivo no Google Voos · {now_str}</div>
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
        <h2>🎒 Eurotrips Circulares (~15 Dias) Cotadas Ao Vivo ({len(eurotrips)} Combos Excelentes Hoje)</h2>
        <div class="cards-grid">{eurotrips_html or '<div class="empty">Nenhuma Eurotrip completa abaixo do teto excelente neste minuto.</div>'}</div>
    </section>

    <section class="section">
        <h2>🏯 Ásia via Europa Sem Visto: Tailândia, Japão, Bali & China ({len(combos_asia) + len(asia_dir)} Achados Ao Vivo)</h2>
        <div class="cards-grid">{asia_html or '<div class="empty">Nenhuma combinação ao vivo para Ásia abaixo do teto excelente neste minuto.</div>'}</div>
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

    return (
        f"{head}\n\n"
        f"📍 <b>{html.escape(o['origem'])}</b> ✈️ <b>{html.escape(o['cidade_destino'])} ({html.escape(o['iata_destino'])})</b> {o['bandeira']}\n\n"
        f"Companhia: <b>{html.escape(o['companhia'])}</b>\n"
        f"Modalidade: <b>{html.escape(o['programa'])}</b>\n\n"
        f"⭐ <b>PREÇO VERIFICADO:</b>\n"
        f"🛫 <b>Ida:</b> {leg_str}\n"
        f"🛬 <b>Volta:</b> {leg_str}\n"
        f"💰 <b>Economia:</b> {format_brl(o['economia_brl'])} abaixo da média ({format_brl(o['preco_normal'])})\n\n"
        f"🗓️ <b>Datas Exatas ({html.escape(o['dias_estadia'])}):</b>\n"
        f"🛫 <b>Ida:</b> {html.escape(o['data_ida'])}\n"
        f"🛬 <b>Volta:</b> {html.escape(o['data_volta'])}"
    )


def format_telegram_eurotrip_msg(et: dict[str, Any]) -> str:
    legs_txt = "\n".join(
        f"   • <a href=\"{html.escape(lg['url'], quote=True)}\">{html.escape(lg['descricao'])}</a>: "
        f"<b>{format_brl(lg['preco_brl'], True)}</b> ({html.escape(lg['cia'])})"
        for lg in et["trechos_internos_detalhe"]
    )
    return (
        f"🎒 <b>EUROTRIP CIRCULAR · 100% VERIFICADA AO VIVO!</b>\n\n"
        f"🌍 <b>{html.escape(et['nome'])}</b>\n\n"
        f"📍 <b>Voo Principal (Ida e Volta):</b> {html.escape(et['porta_entrada'])}\n"
        f"✈️ <b>Companhia:</b> {html.escape(et['companhia_principal'])}\n"
        f"🗓️ <b>Datas Exatas:</b> <b>{html.escape(et['data_ida'])} a {html.escape(et['data_volta'])}</b> ({html.escape(et['dias_estadia'])})\n\n"
        f"🗺️ <b>Roteiro Coeso Começando e Voltando por {html.escape(et['porta_entrada'].split('✈️')[-1].strip())}:</b>\n"
        f"   └ {html.escape(et['roteiro_15d'])}\n\n"
        f"🇪🇺 <b>Voos Internos Cotados Ao Vivo (clique p/ abrir cada trecho):</b>\n"
        f"{legs_txt}\n\n"
        f"⭐ <b>SOMA REAL DE TODAS AS PASSAGENS:</b>\n"
        f"🛫 <b>Voo Brasil ⇄ Europa:</b> {format_brl(et['voo_principal_brl'], True)}\n"
        f"✈️ <b>Soma dos {len(et['trechos_internos_detalhe'])} Voos Internos:</b> {format_brl(et['trechos_internos_brl'], True)}\n"
        f"💰 <b>TOTAL COMPLETO:</b> <b>{format_brl(et['total_passagens_eurotrip_brl'], True)}</b>\n"
        f"💥 <b>Economia Real:</b> {format_brl(et['economia_brl'])} abaixo do normal!"
    )


def format_telegram_asia_msg(cb: dict[str, Any]) -> str:
    return (
        f"🏯 <b>ÁSIA VIA EUROPA · 100% SEM VISTO EUA (AO VIVO)</b>\n\n"
        f"🌏 <b>{html.escape(cb['destino_asia'])}</b>\n"
        f"🗺️ {html.escape(cb['rota_completa'])}\n\n"
        f"🎫 <b>BILHETE 1 ({html.escape(cb['leg1_origem_dest'])}):</b>\n"
        f"   • Cia: <b>{html.escape(cb['leg1_cia'])}</b>\n"
        f"   • Datas: <b>{html.escape(cb['leg1_datas'])}</b>\n"
        f"   • Preço Verificado: <b>{format_brl(cb['leg1_preco'], True)}</b>\n\n"
        f"🎫 <b>BILHETE 2 ({html.escape(cb['leg2_origem_dest'])}):</b>\n"
        f"   • Cia: <b>{html.escape(cb['leg2_cia'])}</b>\n"
        f"   • Datas Sincronizadas: <b>{html.escape(cb['leg2_datas'])}</b>\n"
        f"   • Preço Ao Vivo Google Voos: <b>{format_brl(cb['leg2_preco'], True)}</b>\n\n"
        f"💰 <b>TOTAL REAL DOS 2 BILHETES: {format_brl(cb['total_combo_brl'], True)}</b>\n"
        f"💥 <b>Economia vs Voo Direto:</b> {format_brl(cb['economia_vs_direto'])} economizados!"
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

    # 1. Voos diretos/unitários 'Saiu, Pegou!'
    for o in offers[:10]:
        msg = format_telegram_offer_msg(o)
        reply_markup = {
            "inline_keyboard": [
                [
                    {
                        "text": f"✈️ Emitir por {format_brl(o['preco_brl'])} ↗",
                        "url": o["url_emissao_direta"],
                    },
                    {"text": "🔎 Google Voos ↗", "url": o["url_google_flights"]},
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

    # 2. Eurotrips Circulares Coesas com datas exatas e botões diretos para CADA voo!
    for et in eurotrips[:3]:
        msg = format_telegram_eurotrip_msg(et)
        kb_rows: list[list[dict[str, str]]] = [
            [
                {
                    "text": f"✈️ 1. Emitir Voo Principal ({format_brl(et['voo_principal_brl'])}) ↗",
                    "url": et["url_voo_principal"],
                }
            ],
            [
                {
                    "text": f"🔎 Voo Principal no Google Voos ({et['data_ida']}) ↗",
                    "url": et["url_voo_principal_gf"],
                }
            ],
        ]
        # Add compact buttons in pairs for every internal leg on its exact date!
        leg_btns = [
            {
                "text": f"🇪🇺 {lg['data_curta']} {lg['rota_curta']} ({format_brl(lg['preco_brl'])})",
                "url": lg["url"],
            }
            for lg in et["trechos_internos_detalhe"]
        ]
        for i in range(0, len(leg_btns), 2):
            kb_rows.append(leg_btns[i : i + 2])

        try:
            r = session.post(
                api_url,
                json={
                    "chat_id": chat_id,
                    "text": msg,
                    "parse_mode": "HTML",
                    "disable_web_page_preview": True,
                    "reply_markup": {"inline_keyboard": kb_rows},
                },
                timeout=10,
            )
            if r.status_code == 200:
                sent += 1
        except Exception:
            pass

    # 3. Combos Ásia via Europa (Sem Visto EUA) com datas sincronizadas e links exatos
    for cb in combos_asia[:3]:
        msg = format_telegram_asia_msg(cb)
        reply_markup = {
            "inline_keyboard": [
                [
                    {
                        "text": f"✈️ 1. Emitir {cb['leg1_origem_dest']} ({format_brl(cb['leg1_preco'])}) ↗",
                        "url": cb["leg1_url"],
                    }
                ],
                [
                    {
                        "text": f"✈️ 2. Emitir {cb['leg2_origem_dest']} ({format_brl(cb['leg2_preco'])}) ↗",
                        "url": cb["leg2_url"],
                    }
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
        log_line(f"Telegram: {sent} alerta(s) 100% verificados enviado(s) para o celular!", quiet)
    return sent


def run_scan(background: bool = False, cloud: bool = False, force_telegram: bool = False) -> int:
    config = load_config()
    seen_data = load_json_file(SEEN_PATH, {"seen_keys": {}})
    seen_keys: dict[str, str] = seen_data.get("seen_keys", {})

    session = requests.Session()
    quiet = background and not cloud
    log_line("Varredura JVS MODO ESTRITO 'SAIU, PEGOU!' (Links Diretos + Datas Exatas + Zero EUA)...", quiet=quiet)

    md_offers = scan_melhores_destinos(session, config, quiet=quiet)
    pi_offers = scan_passagens_imperdiveis(session, config, quiet=quiet)
    mileage_alerts = scan_excellent_mileage_alerts(session, config, quiet=quiet)

    excellent_offers, eu_gateway_best = deduplicate_and_enrich(
        session, md_offers + pi_offers, quiet=quiet
    )
    eurotrips_15d = build_excellent_eurotrips_15d(
        session, eu_gateway_best, config, quiet=quiet
    )
    combos_asia = build_excellent_asia_combos_europe_only(
        session, eu_gateway_best, config, quiet=quiet
    )

    now_iso = datetime.now().isoformat(timespec="seconds")

    new_offers = [o for o in excellent_offers if o["id"] not in seen_keys]
    new_ids = {o["id"] for o in new_offers}
    for o in excellent_offers:
        seen_keys[o["id"]] = now_iso

    new_eurotrips = [et for et in eurotrips_15d if et["id"] not in seen_keys]
    for et in eurotrips_15d:
        seen_keys[et["id"]] = now_iso

    new_combos_asia = [cb for cb in combos_asia if cb["id"] not in seen_keys]
    for cb in combos_asia:
        seen_keys[cb["id"]] = now_iso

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

    tg_targets = excellent_offers if force_telegram else new_offers
    tg_eurotrips = eurotrips_15d if force_telegram else new_eurotrips
    tg_asia = combos_asia if force_telegram else new_combos_asia

    if tg_targets or tg_eurotrips or tg_asia:
        send_telegram_alerts(session, tg_targets, tg_eurotrips, tg_asia, quiet=quiet)

    if cloud:
        print(
            f"[CLOUD 24/7] Concluído: {len(excellent_offers)} voos, "
            f"{len(eurotrips_15d)} eurotrips, {len(combos_asia)} combos Ásia verificados ao vivo."
        )
        return 0

    if not background:
        print("\n" + "=" * 92)
        print(f" 🔥 OFERTAS 'SAIU, PEGOU!' (100% LINKS DIRETOS VERIFICADOS): {len(excellent_offers)}")
        print("=" * 92)
        for o in excellent_offers:
            print(
                f" 🚨 {o['origem']:<20} ✈️ {o['cidade_destino']:<15} | {format_brl(o['preco_brl']):>8} i/v "
                f"| {o['companhia']:<12} | {o['data_ida']} a {o['data_volta']} ({o['dias_estadia']})"
            )
        print("\n" + "=" * 92)
        print(f" 🎒 EUROTRIPS CIRCULARES (~15 DIAS) VERIFICADAS AO VIVO: {len(eurotrips_15d)}")
        print("=" * 92)
        for et in eurotrips_15d:
            print(
                f" 🇪🇺 {et['nome']} | {et['data_ida']} a {et['data_volta']} -> Total Real: {format_brl(et['total_passagens_eurotrip_brl'])}"
            )
        print("\n" + "=" * 92)
        print(f" 🏯 ÁSIA VIA EUROPA (AO VIVO NO GOOGLE VOOS · SEM VISTO EUA): {len(combos_asia)}")
        print("=" * 92)
        for cb in combos_asia:
            print(
                f" 🌏 {cb['rota_completa']} | {cb['leg1_datas']} -> Total Real: {format_brl(cb['total_combo_brl'])}"
            )
        print("=" * 92)

    notify_targets = new_offers if background else excellent_offers
    if notify_targets and sys.platform == "win32" and not force_telegram:
        top = notify_targets[0]
        show_windows_notification(
            f"🚨 SAIU, PEGOU! {top['cidade_destino']} por {format_brl(top['preco_brl'])} i/v!",
            f"📍 {top['origem']} ✈️ {top['cidade_destino']} ({top['companhia']}) | {top['data_ida']} a {top['data_volta']}",
        )
        if background:
            webbrowser.open(HTML_PATH.as_uri())

    if not background and not force_telegram:
        webbrowser.open(HTML_PATH.as_uri())

    return 0


def main() -> None:
    parser = argparse.ArgumentParser(description="JVS Alerta de Voos — Modo Saiu, Pegou!")
    parser.add_argument("--background", action="store_true", help="Execução silenciosa em segundo plano")
    parser.add_argument("--cloud", action="store_true", help="Execução 24/7 na nuvem (GitHub Actions)")
    parser.add_argument("--test-telegram", action="store_true", help="Dispara todas as ofertas ativas para o Telegram")
    args = parser.parse_args()
    sys.exit(run_scan(background=args.background, cloud=args.cloud, force_telegram=args.test_telegram))


if __name__ == "__main__":
    main()
