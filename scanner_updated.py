import os
import re
import json
import csv
import sys
import time
import subprocess
import requests
try:
    from curl_cffi import requests as cffi_requests
except Exception:
    cffi_requests = None
import numpy as np
import pandas as pd
from datetime import datetime, timezone, timedelta

try:
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.chart import LineChart, Reference
except ImportError:
    subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", "openpyxl"])
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

# Автоустановка rapidfuzz для нечеткого сопоставления названий команд
try:
    from rapidfuzz import fuzz
except ImportError:
    subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", "rapidfuzz"])
    from rapidfuzz import fuzz

try:
    from google.colab import drive
    drive.mount('/content/drive')
    IN_COLAB = True
except Exception:
    IN_COLAB = False

# ================= НАСТРОЙКИ ПОЛЬЗОВАТЕЛЯ =================
MAX_BOT_TOKEN = os.environ.get("MAX_BOT_TOKEN", "")
MAX_USER_ID = "4915087"

# Настройки российских букмекеров
ENABLE_FONBET = True
ENABLE_BETCITY = True
ENABLE_MARATHON = True

ENABLE_FOOTBALL = True
ENABLE_BASKETBALL = True
ENABLE_VOLLEYBALL = True  # Включен для сбора статистики (Shadow Test)
ENABLE_TENNIS = True
ENABLE_HOCKEY = True

# Прокси (если в Colab блокируются РФ БК или Pinnacle)
RU_PROXY = os.environ.get("RU_PROXY", "")       # Пример: "http://123.45.67"
PINNACLE_PROXY = "" # Пример: "http://98.76.54"

DAYS_AHEAD = 3
MIN_ODDS = 1.45
START_BANK = 50000
MAX_ODDS = 2.50
SMALL_MAX_ODDS = 2.50    # Верхний порог кэфа для смолмаркетов
MAX_BETS_PER_MATCH = 3   # Максимум лучших (по EV) ставок на один матч

# Настройки для основных рынков (бигмаркеты)
MIN_EV = 0.03
MAX_EV = 0.075
STEAM_MAX_EV = 0.12
TOP6_H2H_MIN_ODDS = 1.70
TOP6_H2H_MAX_ODDS = 2.60
TOP6_H2H_MAX_EV = 0.075
ENABLE_OTHER_SPORTS_SHADOW = True  # Теневой бэктест фор и тоталов (Баскетбол, Хоккей, Теннис) без спама в MAX
KELLY_FRACTION = 0.10
MAX_STAKE_PCT = 1.50
ENABLE_DYNAMIC_TIMING = True
EARLY_HOURS_THRESHOLD = 6.0
MID_HOURS_THRESHOLD = 1.5
EARLY_MIN_EV = 0.045
MID_MIN_EV = 0.035
EARLY_KELLY_MULT = 0.50
MID_KELLY_MULT = 0.75
STEAM_WINDOW_MINS = 45
STEAM_PROB_SHIFT = 0.025

# Модель для бигмаркетов (только прямой девиг Pinnacle)
PINNACLE_WEIGHT = 1.00
DC_WEIGHT = 0.00

# Настройки для смолмаркетов (угловые и жёлтые карточки — без лимитов)
ENABLE_SMALL_MARKETS = True
SMALL_MIN_EV = 0.03
SMALL_KELLY_FRACTION = 0.0

LOG_FILE = "/content/drive/MyDrive/value_bets_ru_log.csv" if IN_COLAB else "value_bets_ru_log.csv"
DAILY_SUMMARY_HOUR_MSK = 21  # Час (МСК), начиная с которого отправляется суточный отчёт в MAX
NOTIFY_NEW_RU_EVENTS = False   # Присылать в MAX список свежедобавленных матчей в Фонбет и Бетсити
MSK_TZ = timezone(timedelta(hours=3))


# ================= СПИСОК ЛИГ ДЛЯ СТАТИСТИКИ OPENFOOTBALL =================
LEAGUE_CONFIGS = [
    {"keywords": ["premier league"], "country": "england", "name": "АПЛ", "of_code": "en.1", "rho": -0.11},
    {"keywords": ["championship"], "country": "england", "name": "Чемпионшип", "of_code": "en.2", "rho": -0.12},
    {"keywords": ["league one", "league 1"], "country": "england", "name": "Лига 1 (Англия)", "of_code": "en.3", "rho": -0.12},
    {"keywords": ["la liga"], "country": "spain", "name": "Ла Лига", "of_code": "es.1", "rho": -0.13},
    {"keywords": ["segunda"], "country": "spain", "name": "Сегунда (Испания)", "of_code": "es.2", "rho": -0.13},
    {"keywords": ["bundesliga"], "country": "germany", "name": "Бундеслига", "of_code": "de.1", "rho": -0.08},
    {"keywords": ["2. bundesliga", "bundesliga 2"], "country": "germany", "name": "2-я Бундеслига", "of_code": "de.2", "rho": -0.09},
    {"keywords": ["serie a"], "country": "italy", "name": "Серия А", "of_code": "it.1", "rho": -0.15},
    {"keywords": ["serie b"], "country": "italy", "name": "Серия Б (Италия)", "of_code": "it.2", "rho": -0.14},
    {"keywords": ["ligue 1"], "country": "france", "name": "Лига 1 (Франция)", "of_code": "fr.1", "rho": -0.14},
    {"keywords": ["ligue 2"], "country": "france", "name": "Лига 2 (Франция)", "of_code": "fr.2", "rho": -0.14},
    {"keywords": ["primeira liga"], "country": "portugal", "name": "Примейра-лига", "of_code": "pt.1", "rho": -0.12},
    {"keywords": ["eredivisie"], "country": "netherlands", "name": "Эредивизи", "of_code": "nl.1", "rho": -0.10},
    {"keywords": ["pro league", "first division a"], "country": "belgium", "name": "Про-лига (Бельгия)", "of_code": "be.1", "rho": -0.11},
    {"keywords": ["premiership"], "country": "scotland", "name": "Премьершип (Шотландия)", "of_code": "sco.1", "rho": -0.11},
    {"keywords": ["bundesliga"], "country": "austria", "name": "Бундеслига (Австрия)", "of_code": "at.1", "rho": -0.10},
    {"keywords": ["super league"], "country": "switzerland", "name": "Суперлига (Швейцария)", "of_code": "ch.1", "rho": -0.10},
]
TOP6_PINNACLE_LEAGUES = [
    ("england", ("premier league",)),
    ("england", ("championship",)),
    ("england", ("league one", "league 1")),
    ("england", ("league two", "league 2")),
    ("spain", ("segunda", "laliga 2", "la liga 2")),
    ("italy", ("serie b",)),
]


TOP_WHITELIST_LEAGUES = [
    ("england", ("premier league", "championship")),
    ("spain", ("la liga", "laliga", "segunda", "laliga 2", "la liga 2")),
    ("germany", ("bundesliga", "2. bundesliga", "bundesliga 2")),
    ("italy", ("serie a", "serie b")),
    ("france", ("ligue 1", "ligue 2")),
    ("netherlands", ("eredivisie",)),
    ("portugal", ("primeira liga", "liga portugal")),
    ("belgium", ("pro league", "jupiler")),
    ("turkey", ("super lig", "süper lig")),
    ("uefa", ("champions league", "europa league", "conference league")),
]

BAD_LEAGUE_WORDS = (
    "women", "u21", "u23", "u20", "u19", "u18", "cup", "trophy",
    "play-off", "playoff", "reserve", "friendly", "supercup",
    "rfef", "federacion", "tercera", "primera rfef",
    "north", "south", "isthmian", "northern", "southern", "national", "regional"
)

def is_top6_value_league(country_name, league_name):
    c_low = str(country_name).lower()
    l_low = str(league_name).lower()
    full = f"{c_low} {l_low}"
    if any(bad in full for bad in BAD_LEAGUE_WORDS):
        return False
    return any(c in full and any(kw in l_low for kw in kws) for c, kws in TOP_WHITELIST_LEAGUES)


def get_ru_proxies():
    if RU_PROXY and RU_PROXY.strip():
        return {"http": RU_PROXY.strip(), "https": RU_PROXY.strip()}
    return None

def get_max_proxies():
    if RU_PROXY and RU_PROXY.strip():
        return {"http": RU_PROXY.strip(), "https": RU_PROXY.strip()}
    return None


def get_pin_proxies():
    if PINNACLE_PROXY and PINNACLE_PROXY.strip():
        return {"http": PINNACLE_PROXY.strip(), "https": PINNACLE_PROXY.strip()}
    return None


def transliterate_en_to_ru(text):
    if text in globals().get("TEAM_MAP", {}):
        return TEAM_MAP[text]
    s = text.lower()
    replacements = [
        ("united", "юнайтед"), ("city", "сити"), ("town", "таун"),
        ("rovers", "роверс"), ("wanderers", "уондерерс"), ("athletic", "атлетик"),
        ("albion", "альбион"), ("county", "каунти"), ("argyle", "аргайл"),
        ("wednesday", "уэнсдей"), ("forest", "форест"), ("palace", "пэлас"),
        ("hotspur", "хотспур"), ("sporting", "спортинг"), ("real", "реал"),
        ("deportivo", "депортиво"), ("racing", "расинг"), ("saint", "сент"),
        ("sh", "ш"), ("ch", "ч"), ("th", "т"), ("ph", "ф"), ("zh", "ж"),
        ("oo", "у"), ("ee", "и"), ("ea", "и"), ("ou", "ау"), ("ow", "оу"),
        ("ck", "к"), ("qu", "кв"), ("a", "а"), ("b", "б"), ("c", "к"),
        ("d", "д"), ("e", "е"), ("f", "ф"), ("g", "г"), ("h", "х"),
        ("i", "и"), ("j", "дж"), ("k", "к"), ("l", "л"), ("m", "м"),
        ("n", "н"), ("o", "о"), ("p", "п"), ("q", "к"), ("r", "р"),
        ("s", "с"), ("t", "т"), ("u", "у"), ("v", "в"), ("w", "в"),
        ("x", "кс"), ("y", "и"), ("z", "з")
    ]
    for en, ru in replacements:
        s = s.replace(en, ru)
    return s.strip()


def is_womens_team(name):
    s = f" {name.lower()} "
    markers = ("(w)", "(ж)", "(жен)", " women", " ladies", " femminile", " femenil", " feminino", " frau", " ж ")
    return any(m in s for m in markers)


def is_youth_or_reserve(name):
    s = f" {name.lower()} "
    markers = (
        "(19)", "(20)", "(21)", "(23)", " u19", " u20", " u21", " u23",
        " youth", " мол)", " (мол", " резерв", " reserve",
        " ii ", " b ", " 2 ", "-2 ", " империаль", " imperial", " castilla", " кастилья"
    )
    return any(m in s for m in markers)


def is_cyber_or_youth(name):
    s = f" {str(name).lower()} "
    markers = (
        "кибер", "cyber", "esport", "e-sport", "e-football", "efootball", "ebasketball",
        "ehockey", "etennis", "evolleyball", "fifa", "nba 2k", "nhl 2", "2k", "ea sports",
        "srl", "simulated", "virtual", "виртуал", "liga pro", "лига про",
        "3x3", "4x4", "2x2", "u21", "u20", "u19", "u18", "(мол)", "(рез)", "reserves", "youth"
    )
    return any(m in s for m in markers)

def clean_team_name(name):
    s = name.lower()
    for w_mark in ("(w)", "(ж)", "(жен)", "women", "ladies", "femminile", "femenil", "feminino", "frauen"):
        s = s.replace(w_mark, " ")
    for prefix in [
        "угловые ", "жк ", "желтые карточки ", "жёлтые карточки ",
        "фк ", "бк ", "вк ", "fc ", "cf ", "ac ", "sc ", "afc ", "1. fc ", "1. fsv ",
        "vfl ", "vfb ", "tsg ", "rb ", "as ", "ss ", "us ", "rc ",
        "kk ", "bc ", "cb ", "bk ", "sk ", "ok ", "vk ", "cs ", "cd ", "ca ", "ud ", "sd "
    ]:
        if s.startswith(prefix):
            s = s[len(prefix):]
    for suffix in [" fc", " cf", " afc", " sc", " ac", " united", " city", "(corners)", "(bookings)", "(cards)"]:
        if s.endswith(suffix) and len(s) > len(suffix) + 3:
            s = s[:-len(suffix)]
    s = re.sub(r"\(.*?\)", "", s)
    s = re.sub(r"[^а-яёa-z0-9\s\-]", "", s)
    return " ".join(s.split())


# ================= ПРЯМОЙ ПАРСЕР PINNACLE (ARCADIA GUEST API) =================
def american_to_decimal(price):
    if price is None:
        return None
    p = float(price)
    if p > 0:
        return round(1.0 + (p / 100.0), 4)
    elif p < 0:
        return round(1.0 + (100.0 / abs(p)), 4)
    return None


def fetch_pinnacle_football():
    """Загружает все футбольные события и рынки (включая BTTS, ИТ, угловые и ЖК) напрямую из Pinnacle."""
    print("📡 Загружаю линию напрямую из Pinnacle (Arcadia API)...")
    proto = "https" + ":" + "//"
    pin_web = proto + ".".join(["www", "pinnacle", "com"])
    base_url = proto + ".".join(["guest", "api", "arcadia", "pinnacle", "com"]) + "/0.1"

    api_key = "CmX23VwsAtUnHs4X7W" + "Z7" + "24" + "34" + "93" + "32" + "92" + "41"
    try:
        r_cfg = requests.get(f"{pin_web}/config/app.json", headers={"User-Agent": "Mozilla/5.0"}, proxies=get_pin_proxies(), timeout=10)
        if r_cfg.status_code == 200:
            found_key = r_cfg.json().get("api", {}).get("haywire", {}).get("apiKey")
            if found_key:
                api_key = found_key
    except Exception:
        pass

    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Accept": "application/json",
        "Accept-Encoding": "gzip, deflate, br",
        "X-API-Key": api_key,
        "Origin": pin_web,
        "Referer": f"{pin_web}/"
    }
    headers.update({
        "Accept-Language": "en-US,en;q=0.9",
        "Sec-Fetch-Dest": "empty",
        "Sec-Fetch-Mode": "cors",
        "Sec-Fetch-Site": "same-site",
    })
    sport_ids = []
    if ENABLE_FOOTBALL:
        sport_ids.append((29, "⚽ Футбол"))
    if ENABLE_BASKETBALL:
        sport_ids.append((4, "🏀 Баскетбол"))
    if ENABLE_VOLLEYBALL:
        sport_ids.append((34, "🏐 Волейбол"))
    if ENABLE_TENNIS:
        sport_ids.append((33, "🎾 Теннис"))
    if ENABLE_HOCKEY:
        sport_ids.append((19, "🏒 Хоккей"))

    matchups = []
    markets = []
    sport_by_matchup = {}

    for sp_id, sp_label in sport_ids:
        try:
            r_m = requests.get(
                f"{base_url}/sports/{sp_id}/matchups",
                params={"brandId": "0"},
                headers=headers,
                proxies=get_pin_proxies(),
                timeout=25
            )
            r_p = requests.get(
                f"{base_url}/sports/{sp_id}/markets/straight",
                params={"primaryOnly": "false", "withSpecials": "true"},
                headers=headers,
                proxies=get_pin_proxies(),
                timeout=25
            )
            sp_m = []
            if r_m.status_code == 200:
                sp_m = r_m.json()
            elif r_m.status_code == 403 and r_p.status_code == 200:
                r_lg = requests.get(
                    f"{base_url}/sports/{sp_id}/leagues",
                    params={"all": "false", "brandId": "0"},
                    headers=headers,
                    proxies=get_pin_proxies(),
                    timeout=20
                )
                if r_lg.status_code == 200:
                    for lg in r_lg.json():
                        if lg.get("matchupCount", 0) > 0:
                            rm_lg = requests.get(
                                f"{base_url}/leagues/{lg['id']}/matchups",
                                params={"brandId": "0"},
                                headers=headers,
                                proxies=get_pin_proxies(),
                                timeout=15
                            )
                            if rm_lg.status_code == 200:
                                sp_m.extend(rm_lg.json())
            if sp_m and r_p.status_code == 200:
                for item in sp_m:
                    sport_by_matchup[item.get("id")] = sp_label
                matchups.extend(sp_m)
                markets.extend(r_p.json())
                print(f"  • Pinnacle {sp_label}: получено {len(sp_m)} событий")
            else:
                print(f"  ⚠️ Pinnacle {sp_label}: HTTP {r_m.status_code} / {r_p.status_code}")
            time.sleep(0.7)
        except Exception as e:
            print(f"  ⚠️ Pinnacle ({sp_label}): ошибка соединения ({e})")

    if not matchups:
        print("  ⚠️ Pinnacle API: не удалось загрузить ни один вид спорта.")
        return {}, []
    now_utc = datetime.now(timezone.utc)
    cutoff_utc = now_utc + timedelta(days=DAYS_AHEAD)
    main_events = {}
    child_to_parent = {}
    settled_results = {}

    standalone_stat_events = []
    for m in matchups:
        m_id = m.get("id")
        parent_id = m.get("parentId")
        type_str = m.get("type", "")
        units = str(m.get("units", "")).lower()
        is_live = m.get("isLive", False)

        # Собираем завершенные матчи для авторасчета ставок
        if m.get("status") in ("settled", "ended", "closed") and not parent_id and type_str == "matchup":
            parts = m.get("participants", [])
            h_name, a_name, h_score, a_score = None, None, None, None
            for p in parts:
                if p.get("alignment") == "home":
                    h_name = p.get("name")
                    h_score = p.get("state", {}).get("score")
                elif p.get("alignment") == "away":
                    a_name = p.get("name")
                    a_score = p.get("state", {}).get("score")
            if h_name and a_name and h_score is not None and a_score is not None:
                settled_results[str(m_id)] = (h_name, a_name, int(h_score), int(a_score))
            continue

        if is_live:
            continue

        # Отдельные события статистики без parentId (units == 'corners' / 'bookings')
        if not parent_id and type_str == "matchup" and units != "regular" and not is_live:
            parts = m.get("participants", [])
            h_st, a_st = None, None
            for p in parts:
                if p.get("alignment") == "home":
                    h_st = p.get("name")
                elif p.get("alignment") == "away":
                    a_st = p.get("name")
            if h_st and a_st:
                st_full_low = f"{units} {h_st} {a_st}".lower()
                if not any(hw in st_full_low for hw in ("half", "1st", "2nd", "1h", "2h", "period", "тайм")):
                    st_type = "corners" if "corner" in units else ("cards" if ("book" in units or "card" in units) else "")
                    if st_type:
                        standalone_stat_events.append((m_id, clean_team_name(h_st), clean_team_name(a_st), m.get("startTime", ""), st_type))
            continue

        # Основной матч (в волейболе units бывает 'sets'/'points', в баскетболе/футболе 'regular')
        sp_curr = sport_by_matchup.get(m_id, "⚽ Футбол")
        if sp_curr == "⚽ Футбол":
            is_valid_unit = (units == "regular")
        elif sp_curr == "🎾 Теннис":
            is_valid_unit = (units in ("regular", "games"))
        else:
            is_valid_unit = (units in ("regular", "sets", "points", ""))
        if not parent_id and type_str == "matchup" and is_valid_unit:
            start_str = m.get("startTime")
            if not start_str:
                continue
            start_dt = datetime.fromisoformat(start_str.replace("Z", "+00:00"))
            if not (now_utc <= start_dt <= cutoff_utc):
                continue
            parts = m.get("participants", [])
            h_team, a_team = None, None
            for p in parts:
                if p.get("alignment") == "home":
                    h_team = p.get("name")
                elif p.get("alignment") == "away":
                    a_team = p.get("name")
            if not h_team or not a_team:
                continue
            league_info = m.get("league", {})
            league_name = league_info.get("name", "Футбол")
            country_name = league_info.get("country", {}).get("name", "")
            main_events[m_id] = {
                "id": str(m_id),
                "sport": sport_by_matchup.get(m_id, "⚽ Футбол"),
                "h_team": h_team,
                "a_team": a_team,
                "start_dt": start_dt,
                "league_name": league_name,
                "country": country_name,
                "markets": {}  # (m_key, line) -> {sel: dec_odds}
            }

        # Дочерние события (угловые, карточки и спешиалс типа Both Teams To Score)
        elif parent_id:
            parts_text = " ".join(p.get("name", "") for p in m.get("participants", [])).lower()
            special_desc = str(m.get("special", {}).get("description", "")).lower()
            combined_hint = f"{units} {parts_text} {special_desc}"
            if any(hw in combined_hint for hw in ("half", "1st", "2nd", "1h", "2h", "period", "тайм")):
                continue
            if "corner" in combined_hint:
                child_to_parent[m_id] = (parent_id, "corners")
            elif "booking" in combined_hint or "card" in combined_hint:
                child_to_parent[m_id] = (parent_id, "cards")
            elif "both teams to score" in combined_hint or "btts" in combined_hint:
                child_to_parent[m_id] = (parent_id, "btts")
    # Привязываем standalone события статистики (corners / bookings) к основным матчам с проверкой времени старта
    for st_id, h_cl, a_cl, st_time, st_type in standalone_stat_events:
        st_dt = datetime.fromisoformat(st_time.replace("Z", "+00:00")) if st_time else None
        for ev_id, ev_obj in main_events.items():
            if st_dt and abs((ev_obj["start_dt"] - st_dt).total_seconds()) > 3600:
                continue
            if clean_team_name(ev_obj["h_team"]) == h_cl and clean_team_name(ev_obj["a_team"]) == a_cl:
                child_to_parent[st_id] = (ev_id, st_type)
                break

    # Привязываем коэффициенты к матчам (только полный матч: period == 0)
    for mkt in markets:
        if mkt.get("period") != 0:
            continue
        if mkt.get("status") != "open":
            continue
        m_id = mkt.get("matchupId")
        prefix = ""
        target_id = None
        if m_id in main_events:
            target_id = m_id
        elif m_id in child_to_parent:
            p_id, prefix = child_to_parent[m_id]
            if p_id in main_events:
                target_id = p_id
        if not target_id:
            continue

        ev = main_events[target_id]
        h_team, a_team = ev["h_team"], ev["a_team"]
        m_type = mkt.get("type")
        prices = mkt.get("prices", [])

        # Рынок Обе забьют (BTTS) как special
        if prefix == "btts":
            outcome_map = {}
            for pr in prices:
                dec = american_to_decimal(pr.get("price"))
                if not dec or dec <= 1.0:
                    continue
                des = str(pr.get("designation", "")).lower()
                if des in ("yes", "home"):
                    outcome_map["Yes"] = dec
                elif des in ("no", "away"):
                    outcome_map["No"] = dec
            if len(outcome_map) == 2:
                ev["markets"][("btts", 0.0)] = outcome_map
            continue

        if m_type == "moneyline":
            m_key = "corners_1x2" if prefix == "corners" else ("h2h" if not prefix else None)
            if not m_key:
                continue
            outcome_map = {}
            for pr in prices:
                dec = american_to_decimal(pr.get("price"))
                if not dec or dec <= 1.0:
                    continue
                des = pr.get("designation")
                if des == "home":
                    outcome_map[h_team] = dec
                elif des == "away":
                    outcome_map[a_team] = dec
                elif des == "draw":
                    outcome_map["Draw"] = dec
            if len(outcome_map) >= 2:
                if m_key == "h2h" and "Draw" not in outcome_map:
                    m_key = "h2h_ot"
                ev["markets"][(m_key, 0.0)] = outcome_map

        elif m_type == "total":
            if prefix == "corners":
                m_key = "alternate_totals_corners"
            elif prefix == "cards":
                m_key = "alternate_totals_cards"
            else:
                m_key = "totals_ot" if ev.get("sport") == "🏒 Хоккей" else "totals"
            by_line = {}
            for pr in prices:
                pts = pr.get("points")
                dec = american_to_decimal(pr.get("price"))
                if pts is None or not dec or dec <= 1.0:
                    continue
                line = float(pts)
                des = pr.get("designation")
                if des == "over":
                    by_line.setdefault(line, {})["Over"] = dec
                elif des == "under":
                    by_line.setdefault(line, {})["Under"] = dec
            for line, o_map in by_line.items():
                if len(o_map) == 2:
                    ev["markets"][(m_key, line)] = o_map

        # Индивидуальные тоталы команд в Pinnacle (основные + угловые)
        elif m_type == "team_total" and prefix in ("", "corners"):
            side = mkt.get("side")  # "home" или "away"
            if side not in ("home", "away"):
                continue
            if prefix == "corners":
                m_key = "corners_team_totals_home" if side == "home" else "corners_team_totals_away"
            else:
                m_key = "team_totals_home" if side == "home" else "team_totals_away"
            by_line = {}
            for pr in prices:
                pts = pr.get("points")
                dec = american_to_decimal(pr.get("price"))
                if pts is None or not dec or dec <= 1.0:
                    continue
                line = float(pts)
                des = pr.get("designation")
                if des == "over":
                    by_line.setdefault(line, {})["Over"] = dec
                elif des == "under":
                    by_line.setdefault(line, {})["Under"] = dec
            for line, o_map in by_line.items():
                if len(o_map) == 2:
                    ev["markets"][(m_key, line)] = o_map

        elif m_type == "spread" and prefix in ("", "corners"):
            home_prices = {}
            away_prices = {}
            for pr in prices:
                pts = pr.get("points")
                dec = american_to_decimal(pr.get("price"))
                if pts is None or not dec or dec <= 1.0:
                    continue
                line = float(pts)
                des = pr.get("designation")
                if des == "home":
                    home_prices[line] = dec
                elif des == "away":
                    away_prices[line] = dec
            for h_line, h_dec in home_prices.items():
                a_line = -h_line if h_line != 0.0 else 0.0
                if a_line in away_prices:
                    a_dec = away_prices[a_line]
                    sp_key = "corners_spreads" if prefix == "corners" else ("spreads_ot" if ev.get("sport") == "🏒 Хоккей" else "spreads")
                    ev["markets"][(sp_key, h_line)] = {h_team: h_dec, a_team: a_dec}

    valid_events = [e for e in main_events.values() if e["markets"]]
    print(f"✅ Pinnacle: загружено активных матчей с линиями — {len(valid_events)}")
    return settled_results, valid_events


def get_power_devig_prob_pinnacle(ev_markets, m_key, sel, line, h_team, a_team):
    """Считает честную вероятность степенным методом (Power Devig: sum((1/odd)^k) = 1)."""
    if m_key in ("spreads", "spreads_ot", "corners_spreads") and sel == a_team:
        lookup_line = -line if line != 0.0 else 0.0
    else:
        lookup_line = line
    o_map = ev_markets.get((m_key, lookup_line))
    if not o_map or sel not in o_map or len(o_map) < 2:
        return None
    odds_list = [odd for odd in o_map.values() if odd > 1.0]
    if len(odds_list) < 2:
        return None
    inv_probs = [1.0 / odd for odd in odds_list]
    if sum(inv_probs) <= 1.0:
        return (1.0 / o_map[sel]) / sum(inv_probs)

    # Бинарный поиск показателя степени k
    lo, hi = 0.5, 5.0
    for _ in range(35):
        mid = (lo + hi) / 2.0
        s = sum(p ** mid for p in inv_probs)
        if s > 1.0:
            lo = mid
        else:
            hi = mid
    k = (lo + hi) / 2.0
    return (1.0 / o_map[sel]) ** k


def get_devig_prob_pinnacle(ev_markets, m_key, sel, line, h_team, a_team, max_margin=1.045):
    """Считает честную вероятность методом Power Devig с контролем маржи Pinnacle."""
    if m_key == "dc":
        o_map = ev_markets.get(("h2h", 0.0))
        if not o_map or len(o_map) < 3:
            return None
        inv_probs = [1.0 / odd for odd in o_map.values() if odd > 1.0]
        if len(inv_probs) < 3 or sum(inv_probs) > max_margin:
            return None
        lo, hi = 0.5, 5.0
        for _ in range(35):
            mid = (lo + hi) / 2.0
            if sum(p ** mid for p in inv_probs) > 1.0:
                lo = mid
            else:
                hi = mid
        k = (lo + hi) / 2.0
        p_h = (1.0 / o_map[h_team]) ** k if h_team in o_map else 0.0
        p_d = (1.0 / o_map["Draw"]) ** k if "Draw" in o_map else 0.0
        p_a = (1.0 / o_map[a_team]) ** k if a_team in o_map else 0.0
        return (p_h + p_d) if sel == "1X" else ((p_a + p_d) if sel == "X2" else None)

    lookup_line = (-line if line != 0.0 else 0.0) if (m_key in ("spreads", "spreads_ot", "corners_spreads") and sel == a_team) else line
    o_map = ev_markets.get((m_key, lookup_line))
    if not o_map or sel not in o_map or len(o_map) < 2:
        return None
    inv_probs = [1.0 / odd for odd in o_map.values() if odd > 1.0]
    if len(inv_probs) < 2 or sum(inv_probs) > max_margin:
        return None
    if sum(inv_probs) <= 1.0:
        return (1.0 / o_map[sel]) / sum(inv_probs)
    lo, hi = 0.5, 5.0
    for _ in range(35):
        mid = (lo + hi) / 2.0
        if sum(p ** mid for p in inv_probs) > 1.0:
            lo = mid
        else:
            hi = mid
    k = (lo + hi) / 2.0
    return (1.0 / o_map[sel]) ** k

def load_pin_history(p):
    if not os.path.exists(p): return {}
    try:
        with open(p, "r", encoding="utf-8") as f: return json.load(f)
    except Exception: return {}

def save_pin_history(p, data):
    now = time.time()
    clean = {k: [e for e in v if now - e[0] <= 10800][-15:] for k, v in data.items() if v}
    try:
        with open(p, "w", encoding="utf-8") as f: json.dump(clean, f)
    except Exception: pass

def detect_pinnacle_steam(hist, ev_id, m_key, sel, line, prob):
    now = time.time()
    key = f"{ev_id}_{m_key}_{sel}_{line}"
    entries = hist.setdefault(key, [])
    shift = max([prob - p for ts, p in entries if 30 <= now - ts <= STEAM_WINDOW_MINS * 60] + [0.0])
    if not entries or now - entries[-1][0] >= 60: entries.append([round(now, 1), round(prob, 5)])
    return (shift >= STEAM_PROB_SHIFT), round(shift * 100.0, 2)

# ================= ПАРСЕР ФОНБЕТ =================

def fetch_fonbet_lines():
    if not ENABLE_FONBET:
        return []
    print("📡 Загружаю линию Фонбет...")
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Accept": "application/json",
        "Accept-Encoding": "gzip, deflate, br"
    }
    mirrors = [
        "https://line01w.bk6bba-resources.com/events/list",
        "https://line02w.bk6bba-resources.com/events/list",
        "https://line03w.bk6bba-resources.com/events/list",
        "https://line04w.bk6bba-resources.com/events/list",
        "https://line05w.bk6bba-resources.com/events/list",
    ]
    params = {"lang": "ru", "version": "0", "scopeMarket": "1600"}
    data = None
    for url in mirrors:
        try:
            px = get_ru_proxies()
            r = cffi_requests.get(url, params=params, headers=headers, proxies=px, impersonate="chrome124", timeout=15) if cffi_requests else requests.get(url, params=params, headers=headers, proxies=px, timeout=15)
            if r.status_code == 200 and "events" in r.text:
                data = r.json()
                break
            else:
                print(f"  ℹ️ Фонбет ({url}): HTTP {r.status_code}, len={len(r.text)}")
        except Exception as e:
            print(f"  ℹ️ Фонбет ({url}): {e}")
            continue
    if not data:
        print("  ⚠️ Фонбет: не удалось получить данные от API.")
        return []

    target_roots = set()
    if ENABLE_FOOTBALL:
        target_roots.add(1)
    if ENABLE_BASKETBALL:
        target_roots.add(3)
    if ENABLE_VOLLEYBALL:
        target_roots.add(9)
    if ENABLE_TENNIS:
        target_roots.add(4)
    if ENABLE_HOCKEY:
        target_roots.add(2)

    sports = {s["id"]: s for s in data.get("sports", [])}
    allowed_sport_ids = set()
    for s_id, s in sports.items():
        if is_cyber_or_youth(s.get("name", "")):
            continue
        if s.get("parentId") in target_roots or s_id in target_roots:
            allowed_sport_ids.add(s_id)

    events_by_id = {}
    for ev in data.get("events", []):
        if ev.get("sportId") in allowed_sport_ids and ev.get("place") == "line":
            events_by_id[ev["id"]] = ev

    factors_by_event = {}
    for cf in data.get("customFactors", []):
        e_id = cf.get("e")
        if e_id in events_by_id:
            factors_by_event.setdefault(e_id, []).extend(cf.get("factors", []))

    main_matches = {}
    for e_id, ev in events_by_id.items():
        if ev.get("level") == 1 and ev.get("team1") and ev.get("team2"):
            if is_cyber_or_youth(ev["team1"]) or is_cyber_or_youth(ev["team2"]):
                continue
            quotes = parse_fonbet_factors(factors_by_event.get(e_id, []), market_prefix="")
            main_matches[e_id] = {
                "bookie": "Фонбет",
                "event_id": e_id,
                "home": ev["team1"],
                "away": ev["team2"],
                "start_ts": ev.get("startTime", 0),
                "quotes": quotes
            }

    stat_keywords = (
        "офсайд", "удар", "фол", "аут", "штанга", "сейв", "замен", "процент",
        "владени", "игрок", "бомбардир", "автогол", "пенальти", "удален",
        "красн", "var", "вар", "видеопросмотр", "статистик", "гонка", "волев"
    )
    period_keywords = ("тайм", "half", "мин", "интервал", "гонка", "четверть", "сет", "период")
    for e_id, ev in events_by_id.items():
        p_id = ev.get("parentId")
        if p_id in main_matches and ev.get("level", 1) > 1:
            name_low = (ev.get("name", "") + " " + ev.get("team1", "")).lower()
            if any(pk in name_low for pk in period_keywords):
                continue
            if "угловые" in name_low:
                sub_quotes = parse_fonbet_factors(factors_by_event.get(e_id, []), market_prefix="corners")
                main_matches[p_id]["quotes"].update(sub_quotes)
            elif "желтые карточки" in name_low or "жёлтые карточки" in name_low:
                sub_quotes = parse_fonbet_factors(factors_by_event.get(e_id, []), market_prefix="cards")
                main_matches[p_id]["quotes"].update(sub_quotes)


    result = [m for m in main_matches.values() if m["quotes"]]
    print(f"✅ Фонбет: загружено матчей с коэффициентами — {len(result)}")
    return result


def parse_fonbet_factors(factors, market_prefix=""):
    quotes = {}
    has_draw_factor = any(f.get("f") == 922 and f.get("v", 0) > 1.0 for f in factors)
    spread_pairs = {}
    for f in factors:
        f_id = f.get("f")
        val = f.get("v")
        pt = f.get("pt")
        if not val or val <= 1.0:
            continue
        line = float(pt) if pt is not None else 0.0

        # 1Х2 (с ничьей -> h2h) или П1/П2 без ничьей (-> h2h_ot)
        if f_id in (921, 922, 923):
            if market_prefix == "corners":
                m_key = "corners_1x2"
            elif not market_prefix:
                m_key = "h2h" if has_draw_factor else "h2h_ot"
            else:
                m_key = None
            if m_key:
                sel = "home" if f_id == 921 else ("Draw" if f_id == 922 else "away")
                quotes.setdefault((m_key, sel, 0.0), float(val))
        elif not market_prefix and has_draw_factor and f_id in (924, 926):
            dc_sel = "1X" if f_id == 924 else "X2"
            quotes.setdefault(("dc", dc_sel, 0.0), float(val))

        # Победа в матче с учётом ОТ и буллитов (Фонбет хоккей)
        elif not market_prefix and f_id in (3150, 3151):
            sel = "home" if f_id == 3150 else "away"
            quotes[("h2h_ot", sel, 0.0)] = float(val)

        # Обе забьют (BTTS) — только для основных голов
        elif not market_prefix and f_id in (4241, 4242):
            sel = "Yes" if f_id == 4241 else "No"
            quotes[("btts", sel, 0.0)] = float(val)

        # Общие и индивидуальные тоталы (строго чистые базовые факторы 930/931, 937/938, 940/941)
        elif pt is not None and f_id in (930, 931, 937, 938, 940, 941):
            tot_map = {
                930: ("tot", "main", "Over"), 931: ("tot", "main", "Under"),
                937: ("it1", "main", "Over"), 938: ("it1", "main", "Under"),
                940: ("it2", "main", "Over"), 941: ("it2", "main", "Under"),
            }
            t_cat, t_grp, side = tot_map[f_id]
            if t_cat in ("it1", "it2") and market_prefix not in ("", "corners"):
                continue
            spread_pairs.setdefault(("T", t_cat, t_grp, line), {}).setdefault(side, float(val))

        # Форы (строго чистые базовые факторы 927/928 с разделением по величине форы)
        elif pt is not None and market_prefix in ("", "corners") and f_id in (927, 928):
            side = "home" if f_id == 927 else "away"
            p_key = ("H", round(abs(line), 2))
            spread_pairs.setdefault(p_key, {})[side] = (line, float(val))

    # Записываем только корректные зеркальные пары фор (h_line == -a_line) и парные тоталы с нормальной маржой
    sp_mkey_fon = "corners_spreads" if market_prefix == "corners" else "spreads"
    for p_key, p_data in spread_pairs.items():
        if isinstance(p_key, tuple) and p_key[0] == "T":
            _, t_cat, t_grp, t_line = p_key
            if "Over" in p_data and "Under" in p_data:
                ov_v, un_v = p_data["Over"], p_data["Under"]
                margin_sum = (1.0 / ov_v) + (1.0 / un_v)
                if 1.01 <= margin_sum <= 1.16:
                    if t_cat == "tot":
                        mk = "alternate_totals_corners" if market_prefix == "corners" else ("alternate_totals_cards" if market_prefix == "cards" else "totals")
                    elif t_cat == "it1":
                        mk = "corners_team_totals_home" if market_prefix == "corners" else "team_totals_home"
                    else:
                        mk = "corners_team_totals_away" if market_prefix == "corners" else "team_totals_away"
                    quotes.setdefault((mk, "Over", t_line), ov_v)
                    quotes.setdefault((mk, "Under", t_line), un_v)
        elif "home" in p_data and "away" in p_data:
            h_line, h_val = p_data["home"]
            a_line, a_val = p_data["away"]
            if round(h_line + a_line, 2) == 0.0:
                quotes.setdefault((sp_mkey_fon, "home", h_line), h_val)
                quotes.setdefault((sp_mkey_fon, "away", a_line), a_val)

    return quotes
# ================= ПАРСЕР БЕТСИТИ =================

def fetch_betcity_lines():
    if not ENABLE_BETCITY:
        return []
    print("📡 Загружаю полную прематч-линию Бетсити...")
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Accept": "application/json, text/plain, */*",
        "Origin": "https://betcity.ru",
        "Referer": "https://betcity.ru"
    }
    url = "https://ad.betcity.ru/d/off/events"
    bc_sp_ids = []
    if ENABLE_FOOTBALL:
        bc_sp_ids.append("1")
    if ENABLE_BASKETBALL:
        bc_sp_ids.append("3")
    if ENABLE_VOLLEYBALL:
        bc_sp_ids.append("12")
    if ENABLE_TENNIS:
        bc_sp_ids.append("2")
    if ENABLE_HOCKEY:
        bc_sp_ids.append("4")

    headers["Accept-Encoding"] = "gzip, deflate"
    chmps = {}
    for sp_code in bc_sp_ids:
        print(f"  • Бетсити: загрузка раздела id_sp={sp_code}...", flush=True)
        params = {"rev": "8", "ver": "98", "csn": "ooca9s", "id_sp": sp_code}
        try:
            px = get_ru_proxies()
            r = cffi_requests.get(url, params=params, headers=headers, proxies=px, impersonate="chrome124", timeout=12) if cffi_requests else requests.get(url, params=params, headers=headers, proxies=px, timeout=(5, 10))
            if r.status_code == 200 and "json" in r.headers.get("Content-Type", ""):
                sp_dict = r.json().get("reply", {}).get("sports", {})
                if isinstance(sp_dict, dict) and sp_code in sp_dict:
                    c_dict = sp_dict[sp_code].get("chmps", {})
                    if isinstance(c_dict, dict):
                        chmps.update(c_dict)
            time.sleep(0.5)
        except Exception as e:
            print(f"  ⚠️ Бетсити (id_sp={sp_code}): пропуск из-за таймаута ({e})", flush=True)

    if not chmps:
        print("  ⚠️ Бетсити: не удалось загрузить разделы спорта.")
        return []

    raw_events = []
    for chmp in chmps.values():
        chmp_name = str(chmp.get("name_ch", "")).lower()
        if chmp.get("is_cyber") == 1 or is_cyber_or_youth(chmp_name):
            continue
        is_stat = chmp.get("is_stat", 0)
        if any(bad_c in chmp_name for bad_c in ("хозяева", "гости", "итоги", "специальн", "статистик", "тайм", "интервал", "сравнен")):
            continue
        evts = chmp.get("evts", {})
        if not isinstance(evts, dict):
            continue
        for ev in evts.values():
            h_name = ev.get("name_ht", "")
            a_name = ev.get("name_at", "")
            if not h_name or not a_name:
                continue
            prefix = ""
            if "угловые" in chmp_name or "угловые" in h_name.lower():
                prefix = "corners"
            elif "желтые карточки" in chmp_name or "жёлтые карточки" in chmp_name or "жк" in h_name.lower():
                prefix = "cards"
            elif is_stat == 1:
                continue

            quotes = parse_betcity_event(ev, market_prefix=prefix)
            if quotes:
                raw_events.append({
                    "bookie": "Бетсити",
                    "event_id": ev.get("id_ev"),
                    "home": h_name,
                    "away": a_name,
                    "start_ts": ev.get("date_ev", 0),
                    "prefix": prefix,
                    "quotes": quotes
                })

    main_list = [e for e in raw_events if e["prefix"] == ""]
    stat_list = [e for e in raw_events if e["prefix"] != ""]
    for m in main_list:
        m["_ch"] = clean_team_name(m["home"])
        m["_ca"] = clean_team_name(m["away"])
    for st in stat_list:
        st_h = clean_team_name(st["home"])
        st_a = clean_team_name(st["away"])
        for m in main_list:
            if abs(m["start_ts"] - st["start_ts"]) <= 3600:
                if (fuzz.token_sort_ratio(st_h, m["_ch"]) >= 80 and
                        fuzz.token_sort_ratio(st_a, m["_ca"]) >= 80):
                    m["quotes"].update(st["quotes"])
                    break

    print(f"✅ Бетсити: загружено матчей с коэффициентами — {len(main_list)}")
    return main_list


def parse_betcity_event(ev, market_prefix=""):
    quotes = {}

    def extract_from_section(section_dict):
        if not isinstance(section_dict, dict):
            return
        for grp_id, grp in section_dict.items():
            if not isinstance(grp, dict):
                continue
            grp_name = str(grp.get("name", "")).lower()
            if any(pk in grp_name for pk in ("тайм", "четверть", "четв", "половина", "пол.", "сет", "период", "мин", "гонка", "1-я", "2-я", "3-я", "4-я")):
                continue
            data_blocks = grp.get("data", {})
            if not isinstance(data_blocks, dict):
                continue
            for block in data_blocks.values():
                blocks = block.get("blocks", {})
                if not isinstance(blocks, dict):
                    continue
                for b_key, b_val in blocks.items():
                    if not isinstance(b_val, dict):
                        continue

                    # Победа с учётом ОТ/буллитов (хоккей и баскетбол)
                    if b_key in ("Wot", "Wm_ot") or "с учетом от" in grp_name or "с учётом от" in grp_name:
                        if "P1" in b_val and isinstance(b_val["P1"], dict):
                            kf = b_val["P1"].get("kf")
                            if kf and float(kf) > 1.0:
                                quotes.setdefault(("h2h_ot", "home", 0.0), float(kf))
                        if "P2" in b_val and isinstance(b_val["P2"], dict):
                            kf = b_val["P2"].get("kf")
                            if kf and float(kf) > 1.0:
                                quotes.setdefault(("h2h_ot", "away", 0.0), float(kf))

                    # 1Х2 (основное время; если есть ничья X — помечаем как h2h_3way, чтобы не путать с баскетболом с ОТ)
                    elif str(grp_id) == "69" or b_key in ("Wm", "W"):
                        has_draw = ("X" in b_val and isinstance(b_val["X"], dict) and float(b_val["X"].get("kf") or 0) > 1.0)
                        if market_prefix == "corners":
                            m_key = "corners_1x2"
                        elif not market_prefix:
                            m_key = "h2h" if has_draw else "h2h_ot"
                        else:
                            m_key = None
                        if m_key:
                            if "P1" in b_val and isinstance(b_val["P1"], dict):
                                kf = b_val["P1"].get("kf")
                                if kf and float(kf) > 1.0:
                                    quotes.setdefault((m_key, "home", 0.0), float(kf))
                                    if has_draw and m_key == "h2h":
                                        quotes.setdefault(("h2h_3way", "home", 0.0), float(kf))
                            if has_draw:
                                kf = b_val["X"].get("kf")
                                if kf and float(kf) > 1.0:
                                    quotes.setdefault((m_key, "Draw", 0.0), float(kf))
                            if "P2" in b_val and isinstance(b_val["P2"], dict):
                                kf = b_val["P2"].get("kf")
                                if kf and float(kf) > 1.0:
                                    quotes.setdefault((m_key, "away", 0.0), float(kf))
                                    if has_draw and m_key == "h2h":
                                        quotes.setdefault(("h2h_3way", "away", 0.0), float(kf))
                            for dc_k in ("1X", "X2"):
                                if dc_k in b_val and isinstance(b_val[dc_k], dict):
                                    kf_dc = b_val[dc_k].get("kf")
                                    if kf_dc and float(kf_dc) > 1.0 and not market_prefix:
                                        quotes.setdefault(("dc", dc_k, 0.0), float(kf_dc))

                    # Обе забьют (BTTS)
                    elif not market_prefix and ("обе забьют" in grp_name or b_key in ("Oz", "BTTS")):
                        for yes_k in ("Oz_1", "Yes", "Da"):
                            if yes_k in b_val and isinstance(b_val[yes_k], dict):
                                kf = b_val[yes_k].get("kf")
                                if kf and float(kf) > 1.0:
                                    quotes[("btts", "Yes", 0.0)] = float(kf)
                        for no_k in ("Oz_2", "No", "Net"):
                            if no_k in b_val and isinstance(b_val[no_k], dict):
                                kf = b_val[no_k].get("kf")
                                if kf and float(kf) > 1.0:
                                    quotes[("btts", "No", 0.0)] = float(kf)

                    # Форы (строго основной блок F1m, зеркальная проверка линий и контроль маржи)
                    elif b_key == "F1m":
                        if market_prefix in ("", "corners"):
                            sp_bc_key = "corners_spreads" if market_prefix == "corners" else "spreads"
                            f1_d = b_val.get("Kf_F1") if isinstance(b_val.get("Kf_F1"), dict) else {}
                            f2_d = b_val.get("Kf_F2") if isinstance(b_val.get("Kf_F2"), dict) else {}
                            kf1, lv1 = f1_d.get("kf"), f1_d.get("lv")
                            kf2, lv2 = f2_d.get("kf"), f2_d.get("lv")
                            if kf1 and kf2 and lv1 is not None and lv2 is not None:
                                f1_v, f2_v = float(kf1), float(kf2)
                                l1_v, l2_v = float(lv1), float(lv2)
                                if f1_v > 1.0 and f2_v > 1.0 and round(l1_v + l2_v, 2) == 0.0:
                                    if 1.01 <= (1.0 / f1_v + 1.0 / f2_v) <= 1.16:
                                        quotes.setdefault((sp_bc_key, "home", l1_v), f1_v)
                                        quotes.setdefault((sp_bc_key, "away", l2_v), f2_v)

                    # Индивидуальные тоталы (ИТ1 / ИТ2 — парная проверка маржи и запрет перезаписи)
                    elif market_prefix in ("", "corners") and (str(grp_id) in ("73", "74") or b_key in ("IT1", "IT2", "T1_1", "T1_2")):
                        is_it1 = (str(grp_id) == "73" or b_key in ("IT1", "T1_1") or "1-й" in grp_name or "первой" in grp_name)
                        if market_prefix == "corners":
                            m_key = "corners_team_totals_home" if is_it1 else "corners_team_totals_away"
                        else:
                            m_key = "team_totals_home" if is_it1 else "team_totals_away"
                        tb_d = b_val.get("Tb") if isinstance(b_val.get("Tb"), dict) else {}
                        tm_d = b_val.get("Tm") if isinstance(b_val.get("Tm"), dict) else {}
                        kf_ov, lv_ov = tb_d.get("kf"), tb_d.get("lv")
                        kf_un, lv_un = tm_d.get("kf"), tm_d.get("lv")
                        if kf_ov and kf_un and lv_ov is not None and lv_un is not None:
                            ov_f, un_f = float(kf_ov), float(kf_un)
                            if ov_f > 1.0 and un_f > 1.0 and float(lv_ov) == float(lv_un):
                                if 1.01 <= (1.0 / ov_f + 1.0 / un_f) <= 1.16:
                                    quotes.setdefault((m_key, "Over", float(lv_ov)), ov_f)
                                    quotes.setdefault((m_key, "Under", float(lv_un)), un_f)

                    # Общие тоталы (только основной блок 72 / T1m, парная проверка маржи и запрет перезаписи)
                    elif str(grp_id) == "72" or b_key == "T1m":
                        if market_prefix == "corners":
                            m_key = "alternate_totals_corners"
                        elif market_prefix == "cards":
                            m_key = "alternate_totals_cards"
                        else:
                            m_key = "totals"
                        tb_d = b_val.get("Tb") if isinstance(b_val.get("Tb"), dict) else {}
                        tm_d = b_val.get("Tm") if isinstance(b_val.get("Tm"), dict) else {}
                        kf_ov, lv_ov = tb_d.get("kf"), tb_d.get("lv")
                        kf_un, lv_un = tm_d.get("kf"), tm_d.get("lv")
                        if kf_ov and kf_un and lv_ov is not None and lv_un is not None:
                            ov_f, un_f = float(kf_ov), float(kf_un)
                            if ov_f > 1.0 and un_f > 1.0 and float(lv_ov) == float(lv_un):
                                if 1.01 <= (1.0 / ov_f + 1.0 / un_f) <= 1.16:
                                    quotes.setdefault((m_key, "Over", float(lv_ov)), ov_f)
                                    quotes.setdefault((m_key, "Under", float(lv_un)), un_f)

    extract_from_section(ev.get("main", {}))
    # Из ext забираем только рынок Обе забьют (BTTS), чтобы исключить форы/тоталы таймов и интервалов
    ext_dict = ev.get("ext", {})
    if isinstance(ext_dict, dict):
        for grp in ext_dict.values():
            if isinstance(grp, dict) and "обе забьют" in str(grp.get("name", "")).lower():
                extract_from_section({"btts_grp": grp})
    return quotes

# ================= ПАРСЕР МАРАФОН (MARATHONBET.RU JSON API) =================

def _mb_frac_to_dec(coeff_obj):
    if not isinstance(coeff_obj, dict):
        return None
    pr = coeff_obj.get("price")
    if not isinstance(pr, dict):
        return None
    n, d = pr.get("n"), pr.get("d")
    if n is None or not d:
        return None
    return round(1.0 + (float(n) / float(d)), 2)


def parse_marathon_event(ev_obj, sp_tag):
    quotes = {}
    if ev_obj.get("live") or ev_obj.get("outrightFlagOnly"):
        return quotes

    h_name, a_name = "", ""
    for m in ev_obj.get("homeTeam", {}).get("members", []):
        if m.get("role") == "Team":
            h_name = m.get("name", "").strip()
            break
    for m in ev_obj.get("awayTeam", {}).get("members", []):
        if m.get("role") == "Team":
            a_name = m.get("name", "").strip()
            break

    if not h_name or not a_name:
        raw_name = str(ev_obj.get("name", ""))
        for sep in (" - ", " — ", " – "):
            if sep in raw_name:
                h_name, a_name = [x.strip() for x in raw_name.split(sep, 1)]
                break
    if not h_name or not a_name:
        return quotes

    markets = ev_obj.get("markets", {})
    if not isinstance(markets, dict):
        return quotes

    tot_pairs, sp_pairs = {}, {}

    for mkt in markets.values():
        if not isinstance(mkt, dict) or mkt.get("state") != "ACTIVE":
            continue
        e_type = str(mkt.get("electedType", ""))
        model = str(mkt.get("model", ""))
        m_name_low = str(mkt.get("name", "")).lower()

        if any(pk in m_name_low for pk in ("тайм", "четверть", "период", "сет", "половина", "минута", "углов", "карточ")):
            continue

        sels = mkt.get("selections", {})
        if not isinstance(sels, dict):
            continue

        # 1. Результат матча (1X2 или П1/П2 с ОТ)
        if e_type == "Match_Result" or model == "MTCH_R":
            has_draw = any("ничья" in str(s.get("name", "")).lower() for s in sels.values() if isinstance(s, dict))
            if sp_tag in ("basketball", "tennis"):
                m_key = "h2h_ot" if not has_draw else None
            elif sp_tag == "hockey":
                m_key = "h2h_ot" if (not has_draw or "овертайм" in m_name_low or "буллит" in m_name_low) else "h2h"
            else:
                m_key = "h2h" if has_draw else "h2h_ot"

            if m_key:
                for s in sels.values():
                    if not isinstance(s, dict):
                        continue
                    dec = _mb_frac_to_dec(s.get("coeff"))
                    if not dec or dec <= 1.0:
                        continue
                    s_name = str(s.get("name", "")).strip()
                    s_low = s_name.lower()
                    if "ничья" in s_low or s_name == "X":
                        quotes.setdefault((m_key, "Draw", 0.0), dec)
                    elif h_name.lower() in s_low or s_name.startswith("1"):
                        quotes.setdefault((m_key, "home", 0.0), dec)
                    elif a_name.lower() in s_low or s_name.startswith("2"):
                        quotes.setdefault((m_key, "away", 0.0), dec)

        # 2. Двойной шанс (1X / X2) — только футбол
        elif sp_tag == "football" and (e_type == "Double_Chance" or model == "MTCH_DC"):
            for s in sels.values():
                if not isinstance(s, dict):
                    continue
                dec = _mb_frac_to_dec(s.get("coeff"))
                if not dec or dec <= 1.0:
                    continue
                s_name = str(s.get("name", "")).strip()
                s_low = s_name.lower()
                if s_name == "1X" or (h_name.lower() in s_low and a_name.lower() not in s_low):
                    quotes.setdefault(("dc", "1X", 0.0), dec)
                elif s_name == "X2" or (a_name.lower() in s_low and h_name.lower() not in s_low):
                    quotes.setdefault(("dc", "X2", 0.0), dec)

        # 3. Общие тоталы (Больше / Меньше)
        elif e_type == "Match_Total" or model == "MTCH_TTLG":
            for s in sels.values():
                if not isinstance(s, dict):
                    continue
                dec = _mb_frac_to_dec(s.get("coeff"))
                if not dec or dec <= 1.0:
                    continue
                s_name = str(s.get("name", ""))
                m_t = re.search(r"(Больше|Меньше|Over|Under)\s*\(?([0-9]+(?:[.,][0-9]+)?)\)?", s_name, re.IGNORECASE)
                if m_t:
                    side_t = "Over" if m_t.group(1).lower() in ("больше", "over") else "Under"
                    line_t = float(m_t.group(2).replace(",", "."))
                    tot_pairs.setdefault(line_t, {}).setdefault(side_t, dec)

        # 4. Форы (только футбол)
        elif sp_tag == "football" and (e_type == "Match_Handicap" or model == "MTCH_HB"):
            for s in sels.values():
                if not isinstance(s, dict):
                    continue
                dec = _mb_frac_to_dec(s.get("coeff"))
                if not dec or dec <= 1.0:
                    continue
                s_name = str(s.get("name", ""))
                m_h = re.search(r"\(([+-]?[0-9]+(?:[.,][0-9]+)?)\)", s_name)
                if m_h:
                    line_s = float(m_h.group(1).replace(",", "."))
                    s_low = s_name.lower()
                    if h_name.lower() in s_low:
                        sp_pairs.setdefault(round(abs(line_s), 2), {}).setdefault("home", (line_s, dec))
                    elif a_name.lower() in s_low:
                        sp_pairs.setdefault(round(abs(line_s), 2), {}).setdefault("away", (line_s, dec))

    for t_line, t_d in tot_pairs.items():
        if "Over" in t_d and "Under" in t_d:
            if 1.01 <= (1.0 / t_d["Over"] + 1.0 / t_d["Under"]) <= 1.16:
                quotes.setdefault(("totals", "Over", t_line), t_d["Over"])
                quotes.setdefault(("totals", "Under", t_line), t_d["Under"])

    for _, s_d in sp_pairs.items():
        if "home" in s_d and "away" in s_d:
            hl, hv = s_d["home"]
            al, av = s_d["away"]
            if round(hl + al, 2) == 0.0 and 1.01 <= (1.0 / hv + 1.0 / av) <= 1.16:
                quotes.setdefault(("spreads", "home", hl), hv)
                quotes.setdefault(("spreads", "away", al), av)

    return quotes


def fetch_marathon_lines():
    if not globals().get("ENABLE_MARATHON", True):
        return []
    print("📡 Загружаю полную прематч-линию Марафон (JSON API)...")
    from concurrent.futures import ThreadPoolExecutor
    proto = "https" + "://"
    base_mb = proto + "www." + "marathonbet" + ".ru"
    api_base = f"{base_mb}/eag/event-line/api/v1"

    sport_slugs = []
    if ENABLE_FOOTBALL:
        sport_slugs.append(("football", "football"))
    if ENABLE_BASKETBALL:
        sport_slugs.append(("basketball", "basketball"))
    if ENABLE_TENNIS:
        sport_slugs.append(("tennis", "tennis"))
    if ENABLE_HOCKEY:
        sport_slugs.append(("ice-hockey", "hockey"))
    if ENABLE_VOLLEYBALL:
        sport_slugs.append(("volleyball", "volleyball"))

    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36",
        "Accept": "application/json, text/plain, */*",
        "Referer": f"{base_mb}/su/betting/football",
        "X-Pan-Source": "WEB",
        "X-Country-Code": "RU"
    }

    matches_by_id = {}
    pending_tournaments = []  # (tourn_tree_id, sp_tag)
    seen_tourn_ids = set()
    now_ts = time.time()
    max_ts = now_ts + (DAYS_AHEAD * 86400) + 10800

    def _add_event_obj(ev, sp_tag):
        ev_id = ev.get("eventId") or ev.get("treeId")
        if not ev_id or ev_id in matches_by_id:
            return
        ts_ms = ev.get("displayTime", 0)
        start_ts = int(int(ts_ms) / 1000) if ts_ms else 0
        if start_ts > 0 and not (now_ts - 600 <= start_ts <= max_ts):
            return
        q = parse_marathon_event(ev, sp_tag)
        if not q:
            return
        raw_n = str(ev.get("name", ""))
        h_n, a_n = ("", "")
        for sep in (" - ", " — ", " – "):
            if sep in raw_n:
                h_n, a_n = [x.strip() for x in raw_n.split(sep, 1)]
                break
        if h_n and a_n:
            matches_by_id[ev_id] = {
                "bookie": "Марафон",
                "event_id": ev.get("treeId") or ev_id,
                "home": h_n,
                "away": a_n,
                "start_ts": start_ts,
                "quotes": q
            }

    def _collect_from_item_map(imap, sp_tag):
        if not isinstance(imap, dict):
            return
        for node in imap.values():
            if not isinstance(node, dict):
                continue
            cont = node.get("container")
            if isinstance(cont, dict):
                c_low = str(cont.get("name", "")).lower()
                if "итоги" not in c_low:
                    for tid in node.get("itemIds", {}).get("treeIds", []):
                        if tid and tid not in seen_tourn_ids:
                            pending_tournaments.append((tid, sp_tag))
            tourn = node.get("tournament")
            if isinstance(tourn, dict):
                t_id = tourn.get("treeId")
                if t_id:
                    seen_tourn_ids.add(t_id)
                pe_list = tourn.get("prematchEvents", [])
                if pe_list:
                    for ev in pe_list:
                        _add_event_obj(ev, sp_tag)
                elif t_id and not tourn.get("outrightFlagOnly"):
                    t_low = str(tourn.get("name", "")).lower()
                    if "итоги" not in t_low:
                        pending_tournaments.append((t_id, sp_tag))
            if isinstance(node.get("itemMap"), dict):
                _collect_from_item_map(node["itemMap"], sp_tag)

    for slug, sp_tag in sport_slugs:
        try:
            r = cffi_requests.get(f"{api_base}/sports/by-slug/all-tournaments/prematch", params={"sportSlug": slug, "fullSnapshot": "true"}, headers=headers, proxies=get_ru_proxies(), impersonate="chrome124", timeout=25) if cffi_requests else requests.get(f"{api_base}/sports/by-slug/all-tournaments/prematch", params={"sportSlug": slug, "fullSnapshot": "true"}, headers=headers, proxies=get_ru_proxies(), timeout=25)
            if r.status_code == 200:
                _collect_from_item_map(r.json().get("itemMap", {}), sp_tag)
            time.sleep(0.3)
        except Exception as e:
            print(f"  ⚠️ Марафон ({slug}): {e}")

    # Догружаем остальные турниры по странам (до 80 турниров многопоточно за ~3-4 сек)
    unique_pending = []
    added_p = set()
    for tid, spt in pending_tournaments:
        if tid not in added_p:
            added_p.add(tid)
            unique_pending.append((tid, spt))

    def _fetch_one_tourn(item_pair):
        tid, spt = item_pair
        try:
            rt = cffi_requests.get(f"{api_base}/tournaments/{tid}", headers=headers, proxies=get_ru_proxies(), impersonate="chrome124", timeout=10) if cffi_requests else requests.get(f"{api_base}/tournaments/{tid}", headers=headers, proxies=get_ru_proxies(), timeout=10)
            if rt.status_code == 200:
                return rt.json(), spt
        except Exception:
            pass
        return None, spt

    if unique_pending:
        with ThreadPoolExecutor(max_workers=10) as ex:
            for t_json, spt in ex.map(_fetch_one_tourn, unique_pending[:260]):
                if not isinstance(t_json, dict):
                    continue
                if isinstance(t_json.get("itemMap"), dict):
                    _collect_from_item_map(t_json["itemMap"], spt)
                t_obj = t_json.get("tournament") if isinstance(t_json.get("tournament"), dict) else t_json
                for ev in t_obj.get("prematchEvents", []):
                    _add_event_obj(ev, spt)

    res_list = list(matches_by_id.values())
    print(f"✅ Марафон: загружено матчей с коэффициентами — {len(res_list)} (турниров обработано: {len(seen_tourn_ids)})")
    return res_list

# ================= СОПОСТАВЛЕНИЕ МАТЧЕЙ И ПОИСК ЛУЧШЕГО КЭФА =================

_RU_EVENTS_INDEX_CACHE = {"id": None, "buckets": {}, "no_ts": []}

def _get_indexed_ru_events(all_ru_events):
    obj_id = id(all_ru_events)
    if _RU_EVENTS_INDEX_CACHE["id"] == obj_id:
        return _RU_EVENTS_INDEX_CACHE["buckets"], _RU_EVENTS_INDEX_CACHE["no_ts"]
    buckets, no_ts = {}, []
    for ev in all_ru_events:
        ev["_clean_h"] = clean_team_name(ev["home"])
        ev["_clean_a"] = clean_team_name(ev["away"])
        ev["_is_w"] = is_womens_team(ev["home"]) or is_womens_team(ev["away"])
        ts = ev.get("start_ts", 0)
        if ts > 0:
            buckets.setdefault(int(ts // 10800), []).append(ev)
        else:
            no_ts.append(ev)
    _RU_EVENTS_INDEX_CACHE["id"] = obj_id
    _RU_EVENTS_INDEX_CACHE["buckets"] = buckets
    _RU_EVENTS_INDEX_CACHE["no_ts"] = no_ts
    return buckets, no_ts

def find_best_ru_quotes(h_team_en, a_team_en, start_dt_utc, all_ru_events):
    h_ru = clean_team_name(transliterate_en_to_ru(h_team_en))
    a_ru = clean_team_name(transliterate_en_to_ru(a_team_en))
    target_ts = start_dt_utc.timestamp()
    best_quotes = {}
    matched_any = False

    pin_is_w = is_womens_team(h_team_en) or is_womens_team(a_team_en)
    buckets, no_ts = _get_indexed_ru_events(all_ru_events)
    b_idx = int(target_ts // 10800)
    candidates = (
        buckets.get(b_idx - 2, []) + buckets.get(b_idx - 1, []) +
        buckets.get(b_idx, []) + buckets.get(b_idx + 1, []) +
        buckets.get(b_idx + 2, []) + no_ts
    )

    for ev in candidates:
        if ev["start_ts"] > 0 and abs(ev["start_ts"] - target_ts) > 14400:
            continue
        if pin_is_w != ev["_is_w"]:
            continue
        score_h = max(fuzz.token_sort_ratio(h_ru, ev["_clean_h"]), fuzz.token_set_ratio(h_ru, ev["_clean_h"]))
        if score_h < 72:
            continue
        score_a = max(fuzz.token_sort_ratio(a_ru, ev["_clean_a"]), fuzz.token_set_ratio(a_ru, ev["_clean_a"]))
        if score_a >= 72:
            matched_any = True
            for (m_key, sel_raw, line), odds in ev["quotes"].items():
                if sel_raw == "home":
                    sel = h_team_en
                elif sel_raw == "away":
                    sel = a_team_en
                else:
                    sel = sel_raw
                q_key = (m_key, sel, line)
                if q_key not in best_quotes or odds > best_quotes[q_key][0]:
                    best_quotes[q_key] = (odds, ev["bookie"], ev.get("event_id"), ev.get("_is_new_line", False))
    return best_quotes, matched_any

def verify_ru_odds_live(bookie, event_id, m_key, sel_raw, line):
    """Точечно перепроверяет актуальный кэф в РФ БК по ID события перед отправкой сигнала."""
    if not event_id:
        return None
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36", "Accept": "application/json"}
    try:
        if bookie == "Фонбет":
            p_http = "https://"
            mirrors = [
                p_http + ".".join(["line01w", "bk6bba-resources", "com"]) + "/events/event",
                p_http + ".".join(["line02w", "bk6bba-resources", "com"]) + "/events/event",
            ]
            for url in mirrors:
                r = requests.get(url, params={"lang": "ru", "eventId": event_id, "scopeMarket": "1600"}, headers=headers, proxies=get_ru_proxies(), timeout=8)
                if r.status_code == 200 and "customFactors" in r.text:
                    data = r.json()
                    prefix = "corners" if "corner" in m_key else ("cards" if "card" in m_key else "")
                    all_q = {}
                    for cf in data.get("customFactors", []):
                        if not prefix and cf.get("e") != event_id:
                            continue
                        all_q.update(parse_fonbet_factors(cf.get("factors", []), market_prefix=prefix))
                    return all_q.get((m_key, sel_raw, line))
        elif bookie == "Бетсити":
            headers.update({"Origin": "https://betcity.ru", "Referer": "https://betcity.ru"})
            r = requests.get("https://" + ".".join(["ad", "betcity", "ru"]) + "/d/off/events", params={"rev": "8", "ver": "98", "csn": "ooca9s", "id_ev": event_id}, headers=headers, proxies=get_ru_proxies(), timeout=8)
            if r.status_code == 200 and "json" in r.headers.get("Content-Type", ""):
                sports = r.json().get("reply", {}).get("sports", {})
                prefix = "corners" if "corner" in m_key else ("cards" if "card" in m_key else "")
                for sp in sports.values():
                    for ch in sp.get("chmps", {}).values():
                        ev_obj = ch.get("evts", {}).get(str(event_id))
                        if ev_obj:
                            q = parse_betcity_event(ev_obj, market_prefix=prefix)
                            return q.get((m_key, sel_raw, line))
        elif bookie == "Марафон":
            proto = "https" + "://"
            base_mb = proto + "www." + "marathonbet" + ".ru"
            hdrs_mb = {
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36",
                "Accept": "application/json, text/plain, */*",
                "Referer": f"{base_mb}/su/betting/football",
                "X-Pan-Source": "WEB",
                "X-Country-Code": "RU"
            }
            ev_url = f"{base_mb}/eag/event-line/api/v1/events/{event_id}"
            r = cffi_requests.get(ev_url, headers=hdrs_mb, proxies=get_ru_proxies(), impersonate="chrome124", timeout=8) if cffi_requests else requests.get(ev_url, headers=hdrs_mb, proxies=get_ru_proxies(), timeout=8)
            if r.status_code == 200:
                ev_data = r.json()
                ev_obj = ev_data.get("event") if isinstance(ev_data.get("event"), dict) else (next(iter(ev_data.get("itemMap", {}).values())).get("event") if isinstance(ev_data.get("itemMap"), dict) and ev_data.get("itemMap") else ev_data)
                sp_code = str(ev_obj.get("sportCode", "")).lower()
                sp_tag = "basketball" if "basket" in sp_code else ("tennis" if "tennis" in sp_code else ("hockey" if "hockey" in sp_code else "football"))
                q = parse_marathon_event(ev_obj, sp_tag)
                return q.get((m_key, sel_raw, line))
    except Exception:
        pass
    return None


# ================= НАЗВАНИЯ ЛИГ И ФОРМАТИРОВАНИЕ РЫНКОВ =================

def resolve_league_config(league_name, country_name):
    l_low, c_low = league_name.lower(), country_name.lower()
    full_low = f"{c_low} {l_low}"
    display_name = f"{country_name}: {league_name}" if country_name else league_name
    if any(w in full_low for w in ("cup", "trophy", "u21", "u20", "u19", "u18", "reserve", "women", "friendly", "supercup", "play-off", "playoff", "north", "south", "isthmian", "northern", "southern", "national", "regional")):
        return {"name": display_name}
    for cfg in LEAGUE_CONFIGS:
        if cfg["country"] in full_low and any(kw in l_low for kw in cfg["keywords"]):
            return cfg
    return {"name": display_name}


def format_market_label(m_key, sel, line, h_team, a_team):
    if m_key in ("h2h", "h2h_ot"):
        ot_lbl = " (с ОТ)" if m_key == "h2h_ot" else ""
        if sel == h_team:
            return f"П1 ({h_team}){ot_lbl}"
        elif sel == "Draw":
            return "Ничья (Х)"
        return f"П2 ({a_team}){ot_lbl}"
    elif m_key == "dc":
        return f"1X ({h_team} не проиграет)" if sel == "1X" else f"X2 ({a_team} не проиграет)"
    elif m_key == "btts":
        return "Обе забьют: Да" if sel == "Yes" else "Обе забьют: Нет"
    elif m_key in ("totals", "totals_ot"):
        ot_lbl = " (с ОТ)" if m_key == "totals_ot" else ""
        return f"ТБ ({line}){ot_lbl}" if sel == "Over" else f"ТМ ({line}){ot_lbl}"
    elif m_key == "team_totals_home":
        return f"ИТ1 Б ({line})" if sel == "Over" else f"ИТ1 М ({line})"
    elif m_key == "team_totals_away":
        return f"ИТ2 Б ({line})" if sel == "Over" else f"ИТ2 М ({line})"
    elif m_key in ("spreads", "spreads_ot"):
        ot_lbl = " (с ОТ)" if m_key == "spreads_ot" else ""
        sign = "+" if line > 0 else ""
        return f"Ф1 ({sign}{line}){ot_lbl}" if sel == h_team else f"Ф2 ({sign}{line}){ot_lbl}"
    elif m_key == "alternate_totals_corners":
        return f"Угловые: ТБ ({line})" if sel == "Over" else f"Угловые: ТМ ({line})"
    elif m_key == "alternate_totals_cards":
        return f"ЖК: ТБ ({line})" if sel == "Over" else f"ЖК: ТМ ({line})"
    elif m_key == "corners_spreads":
        sign = "+" if line > 0 else ""
        return f"Угловые: Ф1 ({sign}{line})" if sel == h_team else f"Угловые: Ф2 ({sign}{line})"
    elif m_key == "corners_team_totals_home":
        return f"Угловые ИТ1 Б ({line})" if sel == "Over" else f"Угловые ИТ1 М ({line})"
    elif m_key == "corners_team_totals_away":
        return f"Угловые ИТ2 Б ({line})" if sel == "Over" else f"Угловые ИТ2 М ({line})"
    elif m_key == "corners_1x2":
        if sel == h_team:
            return f"Угловые: П1 ({h_team})"
        elif sel == "Draw":
            return "Угловые: Ничья (Х)"
        return f"Угловые: П2 ({a_team})"
    return f"{m_key}: {sel} ({line})"
# ================= ЖУРНАЛ СТАВОК И TELEGRAM =================

class BetJournal:
    HEADERS = [
        "ID_ставки", "Время поиска", "Начало (МСК)", "До старта (ч)", "Турнир", "Лига", "Источник",
        "Матч", "Тип", "Рынок", "Выбор", "Линия", "Ставка", "Вероятность (%)",
        "Справедл. коэф", "Power Коэф", "Мин коэф (+EV)", "РФ БК и Коэф",
        "Закрытие Pin", "До закрытия (мин)", "CLV (%)", "Стим Pin (%)",
        "EV (%)", "Power EV (%)", "Банк (%)", "Итог", "Профит (%)"
    ]

    def __init__(self, filepath):
        self.filepath = filepath
        self.rows = {}
        self._load()

    def _load(self):
        if os.path.exists(self.filepath):
            with open(self.filepath, mode="r", newline="", encoding="utf-8-sig") as f:
                reader = csv.DictReader(f, delimiter=";")
                if reader.fieldnames and "ID_ставки" in reader.fieldnames:
                    for r in reader:
                        full_row = {h: r.get(h, "") for h in self.HEADERS}
                        if not full_row.get("Турнир"):
                            lg = str(full_row.get("Лига", "")).lower()
                            full_row["Турнир"] = "🏆 Кубок" if any(w in lg for w in ("cup", "copa", "pokal", "trophy", "кубок")) else "⚽ Чемпионат"
                        itog_val = str(full_row.get("Итог", "")).strip()
                        m_ld = re.fullmatch(r'(\d+)[:\-](\d+)(?:\s*(?:от|ot))?', itog_val, flags=re.IGNORECASE)
                        if m_ld:
                            has_ot_ld = bool(re.search(r'(?:от|ot)$', itog_val, flags=re.IGNORECASE))
                            _apply_score_to_row(full_row, int(m_ld.group(1)), int(m_ld.group(2)), is_ot=has_ot_ld)
                        self.rows[full_row["ID_ставки"]] = full_row

        # Подтягиваем ручные счета из .xlsx, если пользователь вписал счёт (например "2:1") прямо в Excel
        base_path, _ = os.path.splitext(self.filepath)
        xlsx_path = base_path + ".xlsx"
        if os.path.exists(xlsx_path) and self.rows:
            try:
                wb_in = openpyxl.load_workbook(xlsx_path, data_only=True)
                for sh_name in wb_in.sheetnames:
                    if sh_name.startswith("ROI"):
                        continue
                    ws_in = wb_in[sh_name]
                    rows_iter = list(ws_in.iter_rows(values_only=True))
                    if len(rows_iter) < 2:
                        continue
                    hdr = [str(x or "") for x in rows_iter[0]]
                    if "ID_ставки" in hdr and "Итог" in hdr:
                        id_i = hdr.index("ID_ставки")
                        it_i = hdr.index("Итог")
                        for vals in rows_iter[1:]:
                            b_id = str(vals[id_i] or "").strip()
                            it_v = str(vals[it_i] or "").strip()
                            m_xl = re.fullmatch(r'(\d+)[:\-](\d+)(?:\s*(?:от|ot))?', it_v, flags=re.IGNORECASE)
                            if b_id in self.rows and m_xl:
                                has_ot_xl = bool(re.search(r'(?:от|ot)$', it_v, flags=re.IGNORECASE))
                                _apply_score_to_row(self.rows[b_id], int(m_xl.group(1)), int(m_xl.group(2)), is_ot=has_ot_xl)
            except Exception:
                pass

        if self.rows:
            return
        self.save()

    def save(self, allow_delete=False):
        # 1. Защита от затирания: при обычной работе подгружаем недостающие строки с диска, но при явном удалении — нет
        if not allow_delete and os.path.exists(self.filepath):
            try:
                with open(self.filepath, mode="r", newline="", encoding="utf-8-sig") as f_chk:
                    reader = csv.DictReader(f_chk, delimiter=";")
                    if reader.fieldnames and "ID_ставки" in reader.fieldnames:
                        for old_r in reader:
                            old_id = old_r.get("ID_ставки")
                            if old_id and old_id not in self.rows:
                                full_old = {h: old_r.get(h, "") for h in self.HEADERS}
                                self.rows[old_id] = full_old
            except Exception:
                pass

        # 2. Создаём ежедневную резервную копию журнала на Google Диске перед перезаписью
        if os.path.exists(self.filepath) and self.rows:
            try:
                base_dir = os.path.dirname(os.path.abspath(self.filepath))
                bkp_dir = os.path.join(base_dir, "journal_backups")
                os.makedirs(bkp_dir, exist_ok=True)
                day_tag = datetime.now(MSK_TZ).strftime("%Y-%m-%d")
                bkp_csv = os.path.join(bkp_dir, f"value_bets_ru_log_{day_tag}.csv")
                import shutil
                shutil.copy2(self.filepath, bkp_csv)
            except Exception:
                pass

        # Сортируем записи по дате начала матча (Начало (МСК))
        def _parse_msk_dt(row):
            s = str(row.get("Начало (МСК)", "")).strip()
            try:
                now_dt = datetime.now(MSK_TZ).replace(tzinfo=None)
                dt = datetime.strptime(f"{now_dt.year}.{s}", "%Y.%d.%m %H:%M")
                if now_dt.month == 12 and dt.month == 1:
                    dt = dt.replace(year=now_dt.year + 1)
                elif now_dt.month == 1 and dt.month == 12:
                    dt = dt.replace(year=now_dt.year - 1)
                return dt
            except Exception:
                return datetime.max

        sorted_rows = sorted(self.rows.values(), key=_parse_msk_dt)
        self.rows = {r["ID_ставки"]: r for r in sorted_rows}

        with open(self.filepath, mode="w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=self.HEADERS, delimiter=";")
            writer.writeheader()
            writer.writerows(sorted_rows)

        self._export_excel(sorted_rows)

    def _export_excel(self, sorted_rows):
        base_path, _ = os.path.splitext(self.filepath)
        xlsx_path = base_path + ".xlsx"
        wb = openpyxl.Workbook()
        wb.remove(wb.active)

        headers_xlsx = self.HEADERS + ["Профит Флет (ед.)"]

        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)
        fill_win = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        font_win = Font(color="006100", bold=True)
        fill_loss = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        font_loss = Font(color="9C0006", bold=True)
        fill_void = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
        font_void = Font(color="9C6500", bold=True)

        def _build_category_sheets(rows_subset, bets_title, roi_title):
            ws = wb.create_sheet(title=bets_title)
            ws.append(headers_xlsx)

            for col_idx in range(1, len(headers_xlsx) + 1):
                cell = ws.cell(row=1, column=col_idx)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")

            settled_count = 0
            pending_count = 0
            wins_count = 0.0
            total_bank_staked = 0.0
            total_bank_profit = 0.0
            total_flat_staked = 0.0
            total_flat_profit = 0.0
            total_odds_sum = 0.0
            equity_curve = []
            bk_stats = {}
            timing_stats = {"< 1.5 ч": [0, 0.0, 0.0], "1.5 - 6 ч": [0, 0.0, 0.0], "> 6 ч": [0, 0.0, 0.0]}

            for r_idx, r in enumerate(rows_subset, start=2):
                res_str = str(r.get("Итог", ""))
                try:
                    odds_part, bk_part = str(r.get("РФ БК и Коэф", "0 ")).split(" ", 1)
                    odds = float(str(odds_part).replace(",", "."))
                    bk_name = bk_part.strip("()") or "Неизвестно"
                except Exception:
                    odds, bk_name = 0.0, "Неизвестно"
                try:
                    hrs_before = float(str(r.get("До старта (ч)", 0.0)).replace(",", "."))
                except Exception:
                    hrs_before = 0.0
                try:
                    stake_bank = float(r.get("Банк (%)", 0.0))
                except Exception:
                    stake_bank = 0.0
                try:
                    profit_bank = float(r.get("Профит (%)", 0.0))
                except Exception:
                    profit_bank = 0.0

                profit_flat = 0.0
                row_fill = None
                row_font = None

                if res_str.startswith("Выигрыш"):
                    profit_flat = round(odds - 1.0, 3)
                    row_fill, row_font = fill_win, font_win
                    settled_count += 1
                    wins_count += 1.0
                    total_bank_staked += stake_bank
                    total_bank_profit += profit_bank
                    total_flat_staked += 1.0
                    total_flat_profit += profit_flat
                elif res_str.startswith("Полувыигрыш"):
                    profit_flat = round((odds - 1.0) / 2.0, 3)
                    row_fill, row_font = fill_win, font_win
                    settled_count += 1
                    wins_count += 0.5
                    total_bank_staked += stake_bank
                    total_bank_profit += profit_bank
                    total_flat_staked += 1.0
                    total_flat_profit += profit_flat
                elif res_str.startswith("Проигрыш"):
                    profit_flat = -1.0
                    row_fill, row_font = fill_loss, font_loss
                    settled_count += 1
                    total_bank_staked += stake_bank
                    total_bank_profit += profit_bank
                    total_flat_staked += 1.0
                    total_flat_profit += profit_flat
                elif res_str.startswith("Полупроигрыш"):
                    profit_flat = -0.5
                    row_fill, row_font = fill_loss, font_loss
                    settled_count += 1
                    total_bank_staked += stake_bank
                    total_bank_profit += profit_bank
                    total_flat_staked += 1.0
                    total_flat_profit += profit_flat
                elif res_str.startswith("Возврат"):
                    profit_flat = 0.0
                    row_fill, row_font = fill_void, font_void
                    settled_count += 1
                    total_bank_staked += stake_bank
                    total_flat_staked += 1.0
                else:
                    pending_count += 1
                row_values = [r.get(h, "") for h in self.HEADERS] + [profit_flat if row_fill else 0.0]
                ws.append(row_values)

                if row_fill:
                    total_odds_sum += odds
                    b_d = bk_stats.setdefault(bk_name, [0, 0.0, 0.0])
                    b_d[0] += 1; b_d[1] += stake_bank; b_d[2] += profit_bank
                    t_b = "< 1.5 ч" if hrs_before <= 1.5 else ("1.5 - 6 ч" if hrs_before <= 6.0 else "> 6 ч")
                    timing_stats[t_b][0] += 1; timing_stats[t_b][1] += stake_bank; timing_stats[t_b][2] += profit_bank
                    equity_curve.append((
                        f"{r.get('Начало (МСК)', '')} | {r.get('Матч', '')}",
                        round(total_bank_profit, 2),
                        round(total_flat_profit, 2)
                    ))
                    for c_idx in range(1, len(headers_xlsx) + 1):
                        cell = ws.cell(row=r_idx, column=c_idx)
                        cell.fill = row_fill
                        if c_idx in (23, 24, 25):
                            cell.font = row_font

            ws_stat = wb.create_sheet(title=roi_title)
            roi_bank = (total_bank_profit / total_bank_staked * 100) if total_bank_staked > 0 else 0.0
            roi_flat = (total_flat_profit / total_flat_staked * 100) if total_flat_staked > 0 else 0.0
            winrate = (wins_count / settled_count * 100) if settled_count > 0 else 0.0
            avg_odds = (total_odds_sum / settled_count) if settled_count > 0 else 0.0
            clv_vals = []
            for r_clv in rows_subset:
                try:
                    v_c = float(str(r_clv.get("CLV (%)", "")).replace(",", "."))
                    clv_vals.append(v_c)
                except Exception:
                    pass
            avg_clv = (sum(clv_vals) / len(clv_vals)) if clv_vals else 0.0

            summary_rows = [
                ["Показатель", "Значение"],
                ["Всего ставок во вкладке", len(rows_subset)],
                ["Рассчитано ставок", settled_count],
                ["Ожидают расчёта", pending_count],
                ["Винрейт (%)", round(winrate, 2)],
                ["Средний коэффициент", round(avg_odds, 2)],
                ["Средний CLV (%)", round(avg_clv, 2)],
                ["", ""],
                ["--- СТАТИСТИКА ПО ГРАФЕ БАНК (%) ---", ""],
                ["Оборот (% от банка)", round(total_bank_staked, 2)],
                ["Чистый профит (% от банка)", round(total_bank_profit, 2)],
                ["ROI по графе Банк (%)", round(roi_bank, 2)],
                ["", ""],
                ["--- СТАТИСТИКА ФЛЕТОМ (1 ед. на ставку) ---", ""],
                ["Оборот флетом (ед.)", round(total_flat_staked, 2)],
                ["Чистый профит флетом (ед.)", round(total_flat_profit, 2)],
                ["ROI Флетом (%)", round(roi_flat, 2)],
                ["", ""],
                ["--- РАЗБИВКА ПО БУКМЕКЕРАМ (ROI %) ---", ""],
            ]
            for b_k, (b_c, b_s, b_p) in sorted(bk_stats.items()):
                summary_rows.append([f"{b_k} ({b_c} ст. | профит {b_p:+.2f}%)", f"ROI: {(b_p / b_s * 100.0 if b_s > 0 else 0.0):+.2f}%"])
            summary_rows.extend([["", ""], ["--- РАЗБИВКА ПО ТАЙМИНГУ ДО СТАРТА ---", ""]])
            for t_k, (t_c, t_s, t_p) in timing_stats.items():
                summary_rows.append([f"{t_k} ({t_c} ст. | профит {t_p:+.2f}%)", f"ROI: {(t_p / t_s * 100.0 if t_s > 0 else 0.0):+.2f}%"])
            mkt_stats = {}
            for r_m in rows_subset:
                rs_m = str(r_m.get("Итог", ""))
                if not rs_m.startswith(("Выигрыш", "Полувыигрыш", "Проигрыш", "Полупроигрыш", "Возврат")):
                    continue
                mk_lbl = str(r_m.get("Рынок", "other"))
                try:
                    od_m = float(str(r_m.get("РФ БК и Коэф", "0")).split()[0].replace(",", "."))
                except Exception:
                    od_m = 0.0
                fl_m = (od_m - 1.0) if rs_m.startswith("Выигрыш") else ((od_m - 1.0)/2.0 if rs_m.startswith("Полувыигрыш") else (-1.0 if rs_m.startswith("Проигрыш") else (-0.5 if rs_m.startswith("Полупроигрыш") else 0.0)))
                ms_d = mkt_stats.setdefault(mk_lbl, [0, 0.0])
                ms_d[0] += 1; ms_d[1] += fl_m
            if mkt_stats:
                summary_rows.extend([["", ""], ["--- РАЗБИВКА ПО РЫНКАМ (ФЛЕТ ROI %) ---", ""]])
                for mk_k, (mk_c, mk_p) in sorted(mkt_stats.items()):
                    summary_rows.append([f"{mk_k} ({mk_c} ст. | флет {mk_p:+.2f} ед.)", f"ROI: {(mk_p / mk_c * 100.0 if mk_c > 0 else 0.0):+.2f}%"])
            src_stats = {}
            for r_s in rows_subset:
                rs_s = str(r_s.get("Итог", ""))
                if not rs_s.startswith(("Выигрыш", "Полувыигрыш", "Проигрыш", "Полупроигрыш", "Возврат")):
                    continue
                src_lbl = str(r_s.get("Источник", "Pinnacle Direct"))
                try:
                    st_s = float(str(r_s.get("Банк (%)", 0.0)).replace(",", "."))
                    pr_s = float(str(r_s.get("Профит (%)", 0.0)).replace(",", "."))
                    od_s = float(str(r_s.get("РФ БК и Коэф", "0")).split()[0].replace(",", "."))
                except Exception:
                    st_s, pr_s, od_s = 0.0, 0.0, 0.0
                fl_s = (od_s - 1.0) if rs_s.startswith("Выигрыш") else ((od_s - 1.0)/2.0 if rs_s.startswith("Полувыигрыш") else (-1.0 if rs_s.startswith("Проигрыш") else (-0.5 if rs_s.startswith("Полупроигрыш") else 0.0)))
                ss_d = src_stats.setdefault(src_lbl, [0, 0.0, 0.0, 0.0])
                ss_d[0] += 1; ss_d[1] += st_s; ss_d[2] += pr_s; ss_d[3] += fl_s
            if src_stats:
                summary_rows.extend([["", ""], ["--- РАЗБИВКА ПО ИСТОЧНИКАМ СИГНАЛА ---", ""]])
                for sc_k, (sc_c, sc_st, sc_pr, sc_fl) in sorted(src_stats.items()):
                    roi_str = f"Банк ROI: {(sc_pr / sc_st * 100.0):+.2f}%" if sc_st > 0 else f"Флет ROI: {(sc_fl / sc_c * 100.0 if sc_c > 0 else 0.0):+.2f}%"
                    summary_rows.append([f"{sc_k} ({sc_c} ст. | флет {sc_fl:+.2f} ед.)", roi_str])
            for s_row in summary_rows:
                ws_stat.append(s_row)

            for col_idx in (1, 2):
                c = ws_stat.cell(row=1, column=col_idx)
                c.fill = header_fill
                c.font = header_font

            if equity_curve:
                ws_stat.cell(row=1, column=4, value="№").fill = header_fill
                ws_stat.cell(row=1, column=4).font = header_font
                ws_stat.cell(row=1, column=5, value="Матч").fill = header_fill
                ws_stat.cell(row=1, column=5).font = header_font
                ws_stat.cell(row=1, column=6, value="Банк Профит (%)").fill = header_fill
                ws_stat.cell(row=1, column=6).font = header_font
                ws_stat.cell(row=1, column=7, value="Флет Профит (ед.)").fill = header_fill
                ws_stat.cell(row=1, column=7).font = header_font

                ws_stat.cell(row=2, column=4, value=0)
                ws_stat.cell(row=2, column=5, value="Старт")
                ws_stat.cell(row=2, column=6, value=0.0)
                ws_stat.cell(row=2, column=7, value=0.0)

                for idx_pt, (m_lbl, cum_bank, cum_flat) in enumerate(equity_curve, start=1):
                    r_num = idx_pt + 2
                    ws_stat.cell(row=r_num, column=4, value=idx_pt)
                    ws_stat.cell(row=r_num, column=5, value=m_lbl)
                    ws_stat.cell(row=r_num, column=6, value=cum_bank)
                    ws_stat.cell(row=r_num, column=7, value=cum_flat)

                chart = LineChart()
                chart.title = f"Динамика профита: {bets_title}"
                chart.style = 10
                chart.y_axis.title = "Накопленный профит"
                chart.x_axis.title = "Рассчитанные ставки"
                chart.width = 22
                chart.height = 12

                max_r = len(equity_curve) + 2
                data_ref = Reference(ws_stat, min_col=6, min_row=1, max_col=7, max_row=max_r)
                cats_ref = Reference(ws_stat, min_col=4, min_row=2, max_row=max_r)
                chart.add_data(data_ref, titles_from_data=True)
                chart.set_categories(cats_ref)

                for s_obj, color_hex in zip(chart.series, ("1F4E78", "008000")):
                    s_obj.graphicalProperties.line.solidFill = color_hex
                    s_obj.graphicalProperties.line.width = 28000

                ws_stat.add_chart(chart, "A28")

            for sheet in (ws, ws_stat):
                for col_idx, col in enumerate(sheet.columns, start=1):
                    col_letter = openpyxl.utils.get_column_letter(col_idx)
                    max_len = max((len(str(cell.value or "")) for cell in col), default=10)
                    sheet.column_dimensions[col_letter].width = min(max_len + 4, 42)
            ws.freeze_panes = "A2"

        bask_rows = [r for r in sorted_rows if "🏀" in str(r.get("Лига", "")) or "баскетбол" in str(r.get("Лига", "")).lower()]
        voll_rows = [r for r in sorted_rows if "🏐" in str(r.get("Лига", "")) or "волейбол" in str(r.get("Лига", "")).lower()]
        tenn_rows = [r for r in sorted_rows if "🎾" in str(r.get("Лига", "")) or "теннис" in str(r.get("Лига", "")).lower()]
        hock_rows = [r for r in sorted_rows if "🏒" in str(r.get("Лига", "")) or "хоккей" in str(r.get("Лига", "")).lower()]
        other_sp = set(id(r) for r in (bask_rows + voll_rows + tenn_rows + hock_rows))
        foot_rows = [r for r in sorted_rows if id(r) not in other_sp]

        big_rows = [r for r in foot_rows if r.get("Тип", "Бигмаркет") == "Бигмаркет"]
        small_rows = [r for r in foot_rows if r.get("Тип") == "Смолмаркет"]

        _build_category_sheets(big_rows, "Бигмаркеты", "ROI Бигмаркеты")
        _build_category_sheets(small_rows, "Смолмаркеты", "ROI Смолмаркеты")
        _build_category_sheets(bask_rows, "Баскетбол", "ROI Баскетбол")
        _build_category_sheets(voll_rows, "Волейбол", "ROI Волейбол")
        _build_category_sheets(tenn_rows, "Теннис", "ROI Теннис")
        _build_category_sheets(hock_rows, "Хоккей", "ROI Хоккей")

        wb.save(xlsx_path)

    def add_or_update(self, bet_id, row_dict):
        if bet_id in self.rows:
            return False
        self.rows[bet_id] = row_dict
        return True


def fetch_sofascore_scores(days_back=1):
    """Загружает завершённые матчи (Футбол, Баскетбол, Волейбол) из Sofascore API."""
    scores_list = []
    sofa_events_index = []
    proto = "https" + ":" + "//"
    mirrors = [
        proto + ".".join(["www", "sofascore", "com"]) + "/api/v1/sport",
        proto + ".".join(["api", "sofascore", "com"]) + "/api/v1/sport",
    ]
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36",
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7",
        "Referer": proto + ".".join(["www", "sofascore", "com"]) + "/",
        "Cache-Control": "no-cache"
    }
    now_msk = datetime.now(MSK_TZ)
    blocked_warned = False

    for d in range(days_back + 1):
        dt_str = (now_msk - timedelta(days=d)).strftime("%Y-%m-%d")
        for sp_slug in ("football", "basketball", "volleyball", "tennis", "ice-hockey"):
            data_json = None
            for base_sofa in mirrors:
                try:
                    url = f"{base_sofa}/{sp_slug}/scheduled-events/{dt_str}"
                    px = get_ru_proxies()
                    r = cffi_requests.get(url, headers=headers, proxies=px, impersonate="chrome124", timeout=15) if cffi_requests else requests.get(url, headers=headers, proxies=px, timeout=15)
                    if r.status_code == 200 and "events" in r.text:
                        data_json = r.json()
                        break
                    elif r.status_code in (403, 429) and not blocked_warned:
                        print(f"  ⚠️ Sofascore ({sp_slug}): HTTP {r.status_code} от IP среды (попробуйте указать RU_PROXY)")
                        blocked_warned = True
                except Exception:
                    continue
            if not data_json:
                continue
            for ev in data_json.get("events", []):
                st_type = ev.get("status", {}).get("type", "")
                if st_type != "finished":
                    continue
                h_name = ev.get("homeTeam", {}).get("name")
                a_name = ev.get("awayTeam", {}).get("name")
                if not h_name or not a_name or is_cyber_or_youth(h_name) or is_cyber_or_youth(a_name):
                    continue
                h_sc_obj = ev.get("homeScore", {})
                a_sc_obj = ev.get("awayScore", {})

                if sp_slug == "football":
                    h_sc = h_sc_obj.get("normaltime") if h_sc_obj.get("normaltime") is not None else h_sc_obj.get("current")
                    a_sc = a_sc_obj.get("normaltime") if a_sc_obj.get("normaltime") is not None else a_sc_obj.get("current")
                else:
                    h_sc = h_sc_obj.get("current")
                    a_sc = a_sc_obj.get("current")

                if h_name and a_name and h_sc is not None and a_sc is not None:
                    hc, ac = clean_team_name(h_name), clean_team_name(a_name)
                    scores_list.append((hc, ac, int(h_sc), int(a_sc)))
                    if sp_slug == "football" and ev.get("id"):
                        sofa_events_index.append((hc, ac, ev["id"]))

    print(f"📡 Sofascore: загружено завершённых матчей за {days_back + 1} дн. — {len(scores_list)}")
    return scores_list, sofa_events_index


def fetch_sofascore_match_stats(event_id):
    """Возвращает (home_corners, away_corners, home_yellows, away_yellows) по ID матча на Sofascore."""
    proto = "https" + ":" + "//"
    url = proto + ".".join(["api", "sofascore", "com"]) + f"/api/v1/event/{event_id}/statistics"
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
        "Accept": "application/json"
    }
    try:
        px = get_ru_proxies()
        r = cffi_requests.get(url, headers=headers, proxies=px, impersonate="chrome124", timeout=10) if cffi_requests else requests.get(url, headers=headers, proxies=px, timeout=10)
        if r.status_code != 200:
            return None
        h_corn, a_corn, h_yel, a_yel = None, None, None, None
        for block in r.json().get("statistics", []):
            if block.get("period") != "ALL":
                continue
            for grp in block.get("groups", []):
                for item in grp.get("statisticsItems", []):
                    nm = str(item.get("name", "")).lower()
                    if nm == "corner kicks":
                        h_corn = int(item.get("homeValue", 0))
                        a_corn = int(item.get("awayValue", 0))
                    elif nm == "yellow cards":
                        h_yel = int(item.get("homeValue", 0))
                        a_yel = int(item.get("awayValue", 0))
        return (h_corn, a_corn, h_yel, a_yel)
    except Exception:
        return None


def fetch_fonbet_results(days_back=1):
    """Загружает официальные результаты за последние N дней из Фонбет (Футбол, Баскетбол, Волейбол, Угловые, ЖК)."""
    main_scores = []   # (h_ru_clean, a_ru_clean, hg, ag)
    stat_scores = []   # (h_ru_clean, a_ru_clean, stat_type, hg, ag)
    proto = "https" + ":" + "//"
    mirrors = [
        proto + ".".join(["clientsapi01w", "bk6bba-resources", "com"]) + "/results/results.json.php",
        proto + ".".join(["clientsapi02w", "bk6bba-resources", "com"]) + "/results/results.json.php",
    ]
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Accept": "application/json"
    }
    now_msk = datetime.now(MSK_TZ)

    for d in range(days_back + 1):
        dt_str = (now_msk - timedelta(days=d)).strftime("%Y-%m-%d")
        data = None
        for url in mirrors:
            try:
                r = requests.get(url, params={"locale": "ru", "lineDate": dt_str}, headers=headers, proxies=get_ru_proxies(), timeout=15)
                if r.status_code == 200 and "events" in r.text:
                    data = r.json()
                    break
            except Exception:
                continue
        if not data:
            continue

        ev_by_id = {ev.get("id"): ev for ev in data.get("events", []) if ev.get("id")}
        last_parent_teams = None  # (hc, ac) текущего родительского матча

        sports_map_res = {s.get("id"): str(s.get("name", "")) for s in data.get("sports", [])}
        for ev in data.get("events", []):
            if ev.get("status") != 3:
                continue
            sp_name_res = sports_map_res.get(ev.get("sportId"), "")
            if is_cyber_or_youth(sp_name_res):
                continue
            name = str(ev.get("name", "")).strip()
            score_str = str(ev.get("score", "")).strip()
            base_sc = next(iter(score_str.split(" ")), "")
            if not re.fullmatch(r'\d+:\d+', base_sc):
                continue
            hg_s, ag_s = base_sc.split(":")
            hg, ag = int(hg_s), int(ag_s)

            # Проверяем, является ли строка основным матчем (содержит разделитель команд " – ", " — " или " - ")
            sep_found = None
            for sep_cand in (" – ", " — ", " - "):
                if sep_cand in name:
                    sep_found = sep_cand
                    break

            if sep_found and not ev.get("parentId"):
                if is_cyber_or_youth(name):
                    continue
                h_raw, a_raw = name.split(sep_found, 1)
                hc, ac = clean_team_name(h_raw), clean_team_name(a_raw)
                last_parent_teams = (hc, ac)
                main_scores.append((hc, ac, hg, ag))
                continue

            # Дочерние события статистики: "угловые", "желтые карты" / "жёлтые карточки"
            name_low = name.lower()
            if any(p in name_low for p in ("тайм", "четверть", "сет", "период", "мин")):
                continue

            parent_teams = None
            p_id = ev.get("parentId")
            if p_id and p_id in ev_by_id:
                p_name = str(ev_by_id[p_id].get("name", ""))
                for sep_cand in (" – ", " — ", " - "):
                    if sep_cand in p_name:
                        ph, pa = p_name.split(sep_cand, 1)
                        parent_teams = (clean_team_name(ph), clean_team_name(pa))
                        break
            if not parent_teams:
                parent_teams = last_parent_teams

            if parent_teams:
                hc, ac = parent_teams
                if name_low == "угловые" or name_low.startswith("угловые"):
                    stat_scores.append((hc, ac, "corner", hg, ag))
                elif "желтые карт" in name_low or "жёлтые карт" in name_low:
                    stat_scores.append((hc, ac, "card", hg, ag))

    print(f"📡 Фонбет Результаты: загружено завершённых матчей за {days_back + 1} дн. — {len(main_scores)} (угловые/ЖК: {len(stat_scores)})")
    return main_scores, stat_scores



def fetch_backup_scores(days_back=3):
    """Загружает финальные счета за последние N дней из ESPN и TheSportsDB (Футбол + Баскетбол)."""
    scores_by_date = []
    proto = "https" + ":" + "//"
    base_espn = proto + ".".join(["site", "api", "espn", "com"]) + "/apis/site/v2/sports/soccer/all/scoreboard"
    base_tsdb = proto + ".".join(["www", "thesportsdb", "com"]) + "/api/v1/json/3/eventsday.php"
    now_msk = datetime.now(MSK_TZ)

    for d in range(days_back + 1):
        target_dt = now_msk - timedelta(days=d)
        dt_espn = target_dt.strftime("%Y%m%d")
        dt_tsdb = target_dt.strftime("%Y-%m-%d")

        # 1. ESPN Футбол
        try:
            r = requests.get(base_espn, params={"dates": dt_espn, "limit": "500"}, timeout=15)
            if r.status_code == 200:
                for ev in r.json().get("events", []):
                    if not ev.get("status", {}).get("type", {}).get("completed", False):
                        continue
                    comps = ev.get("competitions", [])
                    if not comps:
                        continue
                    first_comp = comps if isinstance(comps, dict) else next(iter(comps), {})
                    competitors = first_comp.get("competitors", []) if isinstance(first_comp, dict) else []
                    h_name, a_name, h_sc, a_sc = None, None, None, None
                    for c in competitors:
                        if c.get("homeAway") == "home":
                            h_name = c.get("team", {}).get("displayName") or c.get("team", {}).get("name")
                            h_sc = c.get("score")
                        elif c.get("homeAway") == "away":
                            a_name = c.get("team", {}).get("displayName") or c.get("team", {}).get("name")
                            a_sc = c.get("score")
                    if h_name and a_name and h_sc is not None and a_sc is not None:
                        scores_by_date.append((clean_team_name(h_name), clean_team_name(a_name), int(h_sc), int(a_sc)))
        except Exception:
            pass

        # 2. ESPN Баскетбол (NBA, Евролига, Еврокубок, Испания, Италия, Германия, Франция, NCAA)
        bask_paths = (
            "basketball/nba",
            "basketball/mens-college-basketball",
            "basketball/eur.euroleague",
            "basketball/eur.eurocup",
            "basketball/esp.1",
            "basketball/ita.1",
            "basketball/ger.1",
            "basketball/fra.1",
        )
        for b_path in bask_paths:
            try:
                b_url = proto + ".".join(["site", "api", "espn", "com"]) + f"/apis/site/v2/sports/{b_path}/scoreboard"
                rb = requests.get(b_url, params={"dates": dt_espn, "limit": "300"}, timeout=10)
                if rb.status_code == 200:
                    for ev in rb.json().get("events", []):
                        if not ev.get("status", {}).get("type", {}).get("completed", False):
                            continue
                        comps = ev.get("competitions", [])
                        if not comps:
                            continue
                        first_comp = comps if isinstance(comps, dict) else next(iter(comps), {})
                        competitors = first_comp.get("competitors", []) if isinstance(first_comp, dict) else []
                        h_name, a_name, h_sc, a_sc = None, None, None, None
                        for c in competitors:
                            if c.get("homeAway") == "home":
                                h_name = c.get("team", {}).get("displayName") or c.get("team", {}).get("name")
                                h_sc = c.get("score")
                            elif c.get("homeAway") == "away":
                                a_name = c.get("team", {}).get("displayName") or c.get("team", {}).get("name")
                                a_sc = c.get("score")
                        if h_name and a_name and h_sc is not None and a_sc is not None:
                            scores_by_date.append((clean_team_name(h_name), clean_team_name(a_name), int(h_sc), int(a_sc)))
            except Exception:
                continue

        # 2.5 ESPN Хоккей (NHL)
        try:
            h_url = proto + ".".join(["site", "api", "espn", "com"]) + "/apis/site/v2/sports/hockey/nhl/scoreboard"
            rh = requests.get(h_url, params={"dates": dt_espn, "limit": "200"}, timeout=10)
            if rh.status_code == 200:
                for ev in rh.json().get("events", []):
                    if not ev.get("status", {}).get("type", {}).get("completed", False):
                        continue
                    comps = ev.get("competitions", [])
                    if not comps:
                        continue
                    first_comp = comps if isinstance(comps, dict) else next(iter(comps), {})
                    competitors = first_comp.get("competitors", []) if isinstance(first_comp, dict) else []
                    h_name, a_name, h_sc, a_sc = None, None, None, None
                    for c in competitors:
                        if c.get("homeAway") == "home":
                            h_name = c.get("team", {}).get("displayName") or c.get("team", {}).get("name")
                            h_sc = c.get("score")
                        elif c.get("homeAway") == "away":
                            a_name = c.get("team", {}).get("displayName") or c.get("team", {}).get("name")
                            a_sc = c.get("score")
                    if h_name and a_name and h_sc is not None and a_sc is not None:
                        scores_by_date.append((clean_team_name(h_name), clean_team_name(a_name), int(h_sc), int(a_sc)))
        except Exception:
            pass

        # 3. TheSportsDB (Футбол + Баскетбол + Хоккей)
        for sp_tsdb in ("Soccer", "Basketball", "Ice Hockey"):
            try:
                r2 = requests.get(base_tsdb, params={"d": dt_tsdb, "s": sp_tsdb}, timeout=15)
                if r2.status_code == 200:
                    events_tsdb = r2.json().get("events") or []
                    for ev in events_tsdb:
                        h_name = ev.get("strHomeTeam")
                        a_name = ev.get("strAwayTeam")
                        h_sc = ev.get("intHomeScore")
                        a_sc = ev.get("intAwayScore")
                        status = str(ev.get("strStatus", "")).lower()
                        if h_name and a_name and h_sc is not None and a_sc is not None:
                            valid_st = ("match finished", "ft", "finished", "") if sp_tsdb == "Soccer" else ("match finished", "ft", "aet", "aot", "finished", "")
                            if status in valid_st:
                                scores_by_date.append((clean_team_name(h_name), clean_team_name(a_name), int(h_sc), int(a_sc)))
            except Exception:
                pass

    return scores_by_date


def find_score_for_row(r, m_id, settled_map, backup_scores, fon_main_scores=None):
    if m_id in settled_map:
        return settled_map[m_id]
    match_str = str(r.get("Матч", ""))
    if " — " not in match_str:
        return None
    h_raw, a_raw = match_str.split(" — ", 1)
    h_clean, a_clean = clean_team_name(h_raw), clean_team_name(a_raw)

    for bh, ba, hg, ag in backup_scores:
        sc_h = max(fuzz.token_sort_ratio(h_clean, bh), fuzz.token_set_ratio(h_clean, bh))
        sc_a = max(fuzz.token_sort_ratio(a_clean, ba), fuzz.token_set_ratio(a_clean, ba))
        if sc_h >= 72 and sc_a >= 72:
            return (h_raw, a_raw, hg, ag)

    if fon_main_scores:
        h_ru = clean_team_name(transliterate_en_to_ru(h_raw))
        a_ru = clean_team_name(transliterate_en_to_ru(a_raw))
        for fh, fa, hg, ag in fon_main_scores:
            sc_h = max(fuzz.token_sort_ratio(h_ru, fh), fuzz.token_set_ratio(h_ru, fh))
            sc_a = max(fuzz.token_sort_ratio(a_ru, fa), fuzz.token_set_ratio(a_ru, fa))
            if sc_h >= 74 and sc_a >= 74:
                return (h_raw, a_raw, hg, ag)
    return None


def _is_match_finished_by_time(row, min_elapsed_minutes=95):
    s = str(row.get("Начало (МСК)", "")).strip()
    try:
        now_msk = datetime.now(MSK_TZ).replace(tzinfo=None)
        dt = datetime.strptime(f"{now_msk.year}.{s}", "%Y.%d.%m %H:%M")
        if now_msk.month == 12 and dt.month == 1:
            dt = dt.replace(year=now_msk.year + 1)
        elif now_msk.month == 1 and dt.month == 12:
            dt = dt.replace(year=now_msk.year - 1)
        return (dt + timedelta(minutes=min_elapsed_minutes)) <= now_msk
    except Exception:
        return False


def settle_results(journal, settled_map):
    pending_rows = [
        r for r in journal.rows.values()
        if r["Итог"] == "Ожидает" and r.get("Тип", "Бигмаркет") == "Бигмаркет" and _is_match_finished_by_time(r, 95)
    ]
    pending_small = [
        r for r in journal.rows.values()
        if r.get("Тип") == "Смолмаркет" and r.get("Итог") in ("Ожидает", "Ручной расчёт") and _is_match_finished_by_time(r, 105)
    ]
    if not pending_rows and not pending_small:
        return

    backup_scores = fetch_backup_scores(days_back=1)
    fon_main_scores, fon_stat_scores = fetch_fonbet_results(days_back=1)
    sofa_scores, sofa_index = fetch_sofascore_scores(days_back=1)
    backup_scores.extend(sofa_scores)
    settled = 0
    for r in pending_rows:
        m_id, _ = r["ID_ставки"].split("_", 1)
        res_tuple = find_score_for_row(r, m_id, settled_map, backup_scores, fon_main_scores)
        if res_tuple:
            _, _, hg, ag = res_tuple
            _apply_score_to_row(r, hg, ag)
            settled += 1

    # Авторасчёт смолмаркетов (угловые и ЖК) по статистике Sofascore
    stats_cache = {}
    sofa_small_cnt = 0
    for r in journal.rows.values():
        if r.get("Тип") != "Смолмаркет" or r.get("Итог") not in ("Ожидает", "Ручной расчёт") or not _is_match_finished_by_time(r, 105):
            continue
        if " — " not in str(r.get("Матч", "")):
            continue
        h_t, a_t = str(r["Матч"]).split(" — ", 1)
        hc, ac = clean_team_name(h_t), clean_team_name(a_t)
        matched_ev_id = None
        for sh, sa, ev_id in sofa_index:
            sc1 = max(fuzz.token_sort_ratio(hc, sh), fuzz.token_set_ratio(hc, sh))
            sc2 = max(fuzz.token_sort_ratio(ac, sa), fuzz.token_set_ratio(ac, sa))
            if sc1 >= 72 and sc2 >= 72:
                matched_ev_id = ev_id
                break
        if not matched_ev_id:
            continue
        if matched_ev_id not in stats_cache:
            stats_cache[matched_ev_id] = fetch_sofascore_match_stats(matched_ev_id)
        st_tuple = stats_cache[matched_ev_id]
        if not st_tuple:
            continue
        h_corn, a_corn, h_yel, a_yel = st_tuple
        mkt = r.get("Рынок", "")
        if "corner" in mkt and h_corn is not None and a_corn is not None:
            _apply_score_to_row(r, h_corn, a_corn)
            sofa_small_cnt += 1
        elif "card" in mkt and h_yel is not None and a_yel is not None:
            _apply_score_to_row(r, h_yel, a_yel)
            sofa_small_cnt += 1
    for r in journal.rows.values():
        if r.get("Тип") != "Смолмаркет" or r.get("Итог") not in ("Ожидает", "Ручной расчёт") or not _is_match_finished_by_time(r, 105):
            continue
        if " — " not in str(r.get("Матч", "")):
            continue
        h_t, a_t = str(r["Матч"]).split(" — ", 1)
        h_ru = clean_team_name(transliterate_en_to_ru(h_t))
        a_ru = clean_team_name(transliterate_en_to_ru(a_t))
        mkt = r.get("Рынок", "")
        need_type = "corner" if "corner" in mkt else ("card" if "card" in mkt else "")
        if not need_type:
            continue
        for fh, fa, st_t, hg, ag in fon_stat_scores:
            if st_t != need_type:
                continue
            sc1 = max(fuzz.token_sort_ratio(h_ru, fh), fuzz.token_set_ratio(h_ru, fh))
            sc2 = max(fuzz.token_sort_ratio(a_ru, fa), fuzz.token_set_ratio(a_ru, fa))
            if sc1 >= 74 and sc2 >= 74:
                _apply_score_to_row(r, hg, ag)
                sofa_small_cnt += 1
                break

    if sofa_small_cnt > 0:
        print(f"💎 Авторасчёт смолмаркетов (Фонбет/Sofascore): закрыто ставок — {sofa_small_cnt}")
        journal.save()
    if settled > 0:
        journal.save()
        print(f"🏁 Автоматически рассчитано завершившихся ставок (бигмаркеты): {settled}")


def update_closing_lines(journal, pin_events):
    """Обновляет линию закрытия Pinnacle (без маржи) и CLV (%) для неначавшихся ставок в журнале."""
    if not journal.rows or not pin_events:
        return
    pin_by_id = {str(ev["id"]): ev for ev in pin_events}
    now_utc = datetime.now(timezone.utc)
    updated = 0
    for bet_id, r in journal.rows.items():
        if r.get("Итог") not in ("Ожидает", "Ручной расчёт"):
            continue
        m_id = bet_id.split("_", 1)[0]
        ev = pin_by_id.get(m_id)
        if not ev:
            continue
        mkt = r.get("Рынок", "")
        sel = r.get("Выбор", "")
        try:
            line = float(str(r.get("Линия", 0.0)).replace(",", "."))
            ru_odds = float(str(r.get("РФ БК и Коэф", "0")).split()[0].replace(",", "."))
        except Exception:
            continue
        p_close = get_devig_prob_pinnacle(ev["markets"], mkt, sel, line, ev["h_team"], ev["a_team"])
        if p_close and p_close > 0.01 and ru_odds > 1.0:
            close_fair = round(1.0 / p_close, 2)
            clv_pct = round(((ru_odds / close_fair) - 1.0) * 100.0, 2)
            mins_left = max(0, int(round((ev["start_dt"] - now_utc).total_seconds() / 60.0)))
            if r.get("Закрытие Pin") != close_fair or r.get("CLV (%)") != clv_pct or r.get("До закрытия (мин)") != mins_left:
                r["Закрытие Pin"] = close_fair
                r["До закрытия (мин)"] = mins_left
                r["CLV (%)"] = clv_pct
                updated += 1
    if updated > 0:
        print(f"📉 Обновлена линия закрытия (CLV) Pinnacle для {updated} активных ставок.")


def send_daily_summary_max(journal):
    """Отправляет в MAX ежедневную сводку результатов (1 раз в сутки после DAILY_SUMMARY_HOUR_MSK)."""
    if not journal.rows:
        return
    now_msk = datetime.now(MSK_TZ)
    if now_msk.hour < DAILY_SUMMARY_HOUR_MSK:
        return

    base_dir = os.path.dirname(os.path.abspath(journal.filepath))
    flag_file = os.path.join(base_dir, "last_summary_date.txt")
    today_tag = now_msk.strftime("%Y-%m-%d")

    if os.path.exists(flag_file):
        try:
            with open(flag_file, "r", encoding="utf-8") as f:
                if f.read().strip() == today_tag:
                    return
        except Exception:
            pass

    df_j = pd.DataFrame(journal.rows.values())
    df_j["Профит (%)"] = pd.to_numeric(df_j["Профит (%)"], errors="coerce").fillna(0.0)
    df_j["Банк (%)"] = pd.to_numeric(df_j["Банк (%)"], errors="coerce").fillna(0.0)

    pending_cnt = len(df_j[df_j["Итог"].isin(["Ожидает", "Ручной расчёт"])])
    settled_df = df_j[~df_j["Итог"].isin(["Ожидает", "Ручной расчёт"])].copy()
    if settled_df.empty:
        return

    # Считаем профит флетом по всей базе
    def _calc_flat(row):
        res = str(row.get("Итог", ""))
        try:
            odd = float(str(row.get("РФ БК и Коэф", "0")).split()[0].replace(",", "."))
        except Exception:
            odd = 0.0
        if res.startswith("Выигрыш"):
            return odd - 1.0
        if res.startswith("Полувыигрыш"):
            return (odd - 1.0) / 2.0
        if res.startswith("Проигрыш"):
            return -1.0
        if res.startswith("Полупроигрыш"):
            return -0.5
        return 0.0

    settled_df["Флет"] = settled_df.apply(_calc_flat, axis=1)

    # Фильтруем матчи за сегодняшнюю дату (ДД.ММ)
    today_dm = now_msk.strftime("%d.%m")
    today_df = settled_df[settled_df["Начало (МСК)"].astype(str).str.startswith(today_dm)]

    t_cnt = len(today_df)
    t_wins = today_df["Итог"].str.startswith(("Выигрыш", "Полувыигрыш")).sum()
    t_loss = today_df["Итог"].str.startswith(("Проигрыш", "Полупроигрыш")).sum()
    t_void = today_df["Итог"].str.startswith("Возврат").sum()
    t_prof_bank = today_df["Профит (%)"].sum()
    t_prof_flat = today_df["Флет"].sum()

    # Общая статистика за всё время
    all_cnt = len(settled_df)
    all_wins = settled_df["Итог"].str.startswith("Выигрыш").sum() + 0.5 * settled_df["Итог"].str.startswith("Полувыигрыш").sum()
    winrate = (all_wins / all_cnt * 100) if all_cnt > 0 else 0.0
    tot_staked = settled_df["Банк (%)"].sum()
    tot_prof_bank = settled_df["Профит (%)"].sum()
    tot_prof_flat = settled_df["Флет"].sum()
    roi_bank = (tot_prof_bank / tot_staked * 100) if tot_staked > 0 else 0.0
    roi_flat = (tot_prof_flat / all_cnt * 100) if all_cnt > 0 else 0.0

    msg = (
        f"📈 ИТОГИ ДНЯ ({now_msk.strftime('%d.%m.%Y')}) | GRAYS ALMANAC\n"
        + ("─" * 22) + "\n"
        f"📅 За сегодня ({t_cnt} ст.): +{t_wins} / ={t_void} / -{t_loss}\n"
        f"💰 Профит дня: {t_prof_bank:+.2f}% банка ({t_prof_flat:+.2f} ед. флет)\n"
        + ("─" * 22) + "\n"
        f"🏆 ОБЩАЯ СТАТИСТИКА ({all_cnt} ст. | в игре: {pending_cnt})\n"
        f"🎯 Винрейт: {winrate:.1f}%\n"
        f"🏦 Банк: {tot_prof_bank:+.2f}% (ROI: {roi_bank:+.2f}%)\n"
        f"📊 Флет: {tot_prof_flat:+.2f} ед. (ROI: {roi_flat:+.2f}%)"
    )
    send_tg(msg)
    base_p, _ = os.path.splitext(journal.filepath)
    send_file_max(
        base_p + ".xlsx",
        caption=f"📊 Актуальный Excel-журнал ставок на {now_msk.strftime('%d.%m.%Y')}",
    )
    try:
        with open(flag_file, "w", encoding="utf-8") as f:
            f.write(today_tag)
        print("📨 Вечерняя сводка статистики и Excel отправлены в MAX.")
    except Exception:
        pass


def send_file_max(filepath, caption=""):
    """Загружает Excel/CSV файл на сервер MAX и отправляет его пользователю в чат."""
    if (
        "ВАШ_ТОКЕН" in MAX_BOT_TOKEN
        or not MAX_BOT_TOKEN.strip()
        or not os.path.exists(filepath)
    ):
        return False
    token_hdr = {"Authorization": MAX_BOT_TOKEN.strip()}
    px = get_max_proxies()
    api_base = "https://" + ".".join(["platform-api", "max", "ru"])
    try:
        r_up = requests.post(
            f"{api_base}/uploads",
            headers=token_hdr,
            params={"type": "file"},
            proxies=px,
            timeout=15,
        )
        if r_up.status_code != 200:
            print(f"  ⚠️ MAX Upload URL HTTP {r_up.status_code}: {r_up.text[:150]}")
            return False
        upload_url = r_up.json().get("url")
        if not upload_url:
            return False

        fname = os.path.basename(filepath)
        with open(filepath, "rb") as f_obj:
            r_file = requests.post(
                upload_url,
                headers=token_hdr,
                files={
                    "data": (
                        fname,
                        f_obj,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                },
                proxies=px,
                timeout=30,
            )
        if r_file.status_code != 200:
            print(f"  ⚠️ MAX File Push HTTP {r_file.status_code}: {r_file.text[:150]}")
            return False
        file_payload = r_file.json()

        body = {
            "text": caption,
            "attachments": [{"type": "file", "payload": file_payload}],
        }
        r_msg = requests.post(
            f"{api_base}/messages",
            headers={**token_hdr, "Content-Type": "application/json"},
            params={"user_id": int(str(MAX_USER_ID).strip())},
            json=body,
            proxies=px,
            timeout=15,
        )
        if r_msg.status_code == 200:
            print(f"📎 Файл {fname} успешно отправлен в MAX.")
            return True
        else:
            print(f"  ⚠️ MAX Send File HTTP {r_msg.status_code}: {r_msg.text[:150]}")
            return False
    except Exception as e:
        print(f"  ⚠️ MAX File API ошибка: {e}")
        return False


def send_tg(text):
    """Отправляет уведомления о найденных валуях в мессенджер MAX (Grays Sports Almanac)."""
    if "ВАШ_ТОКЕН" in MAX_BOT_TOKEN or not MAX_BOT_TOKEN.strip():
        return
    url = "https://" + ".".join(["platform-api", "max", "ru"]) + "/messages"
    headers = {"Authorization": MAX_BOT_TOKEN.strip(), "Content-Type": "application/json"}
    params = {"user_id": int(str(MAX_USER_ID).strip())}
    try:
        r = requests.post(url, headers=headers, params=params, json={"text": text}, proxies=get_max_proxies(), timeout=10)
        if r.status_code != 200:
            print(f"  ⚠️ MAX API: HTTP {r.status_code} | {r.text[:150]}")
    except Exception as e:
        print(f"  ⚠️ MAX API: ошибка отправки ({e})")


# ================= ГЛАВНЫЙ ЗАПУСК =================

def detect_new_ru_events(all_ru_events, cache_path):
    """Определяет события, впервые появившиеся в линии Фонбет и Бетсити с прошлого запуска."""
    is_first_run = not os.path.exists(cache_path)
    seen = {}
    if not is_first_run:
        try:
            with open(cache_path, "r", encoding="utf-8") as f:
                seen = json.load(f)
        except Exception:
            seen = {}

    now_ts = time.time()
    # Чистим старые записи (> 5 дней)
    seen = {k: v for k, v in seen.items() if now_ts - v < 5 * 86400}

    new_events = []
    new_keys_set = set()
    for ev in all_ru_events:
        ev_id = ev.get("event_id")
        if not ev_id:
            continue
        key = f"{ev['bookie']}_{ev_id}"
        if key not in seen:
            seen[key] = now_ts
            if not is_first_run:
                new_events.append(ev)
                new_keys_set.add(key)

    try:
        with open(cache_path, "w", encoding="utf-8") as f:
            json.dump(seen, f, ensure_ascii=False)
    except Exception:
        pass

    if is_first_run:
        print(f"🆕 Трекер новинок линии: первичная база наполнена ({len(seen)} событий Фонбет/Бетсити).")
    else:
        print(f"🆕 Свежедобавленных матчей в линии Фонбет/Бетсити с прошлого запуска: {len(new_events)}")
        if new_events:
            log_csv = os.path.join(os.path.dirname(os.path.abspath(cache_path)), "line_openings_log.csv")
            file_exists = os.path.exists(log_csv)
            now_msk_dt = datetime.now(MSK_TZ)
            try:
                with open(log_csv, mode="a", newline="", encoding="utf-8-sig") as lf:
                    writer = csv.writer(lf, delimiter=";")
                    if not file_exists:
                        writer.writerow(["Обнаружено_МСК", "Час_выхода_МСК", "БК", "Матч", "Начало_МСК", "За_сколько_часов_до_старта"])
                    for nev in new_events:
                        st_ts = nev.get("start_ts", 0)
                        if st_ts and st_ts > now_ts:
                            hours_before = round((st_ts - now_ts) / 3600.0, 2)
                            st_str = datetime.fromtimestamp(st_ts, MSK_TZ).strftime("%d.%m %H:%M")
                        else:
                            hours_before = 0.0
                            st_str = ""
                        writer.writerow([
                            now_msk_dt.strftime("%d.%m.%Y %H:%M"),
                            now_msk_dt.hour,
                            nev.get("bookie", ""),
                            f"{nev.get('home', '')} — {nev.get('away', '')}",
                            st_str,
                            hours_before
                        ])
            except Exception:
                pass
    return new_events, new_keys_set


def get_market_correlation_group(m_key, sel, h_team, a_team):
    """Возвращает группу корреляции исхода, чтобы не дублировать зависимые ставки на один матч."""
    if "corner" in m_key:
        return "corners"
    if "card" in m_key:
        return "cards"
    if m_key in ("h2h", "h2h_ot", "spreads", "spreads_ot"):
        if sel == h_team:
            return "side_home"
        if sel == a_team:
            return "side_away"
        return "draw"
    if m_key == "team_totals_home":
        return "side_home"
    if m_key == "team_totals_away":
        return "side_away"
    if m_key in ("totals", "totals_ot", "btts"):
        return "totals_btts"
    return m_key


def run_scanner():
    from concurrent.futures import ThreadPoolExecutor
    t_start_fetch = time.time()
    with ThreadPoolExecutor(max_workers=4) as executor:
        fut_fon = executor.submit(fetch_fonbet_lines)
        fut_bc = executor.submit(fetch_betcity_lines)
        fut_mb = executor.submit(fetch_marathon_lines)
        fut_pin = executor.submit(fetch_pinnacle_football)

        all_ru_events = fut_fon.result() + fut_bc.result() + fut_mb.result()
        settled_map, pin_events = fut_pin.result()

    print(f"⚡ Все 4 линии собраны параллельно за {round(time.time() - t_start_fetch, 2)} сек!")
    if not all_ru_events:
        print("❌ Не удалось загрузить линию ни из одной российской БК. Проверьте интернет или RU_PROXY.")
        return

    base_log_dir = os.path.dirname(os.path.abspath(LOG_FILE))
    seen_ev_path = os.path.join(base_log_dir, "seen_ru_events.json")
    pin_hist_path = os.path.join(base_log_dir, "pin_history.json")
    pin_history = load_pin_history(pin_hist_path)
    fresh_ru_events, fresh_keys = detect_new_ru_events(all_ru_events, seen_ev_path)
    for ev in all_ru_events:
        ev["_is_new_line"] = f"{ev['bookie']}_{ev.get('event_id')}" in fresh_keys

    if fresh_ru_events and NOTIFY_NEW_RU_EVENTS:
        lines_msg = [f"🆕 НОВЫЕ МАТЧИ В ЛИНИИ РФ БК ({len(fresh_ru_events)} шт.)", "─" * 22]
        for fev in fresh_ru_events[:25]:
            st_t = datetime.fromtimestamp(fev["start_ts"], MSK_TZ).strftime("%d.%m %H:%M") if fev.get("start_ts") else ""
            lines_msg.append(f"• [{fev['bookie']}] {fev['home']} — {fev['away']} ({st_t} МСК)")
        if len(fresh_ru_events) > 25:
            lines_msg.append(f"... и ещё {len(fresh_ru_events) - 25} матчей")
        send_tg("\n".join(lines_msg))
    if not pin_events:
        print("❌ Не удалось загрузить линию Pinnacle. Проверьте интернет или PINNACLE_PROXY.")
        return

    journal = BetJournal(LOG_FILE)
    new_alerts = []
    display_table = []
    matched_matches_count = 0
    pin_small_matches = 0
    ru_small_overlap = 0
    small_debug_list = []
    SMALL_KEYS = {"alternate_totals_corners", "alternate_totals_cards", "corners_1x2", "corners_spreads", "corners_team_totals_home", "corners_team_totals_away"}

    now_check_utc = datetime.now(timezone.utc)
    top_mins_list = []
    cum_profit_pct = sum(float(r.get("Профит (%)", 0.0) or 0.0) for r in journal.rows.values() if r.get("Итог") not in ("Ожидает", "Ручной расчёт"))
    current_bank_rub = max(5000.0, START_BANK * (1.0 + cum_profit_pct / 100.0))
    for ev in pin_events:
        mins_to_start = (ev["start_dt"] - now_check_utc).total_seconds() / 60.0
        is_top6_window = (ev.get("sport", "⚽ Футбол") == "⚽ Футбол") and is_top6_value_league(ev["country"], ev["league_name"])
        max_mins_window = (DAYS_AHEAD * 1440) if is_top6_window else 1440
        if not (15 <= mins_to_start <= max_mins_window):
            continue
        h_team, a_team = ev["h_team"], ev["a_team"]
        is_women_ev = is_womens_team(h_team) or is_womens_team(a_team) or ("women" in f"{ev['country']} {ev['league_name']}".lower())
        start_dt = ev["start_dt"]
        start_msk = start_dt.astimezone(MSK_TZ).strftime("%d.%m %H:%M")

        ru_quotes, is_matched = find_best_ru_quotes(h_team, a_team, start_dt, all_ru_events)
        has_pin_small = any(mk in SMALL_KEYS for (mk, _) in ev["markets"].keys())
        if has_pin_small:
            pin_small_matches += 1
        if not is_matched or not ru_quotes:
            continue
        matched_matches_count += 1
        if has_pin_small and any(mk in SMALL_KEYS for (mk, _, _) in ru_quotes.keys()):
            ru_small_overlap += 1

        sp_icon = ev.get("sport", "⚽ Футбол")
        if sp_icon == "⚽ Футбол":
            lg_cfg = resolve_league_config(ev["league_name"], ev["country"])
        else:
            raw_lg = f"{ev['country']}: {ev['league_name']}" if ev["country"] else ev["league_name"]
            lg_cfg = {"name": f"{sp_icon} | {raw_lg}", "of_code": None, "rho": -0.12}
        full_lg_str = f"{ev['country']} {ev['league_name']}".lower()
        cup_markers = ("cup", "copa", "pokal", "trophy", "taça", "taca", "coupe", "coppa", "кубок", "supercup", "shield")
        tourn_type = "🏆 Кубок" if any(m in full_lg_str for m in cup_markers) else "⚽ Чемпионат"
        is_top6_lg = (sp_icon == "⚽ Футбол") and is_top6_value_league(ev["country"], ev["league_name"])
        if is_top6_lg:
            top_mins_list.append(mins_to_start)
        # Используется только модель Pinnacle Direct

        match_candidates = []
        # Стоп-лиги с высокой дисперсией и мелкий теннис ITF
        if any(bad_lg in lg_cfg["name"] for bad_lg in ("Mexico - Liga TDP", "Philippines - PFL")):
            continue
        if sp_icon == "🎾 Теннис":
            lg_low_t = lg_cfg["name"].lower()
            if not ("atp" in lg_low_t or "wta" in lg_low_t) or "challenger" in lg_low_t or "itf" in lg_low_t:
                continue

        for (m_key, sel, line), (odds, ru_bookie, ru_ev_id, is_new_line) in ru_quotes.items():
            is_small = m_key in SMALL_KEYS
            is_top6_h2h = is_top6_lg and (m_key == "h2h")

            min_o = TOP6_H2H_MIN_ODDS if is_top6_h2h else (1.35 if m_key == "dc" else MIN_ODDS)
            max_o = TOP6_H2H_MAX_ODDS if is_top6_h2h else (SMALL_MAX_ODDS if is_small else MAX_ODDS)
            if not (min_o <= odds <= max_o):
                continue

            is_real_football = (sp_icon == "⚽ Футбол") and is_top6_lg and (m_key in ("h2h", "totals", "dc")) and not is_small
            is_real_basketball = (sp_icon == "🏀 Баскетбол") and (m_key in ("totals", "totals_ot"))
            is_shadow_sport = not (is_real_football or is_real_basketball)
            if is_shadow_sport and not ENABLE_OTHER_SPORTS_SHADOW:
                continue

            # Стоп-рынки: ничьи, ТБ угловых, футбол ТБ 3.5
            if sel == "Draw":
                continue
            if sp_icon == "⚽ Футбол" and m_key == "totals" and sel == "Over" and line == 3.5:
                continue
            is_small = m_key in SMALL_KEYS
            if is_small and not ENABLE_SMALL_MARKETS:
                continue

            ev_val, prob = -1.0, 0.0
            source_tag = "Pinnacle Direct"

            p_pin = get_devig_prob_pinnacle(ev["markets"], m_key, sel, line, h_team, a_team, max_margin=(1.09 if is_small else 1.045))
            if p_pin is None:
                continue
            hours_to_start = round(mins_to_start / 60.0, 2)
            is_steam, steam_shift_pct = detect_pinnacle_steam(pin_history, ev["id"], m_key, sel, line, p_pin)
            prob = p_pin
            ev_val = (prob * odds) - 1.0
            source_tag = "Pinnacle Steam" if is_steam else "Pinnacle Direct"
            max_ev_curr = STEAM_MAX_EV if is_steam else (TOP6_H2H_MAX_EV if is_top6_h2h else MAX_EV)
            if not is_small:
                if is_shadow_sport:
                    min_ev_thresh, kelly_frac = MIN_EV, 0.0
                    source_tag = "Shadow Test"
                elif is_top6_h2h:
                    min_ev_thresh, kelly_frac = MIN_EV, KELLY_FRACTION
                    source_tag = "Pinnacle Top6 Steam" if is_steam else "Pinnacle Top6 Value"
                elif ENABLE_DYNAMIC_TIMING and not is_steam:
                    if hours_to_start > EARLY_HOURS_THRESHOLD:
                        min_ev_thresh, kelly_frac = EARLY_MIN_EV, KELLY_FRACTION * EARLY_KELLY_MULT
                    elif hours_to_start > MID_HOURS_THRESHOLD:
                        min_ev_thresh, kelly_frac = MID_MIN_EV, KELLY_FRACTION * MID_KELLY_MULT
                    else:
                        min_ev_thresh, kelly_frac = MIN_EV, KELLY_FRACTION
                else:
                    min_ev_thresh, kelly_frac = MIN_EV, KELLY_FRACTION
                bet_type = "Бигмаркет"
                status_init = "Ручной расчёт" if ((sp_icon == "🏒 Хоккей" and m_key == "h2h") or (sp_icon == "🎾 Теннис" and m_key != "h2h")) else "Ожидает"
            else:
                small_debug_list.append((ev_val, f"{h_team} — {a_team}", format_market_label(m_key, sel, line, h_team, a_team), odds, ru_bookie, round(1.0 / prob, 2), ru_ev_id, m_key, ("home" if sel == h_team else ("away" if sel == a_team else sel)), line, prob))
                min_ev_thresh, kelly_frac, bet_type, status_init = SMALL_MIN_EV, SMALL_KELLY_FRACTION, "Смолмаркет", "Ручной расчёт"
            if min_ev_thresh <= ev_val <= max_ev_curr and prob > 0.05:
                match_candidates.append((ev_val, prob, m_key, sel, line, odds, ru_bookie, ru_ev_id, is_new_line, is_small, source_tag, min_ev_thresh, kelly_frac, bet_type, status_init, is_steam, steam_shift_pct, hours_to_start, max_ev_curr))


        # Сортируем кандидатов по убыванию EV (%) без использования квадратных скобок
        match_candidates.sort(key=lambda item: item[0], reverse=True)
        if sp_icon == "🏀 Баскетбол":
            dedup_cands, seen_bask_mkts = [], set()
            for c in match_candidates:
                mk_c = c[2]
                if mk_c not in seen_bask_mkts:
                    seen_bask_mkts.add(mk_c)
                    dedup_cands.append(c)
            match_candidates = dedup_cands
        existing_rows_match = [r for k, r in journal.rows.items() if k.startswith(f"{ev['id']}_")]
        existing_for_match = len(existing_rows_match)
        used_corr_groups = {
            get_market_correlation_group(r.get("Рынок", ""), r.get("Выбор", ""), h_team, a_team)
            for r in existing_rows_match
        }
        slots_left = max(0, MAX_BETS_PER_MATCH - existing_for_match)

        for cand in match_candidates:
            ev_val, prob, m_key, sel, line, odds, ru_bookie, ru_ev_id, is_new_line, is_small, source_tag, min_ev_thresh, kelly_frac, bet_type, status_init, is_steam, steam_shift_pct, hours_to_start, max_ev_curr = cand
            bet_id = f"{ev['id']}_{m_key}_{sel}_{line}_{ru_bookie}"
            is_already_in = bet_id in journal.rows
            corr_grp = get_market_correlation_group(m_key, sel, h_team, a_team)
            if not is_already_in:
                if slots_left <= 0 or corr_grp in used_corr_groups:
                    continue

            # Контрольная Live-проверка актуального кэфа в РФ БК только для новых сигналов
            if not is_already_in:
                sel_raw = "home" if sel == h_team else ("away" if sel == a_team else sel)
                fresh_odds = verify_ru_odds_live(ru_bookie, ru_ev_id, m_key, sel_raw, line)
                if fresh_odds is not None:
                    is_top6_h2h_chk = is_top6_lg and (m_key == "h2h")
                    min_o_chk = TOP6_H2H_MIN_ODDS if is_top6_h2h_chk else (1.35 if m_key == "dc" else MIN_ODDS)
                    max_o_chk = TOP6_H2H_MAX_ODDS if is_top6_h2h_chk else (SMALL_MAX_ODDS if is_small else MAX_ODDS)
                    fresh_ev = (prob * fresh_odds) - 1.0
                    if not (min_o_chk <= fresh_odds <= max_o_chk) or not (min_ev_thresh <= fresh_ev <= max_ev_curr) or abs((1.0 / fresh_odds) - prob) > 0.04:
                        print(f"  ⚠️ Отсеян устаревший кэф: {h_team} — {a_team} | {ru_bookie}: было {odds}, стало {fresh_odds} (EV {fresh_ev*100:+.1f}%)")
                        continue
                    odds = fresh_odds
                    ev_val = fresh_ev

            label = format_market_label(m_key, sel, line, h_team, a_team)
            fair_odds = round(1.0 / prob, 2)
            p_pow = get_power_devig_prob_pinnacle(ev["markets"], m_key, sel, line, h_team, a_team)
            power_fair = round(1.0 / p_pow, 2) if (p_pow and p_pow > 0.01) else fair_odds
            power_ev_pct = round(((p_pow * odds) - 1.0) * 100.0, 2) if p_pow else round(ev_val * 100, 2)
            min_ru_odds = round((1.0 + min_ev_thresh) / prob, 2)
            raw_kelly = (ev_val / (odds - 1.0)) * kelly_frac
            kelly = min(raw_kelly, MAX_STAKE_PCT / 100.0) if kelly_frac > 0 else 0.0
            match_disp = f"{h_team} (ж) — {a_team} (ж)" if (is_women_ev and "(w)" not in h_team.lower()) else f"{h_team} — {a_team}"

            row_data = {
                "ID_ставки": bet_id,
                "Время поиска": datetime.now(MSK_TZ).strftime("%d.%m %H:%M"),
                "Начало (МСК)": start_msk,
                "До старта (ч)": hours_to_start,
                "Турнир": tourn_type,
                "Лига": lg_cfg["name"],
                "Источник": source_tag,
                "Матч": match_disp,
                "Тип": bet_type,
                "Рынок": m_key,
                "Выбор": sel,
                "Линия": line,
                "Ставка": label,
                "Вероятность (%)": round(prob * 100, 1),
                "Справедл. коэф": fair_odds,
                "Power Коэф": power_fair,
                "Мин коэф (+EV)": min_ru_odds,
                "РФ БК и Коэф": f"{odds} ({ru_bookie})",
                "Закрытие Pin": fair_odds,
                "До закрытия (мин)": int(round(mins_to_start)),
                "Стим Pin (%)": steam_shift_pct,
                "CLV (%)": round(((odds / fair_odds) - 1.0) * 100.0, 2),
                "EV (%)": round(ev_val * 100, 2),
                "Power EV (%)": power_ev_pct,
                "Банк (%)": round(kelly * 100, 2),
                "Итог": status_init,
                "Профит (%)": 0.0
            }
            is_new = journal.add_or_update(bet_id, row_data)
            if is_new:
                slots_left -= 1
                used_corr_groups.add(corr_grp)
            display_table.append({
                "Начало (МСК)": start_msk,
                "До старта (ч)": hours_to_start,
                "Турнир": tourn_type,
                "Лига": lg_cfg["name"],
                "Тип": bet_type,
                "Матч": match_disp,
                "Ставка": label,
                "Вероятность (%)": round(prob * 100, 1),
                "Справедл. коэф": fair_odds,
                "Power Коэф": power_fair,
                "Мин коэф (+EV)": min_ru_odds,
                "РФ БК и Коэф": f"{odds} ({ru_bookie})",
                "Закрытие Pin": fair_odds,
                "CLV (%)": round(((odds / fair_odds) - 1.0) * 100.0, 2),
                "EV (%)": round(ev_val * 100, 2),
                "Банк (%)": round(kelly * 100, 2)
            })
            if is_new and kelly > 0:
                emoji = "💎" if is_small else "🔥"
                if sp_icon != "⚽ Футбол":
                    league_line = f"{lg_cfg['name']} • {start_msk} МСК"
                else:
                    t_icon = "🏆" if "Кубок" in tourn_type else "⚽"
                    league_line = f"{t_icon} {lg_cfg['name']} • {start_msk} МСК"
                alert_msg = (
                    f"{emoji} СТАВКА В {ru_bookie.upper()} | +{round(ev_val * 100, 1)}% EV" + (f" | ⚡ STEAM (+{steam_shift_pct}%)" if is_steam else "") + (" | 🆕 НОВАЯ ЛИНИЯ" if is_new_line else "") + "\n"
                    f"{league_line}\n"
                    f"⚔️ {match_disp}\n"
                    f"📌 Исход: {label}\n"
                    f"💰 Коэф: {odds} (Мин: {min_ru_odds} | Справедл.: {fair_odds} | Power: {power_fair} [{power_ev_pct:+.1f}% EV])\n"
                    f"💼 Сумма: {max(100, int(round((current_bank_rub * kelly) / 100.0) * 100))} ₽ ({round(kelly * 100, 2)}% от банка {int(current_bank_rub)} ₽)\n"
                    + ("─" * 20)
                )
                new_alerts.append((ev_val, alert_msg))

    print(f"🔗 Сопоставлено матчей Pinnacle с линией РФ БК: {matched_matches_count}")
    print(f"💎 Смолмаркеты (угловые/ЖК): в Pinnacle открыто на {pin_small_matches} матчей, совпало с линией РФ БК — {ru_small_overlap} (сопоставлено линий: {len(small_debug_list)})")
    if small_debug_list:
        print("   Топ-5 ближайших линий по смолмаркетам (с live-сверкой):")
        for d_ev, d_m, d_lbl, d_odd, d_bk, d_fair, d_evid, d_mk, d_sel_r, d_ln, d_pr in sorted(small_debug_list, key=lambda x: x[0], reverse=True)[:5]:
            live_o = verify_ru_odds_live(d_bk, d_evid, d_mk, d_sel_r, d_ln)
            if live_o and live_o > 1.0:
                d_odd = live_o
                d_ev = (d_pr * d_odd) - 1.0
            print(f"     • {d_m} | {d_lbl} | {d_bk}: {d_odd} (справедл. {d_fair}) -> EV: {d_ev*100:+.2f}%")
    save_pin_history(pin_hist_path, pin_history)
    update_closing_lines(journal, pin_events)
    journal.save()
    settle_results(journal, settled_map)
    send_daily_summary_max(journal)

    if new_alerts:
        new_alerts.sort(key=lambda x: x[0], reverse=True)
        top_msgs = [msg for _, msg in new_alerts[:15]]
        header_txt = f"📊 Найдено новых ставок: {len(new_alerts)} (топ по EV)\n" + ("─" * 20) + "\n"
        send_tg(header_txt + "\n".join(top_msgs))



    if display_table:
        print(f"\n✅ Найдено валуев в РФ БК на ближайшие {DAYS_AHEAD} дн.: {len(display_table)}")
        df = pd.DataFrame(display_table).sort_values(by=["Тип", "EV (%)"], ascending=[True, False])
        # Приводим числовые столбцы к float для корректной числовой сортировки при клике
        for num_col in ["Вероятность (%)", "Справедл. коэф", "Мин коэф (+EV)", "EV (%)", "Банк (%)"]:
            if num_col in df.columns:
                df[num_col] = pd.to_numeric(df[num_col], errors="coerce")
        try:
            from google.colab import data_table
            data_table.enable_dataframe_formatter()
            display(df)
        except Exception:
            try:
                display(df)
            except NameError:
                print(df.to_string(index=False))
    else:
        print(f"\nℹ️ Валуйных ставок в РФ БК по заданным параметрам на ближайшие {DAYS_AHEAD} дн. сейчас нет.")

    print_journal_summary(journal)
    show_manual_settle_widget(journal)
    return top_mins_list

def print_journal_summary(journal):
    if not journal.rows:
        return
    df_j = pd.DataFrame(journal.rows.values())
    df_j["Профит (%)"] = pd.to_numeric(df_j["Профит (%)"], errors="coerce").fillna(0.0)
    df_j["Банк (%)"] = pd.to_numeric(df_j["Банк (%)"], errors="coerce").fillna(0.0)
    df_j["EV (%)"] = pd.to_numeric(df_j["EV (%)"], errors="coerce").fillna(0.0)

    total = len(df_j)
    pending = len(df_j[df_j["Итог"].isin(["Ожидает", "Ручной расчёт"])])
    settled_df = df_j[~df_j["Итог"].isin(["Ожидает", "Ручной расчёт"])]

    print("\n" + "=" * 65)
    print("📊 СВОДКА СТАТИСТИКИ ПО ЖУРНАЛУ (CSV)")
    print("=" * 65)
    print(f"Всего записано ставок: {total} | Ожидают расчёта: {pending} | Рассчитано: {len(settled_df)}")

    if not settled_df.empty:
        wins = settled_df["Итог"].str.startswith("Выигрыш").sum()
        half_wins = settled_df["Итог"].str.startswith("Полувыигрыш").sum()
        losses = settled_df["Итог"].str.startswith("Проигрыш").sum()
        half_losses = settled_df["Итог"].str.startswith("Полупроигрыш").sum()
        voids = settled_df["Итог"].str.startswith("Возврат").sum()

        total_staked = settled_df["Банк (%)"].sum()
        total_profit = settled_df["Профит (%)"].sum()
        roi = (total_profit / total_staked * 100) if total_staked > 0 else 0.0
        winrate = ((wins + 0.5 * half_wins) / len(settled_df) * 100)

        avg_odds_settled = settled_df["РФ БК и Коэф"].astype(str).str.split().str.get(0).str.replace(",", ".").astype(float).mean()
        print(f"Исходы: +{wins} (½:{half_wins}) / ={voids} / -{losses} (½:{half_losses}) | Винрейт: {winrate:.1f}% | Ср. кэф: {avg_odds_settled:.2f}")
        clv_series = pd.to_numeric(df_j.get("CLV (%)"), errors="coerce").dropna()
        clv_txt = f" | Ср. CLV: {clv_series.mean():+.2f}%" if not clv_series.empty else ""
        print(f"Оборот: {total_staked:.2f}% | Чистый профит: {total_profit:+.2f}% банка | ROI: {roi:+.2f}%{clv_txt}")

    else:
        avg_ev = df_j["EV (%)"].mean()
        total_bank = df_j["Банк (%)"].sum()
        print(f"Средний ожидаемый EV по базе: +{avg_ev:.2f}% | Суммарный объём в игре: {total_bank:.2f}% банка")
    print("=" * 65)




def _apply_score_to_row(r, hg, ag, is_ot=False):
    h_t, a_t = str(r.get("Матч", " — ")).split(" — ", 1)
    mkt, sel, line = r["Рынок"], r["Выбор"], float(r["Линия"])
    odds_str, _ = str(r["РФ БК и Коэф"]).split(" ", 1)
    odds = float(str(odds_str).replace(",", "."))
    stake = float(r["Банк (%)"])

    if mkt in ("h2h", "h2h_ot", "corners_1x2"):
        if sel == h_t:
            margin = 1.0 if hg > ag else -1.0
        elif sel == "Draw":
            margin = 1.0 if hg == ag else -1.0
        else:
            margin = 1.0 if ag > hg else -1.0
    elif mkt == "dc":
        margin = (1.0 if hg >= ag else -1.0) if sel == "1X" else (1.0 if ag >= hg else -1.0)
    elif mkt == "btts":
        both_scored = (hg > 0 and ag > 0)
        if sel == "Yes":
            margin = 1.0 if both_scored else -1.0
        else:
            margin = 1.0 if not both_scored else -1.0
    elif mkt in ("totals", "totals_ot", "alternate_totals_corners", "alternate_totals_cards"):
        margin = (hg + ag - line) if sel == "Over" else (line - (hg + ag))
    elif mkt in ("team_totals_home", "corners_team_totals_home"):
        margin = (hg - line) if sel == "Over" else (line - hg)
    elif mkt in ("team_totals_away", "corners_team_totals_away"):
        margin = (ag - line) if sel == "Over" else (line - ag)
    else:
        margin = ((hg - ag) + line) if sel == h_t else ((ag - hg) + line)

    ot_suffix = " ОТ" if (is_ot or mkt.endswith("_ot")) else ""
    score_tag = f"({hg}:{ag}{ot_suffix})"

    if margin >= 0.5:
        r["Итог"], r["Профит (%)"] = f"Выигрыш {score_tag}", round(stake * (odds - 1.0), 2)
    elif margin == 0.25:
        r["Итог"], r["Профит (%)"] = f"Полувыигрыш {score_tag}", round((stake / 2.0) * (odds - 1.0), 2)
    elif margin == 0.0:
        r["Итог"], r["Профит (%)"] = f"Возврат {score_tag}", 0.0
    elif margin == -0.25:
        r["Итог"], r["Профит (%)"] = f"Полупроигрыш {score_tag}", round(-(stake / 2.0), 2)
    else:
        r["Итог"], r["Профит (%)"] = f"Проигрыш {score_tag}", round(-stake, 2)


def show_manual_settle_widget(journal):
    """Отображает единую таблицу-форму для массового ввода счетов и удаления перенесённых матчей в Colab."""
    try:
        import ipywidgets as widgets
        from IPython.display import display, clear_output
    except ImportError:
        return

    now_msk = datetime.now(MSK_TZ).replace(tzinfo=None)
    now_y = now_msk.year

    def _parse_widget_dt(row):
        s = str(row.get("Начало (МСК)", "")).strip()
        dt = datetime.strptime(f"{now_y}.{s}", "%Y.%d.%m %H:%M")
        if now_msk.month == 12 and dt.month == 1:
            dt = dt.replace(year=now_y + 1)
        elif now_msk.month == 1 and dt.month == 12:
            dt = dt.replace(year=now_y - 1)
        return dt

    def _is_started(row):
        try:
            return _parse_widget_dt(row) <= now_msk
        except Exception:
            return True

    def _dt_key(r):
        try:
            return _parse_widget_dt(r)
        except Exception:
            return datetime.max

    pending_rows = sorted(
        [r for r in journal.rows.values() if r.get("Итог") in ("Ожидает", "Ручной расчёт") and _is_started(r)],
        key=_dt_key
    )

    if not pending_rows:
        return

    # Группируем бигмаркеты по матчу (один счёт рассчитывает все ставки на игру),
    # а смолмаркеты (угловые/ЖК) показываем отдельной строкой, т.к. у них свой счёт/тотал
    entries = []
    seen_big_matches = set()

    for r in pending_rows:
        m_name = r.get("Матч", "")
        b_type = r.get("Тип", "Бигмаркет")
        if b_type == "Бигмаркет":
            if m_name in seen_big_matches:
                continue
            seen_big_matches.add(m_name)
            cnt_bets = sum(1 for x in pending_rows if x.get("Матч") == m_name and x.get("Тип", "Бигмаркет") == "Бигмаркет")
            entries.append({
                "mode": "match",
                "match": m_name,
                "bet_id": None,
                "title": f"[{r.get('Начало (МСК)', '')}] {m_name} ({r.get('Лига', '')}) — ставок: {cnt_bets}",
                "placeholder": "Счёт (напр. 2:1) или удалить"
            })
        else:
            entries.append({
                "mode": "single",
                "match": m_name,
                "bet_id": r.get("ID_ставки"),
                "title": f"[{r.get('Начало (МСК)', '')}] 💎 {m_name} | {r.get('Ставка', '')}",
                "placeholder": "Число (напр. 9) или 5:4"
            })

    rows_ui = []
    input_controls = []

    for item in entries:
        lbl = widgets.HTML(
            value=f"<span style='font-size:13px;'>{item['title']}</span>",
            layout=widgets.Layout(width="540px")
        )
        txt = widgets.Text(
            placeholder=item["placeholder"],
            layout=widgets.Layout(width="210px")
        )
        rows_ui.append(widgets.HBox([lbl, txt]))
        input_controls.append((item, txt))

    btn_apply = widgets.Button(
        description="✅ Применить все введённые результаты",
        button_style="success",
        layout=widgets.Layout(width="320px", height="36px")
    )
    out = widgets.Output()

    def on_apply_all(b):
        with out:
            clear_output()
            settled_cnt = 0
            deleted_cnt = 0

            for item, txt_box in input_controls:
                val = str(txt_box.value or "").strip()
                if not val:
                    continue

                target_rows = []
                if item["mode"] == "match":
                    target_rows = [
                        r for r in journal.rows.values()
                        if r.get("Матч") == item["match"]
                        and r.get("Тип", "Бигмаркет") == "Бигмаркет"
                        and r.get("Итог") in ("Ожидает", "Ручной расчёт")
                    ]
                else:
                    r_obj = journal.rows.get(item["bet_id"])
                    if r_obj and r_obj.get("Итог") in ("Ожидает", "Ручной расчёт"):
                        target_rows = [r_obj]

                if not target_rows:
                    txt_box.value = ""
                    continue

                # Удаление перенесённого или отменённого матча
                if val.lower() in ("удалить", "del", "отмена", "перенос", "x", "х"):
                    for r_del in target_rows:
                        b_k = r_del.get("ID_ставки")
                        if b_k in journal.rows:
                            del journal.rows[b_k]
                            deleted_cnt += 1
                    txt_box.value = ""
                    txt_box.placeholder = "🗑 Удалено"
                    continue

                # Формат счёта "2:1", "104-98" или "3:2 ОТ"
                m_sc = re.fullmatch(r'(\d+)[:\-](\d+)(?:\s*(?:от|ot))?', val, flags=re.IGNORECASE)
                if m_sc:
                    hg, ag = int(m_sc.group(1)), int(m_sc.group(2))
                    has_ot_flag = bool(re.search(r'(?:от|ot)$', val, flags=re.IGNORECASE))
                    for r_upd in target_rows:
                        _apply_score_to_row(r_upd, hg, ag, is_ot=has_ot_flag)
                        settled_cnt += 1
                        print(f"  ✔ {r_upd['Матч']} | {r_upd['Ставка']} -> {r_upd['Итог']} ({r_upd['Профит (%)']}%)")
                    txt_box.value = ""
                    txt_box.placeholder = f"✔ {hg}:{ag}" + (" ОТ" if has_ot_flag else "")

                # Одиночное число для тоталов угловых, ЖК или ИТ (например "9" или "1")
                elif re.fullmatch(r'\d+', val):
                    num_v = int(val)
                    for r_upd in target_rows:
                        mkt_k = r_upd.get("Рынок", "")
                        if mkt_k in ("totals", "alternate_totals_corners", "alternate_totals_cards", "team_totals_home", "team_totals_away", "corners_team_totals_home", "corners_team_totals_away"):
                            if mkt_k in ("team_totals_away", "corners_team_totals_away"):
                                _apply_score_to_row(r_upd, 0, num_v)
                            else:
                                _apply_score_to_row(r_upd, num_v, 0)
                            settled_cnt += 1
                            print(f"  ✔ {r_upd['Матч']} | {r_upd['Ставка']} -> {r_upd['Итог']} ({r_upd['Профит (%)']}%)")
                        else:
                            print(f"  ⚠️ Для {r_upd['Матч']} ({r_upd['Ставка']}) нужен счёт в формате 2:1, а не одно число.")
                    txt_box.value = ""
                else:
                    print(f"  ⚠️ Неверный формат для {item['match']}: '{val}'. Введите 2:1, число (для тоталов) или 'удалить'.")

            if settled_cnt > 0 or deleted_cnt > 0:
                journal.save(allow_delete=(deleted_cnt > 0))
                print(f"\n✅ Готово! Рассчитано ставок: {settled_cnt} | Удалено перенесённых: {deleted_cnt}. Excel и ROI обновлены!")
                print_journal_summary(journal)
            else:
                print("ℹ️ Заполните хотя бы одно поле напротив матча и нажмите кнопку.")

    btn_apply.on_click(on_apply_all)
    print(f"\n🛠 МАССОВЫЙ РУЧНОЙ РАСЧЁТ ЗАВЕРШИВШИХСЯ МАТЧЕЙ (всего в списке: {len(entries)}):")
    print("   Подсказка: впишите счёт (2:1), число для угловых/ЖК (9) или слово 'удалить' для переноса, затем нажмите зелёную кнопку.")
    display(widgets.VBox(rows_ui + [btn_apply, out]))



import time as _time
from datetime import datetime as _dt

def run_adaptive_loop():
    print("🚀 Запуск адаптивного цикла сканера (Модель Б: 14 лиг + тоталы баскетбола, без Spreads)...")
    while True:
        try:
            upcoming_mins = run_scanner()
        except Exception as e:
            print(f"⚠️ Ошибка в цикле: {e}")
            upcoming_mins = None
        if upcoming_mins and any(0 < m <= 150 for m in upcoming_mins):
            sleep_sec, mode_lbl = 120, "🔥 АКТИВНЫЙ РЕЖИМ (до топ-матча < 2.5 ч) — пауза 2 мин"
        else:
            sleep_sec, mode_lbl = 900, "💤 СПОКОЙНЫЙ РЕЖИМ — пауза 15 мин"
        print(f"[{_dt.now().strftime('%H:%M:%S')}] {mode_lbl}...")
        _time.sleep(sleep_sec)

if __name__ == "__main__":
    run_adaptive_loop()









