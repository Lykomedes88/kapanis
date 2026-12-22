import os
import re
import json
import time
import math
import unicodedata
from difflib import SequenceMatcher
from datetime import datetime, timezone, timedelta
from concurrent.futures import ThreadPoolExecutor, as_completed
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from curl_cffi import requests as creq

PENCERE_DK          = float(os.environ.get("PENCERE_DK", "18"))
MIN_KALA_DK         = float(os.environ.get("MIN_KALA_DK", "0"))
SNIPER_AKTIF        = os.environ.get("SNIPER_AKTIF", "1") == "1"
SNIPER_MAX_DK       = float(os.environ.get("SNIPER_MAX_DK", "19"))
SNIPER_HEDEFLER     = (55.0, 20.0)   # Başlamaya 55 sn ve 20 sn kala son çekimler
MAX_CALISMA_SN      = float(os.environ.get("MAX_CALISMA_SN", "1200"))  # 20 dk sert tavan -> 18 dk pencerenin T-20sn çekimi asla kesilmez
SONUC_MAX_SN        = float(os.environ.get("SONUC_MAX_SN", "210"))     # Sonuçlandırma nazik süre dilimi (3.5 dk) -> sonraki sniper'ı engellemez
SONUC_ARALIK_DK     = float(os.environ.get("SONUC_ARALIK_DK", "45"))   # Zamanlı turlarda en sık 45 dk'da bir ağır sonuçlandırma (FotMob 403 koruması)
SNIPER_SONUC_ATLA_SN = float(os.environ.get("SNIPER_SONUC_ATLA_SN", "420"))  # Sniper >=7 dk uyuduysa sonuçlandırmayı sakin tura bırak
KAMBI_AKTIF         = os.environ.get("KAMBI_AKTIF", "1") == "1"
SONUC_COZ_AKTIF     = os.environ.get("SONUC_COZ_AKTIF", "1") == "1"
MAX_SONUC_MAC       = int(os.environ.get("MAX_SONUC_MAC", "0"))       # 0 = sınırsız (süre bütçesi + tier önceliği yönetir)
SONUC_PENCERE_GUN   = int(os.environ.get("SONUC_PENCERE_GUN", "14"))
DATA_DIR            = os.environ.get("DATA_DIR", "data")
ATILAN_LIG_DOSYA    = os.path.join(DATA_DIR, "atilan_ligler.json")
TUM_LIGLER_ZORLA    = os.environ.get("TUM_LIGLER_ZORLA", "0") == "1"
ATILANLARI_SIFIRLA  = os.environ.get("ATILANLARI_SIFIRLA", "0") == "1"
REGRADE_OY          = os.environ.get("REGRADE_OY", "0") == "1"
REGRADE_BEKLIYOR    = os.environ.get("REGRADE_BEKLIYOR", "0") == "1"
AMATOR_FILTRE_AKTIF = os.environ.get("AMATOR_FILTRE_AKTIF", "1") == "1"
KOR_LIG_MIN_MAC     = int(os.environ.get("KOR_LIG_MIN_MAC", "6"))
TR_TZ               = timezone(timedelta(hours=3))
TEK_YON_MARJ_TK     = 0.82   # v13.8 uyumlu tek-yön takım/toplam ödeme oranı
TEK_YON_MARJ_OY     = 0.81   # v13.8 uyumlu tek-yön oyuncu ödeme oranı

HDR_IDD = {
    "Origin": "https://www.iddaa.com",
    "Referer": "https://www.iddaa.com/",
    "Accept-Language": "tr-TR,tr;q=0.9,en-US;q=0.8",
}
HDR_FM = {
    "Accept-Language": "en-US,en;q=0.9",
    "Accept": "text/html,application/xhtml+xml,*/*;q=0.8",
}
HDR_FM_JSON = {
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "en-US,en;q=0.9",
    "Referer": "https://www.fotmob.com/",
    "Origin": "https://www.fotmob.com",
}

KAMBI_OPS_LIST = [
    ("ub",   "https://www.unibet.com",   "GB"),
    ("leo",  "https://www.leovegas.com", "GB"),
    ("paf",  "https://www.paf.com",      "FI"),
    ("ubse", "https://www.unibet.se",    "SE"),
]
KAMBI_OP_INFO = {op: (orig, mkt) for op, orig, mkt in KAMBI_OPS_LIST}
KAMBI_OP      = "ub"
KAMBI_INDEKS  = []

# Tek seferde sezon önbelleğine çekilecek doğrulanmış 111 FotMob ligi (74 ana + 37 pro/kupa/2. lig)
YEDEK_FOTMOB_LIGLER = [
    # Mevcut 74 ana lig & kupa
    47, 87, 54, 55, 53, 42, 73, 10216, 71, 48, 57, 61, 40, 268, 112, 63, 536,
    230, 130, 135, 122, 38, 69, 46, 59, 64, 196, 252, 182, 67, 223, 146, 86,
    140, 110, 108, 109, 117, 189, 270, 176, 127, 9080, 120, 165, 246, 111, 185,
    124, 208, 8814, 113, 535, 538, 525, 45, 299, 297, 273, 274, 244, 131, 161,
    199, 526, 530, 9375, 9227, 132, 133, 138, 209, 141, 151,
    # v14.1 Eklenen 37 doğrulanmış pro lig & kupa (EFL Trophy, Copa do Brasil, Serie C, RFEF, J2, İskoçya Champ, Belçika Kupa vb.)
    142, 8944, 9067, 9741, 9469, 9468, 147, 8968, 9138, 8970, 123, 125, 137,
    119, 85, 242, 264, 149, 129, 116, 173, 212, 163, 197, 198, 8974, 519, 537,
    523, 9478, 10721, 544, 516, 144, 8983, 9113, 9907,
]

# Global HTTP engel sayacı (adaptif kötü lig atma kararında kullanılır)
FOTMOB_ENGEL_SAY = 0

TR_CEVIR = str.maketrans({
    "ç": "c", "ğ": "g", "ı": "i", "ö": "o", "ş": "s", "ü": "u",
    "Ç": "c", "Ğ": "g", "İ": "i", "Ö": "o", "Ş": "s", "Ü": "u",
    "ø": "o", "Ø": "o", "æ": "ae", "Æ": "ae", "œ": "oe", "Œ": "oe",
    "ß": "ss", "ł": "l", "Ł": "l", "đ": "d", "Đ": "d", "ð": "d", "þ": "th",
})
KADIN_RE   = re.compile(r"\((?:k|w|f)\)|\b(?:women|woman|frauen|ladies|femenino|femenina|feminine|feminin|femminile|vrouwen|kadin|kadinlar|wfc|wsl|nwsl|damallsvenskan|liga\s+f)\b", re.I)
GENC_RE    = re.compile(r"\((?:u?17|u?18|u?19|u?20|u?21|u?23)\)|\b(?:u17|u18|u19|u20|u21|u23|u-17|u-18|u-19|u-20|u-21|u-23|(?:17|18|19|20|21|23)\s*yas\s*alti|youth|primavera|juvenil)\b", re.I)
YARI_ON_RE = re.compile(r"^(?:iy|2y|1\.?\s*yari|2\.?\s*yari|ilk\s*yari|ikinci\s*yari)\b")
TOP_ON_RE  = re.compile(r"^toplam\s+(\d+)\+$")
ESIK_RE    = re.compile(r"^(.*?)\s+(\d+)\+$")

# Başta/sonda geçen kulüp ekleri ve kuruluş yılları (kelime sınırı ile güvenli temizlik)
KULUP_EK_RE = re.compile(
    r"\b(?:fc|cf|sc|afc|sk|fk|bk|ac|as|sv|vfb|rsc|ik|if|ca|cd|cs|ud|sd|rc|rcd|ad|ss|us|nk|gnk|hnk|pfk|bsc|tsv|fsv|ksv|rsv|spvgg|bb|jk|ec|se|cr|sl|kv|krc|ogc|osc|aj|usl|uts|spor|sp|18\d\d|19\d\d|20\d\d|04|05|07|09)\b"
)

GENEL_KELIMELER = {
    "united", "city", "town", "real", "athletic", "atletico", "sporting",
    "dynamo", "dinamo", "olympique", "racing", "union", "inter", "nacional",
    "central", "rovers", "wanderers", "albion", "county", "sport", "club",
    "al", "el", "de", "la", "los", "las", "san", "santa", "sao", "st", "saint",
}

TAKIM_ALIAS = {
    "qpr": "queens park rangers",
    "ob": "odense",
    "odense boldklub": "odense",
    "psv": "psv eindhoven",
    "az": "az alkmaar",
    "wolves": "wolverhampton",
    "wolverhampton wanderers": "wolverhampton",
    "west brom": "west bromwich",
    "west bromwich albion": "west bromwich",
    "spurs": "tottenham",
    "tottenham hotspur": "tottenham",
    "man utd": "manchester united",
    "man city": "manchester city",
    "nottm forest": "nottingham forest",
    "sheff utd": "sheffield united",
    "sheff wed": "sheffield wednesday",
    "st etienne": "saint etienne",
    "internazionale": "inter",
    "inter milan": "inter",
    "chivas": "guadalajara chivas",
    "guadalajara": "guadalajara chivas",
    "chivas guadalajara": "guadalajara chivas",
    "real sociedad ii": "real sociedad b",
    "deportivo la coruna": "deportivo coruna",
    "racing santander": "santander",
    "brighton hove albion": "brighton",
    "brighton and hove albion": "brighton",
    "coventry city": "coventry",
    "ipswich town": "ipswich",
    "leeds united": "leeds",
    "hull city": "hull",
    "norwich city": "norwich",
    "cardiff city": "cardiff",
    "lincoln city": "lincoln",
    "stoke city": "stoke",
    "birmingham city": "birmingham",
    "charlton athletic": "charlton",
    "swansea city": "swansea",
    "bristol city": "bristol",
    "leicester city": "leicester",
    "newcastle united": "newcastle",
    "west ham united": "west ham",
    "athletic bilbao": "athletic club",
    "celta de vigo": "celta vigo",
    "rb leipzig": "leipzig",
    "bayer leverkusen": "leverkusen",
    "b leverkusen": "leverkusen",
    "b dortmund": "borussia dortmund",
    "b monchengladbach": "borussia monchengladbach",
    "bayern munchen": "bayern munich",
    "paris saint germain": "psg",
    "paris sg": "psg",
    "sporting cp": "sporting lisbon",
    "sporting lizbon": "sporting lisbon",
    "sporting clube de portugal": "sporting lisbon",
    # v14.0 Arşiv denetiminde kaçan lig/takım karşılıkları
    "kizil yildiz": "crvena zvezda",
    "kizilyildiz": "crvena zvezda",
    "fk crvena zvezda": "crvena zvezda",
    "red star belgrade": "crvena zvezda",
    "z belgrade": "crvena zvezda",
    "red star 93": "red star",
    "red star paris": "red star",
    "l zagreb": "lokomotiva zagreb",
    "lokomotiva": "lokomotiva zagreb",
    "ts tabriz": "tractor",
    "tractor sazi": "tractor",
    "tractor tabriz": "tractor",
    "ahli saudi": "al ahli",
    "al ahli saudi": "al ahli",
    "al ahli jeddah": "al ahli",
    "shabab al ahli dubai club": "shabab al ahli",
    "shabab al ahli dubai": "shabab al ahli",
    "indep medell": "independiente medellin",
    "indep medellin": "independiente medellin",
    "atl nacional medellin": "atletico nacional",
    "atletico nacional medellin": "atletico nacional",
    "hearts": "heart of midlothian",
    "istra 61": "istra",
    "al kuveyt": "al kuwait",
    "kuwait": "al kuwait",
    "al shabab kuwait": "al shabab",
    "gremio porto": "gremio",
    "gremio porto alegrense": "gremio",
    "moghreb": "moghreb tetouan",
    "union touarga sport": "union touarga",
    "al hussein irbid": "al hussein",
    # v14.3 Arşiv denetimi (Kuopion / Bregenz / Balkan & Yunan kısaltmaları)
    "kuopion": "kups",
    "kuopion palloseura": "kups",
    "cska sofya": "cska sofia",
    "schwarz weiss bregenz": "sw bregenz",
    "bregenz": "sw bregenz",
    "paok selanik": "paok",
    "aek atina": "aek athens",
    # v14.4 Aralık arşivi toplu eşleştirme & rezerv/kısaltma yamaları
    "un craiova": "universitatea craiova",
    "kopenhag": "kobenhavn",
    "copenhagen": "kobenhavn",
    "n madeira": "nacional",
    "mamel sundow": "mamelodi sundowns",
    "zurih": "zurich",
    "d bukres": "dinamo bucuresti",
    "g morton": "greenock morton",
    "tns": "the new saints",
    "ballymena u": "ballymena united",
    "eto gyor": "gyori eto",
    "kaa gent ii": "jong kaa gent",
    "rsc anderlecht u23": "rsca futures",
    "anderlecht u23": "rsca futures",
    "club brugge u23": "club nxt",
    "juventus u23": "juventus next gen",
    "barcelona b": "barca atletic",
    "alaves ii": "deportivo alaves b",
    "i eivissa": "ibiza",
    "granadilla": "costa adeje tenerife",
    "granadilla tenerife": "costa adeje tenerife",
    "udg tenerife": "costa adeje tenerife",
    "cdef logrono": "dux logrono",
    "monterosi tuscia": "guidonia montecelio",
    "monterosi": "guidonia montecelio",
    "mobarake sep": "sepahan",
    "pusamania borneo": "borneo samarinda",
    "hyderabad": "sporting club delhi",
    "academia del balompie": "abb",
    "academia del balompie boliviano": "abb",
    "hassan jdidi": "difaa hassani el jadidi",
    "k marrakech": "kawkab marrakech",
    "alqana": "el qanah",
    "acs unu fotbal club gloria": "gloria bistrita",
    "unu fotbal club gloria": "gloria bistrita",
    "oita trinata": "oita trinita",
    "politehn tim": "politehnica timisoara",
    "unia skier": "unia skierniewice",
    "hav waterloo": "havant waterlooville",
    "hassania a": "hassania agadir",
}

# Tier 0: Ana dünya ligleri ve kıta kupaları (ASLA atılmaz, her zaman en başta çözülür)
TIER0_LIG_ANAHTAR = (
    "uefa sampiyonlar", "uefa avrupa", "uefa konferans", "champions league", "europa league", "conference league",
    "ingiltere premier", "ispanya la liga", "almanya bundesliga", "italya serie a", "fransa ligue 1",
    "turkiye super lig", "ingiltere championship", "almanya 2. bundesliga", "ispanya la liga 2",
    "italya serie b", "fransa ligue 2", "hollanda eredivisie", "portekiz premier", "belcika pro",
    "iskocya premier", "isvicre super", "avusturya bundesliga", "danimarka super", "norvec eliteserien",
    "isvec allsvenskan", "polonya ekstraklasa", "yunanistan super", "rusya premier",
    "brezilya serie a", "brezilya kupasi", "arjantin primera", "abd major lig", "abd mls",
    "meksika primera", "japonya j.lig", "suudi arabistan pro", "avustralya a-lig",
    "turkiye 1. lig", "ingiltere 1. lig", "ingiltere 2. lig", "hollanda 1. lig", "portekiz 2. lig",
    "copa libertadores", "copa sudamericana", "dunya kupasi", "avrupa sampiyonasi",
    "afc asya sampiyonlar", "caf sampiyonlar", "afc kupasi", "caf konfederasyon",
    "fa cup", "ingiltere federasyon kupasi", "ingiltere lig kupasi", "ingiltere futbol lig kupasi",
    "italya kupasi", "ispanya kral kupasi", "almanya kupasi", "almanya dfb", "fransa kupasi",
    "turkiye kupasi", "belcika kupasi", "polonya kupasi", "danimarka kupasi", "iskocya kupasi",
)

# v14.1: FotMob 111 havuzunda doğrulanmış orta-pro ligler (Tier 2 korunur, kör amatör sayılmaz)
KAPSAMLI_PRO_ANAHTAR = (
    "italya serie c", "ispanya primera rfef", "ispanya segunda rfef", "fransa ulusal",
    "iskocya championship", "iskocya 2. lig", "avusturya 2. lig", "danimarka 1.",
    "belcika 2. lig", "kuzey irlanda premiership", "galler premier", "slovenya 1.",
    "macaristan nb", "isvicre challenge", "polonya 1. lig", "japonya j.lig 2",
    "misir premier", "guney afrika premier", "iran pro", "hindistan super",
    "suudi arabistan 1. lig", "tunus 1. lig", "cezayir 1. lig", "bolivya profesyonel",
    "endonezya 1. lig", "romanya 2.lig", "konferans ligi kuzey", "konferans ligi guney",
    "uefa genclik", "primera division femenina",
)

AMATOR_LIG_ANAHTAR = (
    "amator", "juvenil", "u17", "u18", "u19", "u20", "u21", "u23", "rezerv", "yedek",
    "bolgesel", "tercera", "isthmian", "gelisim ligi", "next gen", "hazirlik", "kadin",
)

# v14.4: Kambi 1X2 açsa bile FotMob/Vektor kapsamına girmeyen saf amatör/gençlik ligleri (Konferans Kuzey/Güney & UEFA Gençlik korunur)
SERT_AMATOR_ANAHTAR = (
    "division de honor juvenil", "gencler onur", "tercera federacion", "tercera rfef",
    "isthmian", "u23 liga next gen", "u19 ulusal", "u21 premier", "premier lig 2",
    "ingiltere guney ligi", "ingiltere kuzey ligi", "amator guney ligi", "amator kuzey ligi",
    "second division, group", "gelisim ligi", "bolgesel amator",
)


def id_norm(x):
    s = str(x or "").strip()
    return s[:-2] if s.endswith(".0") else s


def norm_tr(s):
    return str(s or "").translate(TR_CEVIR).lower().strip()


def temiz_ad(s):
    s = str(s or "").translate(TR_CEVIR)
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode("ascii").lower()
    s = KADIN_RE.sub(" ", s)
    # Rezerv/U23 aliaslarını (Juventus U23, RSC Anderlecht U23, Club Brugge U23) GENC_RE silmeden önce yakala
    s_ham = re.sub(r"[^a-z0-9]+", " ", s).strip()
    if s_ham in TAKIM_ALIAS:
        return TAKIM_ALIAS[s_ham]
    s_ham2 = re.sub(r"\s+", " ", KULUP_EK_RE.sub(" ", s_ham)).strip()
    if s_ham2 in TAKIM_ALIAS:
        return TAKIM_ALIAS[s_ham2]
    s = GENC_RE.sub(" ", s)
    s = re.sub(r"[^a-z0-9]+", " ", s).strip()
    s2 = re.sub(r"\s+", " ", KULUP_EK_RE.sub(" ", s)).strip()
    if s2:
        s = s2
    return TAKIM_ALIAS.get(s, s)


REZERV_TAKIM_RE = re.compile(
    r"(?:\s+(?:b|ii)$|\b(?:jong|castilla|barca\s+atletic|barcelona\s+atletic|next\s+gen|futures|nxt|reserves?)\b)",
    re.I,
)
REZERV_HARIC = {"willem ii"}

# Birden fazla ülkede aynı adla bulunan kulüpler (tek-takım çapasında lig/ülke uyumu şart!)
COK_ULKELI_ADLAR = {
    "al arabi", "arabi", "al ahli", "ahli", "al shabab", "shabab", "al ittihad", "ittihad",
    "al nasr", "al hilal", "al wahda", "al jazira", "al sahel", "al salmiya",
    "nacional", "olimpia", "independiente", "libertad", "sporting", "racing",
    "barcelona", "liverpool", "everton", "arsenal", "santa fe", "america", "aurora",
}

# FotMob/ESPN 3 harfli ülke ön ek eşleştirme (çakışmasız)
CCODE_NORM = {
    "kuw": "kwt", "sau": "ksa", "zaf": "rsa", "che": "sui", "deu": "ger",
    "nld": "ned", "prt": "por", "hrv": "cro", "dnk": "den", "grc": "gre",
    "rou": "rou", "rom": "rou", "are": "uae", "chn": "chn", "gbr": "eng",
}
CCODE_PREFIX_RE = re.compile(r"^([a-z]{3})\s*(?:-|\.)")

# Yalnızca TEKİL ülke/kıta belirten kesin anahtarlar (jenerik "premier league/super league/1. lig" ASLA konmaz!)
ULKE_ANAHTAR_GRUPLARI = {
    "tur": ("turkiye", "turkey"),
    "eng": ("ingiltere", "england", "fa cup", "efl", "league one", "league two", "national league north", "national league south"),
    "esp": ("ispanya", "spain", "la liga", "laliga", "rfef", "primera federacion", "segunda federacion", "copa del rey", "liga f"),
    "ita": ("italya", "italy", "serie a", "serie b", "serie c", "coppa italia"),
    "ger": ("almanya", "germany", "dfb", "2. bundesliga"),
    "fra": ("fransa", "france", "ligue 1", "ligue 2", "coupe de france"),
    "ned": ("hollanda", "netherlands", "eredivisie", "eerste divisie", "tweede divisie", "knvb"),
    "por": ("portekiz", "portugal", "liga portugal", "taca de portugal", "liga 3"),
    "bel": ("belcika", "belgium", "challenger pro"),
    "sco": ("iskocya", "scotland", "scottish"),
    "sui": ("isvicre", "switzerland", "challenge league", "schweizer"),
    "aut": ("avusturya", "austria", "ofb cup"),
    "den": ("danimarka", "denmark"),
    "pol": ("polonya", "poland", "ekstraklasa"),
    "hun": ("macaristan", "hungary", "nb i"),
    "cro": ("hirvatistan", "croatia", "hnl"),
    "srb": ("sirbistan", "serbia"),
    "rou": ("romanya", "romania", "cupa romaniei"),
    "gre": ("yunanistan", "greece"),
    "irn": ("iran", "persian gulf", "azadegan"),
    "egy": ("misir", "egypt"),
    "mar": ("fas", "morocco", "botola"),
    "kwt": ("kuveyt", "kuwait"),
    "qat": ("katar", "qatar", "stars league"),
    "ksa": ("suudi", "saudi"),
    "jor": ("urdun", "jordan"),
    "idn": ("endonezya", "indonesia"),
    "ind": ("hindistan", "india", "indian super"),
    "rsa": ("guney afrika", "south africa", "betway premiership"),
    "bol": ("bolivya", "bolivia"),
    "jpn": ("japonya", "japan", "j.league", "j1 league", "j2 league", "j3 league"),
    "wal": ("galler", "wales", "cymru"),
    "nir": ("kuzey irlanda", "northern ireland"),
    "aze": ("azerbaycan", "azerbaijan"),
    "kaz": ("kazakistan", "kazakhstan"),
    "bra": ("brezilya", "brazil", "copa do brasil"),
    "arg": ("arjantin", "argentina"),
    "mex": ("meksika", "mexico", "liga mx"),
    "col": ("kolombiya", "colombia"),
    "usa": ("abd ", "mls", "major league soccer"),
    "aus": ("avustralya", "australia", "a-league"),
    "nor": ("norvec", "norway", "eliteserien"),
    "swe": ("isvec", "sweden", "allsvenskan"),
    "fin": ("finlandiya", "finland", "veikkausliiga"),
    "cze": ("cekya", "czech", "czechia"),
    "bul": ("bulgaristan", "bulgaria"),
    "cyp": ("kibris", "cyprus"),
    "svn": ("slovenya", "slovenia"),
    "tun": ("tunus", "tunisia"),
    "alg": ("cezayir", "algeria"),
    "tha": ("tayland", "thailand"),
    "uga": ("uganda",),
    "rwa": ("ruanda", "rwanda"),
    "int": ("uefa", "fifa", "champions league", "europa league", "conference league", "libertadores", "sudamericana", "intercontinental", "afc ", "caf ", "asean"),
}


def _rezerv_mi(ad_temiz):
    s = str(ad_temiz or "").strip()
    if not s or s in REZERV_HARIC:
        return False
    return bool(REZERV_TAKIM_RE.search(s))


def _lig_ulke_kodlari(lig_s):
    ln = unicodedata.normalize("NFKD", norm_tr(lig_s)).encode("ascii", "ignore").decode("ascii").strip()
    if not ln:
        return set()
    # 1) FotMob/ESPN kesin 3 harfli ülke ön eki varsa (ör. "RSA - Premiership", "FRA.coupe_de_france") doğrudan onu dön!
    m_cc = CCODE_PREFIX_RE.match(ln)
    if m_cc:
        cc = CCODE_NORM.get(m_cc.group(1), m_cc.group(1))
        if cc in ULKE_ANAHTAR_GRUPLARI or cc == "int":
            return {cc}
    # 2) Uluslararası turnuva ön eki (fifa. / uefa.)
    if ln.startswith(("uefa.", "fifa.")):
        return {"int"}
    # 3) Ülke adı veya tekil lig adı eşleştirme
    return {kod for kod, kelimeler in ULKE_ANAHTAR_GRUPLARI.items() if any(k in ln for k in kelimeler)}


def _lig_ulke_uyumlu(lig_idd, lig_fm):
    """Tek-takım çapasında farklı ülke/lig çarpışmasını (ör. Kuveyt Al-Arabi vs Katar Al-Arabi) engeller."""
    c1, c2 = _lig_ulke_kodlari(lig_idd), _lig_ulke_kodlari(lig_fm)
    if c1 and c2:
        return bool(c1 & c2)
    return True


def takim_benzerlik(a, b):
    """
    v14.4 Akıllı Takım Eşleştirici:
    SequenceMatcher + kelime kapsama + Al/El önek bağımsızlığı + rezerv (B/II/Jong) koruması.
    """
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    # Rezerv/B takımı ile A takımının (ör. Benfica <-> Benfica B, Ajax <-> Jong Ajax) eşleşmesini engelle!
    if _rezerv_mi(a) != _rezerv_mi(b):
        return min(SequenceMatcher(None, a, b).ratio(), 0.50)
    seq = SequenceMatcher(None, a, b).ratio()
    ta = [t for t in a.split() if len(t) >= 2]
    tb = [t for t in b.split() if len(t) >= 2]
    if not ta or not tb:
        return seq
    sa, sb = set(ta), set(tb)
    short_s, long_s = (sa, sb) if len(sa) <= len(sb) else (sb, sa)
    short_str, long_str = (a, b) if len(a) <= len(b) else (b, a)

    if short_s.issubset(long_s) and len("".join(short_s)) >= 3:
        if not short_s.issubset(GENEL_KELIMELER):
            return max(seq, 0.90)

    if len(short_str) >= 4 and short_str not in GENEL_KELIMELER:
        if re.search(rf"\b{re.escape(short_str)}\b", long_str):
            return max(seq, 0.88)

    # Arapça/İspanyolca "al"/"el" önek farklarını tolere et (Al-Arabi <-> Arabi)
    sa_c = sa - {"al", "el"}
    sb_c = sb - {"al", "el"}
    if sa_c and sb_c:
        if sa_c == sb_c and not sa_c.issubset(GENEL_KELIMELER):
            return max(seq, 0.93)
        sh_c, lg_c = (sa_c, sb_c) if len(sa_c) <= len(sb_c) else (sb_c, sa_c)
        if sh_c.issubset(lg_c) and not sh_c.issubset(GENEL_KELIMELER) and len("".join(sh_c)) >= 3:
            return max(seq, 0.88)

    # Kelime sırası ters dönmüş kulüpler (ör. "eto gyor" <-> "gyori eto")
    if len(ta) >= 2 and len(tb) >= 2:
        seq_sort = SequenceMatcher(None, " ".join(sorted(ta)), " ".join(sorted(tb))).ratio()
        seq = max(seq, seq_sort)

    inter = len(sa & sb)
    if inter > 0:
        tok_cov = inter / min(len(sa), len(sb))
        jacc    = inter / len(sa | sb)
        tok_sc  = 0.55 * tok_cov + 0.45 * jacc
        if inter == 1 and (sa & sb).issubset(GENEL_KELIMELER):
            return seq
        return max(seq, tok_sc)
    return seq


def oyuncu_benzerlik(a, b):
    """
    Oyuncu adı eşleştirme: Farklı oyuncuların (özellikle aynı ilk adlı yedeklerin)
    yanlışlıkla eşleşip 0 dk yerine başka oyuncunun istatistiğini almasını engeller.
    """
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    ta, tb = a.split(), b.split()
    seq = SequenceMatcher(None, a, b).ratio()
    if len(ta) >= 2 and len(tb) >= 2:
        # Soyadlar tamamen farklıysa (ör. Lorenzo Berardi vs Domenico Berardi -> soyad aynı, ilk ad farklı!)
        if ta[-1] == tb[-1] and ta[0][0] != tb[0][0]:
            return min(seq, 0.70)
        if ta[0] == tb[0] and ta[-1] != tb[-1] and SequenceMatcher(None, ta[-1], tb[-1]).ratio() < 0.75:
            return min(seq, 0.72)
    return seq


def kategori_etiketleri(ev_ad, dep_ad, lig_ad=""):
    def _asc(x):
        return unicodedata.normalize("NFKD", norm_tr(x)).encode("ascii", "ignore").decode("ascii")
    e_a, d_a, l_a = _asc(ev_ad), _asc(dep_ad), _asc(lig_ad)
    tam = f"{e_a} {d_a} {l_a}"
    kadin = bool(KADIN_RE.search(tam))
    # Gençlik etiketi: Lig adı gençlik ligiyse VEYA iki takım birden gençlik (U19/U21/U23) ise True.
    # Aksi halde (Serie C'de Juventus U23, Belçika 2. Lig'de Club Brugge U23) profesyonel A lig maçıdır!
    genc = bool(GENC_RE.search(l_a)) or (bool(GENC_RE.search(e_a)) and bool(GENC_RE.search(d_a)))
    return kadin, genc


def lig_oncelik_tier(lig_ad, pazar_say=0, has_oy=False, has_stat=False):
    """
    0 = Ana Dünya Ligleri & UEFA/FIFA/Ulusal Kupalar (ASLA atılmaz)
    1 = Yüksek pazar derinlikli (40+ pazar veya Oyuncu/Korner/Kart açık) (ASLA atılmaz)
    2 = FotMob havuzundaki doğrulanmış orta-pro ligler veya 20..39 pazarlı pro ligler
    3 = Alt / Amatör / Gençlik ligleri (<20 pazar veya amatör/gençlik)
    """
    ln = norm_tr(lig_ad)
    kapsamli_pro = any(k in ln for k in KAPSAMLI_PRO_ANAHTAR)
    amator_mu = (not kapsamli_pro) and any(k in ln for k in AMATOR_LIG_ANAHTAR)
    if not amator_mu:
        if any(k in ln for k in TIER0_LIG_ANAHTAR):
            if any(x in ln for x in ("j.lig 2", "j.lig 3", "serie c", "seri c", "2. lig", "3. lig")):
                if "ingiltere 2. lig" not in ln and "portekiz 2. lig" not in ln and "2. bundesliga" not in ln:
                    return 1
            return 0
    if has_oy or has_stat or pazar_say >= 40:
        return 1
    if kapsamli_pro or ((not amator_mu) and pazar_say >= 20):
        return 2
    return 3


# ==============================================================================
# ADAPTİF KÖTÜ LİG ATICI (data/atilan_ligler.json)
# ==============================================================================
def atilan_ligleri_yukle():
    varsayilan = {"seviye": 0, "kor_ligler": {}, "son_guncelleme": "", "sebep": "", "son_sonuc_ts": 0}
    if TUM_LIGLER_ZORLA or ATILANLARI_SIFIRLA:
        if ATILANLARI_SIFIRLA and os.path.exists(ATILAN_LIG_DOSYA):
            try:
                os.remove(ATILAN_LIG_DOSYA)
            except OSError:
                pass
        return varsayilan
    if not os.path.exists(ATILAN_LIG_DOSYA):
        return varsayilan
    try:
        with open(ATILAN_LIG_DOSYA, "r", encoding="utf-8") as f:
            d = json.load(f)
        if isinstance(d, dict):
            return {
                "seviye": int(d.get("seviye", 0)),
                "kor_ligler": dict(d.get("kor_ligler") or {}),
                "son_guncelleme": str(d.get("son_guncelleme") or ""),
                "sebep": str(d.get("sebep") or ""),
                "son_sonuc_ts": int(d.get("son_sonuc_ts", 0) or 0),
            }
    except Exception:
        pass
    return varsayilan


def atilan_ligleri_kaydet(durum):
    os.makedirs(DATA_DIR, exist_ok=True)
    durum["son_guncelleme"] = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")
    tmp = ATILAN_LIG_DOSYA + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(durum, f, ensure_ascii=False, indent=2, sort_keys=True)
    os.replace(tmp, ATILAN_LIG_DOSYA)


def lig_atilmis_mi(lig_ad, durum, has_kambi=False, has_stat_veya_oy=False):
    """
    Yeni maç kaydedilirken kötü/kör ligleri kademeli olarak eler.
    Tier 0, Tier 1 veya Kambi/Korner/Kart/Oyuncu pazarı olan pro maçlar ASLA atılmaz.
    Saf amatör/gençlik (Juvenil, Tercera, U19/U21/U23 yerel) ligleri AMATOR_FILTRE_AKTIF ile elenir.
    """
    if TUM_LIGLER_ZORLA:
        return False
    ln = norm_tr(lig_ad)
    kapsamli_pro = any(k in ln for k in KAPSAMLI_PRO_ANAHTAR)
    if AMATOR_FILTRE_AKTIF and (not kapsamli_pro) and (not has_stat_veya_oy):
        if any(k in ln for k in SERT_AMATOR_ANAHTAR):
            return True
    if has_kambi or has_stat_veya_oy:
        return False
    tier = lig_oncelik_tier(lig_ad, pazar_say=0, has_oy=False, has_stat=False)
    if tier in (0, 1):
        return False
    sev = int(durum.get("seviye", 0))
    kor = durum.get("kor_ligler") or {}
    # Seviye 0+: Sonuçlanmadığı kanıtlanmış kör Tier 3 amatör/gençlik ligleri atılır
    if ln in kor and tier >= 2:
        return True
    # Seviye 1+: Tüm Tier 3 amatör/gençlik ligleri atılır
    if sev >= 1 and tier >= 3:
        return True
    # Seviye 2+: Kambi/Korner/Kart/Oyuncu olmayan Tier 2 ligleri de atılır
    if sev >= 2 and tier >= 2:
        return True
    return False


def lig_saglik_guncelle(ay_dosyalari, zor_tavan, engel_say, kuyruk_tamam=True):
    """
    Sonuçlandırma sonrası tüm arşivdeki lig sağlığını ölçer:
    - Gerçek sıkıntı (toplam iş tavanı / yoğun 403-429) çıktıysa atma seviyesini 1 kademe artırır.
    - En az KOR_LIG_MIN_MAC (6) bitmiş maçı olup %0 sonuçlanan Tier 3 (amatör/gençlik)
      ve Korner/Kart/Oyuncu içermeyen kör ligleri otomatik kara listeye alır.
    - Kuyruk tamamen bittiyse (kuyruk_tamam=True) son_sonuc_ts damgalanır; bitmediyse bir sonraki sakin turda hemen devam edilir.
    """
    durum = atilan_ligleri_yukle()
    degisti = False
    if kuyruk_tamam:
        durum["son_sonuc_ts"] = int(time.time())
        degisti = True
    if TUM_LIGLER_ZORLA:
        if degisti:
            atilan_ligleri_kaydet(durum)
        return
    now_utc = datetime.now(timezone.utc)

    # 1) Gerçek sıkıntı tespiti -> seviye artır (nazik 3.5 dk cron dilimi sıkıntı sayılmaz!)
    if zor_tavan or engel_say >= 12:
        yeni_sev = min(3, int(durum.get("seviye", 0)) + 1)
        if yeni_sev != durum.get("seviye", 0):
            durum["seviye"] = yeni_sev
            durum["sebep"] = f"Sıkıntı tespit edildi (tavan={zor_tavan}, engel={engel_say}) -> Seviye {yeni_sev}"
            degisti = True
            print(f"🛡️ Adaptif Koruma: {durum['sebep']} (kötü ligler bir sonraki turda otomatik elenecek)")

    # 2) Kör (hiç sonuçlanamayan) Tier 3 ligleri tespit et
    lig_ozet = {}
    for _, pq_path in sorted(ay_dosyalari.items(), reverse=True)[:2]:
        try:
            df = pd.read_parquet(pq_path, columns=["iddaa_id", "lig", "mac_dt_utc", "sonuc", "tur", "secim"])
        except Exception:
            continue
        df["dt_tmp"] = pd.to_datetime(df["mac_dt_utc"], utc=True, errors="coerce")
        eski = df[
            df["dt_tmp"].notna()
            & (df["dt_tmp"] <= now_utc - timedelta(hours=6))
            & (df["dt_tmp"] >= now_utc - timedelta(days=SONUC_PENCERE_GUN))
        ]
        if eski.empty:
            continue
        for (lig_ad, iid), g in eski.groupby(["lig", "iddaa_id"]):
            ln = norm_tr(lig_ad)
            st = lig_ozet.setdefault(ln, {"ad": lig_ad, "tot": 0, "son": 0, "has_rich": False, "max_pz": 0})
            st["tot"] += 1
            if g["sonuc"].isin(["WIN", "LOSE", "VOID"]).any():
                st["son"] += 1
            if len(g) > st["max_pz"]:
                st["max_pz"] = len(g)
            if (g["tur"] == "OY").any() or g["secim"].astype(str).str.contains("Korner|Kart", case=False, na=False).any():
                st["has_rich"] = True

    kor = dict(durum.get("kor_ligler") or {})
    yeni_kor = []
    kurtarilan = []
    for ln, st in lig_ozet.items():
        tier = lig_oncelik_tier(st["ad"], pazar_say=st["max_pz"], has_oy=st["has_rich"], has_stat=st["has_rich"])
        # Daha önce kör işaretlenmiş bir lig artık sonuçlanıyorsa otomatik affet!
        if ln in kor and st["son"] > 0:
            del kor[ln]
            kurtarilan.append(st["ad"])
            degisti = True
        # Tier 3 (amatör/gençlik/<20 pazar) + zengin pazar yok + >=6 bitmiş maç + 0 sonuç -> kör lig!
        elif tier >= 3 and (not st["has_rich"]) and st["tot"] >= KOR_LIG_MIN_MAC and st["son"] == 0:
            if ln not in kor:
                kor[ln] = {"ad": st["ad"], "denenen_mac": st["tot"], "tier": tier}
                yeni_kor.append(st["ad"])
                degisti = True

    if degisti:
        durum["kor_ligler"] = kor
        atilan_ligleri_kaydet(durum)
        if yeni_kor:
            print(f"🧹 {len(yeni_kor)} kör amatör/gençlik ligi kara listeye alındı (toplam {len(kor)} lig): {', '.join(yeni_kor[:8])}{'...' if len(yeni_kor) > 8 else ''}")
        if kurtarilan:
            print(f"♻️ {len(kurtarilan)} lig sonuç vermeye başladı, kara listeden çıkarıldı.")


def power_vig_free_map(opt_map, target_sum=1.0):
    """v13.8 Saf Python Power Method (scipy gerektirmez)."""
    keys = list(opt_map.keys())
    inv  = [1.0 / float(opt_map[k]) for k in keys]
    s    = sum(inv)
    if s <= 0.0:
        return {k: target_sum / max(1, len(keys)) for k in keys}
    if s <= target_sum + 1e-6 or len(keys) < 2:
        return {k: max(1e-4, min(1.0 - 1e-4, v * (target_sum / s))) for k, v in zip(keys, inv)}
    lo, hi = 1.0, 20.0
    f_lo = sum(v ** lo for v in inv) - target_sum
    f_hi = sum(v ** hi for v in inv) - target_sum
    if f_lo > 0.0 and f_hi < 0.0:
        for _ in range(42):
            mid = 0.5 * (lo + hi)
            if sum(v ** mid for v in inv) - target_sum > 0.0:
                lo = mid
            else:
                hi = mid
        k_opt = 0.5 * (lo + hi)
        return {k: max(1e-4, min(1.0 - 1e-4, v ** k_opt)) for k, v in zip(keys, inv)}
    return {k: max(1e-4, min(1.0 - 1e-4, v * (target_sum / s))) for k, v in zip(keys, inv)}


def atomik_parquet(df, path):
    tmp = path + ".tmp"
    df.to_parquet(tmp, index=False)
    os.replace(tmp, path)


def get_json(url, params=None, sessiz=False, headers=None, timeout=18):
    hdr = headers if headers is not None else HDR_IDD
    for deneme in range(3):
        try:
            r = creq.get(url, params=params, headers=hdr, impersonate="chrome", timeout=timeout)
            if r.status_code == 200:
                return r.json()
            if r.status_code in (429, 502, 503):
                time.sleep(1.2 * (deneme + 1))
            else:
                if not sessiz:
                    print(f"⚠️ HTTP {r.status_code}: {url}")
                return None
        except Exception as exc:
            if deneme == 2 and not sessiz:
                print(f"⚠️ Ağ hatası ({url}): {exc}")
            time.sleep(0.8)
    return None


def fotmob_json_get(url, params=None, timeout=10):
    """Opsiyonel FotMob JSON probu (403/429 verirse sessizce None döner, engel sayacını şişirmez)."""
    try:
        r = creq.get(url, params=params, headers=HDR_FM_JSON, impersonate="chrome", timeout=timeout)
        if r.status_code == 200:
            return r.json()
    except Exception:
        pass
    return None


def fotmob_next_data(url):
    global FOTMOB_ENGEL_SAY
    for deneme in range(3):
        try:
            r = creq.get(url, headers=HDR_FM, impersonate="chrome", timeout=16)
            if r.status_code == 200:
                m = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', r.text, re.S)
                if m:
                    return json.loads(m.group(1))
                return None
            if r.status_code in (403, 429):
                FOTMOB_ENGEL_SAY += 1
                time.sleep(1.8 * (deneme + 1))
            elif r.status_code in (502, 503):
                time.sleep(1.5 * (deneme + 1))
            else:
                return None
        except Exception:
            time.sleep(0.6)
    return None


# ==============================================================================
# 0. KAMBİ ÇOKLU OPERATÖR YEDEKLİ (ub -> leo -> paf -> ubse) SHARP KAPANIŞ KATMANI
# ==============================================================================
def _kambi_hdr(op=None):
    orig = KAMBI_OP_INFO.get(op or KAMBI_OP, ("https://www.unibet.com", "GB"))[0]
    return {
        "Accept": "application/json",
        "Accept-Language": "en-US,en;q=0.9",
        "Origin": orig,
        "Referer": orig + "/",
    }


def _kambi_get_yedekli(path_template, timeout=9, max_sure=None, require_key=None):
    global KAMBI_OP
    sirali = [KAMBI_OP] + [op for op, _, _ in KAMBI_OPS_LIST if op != KAMBI_OP]
    bitis = (time.time() + float(max_sure)) if max_sure else None
    for op in sirali:
        if bitis is not None:
            kalan = bitis - time.time()
            if kalan < 1.5:
                break
            req_to = min(float(timeout), max(2.0, kalan))
        else:
            req_to = float(timeout)
        mkt = KAMBI_OP_INFO.get(op, ("https://www.unibet.com", "GB"))[1]
        u   = path_template.format(op=op, mkt=mkt)
        try:
            r = creq.get(u, impersonate="chrome", headers=_kambi_hdr(op), timeout=req_to)
            if r.status_code == 200:
                data = r.json() or {}
                if require_key and not (isinstance(data, dict) and data.get(require_key)):
                    continue
                KAMBI_OP = op
                return data
            if r.status_code not in (403, 429, 500, 502, 503, 504):
                return None
        except Exception:
            continue
    return None


def kambi_indeks_yukle(timeout=10, tekrar=2, max_sure=34.0):
    global KAMBI_INDEKS, KAMBI_OP
    if not KAMBI_AKTIF:
        KAMBI_INDEKS = []
        return []
    bitis = time.time() + float(max_sure)
    d_j = None
    for den in range(max(1, int(tekrar))):
        kalan = bitis - time.time()
        if kalan < 2.5:
            break
        d_j = _kambi_get_yedekli(
            "https://eu-offering-api.kambicdn.com/offering/v2018/{op}/listView/football/all/all/all/matches.json?lang=en_GB&market={mkt}&onlyParticipants=false",
            timeout=min(float(timeout), kalan),
            max_sure=kalan,
            require_key="events",
        )
        if d_j and (d_j.get("events") or []):
            break
        d_j = None
        if den + 1 < int(tekrar) and (bitis - time.time()) > 4.0:
            ops_ad = [op for op, _, _ in KAMBI_OPS_LIST]
            if KAMBI_OP in ops_ad:
                KAMBI_OP = ops_ad[(ops_ad.index(KAMBI_OP) + 1) % len(ops_ad)]
            time.sleep(1.5)
    if not d_j:
        KAMBI_INDEKS = []
        return []
    out = []
    for x in (d_j.get("events") or []):
        e = x.get("event") or {}
        eid = e.get("id")
        hn, an, st_s = str(e.get("homeName") or ""), str(e.get("awayName") or ""), str(e.get("start") or "")
        if not (eid and hn and an and st_s):
            continue
        dt_e = pd.to_datetime(st_s, utc=True, errors="coerce")
        if pd.isna(dt_e):
            continue
        path_s = " / ".join(str(p.get("name") or "") for p in (e.get("path") or []))
        ik, ig = kategori_etiketleri(hn, an, path_s)
        out.append({
            "kmb_id": int(eid), "ts": int(dt_e.timestamp()),
            "hn_t": temiz_ad(hn), "an_t": temiz_ad(an),
            "kadin": ik, "genc": ig,
        })
    KAMBI_INDEKS = out
    return out


def kambi_eslestir(hn, an, lig_ad, ts_m):
    if not KAMBI_INDEKS:
        return None
    fk, fg = kategori_etiketleri(hn, an, lig_ad)
    e1, d1 = temiz_ad(hn), temiz_ad(an)
    en_iyi, en_sk = None, 0.0
    for it in KAMBI_INDEKS:
        if abs(it["ts"] - ts_m) > 7200:
            continue
        if it["kadin"] != fk or it["genc"] != fg:
            continue
        sh = takim_benzerlik(e1, it["hn_t"])
        sa = takim_benzerlik(d1, it["an_t"])
        if min(sh, sa) < 0.55:
            continue
        sk = 0.5 * (sh + sa)
        if sk > en_sk:
            en_sk, en_iyi = sk, it
    return en_iyi if en_sk >= 0.70 else None


def kambi_pazar_cek(kmb_meta):
    if not kmb_meta:
        return {}
    d_ev = _kambi_get_yedekli(
        f"https://eu-offering-api.kambicdn.com/offering/v2018/{{op}}/betoffer/event/{kmb_meta['kmb_id']}.json?lang=en_GB&market={{mkt}}&includeParticipants=true",
        timeout=8,
        max_sure=11.0,
    )
    if not d_ev:
        return {}
    bos = d_ev.get("betOffers") or []
    hn_t, an_t = kmb_meta["hn_t"], kmb_meta["an_t"]
    out = {}
    for b in bos:
        if b.get("suspended"):
            continue
        crit = b.get("criterion") or {}
        lbl  = str(crit.get("label") or "").strip()
        lb_l = lbl.lower()
        outs = b.get("outcomes") or []
        if len(outs) < 2 or not all(o.get("status", "OPEN") == "OPEN" for o in outs):
            continue
        opt_map, lines = {}, set()
        valid = True
        for o in outs:
            od_raw = o.get("odds")
            if not od_raw or int(od_raw) <= 1010:
                valid = False
                break
            od_f = round(int(od_raw) / 1000.0, 3)
            olbl = str(o.get("label") or o.get("type") or "").strip()
            opt_map[olbl] = od_f
            if o.get("line") is not None:
                lines.add(round(float(o["line"]) / 1000.0, 2))
        if (not valid) or (len(opt_map) < 2):
            continue

        pow_p  = power_vig_free_map(opt_map, target_sum=1.0)
        line_v = next(iter(lines)) if len(lines) == 1 else None
        line_s = f"{line_v:.1f}" if (line_v is not None and abs(line_v * 2 - round(line_v * 2)) < 0.01) else ""

        def _ek(pz_k, kmb_lbl):
            if kmb_lbl in opt_map:
                out[pz_k] = (round(opt_map[kmb_lbl], 3), round(pow_p[kmb_lbl] * 100.0, 2))

        if lb_l == "total corners" and line_s in ("7.5", "8.5", "9.5", "10.5", "11.5", "12.5"):
            _ek(f"Korner {line_s} Üst", "Over"); _ek(f"Korner {line_s} Alt", "Under")
        elif lb_l == "total corners - 1st half" and line_s in ("3.5", "4.5", "5.5"):
            _ek(f"İY Korner {line_s} Üst", "Over"); _ek(f"İY Korner {line_s} Alt", "Under")
        elif lb_l == "most corners" and len(opt_map) == 3:
            _ek("Çok Korner 1", "1"); _ek("Çok Korner X", "X"); _ek("Çok Korner X", "Tie"); _ek("Çok Korner 2", "2")
        elif lb_l.startswith("total corners by ") and (not any(x in lb_l for x in ("half", "1st", "2nd", "first", "second", "extra", "overtime", "minute", "interval", "penalt"))) and line_s in ("2.5", "3.5", "4.5", "5.5", "6.5"):
            t_nm = temiz_ad(lbl[len("Total Corners by "):])
            sh_r = takim_benzerlik(t_nm, hn_t)
            sa_r = takim_benzerlik(t_nm, an_t)
            if max(sh_r, sa_r) >= 0.62 and abs(sh_r - sa_r) >= 0.08:
                tf = "Ev" if sh_r > sa_r else "Dep"
                _ek(f"{tf} Korner {line_s} Üst", "Over"); _ek(f"{tf} Korner {line_s} Alt", "Under")
        elif lb_l.startswith("total goals by ") and (not any(x in lb_l for x in ("half", "1st", "2nd", "first", "second", "extra", "overtime", "minute", "interval", "penalt"))) and line_s in ("0.5", "1.5", "2.5"):
            t_nm = temiz_ad(lbl[len("Total Goals by "):])
            sh_r = takim_benzerlik(t_nm, hn_t)
            sa_r = takim_benzerlik(t_nm, an_t)
            if max(sh_r, sa_r) >= 0.62 and abs(sh_r - sa_r) >= 0.08:
                tf = "Ev" if sh_r > sa_r else "Dep"
                _ek(f"{tf} Gol {line_s} Üst", "Over"); _ek(f"{tf} Gol {line_s} Alt", "Under")
        elif lb_l == "total cards" and line_s in ("2.5", "3.5", "4.5", "5.5", "6.5", "7.5"):
            _ek(f"Kart {line_s} Üst", "Over"); _ek(f"Kart {line_s} Alt", "Under")
        elif lb_l == "total cards - 1st half" and line_s in ("1.5", "2.5"):
            _ek(f"İY Kart {line_s} Üst", "Over"); _ek(f"İY Kart {line_s} Alt", "Under")
        elif lb_l == "total goals" and line_s in ("1.5", "2.5", "3.5"):
            _ek(f"Gol {line_s} Üst", "Over"); _ek(f"Gol {line_s} Alt", "Under")
        elif lb_l == "total goals - 1st half" and line_s in ("0.5", "1.5"):
            _ek(f"İY {line_s} Üst", "Over"); _ek(f"İY {line_s} Alt", "Under")
        elif lb_l == "both teams to score":
            _ek("KG Var", "Yes"); _ek("KG Yok", "No")
        elif lb_l == "full time" and set(opt_map.keys()) == {"1", "X", "2"}:
            _ek("MS 1", "1"); _ek("MS X", "X"); _ek("MS 2", "2")
    return out


# ==============================================================================
# 1. İDDAA LİG & PAZAR ÇÖZÜCÜ (v14.0 — DİNAMİK 2_914 + TOPLAM KURTARIŞ TEMİZLİĞİ)
# ==============================================================================
def lig_haritasi_olustur(ev_raw, cfg_raw):
    lmap = {}

    def ekle_liste(lst):
        if isinstance(lst, dict):
            for k, v in lst.items():
                if isinstance(v, dict):
                    ad = str(v.get("n") or v.get("name") or v.get("sn") or "").strip()
                    if ad: lmap[id_norm(k)] = ad
                elif isinstance(v, str) and v.strip():
                    lmap[id_norm(k)] = v.strip()
        elif isinstance(lst, list):
            for item in lst:
                if not isinstance(item, dict): continue
                cid = id_norm(item.get("i") or item.get("id") or item.get("ci") or "")
                ad  = str(item.get("n") or item.get("name") or item.get("sn") or "").strip()
                ulke = str(item.get("cn") or item.get("countryName") or "").strip()
                if cid and ad:
                    lmap[cid] = f"{ulke} - {ad}" if (ulke and ulke.lower() not in ad.lower()) else ad

    for raw in (ev_raw, cfg_raw):
        d = (raw or {}).get("data") or {}
        if isinstance(d, dict):
            for k in ("competitions", "leagues", "c", "comp"):
                if k in d:
                    ekle_liste(d[k])

    for url, prm in [
        ("https://sportsbookv2.iddaa.com/sportsbook/competitions", {"st": 1}),
        ("https://sportsbookv2.iddaa.com/sportsbook/competitions", None),
    ]:
        if lmap:
            break
        res = get_json(url, params=prm, sessiz=True)
        if res:
            d = res.get("data")
            if isinstance(d, list): ekle_liste(d)
            elif isinstance(d, dict): ekle_liste(d.get("competitions") or d.get("c") or d)

    return lmap


def lig_adi_bul(e, det_data, lig_map):
    for obj in (e, det_data or {}):
        if not isinstance(obj, dict): continue
        for k in ("cn", "competitionName", "leagueName", "ln"):
            v = str(obj.get(k) or "").strip()
            if v: return v
        c_obj = obj.get("c")
        if isinstance(c_obj, dict):
            v = str(c_obj.get("n") or c_obj.get("name") or "").strip()
            if v: return v
        for k in ("ci", "cid", "competitionId", "lid"):
            cid = id_norm(obj.get(k) or "")
            if cid and cid in lig_map:
                return lig_map[cid]
    cid_son = id_norm(e.get("ci") or e.get("cid") or (det_data or {}).get("ci") or "")
    return f"Lig_{cid_son}" if cid_son else "Bilinmiyor"


def _stat_pazar_tipi_coz(kod, ad_l):
    """2_912 / 2_913 / 2_914 pazar tipini İddaa market_cfg adından dinamik doğrular."""
    if kod == "2_912":
        return "Şut"
    if kod == "2_913":
        return "İsb.Şut"
    if kod == "2_914":
        if any(k in ad_l for k in ("top calma", "tackle", "mudahale")):
            return "Top Çalma"
        if "ofsayt" in ad_l:
            return "Ofsayt"
        return "Faul"
    return None


def iddaa_tam_coz(pazar_listesi, market_cfg, hn_t="", an_t=""):
    mac_pz, tk_pz, oy_pz, tk_gorulen = {}, [], [], set()
    for mk in pazar_listesi or []:
        kod  = f"{mk.get('t')}_{mk.get('st')}"
        ad_l = norm_tr(market_cfg.get(kod, ""))
        sov  = str(mk.get("sov") or "").replace(",", ".").strip()
        opts = mk.get("o") or []
        if not opts: continue

        if kod in ("2_912", "2_913", "2_914"):
            tip = _stat_pazar_tipi_coz(kod, ad_l)
            if not tip or tip == "Ofsayt":
                continue
            for o in opts:
                odd = float(o.get("odd") or 0)
                if odd <= 1.01: continue
                oname = str(o.get("n") or "").strip()
                on_l  = norm_tr(oname)
                if YARI_ON_RE.match(on_l): continue
                m_top = TOP_ON_RE.match(on_l)
                if m_top:
                    esik = int(m_top.group(1))
                    if (tip, "Top", esik) not in tk_gorulen:
                        tk_gorulen.add((tip, "Top", esik))
                        tk_pz.append({"tip": tip, "tf": "Top", "esik": esik, "oran": odd})
                    continue
                mm = ESIK_RE.match(oname)
                if not mm: continue
                t_ad, esik = temiz_ad(mm.group(1)), int(mm.group(2))
                sh, sa = takim_benzerlik(t_ad, hn_t), takim_benzerlik(t_ad, an_t)
                if max(sh, sa) >= 0.65 and abs(sh - sa) >= 0.05:
                    tf_k = "Ev" if sh > sa else "Dep"
                    if (tip, tf_k, esik) not in tk_gorulen:
                        tk_gorulen.add((tip, tf_k, esik))
                        tk_pz.append({"tip": tip, "tf": tf_k, "esik": esik, "oran": odd})
            continue

        if kod in ("2_12", "2_799", "2_852", "2_890", "2_794", "2_858"):
            tip = {"2_12": "gol", "2_799": "isb", "2_852": "sut", "2_890": "kurt", "2_794": "kart", "2_858": "tck"}[kod]
            for o in opts:
                odd = float(o.get("odd") or 0)
                if odd <= 1.01: continue
                oname = str(o.get("n") or "").strip()
                on_l  = norm_tr(oname)
                if YARI_ON_RE.match(on_l): continue
                # "Toplam 8+" gibi takım/maç geneli kurtarış seçeneklerinin Oyuncu sekmesine sızmasını engelle
                if TOP_ON_RE.match(on_l):
                    continue
                if tip == "gol":
                    oy_ad = temiz_ad(oname)
                    if oy_ad and oy_ad not in ("toplam", "ev", "dep", "mac", "yok"):
                        oy_pz.append({"tip": "gol", "ad_t": oy_ad, "esik": 1, "oran": odd})
                else:
                    mm = ESIK_RE.match(oname)
                    if mm:
                        oy_ad = temiz_ad(mm.group(1))
                        if oy_ad and oy_ad not in ("toplam", "ev", "dep", "mac", "yok"):
                            oy_pz.append({"tip": tip, "ad_t": oy_ad, "esik": int(mm.group(2)), "oran": odd})
            continue

        if any(float(o.get("odd") or 0) <= 1.01 for o in opts): continue
        opt_map = {str(o.get("n") or "").strip(): float(o.get("odd")) for o in opts}
        imp = sum(1.0 / v for v in opt_map.values())
        if imp <= 0: continue
        is_cs = ("cifte sans" in ad_l) and all(x not in ad_l for x in ("yari", "kart", "oyuncu")) and (len(opt_map) == 3)
        hedef_top = 2.0 if is_cs else 1.0
        marj_p = max(0.0, (imp / hedef_top - 1.0) * 100.0)
        pow_p  = power_vig_free_map(opt_map, target_sum=hedef_top)

        def ekle(k, opt_n):
            if opt_n in opt_map:
                mac_pz[k] = {"oran": opt_map[opt_n], "piy_p": pow_p[opt_n], "marj": marj_p}

        if kod == "2_48" and sov in ("7.5", "8.5", "9.5", "10.5", "11.5", "12.5"):
            ekle(f"Korner {sov} Üst", "Üst"); ekle(f"Korner {sov} Alt", "Alt")
        elif kod == "2_49" and sov in ("3.5", "4.5", "5.5"):
            ekle(f"İY Korner {sov} Üst", "Üst"); ekle(f"İY Korner {sov} Alt", "Alt")
        elif kod == "2_52" and sov in ("", "0", "0.0"):
            ekle("Çok Korner 1", "1"); ekle("Çok Korner X", "0"); ekle("Çok Korner X", "X"); ekle("Çok Korner 2", "2")
        elif kod == "2_822" and sov in ("3.5", "4.5", "5.5", "6.5"):
            ekle(f"Ev Korner {sov} Üst", "Üst"); ekle(f"Ev Korner {sov} Alt", "Alt")
        elif kod == "2_823" and sov in ("2.5", "3.5", "4.5", "5.5"):
            ekle(f"Dep Korner {sov} Üst", "Üst"); ekle(f"Dep Korner {sov} Alt", "Alt")
        elif kod == "2_658" and sov in ("2.5", "3.5", "4.5", "5.5", "6.5", "7.5"):
            ekle(f"Kart {sov} Üst", "Üst"); ekle(f"Kart {sov} Alt", "Alt")
        elif kod == "2_865" and sov in ("1.5", "2.5"):
            ekle(f"İY Kart {sov} Üst", "Üst"); ekle(f"İY Kart {sov} Alt", "Alt")
        elif kod == "2_821":
            ekle("2Y KG Var", "Var"); ekle("2Y KG Yok", "Yok")
        elif kod == "2_700" and sov == "2.5":
            for on_r, ov in opt_map.items():
                ol = norm_tr(on_r)
                if "ust" in ol and "var" in ol:   mac_pz["KG Var & 2.5 Üst"] = {"oran": ov, "piy_p": pow_p[on_r], "marj": marj_p}
                elif "alt" in ol and "yok" in ol: mac_pz["KG Yok & 2.5 Alt"] = {"oran": ov, "piy_p": pow_p[on_r], "marj": marj_p}
        elif kod == "2_698":
            for on_r, ov in opt_map.items():
                ol = norm_tr(on_r)
                if re.match(r"^1\b", ol) and "var" in ol:   mac_pz["MS 1 & KG Var"] = {"oran": ov, "piy_p": pow_p[on_r], "marj": marj_p}
                elif re.match(r"^2\b", ol) and "var" in ol: mac_pz["MS 2 & KG Var"] = {"oran": ov, "piy_p": pow_p[on_r], "marj": marj_p}
                elif re.match(r"^1\b", ol) and "yok" in ol: mac_pz["MS 1 & KG Yok"] = {"oran": ov, "piy_p": pow_p[on_r], "marj": marj_p}
                elif re.match(r"^2\b", ol) and "yok" in ol: mac_pz["MS 2 & KG Yok"] = {"oran": ov, "piy_p": pow_p[on_r], "marj": marj_p}
        elif kod in ("2_7", "2_618", "2_703") and sov in ("1.5", "2.5", "3.5"):
            for on_r, ov in opt_map.items():
                ol = norm_tr(on_r)
                if re.match(r"^1\b", ol) and "ust" in ol and sov in ("1.5", "2.5"): mac_pz[f"MS 1 & {sov} Üst"] = {"oran": ov, "piy_p": pow_p[on_r], "marj": marj_p}
                elif re.match(r"^2\b", ol) and "ust" in ol and sov in ("1.5", "2.5"): mac_pz[f"MS 2 & {sov} Üst"] = {"oran": ov, "piy_p": pow_p[on_r], "marj": marj_p}
                elif re.match(r"^1\b", ol) and "alt" in ol and sov == "3.5": mac_pz["MS 1 & 3.5 Alt"] = {"oran": ov, "piy_p": pow_p[on_r], "marj": marj_p}
                elif re.match(r"^2\b", ol) and "alt" in ol and sov == "3.5": mac_pz["MS 2 & 3.5 Alt"] = {"oran": ov, "piy_p": pow_p[on_r], "marj": marj_p}
        elif ad_l in ("mac sonucu", "mac sonu") or (set(opt_map.keys()) == {"1", "0", "2"} and all(x not in ad_l for x in ("yari","handikap","korner","kart"))):
            ekle("MS 1", "1"); ekle("MS X", "0"); ekle("MS 2", "2")
        elif "cifte sans" in ad_l and all(x not in ad_l for x in ("yari", "kart", "oyuncu")):
            ekle("ÇS 1X", "1-0"); ekle("ÇS X2", "0-2"); ekle("ÇS 12", "1-2")
            ekle("ÇS 1X", "1X");  ekle("ÇS X2", "X2");  ekle("ÇS 12", "12")
        elif "karsilikli gol" in ad_l and all(x not in ad_l for x in ("yari","ve","ust","alt")):
            ekle("KG Var", "Var"); ekle("KG Yok", "Yok")
        elif ("ev sahibi" in ad_l) and ("alt/ust" in ad_l or "ust/alt" in ad_l or "toplam gol" in ad_l) and all(x not in ad_l for x in ("yari","korner","kart","sut","faul","ve","handikap","karsilikli","dakika","sonuc","fark")):
            if sov in ("0.5", "1.5", "2.5"):
                ekle(f"Ev Gol {sov} Üst", "Üst"); ekle(f"Ev Gol {sov} Alt", "Alt")
        elif ("deplasman" in ad_l) and ("alt/ust" in ad_l or "ust/alt" in ad_l or "toplam gol" in ad_l) and all(x not in ad_l for x in ("yari","korner","kart","sut","faul","ve","handikap","karsilikli","dakika","sonuc","fark")):
            if sov in ("0.5", "1.5", "2.5"):
                ekle(f"Dep Gol {sov} Üst", "Üst"); ekle(f"Dep Gol {sov} Alt", "Alt")
        elif ("alt/ust" in ad_l or "toplam gol" in ad_l) and all(x not in ad_l for x in ("yari","ev","deplasman","korner","kart","sut","faul","ve","takim")):
            if sov in ("1.5", "2.5", "3.5"): ekle(f"Gol {sov} Üst", "Üst"); ekle(f"Gol {sov} Alt", "Alt")
        elif ("1. yari" in ad_l or "ilk yari" in ad_l) and ("alt/ust" in ad_l or "gol" in ad_l) and all(x not in ad_l for x in ("korner","kart","karsilikli","ev","deplasman","ve","sonuc")):
            if sov in ("0.5", "1.5"): ekle(f"İY {sov} Üst", "Üst"); ekle(f"İY {sov} Alt", "Alt")
    return mac_pz, tk_pz, oy_pz


def mac_batch_cek(batch, market_cfg, lig_map, atilan_durum, sniper_turu=False):
    """Bir grup maçın o anki İddaa + Kambi Sharp oranlarını paralel çeker; atılan kör/kötü ligleri eler."""
    def _tek(item):
        e, ts_m = item
        iid = id_norm(e["i"])
        hn, an = str(e["hn"]), str(e["an"])
        lig_on = lig_adi_bul(e, None, lig_map)

        # Kambi eşleşmesini önceden kontrol et: Kambi açılmışsa kötü lig olsa bile yakala!
        kmb_meta = None
        if KAMBI_AKTIF and KAMBI_INDEKS:
            kmb_meta = kambi_eslestir(hn, an, lig_on, ts_m)

        # Eğer lig daha önce atılmışsa ve maçta Kambi de yoksa detay isteği bile atma
        if lig_on != "Bilinmiyor" and not lig_on.startswith("Lig_"):
            if lig_atilmis_mi(lig_on, atilan_durum, has_kambi=bool(kmb_meta), has_stat_veya_oy=False):
                # Bülten özetinde zengin pazar (Korner/Kart/Oyuncu) var mı bak; yoksa direkt pas geç
                ozet_m = e.get("m") or []
                zengin_kod = {"2_48", "2_49", "2_658", "2_822", "2_823", "2_12", "2_799", "2_852", "2_794", "2_858"}
                has_zengin = any(f"{mk.get('t')}_{mk.get('st')}" in zengin_kod for mk in ozet_m)
                if not has_zengin:
                    return []

        det = get_json(f"https://sportsbookv2.iddaa.com/sportsbook/event/{iid}", sessiz=True)
        det_data = (det.get("data") or {}) if det else {}
        if int(round(ts_m - time.time())) <= 0:
            return []
        if sniper_turu:
            mlist = det_data.get("m") or []
        else:
            mlist = (det_data.get("m") or []) if det_data else (e.get("m") or [])
        if not mlist:
            return []
        now_dt = datetime.now(timezone.utc)
        kalan_ham = int(round(ts_m - now_dt.timestamp()))
        if kalan_ham < 0:
            return []
        kalan_sn = max(0, kalan_ham)
        kalan_dk = round(kalan_sn / 60.0, 2)
        now_iso  = now_dt.strftime("%Y-%m-%d %H:%M:%S")
        lig_ad   = lig_adi_bul(e, det_data, lig_map)
        mac_pz, tk_pz, oy_pz = iddaa_tam_coz(mlist, market_cfg, temiz_ad(hn), temiz_ad(an))

        has_stat_oy = bool(oy_pz) or bool(tk_pz) or any(("Korner" in k or "Kart" in k) for k in mac_pz.keys())
        if lig_atilmis_mi(lig_ad, atilan_durum, has_kambi=bool(kmb_meta), has_stat_veya_oy=has_stat_oy):
            return []

        kmb_pz = kambi_pazar_cek(kmb_meta) if kmb_meta else {}

        mac_dt_utc = datetime.fromtimestamp(ts_m, tz=timezone.utc)
        ay_key = mac_dt_utc.strftime("%Y_%m")
        dt_str = mac_dt_utc.strftime("%Y-%m-%d %H:%M:%S")
        mbc    = int(e.get("mbc") or 1)

        base = {
            "ay_key": ay_key, "iddaa_id": iid, "mac_dt_utc": dt_str, "lig": lig_ad,
            "hn": hn, "an": an, "mbs": mbc, "kalan_dk": kalan_dk, "kalan_sn": kalan_sn,
            "yakalama_utc": now_iso, "sonuc": "BEKLIYOR", "gerceklesen": "",
            "kmb_oran": float("nan"), "kmb_piy": float("nan"), "detay_deneme": 0,
        }
        rows = []
        for sec, v in mac_pz.items():
            ko, kp = kmb_pz.get(sec, (float("nan"), float("nan")))
            rows.append(dict(base, tur="MAC", secim=sec, oran=round(float(v["oran"]), 3),
                             piy=round(float(v["piy_p"]) * 100.0, 2), marj=round(float(v.get("marj", 0.0)), 2),
                             kmb_oran=ko, kmb_piy=kp))
        for it in tk_pz:
            oran = float(it["oran"])
            rows.append(dict(base, tur="TK", secim=f"{it['tf']} {it['tip']} {it['esik']}+", oran=round(oran, 3),
                             piy=round(min(0.95, TEK_YON_MARJ_TK / oran) * 100.0, 2),
                             marj=round((1.0 / TEK_YON_MARJ_TK - 1.0) * 100.0, 2)))
        for it in oy_pz:
            oran = float(it["oran"])
            rows.append(dict(base, tur="OY", secim=f"OY|{it['tip']}|{it['esik']}|{it['ad_t']}", oran=round(oran, 3),
                             piy=round(min(0.95, TEK_YON_MARJ_OY / oran) * 100.0, 2),
                             marj=round((1.0 / TEK_YON_MARJ_OY - 1.0) * 100.0, 2)))
        return rows

    out = []
    with ThreadPoolExecutor(max_workers=10) as ex:
        for fut in as_completed([ex.submit(_tek, it) for it in batch]):
            try:
                out.extend(fut.result())
            except Exception:
                continue
    return out


# ==============================================================================
# 2. ÇOK KATMANLI SONUÇLANDIRICI: FOTMOB GÜNLÜK API + İDDAA SONUÇ + 9x SEZON HAVUZU
# ==============================================================================
def _sayi_al(v):
    if v is None: return None
    try:
        return float(str(v).split("(")[0].split("/")[0].strip())
    except Exception:
        return None


def _skor_ayikla(m, st):
    eg = _sayi_al((m.get("home") or {}).get("score"))
    dg = _sayi_al((m.get("away") or {}).get("score"))
    if eg is not None and dg is not None:
        return eg, dg
    for sk_k in ("scoreStr", "score"):
        sv = str(st.get(sk_k) or "").strip()
        mm = re.match(r"^(\d+)\s*[-–—:]\s*(\d+)$", sv)
        if mm:
            return float(mm.group(1)), float(mm.group(2))
    return None, None


def _iy_skor_ayikla_obj(st):
    """Status/halfs objesinden varsa İY skorunu çıkarır."""
    if not isinstance(st, dict):
        return None, None
    h_obj = st.get("halfs")
    if isinstance(h_obj, dict):
        for hk in ("firstHalf", "firstHalfScore", "halfTime", "ht"):
            hv = h_obj.get(hk)
            if isinstance(hv, (list, tuple)) and len(hv) >= 2:
                v0, v1 = _sayi_al(hv[0]), _sayi_al(hv[1])
                if v0 is not None and v1 is not None:
                    return v0, v1
            elif hv is not None:
                m_fh = re.match(r"^\s*(\d+)\s*[-–—:]\s*(\d+)\s*$", str(hv))
                if m_fh:
                    return float(m_fh.group(1)), float(m_fh.group(2))
    return None, None


def _utc_ts_coz(val):
    if val is None or val == "":
        return None
    if isinstance(val, (int, float)):
        v = float(val)
        return v / 1000.0 if v > 1e11 else v
    dt = pd.to_datetime(str(val), utc=True, errors="coerce")
    return float(dt.timestamp()) if pd.notna(dt) else None


def _fotmob_lig_listesinden_maclar(lig_lst):
    maclar = []
    if not isinstance(lig_lst, list):
        return maclar
    for lg in lig_lst:
        if not isinstance(lg, dict):
            continue
        _cc_l = str(lg.get("ccode") or lg.get("countryCode") or "").strip()
        lg_ad = f"{_cc_l} - {lg.get('name') or ''}".strip(" -")
        for m in (lg.get("matches") or []):
            st = m.get("status") or {}
            is_iptal = bool(st.get("cancelled") or st.get("postponed"))
            if (not st.get("finished")) and (not is_iptal):
                continue
            if st.get("awarded"):
                continue
            mid = id_norm(m.get("id") or "")
            h_ad = str((m.get("home") or {}).get("name") or "")
            a_ad = str((m.get("away") or {}).get("name") or "")
            dt_s = st.get("utcTime") or m.get("timeTS") or ""
            eg, dg = _skor_ayikla(m, st)
            iy_eg, iy_dg = _iy_skor_ayikla_obj(st)
            if eg == 0 and dg == 0:
                iy_eg, iy_dg = 0.0, 0.0
            if mid and h_ad and a_ad:
                fmk, fmg = kategori_etiketleri(h_ad, a_ad, lg_ad)
                maclar.append({
                    "mid": mid, "hn_t": temiz_ad(h_ad), "an_t": temiz_ad(a_ad),
                    "hn": h_ad, "an": a_ad, "lig_fm": lg_ad,
                    "kadin": fmk, "genc": fmg,
                    "ts": _utc_ts_coz(dt_s),
                    "ev_gol": (None if is_iptal else eg), "dep_gol": (None if is_iptal else dg),
                    "iy_ev_gol": (None if is_iptal else iy_eg), "iy_dep_gol": (None if is_iptal else iy_dg),
                    "iptal": is_iptal,
                })
    return maclar


def _fotmob_gunluk_api_cek(tarih_ymd):
    """Tek istekle FotMob'daki TÜM dünya liglerinin günlük biten maçlarını (200+ lig) çeker."""
    for url in (
        f"https://www.fotmob.com/api/matches?date={tarih_ymd}&timezone=UTC",
        f"https://www.fotmob.com/api/data/matches?date={tarih_ymd}&timezone=UTC",
    ):
        data = fotmob_json_get(url, timeout=14)
        if isinstance(data, dict):
            lig_lst = data.get("leagues") or (data.get("matches") or {}).get("leagues") or []
            maclar = _fotmob_lig_listesinden_maclar(lig_lst)
            if maclar:
                return maclar

    for url in (f"https://www.fotmob.com/?date={tarih_ymd}", f"https://www.fotmob.com/en?date={tarih_ymd}"):
        data = fotmob_next_data(url)
        if not data:
            continue
        pp = (data.get("props") or {}).get("pageProps") or {}
        lig_lst = (
            pp.get("leagues")
            or (pp.get("initialData") or {}).get("leagues")
            or (pp.get("matches") or {}).get("leagues")
            or []
        )
        maclar = _fotmob_lig_listesinden_maclar(lig_lst)
        if maclar:
            return maclar
    return []


def _fotmob_ek_lig_kesfet(bekleyen_ligler, mevcut_idler):
    """
    FotMob günlük API kapalıysa, /api/allLeagues kataloğundan arşivde bekleyen
    eksik profesyonel liglerin (Serie C, EFL Trophy, J2, İskoçya Champ vb.) ID'lerini otomatik keşfeder.
    """
    if not bekleyen_ligler:
        return []
    data = fotmob_json_get("https://www.fotmob.com/api/allLeagues", timeout=12)
    if not isinstance(data, dict):
        return []
    katalog = []
    for bolum_k in ("international", "popular"):
        for lg in (data.get(bolum_k) or []):
            if isinstance(lg, dict) and lg.get("id"):
                katalog.append((int(lg["id"]), norm_tr(lg.get("name") or ""), ""))
    for ulke in (data.get("countries") or []):
        if not isinstance(ulke, dict):
            continue
        u_ad = norm_tr(ulke.get("name") or "")
        for lg in (ulke.get("leagues") or []):
            if isinstance(lg, dict) and lg.get("id"):
                katalog.append((int(lg["id"]), norm_tr(lg.get("name") or ""), u_ad))

    ozel_lig_map = {
        "fransa kupasi": "france coupe de france",
        "hollanda kupasi": "netherlands knvb beker",
        "fifa kitalararasi kupa": "fifa intercontinental cup",
        "romanya kupasi": "romania cupa romaniei",
        "portekiz kupasi": "portugal taca de portugal",
        "portekiz 3.lig": "portugal liga 3",
        "portekiz 3 lig": "portugal liga 3",
        "isvicre kupasi": "switzerland schweizer pokal",
        "avusturya kupasi": "austria ofb cup",
        "yunanistan kupasi": "greece cup",
        "italya serie a, women": "italy serie a femminile",
        "avustralya a-league, women": "australia a-league women",
        "japonya j.lig 3": "japan j3 league",
        "hollanda tweede divisie": "netherlands tweede divisie",
        "tayland 1.lig": "thailand thai league 1",
        "azerbaycan premier lig": "azerbaijan premier league",
        "misir 2. lig": "egypt second division",
    }
    ulke_tr_en = {
        "ingiltere": "england", "ispanya": "spain", "italya": "italy", "almanya": "germany",
        "fransa": "france", "hollanda": "netherlands", "portekiz": "portugal", "belcika": "belgium",
        "iskocya": "scotland", "avusturya": "austria", "isvicre": "switzerland", "danimarka": "denmark",
        "norvec": "norway", "isvec": "sweden", "polonya": "poland", "turkiye": "turkey",
        "yunanistan": "greece", "japonya": "japan", "brezilya": "brazil", "arjantin": "argentina",
        "misir": "egypt", "galler": "wales", "kuzey irlanda": "northern ireland",
        "suudi arabistan": "saudi arabia", "bolivya": "bolivia", "guney afrika": "south africa",
        "romanya": "romania", "hirvatistan": "croatia", "sirbistan": "serbia", "fas": "morocco",
        "kolombiya": "colombia", "endonezya": "indonesia", "uganda": "uganda", "ruanda": "rwanda",
        "kuveyt": "kuwait", "urdun": "jordan", "gurcistan": "georgia", "azerbaycan": "azerbaijan",
        "tayland": "thailand", "avustralya": "australia", "hindistan": "india", "iran": "iran",
        "macaristan": "hungary", "cekya": "czechia", "bulgaristan": "bulgaria", "kibris": "cyprus",
        "finlandiya": "finland", "izlanda": "iceland", "meksika": "mexico", "sili": "chile",
        "peru": "peru", "ekvador": "ecuador", "uruguay": "uruguay", "paraguay": "paraguay",
        "cezayir": "algeria", "tunus": "tunisia", "malezya": "malaysia", "vietnam": "vietnam",
        "birlesik arap emirlikleri": "uae", "katar": "qatar", "umman": "oman", "etiyopya": "ethiopia",
        "senegal": "senegal", "jamaika": "jamaica", "andorra": "andorra", "irlanda": "ireland",
    }

    yeni_idler = []
    gorulen = set(mevcut_idler)
    for b_lig in bekleyen_ligler:
        bn = norm_tr(b_lig)
        if bn in ozel_lig_map:
            bn_en = ozel_lig_map[bn]
        else:
            bn_en = bn
            for tr_u, en_u in ulke_tr_en.items():
                if tr_u in bn_en:
                    bn_en = bn_en.replace(tr_u, en_u)
                    break
            bn_en = bn_en.replace("kupasi", "cup").replace("kupa", "cup").replace("kadinlar", "women").replace("super lig", "super league")
        en_sk, en_id = 0.0, None
        for lid, l_ad, u_ad in katalog:
            if lid in gorulen:
                continue
            tam_fm = f"{u_ad} {l_ad}".strip()
            sk = SequenceMatcher(None, bn_en, tam_fm).ratio()
            if u_ad and u_ad in bn_en:
                sk = max(sk, 0.45 + 0.55 * SequenceMatcher(None, bn_en.replace(u_ad, "").strip(), l_ad).ratio())
            if sk > en_sk:
                en_sk, en_id = sk, lid
        if en_id and en_sk >= 0.72:
            gorulen.add(en_id)
            yeni_idler.append(en_id)
            if len(yeni_idler) >= 45:
                break
    return yeni_idler


def _fotmob_sezon_havuzu_yukle(hedef_gunler, bekleyen_ligler, deadline_ts):
    """
    v14.0 9x Hızlı Sezon Havuzu:
    Günlük API boş dönerse her ligin fikstürünü gün başına değil, ÇALIŞTIRMA BAŞINA YALNIZCA 1 KEZ çeker
    ve hedef_gunler kümesindeki tüm bitmiş maçları tek seferde gun_cache'e dağıtır.
    """
    hedef_set = set(hedef_gunler)
    ek_idler  = _fotmob_ek_lig_kesfet(bekleyen_ligler, YEDEK_FOTMOB_LIGLER)
    tum_idler = list(YEDEK_FOTMOB_LIGLER) + ek_idler
    if ek_idler:
        print(f"🔎 FotMob allLeagues keşfi: +{len(ek_idler)} eksik lig havuza eklendi (toplam {len(tum_idler)} lig)")

    def _lig_biten_tum(lid):
        d = fotmob_next_data(f"https://www.fotmob.com/leagues/{lid}/fixtures/league")
        if not d:
            return []
        pp = (d.get("props") or {}).get("pageProps") or {}
        _det_l = pp.get("details") or {}
        _cc_d = str(_det_l.get("country") or _det_l.get("ccode") or "").strip()
        lg_ad = f"{_cc_d} - {_det_l.get('name') or ''}".strip(" -")
        ms = (
            (pp.get("fixtures") or {}).get("allMatches")
            or ((pp.get("fallback") or {}).get("fixtures") or {}).get("allMatches")
            or []
        )
        out_l = []
        for m in ms:
            st = m.get("status") or {}
            is_iptal = bool(st.get("cancelled") or st.get("postponed"))
            if ((not st.get("finished")) and (not is_iptal)) or st.get("awarded"):
                continue
            ut = str(st.get("utcTime") or "")
            ymd = ut[:10].replace("-", "")
            if ymd not in hedef_set:
                continue
            mid = id_norm(m.get("id") or "")
            h_ad = str((m.get("home") or {}).get("name") or "")
            a_ad = str((m.get("away") or {}).get("name") or "")
            eg, dg = _skor_ayikla(m, st)
            iy_eg, iy_dg = _iy_skor_ayikla_obj(st)
            if eg == 0 and dg == 0:
                iy_eg, iy_dg = 0.0, 0.0
            if mid and h_ad and a_ad:
                fmk, fmg = kategori_etiketleri(h_ad, a_ad, lg_ad)
                out_l.append((ymd, {
                    "mid": mid, "hn_t": temiz_ad(h_ad), "an_t": temiz_ad(a_ad),
                    "hn": h_ad, "an": a_ad, "lig_fm": lg_ad,
                    "kadin": fmk, "genc": fmg,
                    "ts": _utc_ts_coz(ut),
                    "ev_gol": (None if is_iptal else eg), "dep_gol": (None if is_iptal else dg),
                    "iy_ev_gol": (None if is_iptal else iy_eg), "iy_dep_gol": (None if is_iptal else iy_dg),
                    "iptal": is_iptal,
                }))
        return out_l

    havuz = {g: {} for g in hedef_set}
    paket_boy = 24
    for i in range(0, len(tum_idler), paket_boy):
        if time.time() > (deadline_ts - 55.0):
            print("⏱️ Sezon havuzu yüklenirken süre dilimi sınırına ulaşıldı — kalan ligler sonraki tura bırakıldı.")
            break
        with ThreadPoolExecutor(max_workers=10) as ex:
            futs = [ex.submit(_lig_biten_tum, lid) for lid in tum_idler[i:i + paket_boy]]
            for fut in as_completed(futs):
                try:
                    for ymd, item in fut.result():
                        havuz[ymd][item["mid"]] = item
                except Exception:
                    continue
    return {g: list(m_dict.values()) for g, m_dict in havuz.items()}


# --- KATMAN 2: İDDAA KENDİ SONUÇ API'Sİ (ID BAZLI — AMATÖR/U19 DAHİL TÜM 238 LİG!) ---
def _iddaa_skor_parse(ev_obj):
    """İddaa event/result JSON objesinden bitmiş MS ve İY skorunu güvenli biçimde çıkarır."""
    if not isinstance(ev_obj, dict):
        return None
    # Bitmişlik kontrolü
    st_val = ev_obj.get("s")
    st_str = str(ev_obj.get("st") or ev_obj.get("status") or ev_obj.get("es") or "").upper()
    bitmis_mi = (
        ev_obj.get("finished") is True
        or ev_obj.get("isFinished") is True
        or st_val in (3, 4, 100, "FT", "MS", "FINISHED", "ENDED")
        or st_str in ("FT", "MS", "FINISHED", "ENDED", "RESULTED")
    )

    eg = dg = iy_eg = iy_dg = None

    # Şema 1: sc = {"ht": {"h": 1, "a": 0}, "ft": {"h": 2, "a": 1}} veya {"h": 2, "a": 1}
    sc = ev_obj.get("sc") or ev_obj.get("score") or ev_obj.get("scores")
    if isinstance(sc, dict):
        ft = sc.get("ft") or sc.get("fullTime") or sc.get("ms") or sc.get("current")
        if isinstance(ft, dict):
            eg = _sayi_al(ft.get("h") if "h" in ft else ft.get("home"))
            dg = _sayi_al(ft.get("a") if "a" in ft else ft.get("away"))
            if eg is not None and dg is not None:
                bitmis_mi = True if ("ft" in sc or "fullTime" in sc or "ms" in sc) else bitmis_mi
        elif isinstance(ft, str):
            mm = re.match(r"^\s*(\d+)\s*[-:]\s*(\d+)\s*$", ft)
            if mm:
                eg, dg = float(mm.group(1)), float(mm.group(2))
                bitmis_mi = True
        if eg is None and ("h" in sc and "a" in sc):
            eg, dg = _sayi_al(sc.get("h")), _sayi_al(sc.get("a"))
        ht = sc.get("ht") or sc.get("halfTime") or sc.get("iy") or sc.get("p1")
        if isinstance(ht, dict):
            iy_eg = _sayi_al(ht.get("h") if "h" in ht else ht.get("home"))
            iy_dg = _sayi_al(ht.get("a") if "a" in ht else ht.get("away"))
        elif isinstance(ht, str):
            mm = re.match(r"^\s*(\d+)\s*[-:]\s*(\d+)\s*$", ht)
            if mm:
                iy_eg, iy_dg = float(mm.group(1)), float(mm.group(2))
    elif isinstance(sc, str):
        mm = re.match(r"^\s*(\d+)\s*[-:]\s*(\d+)\s*$", sc)
        if mm:
            eg, dg = float(mm.group(1)), float(mm.group(2))

    # Şema 2: Düz alanlar (hs/as, hts/ats, ftScore, htScore)
    if eg is None:
        for hk, ak in (("hs", "as"), ("homeScore", "awayScore"), ("hsc", "asc")):
            if hk in ev_obj and ak in ev_obj:
                eg, dg = _sayi_al(ev_obj.get(hk)), _sayi_al(ev_obj.get(ak))
                break
    if iy_eg is None:
        for hk, ak in (("hts", "ats"), ("htHomeScore", "htAwayScore"), ("iyh", "iya")):
            if hk in ev_obj and ak in ev_obj:
                iy_eg, iy_dg = _sayi_al(ev_obj.get(hk)), _sayi_al(ev_obj.get(ak))
                break

    if not bitmis_mi or eg is None or dg is None:
        return None
    if eg == 0 and dg == 0:
        iy_eg, iy_dg = 0.0, 0.0
    if iy_eg is not None and iy_dg is not None:
        if iy_eg < 0 or iy_dg < 0 or iy_eg > eg or iy_dg > dg:
            iy_eg, iy_dg = None, None
    return {"ev_gol": eg, "dep_gol": dg, "iy_ev_gol": iy_eg, "iy_dep_gol": iy_dg}


def _iddaa_gunluk_sonuc_cek(tarih_ymd):
    """İddaa'nın kendi sonuç endpoint'inden belirli gündeki TÜM bitmiş maçların (iddaa_id -> skor) haritasını dener."""
    iso_d = f"{tarih_ymd[:4]}-{tarih_ymd[4:6]}-{tarih_ymd[6:8]}"
    out = {}
    adaylar = [
        ("https://sportsbookv2.iddaa.com/sportsbook/results", {"st": 1, "date": iso_d}),
        ("https://sportsbookv2.iddaa.com/sportsbook/events",  {"st": 1, "type": 2, "date": iso_d}),
    ]
    for url, prm in adaylar:
        res = get_json(url, params=prm, sessiz=True, timeout=10)
        if not isinstance(res, dict):
            continue
        d = res.get("data")
        evs = []
        if isinstance(d, list):
            evs = d
        elif isinstance(d, dict):
            evs = d.get("events") or d.get("results") or d.get("matches") or []
        for ev in evs:
            if not isinstance(ev, dict):
                continue
            iid = id_norm(ev.get("i") or ev.get("id") or ev.get("eventId") or "")
            if not iid:
                continue
            sk = _iddaa_skor_parse(ev)
            if sk:
                out[iid] = sk
        if out:
            break
    return out




# --- KATMAN 4: ESPN GÜNLÜK SKOR YEDEĞİ (Fransa Kupası, Hollanda Kupası, FIFA Kıtalararası, Kadın Ligleri) ---
def _espn_gunluk_sonuc_cek(tarih_ymd):
    """Tek istekle ESPN'den o günkü biten veya ertelenen tüm futbol maçlarını çeker. HTTP hatasında None döner."""
    res = get_json(
        "https://site.api.espn.com/apis/site/v2/sports/soccer/all/scoreboard",
        params={"dates": tarih_ymd},
        headers={"Accept": "application/json", "Accept-Language": "en-US,en;q=0.9"},
        sessiz=True,
        timeout=10,
    )
    if not isinstance(res, dict):
        return None
    out = []
    # Top-level leagues haritası (uid/id -> name)
    lg_id_map = {}
    for lg in (res.get("leagues") or []):
        if isinstance(lg, dict) and lg.get("id"):
            lg_id_map[str(lg["id"])] = str(lg.get("name") or lg.get("slug") or "")
    for ev in (res.get("events") or []):
        if not isinstance(ev, dict):
            continue
        comps = ev.get("competitions") or []
        if not comps:
            continue
        comp = comps[0]
        st_t = ((comp.get("status") or {}).get("type") or {})
        st_name = str(st_t.get("name") or "").upper()
        is_iptal = any(k in st_name for k in ("POSTPONED", "CANCELED", "CANCELLED", "ABANDONED", "SUSPENDED"))
        is_fin   = bool(st_t.get("completed")) or (str(st_t.get("state") or "").lower() == "post")
        if (not is_fin) and (not is_iptal):
            continue
        # Uzatmalı/penaltılı kupa maçlarında 90 dk skoru ayrıştırılamıyorsa yanlış sonuçlandırma yapma
        det_s = str(st_t.get("shortDetail") or st_t.get("detail") or "").upper()
        if is_fin and re.search(r"\b(?:AET|PEN|PENS|ET|EXTRA)\b|FT-PENS", det_s):
            continue
        h_ad = a_ad = ""
        eg = dg = None
        for tm in (comp.get("competitors") or []):
            nm = str(((tm.get("team") or {}).get("displayName")) or ((tm.get("team") or {}).get("shortDisplayName")) or "").strip()
            sc = _sayi_al(tm.get("score"))
            if tm.get("homeAway") == "home":
                h_ad, eg = nm, sc
            elif tm.get("homeAway") == "away":
                a_ad, dg = nm, sc
        if not (h_ad and a_ad):
            continue
        if is_fin and (eg is None or dg is None):
            continue
        lg_ad = str(
            ((ev.get("league") or {}).get("name"))
            or ((comp.get("league") or {}).get("name"))
            or ((ev.get("season") or {}).get("slug"))
            or ""
        )
        if not lg_ad:
            m_uid = re.search(r"~l:(\d+)", str(ev.get("uid") or ""))
            if m_uid:
                lg_ad = lg_id_map.get(m_uid.group(1), "")
        ik, ig = kategori_etiketleri(h_ad, a_ad, lg_ad)
        ts_e = _utc_ts_coz(ev.get("date") or comp.get("date"))
        out.append({
            "mid": f"espn_{ev.get('id', '')}", "hn_t": temiz_ad(h_ad), "an_t": temiz_ad(a_ad),
            "hn": h_ad, "an": a_ad, "lig_fm": lg_ad,
            "kadin": ik, "genc": ig, "ts": ts_e,
            "ev_gol": (None if is_iptal else eg), "dep_gol": (None if is_iptal else dg),
            "iy_ev_gol": (0.0 if (is_fin and eg == 0 and dg == 0) else None),
            "iy_dep_gol": (0.0 if (is_fin and eg == 0 and dg == 0) else None),
            "iptal": is_iptal,
        })
    return out


def _period_stat_oku(per_dict):
    out = {}
    if not isinstance(per_dict, dict):
        return out
    for grp in (per_dict.get("stats") or []):
        for it in ((grp.get("stats") or []) if isinstance(grp, dict) else []):
            if not isinstance(it, dict): continue
            vals = it.get("stats")
            if not isinstance(vals, list) or len(vals) < 2: continue
            v0, v1 = _sayi_al(vals[0]), _sayi_al(vals[1])
            if v0 is None or v1 is None: continue
            for k in (it.get("key"), it.get("title")):
                if k:
                    out[str(k).strip().lower()] = (v0, v1)
    return out


def _fotmob_oyuncu_kadro_ve_kart_topla(content, evs):
    """
    v14.0 Oyuncu Doğrulayıcı (Kart Görür & 0 dk VOID Bug Fix):
    1) content.lineup içinden ilk 11 (starters) ve oyuna gerçekten giren yedekleri (subs) çıkarır.
    2) matchFacts.events.events içinden kart gören ve oyuna giren oyuncuları ID + isim bazında toplar.
    """
    pid_to_name   = {}
    starter_pids  = set()
    starter_names = set()
    played_pids   = set()
    played_names  = set()
    card_by_pid   = {}
    card_by_name  = {}
    team_by_pid   = {}  # pid -> 0 (ev) veya 1 (dep)

    def _kart_ekle(pid_s, ad_raw, sari=0.0, kirmizi=0.0):
        if pid_s:
            c = card_by_pid.setdefault(pid_s, [0.0, 0.0])
            c[0] += sari; c[1] += kirmizi
        ad_t = temiz_ad(ad_raw)
        if ad_t:
            c = card_by_name.setdefault(ad_t, [0.0, 0.0])
            c[0] += sari; c[1] += kirmizi

    # 1) Lineup ayrıştırma (yeni homeTeam/awayTeam şeması + eski lineup listesi)
    lu = content.get("lineup") or {}
    takim_bloklari = []
    if isinstance(lu, dict):
        if isinstance(lu.get("homeTeam"), dict):
            takim_bloklari.append((0, lu["homeTeam"]))
        if isinstance(lu.get("awayTeam"), dict):
            takim_bloklari.append((1, lu["awayTeam"]))
        if not takim_bloklari and isinstance(lu.get("lineup"), list):
            for ti, tb in enumerate(lu["lineup"][:2]):
                if isinstance(tb, dict):
                    takim_bloklari.append((ti, tb))

    def _oyuncu_tara(pl, ti, is_starter):
        if not isinstance(pl, dict):
            return
        pid_s = id_norm(pl.get("id") or pl.get("playerId") or "")
        nm_r  = str(pl.get("name") or pl.get("fullName") or (pl.get("name") if isinstance(pl.get("name"), str) else "") or "")
        if isinstance(pl.get("name"), dict):
            nm_r = str(pl["name"].get("fullName") or f"{pl['name'].get('firstName','')} {pl['name'].get('lastName','')}").strip()
        ad_t = temiz_ad(nm_r)
        if pid_s and ad_t:
            pid_to_name[pid_s] = ad_t
        if pid_s:
            team_by_pid[pid_s] = ti

        oynadi = bool(is_starter)
        perf = pl.get("performance") or {}
        if not oynadi:
            if pl.get("timeSubbedOn") is not None:
                oynadi = True
            for sev in (perf.get("substitutionEvents") or []):
                if isinstance(sev, dict) and str(sev.get("type") or "").lower() in ("subin", "in"):
                    oynadi = True
            # Eski FotMob şemasında events içinde subIn
            for pev in (perf.get("events") or []):
                if isinstance(pev, dict) and str(pev.get("type") or "").lower() in ("subin", "in", "goal", "assist"):
                    oynadi = True

        if is_starter:
            if pid_s: starter_pids.add(pid_s)
            if ad_t:  starter_names.add(ad_t)
        if oynadi:
            if pid_s: played_pids.add(pid_s)
            if ad_t:  played_names.add(ad_t)

        # Lineup içindeki kart eventleri
        for pev in (perf.get("events") or []):
            if not isinstance(pev, dict):
                continue
            pt = str(pev.get("type") or "").lower()
            if pt in ("yellowcard", "yellow"):
                _kart_ekle(pid_s, nm_r, sari=1.0)
            elif pt in ("secondyellow", "yellowred"):
                _kart_ekle(pid_s, nm_r, sari=1.0, kirmizi=1.0)
            elif pt in ("redcard", "red"):
                _kart_ekle(pid_s, nm_r, kirmizi=1.0)

    for ti, tb in takim_bloklari:
        # starters: düz liste veya players içi liste-of-lists olabilir
        starters = tb.get("starters") or []
        if starters:
            for pl in starters:
                _oyuncu_tara(pl, ti, True)
        elif isinstance(tb.get("players"), list):
            for row_p in tb["players"]:
                if isinstance(row_p, list):
                    for pl in row_p:
                        _oyuncu_tara(pl, ti, True)
                elif isinstance(row_p, dict):
                    _oyuncu_tara(row_p, ti, True)
        for sb in (tb.get("subs") or tb.get("bench") or []):
            if isinstance(sb, dict):
                _oyuncu_tara(sb, ti, False)

    # 2) matchFacts.events.events üzerinden kartlar, goller ve oyuncu değişiklikleri
    ev_card_by_pid  = {}
    ev_card_by_name = {}
    ev_goal_by_pid  = {}
    ev_goal_by_name = {}
    for ev in (evs or []):
        if not isinstance(ev, dict):
            continue
        et = str(ev.get("type") or "").lower()
        if et == "substitution":
            swap = ev.get("swap") or []
            if isinstance(swap, list) and swap:
                in_p = swap[0]
                if isinstance(in_p, dict):
                    p_id = id_norm(in_p.get("id") or "")
                    p_nm = temiz_ad(in_p.get("name") or "")
                    if p_id: played_pids.add(p_id)
                    if p_nm: played_names.add(p_nm)
                    if p_id and p_nm: pid_to_name[p_id] = p_nm
        elif et == "goal" or ev.get("isGoal"):
            p_id = id_norm(ev.get("playerId") or (ev.get("player") or {}).get("id") or "")
            p_nm = temiz_ad(ev.get("fullName") or ev.get("nameStr") or (ev.get("player") or {}).get("name") or "")
            if p_id: played_pids.add(p_id)
            if p_nm: played_names.add(p_nm)
            if p_id and p_nm: pid_to_name[p_id] = p_nm
            is_og = bool(ev.get("ownGoal") or ev.get("isOwnGoal"))
            if (not is_og) and (not ev.get("isPenaltyShootout")):
                if p_id: ev_goal_by_pid[p_id]  = ev_goal_by_pid.get(p_id, 0.0) + 1.0
                if p_nm: ev_goal_by_name[p_nm] = ev_goal_by_name.get(p_nm, 0.0) + 1.0
        elif et == "card":
            ct = str(ev.get("card") or "").lower()
            p_id = id_norm(ev.get("playerId") or (ev.get("player") or {}).get("id") or "")
            p_nm_raw = str(ev.get("fullName") or ev.get("nameStr") or (ev.get("player") or {}).get("name") or "")
            p_nm = temiz_ad(p_nm_raw)
            s_v = 1.0 if "yellow" in ct else 0.0
            r_v = 1.0 if "red" in ct else 0.0
            if s_v > 0 or r_v > 0:
                if p_id:
                    c = ev_card_by_pid.setdefault(p_id, [0.0, 0.0])
                    c[0] += s_v; c[1] += r_v
                if p_nm:
                    c = ev_card_by_name.setdefault(p_nm, [0.0, 0.0])
                    c[0] += s_v; c[1] += r_v

    # Events kartları öncelikli, yoksa lineup kartlarını kullan (çift sayımı önle!)
    final_card_pid  = ev_card_by_pid if ev_card_by_pid else card_by_pid
    final_card_name = ev_card_by_name if ev_card_by_name else card_by_name
    has_lineup = (len(starter_pids) >= 14) or (len(starter_names) >= 14)
    return pid_to_name, starter_pids, starter_names, has_lineup, played_pids, played_names, final_card_pid, final_card_name, ev_goal_by_pid, ev_goal_by_name, team_by_pid


def _fotmob_mac_detay_cek(mid):
    data = fotmob_next_data(f"https://www.fotmob.com/match/{mid}")
    if not data:
        return None
    pp = (data.get("props") or {}).get("pageProps") or {}
    hdr = pp.get("header") or {}
    st  = hdr.get("status") or {}
    if not st.get("finished"):
        return None
    teams = hdr.get("teams") or []
    if len(teams) < 2:
        return None
    eg, dg = _sayi_al(teams[0].get("score")), _sayi_al(teams[1].get("score"))
    if eg is None or dg is None:
        return None

    c = pp.get("content") or {}
    evs = ((c.get("matchFacts") or {}).get("events") or {}).get("events") or []
    ev_id_m = id_norm((teams[0] or {}).get("id") or "")

    iy_eg, iy_dg = None, None
    if eg == 0 and dg == 0:
        iy_eg, iy_dg = 0.0, 0.0

    if iy_eg is None:
        for h_obj in (st, (c.get("matchFacts") or {})):
            v0, v1 = _iy_skor_ayikla_obj(h_obj)
            if v0 is not None and v1 is not None:
                iy_eg, iy_dg = v0, v1
                break

    if iy_eg is None and evs:
        for ev in evs:
            if str(ev.get("type") or "").lower() != "half":
                continue
            h_lbl = str(ev.get("halfStrShort") or ev.get("timeStr") or "").strip().upper()
            if h_lbl in ("HT", "1ST", "HALF") or _sayi_al(ev.get("time")) == 45:
                ns = ev.get("newScore")
                if isinstance(ns, (list, tuple)) and len(ns) >= 2:
                    v0, v1 = _sayi_al(ns[0]), _sayi_al(ns[1])
                    if v0 is not None and v1 is not None:
                        iy_eg, iy_dg = v0, v1
                        break
                for sk_k in ("score", "scoreStr", "halfScore"):
                    m_ht = re.match(r"^\s*(\d+)\s*[-–—:]\s*(\d+)\s*$", str(ev.get(sk_k) or ""))
                    if m_ht:
                        iy_eg, iy_dg = float(m_ht.group(1)), float(m_ht.group(2))
                        break
                if iy_eg is not None:
                    break

        if iy_eg is None:
            fh_goals = []
            has_any_goal_or_ht = False
            for ev in evs:
                et = str(ev.get("type") or "").lower()
                if et == "half":
                    has_any_goal_or_ht = True
                    continue
                if et != "goal" and not ev.get("isGoal"):
                    continue
                if ev.get("isPenaltyShootout"):
                    continue
                t_dk = _sayi_al(ev.get("time"))
                if t_dk is None or t_dk > 120:
                    continue
                has_any_goal_or_ht = True
                if t_dk <= 45:
                    ov_dk = _sayi_al(ev.get("overloadTime")) or 0.0
                    fh_goals.append((t_dk, ov_dk, ev))

            if fh_goals:
                fh_goals.sort(key=lambda x: (x[0], x[1]))
                last_ns = fh_goals[-1][2].get("newScore")
                if isinstance(last_ns, (list, tuple)) and len(last_ns) >= 2:
                    v0, v1 = _sayi_al(last_ns[0]), _sayi_al(last_ns[1])
                    if v0 is not None and v1 is not None:
                        iy_eg, iy_dg = v0, v1
                if iy_eg is None:
                    h_c = a_c = 0.0
                    for _, _, ev in fh_goals:
                        is_h = bool(ev.get("isHome")) if "isHome" in ev else (id_norm(ev.get("teamId")) == ev_id_m)
                        if is_h: h_c += 1.0
                        else:    a_c += 1.0
                    iy_eg, iy_dg = h_c, a_c
            elif has_any_goal_or_ht or len(evs) >= 2:
                iy_eg, iy_dg = 0.0, 0.0

    if iy_eg is not None and iy_dg is not None:
        if iy_eg < 0 or iy_dg < 0 or iy_eg > eg or iy_dg > dg:
            iy_eg, iy_dg = None, None

    periods = ((c.get("stats") or {}).get("Periods")) or {}
    s_all = _period_stat_oku(periods.get("All"))
    s_fh  = _period_stat_oku(periods.get("FirstHalf"))

    def bul(sdict, keys):
        for k in keys:
            if k in sdict:
                return sdict[k]
        return (None, None)

    ek, dk         = bul(s_all, ("corners",))
    iy_ek, iy_dk   = bul(s_fh,  ("corners",))
    es, ds         = bul(s_all, ("yellow_cards", "yellow cards"))
    ekr, dkr       = bul(s_all, ("red_cards", "red cards"))
    iy_es, iy_ds   = bul(s_fh,  ("yellow_cards", "yellow cards"))
    iy_ekr, iy_dkr = bul(s_fh,  ("red_cards", "red cards"))
    esh, dsh       = bul(s_all, ("total_shots", "total shots"))
    eis, dis       = bul(s_all, ("shotsontarget", "shots on target"))
    efl, dfl       = bul(s_all, ("fouls", "fouls committed"))
    etck, dtck     = bul(s_all, ("tackles", "total_tackles", "tackles_succeeded", "tackles won"))

    if es is None or ds is None:
        if evs:
            es_c = ds_c = ekr_c = dkr_c = iy_es_c = iy_ds_c = iy_ekr_c = iy_dkr_c = 0.0
            for ev in evs:
                if str(ev.get("type") or "").lower() != "card": continue
                ct = str(ev.get("card") or "").lower()
                is_h = bool(ev.get("isHome")) if "isHome" in ev else (id_norm(ev.get("teamId")) == ev_id_m)
                t_dk = _sayi_al(ev.get("time")) or 99
                if "yellow" in ct and "red" not in ct:
                    if is_h: es_c += 1; iy_es_c += (1 if t_dk <= 45 else 0)
                    else:    ds_c += 1; iy_ds_c += (1 if t_dk <= 45 else 0)
                elif "red" in ct:
                    if is_h: ekr_c += 1; iy_ekr_c += (1 if t_dk <= 45 else 0)
                    else:    dkr_c += 1; iy_dkr_c += (1 if t_dk <= 45 else 0)
            es, ds, ekr, dkr = es_c, ds_c, ekr_c, dkr_c
            if iy_es is None: iy_es, iy_ds, iy_ekr, iy_dkr = iy_es_c, iy_ds_c, iy_ekr_c, iy_dkr_c

    # v14.2 Oyuncu kadro + ilk 11 doğrulama + kesin oynama + kart birleştirme
    pid_to_name, starter_pids, starter_names, has_lineup, played_pids, played_names, card_pid, card_name, goal_pid, goal_name, team_by_pid = _fotmob_oyuncu_kadro_ve_kart_topla(c, evs)
    pstats_out = {}
    pstats = c.get("playerStats") or {}
    tck_sum = [0.0, 0.0]
    tck_cnt = [0, 0]

    for pid_k, pdict in pstats.items():
        if not isinstance(pdict, dict): continue
        pid_s = id_norm(pdict.get("id") or pid_k)
        ad_t  = temiz_ad(str(pdict.get("name") or "")) or pid_to_name.get(pid_s, "")
        if not ad_t: continue
        flat = {}
        for grp in (pdict.get("stats") or []):
            for sk, sv_d in ((grp.get("stats") or {}) if isinstance(grp, dict) else {}).items():
                val = (sv_d.get("stat") or {}).get("value") if isinstance(sv_d, dict) else None
                if val is not None:
                    flat[str(sk).strip().lower()] = val
                    k_id = str(sv_d.get("key") or "").strip().lower()
                    if k_id: flat[k_id] = val

        dk_val = None
        for dk_k in ("minutes_played", "minutes played", "mins_played"):
            if dk_k in flat:
                dk_val = _sayi_al(flat[dk_k])
                if dk_val is not None:
                    break

        # Kesin oynama tespiti: 0 dk yedekler asla oynamış sayılmaz!
        if dk_val is not None:
            oynadi = (dk_val > 0)
        else:
            oynadi = (pid_s in played_pids) or (ad_t in played_names)

        flat["_played"]     = oynadi
        flat["_starter"]    = ((pid_s in starter_pids) or (ad_t in starter_names)) if has_lineup else None
        flat["_has_pstats"] = True

        # Gol bilgisini events'ten yedekle (playerStats goals eksik/gecikmeli olsa bile golcü kaçmaz!)
        g_ev = max(goal_pid.get(pid_s, 0.0), goal_name.get(ad_t, 0.0))
        if g_ev > 0.0:
            flat["goals"] = max((_sayi_al(flat.get("goals")) or 0.0), g_ev)

        # Kart bilgisini events/lineup'tan ekle
        c_pair = card_pid.get(pid_s) or card_name.get(ad_t)
        if c_pair:
            _yc0 = max((_sayi_al(flat.get(k)) or 0.0) for k in ("yellow_card", "yellow cards", "yellow_cards"))
            _rc0 = max((_sayi_al(flat.get(k)) or 0.0) for k in ("red_card", "red cards", "red_cards"))
            flat["yellow_card"] = max(_yc0, c_pair[0])
            flat["red_card"]    = max(_rc0, c_pair[1])

        # Takım toplam Top Çalma (tackles) yedeği
        if oynadi:
            ti_p = team_by_pid.get(pid_s)
            if ti_p is None and pdict.get("teamId") is not None:
                ti_p = 0 if id_norm(pdict.get("teamId")) == ev_id_m else 1
            if ti_p in (0, 1):
                for tk_k in ("tackles", "tackles_won", "tackles won"):
                    if tk_k in flat:
                        tv = _sayi_al(flat[tk_k])
                        if tv is not None:
                            tck_sum[ti_p] += tv
                            tck_cnt[ti_p] += 1
                            break

        pstats_out[ad_t] = flat

    # playerStats'ta olmayıp lineup/events'te oynadığı kesinleşen oyuncular (_has_pstats=False -> Opta şut/kurtarış 0 diye yanlış YATTI olmaz!)
    for ad_t in played_names:
        if ad_t not in pstats_out:
            flat = {"_played": True, "_starter": (ad_t in starter_names) if has_lineup else None, "_has_pstats": False}
            if ad_t in goal_name:
                flat["goals"] = goal_name[ad_t]
            if ad_t in card_name:
                flat["yellow_card"] = card_name[ad_t][0]
                flat["red_card"]    = card_name[ad_t][1]
            pstats_out[ad_t] = flat

    # Eğer takım toplam tackles doğrudan s_all'dan gelmediyse oyuncu toplamından doldur
    if (etck is None or dtck is None) and tck_cnt[0] >= 5 and tck_cnt[1] >= 5:
        etck, dtck = tck_sum[0], tck_sum[1]

    return {
        "ev_gol": eg, "dep_gol": dg, "iy_ev_gol": iy_eg, "iy_dep_gol": iy_dg,
        "ev_korner": ek, "dep_korner": dk, "iy_ev_korner": iy_ek, "iy_dep_korner": iy_dk,
        "ev_sari": es, "dep_sari": ds, "ev_kirmizi": ekr or 0.0, "dep_kirmizi": dkr or 0.0,
        "iy_ev_sari": iy_es, "iy_dep_sari": iy_ds, "iy_ev_kirmizi": iy_ekr or 0.0, "iy_dep_kirmizi": iy_dkr or 0.0,
        "ev_sut": esh, "dep_sut": dsh, "ev_isb_sut": eis, "dep_isb_sut": dis,
        "ev_faul": efl, "dep_faul": dfl, "ev_tck": etck, "dep_tck": dtck,
        "pstats": pstats_out,
        "has_goal_events": bool(goal_pid or goal_name or (eg == 0 and dg == 0)),
    }


def secim_sonuclandir(tur, secim, rec):
    if tur == "OY":
        prc = str(secim or "").split("|", 3)
        if len(prc) != 4: return None, ""
        tip, esik, ad_t = prc[1], int(prc[2]), prc[3]
        if ad_t in ("toplam", "ev", "dep", "mac", "yok"):
            return "VOID", "Geçersiz(Toplam)"
        pstats = rec.get("pstats") or {}
        if not pstats: return None, ""
        st = pstats.get(ad_t)
        if st is None:
            en_s, hit = 0.0, None
            for k_ad, v_st in pstats.items():
                sk = oyuncu_benzerlik(ad_t, k_ad)
                if sk > en_s: en_s, hit = sk, v_st
            if en_s >= 0.88: st = hit
        if st is None:
            return "VOID", "Oynamadı(0dk)"
        if not st.get("_played", False):
            return "VOID", "Oynamadı(0dk)"
        dk = None
        for dk_k in ("minutes_played", "minutes played", "mins_played"):
            if dk_k in st:
                dk = _sayi_al(st[dk_k])
                if dk is not None: break
        if dk is not None and dk <= 0:
            return "VOID", "Oynamadı(0dk)"

        # Resmi İddaa Kuralı: Gol Atar (2_12) hariç tüm oyuncu pazarlarında (İsb.Şut, Şut, Kurtarış, Kart, Top Çalma) İlk 11 şartı vardır!
        if tip in ("isb", "sut", "kurt", "kart", "tck") and st.get("_starter") is False:
            return "VOID", "İlk11Değil"

        if tip == "gol":
            if (not st.get("_has_pstats", True)) and ("goals" not in st) and (not rec.get("has_goal_events", True)):
                return None, ""
            v = _sayi_al(st.get("goals")) or 0.0
            return ("WIN" if v >= 1 else "LOSE"), f"Gol: {int(v)}"
        if tip == "kart":
            sy = max((_sayi_al(st.get(k)) or 0.0) for k in ("yellow_card", "yellow cards", "yellow_cards"))
            sr = max((_sayi_al(st.get(k)) or 0.0) for k in ("red_card", "red cards", "red_cards"))
            v = sy + sr
            return ("WIN" if v >= 1 else "LOSE"), f"Kart: {int(v)}"
        kmap = {
            "isb":  ("İsb.Şut",   ("shotsontarget", "shots on target", "on_target_scoring_attempt")),
            "sut":  ("Şut",       ("total_shots", "total shots")),
            "kurt": ("Kurtarış",  ("saves",)),
            "tck":  ("Top Çalma", ("tackles", "tackles_won", "tackles won")),
        }
        if tip in kmap:
            if not st.get("_has_pstats", True):
                return None, ""
            et, keys = kmap[tip]
            v = None
            for k in keys:
                if k in st:
                    v = _sayi_al(st[k])
                    if v is not None: break
            v = 0.0 if v is None else v
            return ("WIN" if v >= esik else "LOSE"), f"{et}: {int(v)}"
        return None, ""

    s = str(secim or "").strip()
    eg, dg = rec.get("ev_gol"), rec.get("dep_gol")
    if eg is None or dg is None:
        return None, ""
    tot_g = eg + dg
    skor  = f"{int(eg)}-{int(dg)}"
    iy_eg, iy_dg = rec.get("iy_ev_gol"), rec.get("iy_dep_gol")

    if s == "MS 1":  return ("WIN" if eg > dg else "LOSE"), skor
    if s == "MS X":  return ("WIN" if eg == dg else "LOSE"), skor
    if s == "MS 2":  return ("WIN" if dg > eg else "LOSE"), skor
    if s == "ÇS 1X": return ("WIN" if eg >= dg else "LOSE"), skor
    if s == "ÇS X2": return ("WIN" if dg >= eg else "LOSE"), skor
    if s == "ÇS 12": return ("WIN" if eg != dg else "LOSE"), skor

    if s == "KG Var & 2.5 Üst": return ("WIN" if (eg >= 1 and dg >= 1 and tot_g >= 3) else "LOSE"), f"{skor} (Top:{int(tot_g)})"
    if s == "KG Yok & 2.5 Alt": return ("WIN" if ((eg == 0 or dg == 0) and tot_g <= 2) else "LOSE"), f"{skor} (Top:{int(tot_g)})"
    if s == "MS 1 & KG Var":    return ("WIN" if (eg > dg and dg >= 1) else "LOSE"), skor
    if s == "MS 2 & KG Var":    return ("WIN" if (dg > eg and eg >= 1) else "LOSE"), skor
    if s == "MS 1 & KG Yok":    return ("WIN" if (eg > dg and dg == 0) else "LOSE"), skor
    if s == "MS 2 & KG Yok":    return ("WIN" if (dg > eg and eg == 0) else "LOSE"), skor
    m_kom = re.match(r"^MS ([12]) & (\d+\.\d+) (Üst|Alt)$", s)
    if m_kom:
        tf_k, esik, yon = m_kom.group(1), float(m_kom.group(2)), m_kom.group(3)
        ok = ((eg > dg) if tf_k == "1" else (dg > eg)) and ((tot_g > esik) if yon == "Üst" else (tot_g < esik))
        return ("WIN" if ok else "LOSE"), f"{skor} (Top:{int(tot_g)})"

    if s == "KG Var": return ("WIN" if (eg >= 1 and dg >= 1) else "LOSE"), skor
    if s == "KG Yok": return ("WIN" if (eg == 0 or dg == 0) else "LOSE"), skor
    if s in ("2Y KG Var", "2Y KG Yok"):
        if iy_eg is None or iy_dg is None: return None, ""
        y2e, y2d = eg - iy_eg, dg - iy_dg
        ok = (y2e >= 1 and y2d >= 1) if s == "2Y KG Var" else (y2e == 0 or y2d == 0)
        return ("WIN" if ok else "LOSE"), f"2Y:{int(y2e)}-{int(y2d)} (MS {skor})"

    m_g = re.match(r"^(Ev Gol|Dep Gol|Gol|İY) (\d+\.\d+) (Üst|Alt)$", s)
    if m_g:
        t, esik, yon = m_g.group(1), float(m_g.group(2)), m_g.group(3)
        if t == "Gol":      val, txt = tot_g, f"{skor} (Top:{int(tot_g)})"
        elif t == "Ev Gol": val, txt = eg, skor
        elif t == "Dep Gol":val, txt = dg, skor
        else:
            if iy_eg is None or iy_dg is None: return None, ""
            val, txt = iy_eg + iy_dg, f"İY:{int(iy_eg)}-{int(iy_dg)} (MS {skor})"
        return ("WIN" if ((val > esik) if yon == "Üst" else (val < esik)) else "LOSE"), txt

    ek, dk = rec.get("ev_korner"), rec.get("dep_korner")
    iy_ek, iy_dk = rec.get("iy_ev_korner"), rec.get("iy_dep_korner")
    if s in ("Çok Korner 1", "Çok Korner X", "Çok Korner 2"):
        if ek is None or dk is None: return None, ""
        ok_ck = (ek > dk) if s == "Çok Korner 1" else ((ek == dk) if s == "Çok Korner X" else (dk > ek))
        return ("WIN" if ok_ck else "LOSE"), f"Kor: {int(ek)}-{int(dk)}"
    m_k = re.match(r"^(Ev Korner|Dep Korner|Korner|İY Korner) (\d+\.\d+) (Üst|Alt)$", s)
    if m_k:
        t, esik, yon = m_k.group(1), float(m_k.group(2)), m_k.group(3)
        if t == "İY Korner":
            if iy_ek is None or iy_dk is None: return None, ""
            val = iy_ek + iy_dk
            txt = f"İYKor: {int(iy_ek)}-{int(iy_dk)} (Top:{int(val)})"
        else:
            if ek is None or dk is None: return None, ""
            val = (ek + dk) if t == "Korner" else (ek if t == "Ev Korner" else dk)
            txt = f"Kor: {int(ek)}-{int(dk)} (Top:{int(ek+dk)})"
        return ("WIN" if ((val > esik) if yon == "Üst" else (val < esik)) else "LOSE"), txt

    es, ds, ekr, dkr = rec.get("ev_sari"), rec.get("dep_sari"), rec.get("ev_kirmizi") or 0.0, rec.get("dep_kirmizi") or 0.0
    iy_es, iy_ds = rec.get("iy_ev_sari"), rec.get("iy_dep_sari")
    iy_ekr, iy_dkr = rec.get("iy_ev_kirmizi") or 0.0, rec.get("iy_dep_kirmizi") or 0.0
    m_kr = re.match(r"^(Kart|İY Kart) (\d+\.\d+) (Üst|Alt)$", s)
    if m_kr:
        t, esik, yon = m_kr.group(1), float(m_kr.group(2)), m_kr.group(3)
        if t == "İY Kart":
            if iy_es is None or iy_ds is None: return None, ""
            val = iy_es + iy_ds + 2.0 * (iy_ekr + iy_dkr)
            txt = f"İYKrtP: {int(val)}"
        else:
            if es is None or ds is None: return None, ""
            val = es + ds + 2.0 * (ekr + dkr)
            txt = f"KrtP: {int(val)} (S:{int(es+ds)} K:{int(ekr+dkr)})"
        return ("WIN" if ((val > esik) if yon == "Üst" else (val < esik)) else "LOSE"), txt

    m_tk = re.match(r"^(Ev|Dep|Top) (Şut|İsb\.Şut|Faul|Top Çalma) (\d+)\+$", s)
    if m_tk:
        tf_k, tip, esik = m_tk.group(1), m_tk.group(2), int(m_tk.group(3))
        cmap = {
            "Şut":       ("ev_sut",     "dep_sut",     "Şut"),
            "İsb.Şut":   ("ev_isb_sut", "dep_isb_sut", "İsb"),
            "Faul":      ("ev_faul",    "dep_faul",    "Fl"),
            "Top Çalma": ("ev_tck",     "dep_tck",     "TÇ"),
        }
        ce, cd, ks = cmap[tip]
        ve, vd = rec.get(ce), rec.get(cd)
        if ve is None or vd is None: return None, ""
        if tip in ("Faul", "Top Çalma") and ve == 0 and vd == 0: return None, ""
        val = (ve + vd) if tf_k == "Top" else (ve if tf_k == "Ev" else vd)
        return ("WIN" if val >= esik else "LOSE"), f"{ks}: {int(ve)}-{int(vd)} (Top:{int(ve+vd)})"

    return None, ""


def _fotmob_eslestir_mac(r_hn, r_an, r_lig, r_dt, gun_cache, izin_tek_capa=True, kullanilan_mids=None):
    ymd = r_dt.strftime("%Y%m%d")
    gunler = [ymd]
    if r_dt.hour <= 5:
        gunler.append((r_dt - timedelta(days=1)).strftime("%Y%m%d"))
    elif r_dt.hour >= 20:
        gunler.append((r_dt + timedelta(days=1)).strftime("%Y%m%d"))

    fk, fg = kategori_etiketleri(r_hn, r_an, r_lig)
    h1, a1 = temiz_ad(r_hn), temiz_ad(r_an)
    r_ts   = r_dt.timestamp()
    en_sk, en_fm = 0.0, None
    tek_adaylar = []
    kul = kullanilan_mids or set()

    for g in gunler:
        for fm in gun_cache.get(g, []):
            if fm.get("mid") in kul:
                continue
            if fm["kadin"] != fk or fm["genc"] != fg:
                continue
            dt_fark = abs(fm["ts"] - r_ts) if fm.get("ts") is not None else None
            if dt_fark is not None and dt_fark > 21600:
                continue
            sh = takim_benzerlik(h1, fm["hn_t"])
            sa = takim_benzerlik(a1, fm["an_t"])
            if min(sh, sa) >= 0.55:
                sk = 0.5 * (sh + sa) + (0.03 if (dt_fark is not None and dt_fark <= 3600) else 0.0)
                if sk > en_sk:
                    en_sk, en_fm = sk, fm
            # v14.4 Güvenli Tek-Takım + Aynı Saat (±20 dk) Çapası:
            # Sadece: rezerv statüsü eşit + çok-ülkeli belirsiz kulüp değil + lig/ülke uyumlu + diğer maçla çakışmıyor!
            elif izin_tek_capa and dt_fark is not None and dt_fark <= 1200:
                if not _lig_ulke_uyumlu(r_lig, fm.get("lig_fm", "")):
                    continue
                # İki tarafta da A-takım <-> Rezerv/B-takım çaprazlaması yasak + çapa takımı >=0.92 (alt-küme 0.90 değil)
                if (_rezerv_mi(h1) != _rezerv_mi(fm["hn_t"])) or (_rezerv_mi(a1) != _rezerv_mi(fm["an_t"])):
                    continue
                if sh >= 0.92 and len(h1) >= 4 and (h1 not in GENEL_KELIMELER) and (h1 not in COK_ULKELI_ADLAR):
                    tek_adaylar.append((sh + 0.25 * sa, fm))
                elif sa >= 0.92 and len(a1) >= 4 and (a1 not in GENEL_KELIMELER) and (a1 not in COK_ULKELI_ADLAR):
                    tek_adaylar.append((sa + 0.25 * sh, fm))

    if en_sk >= 0.72:
        return en_fm
    if izin_tek_capa and len(tek_adaylar) == 1:
        return tek_adaylar[0][1]
    if izin_tek_capa and len(tek_adaylar) > 1:
        tek_adaylar.sort(key=lambda x: x[0], reverse=True)
        if tek_adaylar[0][0] - tek_adaylar[1][0] >= 0.12:
            return tek_adaylar[0][1]
    return None


def arsiv_sonuclandir(ay_dosyalari, t0=None):
    """
    v14.2 3 Katmanlı + Lig Öncelikli + Sniper-Dostu (Bloklamayan) Sonuçlandırıcı:
      - Katman 1: FotMob Günlük JSON API (tek istekte 200+ dünya ligi)
      - Katman 2: İddaa Kendi Sonuç API (iddaa_id bazlı, amatör/gençlik dahil tüm ligler)
      - Katman 3: 9x Hızlı Sezon Önbellekli FotMob Lig Havuzu + allLeagues keşfi
      - Aşama 1: 0 detay isteğiyle tüm eşleşen maçların MS/ÇS/Gol/KG/Kombo/(varsa İY) pazarlarını kapatır.
      - Aşama 2: Sadece gerçekten detay gerektiren maçlara Tier 0 -> 3 sırasıyla /match/{mid} çeker.
      - Süre Koruması: SONUC_MAX_SN dilimi içinde bitirir -> sonraki 15 dk Sniper cron'unu asla kilitlemez.
    """
    t0_ref         = t0 if t0 is not None else time.time()
    t_sonuc_bas    = time.time()
    zor_deadline   = t0_ref + MAX_CALISMA_SN - 60.0
    sonuc_deadline = min(zor_deadline, t_sonuc_bas + SONUC_MAX_SN)
    now_utc = datetime.now(timezone.utc)
    degisen_aylar = set()
    gun_cache   = {}
    iddaa_cache = {}
    espn_cache  = {}
    sezon_havuzu_yuklendi = False
    havuz_tam_tarandi = False
    havuz_tarama_gunleri = set()
    pencere_gun_eff = max(SONUC_PENCERE_GUN, 35) if REGRADE_BEKLIYOR else SONUC_PENCERE_GUN

    toplam_skor_satir  = 0
    toplam_iddaa_satir = 0
    toplam_espn_satir  = 0
    toplam_iptal_satir = 0
    toplam_detay_mac   = 0
    toplam_detay_satir = 0
    toplam_eslesen_mac = 0
    butce_doldu = False
    zor_tavan   = False

    for ay_key, pq_path in sorted(ay_dosyalari.items(), reverse=True):
        df = pd.read_parquet(pq_path)
        for col, df_v in [
            ("sonuc", "BEKLIYOR"), ("gerceklesen", ""), ("kalan_sn", -1),
            ("lig", "Bilinmiyor"), ("kmb_oran", float("nan")), ("kmb_piy", float("nan")),
            ("detay_deneme", 0),
        ]:
            if col not in df.columns:
                df[col] = df_v

        df["iddaa_id"]     = df["iddaa_id"].map(id_norm)
        df["detay_deneme"] = pd.to_numeric(df["detay_deneme"], errors="coerce").fillna(0).astype(int)
        df["dt_tmp"]       = pd.to_datetime(df["mac_dt_utc"], utc=True, errors="coerce")

        ay_degisti = False

        # Tek seferlik geçmiş Oyuncu_Oranlari onarımı (Kart Görür + 0 dk VOID + Toplam Kurtarış temizliği)
        if REGRADE_OY:
            bad_tot = (df["tur"] == "OY") & df["secim"].astype(str).str.endswith("|toplam")
            if bad_tot.any():
                df = df.loc[~bad_tot].reset_index(drop=True)
                ay_degisti = True
            oy_m = (df["tur"] == "OY") & df["dt_tmp"].notna() & (df["dt_tmp"] <= now_utc - timedelta(hours=2, minutes=30)) & (df["dt_tmp"] >= now_utc - timedelta(days=SONUC_PENCERE_GUN))
            if oy_m.any():
                df.loc[oy_m, "sonuc"]        = "BEKLIYOR"
                df.loc[oy_m, "gerceklesen"]  = ""
                df.loc[oy_m, "detay_deneme"] = 0
                ay_degisti = True
                print(f"🔧 REGRADE_OY aktif: {ay_key} içinde {int(oy_m.sum()):,} oyuncu satırı yeniden sonuçlandırmak için açıldı.")

        if REGRADE_BEKLIYOR:
            re_m = (
                (~df["sonuc"].isin(["WIN", "LOSE", "VOID"]))
                & df["dt_tmp"].notna()
                & (df["dt_tmp"] <= now_utc - timedelta(hours=2, minutes=30))
                & (df["dt_tmp"] >= now_utc - timedelta(days=pencere_gun_eff))
                & (df["detay_deneme"] > 0)
            )
            if re_m.any():
                df.loc[re_m, "detay_deneme"] = 0
                ay_degisti = True
                print(f"🔧 REGRADE_BEKLIYOR aktif: {ay_key} içinde {int(re_m.sum()):,} bekleyen satırın deneme sayacı sıfırlandı ({pencere_gun_eff} günlük tarama).")

        bek_mask = (
            (~df["sonuc"].isin(["WIN", "LOSE", "VOID"]))
            & (df["detay_deneme"] < 3)
            & df["dt_tmp"].notna()
            & (df["dt_tmp"] <= now_utc - timedelta(hours=2, minutes=30))
            & (df["dt_tmp"] >= now_utc - timedelta(days=pencere_gun_eff))
        )
        if not bek_mask.any():
            if ay_degisti:
                df_save = df.drop(columns=["dt_tmp"]).sort_values(
                    ["mac_dt_utc", "lig", "hn", "an", "oran", "secim"],
                    ascending=[False, True, True, True, True, True],
                ).reset_index(drop=True)
                atomik_parquet(df_save, pq_path)
                excel_yaz(df_save, os.path.join(DATA_DIR, f"kapanis_{ay_key}.xlsx"))
                degisen_aylar.add(ay_key)
            continue

        df_bek = df.loc[bek_mask]
        tot_pazar_map = df.groupby("iddaa_id").size().to_dict()
        has_oy_set    = set(df.loc[df["tur"] == "OY", "iddaa_id"].unique())
        has_stat_set  = set(df.loc[df["secim"].astype(str).str.contains("Korner|Kart", case=False, na=False), "iddaa_id"].unique())
        min_den_map   = df_bek.groupby("iddaa_id")["detay_deneme"].min().to_dict()

        bek_maclar = df_bek.drop_duplicates("iddaa_id")[["iddaa_id", "hn", "an", "lig", "mac_dt_utc", "dt_tmp"]].copy()
        bek_maclar["pazar_say"] = bek_maclar["iddaa_id"].map(tot_pazar_map).fillna(0).astype(int)
        bek_maclar["has_oy"]    = bek_maclar["iddaa_id"].isin(has_oy_set)
        bek_maclar["has_stat"]  = bek_maclar["iddaa_id"].isin(has_stat_set)
        bek_maclar["tier"]      = [
            lig_oncelik_tier(lg, pz, oy, st)
            for lg, pz, oy, st in zip(bek_maclar["lig"], bek_maclar["pazar_say"], bek_maclar["has_oy"], bek_maclar["has_stat"])
        ]
        bek_maclar["deneme"] = bek_maclar["iddaa_id"].map(min_den_map).fillna(0).astype(int)

        # Gereken tüm UTC günlerini topla (gelecek günleri sorgulayıp devre kesiciyi yanlış tetikleme!)
        today_ymd = now_utc.strftime("%Y%m%d")
        gereken_gunler = set()
        for dt_v in bek_maclar["dt_tmp"]:
            gereken_gunler.add(dt_v.strftime("%Y%m%d"))
            if dt_v.hour <= 5:
                gereken_gunler.add((dt_v - timedelta(days=1)).strftime("%Y%m%d"))
            elif dt_v.hour >= 20:
                d_next = (dt_v + timedelta(days=1)).strftime("%Y%m%d")
                if d_next <= today_ymd:
                    gereken_gunler.add(d_next)

        # KATMAN 1: FotMob Günlük JSON API (devre kesicili: ilk günde boş dönerse diğer günleri boşa denemez!)
        eksik_gunler = []
        gunluk_api_kapali = False
        for g in sorted(gereken_gunler, reverse=True):
            if g not in gun_cache:
                if gunluk_api_kapali:
                    gun_cache[g] = []
                    eksik_gunler.append(g)
                else:
                    gun_m = _fotmob_gunluk_api_cek(g)
                    gun_cache[g] = gun_m
                    if not gun_m:
                        gunluk_api_kapali = True
                        eksik_gunler.append(g)

        # KATMAN 3 (Ana Motor): Tek seferde 111 doğrulanmış FotMob liginden tüm pencere günlerini (ay geçişi dahil!) çek
        if eksik_gunler and not sezon_havuzu_yuklendi:
            _lg_grp = bek_maclar.groupby("lig", dropna=True).agg(_t=("tier", "min"), _n=("iddaa_id", "size")).reset_index()
            _lg_grp = _lg_grp[~_lg_grp["lig"].map(lambda lg: any(k in norm_tr(lg) for k in SERT_AMATOR_ANAHTAR))]
            bek_lig_adlari = list(_lg_grp.sort_values(["_t", "_n"], ascending=[True, False])["lig"])
            tum_pencere_gunleri = set(eksik_gunler) | {
                (now_utc - timedelta(days=d_off)).strftime("%Y%m%d")
                for d_off in range(0, pencere_gun_eff + 2)
            }
            havuz = _fotmob_sezon_havuzu_yukle(tum_pencere_gunleri, bek_lig_adlari, sonuc_deadline)
            for g, lst in havuz.items():
                if lst or g not in gun_cache:
                    gun_cache[g] = lst
            sezon_havuzu_yuklendi = True
            havuz_tam_tarandi = (time.time() <= (sonuc_deadline - 55.0))
            if havuz_tam_tarandi:
                havuz_tarama_gunleri = set(tum_pencere_gunleri)
            else:
                butce_doldu = True

        # KATMAN 2: İddaa Kendi Sonuç API'si (devre kesicili: ilk günde boş dönerse boşa denemez!)
        iddaa_api_kapali = False
        for g in sorted(gereken_gunler, reverse=True):
            if g not in iddaa_cache:
                if iddaa_api_kapali:
                    iddaa_cache[g] = {}
                else:
                    idd_m = _iddaa_gunluk_sonuc_cek(g)
                    iddaa_cache[g] = idd_m
                    if not idd_m:
                        iddaa_api_kapali = True

        iddaa_skor_map = {}
        for d_map in iddaa_cache.values():
            iddaa_skor_map.update(d_map)

        # RAM'de tüm bekleyen maçları FotMob ile 2 geçişli (1-e-1) eşleştir:
        # Geçiş 1: Çift takım eşleşmesi -> Geçiş 2: Kalanlara sadece kullanılmamış maçlarda Tek-Takım Çapası
        eslesen_fm = {}
        kullanilan_fm_mids = set()
        for r in bek_maclar.itertuples(index=False):
            fm = _fotmob_eslestir_mac(r.hn, r.an, r.lig, r.dt_tmp, gun_cache, izin_tek_capa=False)
            if fm:
                eslesen_fm[r.iddaa_id] = fm
                kullanilan_fm_mids.add(fm["mid"])
        for r in bek_maclar.itertuples(index=False):
            if r.iddaa_id in eslesen_fm:
                continue
            fm = _fotmob_eslestir_mac(r.hn, r.an, r.lig, r.dt_tmp, gun_cache, izin_tek_capa=True, kullanilan_mids=kullanilan_fm_mids)
            if fm:
                eslesen_fm[r.iddaa_id] = fm
                kullanilan_fm_mids.add(fm["mid"])

        toplam_eslesen_mac += len(eslesen_fm)

        # --- AŞAMA 1A: BEDAVA ANLIK SKOR + ERTELENEN/İPTAL KAPATMA (FotMob günlük liste) ---
        skor_map = {}
        iptal_iids = set()
        for iid, fm in eslesen_fm.items():
            if fm.get("iptal"):
                iptal_iids.add(iid)
            elif fm.get("ev_gol") is not None and fm.get("dep_gol") is not None:
                skor_map[iid] = {
                    "ev_gol": fm["ev_gol"], "dep_gol": fm["dep_gol"],
                    "iy_ev_gol": fm.get("iy_ev_gol"), "iy_dep_gol": fm.get("iy_dep_gol"),
                }
        # --- AŞAMA 1B: İDDAA SONUÇ API İLE EKSİK / AMATÖR LİGLERİ KAPAT ---
        for iid, isk in iddaa_skor_map.items():
            if iid not in skor_map:
                skor_map[iid] = isk
            elif skor_map[iid].get("iy_ev_gol") is None and isk.get("iy_ev_gol") is not None:
                skor_map[iid]["iy_ev_gol"]  = isk["iy_ev_gol"]
                skor_map[iid]["iy_dep_gol"] = isk["iy_dep_gol"]

        # --- AŞAMA 1C (KATMAN 4): ESPN SKOR YEDEĞİ (Fransa Kupası, Hollanda Kupası, FIFA Kıtalararası, Kadın Ligleri) ---
        espn_iids = set()
        eslesmeyen_maclar = bek_maclar[
            (~bek_maclar["iddaa_id"].isin(skor_map.keys()))
            & (~bek_maclar["iddaa_id"].isin(iptal_iids))
            & (~bek_maclar["lig"].map(lambda lg: any(k in norm_tr(lg) for k in SERT_AMATOR_ANAHTAR)))
        ]
        if not eslesmeyen_maclar.empty and time.time() < (sonuc_deadline - 35.0):
            espn_gunler = set()
            for dt_v in eslesmeyen_maclar["dt_tmp"]:
                espn_gunler.add(dt_v.strftime("%Y%m%d"))
                if dt_v.hour <= 5:
                    espn_gunler.add((dt_v - timedelta(days=1)).strftime("%Y%m%d"))
                elif dt_v.hour >= 20:
                    d_next = (dt_v + timedelta(days=1)).strftime("%Y%m%d")
                    if d_next <= today_ymd:
                        espn_gunler.add(d_next)
            espn_hata_say = 0
            for g in sorted(espn_gunler, reverse=True):
                if g not in espn_cache:
                    if espn_hata_say >= 2 or time.time() > (sonuc_deadline - 30.0):
                        espn_cache[g] = []
                    else:
                        elst = _espn_gunluk_sonuc_cek(g)
                        if elst is None:
                            espn_hata_say += 1
                            espn_cache[g] = []
                        else:
                            espn_hata_say = 0
                            espn_cache[g] = elst
            espn_kul = set()
            espn_esl = {}
            for r in eslesmeyen_maclar.itertuples(index=False):
                em = _fotmob_eslestir_mac(r.hn, r.an, r.lig, r.dt_tmp, espn_cache, izin_tek_capa=False)
                if em:
                    espn_esl[r.iddaa_id] = em
                    espn_kul.add(em["mid"])
            for r in eslesmeyen_maclar.itertuples(index=False):
                if r.iddaa_id in espn_esl:
                    continue
                em = _fotmob_eslestir_mac(r.hn, r.an, r.lig, r.dt_tmp, espn_cache, izin_tek_capa=True, kullanilan_mids=espn_kul)
                if em:
                    espn_esl[r.iddaa_id] = em
                    espn_kul.add(em["mid"])
            for iid_e, em in espn_esl.items():
                if em.get("iptal"):
                    iptal_iids.add(iid_e)
                elif em.get("ev_gol") is not None and em.get("dep_gol") is not None:
                    skor_map[iid_e] = {
                        "ev_gol": em["ev_gol"], "dep_gol": em["dep_gol"],
                        "iy_ev_gol": em.get("iy_ev_gol"), "iy_dep_gol": em.get("iy_dep_gol"),
                    }
                    espn_iids.add(iid_e)

        # Gerçek skor geldiyse iptal/ertelendi işaretini temizle (çelişkili kısmi VOID önlenir)
        iptal_iids -= set(skor_map.keys())

        # Ertelenmiş / iptal edilmiş maçları (>6 saat geçtiyse) VOID olarak kapat
        if iptal_iids:
            ipt_idx = df.index[bek_mask & (~df["sonuc"].isin(["WIN", "LOSE", "VOID"])) & df["iddaa_id"].isin(iptal_iids) & (df["dt_tmp"] <= now_utc - timedelta(hours=6))]
            if len(ipt_idx) > 0:
                df.loc[ipt_idx, "sonuc"] = "VOID"
                df.loc[ipt_idx, "gerceklesen"] = "Ertelendi/İptal"
                toplam_iptal_satir += int(len(ipt_idx))
                ay_degisti = True

        if skor_map:
            cand_idx = df.index[bek_mask & (~df["sonuc"].isin(["WIN", "LOSE", "VOID"])) & df["iddaa_id"].isin(skor_map.keys()) & (df["tur"] == "MAC")]
            for idx in cand_idx:
                iid = df.at[idx, "iddaa_id"]
                snc, g_txt = secim_sonuclandir("MAC", df.at[idx, "secim"], skor_map[iid])
                if snc in ("WIN", "LOSE", "VOID"):
                    df.at[idx, "sonuc"] = snc
                    df.at[idx, "gerceklesen"] = g_txt
                    if iid in eslesen_fm:
                        toplam_skor_satir += 1
                    elif iid in espn_iids:
                        toplam_espn_satir += 1
                    else:
                        toplam_iddaa_satir += 1
                    ay_degisti = True

        # --- AŞAMA 2: LİG ÖNCELİKLİ DETAY ÇEKİMİ (Sadece Korner/Kart/İY/2Y/Şut/Faul/Oyuncu kalanlar) ---
        fm_gercek_iids = {iid for iid, fm in eslesen_fm.items() if not fm.get("iptal")}
        kalan_bek_mask = (
            (~df["sonuc"].isin(["WIN", "LOSE", "VOID"]))
            & df["iddaa_id"].isin(fm_gercek_iids)
            & (df["detay_deneme"] < 3)
        )
        kalan_iids = set(df.loc[kalan_bek_mask, "iddaa_id"].unique())
        kuyruk = bek_maclar[bek_maclar["iddaa_id"].isin(kalan_iids)].copy()
        if not kuyruk.empty:
            kuyruk["dt_ts"] = kuyruk["dt_tmp"].astype("int64") // 10**9
            kuyruk = kuyruk.sort_values(
                ["tier", "deneme", "pazar_say", "dt_ts"],
                ascending=[True, True, False, False],
            )
            if MAX_SONUC_MAC > 0:
                kuyruk = kuyruk.head(MAX_SONUC_MAC)

            detay_liste = [(r.iddaa_id, eslesen_fm[r.iddaa_id]["mid"], int(r.tier)) for r in kuyruk.itertuples(index=False)]
            paket_boy = 25
            for p_bas in range(0, len(detay_liste), paket_boy):
                if time.time() > (sonuc_deadline - 15.0):
                    butce_doldu = True
                    if time.time() > (zor_deadline - 20.0):
                        zor_tavan = True
                    print(f"⏱️ Sonuçlandırma süre dilimi tamamlandı ({time.time()-t_sonuc_bas:.0f} sn / toplam {time.time()-t0_ref:.0f} sn) — kalanlar sonraki sakin turda.")
                    break
                if FOTMOB_ENGEL_SAY >= 20:
                    print(f"🛑 Yoğun FotMob HTTP engeli ({FOTMOB_ENGEL_SAY}) — üst ligler korundu, detay çekimi durduruluyor.")
                    break

                paket = detay_liste[p_bas:p_bas + paket_boy]
                detay_map = {}
                with ThreadPoolExecutor(max_workers=8) as ex:
                    fmap = {ex.submit(_fotmob_mac_detay_cek, mid): iid for iid, mid, _ in paket}
                    for fut in as_completed(fmap):
                        try:
                            rec = fut.result()
                            if rec:
                                detay_map[fmap[fut]] = rec
                        except Exception:
                            continue

                if detay_map:
                    toplam_detay_mac += len(detay_map)
                    c_idx = df.index[(~df["sonuc"].isin(["WIN", "LOSE", "VOID"])) & df["iddaa_id"].isin(detay_map.keys())]
                    for idx in c_idx:
                        iid = df.at[idx, "iddaa_id"]
                        snc, g_txt = secim_sonuclandir(df.at[idx, "tur"], df.at[idx, "secim"], detay_map[iid])
                        if snc in ("WIN", "LOSE", "VOID"):
                            df.at[idx, "sonuc"] = snc
                            df.at[idx, "gerceklesen"] = g_txt
                            toplam_detay_satir += 1
                            ay_degisti = True
                        else:
                            df.at[idx, "detay_deneme"] = int(df.at[idx, "detay_deneme"]) + 1
                            ay_degisti = True

        # 8+ saattir bitmiş olup gerçekten taranan 111+ lig havuzunda ve İddaa sonucunda eşleşmeyen (hâlâ BEKLIYOR) satırları 3. denemede uykuya al
        if sezon_havuzu_yuklendi and havuz_tam_tarandi and (not butce_doldu) and FOTMOB_ENGEL_SAY < 10:
            eslesmeyen_eski = [
                r.iddaa_id for r in bek_maclar.itertuples(index=False)
                if (r.iddaa_id not in eslesen_fm)
                and (r.iddaa_id not in iddaa_skor_map)
                and (r.iddaa_id not in iptal_iids)
                and (r.dt_tmp.strftime("%Y%m%d") in havuz_tarama_gunleri)
                and (r.dt_tmp <= now_utc - timedelta(hours=8))
            ]
            if eslesmeyen_eski:
                em_idx = df.index[bek_mask & (~df["sonuc"].isin(["WIN", "LOSE", "VOID"])) & df["iddaa_id"].isin(eslesmeyen_eski)]
                if len(em_idx) > 0:
                    df.loc[em_idx, "detay_deneme"] = df.loc[em_idx, "detay_deneme"] + 1
                    ay_degisti = True

        if ay_degisti:
            df_save = df.drop(columns=["dt_tmp"]).sort_values(
                ["mac_dt_utc", "lig", "hn", "an", "oran", "secim"],
                ascending=[False, True, True, True, True, True],
            ).reset_index(drop=True)
            atomik_parquet(df_save, pq_path)
            excel_yaz(df_save, os.path.join(DATA_DIR, f"kapanis_{ay_key}.xlsx"))
            degisen_aylar.add(ay_key)

        if butce_doldu:
            break

    top_satir = toplam_skor_satir + toplam_iddaa_satir + toplam_espn_satir + toplam_iptal_satir + toplam_detay_satir
    if top_satir > 0:
        print(
            f"🏁 Sonuçlandırma tamamlandı -> FotMob Eşleşen: {toplam_eslesen_mac} maç | "
            f"Hızlı Skor: {toplam_skor_satir:,} | İddaa Skor: {toplam_iddaa_satir:,} | "
            f"ESPN Yedek: {toplam_espn_satir:,} | Ertelenen/İptal: {toplam_iptal_satir:,} | "
            f"Detay ({toplam_detay_mac} maç): {toplam_detay_satir:,} | Toplam: {top_satir:,} pazar kapatıldı"
        )
    else:
        print(f"ℹ️ Sonuçlandırılacak yeni bitmiş maç eşleşmedi (FotMob: {toplam_eslesen_mac}, İddaa sonuç: {len(iddaa_skor_map) if 'iddaa_skor_map' in locals() else 0}).")

    # Adaptif lig sağlığını yalnızca gerçekten sonuç taraması yapıldıysa güncelle (gece boş commit'leri önler)
    if gun_cache or iddaa_cache or espn_cache or degisen_aylar:
        lig_saglik_guncelle(ay_dosyalari, zor_tavan, FOTMOB_ENGEL_SAY, kuyruk_tamam=(not butce_doldu))
    return degisen_aylar


# ==============================================================================
# 3. SADE, ORANA GÖRE SIRALI, KAMBİ SHARP & SKORLU EXCEL ÜRETİCİ
# ==============================================================================
def _oy_etiket_okunur(sec):
    prc = str(sec or "").split("|", 3)
    if len(prc) != 4: return str(sec)
    tip, esik, ad = prc[1], prc[2], prc[3].title()
    tmap = {"gol": "Gol Atar", "isb": f"İsb.Şut {esik}+", "sut": f"Şut {esik}+", "kurt": f"Kurtarış {esik}+", "kart": "Kart Görür", "tck": f"Top Çalma {esik}+"}
    return f"{ad} - {tmap.get(tip, tip)}"


def _kalan_etiket(kalan_sn, kalan_dk):
    if pd.notna(kalan_sn) and int(kalan_sn) >= 0:
        sn = int(kalan_sn)
        return f"{sn} sn" if sn < 120 else f"{sn // 60} dk"
    if pd.notna(kalan_dk):
        sn = int(round(float(kalan_dk) * 60))
        return f"{sn} sn" if sn < 120 else f"{sn // 60} dk"
    return "-"


def excel_yaz(df_ay, xlsx_path):
    wb = Workbook()
    hdr_font  = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    hdr_fill  = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    win_fill  = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    win_font  = Font(name="Calibri", size=11, bold=True, color="274E13")
    lose_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    lose_font = Font(name="Calibri", size=11, bold=True, color="9C0006")
    void_fill = PatternFill(start_color="EDEDED", end_color="EDEDED", fill_type="solid")
    al_center = Alignment(horizontal="center", vertical="center")
    al_right  = Alignment(horizontal="right", vertical="center")

    sonuc_tr = {"WIN": "TUTTU", "LOSE": "YATTI", "VOID": "İPTAL", "BEKLIYOR": "BEKLİYOR"}

    def sayfa_doldur(ws, df_sub, oy_mi=False):
        cols = ["Kapanış Oranı", "Kambi Kapanış", "Bahis Türü", "Lig", "Maç", "Skor / Gerçekleşen", "Sonuç", "Kapanışa Kala", "Tarih"]
        ws.append(cols)
        for ci in range(1, len(cols) + 1):
            c = ws.cell(row=1, column=ci)
            c.font = hdr_font; c.fill = hdr_fill; c.alignment = al_center

        if not df_sub.empty:
            d = df_sub.sort_values(["mac_dt_utc", "lig", "hn", "an", "oran", "secim"], ascending=[False, True, True, True, True, True])
            for r in d.itertuples(index=False):
                dt_tr = pd.to_datetime(r.mac_dt_utc, utc=True, errors="coerce")
                dt_s  = dt_tr.tz_convert(TR_TZ).strftime("%d.%m.%Y %H:%M") if pd.notna(dt_tr) else str(r.mac_dt_utc)[:16]
                bahis = _oy_etiket_okunur(r.secim) if oy_mi else str(r.secim)
                snc_k = str(getattr(r, "sonuc", "BEKLIYOR") or "BEKLIYOR")
                ger_s = str(getattr(r, "gerceklesen", "") or "")
                kal_s = _kalan_etiket(getattr(r, "kalan_sn", -1), getattr(r, "kalan_dk", None))
                ko_v  = getattr(r, "kmb_oran", None)
                ko_c  = round(float(ko_v), 2) if (ko_v is not None and pd.notna(ko_v)) else None
                ws.append([round(float(r.oran), 2), ko_c, bahis, str(getattr(r, "lig", "") or "Bilinmiyor"),
                           f"{r.hn} - {r.an}", ger_s, sonuc_tr.get(snc_k, snc_k), kal_s, dt_s])

        for ri in range(2, ws.max_row + 1):
            c_o = ws.cell(row=ri, column=1)
            c_o.number_format = "0.00"; c_o.alignment = al_right
            c_k = ws.cell(row=ri, column=2)
            c_k.number_format = "0.00"; c_k.alignment = al_right
            ws.cell(row=ri, column=6).alignment = al_center
            c_s = ws.cell(row=ri, column=7)
            c_s.alignment = al_center
            if c_s.value == "TUTTU":
                c_s.fill = win_fill; c_s.font = win_font
            elif c_s.value == "YATTI":
                c_s.fill = lose_fill; c_s.font = lose_font
            elif c_s.value == "İPTAL":
                c_s.fill = void_fill
            ws.cell(row=ri, column=8).alignment = al_center

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{max(1, ws.max_row)}"
        widths = [15, 14, 26 if not oy_mi else 34, 28, 32, 24, 12, 14, 18]
        for ci, gen in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(ci)].width = gen

    ws_mac = wb.active
    ws_mac.title = "Mac_Oranlari"
    sayfa_doldur(ws_mac, df_ay[df_ay["tur"].isin(["MAC", "TK"])], oy_mi=False)

    df_oy_sub = df_ay[df_ay["tur"] == "OY"]
    if not df_oy_sub.empty:
        ws_oy = wb.create_sheet(title="Oyuncu_Oranlari")
        sayfa_doldur(ws_oy, df_oy_sub, oy_mi=True)

    tmp_x = xlsx_path + ".tmp.xlsx"
    wb.save(tmp_x)
    os.replace(tmp_x, xlsx_path)


# ==============================================================================
# 4. ANA AKIŞ: SNİPER KAPANIŞ YAKALAMA (İDDAA + KAMBİ) + ARŞİV + SONUÇLANDIRMA
# ==============================================================================
def main():
    t0 = time.time()
    os.makedirs(DATA_DIR, exist_ok=True)
    now_ts = int(datetime.now(timezone.utc).timestamp())
    atilan_durum = atilan_ligleri_yukle()

    cfg_raw = get_json("https://sportsbookv2.iddaa.com/sportsbook/get_market_config")
    ev_raw  = get_json("https://sportsbookv2.iddaa.com/sportsbook/events", params={"st": 1, "type": 0, "version": 0})
    if not cfg_raw or not ev_raw:
        raise RuntimeError("İddaa API erişilemedi (IP engeli veya geçici kesinti olabilir).")

    market_cfg = {
        k: str(v.get("n") or "").strip()
        for k, v in ((cfg_raw.get("data") or {}).get("m") or {}).items()
        if isinstance(v, dict)
    }
    print(f"🧩 Stat Pazar Doğrulama -> 2_912='{market_cfg.get('2_912','')}' | 2_913='{market_cfg.get('2_913','')}' | 2_914='{market_cfg.get('2_914','')}'")

    lig_map = lig_haritasi_olustur(ev_raw, cfg_raw)
    events  = (ev_raw.get("data") or {}).get("events") or []

    hedef = []
    for e in events:
        if not (e.get("i") and e.get("hn") and e.get("an") and e.get("d")):
            continue
        ts_m = int(e["d"])
        kalan_dk = (ts_m - now_ts) / 60.0
        if MIN_KALA_DK <= kalan_dk <= PENCERE_DK:
            hedef.append((e, ts_m))

    if hedef and KAMBI_AKTIF:
        en_yakin_sn = min(ts_m - time.time() for _, ts_m in hedef)
        if en_yakin_sn >= 25.0:
            ilk_kmb_butce = min(34.0, max(6.0, en_yakin_sn - 18.0))
            ilk_tekrar = 2 if ilk_kmb_butce >= 18.0 else 1
            kmb_n = len(kambi_indeks_yukle(timeout=min(10.0, ilk_kmb_butce), tekrar=ilk_tekrar, max_sure=ilk_kmb_butce))
            kmb_bilgi = f" | Kambi({KAMBI_OP}): {kmb_n} maç"
        else:
            kmb_bilgi = f" | Kambi: acil maç ({en_yakin_sn:.0f}sn) -> İddaa öncelikli"
    else:
        kmb_bilgi = ""

    at_sev = atilan_durum.get("seviye", 0)
    at_kor = len(atilan_durum.get("kor_ligler") or {})
    print(
        f"📡 Bülten: {len(events)} maç | Lig haritası: {len(lig_map)} | "
        f"Pencere ({MIN_KALA_DK:.0f}..{PENCERE_DK:.0f} dk): {len(hedef)} maç{kmb_bilgi} | "
        f"Adaptif Koruma: Seviye {at_sev} (Kör lig: {at_kor})"
    )

    tum_yeni = []
    if hedef:
        tum_yeni.extend(mac_batch_cek(hedef, market_cfg, lig_map, atilan_durum))
        aktif_iids = {r["iddaa_id"] for r in tum_yeni}

        if SNIPER_AKTIF and aktif_iids:
            gruplar = {}
            for e, ts_m in hedef:
                if id_norm(e["i"]) in aktif_iids and 0 < (ts_m - time.time()) <= SNIPER_MAX_DK * 60.0:
                    gruplar.setdefault(ts_m, []).append((e, ts_m))

            sniper_tavan_bitti = False
            for ts_m in sorted(gruplar.keys()):
                if sniper_tavan_bitti:
                    break
                batch = gruplar[ts_m]
                for hedef_sn in SNIPER_HEDEFLER:
                    bekle = (ts_m - hedef_sn) - time.time()
                    if (time.time() - t0) + max(0.0, bekle) + 60.0 > MAX_CALISMA_SN:
                        print(f"⏱️ Süre bütçesi tavanına ulaşıldı ({MAX_CALISMA_SN:.0f} sn) — kalan bekleme atlanıyor, kayıt korunacak.")
                        sniper_tavan_bitti = True
                        break
                    if KAMBI_AKTIF and (not KAMBI_INDEKS) and (ts_m - time.time()) >= 28.0:
                        if bekle > 18.0:
                            print(f"🎯 Sniper bekliyor: {len(batch)} maç (T-{int(hedef_sn)} sn öncesi Kambi kurtarma için {bekle - 15.0:.0f} sn uyku)...")
                            time.sleep(bekle - 15.0)
                        kmb_butce = min(12.0, max(3.0, (ts_m - time.time()) - 22.0))
                        kmb_r = len(kambi_indeks_yukle(timeout=min(7.0, kmb_butce), tekrar=1, max_sure=kmb_butce))
                        if kmb_r:
                            print(f"   🌍 Kambi Sniper yedeği kurtarıldı ({KAMBI_OP}): {kmb_r} maç")
                        kalan_b = (ts_m - hedef_sn) - time.time()
                        if kalan_b > 1.0:
                            time.sleep(kalan_b)
                    elif bekle > 1.0:
                        print(f"🎯 Sniper bekliyor: {len(batch)} maç (T-{int(hedef_sn)} sn için {bekle:.0f} sn uyku)...")
                        time.sleep(bekle)
                    if time.time() < ts_m - 2:
                        sn_rows = mac_batch_cek(batch, market_cfg, lig_map, atilan_durum, sniper_turu=True)
                        if sn_rows:
                            tum_yeni.extend(sn_rows)
                            min_sn = min(r["kalan_sn"] for r in sn_rows)
                            kmb_hit = sum(1 for r in sn_rows if pd.notna(r.get("kmb_oran")))
                            print(f"   ⚡ T-{int(hedef_sn)} sn çekildi -> {len(batch)} maç | {len(sn_rows):,} pazar (Kambi:{kmb_hit:,} | en yakın: {min_sn} sn)")

    top_ek, top_gunc = 0, 0
    if tum_yeni:
        df_yeni = pd.DataFrame(tum_yeni)
        for ay_key, grp in df_yeni.groupby("ay_key"):
            pq_path   = os.path.join(DATA_DIR, f"kapanis_{ay_key}.parquet")
            xlsx_path = os.path.join(DATA_DIR, f"kapanis_{ay_key}.xlsx")
            grp_sorted = grp.drop(columns=["ay_key"]).sort_values("kalan_sn", ascending=True)
            kmb_fallback = {}
            for rr in grp_sorted.to_dict("records"):
                kk = (rr["iddaa_id"], rr["secim"])
                if kk not in kmb_fallback and pd.notna(rr.get("kmb_oran")):
                    kmb_fallback[kk] = (rr["kmb_oran"], rr["kmb_piy"])
            grp_clean = grp_sorted.drop_duplicates(subset=["iddaa_id", "secim"], keep="first").copy()

            if os.path.exists(pq_path):
                df_old = pd.read_parquet(pq_path)
                df_old["iddaa_id"] = df_old["iddaa_id"].map(id_norm)
                for col, dv in [
                    ("lig", "Bilinmiyor"), ("kalan_sn", -1), ("sonuc", "BEKLIYOR"),
                    ("gerceklesen", ""), ("kmb_oran", float("nan")), ("kmb_piy", float("nan")),
                    ("detay_deneme", 0),
                ]:
                    if col not in df_old.columns:
                        df_old[col] = dv
                rec_map = {(r["iddaa_id"], r["secim"]): r for r in df_old.to_dict("records")}
            else:
                rec_map = {}

            for row in grp_clean.to_dict("records"):
                k = (row["iddaa_id"], row["secim"])
                if pd.isna(row.get("kmb_oran")) and k in kmb_fallback:
                    row["kmb_oran"], row["kmb_piy"] = kmb_fallback[k]
                if k not in rec_map:
                    rec_map[k] = row
                    top_ek += 1
                else:
                    prev = rec_map[k]
                    prev_sn = int(prev.get("kalan_sn", -1))
                    if prev_sn < 0:
                        prev_sn = int(round(float(prev.get("kalan_dk", 9999.0)) * 60))
                    if int(row["kalan_sn"]) <= prev_sn:
                        row["sonuc"]        = prev.get("sonuc", "BEKLIYOR")
                        row["gerceklesen"]  = prev.get("gerceklesen", "")
                        row["detay_deneme"] = prev.get("detay_deneme", 0)
                        if pd.isna(row.get("kmb_oran")) and pd.notna(prev.get("kmb_oran")):
                            row["kmb_oran"] = prev.get("kmb_oran")
                            row["kmb_piy"]  = prev.get("kmb_piy")
                        rec_map[k] = row
                        top_gunc += 1
                    elif pd.isna(prev.get("kmb_oran")) and pd.notna(row.get("kmb_oran")):
                        prev["kmb_oran"] = row["kmb_oran"]
                        prev["kmb_piy"]  = row["kmb_piy"]
                        rec_map[k] = prev

            df_out = pd.DataFrame(list(rec_map.values())).sort_values(
                ["mac_dt_utc", "lig", "hn", "an", "oran", "secim"],
                ascending=[False, True, True, True, True, True],
            ).reset_index(drop=True)
            atomik_parquet(df_out, pq_path)
            excel_yaz(df_out, xlsx_path)

        print(f"✅ Kapanış arşivi güncellendi ({time.time()-t0:.1f} sn) | {len(hedef)} maç | +{top_ek:,} yeni | {top_gunc:,} güncellendi")

    gecen_sn = time.time() - t0
    son_sonuc_dk = (time.time() - float(atilan_durum.get("son_sonuc_ts", 0) or 0)) / 60.0
    manuel_zorla = REGRADE_OY or REGRADE_BEKLIYOR or (not SNIPER_AKTIF) or (SONUC_ARALIK_DK <= 0.0)
    if SONUC_COZ_AKTIF and gecen_sn < (MAX_CALISMA_SN - 60.0):
        if (not manuel_zorla) and gecen_sn >= SNIPER_SONUC_ATLA_SN:
            print(f"⏭️ Sniper bu turda {gecen_sn:.0f} sn bekledi -> sonraki 15 dk cron'u bloklamamak için sonuçlandırma sakin tura bırakıldı.")
        elif (not manuel_zorla) and son_sonuc_dk < SONUC_ARALIK_DK:
            print(f"⏭️ Son sonuçlandırmadan {son_sonuc_dk:.0f} dk geçti (<{SONUC_ARALIK_DK:.0f} dk) -> bu tur sadece Sniper çalıştı.")
        else:
            try:
                ay_dosyalari = {}
                for fn in os.listdir(DATA_DIR):
                    m_ay = re.match(r"^kapanis_(\d{4}_\d{2})\.parquet$", fn)
                    if m_ay:
                        ay_dosyalari[m_ay.group(1)] = os.path.join(DATA_DIR, fn)
                if ay_dosyalari:
                    arsiv_sonuclandir(ay_dosyalari, t0=t0)
            except Exception as exc:
                print(f"⚠️ Sonuçlandırma adımında hata (kapanış oranları korundu): {exc}")


if __name__ == "__main__":
    main()
