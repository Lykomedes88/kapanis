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

# ==============================================================================
# İDDİAYENER v13.9 — SNİPER KAPANIŞ ORANI (İDDAA + KAMBİ SHARP) & TAM SONUÇ BOTU
# ==============================================================================
PENCERE_DK        = float(os.environ.get("PENCERE_DK", "20"))
MIN_KALA_DK       = float(os.environ.get("MIN_KALA_DK", "0"))
SNIPER_AKTIF      = os.environ.get("SNIPER_AKTIF", "1") == "1"
SNIPER_MAX_DK     = float(os.environ.get("SNIPER_MAX_DK", "22"))
SNIPER_HEDEFLER   = (55.0, 20.0)   # Başlamaya 55 sn ve 20 sn kala son çekimler
MAX_CALISMA_SN    = float(os.environ.get("MAX_CALISMA_SN", "1320"))  # 22 dk sert tavan -> commit/push asla timeout yemez
KAMBI_AKTIF       = os.environ.get("KAMBI_AKTIF", "1") == "1"
SONUC_COZ_AKTIF   = os.environ.get("SONUC_COZ_AKTIF", "1") == "1"
# 0 = sınırsız (tüm eşleşen maçları lig önceliği + süre bütçesi ile çözer)
MAX_SONUC_MAC     = int(os.environ.get("MAX_SONUC_MAC", "0"))
SONUC_PENCERE_GUN = int(os.environ.get("SONUC_PENCERE_GUN", "14"))
DATA_DIR          = os.environ.get("DATA_DIR", "data")
TR_TZ             = timezone(timedelta(hours=3))
TEK_YON_MARJ_TK   = 0.82   # v13.8 uyumlu tek-yön takım/toplam ödeme oranı
TEK_YON_MARJ_OY   = 0.81   # v13.8 uyumlu tek-yön oyuncu ödeme oranı

HDR_IDD = {
    "Origin": "https://www.iddaa.com",
    "Referer": "https://www.iddaa.com/",
    "Accept-Language": "tr-TR,tr;q=0.9,en-US;q=0.8",
}
HDR_FM = {
    "Accept-Language": "en-US,en;q=0.9",
    "Accept": "text/html,application/xhtml+xml,*/*;q=0.8",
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

# FotMob günlük ana sayfa boş dönerse yedek olarak taranacak temel dünya ligleri
YEDEK_FOTMOB_LIGLER = [
    47, 87, 54, 55, 53, 42, 73, 10216, 71, 48, 57, 61, 40, 268, 112, 63, 536,
    230, 130, 135, 122, 38, 69, 46, 59, 64, 196, 252, 182, 67, 223, 146, 86,
    140, 110, 108, 109, 117, 189, 270, 176, 127, 9080, 120, 165, 246, 111, 185,
    124, 208, 8814, 113, 535, 538, 525, 45, 299, 297, 273, 274, 244, 131, 161,
    199, 526, 530, 9375, 9227, 132, 133, 138, 209, 141, 151,
]

TR_CEVIR = str.maketrans({
    "ç": "c", "ğ": "g", "ı": "i", "ö": "o", "ş": "s", "ü": "u",
    "Ç": "c", "Ğ": "g", "İ": "i", "Ö": "o", "Ş": "s", "Ü": "u",
    "ø": "o", "Ø": "o", "æ": "ae", "Æ": "ae", "œ": "oe", "Œ": "oe",
    "ß": "ss", "ł": "l", "Ł": "l", "đ": "d", "Đ": "d", "ð": "d", "þ": "th",
})
KADIN_RE   = re.compile(r"\((?:k|w|f)\)|\b(?:women|woman|frauen|ladies|femenino|femenina|feminine|femminile|vrouwen|kadin|kadinlar|wfc|wsl)\b", re.I)
GENC_RE    = re.compile(r"\b(?:u17|u18|u19|u20|u21|u23|u-17|u-18|u-19|u-20|u-21|u-23|youth|primavera|juvenil)\b", re.I)
YARI_ON_RE = re.compile(r"^(?:iy|2y|1\.?\s*yari|2\.?\s*yari|ilk\s*yari|ikinci\s*yari)\b")
TOP_ON_RE  = re.compile(r"^toplam\s+(\d+)\+$")
ESIK_RE    = re.compile(r"^(.*?)\s+(\d+)\+$")

# Başta veya sonda geçen kulüp kısaltmalarını + kuruluş yıllarını kelime sınırıyla temizler
KULUP_EK_RE = re.compile(
    r"\b(?:fc|cf|sc|afc|sk|fk|bk|ac|as|sv|vfb|rsc|ik|if|ca|cd|cs|ud|sd|rc|rcd|ad|ss|us|nk|gnk|hnk|pfk|bsc|tsv|fsv|ksv|rsv|spvgg|bb|jk|ec|se|cr|sl|kv|krc|ogc|osc|aj|usl|18\d\d|19\d\d|20\d\d|04|05|07|09)\b"
)

GENEL_KELIMELER = {
    "united", "city", "town", "real", "athletic", "atletico", "sporting",
    "dynamo", "dinamo", "olympique", "racing", "union", "inter", "nacional",
    "central", "rovers", "wanderers", "albion", "county", "sport", "club",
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
    "bayern munchen": "bayern munich",
    "paris saint germain": "psg",
    "paris sg": "psg",
    "sporting cp": "sporting lisbon",
    "sporting clube de portugal": "sporting lisbon",
}

# Tier 0: Ana dünya ligleri ve kıta kupaları (her zaman kuyruğun en başında!)
TIER0_LIG_ANAHTAR = (
    "uefa sampiyonlar", "uefa avrupa", "uefa konferans", "champions league", "europa league", "conference league",
    "ingiltere premier", "ispanya la liga", "almanya bundesliga", "italya serie a", "fransa ligue 1",
    "turkiye super lig", "ingiltere championship", "almanya 2. bundesliga", "ispanya la liga 2",
    "italya serie b", "fransa ligue 2", "hollanda eredivisie", "portekiz premier", "belcika pro",
    "iskocya premier", "isvicre super", "avusturya bundesliga", "danimarka super", "norvec eliteserien",
    "isvec allsvenskan", "polonya ekstraklasa", "yunanistan super", "rusya premier",
    "brezilya serie a", "arjantin primera", "abd mls", "meksika primera", "japonya j.lig",
    "suudi arabistan pro", "avustralya a-lig", "turkiye 1. lig", "ingiltere 1. lig", "ingiltere 2. lig",
    "copa libertadores", "copa sudamericana", "dunya kupasi", "avrupa sampiyonasi",
    "fa cup", "ingiltere federasyon kupasi", "ingiltere lig kupasi", "italya kupasi",
    "ispanya kral kupasi", "almanya dfb", "fransa kupasi", "turkiye kupasi",
)

AMATOR_LIG_ANAHTAR = (
    "amator", "juvenil", "u17", "u18", "u19", "u20", "u21", "u23", "rezerv", "yedek",
    "bolgesel", "tercera", "segunda rfef", "primera rfef", "isthmian", "konferans",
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
    s = GENC_RE.sub(" ", s)
    s = re.sub(r"[^a-z0-9]+", " ", s).strip()
    s2 = re.sub(r"\s+", " ", KULUP_EK_RE.sub(" ", s)).strip()
    if s2:
        s = s2
    return TAKIM_ALIAS.get(s, s)


def takim_benzerlik(a, b):
    """
    v13.9 Akıllı Takım Eşleştirici:
    SequenceMatcher + kelime kapsama (Kashiwa <-> Kashiwa Reysol, PSV <-> PSV Eindhoven)
    + alias desteği. Genel kelimelerde (United/City/Real/Sporting) sahte eşleşmeyi önler.
    """
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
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

    inter = len(sa & sb)
    if inter > 0:
        tok_cov = inter / min(len(sa), len(sb))
        jacc    = inter / len(sa | sb)
        tok_sc  = 0.55 * tok_cov + 0.45 * jacc
        # Tek ortak kelime genel bir kelimeyse (örn. "real" veya "united") puanı şişirme
        if inter == 1 and (sa & sb).issubset(GENEL_KELIMELER):
            return seq
        return max(seq, tok_sc)
    return seq


def kategori_etiketleri(ev_ad, dep_ad, lig_ad=""):
    txt = norm_tr(f"{ev_ad} {dep_ad} {lig_ad}")
    return bool(KADIN_RE.search(txt)), bool(GENC_RE.search(txt))


def lig_oncelik_tier(lig_ad, pazar_say, has_oy=False):
    """
    0 = Ana Dünya Ligleri & UEFA/FIFA Kupaları (en yüksek öncelik)
    1 = Yüksek pazar derinlikli (45+ pazar veya Oyuncu pazarı açık)
    2 = Orta seviye ligler (20..44 pazar)
    3 = Alt / Amatör / Gençlik ligleri (<20 pazar)
    """
    ln = norm_tr(lig_ad)
    amator_mu = any(k in ln for k in AMATOR_LIG_ANAHTAR)
    if not amator_mu:
        if any(k in ln for k in TIER0_LIG_ANAHTAR):
            # "Japonya J.Lig 2" gibi 2. ligleri Tier 1'e koy, J.Lig Tier 0 kalsın
            if "j.lig 2" in ln or "j.lig 3" in ln or "serie c" in ln:
                return 1
            return 0
    if has_oy or pazar_say >= 45:
        return 1
    if (not amator_mu) and pazar_say >= 20:
        return 2
    return 3


def power_vig_free_map(opt_map, target_sum=1.0):
    """
    v13.8 Saf Python Power Method (scipy gerektirmez):
    sum((1/o_i)^k) = target_sum denklemini ikiye bölme (bisection) ile çözer.
    Çifte Şans (3 seçenekli) için target_sum=2.0, diğer tam pazarlar için 1.0.
    """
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


def get_json(url, params=None, sessiz=False):
    for deneme in range(3):
        try:
            r = creq.get(url, params=params, headers=HDR_IDD, impersonate="chrome", timeout=18)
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


def fotmob_next_data(url):
    for deneme in range(3):
        try:
            r = creq.get(url, headers=HDR_FM, impersonate="chrome", timeout=16)
            if r.status_code == 200:
                m = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', r.text, re.S)
                if m:
                    return json.loads(m.group(1))
                return None
            if r.status_code in (429, 502, 503):
                time.sleep(1.8 * (deneme + 1))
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


def _kambi_get_yedekli(path_template, timeout=7):
    global KAMBI_OP
    sirali = [KAMBI_OP] + [op for op, _, _ in KAMBI_OPS_LIST if op != KAMBI_OP]
    for op in sirali[:3]:
        mkt = KAMBI_OP_INFO.get(op, ("https://www.unibet.com", "GB"))[1]
        u   = path_template.format(op=op, mkt=mkt)
        try:
            r = creq.get(u, impersonate="chrome", headers=_kambi_hdr(op), timeout=timeout)
            if r.status_code == 200:
                KAMBI_OP = op
                return r.json() or {}
            if r.status_code not in (403, 429, 500, 502, 503, 504):
                return None
        except Exception:
            continue
    return None


def kambi_indeks_yukle():
    """Tek istekle Kambi'nin yaklaşan futbol maçlarını çeker (hata olursa sessizce [] döner)."""
    global KAMBI_INDEKS
    if not KAMBI_AKTIF:
        KAMBI_INDEKS = []
        return []
    d_j = _kambi_get_yedekli(
        "https://eu-offering-api.kambicdn.com/offering/v2018/{op}/listView/football/all/all/all/matches.json?lang=en_GB&market={mkt}&onlyParticipants=false",
        timeout=9,
    )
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
    )
    if not d_ev:
        return {}
    bos = d_ev.get("betOffers") or []
    hn_t, an_t = kmb_meta["hn_t"], kmb_meta["an_t"]
    out = {}
    for b in bos:
        crit = b.get("criterion") or {}
        lbl  = str(crit.get("label") or "").strip()
        lb_l = lbl.lower()
        outs = b.get("outcomes") or []
        if len(outs) < 2:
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
            _ek("Çok Korner 1", "1"); _ek("Çok Korner 2", "2")
        elif lb_l.startswith("total corners by ") and line_s in ("2.5", "3.5", "4.5", "5.5", "6.5"):
            t_nm = temiz_ad(lbl[len("Total Corners by "):])
            sh_r = takim_benzerlik(t_nm, hn_t)
            sa_r = takim_benzerlik(t_nm, an_t)
            if max(sh_r, sa_r) >= 0.62:
                tf = "Ev" if sh_r >= sa_r else "Dep"
                _ek(f"{tf} Korner {line_s} Üst", "Over"); _ek(f"{tf} Korner {line_s} Alt", "Under")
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
# 1. İDDAA LİG & PAZAR ÇÖZÜCÜ (v13.8 POWER METHOD + ÇS 2.0 + 12.5 KORNER)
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


def iddaa_tam_coz(pazar_listesi, market_cfg, hn_t="", an_t=""):
    mac_pz, tk_pz, oy_pz, tk_gorulen = {}, [], [], set()
    for mk in pazar_listesi or []:
        kod  = f"{mk.get('t')}_{mk.get('st')}"
        ad_l = norm_tr(market_cfg.get(kod, ""))
        sov  = str(mk.get("sov") or "").replace(",", ".").strip()
        opts = mk.get("o") or []
        if not opts: continue

        if kod in ("2_912", "2_913", "2_914"):
            tip = {"2_912": "Şut", "2_913": "İsb.Şut", "2_914": "Faul"}[kod]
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
                if max(sh, sa) >= 0.65:
                    tf_k = "Ev" if sh >= sa else "Dep"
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
                if YARI_ON_RE.match(norm_tr(oname)): continue
                if tip == "gol":
                    oy_pz.append({"tip": "gol", "ad_t": temiz_ad(oname), "esik": 1, "oran": odd})
                else:
                    mm = ESIK_RE.match(oname)
                    if mm: oy_pz.append({"tip": tip, "ad_t": temiz_ad(mm.group(1)), "esik": int(mm.group(2)), "oran": odd})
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
            ekle("Çok Korner 1", "1"); ekle("Çok Korner 2", "2")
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


def mac_batch_cek(batch, market_cfg, lig_map, sniper_turu=False):
    """Bir grup maçın o anki İddaa + Kambi Sharp oranlarını paralel çeker ve kalan_sn ile paketler."""
    def _tek(item):
        e, ts_m = item
        iid = id_norm(e["i"])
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
        hn, an   = str(e["hn"]), str(e["an"])
        lig_ad   = lig_adi_bul(e, det_data, lig_map)
        mac_pz, tk_pz, oy_pz = iddaa_tam_coz(mlist, market_cfg, temiz_ad(hn), temiz_ad(an))

        kmb_pz = {}
        if KAMBI_AKTIF and KAMBI_INDEKS:
            km = kambi_eslestir(hn, an, lig_ad, ts_m)
            if km:
                kmb_pz = kambi_pazar_cek(km)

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
            out.extend(fut.result())
    return out


# ==============================================================================
# 2. FOTMOB OTOMATİK SKOR / KORNER / KART / ŞUT / OYUNCU SONUÇLANDIRICI (v13.9)
# ==============================================================================
def _sayi_al(v):
    if v is None: return None
    try:
        return float(str(v).split("(")[0].split("/")[0].strip())
    except Exception:
        return None


def _skor_ayikla(m, st):
    """FotMob günlük maç listesinden (ek istek atmadan) final skoru çıkarır."""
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


def _utc_ts_coz(val):
    if val is None or val == "":
        return None
    if isinstance(val, (int, float)):
        v = float(val)
        return v / 1000.0 if v > 1e11 else v
    dt = pd.to_datetime(str(val), utc=True, errors="coerce")
    return float(dt.timestamp()) if pd.notna(dt) else None


def _fotmob_gun_maclari_cek(tarih_ymd):
    """Belirli gün (YYYYMMDD) için FotMob bitmiş maçlarını (final skorlarıyla) toplar."""
    maclar = []
    for url in (f"https://www.fotmob.com/?date={tarih_ymd}", f"https://www.fotmob.com/en?date={tarih_ymd}"):
        data = fotmob_next_data(url)
        if not data: continue
        pp = (data.get("props") or {}).get("pageProps") or {}
        lig_lst = (
            pp.get("leagues")
            or (pp.get("initialData") or {}).get("leagues")
            or (pp.get("matches") or {}).get("leagues")
            or []
        )
        if isinstance(lig_lst, list) and lig_lst:
            for lg in lig_lst:
                if not isinstance(lg, dict): continue
                lg_ad = str(lg.get("name") or "")
                for m in (lg.get("matches") or []):
                    st = m.get("status") or {}
                    if not st.get("finished"): continue
                    if st.get("cancelled") or st.get("awarded"): continue
                    mid = id_norm(m.get("id") or "")
                    h_ad = str((m.get("home") or {}).get("name") or "")
                    a_ad = str((m.get("away") or {}).get("name") or "")
                    dt_s = st.get("utcTime") or m.get("timeTS") or ""
                    eg, dg = _skor_ayikla(m, st)
                    if mid and h_ad and a_ad:
                        fmk, fmg = kategori_etiketleri(h_ad, a_ad, lg_ad)
                        maclar.append({
                            "mid": mid, "hn_t": temiz_ad(h_ad), "an_t": temiz_ad(a_ad),
                            "hn": h_ad, "an": a_ad, "lig_fm": lg_ad,
                            "kadin": fmk, "genc": fmg,
                            "ts": _utc_ts_coz(dt_s),
                            "ev_gol": eg, "dep_gol": dg,
                        })
            if maclar:
                return maclar

    def _lig_biten(lid):
        d = fotmob_next_data(f"https://www.fotmob.com/leagues/{lid}/fixtures/league")
        if not d: return []
        pp = (d.get("props") or {}).get("pageProps") or {}
        lg_ad = str(((pp.get("details") or {}).get("name")) or "")
        ms = (pp.get("fixtures") or {}).get("allMatches") or ((pp.get("fallback") or {}).get("fixtures") or {}).get("allMatches") or []
        out_l = []
        for m in ms:
            st = m.get("status") or {}
            if not st.get("finished") or st.get("cancelled"): continue
            ut = str(st.get("utcTime") or "")
            if ut[:10].replace("-", "") != tarih_ymd: continue
            mid = id_norm(m.get("id") or "")
            h_ad = str((m.get("home") or {}).get("name") or "")
            a_ad = str((m.get("away") or {}).get("name") or "")
            eg, dg = _skor_ayikla(m, st)
            if mid and h_ad and a_ad:
                fmk, fmg = kategori_etiketleri(h_ad, a_ad, lg_ad)
                out_l.append({
                    "mid": mid, "hn_t": temiz_ad(h_ad), "an_t": temiz_ad(a_ad),
                    "hn": h_ad, "an": a_ad, "lig_fm": lg_ad,
                    "kadin": fmk, "genc": fmg,
                    "ts": _utc_ts_coz(ut),
                    "ev_gol": eg, "dep_gol": dg,
                })
        return out_l

    with ThreadPoolExecutor(max_workers=10) as ex:
        for res in ex.map(_lig_biten, YEDEK_FOTMOB_LIGLER):
            maclar.extend(res)
    return list({m["mid"]: m for m in maclar}.values())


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
        for h_obj in (st.get("halfs"), (c.get("matchFacts") or {}).get("halfs")):
            if not isinstance(h_obj, dict):
                continue
            for hk in ("firstHalf", "firstHalfScore", "halfTime", "ht"):
                hv = h_obj.get(hk)
                if isinstance(hv, (list, tuple)) and len(hv) >= 2:
                    v0, v1 = _sayi_al(hv[0]), _sayi_al(hv[1])
                    if v0 is not None and v1 is not None:
                        iy_eg, iy_dg = v0, v1
                        break
                elif hv is not None:
                    m_fh = re.match(r"^\s*(\d+)\s*[-–—:]\s*(\d+)\s*$", str(hv))
                    if m_fh:
                        iy_eg, iy_dg = float(m_fh.group(1)), float(m_fh.group(2))
                        break
            if iy_eg is not None:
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
                        if is_h:
                            h_c += 1.0
                        else:
                            a_c += 1.0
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

    pstats_out = {}
    pstats = c.get("playerStats") or {}
    for pid_k, pdict in pstats.items():
        if not isinstance(pdict, dict): continue
        ad_t = temiz_ad(str(pdict.get("name") or ""))
        if not ad_t: continue
        flat = {}
        for grp in (pdict.get("stats") or []):
            for sk, sv_d in ((grp.get("stats") or {}) if isinstance(grp, dict) else {}).items():
                val = (sv_d.get("stat") or {}).get("value") if isinstance(sv_d, dict) else None
                if val is not None:
                    flat[str(sk).strip().lower()] = val
                    k_id = str(sv_d.get("key") or "").strip().lower()
                    if k_id: flat[k_id] = val
        pstats_out[ad_t] = flat

    return {
        "ev_gol": eg, "dep_gol": dg, "iy_ev_gol": iy_eg, "iy_dep_gol": iy_dg,
        "ev_korner": ek, "dep_korner": dk, "iy_ev_korner": iy_ek, "iy_dep_korner": iy_dk,
        "ev_sari": es, "dep_sari": ds, "ev_kirmizi": ekr or 0.0, "dep_kirmizi": dkr or 0.0,
        "iy_ev_sari": iy_es, "iy_dep_sari": iy_ds, "iy_ev_kirmizi": iy_ekr or 0.0, "iy_dep_kirmizi": iy_dkr or 0.0,
        "ev_sut": esh, "dep_sut": dsh, "ev_isb_sut": eis, "dep_isb_sut": dis,
        "ev_faul": efl, "dep_faul": dfl, "pstats": pstats_out,
    }


def secim_sonuclandir(tur, secim, rec):
    if tur == "OY":
        prc = str(secim or "").split("|", 3)
        if len(prc) != 4: return None, ""
        tip, esik, ad_t = prc[1], int(prc[2]), prc[3]
        pstats = rec.get("pstats") or {}
        if not pstats: return None, ""
        st = pstats.get(ad_t)
        if st is None:
            en_s, hit = 0.0, None
            for k_ad, v_st in pstats.items():
                sk = SequenceMatcher(None, ad_t, k_ad).ratio()
                if sk > en_s: en_s, hit = sk, v_st
            if en_s >= 0.80: st = hit
        if st is None:
            return "VOID", "Oynamadı(0dk)"
        dk = _sayi_al(st["minutes_played"] if "minutes_played" in st else st.get("minutes played"))
        if dk is not None and dk <= 0:
            return "VOID", "Oynamadı(0dk)"
        if tip == "gol":
            v = _sayi_al(st.get("goals")) or 0.0
            return ("WIN" if v >= 1 else "LOSE"), f"Gol: {int(v)}"
        if tip == "kart":
            sy = _sayi_al(st.get("yellow_card") or st.get("yellow cards") or st.get("yellow_cards")) or 0.0
            sr = _sayi_al(st.get("red_card") or st.get("red cards") or st.get("red_cards")) or 0.0
            v = sy + sr
            return ("WIN" if v >= 1 else "LOSE"), f"Kart: {int(v)}"
        kmap = {
            "isb":  ("İsb.Şut",   ("shotsontarget", "shots on target", "on_target_scoring_attempt")),
            "sut":  ("Şut",       ("total_shots", "total shots")),
            "kurt": ("Kurtarış",  ("saves",)),
            "tck":  ("Top Çalma", ("tackles", "tackles_won", "tackles won")),
        }
        if tip in kmap:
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
    if s in ("Çok Korner 1", "Çok Korner 2"):
        if ek is None or dk is None: return None, ""
        return ("WIN" if ((ek > dk) if s == "Çok Korner 1" else (dk > ek)) else "LOSE"), f"Kor: {int(ek)}-{int(dk)}"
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

    m_tk = re.match(r"^(Ev|Dep|Top) (Şut|İsb\.Şut|Faul) (\d+)\+$", s)
    if m_tk:
        tf_k, tip, esik = m_tk.group(1), m_tk.group(2), int(m_tk.group(3))
        cmap = {"Şut": ("ev_sut", "dep_sut", "Şut"), "İsb.Şut": ("ev_isb_sut", "dep_isb_sut", "İsb"), "Faul": ("ev_faul", "dep_faul", "Fl")}
        ce, cd, ks = cmap[tip]
        ve, vd = rec.get(ce), rec.get(cd)
        if ve is None or vd is None: return None, ""
        if tip == "Faul" and ve == 0 and vd == 0: return None, ""
        val = (ve + vd) if tf_k == "Top" else (ve if tf_k == "Ev" else vd)
        return ("WIN" if val >= esik else "LOSE"), f"{ks}: {int(ve)}-{int(vd)} (Top:{int(ve+vd)})"

    return None, ""


def _fotmob_eslestir_mac(r_hn, r_an, r_lig, r_dt, gun_cache):
    """
    Bekleyen bir maçı FotMob günlük listesinde (UTC gün sınırı dahil ±1 gün) arar.
    Eşleşen FotMob kaydını (mid, ev_gol, dep_gol dahil) döndürür.
    """
    ymd = r_dt.strftime("%Y%m%d")
    gunler = [ymd]
    if r_dt.hour <= 4:
        gunler.append((r_dt - timedelta(days=1)).strftime("%Y%m%d"))
    elif r_dt.hour >= 20:
        gunler.append((r_dt + timedelta(days=1)).strftime("%Y%m%d"))

    fk, fg = kategori_etiketleri(r_hn, r_an, r_lig)
    h1, a1 = temiz_ad(r_hn), temiz_ad(r_an)
    r_ts   = r_dt.timestamp()
    en_sk, en_fm = 0.0, None

    for g in gunler:
        if g not in gun_cache:
            gun_cache[g] = _fotmob_gun_maclari_cek(g)
        for fm in gun_cache[g]:
            if fm["kadin"] != fk or fm["genc"] != fg:
                continue
            if fm.get("ts") is not None and abs(fm["ts"] - r_ts) > 21600:
                continue
            sh = takim_benzerlik(h1, fm["hn_t"])
            sa = takim_benzerlik(a1, fm["an_t"])
            if min(sh, sa) < 0.55:
                continue
            sk = 0.5 * (sh + sa)
            if fm.get("ts") is not None and abs(fm["ts"] - r_ts) <= 3600:
                sk += 0.03
            if sk > en_sk:
                en_sk, en_fm = sk, fm
    return en_fm if en_sk >= 0.72 else None


def arsiv_sonuclandir(ay_dosyalari, t0=None):
    """
    v13.9 İki Aşamalı + Lig Öncelikli + Süre Bütçeli Sonuçlandırıcı:
      Aşama 1 (0 ek istek): FotMob günlük listesinden TÜM eşleşen maçların MS/ÇS/Gol/KG/Kombo pazarlarını anında kapatır.
      Aşama 2 (Lig Öncelikli Detay): Korner/Kart/İY/2Y/Şut/Faul/Oyuncu kalan maçları
              Tier 0 (Ana Ligler/UEFA) -> Tier 1 (45+ pazar/Oyuncu) -> Tier 2 (Orta) -> Tier 3 (Amatör)
              sırasıyla, süre bütçesi bitene kadar tümünü çözer (kuyruk tıkanması sıfır!).
    """
    t0_ref  = t0 if t0 is not None else time.time()
    now_utc = datetime.now(timezone.utc)
    degisen_aylar = set()
    gun_cache = {}
    toplam_skor_satir  = 0
    toplam_detay_mac   = 0
    toplam_detay_satir = 0
    toplam_eslesen_mac = 0
    butce_doldu = False

    # En yeni aydan eskiye doğru tara (güncel ay her zaman öncelikli)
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

        bek_mask = (
            (~df["sonuc"].isin(["WIN", "LOSE", "VOID"]))
            & df["dt_tmp"].notna()
            & (df["dt_tmp"] <= now_utc - timedelta(hours=2, minutes=30))
            & (df["dt_tmp"] >= now_utc - timedelta(days=SONUC_PENCERE_GUN))
        )
        if not bek_mask.any():
            continue

        df_bek = df.loc[bek_mask]
        # Maç başına toplam pazar, OY varlığı ve deneme bilgisi
        tot_pazar_map = df.groupby("iddaa_id").size().to_dict()
        has_oy_set    = set(df.loc[df["tur"] == "OY", "iddaa_id"].unique())
        min_den_map   = df_bek.groupby("iddaa_id")["detay_deneme"].min().to_dict()

        bek_maclar = df_bek.drop_duplicates("iddaa_id")[["iddaa_id", "hn", "an", "lig", "mac_dt_utc", "dt_tmp"]].copy()
        bek_maclar["pazar_say"] = bek_maclar["iddaa_id"].map(tot_pazar_map).fillna(0).astype(int)
        bek_maclar["has_oy"]    = bek_maclar["iddaa_id"].isin(has_oy_set)
        bek_maclar["tier"]      = [
            lig_oncelik_tier(lg, pz, oy)
            for lg, pz, oy in zip(bek_maclar["lig"], bek_maclar["pazar_say"], bek_maclar["has_oy"])
        ]
        bek_maclar["deneme"] = bek_maclar["iddaa_id"].map(min_den_map).fillna(0).astype(int)

        # ÖNCE tüm bekleyen maçları RAM'de FotMob günlük listesiyle eşleştir (0 ek istek!)
        eslesen_fm = {}
        for r in bek_maclar.itertuples(index=False):
            fm = _fotmob_eslestir_mac(r.hn, r.an, r.lig, r.dt_tmp, gun_cache)
            if fm:
                eslesen_fm[r.iddaa_id] = fm

        if not eslesen_fm:
            continue

        toplam_eslesen_mac += len(eslesen_fm)
        ay_degisti = False

        # --- AŞAMA 1: BEDAVA ANLIK SKOR KAPATMA (MS / ÇS / Gol / Ev-Dep Gol / KG / Kombo) ---
        skor_map = {
            iid: {"ev_gol": fm["ev_gol"], "dep_gol": fm["dep_gol"]}
            for iid, fm in eslesen_fm.items()
            if fm.get("ev_gol") is not None and fm.get("dep_gol") is not None
        }
        if skor_map:
            cand_idx = df.index[bek_mask & df["iddaa_id"].isin(skor_map.keys()) & (df["tur"] == "MAC")]
            for idx in cand_idx:
                iid = df.at[idx, "iddaa_id"]
                snc, g_txt = secim_sonuclandir("MAC", df.at[idx, "secim"], skor_map[iid])
                if snc in ("WIN", "LOSE", "VOID"):
                    df.at[idx, "sonuc"] = snc
                    df.at[idx, "gerceklesen"] = g_txt
                    toplam_skor_satir += 1
                    ay_degisti = True

        # --- AŞAMA 2: LİG ÖNCELİKLİ DETAY ÇEKİMİ (Korner / Kart / İY / 2Y / Şut / Faul / Oyuncu) ---
        # Aşama 1 sonrası hâlâ açık pazarı kalan ve FotMob'da eşleşmiş maçları sırala
        kalan_bek_mask = (
            (~df["sonuc"].isin(["WIN", "LOSE", "VOID"]))
            & df["iddaa_id"].isin(eslesen_fm.keys())
            & (df["detay_deneme"] < 2)
        )
        kalan_iids = set(df.loc[kalan_bek_mask, "iddaa_id"].unique())
        kuyruk = bek_maclar[bek_maclar["iddaa_id"].isin(kalan_iids)].copy()
        kuyruk["dt_ts"] = kuyruk["dt_tmp"].astype("int64") // 10**9
        # Kesin öncelik sırası: 1) Lig Tier (0->3)  2) Yeni deneme (0->1)  3) Pazar sayısı (çok->az)  4) Tarih (yeni->eski)
        kuyruk = kuyruk.sort_values(
            ["tier", "deneme", "pazar_say", "dt_ts"],
            ascending=[True, True, False, False],
        )
        if MAX_SONUC_MAC > 0:
            kuyruk = kuyruk.head(MAX_SONUC_MAC)

        detay_liste = [(r.iddaa_id, eslesen_fm[r.iddaa_id]["mid"]) for r in kuyruk.itertuples(index=False)]

        # 25'li nazik paketler halinde paralel çek; her pakette süre tavanını kontrol et
        paket_boy = 25
        for p_bas in range(0, len(detay_liste), paket_boy):
            if (time.time() - t0_ref) > (MAX_CALISMA_SN - 75.0):
                butce_doldu = True
                print(f"⏱️ Sonuçlandırma süre bütçesi tavanına yaklaştı ({time.time()-t0_ref:.0f} sn) — kalan maçlar sonraki turda devam edecek.")
                break

            paket = detay_liste[p_bas:p_bas + paket_boy]
            detay_map = {}
            with ThreadPoolExecutor(max_workers=8) as ex:
                fmap = {ex.submit(_fotmob_mac_detay_cek, mid): iid for iid, mid in paket}
                for fut in as_completed(fmap):
                    rec = fut.result()
                    if rec:
                        detay_map[fmap[fut]] = rec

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
                        # Detay geldi ama bu pazarın verisi FotMob'da yok -> deneme sayacını artır
                        df.at[idx, "detay_deneme"] = int(df.at[idx, "detay_deneme"]) + 1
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

    top_satir = toplam_skor_satir + toplam_detay_satir
    if top_satir > 0:
        print(
            f"🏁 Sonuçlandırma tamamlandı -> Eşleşen: {toplam_eslesen_mac} maç | "
            f"Hızlı Skor: {toplam_skor_satir:,} pazar | Detay ({toplam_detay_mac} maç): {toplam_detay_satir:,} pazar | "
            f"Toplam: {top_satir:,} pazar kapatıldı"
        )
    else:
        print(f"ℹ️ Sonuçlandırılacak yeni bitmiş maç eşleşmedi (FotMob eşleşme: {toplam_eslesen_mac}).")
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

    cfg_raw = get_json("https://sportsbookv2.iddaa.com/sportsbook/get_market_config")
    ev_raw  = get_json("https://sportsbookv2.iddaa.com/sportsbook/events", params={"st": 1, "type": 0, "version": 0})
    if not cfg_raw or not ev_raw:
        raise RuntimeError("İddaa API erişilemedi (IP engeli veya geçici kesinti olabilir).")

    market_cfg = {
        k: str(v.get("n") or "").strip()
        for k, v in ((cfg_raw.get("data") or {}).get("m") or {}).items()
        if isinstance(v, dict)
    }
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
        kmb_n = len(kambi_indeks_yukle())
        kmb_bilgi = f" | Kambi({KAMBI_OP}): {kmb_n} maç"
    else:
        kmb_bilgi = ""

    print(f"📡 Bülten: {len(events)} maç | Lig haritası: {len(lig_map)} | Pencere ({MIN_KALA_DK:.0f}..{PENCERE_DK:.0f} dk): {len(hedef)} maç{kmb_bilgi}")

    tum_yeni = []
    if hedef:
        tum_yeni.extend(mac_batch_cek(hedef, market_cfg, lig_map))

        if SNIPER_AKTIF:
            gruplar = {}
            for e, ts_m in hedef:
                if 0 < (ts_m - time.time()) <= SNIPER_MAX_DK * 60.0:
                    gruplar.setdefault(ts_m, []).append((e, ts_m))

            for ts_m in sorted(gruplar.keys()):
                batch = gruplar[ts_m]
                for hedef_sn in SNIPER_HEDEFLER:
                    bekle = (ts_m - hedef_sn) - time.time()
                    # Sert süre koruması: GitHub timeout'a kalmadan mutlaka commit/push'a geç!
                    if (time.time() - t0) + max(0.0, bekle) + 90.0 > MAX_CALISMA_SN:
                        print(f"⏱️ Süre bütçesi tavanına ulaşıldı ({MAX_CALISMA_SN:.0f} sn) — kalan bekleme atlanıyor, kayıt korunacak.")
                        break
                    if bekle > 1.0:
                        print(f"🎯 Sniper bekliyor: {len(batch)} maç (T-{int(hedef_sn)} sn için {bekle:.0f} sn uyku)...")
                        time.sleep(bekle)
                    if time.time() < ts_m - 2:
                        sn_rows = mac_batch_cek(batch, market_cfg, lig_map, sniper_turu=True)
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
            # Aynı (iddaa_id, secim) için en düşük kalan_sn'yi tut; Kambi boş geldiyse önceki turdan miras al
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

    if SONUC_COZ_AKTIF and (time.time() - t0) < (MAX_CALISMA_SN - 45.0):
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
