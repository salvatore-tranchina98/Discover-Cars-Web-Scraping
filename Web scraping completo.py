# ============================
# DiscoverCars Competitor Scraper (API)
# ============================
# Requisiti:
#   pip install requests pandas openpyxl
#
# Output:
#   - offers_raw: tutte le offerte (una riga per offerta)
#   - summary   : aggregazioni min/mean/max/count per (mese, durata, sipp_group)
# ============================

import base64
import json
import random
import time
import urllib.parse
import uuid
from datetime import date, datetime, timedelta, time as dtime

import pandas as pd
import requests
from tqdm import tqdm



# ==========================================================
# CONFIG (MODIFICA QUI)
# ==========================================================

# URL "base" di DiscoverCars (una tua ricerca valida di partenza)
BASE_PAGE_URL = (
    "https://www.discovercars.com/search/a1d5a200-1475-45c8-86d6-c34b7970c21f"
    "?sq=eyJQaWNrdXBMb2NhdGlvbklkIjoxNjI3LCJEcm9wT2ZmTG9jYXRpb25JZCI6MTYyNywiUGlja3VwRGF0ZVRpbWUiOiIyMDI2LTAxLTIwVDExOjAwOjAwIiwiRHJvcE9mZkRhdGVUaW1lIjoiMjAyNi0wMS0yN1QxMTowMDowMCIsIlJlc2lkZW5jZUNvdW50cnkiOiJJVCIsIkRyaXZlckFnZSI6MzUsIkhhc2giOiIifQ%3D%3D&searchVersion=2"
)

DATE_MODE = "range"  
# "range"  -> usa START_DATE / END_DATE
# "custom" -> usa CUSTOM_DATES

# Date specifiche (usate solo se DATE_MODE = "custom")
CUSTOM_DATES = [
    date(2026, 4, 6),
    date(2026, 8, 15)
]


# Intervallo date pickup (esempio: da oggi per 365 giorni)
START_DATE = date.today()
N_DAYS_AHEAD = 2 # 365 = prossimi 365 giorni
END_DATE = START_DATE + timedelta(days=N_DAYS_AHEAD - 1)  # inclusa

# Durate (giorni)
# Esempio “gennaio 1..7”: DURATIONS = list(range(1, 8))
# Esempio “1..30”: DURATIONS = list(range(1, 31))
DURATIONS = [ 7]

# Orari di pickup (puoi metterne 2 o 3 o 10)
PICKUP_TIMES = [
    
    dtime(13, 0)
    
]

# Dropoff time:
# - se vuoi dropoff = pickup: lascia None
# - se vuoi provare orari diversi: metti lista di dtime come per pickup
DROPOFF_TIMES = None  # es. [dtime(8,0), dtime(13,0)] oppure None

# Output excel
OUT_XLSX = "discover_competitor_offers.xlsx"

# Attesa tra richieste (per non stressare)
SLEEP_MIN = 0.8
SLEEP_MAX = 1.8

# Retry su errori di rete/429
MAX_RETRIES = 4
RETRY_BASE_SLEEP = 2.0


# ==========================================================
# Utils: SQ encode/decode
# ==========================================================

def extract_sq_from_url(url: str) -> str:
    parsed = urllib.parse.urlparse(url)
    qs = urllib.parse.parse_qs(parsed.query)
    if "sq" not in qs:
        raise ValueError("URL non contiene parametro 'sq'.")
    return urllib.parse.unquote(qs["sq"][0])

def decode_sq(sq_b64: str) -> dict:
    return json.loads(base64.b64decode(sq_b64).decode("utf-8"))

def encode_sq(d: dict) -> str:
    js = json.dumps(d, separators=(",", ":"))
    b64 = base64.b64encode(js.encode()).decode()
    return urllib.parse.quote(b64)

def build_sq(template: dict, pickup_dt: datetime, dropoff_dt: datetime) -> str:
    data = dict(template)
    data["PickupDateTime"] = pickup_dt.strftime("%Y-%m-%dT%H:%M:%S")
    data["DropOffDateTime"] = dropoff_dt.strftime("%Y-%m-%dT%H:%M:%S")
    return encode_sq(data)


# ==========================================================
# Safe getters
# ==========================================================

def safe_get(d, *keys, default=None):
    cur = d
    for k in keys:
        if isinstance(cur, dict) and k in cur:
            cur = cur[k]
        else:
            return default
    return cur

def first_not_none(*vals):
    for v in vals:
        if v is not None:
            return v
    return None


# ==========================================================
# API call: UUID nuovo ad ogni query (anti-cache)
# ==========================================================

def fetch_search(session: requests.Session, sq: str) -> dict:
    search_id = str(uuid.uuid4())
    url = f"https://www.discovercars.com/api/v2/search/{search_id}?sq={sq}&searchVersion=2"

    headers = {
        "accept": "application/json, text/plain, */*",
        "user-agent": "Mozilla/5.0",
        "referer": f"https://www.discovercars.com/search/{search_id}?sq={sq}&searchVersion=2",
    }

    last_err = None
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            r = session.get(url, headers=headers, timeout=60)
            # gestisci 429 / 5xx con retry
            if r.status_code in (429, 500, 502, 503, 504):
                raise requests.HTTPError(f"HTTP {r.status_code}", response=r)
            r.raise_for_status()
            return r.json()
        except Exception as e:
            last_err = e
            sleep_s = RETRY_BASE_SLEEP * attempt + random.uniform(0.0, 1.0)
            print(f"⚠️ fetch_search errore (tentativo {attempt}/{MAX_RETRIES}): {e} -> sleep {sleep_s:.1f}s")
            time.sleep(sleep_s)

    raise RuntimeError(f"fetch_search fallita dopo {MAX_RETRIES} tentativi: {last_err}")


# ==========================================================
# Generatore date
# ==========================================================

def daterange(d0: date, d1: date):
    cur = d0
    while cur <= d1:
        yield cur
        cur += timedelta(days=1)


# ==========================================================
# Estrazione campi offerta
# ==========================================================

def extract_offer_row(off: dict, pickup_dt: datetime, dropoff_dt: datetime, duration_days: int) -> dict | None:
    # Prezzo
    price_raw = safe_get(off, "price", "raw", default=None)
    price_fmt = safe_get(off, "price", "formatted", default=None)
    if price_raw is None:
        return None

    # Veicolo
    car_name = safe_get(off, "vehicle", "carName", default=None)

    # SIPP (doppia P) - group & code
    sipp_group = first_not_none(
        safe_get(off, "vehicle", "sippGroup", default=None),
        safe_get(off, "sippGroup", default=None),
    )
    sipp_code = first_not_none(
        safe_get(off, "vehicle", "sipp", default=None),
        safe_get(off, "sipp", default=None),
    )

    # Seats
    seats_number = first_not_none(
    safe_get(off, "vehicle", "specifications", "seats", "number", default=None),
    safe_get(off, "vehicle", "specifications", "seatsNumber", default=None),  # fallback se cambiano naming
    safe_get(off, "vehicle", "seats", "number", default=None),                # fallback vecchio
    safe_get(off, "seats", "number", default=None),
    ) 
    seats_label = first_not_none(
    safe_get(off, "vehicle", "specifications", "seats", "label", default=None),
    safe_get(off, "vehicle", "seats", "label", default=None),
    safe_get(off, "seats", "label", default=None),
    )

    # Supplier
    supplier_name = first_not_none(
        safe_get(off, "supplier", "name", default=None),
        safe_get(off, "supplierName", default=None),
    )
    supplier_id = first_not_none(
        safe_get(off, "supplier", "id", default=None),
        safe_get(off, "supplierId", default=None),
    )

    # Flags / badges (zero deposit / zero excess)
    # Alcune risposte li mettono in badges, altre come field top-level.
    zero_deposit = first_not_none(
        safe_get(off, "zero_deposit", default=None),
        safe_get(off, "zeroDeposit", default=None),
        safe_get(off, "badges", "zero_deposit", default=None),
        safe_get(off, "badges", "zeroDeposit", default=None),
    )
    zero_excess = first_not_none(
        safe_get(off, "zero_excess", default=None),
        safe_get(off, "zeroExcess", default=None),
        safe_get(off, "badges", "zero_excess", default=None),
        safe_get(off, "badges", "zeroExcess", default=None),
    )

    # Debit accepted (a volte è boolean, a volte dentro paymentMethods)
    debit_accepted = first_not_none(
    safe_get(off, "pickupPayment", "debit", default=None),
    safe_get(off, "pickup_payment", "debit", default=None),  # fallback se cambia naming
    safe_get(off, "debit", default=None),
    safe_get(off, "paymentMethods", "debit", default=None),
)

    # Payment type label
    payment_type = first_not_none(
        safe_get(off, "paymentType", "label", default=None),
        safe_get(off, "paymentTypeLabel", default=None),
    )

    # Rating score
    rating_score = first_not_none(
        safe_get(off, "rating", "score", default=None),
        safe_get(off, "supplier", "rating", "score", default=None),
    )

    # Deposit type
    deposit_key = safe_get(off, "depositType", "key", default=None)
    deposit_title = safe_get(off, "depositType", "title", default=None)
    deposit_value = safe_get(off, "depositType", "value", default=None)

    row = {
        "pickup_date": pickup_dt.date().isoformat(),
        "dropoff_date": dropoff_dt.date().isoformat(),
        "pickup_time": pickup_dt.strftime("%H:%M"),
        "dropoff_time": dropoff_dt.strftime("%H:%M"),
        "duration_days": duration_days,

        "price_raw": float(price_raw),
        "price_formatted": price_fmt,

        "car_name": car_name,

        "sipp_group": sipp_group,
        "sipp_code": sipp_code,

        "supplier_name": supplier_name,
        "supplier_id": supplier_id,

        "zero_deposit": (bool(zero_deposit) if zero_deposit is not None else None),
        "zero_excess": (bool(zero_excess) if zero_excess is not None else None),
        "debit_accepted": (bool(debit_accepted) if debit_accepted is not None else None),

        "payment_type": payment_type,
        "rating_score": rating_score,

        "seats_number": seats_number,
        "seats_label": seats_label,

        "deposit_key": deposit_key,
        "deposit_title": deposit_title,
        "deposit_value": deposit_value,
    }
    return row


# ==========================================================
# Main
# ==========================================================
def main():
    template = decode_sq(extract_sq_from_url(BASE_PAGE_URL))

    s = requests.Session()
    s.cookies.set("currency", "EUR")
    s.cookies.set("language", "en")

    all_rows = []

    # ---- DATE SELECTION ----
    if DATE_MODE == "range":
        pickup_dates = list(daterange(START_DATE, END_DATE))
    elif DATE_MODE == "custom":
        pickup_dates = list(CUSTOM_DATES)
    else:
        raise ValueError("DATE_MODE non valido")

    print("DEBUG pickup_dates:", pickup_dates)

    # ---- TIME PAIRS ----
    if DROPOFF_TIMES is None:
        time_pairs = [(t, t) for t in PICKUP_TIMES]
    else:
        time_pairs = [(p, d) for p in PICKUP_TIMES for d in DROPOFF_TIMES]
        
    # --- TOTAL QUERIES (barra avanzamento) ---
    n_dates = len(pickup_dates)
    n_durations = len(DURATIONS)
    
    if DROPOFF_TIMES is None:
        n_time_pairs = len(PICKUP_TIMES)
    else:
        n_time_pairs = len(PICKUP_TIMES) * len(DROPOFF_TIMES)
    
    TOTAL_QUERIES = n_dates * n_durations * n_time_pairs
    print("🔢 Query totali previste:", TOTAL_QUERIES)
    total_queries = 0
    start_time = time.time()

    with tqdm(total=TOTAL_QUERIES, desc="🔄 Scraping Discover", unit="query") as pbar:
        for d in pickup_dates:
            for dur in DURATIONS:
                for (pickup_t, dropoff_t) in time_pairs:
    
                    pickup_dt = datetime.combine(d, pickup_t)
                    dropoff_dt = datetime.combine(d, dropoff_t) + timedelta(days=dur)
    
                    sq = build_sq(template, pickup_dt, dropoff_dt)
    
                    total_queries += 1
                    print(
                        f"\n>>> Query {total_queries}: "
                        f"{pickup_dt} -> {dropoff_dt} (durata {dur})"
                    )
    
                    payload = fetch_search(s, sq)
                    pbar.update(1)
                    offers = safe_get(payload, "data", "offers", default=[])
    
                    if not offers:
                        print("⚠️ Nessuna offerta")
                        continue
    
                    for off in offers:
                        row = extract_offer_row(off, pickup_dt, dropoff_dt, dur)
                        if row:
                            all_rows.append(row)
    
                    time.sleep(random.uniform(SLEEP_MIN, SLEEP_MAX))
    
        if not all_rows:
            print("\n❌ Nessun dato raccolto.")
            return
    
        full = pd.DataFrame(all_rows)
        full["month"] = pd.to_datetime(full["pickup_date"]).dt.to_period("M").astype(str)
    
        summary = (
            full.groupby(["month", "duration_days", "sipp_group"])["price_raw"]
            .agg(["min", "mean", "max", "count"])
            .reset_index()
        )
    
        with pd.ExcelWriter(OUT_XLSX, engine="openpyxl") as w:
            full.to_excel(w, index=False, sheet_name="offers_raw")
            summary.to_excel(w, index=False, sheet_name="summary")
            
    
        elapsed = time.time() - start_time 
        print("\n⏱️ Tempo totale:") 
        print(f"   {int(elapsed // 60)} min {int(elapsed % 60)} sec")
        print(f"\n✅ Excel salvato: {OUT_XLSX}")
    
    
        print(f"Righe offers_raw: {len(full)} | Righe summary: {len(summary)}")


if __name__ == "__main__":
    main()
