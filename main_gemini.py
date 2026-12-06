from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import StreamingResponse
from openpyxl.styles import PatternFill
from collections import Counter
import pandas as pd, httpx, json, io, os, asyncio, re, time, statistics, html, zipfile, hashlib
from dotenv import load_dotenv

load_dotenv()  # reads GEMINI_API_KEY and other settings from the .env file

# ---------------- settings (change with environment variables) ----------------
API_KEY = os.getenv("GEMINI_API_KEY", "")
MODEL = os.getenv("MODEL", "gemini-3.5-flash-lite")
BASE = "https://generativelanguage.googleapis.com/v1beta"
PARALLEL = int(os.getenv("PARALLEL", "5"))        # requests running at the same time
RPM = int(os.getenv("RPM", "10"))                 # max requests per minute your key allows (0 = no limit)
# AI tasks that are switched on. Others are never sent to Gemini.
ALL_TASKS = ["translate", "stuffing", "vague", "shorten", "claims", "differentiate", "write_desc", "fill", "conflicts"]
ENABLED = [t.strip() for t in os.getenv("TASKS", "write_desc,fill,shorten,vague").split(",") if t.strip() in ALL_TASKS]
MAX_REQUESTS = int(os.getenv("MAX_REQUESTS", "0"))  # hard limit on calls to Gemini, retries included (0 = no limit)
MAX_AI_ROWS = int(os.getenv("MAX_AI_ROWS", "0"))  # stop after this many rows (0 = no limit). Saves free-tier tokens
BATCH_SIZE = int(os.getenv("BATCH_SIZE", "30"))   # rows sent to Gemini in one request
CHECK_CONFLICTS = os.getenv("CHECK_CONFLICTS", "1") == "1"
PRICE_IN = float(os.getenv("PRICE_IN", "0"))   # USD per 1M input tokens (paid price, for the cost estimate)
PRICE_OUT = float(os.getenv("PRICE_OUT", "0")) # USD per 1M output tokens
app = FastAPI()

TITLE_NAMES = ["title", "product title", "name", "product name"]
DESC_NAMES = ["description", "product description", "desc"]
ID_NAMES = ["sku", "id", "product id", "item id", "mpn"]
ATTR_NAMES = ["category", "material", "color", "size", "gender"]

# =====================================================================
# STAGE 1: simple rules (no AI). Run on every row of the file.
# =====================================================================
JUNK = re.compile(r"[\u200b-\u200f\u2028-\u202f\ufeff\x00-\x08\x0b-\x1f\x7f]")
SYMBOLS = re.compile(r"[\u2122\u00ae\u00a9\u2022\u203c\u2600-\u27bf\u2b50\u25a0-\u25ff\ufe0f\U0001f000-\U0001faff]")
TAGS = re.compile(r"<[^>]+>")
PROMO = re.compile(
    r"\b(?:free (?:shipping|delivery)|fast shipping|(?:hot|big|mega) sale|best ?seller|new arrival|"
    r"limited(?: time)? offer|buy now|order now|click here|(?:lowest|best) price|\d{1,3} ?% ?off)\b"
    r"|\bsale\b!*", re.I)
DUP_WORD = re.compile(r"\b([A-Za-z]{2,})(\s+\1\b)+", re.I)
PLACEHOLDER = {"n/a", "na", "none", "null", "nan", "-", "--", "unknown", "tbd", "not specified", "unspecified", "?"}
GENDER = {"m": "Men", "male": "Men", "men": "Men", "mens": "Men", "man": "Men", "men's": "Men",
          "boy": "Kids", "boys": "Kids", "girl": "Kids", "girls": "Kids", "kid": "Kids", "kids": "Kids",
          "child": "Kids", "children": "Kids",
          "f": "Women", "female": "Women", "women": "Women", "womens": "Women", "woman": "Women",
          "women's": "Women", "ladies": "Women", "unisex": "Unisex", "all": "Unisex", "u": "Unisex"}
SIZES = re.compile(r"^(xxs|xs|s|m|l|xl|xxl|xxxl)$", re.I)

def clean_text(s, promo=True, caps_brand=None, is_title=True):
    """Fix simple problems in a title or description. Returns (text, list of what was fixed)."""
    notes, t = [], s
    if html.unescape(t) != t:
        t = html.unescape(t); notes.append("html entities fixed")
    if TAGS.search(t):
        t = TAGS.sub(" ", t); notes.append("html tags removed")
    t = JUNK.sub("", t)
    if SYMBOLS.search(t):
        t = SYMBOLS.sub(" ", t); notes.append("symbols removed")
    if promo and PROMO.search(t):
        t = PROMO.sub(" ", t); notes.append("promo text removed")
    t2 = re.sub(r"([!?.,])\1+", r"\1", t)
    if t2 != t:
        t = t2; notes.append("repeated punctuation fixed")
    t = re.sub(r"\s+([,.;:!?])", r"\1", t)
    t = re.sub(r"\s+", " ", t).strip(" -|,/;:")
    if t != s.strip() and not notes:
        notes.append("spaces fixed")
    if is_title and DUP_WORD.search(t):
        t = DUP_WORD.sub(r"\1", t); notes.append("repeated word removed")
    letters = [c for c in t if c.isalpha()]
    if len(letters) >= 8 and sum(c.isupper() for c in letters) / len(letters) > 0.8:
        if is_title:
            keep = {w.lower(): w for w in (caps_brand or "").split()}
            out = []
            for w in t.split(" "):
                if w.lower() in keep:
                    out.append(keep[w.lower()])
                elif any(ch.isdigit() for ch in w) and len(w) <= 5:
                    out.append(w.upper())
                else:
                    out.append(w.capitalize())
            t = " ".join(out)
        else:
            t = re.sub(r"(^|[.!?]\s+)([a-z])", lambda m: m.group(1) + m.group(2).upper(), t.lower())
        notes.append("ALL CAPS fixed")
    return t, notes

def clean_attr(name, v):
    v = re.sub(r"\s+", " ", v).strip()
    if v.lower() in PLACEHOLDER:
        return ""
    if name == "gender":
        return GENDER.get(v.lower(), v)
    if name == "size" and SIZES.match(v):
        return v.upper()
    if name in ("category", "color", "material") and (v.islower() or v.isupper()):
        return v.title()
    return v

def clean_cell(v):
    return "" if pd.isna(v) else str(v).strip()

def rules_stage(df, tc, dc, id_col, brand_col, attr_cols):
    """Stage 1. One dict per row with the original and the rule-cleaned values."""
    ids = [clean_cell(v) for v in df[id_col]] if id_col else []
    id_count = Counter(i for i in ids if i)
    rows = []
    for n, (_, r) in enumerate(df.iterrows()):
        brand = clean_cell(r[brand_col]) if brand_col else ""
        t0, d0 = clean_cell(r[tc]), clean_cell(r[dc])
        t, tn = clean_text(t0, True, brand, True)
        d, dn = clean_text(d0, True, None, False)
        a0 = {a: clean_cell(r[c]) for a, c in attr_cols.items()}
        a = {k: clean_attr(k, v) for k, v in a0.items()}
        an = [k for k in a if a[k] != a0[k]]
        flags = []
        if ids and ids[n] and id_count[ids[n]] > 1:
            flags.append("duplicate id")
        if not t:
            flags.append("missing title")
        rows.append({"id": ids[n] if ids else "", "brand": brand, "title0": t0, "desc0": d0, "title": t, "desc": d,
                     "attrs0": a0, "attrs": a, "t_notes": tn, "d_notes": dn, "a_notes": an, "flags": flags})
    return rows

# =====================================================================
# STAGE 2: which rows need AI, and what to ask. Only these go to Gemini.
# =====================================================================
NON_EN = re.compile(r"[À-ÖØ-öø-ÿ]")
STOP = {"de", "en", "el", "la", "los", "las", "und", "für", "mit", "et", "du", "des",
        "le", "les", "una", "con", "para", "der", "die", "das", "pour", "avec"}
CLAIMS = re.compile(
    r"\b(?:cures?|cured|heals?|guarantee[ds]?|clinically proven|doctors? recommend\w*|"
    r"miracle|burns? fat|lose \d+ ?kg|number one|better than (?:all |any )?other\w*)\b"
    r"|world.{0,2}s best|best\b.{0,25}\bin the world", re.I)
TITLE_TASKS = {"translate", "stuffing", "vague", "shorten", "claims"}
DESC_TASKS = {"translate", "stuffing", "claims", "differentiate", "write_desc"}

RULES = {
    "translate": "The text is not English: translate the title and description to English. Keep brand names, numbers and units.",
    "stuffing": "The title is keyword-stuffed: rewrite it as a natural product title (brand, product type, key attributes) with no repeated words. Rewrite the description the same way if it repeats keywords.",
    "vague": "The title is too vague: expand it using only the brand, product type and attributes given.",
    "shorten": "The title is over 150 characters: shorten it to under 150. Keep brand, product type, material, color, size and gender.",
    "claims": "Remove medical, guarantee, superlative and unverifiable claims from the title and description. Keep only product facts.",
    "differentiate": "The description is the same as other products: rewrite it so it is specific to this product, using only its title and attributes (for example color and size).",
    "write_desc": "The description is missing or too short: write 1 to 2 plain sentences using only facts from the title and attributes.",
    "fill": "Fill the blank fields in the product's fill list. For category pick one short standard product category (for example Rings, Shoes, Electronics). For other fields fill one only if the title or description states it, otherwise return an empty string. Gender must be Men, Women, Kids or Unisex.",
    "conflicts": "Compare the title and description with the attribute fields. If anything contradicts (different metal, color, size, gender or material, or a category that does not fit the product), do not fix it. Describe each conflict briefly in `conflicts`.",
}
SYSTEM = ("You are a product feed editor. You get a JSON list of products. For each product do only the tasks "
          "listed in its `tasks` field. Never invent facts. Keep brand names, numbers and units unchanged. "
          "If no task applies to the title or description, return it exactly as given. Return a JSON list with "
          "one object per product with the same id: title, description"
          + (", conflicts (empty string if none)" if "conflicts" in ENABLED else "")
          + " and each attribute named in `fill` (leave other attributes as empty strings).\n\nTask rules:\n"
          + "\n".join(f"- {k}: {v}" for k, v in RULES.items() if k in ENABLED))

def words(s):
    return re.findall(r"[a-z]+", s.lower())

COLORS = {"black", "white", "red", "blue", "green", "yellow", "pink", "purple", "orange", "brown", "grey", "gray",
          "beige", "navy", "silver", "gold", "rose gold", "cream", "maroon", "teal"}
MATERIALS = {"cotton", "leather", "silk", "wool", "polyester", "denim", "linen", "plastic", "steel", "stainless steel",
             "sterling silver", "gold", "silver", "platinum", "titanium", "wood", "glass", "ceramic", "rubber"}
MEN, WOMEN = {"men", "mens", "man", "male"}, {"women", "womens", "woman", "ladies", "female"}

def found(text, vocab):
    t = " " + " ".join(words(text)) + " "
    return {v for v in vocab if f" {v} " in t}

def suspect_conflict(title, desc, attrs):
    """Cheap rule: the text names a color, material or gender that is not the one in the attribute field.
    Only these rows are sent to the AI to confirm the conflict."""
    text = f"{title} {desc}"
    for name, vocab in (("color", COLORS), ("material", MATERIALS)):
        v = attrs.get(name, "").lower()
        names = found(text, vocab)
        if v and names and not any(n in v or v in n for n in names):
            return True
    g = attrs.get("gender", "")
    w = set(words(text))
    if g == "Men" and w & WOMEN and not w & MEN:
        return True
    if g == "Women" and w & MEN and not w & WOMEN:
        return True
    return False

def decide_tasks(title, desc, attrs, desc_counts):
    text = f"{title} {desc}"
    tasks = []
    if NON_EN.search(text) or len(STOP & set(words(text))) >= 2:
        tasks.append("translate")
    if any(c >= 3 for c in Counter(w for w in words(title) if len(w) > 2).values()):
        tasks.append("stuffing")
    if title and len(title.split()) <= 2:
        tasks.append("vague")
    if len(title) > 150:
        tasks.append("shorten")
    if CLAIMS.search(text):
        tasks.append("claims")
    d = desc.strip().lower()
    if len(desc.split()) < 4:
        tasks.append("write_desc")
    elif d and desc_counts[d] > 1:
        tasks.append("differentiate")
    if any(not v for v in attrs.values()):
        tasks.append("fill")
    if CHECK_CONFLICTS and suspect_conflict(title, desc, attrs):
        tasks.append("conflicts")
    return [t for t in tasks if t in ENABLED]

# ---------------- talking to Gemini ----------------
def build_schema(attr_names):
    s = {"type": "STRING"}
    props = {"id": {"type": "INTEGER"}, "title": s, "description": s}
    if "conflicts" in ENABLED:
        props["conflicts"] = s
    for a in attr_names:
        props[a] = s
    return {"type": "ARRAY", "items": {"type": "OBJECT", "properties": props,
                                       "required": [k for k in ("id", "title", "description", "conflicts") if k in props]}}

class Limiter:
    """Keeps us under the requests-per-minute limit of the API key."""
    def __init__(self, rpm):
        self.gap = 60 / rpm if rpm else 0
        self.next = 0.0
        self.lock = asyncio.Lock()
    async def wait(self):
        if not self.gap:
            return
        async with self.lock:
            now = time.monotonic()
            pause = max(0.0, self.next - now)
            self.next = max(now, self.next) + self.gap
        if pause:
            await asyncio.sleep(pause)

async def ask(client, limiter, items, attr_names, stats):
    """One request to Gemini for a list of rows. Returns {id: output}. Empty dict = failed."""
    body = {"systemInstruction": {"parts": [{"text": SYSTEM}]},
            "contents": [{"role": "user", "parts": [{"text": json.dumps(items, ensure_ascii=False)}]}],
            "generationConfig": {"temperature": 0.1, "responseMimeType": "application/json",
                                 "responseSchema": build_schema(attr_names),
                                 "maxOutputTokens": min(32768, 400 * len(items) + 500)}}
    for attempt in range(4):
        if MAX_REQUESTS and stats["started"] >= MAX_REQUESTS:   # no more calls allowed: no retry, no second try
            stats["last_error"] = stats["last_error"] or f"MAX_REQUESTS={MAX_REQUESTS} reached"
            return {}
        await limiter.wait()
        stats["started"] += 1
        t0 = time.perf_counter()
        try:
            r = await client.post(f"{BASE}/models/{MODEL}:generateContent",
                                  headers={"x-goog-api-key": API_KEY}, json=body)
            secs = time.perf_counter() - t0
            stats["requests"] += 1
            if r.status_code in (429, 500, 503):      # busy or limit reached: wait and try again
                stats["retries"] += 1
                stats["last_error"] = f"HTTP {r.status_code} {r.text[:150]}"
                if MAX_REQUESTS and stats["started"] >= MAX_REQUESTS:
                    return {}
                await asyncio.sleep(min(60, float(r.headers.get("retry-after") or 0) or 5 * 2 ** attempt))
                continue
            if r.status_code in (400, 401, 403, 404):  # wrong key, model name or request: do not retry
                stats["last_error"] = f"HTTP {r.status_code} {r.text[:200]}"
                return {}
            data = r.json()
            arr = json.loads(data["candidates"][0]["content"]["parts"][0]["text"])
            use = data.get("usageMetadata", {})
            stats["in_tokens"] += use.get("promptTokenCount", 0)
            stats["out_tokens"] += use.get("candidatesTokenCount", 0) + use.get("thoughtsTokenCount", 0)
            stats["req_seconds"].append(secs)
            outs = {}
            for o in arr:
                if isinstance(o, dict) and isinstance(o.get("id"), int):
                    o["_seconds"] = secs / len(items)
                    outs[o["id"]] = o
            return outs
        except Exception as e:
            stats["last_error"] = str(e)[:200]
            if MAX_REQUESTS and stats["started"] >= MAX_REQUESTS:
                return {}
            await asyncio.sleep(2 * (attempt + 1))
    return {}

async def run_batch(client, sem, limiter, items, attr_names, stats):
    async with sem:
        outs = await ask(client, limiter, items, attr_names, stats)
        if len(items) > 1 and outs:  # some rows missing from a good answer: ask again once (not after a failed request)
            missing = [i for i in items if i["id"] not in outs]
            if missing:
                outs.update(await ask(client, limiter, missing, attr_names, stats))
    stats["batches_done"] = stats.get("batches_done", 0) + 1
    print(f"  batch {stats['batches_done']} of {stats.get('batches_total', '?')} done "
          f"({len(outs)}/{len(items)} rows answered)", flush=True)
    return outs

# ---------------- check one answer ----------------
nums = lambda s: set(re.findall(r"\d+(?:\.\d+)?", s))
GENDERS = {"Men", "Women", "Kids", "Unisex"}

def check_output(row, tasks, fill, out):
    """Keep only changes a listed rule allows, then run safety checks."""
    title, desc, brand, attrs = row["title"], row["desc"], row["brand"], row["attrs"]
    new_t = str(out.get("title", title)).strip()
    new_d = str(out.get("description", desc)).strip()
    reasons = []
    if not (set(tasks) & TITLE_TASKS):
        new_t = title
    if not (set(tasks) & DESC_TASKS):
        new_d = desc
    if title and not new_t:
        new_t = title; reasons.append("empty title returned")
    filled = {k: str(out.get(k, "")).strip() for k in fill if str(out.get(k, "")).strip()}
    if filled.get("gender") not in (None, *GENDERS):
        del filled["gender"]
    conflicts = str(out.get("conflicts", "")).strip() if "conflicts" in tasks else ""
    if conflicts.lower() in ("none", "no", "n/a", "no conflicts", "no conflict"):
        conflicts = ""
    src = f"{title} {desc} {brand} {' '.join(attrs.values())}"
    if nums(new_t + " " + new_d) - nums(src):
        reasons.append("new number added")
    if not (set(tasks) & {"shorten", "claims", "stuffing"}) and nums(title) - nums(new_t):
        reasons.append("number removed from title")
    if len(new_t) > 150:
        reasons.append("title still over 150 characters")
    if "write_desc" in tasks and not new_d:
        reasons.append("description not written")
    if conflicts:
        reasons.append("conflict found")
    return {"title": new_t, "desc": new_d, "filled": filled, "conflicts": conflicts,
            "status": "check: " + "; ".join(reasons) if reasons else "ok"}

# ---------------- send the listed rows to Gemini ----------------
async def send_rows(rows, attr_names, client):
    """rows = only the rows that need AI (each already has tasks and fill). Sends them in batches."""
    stats = {"requests": 0, "started": 0, "retries": 0, "in_tokens": 0, "out_tokens": 0, "req_seconds": [], "last_error": ""}
    jobs = {}  # identical rows are sent only once
    for i, r in enumerate(rows):
        r["ai_seconds"], r["status"], r["filled"], r["conflicts"] = 0.0, "", {}, ""
        key = (r["title"], r["desc"], r["brand"], tuple(r["attrs"].items()), tuple(r["tasks"]))
        jobs.setdefault(key, []).append(i)
    keys = list(jobs)
    stats["batches_total"] = -(-len(keys) // max(1, max(BATCH_SIZE, MAX_AI_ROWS) if MAX_AI_ROWS else BATCH_SIZE))
    print(f"Sending {len(keys)} rows in {stats['batches_total']} requests "
          f"({max(BATCH_SIZE, MAX_AI_ROWS) if MAX_AI_ROWS else BATCH_SIZE} rows each, {PARALLEL} at the same time, max {RPM} per minute)", flush=True)
    sem, limiter = asyncio.Semaphore(PARALLEL), Limiter(RPM)
    t_start = time.perf_counter()
    batches = []
    size = max(BATCH_SIZE, MAX_AI_ROWS) if MAX_AI_ROWS else BATCH_SIZE   # a capped run goes in one request
    for s in range(0, len(keys), max(1, size)):
        items = []
        for local, k in enumerate(keys[s:s + size]):
            r = rows[jobs[k][0]]
            items.append({"id": local, "tasks": r["tasks"], "fill": r["fill"], "title": r["title"],
                          "description": r["desc"], "brand": r["brand"],
                          "attributes": {a: v for a, v in r["attrs"].items() if v}})
        batches.append((keys[s:s + size], items))
    results = await asyncio.gather(*[run_batch(client, sem, limiter, items, attr_names, stats)
                                     for _, items in batches])
    wall = time.perf_counter() - t_start
    for (bkeys, _), outs in zip(batches, results):
        for local, k in enumerate(bkeys):
            for i in jobs[k]:
                r = rows[i]
                out = outs.get(local)
                if out is None:
                    r["status"] = "failed"
                    continue
                r["ai_seconds"] = out.get("_seconds", 0.0)
                r.update(check_output(r, r["tasks"], r["fill"], out))
    return stats, wall

def timing_summary(rows, stats, wall, total_rows, rules_fixed, capped=0):
    n = len(rows)
    secs = sorted(stats["req_seconds"])
    cost = stats["in_tokens"] / 1e6 * PRICE_IN + stats["out_tokens"] / 1e6 * PRICE_OUT
    info = [
        ("Model", MODEL),
        ("Rows in file", total_rows),
        ("Rows fixed by simple rules (route 1)", rules_fixed),
        ("Rows sent to the AI", n),
        ("Rows never sent (no AI rule needed)", total_rows - n - capped),
        ("Rows needing AI but not sent (MAX_AI_ROWS limit)", capped),
        ("Rows failed", sum(r["status"] == "failed" for r in rows)),
        ("Requests made to Gemini", stats["requests"]),
        ("Retries (busy or limit reached)", stats["retries"]),
        ("Rows per request (setting)", BATCH_SIZE),
        ("Total AI time (s)", round(wall, 1)),
        ("Average seconds per request", round(sum(secs) / len(secs), 2) if secs else 0),
        ("Slowest request (s)", round(secs[-1], 2) if secs else 0),
        ("AI rows finished per minute", round(n / wall * 60, 1) if wall and n else 0),
        ("Input tokens", stats["in_tokens"]),
        ("Output tokens", stats["out_tokens"]),
        (f"Estimated cost at paid prices (USD, ${PRICE_IN}/${PRICE_OUT} per 1M)", round(cost, 5)),
        ("Estimated cost per 1,000 AI rows (USD)", round(cost / n * 1000, 4) if n else 0),
        ("Last error (empty = none)", stats["last_error"]),
    ]
    return pd.DataFrame(info, columns=["Measure", "Value"])

# =====================================================================
# Files and routes
# =====================================================================
blue = PatternFill("solid", fgColor="DDEBF7")     # changed by simple rules
yellow = PatternFill("solid", fgColor="FFF2CC")   # changed by AI
green = PatternFill("solid", fgColor="E2EFDA")    # blank filled by AI
CHANGE_COLS = ["row", "id", "column", "old_value", "new_value", "changed_by"]
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

def to_xlsx(sheets, marks=()):
    """sheets = {name: dataframe}; marks = [(sheet, excel_row, column_name, fill)]."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        for name, d in sheets.items():
            d.to_excel(w, index=False, sheet_name=name)
        for name, row, col, fill in marks:
            w.sheets[name].cell(row, list(sheets[name].columns).index(col) + 1).fill = fill
        if "Timing" in sheets:
            w.sheets["Timing"].column_dimensions["A"].width = 58
            w.sheets["Timing"].column_dimensions["B"].width = 30
    return buf.getvalue()

def find_col(df, given, options, required=True):
    if given and given in df.columns:
        return given
    for c in df.columns:
        if str(c).strip().lower() in options:
            return c
    if required:
        raise HTTPException(400, f"Column not found. Your columns: {list(df.columns)}")
    return None

def read_table(raw, filename):
    return pd.read_csv(io.BytesIO(raw)) if filename.lower().endswith(".csv") else pd.read_excel(io.BytesIO(raw))

def read_upload(raw, filename, title_col, desc_col):
    df = read_table(raw, filename)
    tc = find_col(df, title_col, TITLE_NAMES)
    dc = find_col(df, desc_col, DESC_NAMES)
    id_col = find_col(df, None, ID_NAMES, False)
    brand_col = find_col(df, None, ["brand"], False)
    attr_cols = {a: c for a in ATTR_NAMES if (c := find_col(df, None, [a], False))}
    return df, tc, dc, id_col, brand_col, attr_cols

def row_hash(id_, title, desc):
    """Short fingerprint. Route 2 uses it to be sure the row is still the same product."""
    return hashlib.md5(f"{id_}|{title}|{desc}".encode()).hexdigest()[:10]

def run_clean(raw, filename, title_col, desc_col):
    """ROUTE 1 logic. Returns (cleaned file bytes, plan dict). Same columns as the original sheet."""
    df, tc, dc, id_col, brand_col, attr_cols = read_upload(raw, filename, title_col, desc_col)
    rows = rules_stage(df, tc, dc, id_col, brand_col, attr_cols)
    desc_counts = Counter(r["desc"].lower() for r in rows if r["desc"])
    out = df.copy()
    for c in [tc, dc, *attr_cols.values()]:
        out[c] = out[c].astype(object)
    loc = {c: out.columns.get_loc(c) for c in out.columns}
    changes, plan, fixed = [], [], 0
    for i, r in enumerate(rows):
        row = i + 2
        edits = [(tc, r["title0"], r["title"]), (dc, r["desc0"], r["desc"])]
        edits += [(attr_cols[a], r["attrs0"][a], r["attrs"][a]) for a in attr_cols]
        did = False
        for col, old, new in edits:
            if old != new:
                out.iat[i, loc[col]] = new
                changes.append({"row": row, "id": r["id"], "column": col, "old_value": old,
                                "new_value": new, "changed_by": "rules"})
                did = True
        fixed += did
        if r["title"] or r["desc"]:
            tasks = decide_tasks(r["title"], r["desc"], r["attrs"], desc_counts)
            if tasks:
                plan.append({"row": row, "id": r["id"], "tasks": tasks, "hash": row_hash(r["id"], r["title"], r["desc"])})
    manifest = {"source_file": filename, "rows_total": len(rows), "rows_fixed_by_rules": fixed,
                "columns": {"title": tc, "description": dc, "id": id_col, "brand": brand_col, "attributes": attr_cols},
                "rows": plan}
    marks = [("Feed", c["row"], c["column"], blue) for c in changes]
    return to_xlsx({"Feed": out, "Changes": pd.DataFrame(changes, columns=CHANGE_COLS)}, marks), manifest

async def run_ai(raw, manifest, client):
    """ROUTE 2 logic. Goes straight to the listed rows. Never looks at the other rows."""
    xl = pd.ExcelFile(io.BytesIO(raw))
    df = xl.parse(xl.sheet_names[0])
    old_changes = xl.parse("Changes") if "Changes" in xl.sheet_names else pd.DataFrame(columns=CHANGE_COLS)
    cols = manifest["columns"]
    tc, dc, idc, bc, attr_cols = cols["title"], cols["description"], cols["id"], cols["brand"], cols["attributes"]
    rows, review = [], []
    todo = manifest["rows"][:MAX_AI_ROWS] if MAX_AI_ROWS else manifest["rows"]
    capped = len(manifest["rows"]) - len(todo)
    if capped:
        print(f"MAX_AI_ROWS={MAX_AI_ROWS}: only the first {len(todo)} rows go to the AI, {capped} are left as they are.", flush=True)
    for e in todo:
        i = e["row"] - 2
        if i < 0 or i >= len(df):
            review.append({"row": e["row"], "id": e["id"], "status": "skipped: row not found", "conflicts": ""})
            continue
        r = df.iloc[i]
        title, desc = clean_cell(r[tc]), clean_cell(r[dc])
        id_ = clean_cell(r[idc]) if idc else ""
        if row_hash(id_, title, desc) != e["hash"]:
            review.append({"row": e["row"], "id": e["id"], "status": "skipped: row changed since route 1", "conflicts": ""})
            continue
        attrs = {a: clean_cell(r[c]) for a, c in attr_cols.items()}
        rows.append({"row": e["row"], "i": i, "id": id_, "brand": clean_cell(r[bc]) if bc else "",
                     "title": title, "desc": desc, "attrs": attrs, "tasks": e["tasks"],
                     "fill": [k for k, v in attrs.items() if not v], "title_in": title, "desc_in": desc})
    stats, wall = await send_rows(rows, list(attr_cols), client)

    out = df.copy()
    for c in [tc, dc, *attr_cols.values()]:
        out[c] = out[c].astype(object)
    loc = {c: out.columns.get_loc(c) for c in out.columns}
    changes, marks = [], []
    def put(r, col, old, new, by, fill):
        out.iat[r["i"], loc[col]] = new
        changes.append({"row": r["row"], "id": r["id"], "column": col, "old_value": old, "new_value": new, "changed_by": by})
        marks.append(("Feed", r["row"], col, fill))
    for r in rows:
        if r["status"] != "failed":
            if r["title"] != r["title_in"]: put(r, tc, r["title_in"], r["title"], "ai", yellow)
            if r["desc"] != r["desc_in"]: put(r, dc, r["desc_in"], r["desc"], "ai", yellow)
            for a, v in r["filled"].items(): put(r, attr_cols[a], "", v, "ai (filled blank)", green)
        if r["status"] != "ok":
            review.append({"row": r["row"], "id": r["id"], "status": r["status"], "conflicts": r["conflicts"]})
        elif r["conflicts"]:
            review.append({"row": r["row"], "id": r["id"], "status": r["status"], "conflicts": r["conflicts"]})
    for _, c in old_changes.iterrows():  # keep the blue marks from route 1
        marks.append(("Feed", int(c["row"]), c["column"], blue))
    all_changes = pd.concat([old_changes, pd.DataFrame(changes, columns=CHANGE_COLS)], ignore_index=True)
    timing = timing_summary(rows, stats, wall, manifest["rows_total"], manifest["rows_fixed_by_rules"], capped)
    sheets = {"Feed": out, "Changes": all_changes,
              "AI_review": pd.DataFrame(review, columns=["row", "id", "status", "conflicts"]), "Timing": timing}
    return to_xlsx(sheets, marks), timing

# ---------------- ROUTE 1: simple rules and python processing, no AI ----------------
@app.post("/clean-file")
async def clean_file(file: UploadFile = File(...), title_col: str = Form(None), desc_col: str = Form(None)):
    """Upload your original sheet. Returns a zip with 2 NEW files: the cleaned sheet and the list of rows that need AI."""
    cleaned, manifest = run_clean(await file.read(), file.filename, title_col, desc_col)
    base = os.path.splitext(file.filename)[0]
    z = io.BytesIO()
    with zipfile.ZipFile(z, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(f"cleaned_{base}.xlsx", cleaned)
        zf.writestr(f"ai_rows_{base}.json", json.dumps(manifest, indent=1, ensure_ascii=False))
    z.seek(0)
    return StreamingResponse(z, media_type="application/zip",
                             headers={"Content-Disposition": f'attachment; filename="step1_{base}.zip"'})

# ---------------- ROUTE 2: Gemini, only on the rows listed by route 1 ----------------
@app.post("/ai-fix-file")
async def ai_fix_file(cleaned_file: UploadFile = File(...), ai_rows_file: UploadFile = File(...)):
    """Upload both files from route 1. Returns a NEW file: corrected_<name>.xlsx"""
    if not API_KEY:
        raise HTTPException(500, "Set the GEMINI_API_KEY environment variable first.")
    manifest = json.loads(await ai_rows_file.read())
    async with httpx.AsyncClient(timeout=300) as client:
        data, timing = await run_ai(await cleaned_file.read(), manifest, client)
    print(timing.to_string(index=False))
    base = os.path.splitext(manifest["source_file"])[0]
    return StreamingResponse(io.BytesIO(data), media_type=XLSX,
                             headers={"Content-Disposition": f'attachment; filename="corrected_{base}.xlsx"'})