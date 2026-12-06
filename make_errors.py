"""
Makes a COPY of your product CSV and adds errors on purpose, so you can test your rules and the AI.
Your original file is never changed.

Outputs (next to the original file):
  <name>_with_errors.csv   the copy with the errors added
  <name>_error_log.csv     every change made: row, column, type (nlp or ai), original value, new value

Run:  python make_errors.py
Or:   python make_errors.py "C:\\path\\to\\file.csv" 5      (second number = rows per error type)
"""
import pandas as pd, random, sys, os, re

INPUT = r"C:\Users\Nizam\Desktop\Feed_api\products_2026-12-01_17-11-04.csv"
PER_TYPE = 4      # how many rows get each kind of error
SEED = 42         # same seed = same errors every run

if len(sys.argv) > 1:
    INPUT = sys.argv[1]
if len(sys.argv) > 2:
    PER_TYPE = int(sys.argv[2])
random.seed(SEED)

# ---------- read the file exactly as it is (everything as text, blanks stay blank) ----------
df = None
for enc in ("utf-8-sig", "cp1252", "latin-1"):
    try:
        df = pd.read_csv(INPUT, dtype=str, keep_default_na=False, encoding=enc)
        break
    except UnicodeDecodeError:
        continue
if df is None:
    sys.exit("Could not read the file.")

# ---------- find the columns ----------
def pick(names, loose=False):
    low = {str(c).strip().lower(): c for c in df.columns}
    for n in names:
        if n in low:
            return low[n]
    if loose:  # e.g. "Color (product.metafields...)" starts with "color"
        for c in df.columns:
            if any(str(c).strip().lower().startswith(n) for n in names):
                return c
    return None

TITLE = pick(["title", "product title", "name", "product name"])
DESC = pick(["description", "product description", "desc", "body (html)", "body_html", "body html"])
CATEGORY = pick(["category", "product category", "product type", "type"], True)
COLOR = pick(["color", "colour"], True)
MATERIAL = pick(["material"], True)
GENDER = pick(["gender", "target gender"], True)
ATTRS = [c for c in (CATEGORY, COLOR, MATERIAL, GENDER) if c]
if not TITLE:
    sys.exit(f"No title column found. Your columns: {list(df.columns)}")
print("Columns used -> title:", TITLE, "| description:", DESC, "| attributes:", ATTRS)

# ---------- helpers ----------
log = []
used = set()
# rows that have a title (in Shopify-style files, variant rows have an empty title, so they are skipped)
pool = [i for i in df.index if df.at[i, TITLE].strip()]
random.shuffle(pool)

def take(n):
    rows = []
    while pool and len(rows) < n:
        rows.append(pool.pop())
    return rows

def setv(i, col, new, etype, kind):
    old = df.at[i, col]
    if old == new:
        return
    df.at[i, col] = new
    log.append({"csv_row": i + 2, "column": col, "kind": kind, "error_type": etype, "original": old, "injected": new})

def words(s):
    return [w for w in re.findall(r"[A-Za-z]{3,}", s)]

# ---------- NLP errors (simple rules should fix these) ----------
def e_spaces(i):
    t = df.at[i, TITLE]
    setv(i, TITLE, "  " + t.replace(" ", "   ", 2) + "  ", "extra spaces", "nlp")

def e_caps(i):
    setv(i, TITLE, df.at[i, TITLE].upper(), "ALL CAPS title", "nlp")

def e_promo(i):
    setv(i, TITLE, "SALE!!! " + df.at[i, TITLE] + " - FREE SHIPPING - Best Price", "promo text", "nlp")

def e_html(i):
    setv(i, TITLE, "<b>" + df.at[i, TITLE] + "</b> &amp; more", "html tags and entities", "nlp")

def e_symbols(i):
    setv(i, TITLE, df.at[i, TITLE] + " \u2605 \u2122 \u2714", "symbols", "nlp")

def e_dupword(i):
    w = df.at[i, TITLE].split(" ")
    k = random.randrange(len(w))
    setv(i, TITLE, " ".join(w[:k + 1] + w[k:]), "repeated word", "nlp")

def e_punct(i):
    setv(i, TITLE, df.at[i, TITLE] + "!!! ???", "repeated punctuation", "nlp")

def e_separator(i):
    setv(i, TITLE, df.at[i, TITLE] + " - | ", "trailing separator", "nlp")

def e_placeholder(i):
    col = random.choice(ATTRS)
    setv(i, col, random.choice(["N/A", "unknown", "-", "none"]), "placeholder value", "nlp")

def e_gender(i):
    setv(i, GENDER, random.choice(["ladies", "F", "female", "Womens"]) if "wom" in df.at[i, GENDER].lower()
         else random.choice(["M", "male", "mens"]), "gender written in another way", "nlp")

def e_attr_case(i):
    col = random.choice([c for c in (CATEGORY, COLOR, MATERIAL) if c])
    v = df.at[i, col]
    setv(i, col, v.upper() if random.random() < 0.5 else v.lower(), "attribute wrong case", "nlp")

nlp_errors = [e_spaces, e_caps, e_promo, e_html, e_symbols, e_dupword, e_punct, e_separator]
if ATTRS:
    nlp_errors.append(e_placeholder)
if GENDER:
    nlp_errors.append(e_gender)
if CATEGORY or COLOR or MATERIAL:
    nlp_errors.append(e_attr_case)

# ---------- AI errors (need a language model) ----------
TAIL = ("premium quality durable comfortable stylish modern classic elegant lightweight versatile everyday "
        "perfect gift popular trending bestselling handmade authentic original genuine exclusive designer "
        "collection season edition limited special professional").split()

def e_stuffing(i):
    t = df.at[i, TITLE]
    w = (words(t) or ["product"])[0]
    setv(i, TITLE, f"{t} {w} buy {w} cheap {w} best {w}", "keyword stuffing", "ai")

def e_vague(i):
    t = df.at[i, TITLE]
    base = df.at[i, CATEGORY] if CATEGORY and df.at[i, CATEGORY].strip() else " ".join(t.split()[:2])
    setv(i, TITLE, " ".join(base.split()[:2]), "title too vague", "ai")

def e_long(i):
    t = df.at[i, TITLE]
    tail = TAIL[:]
    random.shuffle(tail)
    while len(t) <= 160 and tail:
        t += " " + tail.pop()
    setv(i, TITLE, t, "title over 150 characters", "ai")

def e_translate(i):
    t = df.at[i, TITLE]
    setv(i, TITLE, random.choice([
        f"{t} de alta calidad para el uso diario y con envío rápido",
        f"{t} avec livraison rapide pour les amateurs de qualité",
        f"{t} mit schneller Lieferung und für den täglichen Gebrauch"]), "not English", "ai")

def e_claims(i):
    setv(i, TITLE, df.at[i, TITLE] + " - Cures Back Pain Guaranteed", "medical/guarantee claim in title", "ai")
    if DESC and df.at[i, DESC].strip():
        setv(i, DESC, df.at[i, DESC] + " Clinically proven. Doctors recommend it. The world's best.",
             "medical/guarantee claim in description", "ai")

def e_conflict(i):
    t = df.at[i, TITLE]
    if COLOR:
        setv(i, TITLE, t + " in Black", "conflict: title says Black", "ai")
        setv(i, COLOR, "Red", "conflict: color attribute is Red", "ai")
    elif MATERIAL:
        setv(i, TITLE, t + " Cotton", "conflict: title says Cotton", "ai")
        setv(i, MATERIAL, "Leather", "conflict: material attribute is Leather", "ai")
    elif GENDER:
        setv(i, TITLE, t + " for Women", "conflict: title says Women", "ai")
        setv(i, GENDER, "Men", "conflict: gender attribute is Men", "ai")

def e_fill(i):
    col = random.choice(ATTRS)
    setv(i, col, "", "attribute left blank", "ai")

def e_write_desc(i):
    setv(i, DESC, random.choice(["", "Nice product", "good"]), "description missing or too short", "ai")

ai_errors = [e_stuffing, e_vague, e_long, e_translate, e_claims]
if ATTRS:
    ai_errors.append(e_fill)
if COLOR or MATERIAL or GENDER:
    ai_errors.append(e_conflict)
if DESC:
    ai_errors.append(e_write_desc)

# ---------- apply: every error type gets its own rows ----------
n_types = len(nlp_errors) + len(ai_errors) + (1 if DESC else 0)
per_type = max(1, min(PER_TYPE, len(pool) // n_types))   # a small file gets fewer rows per type
if len(pool) < n_types:
    print(f"Warning: only {len(pool)} products for {n_types} error types, some types will be missing.")
print(f"Error types: {n_types} | rows per type: {per_type}")
for fn in nlp_errors + ai_errors:
    for i in take(per_type):
        fn(i)

# same description on several products (AI must rewrite so each is different)
if DESC:
    rows = [i for i in take(max(3, per_type)) if df.at[i, DESC].strip()]
    same = "High quality product made with premium materials. Perfect for everyday use."
    for i in rows:
        setv(i, DESC, same, "same description on many products", "ai")

# ---------- save: a COPY, plus a log of every change ----------
base, _ = os.path.splitext(INPUT)
out_csv, out_log = base + "_with_errors.csv", base + "_error_log.csv"
df.to_csv(out_csv, index=False, encoding="utf-8-sig")
logdf = pd.DataFrame(log, columns=["csv_row", "column", "kind", "error_type", "original", "injected"])
logdf.to_csv(out_log, index=False, encoding="utf-8-sig")

print(f"\nRows in file: {len(df)} | cells changed: {len(logdf)}")
print(logdf.groupby(["kind", "error_type"]).size().to_string())
print("\nSaved:", out_csv, "\nSaved:", out_log, "\n(Original file was not changed.)")