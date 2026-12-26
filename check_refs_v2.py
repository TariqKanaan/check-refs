"""check_refs v2: compare a reference list with Crossref (and doi.org for other DOIs).

Usage:   python check_refs_v2.py thesis.docx [more files ...] [your@email]
Reads:   .docx  .tex (follows \\input and \\bibliography)  .bib  .txt
Writes:  refs_report.csv next to the first file. Your files are never modified.
Needs:   Python 3.8+ and internet. No extra packages.
"""
import csv, html, json, os, re, sys, time, unicodedata, zipfile
import urllib.error, urllib.parse, urllib.request
import xml.etree.ElementTree as ET

LEVELS = ["حرج", "اختلاف", "لم يُفحص", "ناقص", "تنبيه", "لا اختلاف"]
CRIT, DIFF, SKIP, MISSING, NOTE, SAME = LEVELS
CROSSREF = "https://api.crossref.org/works"
DELAY = 0.25          # public pool allows 5 single-record requests per second
QUERY_DELAY = 1.1     # public pool allows 1 search per second

# ---------------------------------------------------------------- text helpers
DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")

def fold(s):
    """Lower-case, drop accents and Arabic diacritics, keep every alphabet."""
    s = unicodedata.normalize("NFKD", s.translate(DIGITS)).casefold()
    s = "".join(c for c in s if not unicodedata.combining(c))
    return s.replace("ـ", "").replace("ى", "ي").replace("&", " and ")

def words(s):
    return re.findall(r"[^\W_]+", fold(s))

def norm(s):
    return "".join(words(s))

SPECIAL = {"ss": "ß", "o": "ø", "O": "Ø", "l": "ł", "L": "Ł", "ae": "æ", "AE": "Æ", "oe": "œ",
           "OE": "Œ", "aa": "å", "AA": "Å", "i": "i", "j": "j", "alpha": "α", "beta": "β",
           "gamma": "γ", "delta": "δ", "lambda": "λ", "mu": "μ", "pi": "π", "sigma": "σ"}

def unescape_tex(s):
    for c in "&_%#":
        s = s.replace("\\" + c, c)
    return s

def delatex(s):
    s = unescape_tex(s).replace("}{", "} {")
    s = re.sub(r"\\[\"'`^~=.]\s*\{?\\?([A-Za-z])\}?", r"\1", s)
    s = re.sub(r"\\[cvuHkr](?:\s*\{|\s+)\\?([A-Za-z])\}?", r"\1", s)
    s = re.sub(r"\\([A-Za-z]+)\*?\s*", lambda m: SPECIAL.get(m[1], " "), s)
    s = s.replace("``", '"').replace("''", '"').replace("~", " ")
    s = s.replace("---", "—").replace("--", "–")
    return re.sub(r"\s+", " ", re.sub(r"[{}$\\]", "", s)).strip()

def find_doi(s):
    m = re.search(r"10\.\d{4,9}/[^\s\"'{}|]+", s)
    if not m:
        return None
    doi = m[0]
    while doi:
        if doi[-1] in ".,;:”’،؛":
            doi = doi[:-1]
        elif doi[-1] == ")" and doi.count("(") < doi.count(")"):
            doi = doi[:-1]
        elif doi[-1] == ">" and doi.count("<") < doi.count(">"):
            doi = doi[:-1]
        else:
            break
    return urllib.parse.unquote(doi)

def entry(key, text, doi, fields=None):
    return {"key": key, "text": text, "doi": doi, "f": fields}

# ---------------------------------------------------------------- readers
def read(path):
    for enc in ("utf-8-sig", "cp1256", "latin-1"):
        try:
            with open(path, encoding=enc) as f:
                return f.read()
        except UnicodeDecodeError:
            pass

def read_tex(path, root=None, seen=None):
    path = os.path.abspath(path)
    root = root or os.path.dirname(path)
    seen = set() if seen is None else seen
    if path in seen:
        return ""
    seen.add(path)

    def include(m):
        p = os.path.join(root, m[1].strip())
        if not os.path.isfile(p):
            p += ".tex"
        if os.path.isfile(p):
            return read_tex(p, root, seen)
        print("WARNING: included file not found:", m[1])
        return ""

    s = re.sub(r"(?<!\\)%.*", "", read(path))
    return re.sub(r"\\(?:input|include|subfile)\s*\{([^}]+)\}", include, s)

BIBITEM = r"\\bibitem\s*(?:\[(?:[^\[\]]|\[[^\]]*\])*\])?\s*\{([^}]*)\}"

def from_tex(path):
    s = read_tex(path)
    cited = set()
    for m in re.finditer(r"\\([a-zA-Z]*[cC]ite[a-zA-Z]*)\*?(?:\s*\[[^\]]*\])*\s*\{([^}]*)\}", s):
        if "style" in m[1] or m[1].startswith(("set", "Declare")):
            continue
        cited.update(k.strip() for k in m[2].split(",") if k.strip() and k.strip()[0] not in "\\#")
    entries, extra = [], []
    parts = re.split(BIBITEM, s)
    if len(parts) > 1:
        for key, body in zip(parts[1::2], parts[2::2]):
            body = re.split(r"\\end\s*\{thebibliography\}", body)[0]
            e = entry(key, delatex(body), find_doi(unescape_tex(body)))
            if cited and key not in cited and "*" not in cited:
                e["notes"] = [(NOTE, "المرجع في القائمة ولم يُستشهد به في النص")]
            entries.append(e)
    else:
        names = []
        for m in re.finditer(r"\\(?:bibliography|addbibresource)\s*(?:\[[^\]]*\])?\s*\{([^}]+)\}", s):
            names += [n.strip() for n in m[1].split(",")]
        for name in names:
            p = os.path.join(os.path.dirname(os.path.abspath(path)), name)
            if not p.endswith(".bib"):
                p += ".bib"
            if os.path.isfile(p):
                only = None if not cited or "*" in cited else cited
                entries += bib_entries(p, only)
            else:
                print("WARNING: bibliography file not found:", name)
    keys = {e["key"] for e in entries}
    if keys:
        for key in sorted(cited - keys - {"*"}):
            extra.append((key, "مستشهد به في النص ولا يوجد له مرجع"))
    return entries, extra

def closing(s, i):
    """Index of the brace that closes the one at s[i]."""
    depth = 0
    while i < len(s):
        if s[i] == "\\":
            i += 2
            continue
        depth += {"{": 1, "}": -1}.get(s[i], 0)
        if depth == 0:
            return i
        i += 1
    return len(s)

def bib_fields(s, macros):
    fields, i = {}, 0
    name = re.compile(r"[\s,]*([\w\-:]+)\s*=\s*")
    while True:
        m = name.match(s, i)
        if not m:
            return fields
        i, value = m.end(), ""
        while i < len(s):
            if s[i] == "{":
                j = closing(s, i)
                value, i = value + s[i + 1:j], j + 1
            elif s[i] == '"':
                depth, j = 0, i + 1
                while j < len(s) and (s[j] != '"' or depth or s[j - 1] == "\\"):
                    depth += {"{": 1, "}": -1}.get(s[j], 0)
                    j += 1
                value, i = value + s[i + 1:j], j + 1
            else:
                t = re.compile(r"[^,#\s]*").match(s, i)
                value, i = value + macros.get(t[0].lower(), t[0]), t.end()
            h = re.compile(r"\s*#\s*").match(s, i)
            if not h:
                break
            i = h.end()
        fields[m[1].lower()] = value

def bib_entries(path, only=None):
    s, macros, out, pos = read(path), {}, [], 0
    for m in re.finditer(r"@\s*(\w+)\s*\{", s):
        if m.start() < pos:
            continue
        kind, pos = m[1].lower(), closing(s, m.end() - 1)
        body = s[m.end():pos]
        if kind == "string":
            macros.update(bib_fields(body, macros))
        if kind in ("string", "comment", "preamble"):
            continue
        key, _, rest = body.partition(",")
        key, f = key.strip(), bib_fields(rest, macros)
        if only is not None and key not in only:
            continue
        doi = find_doi(unescape_tex(f.get("doi", ""))) or find_doi(unescape_tex(f.get("url", "")))
        arxiv = "arxiv" in (f.get("archiveprefix", "") + f.get("eprinttype", "")).lower()
        if not doi and arxiv and f.get("eprint"):
            doi = "10.48550/arXiv." + re.sub(r"v\d+$", "", f["eprint"].strip())
        text = ". ".join(delatex(f[k]) for k in ("author", "title", "journal", "booktitle", "year") if k in f)
        out.append(entry(key, text, doi, f))
    return out

def docx_lines(path):
    w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("word/document.xml"))
    marks = {w + "tab": "\t", w + "br": "\n", w + "cr": "\n", w + "noBreakHyphen": "-"}
    lines = []
    for p in root.iter(w + "p"):
        text = "".join((el.text or "") if el.tag == w + "t" else marks.get(el.tag, "") for el in p.iter())
        lines += text.split("\n")
    return lines

HEADING = (r"(?:قائمة )?(?:المراجع|المصادر)(?: ?و ?(?:المراجع|المصادر))?"
           r"|references|bibliography|reference list|works cited")

def ref_lines(lines):
    """The paragraphs under the references heading, or None if there is no heading."""
    clean = [re.sub(r"^\s*(?:\d+|[ivxIVX]+)\s*[.\-)]\s*", "", l.strip()).strip(" :.") for l in lines]
    starts = [i for i, c in enumerate(clean) if re.fullmatch(HEADING, c, re.I)]   # last one skips the contents page
    if starts:
        start = starts[-1]
    else:
        near = [i for i, c in enumerate(clean)
                if re.fullmatch(f"(?:{HEADING}) .{{0,20}}", c, re.I) and not re.search(r"\d", c)]
        if not near:
            return None
        start = near[0]
    out = []
    for line, c in zip(lines[start + 1:], clean[start + 1:]):
        if len(c) < 60 and re.match(r"(appendix|appendices|abstract|الملاحق|الملحق|ملحق)", c, re.I):
            break
        line = line.strip()
        if len(line) < 20 or (len(line) < 60 and not re.search(r"\d", line.translate(DIGITS))):
            continue   # sub-heading or stray text
        out.append(line)
    return out

def strip_number(line):
    return re.sub(r"^\s*(?:\[\d{1,3}\]|\(?\d{1,3}\)|\d{1,3}[.\-](?!\d))\s*", "", line.strip())

def load(files):
    entries, extra = [], []
    for path in files:
        ext = os.path.splitext(path)[1].lower()
        if ext == ".tex":
            e, x = from_tex(path)
            entries, extra = entries + e, extra + x
        elif ext == ".bib":
            entries += bib_entries(path)
        elif ext in (".docx", ".txt"):
            lines = docx_lines(path) if ext == ".docx" else read(path).splitlines()
            refs = ref_lines(lines)
            if refs is None and ext == ".txt":
                refs = [l for l in lines if l.strip()]
            if refs is None:
                sys.exit("No heading 'References' / 'المراجع' / 'المصادر' found. "
                         "Paste the list into a .txt file, one reference per line.")
            refs = [strip_number(l) for l in refs]
            entries += [entry("", t, find_doi(t)) for t in refs]
        else:
            sys.exit("Supported files: .docx .tex .bib .txt (save .doc as .docx; PDF is not supported)")
    unique = {(e["key"], e["text"], i if not e["key"] else 0): e for i, e in enumerate(entries)}
    return list(unique.values()), extra

# ---------------------------------------------------------------- online records
def get_json(url, agent, accept="application/json"):
    req = urllib.request.Request(url, headers={"User-Agent": agent, "Accept": accept})
    for attempt in range(4):
        try:
            with urllib.request.urlopen(req, timeout=30) as r:
                return json.load(r)
        except urllib.error.HTTPError as e:
            if e.code not in (429, 500, 502, 503, 504) or attempt == 3:
                raise
            wait = (e.headers or {}).get("Retry-After", "")
            time.sleep(min(int(wait), 60) if wait.isdigit() else 2 ** (attempt + 1))
        except (urllib.error.URLError, TimeoutError, ConnectionError):
            if attempt == 3:
                raise
            time.sleep(2 ** (attempt + 1))

def tidy(t):
    return re.sub(r"\s+", " ", re.sub(r"<[^>]+>", "", html.unescape(t or ""))).strip()

def as_list(v):
    return v if isinstance(v, list) else [v] if v else []

def record(m):
    """Crossref and CSL-JSON (doi.org) records in one shape."""
    title = tidy(" ".join(as_list(m.get("title"))))
    flag = re.match(r"\s*(retracted|withdrawn)( article| chapter)?\s*[:\-–]\s*", title, re.I)
    if flag:
        title = title[flag.end():]
    years = set()
    for k in ("published-print", "published-online", "published", "issued"):
        try:
            year = m[k]["date-parts"][0][0]
        except (KeyError, IndexError, TypeError):
            continue
        if year:
            years.add(str(year))
    return {
        "title": title, "flag": bool(flag), "subtitle": tidy(" ".join(as_list(m.get("subtitle")))),
        "authors": [tidy(a.get("family") or a.get("name") or a.get("literal") or "") for a in m.get("author", [])],
        "years": sorted(years),
        "journals": [tidy(j) for k in ("container-title", "short-container-title", "container-title-short")
                     for j in as_list(m.get(k))],
        "volume": str(m.get("volume") or ""), "issue": str(m.get("issue") or ""),
        "page": str(m.get("page") or ""), "article": str(m.get("article-number") or ""),
        "type": m.get("type", ""), "updates": m.get("updated-by", []), "doi": m.get("DOI", ""),
    }

def lookup(doi, agent, mail):
    q = urllib.parse.quote(doi, safe="/")
    try:
        tail = "?mailto=" + urllib.parse.quote(mail) if mail else ""
        return record(get_json(f"{CROSSREF}/{q}{tail}", agent)["message"])
    except urllib.error.HTTPError as e:
        if e.code != 404:
            raise
    try:   # arXiv, Zenodo and others are registered outside Crossref
        return record(get_json(f"https://doi.org/{q}", agent, "application/vnd.citationstyles.csl+json"))
    except urllib.error.HTTPError as e:
        if e.code == 404:
            return None
        raise

def suggest(text, agent, mail):
    """A record for a reference without a DOI, only if its title and first author are in the text."""
    params = {"query.bibliographic": text[:300], "rows": 3}
    if mail:
        params["mailto"] = mail
    time.sleep(QUERY_DELAY)
    items = get_json(f"{CROSSREF}?{urllib.parse.urlencode(params)}", agent)["message"]["items"]
    body = norm(text)
    for item in items:
        r = record(item)
        title = norm(r["title"])
        if len(title) >= 20 and title in body and (not r["authors"] or norm(r["authors"][0]) in body):
            return r
    return None

# ---------------------------------------------------------------- comparison
STOP = {"of", "the", "and", "on", "in", "for", "a", "an", "de", "la", "und"}

def same_journal(text, names):
    """True if a registered journal name, or an abbreviation of it, appears in text."""
    have = [w for w in words(text) if w not in STOP]
    for name in names:
        full = [w for w in words(name) if w not in STOP]
        if len(full) == 1 and full[0] in have:
            return True
        if len(full) > 1:
            for i in range(len(have) - len(full) + 1):
                if all(a.startswith(b) or b.startswith(a) and len(a) > 2 for a, b in zip(full, have[i:])):
                    return True
    return False

def has_name(name, tokens):
    n = norm(name)
    return not n or any("".join(tokens[i:i + k]) == n
                        for k in (1, 2, 3, 4) for i in range(len(tokens) - k + 1))

def same_name(a, b):
    a, b = norm(a), norm(b)
    return a == b or (min(len(a), len(b)) >= 4 and (a.endswith(b) or b.endswith(a)))

def surnames(field):
    names, depth, current = [], 0, ""
    for part in re.split(r"(\s+and\s+|[{}])", field):
        depth += {"{": 1, "}": -1}.get(part, 0)
        if depth == 0 and re.fullmatch(r"\s+and\s+", part):
            names.append(current)
            current = ""
        else:
            current += part
    out = []
    for n in filter(None, (x.strip() for x in names + [current])):
        if n.startswith("{") and n.endswith("}"):
            out.append(delatex(n))
            continue
        n = delatex(n)
        if "," in n:
            out.append(n.split(",")[0])
        else:
            m = re.search(r"((?:\b(?:von|van|der|den|de|bin|ibn)\s+)*\S+)$", n)
            out.append(m[1])
    return out

def first_last(page):
    p = re.findall(r"[a-z]?\d+", page.casefold())
    if not p:
        return None, None
    first, last = p[0], p[-1]
    if len(last) < len(first) and first.isdigit() and last.isdigit():   # 1123-30
        last = first[:len(first) - len(last)] + last
    return first, last

RANGE = r"(?<![\w.])([A-Za-z]?\d+)\s*(?:-{1,3}|–|—|‐|‑)\s*([A-Za-z]?\d+)(?!\w)"

def compare_fields(f, r):
    """Field-by-field check for .bib entries."""
    out = []
    journal_article = r["type"] in ("journal-article", "article-journal")
    title = delatex(f.get("title", ""))
    if not title:
        out.append((MISSING, "العنوان غير مذكور"))
    elif r["title"] and norm(title) not in (norm(r["title"]), norm(r["title"] + r["subtitle"])):
        out.append((DIFF, "العنوان يختلف عن المسجل"))
    mine = surnames(f.get("author", ""))
    if not mine:
        out.append((MISSING, "المؤلفون غير مذكورين"))
    elif r["authors"]:
        others = mine[-1].lower() == "others"
        mine = mine[:-1] if others else mine
        count_ok = len(mine) <= len(r["authors"]) if others else len(mine) == len(r["authors"])
        if not (count_ok and all(map(same_name, mine, r["authors"]))):
            out.append((DIFF, "المؤلفون (الأسماء أو العدد أو الترتيب) يختلفون"))
    year = re.search(r"(?:19|20)\d\d", f.get("year") or f.get("date", ""))
    if not year:
        out.append((MISSING, "السنة غير مذكورة"))
    elif r["years"] and year[0] not in r["years"]:
        out.append((DIFF, "السنة تختلف"))
    journal = delatex(f.get("journal") or f.get("journaltitle", ""))
    if journal_article and r["journals"]:
        if not journal:
            out.append((MISSING, "اسم المجلة غير مذكور"))
        elif not (same_journal(journal, r["journals"]) or any(same_journal(j, [journal]) for j in r["journals"])):
            out.append((DIFF, "اسم المجلة يختلف"))
    for label, mine_value, theirs in (("المجلد", f.get("volume"), r["volume"]),
                                      ("العدد", f.get("number") or f.get("issue"), r["issue"])):
        if theirs and (label == "المجلد" or journal_article):
            if not mine_value:
                out.append((MISSING, f"{label} غير مذكور"))
            elif norm(mine_value) != norm(theirs):
                out.append((DIFF, f"{label} يختلف"))
    first, last = first_last(r["page"])
    if first:
        a, b = first_last(f.get("pages", ""))
        if not a:
            out.append((MISSING, "الصفحات غير مذكورة"))
        elif a != first or (first != last and b != last):
            out.append((DIFF, "الصفحات تختلف"))
    elif r["article"] and norm(r["article"]) not in norm(f.get("pages", "") + f.get("eid", "")):
        out.append((MISSING, "رقم المقالة غير مذكور أو يختلف"))
    return out

def compare_text(text, r):
    """Style-independent check: is each registered value present in the reference line?"""
    out = []
    rest = re.sub(r"https?://\S+|www\.\S+|(?:doi:?\s*)?10\.\d{4,9}/\S+", " ", text, flags=re.I)
    if r["title"]:
        if norm(r["title"]) not in norm(text):
            out.append((DIFF, "العنوان المسجل لم يرد حرفياً في مرجعك"))
            rest = re.sub(r"[\"“«][^\"”»]{15,}[\"”»]", " ", rest)
        pattern = r"[\W_]*".join(map(re.escape, re.findall(r"\w+", r["title"])))
        if pattern:
            rest = re.sub(pattern, " ", rest, flags=re.I)
    rest = rest.translate(DIGITS)
    tokens = words(rest)
    if re.search(r"\bet\s*al\b|وآخرون|وآخرين|…|\.\.\.", text, re.I):
        if r["authors"] and not has_name(r["authors"][0], tokens):
            out.append((DIFF, "المؤلف الأول المسجل غير مذكور"))
    else:
        absent = [a for a in r["authors"] if not has_name(a, tokens)]
        if absent:
            out.append((DIFF, "مؤلفون مسجلون لم يردوا: " + ", ".join(absent[:5])))
    years = re.findall(r"(?<!\d)(?:19|20)\d\d(?!\d)", re.sub(RANGE, " ", rest))
    if not years:
        out.append((MISSING, "السنة غير مذكورة"))
    elif r["years"] and not set(years) & set(r["years"]):
        out.append((DIFF, "السنة تختلف"))
    journal_article = r["type"] in ("journal-article", "article-journal")
    if journal_article and r["journals"] and not same_journal(rest, r["journals"]):
        out.append((DIFF, "اسم المجلة المسجل لم يرد (أو اختصاره غير معتاد)"))

    apa = (re.search(r"[,.،]\s*(\d{1,4})\s*\((\d{1,4}(?:[-–]\d+)?)\)", rest)
           or re.search(r";\s*(\d{1,4})\s*(?:\((\d+)\))?\s*:", rest))
    vol = re.search(r"(?:\bvol(?:ume)?\b\.?|المجلد)\s*:?\s*(\d+)", rest, re.I)
    iss = re.search(r"(?:\bno\b\.|\bissue\b|العدد)\s*:?\s*(\d+)", rest, re.I)
    vol = vol[1] if vol else apa[1] if apa else None
    iss = iss[1] if iss else apa[2] if apa else None
    if r["volume"]:
        if vol and norm(vol) != norm(r["volume"]):
            out.append((DIFF, "المجلد يختلف"))
        elif not vol and norm(r["volume"]) not in tokens:
            out.append((MISSING, "المجلد غير وارد أو يختلف"))
    if journal_article and r["issue"] and iss and norm(iss) != norm(r["issue"]):
        out.append((DIFF, "العدد يختلف"))

    first, last = first_last(r["page"])
    if first:
        pages = (re.findall(r"(?:\bpp?\.|\bصص?\b\.?)\s*" + RANGE, rest)
                 or re.findall(RANGE, re.sub(r"\([^)]*\)", " ", rest)))
        if pages:
            found = [first_last(a + "-" + b) for a, b in pages]
            if not any(a == first and (first == last or b == last) for a, b in found):
                out.append((DIFF, "الصفحات تختلف"))
        elif first not in tokens:
            out.append((MISSING, "الصفحات غير مذكورة"))
    elif r["article"] and norm(r["article"]) not in tokens:
        out.append((MISSING, "رقم المقالة غير مذكور أو يختلف"))
    return out

def check(e, r, doi):
    out = []
    if r["flag"]:
        out.append((CRIT, "العنوان المسجل موسوم بأنه مسحوب (RETRACTED / WITHDRAWN)"))
    for u in r["updates"]:
        kind = str(u.get("type", "")).lower()
        level = CRIT if re.search("retract|withdraw|removal|concern", kind) else NOTE
        out.append((level, f"إشعار منشور ({kind}): {u.get('DOI', '')}"))
    if r["type"] == "posted-content" or doi.lower().startswith("10.48550/"):
        out.append((NOTE, "نسخة أولية (preprint): ابحث عن النسخة المحكّمة المنشورة"))
    out += compare_fields(e["f"], r) if e["f"] is not None else compare_text(e["text"], r)
    return list(dict.fromkeys(out))

# ---------------------------------------------------------------- main
HEADER = ["الرقم", "المفتاح", "الحالة", "الملاحظات", "DOI في مرجعك", "DOI مقترح", "العنوان المسجل",
          "المؤلفون المسجلون", "السنة", "المجلة", "المجلد", "العدد", "الصفحات", "نص مرجعك"]
ENGLISH = dict(zip(LEVELS, ["CRITICAL", "MISMATCH", "NOT CHECKED", "MISSING", "NOTE", "no mismatch"]))

def examine(n, e, agent, mail, seen):
    notes, r, suggested, doi = list(e.get("notes", [])), None, "", e["doi"]
    try:
        if doi:
            r = lookup(doi, agent, mail)
            if r is None:
                notes.append((CRIT, "لم يُعثر على الـDOI في Crossref ولا doi.org: قد يكون خاطئاً أو مختلقاً، افتحه يدوياً"))
        else:
            r = suggest(e["text"], agent, mail)
            if r:
                suggested = r["doi"]
                notes.append((MISSING, "لا يوجد DOI في مرجعك: تأكد من المقترح قبل إضافته"))
            else:
                notes.append((SKIP, "لا يوجد DOI ولم أجد سجلاً مطابقاً: افحصه يدوياً"))
        if r:
            notes += check(e, r, doi or suggested)
    except Exception as ex:
        notes.append((SKIP, f"تعذر الفحص: {ex}"))
    for mark in filter(None, [(doi or "").lower(), norm(r["title"]) if r else ""]):
        if seen.setdefault(mark, n) != n:
            notes.append((NOTE, f"يبدو مكرراً للمرجع رقم {seen[mark]}"))
            break
    status = min((level for level, _ in notes), key=LEVELS.index, default=SAME)
    r = r or {}
    return [n, e["key"], status, " | ".join(m for _, m in notes), doi or "", suggested,
            r.get("title", ""), "; ".join(r.get("authors", [])), "/".join(r.get("years", [])),
            (r.get("journals") or [""])[0], r.get("volume", ""), r.get("issue", ""),
            r.get("page") or r.get("article", ""), e["text"]]

def save(path, rows):
    rows = sorted(rows, key=lambda row: LEVELS.index(row[2]))
    try:
        f = open(path, "w", newline="", encoding="utf-8-sig")
    except PermissionError:   # the old report is still open in Excel
        path = path[:-4] + f"_{int(time.time())}.csv"
        f = open(path, "w", newline="", encoding="utf-8-sig")
    with f:
        csv.writer(f).writerows([HEADER] + rows)
    return path

def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    args = sys.argv[1:]
    mail = next((a for a in args if "@" in a and not os.path.exists(a)), "")
    files = [a for a in args if a != mail]
    if not files:
        print(__doc__)
        files = [input("Path of your file: ").strip().strip("&\"' ")]
    missing = [f for f in files if not os.path.isfile(f)]
    if missing:
        sys.exit(f"File not found: {missing[0]}")
    entries, extra = load(files)
    if not entries:
        sys.exit("No references found: nothing was checked.")
    print(f"{len(entries)} references read. Compare this number with your own list.")
    agent = "ref-check/2.0" + (f" (mailto:{mail})" if mail else "")
    rows, seen = [], {}
    out = os.path.join(os.path.dirname(os.path.abspath(files[0])), "refs_report.csv")
    try:
        for n, e in enumerate(entries, 1):
            rows.append(examine(n, e, agent, mail, seen))
            print(f"{n}/{len(entries)} {ENGLISH[rows[-1][2]]}")
            time.sleep(DELAY)
    finally:   # keep what was done even if interrupted
        for key, message in extra:
            rows.append(["-", key, CRIT, message] + [""] * (len(HEADER) - 4))
        print("Report:", save(out, rows))
    for level in LEVELS:
        print(f"  {ENGLISH[level]}: {sum(row[2] == level for row in rows)}")

if __name__ == "__main__":
    main()
