#!/usr/bin/env python3
"""Rank the posts in an Instagram or LinkedIn export by what people did with them.

Reads .csv, .tsv, .txt and .xlsx files with the Python standard library only. Column names differ per
platform, language and year, so columns are matched by meaning and the result says which ones were found.

usage: python3 rank_posts.py EXPORT [EXPORT ...] [--map saves="Column name"] [--last 50] [--json out.json]
"""
from __future__ import annotations

import argparse
import csv
import io
import json
import re
import statistics
import sys
import unicodedata
import zipfile
from collections import defaultdict
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from xml.etree import ElementTree

# Names seen or expected in exports, most exact first. English, Dutch, German, French, Spanish, Italian.
ALIASES: Dict[str, List[str]] = {
    "text": ["description", "caption", "post text", "post title", "sharecommentary", "share commentary", "post message",
             "post content", "message", "text", "title", "beschrijving", "bijschrift", "beschreibung", "legende", "descripcion", "descrizione"],
    "url": ["permalink", "post url", "post link", "sharelink", "share link", "link", "url", "permanente link"],
    "id": ["post id", "bericht id", "beitrags id", "media id"],
    "date": ["publish time", "post publish date", "published", "publish date", "created date", "post date", "date published",
             "posted", "date", "publicatietijd", "datum", "veroffentlichungszeit", "fecha", "data"],
    "format": ["post type", "content type", "media type", "format", "type", "berichttype", "beitragstyp"],
    "views": ["views", "impressions", "plays", "video views", "weergaven", "aufrufe", "vues", "visualizaciones", "impressies"],
    "reach": ["reach", "members reached", "accounts reached", "unique impressions", "unique views", "bereik", "reichweite", "couverture", "alcance", "copertura"],
    "saves": ["saves", "saved", "bookmarks", "opgeslagen", "gespeichert", "enregistrements", "guardados", "salvataggi"],
    "shares": ["shares", "sends", "shared", "gedeeld", "geteilt", "partages", "compartidos", "condivisioni"],
    "reposts": ["reposts", "reshares"],
    "follows": ["follows", "new followers", "followers gained", "followers gained from this post", "volgers", "neue follower", "abonnements"],
    "comments": ["comments", "opmerkingen", "reacties", "kommentare", "commentaires", "comentarios", "commenti"],
    "likes": ["likes", "reactions", "vind ik leuks", "gefallt mir", "me gusta", "mi piace"],
    "clicks": ["clicks", "link clicks", "klikken"],
    "engagements": ["engagements", "interactions", "total engagements"],
}
COUNTS = ("views", "reach", "saves", "shares", "reposts", "follows", "comments", "likes", "clicks", "engagements")
STRONG = ("saves", "shares", "reposts", "follows")
FALLBACK = ("comments", "clicks", "likes", "engagements")
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
MAX_XML = 200_000_000
MONTHS = {
    1: "jan januari januar janvier enero gennaio ene gen janv", 2: "feb februari februar fevrier febrero febbraio fevr", 3: "mar mrt maart marz mars marzo mrz",
    4: "apr april avril abril aprile avr abr", 5: "may mei mai mayo maggio mag", 6: "jun juni juin junio giugno giu", 7: "jul juli juillet julio luglio lug juil",
    8: "aug augustus august aout agosto ago", 9: "sep sept september septembre septiembre settembre set", 10: "oct okt oktober october octobre octubre ottobre ott",
    11: "nov november novembre noviembre", 12: "dec dez december dezember decembre diciembre dicembre dic",
}
MONTH_OF = {name: n for n, names in MONTHS.items() for name in names.split()}
csv.field_size_limit(50_000_000)


def norm(value: str) -> str:
    """Lowercase, no accents, no punctuation, in any alphabet."""
    flat = re.sub(r"[\u0300-\u036f]", "", unicodedata.normalize("NFKD", str(value))).casefold()
    return " ".join("".join(" " if unicodedata.category(c)[0] in "PSZC" else c for c in flat).split())


def read_xlsx(path: Path) -> Dict[str, List[List[str]]]:
    """Every sheet of an .xlsx file as rows of text."""
    out: Dict[str, List[List[str]]] = {}
    with zipfile.ZipFile(path) as z:
        if sum(i.file_size for i in z.infolist()) > MAX_XML:
            raise ValueError(f"{path.name} is too large to read safely")
        shared: List[str] = []
        if "xl/sharedStrings.xml" in z.namelist():
            for si in ElementTree.fromstring(z.read("xl/sharedStrings.xml")).findall("m:si", NS):
                shared.append("".join(t.text or "" for t in si.iter(f"{{{NS['m']}}}t")))
        rels = {r.get("Id"): r.get("Target", "") for r in ElementTree.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
        for sheet in ElementTree.fromstring(z.read("xl/workbook.xml")).findall("m:sheets/m:sheet", NS):
            target = rels.get(sheet.get(REL), "").lstrip("/")
            target = target if target.startswith("xl/") else "xl/" + target
            if target not in z.namelist():
                continue
            rows: List[List[str]] = []
            for row in ElementTree.fromstring(z.read(target)).iter(f"{{{NS['m']}}}row"):
                cells: Dict[int, str] = {}
                for pos, c in enumerate(row.findall("m:c", NS)):
                    letters = re.match(r"[A-Z]+", c.get("r") or "")
                    col = pos
                    if letters:
                        col = 0
                        for ch in letters.group():
                            col = col * 26 + ord(ch) - 64
                        col -= 1
                    v = c.find("m:v", NS)
                    if c.get("t") == "s" and v is not None:
                        at = int(v.text or 0)
                        cells[col] = shared[at] if 0 <= at < len(shared) else ""
                    elif c.get("t") == "inlineStr":
                        cells[col] = "".join(t.text or "" for t in c.iter(f"{{{NS['m']}}}t"))
                    else:
                        cells[col] = (v.text or "") if v is not None else ""
                rows.append([cells.get(i, "") for i in range(max(cells) + 1)] if cells else [])
            out[sheet.get("name") or target] = rows
    return out


def read_text(path: Path) -> Dict[str, List[List[str]]]:
    """A comma, semicolon or tab separated file as rows of text."""
    raw = path.read_bytes()
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        text = raw.decode("utf-16")
    else:
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw.decode("cp1252", errors="replace")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    # the separator that makes the best table: most columns that carry a known name
    best: Tuple[int, int, List[List[str]]] = (-1, 0, [])
    for sep in (",", ";", "\t"):
        rows = list(csv.reader(io.StringIO(text), delimiter=sep))
        hits = max((len(match_columns(r)) for r in rows[:30]), default=0)
        width = max((len(r) for r in rows[:30]), default=0)
        if (hits, width) > best[:2]:
            best = (hits, width, rows)
    return {path.name: best[2]}


def match_columns(header: List[str], forced: Optional[Dict[str, str]] = None) -> Dict[str, int]:
    """Field name -> column number. Exact names first, then names with a bracketed or trailing extra."""
    names = [norm(h) for h in header]
    found: Dict[str, int] = {}
    for field, wanted in (forced or {}).items():
        if norm(wanted) in names:
            found[field] = names.index(norm(wanted))
    for loose in (False, True):
        for field, options in ALIASES.items():
            if field in found:
                continue
            for option in options:
                hit = next((i for i, n in enumerate(names) if i not in found.values() and n and len(n) < 60 and (
                    n == option or (loose and re.match(rf"{re.escape(option)} (total|count|lifetime|organic|per post)\b", n)))), None)
                if hit is not None:
                    found[field] = hit
                    break
    return found


def number(value: str) -> Optional[float]:
    """1,234 or 1.234 or 1 234 or 1.234,5 or 1.2K as a number; None when the cell is empty or not a count."""
    s = re.sub(r"[\s\u00a0\u202f'\u2019]", "", str(value))
    if not s or s in {"-", "--", "N/A", "n/a"}:
        return None
    m = re.fullmatch(r"([\d.,]+)([KkMm]?)", s)
    if not m:
        return None
    digits, unit = m.groups()
    if "," in digits and "." in digits:
        point = max(digits.rfind(","), digits.rfind("."))
        digits = re.sub(r"[.,]", "", digits[:point]) + "." + digits[point + 1:]
    elif re.fullmatch(r"\d{1,3}([.,]\d{3})+|\d{1,2}(,\d{2})+,\d{3}", digits) and not unit:
        digits = re.sub(r"[.,]", "", digits)
    else:
        digits = digits.replace(",", ".")
        if digits.count(".") > 1:
            return None
    try:
        return float(digits) * {"k": 1e3, "m": 1e6}.get(unit.lower(), 1)
    except ValueError:
        return None


def date_order(values: List[str]) -> bool:
    """True when slash dates in this file are day first; month first unless a value proves otherwise."""
    pairs = [re.match(r"\s*(\d{1,2})[/.-](\d{1,2})[/.-]\d{2,4}", v or "") for v in values]
    if any(p and int(p.group(1)) > 12 for p in pairs):
        return True
    return any("." in (v or "")[:6] and p for v, p in zip(values, pairs))


def when(value: str, day_first: bool) -> Optional[datetime]:
    """Read the date formats exports use, Excel day numbers included."""
    s = str(value).strip()
    if not s:
        return None
    written = re.match(r"(?:[^\W\d_]+\.?,? )?(\d{1,2})\.? (?:de )?([^\W\d_]+)\.?,? (?:de )?(\d{4})", s) or re.match(r"([^\W\d_]+)\.? (\d{1,2}),? (\d{4})", s)
    if written:
        a, b, year = written.groups()
        day, month = (a, b) if a.isdigit() else (b, a)
        if norm(month) in MONTH_OF:
            try:
                return datetime(int(year), MONTH_OF[norm(month)], int(day))
            except ValueError:
                return None
    s = re.sub(r"^(\d{4})[/.](\d{1,2})[/.](\d{1,2})", r"\1-\2-\3", s)
    if re.fullmatch(r"\d{5}(\.\d+)?", s):
        return datetime(1899, 12, 30) + timedelta(days=float(s))
    if ":" in s:  # fractions of a second and a time zone, only when there is a time
        s = re.sub(r"(\.\d+)?(Z|[+-]\d\d:?\d\d)?$", "", s).replace("T", " ")
    slash = ["%d/%m/%Y", "%d/%m/%y"] if day_first else ["%m/%d/%Y", "%m/%d/%y"]
    head = re.sub(r"[.-]", "/", s) if re.match(r"\d{1,2}[/.-]\d{1,2}[/.-]\d", s) else s
    for base in slash + ["%Y-%m-%d", "%b %d, %Y", "%d %b %Y", "%B %d, %Y", "%d %B %Y"]:
        for clock in ("", " %H:%M", " %H:%M:%S", " %I:%M %p", ", %I:%M %p"):
            try:
                return datetime.strptime(head, base + clock)
            except ValueError:
                continue
    return None


def post_key(row: Dict[str, Any]) -> str:
    """The same post in two tables gets the same key: the long number in its link or id, else the link. Empty without both.

    Short ids are not used: spreadsheets round long ids (1.79E+17), and a plain row number says nothing about the post.
    """
    for source in (row.get("url") or "", row.get("id") or ""):
        long_id = re.findall(r"\d{15,}", source)
        if long_id:
            return long_id[-1]
    return re.sub(r"[?#].*$", "", row.get("url") or "").rstrip("/").lower()


def join_by_time(posts: List[Dict[str, Any]]) -> Tuple[List[Dict[str, Any]], int, int]:
    """Join posts that have numbers but no text with posts that have text but no numbers.

    LinkedIn can give one post a different number in each export. Those numbers start with the moment of posting, so the
    closest pairs within ten minutes are the same post. Without such numbers, a date with one post on each side decides.
    """
    bare = [p for p in posts if not p.get("text") and set(p) & set(COUNTS)]
    texts = [p for p in posts if p.get("text") and not set(p) & set(COUNTS)]
    linkedin = lambda p: "linkedin" in p.get("url", "").lower()

    def moment(p: Dict[str, Any]) -> Optional[float]:
        found = re.findall(r"\d{19}", p.get("url", "")) if linkedin(p) else []
        return (int(found[-1]) >> 22) / 1000 if found else None

    at, said = [moment(p) for p in bare], [moment(t) for t in texts]
    pairs = sorted((abs(a - b), i, k) for i, a in enumerate(at) for k, b in enumerate(said) if a is not None and b is not None and abs(a - b) <= 600)
    match: Dict[int, int] = {}
    for _, i, k in pairs:
        if i not in match and k not in match.values():
            match[i] = k
    by_time = len(match)
    for i, p in enumerate(bare):
        if i in match or not p.get("date") or sum(q.get("date") == p["date"] for q in bare) > 1:
            continue
        same = [k for k, t in enumerate(texts) if t.get("date") == p["date"]]
        if len(same) == 1 and same[0] not in match.values() and (at[i] is None or said[same[0]] is None):
            if not (p.get("url") and texts[same[0]].get("url") and linkedin(p) != linkedin(texts[same[0]])):
                match[i] = same[0]
    for i, k in match.items():
        bare[i]["text"] = texts[k]["text"]
    kept = [p for p in posts if set(p) & set(COUNTS)]
    return kept or posts, by_time, len(match) - by_time


def tables(rows: List[List[str]], forced: Dict[str, str]) -> List[Tuple[int, Dict[str, int], List[List[str]]]]:
    """Find the header row, and split tables that stand side by side on one sheet."""
    for i, row in enumerate(rows[:30]):
        cols = match_columns(row, forced)
        if ("url" in cols or "text" in cols or "id" in cols) and any(c in cols for c in COUNTS + ("date",)):
            starts = [k for k, h in enumerate(row) if norm(h) in ALIASES["url"]]
            if len(starts) > 1:
                out = []
                for a, b in zip(starts, starts[1:] + [len(row)]):
                    out.append((i, match_columns(row[a:b], forced), [r[a:b] for r in rows[i + 1:]]))
                return out
            return [(i, cols, rows[i + 1:])]
    return []


def load(paths: List[Path], forced: Dict[str, str]) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], List[str]]:
    """All posts of all files, the same post merged, plus a note on what was read."""
    posts: Dict[str, Dict[str, Any]] = {}
    seen: List[Dict[str, Any]] = []
    odd: Dict[str, List[str]] = defaultdict(list)
    used_by_hand = set()
    for path in paths:
        if path.read_bytes()[:4] == b"\xd0\xcf\x11\xe0":
            raise ValueError(f"{path.name} is an old .xls file. Open it in Excel, Numbers or Google Sheets and save it as .xlsx or .csv.")
        sheets = read_xlsx(path) if zipfile.is_zipfile(path) else read_text(path)
        for name, rows in sheets.items():
            for at, cols, body in tables(rows, forced):
                header = rows[at]
                used_by_hand |= {f for f, name_ in forced.items() if norm(name_) in [norm(h) for h in header]}
                day_first = date_order([r[cols["date"]] for r in body if "date" in cols and len(r) > cols["date"]])
                used = 0
                for r in body:
                    get = lambda f: r[cols[f]].strip() if f in cols and cols[f] < len(r) else ""
                    if not (get("url") or get("text") or get("id")):
                        continue
                    row: Dict[str, Any] = {f: get(f) for f in ("text", "url", "id", "format") if get(f)}
                    d = when(get("date"), day_first)
                    if d:
                        row["date"] = d.strftime("%Y-%m-%d")
                    elif get("date"):
                        odd["date"].append(get("date"))
                    for c in COUNTS:
                        n = number(get(c))
                        if n is not None:
                            row[c] = n
                        elif get(c) not in {"", "-", "--", "N/A", "n/a"}:
                            odd[c].append(get(c))
                    if not (set(row) & set(COUNTS)) and "text" not in row:
                        continue
                    have = posts.setdefault(post_key(row) or f"row {len(posts)} {len(seen)}", {})
                    for k, v in row.items():
                        have.setdefault(k, v)
                    used += 1
                seen.append({"file": path.name, "sheet": name, "rows": used, "columns": sorted(cols), "header": [h for h in header if h][:40]})
    unused = [f'{f}="{forced[f]}"' for f in forced if f not in used_by_hand]
    if unused:
        raise ValueError(f"--map names a column that is not in the file: {', '.join(unused)}")
    notes = [f"NOT READABLE: {len(v)} cells in {c}, for example '{v[0][:40]}'" for c, v in odd.items()]
    merged, by_time, by_date = join_by_time(list(posts.values()))
    joined = by_time + by_date
    if by_time:
        notes.append(f"TEXTS JOINED BY MOMENT OF POSTING: {by_time}. Compare one or two with the real post.")
    if by_date:
        notes.append(f"TEXTS JOINED BY DATE ONLY: {by_date}. Compare them with the real posts.")
    if len(merged) < len(posts) - joined:
        notes.append(f"LEFT OUT: {len(posts) - joined - len(merged)} texts without numbers.")
    return merged, seen, notes


def percentile(values: List[float], v: float) -> float:
    """Share of the other posts this one beats, ties count half (0 to 100)."""
    if len(values) < 2:
        return 50.0
    below = sum(x < v for x in values)
    same = sum(x == v for x in values) - 1
    return 100 * (below + same / 2) / (len(values) - 1)


def first_line(text: str) -> str:
    """The opening line, up to its first line break."""
    return next((ln.strip() for ln in (text or "").splitlines() if ln.strip()), "")


def rank(posts: List[Dict[str, Any]]) -> Tuple[List[str], Optional[str]]:
    """Score each post 0 to 100: its average place on the strongest signals, per person reached where known."""
    base = next((b for b in ("reach", "views") if sum(1 for p in posts if p.get(b)) >= 0.8 * len(posts)), None)
    usable = lambda group: [m for m in group if sum(1 for p in posts if m in p) >= 0.5 * len(posts) and any(p.get(m) for p in posts)]
    signals = usable(STRONG) or usable(FALLBACK)[:2]
    for m in signals:
        rate = lambda p: p[m] / p[base] * 1000 if base else p[m]
        pool = [rate(p) for p in posts if m in p and (not base or p.get(base))]
        for p in posts:
            if m in p and (not base or p.get(base)):
                p.setdefault("rates", {})[m] = round(rate(p), 2)
                p.setdefault("places", {})[m] = percentile(pool, rate(p))
    for p in posts:
        p["score"] = round(statistics.mean(p["places"].values()), 1) if p.get("places") else None
        p.pop("places", None)
        p["first_line"] = first_line(p.get("text", ""))
    posts.sort(key=lambda p: (p["score"] is None, -(p["score"] or 0)))
    return signals, base


def traits(p: Dict[str, Any]) -> Dict[str, str]:
    """Facts about a post that can be counted without judgement."""
    out: Dict[str, str] = {}
    if p.get("format"):
        out["format"] = p["format"]
    line = p["first_line"]
    if line:
        out["opens with"] = "a question" if "?" in line else "a number" if re.search(r"\d", line) else "a statement"
        out["opening length"] = "up to 8 words" if len(line.split()) <= 8 else "9 words or more"
        out["caption length"] = "up to 60 words" if len(p["text"].split()) <= 60 else "more than 60 words"
    if p.get("date"):
        out["weekday"] = datetime.strptime(p["date"], "%Y-%m-%d").strftime("%A")
    return out


def compare(posts: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """How often each trait shows in the best quarter against all other posts."""
    scored = [p for p in posts if p["score"] is not None]
    k = max(3, round(len(scored) / 4))
    if len(scored) < 8:
        return []
    table: Dict[Tuple[str, str], List[int]] = defaultdict(lambda: [0, 0])
    size: Dict[str, List[int]] = defaultdict(lambda: [0, 0])
    for i, p in enumerate(scored):
        side = 0 if i < k else 1
        for name, value in traits(p).items():
            table[(name, value)][side] += 1
            size[name][side] += 1
    out = []
    for (name, value), (a, b) in table.items():
        na, nb = size[name]
        if na and nb and a + b >= 3 and a / na != b / nb:
            out.append({"trait": name, "value": value, "best": f"{a} of {na}", "rest": f"{b} of {nb}", "gap": round(100 * (a / na - b / nb))})
    return sorted(out, key=lambda t: -abs(t["gap"]))


def main() -> int:
    """Read, rank, print."""
    ap = argparse.ArgumentParser(description="Rank the posts in an Instagram or LinkedIn export.")
    ap.add_argument("files", nargs="+", type=Path)
    ap.add_argument("--map", action="append", default=[], metavar='FIELD="Column"', help="name a column by hand, for example saves=\"Total saves\"")
    ap.add_argument("--last", type=int, default=0, help="use only the newest N posts")
    ap.add_argument("--json", type=Path, help="also write everything to this file")
    a = ap.parse_args()
    if any("=" not in m for m in a.map):
        print('Write --map like this: --map saves="Column name"')
        return 2
    forced = dict(m.split("=", 1) for m in a.map)
    unknown = [f for f in forced if f not in ALIASES]
    if unknown:
        print(f"Unknown field: {', '.join(unknown)}. Fields: {', '.join(ALIASES)}")
        return 2
    try:
        posts, seen, notes = load(a.files, forced)
    except (OSError, ValueError, zipfile.BadZipFile, ElementTree.ParseError, KeyError) as e:
        print(f"Could not read the export: {e}")
        return 2
    if not posts:
        print("No table with posts found. The file needs one row per post, with a link or text and at least one number.")
        return 2
    if a.last > 0 and len(posts) > a.last:
        undated = sum(1 for p in posts if not p.get("date"))
        if undated:
            notes.append(f"NEWEST {a.last} NOT CERTAIN: {undated} of {len(posts)} posts have no readable date. Those were dropped first.")
        posts = sorted(posts, key=lambda p: p.get("date", ""), reverse=True)[: a.last]
    signals, base = rank(posts)

    print(f"POSTS READ: {len(posts)}")
    for s in seen:
        print(f"  {s['file']} / {s['sheet']}: {s['rows']} rows, understood: {', '.join(s['columns'])}")
        print(f"    header: {' | '.join(s['header'])}")
    for note in notes:
        print(note)
    if not signals:
        print("NOT RANKED: no usable numbers for saves, shares, follows, comments or likes. If the header has them, use --map.")
        return 1
    per = f"per 1,000 {base}" if base else "raw counts, because reach or views are missing or unreadable for too many posts"
    print(f"RANKED BY: {', '.join(signals)} ({per}). Score = average place among these posts, 0 to 100.")
    missing = [m for m in ("saves", "shares", "follows") if m not in signals]
    if missing:
        print(f"NOT IN THE EXPORT, OR EMPTY: {', '.join(missing)}")
    if signals[0] in FALLBACK:
        print("WEAK SIGNALS ONLY: none of saves, shares or follows was found.")
    no_text = sum(1 for p in posts if not p.get("text"))
    if no_text:
        print(f"POSTS WITHOUT TEXT: {no_text} of {len(posts)}. Topic and first line cannot be read for those.")
    if len(posts) < 20:
        print(f"SMALL SAMPLE: {len(posts)} posts. Treat every pattern as a guess to test.")
    print("\nRANKING")
    for i, p in enumerate(posts, 1):
        nums = ", ".join(f"{c} {p[c]:,.0f}" for c in COUNTS if c in p)
        label = p["first_line"][:110] or p.get("url", "")
        print(f"{i:>3}. [{p['score'] if p['score'] is not None else 'no score'}] {label} | {p.get('format', '?')} | {p.get('date', '?')} | {nums}")
    common = compare(posts)
    if common:
        print("\nBEST QUARTER AGAINST THE REST (counted, topic is for you to judge)")
        for t in common[:14]:
            print(f"  {t['trait']}: {t['value']}: {t['best']} against {t['rest']} ({t['gap']:+d} points)")
    if a.json:
        try:
            a.json.write_text(json.dumps({"signals": signals, "per": base, "read": seen, "notes": notes, "posts": posts, "traits": common}, indent=1, ensure_ascii=False), encoding="utf-8")
        except OSError as e:
            print(f"\nCould not write {a.json}: {e}")
            return 2
        print(f"\nWritten: {a.json}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
