#!/usr/bin/env python3
"""Checks for the skill and its script. All companies and figures are made up.

usage: python3 -m unittest discover tests
"""
from __future__ import annotations

import io
import json
import re
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Tuple

ROOT = Path(__file__).resolve().parent.parent
RANK = ROOT / "scripts/rank_posts.py"


def run(script: Path, *args: Any) -> Tuple[int, str]:
    """Run a script the way a user's Claude would."""
    p = subprocess.run([sys.executable, str(script), *map(str, args)], capture_output=True, text=True, encoding="utf-8")
    if "Traceback" in p.stderr:
        raise AssertionError(p.stderr)
    return p.returncode, p.stdout


def xlsx(path: Path, sheets: Dict[str, List[List[Any]]]) -> None:
    """A minimal workbook, with text in the shared table as Excel writes it."""
    shared: List[str] = []
    main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    esc = lambda v: str(v).replace("&", "&amp;").replace("<", "&lt;")
    with zipfile.ZipFile(path, "w") as z:
        names, rels = "", ""
        for n, (name, rows) in enumerate(sheets.items(), 1):
            body = ""
            for r, row in enumerate(rows, 1):
                cells = ""
                for c, v in enumerate(row):
                    if v in ("", None):
                        continue
                    ref = f"{chr(65 + c)}{r}"
                    if isinstance(v, str):
                        shared.append(v)
                        cells += f'<c r="{ref}" t="s"><v>{len(shared) - 1}</v></c>'
                    else:
                        cells += f'<c r="{ref}"><v>{v}</v></c>'
                body += f'<row r="{r}">{cells}</row>'
            z.writestr(f"xl/worksheets/sheet{n}.xml", f"<worksheet {main}><sheetData>{body}</sheetData></worksheet>")
            names += f'<sheet name="{esc(name)}" sheetId="{n}" r:id="rId{n}"/>'
            rels += f'<Relationship Id="rId{n}" Target="worksheets/sheet{n}.xml"/>'
        z.writestr("xl/workbook.xml", f'<workbook {main} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>{names}</sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rels}</Relationships>')
        z.writestr("xl/sharedStrings.xml", f"<sst {main}>" + "".join(f"<si><t>{esc(s)}</t></si>" for s in shared) + "</sst>")


class Base(unittest.TestCase):
    """A clean folder per test."""

    def setUp(self) -> None:
        self._dir = tempfile.TemporaryDirectory()
        self.dir = Path(self._dir.name)

    def tearDown(self) -> None:
        self._dir.cleanup()

    def put(self, name: str, text: str, encoding: str = "utf-8") -> Path:
        """Write a file into the test folder."""
        p = self.dir / name
        p.write_bytes(text.encode(encoding))
        return p


class RankPosts(Base):
    """post-planner"""

    def ranked(self, *args: Any) -> Dict[str, Any]:
        """Run and return the JSON."""
        out = self.dir / "out.json"
        code, text = run(RANK, *args, "--json", out)
        self.assertEqual(code, 0, text)
        return json.loads(out.read_text(encoding="utf-8"))

    def test_example_ranks_on_saves_shares_follows_per_reach(self) -> None:
        d = self.ranked(ROOT / "examples/posts.csv")
        self.assertEqual(len(d["posts"]), 50)
        self.assertEqual((d["signals"], d["per"]), (["saves", "shares", "follows"], "reach"))
        scores = [p["score"] for p in d["posts"]]
        self.assertEqual(scores, sorted(scores, reverse=True))

    def test_reach_decides_not_the_raw_number(self) -> None:
        f = self.put("a.csv", "Description,Reach,Saves\nBig,10000,20\nSmall,100,10\n")
        self.assertEqual(self.ranked(f)["posts"][0]["text"], "Small")

    def test_semicolons_dutch_names_and_dotted_thousands(self) -> None:
        f = self.put("nl.csv", "Beschrijving;Datum;Bereik;Opgeslagen;Gedeeld\n\"Wat kost het?\nMeer\";13-02-2026;1.234;12;3\nTwee;01-03-2026;2.000;1;0\n", "utf-8-sig")
        d = self.ranked(f)
        self.assertEqual(d["posts"][0]["reach"], 1234)
        self.assertEqual(d["posts"][0]["date"], "2026-02-13")
        self.assertEqual(d["posts"][0]["first_line"], "Wat kost het?")

    def test_utf16_with_tabs(self) -> None:
        f = self.put("t.csv", "Post title\tImpressions\tReposts\nOne\t100\t3\nTwo\t100\t1\n", "utf-16")
        self.assertEqual(self.ranked(f)["signals"], ["reposts"])

    def test_missing_saves_is_said_not_invented(self) -> None:
        f = self.put("m.csv", "Post title,Impressions,Likes,Comments\nOne,100,3,1\nTwo,100,1,0\n")
        code, text = run(RANK, f)
        self.assertEqual(code, 0)
        self.assertIn("NOT IN THE EXPORT, OR EMPTY: saves, shares, follows", text)
        self.assertIn("WEAK SIGNALS ONLY", text)

    def test_column_named_by_hand(self) -> None:
        f = self.put("h.csv", "Description,Reach,Bewaard door\nOne,100,1\nTwo,100,9\n")
        self.assertNotIn("saves", run(RANK, f)[1].split("NOT RANKED")[0].split("understood:")[1].split("\n")[0])
        self.assertEqual(self.ranked(f, "--map", "saves=Bewaard door")["posts"][0]["text"], "Two")

    def test_workbook_with_two_tables_side_by_side_joins_with_texts(self) -> None:
        u = "https://www.linkedin.com/feed/update/urn:li:activity:70000000000000000{:02d}"
        rows: List[List[Any]] = [["Maximum of 50 posts available"], [], ["Post URL", "Post publish date", "Engagements", "", "Post URL", "Post publish date", "Impressions"]]
        rows += [[u.format(i), "1/14/2026", i * 3, "", u.format(9 - i), "1/14/2026", 1000] for i in range(1, 9)]
        xlsx(self.dir / "li.xlsx", {"DISCOVERY": [["Overall", "x"]], "TOP POSTS": rows})
        shares = self.put("Shares.csv", "Date,ShareLink,ShareCommentary\n" + "".join(f"2026-01-14 08:00:00,{u.format(i)},Text {i}\n" for i in range(1, 9)))
        d = self.ranked(self.dir / "li.xlsx", shares)
        self.assertEqual(len(d["posts"]), 8)
        self.assertEqual(d["posts"][0]["text"], "Text 8")
        self.assertEqual(d["posts"][0]["impressions" if "impressions" in d["posts"][0] else "views"], 1000)

    def test_excel_day_numbers(self) -> None:
        xlsx(self.dir / "d.xlsx", {"All": [["Post title", "Created date", "Views", "Reposts"], ["A & B", 46030, 100, 2], ["C", 46031, 100, 1]]})
        d = self.ranked(self.dir / "d.xlsx")
        self.assertEqual((d["posts"][0]["text"], d["posts"][0]["date"]), ("A & B", "2026-01-08"))

    def test_last_keeps_the_newest(self) -> None:
        f = self.put("l.csv", "Description,Date,Reach,Saves\nOld,2025-01-01,10,9\nNew,2026-01-01,10,1\nNewer,2026-02-01,10,2\n")
        self.assertEqual({p["text"] for p in self.ranked(f, "--last", "2")["posts"]}, {"New", "Newer"})

    def test_bad_files_get_a_plain_message(self) -> None:
        old = self.dir / "old.xls"
        old.write_bytes(b"\xd0\xcf\x11\xe0" + b"0" * 50)
        for f, words in ((old, "save it as .xlsx"), (self.put("e.csv", ""), "No table with posts"), (self.put("x.csv", "a,b\n1,2\n"), "No table with posts"),
                         (self.dir / "none.csv", "Could not read"), (self.put("h.csv", "Description,Saves\n"), "No table with posts")):
            code, text = run(RANK, f)
            self.assertEqual(code, 2, text)
            self.assertIn(words, text)

    def test_numbers_and_newest_with_a_longer_text_archive(self) -> None:
        li = "https://www.linkedin.com/feed/update/urn:li:{}:{}"
        ms = lambda i: (1767225600000 + i * 86400000) << 22
        a = self.put("a.csv", "Post URL,Post publish date,Impressions,Reposts\n" + "".join(f"{li.format('activity', ms(i) + 5)},{1 + i // 28}/{1 + i % 28}/2026,100,{i}\n" for i in range(50)))
        s = self.put("Shares.csv", "Date,ShareLink,ShareCommentary\n" + "".join(f"2027-01-01 08:00:00,{li.format('share', ms(i) + (900 << 22))},Text {i}\n" for i in range(350)))
        d = self.ranked(a, s, "--last", "50")
        self.assertEqual((len(d["posts"]), d["posts"][0]["text"], d["signals"]), (50, "Text 49", ["reposts"]))
        self.assertTrue(all(p["text"] == f"Text {int(p['reposts'])}" for p in d["posts"]))

    def test_dates_in_words_and_unreadable_dates(self) -> None:
        for old, new in (("5 okt 2025", "6 nov 2025"), ("2025/01/01", "2026/01/01"), ("Jan 5, 2025", "Feb 1, 2026"), ("3. M\u00e4rz 2025", "1. Mai 2025"), ("5 de enero de 2025", "6 de enero de 2025")):
            f = self.put("d.csv", f'Description,Date,Reach,Saves\nOld,"{old}",10,9\nNew,"{new}",10,1\n')
            self.assertEqual([p["text"] for p in self.ranked(f, "--last", "1")["posts"]], ["New"], old)
        f = self.put("d.csv", "Description,Date,Reach,Saves\nA,someday,10,9\nB,2026-01-01,10,1\n")
        self.assertIn("NEWEST 1 NOT CERTAIN", run(RANK, f, "--last", "1")[1])

    def test_rounded_and_short_ids_do_not_merge(self) -> None:
        f = self.put("r.csv", "Post ID,Description,Reach,Saves\n1.79E+17,A,10,1\n1.79E+17,B,10,2\n1.79E+17,C,10,3\n")
        self.assertEqual(len(self.ranked(f)["posts"]), 3)
        w = [self.put(f"w{n}.csv", f"Post ID,Description,Reach,Saves\n1,{a},10,1\n2,{b},10,2\n") for n, a, b in ((1, "Mon", "Tue"), (2, "Wed", "Thu"))]
        self.assertEqual(len(self.ranked(*w)["posts"]), 4)

    def test_texts_go_to_the_right_post(self) -> None:
        li = lambda kind, minute: f"https://www.linkedin.com/feed/update/urn:li:{kind}:{(1767254400000 + minute * 60000) << 22}"
        head, archive = "Post URL,Date,Impressions,Reposts\n", "ShareLink,Date,ShareCommentary\n"

        def texts(numbers: str, shares: str) -> List[str]:
            d = self.ranked(self.put("n.csv", head + numbers), self.put("s.csv", archive + shares))
            return [p.get("text", "") for p in sorted(d["posts"], key=lambda p: p["reposts"])]

        self.assertEqual(texts(f"{li('activity', 0)},2026-01-01,100,1\n", f"{li('share', 720)},2026-01-01,Evening\n"), [""])
        self.assertEqual(texts(f"{li('activity', 0)},2026-01-01,100,1\n{li('activity', 5)},2026-01-01,100,2\n", f"{li('share', 5)},2026-01-01,Second\n"), ["", "Second"])
        self.assertEqual(texts("https://www.instagram.com/p/a/,2026-01-01,100,1\n", f"{li('share', 0)},2026-01-01,Other\n"), [""])
        self.assertEqual(texts("https://www.linkedin.com/posts/a,2026-01-01,100,1\n", f"{li('share', 0)},2026-01-01,Mine\n"), ["Mine"])

    def test_no_post_disappears(self) -> None:
        f = self.put("e.csv", "Description,Reach,Saves\n\U0001F389\U0001F389,10,1\n\U0001F525,10,2\n\u65e5\u672c\u8a9e,10,3\n\u043f\u0440\u0438\u0432\u0435\u0442,10,4\nNew kitchen,10,5\nNew kitchen,10,90\n")
        self.assertEqual(len(self.ranked(f)["posts"]), 6)

    def test_number_styles(self) -> None:
        f = self.put("n.csv", 'Description;Reach;Saves\nA;12,345;1\nB;1,23,456;2\nC;1.234,5;3\nD;1\u2019234;4\nE;1.2K;5\n')
        self.assertEqual({p["text"]: p["reach"] for p in self.ranked(f)["posts"]}, {"A": 12345, "B": 123456, "C": 1234.5, "D": 1234, "E": 1200})
        self.assertIn("NOT READABLE: 2 cells in saves", run(RANK, self.put("p.csv", "Description,Reach,Saves\nA,10,5%\nB,10,3%\n"))[1])

    def test_old_line_endings_long_cells_and_wrong_names(self) -> None:
        self.assertEqual(len(self.ranked(self.put("cr.csv", "Description,Reach,Saves\rA,10,1\rB,10,2\r"))["posts"]), 2)
        self.assertEqual(run(RANK, self.put("l.csv", f"Description,Reach,Saves\n{'x' * 200000},10,1\nB,10,2\n"))[0], 0)
        f = self.put("w.csv", "Description,Reach,Saves\nA,10,1\nB,10,2\n")
        self.assertIn("not in the file", run(RANK, f, "--map", "saves=Nope")[1])
        self.assertEqual(run(RANK, f, "--map", "saves")[0], 2)
        self.assertEqual(run(RANK, f, "--json", self.dir / "none" / "x.json")[0], 2)

    def test_zero_reach_and_one_post(self) -> None:
        self.assertEqual(run(RANK, self.put("z.csv", "Description,Reach,Saves\nA,0,0\nB,0,3\n"))[0], 0)
        self.assertEqual(run(RANK, self.put("o.csv", "Description,Reach,Saves\nA,10,1\n"))[0], 0)


class Repo(unittest.TestCase):
    """The repository itself."""

    def test_skill_file_follows_the_upload_rules(self) -> None:
        body = (ROOT / "SKILL.md").read_text(encoding="utf-8")
        head = body.split("---\n")[1]
        self.assertEqual(re.search(r"^name: (.+)$", head, re.M).group(1), "post-planner")
        text = re.search(r"^description: (.+)$", head, re.M).group(1)
        self.assertLessEqual(len(text), 1024)
        self.assertNotRegex(text, r"[<>]")
        for link in re.findall(r"\]\((references/[^)]+)\)", body):
            self.assertTrue((ROOT / link).exists(), link)

    def test_downloads_match_the_skill(self) -> None:
        sys.path.insert(0, str(ROOT / "tools"))
        import package  # noqa: PLC0415

        with zipfile.ZipFile(io.BytesIO(package.pack())) as z:
            want = {n: z.read(n) for n in z.namelist()}
        self.assertIn("post-planner/SKILL.md", want)
        for ending in ("zip", "skill"):
            with zipfile.ZipFile(ROOT / f"post-planner.{ending}") as z:
                self.assertEqual({n: z.read(n) for n in z.namelist()}, want)


if __name__ == "__main__":
    unittest.main()
