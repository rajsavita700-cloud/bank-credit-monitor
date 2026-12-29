"""Bank credit monitor: fetch RBI's monthly sectoral credit files, check them, build tables.

Run:  python pipeline.py             fetch new releases, then rebuild
      python pipeline.py --offline   rebuild from files already in data/raw
"""
import datetime as dt
import re
import sys
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import urljoin

import openpyxl
import pandas as pd
import requests

DATA = Path(__file__).parent / "data"
RAW = DATA / "raw"
SITE = "https://rbi.org.in/Scripts/"
LISTING = SITE + "Data_Sectoral_Deployment.aspx"
# The listing page shows only recent releases, so older ones are named here (Jan-Mar 2026).
OLDER = [SITE + f"BS_PressReleaseDisplay.aspx?prid={i}" for i in (62301, 62467, 62660)]
HEADERS = {"User-Agent": "bank-credit-monitor (student portfolio project)"}
SECTORS = ["1", "2", "3", "4"]
TOLERANCE = 1.0  # Rs crore


# ---------- 1. Fetch ----------

def get(url):
    response = requests.get(url, headers=HEADERS, timeout=60)
    response.raise_for_status()
    return response


class Links(HTMLParser):
    """Collect (address, text) for every link, however the page writes its HTML."""

    def __init__(self, page):
        super().__init__()
        self.found, self.href, self.text = [], None, []
        self.feed(page)

    def handle_starttag(self, tag, attrs):
        if tag == "a":
            self.href, self.text = dict(attrs).get("href"), []

    def handle_data(self, data):
        self.text.append(data)

    def handle_endtag(self, tag):
        if tag == "a" and self.href:
            self.found.append((self.href, " ".join("".join(self.text).split())))
            self.href = None


def release_links(page):
    return list(dict.fromkeys(
        urljoin(LISTING, href) for href, text in Links(page).found
        if "prid=" in href and "Sectoral Deployment of Bank Credit" in text))


def excel_link(page):
    for href, _ in Links(page).found:
        if re.search(r"SIBC[^/]*\.xlsx$", href, re.I):
            return urljoin(LISTING, href)
    return None


def fetch():
    """Download any release file we do not already have."""
    RAW.mkdir(parents=True, exist_ok=True)
    listing = get(LISTING)
    releases = release_links(listing.text)
    if not releases:
        # print what came back, to tell a changed page from a blocked request
        title = re.search(r"<title[^>]*>(.*?)</title>", listing.text, re.I | re.S)
        links = [(h, t) for h, t in Links(listing.text).found if "prid" in h.lower()]
        raise SystemExit(
            f"No releases found.\nstatus={listing.status_code} length={len(listing.text)}\n"
            f"title={title.group(1).strip() if title else None}\n"
            f"release-style links={links[:3]}\nstart of page={listing.text[:300]!r}")
    for url in releases + OLDER:
        link = excel_link(get(url).text)
        if not link:
            raise SystemExit(f"No Excel link found on {url}")
        target = RAW / link.rsplit("/", 1)[1]
        if not target.exists():
            response = get(link)
            content = response.content
            if not content.startswith(b"PK"):  # every .xlsx is a zip file
                raise SystemExit(
                    f"{link} did not return an Excel file\n"
                    f"status={response.status_code} type={response.headers.get('content-type')} "
                    f"length={len(content)}\nstart={content[:400]!r}")
            target.write_bytes(content)
            print("downloaded", target.name)


# ---------- 2. Read one Excel file into a long table ----------

def as_date(value):
    if isinstance(value, dt.datetime):
        return value.date()
    match = re.match(r"\s*(\d{1,2})\.\s*([A-Za-z]{3})[a-z]*,?\s*(\d{4})", str(value))
    if not match:
        return None
    return dt.datetime.strptime(" ".join(match.groups()), "%d %b %Y").date()


def clean_name(text):
    text = " ".join(text.replace("of which,", "").split())
    return re.sub(r"(?<=[A-Za-z)\u201d])\d$", "", text)  # drop footnote numbers


def read_file(path):
    rows, growth = [], []
    book = openpyxl.load_workbook(path, data_only=True)
    for statement, sheet in enumerate(("Statement 1", "Statement 2"), start=1):
        dates, memo = None, False
        for cells in book[sheet].iter_rows(values_only=True):
            label, values = cells[0], cells[1:6]
            header = [as_date(v) for v in values]
            if label is None and all(header):
                dates = header
                continue
            if label and str(label).startswith("Priority Sector"):
                memo = True
                continue
            if not label or not all(isinstance(v, (int, float)) for v in values):
                continue
            label = str(label).strip()
            match = re.match(r"(\([ivx]+\)|I{1,3}\.|\d+(?:\.\d+)*\.?)\s+(.*)", label, re.S)
            if label.startswith("Industries ("):
                code, name = "2.total", "All industries"
            elif match:
                code, name = match.group(1).rstrip("."), clean_name(match.group(2))
            else:
                raise ValueError(f"{path.name}: unknown row '{label}'")
            if memo:
                code = "memo " + code  # priority sector rows overlap the others
            for date, value in zip(dates, values):
                rows.append((statement, code, name, date, float(value)))
            # column H (index 7) is RBI's own year-on-year growth
            growth.append((statement, code, values[2], values[4], cells[7]))
    table = pd.DataFrame(rows, columns=["statement", "code", "name", "date", "crore"])
    table["source_file"] = path.name
    return table, growth


# ---------- 3. Checks: any failure stops the run ----------

def check(path, table, growth):
    problems = []
    latest = table.date.max()
    now = table[table.date == latest].set_index(["statement", "code"]).crore

    needed = [(1, c) for c in ["III"] + SECTORS] + [(2, f"2.{i}") for i in range(1, 20)]
    missing = [key for key in needed if key not in now.index]
    if missing:
        return [f"{path.name}: missing rows {missing}"]

    for date, part in table.groupby("date"):
        v = part.set_index(["statement", "code"]).crore
        if (1, "1") not in v.index:
            continue  # bank-wide totals (rows I-III) sometimes use their own dates
        totals = {
            (1, "2"): [(1, f"2.{i}") for i in range(1, 4)],
            (1, "3"): [(1, f"3.{i}") for i in range(1, 11)],
            (1, "3.7"): [(1, "3.7.1"), (1, "3.7.2")],
            (1, "4"): [(1, f"4.{i}") for i in range(1, 10)],
            (2, "2.total"): [(2, f"2.{i}") for i in range(1, 20)],
        }
        for parent, children in totals.items():
            if parent not in v.index or any(c not in v.index for c in children):
                problems.append(f"{path.name} {date}: rows missing under {parent}")
            elif abs(v[parent] - sum(v[c] for c in children)) > TOLERANCE:
                problems.append(f"{path.name} {date}: parts of {parent} do not add up")

    for statement, code, before, after, rbi in growth:
        if before and isinstance(rbi, (int, float)) and abs((after / before - 1) * 100 - rbi) > 0.05:
            problems.append(f"{path.name}: growth for {code} differs from RBI's figure")
    if (table.crore < 0).any():
        problems.append(f"{path.name}: negative credit figure")
    return problems


# ---------- 4. Combine files and measure contributions ----------

def contributions(table):
    """Each sector's share of the year's credit growth, using one file's own comparison dates."""
    dates = sorted(table.date.unique())
    latest, year_ago = dates[-1], dates[-3]
    wide = table[(table.statement == 1) & table.code.isin(SECTORS)]
    wide = wide.pivot(index=["code", "name"], columns="date", values="crore")
    base = wide[year_ago].sum()
    return pd.DataFrame({
        "month": latest.strftime("%Y-%m"),
        "compared_with": year_ago,
        "sector": wide.index.get_level_values("name"),
        "growth_pct": ((wide[latest] / wide[year_ago] - 1) * 100).round(2).values,
        "contribution_pts": ((wide[latest] - wide[year_ago]) / base * 100).round(2).values,
    })


def build():
    files = sorted(RAW.glob("*.xlsx"))
    if not files:
        raise SystemExit("No files in data/raw")
    loaded, problems = [], []
    for path in files:
        table, growth = read_file(path)
        problems += check(path, table, growth)
        loaded.append(table)
    if problems:
        raise SystemExit("CHECKS FAILED\n" + "\n".join(problems))

    loaded.sort(key=lambda t: t.date.max())  # oldest release first, so newer figures win
    everything = pd.concat(loaded, ignore_index=True)
    key = ["statement", "code", "date"]

    spread = everything.groupby(key).crore.agg(["first", "last"]).reset_index()
    revisions = spread[(spread["last"] - spread["first"]).abs() > TOLERANCE]
    revisions = revisions.rename(columns={"first": "earlier_crore", "last": "revised_crore"})

    final = everything.drop_duplicates(key, keep="last").sort_values(key)
    shares = pd.concat([contributions(t) for t in loaded]).sort_values(["month", "sector"])

    DATA.mkdir(exist_ok=True)
    final.to_csv(DATA / "credit_long.csv", index=False)
    shares.to_csv(DATA / "contributions.csv", index=False)
    revisions.to_csv(DATA / "revisions.csv", index=False)
    print(f"OK: {len(files)} files, latest {final.date.max()}, {len(revisions)} revised figures")


if __name__ == "__main__":
    if "--offline" not in sys.argv:
        fetch()
    build()
