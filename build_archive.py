#!/usr/bin/env python3
"""
build_archive.py — Beer Fund / The Fund (2002-2026) Archive Builder

Parses and merges:
  1. Excel standings & financials summary (*.xlsx in repo root)
  2. Yahoo Fantasy HTML snapshots (data/yahoo_html/*.json; supports single- and multi-season files)
  3. Sleeper API exports (data/sleeper/20*.json + data/sleeper/players_nfl.json)

Outputs a clean, frontend-ready `league_data.json` (excluding raw HTML and personal emails)
designed for a static FFPL-style fantasy football archive site on GitHub Pages.

Uses only the Python standard library (zero external dependencies).
"""

from __future__ import annotations

import argparse
import html as html_lib
import json
import re
import statistics
import struct
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import datetime, timezone
from html.parser import HTMLParser
from pathlib import Path
from typing import Any


# ---------------------------------------------------------------------------
# Canonical Owner Resolution Maps
# (Emails are used strictly internally for matching and are NEVER emitted.)
# ---------------------------------------------------------------------------

YAHOO_PROFILE_TO_OWNER: dict[str, str] = {
    "taylorbaumgart1": "taylor",
    "carolinacatdad1": "dan",
    "stevebomb1": "stephen",
    "rogers4322": "rogers",
    "lewis38864": "chip",
    "harvey16446": "trey",
    "matt353993": "matt",
    "carltontroscla1": "carly",
    "david300332": "dave",
    "jag713": "jimmy",
    "eric358092": "eric",
    "trevar92": "trevar",
}

EMAIL_TO_OWNER: dict[str, str] = {
    "taylor.baumgartner@gmail.com": "taylor",
    "dcpuryear@yahoo.com": "dan",
    "stephen.baumgartner@gmail.com": "stephen",
    "brogersk@yahoo.com": "rogers",
    "chipjames1@gmail.com": "chip",
    "harvey_wages@yahoo.com": "trey",
    "matthew_lyon@yahoo.com": "matt",
    "carltros@yahoo.com": "carly",
    "dfoldy@gmail.com": "dave",
    "jimmygarrett@me.com": "jimmy",
    "7eseme@gmail.com": "eric",
    "trevarakins@yahoo.com": "trevar",
    "wgauburn@yahoo.com": "will",
}

SLEEPER_USER_TO_OWNER: dict[str, str] = {
    "1124783046886150144": "taylor",       # tayloringermany
    "1131271607324028928": "dan",          # dcpuryear
    "867806201600217088": "stephen",       # steviebeans
    "1131220351125512192": "rogers",       # RogerstheKing
    "1131416605226991616": "trey",         # twages
    "1131326954269057024": "matt",         # mattymcgee
    "1131395730108760064": "carly",        # Carltros
    "1130962873158733824": "dave",         # Dontgochangin
    "1131247852547846144": "jimmy",        # JAG2704
    "1131455034044116992": "eric",              # eseme
    "1262068929421905920": "william_richard",   # Willumz19 (William/Richard)
    "1207728230681808896": "william_richard",   # richard1319 (co-owner)
    "1263489181166878720": "owen",              # MagikMeatball (Owen)
}

SLEEPER_DISPLAY_TO_OWNER: dict[str, str] = {
    "tayloringermany": "taylor",
    "dcpuryear": "dan",
    "steviebeans": "stephen",
    "rogerstheking": "rogers",
    "twages": "trey",
    "mattymcgee": "matt",
    "carltros": "carly",
    "dontgochangin": "dave",
    "jag2704": "jimmy",
    "eseme": "eric",
    "willumz19": "william_richard",
    "richard1319": "william_richard",
    "magikmeatball": "owen",
}

KNOWN_TEAM_NAME_TO_OWNER: dict[str, str] = {
    "bling kong": "taylor",
    "lords of the bling": "taylor",
    "dear diary - jackpot": "taylor",
    "return of the bling": "taylor",
    "the bling and eye": "taylor",
    "carolina catdaddy": "dan",
    "fo shizzle my nizzle": "dan",
    "huggy bear": "dan",
    "ron mexico": "dan",
    "pimp juice": "dan",
    "blunder fasciitis": "stephen",
    "tri-lambs": "stephen",
    "let's go blunder": "stephen",
    "bawitdablunder": "stephen",
    "trey mcblunder": "stephen",
    "blunder king": "stephen",
    "alabama blunderheads": "stephen",
    "blunderheads": "stephen",
    "blunderectomy": "stephen",
    "blunderstorm": "stephen",
    "buckhead bruisers": "rogers",
    "fear of the unknown": "rogers",
    "mind the gap": "rogers",
    "new beginnings": "rogers",
    "rox": "rogers",
    "king rox": "rogers",
    "rox returns": "rogers",
    "clarret's vest": "rogers",
    "dr. jellyfinger": "chip",
    "suck me beautiful": "chip",
    "the 99 rams": "chip",
    "show me ya tds": "trey",
    "show me ya td's": "trey",
    "hot chubb time machine": "trey",
    "tasty little bitches": "trey",
    "chicos bail bonds": "trey",
    "skillz that killz": "trey",
    "charlestown chiefs": "trey",
    "permian panthers": "trey",
    "shake and bake": "trey",
    "'54 milan indians": "trey",
    "tennessee studs": "matt",
    "feeling dangerous": "matt",
    "slooow live drafters": "matt",
    "los muertos conejos": "carly",
    "conejos": "carly",
    "big stoopid losers": "carly",
    "dead rabbits": "carly",
    "crimea beach party": "dave",
    "the mighty nein": "dave",
    "theres two os in 'goose' boys": "dave",
    "wooderson wolves": "dave",
    "las vegas goodspeeds": "dave",
    "greg": "dave",
    "taleban": "dave",
    "islamic alcoholics": "dave",
    "holland hashers": "dave",
    "bad lieutenants": "krekel",
    "the robots": "jimmy",
    "no robots no peace": "jimmy",
    "the robot variant": "jimmy",
    "robot 50.0": "jimmy",
    "raygun's robots": "jimmy",
    "robot alcatraz": "jimmy",
    "fourth and robot": "jimmy",
    "really mean robots": "jimmy",
    "even meaner robots": "jimmy",
    "robots v 3.0": "jimmy",
    "good-looking robots": "jimmy",
    "ninja-cobra robots": "jimmy",
    "boats and hoes": "will",
    "bad newz midgetz": "will",
    "fourteener": "eric",
    "fourteener!": "eric",
    "shine": "eric",
    "new retirement plan": "eric",
    "white lightin'": "eric",
    "4th and 20": "trevar",
    "folkston fockers": "joe",
    "generals": "lee",
    "heartbreak hotel": "mike",
    "nixing the competition": "william_richard",
    "magik meatballs": "owen",
}

# Seasons where the master Excel workbook explicitly overrides Yahoo playoff/championship outcomes
EXCEL_AUTHORITATIVE_PLAYOFF_OVERRIDES: dict[int, str] = {
    2003: (
        "2003 championship and playoff finishes follow Beer Fund Standings Summary 2002-2025.xls "
        "(Taylor 1st, Jimmy 2nd, Chip 3rd). Yahoo's 2003 bracket, champion, and playoff seeding "
        "are non-authoritative."
    ),
}


# ---------------------------------------------------------------------------
# Generic Helpers
# ---------------------------------------------------------------------------

def slugify(text: str) -> str:
    s = re.sub(r"[^a-z0-9]+", "_", text.strip().lower()).strip("_")
    return s or "unknown"


def clean_text(raw: str) -> str:
    """Decode HTML entities, strip Yahoo private-use icon glyphs, normalize spaces."""
    if not raw:
        return ""
    s = html_lib.unescape(raw)
    # Remove Unicode Private Use Area characters (Yahoo icon font glyphs like \ue035)
    s = re.sub(r"[\ue000-\uf8ff]", "", s)
    s = s.replace("\xa0", " ")
    return " ".join(s.split()).strip()


def strip_tags(fragment: str) -> str:
    return clean_text(re.sub(r"<[^>]+>", " ", fragment))


def load_json_any_encoding(path: Path) -> Any:
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return json.loads(raw.decode(enc))
        except Exception:
            continue
    raise RuntimeError(f"Unable to decode JSON file: {path}")


def safe_float(val: Any) -> float | None:
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return round(float(val), 2)
    s = str(val).strip().replace("$", "").replace(",", "")
    if not s or s in ("-", "–", "—", "N/A", "Bye"):
        return None
    try:
        return round(float(s), 2)
    except ValueError:
        return None


def safe_int(val: Any) -> int | None:
    f = safe_float(val)
    return int(round(f)) if f is not None else None


def col_to_index(col: str) -> int:
    n = 0
    for ch in col:
        n = n * 26 + (ord(ch) - ord("A") + 1)
    return n


# ---------------------------------------------------------------------------
# 1. Excel Parser (pure stdlib: supports both .xlsx OOXML and .xls OLE2/BIFF8)
# ---------------------------------------------------------------------------

BIFF8_DEFAULT_PALETTE: dict[int, str] = {
    8: "000000", 9: "FFFFFF", 10: "FF0000", 11: "00FF00", 12: "0000FF", 13: "FFFF00",
    14: "FF00FF", 15: "00FFFF", 16: "800000", 17: "008000", 18: "000080", 19: "808000",
    20: "800080", 21: "008080", 22: "C0C0C0", 23: "808080", 64: "FFFFFF", 65: "FFFFFF",
}

PLAYOFF_SHADE_RGBS = {"FFD8D8D8", "FFC0C0C0"}

# Placeholder league-name values in Excel row 3 that represent "no custom annual theme set"
PLACEHOLDER_THEMES = {"fund est. 2002", "the fund est. 2002"}


def normalize_theme(raw: str | None) -> str | None:
    cleaned = clean_text(str(raw or ""))
    if not cleaned or cleaned.lower() in PLACEHOLDER_THEMES:
        return None
    return cleaned


def index_to_col(idx: int) -> str:
    """Convert 1-based column index to Excel column letters (1 -> A, 27 -> AA)."""
    out = []
    n = idx
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out.append(chr(ord("A") + rem))
    return "".join(reversed(out))


def find_newest_workbook(root_dir: Path) -> Path:
    """Auto-pick the newest Excel standings workbook (*.xlsx or *.xls) in root_dir."""
    candidates = [
        p for p in root_dir.iterdir()
        if p.is_file()
        and p.suffix.lower() in (".xlsx", ".xls")
        and not p.name.startswith("~$")
    ]
    if not candidates:
        raise FileNotFoundError(f"No .xlsx or .xls summary workbook found in {root_dir}")
    # Pick newest by modification time (tie-break: .xlsx over .xls, then filename)
    candidates.sort(key=lambda p: (p.stat().st_mtime, 1 if p.suffix.lower() == ".xlsx" else 0, p.name), reverse=True)
    return candidates[0]


def _read_xlsx_rows(xlsx_path: Path) -> dict[int, dict[str, tuple[Any, str]]]:
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(xlsx_path) as zf:
        sheet_xml = ET.fromstring(zf.read("xl/worksheets/sheet1.xml"))
        ss_xml = ET.fromstring(zf.read("xl/sharedStrings.xml"))
        styles_xml = ET.fromstring(zf.read("xl/styles.xml"))

    shared_strings = [
        "".join(t.text or "" for t in si.findall(".//m:t", ns))
        for si in ss_xml.findall("m:si", ns)
    ]

    fills: list[str] = []
    for fill in styles_xml.findall("m:fills/m:fill", ns):
        fg = fill.find("m:patternFill/m:fgColor", ns)
        fills.append(fg.attrib.get("rgb", "") if fg is not None else "")

    xf_fills: list[str] = []
    for xf in styles_xml.findall("m:cellXfs/m:xf", ns):
        fid = int(xf.attrib.get("fillId", 0))
        xf_fills.append(fills[fid] if fid < len(fills) else "")

    rows: dict[int, dict[str, tuple[Any, str]]] = {}
    for row_el in sheet_xml.findall(".//m:sheetData/m:row", ns):
        rnum = int(row_el.attrib["r"])
        rows[rnum] = {}
        for c_el in row_el.findall("m:c", ns):
            ref = c_el.attrib["r"]
            col = re.match(r"[A-Z]+", ref).group(0)
            cell_type = c_el.attrib.get("t")
            style_idx = int(c_el.attrib.get("s", 0))
            fill_rgb = xf_fills[style_idx] if style_idx < len(xf_fills) else ""
            v_el = c_el.find("m:v", ns)
            val: Any = None
            if v_el is not None and v_el.text is not None:
                if cell_type == "s":
                    val = shared_strings[int(v_el.text)]
                elif cell_type == "str":
                    val = v_el.text
                else:
                    try:
                        f = float(v_el.text)
                        val = int(f) if f.is_integer() else round(f, 4)
                    except ValueError:
                        val = v_el.text
            rows[rnum][col] = (val, fill_rgb)
    return rows


def _read_ole2_workbook_stream(data: bytes) -> bytes:
    if data[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise ValueError("Not a valid OLE2 .xls compound document")
    sec_shift = struct.unpack_from("<H", data, 30)[0]
    mini_shift = struct.unpack_from("<H", data, 32)[0]
    sec_size = 1 << sec_shift
    mini_size = 1 << mini_shift
    first_dir_sec = struct.unpack_from("<i", data, 48)[0]
    mini_cutoff = struct.unpack_from("<I", data, 56)[0]
    first_minifat_sec = struct.unpack_from("<i", data, 60)[0]
    first_difat_sec = struct.unpack_from("<i", data, 68)[0]
    num_difat_secs = struct.unpack_from("<I", data, 72)[0]

    def read_sec(sid: int) -> bytes:
        off = (sid + 1) * sec_size
        return data[off:off + sec_size]

    fat_sids = [x for x in struct.unpack_from("<109i", data, 76) if x >= 0]
    difat_sid = first_difat_sec
    for _ in range(num_difat_secs):
        if difat_sid < 0:
            break
        buf = read_sec(difat_sid)
        cnt = sec_size // 4 - 1
        vals = struct.unpack_from(f"<{cnt}i", buf, 0)
        fat_sids.extend(x for x in vals if x >= 0)
        difat_sid = struct.unpack_from("<i", buf, cnt * 4)[0]

    fat: list[int] = []
    per_sec = sec_size // 4
    for sid in fat_sids:
        fat.extend(struct.unpack_from(f"<{per_sec}i", read_sec(sid), 0))

    def read_chain(start_sid: int) -> bytes:
        out = bytearray()
        sid = start_sid
        seen: set[int] = set()
        while sid >= 0 and sid not in seen and sid < len(fat):
            seen.add(sid)
            out.extend(read_sec(sid))
            sid = fat[sid]
        return bytes(out)

    dir_bytes = read_chain(first_dir_sec)
    entries = []
    for off in range(0, len(dir_bytes), 128):
        ent = dir_bytes[off:off + 128]
        if len(ent) < 128:
            break
        name_len = struct.unpack_from("<H", ent, 64)[0]
        obj_type = ent[66]
        if obj_type == 0 or name_len < 2:
            continue
        name = ent[:name_len - 2].decode("utf-16le", errors="replace")
        start_sid = struct.unpack_from("<i", ent, 116)[0]
        stream_size = struct.unpack_from("<I", ent, 120)[0]
        entries.append((name, obj_type, start_sid, stream_size))

    root_entry = next((e for e in entries if e[1] == 5), None)
    wb_entry = next((e for e in entries if e[0].lower() in ("workbook", "book")), None)
    if not wb_entry:
        raise ValueError("Workbook stream not found in .xls file")

    _, _, start_sid, stream_size = wb_entry
    if stream_size < mini_cutoff and root_entry is not None:
        mini_stream = read_chain(root_entry[2])
        minifat_bytes = read_chain(first_minifat_sec) if first_minifat_sec >= 0 else b""
        minifat = list(struct.unpack(f"<{len(minifat_bytes) // 4}i", minifat_bytes))
        out = bytearray()
        sid = start_sid
        seen = set()
        while sid >= 0 and sid not in seen and sid < len(minifat):
            seen.add(sid)
            out.extend(mini_stream[sid * mini_size:(sid + 1) * mini_size])
            sid = minifat[sid]
        return bytes(out[:stream_size])
    return read_chain(start_sid)[:stream_size]


def _decode_biff8_rk(rk: int) -> int | float:
    is_div100 = bool(rk & 1)
    is_int = bool(rk & 2)
    if is_int:
        val = float(rk >> 2)
    else:
        val = struct.unpack("<d", struct.pack("<II", 0, rk & 0xFFFFFFFC))[0]
    if is_div100:
        val /= 100.0
    return int(val) if val.is_integer() else round(val, 4)


def _read_xls_rows(xls_path: Path) -> dict[int, dict[str, tuple[Any, str]]]:
    stream = _read_ole2_workbook_stream(xls_path.read_bytes())
    records: list[tuple[int, bytes]] = []
    pos = 0
    n = len(stream)
    while pos + 4 <= n:
        rid, rlen = struct.unpack_from("<HH", stream, pos)
        pos += 4
        records.append((rid, stream[pos:pos + rlen]))
        pos += rlen

    palette = dict(BIFF8_DEFAULT_PALETTE)
    xfs: list[str] = []
    sst: list[str] = []

    def parse_sst_chunks(chunks: list[bytes]) -> list[str]:
        if not chunks:
            return []
        ci = 0
        off = 8
        total_unique = struct.unpack_from("<I", chunks[0], 4)[0]
        strings: list[str] = []
        for _ in range(total_unique):
            if off >= len(chunks[ci]):
                ci += 1
                off = 0
            if ci >= len(chunks):
                break
            cch = struct.unpack_from("<H", chunks[ci], off)[0]
            off += 2
            flags = chunks[ci][off]
            off += 1
            is_utf16 = bool(flags & 0x01)
            has_ext = bool(flags & 0x04)
            has_rt = bool(flags & 0x08)
            rt_runs = struct.unpack_from("<H", chunks[ci], off)[0] if has_rt else 0
            if has_rt:
                off += 2
            ext_len = struct.unpack_from("<I", chunks[ci], off)[0] if has_ext else 0
            if has_ext:
                off += 4

            parts: list[str] = []
            rem = cch
            while rem > 0 and ci < len(chunks):
                avail = len(chunks[ci]) - off
                if avail <= 0:
                    ci += 1
                    if ci >= len(chunks):
                        break
                    is_utf16 = bool(chunks[ci][0] & 0x01)
                    off = 1
                    avail = len(chunks[ci]) - off
                step = 2 if is_utf16 else 1
                take = min(rem, avail // step)
                parts.append(chunks[ci][off:off + take * step].decode("utf-16le" if is_utf16 else "latin-1"))
                off += take * step
                rem -= take
            strings.append("".join(parts))

            skip = rt_runs * 4 + ext_len
            while skip > 0 and ci < len(chunks):
                avail = len(chunks[ci]) - off
                if avail >= skip:
                    off += skip
                    skip = 0
                else:
                    skip -= avail
                    ci += 1
                    off = 0
        return strings

    rows: dict[int, dict[str, tuple[Any, str]]] = {}
    substream = -1
    i = 0
    while i < len(records):
        rid, payload = records[i]
        if rid == 0x0809:
            bof_type = struct.unpack_from("<H", payload, 2)[0]
            if bof_type == 0x0005:
                substream = 0
            elif bof_type == 0x0010 and substream == 0:
                substream = 1
            elif substream == 1:
                break
        elif rid == 0x000A and substream == 1:
            break
        elif substream == 0:
            if rid == 0x0092 and len(payload) >= 2:
                ccv = struct.unpack_from("<H", payload, 0)[0]
                for idx in range(ccv):
                    r_b, g_b, b_b = payload[2 + idx * 4:2 + idx * 4 + 3]
                    palette[8 + idx] = f"{r_b:02X}{g_b:02X}{b_b:02X}"
            elif rid == 0x00E0 and len(payload) >= 20:
                fls = (struct.unpack_from("<I", payload, 14)[0] >> 26) & 0x3F
                icv_fore = struct.unpack_from("<H", payload, 18)[0] & 0x7F
                rgb = ("FF" + palette[icv_fore]) if (fls != 0 and icv_fore in palette) else ""
                xfs.append(rgb)
            elif rid == 0x00FC:
                chunks = [payload]
                while i + 1 < len(records) and records[i + 1][0] == 0x003C:
                    i += 1
                    chunks.append(records[i][1])
                sst = parse_sst_chunks(chunks)
        elif substream == 1:
            def put(r0: int, c0: int, val: Any, xf: int) -> None:
                r1 = r0 + 1
                col = index_to_col(c0 + 1)
                rows.setdefault(r1, {})[col] = (val, xfs[xf] if xf < len(xfs) else "")

            if rid == 0x00FD and len(payload) >= 10:  # LABELSST
                r, c, xf, sidx = struct.unpack_from("<HHHI", payload, 0)
                put(r, c, sst[sidx] if sidx < len(sst) else "", xf)
            elif rid == 0x0204 and len(payload) >= 9:  # LABEL
                r, c, xf, cch = struct.unpack_from("<HHHH", payload, 0)
                is_u16 = bool(payload[8] & 0x01)
                s_val = payload[9:9 + cch * (2 if is_u16 else 1)].decode("utf-16le" if is_u16 else "latin-1")
                put(r, c, s_val, xf)
            elif rid == 0x0203 and len(payload) >= 14:  # NUMBER
                r, c, xf, num = struct.unpack_from("<HHHd", payload, 0)
                put(r, c, int(num) if num.is_integer() else round(num, 4), xf)
            elif rid == 0x027E and len(payload) >= 10:  # RK
                r, c, xf, rk = struct.unpack_from("<HHHI", payload, 0)
                put(r, c, _decode_biff8_rk(rk), xf)
            elif rid == 0x00BD and len(payload) >= 6:  # MULRK
                r, c_first = struct.unpack_from("<HH", payload, 0)
                c_last = struct.unpack_from("<H", payload, len(payload) - 2)[0]
                off = 4
                for c in range(c_first, c_last + 1):
                    xf, rk = struct.unpack_from("<HI", payload, off)
                    off += 6
                    put(r, c, _decode_biff8_rk(rk), xf)
            elif rid == 0x0006 and len(payload) >= 14:  # FORMULA
                r, c, xf = struct.unpack_from("<HHH", payload, 0)
                res_bytes = payload[6:14]
                if res_bytes[6:8] == b"\xff\xff":
                    val: Any = None
                    if res_bytes[0] == 0 and i + 1 < len(records) and records[i + 1][0] == 0x0207:
                        sp = records[i + 1][1]
                        cch = struct.unpack_from("<H", sp, 0)[0]
                        is_u16 = bool(sp[2] & 0x01)
                        val = sp[3:3 + cch * (2 if is_u16 else 1)].decode("utf-16le" if is_u16 else "latin-1")
                else:
                    num = struct.unpack("<d", res_bytes)[0]
                    val = int(num) if num.is_integer() else round(num, 4)
                put(r, c, val, xf)
        i += 1
    return rows


def parse_excel_summary(wb_path: Path) -> dict[str, Any]:
    """Parse the canonical Beer Fund Standings Summary workbook (.xlsx or .xls)."""
    if wb_path.suffix.lower() == ".xls":
        rows = _read_xls_rows(wb_path)
    else:
        rows = _read_xlsx_rows(wb_path)

    def cell_val(rnum: int, col: str) -> Any:
        return rows.get(rnum, {}).get(col, (None, ""))[0]

    def cell_fill(rnum: int, col: str) -> str:
        return rows.get(rnum, {}).get(col, (None, ""))[1]

    # Identify year columns from row 2 (plus adjacent column if row 3 has a theme/label)
    year_cols: list[tuple[int, str]] = []
    all_cols_row2 = sorted(rows.get(2, {}).keys(), key=col_to_index)
    max_year = 0
    last_year_col_idx = 0
    for col in all_cols_row2:
        v = cell_val(2, col)
        if isinstance(v, (int, float)) and 2000 <= int(v) <= 2100:
            yr = int(v)
            year_cols.append((yr, col))
            max_year = max(max_year, yr)
            last_year_col_idx = col_to_index(col)

    # Check if immediately following column holds next year's partial data
    for col in sorted(rows.get(3, {}).keys(), key=col_to_index):
        if col_to_index(col) == last_year_col_idx + 1 and cell_val(2, col) is None:
            theme_v = cell_val(3, col)
            if theme_v and str(theme_v).strip() not in ("Seasons", ""):
                year_cols.append((max_year + 1, col))
                break

    # Locate financial rows dynamically by column A label
    fin_rows: dict[str, int] = {}
    owner_rows: list[int] = []
    for rnum in sorted(rows.keys()):
        if rnum < 4:
            continue
        label = cell_val(rnum, "A")
        if label is None:
            continue
        label_s = str(label).strip()
        low = label_s.lower()
        if low in ("1st", "2nd", "3rd", "fee", "weekly prize", "shit king", "total prize", "total fees") or low.startswith("fee contributed"):
            fin_rows[low] = rnum
        elif not fin_rows:
            owner_rows.append(rnum)

    seasons_excel: dict[int, dict[str, Any]] = {}
    for yr, col in year_cols:
        theme = normalize_theme(cell_val(3, col))
        p1 = safe_float(cell_val(fin_rows.get("1st", -1), col))
        p2 = safe_float(cell_val(fin_rows.get("2nd", -1), col))
        p3 = safe_float(cell_val(fin_rows.get("3rd", -1), col))
        fee = safe_float(cell_val(fin_rows.get("fee", -1), col))
        weekly = safe_float(cell_val(fin_rows.get("weekly prize", -1), col))
        shit_king = safe_float(cell_val(fin_rows.get("shit king", -1), col))
        tot_prize = safe_float(cell_val(fin_rows.get("total prize", -1), col))
        tot_fees = safe_float(cell_val(fin_rows.get("total fees", -1), col))

        seasons_excel[yr] = {
            "year": yr,
            "theme": theme or None,
            "finishes": {},              # owner_id -> int rank
            "playoff_shaded": set(),     # owner_ids with grey fill (#FFD8D8D8 / #FFC0C0C0)
            "shit_king_owner": None,     # owner_id marked with olive fill (#FF808000) or last place
            "financials": {
                "entry_fee": fee,
                "payouts": {"first": p1, "second": p2, "third": p3},
                "weekly_prize": weekly,
                "shit_king_penalty": shit_king,
                "total_prize_pool": tot_prize,
                "total_fees": tot_fees,
            },
        }

    # Extract owners and finishes
    owners_excel: dict[str, dict[str, Any]] = {}
    for rnum in owner_rows:
        owner_name = clean_text(str(cell_val(rnum, "A") or ""))
        if not owner_name:
            continue
        oid = slugify(owner_name)
        cur_team = clean_text(str(cell_val(rnum, "B") or "")) or None

        finishes: dict[int, int] = {}
        for yr, col in year_cols:
            v = cell_val(rnum, col)
            if isinstance(v, (int, float)):
                rk = int(v)
                finishes[yr] = rk
                seasons_excel[yr]["finishes"][oid] = rk
                fill_u = cell_fill(rnum, col).upper()
                if fill_u in PLAYOFF_SHADE_RGBS:
                    seasons_excel[yr]["playoff_shaded"].add(oid)
                elif fill_u == "FF808000":
                    seasons_excel[yr]["shit_king_owner"] = oid

        owners_excel[oid] = {
            "owner_id": oid,
            "name": owner_name,
            "excel_team_name": cur_team,
            "finishes": finishes,
            "excel_reported": {
                "seasons": safe_int(cell_val(rnum, "AA")),
                "avg_finish": safe_float(cell_val(rnum, "AB")),
                "playoff_seasons": safe_int(cell_val(rnum, "AC")),
                "money_seasons": safe_int(cell_val(rnum, "AE")),
                "champ_seasons": safe_int(cell_val(rnum, "AG")),
                "total_prize": safe_float(cell_val(rnum, "AH")),
            },
        }

    return {
        "source_file": wb_path.name,
        "owners": owners_excel,
        "seasons": seasons_excel,
    }


# ---------------------------------------------------------------------------
# 2. Yahoo HTML Parsers (pure stdlib)
# ---------------------------------------------------------------------------

class SimpleTableParser(HTMLParser):
    """Minimal HTML table parser capturing cell text, raw inner HTML, and links."""

    def __init__(self) -> None:
        super().__init__()
        self.tables: list[dict[str, Any]] = []
        self._table_stack: list[dict[str, Any]] = []
        self._cur_row: dict[str, Any] | None = None
        self._cur_cell: dict[str, Any] | None = None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        ad = {k: (v or "") for k, v in attrs}
        if tag == "table":
            self._table_stack.append({"attrs": ad, "rows": []})
        elif tag == "tr" and self._table_stack:
            self._cur_row = {"attrs": ad, "cells": []}
        elif tag in ("td", "th") and self._cur_row is not None:
            self._cur_cell = {"tag": tag, "attrs": ad, "text": [], "links": []}
        elif tag == "a" and self._cur_cell is not None:
            href = ad.get("href", "")
            if href:
                self._cur_cell["links"].append(href)

    def handle_endtag(self, tag: str) -> None:
        if tag in ("td", "th") and self._cur_cell is not None:
            self._cur_cell["text"] = clean_text(" ".join(self._cur_cell["text"]))
            self._cur_row["cells"].append(self._cur_cell)
            self._cur_cell = None
        elif tag == "tr" and self._cur_row is not None:
            if self._table_stack:
                self._table_stack[-1]["rows"].append(self._cur_row)
            self._cur_row = None
        elif tag == "table" and self._table_stack:
            self.tables.append(self._table_stack.pop())

    def handle_data(self, data: str) -> None:
        if self._cur_cell is not None:
            self._cur_cell["text"].append(data)


def extract_main_content(html_text: str) -> str:
    idx = html_text.find('id="yspmaincontent"')
    if idx == -1:
        idx = html_text.find("id='yspmaincontent'")
    return html_text[idx:] if idx != -1 else html_text


def parse_yahoo_smart_ad(home_html: str) -> tuple[str | None, list[tuple[str, str]]]:
    """
    Extract league name and ranked team list from Yahoo's `var SmartAd = {...};` block.
    Returns (league_name, [(team_id_str, team_name), ...]) in final standing order.
    """
    m = re.search(r"var\s+SmartAd\s*=\s*(\{.*?\});", home_html, re.S)
    if not m:
        return None, []
    block = m.group(1)

    league_name = None
    lm = re.search(r'"varPRLeague"\s*:\s*"((?:\\.|[^"\\])*)"', block)
    if lm:
        league_name = clean_text(lm.group(1).replace("\\'", "'").replace('\\"', '"'))

    ranked_teams: list[tuple[str, str]] = []
    tm = re.search(r'"varPRLeagueTeams"\s*:\s*\{([^}]*)\}', block, re.S)
    if tm:
        for km, vm in re.findall(r'"(\d+)"\s*:\s*"((?:\\.|[^"\\])*)"', tm.group(1)):
            tname = clean_text(vm.replace("\\'", "'").replace('\\"', '"'))
            ranked_teams.append((km, tname))
    return league_name, ranked_teams


def parse_yahoo_teams(teams_html: str) -> list[dict[str, Any]]:
    """Parse Yahoo Managers/Teams table (omitting emails from final output)."""
    main = extract_main_content(teams_html)
    # Find the managers table directly via regex on <tr> to also capture profile & avatar links cleanly
    tm = re.search(r'<table[^>]*class="[^"]*Tst-table[^"]*"[^>]*>(.*?)</table>', main, re.S)
    if not tm:
        return []
    rows = re.findall(r"<tr[^>]*>(.*?)</tr>", tm.group(1), re.S)
    if not rows:
        return []

    headers = [strip_tags(c).lower() for c in re.findall(r"<t[hd][^>]*>(.*?)</t[hd]>", rows[0], re.S)]
    results: list[dict[str, Any]] = []
    for r in rows[1:]:
        tds = re.findall(r"<td[^>]*>(.*?)</td>", r, re.S)
        if len(tds) < 2:
            continue
        team_cell = tds[0]
        mgr_cell = tds[1]

        team_name = strip_tags(team_cell)
        tid_m = re.search(r"/\d{4}/f\d/\d+/(\d+)", team_cell)
        team_id = tid_m.group(1) if tid_m else None
        # Skip Co-Manager sub-rows that lack a team_id link
        if not team_id or team_name.lower() == "co-manager":
            continue
        avatar_m = re.search(r'<img[^>]*src="([^"]+)"', team_cell)
        avatar_url = avatar_m.group(1) if avatar_m else None

        is_commish = "Commissioner" in mgr_cell
        mgr_clean = strip_tags(re.sub(r"<span[^>]*>Commissioner</span>", "", mgr_cell, flags=re.I))
        mgr_clean = re.sub(r"\s*Commissioner\s*$", "", mgr_clean).strip()
        prof_m = re.search(r"profiles\.sports\.yahoo\.com/profile/([^\"'/?]+)", mgr_cell)
        yahoo_profile = prof_m.group(1) if prof_m else None

        # Map remaining columns by header name
        row_map: dict[str, str] = {}
        for idx, h in enumerate(headers):
            if idx < len(tds):
                row_map[h] = strip_tags(tds[idx])

        # Email used strictly internally for owner matching; stripped before serialization
        email_internal = row_map.get("email", "").strip().lower() or None

        results.append({
            "team_id": team_id,
            "team_name": team_name,
            "manager_name": mgr_clean,
            "is_commissioner": is_commish,
            "yahoo_profile": yahoo_profile,
            "_email_internal": email_internal,
            "avatar_url": avatar_url,
            "waiver_budget_remaining": safe_int(row_map.get("waiver budget")),
            "waiver_priority": safe_int(row_map.get("waiver priority")),
            "moves": safe_int(row_map.get("moves")),
            "trades": safe_int(row_map.get("trades")),
        })
    return results


def parse_yahoo_playoff_bracket(home_html: str) -> list[dict[str, Any]]:
    """Parse #lhstplayofftab from Yahoo league home HTML."""
    ps = home_html.find('id="lhstplayofftab"')
    if ps == -1:
        ps = home_html.find("id='lhstplayofftab'")
    if ps == -1:
        return []
    pe = home_html.find('id="matchupweek"', ps)
    phtml = home_html[ps:pe] if pe != -1 else home_html[ps:ps + 25000]

    # Map round label -> week number from column headers (e.g. Week 15, Week 16, Week 17)
    week_headers = [int(w) for w in re.findall(r'<span class="Fw-b">Week (\d+):</span>', phtml)]

    games: list[dict[str, Any]] = []
    parts = re.split(r'(?=<div id="g\d+")', phtml)
    for part in parts[1:]:
        gid_m = re.match(r'<div id="(g\d+)"[^>]*class="([^"]*)"', part)
        if not gid_m:
            continue
        gid = gid_m.group(1)
        cls = gid_m.group(2)
        target_m = re.search(r'data-target="([^"]*)"', part[:350])
        target = target_m.group(1) if target_m else ""
        week_m = re.search(r"week=(\d+)", target)
        week = int(week_m.group(1)) if week_m else None

        round_label_m = re.search(r"<h5[^>]*>(.*?)</h5>", part[:500], re.S)
        round_label = strip_tags(round_label_m.group(1)) if round_label_m else None

        round_num = None
        place_game = None
        if "quarterfinal" in cls:
            round_num = 1
            if week is None and len(week_headers) >= 1:
                week = week_headers[0]
            round_label = round_label or "Quarterfinal"
        elif "semifinal" in cls:
            round_num = 2
            if week is None and len(week_headers) >= 2:
                week = week_headers[1]
            round_label = round_label or "Semifinal"
        elif "place_5" in cls:
            round_num = 2
            place_game = 5
            if week is None and len(week_headers) >= 2:
                week = week_headers[1]
            round_label = round_label or "5th Place"
        elif "final" in cls:
            round_num = 3
            place_game = 1
            if week is None and len(week_headers) >= 3:
                week = week_headers[2]
            round_label = round_label or "Championship"
        elif "place_3" in cls:
            round_num = 3
            place_game = 3
            if week is None and len(week_headers) >= 3:
                week = week_headers[2]
            round_label = round_label or "3rd Place"

        # Extract slots inside this game card only
        # Cut before the next column div or footer
        card_html = re.split(r'<div class="Grid-u-1-|<footer', part[:3000])[0]
        slot_chunks = re.split(r'(?=<div class="Relative Ta-c Py-med)', card_html)[1:]
        slots: list[dict[str, Any]] = []
        for sc in slot_chunks:
            seed_m = re.search(r'yfa-rank[^>]*>\s*(\d+)\s*<', sc)
            team_m = re.search(r'<a[^>]*class="Va-top"[^>]*href="[^"]*/(\d+)"[^>]*>(.*?)</a>', sc, re.S)
            if not team_m:
                team_m = re.search(r'<a[^>]*href="[^"]*/\d{4}/f\d/\d+/(\d+)"[^>]*>([^<]+)</a>', sc)
            score_m = re.search(r'<span class="(?:Block|Fw-b)">\s*([\d.]+|Bye)\s*</span>', sc)
            wl_m = re.search(r'\b(winner|loser)\b', sc[:120])

            score_raw = score_m.group(1) if score_m else None
            is_bye_slot = score_raw == "Bye"
            slots.append({
                "team_id": team_m.group(1) if team_m else None,
                "team_name": strip_tags(team_m.group(2)) if team_m else None,
                "seed": int(seed_m.group(1)) if seed_m else None,
                "score": None if is_bye_slot else safe_float(score_raw),
                "is_bye": is_bye_slot,
                "result": wl_m.group(1) if wl_m else None,
            })

        if not slots:
            continue
        is_bye = len(slots) == 1 and slots[0]["is_bye"]
        t1 = slots[0]
        t2 = slots[1] if len(slots) > 1 else None
        winner_tid = None
        for s in slots:
            if s["result"] == "winner":
                winner_tid = s["team_id"]
                break
        games.append({
            "game_id": gid,
            "bracket_type": "winners",
            "round": round_num,
            "round_label": round_label,
            "week": week,
            "place_game": place_game,
            "is_bye": is_bye,
            "team1": t1,
            "team2": t2,
            "winner_team_id": winner_tid,
        })
    return games


def parse_yahoo_home_matchups(home_html: str) -> tuple[int | None, list[dict[str, Any]], dict[str, dict[str, Any]]]:
    """
    Parse #matchupweek on Yahoo home HTML.
    Returns (week_num, matchups_list, team_records_by_tid).
    """
    ms = home_html.find('id="matchupweek"')
    if ms == -1:
        ms = home_html.find("id='matchupweek'")
    if ms == -1:
        return None, [], {}
    me = home_html.find('id="transactions"', ms)
    mw = home_html[ms:me] if me != -1 else home_html[ms:ms + 20000]

    wk_m = re.search(r"flyout-title['\"]>\s*Week\s+(\d+)", mw, re.I)
    week_num = int(wk_m.group(1)) if wk_m else None

    matchups: list[dict[str, Any]] = []
    records_by_tid: dict[str, dict[str, Any]] = {}

    lis = re.findall(r"<li[^>]*>(.*?)</li>", mw, re.S)
    for idx, li in enumerate(lis, 1):
        # Extract the two teams, their W-L-T | rank, actual points, projected points
        team_matches = re.findall(
            r'<a[^>]*class="F-link"[^>]*href="[^"]*/(\d+)"[^>]*>(.*?)</a>\s*</div>\s*<div[^>]*>\s*(\d+)-(\d+)-(\d+)\s*\|\s*(\d+)(?:st|nd|rd|th)',
            li,
            re.S,
        )
        # Extract scores around "vs"
        txt = strip_tags(li)
        # Pattern: "<team1> W-L-T | Rk <pts1> <proj1> vs <pts2> <proj2> <team2> W-L-T | Rk"
        score_m = re.search(r"(\d+\.\d+)\s+(\d+\.\d+)\s+vs\s+(\d+\.\d+)\s+(\d+\.\d+)", txt)
        if len(team_matches) == 2 and score_m:
            t1_id, t1_name, w1, l1, ti1, rk1 = team_matches[0]
            t2_id, t2_name, w2, l2, ti2, rk2 = team_matches[1]
            pts1, proj1, pts2, proj2 = (float(x) for x in score_m.groups())

            records_by_tid[t1_id] = {"wins": int(w1), "losses": int(l1), "ties": int(ti1), "final_rank": int(rk1)}
            records_by_tid[t2_id] = {"wins": int(w2), "losses": int(l2), "ties": int(ti2), "final_rank": int(rk2)}

            winner_tid = t1_id if pts1 > pts2 else (t2_id if pts2 > pts1 else None)
            matchups.append({
                "matchup_id": idx,
                "week": week_num,
                "team1": {
                    "team_id": t1_id,
                    "team_name": strip_tags(t1_name),
                    "points": round(pts1, 2),
                    "projected_points": round(proj1, 2),
                },
                "team2": {
                    "team_id": t2_id,
                    "team_name": strip_tags(t2_name),
                    "points": round(pts2, 2),
                    "projected_points": round(proj2, 2),
                },
                "winner_team_id": winner_tid,
                "margin": round(abs(pts1 - pts2), 2),
            })

    return week_num, matchups, records_by_tid


def parse_yahoo_draft(draft_html: str) -> dict[str, Any] | None:
    """Parse Yahoo Draft Results HTML (handles both Auction and Snake formats)."""
    main = extract_main_content(draft_html)
    p = SimpleTableParser()
    p.feed(main)
    if not p.tables:
        return None

    # Find the main picks table (largest table with Pick/Player headers)
    pick_table = None
    for t in p.tables:
        if t["rows"] and len(t["rows"]) > 10:
            hdrs = [c["text"].lower() for c in t["rows"][0]["cells"]]
            if any("pick" in h for h in hdrs) and any("player" in h for h in hdrs):
                pick_table = t
                break

    # Fallback: Yahoo 2002-2008 round-by-round Snake draft tables ("Round 1", "Round 2", ...)
    if pick_table is None:
        round_tables: list[tuple[int, dict[str, Any]]] = []
        for t in p.tables:
            if not t["rows"] or len(t["rows"]) < 2:
                continue
            first_cells = t["rows"][0]["cells"]
            if first_cells:
                rm = re.match(r"^round\s+(\d+)$", first_cells[0]["text"].strip(), re.I)
                if rm:
                    round_tables.append((int(rm.group(1)), t))
        if not round_tables:
            return None
        round_tables.sort(key=lambda kv: kv[0])
        picks: list[dict[str, Any]] = []
        overall_pick = 0
        for _, rt in round_tables:
            for row in rt["rows"][1:]:
                cells = row["cells"]
                if len(cells) < 3:
                    continue
                if safe_int(cells[0]["text"].rstrip(".")) is None:
                    continue
                overall_pick += 1
                player_cell = cells[1]
                player_txt = player_cell["text"]
                pm = re.match(r"^(.*?)\s*\(([^-]+?)\s*-\s*([^)]+?)\)\s*$", player_txt)
                if pm:
                    player_name = clean_text(pm.group(1))
                    nfl_team = clean_text(pm.group(2)).upper()
                    pos = clean_text(pm.group(3)).upper()
                else:
                    player_name = clean_text(player_txt)
                    nfl_team = None
                    pos = None
                yahoo_pid = None
                for lnk in player_cell["links"]:
                    pid_m = re.search(r"/players/(\d+)", lnk)
                    if pid_m:
                        yahoo_pid = pid_m.group(1)
                        break
                team_name = clean_text(cells[-1]["text"])
                picks.append({
                    "pick": overall_pick,
                    "player_id": f"yahoo:{yahoo_pid}" if yahoo_pid else None,
                    "player_name": player_name,
                    "position": pos,
                    "nfl_team": nfl_team,
                    "cost": None,
                    "team_name": team_name,
                    "is_keeper": False,
                })
        if not picks:
            return None
        return {
            "type": "snake",
            "total_picks": len(picks),
            "picks": picks,
        }

    hdrs = [c["text"].lower() for c in pick_table["rows"][0]["cells"]]
    has_salary = any("salary" in h or "cost" in h for h in hdrs)
    draft_type = "auction" if has_salary else "snake"

    picks: list[dict[str, Any]] = []
    for row in pick_table["rows"][1:]:
        cells = row["cells"]
        if len(cells) < 3:
            continue
        pick_num = safe_int(cells[0]["text"].rstrip("."))
        if pick_num is None:
            continue
        player_cell = cells[1]
        player_txt = player_cell["text"]
        # e.g. "Justin Jefferson (Min - WR)" or "49ers (SF - DEF)"
        pm = re.match(r"^(.*?)\s*\(([^-]+?)\s*-\s*([^)]+?)\)\s*$", player_txt)
        if pm:
            player_name = clean_text(pm.group(1))
            nfl_team = clean_text(pm.group(2)).upper()
            pos = clean_text(pm.group(3)).upper()
        else:
            player_name = clean_text(player_txt)
            nfl_team = None
            pos = None

        yahoo_pid = None
        for lnk in player_cell["links"]:
            pid_m = re.search(r"/players/(\d+)", lnk)
            if pid_m:
                yahoo_pid = pid_m.group(1)
                break

        if has_salary and len(cells) >= 4:
            cost = safe_int(cells[2]["text"])
            team_name = clean_text(cells[3]["text"])
        else:
            cost = None
            team_name = clean_text(cells[-1]["text"])

        picks.append({
            "pick": pick_num,
            "player_id": f"yahoo:{yahoo_pid}" if yahoo_pid else None,
            "player_name": player_name,
            "position": pos,
            "nfl_team": nfl_team,
            "cost": cost,
            "team_name": team_name,
            "is_keeper": False,
        })

    return {
        "type": draft_type,
        "total_picks": len(picks),
        "picks": picks,
    }


def parse_yahoo_transactions(tx_html: str) -> list[dict[str, Any]]:
    """Parse Yahoo Transactions table (recent page captured in HTML)."""
    ts = tx_html.find("Tst-transaction-table")
    if ts == -1:
        return []
    table_start = tx_html.rfind("<table", 0, ts)
    table_end = tx_html.find("</table>", ts)
    if table_start == -1 or table_end == -1:
        return []
    thtml = tx_html[table_start:table_end + 8]
    rows = re.findall(r"<tr[^>]*>(.*?)</tr>", thtml, re.S)

    transactions: list[dict[str, Any]] = []
    for r in rows:
        tds = re.findall(r"<td[^>]*>(.*?)</td>", r, re.S)
        if len(tds) < 3:
            continue
        icon_td, body_td, team_td = tds[0], tds[1], tds[2]
        actions = re.findall(r'title="(Added Player|Dropped Player|Traded Player)"', icon_td)
        if not actions:
            continue

        # Parse team & timestamp from team_td
        team_m = re.search(r'<a[^>]*class="Tst-team-name"[^>]*href="[^"]*/(\d+)"[^>]*>(.*?)</a>', team_td, re.S)
        team_id = team_m.group(1) if team_m else None
        team_name = strip_tags(team_m.group(2)) if team_m else None
        ts_m = re.search(r'F-timestamp[^>]*>(.*?)</span>', team_td, re.S)
        date_str = strip_tags(ts_m.group(1)) if ts_m else None

        # Parse individual player divs inside body_td
        pdivs = re.findall(r'<div class="Pbot-xs"[^>]*>(.*?)</div>', body_td, re.S)
        adds: list[dict[str, Any]] = []
        drops: list[dict[str, Any]] = []

        for idx, pdiv in enumerate(pdivs):
            action = actions[idx] if idx < len(actions) else actions[-1]
            am = re.search(r'<a[^>]*href="([^"]*)"[^>]*>(.*?)</a>', pdiv, re.S)
            pname = strip_tags(am.group(2)) if am else strip_tags(pdiv)
            pos_m = re.search(r'F-position[^>]*>(.*?)</span>', pdiv, re.S)
            nfl_team, pos = None, None
            if pos_m:
                ptxt = strip_tags(pos_m.group(1))
                if "-" in ptxt:
                    left, right = ptxt.split("-", 1)
                    nfl_team, pos = left.strip().upper(), right.strip().upper()
                else:
                    pos = ptxt.upper()
            note_m = re.search(r"<h6[^>]*>(.*?)</h6>", pdiv, re.S)
            note = strip_tags(note_m.group(1)) if note_m else None

            entry = {
                "player_name": pname,
                "position": pos,
                "nfl_team": nfl_team,
                "note": note,
            }
            if action == "Added Player":
                adds.append(entry)
            elif action == "Dropped Player":
                drops.append(entry)

        if adds and drops:
            tx_type = "waiver" if any((a.get("note") or "").lower().startswith("waiver") for a in adds) else "add_drop"
        elif adds:
            tx_type = "waiver" if any((a.get("note") or "").lower().startswith("waiver") for a in adds) else "add"
        elif drops:
            tx_type = "drop"
        else:
            tx_type = "trade"

        transactions.append({
            "type": tx_type,
            "date_str": date_str,
            "team_id": team_id,
            "team_name": team_name,
            "adds": adds,
            "drops": drops,
        })

    return transactions


def parse_yahoo_recordbook(rb_html: str) -> list[dict[str, Any]]:
    """Parse Yahoo Record Book tables with their category headings."""
    main = extract_main_content(rb_html)
    categories: list[dict[str, Any]] = []
    # Match each <h3 ...>Category</h3> followed by its <table>...</table>
    pattern = re.compile(r"<h3[^>]*>(.*?)</h3>\s*<table[^>]*>(.*?)</table>", re.S | re.I)
    for m in pattern.finditer(main):
        category = strip_tags(m.group(1))
        thtml = m.group(2)
        rows = re.findall(r"<tr[^>]*>(.*?)</tr>", thtml, re.S)
        if len(rows) < 2:
            continue
        hdrs = [strip_tags(c) for c in re.findall(r"<t[hd][^>]*>(.*?)</t[hd]>", rows[0], re.S)]
        metric_label = hdrs[2] if len(hdrs) >= 3 else "Value"

        entries: list[dict[str, Any]] = []
        for r in rows[1:]:
            tds = re.findall(r"<td[^>]*>(.*?)</td>", r, re.S)
            if len(tds) < 3:
                continue
            record_name = strip_tags(tds[0])
            # Holder cell can have multiple tied <a> links (e.g. "Show Me Ya TD's" and "Fourteener")
            links = re.findall(r'<a[^>]*href="([^"]*)"[^>]*>(.*?)</a>', tds[1], re.S)
            holder_text = strip_tags(tds[1])
            # If multiple <a> tags were concatenated without separator, join them cleanly
            if len(links) >= 2 and all(strip_tags(lbl) in holder_text for _, lbl in links):
                # Check if they were directly concatenated (no 'vs.')
                if "vs." not in holder_text and "Season" not in holder_text:
                    holder_text = ", ".join(strip_tags(lbl) for _, lbl in links)
            val_text = strip_tags(tds[2])
            val_num = safe_float(val_text)
            is_all_time = "all time" in record_name.lower()

            # Extract referenced season year from link or text if all-time
            ref_year = None
            ym = re.search(r"Season\s+(\d{4})", holder_text)
            if ym:
                ref_year = int(ym.group(1))
            elif links:
                lym = re.search(r"/(\d{4})/f\d/", links[0][0])
                if lym:
                    ref_year = int(lym.group(1))

            entries.append({
                "record": record_name,
                "scope": "all_time" if is_all_time else "season",
                "holder": holder_text,
                "value": val_num if val_num is not None else val_text,
                "metric": metric_label,
                "ref_year": ref_year,
            })

        categories.append({
            "category": category,
            "metric": metric_label,
            "entries": entries,
        })
    return categories


def parse_yahoo_matchup_boxscore(matchup_html: str) -> dict[str, Any] | None:
    """Parse Yahoo single-matchup box score page (featured final-week matchup)."""
    hs = matchup_html.find("matchup-header")
    if hs == -1:
        return None
    nav_pos = matchup_html.find("matchup_selectlist_nav")
    week_num = None
    week_dates = None
    if nav_pos != -1:
        wm = re.search(r"flyout-title['\"]>\s*Week\s+(\d+)\s*:\s*([^<]+)", matchup_html[nav_pos:nav_pos + 1500])
        if wm:
            week_num = int(wm.group(1))
            week_dates = clean_text(wm.group(2))

    he = matchup_html.find('id="statTable1"', hs)
    hdr_html = matchup_html[hs:he] if he != -1 else matchup_html[hs:hs + 5000]

    # Extract teams and any W-L-T | rank records in header
    team_links = re.findall(
        r'<div[^>]*Fz-xxl[^>]*>\s*<a[^>]*href="[^"]*/(\d+)"[^>]*>(.*?)</a>',
        hdr_html,
        re.S,
    )
    if not team_links:
        return None
    t1_id, t1_name = team_links[0][0], strip_tags(team_links[0][1])
    t2_id, t2_name = (team_links[1][0], strip_tags(team_links[1][1])) if len(team_links) > 1 else (None, None)

    header_recs = re.findall(r"(\d+)-(\d+)-(\d+)\s*\|\s*(\d+)(?:st|nd|rd|th)", hdr_html)
    team_records: dict[str, dict[str, int]] = {}
    for idx, (tid, _) in enumerate(team_links):
        if idx < len(header_recs):
            w_s, l_s, ti_s, rk_s = header_recs[idx]
            team_records[tid] = {
                "wins": int(w_s),
                "losses": int(l_s),
                "ties": int(ti_s),
                "final_rank": int(rk_s),
            }

    # Extract total scores from statTable1 / header
    def parse_stat_table(table_id: str) -> tuple[list[dict[str, Any]], list[dict[str, Any]], float | None, float | None]:
        m = re.search(rf'<table[^>]*id="{table_id}"[^>]*>(.*?)</table>', matchup_html[hs:], re.S)
        if not m:
            return [], [], None, None
        rows = re.findall(r"<tr[^>]*>(.*?)</tr>", m.group(1), re.S)
        left_players: list[dict[str, Any]] = []
        right_players: list[dict[str, Any]] = []
        left_total, right_total = None, None

        for r in rows[1:]:
            tds = re.findall(r"<t[hd][^>]*>(.*?)</t[hd]>", r, re.S)
            if len(tds) < 10:
                continue
            pos_mid = strip_tags(tds[5]).upper() or strip_tags(tds[4]).upper()
            if pos_mid == "TOTAL":
                left_total = safe_float(strip_tags(tds[3]))
                right_total = safe_float(strip_tags(tds[7]))
                continue

            def parse_player_td(ptd: str, proj_td: str, pts_td: str, slot: str) -> dict[str, Any] | None:
                nm = re.search(r'<a[^>]*class="[^"]*name[^"]*"[^>]*>(.*?)</a>', ptd, re.S)
                pname = strip_tags(nm.group(1)) if nm else strip_tags(ptd)
                if not pname or pname == "(Empty)":
                    return None
                pos_m = re.search(r'<span[^>]*class="[^"]*Fz-xxs[^"]*"[^>]*>\s*([A-Za-z]+)\s*-\s*([A-Za-z/]+)\s*</span>', ptd)
                nfl_team = pos_m.group(1).upper() if pos_m else None
                nfl_pos = pos_m.group(2).upper() if pos_m else None
                return {
                    "slot": slot,
                    "player_name": pname,
                    "position": nfl_pos,
                    "nfl_team": nfl_team,
                    "projected": safe_float(strip_tags(proj_td)),
                    "points": safe_float(strip_tags(pts_td)),
                }

            lp = parse_player_td(tds[1], tds[2], tds[3], strip_tags(tds[4]).upper())
            if lp:
                left_players.append(lp)
            rp = parse_player_td(tds[9], tds[8], tds[7], strip_tags(tds[6]).upper())
            if rp:
                right_players.append(rp)

        return left_players, right_players, left_total, right_total

    t1_starters, t2_starters, t1_total, t2_total = parse_stat_table("statTable1")
    t1_bench, t2_bench, t1_bench_total, t2_bench_total = parse_stat_table("statTable2")

    return {
        "week": week_num,
        "week_dates": week_dates,
        "_team_records": team_records,
        "team1": {
            "team_id": t1_id,
            "team_name": t1_name,
            "points": t1_total,
            "bench_points": t1_bench_total,
            "starters": t1_starters,
            "bench": t1_bench,
        },
        "team2": {
            "team_id": t2_id,
            "team_name": t2_name,
            "points": t2_total,
            "bench_points": t2_bench_total,
            "starters": t2_starters,
            "bench": t2_bench,
        } if t2_id or t2_name else None,
    }


def classify_yahoo_html(val: Any) -> tuple[bool, str]:
    """
    Validate a Yahoo HTML string, gracefully rejecting HTTP_404, ERR_PAGE_*,
    short/empty payloads, and Yahoo soft-error pages ('There was a problem' / Error #152).
    Returns (is_valid, status_code).
    """
    if not isinstance(val, str):
        return False, f"NONSTR_{type(val).__name__}"
    s = val.strip()
    if not s:
        return False, "EMPTY"
    if s.startswith("HTTP_"):
        return False, s.split()[0][:24]
    if s.startswith("ERR_PAGE"):
        return False, s.split()[0][:32]
    if len(s) < 200:
        return False, "SHORT"
    # Check title / soft-error markers near top or anywhere in error wrapper
    if "There was a problem" in s or "Error #152" in s or "error #152" in s.lower():
        return False, "YAHOO_SOFT_ERR"
    if "The document you requested was not found" in s:
        return False, "YAHOO_NOT_FOUND"
    return True, "OK"


def extract_yahoo_title_league_name(home_html: str) -> str | None:
    m = re.search(r"<title>(.*?)</title>", home_html, re.S | re.I)
    if not m:
        return None
    title = clean_text(m.group(1))
    part = title.split("|")[0].strip()
    if part and part.lower() not in ("fantasy football", "yahoo! sports", "there was a problem"):
        return part
    return None


def synthesize_teams_from_home(
    home_html: str,
    smart_ad_ranked: list[tuple[str, str]],
    bracket: list[dict[str, Any]],
    home_matchups: list[dict[str, Any]],
    records_by_tid: dict[str, dict[str, Any]],
) -> list[dict[str, Any]]:
    """
    Build Yahoo team stubs from home HTML when the `teams` endpoint returned HTTP_404
    (e.g., 2002-2008 slug-based archives).
    """
    main = extract_main_content(home_html)
    by_tid: dict[str, dict[str, Any]] = {}

    # 1. Harvest all team_id -> team_name links from home main content
    for tid, raw_nm in re.findall(r'href="[^"]*/\d{4}/f\d/\d+/(\d+)"[^>]*>([^<]+)</a>', main):
        nm = clean_text(raw_nm)
        if not nm or nm.lower() in ("logo", "view matchup"):
            continue
        by_tid.setdefault(tid, {"team_id": tid, "team_name": nm})

    # 2. Enrich from bracket and home_matchups
    for g in bracket:
        for side in (g.get("team1"), g.get("team2")):
            if side and side.get("team_id") and side.get("team_name"):
                by_tid.setdefault(side["team_id"], {"team_id": side["team_id"], "team_name": side["team_name"]})
    for m in home_matchups:
        for side in (m.get("team1"), m.get("team2")):
            if side and side.get("team_id") and side.get("team_name"):
                by_tid.setdefault(side["team_id"], {"team_id": side["team_id"], "team_name": side["team_name"]})

    # 3. Include any SmartAd teams not yet seen (e.g. 9th/10th in 2002)
    seen_names = {v["team_name"].lower() for v in by_tid.values()}
    extra_teams: list[dict[str, Any]] = []
    for idx, (_, tname) in enumerate(smart_ad_ranked, 1):
        if tname.lower() not in seen_names:
            seen_names.add(tname.lower())
            extra_teams.append({"team_id": None, "team_name": tname, "_smart_rank": idx})

    teams: list[dict[str, Any]] = []
    for stub in list(by_tid.values()) + extra_teams:
        tid = stub["team_id"]
        rec = records_by_tid.get(tid or "", {})
        teams.append({
            "team_id": tid,
            "team_name": stub["team_name"],
            "manager_name": None,
            "is_commissioner": tid == "1",
            "yahoo_profile": None,
            "_email_internal": None,
            "avatar_url": None,
            "waiver_budget_remaining": None,
            "waiver_priority": None,
            "moves": None,
            "trades": None,
            "final_rank": rec.get("final_rank") or stub.get("_smart_rank"),
        })
    return teams


def parse_yahoo_f_pages(
    valid_f_pages: dict[str, str],
    league_id: str | None,
    records_by_tid: dict[str, dict[str, Any]],
    existing_matchups: list[dict[str, Any]],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """
    Extract team metadata (team_id, team_name, manager_name, yahoo_profile),
    regular-season W-L-T / final rank / Total Points into `records_by_tid`,
    and deduplicated matchup/score cards from valid Yahoo `f1`/`f2` team pages
    (e.g., `2002_2004_f.json`, `2005_2008_f.json`, `2009_f2_teams.json`).
    """
    f_teams: list[dict[str, Any]] = []
    extra_matchups: list[dict[str, Any]] = []

    seen_matchup_keys: set[tuple[int, tuple[str, str]]] = set()
    for m in existing_matchups:
        wk = m.get("week")
        t1_id = str((m.get("team1") or {}).get("team_id") or "")
        t2_id = str((m.get("team2") or {}).get("team_id") or "")
        if wk is not None and t1_id and t2_id:
            seen_matchup_keys.add((int(wk), tuple(sorted([t1_id, t2_id]))))

    for tid_k, html_text in sorted(
        valid_f_pages.items(),
        key=lambda kv: int(kv[0]) if str(kv[0]).isdigit() else 999,
    ):
        tid = str(tid_k).strip()

        # 1. Extract team_name from <title>, team header, or f2/<league_id>/<tid> links
        team_name: str | None = None
        tm = re.search(r"<title>(.*?)</title>", html_text, re.S | re.I)
        if tm:
            title_head = clean_text(tm.group(1)).split("|")[0].strip()
            if " - " in title_head:
                cand = title_head.split(" - ", 1)[1].strip()
                if cand:
                    team_name = cand
        if not team_name and league_id:
            lm = re.search(
                rf'href="[^"]*/f\d/{re.escape(str(league_id))}/{re.escape(tid)}(?:/team)?[^"]*"[^>]*>([^<]+)</a>',
                html_text,
                re.I,
            )
            if lm:
                cand = clean_text(lm.group(1))
                if cand and cand.lower() not in ("logo", "view matchup"):
                    team_name = cand
        if not team_name:
            hm = re.search(r"([A-Za-z0-9][^<]{1,60}?)'s Offense roster", html_text)
            if hm:
                team_name = clean_text(hm.group(1))
        if not team_name:
            team_name = f"Team {tid}"

        # Team card header sits immediately before #yspmaincontent
        main_idx = html_text.find('id="yspmaincontent"')
        if main_idx == -1:
            main_idx = html_text.find("yspmaincontent")
        hdr = html_text[max(0, main_idx - 7000):main_idx] if main_idx != -1 else html_text[:25000]

        # 2. Extract yahoo_profile and manager_name from header caption
        yahoo_profile: str | None = None
        manager_name: str | None = None
        prof_m = re.search(r'profiles\.sports\.yahoo\.com/profile/([^"\'?&/<]+)', hdr, re.I)
        if prof_m:
            yahoo_profile = prof_m.group(1).strip()
        cap_m = re.search(r'<div[^>]*class="[^"]*caption[^"]*"[^>]*>(.*?)</div>', hdr, re.S | re.I)
        if cap_m:
            cap_link = re.search(r"<a[^>]*>([^<]+)</a>", cap_m.group(1), re.S | re.I)
            if cap_link:
                mgr_cand = clean_text(cap_link.group(1))
                if mgr_cand and mgr_cand.lower() != "--hidden--":
                    manager_name = mgr_cand

        # 3. Harvest W-L-T, final rank, and Total Points into records_by_tid
        rec_entry = dict(records_by_tid.get(tid) or {})
        wlt_m = re.search(
            r'<span[^>]*Fw-b\s+Fz-(?:35|xxl)[^>]*>(\d+)-(\d+)-(\d+)</span>\s*<em[^>]*>(\d+)<sup>(?:st|nd|rd|th)</sup>\s*Place</em>',
            hdr,
            re.S | re.I,
        )
        if wlt_m:
            rec_entry.setdefault("wins", int(wlt_m.group(1)))
            rec_entry.setdefault("losses", int(wlt_m.group(2)))
            rec_entry.setdefault("ties", int(wlt_m.group(3)))
            rec_entry.setdefault("final_rank", int(wlt_m.group(4)))
        else:
            hdr_text = clean_text(strip_tags(hdr))
            fb_wlt = re.search(r"\b(\d{1,2})-(\d{1,2})-(\d{1,2})\b", hdr_text)
            if fb_wlt:
                rec_entry.setdefault("wins", int(fb_wlt.group(1)))
                rec_entry.setdefault("losses", int(fb_wlt.group(2)))
                rec_entry.setdefault("ties", int(fb_wlt.group(3)))
            fb_rk = re.search(r"\b(\d{1,2})\s*(?:st|nd|rd|th)\s+Place\b", hdr_text, re.I)
            if fb_rk:
                rec_entry.setdefault("final_rank", int(fb_rk.group(1)))

        pts_m = re.search(
            r'<span[^>]*Fw-b\s+Fz-(?:35|xxl)[^>]*>([\d,]+\.\d+)</span>\s*<em[^>]*>Total Points',
            hdr,
            re.S | re.I,
        )
        if pts_m:
            pf_val = safe_float(pts_m.group(1).replace(",", ""))
            if pf_val is not None:
                rec_entry.setdefault("points_for", pf_val)

        if rec_entry:
            records_by_tid[tid] = rec_entry

        # 4. Harvest any matchup/score card (#team-card-matchup) into extra_matchups (deduplicated)
        mc_idx = hdr.find('id="team-card-matchup"')
        if mc_idx != -1:
            mc_html = hdr[mc_idx:]
            vs_m = re.search(
                r'Week\s+(\d+)\s+vs\s+<a[^>]*href="[^"]*/f\d/\d+/(\d+)"[^>]*>([^<]+)</a>',
                mc_html,
                re.S | re.I,
            )
            scores = re.findall(
                r"<div\s+class=['\"]Fz-lg[^'\"]*['\"]>([\d.]+)</div>\s*<div\s+class=['\"]F-shade[^'\"]*['\"]>([\d.]+)</div>",
                mc_html,
                re.S | re.I,
            )
            if vs_m and len(scores) >= 2:
                wk_num = int(vs_m.group(1))
                opp_tid = vs_m.group(2).strip()
                opp_name = clean_text(vs_m.group(3))
                p1, proj1 = safe_float(scores[0][0]), safe_float(scores[0][1])
                p2, proj2 = safe_float(scores[1][0]), safe_float(scores[1][1])
                pair_key = (wk_num, tuple(sorted([tid, opp_tid])))
                if p1 is not None and p2 is not None and pair_key not in seen_matchup_keys:
                    seen_matchup_keys.add(pair_key)
                    extra_matchups.append({
                        "matchup_id": len(existing_matchups) + len(extra_matchups) + 1,
                        "week": wk_num,
                        "team1": {
                            "team_id": tid,
                            "team_name": team_name,
                            "points": p1,
                            "projected_points": proj1,
                        },
                        "team2": {
                            "team_id": opp_tid,
                            "team_name": opp_name,
                            "points": p2,
                            "projected_points": proj2,
                        },
                        "winner_team_id": tid if p1 > p2 else (opp_tid if p2 > p1 else None),
                        "margin": round(abs(p1 - p2), 2),
                    })

        f_teams.append({
            "team_id": tid,
            "team_name": team_name,
            "manager_name": manager_name,
            "is_commissioner": tid == "1",
            "yahoo_profile": yahoo_profile,
            "_email_internal": None,
            "avatar_url": None,
            "waiver_budget_remaining": None,
            "waiver_priority": None,
            "moves": None,
            "trades": None,
            "final_rank": rec_entry.get("final_rank"),
            "points_for": rec_entry.get("points_for"),
        })

    return f_teams, extra_matchups


parse_yahoo_f2_pages = parse_yahoo_f_pages


def _yahoo_html_quality(entry: dict[str, Any]) -> tuple[int, int, int]:
    """Score a raw Yahoo season entry by (has_valid_home, valid_html_count, valid_f_pages_count)."""
    htmls = entry.get("html") or {}
    valid_count = sum(1 for v in htmls.values() if classify_yahoo_html(v)[0])
    has_home = 1 if classify_yahoo_html(htmls.get("home"))[0] else 0
    f_pages = entry.get("f2_pages") or entry.get("pages") or {}
    valid_pages = sum(1 for v in f_pages.values() if classify_yahoo_html(v)[0]) if isinstance(f_pages, dict) else 0
    return (has_home, valid_count, valid_pages)


def _merge_raw_yahoo_season(
    raw_seasons: dict[int, dict[str, Any]],
    yr: int,
    candidate: dict[str, Any],
    duplicate_sources: dict[int, list[str]],
) -> None:
    """
    Merge a Yahoo season snapshot into `raw_seasons[yr]` without letting an older/invalid
    or slug-only batch entry shadow a richer numeric `f`-code capture or wiping out `f2_pages`.
    """
    # Normalize `pages` -> `f2_pages` on candidate
    if isinstance(candidate.get("pages"), dict) and not candidate.get("f2_pages"):
        candidate = {**candidate, "f2_pages": candidate["pages"], "_f2_source_file": candidate.get("_source_file")}

    existing = raw_seasons.get(yr)
    if existing is None:
        raw_seasons[yr] = candidate
        return

    cand_file = candidate.get("_source_file")
    exist_file = existing.get("_source_file")
    exist_q = _yahoo_html_quality(existing)
    cand_q = _yahoo_html_quality(candidate)

    # Preserve best f2_pages & metadata across merges regardless of glob order
    exist_f2 = existing.get("f2_pages") if isinstance(existing.get("f2_pages"), dict) else {}
    cand_f2 = candidate.get("f2_pages") if isinstance(candidate.get("f2_pages"), dict) else {}
    exist_f2_ok = sum(1 for v in exist_f2.values() if classify_yahoo_html(v)[0])
    cand_f2_ok = sum(1 for v in cand_f2.values() if classify_yahoo_html(v)[0])
    if cand_f2_ok > exist_f2_ok:
        preserved_f2 = cand_f2
        preserved_f2_file = candidate.get("_f2_source_file") or cand_file
    elif exist_f2:
        preserved_f2 = exist_f2
        preserved_f2_file = existing.get("_f2_source_file") or exist_file
    else:
        preserved_f2 = cand_f2 or None
        preserved_f2_file = candidate.get("_f2_source_file")

    preserved_lid = str(candidate.get("league_id") or existing.get("league_id") or "")
    preserved_fcode = candidate.get("f_code") or existing.get("f_code")
    preserved_slug = candidate.get("slug") or existing.get("slug")
    preserved_url = candidate.get("url") or existing.get("url")
    supplements: list[str] = list(existing.get("_html_supplements") or []) + list(candidate.get("_html_supplements") or [])

    if cand_q >= exist_q:
        merged_html = dict(candidate.get("html") or {})
        cherry_picked = False
        for sec, val in (existing.get("html") or {}).items():
            if not classify_yahoo_html(merged_html.get(sec))[0] and classify_yahoo_html(val)[0]:
                merged_html[sec] = val
                cherry_picked = True
        merged = {**candidate, "html": merged_html}
        if exist_file and exist_file != cand_file and exist_file != preserved_f2_file:
            if cherry_picked:
                supplements.append(exist_file)
            else:
                duplicate_sources.setdefault(yr, []).append(exist_file)
    else:
        merged_html = dict(existing.get("html") or {})
        cherry_picked = False
        for sec, val in (candidate.get("html") or {}).items():
            if not classify_yahoo_html(merged_html.get(sec))[0] and classify_yahoo_html(val)[0]:
                merged_html[sec] = val
                cherry_picked = True
        merged = {**existing, "html": merged_html}
        if cand_file and cand_file != exist_file and cand_file != preserved_f2_file:
            if cherry_picked:
                supplements.append(cand_file)
            else:
                duplicate_sources.setdefault(yr, []).append(cand_file)

    if preserved_f2:
        merged["f2_pages"] = preserved_f2
    if preserved_f2_file:
        merged["_f2_source_file"] = preserved_f2_file
    if preserved_lid:
        merged["league_id"] = preserved_lid
    if preserved_fcode:
        merged["f_code"] = preserved_fcode
    if preserved_slug:
        merged["slug"] = preserved_slug
    if preserved_url:
        merged["url"] = preserved_url
    if supplements:
        merged["_html_supplements"] = sorted(set(supplements))

    raw_seasons[yr] = merged


def _merge_weekly_supplements(
    weekly_supplements: dict[int, dict[str, str]],
    yr: int,
    new_weeks: dict[str, Any],
) -> None:
    """Merge weekly matchup HTML while never letting invalid/404 entries overwrite valid weeks."""
    bucket = weekly_supplements.setdefault(yr, {})
    for wk_k, val in new_weeks.items():
        wk_s = str(wk_k)
        if wk_s not in bucket or classify_yahoo_html(val)[0] or not classify_yahoo_html(bucket[wk_s])[0]:
            bucket[wk_s] = val


def load_all_yahoo_html(yahoo_dir: Path) -> tuple[dict[int, dict[str, Any]], dict[int, dict[str, Any]]]:
    """
    Scan data/yahoo_html/*.json and parse every valid season found.
    Supports:
      - Single-season files (`{"year": ..., "html": {...}}`)
      - Weekly supplement files (`{"year": ..., "matchups_by_week": {...}}`)
      - Team-page `f2` supplements (`{"year": ..., "league_id": ..., "pages": {"1": ..., ...}}`)
      - Combined multi-season batches (`{"seasons": {"2010": {"html": {...}, "matchups_by_week": {...}}}}`)
      - Slug-based batches (`{"slug": "thefund", "seasons": {"2002": {"url": ..., "html": {...}, "matchups_by_week": {...}}}}`)
    Returns (parsed_seasons, yahoo_fetch_diagnostics).
    """
    raw_seasons: dict[int, dict[str, Any]] = {}
    weekly_supplements: dict[int, dict[str, str]] = {}
    duplicate_sources: dict[int, list[str]] = {}
    if not yahoo_dir.exists():
        return {}, {}

    for jf in sorted(yahoo_dir.glob("*.json")):
        try:
            payload = load_json_any_encoding(jf)
        except Exception as exc:
            print(f"  [warn] Skipping non-JSON or unreadable file {jf.name}: {exc}")
            continue
        if not isinstance(payload, dict):
            continue
        if "seasons" in payload and isinstance(payload["seasons"], dict):
            slug = payload.get("slug")
            for yr_k, s_obj in payload["seasons"].items():
                if not isinstance(s_obj, dict):
                    continue
                yr = int(s_obj.get("year") or yr_k)
                if "html" in s_obj or isinstance(s_obj.get("pages"), dict):
                    entry = {**s_obj, "_source_file": jf.name}
                    if slug and not entry.get("slug"):
                        entry["slug"] = slug
                    if isinstance(s_obj.get("pages"), dict):
                        entry["f2_pages"] = s_obj["pages"]
                        entry["_f2_source_file"] = jf.name
                    _merge_raw_yahoo_season(raw_seasons, yr, entry, duplicate_sources)
                if isinstance(s_obj.get("matchups_by_week"), dict):
                    _merge_weekly_supplements(weekly_supplements, yr, s_obj["matchups_by_week"])
        elif "html" in payload and "year" in payload:
            yr = int(payload["year"])
            _merge_raw_yahoo_season(raw_seasons, yr, {**payload, "_source_file": jf.name}, duplicate_sources)
            if isinstance(payload.get("matchups_by_week"), dict):
                _merge_weekly_supplements(weekly_supplements, yr, payload["matchups_by_week"])
        elif "matchups_by_week" in payload and "year" in payload and isinstance(payload["matchups_by_week"], dict):
            yr = int(payload["year"])
            _merge_weekly_supplements(weekly_supplements, yr, payload["matchups_by_week"])
        elif isinstance(payload.get("pages"), dict) and "year" in payload:
            yr = int(payload["year"])
            entry = raw_seasons.setdefault(yr, {"year": yr, "html": {}, "_source_file": jf.name})
            entry["league_id"] = entry.get("league_id") or str(payload.get("league_id") or "")
            entry["f2_pages"] = payload["pages"]
            entry["_f2_source_file"] = jf.name

    parsed: dict[int, dict[str, Any]] = {}
    diagnostics: dict[int, dict[str, Any]] = {}

    for yr in sorted(set(raw_seasons.keys()) | set(weekly_supplements.keys())):
        s_obj = raw_seasons.get(yr) or {}
        htmls = s_obj.get("html") or {}

        # Validate every HTML endpoint cleanly
        valid_html: dict[str, str] = {}
        html_errors: dict[str, str] = {}
        for sec, val in htmls.items():
            ok, st = classify_yahoo_html(val)
            if ok:
                valid_html[sec] = val
            else:
                html_errors[sec] = st

        # Validate every f2 team page cleanly (skipping ERR_* / invalid shells)
        valid_f2_pages: dict[str, str] = {}
        f2_errors: dict[str, str] = {}
        for tid_k, pg_val in sorted(
            (s_obj.get("f2_pages") or {}).items(),
            key=lambda kv: int(kv[0]) if str(kv[0]).isdigit() else 999,
        ):
            ok, st = classify_yahoo_html(pg_val)
            if ok:
                valid_f2_pages[str(tid_k)] = pg_val
            else:
                f2_errors[str(tid_k)] = st

        # Validate every weekly matchup HTML cleanly
        valid_weeks: dict[str, str] = {}
        week_errors: dict[str, str] = {}
        for wk_str, wk_val in sorted(
            weekly_supplements.get(yr, {}).items(),
            key=lambda kv: int(kv[0]) if str(kv[0]).isdigit() else 999,
        ):
            ok, st = classify_yahoo_html(wk_val)
            if ok:
                valid_weeks[str(wk_str)] = wk_val
            else:
                week_errors[str(wk_str)] = st

        dup_files = sorted(set(duplicate_sources.get(yr) or []))
        if dup_files:
            f2_tag = (
                f" + {s_obj['_f2_source_file']}"
                if s_obj.get("_f2_source_file") and s_obj.get("_f2_source_file") != s_obj.get("_source_file")
                else ""
            )
            print(
                f"  [info] Yahoo {yr}: preferred {s_obj.get('_source_file')}{f2_tag}"
                f" over duplicate batch entry in {', '.join(dup_files)}."
            )

        diag_entry: dict[str, Any] = {
            "source_file": s_obj.get("_source_file"),
            "f2_pages_source": s_obj.get("_f2_source_file"),
            "superseded_sources": dup_files if dup_files else None,
            "slug": s_obj.get("slug"),
            "url": s_obj.get("url"),
            "html_ok": sorted(valid_html.keys()),
            "html_errors": html_errors,
            "f2_pages_ok_count": len(valid_f2_pages),
            "f2_pages_errors": f2_errors if f2_errors else None,
            "weeks_ok_count": len(valid_weeks),
            "weeks_ok": sorted(int(w) for w in valid_weeks if w.isdigit()),
            "weeks_errors_count": len(week_errors),
            "weeks_error_sample": dict(list(week_errors.items())[:3]),
        }
        if s_obj.get("f_code"):
            diag_entry["f_code"] = s_obj["f_code"]
        if s_obj.get("_html_supplements"):
            diag_entry["html_supplements"] = s_obj["_html_supplements"]
        diagnostics[yr] = diag_entry

        # If ALL Yahoo endpoints failed (e.g. Yahoo Error #152 / soft error), skip Yahoo merge so Excel stands clean
        if not valid_html and not valid_weeks and not valid_f2_pages:
            print(f"  [warn] Yahoo {yr}: all endpoints failed/soft-errored ({html_errors}); falling back to Excel-only.")
            continue

        home_html = valid_html.get("home", "")
        teams_html = valid_html.get("teams", "")
        draft_html = valid_html.get("draftresults", "")
        tx_html = valid_html.get("transactions", "")
        rb_html = valid_html.get("recordbook", "")
        matchup_html = valid_html.get("matchup", "")
        matchups_html = valid_html.get("matchups", "")

        league_name, smart_ad_ranked = parse_yahoo_smart_ad(home_html) if home_html else (None, [])
        if not league_name and home_html:
            league_name = extract_yahoo_title_league_name(home_html)

        league_id = None
        if home_html:
            lid_m = re.search(rf"/{yr}/f\d/(\d+)/\d+", home_html)
            if lid_m:
                league_id = lid_m.group(1)
        if not league_id:
            league_id = str(s_obj.get("league_id") or "") or None

        teams = parse_yahoo_teams(teams_html) if teams_html else []
        bracket = parse_yahoo_playoff_bracket(home_html) if home_html else []
        final_week, home_matchups, records_by_tid = parse_yahoo_home_matchups(home_html) if home_html else (None, [], {})
        if matchups_html:
            _, m_page_ms, m_page_recs = parse_yahoo_home_matchups(matchups_html)
            for tid_k, rec_v in m_page_recs.items():
                records_by_tid.setdefault(tid_k, rec_v)
            if m_page_ms:
                home_matchups = home_matchups + m_page_ms
        draft = parse_yahoo_draft(draft_html) if draft_html else None
        transactions = parse_yahoo_transactions(tx_html) if tx_html else (parse_yahoo_transactions(home_html) if home_html else [])
        recordbook = parse_yahoo_recordbook(rb_html) if rb_html else []
        boxscore = parse_yahoo_matchup_boxscore(matchup_html) if matchup_html else None
        if boxscore and isinstance(boxscore.get("_team_records"), dict):
            for tid_k, rec_v in boxscore.pop("_team_records").items():
                records_by_tid.setdefault(tid_k, rec_v)

        # Supplementary / combined weekly HTML (2010-2023)
        extra_matchups: list[dict[str, Any]] = []
        for wk_str, wk_html in valid_weeks.items():
            wk_num = int(wk_str) if wk_str.isdigit() else None
            _, wk_ms, wk_recs = parse_yahoo_home_matchups(wk_html)
            if wk_recs:
                for tid_k, rec_v in wk_recs.items():
                    records_by_tid.setdefault(tid_k, rec_v)
            if wk_ms:
                for m in wk_ms:
                    if m["week"] is None:
                        m["week"] = wk_num
                    extra_matchups.append(m)
            else:
                bs = parse_yahoo_matchup_boxscore(wk_html)
                if bs and bs.get("team1") and bs.get("team2") and bs["team1"]["points"] is not None and bs["team2"]["points"] is not None:
                    p1, p2 = bs["team1"]["points"], bs["team2"]["points"]
                    t1_id, t2_id = bs["team1"]["team_id"], bs["team2"]["team_id"]
                    extra_matchups.append({
                        "matchup_id": 1,
                        "week": bs["week"] or wk_num,
                        "team1": {"team_id": t1_id, "team_name": bs["team1"]["team_name"], "points": p1, "projected_points": None},
                        "team2": {"team_id": t2_id, "team_name": bs["team2"]["team_name"], "points": p2, "projected_points": None},
                        "winner_team_id": t1_id if p1 > p2 else (t2_id if p2 > p1 else None),
                        "margin": round(abs(p1 - p2), 2),
                    })
        if extra_matchups:
            home_matchups = home_matchups + extra_matchups

        # Extract teams, W-L-T/final rank/points, and deduplicated matchups from f1/f2 team pages
        f2_teams: list[dict[str, Any]] = []
        if valid_f2_pages:
            f2_teams, f2_matchups = parse_yahoo_f_pages(valid_f2_pages, league_id, records_by_tid, home_matchups)
            if f2_matchups:
                home_matchups = home_matchups + f2_matchups

        # If `teams` page was HTTP_404 (e.g. 2002-2009 slug archives), synthesize from home HTML
        # and enrich/backfill all teams from valid f2 team pages when present.
        if not teams and home_html:
            teams = synthesize_teams_from_home(home_html, smart_ad_ranked, bracket, home_matchups, records_by_tid)
        if f2_teams:
            if not teams:
                teams = f2_teams
            else:
                existing_by_tid = {t["team_id"]: t for t in teams if t.get("team_id")}
                for ft in f2_teams:
                    ex_t = existing_by_tid.get(ft["team_id"])
                    if ex_t is not None:
                        if not ex_t.get("manager_name") and ft.get("manager_name"):
                            ex_t["manager_name"] = ft["manager_name"]
                        if not ex_t.get("yahoo_profile") and ft.get("yahoo_profile"):
                            ex_t["yahoo_profile"] = ft["yahoo_profile"]
                        if ex_t.get("final_rank") is None and ft.get("final_rank") is not None:
                            ex_t["final_rank"] = ft["final_rank"]
                        if ex_t.get("points_for") is None and ft.get("points_for") is not None:
                            ex_t["points_for"] = ft["points_for"]
                    else:
                        teams.append(ft)
                        existing_by_tid[ft["team_id"]] = ft

        # Derive final_rank from SmartAd ranked team list (matches 1..N order cleanly)
        rank_by_tname: dict[str, int] = {}
        for idx, (_, tname) in enumerate(smart_ad_ranked, 1):
            rank_by_tname[tname.lower()] = idx

        # Derive playoff seeds from bracket
        seed_by_tid: dict[str, int] = {}
        playoff_tids: set[str] = set()
        for g in bracket:
            for side in (g["team1"], g["team2"]):
                if side and side.get("team_id"):
                    playoff_tids.add(side["team_id"])
                    if side.get("seed") is not None:
                        seed_by_tid[side["team_id"]] = side["seed"]
            # Bye games (g1 = seed 1, g4 = seed 2)
            if g["is_bye"] and g["team1"] and g["team1"].get("team_id"):
                if g["game_id"] == "g1":
                    seed_by_tid.setdefault(g["team1"]["team_id"], 1)
                elif g["game_id"] == "g4":
                    seed_by_tid.setdefault(g["team1"]["team_id"], 2)
        # Infer missing seeds 3 and 4 from quarterfinal opponents (3 plays 6, 4 plays 5)
        for g in bracket:
            if g["round"] == 1 and not g["is_bye"] and g["team1"] and g["team2"]:
                s1, s2 = g["team1"].get("seed"), g["team2"].get("seed")
                t1, t2 = g["team1"].get("team_id"), g["team2"].get("team_id")
                if s1 is None and s2 in (5, 6) and t1:
                    seed_by_tid.setdefault(t1, 9 - s2)
                elif s2 is None and s1 in (5, 6) and t2:
                    seed_by_tid.setdefault(t2, 9 - s1)

        # Merge record/rank/seed/points into team objects
        for t in teams:
            tid = t["team_id"]
            rec = records_by_tid.get(tid or "", {})
            t["wins"] = rec.get("wins")
            t["losses"] = rec.get("losses")
            t["ties"] = rec.get("ties")
            t["final_rank"] = rec.get("final_rank") or t.get("final_rank") or rank_by_tname.get(t["team_name"].lower())
            if rec.get("points_for") is not None and t.get("points_for") is None:
                t["points_for"] = rec["points_for"]
            t["playoff_seed"] = seed_by_tid.get(tid or "")
            t["made_playoffs"] = (tid in playoff_tids) if playoff_tids else None

        parsed[yr] = {
            "year": yr,
            "league_id": league_id,
            "league_name": league_name,
            "source_file": s_obj.get("_source_file"),
            "slug": s_obj.get("slug"),
            "teams": teams,
            "playoff_bracket": bracket,
            "final_week": final_week,
            "home_matchups": home_matchups,
            "draft": draft,
            "transactions": transactions,
            "recordbook": recordbook,
            "featured_box_score": boxscore,
        }

    return parsed, diagnostics


# ---------------------------------------------------------------------------
# 3. Sleeper Parser
# ---------------------------------------------------------------------------

def resolve_sleeper_player(pid: str, players_nfl: dict[str, Any], meta: dict[str, Any] | None = None) -> dict[str, Any]:
    p = players_nfl.get(str(pid)) or {}
    meta = meta or {}
    name = p.get("full_name")
    if not name:
        fn = p.get("first_name") or meta.get("first_name") or ""
        ln = p.get("last_name") or meta.get("last_name") or ""
        name = f"{fn} {ln}".strip() or str(pid)
    pos = p.get("position") or meta.get("position")
    team = p.get("team") or meta.get("team")
    return {
        "player_id": str(pid),
        "player_name": name,
        "position": pos,
        "nfl_team": team,
    }


def compute_sleeper_final_ranks(
    rosters: list[dict[str, Any]],
    winners_bracket: list[dict[str, Any]],
    losers_bracket: list[dict[str, Any]],
    num_teams: int,
    playoff_teams: int,
    playoff_type: int,
) -> dict[int, int]:
    """
    Determine final season ranks (1..num_teams) for Sleeper rosters from winners & losers brackets.
    Note: Sleeper `playoff_type == 0` uses a Toilet Bowl losers bracket where `w` is the team
    advancing deeper toward last place (i.e. `p == 1` winner finishes in `num_teams`th place).
    """
    ranks: dict[int, int] = {}

    # Winners bracket explicit placement games (p=1 -> 1st/2nd, p=3 -> 3rd/4th, p=5 -> 5th/6th, ...)
    wb_teams: set[int] = set()
    for g in winners_bracket:
        for k in ("t1", "t2", "w", "l"):
            if g.get(k) is not None:
                wb_teams.add(int(g[k]))
        p = g.get("p")
        w = g.get("w")
        l = g.get("l")
        if p is not None and w is not None and l is not None:
            ranks[int(w)] = int(p)
            ranks[int(l)] = int(p) + 1

    # Handle odd-sized playoff brackets (e.g. 7 playoff teams -> 7th place eliminated in R2 consolation)
    if playoff_teams % 2 == 1:
        # Look for consolation/elimination game in winners bracket whose loser doesn't advance
        advanced_to_final_round = set()
        max_r = max((g.get("r", 0) for g in winners_bracket), default=0)
        for g in winners_bracket:
            if g.get("r") == max_r:
                for k in ("t1", "t2"):
                    if g.get(k) is not None:
                        advanced_to_final_round.add(int(g[k]))
        eliminated_before_final = [rid for rid in wb_teams if rid not in advanced_to_final_round and rid not in ranks]
        if len(eliminated_before_final) == 1:
            ranks[eliminated_before_final[0]] = playoff_teams

    # Losers bracket
    lb_teams: set[int] = set()
    for g in losers_bracket:
        for k in ("t1", "t2", "w", "l"):
            if g.get(k) is not None:
                lb_teams.add(int(g[k]))

    if playoff_type == 0:
        # Toilet Bowl: p=1 winner is LAST (num_teams), p=1 loser is num_teams - 1,
        # p=3 winner is num_teams - 2, p=3 loser is num_teams - 3, etc.
        for g in losers_bracket:
            p = g.get("p")
            w = g.get("w")
            l = g.get("l")
            if p is not None and w is not None and l is not None:
                ranks[int(w)] = num_teams - (int(p) - 1)
                ranks[int(l)] = num_teams - int(p)
        # If odd number of teams in losers bracket (e.g. 5 teams in 12-team / 7-playoff league),
        # the team that won R1 (recorded as `l` in Toilet Bowl!) is safe at `playoff_teams + 1` (8th).
        non_playoff_count = num_teams - playoff_teams
        if non_playoff_count % 2 == 1:
            max_r = max((g.get("r", 0) for g in losers_bracket), default=0)
            in_final_r = set()
            for g in losers_bracket:
                if g.get("r") == max_r:
                    for k in ("t1", "t2"):
                        if g.get(k) is not None:
                            in_final_r.add(int(g[k]))
            safe_r1 = [rid for rid in lb_teams if rid not in in_final_r and rid not in ranks]
            if len(safe_r1) == 1:
                ranks[safe_r1[0]] = playoff_teams + 1
    else:
        # Standard consolation bracket (higher p = better finish starting at playoff_teams + 1)
        for g in losers_bracket:
            p = g.get("p")
            w = g.get("w")
            l = g.get("l")
            if p is not None and w is not None and l is not None:
                ranks[int(w)] = playoff_teams + int(p)
                ranks[int(l)] = playoff_teams + int(p) + 1

    return ranks


def parse_sleeper_season(
    season_path: Path,
    players_nfl: dict[str, Any],
) -> dict[str, Any]:
    raw = load_json_any_encoding(season_path)
    year = int(raw["season"])
    league = raw["league"]
    settings = league.get("settings") or {}
    scoring = league.get("scoring_settings") or {}

    num_teams = int(settings.get("num_teams") or len(raw.get("rosters") or []))
    playoff_teams = int(settings.get("playoff_teams") or 6)
    playoff_week_start = int(settings.get("playoff_week_start") or 15)
    reg_season_weeks = playoff_week_start - 1
    last_scored_leg = int(settings.get("last_scored_leg") or settings.get("leg") or 17)
    playoff_type = int(settings.get("playoff_type") or 0)
    league_median = bool(settings.get("league_average_match"))
    status = league.get("status") or "complete"

    users_by_id = {u["user_id"]: u for u in raw.get("users") or []}
    rosters = raw.get("rosters") or []
    winners_bracket = raw.get("winners_bracket") or []
    losers_bracket = raw.get("losers_bracket") or []

    # Map roster_id -> owner metadata
    roster_meta: dict[int, dict[str, Any]] = {}
    for r in rosters:
        rid = int(r["roster_id"])
        uid = r.get("owner_id")
        u = users_by_id.get(uid) or {}
        disp = u.get("display_name") or f"User {uid}"
        tname = clean_text((u.get("metadata") or {}).get("team_name") or disp)
        avatar = (u.get("metadata") or {}).get("avatar")
        if not avatar and u.get("avatar"):
            avatar = f"https://sleepercdn.com/avatars/thumbs/{u['avatar']}"

        co_owners = []
        for co_uid in (r.get("co_owners") or []):
            co_u = users_by_id.get(co_uid) or {}
            co_owners.append(co_u.get("display_name") or co_uid)

        oid = SLEEPER_USER_TO_OWNER.get(str(uid)) or SLEEPER_DISPLAY_TO_OWNER.get(disp.lower()) or slugify(disp)
        roster_meta[rid] = {
            "roster_id": rid,
            "owner_id": oid,
            "sleeper_user_id": str(uid) if uid else None,
            "sleeper_display_name": disp,
            "co_owner": ", ".join(co_owners) if co_owners else None,
            "team_name": tname,
            "avatar_url": avatar,
            "roster_obj": r,
        }

    # Compute final ranks from brackets
    final_ranks = compute_sleeper_final_ranks(
        rosters, winners_bracket, losers_bracket, num_teams, playoff_teams, playoff_type
    )

    # Regular season ranking (by wins desc, points_for desc)
    def reg_sort_key(r: dict[str, Any]) -> tuple[float, float, float]:
        st = r.get("settings") or {}
        w = int(st.get("wins") or 0)
        ti = int(st.get("ties") or 0)
        fpts = float(st.get("fpts") or 0) + float(st.get("fpts_decimal") or 0) / 100.0
        return (w + 0.5 * ti, fpts, -int(r["roster_id"]))

    sorted_reg = sorted(rosters, key=reg_sort_key, reverse=True)
    reg_rank_by_rid = {int(r["roster_id"]): idx for idx, r in enumerate(sorted_reg, 1)}

    # Playoff membership from winners_bracket (plus #1 seed who may have a bye)
    playoff_rids: set[int] = set()
    for g in winners_bracket:
        for k in ("t1", "t2", "w", "l"):
            if g.get(k) is not None:
                playoff_rids.add(int(g[k]))
    if not playoff_rids:
        playoff_rids = {int(r["roster_id"]) for r in sorted_reg[:playoff_teams]}

    # Parse matchups by week (weeks 1..last_scored_leg, plus scheduled week 17 if post_season)
    max_week_to_parse = max(last_scored_leg, playoff_week_start + 2)
    matchups_by_week: dict[str, list[dict[str, Any]]] = {}
    h2h_records: dict[int, dict[str, int]] = defaultdict(lambda: {"wins": 0, "losses": 0, "ties": 0})
    weekly_highs: dict[int, int] = defaultdict(int)
    # Also map (week, rid) -> points for bracket enrichment
    week_rid_points: dict[tuple[int, int], float] = {}

    for wk in range(1, min(max_week_to_parse, 18) + 1):
        wk_list = (raw.get("matchups_by_week") or {}).get(str(wk)) or []
        if not wk_list:
            continue
        # Skip Week 18 exhibition rows (no matchup_id)
        if wk > playoff_week_start + 2 and all(m.get("matchup_id") is None for m in wk_list):
            continue

        is_playoff_wk = wk >= playoff_week_start
        by_mid: dict[int, list[dict[str, Any]]] = defaultdict(list)
        scored_in_wk: list[tuple[int, float]] = []

        for m in wk_list:
            rid = int(m["roster_id"])
            pts = round(float(m.get("points") or 0.0), 2)
            week_rid_points[(wk, rid)] = pts
            if pts > 0:
                scored_in_wk.append((rid, pts))
            mid = m.get("matchup_id")
            if mid is not None:
                by_mid[int(mid)].append(m)

        # Track regular season weekly high score winner
        if not is_playoff_wk and scored_in_wk:
            max_pts = max(p for _, p in scored_in_wk)
            for rid, pts in scored_in_wk:
                if pts == max_pts:
                    weekly_highs[rid] += 1

        wk_games: list[dict[str, Any]] = []
        for mid in sorted(by_mid.keys()):
            pair = by_mid[mid]
            if len(pair) != 2:
                continue
            pair.sort(key=lambda x: int(x["roster_id"]))
            m1, m2 = pair[0], pair[1]
            r1, r2 = int(m1["roster_id"]), int(m2["roster_id"])
            p1, p2 = round(float(m1.get("points") or 0.0), 2), round(float(m2.get("points") or 0.0), 2)
            played = (p1 > 0 or p2 > 0) and wk <= last_scored_leg

            winner_oid = None
            if played:
                if p1 > p2:
                    winner_oid = roster_meta[r1]["owner_id"]
                    if not is_playoff_wk:
                        h2h_records[r1]["wins"] += 1
                        h2h_records[r2]["losses"] += 1
                elif p2 > p1:
                    winner_oid = roster_meta[r2]["owner_id"]
                    if not is_playoff_wk:
                        h2h_records[r2]["wins"] += 1
                        h2h_records[r1]["losses"] += 1
                else:
                    if not is_playoff_wk:
                        h2h_records[r1]["ties"] += 1
                        h2h_records[r2]["ties"] += 1

            def compact_starters(m_obj: dict[str, Any]) -> list[dict[str, Any]]:
                starters = m_obj.get("starters") or []
                s_pts = m_obj.get("starters_points") or []
                out = []
                for idx, pid in enumerate(starters):
                    if not pid or str(pid) == "0":
                        continue
                    pinfo = resolve_sleeper_player(str(pid), players_nfl)
                    pt = round(float(s_pts[idx]), 2) if idx < len(s_pts) and s_pts[idx] is not None else 0.0
                    out.append({
                        "player_name": pinfo["player_name"],
                        "position": pinfo["position"],
                        "nfl_team": pinfo["nfl_team"],
                        "points": pt,
                    })
                return out

            wk_games.append({
                "matchup_id": mid,
                "week": wk,
                "is_playoff": is_playoff_wk,
                "played": played,
                "team1": {
                    "owner_id": roster_meta[r1]["owner_id"],
                    "team_id": str(r1),
                    "team_name": roster_meta[r1]["team_name"],
                    "points": p1,
                    "starters": compact_starters(m1) if played else [],
                },
                "team2": {
                    "owner_id": roster_meta[r2]["owner_id"],
                    "team_id": str(r2),
                    "team_name": roster_meta[r2]["team_name"],
                    "points": p2,
                    "starters": compact_starters(m2) if played else [],
                },
                "winner_owner_id": winner_oid,
                "margin": round(abs(p1 - p2), 2) if played else None,
            })

        if wk_games:
            matchups_by_week[str(wk)] = wk_games

    # Build unified playoff bracket (winners + losers)
    bracket_games: list[dict[str, Any]] = []

    def add_sleeper_bracket(b_list: list[dict[str, Any]], b_type: str) -> None:
        max_r = max((int(g.get("r") or 1) for g in b_list), default=1)
        for g in b_list:
            r_num = int(g.get("r") or 1)
            wk = playoff_week_start + (r_num - 1)
            p_val = g.get("p")
            t1_rid = int(g["t1"]) if g.get("t1") is not None else None
            t2_rid = int(g["t2"]) if g.get("t2") is not None else None
            w_rid = int(g["w"]) if g.get("w") is not None else None

            if b_type == "winners":
                if p_val == 1:
                    r_label = "Championship"
                elif p_val == 3:
                    r_label = "3rd Place"
                elif p_val == 5:
                    r_label = "5th Place"
                elif r_num == 1:
                    r_label = "Quarterfinal"
                elif r_num == max_r - 1:
                    r_label = "Semifinal"
                else:
                    r_label = f"Round {r_num}"
                place_game = int(p_val) if p_val is not None else None
            else:
                if p_val == 1:
                    r_label = "Toilet Bowl Final" if playoff_type == 0 else "Consolation Final"
                    place_game = num_teams if playoff_type == 0 else playoff_teams + 1
                elif p_val == 3:
                    r_label = f"{num_teams - 2}th/{num_teams - 3}th Place" if playoff_type == 0 else "Consolation 3rd"
                    place_game = num_teams - 2 if playoff_type == 0 else playoff_teams + 3
                else:
                    r_label = f"Toilet Bowl R{r_num}" if playoff_type == 0 else f"Consolation R{r_num}"
                    place_game = None

            def side_obj(rid: int | None) -> dict[str, Any] | None:
                if rid is None or rid not in roster_meta:
                    return None
                rm = roster_meta[rid]
                return {
                    "owner_id": rm["owner_id"],
                    "team_id": str(rid),
                    "team_name": rm["team_name"],
                    "seed": reg_rank_by_rid.get(rid),
                    "score": week_rid_points.get((wk, rid)) if wk <= last_scored_leg else None,
                }

            # For Toilet Bowl, clarify actual higher-scoring team vs bracket advancement
            s1, s2 = side_obj(t1_rid), side_obj(t2_rid)
            winner_oid = roster_meta[w_rid]["owner_id"] if w_rid in roster_meta else None
            if b_type == "losers" and playoff_type == 0 and s1 and s2 and s1["score"] is not None and s2["score"] is not None:
                # For display consistency, winner_owner_id is the game's actual higher scorer,
                # while bracket_advance_owner_id notes who advanced in the Toilet Bowl.
                actual_winner = s1["owner_id"] if s1["score"] > s2["score"] else (s2["owner_id"] if s2["score"] > s1["score"] else None)
            else:
                actual_winner = winner_oid

            bracket_games.append({
                "game_id": f"{b_type[0]}{g.get('m')}",
                "bracket_type": b_type,
                "round": r_num,
                "round_label": r_label,
                "week": wk,
                "place_game": place_game,
                "is_bye": False,
                "team1": s1,
                "team2": s2,
                "winner_owner_id": actual_winner,
            })

    add_sleeper_bracket(winners_bracket, "winners")
    add_sleeper_bracket(losers_bracket, "losers")

    # Parse draft
    draft_obj = None
    drafts = raw.get("drafts") or []
    if drafts:
        d0 = drafts[0]
        did = d0["draft_id"]
        d_settings = d0.get("settings") or {}
        raw_picks = (raw.get("draft_picks") or {}).get(did) or []
        picks = []
        for pk in raw_picks:
            rid = int(pk["roster_id"])
            rm = roster_meta.get(rid, {})
            meta = pk.get("metadata") or {}
            pinfo = resolve_sleeper_player(str(pk["player_id"]), players_nfl, meta)
            picks.append({
                "pick": int(pk["pick_no"]),
                "round": int(pk["round"]),
                "draft_slot": int(pk["draft_slot"]) if pk.get("draft_slot") is not None else None,
                "owner_id": rm.get("owner_id"),
                "team_id": str(rid),
                "team_name": rm.get("team_name"),
                "player_id": f"sleeper:{pinfo['player_id']}",
                "player_name": pinfo["player_name"],
                "position": pinfo["position"],
                "nfl_team": pinfo["nfl_team"],
                "cost": safe_int(meta.get("amount")),
                "is_keeper": bool(pk.get("is_keeper")),
            })
        draft_obj = {
            "type": d0.get("type") or "snake",
            "rounds": int(d_settings.get("rounds") or (max((p["round"] for p in picks), default=0))),
            "total_picks": len(picks),
            "picks": picks,
        }

    # Parse transactions (complete ones only) and count moves/trades per roster
    transactions: list[dict[str, Any]] = []
    moves_count: dict[int, int] = defaultdict(int)
    trades_count: dict[int, int] = defaultdict(int)

    for wk_str, tx_list in sorted((raw.get("transactions_by_week") or {}).items(), key=lambda kv: int(kv[0])):
        wk_num = int(wk_str)
        for tx in tx_list or []:
            if tx.get("status") != "complete":
                continue
            tx_type = tx.get("type") or "unknown"
            rids = [int(r) for r in (tx.get("roster_ids") or [])]
            for rid in rids:
                if tx_type == "trade":
                    trades_count[rid] += 1
                elif tx_type in ("waiver", "free_agent"):
                    moves_count[rid] += 1

            adds = []
            for pid, to_rid in (tx.get("adds") or {}).items():
                pinfo = resolve_sleeper_player(str(pid), players_nfl)
                rm = roster_meta.get(int(to_rid), {})
                adds.append({
                    "player_name": pinfo["player_name"],
                    "position": pinfo["position"],
                    "nfl_team": pinfo["nfl_team"],
                    "to_owner_id": rm.get("owner_id"),
                    "to_team_name": rm.get("team_name"),
                })

            drops = []
            for pid, from_rid in (tx.get("drops") or {}).items():
                pinfo = resolve_sleeper_player(str(pid), players_nfl)
                rm = roster_meta.get(int(from_rid), {})
                drops.append({
                    "player_name": pinfo["player_name"],
                    "position": pinfo["position"],
                    "nfl_team": pinfo["nfl_team"],
                    "from_owner_id": rm.get("owner_id"),
                    "from_team_name": rm.get("team_name"),
                })

            tx_settings = tx.get("settings") or {}
            created_ms = tx.get("status_updated") or tx.get("created")
            iso_ts = (
                datetime.fromtimestamp(created_ms / 1000.0, tz=timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
                if created_ms
                else None
            )

            transactions.append({
                "id": str(tx.get("transaction_id") or ""),
                "week": wk_num,
                "timestamp": iso_ts,
                "type": tx_type,
                "teams": [
                    {"owner_id": roster_meta[rid]["owner_id"], "team_name": roster_meta[rid]["team_name"]}
                    for rid in rids if rid in roster_meta
                ],
                "adds": adds,
                "drops": drops,
                "faab_bid": safe_int(tx_settings.get("waiver_bid")),
            })

    # Build standings rows
    waiver_budget_total = int(settings.get("waiver_budget") or 100)
    standings: list[dict[str, Any]] = []
    for r in rosters:
        rid = int(r["roster_id"])
        rm = roster_meta[rid]
        st = r.get("settings") or {}
        wins = int(st.get("wins") or 0)
        losses = int(st.get("losses") or 0)
        ties = int(st.get("ties") or 0)
        fpts = round(float(st.get("fpts") or 0) + float(st.get("fpts_decimal") or 0) / 100.0, 2)
        fpts_ag = round(float(st.get("fpts_against") or 0) + float(st.get("fpts_against_decimal") or 0) / 100.0, 2)
        ppts = round(float(st.get("ppts") or 0) + float(st.get("ppts_decimal") or 0) / 100.0, 2) if st.get("ppts") is not None else None
        waiver_used = int(st.get("waiver_budget_used") or 0)

        h2h = h2h_records[rid]
        med_w = wins - h2h["wins"] if league_median else None
        med_l = losses - h2h["losses"] if league_median else None

        standings.append({
            "owner_id": rm["owner_id"],
            "team_id": str(rid),
            "team_name": rm["team_name"],
            "co_owner": rm["co_owner"],
            "sleeper_user_id": rm["sleeper_user_id"],
            "sleeper_display_name": rm["sleeper_display_name"],
            "avatar_url": rm["avatar_url"],
            "final_rank": final_ranks.get(rid),
            "reg_season_rank": reg_rank_by_rid.get(rid),
            "playoff_seed": reg_rank_by_rid.get(rid) if rid in playoff_rids else None,
            "made_playoffs": rid in playoff_rids,
            "wins": wins,
            "losses": losses,
            "ties": ties,
            "h2h_wins": h2h["wins"],
            "h2h_losses": h2h["losses"],
            "h2h_ties": h2h["ties"],
            "median_wins": med_w,
            "median_losses": med_l,
            "points_for": fpts,
            "points_against": fpts_ag,
            "max_points_for": ppts,
            "moves": moves_count[rid],
            "trades": trades_count[rid],
            "waiver_budget_used": waiver_used,
            "waiver_budget_remaining": max(0, waiver_budget_total - waiver_used),
            "weekly_high_scores": weekly_highs[rid],
        })

    if status == "complete":
        standings.sort(key=lambda x: (x["final_rank"] if x["final_rank"] is not None else 999, x["reg_season_rank"] or 999))
    else:
        standings.sort(key=lambda x: (x["reg_season_rank"] if x["reg_season_rank"] is not None else 999, x["team_name"]))

    return {
        "year": year,
        "league_id": str(raw.get("league_id") or ""),
        "league_name": clean_text(league.get("name") or "The Fund est. 2002"),
        "status": status,
        "num_teams": num_teams,
        "playoff_teams": playoff_teams,
        "league_median_scoring": league_median,
        "settings": {
            "playoff_week_start": playoff_week_start,
            "regular_season_weeks": reg_season_weeks,
            "last_scored_week": last_scored_leg,
            "waiver_budget": waiver_budget_total,
            "roster_positions": league.get("roster_positions") or [],
            "scoring_summary": {
                "ppr": scoring.get("rec", 0.0),
                "pass_td": scoring.get("pass_td"),
                "rush_td": scoring.get("rush_td"),
                "rec_td": scoring.get("rec_td"),
                "pass_yd": scoring.get("pass_yd"),
                "rush_yd": scoring.get("rush_yd"),
                "rec_yd": scoring.get("rec_yd"),
            },
        },
        "standings": standings,
        "playoff_bracket": bracket_games,
        "matchups_by_week": matchups_by_week,
        "draft": draft_obj,
        "transactions": transactions,
    }


# ---------------------------------------------------------------------------
# 4. Merge & Aggregate Everything into Frontend-Ready `league_data.json`
# ---------------------------------------------------------------------------

def resolve_yahoo_owner(
    team_obj: dict[str, Any],
    year: int,
    excel_season: dict[str, Any] | None,
) -> str:
    """Resolve a Yahoo team row to a canonical owner_id."""
    prof = (team_obj.get("yahoo_profile") or "").strip().lower()
    if prof and prof in YAHOO_PROFILE_TO_OWNER:
        return YAHOO_PROFILE_TO_OWNER[prof]

    tname_low = clean_text(team_obj.get("team_name") or "").lower()
    if not prof and tname_low in KNOWN_TEAM_NAME_TO_OWNER:
        return KNOWN_TEAM_NAME_TO_OWNER[tname_low]

    email = (team_obj.get("_email_internal") or "").strip().lower()
    if email and email in EMAIL_TO_OWNER:
        return EMAIL_TO_OWNER[email]

    if tname_low in KNOWN_TEAM_NAME_TO_OWNER:
        return KNOWN_TEAM_NAME_TO_OWNER[tname_low]

    # Fallback: cross-match by (year, final_rank) against Excel standings!
    # Super helpful when 2002-2019 Yahoo HTML files with old team names are added later.
    rk = team_obj.get("final_rank")
    if rk is not None and excel_season:
        for oid, ex_rk in excel_season.get("finishes", {}).items():
            if ex_rk == rk:
                return oid

    mgr = clean_text(team_obj.get("manager_name") or "")
    if mgr:
        return slugify(mgr)
    return slugify(tname_low or f"team_{team_obj.get('team_id', 'x')}")


def build_archive(root_dir: Path) -> dict[str, Any]:
    # 1. Auto-pick newest Excel workbook (.xlsx or .xls) & parse
    wb_path = find_newest_workbook(root_dir)
    excel_data = parse_excel_summary(wb_path)

    # 2. Load & parse all Yahoo HTML JSON files
    yahoo_dir = root_dir / "data" / "yahoo_html"
    yahoo_seasons, yahoo_diagnostics = load_all_yahoo_html(yahoo_dir)

    # 3. Load Sleeper NFL player map + Sleeper season JSON files
    sleeper_dir = root_dir / "data" / "sleeper"
    players_path = sleeper_dir / "players_nfl.json"
    players_nfl = load_json_any_encoding(players_path) if players_path.exists() else {}

    sleeper_seasons: dict[int, dict[str, Any]] = {}
    if sleeper_dir.exists():
        for jf in sorted(sleeper_dir.glob("20*.json")):
            s_parsed = parse_sleeper_season(jf, players_nfl)
            sleeper_seasons[s_parsed["year"]] = s_parsed

    # Determine full year range
    all_years = sorted(
        set(excel_data["seasons"].keys())
        | set(yahoo_seasons.keys())
        | set(sleeper_seasons.keys())
    )

    # Initialize canonical owner directory from Excel + any new Sleeper/Yahoo owners
    owners_dir: dict[str, dict[str, Any]] = {}
    for oid, ex_o in excel_data["owners"].items():
        owners_dir[oid] = {
            "owner_id": oid,
            "name": ex_o["name"],
            "co_owner": None,
            "excel_team_name": ex_o["excel_team_name"],
            "excel_reported": ex_o["excel_reported"],
            "yahoo_profiles": set(),
            "sleeper_user_ids": set(),
            "sleeper_display_names": set(),
            "team_names_by_year": {},
            "finishes_by_year": {},
        }

    def ensure_owner(oid: str, display_name: str) -> dict[str, Any]:
        if oid not in owners_dir:
            owners_dir[oid] = {
                "owner_id": oid,
                "name": display_name,
                "co_owner": None,
                "excel_team_name": None,
                "excel_reported": None,
                "yahoo_profiles": set(),
                "sleeper_user_ids": set(),
                "sleeper_display_names": set(),
                "team_names_by_year": {},
                "finishes_by_year": {},
            }
        return owners_dir[oid]

    # Merge each season
    seasons_out: dict[str, dict[str, Any]] = {}
    data_coverage: dict[str, dict[str, bool]] = {}

    for yr in all_years:
        ex_s = excel_data["seasons"].get(yr)
        yh_s = yahoo_seasons.get(yr)
        sl_s = sleeper_seasons.get(yr)

        theme = normalize_theme((ex_s or {}).get("theme"))
        financials = (ex_s or {}).get("financials") or {
            "entry_fee": None,
            "payouts": {"first": None, "second": None, "third": None},
            "weekly_prize": None,
            "shit_king_penalty": None,
            "total_prize_pool": None,
            "total_fees": None,
        }
        p1_amt = financials["payouts"]["first"] or 0.0
        p2_amt = financials["payouts"]["second"] or 0.0
        p3_amt = financials["payouts"]["third"] or 0.0
        fee_amt = financials["entry_fee"]
        sk_amt = financials.get("shit_king_penalty") or 0.0
        sk_oid_excel = (ex_s or {}).get("shit_king_owner")

        if sl_s is not None:
            # --- Sleeper-backed season (2024-2026) ---
            platform = "sleeper"
            status = sl_s["status"]
            num_teams = sl_s["num_teams"]
            playoff_teams = sl_s["playoff_teams"]
            league_name = sl_s["league_name"]
            league_id = sl_s["league_id"]
            league_median = sl_s["league_median_scoring"]

            standings: list[dict[str, Any]] = []
            for row in sl_s["standings"]:
                oid = row["owner_id"]
                owner_rec = ensure_owner(oid, row["sleeper_display_name"])
                if row.get("co_owner"):
                    owner_rec["co_owner"] = row["co_owner"]
                if row.get("sleeper_user_id"):
                    owner_rec["sleeper_user_ids"].add(row["sleeper_user_id"])
                if row.get("sleeper_display_name"):
                    owner_rec["sleeper_display_names"].add(row["sleeper_display_name"])
                owner_rec["team_names_by_year"][yr] = row["team_name"]

                # Final rank: Sleeper bracket is authoritative for 2025+; Excel matches 2024 identically
                rk = row["final_rank"]
                if rk is None and ex_s and oid in ex_s["finishes"]:
                    rk = ex_s["finishes"][oid]
                if rk is not None:
                    owner_rec["finishes_by_year"][yr] = rk

                payout = p1_amt if rk == 1 else (p2_amt if rk == 2 else (p3_amt if rk == 3 else 0.0))
                is_sk = sk_amt > 0 and ((sk_oid_excel and oid == sk_oid_excel) or (not sk_oid_excel and rk == num_teams))
                sk_pen = sk_amt if is_sk else 0.0
                has_fin = financials["payouts"]["first"] is not None

                standings.append({
                    "owner_id": oid,
                    "owner_name": owner_rec["name"],
                    "co_owner": row["co_owner"],
                    "team_id": row["team_id"],
                    "team_name": row["team_name"],
                    "avatar_url": row["avatar_url"],
                    "final_rank": rk,
                    "reg_season_rank": row["reg_season_rank"],
                    "playoff_seed": row["playoff_seed"],
                    "made_playoffs": row["made_playoffs"],
                    "wins": row["wins"],
                    "losses": row["losses"],
                    "ties": row["ties"],
                    "h2h_wins": row["h2h_wins"],
                    "h2h_losses": row["h2h_losses"],
                    "h2h_ties": row["h2h_ties"],
                    "median_wins": row["median_wins"],
                    "median_losses": row["median_losses"],
                    "points_for": row["points_for"],
                    "points_against": row["points_against"],
                    "max_points_for": row["max_points_for"],
                    "moves": row["moves"],
                    "trades": row["trades"],
                    "waiver_budget_used": row["waiver_budget_used"],
                    "waiver_budget_remaining": row["waiver_budget_remaining"],
                    "weekly_high_scores": row["weekly_high_scores"],
                    "entry_fee": fee_amt,
                    "payout_top3": payout if has_fin else None,
                    "shit_king_penalty": sk_pen if has_fin else None,
                    "payout_net": round(payout - sk_pen, 2) if has_fin else None,
                })

            if status == "complete":
                standings.sort(key=lambda s: (s["final_rank"] if s["final_rank"] is not None else 999, s["reg_season_rank"] or 999))
            else:
                standings.sort(key=lambda s: (s["reg_season_rank"] if s["reg_season_rank"] is not None else 999, s["team_name"]))

            # Add owner_name to bracket & matchups & draft
            def enrich_owner_name(oid_val: str | None) -> str | None:
                return owners_dir[oid_val]["name"] if oid_val and oid_val in owners_dir else None

            for g in sl_s["playoff_bracket"]:
                for side_k in ("team1", "team2"):
                    if g.get(side_k):
                        g[side_k]["owner_name"] = enrich_owner_name(g[side_k]["owner_id"])

            for wk_games in sl_s["matchups_by_week"].values():
                for g in wk_games:
                    g["team1"]["owner_name"] = enrich_owner_name(g["team1"]["owner_id"])
                    g["team2"]["owner_name"] = enrich_owner_name(g["team2"]["owner_id"])

            if sl_s["draft"]:
                for pk in sl_s["draft"]["picks"]:
                    pk["owner_name"] = enrich_owner_name(pk["owner_id"])

            seasons_out[str(yr)] = {
                "year": yr,
                "theme": theme,
                "theme_note": theme_note,
                "league_name": league_name,
                "platform": platform,
                "status": status,
                "league_id": league_id,
                "num_teams": num_teams,
                "playoff_teams": playoff_teams,
                "league_median_scoring": league_median,
                "draft_type": sl_s["draft"]["type"] if sl_s["draft"] else None,
                "financials": financials,
                "settings": sl_s["settings"],
                "standings": standings,
                "playoff_bracket": sl_s["playoff_bracket"],
                "matchups_by_week": sl_s["matchups_by_week"],
                "featured_box_score": None,
                "draft": sl_s["draft"],
                "transactions": sl_s["transactions"],
                "recordbook": [],
            }

        elif yh_s is not None:
            # --- Yahoo HTML-backed season (2002-2008, 2010-2023) ---
            platform = "yahoo"
            status = "complete"
            league_name = yh_s["league_name"] or (f"Taylor's {theme} Fund" if theme else f"Beer Fund ({yr})")
            league_id = yh_s["league_id"]

            # Audit Excel theme against Yahoo's actual historical league title (fixes 2003/2004 Vodka/Tequila swap)
            theme_note = None
            yt_m = re.search(r"Taylor'?s\s+(.+?)\s+Fund\b", league_name, re.I)
            if yt_m:
                yahoo_title_theme = clean_text(yt_m.group(1))
                if yahoo_title_theme and theme and yahoo_title_theme.lower() != theme.lower():
                    theme_note = (
                        f"Excel row 3 listed '{theme}' (transposed between 2003 & 2004); "
                        f"aligned with Yahoo league title '{league_name}'."
                    )
                    theme = yahoo_title_theme

            is_excel_override = yr in EXCEL_AUTHORITATIVE_PLAYOFF_OVERRIDES
            override_note = EXCEL_AUTHORITATIVE_PLAYOFF_OVERRIDES.get(yr)

            # Resolve team_id -> owner_id and team_name -> owner_id
            tid_to_owner: dict[str, str] = {}
            tname_to_owner: dict[str, str] = {}
            tid_to_team: dict[str, dict[str, Any]] = {}

            for t in yh_s["teams"]:
                # For Excel-override years (e.g. 2003), do NOT use Yahoo final_rank to guess owner!
                t_for_resolve = {**t, "final_rank": None} if is_excel_override else t
                oid = resolve_yahoo_owner(t_for_resolve, yr, ex_s)
                owner_rec = ensure_owner(oid, t["manager_name"] or oid.title())
                if t.get("yahoo_profile"):
                    owner_rec["yahoo_profiles"].add(t["yahoo_profile"])
                owner_rec["team_names_by_year"][yr] = t["team_name"]
                if t.get("team_id"):
                    tid_to_owner[t["team_id"]] = oid
                    tid_to_team[t["team_id"]] = t
                tname_to_owner[t["team_name"].lower()] = oid

            num_teams = max(len(yh_s["teams"]), len(ex_s["finishes"]) if ex_s else 0) or 12
            if is_excel_override and ex_s:
                shaded_rks = [ex_s["finishes"][o] for o in ex_s["playoff_shaded"] if o in ex_s["finishes"]]
                playoff_teams = max(shaded_rks) if shaded_rks else (4 if num_teams <= 10 else 6)
            else:
                playoff_teams = len({
                    side["team_id"]
                    for g in yh_s["playoff_bracket"]
                    for side in (g["team1"], g["team2"])
                    if side and side.get("team_id")
                }) or (6 if num_teams >= 12 else 4)

            standings = []
            seen_oids_in_szn: set[str] = set()
            for t in yh_s["teams"]:
                oid = tid_to_owner[t["team_id"]] if t.get("team_id") in tid_to_owner else tname_to_owner[t["team_name"].lower()]
                if oid in seen_oids_in_szn:
                    continue
                seen_oids_in_szn.add(oid)
                owner_rec = owners_dir[oid]
                # Excel finish is ALWAYS canonical; fall back to Yahoo only if absent from Excel
                rk = (ex_s["finishes"].get(oid) if ex_s else None)
                if rk is None and not is_excel_override:
                    rk = t.get("final_rank")
                if rk is not None:
                    owner_rec["finishes_by_year"][yr] = rk

                if (is_excel_override or yr <= 2008) and ex_s:
                    made_po = (rk is not None and rk <= 3) or (oid in ex_s["playoff_shaded"])
                else:
                    made_po = t.get("made_playoffs")
                    if made_po is None:
                        made_po = (rk is not None and rk <= playoff_teams)
                    if ex_s and oid in ex_s["playoff_shaded"]:
                        made_po = True

                payout = p1_amt if rk == 1 else (p2_amt if rk == 2 else (p3_amt if rk == 3 else 0.0))
                is_sk = sk_amt > 0 and ((sk_oid_excel and oid == sk_oid_excel) or (not sk_oid_excel and rk == num_teams))
                sk_pen = sk_amt if is_sk else 0.0
                has_fin = financials["payouts"]["first"] is not None

                standings.append({
                    "owner_id": oid,
                    "owner_name": owner_rec["name"],
                    "co_owner": None,
                    "team_id": t["team_id"],
                    "team_name": t["team_name"],
                    "avatar_url": t["avatar_url"],
                    "final_rank": rk,
                    "reg_season_rank": None if is_excel_override else t["playoff_seed"],
                    "playoff_seed": None if is_excel_override else t["playoff_seed"],
                    "made_playoffs": bool(made_po),
                    "wins": t["wins"],
                    "losses": t["losses"],
                    "ties": t["ties"],
                    "h2h_wins": t["wins"],
                    "h2h_losses": t["losses"],
                    "h2h_ties": t["ties"],
                    "median_wins": None,
                    "median_losses": None,
                    "points_for": t.get("points_for"),
                    "points_against": None,
                    "max_points_for": None,
                    "moves": t["moves"],
                    "trades": t["trades"],
                    "waiver_budget_used": (100 - t["waiver_budget_remaining"]) if t["waiver_budget_remaining"] is not None else None,
                    "waiver_budget_remaining": t["waiver_budget_remaining"],
                    "weekly_high_scores": None,
                    "entry_fee": fee_amt,
                    "payout_top3": payout if has_fin else None,
                    "shit_king_penalty": sk_pen if has_fin else None,
                    "payout_net": round(payout - sk_pen, 2) if has_fin else None,
                })

            # Backfill any remaining owners from Excel when Yahoo `teams` page was HTTP_404 (e.g. 2002-2008)
            if ex_s:
                for oid, rk in sorted(ex_s["finishes"].items(), key=lambda kv: kv[1]):
                    if oid in seen_oids_in_szn:
                        continue
                    seen_oids_in_szn.add(oid)
                    owner_rec = owners_dir[oid]
                    owner_rec["finishes_by_year"][yr] = rk
                    made_po = (rk <= 3) or (oid in ex_s["playoff_shaded"])
                    payout = p1_amt if rk == 1 else (p2_amt if rk == 2 else (p3_amt if rk == 3 else 0.0))
                    is_sk = sk_amt > 0 and ((sk_oid_excel and oid == sk_oid_excel) or (not sk_oid_excel and rk == num_teams))
                    sk_pen = sk_amt if is_sk else 0.0
                    has_fin = financials["payouts"]["first"] is not None
                    standings.append({
                        "owner_id": oid,
                        "owner_name": owner_rec["name"],
                        "co_owner": None,
                        "team_id": None,
                        "team_name": owner_rec["excel_team_name"] or owner_rec["name"],
                        "avatar_url": None,
                        "final_rank": rk,
                        "reg_season_rank": None,
                        "playoff_seed": None,
                        "made_playoffs": bool(made_po),
                        "wins": None,
                        "losses": None,
                        "ties": None,
                        "h2h_wins": None,
                        "h2h_losses": None,
                        "h2h_ties": None,
                        "median_wins": None,
                        "median_losses": None,
                        "points_for": None,
                        "points_against": None,
                        "max_points_for": None,
                        "moves": None,
                        "trades": None,
                        "waiver_budget_used": None,
                        "waiver_budget_remaining": None,
                        "weekly_high_scores": None,
                        "entry_fee": fee_amt,
                        "payout_top3": payout if has_fin else None,
                        "shit_king_penalty": sk_pen if has_fin else None,
                        "payout_net": round(payout - sk_pen, 2) if has_fin else None,
                    })

            standings.sort(key=lambda s: (s["final_rank"] if s["final_rank"] is not None else 999, s["team_name"]))
            if (is_excel_override or yr <= 2008) and ex_s:
                playoff_teams = sum(1 for r in standings if r["made_playoffs"])

            # Normalize Yahoo playoff bracket with owner_ids
            norm_bracket = []
            for g in yh_s["playoff_bracket"]:
                def norm_side(side: dict[str, Any] | None) -> dict[str, Any] | None:
                    if not side:
                        return None
                    tid = side.get("team_id")
                    oid = tid_to_owner.get(tid or "") or tname_to_owner.get((side.get("team_name") or "").lower())
                    return {
                        "owner_id": oid,
                        "owner_name": owners_dir[oid]["name"] if oid in owners_dir else None,
                        "team_id": tid,
                        "team_name": side.get("team_name"),
                        "seed": None if is_excel_override else side.get("seed"),
                        "score": side.get("score"),
                    }

                wtid = g.get("winner_team_id")
                w_oid = tid_to_owner.get(wtid or "")
                norm_bracket.append({
                    "game_id": g["game_id"],
                    "bracket_type": g["bracket_type"],
                    "round": g["round"],
                    "round_label": g["round_label"],
                    "week": g["week"],
                    "place_game": g["place_game"],
                    "is_bye": g["is_bye"],
                    "authoritative": not is_excel_override,
                    "team1": norm_side(g["team1"]),
                    "team2": norm_side(g["team2"]),
                    "winner_owner_id": w_oid,
                })

            # Populate matchups_by_week from playoff bracket games + home/weekly matchups
            po_weeks_from_bracket = [g["week"] for g in norm_bracket if g.get("week") is not None]
            playoff_week_start = min(po_weeks_from_bracket) if po_weeks_from_bracket else (14 if yr <= 2020 else 15)

            matchups_by_week: dict[str, list[dict[str, Any]]] = defaultdict(list)
            seen_pairs_per_week: dict[int, set[tuple[str, str]]] = defaultdict(set)

            # First add home/supplemental weekly matchups (deduplicated per week, carrying projected_points)
            for m in yh_s["home_matchups"]:
                wk = m["week"]
                if wk is None:
                    continue
                t1, t2 = m["team1"], m["team2"]
                o1 = tid_to_owner.get(t1["team_id"])
                o2 = tid_to_owner.get(t2["team_id"])
                pair_key = tuple(sorted([str(t1["team_id"]), str(t2["team_id"])]))
                if pair_key in seen_pairs_per_week[wk]:
                    continue
                seen_pairs_per_week[wk].add(pair_key)
                matchups_by_week[str(wk)].append({
                    "matchup_id": len(matchups_by_week[str(wk)]) + 1,
                    "week": wk,
                    "is_playoff": wk >= playoff_week_start,
                    "played": True,
                    "team1": {
                        "owner_id": o1,
                        "owner_name": owners_dir[o1]["name"] if o1 in owners_dir else None,
                        "team_id": t1["team_id"],
                        "team_name": t1["team_name"],
                        "points": t1["points"],
                        "projected_points": t1["projected_points"],
                    },
                    "team2": {
                        "owner_id": o2,
                        "owner_name": owners_dir[o2]["name"] if o2 in owners_dir else None,
                        "team_id": t2["team_id"],
                        "team_name": t2["team_name"],
                        "points": t2["points"],
                        "projected_points": t2["projected_points"],
                    },
                    "winner_owner_id": tid_to_owner.get(m["winner_team_id"] or ""),
                    "margin": m["margin"],
                })

            # Add playoff bracket games from earlier playoff weeks (e.g. Week 14/15/16) not already added
            for g in norm_bracket:
                if g["is_bye"] or not g["team1"] or not g["team2"] or g["week"] is None:
                    continue
                wk = g["week"]
                t1_id = g["team1"]["team_id"] or ""
                t2_id = g["team2"]["team_id"] or ""
                pair_key = tuple(sorted([t1_id, t2_id]))
                if pair_key in seen_pairs_per_week[wk]:
                    # Attach round_label to existing weekly matchup if missing
                    for existing in matchups_by_week[str(wk)]:
                        ep = tuple(sorted([str(existing["team1"]["team_id"]), str(existing["team2"]["team_id"])]))
                        if ep == pair_key and not existing.get("round_label"):
                            existing["round_label"] = g["round_label"]
                    continue
                seen_pairs_per_week[wk].add(pair_key)
                p1, p2 = g["team1"]["score"], g["team2"]["score"]
                if p1 is None or p2 is None:
                    continue
                matchups_by_week[str(wk)].append({
                    "matchup_id": len(matchups_by_week[str(wk)]) + 1,
                    "week": wk,
                    "is_playoff": True,
                    "played": True,
                    "round_label": g["round_label"],
                    "team1": {
                        "owner_id": g["team1"]["owner_id"],
                        "owner_name": g["team1"]["owner_name"],
                        "team_id": t1_id,
                        "team_name": g["team1"]["team_name"],
                        "points": p1,
                    },
                    "team2": {
                        "owner_id": g["team2"]["owner_id"],
                        "owner_name": g["team2"]["owner_name"],
                        "team_id": t2_id,
                        "team_name": g["team2"]["team_name"],
                        "points": p2,
                    },
                    "winner_owner_id": g["winner_owner_id"],
                    "margin": round(abs(p1 - p2), 2),
                })

            matchups_by_week = dict(sorted(matchups_by_week.items(), key=lambda kv: int(kv[0])))

            # If full regular-season weekly matchups are present (e.g. 2023_weeks.json),
            # compute exact regular-season W-L-T, PF, PA, weekly high scores, and reg_season_rank!
            reg_wks_present = [
                int(wk_k) for wk_k, gs in matchups_by_week.items()
                if any(not g.get("is_playoff") for g in gs)
            ]
            if len(reg_wks_present) >= 13:
                reg_stats: dict[str, dict[str, Any]] = defaultdict(lambda: {
                    "wins": 0, "losses": 0, "ties": 0,
                    "pf": 0.0, "pa": 0.0, "weekly_highs": 0,
                })
                for wk_num in sorted(reg_wks_present):
                    gs = matchups_by_week[str(wk_num)]
                    wk_scores: list[tuple[str, float]] = []
                    for g in gs:
                        if g.get("is_playoff"):
                            continue
                        o1, o2 = g["team1"].get("owner_id"), g["team2"].get("owner_id")
                        p1, p2 = g["team1"].get("points"), g["team2"].get("points")
                        if not o1 or not o2 or p1 is None or p2 is None:
                            continue
                        reg_stats[o1]["pf"] += p1
                        reg_stats[o1]["pa"] += p2
                        reg_stats[o2]["pf"] += p2
                        reg_stats[o2]["pa"] += p1
                        wk_scores.append((o1, p1))
                        wk_scores.append((o2, p2))
                        if p1 > p2:
                            reg_stats[o1]["wins"] += 1
                            reg_stats[o2]["losses"] += 1
                        elif p2 > p1:
                            reg_stats[o2]["wins"] += 1
                            reg_stats[o1]["losses"] += 1
                        else:
                            reg_stats[o1]["ties"] += 1
                            reg_stats[o2]["ties"] += 1
                    if wk_scores:
                        max_p = max(sc for _, sc in wk_scores)
                        for o_k, sc in wk_scores:
                            if sc == max_p:
                                reg_stats[o_k]["weekly_highs"] += 1

                # Rank regular season by wins+0.5*ties desc, PF desc
                ranked_reg = sorted(
                    standings,
                    key=lambda r: (
                        reg_stats[r["owner_id"]]["wins"] + 0.5 * reg_stats[r["owner_id"]]["ties"],
                        reg_stats[r["owner_id"]]["pf"],
                    ),
                    reverse=True,
                )
                computed_reg_rank = {r["owner_id"]: idx for idx, r in enumerate(ranked_reg, 1)}
                for r in standings:
                    st_r = reg_stats[r["owner_id"]]
                    r["wins"] = st_r["wins"]
                    r["losses"] = st_r["losses"]
                    r["ties"] = st_r["ties"]
                    r["h2h_wins"] = st_r["wins"]
                    r["h2h_losses"] = st_r["losses"]
                    r["h2h_ties"] = st_r["ties"]
                    r["points_for"] = round(st_r["pf"], 2)
                    r["points_against"] = round(st_r["pa"], 2)
                    r["weekly_high_scores"] = st_r["weekly_highs"]
                    if r["reg_season_rank"] is None:
                        r["reg_season_rank"] = computed_reg_rank[r["owner_id"]]

            # Enrich draft picks with owner_id & round
            draft_out = None
            if yh_s["draft"]:
                picks_out = []
                for pk in yh_s["draft"]["picks"]:
                    oid = tname_to_owner.get(pk["team_name"].lower()) or KNOWN_TEAM_NAME_TO_OWNER.get(pk["team_name"].lower())
                    rnd = ((pk["pick"] - 1) // num_teams) + 1 if num_teams else None
                    picks_out.append({
                        "pick": pk["pick"],
                        "round": rnd,
                        "owner_id": oid,
                        "owner_name": owners_dir[oid]["name"] if oid in owners_dir else None,
                        "team_name": pk["team_name"],
                        "player_id": pk["player_id"],
                        "player_name": pk["player_name"],
                        "position": pk["position"],
                        "nfl_team": pk["nfl_team"],
                        "cost": pk["cost"],
                        "is_keeper": pk["is_keeper"],
                    })
                draft_out = {
                    "type": yh_s["draft"]["type"],
                    "rounds": max((p["round"] for p in picks_out if p["round"]), default=0),
                    "total_picks": len(picks_out),
                    "picks": picks_out,
                }

            # Enrich Yahoo transactions
            tx_out = []
            for tx in yh_s["transactions"]:
                oid = tid_to_owner.get(tx["team_id"] or "") or tname_to_owner.get((tx["team_name"] or "").lower())
                tx_out.append({
                    "type": tx["type"],
                    "date_str": tx["date_str"],
                    "teams": [{"owner_id": oid, "team_name": tx["team_name"]}],
                    "adds": [
                        {
                            "player_name": a["player_name"],
                            "position": a["position"],
                            "nfl_team": a["nfl_team"],
                            "to_owner_id": oid,
                            "source": a["note"],
                        }
                        for a in tx["adds"]
                    ],
                    "drops": [
                        {
                            "player_name": d["player_name"],
                            "position": d["position"],
                            "nfl_team": d["nfl_team"],
                            "from_owner_id": oid,
                            "dest": d["note"],
                        }
                        for d in tx["drops"]
                    ],
                })

            # Enrich featured box score
            box = yh_s["featured_box_score"]
            if box:
                for side_k in ("team1", "team2"):
                    if box.get(side_k):
                        tid = box[side_k].get("team_id")
                        oid = tid_to_owner.get(tid or "") or tname_to_owner.get((box[side_k].get("team_name") or "").lower())
                        box[side_k]["owner_id"] = oid
                        box[side_k]["owner_name"] = owners_dir[oid]["name"] if oid in owners_dir else None

            seasons_out[str(yr)] = {
                "year": yr,
                "theme": theme,
                "theme_note": theme_note,
                "league_name": league_name,
                "platform": platform,
                "status": status,
                "league_id": league_id,
                "num_teams": num_teams,
                "playoff_teams": playoff_teams,
                "league_median_scoring": False,
                "excel_override": is_excel_override,
                "playoff_seeding_authoritative": not is_excel_override,
                "override_note": override_note,
                "draft_type": draft_out["type"] if draft_out else None,
                "financials": financials,
                "settings": {
                    "playoff_week_start": playoff_week_start,
                    "regular_season_weeks": playoff_week_start - 1,
                },
                "standings": standings,
                "playoff_bracket": norm_bracket,
                "matchups_by_week": matchups_by_week,
                "featured_box_score": box,
                "draft": draft_out,
                "transactions": tx_out,
                "recordbook": yh_s["recordbook"],
            }

        else:
            # --- Excel-only historical season (2002-2019 until Yahoo HTML is added) ---
            platform = "excel"
            status = "complete"
            finishes = ex_s["finishes"]
            num_teams = len(finishes)
            # Determine playoff cutoff from Excel shading (ranks 1..3 won money, grey fill = made playoffs without cashing)
            shaded_ranks = [finishes[oid] for oid in ex_s["playoff_shaded"] if oid in finishes]
            if shaded_ranks:
                playoff_teams = max(shaded_ranks)
            else:
                playoff_teams = 4 if num_teams <= 10 else 6

            standings = []
            for oid, rk in sorted(finishes.items(), key=lambda kv: kv[1]):
                owner_rec = owners_dir[oid]
                owner_rec["finishes_by_year"][yr] = rk
                made_po = (rk <= 3) or (oid in ex_s["playoff_shaded"]) or (rk <= playoff_teams)
                payout = p1_amt if rk == 1 else (p2_amt if rk == 2 else (p3_amt if rk == 3 else 0.0))
                is_sk = sk_amt > 0 and ((sk_oid_excel and oid == sk_oid_excel) or (not sk_oid_excel and rk == num_teams))
                sk_pen = sk_amt if is_sk else 0.0
                has_fin = financials["payouts"]["first"] is not None
                standings.append({
                    "owner_id": oid,
                    "owner_name": owner_rec["name"],
                    "co_owner": None,
                    "team_id": None,
                    "team_name": owner_rec["excel_team_name"] or owner_rec["name"],
                    "avatar_url": None,
                    "final_rank": rk,
                    "reg_season_rank": None,
                    "playoff_seed": None,
                    "made_playoffs": made_po,
                    "wins": None,
                    "losses": None,
                    "ties": None,
                    "h2h_wins": None,
                    "h2h_losses": None,
                    "h2h_ties": None,
                    "median_wins": None,
                    "median_losses": None,
                    "points_for": t.get("points_for"),
                    "points_against": None,
                    "max_points_for": None,
                    "moves": None,
                    "trades": None,
                    "waiver_budget_used": None,
                    "waiver_budget_remaining": None,
                    "weekly_high_scores": None,
                    "entry_fee": fee_amt,
                    "payout_top3": payout if has_fin else None,
                    "shit_king_penalty": sk_pen if has_fin else None,
                    "payout_net": round(payout - sk_pen, 2) if has_fin else None,
                })

            seasons_out[str(yr)] = {
                "year": yr,
                "theme": theme,
                "league_name": f"{theme} Fund ({yr})" if theme else f"Beer Fund ({yr})",
                "platform": platform,
                "status": status,
                "league_id": None,
                "num_teams": num_teams,
                "playoff_teams": playoff_teams,
                "league_median_scoring": False,
                "draft_type": None,
                "financials": financials,
                "settings": None,
                "standings": standings,
                "playoff_bracket": [],
                "matchups_by_week": {},
                "featured_box_score": None,
                "draft": None,
                "transactions": [],
                "recordbook": [],
            }

        # Populate podium & shit_king shortcuts + matchup coverage flags on season object
        s_obj = seasons_out[str(yr)]
        by_rk = {r["final_rank"]: r for r in s_obj["standings"] if r["final_rank"] is not None}
        for key, target_rk in (("champion", 1), ("runner_up", 2), ("third_place", 3)):
            row = by_rk.get(target_rk)
            s_obj[key] = (
                {
                    "owner_id": row["owner_id"],
                    "owner_name": row["owner_name"],
                    "team_name": row["team_name"],
                }
                if row
                else None
            )

        sk_row = next((r for r in s_obj["standings"] if (r.get("shit_king_penalty") or 0) > 0), None)
        s_obj["shit_king"] = (
            {
                "owner_id": sk_row["owner_id"],
                "owner_name": sk_row["owner_name"],
                "team_name": sk_row["team_name"],
                "penalty": sk_row["shit_king_penalty"],
            }
            if sk_row
            else None
        )

        reg_weeks_avail = sorted(
            int(wk) for wk, games in s_obj["matchups_by_week"].items()
            if any(not g.get("is_playoff") for g in games)
        )
        po_weeks_avail = sorted(
            int(wk) for wk, games in s_obj["matchups_by_week"].items()
            if any(g.get("is_playoff") for g in games)
        )
        if len(reg_weeks_avail) >= 13:
            m_cov = "full"
        elif po_weeks_avail:
            m_cov = "playoffs_only"
        else:
            m_cov = "none"
        s_obj["matchup_coverage"] = m_cov
        s_obj["regular_season_weeks_available"] = reg_weeks_avail
        s_obj["playoff_weeks_available"] = po_weeks_avail

        data_coverage[str(yr)] = {
            "excel": ex_s is not None,
            "yahoo_html": yh_s is not None,
            "sleeper": sl_s is not None,
            "matchup_coverage": m_cov,
            "regular_season_weeks_count": len(reg_weeks_avail),
            "playoff_weeks_count": len(po_weeks_avail),
            "has_bracket": bool(s_obj["playoff_bracket"]),
            "has_matchups": bool(s_obj["matchups_by_week"]),
            "has_full_schedule": m_cov == "full",
            "has_draft": s_obj["draft"] is not None,
            "has_transactions": bool(s_obj["transactions"]),
            "has_recordbook": bool(s_obj["recordbook"]),
            "yahoo_endpoints": yahoo_diagnostics.get(yr),
        }

    # -----------------------------------------------------------------------
    # 5. Compute Career Owner Stats, Head-to-Head Matrix, and League Records
    # -----------------------------------------------------------------------

    latest_year = max(all_years)
    completed_years = [yr for yr in all_years if seasons_out[str(yr)]["status"] == "complete"]

    # Build Head-to-Head matrix & single-game records from all played matchups
    h2h_matrix: dict[str, dict[str, dict[str, Any]]] = defaultdict(lambda: defaultdict(lambda: {
        "wins": 0,
        "losses": 0,
        "ties": 0,
        "points_for": 0.0,
        "points_against": 0.0,
        "playoff_wins": 0,
        "playoff_losses": 0,
        "last_meeting_year": None,
    }))

    all_team_games: list[dict[str, Any]] = []
    all_matchup_margins: list[dict[str, Any]] = []

    for yr in all_years:
        s_obj = seasons_out[str(yr)]
        for wk_str, games in s_obj["matchups_by_week"].items():
            wk = int(wk_str)
            for g in games:
                if not g.get("played"):
                    continue
                t1, t2 = g["team1"], g["team2"]
                o1, o2 = t1.get("owner_id"), t2.get("owner_id")
                p1, p2 = t1.get("points"), t2.get("points")
                if p1 is None or p2 is None or (p1 == 0 and p2 == 0):
                    continue
                is_po = bool(g.get("is_playoff"))

                # Record individual scores (exclude 0.0 unplayed/empty slots)
                for side, opp in ((t1, t2), (t2, t1)):
                    if side["points"] and side["points"] > 0:
                        all_team_games.append({
                            "year": yr,
                            "week": wk,
                            "is_playoff": is_po,
                            "owner_id": side["owner_id"],
                            "owner_name": side["owner_name"],
                            "team_name": side["team_name"],
                            "points": side["points"],
                            "opponent_owner_id": opp["owner_id"],
                            "opponent_name": opp["owner_name"],
                            "opponent_points": opp["points"],
                        })

                if p1 > 0 and p2 > 0:
                    winner, loser = (t1, t2) if p1 >= p2 else (t2, t1)
                    margin = round(abs(p1 - p2), 2)
                    all_matchup_margins.append({
                        "year": yr,
                        "week": wk,
                        "is_playoff": is_po,
                        "margin": margin,
                        "winner_owner_id": winner["owner_id"],
                        "winner_name": winner["owner_name"],
                        "winner_team": winner["team_name"],
                        "winner_points": winner["points"],
                        "loser_owner_id": loser["owner_id"],
                        "loser_name": loser["owner_name"],
                        "loser_team": loser["team_name"],
                        "loser_points": loser["points"],
                    })

                if o1 and o2 and o1 != o2:
                    rec12 = h2h_matrix[o1][o2]
                    rec21 = h2h_matrix[o2][o1]
                    rec12["points_for"] = round(rec12["points_for"] + p1, 2)
                    rec12["points_against"] = round(rec12["points_against"] + p2, 2)
                    rec21["points_for"] = round(rec21["points_for"] + p2, 2)
                    rec21["points_against"] = round(rec21["points_against"] + p1, 2)
                    rec12["last_meeting_year"] = yr
                    rec21["last_meeting_year"] = yr

                    if p1 > p2:
                        rec12["wins"] += 1
                        rec21["losses"] += 1
                        if is_po:
                            rec12["playoff_wins"] += 1
                            rec21["playoff_losses"] += 1
                    elif p2 > p1:
                        rec21["wins"] += 1
                        rec12["losses"] += 1
                        if is_po:
                            rec21["playoff_wins"] += 1
                            rec12["playoff_losses"] += 1
                    else:
                        rec12["ties"] += 1
                        rec21["ties"] += 1

    # Aggregate owner career objects
    owners_list: list[dict[str, Any]] = []
    for oid, orec in owners_dir.items():
        completed_rows = []
        all_rows = []
        for yr in all_years:
            s_obj = seasons_out[str(yr)]
            for row in s_obj["standings"]:
                if row["owner_id"] == oid:
                    all_rows.append((yr, s_obj, row))
                    if s_obj["status"] == "complete" and row["final_rank"] is not None:
                        completed_rows.append((yr, s_obj, row))

        finishes_completed = [row["final_rank"] for _, _, row in completed_rows]
        n_completed = len(completed_rows)
        champs = [yr for yr, _, row in completed_rows if row["final_rank"] == 1]
        runner_ups = sum(1 for _, _, row in completed_rows if row["final_rank"] == 2)
        thirds = sum(1 for _, _, row in completed_rows if row["final_rank"] == 3)
        podiums = len(champs) + runner_ups + thirds
        playoffs = sum(1 for _, _, row in completed_rows if row["made_playoffs"])
        lasts = sum(1 for _, s_obj, row in completed_rows if row["final_rank"] == s_obj["num_teams"])

        total_fees = round(sum(row["entry_fee"] for _, _, row in completed_rows if row["entry_fee"] is not None), 2)
        total_top3 = round(sum(row["payout_top3"] for _, _, row in completed_rows if row["payout_top3"] is not None), 2)
        total_sk_pen = round(sum(row["shit_king_penalty"] for _, _, row in completed_rows if row.get("shit_king_penalty") is not None), 2)
        total_net_prizes = round(total_top3 - total_sk_pen, 2)

        # Known W-L and points across all seasons with regular-season stats (including 2026 regular season)
        tot_w = sum(row["wins"] for _, _, row in all_rows if row["wins"] is not None)
        tot_l = sum(row["losses"] for _, _, row in all_rows if row["losses"] is not None)
        tot_t = sum(row["ties"] for _, _, row in all_rows if row["ties"] is not None)
        tot_h2h_w = sum(row["h2h_wins"] for _, _, row in all_rows if row["h2h_wins"] is not None)
        tot_h2h_l = sum(row["h2h_losses"] for _, _, row in all_rows if row["h2h_losses"] is not None)
        tot_h2h_t = sum(row["h2h_ties"] for _, _, row in all_rows if row["h2h_ties"] is not None)
        seasons_with_rec = sum(1 for _, _, row in all_rows if row["wins"] is not None)

        tot_pf = round(sum(row["points_for"] for _, _, row in all_rows if row["points_for"] is not None), 2)
        tot_pa = round(sum(row["points_against"] for _, _, row in all_rows if row["points_against"] is not None), 2)
        seasons_with_pts = sum(1 for _, _, row in all_rows if row["points_for"] is not None)

        tot_games = tot_w + tot_l + tot_t
        h2h_games = tot_h2h_w + tot_h2h_l + tot_h2h_t

        seasons_played = [yr for yr, _, _ in all_rows]
        active = latest_year in seasons_played

        # Chronological unique team name history
        team_history = [
            {"year": yr, "team_name": tname}
            for yr, tname in sorted(orec["team_names_by_year"].items())
        ]
        latest_tname = (
            team_history[-1]["team_name"]
            if team_history
            else (orec["excel_team_name"] or orec["name"])
        )

        # Longest consecutive playoff streak (completed seasons)
        max_po_streak = 0
        cur_streak = 0
        for _, _, row in completed_rows:
            if row["made_playoffs"]:
                cur_streak += 1
                max_po_streak = max(max_po_streak, cur_streak)
            else:
                cur_streak = 0

        owners_list.append({
            "owner_id": oid,
            "name": orec["name"],
            "co_owner": orec["co_owner"],
            "active": active,
            "current_team_name": latest_tname,
            "excel_team_name": orec["excel_team_name"],
            "team_names": team_history,
            "aliases": {
                "yahoo_profiles": sorted(orec["yahoo_profiles"]),
                "sleeper_user_ids": sorted(orec["sleeper_user_ids"]),
                "sleeper_display_names": sorted(orec["sleeper_display_names"]),
            },
            "seasons_played": seasons_played,
            "first_season": min(seasons_played) if seasons_played else None,
            "last_season": max(seasons_played) if seasons_played else None,
            "finishes_by_year": {str(yr): rk for yr, rk in sorted(orec["finishes_by_year"].items())},
            "career": {
                "seasons": n_completed,
                "championships": len(champs),
                "championship_years": champs,
                "runner_ups": runner_ups,
                "third_places": thirds,
                "podium_finishes": podiums,
                "podium_pct": round(podiums / n_completed, 4) if n_completed else 0.0,
                "playoff_appearances": playoffs,
                "playoff_pct": round(playoffs / n_completed, 4) if n_completed else 0.0,
                "longest_playoff_streak": max_po_streak,
                "last_places": lasts,
                "best_finish": min(finishes_completed) if finishes_completed else None,
                "worst_finish": max(finishes_completed) if finishes_completed else None,
                "avg_finish": round(statistics.mean(finishes_completed), 2) if finishes_completed else None,
                "total_fees": total_fees,
                "total_top3_prizes": total_top3,
                "total_shit_king_penalties": total_sk_pen,
                "total_net_prizes": total_net_prizes,
                "net_top3_profit": round(total_net_prizes - total_fees, 2),
                "avg_top3_prize": round(total_net_prizes / n_completed, 2) if n_completed else 0.0,
                "known_record": {
                    "wins": tot_w,
                    "losses": tot_l,
                    "ties": tot_t,
                    "win_pct": round((tot_w + 0.5 * tot_t) / tot_games, 4) if tot_games else None,
                    "h2h_wins": tot_h2h_w,
                    "h2h_losses": tot_h2h_l,
                    "h2h_ties": tot_h2h_t,
                    "h2h_win_pct": round((tot_h2h_w + 0.5 * tot_h2h_t) / h2h_games, 4) if h2h_games else None,
                    "points_for": tot_pf if seasons_with_pts else None,
                    "points_against": tot_pa if seasons_with_pts else None,
                    "seasons_with_record": seasons_with_rec,
                    "seasons_with_points": seasons_with_pts,
                },
                "excel_reported": orec["excel_reported"],
            },
        })

    owners_list.sort(
        key=lambda o: (
            -o["career"]["championships"],
            -o["career"]["total_net_prizes"],
            o["career"]["avg_finish"] if o["career"]["avg_finish"] is not None else 999,
            -o["career"]["seasons"],
        )
    )

    # All-time champions timeline & back-to-back streaks
    all_time_champions = []
    back_to_back = []
    prev_champ = None
    for yr in completed_years:
        s_obj = seasons_out[str(yr)]
        ch = s_obj["champion"]
        ru = s_obj["runner_up"]
        tp = s_obj["third_place"]
        if ch:
            all_time_champions.append({
                "year": yr,
                "theme": s_obj["theme"],
                "league_name": s_obj["league_name"],
                "owner_id": ch["owner_id"],
                "owner_name": ch["owner_name"],
                "team_name": ch["team_name"],
                "runner_up_owner_id": ru["owner_id"] if ru else None,
                "runner_up_name": ru["owner_name"] if ru else None,
                "runner_up_team": ru["team_name"] if ru else None,
                "third_place_name": tp["owner_name"] if tp else None,
            })
            if prev_champ and prev_champ["owner_id"] == ch["owner_id"] and yr == prev_champ["year"] + 1:
                back_to_back.append({
                    "owner_id": ch["owner_id"],
                    "owner_name": ch["owner_name"],
                    "years": [prev_champ["year"], yr],
                })
            prev_champ = {"year": yr, "owner_id": ch["owner_id"]}

    # Season highs (from seasons with points_for / wins)
    season_pf_records = []
    for yr in all_years:
        s_obj = seasons_out[str(yr)]
        for row in s_obj["standings"]:
            if row["points_for"] is not None:
                season_pf_records.append({
                    "year": yr,
                    "owner_id": row["owner_id"],
                    "owner_name": row["owner_name"],
                    "team_name": row["team_name"],
                    "points_for": row["points_for"],
                    "wins": row["wins"],
                    "losses": row["losses"],
                    "final_rank": row["final_rank"],
                })
    season_pf_records.sort(key=lambda x: x["points_for"], reverse=True)

    # Latest Yahoo all-time record book snapshot (covers 2006-2023 Yahoo era!)
    yahoo_all_time_rb = []
    if yahoo_seasons:
        latest_yh_yr = max(yahoo_seasons.keys())
        for cat in yahoo_seasons[latest_yh_yr].get("recordbook") or []:
            at_entries = [e for e in cat["entries"] if e["scope"] == "all_time"]
            if at_entries:
                yahoo_all_time_rb.append({
                    "category": cat["category"],
                    "metric": cat["metric"],
                    "as_of_year": latest_yh_yr,
                    "entries": at_entries,
                })

    # Financials summary + Weekly High-Score Prize Payouts (computed strictly from full regular-season weeks)
    fin_by_year = []
    weekly_prizes_by_year: list[dict[str, Any]] = []
    weekly_prizes_by_owner: dict[str, dict[str, Any]] = defaultdict(lambda: {
        "owner_id": None,
        "owner_name": None,
        "weeks_won": 0,
        "tie_weeks": 0,
        "total_payout": 0.0,
        "computed_years": set(),
    })
    total_weekly_prizes_computed = 0.0
    total_weekly_tie_weeks = 0

    for yr in all_years:
        s_obj = seasons_out[str(yr)]
        f = s_obj["financials"]
        wk_amt = f.get("weekly_prize")
        if f["entry_fee"] is not None or f["payouts"]["first"] is not None:
            fin_by_year.append({
                "year": yr,
                "theme": s_obj["theme"],
                "num_teams": s_obj["num_teams"],
                "entry_fee": f["entry_fee"],
                "first": f["payouts"]["first"],
                "second": f["payouts"]["second"],
                "third": f["payouts"]["third"],
                "weekly_prize": wk_amt,
                "shit_king_penalty": f.get("shit_king_penalty"),
                "total_fees": f["total_fees"],
                "total_prize_pool": f["total_prize_pool"],
            })

        if s_obj["matchup_coverage"] == "full":
            wk_winners_list = []
            yr_paid = 0.0
            yr_ties = 0
            for wk in s_obj["regular_season_weeks_available"]:
                gs = s_obj["matchups_by_week"].get(str(wk)) or []
                wk_scores = []
                for g in gs:
                    if g.get("is_playoff") or not g.get("played"):
                        continue
                    for side in (g["team1"], g["team2"]):
                        if side.get("owner_id") and side.get("points") is not None:
                            wk_scores.append(side)
                if not wk_scores:
                    continue
                max_pts = max(x["points"] for x in wk_scores)
                winners = [x for x in wk_scores if x["points"] == max_pts]
                is_tie = len(winners) > 1
                if is_tie:
                    yr_ties += 1
                    total_weekly_tie_weeks += 1
                share = round(wk_amt / len(winners), 2) if wk_amt is not None else None
                if share is not None:
                    yr_paid = round(yr_paid + share * len(winners), 2)
                w_entries = []
                for w in winners:
                    oid = w["owner_id"]
                    w_entries.append({
                        "owner_id": oid,
                        "owner_name": w["owner_name"],
                        "team_name": w["team_name"],
                        "payout": share,
                    })
                    if share is not None:
                        ow = weekly_prizes_by_owner[oid]
                        ow["owner_id"] = oid
                        ow["owner_name"] = w["owner_name"]
                        ow["weeks_won"] += 1
                        if is_tie:
                            ow["tie_weeks"] += 1
                        ow["total_payout"] = round(ow["total_payout"] + share, 2)
                        ow["computed_years"].add(yr)
                wk_winners_list.append({
                    "week": wk,
                    "score": max_pts,
                    "is_tie": is_tie,
                    "winners": w_entries,
                })

            if wk_amt is not None:
                total_weekly_prizes_computed = round(total_weekly_prizes_computed + yr_paid, 2)
                wp_status = "computed"
            else:
                wp_status = "payout_pending"

            weekly_prizes_by_year.append({
                "year": yr,
                "theme": s_obj["theme"],
                "status": wp_status,
                "weekly_prize": wk_amt,
                "weeks_computed": len(wk_winners_list),
                "tie_weeks": yr_ties,
                "total_weekly_paid": yr_paid if wk_amt is not None else None,
                "weeks": wk_winners_list,
            })
        else:
            weekly_prizes_by_year.append({
                "year": yr,
                "theme": s_obj["theme"],
                "status": "unavailable",
                "weekly_prize": wk_amt,
                "weeks_computed": 0,
                "tie_weeks": 0,
                "total_weekly_paid": None,
                "weeks": [],
            })

    weekly_prizes_owner_list = sorted(
        [
            {
                "owner_id": v["owner_id"],
                "owner_name": v["owner_name"],
                "weeks_won": v["weeks_won"],
                "tie_weeks": v["tie_weeks"],
                "total_payout": v["total_payout"],
                "years_with_win": len(v["computed_years"]),
            }
            for v in weekly_prizes_by_owner.values()
            if v["owner_id"]
        ],
        key=lambda x: (-x["total_payout"], -x["weeks_won"], x["owner_name"]),
    )

    # Attach weekly prize summary onto each owner's career (separate from Top-3 Excel reconciliation!)
    wp_map = {x["owner_id"]: x for x in weekly_prizes_owner_list}
    for o in owners_list:
        wp = wp_map.get(o["owner_id"])
        o["career"]["weekly_prizes_won"] = wp["total_payout"] if wp else 0.0
        o["career"]["weekly_prizes_count"] = wp["weeks_won"] if wp else 0

    total_fees_collected = round(sum(x["total_fees"] for x in fin_by_year if x["total_fees"]), 2)
    total_top3_paid = round(
        sum((x["first"] or 0) + (x["second"] or 0) + (x["third"] or 0) for x in fin_by_year),
        2,
    )
    total_shit_king_penalties = round(sum(x["shit_king_penalty"] or 0 for x in fin_by_year), 2)

    # -----------------------------------------------------------------------
    # 6. Draft Insights (Early Snake 2002-2008, Auction 2010-2023, Superflex Snake 2024-2026)
    # -----------------------------------------------------------------------
    draft_years = [yr for yr in all_years if seasons_out[str(yr)].get("draft")]
    auction_years = [yr for yr in draft_years if seasons_out[str(yr)]["draft"]["type"] == "auction"]
    all_snake_years = [yr for yr in draft_years if seasons_out[str(yr)]["draft"]["type"] == "snake"]
    early_snake_years = [yr for yr in all_snake_years if seasons_out[str(yr)]["platform"] != "sleeper"]
    snake_years = [yr for yr in all_snake_years if seasons_out[str(yr)]["platform"] == "sleeper"] or all_snake_years

    owner_draft_acc: dict[str, dict[str, Any]] = defaultdict(lambda: {
        "total_picks": 0,
        "auction_years": set(),
        "snake_years": set(),
        "players": defaultdict(lambda: {"player_name": "", "position": None, "years": [], "auction_costs": [], "snake_picks": []}),
        "pos_counts": defaultdict(int),
        "auction_total_spent": 0,
        "auction_spend_by_pos": defaultdict(int),
        "auction_max_bid": None,
        "snake_first_round": [],
    })
    league_player_acc: dict[str, dict[str, Any]] = defaultdict(lambda: {
        "player_name": "",
        "position": None,
        "years": set(),
        "owner_counts": defaultdict(int),
        "auction_costs": [],
    })
    all_auction_bids: list[dict[str, Any]] = []
    league_auction_spend_by_pos: dict[str, int] = defaultdict(int)
    league_auction_total_spend = 0
    snake_r1_pos_counts: dict[str, int] = defaultdict(int)
    total_draft_picks = 0

    for yr in draft_years:
        s_obj = seasons_out[str(yr)]
        dr = s_obj["draft"]
        is_auc = dr["type"] == "auction"
        for pk in dr["picks"]:
            total_draft_picks += 1
            oid = pk.get("owner_id")
            pname = clean_text(pk.get("player_name") or "")
            if not pname:
                continue
            pkey = pname.lower()
            pos = (pk.get("position") or "OTHER").upper()
            cost = pk.get("cost")

            lp = league_player_acc[pkey]
            lp["player_name"] = pname
            if pos and pos != "OTHER":
                lp["position"] = pos
            lp["years"].add(yr)
            if oid:
                lp["owner_counts"][oid] += 1
            if is_auc and cost is not None:
                lp["auction_costs"].append(cost)
                league_auction_spend_by_pos[pos] += cost
                league_auction_total_spend += cost
                all_auction_bids.append({
                    "year": yr,
                    "pick": pk["pick"],
                    "player_name": pname,
                    "position": pos,
                    "nfl_team": pk.get("nfl_team"),
                    "cost": cost,
                    "owner_id": oid,
                    "owner_name": pk.get("owner_name"),
                    "team_name": pk.get("team_name"),
                })

            if not is_auc and pk.get("round") == 1 and pos != "OTHER":
                snake_r1_pos_counts[pos] += 1

            if oid:
                oa = owner_draft_acc[oid]
                oa["total_picks"] += 1
                oa["pos_counts"][pos] += 1
                op = oa["players"][pkey]
                op["player_name"] = pname
                if pos and pos != "OTHER":
                    op["position"] = pos
                op["years"].append(yr)
                if is_auc:
                    oa["auction_years"].add(yr)
                    if cost is not None:
                        op["auction_costs"].append(cost)
                        oa["auction_total_spent"] += cost
                        oa["auction_spend_by_pos"][pos] += cost
                        if oa["auction_max_bid"] is None or cost > oa["auction_max_bid"]["cost"]:
                            oa["auction_max_bid"] = {
                                "player_name": pname,
                                "position": pos,
                                "year": yr,
                                "cost": cost,
                            }
                else:
                    oa["snake_years"].add(yr)
                    op["snake_picks"].append(pk["pick"])
                    if pk.get("round") == 1:
                        oa["snake_first_round"].append({
                            "year": yr,
                            "pick": pk["pick"],
                            "player_name": pname,
                            "position": pos,
                        })

    draft_by_owner: dict[str, dict[str, Any]] = {}
    for oid, oa in owner_draft_acc.items():
        favs = sorted(
            oa["players"].values(),
            key=lambda p: (-len(p["years"]), -(max(p["auction_costs"]) if p["auction_costs"] else 0), p["player_name"]),
        )[:8]
        fav_out = [
            {
                "player_name": p["player_name"],
                "position": p["position"],
                "count": len(p["years"]),
                "years": sorted(p["years"]),
                "avg_auction_cost": round(statistics.mean(p["auction_costs"]), 1) if p["auction_costs"] else None,
                "max_auction_cost": max(p["auction_costs"]) if p["auction_costs"] else None,
                "best_snake_pick": min(p["snake_picks"]) if p["snake_picks"] else None,
            }
            for p in favs
        ]
        auc_spent = oa["auction_total_spent"]
        auc_summary = None
        if oa["auction_years"]:
            auc_summary = {
                "drafts": len(oa["auction_years"]),
                "total_spent": auc_spent,
                "avg_spend_per_draft": round(auc_spent / len(oa["auction_years"]), 1),
                "max_bid": oa["auction_max_bid"],
                "spend_pct_by_pos": {
                    pos: round(amt / auc_spent, 4) if auc_spent else 0.0
                    for pos, amt in sorted(oa["auction_spend_by_pos"].items(), key=lambda kv: -kv[1])
                },
            }
        snake_summary = None
        if oa["snake_years"]:
            snake_summary = {
                "drafts": len(oa["snake_years"]),
                "first_round_picks": sorted(oa["snake_first_round"], key=lambda x: x["year"]),
            }
        draft_by_owner[oid] = {
            "owner_id": oid,
            "owner_name": owners_dir[oid]["name"] if oid in owners_dir else oid,
            "total_picks": oa["total_picks"],
            "drafts_count": len(oa["auction_years"]) + len(oa["snake_years"]),
            "auction_drafts": len(oa["auction_years"]),
            "snake_drafts": len(oa["snake_years"]),
            "position_counts": dict(oa["pos_counts"]),
            "favorite_players": fav_out,
            "auction_summary": auc_summary,
            "snake_summary": snake_summary,
        }

    most_drafted_league = sorted(
        league_player_acc.values(),
        key=lambda p: (-len(p["years"]), -(max(p["owner_counts"].values()) if p["owner_counts"] else 0), p["player_name"]),
    )[:15]
    most_drafted_league_out = []
    for p in most_drafted_league:
        top_oid, top_cnt = max(p["owner_counts"].items(), key=lambda kv: kv[1]) if p["owner_counts"] else (None, 0)
        yrs_s = sorted(p["years"])
        most_drafted_league_out.append({
            "player_name": p["player_name"],
            "position": p["position"],
            "seasons_drafted": len(yrs_s),
            "years_span": f"{yrs_s[0]}–{yrs_s[-1]}" if len(yrs_s) > 1 else str(yrs_s[0]),
            "unique_owners": len(p["owner_counts"]),
            "top_owner_id": top_oid,
            "top_owner_name": owners_dir[top_oid]["name"] if top_oid in owners_dir else None,
            "top_owner_count": top_cnt,
            "avg_auction_cost": round(statistics.mean(p["auction_costs"]), 1) if p["auction_costs"] else None,
        })

    draft_insights = {
        "meta": {
            "years_covered": draft_years,
            "auction_years": auction_years,
            "snake_years": snake_years,
            "early_snake_years": early_snake_years,
            "total_picks": total_draft_picks,
        },
        "by_owner": draft_by_owner,
        "league": {
            "most_expensive_auction_picks": sorted(all_auction_bids, key=lambda x: (-x["cost"], x["year"]))[:15],
            "most_drafted_players": most_drafted_league_out,
            "auction_pos_spend_share": {
                pos: round(amt / league_auction_total_spend, 4) if league_auction_total_spend else 0.0
                for pos, amt in sorted(league_auction_spend_by_pos.items(), key=lambda kv: -kv[1])
            },
            "snake_first_round_pos_counts": dict(sorted(snake_r1_pos_counts.items(), key=lambda kv: -kv[1])),
        },
    }

    # -----------------------------------------------------------------------
    # 7. Luck Index (Actual H2H Wins - All-Play Expected Wins) & Win% vs PPG
    # -----------------------------------------------------------------------
    full_analytics_years = [yr for yr in all_years if seasons_out[str(yr)]["matchup_coverage"] == "full"]
    luck_owner_acc: dict[str, dict[str, Any]] = defaultdict(lambda: {
        "reg_games": 0,
        "actual_wins": 0,
        "actual_losses": 0,
        "actual_ties": 0,
        "expected_wins": 0.0,
        "pf": 0.0,
        "pa": 0.0,
        "full_seasons": set(),
    })
    season_luck_rows: list[dict[str, Any]] = []
    total_reg_weeks_analyzed = 0

    for yr in full_analytics_years:
        s_obj = seasons_out[str(yr)]
        szn_acc: dict[str, dict[str, Any]] = defaultdict(lambda: {
            "games": 0, "w": 0, "l": 0, "t": 0, "exp_w": 0.0, "pf": 0.0, "team_name": "",
        })
        for wk in s_obj["regular_season_weeks_available"]:
            gs = s_obj["matchups_by_week"].get(str(wk)) or []
            wk_entries = []
            for g in gs:
                if g.get("is_playoff") or not g.get("played"):
                    continue
                t1, t2 = g["team1"], g["team2"]
                if not t1.get("owner_id") or not t2.get("owner_id"):
                    continue
                if t1.get("points") is None or t2.get("points") is None:
                    continue
                wk_entries.append((t1, t2))
            if not wk_entries:
                continue
            total_reg_weeks_analyzed += 1
            all_scores = []
            for t1, t2 in wk_entries:
                all_scores.append((t1["owner_id"], t1["points"]))
                all_scores.append((t2["owner_id"], t2["points"]))
            n_teams_wk = len(all_scores)
            if n_teams_wk < 2:
                continue

            for t1, t2 in wk_entries:
                for me, opp in ((t1, t2), (t2, t1)):
                    oid = me["owner_id"]
                    pts = me["points"]
                    opp_pts = opp["points"]
                    # All-play expected win probability against the rest of the field that week
                    beats = sum(1 for o_k, sc in all_scores if o_k != oid and pts > sc)
                    ties_ap = sum(1 for o_k, sc in all_scores if o_k != oid and pts == sc)
                    exp_w = (beats + 0.5 * ties_ap) / (n_teams_wk - 1)

                    oa = luck_owner_acc[oid]
                    sa = szn_acc[oid]
                    oa["reg_games"] += 1
                    oa["expected_wins"] += exp_w
                    oa["pf"] += pts
                    oa["pa"] += opp_pts
                    oa["full_seasons"].add(yr)

                    sa["games"] += 1
                    sa["exp_w"] += exp_w
                    sa["pf"] += pts
                    sa["team_name"] = me["team_name"]

                    if pts > opp_pts:
                        oa["actual_wins"] += 1
                        sa["w"] += 1
                    elif pts < opp_pts:
                        oa["actual_losses"] += 1
                        sa["l"] += 1
                    else:
                        oa["actual_ties"] += 1
                        sa["t"] += 1

        for oid, sa in szn_acc.items():
            if sa["games"] > 0:
                act = sa["w"] + 0.5 * sa["t"]
                luck = round(act - sa["exp_w"], 2)
                season_luck_rows.append({
                    "year": yr,
                    "owner_id": oid,
                    "owner_name": owners_dir[oid]["name"] if oid in owners_dir else oid,
                    "team_name": sa["team_name"],
                    "actual_wins": sa["w"],
                    "actual_losses": sa["l"],
                    "expected_wins": round(sa["exp_w"], 2),
                    "luck_index": luck,
                    "ppg": round(sa["pf"] / sa["games"], 2),
                })

    owners_by_id_map = {o["owner_id"]: o for o in owners_list}
    analytics_owners = []
    for oid, oa in luck_owner_acc.items():
        if oa["reg_games"] == 0:
            continue
        o_obj = owners_by_id_map.get(oid, {})
        act_score = oa["actual_wins"] + 0.5 * oa["actual_ties"]
        luck_val = round(act_score - oa["expected_wins"], 2)
        n_full = len(oa["full_seasons"])
        analytics_owners.append({
            "owner_id": oid,
            "owner_name": o_obj.get("name") or oid,
            "active": bool(o_obj.get("active")),
            "total_seasons": len(o_obj.get("seasons_played") or []),
            "full_seasons": n_full,
            "reg_games": oa["reg_games"],
            "actual_h2h_wins": oa["actual_wins"],
            "actual_h2h_losses": oa["actual_losses"],
            "actual_h2h_ties": oa["actual_ties"],
            "h2h_win_pct": round(act_score / oa["reg_games"], 4),
            "expected_wins": round(oa["expected_wins"], 2),
            "expected_win_pct": round(oa["expected_wins"] / oa["reg_games"], 4),
            "luck_index": luck_val,
            "luck_per_season": round(luck_val / n_full, 2) if n_full else 0.0,
            "career_ppg": round(oa["pf"] / oa["reg_games"], 2),
            "career_papg": round(oa["pa"] / oa["reg_games"], 2),
        })

    analytics_owners.sort(key=lambda x: (-x["luck_index"], -x["h2h_win_pct"]))
    tot_g_all = sum(x["reg_games"] for x in analytics_owners)
    tot_pf_all = sum(x["career_ppg"] * x["reg_games"] for x in analytics_owners)
    analytics = {
        "meta": {
            "years_covered": full_analytics_years,
            "total_regular_weeks": total_reg_weeks_analyzed,
            "league_avg_ppg": round(tot_pf_all / tot_g_all, 2) if tot_g_all else 0.0,
            "league_avg_win_pct": 0.5,
        },
        "owners": analytics_owners,
        "luckiest_seasons": sorted(season_luck_rows, key=lambda x: -x["luck_index"])[:10],
        "unluckiest_seasons": sorted(season_luck_rows, key=lambda x: x["luck_index"])[:10],
    }

    return {
        "meta": {
            "league_name": "Beer Fund",
            "aka": ["The Fund", "The Fund est. 2002"],
            "founded": min(all_years) if all_years else 2002,
            "years_covered": all_years,
            "completed_years": completed_years,
            "current_season": latest_year,
            "current_season_status": seasons_out[str(latest_year)]["status"],
            "generated_at": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
            "sources": {
                "excel_file": excel_data["source_file"],
                "yahoo_html_years": sorted(yahoo_seasons.keys()),
                "sleeper_years": sorted(sleeper_seasons.keys()),
            },
            "data_coverage": data_coverage,
        },
        "owners": owners_list,
        "seasons": seasons_out,
        "head_to_head": {o1: dict(opps) for o1, opps in sorted(h2h_matrix.items())},
        "records": {
            "all_time_champions": all_time_champions,
            "back_to_back_champions": back_to_back,
            "single_game_highs": sorted(all_team_games, key=lambda x: x["points"], reverse=True)[:15],
            "single_game_lows": sorted(all_team_games, key=lambda x: x["points"])[:15],
            "biggest_blowouts": sorted(all_matchup_margins, key=lambda x: x["margin"], reverse=True)[:15],
            "closest_games": sorted(all_matchup_margins, key=lambda x: x["margin"])[:15],
            "highest_scoring_seasons": season_pf_records[:15],
            "yahoo_all_time_recordbook": yahoo_all_time_rb,
        },
        "analytics": analytics,
        "draft_insights": draft_insights,
        "financials_summary": {
            "by_year": fin_by_year,
            "total_fees_collected": total_fees_collected,
            "total_top3_paid": total_top3_paid,
            "total_shit_king_penalties": total_shit_king_penalties,
            "weekly_prizes": {
                "tie_policy": "Ties split the weekly prize equally among tied high scorers.",
                "computed_years": [x["year"] for x in weekly_prizes_by_year if x["status"] == "computed"],
                "pending_years": [x["year"] for x in weekly_prizes_by_year if x["status"] == "payout_pending"],
                "unavailable_years": [x["year"] for x in weekly_prizes_by_year if x["status"] == "unavailable"],
                "total_weekly_paid_computed": total_weekly_prizes_computed,
                "total_tie_weeks": total_weekly_tie_weeks,
                "by_owner": weekly_prizes_owner_list,
                "by_year": weekly_prizes_by_year,
            },
        },
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Build frontend-ready league_data.json for Beer Fund archive.")
    parser.add_argument("--root", type=Path, default=Path("."), help="Repository root directory")
    parser.add_argument("--output", type=Path, default=Path("league_data.json"), help="Output JSON file path")
    parser.add_argument("--pretty", action="store_true", help="Write indented JSON instead of compact frontend-ready JSON")
    args = parser.parse_args()

    archive = build_archive(args.root.resolve())
    out_path = args.output if args.output.is_absolute() else (args.root / args.output)
    if args.pretty:
        text = json.dumps(archive, ensure_ascii=False, indent=2)
    else:
        text = json.dumps(archive, ensure_ascii=False, separators=(",", ":"))
    out_path.write_text(text, encoding="utf-8")

    size_kb = out_path.stat().st_size / 1024.0
    print(f"Built {out_path} ({size_kb:,.1f} KB)")
    print(f"  Years: {archive['meta']['years_covered'][0]}-{archive['meta']['years_covered'][-1]} ({len(archive['meta']['years_covered'])} seasons)")
    print(f"  Owners: {len(archive['owners'])}")
    print(f"  Yahoo HTML seasons: {archive['meta']['sources']['yahoo_html_years']}")
    print(f"  Sleeper seasons: {archive['meta']['sources']['sleeper_years']}")


if __name__ == "__main__":
    main()
