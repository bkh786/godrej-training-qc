#!/usr/bin/env python3
"""
Automated Data Synchronizer for Godrej Training & Merchandising Dashboards
Downloads latest live datasets directly from SharePoint public export URLs,
embeds them into index.html, training.html, and m_score.html, and automatically
pushes changes to GitHub.
"""

import urllib.request
import http.cookiejar
from pyxlsb import open_workbook
import openpyxl
import io
import json
import datetime
import functools
import re
import os
import subprocess
import sys
import time

print = functools.partial(print, flush=True)

SHAREPOINT_URLS = {
    "index": "https://teamchannelplay-my.sharepoint.com/:x:/g/personal/bikash_roy1_channelplay_in/IQDsjxwwJGMDQqh9FnUOqXdUAYdpbxXCMaVqCJtOGT7rnis?e=IKqrM6&download=1",
    "training": "https://teamchannelplay-my.sharepoint.com/:x:/g/personal/bikash_roy1_channelplay_in/IQBRmCEH6nI8TLFuK-RVqPu0ATXbidF7rGfITZvpZH7PyAA?download=1",
    "program_performance": "https://teamchannelplay-my.sharepoint.com/:x:/g/personal/bikash_roy1_channelplay_in/IQB-EkkYdgTFQphMhXNUEfKSAWIldx1iKI_TWThpQI42w8E?e=2dQVkl&download=1",
    "branch": "https://teamchannelplay-my.sharepoint.com/:x:/g/personal/bikash_roy1_channelplay_in/IQB-EkkYdgTFQphMhXNUEfKSAWIldx1iKI_TWThpQI42w8E?e=2dQVkl&download=1",
    "heatmap": "https://teamchannelplay-my.sharepoint.com/:x:/g/personal/bikash_roy1_channelplay_in/IQB-EkkYdgTFQphMhXNUEfKSAWIldx1iKI_TWThpQI42w8E?e=2dQVkl&download=1",
    "mvt": "https://teamchannelplay-my.sharepoint.com/:x:/g/personal/bikash_roy1_channelplay_in/IQB-EkkYdgTFQphMhXNUEfKSAWIldx1iKI_TWThpQI42w8E?e=2dQVkl&download=1",
    "route_map": "https://teamchannelplay-my.sharepoint.com/:x:/g/personal/bikash_roy1_channelplay_in/IQB-EkkYdgTFQphMhXNUEfKSAWIldx1iKI_TWThpQI42w8E?e=2dQVkl&download=1"
}

ONEDRIVE_BASE = "/Users/bikash/Library/CloudStorage/OneDrive-ChannelplayLimited/My Laptop/0 Active Projects/Godrej VM 100838/0 Project 2.0/Reports for dashboard"

LOCAL_FALLBACKS = {
    "index": [
        os.path.join(ONEDRIVE_BASE, "Quality Check Report.xlsx"),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "Quality Check Report.xlsx"),
    ],
    "training": [
        os.path.join(ONEDRIVE_BASE, "Training Tracker.xlsx"),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "Training Tracker.xlsx"),
    ],
    "program_performance": [
        os.path.join(ONEDRIVE_BASE, "Ops Reports", "Godrej VM Productivity Report.xlsb"),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "Godrej VM Productivity Report.xlsb"),
    ],
    "branch": [
        os.path.join(ONEDRIVE_BASE, "Ops Reports", "Godrej VM Productivity Report.xlsb"),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "Godrej VM Productivity Report.xlsb"),
    ],
    "heatmap": [
        os.path.join(ONEDRIVE_BASE, "Ops Reports", "Godrej VM Productivity Report.xlsb"),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "Godrej VM Productivity Report.xlsb"),
    ],
    "mvt": [
        os.path.join(ONEDRIVE_BASE, "Ops Reports", "Godrej VM Productivity Report.xlsb"),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "Godrej VM Productivity Report.xlsb"),
    ],
    "route_map": [
        os.path.join(ONEDRIVE_BASE, "Ops Reports", "Godrej VM Productivity Report.xlsb"),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "Godrej VM Productivity Report.xlsb"),
    ]
}

def get_opener():
    cookie_jar = http.cookiejar.CookieJar()
    return urllib.request.build_opener(
        urllib.request.HTTPCookieProcessor(cookie_jar),
        urllib.request.HTTPRedirectHandler
    )

def to_direct_sharepoint_url(url):
    m = re.search(r'/personal/[^/]+/([A-Za-z0-9_-]+)', url)
    if not m:
        m = re.search(r'share=([A-Za-z0-9_-]+)', url)
    if m:
        share_id = m.group(1)
        return f"https://teamchannelplay-my.sharepoint.com/personal/bikash_roy1_channelplay_in/_layouts/15/download.aspx?share={share_id}"
    return url

def fetch_url_data(opener, url, fallback_paths=None, timeout=90, retries=3, label="dataset"):
    # When running on local machine where OneDrive files exist and user hasn't requested --remote:
    # Read the active local file directly. This guarantees instant updates with zero SharePoint cache delay!
    prefer_remote = "--remote" in sys.argv or "--prefer-remote" in sys.argv
    if not prefer_remote and fallback_paths:
        for path in fallback_paths:
            if os.path.exists(path) and os.path.getsize(path) > 3000:
                print(f"✓ Using active local OneDrive file for {label}: {path}")
                with open(path, "rb") as f:
                    return f.read()

    print(f"Fetching latest {label} from SharePoint...")
    urls_to_try = [to_direct_sharepoint_url(url), url]
    last_err = None

    for target_url in urls_to_try:
        req = urllib.request.Request(
            target_url,
            headers={"User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36"}
        )
        for attempt in range(1, retries + 1):
            try:
                resp = opener.open(req, timeout=timeout)
                chunks = []
                while True:
                    chunk = resp.read(1024 * 1024)
                    if not chunk:
                        break
                    chunks.append(chunk)
                data = b"".join(chunks)
                if len(data) > 3000 and not (data.startswith(b"<!") or data.startswith(b"<html")):
                    print(f"✓ Downloaded {len(data):,} bytes for {label}")
                    return data
                else:
                    print(f"Warning: Downloaded data for {label} was too small or HTML error page.")
            except Exception as e:
                last_err = e
                if attempt < retries:
                    time.sleep(2)

    if fallback_paths:
        print(f"SharePoint fetch failed for {label}: {last_err}. Checking local fallbacks...")
        for path in fallback_paths:
            if os.path.exists(path):
                print(f"✓ Using local fallback for {label}: {path}")
                with open(path, "rb") as f:
                    return f.read()

    if last_err:
        raise last_err
    raise ValueError(f"Could not download {label} or locate local fallback file.")

def embed_sample_data(html_file, rows):
    if not os.path.exists(html_file):
        print(f"File {html_file} not found, skipping.")
        return
    with open(html_file, "r", encoding="utf-8") as f:
        content = f.read()

    # Minify JSON string safely
    json_str = json.dumps(rows, separators=(",", ":"))
    new_tag = f'<script id="sample-data" type="application/json">{json_str}</script>'
    pattern = r'<script id="sample-data" type="application/json">.*?</script>'

    if re.search(pattern, content, flags=re.DOTALL):
        updated_content = re.sub(pattern, lambda m: new_tag, content, count=1, flags=re.DOTALL)
    else:
        # Fallback if tag doesn't exist yet: insert before </body>
        updated_content = content.replace("</body>", f"{new_tag}\n</body>")

    with open(html_file, "w", encoding="utf-8") as f:
        f.write(updated_content)
    print(f"✓ Embedded {len(rows):,} rows into {html_file} ({len(json_str):,} chars)")

QC_REMARKS = ["Quantity does not match", "Photo evidence missing or unclear", "Not logged at store", "Duplicate entry",
              "Execution quality below standard", "Incorrect POSM Deployment", "Others", "Activity was not actually performed"]


def _norm(v):
    return re.sub(r"\s+", " ", str(v or "").replace("\xa0", " ")).strip()


def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def _uid(v):
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return None


def _xl_date(v):
    """xlsx datetime or xlsb serial -> YYYY-MM-DD"""
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, (int, float)) and v > 20000:
        return (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(v))).strftime("%Y-%m-%d")
    return ""


def _read_ops_maps(prog_raw):
    """From the VM Productivity workbook: 6-digit app user code -> 7-digit emp code (Attendance), emp code -> AOM (Mappings)
    and Branch (Program Performance), store -> channel (PJP LIST), and Done visits (MVT) for the denominators."""
    c2c, aom, branch, name2code, chan, mvt = {}, {}, {}, {}, {}, []
    with open_workbook(io.BytesIO(prog_raw)) as wb:
        with wb.get_sheet("Attendance") as s:
            for i, r in enumerate(s.rows()):
                v = [c.v for c in r]
                if i and len(v) > 2 and _uid(v[0]) and _uid(v[1]):
                    c2c[_uid(v[1])] = _uid(v[0])
        with wb.get_sheet("Mappings") as s:
            for i, r in enumerate(s.rows()):
                v = [c.v for c in r]
                if i and len(v) > 3 and _uid(v[1]) and v[3]:
                    aom[_uid(v[1])] = _norm(v[3])
                    name2code[_norm(v[2]).lower()] = _uid(v[1])
        with wb.get_sheet("Program Performance") as s:
            for i, r in enumerate(s.rows()):
                v = [c.v for c in r]
                if i >= 2 and len(v) > 4 and _uid(v[2]) and v[4]:
                    branch[_uid(v[2])] = _norm(v[4])
        with wb.get_sheet("PJP LIST") as s:
            for i, r in enumerate(s.rows()):
                v = [c.v for c in r]
                if i and len(v) > 8 and v[8]:
                    ch = _norm(v[8]).upper()
                    if _uid(v[1]):
                        chan[str(_uid(v[1]))] = ch
                    if v[2]:
                        chan[_norm(v[2])] = ch
        with wb.get_sheet("MVT") as s:
            for i, r in enumerate(s.rows()):
                v = [c.v for c in r]
                if i and len(v) > 12 and _norm(v[12]).lower() == "done":
                    mvt.append((_norm(v[0]) if not isinstance(v[0], float) else str(int(v[0])), _uid(v[3]), _xl_date(v[11])))
    return c2c, aom, branch, name2code, chan, mvt


def build_qc_dataset(qc_raw, prog_raw):
    c2c, aom, branch, name2code, chan, mvt = _read_ops_maps(prog_raw)
    wb = openpyxl.load_workbook(io.BytesIO(qc_raw), read_only=True, data_only=True)
    ws = wb["Summary"] if "Summary" in wb.sheetnames else wb[wb.sheetnames[0]]
    it = ws.iter_rows(values_only=True)
    hdr = [_norm(h).lower() for h in next(it)]
    ix = {h: i for i, h in enumerate(hdr) if h}
    g = lambda r, k: r[ix[k]] if k in ix and ix[k] < len(r) else None
    rem_keys = [x.lower() for x in QC_REMARKS]
    TYPE = {"chain_store": "Chain Store"}
    out, unmapped = [], set()
    for r in it:
        if g(r, "store code") in (None, ""):
            continue
        u6 = _uid(g(r, "user code"))
        un = _norm(g(r, "user name"))
        u7 = c2c.get(u6) or name2code.get(un.lower())
        a = aom.get(u7, "")
        if not a:
            unmapped.add(u6)
        tgt = _num(g(r, "target deployment qty."))
        rem = [int(_num(g(r, k))) for k in rem_keys]
        sc = g(r, "approval %")
        sc = float(sc) if isinstance(sc, (int, float)) else ((tgt - sum(rem[:7])) / tgt if tgt else 0.0)
        ty = _norm(g(r, "store type"))
        qr = _norm(g(r, "qc by user role"))
        out.append({
            "s": str(_uid(g(r, "store code")) or _norm(g(r, "store code"))), "sn": _norm(g(r, "store name")),
            "ty": TYPE.get(ty.lower(), ty), "ch": _norm(g(r, "store channel")).upper(),
            "u": u7 or u6, "un": un, "a": a or "Unmapped", "br": branch.get(u7, ""),
            "d": _xl_date(g(r, "date of visit")), "qd": _xl_date(g(r, "qc date")),
            "qb": _norm(g(r, "qc by user name")), "qr": qr,
            "at": "C" if _norm(g(r, "activity type")).lower().startswith("camp") else "F",
            "cat": _norm(g(r, "category")), "sub": _norm(g(r, "sub category")),
            "t": int(tgt), "dp": int(_num(g(r, "deployed qty."))), "r": rem, "p": round(sc, 6),
        })
    last_visit = max((x["d"] for x in out if x["d"]), default="")
    month = last_visit[:7]
    # denominators (current month): outlets covered + store visits from the MVT (visit tracker) 'Done' rows
    cov, vis = {}, {}
    for outlet, emp, d in mvt:
        if not emp or not d or d[:7] != month:
            continue
        a, ch = aom.get(emp, ""), chan.get(outlet, "")
        k = (emp, outlet)
        cov.setdefault(k, [outlet, a, ch, emp, set()])[4].add(d)
        vk = (a, ch, emp, d)
        vis[vk] = vis.get(vk, 0) + 1
    return [{
        "meta": {"updatedUpto": max((x["qd"] for x in out if x["qd"]), default=""),
                 "firstVisit": min((x["d"] for x in out if x["d"]), default=""), "lastVisit": last_visit,
                 "remarks": QC_REMARKS, "rows": len(out), "unmappedUsers": len(unmapped),
                 "syncedAt": datetime.datetime.now().astimezone().isoformat(timespec="seconds")},
        "rows": out,
        "cov": [[e[0], e[1], e[2], e[3], sorted(e[4])] for e in cov.values()],
        "vis": [[a, ch, u, d, n] for (a, ch, u, d), n in vis.items()],
    }]


def sync_index(opener):
    print("\n--- Syncing index.html (Quality Check Report) ---")
    qc = fetch_url_data(opener, SHAREPOINT_URLS["index"], LOCAL_FALLBACKS.get("index"), timeout=120, label="Quality Check Report (index)")
    prog = fetch_url_data(opener, SHAREPOINT_URLS["program_performance"], LOCAL_FALLBACKS.get("program_performance"), timeout=120, label="VM Productivity (QC mapping)")
    ds = build_qc_dataset(qc, prog)[0]
    print(f"  {ds['meta']['rows']} audit lines, {ds['meta']['unmappedUsers']} unmapped VMs, {len(ds['cov'])} covered outlets")
    embed_sample_data("index.html", ds)


def sync_training(opener):
    print("\n--- Syncing training.html (Training Tracker) ---")
    data = fetch_url_data(opener, SHAREPOINT_URLS["training"], LOCAL_FALLBACKS.get("training"), label="Training Tracker (training)")
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    target_sheet = "Training Details" if "Training Details" in wb.sheetnames else ("Training Data" if "Training Data" in wb.sheetnames else wb.sheetnames[0])
    ws = wb[target_sheet]
    rows = []
    for row in ws.iter_rows(values_only=True):
        if not any(c is not None and str(c).strip() != "" for c in row):
            continue
        row_clean = []
        for cell in row:
            if isinstance(cell, (datetime.date, datetime.datetime)):
                row_clean.append(cell.strftime("%Y-%m-%d"))
            else:
                row_clean.append(cell)
        rows.append(row_clean)
    embed_sample_data("training.html", rows)

def sync_program_performance(opener):
    print("\n--- Syncing program_performance.html (Program Performance) ---")
    data = fetch_url_data(opener, SHAREPOINT_URLS["program_performance"], LOCAL_FALLBACKS.get("program_performance"), timeout=60, label="VM Productivity (program_performance)")
    with open_workbook(io.BytesIO(data)) as wb:
        sheet_name = "Program Performance" if "Program Performance" in wb.sheets else wb.sheets[0]
        with wb.get_sheet(sheet_name) as s:
            rows = []
            for i, row in enumerate(s.rows()):
                r_vals = [c.v for c in row]
                # convert Excel serial dates
                if i == 0:
                    for idx, val in enumerate(r_vals):
                        if isinstance(val, str) and "data updated" in val.lower():
                            for k in range(idx + 1, min(idx + 4, len(r_vals))):
                                if isinstance(r_vals[k], (int, float)) and r_vals[k] > 20000:
                                    r_vals[k] = (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(r_vals[k]))).strftime("%Y-%m-%d")
                                    break
                if i >= 2 and len(r_vals) > 0 and isinstance(r_vals[0], (int, float)) and r_vals[0] > 20000:
                    r_vals[0] = (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(r_vals[0]))).strftime("%Y-%m-%d")
                rows.append(r_vals)
            embed_sample_data("program_performance.html", rows)

def sync_branch(opener):
    print("\n--- Syncing branch.html (Branch Performance) ---")
    data = fetch_url_data(opener, SHAREPOINT_URLS["branch"], LOCAL_FALLBACKS.get("branch"), label="branch")
    if not data:
        print("Warning: Could not fetch Branch Performance data.")
        return

    with open_workbook(io.BytesIO(data)) as wb:
        with wb.get_sheet("Branch Performance") as sheet:
            rows = []
            for i, row in enumerate(sheet):
                r_vals = [cell.v for cell in row]
                # Format serial date in row 0 if present
                if i == 0:
                    for idx, val in enumerate(r_vals):
                        if isinstance(val, str) and "data updated" in val.lower():
                            for k in range(idx + 1, min(idx + 4, len(r_vals))):
                                if isinstance(r_vals[k], (int, float)) and r_vals[k] > 20000:
                                    r_vals[k] = (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(r_vals[k]))).strftime("%Y-%m-%d")
                                    break
                    rows.append(r_vals)
                elif i == 1:
                    rows.append(r_vals)
                # For data rows, ensure branch name (column 6) exists and is not blank
                elif len(r_vals) > 6 and r_vals[6] and str(r_vals[6]).strip():
                    rows.append(r_vals)
            embed_sample_data("branch.html", rows)


def _parse_lat_lng(raw):
    s = _norm(raw)
    if not s or s in ("-", "0", "0,0", "0 0"):
        return None
    parts = [p.strip() for p in re.split(r"[,;|]+", s) if p.strip()]
    if len(parts) < 2:
        parts = [p.strip() for p in s.split() if p.strip()]
    if len(parts) < 2:
        return None
    try:
        lat = float(parts[0])
        lng = float(parts[1])
    except ValueError:
        return None
    if lat == 0.0 and lng == 0.0:
        return None
    if not (6.0 <= lat <= 38.0 and 68.0 <= lng <= 98.0):
        return None
    return round(lat, 6), round(lng, 6)


def _code_str(v):
    if v is None or v == "":
        return ""
    if isinstance(v, (int, float)):
        return str(int(round(v)))
    s = _norm(v)
    return re.sub(r"\.0+$", "", s)


def _norm_visit_status(v):
    s = _norm(v)
    low = s.lower()
    if low == "productive":
        return "Productive"
    if low == "unproductive":
        return "Unproductive"
    if low in ("visit pending", "pending"):
        return "Visit Pending"
    return s or "Visit Pending"


def sync_heatmap(opener):
    print("\n--- Syncing heatmap.html (Outlet Heat Map & Location PIN — PJP List) ---")
    data = fetch_url_data(opener, SHAREPOINT_URLS["heatmap"], LOCAL_FALLBACKS.get("heatmap"), timeout=90, label="VM Productivity (heatmap PJP List)")
    with open_workbook(io.BytesIO(data)) as wb:
        pjp_sheet = next((s for s in wb.sheets if s.strip().lower() == "pjp list"), None)
        if not pjp_sheet:
            raise ValueError(f"Could not find 'PJP List' sheet in workbook. Available: {wb.sheets}")
        with wb.get_sheet(pjp_sheet) as sheet:
            all_rows = [[c.v for c in row] for row in sheet.rows()]

    if not all_rows:
        raise ValueError("PJP List sheet is empty.")

    hdr_lower = [_norm(h).lower() for h in all_rows[0]]

    # Resolve duplicate 'Visit Status' column by inspecting values for Productive/Unproductive/Visit Pending
    vs_indices = [i for i, h in enumerate(hdr_lower) if h == "visit status"]
    vs_col = vs_indices[0] if vs_indices else -1
    if len(vs_indices) > 1:
        target_tokens = {"productive", "unproductive", "visit pending"}
        matching_cols = []
        for idx in vs_indices:
            hits = sum(
                1 for r in all_rows[1:600]
                if idx < len(r) and _norm(r[idx]).lower() in target_tokens
            )
            if hits > 0:
                matching_cols.append(idx)
        vs_col = matching_cols[-1] if matching_cols else vs_indices[-1]

    def col_idx(name):
        try:
            return hdr_lower.index(name.lower())
        except ValueError:
            return -1

    idx_br = col_idx("branch")
    idx_sc = col_idx("store code")
    idx_sh = col_idx("shop code")
    idx_sn = col_idx("store name")
    idx_ct = col_idx("store city")
    idx_st = col_idx("store state")
    idx_zn = col_idx("zone")
    idx_cat = col_idx("store category")
    idx_ch = col_idx("channel type")
    idx_sub = col_idx("store sub category")
    idx_tt = col_idx("town type")
    idx_adv = col_idx("advisor")
    idx_uc = col_idx("user code")
    idx_un = col_idx("user name")
    idx_vb = col_idx("vm base")
    idx_aom = col_idx("aom")
    idx_tmm = col_idx("tmm mapping")
    idx_lvd = col_idx("last visit date")
    idx_nvd = col_idx("dec visit date")
    if idx_nvd < 0:
        idx_nvd = col_idx("nov visit date")
    idx_rmk = col_idx("last visit remarks (by aom)")
    idx_act = col_idx("active status")
    idx_dc = col_idx("last visit - display count")
    idx_sop = col_idx("sop")
    idx_pv = col_idx("planned visits")
    idx_ps = col_idx("planned status")
    idx_vc = col_idx("visit count")
    idx_ll = next((i for i, h in enumerate(hdr_lower) if h == "latitude/longitude" or ("lat" in h and "long" in h)), -1)

    def cell(r, i):
        return r[i] if 0 <= i < len(r) else None

    plotted = []
    total_stores = 0
    skipped_coords = 0

    for r in all_rows[1:]:
        sn = _norm(cell(r, idx_sn))
        sc = _code_str(cell(r, idx_sc))
        sh = _code_str(cell(r, idx_sh))
        br = _norm(cell(r, idx_br))
        if not sn and not sc and not sh and not br:
            continue
        total_stores += 1
        coords = _parse_lat_lng(cell(r, idx_ll))
        if not coords:
            skipped_coords += 1
            continue
        plotted.append({
            "br": br,
            "sc": sc,
            "sh": sh,
            "sn": sn,
            "ct": _norm(cell(r, idx_ct)),
            "st": _norm(cell(r, idx_st)),
            "zn": _norm(cell(r, idx_zn)),
            "cat": _norm(cell(r, idx_cat)),
            "ch": _norm(cell(r, idx_ch)),
            "sub": _norm(cell(r, idx_sub)),
            "tt": _norm(cell(r, idx_tt)),
            "adv": "Yes" if _norm(cell(r, idx_adv)).lower() == "yes" else "No",
            "uc": _code_str(cell(r, idx_uc)),
            "un": _norm(cell(r, idx_un)),
            "vb": _norm(cell(r, idx_vb)),
            "aom": _norm(cell(r, idx_aom)),
            "tmm": _norm(cell(r, idx_tmm)),
            "lvd": _xl_date(cell(r, idx_lvd)),
            "nvd": _xl_date(cell(r, idx_nvd)),
            "vs": _norm_visit_status(cell(r, vs_col)),
            "rmk": _norm(cell(r, idx_rmk)),
            "act": _norm(cell(r, idx_act)),
            "dc": int(_num(cell(r, idx_dc))),
            "sop": int(_num(cell(r, idx_sop))),
            "pv": int(_num(cell(r, idx_pv))),
            "ps": _norm(cell(r, idx_ps)),
            "vc": int(_num(cell(r, idx_vc))),
            "lat": coords[0],
            "lng": coords[1],
        })

    payload = {
        "meta": {
            "preFiltered": True,
            "sheetName": pjp_sheet,
            "visitStatusColIndex": vs_col,
            "totalStores": total_stores,
            "plottedStores": len(plotted),
            "skippedCoords": skipped_coords,
            "syncedAt": datetime.datetime.now().strftime("%d %b %Y, %I:%M %p"),
        },
        "rows": plotted,
    }
    print(f"  {len(plotted):,} plotted stores, {skipped_coords:,} skipped invalid/missing coords (of {total_stores:,} stores, Visit Status col={vs_col})")
    embed_sample_data("heatmap.html", payload)


def _parse_date_flexible(v):
    """Parse Excel serial dates, datetime objects, or strings -> YYYY-MM-DD."""
    if v is None or v == "":
        return ""
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, (int, float)):
        if v > 20000:
            return (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(v))).strftime("%Y-%m-%d")
        return ""
    s = _norm(v)
    if not s or s == "-":
        return ""
    # Strip trailing time portion if present
    date_part = re.split(r"[,\sT]+", s)[0].strip()
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})$", date_part)
    if m:
        return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    m = re.match(r"^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$", date_part)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if y < 100:
            y += 2000
        if mo > 12 and d <= 12:
            d, mo = mo, d
        if 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{y:04d}-{mo:02d}-{d:02d}"
    for fmt in ("%d %b %Y", "%d-%b-%Y", "%d %B %Y", "%b %d %Y"):
        try:
            return datetime.datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return ""


def _parse_time_flexible(v):
    """Parse Excel fractional day, datetime, or time strings -> (minutes_from_midnight, 'HH:MM AM/PM')."""
    if v is None or v == "":
        return None, ""
    if isinstance(v, datetime.datetime):
        mins = v.hour * 60 + v.minute
        return mins, v.strftime("%I:%M %p").lstrip("0")
    if isinstance(v, datetime.time):
        mins = v.hour * 60 + v.minute
        dt = datetime.datetime(2000, 1, 1, v.hour, v.minute)
        return mins, dt.strftime("%I:%M %p").lstrip("0")
    if isinstance(v, (int, float)):
        frac = float(v) % 1.0 if float(v) >= 1.0 else float(v)
        if 0.0 <= frac < 1.0 and float(v) > 0:
            total_mins = int(round(frac * 1440)) % 1440
            h, mi = divmod(total_mins, 60)
            ampm = "AM" if h < 12 else "PM"
            h12 = h % 12 or 12
            return total_mins, f"{h12:02d}:{mi:02d} {ampm}"
        return None, ""
    s = _norm(v)
    if not s or s == "-":
        return None, ""
    m = re.search(r"(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(am|pm)?", s, re.IGNORECASE)
    if m:
        h = int(m.group(1))
        mi = int(m.group(2))
        ap = (m.group(4) or "").lower()
        if ap == "pm" and h < 12:
            h += 12
        elif ap == "am" and h == 12:
            h = 0
        if 0 <= h <= 23 and 0 <= mi <= 59:
            total_mins = h * 60 + mi
            ampm = "AM" if h < 12 else "PM"
            h12 = h % 12 or 12
            return total_mins, f"{h12:02d}:{mi:02d} {ampm}"
    return None, ""


def _parse_duration_mins(v, start_min=None, end_min=None):
    """Parse duration into integer minutes (supports Excel fractional day, HH:MM:SS, or raw minutes)."""
    if v is not None and v != "":
        if isinstance(v, (int, float)):
            fv = float(v)
            if 0 < fv < 1.0:
                return max(0, int(round(fv * 1440)))
            if 1.0 <= fv <= 720.0:
                return int(round(fv))
        else:
            s = _norm(v)
            m = re.match(r"^(\d+):(\d{2})(?::(\d{2}))?$", s)
            if m:
                return int(m.group(1)) * 60 + int(m.group(2)) + (1 if int(m.group(3) or 0) >= 30 else 0)
            try:
                fv = float(re.sub(r"[^\d.]", "", s))
                if fv > 0:
                    return int(round(fv))
            except ValueError:
                pass
    if start_min is not None and end_min is not None and end_min >= start_min:
        return end_min - start_min
    return 0


def _norm_mvt_status(v):
    s = _norm(v)
    low = s.lower()
    if low in ("productive", "done", "visited", "completed", "yes"):
        return "Productive"
    if low in ("unproductive", "not done", "skipped", "not visited", "closed", "no"):
        return "Unproductive"
    return "Other"


def _find_col(hdr_lower, candidates, contains_pairs=None):
    for cand in candidates:
        c = cand.lower()
        if c in hdr_lower:
            return hdr_lower.index(c)
    if contains_pairs:
        for pair in contains_pairs:
            for i, h in enumerate(hdr_lower):
                if all(tok in h for tok in pair):
                    return i
    return -1


def parse_mvt_workbook(data):
    """Parse MVT sheet from the VM Productivity workbook with automatic PJP & Mappings fallback enrichment."""
    is_xlsb = data[:2] == b"PK"
    # Detect xlsb vs xlsx by trying pyxlsb first, falling back to openpyxl
    sheets_data = {}
    sheet_names = []
    try:
        with open_workbook(io.BytesIO(data)) as wb:
            sheet_names = list(wb.sheets)
            for target in ("MVT", "PJP LIST", "PJP", "Mappings"):
                matched = next((s for s in wb.sheets if s.strip().lower() == target.lower()), None)
                if matched and matched not in sheets_data:
                    with wb.get_sheet(matched) as sh:
                        sheets_data[matched] = [[c.v for c in row] for row in sh.rows()]
    except Exception:
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        sheet_names = list(wb.sheetnames)
        for target in ("MVT", "PJP LIST", "PJP", "Mappings"):
            matched = next((s for s in wb.sheetnames if s.strip().lower() == target.lower()), None)
            if matched and matched not in sheets_data:
                ws = wb[matched]
                sheets_data[matched] = [list(r) for r in ws.iter_rows(values_only=True)]

    mvt_sheet = next((s for s in sheets_data if s.strip().lower() == "mvt"), None)
    if not mvt_sheet:
        raise ValueError(f"Could not find 'MVT' sheet in workbook. Available: {sheet_names}")

    # 1. Build PJP lookup maps (Store Code, Shop Code, User Code, User Name)
    pjp_by_sc, pjp_by_sh, pjp_by_uc, pjp_by_un = {}, {}, {}, {}
    pjp_sheet = next((s for s in sheets_data if s.strip().lower() in ("pjp list", "pjp")), None)
    if pjp_sheet and sheets_data[pjp_sheet]:
        p_rows = sheets_data[pjp_sheet]
        p_hdr = [_norm(h).lower() for h in p_rows[0]]
        p_sc = _find_col(p_hdr, ["store code", "outlet code"])
        p_sh = _find_col(p_hdr, ["shop code", "client store code"])
        p_sn = _find_col(p_hdr, ["store name", "outlet name"])
        p_ct = _find_col(p_hdr, ["store city", "city", "outlet city"])
        p_st = _find_col(p_hdr, ["store state", "state"])
        p_zn = _find_col(p_hdr, ["zone"])
        p_br = _find_col(p_hdr, ["branch", "sub-region", "sub region", "outlet branch"])
        p_cat = _find_col(p_hdr, ["store category", "outlet category", "store type"])
        p_ch = _find_col(p_hdr, ["channel type", "channel"])
        p_sub = _find_col(p_hdr, ["store sub category", "sub category"])
        p_uc = _find_col(p_hdr, ["user code", "emp code", "visimax code"])
        p_un = _find_col(p_hdr, ["user name", "emp name", "vm name"])
        p_vb = _find_col(p_hdr, ["vm base", "base"])
        p_aom = _find_col(p_hdr, ["aom", "aom name"])
        p_tmm = _find_col(p_hdr, ["tmm mapping", "tmm", "tmm name"])
        p_dc = _find_col(p_hdr, ["last visit - display count", "display count"])
        p_ll = _find_col(p_hdr, ["latitude/longitude", "lat long", "lat/long"], [["lat", "long"], ["lat", "lng"]])
        p_lat = _find_col(p_hdr, ["latitude", "lat"])
        p_lng = _find_col(p_hdr, ["longitude", "lng", "long"])

        def pc(r, i):
            return r[i] if 0 <= i < len(r) else None

        for r in p_rows[1:]:
            sc = _code_str(pc(r, p_sc))
            sh = _code_str(pc(r, p_sh))
            uc = _code_str(pc(r, p_uc))
            un = _norm(pc(r, p_un))
            coords = _parse_lat_lng(pc(r, p_ll))
            if not coords and p_lat >= 0 and p_lng >= 0:
                coords = _parse_lat_lng(f"{pc(r, p_lat)},{pc(r, p_lng)}")
            rec = {
                "lat": coords[0] if coords else None,
                "lng": coords[1] if coords else None,
                "sh": sh if sh and sh != "-" else "",
                "sn": _norm(pc(r, p_sn)),
                "ct": _norm(pc(r, p_ct)),
                "st": _norm(pc(r, p_st)),
                "zn": _norm(pc(r, p_zn)),
                "br": _norm(pc(r, p_br)),
                "cat": _norm(pc(r, p_cat)),
                "ch": _norm(pc(r, p_ch)),
                "sub": _norm(pc(r, p_sub)),
                "vb": _norm(pc(r, p_vb)),
                "aom": _norm(pc(r, p_aom)),
                "tmm": _norm(pc(r, p_tmm)),
                "dc": int(_num(pc(r, p_dc))) if pc(r, p_dc) not in (None, "") else None,
            }
            if sc and (sc not in pjp_by_sc or (coords and pjp_by_sc[sc]["lat"] is None)):
                pjp_by_sc[sc] = rec
            if sh and sh != "-" and (sh not in pjp_by_sh or (coords and pjp_by_sh[sh]["lat"] is None)):
                pjp_by_sh[sh] = rec
            if uc and uc not in pjp_by_uc:
                pjp_by_uc[uc] = {k: rec[k] for k in ("vb", "aom", "tmm", "zn", "br")}
            if un and un.lower() not in pjp_by_un:
                pjp_by_un[un.lower()] = {"uc": uc, **{k: rec[k] for k in ("vb", "aom", "tmm", "zn", "br")}}

    # 2. Build Mappings lookup (User -> AOM, Branch -> TMM / AOM / Zone)
    map_by_uc, map_by_un, map_by_br = {}, {}, {}
    map_sheet = next((s for s in sheets_data if s.strip().lower() == "mappings"), None)
    if map_sheet and sheets_data[map_sheet]:
        for r in sheets_data[map_sheet][1:]:
            uc = _code_str(r[1] if len(r) > 1 else None)
            un = _norm(r[2] if len(r) > 2 else None)
            aom_v = _norm(r[3] if len(r) > 3 else None)
            if uc and aom_v:
                map_by_uc[uc] = aom_v
            if un and aom_v:
                map_by_un[un.lower()] = aom_v
            br_v = _norm(r[7] if len(r) > 7 else None)
            tmm_v = _norm(r[8] if len(r) > 8 else None)
            ba_v = _norm(r[9] if len(r) > 9 else None)
            zn_v = _norm(r[10] if len(r) > 10 else None)
            if br_v:
                map_by_br[br_v.lower()] = {"tmm": tmm_v, "aom": ba_v, "zn": zn_v}

    # 3. Dynamically inspect MVT sheet headers
    m_rows = sheets_data[mvt_sheet]
    if not m_rows:
        raise ValueError("MVT sheet is empty.")
    m_hdr = [_norm(h).lower() for h in m_rows[0]]

    i_un = _find_col(m_hdr, ["user name", "emp name", "visitor", "vm name", "employee name"])
    i_uc = _find_col(m_hdr, ["user code", "emp code", "visimax code", "employee code"])
    i_vb = _find_col(m_hdr, ["vm base", "base", "user base"])
    i_aom = _find_col(m_hdr, ["aom", "aom name"])
    i_tmm = _find_col(m_hdr, ["tmm mapping", "tmm", "tmm name"])
    i_br = _find_col(m_hdr, ["outlet branch", "branch", "sub-region", "sub region"])
    i_st = _find_col(m_hdr, ["state", "store state", "outlet state"])
    i_zn = _find_col(m_hdr, ["zone"])

    i_sc = _find_col(m_hdr, ["store code", "outlet code"])
    i_sh = _find_col(m_hdr, ["client store code", "shop code", "outlet shop code"])
    i_sn = _find_col(m_hdr, ["store name", "outlet name"])
    i_ct = _find_col(m_hdr, ["outlet city", "store city", "city"])
    i_ch = _find_col(m_hdr, ["channel type", "channel"])
    i_cat = _find_col(m_hdr, ["outlet category", "store category", "store type"])
    i_sub = _find_col(m_hdr, ["store sub category", "outlet classification", "sub category"])

    i_dt = _find_col(m_hdr, ["plan date", "visit date", "date"])
    i_ci = _find_col(m_hdr, ["start time", "check-in", "check in", "visit check-in time", "check-in time", "timestamp"])
    i_co = _find_col(m_hdr, ["end time", "check-out", "check out", "check-out time"])
    i_dur = _find_col(m_hdr, ["time spent at outlet (hh:mm:ss)", "duration (min)", "duration", "time spent"])
    i_vs = _find_col(m_hdr, ["visit status", "campaign status", "status"])
    i_cis = _find_col(m_hdr, ["check-in status", "check in status"])
    i_pl = _find_col(m_hdr, ["visit type", "planned / unplanned", "planned/unplanned", "planned"])
    i_rmk = _find_col(m_hdr, ["no check-in remarks", "not done reason", "remarks"])
    i_dc = _find_col(m_hdr, ["display count", "last visit - display count", "final productivity"])

    i_lat = _find_col(m_hdr, ["latitude", "lat"])
    i_lng = _find_col(m_hdr, ["longitude", "lng", "long"])
    i_ll = _find_col(m_hdr, ["lat long", "latitude/longitude", "lat/long", "coordinates", "location"], [["lat", "long"], ["lat", "lng"]])

    def mc(r, i):
        return r[i] if 0 <= i < len(r) else None

    rows_out = []
    total_rows = 0
    skipped_coords = 0
    pjp_enriched_coords = 0

    for r in m_rows[1:]:
        if not any(c is not None and str(c).strip() != "" for c in r):
            continue
        un = _norm(mc(r, i_un))
        sn = _norm(mc(r, i_sn))
        sc = _code_str(mc(r, i_sc))
        if not un and not sn and not sc:
            continue
        total_rows += 1

        d_str = _parse_date_flexible(mc(r, i_dt))
        if not d_str:
            # Try extracting date from check-in timestamp
            d_str = _parse_date_flexible(mc(r, i_ci))
        if not d_str:
            skipped_coords += 1
            continue

        sh = _code_str(mc(r, i_sh))
        if sh == "-":
            sh = ""
        uc = _code_str(mc(r, i_uc))

        # Lookup PJP & Mappings fallback enrichment
        pjp_store = pjp_by_sc.get(sc) or (pjp_by_sh.get(sh) if sh else None) or {}
        pjp_user = pjp_by_uc.get(uc) or pjp_by_un.get(un.lower()) or {}

        # Coordinates: prefer MVT row's own coords, fall back to PJP store coords
        coords = None
        if i_lat >= 0 and i_lng >= 0:
            coords = _parse_lat_lng(f"{mc(r, i_lat)},{mc(r, i_lng)}")
        if not coords and i_ll >= 0:
            coords = _parse_lat_lng(mc(r, i_ll))
        if not coords and pjp_store.get("lat") is not None and pjp_store.get("lng") is not None:
            coords = (pjp_store["lat"], pjp_store["lng"])
            pjp_enriched_coords += 1

        if not coords:
            skipped_coords += 1
            continue

        br = _norm(mc(r, i_br)) or pjp_store.get("br") or pjp_user.get("br") or ""
        br_map = map_by_br.get(br.lower(), {})
        zn = _norm(mc(r, i_zn)) or pjp_store.get("zn") or pjp_user.get("zn") or br_map.get("zn") or ""
        aom = _norm(mc(r, i_aom)) or pjp_store.get("aom") or pjp_user.get("aom") or map_by_uc.get(uc) or map_by_un.get(un.lower()) or br_map.get("aom") or ""
        tmm = _norm(mc(r, i_tmm)) or pjp_store.get("tmm") or pjp_user.get("tmm") or br_map.get("tmm") or ""
        vb = _norm(mc(r, i_vb)) or pjp_user.get("vb") or pjp_store.get("vb") or ""
        st = _norm(mc(r, i_st)) or pjp_store.get("st") or ""
        ct = _norm(mc(r, i_ct)) or pjp_store.get("ct") or ""
        ch = _norm(mc(r, i_ch)) or pjp_store.get("ch") or ""
        cat = _norm(mc(r, i_cat)) or pjp_store.get("cat") or ""
        sub = _norm(mc(r, i_sub)) or pjp_store.get("sub") or ""
        sh = sh or pjp_store.get("sh") or ""

        ci_min, ci_str = _parse_time_flexible(mc(r, i_ci))
        co_min, co_str = _parse_time_flexible(mc(r, i_co))
        dur = _parse_duration_mins(mc(r, i_dur), ci_min, co_min)

        vs_raw = _norm(mc(r, i_vs))
        vs = _norm_mvt_status(vs_raw)
        cis = _norm(mc(r, i_cis))
        pl = _norm(mc(r, i_pl)) or "Planned"
        rmk = _norm(mc(r, i_rmk))
        if rmk == "-":
            rmk = ""
        dc_val = mc(r, i_dc)
        dc = int(_num(dc_val)) if dc_val not in (None, "") else (pjp_store.get("dc") if pjp_store.get("dc") is not None else 0)

        rows_out.append({
            "d": d_str,
            "un": un or "Unknown User",
            "uc": uc,
            "vb": vb,
            "aom": aom,
            "tmm": tmm,
            "br": br,
            "st": st,
            "zn": zn,
            "sc": sc,
            "sh": sh,
            "sn": sn or pjp_store.get("sn") or f"Store {sc}",
            "ct": ct,
            "ch": ch,
            "cat": cat,
            "sub": sub,
            "ci": ci_str,
            "cm": ci_min if ci_min is not None else -1,
            "co": co_str,
            "dur": dur,
            "vs": vs,
            "vsRaw": vs_raw,
            "cis": cis,
            "pl": pl,
            "rmk": rmk,
            "dc": dc,
            "lat": coords[0],
            "lng": coords[1],
        })

    # Sort deterministically by date asc, user name asc, check-in minute asc
    rows_out.sort(key=lambda x: (x["d"], x["un"].lower(), x["cm"] if x["cm"] >= 0 else 99999, x["sn"].lower()))
    has_tmm = any(bool(r["tmm"]) for r in rows_out)

    return {
        "meta": {
            "sheetName": mvt_sheet,
            "totalRows": total_rows,
            "validRows": len(rows_out),
            "skippedCoords": skipped_coords,
            "pjpEnrichedCoords": pjp_enriched_coords,
            "hasTmm": has_tmm,
            "syncedAt": datetime.datetime.now().strftime("%d %b %Y, %I:%M %p"),
        },
        "rows": rows_out,
    }


def sync_mvt(opener):
    print("\n--- Syncing route_map.html & data_mvt.json (Field User Daily Route Map — MVT) ---")
    data = fetch_url_data(opener, SHAREPOINT_URLS["mvt"], LOCAL_FALLBACKS.get("mvt"), timeout=90, label="VM Productivity (MVT Route Map)")
    payload = parse_mvt_workbook(data)
    with open("data_mvt.json", "w", encoding="utf-8") as f:
        json.dump(payload, f, separators=(",", ":"))
    print(f"  ✓ Wrote data_mvt.json ({payload['meta']['validRows']:,} valid visits, {payload['meta']['pjpEnrichedCoords']:,} PJP-enriched coords, {payload['meta']['skippedCoords']:,} skipped)")
    embed_sample_data("route_map.html", payload)

def auto_push_to_github():
    print("\n--- Pushing updates to GitHub ---")
    try:
        subprocess.run(["git", "add", "index.html", "training.html", "m_score.html", "program_performance.html", "branch.html", "heatmap.html", "route_map.html", "data_mvt.json", "sync_datasets.py"], check=True)
        # Check if there are changes to commit
        res = subprocess.run(["git", "diff", "--staged", "--quiet"])
        if res.returncode != 0:
            msg = f"chore(data): auto-sync latest live SharePoint datasets ({datetime.datetime.now().strftime('%Y-%m-%d %H:%M')})"
            subprocess.run(["git", "commit", "-m", msg], check=True)
            # Rebase onto latest remote in case remote was updated by GitHub Actions
            subprocess.run(["git", "pull", "--rebase", "origin", "main"], check=True)
            subprocess.run(["git", "push", "origin", "main"], check=True)
            print("🚀 Successfully pushed updated datasets to GitHub main branch!")
        else:
            # Still attempt to push any previously committed local syncs if ahead
            ahead_check = subprocess.run(["git", "log", "origin/main..main", "--oneline"], capture_output=True, text=True)
            if ahead_check.stdout.strip():
                subprocess.run(["git", "pull", "--rebase", "origin", "main"], check=True)
                subprocess.run(["git", "push", "origin", "main"], check=True)
                print("🚀 Successfully pushed pending local commits to GitHub main branch!")
            else:
                print("No data changes detected. Remote repository is already up-to-date.")
    except Exception as e:
        print("Note: Could not push to git automatically:", e)

def run_sync_once():
    print(f"[{datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] Starting SharePoint / Local Data Sync...")
    # Ensure local repo is up-to-date with remote before starting sync
    try:
        subprocess.run(["git", "pull", "--rebase", "origin", "main"], check=True)
    except Exception as e:
        print("Notice: Could not pull latest changes from remote, continuing with local base:", e)

    opener = get_opener()
    sync_tasks = [
        ("index.html (QC Tracker)", sync_index),
        ("training.html (Training Details)", sync_training),
        ("program_performance.html (VM Performance)", sync_program_performance),
        ("branch.html (Branch Performance)", sync_branch),
        ("heatmap.html (Outlet Heat Map)", sync_heatmap),
        ("route_map.html (Field User Daily Route Map)", sync_mvt),
    ]

    success_count = 0
    for name, func in sync_tasks:
        try:
            func(opener)
            success_count += 1
        except Exception as err:
            print(f"❌ Error syncing {name}: {err}")

    if success_count > 0:
        print(f"\nAll datasets processed ({success_count}/{len(sync_tasks)} succeeded)!")
        auto_push_to_github()
    else:
        print("\nNo datasets were synchronized.")

def watch_mode(interval=5):
    print(f"👀 Watching local OneDrive folder for instant changes:")
    print(f"   {ONEDRIVE_BASE}")
    print("Whenever you save any report file in Excel, it will automatically sync and push to GitHub.")
    print("Press Ctrl+C to stop watching.\n")
    
    tracked_files = []
    for paths in LOCAL_FALLBACKS.values():
        for p in paths:
            if p.startswith(ONEDRIVE_BASE) and p not in tracked_files:
                tracked_files.append(p)

    last_mtimes = {}
    for p in tracked_files:
        if os.path.exists(p):
            last_mtimes[p] = os.path.getmtime(p)

    while True:
        try:
            time.sleep(interval)
            changed_file = None
            for p in tracked_files:
                if os.path.exists(p):
                    m = os.path.getmtime(p)
                    if p not in last_mtimes:
                        last_mtimes[p] = m
                        changed_file = p
                        break
                    elif m > last_mtimes[p]:
                        changed_file = p
                        last_mtimes[p] = m
                        break
            if changed_file:
                print(f"\n🔔 File change detected: {os.path.basename(changed_file)}")
                print("Debouncing 3 seconds to allow Excel to finish writing...")
                time.sleep(3)
                run_sync_once()
        except KeyboardInterrupt:
            print("\nExiting watcher.")
            break
        except Exception as e:
            print(f"Watcher exception: {e}")
            time.sleep(interval)

def main():
    if "--only-mvt" in sys.argv:
        opener = get_opener()
        sync_mvt(opener)
        return
    if "--only-heatmap" in sys.argv:
        opener = get_opener()
        sync_heatmap(opener)
        return
    if "--watch" in sys.argv:
        watch_mode()
    else:
        run_sync_once()

if __name__ == "__main__":
    main()
