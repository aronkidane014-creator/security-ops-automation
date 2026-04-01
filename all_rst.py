"""
ALL RST - Security Risk Table Merger & Airtable Sync
-----------------------------------------------------
Recursively scans a source directory for Excel files containing RST sheets,
normalizes column headers across variants, merges all data into one clean
Excel file, and optionally syncs to Airtable via API.

Usage:
    python all_rst.py

Config:
    Copy .env.example to .env and fill in your values.
"""

import zipfile
import re
from io import BytesIO
from pathlib import Path
from datetime import datetime
import pandas as pd
import os
import requests

from dotenv import load_dotenv

load_dotenv()

# ================== CONFIG ==================
SRC_DIR         = Path(os.getenv("SRC_DIR", "./input"))
OUT_DIR         = Path(os.getenv("OUT_DIR", "./output"))
OUTPUT_FILENAME = os.getenv("OUTPUT_FILENAME", "RST_merged.xlsx")
TARGET_SHEET_HINT = "rst"
# ============================================

CANONICAL = [
    "Threat Scenario",
    "Use Case ID/Name",
    "Description",
    "Asset Data Involved",
    "Transmission Path(s)",
    "Vulnerabilities",
    "End User Impact",
    "Spoofing",
    "Tampering",
    "Repudiation",
    "Information Disclosure",
    "Denial of Service",
    "Elevation of Privileges",
    "Security Impact Category",
    "Severity",
    "Ability to Exploit",
    "Security Risk Rating",
    "Primary Mitigation Controls",
    "Secondary Mitigation Controls",
    "Safety Risk Assessment Report Reference",
]

VARIANTS = {
    "use case id / name":                       "Use Case ID/Name",
    "use case id/name":                         "Use Case ID/Name",
    "use case id - name":                       "Use Case ID/Name",
    "asset data":                               "Asset Data Involved",
    "asset data involved":                      "Asset Data Involved",
    "transmission path(s)":                     "Transmission Path(s)",
    "transmission paths":                       "Transmission Path(s)",
    "threat scenario":                          "Threat Scenario",
    "description":                              "Description",
    "vulnerabilities":                          "Vulnerabilities",
    "end user impact":                          "End User Impact",
    "spoofing":                                 "Spoofing",
    "tampering":                                "Tampering",
    "repudiation":                              "Repudiation",
    "information disclosure":                   "Information Disclosure",
    "denial of service":                        "Denial of Service",
    "elevation of privileges":                  "Elevation of Privileges",
    "security impact category":                 "Security Impact Category",
    "severity":                                 "Severity",
    "ability to exploit":                       "Ability to Exploit",
    "security risk rating":                     "Security Risk Rating",
    "primary mitigation controls":              "Primary Mitigation Controls",
    "secondary mitigation controls":            "Secondary Mitigation Controls",
    "safety risk assessment report reference":  "Safety Risk Assessment Report Reference",
}


def _norm(s: str) -> str:
    s = str(s).strip().lower()
    s = re.sub(r"\s+", " ", s)
    return s.rstrip(":")


CANON_SET = {_norm(c): c for c in CANONICAL}


def sanitize_record(rec: dict) -> dict:
    """Clean records before sending to Airtable."""
    cleaned = {}
    for key, val in rec.items():
        if pd.isna(val):
            continue
        if key in ("Primary Mitigation Controls", "Secondary Mitigation Controls"):
            s = str(val).strip()
            if len(s) >= 2 and ((s[0] == s[-1] == '"') or (s[0] == s[-1] == "'")):
                s = s[1:-1]
            cleaned[key] = s
        else:
            cleaned[key] = val
    return cleaned


def load_product_type_map(filepath: str = "Product_Type.xlsx") -> dict:
    """Load product-to-type mapping from a multi-column Excel file."""
    if not Path(filepath).exists():
        return {}
    pt_raw  = pd.read_excel(filepath)
    pt_melt = pt_raw.melt(var_name="Product Type", value_name="Product")
    pt_melt = pt_melt.dropna(subset=["Product"])
    pt_melt["Product"]      = pt_melt["Product"].astype(str).str.strip()
    pt_melt["Product Type"] = pt_melt["Product Type"].astype(str).str.strip()
    return {
        str(k).strip().lower(): str(v).strip()
        for k, v in zip(pt_melt["Product"], pt_melt["Product Type"])
    }


def loose_match(name: str, mapping: dict):
    """Fuzzy match product name to product type."""
    n = re.sub(r"[^a-z0-9]", "", name.lower())
    for key, val in mapping.items():
        k = re.sub(r"[^a-z0-9]", "", key.lower())
        if n == k or n.startswith(k) or k.startswith(n):
            return val
    return None


def find_header_row(df: pd.DataFrame, max_scan: int = 40) -> int | None:
    target_norms = set(CANON_SET.keys()) | set(VARIANTS.keys())
    best_row, best_hits = None, 0
    for i in range(min(len(df), max_scan)):
        cells = df.iloc[i].astype(str).tolist()
        norms = {_norm(c) for c in cells if not _norm(c).startswith("doc")}
        hits  = len(norms & target_norms)
        if hits > best_hits:
            best_hits, best_row = hits, i
        if hits >= max(8, len(CANONICAL) // 2):
            return i
    return best_row


def clean_and_align(df: pd.DataFrame) -> pd.DataFrame:
    df      = df.dropna(how="all")
    df.columns = pd.Index([str(c).strip() for c in df.columns])
    df      = df.loc[:, ~df.columns.duplicated()]
    rename_map = {}
    for col in df.columns:
        n = _norm(col)
        if n in CANON_SET:
            rename_map[col] = CANON_SET[n]
        elif n in VARIANTS:
            rename_map[col] = VARIANTS[n]
    df = df.rename(columns=rename_map)
    for c in CANONICAL:
        if c not in df.columns:
            df[c] = pd.NA
    df = df[CANONICAL]
    return df.dropna(how="all", subset=CANONICAL)


def get_excel_modified_date(xlsx_bytes: bytes):
    """Extract last-modified date from Excel file metadata."""
    try:
        with zipfile.ZipFile(BytesIO(xlsx_bytes)) as z:
            with z.open("docProps/core.xml") as core:
                xml_data = core.read().decode("utf-8", errors="ignore")
                m = re.search(r"<dcterms:modified[^>]*>(.*?)</dcterms:modified>", xml_data)
                if m:
                    return datetime.fromisoformat(m.group(1).replace("Z", "+00:00"))
    except Exception:
        pass
    return None


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    product_type_map = load_product_type_map()

    all_rows = []
    selected = []

    for file_path in SRC_DIR.rglob("*.xlsx"):
        data   = file_path.read_bytes()
        mod_dt = get_excel_modified_date(data)
        selected.append((mod_dt, file_path.name, data, file_path))

    print(f"[INFO] Files found: {len(selected)}")

    for mod_dt, filename, data, file_path in selected:
        try:
            xls        = pd.ExcelFile(BytesIO(data), engine="openpyxl")
            rst_sheets = [s for s in xls.sheet_names if TARGET_SHEET_HINT in s.lower()]
            if not rst_sheets:
                continue

            for sheet in rst_sheets:
                raw  = pd.read_excel(BytesIO(data), sheet_name=sheet, header=None, engine="openpyxl")
                hrow = find_header_row(raw)
                if hrow is None:
                    continue

                df         = raw.copy()
                df.columns = raw.iloc[hrow].astype(str).tolist()
                df         = df.iloc[hrow + 1:]
                df         = df[[c for c in df.columns if not str(c).strip().lower().startswith("doc")]]
                df         = clean_and_align(df)
                if df.empty:
                    continue

                # Product type mapping
                try:
                    product = str(file_path.relative_to(SRC_DIR).parts[0]).strip()
                except Exception:
                    product = ""

                if product.upper().startswith("DOC"):
                    final_product = ""
                    ptype         = "Out of Scope"
                else:
                    final_product = product
                    ptype         = loose_match(final_product, product_type_map) or "Out of Scope"

                df.insert(0, "Source",       filename)
                df.insert(1, "Product",      final_product)
                df.insert(2, "Product Type", ptype)
                all_rows.append(df)

        except Exception as e:
            print(f"[ERROR] {filename}: {e}")

    if not all_rows:
        print("[DONE] No RST rows found.")
        return

    merged = pd.concat(all_rows, ignore_index=True).drop_duplicates()

    if "Product Type" in merged.columns:
        merged["Product Type"] = merged["Product Type"].replace("Unknown", "")

    for col in ["Severity", "Ability to Exploit"]:
        if col in merged.columns:
            nums = merged[col].astype(str).str.extract(r"(\d+)", expand=False)
            merged[col] = pd.to_numeric(nums, errors="coerce")

    out_path = OUT_DIR / OUTPUT_FILENAME
    merged.to_excel(out_path, index=False)
    print(f"[DONE] Rows merged: {len(merged)} -> {out_path}")

    # Optional Airtable sync
    if os.getenv("AIRTABLE_SYNC_ENABLED", "0") == "1":
        api_url      = os.getenv("AIRTABLE_API_URL")
        access_token = os.getenv("AIRTABLE_API_KEY")

        if not api_url or not access_token:
            print("[AIRTABLE] Missing AIRTABLE_API_URL or AIRTABLE_API_KEY. Skipping.")
            return

        headers = {
            "Authorization": f"Bearer {access_token}",
            "Content-Type":  "application/json",
        }

        records    = [sanitize_record(r) for r in merged.to_dict(orient="records")]
        batch_size = 10
        print(f"[AIRTABLE] Sending {len(records)} records in batches of {batch_size}...")

        for i in range(0, len(records), batch_size):
            batch   = records[i:i + batch_size]
            payload = {"records": [{"fields": rec} for rec in batch]}
            try:
                resp      = requests.post(api_url, headers=headers, json=payload, timeout=60)
                batch_num = i // batch_size + 1
                print(f"[AIRTABLE] Batch {batch_num}: {resp.status_code}")
                if resp.status_code >= 300:
                    print("[AIRTABLE] Error:", resp.text[:500])
                    break
            except Exception as e:
                print(f"[AIRTABLE] ERROR in batch {batch_num}:", e)
                break
    else:
        print("[AIRTABLE] Sync skipped (AIRTABLE_SYNC_ENABLED=0)")


if __name__ == "__main__":
    main()
