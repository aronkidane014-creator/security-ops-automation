import pandas as pd
from all_rst import clean_and_align, CANONICAL
def test_clean_and_align_maps_and_drops():
    raw = pd.DataFrame([
        ["Threat Scenario", "Use Case ID / Name", "Asset Data"],
        ["TS A", "UC-1", "PII"],
        [None, None, None],
        ["", "UC-2", "PHI"],
        ["TS B", "", "PCI"],
    ])
    df = raw.copy()
    df.columns = raw.iloc[0].astype(str).tolist()
    df = df.iloc[1:]
    out = clean_and_align(df)
    assert list(out.columns) == CANONICAL
    assert "TS A" in out["Threat Scenario"].values
    assert (out["Use Case ID/Name"] == "UC-2").any()
    assert not (out["Threat Scenario"].isna() & out["Use Case ID/Name"].isna()).any()

from all_rst import _norm
def test_norm_removes_spaces():
    assert _norm("  Hello  ") == "hello"

import zipfile
from io import BytesIO
from datetime import timezone
from all_rst import get_excel_modified_date

def _fake_xlsx_with_core_modified(iso_str: str) -> bytes:
    core_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties
xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
xmlns:dc="http://purl.org/dc/elements/1.1/"
xmlns:dcterms="http://purl.org/dc/terms/"
xmlns:dcmitype="http://purl.org/dc/dcmitype/"
xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<dcterms:modified xsi:type="dcterms:W3CDTF">{iso_str}</dcterms:modified>
</cp:coreProperties>""".encode("utf-8")
    bio = BytesIO()
    with zipfile.ZipFile(bio, "w", compression=zipfile.ZIP_DEFLATED) as z:
        z.writestr("docProps/core.xml", core_xml)
    return bio.getvalue()

def test_get_excel_modified_date_parses_utc_Z():
    data = _fake_xlsx_with_core_modified("2025-08-20T14:33:12Z")
    dt = get_excel_modified_date(data)
    assert dt is not None
    assert dt.astimezone(timezone.utc).isoformat().startswith("2025-08-20T14:33:12")

def test_get_excel_modified_date_handles_offset():
    data = _fake_xlsx_with_core_modified("2025-08-20T09:33:12-05:00")
    dt = get_excel_modified_date(data)
    assert dt is not None
    assert dt.astimezone(timezone.utc).isoformat().startswith("2025-08-20T14:33:12")

import pandas as pd
from all_rst import _norm, find_header_row

def test_norm_basic():
    assert _norm("  Use Case ID / Name  ") == "use case id / name"
    assert _norm("Transmission Path(s):") == "transmission path(s)"
    assert _norm("Denial   of   Service") == "denial of service"

def test_find_header_row_simple():
    df = pd.DataFrame([
        ["junk", "junk", "junk"],
        ["Threat Scenario", "Use Case ID/Name", "Description"],
        ["TS A", "UC-1", "desc"],
    ])
    idx = find_header_row(df)
    assert idx == 1