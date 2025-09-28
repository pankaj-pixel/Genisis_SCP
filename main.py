# main.py
from pathlib import Path
import re
import logging
import pandas as pd
from lxml import etree
from config import *  # config provides XML_FILE_PATH, EXCEL_FILE_PATH, OUTPUT_FILE_PATH, COLUMN_MAP, TDD_CELLS, NBIOT_CELLS, DEBUG_MODE, SHEET_NAME

# ---------- Logging ----------
logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
if DEBUG_MODE:
    logging.getLogger().setLevel(logging.DEBUG)


# ---------- Helpers ----------
def safe_text(x, default=""):
    if x is None:
        return default
    try:
        return str(x).strip()
    except Exception:
        return default


# ---------- Parse XML ----------
def parse_xml(xml_path: Path):
    """
    Parse XML and collect maps:
      - lncel_map[(enode, cell)] -> {dist, dlChBw, ulChBw, chBw, params, frequency(if any)}
      - lcell_map, catmcel_map, lnmmes, site_initial_mmegi (kept for backward compat)
    """
    logging.info(f"Parsing XML: {xml_path}")
    lncel_map = {}
    lcell_map = {}
    catmcel_map = {}
    lnmmes = {}
    site_initial_mmegi = {}

    try:
        tree = etree.parse(str(xml_path))
    except Exception as e:
        logging.error("Failed to parse XML: %s", e)
        raise

    root = tree.getroot()

    # iterate all managedObject elements (handles namespaces)
    for mo in root.xpath(".//*[local-name() = 'managedObject']"):
        cls = safe_text(mo.get("class", "")).upper()
        dist = safe_text(mo.get("distName", ""))
        dist_up = dist.upper()

        # extract enode and cell identifiers
        enode = None
        cell = None
        m = re.search(r"MRBTS-(\d+)", dist_up)
        if m:
            enode = m.group(1)
        m = re.search(r"LNCEL-(\d+)", dist_up)
        if m:
            cell = m.group(1)
        # fallback to LCELL if no LNCEL found
        if not cell:
            m = re.search(r"LCELL-(\d+)", dist_up)
            if m:
                cell = m.group(1)

        # collect p parameters
        params = {}
        for p in mo.xpath(".//*[local-name() = 'p']"):
            pname = safe_text(p.get("name", "")).lower()
            params[pname] = safe_text(p.text, "")

        # get frequency if available (common tags: earfcn, earfcnDl, frequency)
        frequency = params.get("earfcndl") or params.get("earfcn") or params.get("frequency") or params.get("earfcnDl")

        # NB-IoT (NBIOT_FDD / NBIOT_TDD) specific
        if ("NBIOT_FDD" in cls or "NBIOT_TDD" in cls) and cell in set(NBIOT_CELLS):
            lncel_map[(enode, cell)] = {
                "dist": dist,
                "dlChBw": params.get("dlchbw"),
                "ulChBw": params.get("ulchbw"),
                "chBw": params.get("chbw"),  # some NB-IoT MOs might also have chBw
                "params": params,
                "frequency": frequency,
                "class": cls,
            }
            continue  # NB-IoT handled (we still allow other LNCEL entries below if present)

        # Normal LNCEL (including LNCEL_TDD)
        if "LNCEL" in cls:
            lncel_map[(enode, cell)] = {
                "dist": dist,
                "dlChBw": params.get("dlchbw") or params.get("dichbw"),
                "ulChBw": params.get("ulchbw"),
                "chBw": params.get("chbw") or params.get("chbwul") or params.get("chbwdl"),
                "params": params,
                "frequency": frequency,
                "class": cls,
            }

        # LCELL
        if "LCELL" in cls:
            lcell_map[(enode, cell)] = {"dist": dist}

        # CATMCEL entries (dist contains CATMCEL or class may contain it)
        if "CATMCEL" in cls or "CATMCEL" in dist_up:
            if enode and cell:
                catmcel_map.setdefault((enode, cell), []).append(dist)

        # LNMME entries
        if "LNMME" in cls or "LNMME-" in dist_up:
            m = re.search(r"LNMME-(\d+)", dist_up)
            if m:
                mme_id = m.group(1)
                ips = []
                mmgi = None
                mme_rat_support = params.get("mmeratsupport") or params.get("mmeratupport") or ""
                for pname, ptext in params.items():
                    if "ip" in pname and re.match(r"\d+\.\d+\.\d+\.\d+", ptext):
                        ips.append(ptext)
                    if pname == "initialmmegi":
                        mmgi = ptext
                lnmmes[mme_id] = {"dist": dist, "ips": ips, "initialMmegi": mmgi, "mmeRatSupport": mme_rat_support}

        # site-level initialmmegi
        for pname, ptext in params.items():
            if pname == "initialmmegi" and enode:
                site_initial_mmegi[enode] = ptext

    logging.debug("Parsed %d LNCEL entries", len(lncel_map))
    return {
        "lncel_map": lncel_map,
        "lcell_map": lcell_map,
        "catmcel_map": catmcel_map,
        "lnmmes": lnmmes,
        "site_initial_mmegi": site_initial_mmegi,
    }


# ---------- Read Excel (with COLUMN_MAP) ----------
def read_excel(path: Path):
    logging.info("Reading Excel: %s (sheet=%s)", path, SHEET_NAME)
    try:
        df = pd.read_excel(path, sheet_name=SHEET_NAME, dtype=object)
    except Exception as e:
        logging.error("Failed to read excel: %s", e)
        raise

    # normalize column names (uppercase)
    df.columns = [str(c).strip().upper() for c in df.columns]

    # map dynamic column names to canonical names defined in COLUMN_MAP
    for canonical, candidates in COLUMN_MAP.items():
        canonical = canonical.upper()
        if canonical in df.columns:
            # when canonical already present, ensure canonical column exists and is used
            df[canonical] = df[canonical]
            continue
        for cand in candidates:
            if cand.upper() in df.columns:
                df[canonical] = df[cand.upper()]
                break
        else:
            # not found -> create empty column
            df[canonical] = ""

    # ensure the specific columns we use are string-cleaned
    for col in ["ENODEBID", "CELL_ID", "OPERATOR", "MME_POOL", "LTEM", "NBIOT", "CELL_NAME"]:
        if col not in df.columns:
            df[col] = ""
        df[col] = df[col].fillna("").astype(str).str.strip()

    return df


# ---------- CHBW check function ----------
def check_chbw_for_cell(enode, cell, lncel_map):
    """
    Return tuple:
      (status, dl_val, ul_val, tdd_val, frequency)
    status = PASS/FAIL/N/A
    dl_val/ul_val for FDD cells, tdd_val for TDD cells
    """
    key = (enode, cell)
    if key not in lncel_map:
        return ("FAIL", "<none>", "<none>", "<none>", "<none>")

    info = lncel_map[key]
    dl = info.get("dlChBw") or "<none>"
    ul = info.get("ulChBw") or "<none>"
    tdd = info.get("chBw") or "<none>"
    freq = info.get("frequency") or "<none>"

    # TDD cells -> use chBw
    if str(cell) in set(TDD_CELLS):
        if tdd and tdd != "<none>":
            return ("PASS", "N/A", "N/A", tdd, freq)
        else:
            return ("FAIL", "N/A", "N/A", "<none>", freq)

    # NB-IoT cells -> they should be checked only as NB-IoT (dl/ul should exist on NB-IoT MOs)
    if str(cell) in set(NBIOT_CELLS):
        # NB-IoT expected to have dlChBw and ulChBw in NBIOT_FDD MO
        if dl != "<none>" and ul != "<none>":
            return ("PASS", dl, ul, "N/A", freq)
        else:
            return ("FAIL", dl if dl != "<none>" else "<none>", ul if ul != "<none>" else "<none>", "N/A", freq)

    # FDD (all other cells)
    if dl != "<none>" and ul != "<none>":
        return ("PASS", dl, ul, "N/A", freq)
    return ("FAIL", dl if dl != "<none>" else "<none>", ul if ul != "<none>" else "<none>", "N/A", freq)


# ---------- Build Report ----------
def build_report(xml_data, excel_df):
    lncel_map = xml_data["lncel_map"]
    catmcel_map = xml_data["catmcel_map"]
    site_initial = xml_data["site_initial_mmegi"]
    lnmmes = xml_data["lnmmes"]

    rows = []
    for _, row in excel_df.iterrows():
        enode = safe_text(row.get("ENODEBID", ""))
        cell = safe_text(row.get("CELL_ID", ""))

        lncel_key = (enode, cell)
        lncel_exists = lncel_key in lncel_map
        cell_in_excel = bool(cell)

        # CATMCEL
        cat_exists = lncel_key in catmcel_map
        ltem_excel = safe_text(row.get("LTEM", "")).upper()
        cat_status = "PASS" if ltem_excel == "ON" and cat_exists else "FAIL"
        catmcel_value = ", ".join(catmcel_map.get(lncel_key, ["N/A"]))

        # MME
        mme_pool_excel = safe_text(row.get("MME_POOL", "")) or "N/A"
        mme_status = "PASS" if mme_pool_excel.upper() in ["SOUTH", "NORTH"] else "FAIL"
        mme_initial_value = site_initial.get(enode, "N/A")

        # NBIOT (only for 11,21,31)
        nbiot_in_excel = "YES" if cell in set(NBIOT_CELLS) and safe_text(row.get("NBIOT", "")).upper() in ("YES", "Y", "TRUE", "1") else ("YES" if cell in set(NBIOT_CELLS) else "NO")
        # nbiot_in_xml -> check if lncel_map entry has NBIOT class or simply presence of NB-IoT MO:
        nbiot_in_xml = "YES" if lncel_exists and cell in set(NBIOT_CELLS) else "NO"
        # make NBIOT_Status PASS only when both Excel indicates and XML contains
        nbiot_status = "PASS" if nbiot_in_excel == "YES" and nbiot_in_xml == "YES" else ("N/A" if cell not in set(NBIOT_CELLS) else "FAIL")

        # CHBW
        chbw_status, dl_val, ul_val, tdd_val, freq = check_chbw_for_cell(enode, cell, lncel_map)

        # Format CHBW columns per your requirement:
        #   - CHBW_DL & CHBW_UL: show PASS/FAIL and value only for FDD & NBIOT (11,21,31)
        #   - CHBW (last column) is for TDD only (shows chBw)
        if cell in set(TDD_CELLS):
            chbw_dl_str = "N/A"
            chbw_ul_str = "N/A"
            chbw_tdd_str = f"{'PASS' if tdd_val not in ['<none>', 'N/A'] else 'FAIL'} ({tdd_val})"
        elif cell in set(NBIOT_CELLS):
            # NB-IoT should have dl/ul in NBIOT MO
            chbw_dl_str = f"{'PASS' if dl_val not in ['<none>', 'N/A'] else 'FAIL'} ({dl_val})"
            chbw_ul_str = f"{'PASS' if ul_val not in ['<none>', 'N/A'] else 'FAIL'} ({ul_val})"
            chbw_tdd_str = "N/A"
        else:
            # FDD (other cells)
            chbw_dl_str = f"{'PASS' if dl_val not in ['<none>', 'N/A'] else 'FAIL'} ({dl_val})"
            chbw_ul_str = f"{'PASS' if ul_val not in ['<none>', 'N/A'] else 'FAIL'} ({ul_val})"
            chbw_tdd_str = "N/A"

        # MME pool name normalized (for output)
        mme_pool_out = mme_pool_excel

        # Collect LNMME status for helpful debugging (optional columns, not required)
        # Build the output row
        rows.append({
            "ENODEBID": enode,
            "LNCEL_dist": lncel_map.get(lncel_key, {}).get("dist", 'N/A'),
            "CELL_ID": cell,
            "LNCEL_in_XML": "YES" if lncel_exists else "NO",
            "CELL_in_EXCEL": "YES" if cell_in_excel else "NO",
            "STATUS": "PASS" if lncel_exists and cell_in_excel else "FAIL",

            "CATMCEL_in_XML": "YES" if cat_exists else "NO",
            "CATMCEL_in_XML_value": catmcel_value,
            "CATMCEL_in_Excel": ltem_excel or "NO",
            "CATMCEL_STATUS": cat_status,

            "MME_POOL_IN_EXCEL": mme_pool_out,
            "MME_POOL_STATUS": mme_status,
            "MME_initialMmegi_status": mme_initial_value,

            "NBIOT_in_excel": nbiot_in_excel,
            "NBIOT_in_xml": nbiot_in_xml,
            "NBIOT_Status": nbiot_status,

            "CHBW_DL": chbw_dl_str,
            "CHBW_UL": chbw_ul_str,
            "CHBW": chbw_tdd_str,
            
        })

    return pd.DataFrame(rows)


# ---------- Main ----------
def main():
    try:
        xml_data = parse_xml(XML_FILE_PATH)
    except Exception as e:
        logging.error("Aborting due to XML parse error: %s", e)
        return

    try:
        df = read_excel(EXCEL_FILE_PATH)
    except Exception as e:
        logging.error("Aborting due to Excel read error: %s", e)
        return

    logging.info("Building report...")
    report_df = build_report(xml_data, df)

    # preserve column order (explicit)
    cols = [
        "ENODEBID", "LNCEL_dist", "CELL_ID", "LNCEL_in_XML", "CELL_in_EXCEL", "STATUS",
        "CATMCEL_in_XML", "CATMCEL_in_XML_value", "CATMCEL_in_Excel", "CATMCEL_STATUS",
        "MME_POOL_IN_EXCEL", "MME_POOL_STATUS", "MME_initialMmegi_status",
        "NBIOT_in_excel", "NBIOT_in_xml", "NBIOT_Status",
        "CHBW_DL", "CHBW_UL", "CHBW",
    ]
    # skip missing columns gracefully
    cols = [c for c in cols if c in report_df.columns]

    try:
        report_df.to_excel(OUTPUT_FILE_PATH, index=False, columns=cols)
        logging.info("Report saved: %s", OUTPUT_FILE_PATH)
    except Exception as e:
        logging.error("Failed to write report: %s", e)


if __name__ == "__main__":
    main()
