#!/usr/bin/env python3
import openpyxl, json, os, datetime, sys
from pathlib import Path

def normalize(v):
    if v is None:
        return ""
    if hasattr(v, "isoformat"):
        try:
            return v.isoformat()
        except Exception:
            return str(v)
    return v

def sheet_to_objects(wb, sheetname, header_row=4, start_row=5):
    ws = wb[sheetname]
    headers = [ws.cell(header_row, c).value for c in range(1, ws.max_column + 1)]
    out = []
    for row in ws.iter_rows(min_row=start_row, max_row=ws.max_row, values_only=True):
        if not any(v not in (None, "") for v in row):
            continue
        obj = {}
        for i, h in enumerate(headers):
            if h not in (None, ""):
                obj[str(h)] = normalize(row[i] if i < len(row) else "")
        out.append(obj)
    return out

def main():
    src = Path(sys.argv[1] if len(sys.argv) > 1 else "Strumento_analisi_decreti_CdR_Bagnoli_2022_2026.xlsx")
    out = Path(sys.argv[2] if len(sys.argv) > 2 else "data.js")
    wb = openpyxl.load_workbook(src, data_only=True)
    data = {
        "meta": {
            "title": "Gestionale atti Bagnoli Coroglio",
            "source_file": src.name,
            "generated_at": datetime.datetime.now().isoformat(timespec="seconds"),
            "version": "1.0.0",
            "timezone": "Europe/Rome"
        },
        "decreti": sheet_to_objects(wb, "01_Decreti_master"),
        "decretiArchivio": sheet_to_objects(wb, "02_Archivio_file"),
        "relazioniAuto": sheet_to_objects(wb, "03_Relazioni_auto"),
        "tassonomia": sheet_to_objects(wb, "04_Tassonomia"),
        "cruscotto": sheet_to_objects(wb, "05_Cruscotto"),
        "anomalieDecreti": sheet_to_objects(wb, "06_Anomalie"),
        "cdr": sheet_to_objects(wb, "07_CdR_master"),
        "cdrArchivio": sheet_to_objects(wb, "08_CdR_archivio"),
        "cdrRelazioni": sheet_to_objects(wb, "09_CdR_relazioni_decreti"),
        "anomalieCdr": sheet_to_objects(wb, "10_CdR_anomalie"),
    }
    out.write_text("window.BAGNOLI_DATA = " + json.dumps(data, ensure_ascii=False, indent=2) + ";\n", encoding="utf-8")
    print(f"Creato {out}")

if __name__ == "__main__":
    main()
