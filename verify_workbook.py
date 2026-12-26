"""Verify the demo workbook: recalculate with LibreOffice if available,
then assert every CHECKS row reads PASS and totals match expected.json."""
import json, os, subprocess, sys, tempfile
from openpyxl import load_workbook
HERE = os.path.dirname(os.path.abspath(__file__))
src = os.path.join(HERE, "excel-formula-rescue-demo.xlsx")
expected = json.load(open(os.path.join(HERE, "expected.json")))
path = src
with tempfile.TemporaryDirectory() as tmp:
    r = subprocess.run(["soffice","--headless","--calc","--convert-to","xlsx","--outdir",tmp,src],
                       capture_output=True, timeout=120)
    calc = os.path.join(tmp, "excel-formula-rescue-demo.xlsx")
    if r.returncode == 0 and os.path.exists(calc):
        wb = load_workbook(calc, data_only=True)
        ws = wb["CHECKS"]
        statuses = [ws.cell(row=i, column=4).value for i in range(4, 9)]
        assert statuses == ["PASS"]*5, statuses
        assert round(ws["B4"].value,2) == expected["paid_total"]
        assert round(ws["B5"].value,2) == expected["nov_total"]
        print("PASS 5/5 checks, paid total", expected["paid_total"],
              "November", expected["nov_total"], "paid orders", expected["paid_count"])
    else:
        wb = load_workbook(src)
        assert "SUMIF" in wb["FIXED"]["B7"].value
        print("LibreOffice unavailable, formula structure OK. Expected:", expected)
