import openpyxl, shutil, subprocess, json

PATH = "research/companies/PGR/models/PGR_Financial_Model_2026-11-28.xlsx"
wb = openpyxl.load_workbook(PATH, data_only=True)

def show(ws_name, rows, cols):
    ws = wb[ws_name]
    print(f"\n=== {ws_name} ===")
    for r in rows:
        lbl = ws.cell(r, 2).value
        vals = [ws[f"{c}{r}"].value for c in cols]
        fmt_v = []
        for v in vals:
            if isinstance(v, float):
                fmt_v.append(f"{v:8.2f}" if abs(v) >= 2 else f"{v:8.4f}")
            elif isinstance(v, int):
                fmt_v.append(f"{v:8d}")
            else:
                fmt_v.append(f"{str(v):>8s}")
        print(f"R{r:02d} {str(lbl)[:40]:40s} | " + " | ".join(fmt_v))

ALL = ["C","D","E","F","G","H","I","J","K","L"]
show("Revenue Model", [4, 9, 10, 12, 13, 22, 23, 40, 46, 50, 51], ALL)
show("Income Statement", [4, 6, 7, 14, 15, 16, 20, 28, 33, 36, 37, 39, 40, 44, 45, 46, 48, 49, 50], ALL)
show("Balance Sheet", [4, 10, 11, 19, 22, 23, 25, 27, 34, 37, 40, 42, 44, 46], ALL)
show("Cash Flow Statement", [4, 16, 22, 23, 24, 27, 30, 31, 32, 34, 39, 42, 43], ALL)
show("WACC", [6,7,8,9,12,13,14,18,19,20,21,22,23,25,30], ["C"])
show("DCF", [4,7,11,14,15,18,20,21,25,26], ["C","D","E","F"])
show("DCF", [30,31,34,36,39,40,42,43], ["C","D","E","F","G"])
show("DCF", [46,47,48,49,50,51,52,54,55,56,57,58,61,62,64,65,67,68,78], ["C"])
show("DCF", [71,72,73,74,75,76], ["B","C","D","E","F","G"])
show("Comparable Companies", [4,6,7,8,9,10,11,12,14,15,16,17,18,21,22], ["C","D","H","I","J","K","L"])
show("Comparable Companies", [25,26,27,28], ["C","D","E","F","G","H","I"])
show("Valuation Summary", [5,6,7,8,9,10,11], ["C","D","E","F","G"])
show("Valuation Summary", [14,15,16,17,18,19], ["C"])
show("Valuation Summary", [22,23,24,25,26], ["C","D","E","F","G"])
show("Valuation Summary", [29,30,31,32,33,34], ["C","D","E"])

# Check Case 1 (Bear) & Case 3 (Bull) in /tmp copy!
for case_num, cname in [(1, "BEAR"), (3, "BULL")]:
    tmp = f"/tmp/pgr_test_case_{case_num}.xlsx"
    wb_e = openpyxl.load_workbook(PATH)
    wb_e["Scenarios"]["C4"].value = case_num
    wb_e.save(tmp)
    subprocess.run(["python3", "scripts/recalc_xlsx.py", tmp, "60", "--in-place"], check=True, stdout=subprocess.DEVNULL)
    wb_r = openpyxl.load_workbook(tmp, data_only=True)
    bs_chks = [wb_r["Balance Sheet"][f"{c}37"].value for c in ALL]
    max_bs_err = max(abs(x or 0) for x in bs_chks)
    print(f"\n=== TOGGLE TEST: CASE {case_num} ({cname}) ===")
    print(f"  Max BS Check Error: {max_bs_err:.6f}")
    print(f"  FY26E-30E CR: {[round(wb_r['Income Statement'][f'{c}46'].value*100,1) for c in ['H','I','J','K','L']]}")
    print(f"  FY26E-30E Op EPS: {[round(wb_r['Income Statement'][f'{c}40'].value,2) for c in ['H','I','J','K','L']]}")
    print(f"  FY27E BVPS: ${wb_r['Balance Sheet']['I42'].value:.2f} | Avg FY27-30E Core ROE: {sum(wb_r['Income Statement'][f'{c}49'].value for c in ['I','J','K','L'])/4*100:.1f}%")
    print(f"  DCF Perpetuity Price: ${wb_r['DCF']['C57'].value:.2f} | Exit Mult Price: ${wb_r['DCF']['C67'].value:.2f}")
    print(f"  Fwd P/E Base: ${wb_r['Comparable Companies']['H26'].value:.2f} | Justified P/B Base: ${wb_r['Comparable Companies']['H27'].value:.2f}")
    print(f"  Blended Valuation Summary D11: ${wb_r['Valuation Summary']['D11'].value:.2f} (Rounded: ${wb_r['Valuation Summary']['G11'].value:.0f})")
