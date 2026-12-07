import glob, os
from openpyxl import load_workbook

att = "/Users/pray/project/xpert/answers/7709037526645149459/attachments"
for f in sorted(glob.glob(os.path.join(att, "*.xlsx"))):
    print("=" * 120)
    print("FILE:", os.path.basename(f))
    wb = load_workbook(f, read_only=True, data_only=False)
    for ws in wb.worksheets:
        print("-" * 110)
        print("SHEET:", ws.title, "max_row:", ws.max_row, "max_col:", ws.max_column)
        for r in ws.iter_rows():
            vals = []
            for c in r:
                if c.value is not None:
                    vals.append(f"{c.coordinate}={repr(c.value)}")
            if vals:
                print(" | ".join(vals))
    wb.close()
    print()
