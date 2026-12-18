"""يقسّم Price List Report حسب Hospital Name، يحسب المسعّر وغير المسعّر وكود 9999 بسعر 0، ويقارن غير المسعّر بملف المستشفى."""
import json, re, sys, collections, datetime, shutil
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
REPORT = HERE.parent / "Price List Report 3-12-2026.xlsx"
IDF_SRC = HERE.parent / "IDF LIST 01-12-2026 Providers.xlsx"
HOSP_DIR = Path("/Users/yahya/Desktop/جديد التكويد والمشروع الاخير /متابعه نهائية لتكويد/hospitals-portal/files")
OUT = HERE / "files"

# اسم المستشفى في التقرير → (ملف المستشفى أو None, الاسم العربي)
HOSPITALS = {
    "AJYAD EMERGENCY HOSPITAL":               (None, "مستشفى أجياد للطوارئ"),
    "Al Noor Specialist Hospital":            ("Al-Noor_Specialist_Hospital", "مستشفى النور التخصصي"),
    "Al Qunfudhah General Hospital":          ("Al-Qunfudhah_General_Hospital", "مستشفى القنفذة العام"),
    "Al Shamaisi Hospital":                   (None, "مستشفى الشميسي"),
    "Alkamil General Hospital":               ("Alkamil_Hospital", "مستشفى الكامل العام"),
    "Almuzailif General Hospital":            ("Al-Muzaylif_Hospital", "مستشفى المظيلف العام"),
    "Heraa General Hospital":                 ("Hera_General_Hospital", "مستشفى حراء العام"),
    "Ibn Sina Hospital":                      ("Ibn_Sina_Hospital", "مستشفى ابن سينا"),
    "Khalais General Hospital":               ("Khulais_Hospital", "مستشفى خليص العام"),
    "King Abdulaziz Hospital":                ("King_Abdulaziz_Hospital", "مستشفى الملك عبدالعزيز"),
    "King Faisal Hospital":                   ("King_Faisal_Hospital", "مستشفى الملك فيصل"),
    "Maternity & Children Hospital - Makkah": ("Maternity_Children_Hospital", "مستشفى الولادة والأطفال - مكة"),
    "Namerah Hospital":                       ("Namirah_Hospital", "مستشفى نمرة"),
    "South Al-Qunfudhah Hospital":            ("South_Al-Qunfudhah_Hospital", "مستشفى جنوب القنفذة"),
    "Thripan General Hospital":               ("Thariban_Hospital", "مستشفى ثريبان العام"),
}
# مستشفيات مستبعدة من الصفحة والملفات
EXCLUDE = {"Al Shamaisi Hospital"}
# التصنيف بمطابقة حرفية لقيمة الخلية كما هي في ملف Excel — بدون أي تفسير أو تجميع
UNMAPPED = "UNMAPPED"          # عمود Gtin Code
UNPRICED = "UNPRICED"          # عمود Item Price
UNLISTED = "Unlisted"          # عمود Gtin Code
DEFAULT_GTIN = "99999999999999"
ZERO_PRICE = "0"
ZERO_SHEET = "كود 999 وسعر 0"
NINES = re.compile(r"9+")      # Gtin Code مكوّن من الرقم 9 فقط، بأي عدد من الخانات
DIGITS = re.compile(r"\d+")    # الصنف المربوط: Gtin Code أرقام فعلية (وليس 999… ولا UNMAPPED ولا Unlisted)
W = [10, 30, 14, 16, 48, 18, 12]

def cell(v):
    return "" if v is None else str(v).strip()

def keys(v):
    s = cell(v)
    return {s, s.lstrip("0")} - {""}

def slug(name):
    return re.sub(r"[^A-Za-z0-9]+", "_", name).strip("_")

def write_xlsx(path, sheets):
    """sheets = [(title, header, rows, widths), ...] — كل عنصر ورقة في نفس الملف."""
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    head = PatternFill("solid", fgColor="1F2A55")
    for title, header, rows, widths in sheets:
        ws = wb.create_sheet(title)
        ws.append(header)
        for r in rows: ws.append(r)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF"); c.fill = head; c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for i, w in enumerate(widths, 1): ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
    wb.save(path)

def main():
    rows = list(openpyxl.load_workbook(REPORT, read_only=True).active.iter_rows(values_only=True))
    hdr, rows = list(rows[0]), [r for r in rows[1:] if r and r[1] and str(r[1]).strip() not in EXCLUDE]
    by = collections.defaultdict(list)
    for r in rows: by[str(r[1]).strip()].append(r)
    unknown = set(by) - set(HOSPITALS)
    if unknown: sys.exit(f"أسماء مستشفيات غير معرّفة في HOSPITALS: {unknown}")

    for old in OUT.glob("*.xlsx"): old.unlink()  # الملفات تُولَّد من جديد في كل تشغيل
    # الملف المرجعي: قائمة IDF تُنسخ كما هي باسم IDF_List_YYYY-MM.xlsx
    # التاريخ من اسم الورقة الأولى (مثل IDF LIST 01-10-2026)، وإلا من اسم الملف
    idf_sheet = openpyxl.load_workbook(IDF_SRC, read_only=True).sheetnames[0]
    idf_date = (re.search(r"\d{2}-\d{2}-\d{4}", idf_sheet) or re.search(r"\d{2}-\d{2}-\d{4}", IDF_SRC.name) or [""])[0]
    idf_name = f"IDF_List_{idf_date[6:]}-{idf_date[3:5]}.xlsx" if idf_date else IDF_SRC.name
    shutil.copy2(IDF_SRC, OUT / idf_name)
    data = []
    acc = collections.defaultdict(list)   # لملف كل المستشفيات
    for name in sorted(by, key=str.lower):
        fname, ar = HOSPITALS[name]
        items = [list(r) for r in by[name]]
        sheets = {
            "كل الأصناف":           items,
            # ثلاث فئات منفصلة: كل بند يظهر في ورقة واحدة فقط
            "UNPRICED فقط":         [r for r in items if cell(r[6]) == UNPRICED and cell(r[5]) != UNMAPPED],
            "UNMAPPED فقط":         [r for r in items if cell(r[5]) == UNMAPPED and cell(r[6]) != UNPRICED],
            "UNMAPPED + UNPRICED":  [r for r in items if cell(r[5]) == UNMAPPED and cell(r[6]) == UNPRICED],
            ZERO_SHEET:             [r for r in items if NINES.fullmatch(cell(r[5])) and cell(r[6]) == ZERO_PRICE],
            "Unlisted":             [r for r in items if cell(r[5]) == UNLISTED],
        }
        for k, v in sheets.items(): acc[k] += v
        # مقارنة غير المسعّر بملف المستشفى (للعرض في الصفحة فقط)
        matched = None
        if fname:
            hr = [x for x in list(openpyxl.load_workbook(HOSP_DIR / f"{fname}.xlsx", read_only=True).active.iter_rows(values_only=True))[1:] if any(x)]
            codes = set().union(*(keys(x[2]) | keys(x[8]) | keys(x[0]) for x in hr))
            gtins = {cell(x[7]) for x in hr} - {"", DEFAULT_GTIN}
            matched = sum(1 for r in sheets["UNPRICED فقط"] + sheets["UNMAPPED + UNPRICED"] if keys(r[3]) & codes or cell(r[5]) in gtins)
        fn = f"{slug(name)}.xlsx"
        write_xlsx(OUT / fn, [(k, hdr, v, W) for k, v in sheets.items()])
        both = len(sheets["UNMAPPED + UNPRICED"])
        total, un = len(items), len(sheets["UNPRICED فقط"]) + both
        data.append({
            "en": name, "ar": ar, "id": slug(name), "file": fn, "size": (OUT / fn).stat().st_size,
            "total": total, "unpriced": un, "priced": total - un,
            "unmapped": len(sheets["UNMAPPED فقط"]) + both, "both": both,
            "unpricedOnly": len(sheets["UNPRICED فقط"]), "unmappedOnly": len(sheets["UNMAPPED فقط"]),
            "zero": len(sheets[ZERO_SHEET]), "unlisted": len(sheets["Unlisted"]),
            "linked": sum(1 for r in items if DIGITS.fullmatch(cell(r[5])) and not NINES.fullmatch(cell(r[5]))),
            "nines": sum(1 for r in items if NINES.fullmatch(cell(r[5]))), "matched": matched,
        })
    allf = "All_Hospitals.xlsx"
    write_xlsx(OUT / allf, [(k, hdr, v, W) for k, v in acc.items()])
    import hashlib
    ver = hashlib.md5(b"".join((OUT / f).read_bytes() for f in sorted(x.name for x in OUT.glob("*.xlsx")))).hexdigest()[:10]
    meta = {"v": ver, "generated": datetime.date.fromtimestamp(REPORT.stat().st_mtime).isoformat(), "rows": len(rows),
            "allFile": allf, "allSize": (OUT / allf).stat().st_size,
            "idf": {"file": idf_name, "date": idf_date, "size": (OUT / idf_name).stat().st_size}}
    (HERE / "data.js").write_text("// يُولَّد تلقائياً بواسطة build.py — لا تعدّل يدوياً\nconst META = " + json.dumps(meta, ensure_ascii=False) +
                                  ";\nconst DATA = " + json.dumps(data, ensure_ascii=False, indent=1) + ";\n", encoding="utf-8")
    # رقم إصدار لـ data.js حتى لا يستخدم المتصفح نسخة قديمة (الخادم يخزّنها سنة كاملة)
    page = HERE / "index.html"
    page.write_text(re.sub(r'src="data\.js(\?v=[^"]*)?"', f'src="data.js?v={ver}"', page.read_text(encoding="utf-8")), encoding="utf-8")
    for d in data: print(f"{d['en']:40} total={d['total']:5} UNPRICED-only={d['unpricedOnly']:4} UNMAPPED-only={d['unmappedOnly']:4} both={d['both']:4} | UNPRICED={d['unpriced']:4} UNMAPPED={d['unmapped']:4} 9999+0={d['zero']} Unlisted={d['unlisted']} linked={d['linked']}")

if __name__ == "__main__":
    main()
