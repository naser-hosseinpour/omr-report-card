# -*- coding: utf-8 -*-
"""ساخت کارنامه در «کارنامه.xlsx» از روی نتایج تصحیح.
فایل مادر اگر نباشد، با تنظیمات پیش‌فرض ساخته می‌شود."""
import os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.pagebreak import Break, RowBreak
from openpyxl.utils import get_column_letter as L

MASTER = "کارنامه.xlsx"
FONT = "B Zar"
thin = Side(style="thin", color="000000")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
C = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=2)
R = Alignment(horizontal="right", vertical="center", wrap_text=True, readingOrder=2)
HEAD = PatternFill("solid", fgColor="D9D9D9")
SUBH = PatternFill("solid", fgColor="EDEDED")
GOLD = PatternFill("solid", fgColor="EDEDED")

def f(size=11, bold=False, color="000000"):
    return Font(name=FONT, size=size, bold=bold, color=color)

# تعداد سؤال‌هایی که بخش خواندن پاسخ‌برگ می‌شناسد (۳ ستون × ۱۰ ردیف × ۴ گزینه)
NQ = 30
OPTS = ["الف", "ب", "ج", "د"]
# کلید پیش‌فرض؛ فقط بار اول در شیت «کلیدها» نوشته می‌شود و بعد از آن کلید از اکسل خوانده می‌شود
DEFAULT_KEYS = {
    7: [3,2,4,1,3,1,2,4,2,1, 4,2,1,3,1,3,1,4,4,4, 2,4,1,3,3,4,3,2,2,3],
    8: [2,4,3,1,2,3,1,4,3,2, 3,2,2,4,4,4,1,2,3,2, 2,1,3,4,3,2,2,2,3,1],
    9: [1,1,2,4,3,3,2,4,3,1, 2,4,3,2,3,3,4,4,4,4, 3,4,2,1,2,1,2,2,2,1],
}
# تنظیمات اضافه (با برچسب پیدا می‌شوند، نه با شماره‌ی ردیف)
LBL_DOUBLE = "سؤال دوگزینه‌ای"
DOUBLE_WRONG, DOUBLE_ZERO = "غلط حساب شود", "بدون امتیاز (مثل نزده)"
LBL_THR = "حداقل تیرگی خانه‌ی پر"
THR_AUTO = "خودکار"
EXTRA = [(LBL_DOUBLE, DOUBLE_WRONG, f'"{DOUBLE_WRONG},{DOUBLE_ZERO}"'),
         (LBL_THR, THR_AUTO, None)]
KEYS_SHEET = "کلیدها"

# ------------------------------------------------------------------ قالب مادر
def create_master(path):
    wb = openpyxl.Workbook()
    st = wb.active; st.title = "تنظیمات"; st.sheet_view.rightToLeft = True
    st.column_dimensions["A"].width = 30; st.column_dimensions["B"].width = 45
    for c in "CDE": st.column_dimensions[c].width = 14
    rows = [
        ("تنظیمات کارنامه", None),
        ("نام مدرسه", "نام مدرسه"),
        ("اداره / شهر", "اداره / شهر"),
        ("سال تحصیلی", "۱۴۰۶-۱۴۰۵"),
        ("نام آزمون", "طرح سنجش پیشرفت تحصیلی"),
        ("تاریخ آزمون", ""),
        ("فایل آرم (کنار همین فایل)", "logo.png"),
        ("نمره‌ی منفی دارد؟", "خیر"),
        ("نمایش رتبه در کلاس؟", "بله"),
        ("نمایش رتبه در پایه؟", "بله"),
        ("سخن بزرگان", "مَیاسای زِ آموختن یک زمان / زِ دانش مَیَفکَن دل اندر گمان"),
        ("گوینده", "فردوسی"),
        ("متن پایین کارنامه", "اولیای محترم: لطفاً کارنامه را با دقت بررسی و با فرزندتان درباره‌ی نقاط قوت و ضعف گفتگو کنید."),
    ]
    for i, (k, v) in enumerate(rows, 1):
        st.cell(i, 1, k).font = f(12, True); st.cell(i, 1).alignment = R
        if v is not None:
            st.cell(i, 2, v).font = f(12); st.cell(i, 2).alignment = R; st.cell(i, 2).fill = GOLD
    st["A1"].font = f(16, True)
    dv = DataValidation(type="list", formula1='"بله,خیر"', allow_blank=False); st.add_data_validation(dv)
    for r in (8, 9, 10): dv.add(st.cell(r, 2))

    st.cell(15, 1, "درس‌های آزمون").font = f(13, True)
    for j, h in enumerate(["نام درس", "از سؤال", "تا سؤال"]):
        c = st.cell(16, 1 + j, h); c.font = f(12, True); c.fill = HEAD; c.alignment = C; c.border = BOX
    for i, (n, a, b) in enumerate([("ادبیات فارسی", 1, 10), ("علوم تجربی", 11, 20), ("ریاضی", 21, 30), ("", "", ""), ("", "", ""), ("", "", "")]):
        for j, v in enumerate((n, a, b)):
            c = st.cell(17 + i, 1 + j, v if v != "" else None); c.font = f(12); c.alignment = C; c.border = BOX; c.fill = GOLD

    st.cell(24, 1, "وضعیت بر اساس درصد").font = f(13, True)
    for j, h in enumerate(["حداقل درصد", "عنوان وضعیت"]):
        c = st.cell(25, 1 + j, h); c.font = f(12, True); c.fill = HEAD; c.alignment = C; c.border = BOX
    for i, (p, t) in enumerate([(80, "عالی"), (60, "خوب"), (40, "متوسط"), (20, "نیاز به تلاش"), (-100, "نیاز به تلاش جدی")]):
        for j, v in enumerate((p, t)):
            c = st.cell(26 + i, 1 + j, v); c.font = f(12); c.alignment = C; c.border = BOX; c.fill = GOLD

    st.cell(32, 1, "کلاس‌ها").font = f(13, True)
    for j, h in enumerate(["کد کلاس (همان شماره‌ی اسم فایل پاسخبرگ)", "نام کلاس در کارنامه"]):
        c = st.cell(33, 1 + j, h); c.font = f(12, True); c.fill = HEAD; c.alignment = C; c.border = BOX
    for i, (k, n) in enumerate([("701", "هفتم ۱"), ("702", "هفتم ۲"), ("801", "هشتم ۱"), ("901", "نهم ۱")] + [("", "")] * 6):
        for j, v in enumerate((k, n)):
            c = st.cell(34 + i, 1 + j, v or None); c.font = f(12); c.alignment = C; c.border = BOX; c.fill = GOLD
            c.number_format = "@"
    st.cell(45, 1, "خانه‌های زرد را تغییر دهید. بعد از هر تغییر، فایل را ببندید و برنامه (فایل bat) را دوباره اجرا کنید.").font = f(11, True, "C00000")

    nm = wb.create_sheet("اسامی"); nm.sheet_view.rightToLeft = True
    nm.cell(1, 1, "ردیف").font = f(12, True)
    nm.column_dimensions["A"].width = 7
    for j, k in enumerate(["701", "702", "801", "901"]):
        c = nm.cell(1, 2 + j, k); c.font = f(12, True); c.fill = HEAD; c.alignment = C; c.number_format = "@"
        nm.column_dimensions[L(2 + j)].width = 28
    for r in range(2, 52):
        nm.cell(r, 1, r - 1).alignment = C
    nm.cell(1, 12, "اسم دانش‌آموزان هر کلاس را زیر کد همان کلاس، به ترتیب برگه‌ها بنویسید.").font = f(11, True, "C00000")
    upgrade(wb)
    wb.save(path)

# ------------------------------------------------------------------ به‌روزرسانی فایل‌های قدیمی
def find_label(st, label):
    for r in range(1, st.max_row + 1):
        if str(st.cell(r, 1).value or "").strip() == label: return r
    return None

def upgrade(wb):
    """تنظیمات و شیت‌های تازه را به فایل قدیمی اضافه می‌کند، بی‌آنکه چیزی از آن را پاک کند. اگر چیزی اضافه شد True برمی‌گرداند."""
    changed = False
    st = wb["تنظیمات"]
    for label, default, choices in EXTRA:
        if find_label(st, label): continue
        r = max(47, st.max_row + 2)
        st.cell(r, 1, label).font = f(12, True); st.cell(r, 1).alignment = R
        c = st.cell(r, 2, default); c.font = f(12); c.alignment = R; c.fill = GOLD
        if choices:
            dv = DataValidation(type="list", formula1=choices, allow_blank=False); st.add_data_validation(dv); dv.add(c)
        else:
            st.cell(r, 3, "«خودکار» یا عددی بین ۸۰ تا ۲۰۰").font = f(9, False, "666666")
        changed = True
    if KEYS_SHEET not in wb.sheetnames:
        ks = wb.create_sheet(KEYS_SHEET); ks.sheet_view.rightToLeft = True
        ks.column_dimensions["A"].width = 8
        c = ks.cell(1, 1, "پایه"); c.font = f(11, True); c.fill = HEAD; c.alignment = C; c.border = BOX
        for q in range(1, NQ + 1):
            c = ks.cell(1, 1 + q, f"س{q}"); c.font = f(10, True); c.fill = HEAD; c.alignment = C; c.border = BOX
            ks.column_dimensions[L(1 + q)].width = 5
        dv = DataValidation(type="list", formula1='"' + ",".join(OPTS) + '"', allow_blank=True); ks.add_data_validation(dv)
        for i, (g_, key) in enumerate(sorted(DEFAULT_KEYS.items())):
            c = ks.cell(2 + i, 1, g_); c.font = f(11, True); c.alignment = C; c.border = BOX
            for q, k in enumerate(key):
                c = ks.cell(2 + i, 2 + q, OPTS[k - 1]); c.font = f(11); c.alignment = C; c.border = BOX; c.fill = GOLD
                dv.add(c)
        ks.cell(7, 1, "پاسخ درست هر سؤال را با الف، ب، ج یا د (یا ۱ تا ۴) بنویسید. برای پایه‌ی تازه یک ردیف اضافه کنید.").font = f(11, True, "C00000")
        changed = True
    return changed

def load_settings(folder="."):
    """فایل مادر را باز می‌کند (اگر نباشد می‌سازد)، تنظیمات تازه را به آن اضافه می‌کند و تنظیمات را برمی‌گرداند."""
    path = os.path.join(folder, MASTER)
    if not os.path.exists(path):
        create_master(path); print("فایل مادر ساخته شد:", MASTER)
    wb = openpyxl.load_workbook(path)
    if upgrade(wb):
        try: wb.save(path); print(f"تنظیمات تازه (کلیدها، دوگزینه‌ای، تیرگی) به «{MASTER}» اضافه شد.")
        except PermissionError: print(f"«{MASTER}» باز است؛ تنظیمات تازه فعلاً با مقدار پیش‌فرض به کار می‌رود.")
    return read_settings(wb)

def _opt(v):
    """الف/ب/ج/د یا ۱ تا ۴ → عدد ۱ تا ۴"""
    if v is None: return None
    t = str(v).strip().translate(str.maketrans("۰۱۲۳۴۵۶۷۸۹", "0123456789"))
    if t in OPTS: return OPTS.index(t) + 1
    if t.endswith(".0"): t = t[:-2]
    return int(t) if t in ("1", "2", "3", "4") else None

# ------------------------------------------------------------------ خواندن تنظیمات
def read_settings(wb):
    st = wb["تنظیمات"]
    g = lambda r: (st.cell(r, 2).value or "")
    S = dict(school=g(2), city=g(3), year=g(4), exam=g(5), date=g(6), logo=g(7),
             neg=str(g(8)).strip() == "بله", rank_c=str(g(9)).strip() == "بله", rank_g=str(g(10)).strip() == "بله",
             quote=g(11), author=g(12), footer=g(13), font=str(g(14)).strip() or "B Zar")
    subs = []
    for r in range(17, 23):
        n, a, b = st.cell(r, 1).value, st.cell(r, 2).value, st.cell(r, 3).value
        if not (n and a and b): continue
        try: a, b = int(a), int(b)
        except (TypeError, ValueError):
            print(f"هشدار: بازه‌ی سؤال‌های درس «{n}» عدد نیست؛ این درس کنار گذاشته شد."); continue
        if not (1 <= a <= b <= NQ):
            print(f"هشدار: درس «{n}» از سؤال {a} تا {b} است، ولی پاسخ‌برگ فقط سؤال ۱ تا {NQ} دارد؛ این درس کنار گذاشته شد."); continue
        subs.append((str(n), a, b))
    if not subs:
        print("هشدار: هیچ درس درستی در تنظیمات نیست؛ همه‌ی سؤال‌ها یک درس حساب شد."); subs = [("کل", 1, NQ)]
    # تنظیمات اضافه
    def extra(label, default):
        r = find_label(st, label)
        v = st.cell(r, 2).value if r else None
        return default if v in (None, "") else v
    S_double_wrong = str(extra(LBL_DOUBLE, DOUBLE_WRONG)).strip() != DOUBLE_ZERO
    thr = extra(LBL_THR, THR_AUTO)
    try: thr = float(str(thr).translate(str.maketrans("۰۱۲۳۴۵۶۷۸۹", "0123456789")))
    except ValueError: thr = None          # خودکار
    # کلیدها
    keys = {}
    if KEYS_SHEET in wb.sheetnames:
        ks = wb[KEYS_SHEET]
        for r in range(2, ks.max_row + 1):
            gv = ks.cell(r, 1).value
            try: gr = int(str(gv).strip().translate(str.maketrans("۰۱۲۳۴۵۶۷۸۹", "0123456789")))
            except (TypeError, ValueError): continue
            keys[gr] = [_opt(ks.cell(r, 1 + q).value) for q in range(1, NQ + 1)]
    else:
        keys = {k: list(v) for k, v in DEFAULT_KEYS.items()}
    stat = []
    for r in range(26, 31):
        p, t = st.cell(r, 1).value, st.cell(r, 2).value
        if p is not None and t: stat.append((float(p), str(t)))
    stat.sort(reverse=True)
    cls = {}
    for r in range(34, 44):
        k, n = st.cell(r, 1).value, st.cell(r, 2).value
        if k: cls[str(k).strip()] = str(n or k)
    S.update(subs=subs, stat=stat, cls=cls, keys=keys, double_wrong=S_double_wrong, thr=thr)
    nm = wb["اسامی"]; names = {}
    for j in range(2, 40):
        k = nm.cell(1, j).value
        if k: names[str(k).strip()] = [nm.cell(r, j).value or "" for r in range(2, 202)]
    S["names"] = names
    return S

def fa(t):
    return str(t).translate(str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹"))

def pct(c, w, n, neg):
    if n <= 0: return 0.0
    return round(((3 * c - w) / (3 * n) if neg else c / n) * 100, 1)

def score(ans, key, subs, neg, double_wrong):
    """تنها جای محاسبه‌ی نمره؛ هم نتایج کلاس و هم کارنامه از همین استفاده می‌کنند.
    ans: ۰ = نزده، ۱ تا ۴ = گزینه، ‎-1 = دوگزینه‌ای. سؤال بی‌کلید حساب نمی‌شود.
    خروجی: ([درست، غلط، نزده، درصد] برای هر درس، [درست، غلط، نزده، درصد] کل)"""
    out = []; tc = tw = te = tn = 0
    for (_, a, b) in subs:
        c = w = e = n = 0
        for q in range(a, b + 1):
            k = key[q - 1] if q - 1 < len(key) else None
            if not k: continue
            n += 1; v = ans[q - 1]
            if v == 0 or (v == -1 and not double_wrong): e += 1
            elif v == k: c += 1
            else: w += 1
        out.append([c, w, e, pct(c, w, n, neg)])
        tc += c; tw += w; te += e; tn += n
    return out, [tc, tw, te, pct(tc, tw, tn, neg)]

def double_note(double_wrong, neg):
    if not double_wrong: return "سؤال دوگزینه‌ای امتیاز ندارد و مثل نزده حساب می‌شود"
    return "سؤال دوگزینه‌ای غلط حساب می‌شود" + (" و نمره‌ی منفی دارد" if neg else "")

def status(p, stat):
    for lim, t in stat:
        if p >= lim: return t
    return stat[-1][1] if stat else ""

def rank(vals, v):
    return 1 + sum(1 for x in vals if x > v)

# ------------------------------------------------------------------ ساخت
def build(allres, folder="."):
    path = os.path.join(folder, MASTER)
    if not os.path.exists(path):
        create_master(path); print("فایل مادر ساخته شد:", MASTER)
    wb = openpyxl.load_workbook(path)
    upgrade(wb)
    S = read_settings(wb)
    global FONT; FONT = S["font"]
    st = wb["تنظیمات"]
    if not st.cell(14, 1).value:
        st.cell(14, 1, "فونت کارنامه").font = Font(name=FONT, size=12, bold=True)
        st.cell(14, 2, FONT).fill = GOLD
    subs = S["subs"]
    # محاسبه
    studs = []
    for res in allres:
        names = S["names"].get(res["cls"], [])
        n_names = sum(1 for x in names if str(x).strip())
        n_pages = len(res["records"])
        name_warn = ""
        if n_names and n_names != n_pages:
            name_warn = f"تعداد اسم‌ها ({n_names}) با تعداد برگه‌ها ({n_pages}) نمی‌خواند؛ اسم‌ها بررسی شود"
            print(f"هشدار کلاس {res['cls']}: {name_warn}.")
        for k, rec in enumerate(res["records"]):
            if rec["ans"] is None: continue
            warn = " / ".join(x for x in (rec["warn"], name_warn) if x)
            row = {"cls": res["cls"], "grade": res["grade"], "no": rec["page"],
                   "name": names[k] if k < len(names) else "", "warn": warn, "ans": rec["ans"], "marks": rec.get("marks"), "key": res["key"]}
            row["sub"], (row["tc"], row["tw"], row["te"], row["tot"]) = score(rec["ans"], res["key"], subs, S["neg"], S["double_wrong"])
            studs.append(row)
    if not studs:
        print("هیچ برگه‌ای خوانده نشد؛ کارنامه ساخته نشد."); return
    # میانگین و رتبه
    def grp(key):
        d = {}
        for s in studs: d.setdefault(s[key], []).append(s)
        return d
    bycls, bygr = grp("cls"), grp("grade")
    for s in studs:
        C_, G_ = bycls[s["cls"]], bygr[s["grade"]]
        s["avg_c"] = [round(sum(x["sub"][i][3] for x in C_) / len(C_), 1) for i in range(len(subs))]
        s["avg_g"] = [round(sum(x["sub"][i][3] for x in G_) / len(G_), 1) for i in range(len(subs))]
        s["rk_c"] = [rank([x["sub"][i][3] for x in C_], s["sub"][i][3]) for i in range(len(subs))]
        s["rk_g"] = [rank([x["sub"][i][3] for x in G_], s["sub"][i][3]) for i in range(len(subs))]
        s["tot_avg_c"] = round(sum(x["tot"] for x in C_) / len(C_), 1)
        s["tot_avg_g"] = round(sum(x["tot"] for x in G_) / len(G_), 1)
        s["tot_rk_c"] = rank([x["tot"] for x in C_], s["tot"]); s["tot_rk_g"] = rank([x["tot"] for x in G_], s["tot"])
        s["n_c"], s["n_g"] = len(C_), len(G_)

    # شیت داده‌ها
    for nmx in ("داده‌ها", "کارنامه", "نمودار-داده"):
        if nmx in wb.sheetnames: del wb[nmx]
    ds = wb.create_sheet("داده‌ها"); ds.sheet_view.rightToLeft = True
    hd = ["کلاس", "ردیف", "نام"]
    for n, _, _ in subs: hd += [n + " درست", n + " غلط", n + " نزده", n + " درصد", n + " رتبه کلاس"]
    hd += ["درصد کل", "رتبه کلاس", "رتبه پایه", "هشدار"]
    ds.append(hd)
    for s in studs:
        r = [S["cls"].get(s["cls"], s["cls"]), s["no"], s["name"]]
        for i, x in enumerate(s["sub"]): r += x + [s["rk_c"][i]]
        r += [s["tot"], s["tot_rk_c"], s["tot_rk_g"], s["warn"]]
        ds.append(r)
    for c in ds[1]: c.font = f(11, True); c.fill = HEAD; c.alignment = C

    # شیت کارنامه: A4 افقی، دو کارنامه‌ی A5 کنار هم
    from openpyxl.chart import BarChart, Reference
    from openpyxl.chart.label import DataLabelList
    ks = wb.create_sheet("کارنامه", 0); ks.sheet_view.rightToLeft = True; ks.sheet_view.showGridLines = False
    cd = wb.create_sheet("نمودار-داده"); cd.sheet_state = "hidden"
    W = [12.5] + [6.3] * 10                     # ۱۱ ستون هر کارنامه
    ks.column_dimensions["A"].width = 1
    for j, w in enumerate(W):
        ks.column_dimensions[L(2 + j)].width = w; ks.column_dimensions[L(15 + j)].width = w
    ks.column_dimensions["M"].width = 2.5; ks.column_dimensions["N"].width = 2.5
    # آرم کوچک‌شده
    small = None
    logo = os.path.join(folder, S["logo"]) if S["logo"] else ""
    if logo and os.path.exists(logo):
        try:
            from PIL import Image as PI
            im = PI.open(logo).convert("RGBA"); im.thumbnail((110, 110))
            small = os.path.join(folder, "_logo_small.png"); im.save(small)
        except Exception: small = None
    nsub = len(subs)
    # پاسخ‌برگ کوچک: هر درس در تکه‌های ۱۰ سؤالی (درس بیش از ۱۰ سؤال چند ردیف می‌گیرد)
    blocks = [(n, list(range(a, b + 1))[i:i + 10]) for (n, a, b) in subs for i in range(0, b - a + 1, 10)]
    tcols = ["درس", "درست", "غلط", "نزده", "درصد", "نمره\nاز ۲۰", "میانگین\nکلاس", "میانگین\nپایه"]
    if S["rank_c"]: tcols.append("رتبه\nکلاس")
    if S["rank_g"]: tcols.append("رتبه\nپایه")
    tcols.append("وضعیت")
    stat_span = 11 - len(tcols) + 1           # ستون وضعیت بقیه را پر می‌کند
    OPTS = ["الف", "ب", "ج", "د"]
    # الگوهای مناسب چاپ سیاه‌وسفید
    HATCH = PatternFill("lightUp", fgColor="000000", bgColor="FFFFFF")    # گزینه‌ی زده‌شده
    GRN = PatternFill("darkGrid", fgColor="000000", bgColor="FFFFFF")
    RED = PatternFill("darkUp", fgColor="000000", bgColor="FFFFFF")       # غلط: هاشور مورب
    YEL = PatternFill("gray125", fgColor="000000", bgColor="FFFFFF")      # دو گزینه: نقطه‌چین
    KEYF = PatternFill()
    hair = Side(style="thin", color="000000"); HB = Border(left=hair, right=hair, top=hair, bottom=hair)

    def M(r, c1, c2, v, font, fill=None, al=C, border=False):
        if c2 > c1: ks.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
        c = ks.cell(r, c1, v); c.font = font; c.alignment = al
        if fill: c.fill = fill
        if border:
            for cc in range(c1, c2 + 1): ks.cell(r, cc).border = BOX; ks.cell(r, cc).fill = fill or PatternFill()

    def card(top, c0, s, idx):
        c1 = c0 + 10; r = top
        M(r, c0 + 1, c1 - 1, S["school"], f(14, True))
        if small:
            from openpyxl.drawing.image import Image as XI
            for cc in (c0, c1):
                im = XI(small); im.width = im.height = 44; ks.add_image(im, f"{L(cc)}{r}")
        M(r + 1, c0 + 1, c1 - 1, S["city"], f(9))
        M(r + 2, c0, c1, f"کارنامه‌ی {S['exam']} — {S['year']}" + (f" — {S['date']}" if S["date"] else ""), f(11, True, "1F3864"))
        nmf = "IFERROR(INDEX('اسامی'!$A:$Z," + str(s["no"]) + "+1,MATCH(\"" + str(s["cls"]) + "\",'اسامی'!$1:$1,0))&\"\",\"\")"
        clsn = S["cls"].get(s["cls"], s["cls"])
        M(r + 3, c0, c1, f'="نام: "&IF({nmf}="","........................",{nmf})&"    کلاس: {clsn}    ردیف: {fa(s["no"])}"', f(11, True), SUBH, R, True)
        hr = r + 4; col = c0
        for j, h in enumerate(tcols):
            span = stat_span if j == len(tcols) - 1 else 1
            M(hr, col, col + span - 1, h, f(8, True), HEAD, C, True); col += span
        rows = []
        for i in range(nsub):
            x = s["sub"][i]
            v = [subs[i][0], x[0], x[1], x[2], x[3], round(max(x[3], 0) / 5, 1), s["avg_c"][i], s["avg_g"][i]]
            if S["rank_c"]: v.append(fa(f"{s['rk_c'][i]} از {s['n_c']}"))
            if S["rank_g"]: v.append(fa(f"{s['rk_g'][i]} از {s['n_g']}"))
            v.append(status(x[3], S["stat"])); rows.append((v, None))
        v = ["کل آزمون", s["tc"], s["tw"], s["te"], s["tot"], round(max(s["tot"], 0) / 5, 1), s["tot_avg_c"], s["tot_avg_g"]]
        if S["rank_c"]: v.append(fa(f"{s['tot_rk_c']} از {s['n_c']}"))
        if S["rank_g"]: v.append(fa(f"{s['tot_rk_g']} از {s['n_g']}"))
        v.append(status(s["tot"], S["stat"])); rows.append((v, GOLD))
        for i, (v, fl) in enumerate(rows):
            rr = hr + 1 + i; col = c0
            for j, val in enumerate(v):
                span = stat_span if j == len(v) - 1 else 1
                M(rr, col, col + span - 1, val, f(9, j in (0, 4) or fl is not None), fl, C, True)
                cl = ks.cell(rr, col)
                if isinstance(val, (int, float)): cl.number_format = "[$-fa-IR]0" if float(val).is_integer() else "[$-fa-IR]0.0"
                col += span
        r = hr + 1 + len(rows)
        M(r, c0, c1, "درصدها با نمره‌ی منفی (سه غلط = یک درست)" if S["neg"] else "درصدها بدون نمره‌ی منفی", f(7, False, "666666"))
        # ---- پاسخ‌برگ کوچک
        r += 1
        M(r, c0, c1, "پاسخ‌برگ شما", f(9, True, "1F3864"))
        r += 1
        for (n, qs) in blocks:
            M(r, c0, c0, n, f(7, True), SUBH, C, True)
            for k, q in enumerate(qs):
                c = ks.cell(r, c0 + 1 + k, q); c.number_format = "[$-fa-IR]0"; c.font = f(7, True); c.alignment = C; c.fill = SUBH; c.border = HB
            for o in range(4):
                lab = ks.cell(r + 1 + o, c0, OPTS[o]); lab.font = f(7); lab.alignment = C; lab.border = HB
                for k, q in enumerate(qs):
                    a_ = s["ans"][q - 1]; key = s["key"][q - 1]
                    mk = (s["marks"][q - 1] if s.get("marks") else ([a_] if a_ and a_ > 0 else []))
                    c = ks.cell(r + 1 + o, c0 + 1 + k); c.border = HB; c.alignment = C; c.font = f(8, True)
                    if o + 1 in mk: c.fill = HATCH
                    if o + 1 == key: c.value = "✓"
                    elif o + 1 in mk: c.value = "✗"
            r += 5
        M(r, c0, c1, "هاشور: گزینه‌ای که شما زده‌اید     ✓: گزینه‌ی صحیح     ✗: پاسخ غلط شما     (" + double_note(S["double_wrong"], S["neg"]) + ")", f(7, False, "444444"))
        # ---- نمودار
        r += 1
        base = idx * (nsub + 1) + 1
        cd.cell(base, 1, "درس"); cd.cell(base, 2, "دانش‌آموز"); cd.cell(base, 3, "میانگین کلاس"); cd.cell(base, 4, "میانگین پایه")
        for i in range(nsub):
            cd.cell(base + 1 + i, 1, subs[i][0]); cd.cell(base + 1 + i, 2, s["sub"][i][3])
            cd.cell(base + 1 + i, 3, s["avg_c"][i]); cd.cell(base + 1 + i, 4, s["avg_g"][i])
        ch = BarChart(); ch.type = "col"; ch.grouping = "clustered"; ch.overlap = 0; ch.gapWidth = 60
        ch.add_data(Reference(cd, min_col=2, max_col=4, min_row=base, max_row=base + nsub), titles_from_data=True)
        ch.set_categories(Reference(cd, min_col=1, min_row=base + 1, max_row=base + nsub))
        lo = min([0] + [min(x[3], 0) for x in s["sub"]])
        ch.y_axis.scaling.min = -100 if lo < 0 else 0; ch.y_axis.scaling.max = 100; ch.y_axis.majorUnit = 25
        ch.y_axis.delete = False; ch.x_axis.delete = False
        ch.legend.position = "t"; ch.legend.overlay = False; ch.height = 4.6; ch.width = 13.6
        from openpyxl.drawing.fill import PatternFillProperties, ColorChoice
        for k_, sr in enumerate(ch.series):
            sr.graphicalProperties.line.solidFill = "000000"
            if k_ == 0: sr.graphicalProperties.solidFill = "595959"
            elif k_ == 1:
                sr.graphicalProperties.pattFill = PatternFillProperties(prst="wdUpDiag",
                    fgClr=ColorChoice(srgbClr="000000"), bgClr=ColorChoice(srgbClr="FFFFFF"))
            else: sr.graphicalProperties.solidFill = "FFFFFF"
            d = DataLabelList(); d.showVal = True; d.showSerName = False; d.showCatName = False
            d.showLegendKey = False; d.showPercent = False; d.position = "outEnd"; sr.dLbls = d
        from openpyxl.chart.text import RichText
        from openpyxl.drawing.text import Paragraph, ParagraphProperties, CharacterProperties, Font as DFont
        def tx(sz):
            cp = CharacterProperties(sz=sz, latin=DFont(typeface=FONT), cs=DFont(typeface=FONT))
            return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])
        for sr in ch.series:
            sr.dLbls.numFmt = "[$-fa-IR]0"; sr.dLbls.txPr = tx(800)
        ch.y_axis.number_format = "[$-fa-IR]0"; ch.y_axis.numFmt.sourceLinked = False if ch.y_axis.numFmt else None
        ch.y_axis.txPr = tx(800); ch.x_axis.txPr = tx(900); ch.legend.txPr = tx(800)
        ks.add_chart(ch, f"{L(c0)}{r}")
        r += CH_ROWS
        M(r, c0, c0 + 4, "مهر و امضای مدیر", f(9, True)); M(r, c1 - 4, c1, "امضای ولی", f(9, True))
        thick = Side(style="medium", color="000000")
        for rr in range(top, r + 1):
            for cc in (c0, c1):
                cl = ks.cell(rr, cc); b = cl.border
                cl.border = Border(left=thick if cc == c1 else b.left, right=thick if cc == c0 else b.right,
                                   top=thick if rr == top else b.top, bottom=thick if rr == r else b.bottom)
        for cc in range(c0, c1 + 1):
            for rr in (top, r):
                cl = ks.cell(rr, cc); b = cl.border
                cl.border = Border(left=b.left, right=b.right, top=thick if rr == top else b.top, bottom=thick if rr == r else b.bottom)
        return r + 1

    CH_ROWS = 9
    # ارتفاع ردیف‌ها
    def heights(top):
        hs = [30, 13, 17, 19, 26] + [16] * (nsub + 1) + [11, 15] + ([10] * 5) * len(blocks) +[11] + [15] * CH_ROWS + [22]
        for i, h in enumerate(hs): ks.row_dimensions[top + i].height = h
        return len(hs)
    top = 1
    for p in range(0, len(studs), 2):
        n = heights(top)
        card(top, 2, studs[p], p)
        if p + 1 < len(studs): card(top, 15, studs[p + 1], p + 1)
        ks.row_breaks.append(Break(id=top + n - 1))
        top += n
    ps = ks.page_setup; ps.paperSize = ks.PAPERSIZE_A4; ps.orientation = "landscape"
    ks.sheet_properties.pageSetUpPr.fitToPage = True; ps.fitToWidth = 1; ps.fitToHeight = 0
    ks.page_margins.left = ks.page_margins.right = 0.25; ks.page_margins.top = ks.page_margins.bottom = 0.25
    ks.page_margins.header = ks.page_margins.footer = 0
    ks.print_options.horizontalCentered = True; ks.print_options.verticalCentered = True
    ks.print_area = f"A1:Y{top - 1}"
    try:
        wb.active = wb.sheetnames.index("کارنامه")
        wb.save(path); print(f"کارنامه‌ی {len(studs)} دانش‌آموز در «{MASTER}» ساخته شد.")
    except PermissionError:
        print(f"«{MASTER}» باز است. آن را ببندید و دوباره اجرا کنید.")
