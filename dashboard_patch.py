"""يعيد بناء الأجزاء المتغيرة في شيت dashboard (قوائم المحصّلين / الـ feedback / البوكيتس / جدول الانتقال)
حسب القيم الموجودة فعلاً في الداتا، ويعدّل مراجع الشارتس. بالتالي أي قيمة جديدة أو اختفت = الداشبورد تتظبط لوحدها."""
from __future__ import annotations

import re
from xml.sax.saxutils import escape

import pandas as pd

STATUSES = ["غير معالج", "مسدد اقل من قيمة القسط", "معالج"]
BUCKET_ORDER = ["Current", "1-29 DPD", "30-59 DPD", "60-89 DPD", "90-119 DPD", "120-149 DPD", "150-179 DPD", "180+ DPD"]
BUCKET_ALIASES = {"أكبر من 179": "180+ DPD"}  # نفس الشريحة بتتكتب بالاسمين
BASE_BUCKETS = BUCKET_ORDER[:7]


def _bucket_rank(b):
    b = BUCKET_ALIASES.get(b, b)
    return BUCKET_ORDER.index(b) if b in BUCKET_ORDER else 100


def _col_idx(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def _style(xml: str, ref: str):
    m = re.search(r'<c r="%s"([^>]*?)(?:/>|>)' % ref, xml)
    if not m:
        return None
    s = re.search(r'\ss="(\d+)"', m.group(1))
    return s.group(1) if s else None


class _Rows:
    def __init__(self):
        self.rows = {}  # r -> {col_idx: xml}
        self.hidden = set()

    def put(self, ref_col, r, xml):
        self.rows.setdefault(r, {})[_col_idx(ref_col)] = xml

    def text(self, col, r, value, style=None):
        s = f' s="{style}"' if style else ""
        self.put(col, r, f'<c r="{col}{r}"{s} t="inlineStr"><is><t xml:space="preserve">{escape(str(value))}</t></is></c>')

    def formula(self, col, r, f, style=None):
        s = f' s="{style}"' if style else ""
        self.put(col, r, f'<c r="{col}{r}"{s}><f>{escape(f)}</f></c>')

    def blank(self, col, r, style):
        self.put(col, r, f'<c r="{col}{r}" s="{style}"/>')

    def xml(self, hidden: bool):
        out = []
        for r in sorted(self.rows):
            attrs = ' ht="15" hidden="1" customHeight="1" outlineLevel="1"' if hidden else ""
            cells = "".join(self.rows[r][c] for c in sorted(self.rows[r]))
            out.append(f'<row r="{r}"{attrs}>{cells}</row>')
        return "".join(out)


def build_frame(data: pd.DataFrame, new: pd.DataFrame) -> pd.DataFrame:
    """الأعمدة اللي الداشبورد بتقرأها من data (حروف الأعمدة C/O/Q/J/H/K)."""
    lower = {str(c).strip().lower(): c for c in data.columns}
    g = lambda n: data[lower[n.lower()]]
    return pd.DataFrame({
        "before": g("dpd_bucket - شريحة التأخر عن السداد-التمويل").values,
        "after": new["تحديث فئة العميل - التمويل"].values,
        "status": new["حالة المعالجة - التمويل"].values,
        "collector": g("Salesperson").values,
        "amount": pd.to_numeric(g("Amount"), errors="coerce").values,
        "feedback": new["feedback"].values,
    })


def patch_dashboard(sheet_xml: str, charts: dict[str, str], frame: pd.DataFrame):
    """يرجّع (sheet_xml جديد, charts جديدة, تحذيرات)."""
    warns = []
    cm_ = re.search(r'<c r="C(\d+)"[^>]*><f>IF\(OR\(\$K\$3=', sheet_xml)
    if not cm_:
        raise ValueError("مش لاقي خلية معيار المحصّل (C71/C76)")
    S = int(cm_.group(1)) - 71          # القالب الجديد (فيه KPIs الوصول) أزاح كل شيء 5 صفوف
    S0 = S
    TRANS_FIRST = 55 + S
    CRIT = f"$C${71 + S}"
    m = re.search(r"data!\$Q\$2:\$Q\$(\d+)", sheet_xml)
    if not m or "<sheetData>" not in sheet_xml:
        raise ValueError("شكل الداشبورد مش مطابق للمتوقع")
    N = max(int(m.group(1)), len(frame) + 1)
    rng = lambda c: f"data!${c}$2:${c}${N}"

    # ---------- القيم الحالية من الداتا
    collectors = list(frame["collector"].dropna().astype(str).value_counts().sort_index(kind="stable").sort_values(ascending=False, kind="stable").index)
    feedbacks = list(frame["feedback"].dropna().astype(str).value_counts().sort_index(kind="stable").sort_values(ascending=False, kind="stable").index)
    present = set(frame["before"].dropna().astype(str)) | set(frame["after"].dropna().astype(str))
    top = [b for b in present if _bucket_rank(b) == 7]
    buckets = BASE_BUCKETS + sorted(top) + sorted(b for b in present if _bucket_rank(b) == 100)
    extra_status = set(frame["status"].dropna().astype(str)) - set(STATUSES)
    if extra_status:
        warns.append("في حالات معالجة جديدة مش في الداشبورد: " + "، ".join(sorted(extra_status)))
    pairs_df = frame.dropna(subset=["before", "after"]).groupby(["before", "after"]).size().reset_index(name="n")
    pairs_df["rb"] = pairs_df["before"].map(_bucket_rank)
    pairs_df["ra"] = pairs_df["after"].map(_bucket_rank)
    pairs = [(r.before, r.after) for r in pairs_df.sort_values(["rb", "ra", "before", "after"]).itertuples()]

    # ---------- الستايلات من القالب نفسه
    st = {
        "hdr": _style(sheet_xml, f"B{99+S}"), "cnt": _style(sheet_xml, f"C{100+S0}"), "amt": _style(sheet_xml, f"D{105+S0}"),
        "pct": _style(sheet_xml, f"E{105+S}"), "t_lbl": _style(sheet_xml, f"B{55+S}"), "t_num": _style(sheet_xml, f"D{55+S}"),
    }
    tm = re.search(r"<f>SUM\(D%d:D(\d+)\)</f>" % TRANS_FIRST, sheet_xml)
    if not tm:
        raise ValueError("مش لاقي صف إجمالي جدول الانتقال")
    old_total = int(tm.group(1)) + 1
    st["tot_b"], st["tot_c"], st["tot_n"] = _style(sheet_xml, f"B{old_total}"), _style(sheet_xml, f"C{old_total}"), _style(sheet_xml, f"D{old_total}")

    # ---------- التخطيط (أرقام الصفوف)
    nc, nf, nb, npairs = len(collectors), len(feedbacks), len(buckets), len(pairs)
    all_rows = {int(x) for x in re.findall(r'<row r="(\d+)"', sheet_xml)}
    foot = sorted(r for r in all_rows if old_total < r < 70 + S0)      # شريط الملاحظة تحت الجدول (لو موجود)
    limit = (foot[0] if foot else 70 + S0) - 1                         # آخر صف يقدر الإجمالي يوصله
    extra = max(0, TRANS_FIRST + npairs - limit)                       # لو الانتقالات زادت ننزّل اللي تحتها
    S = S0 + extra
    L0 = 73 + S
    CRIT = f"$C${71 + S}"
    list_last = L0 + nc  # الكل + المحصّلين
    s0 = list_last + 2          # هيدر الحالات
    s1, stot = s0 + 1, s0 + 1 + len(STATUSES)
    b0 = stot + 2
    b1, btot = b0 + 1, b0 + 1 + nb
    bchk, bratio = btot + 1, btot + 2
    f0 = bratio + 2
    f1 = f0 + 1
    c0 = f1 + nf + 1
    c1 = c0 + 1
    t_total = TRANS_FIRST + npairs

    hid = _Rows()
    # قائمة المحصّلين
    hid.text("B", L0 - 1, "قائمة المحصّلين (للقائمة المنسدلة)")
    hid.text("B", L0, "الكل")
    for i, c in enumerate(collectors):
        hid.text("B", L0 + 1 + i, c)
    # الحالات
    for col, t in zip("BCDE", ["حالة المعالجة", "عدد الحسابات", "المبلغ", "%"]):
        hid.text(col, s0, t, st["hdr"])
    for i, s in enumerate(STATUSES):
        r = s1 + i
        hid.text("B", r, s)
        hid.formula("C", r, f"COUNTIFS({rng('Q')},B{r},{rng('J')},{CRIT})", st["cnt"])
        hid.formula("D", r, f"SUMIFS({rng('H')},{rng('Q')},B{r},{rng('J')},{CRIT})", None)
        hid.formula("E", r, f"IF(SUM($C${s1}:$C${stot-1})=0,0,C{r}/SUM($C${s1}:$C${stot-1}))", st["pct"])
    hid.text("B", stot, "الإجمالي")
    hid.formula("C", stot, f"SUM(C{s1}:C{stot-1})")
    hid.formula("D", stot, f"SUM(D{s1}:D{stot-1})")
    # البوكيتس
    for col, t in zip("BCDEFG", ["البوكيت", "عدد الحسابات (بعد)", "المبلغ (بعد)", "% من العدد (بعد)", "% من المبلغ (بعد)", "عدد الحسابات (قبل)"]):
        hid.text(col, b0, t, st["hdr"])
    for i, b in enumerate(buckets):
        r = b1 + i
        hid.text("B", r, b)
        hid.formula("C", r, f"COUNTIFS({rng('O')},B{r},{rng('J')},{CRIT})", st["cnt"])
        hid.formula("D", r, f"SUMIFS({rng('H')},{rng('O')},B{r},{rng('J')},{CRIT})", st["amt"])
        hid.formula("E", r, f"IF($C${btot}=0,0,C{r}/$C${btot})", st["pct"])
        hid.formula("F", r, f"IF($D${btot}=0,0,D{r}/$D${btot})", st["pct"])
        hid.formula("G", r, f"COUNTIFS({rng('C')},B{r},{rng('J')},{CRIT})", st["cnt"])
    hid.text("B", btot, "الإجمالي")
    for col in "CDEFG":
        hid.formula(col, btot, f"SUM({col}{b1}:{col}{btot-1})", st["pct"] if col in "EF" else None)
    hid.text("B", bchk, "مطابقة مع إجمالي الداتا")
    hid.formula("C", bchk, f"C{btot}-COUNTIFS({rng('J')},{CRIT})")
    hid.formula("D", bchk, f"ROUND(D{btot}-SUMIFS({rng('H')},{rng('J')},{CRIT}),2)")
    hid.formula("G", bchk, f"G{btot}-COUNTIFS({rng('J')},{CRIT})")
    hid.text("H", bchk, "جدول الانتقال:")
    hid.formula("I", bchk, f"G{t_total}-COUNTIFS({rng('J')},{CRIT})")
    hid.text("B", bratio, "نسبة المعالج (للكاس)")
    hid.formula("C", bratio, f"IF(C{stot}=0,0,C{s1+2}/C{stot})", st["pct"])
    hid.formula("D", bratio, f"1-C{bratio}", st["pct"])
    # الـ feedback
    hid.text("B", f0, "Feedback", st["hdr"])
    hid.text("C", f0, "عدد الحسابات", st["hdr"])
    for i, fb in enumerate(feedbacks):
        r = f1 + i
        hid.text("B", r, fb)
        hid.formula("C", r, f"COUNTIFS({rng('K')},B{r},{rng('J')},{CRIT})", st["cnt"])
    # المحصّلين (جدول الشارت)
    hid.text("B", c0, "المحصّل", st["hdr"])
    for col, s in zip("CDE", STATUSES):
        hid.text(col, c0, s, st["hdr"])
    for i, c in enumerate(collectors):
        r = c1 + i
        hid.text("B", r, c)
        for col in "CDE":
            hid.formula(col, r, f"COUNTIFS({rng('J')},$B{r},{rng('Q')},{col}${c0})")
    last_row = max(hid.rows)

    # ---------- جدول الانتقال (الظاهر)
    vis = _Rows()
    for i, (b, a) in enumerate(pairs):
        r = TRANS_FIRST + i
        vis.text("B", r, b, st["t_lbl"])
        vis.text("C", r, a, st["t_lbl"])
        for col, status in zip("DEF", STATUSES):
            vis.formula(col, r, f'COUNTIFS({rng("C")},$B{r},{rng("O")},$C{r},{rng("Q")},"{status}",{rng("J")},{CRIT})', st["t_num"])
        vis.formula("G", r, f"SUM(D{r}:F{r})", st["t_num"])
        vis.formula("H", r, f"SUMIFS({rng('H')},{rng('C')},$B{r},{rng('O')},$C{r},{rng('J')},{CRIT})", st["t_num"])
    vis.text("B", t_total, "الإجمالي", st["tot_b"])
    vis.blank("C", t_total, st["tot_c"]) if st["tot_c"] else None
    for col in "DEFGH":
        vis.formula(col, t_total, f"SUM({col}{TRANS_FIRST}:{col}{t_total-1})" if npairs else "0", st["tot_n"])

    # ---------- نركّب الشيت
    head, rest = sheet_xml.split("<sheetData>", 1)
    body, tail = rest.split("</sheetData>", 1)
    kept = []
    for rm in re.finditer(r'<row r="(\d+)"[^>]*?(?:/>|>.*?</row>)', body, re.S):
        r = int(rm.group(1))
        if r < TRANS_FIRST or r in foot or r in (70 + S0, 71 + S0):
            kept.append((r, rm.group(0)))
    # KPI: نعدّل مراجع الصفوف 8 و10
    newmap = {str(100 + S0): s1, str(101 + S0): s1 + 1, str(102 + S0): s1 + 2, str(103 + S0): stot, str(114 + S0): bratio}

    def fix_kpi(rowxml):
        def one(fm):
            return re.sub(r"\$([CD])\$(%s)\b" % "|".join(newmap), lambda x: f"${x.group(1)}${newmap[x.group(2)]}", fm.group(0))
        return re.sub(r"<f>.*?</f>", one, rowxml, flags=re.S)

    kept = [(r, fix_kpi(x) if r in (8, 10) else x) for r, x in kept]
    # نشيل أي قيمة محسوبة قديمة عشان كل البرامج تحسب من جديد
    def strip_cached(x):
        x = re.sub(r"(<c [^>]*?)\st=\"(?:str|e|b)\"([^>]*>)(<f[^>]*>.*?</f>)<v>.*?</v>", r"\1\2\3", x, flags=re.S)
        return re.sub(r"(<f[^>]*>.*?</f>)<v>.*?</v>", r"\1", x, flags=re.S)
    kept = [(r, strip_cached(x)) for r, x in kept]
    def renum(x, old, new):
        x = re.sub(r'<row r="%d"' % old, '<row r="%d"' % new, x)
        return re.sub(r'(<c r="[A-Z]+)%d"' % old, lambda m: f'{m.group(1)}{new}"', x)

    old_crit, new_crit = 71 + S0, 71 + S
    first_part = "".join(
        (x.replace(f"$C${old_crit}", f"$C${new_crit}") if extra else x) for r, x in kept if r < TRANS_FIRST)
    last_part = "".join(renum(x, r, r + extra) for r, x in kept if r in foot)
    hidden_keep = "".join(renum(x, r, r + extra) for r, x in kept if r in (70 + S0, 71 + S0))
    vis_xml = vis.xml(False)
    if not foot:   # مفيش شريط تحت الجدول: آخر صف ظاهر (الإجمالي) هو اللي بيشيل علامة الطي
        vis_xml = vis_xml.replace(f'<row r="{t_total}">', f'<row r="{t_total}" collapsed="1">')
    new_body = first_part + vis_xml + last_part + hidden_keep + hid.xml(True)

    out = head + "<sheetData>" + new_body + "</sheetData>" + tail
    if extra and foot:
        def shift_merge(mm):
            a, r1, b, r2 = mm.group(1), int(mm.group(2)), mm.group(3), int(mm.group(4))
            return f'<mergeCell ref="{a}{r1 + extra}:{b}{r2 + extra}"/>' if r1 in foot else mm.group(0)
        out = re.sub(r'<mergeCell ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/>', shift_merge, out)
    out = re.sub(r'<dimension ref="[^"]*"/>', f'<dimension ref="A1:N{last_row}"/>', out)
    out = re.sub(r"<formula1>\$B\$\d+:\$B\$\d+</formula1>", f"<formula1>$B${L0}:$B${list_last}</formula1>", out)

    # ---------- الشارتس
    layout = {
        f"B{100+S0}": (s1, s1 + len(STATUSES) - 1, "B"), f"C{100+S0}": (s1, s1 + len(STATUSES) - 1, "C"),
        f"B{105+S0}": (b1, btot - 1, "B"), f"C{105+S0}": (b1, btot - 1, "C"), f"D{105+S0}": (b1, btot - 1, "D"), f"G{105+S0}": (b1, btot - 1, "G"),
        f"B{129+S0}": (c1, c1 + nc - 1, "B"), f"C{129+S0}": (c1, c1 + nc - 1, "C"), f"D{129+S0}": (c1, c1 + nc - 1, "D"), f"E{129+S0}": (c1, c1 + nc - 1, "E"),
        f"G{116+S0}": (f1, f1 + nf - 1, "B"), f"H{116+S0}": (f1, f1 + nf - 1, "C"),
    }
    single = {f"C{128+S0}": f"C{c0}", f"D{128+S0}": f"D{c0}", f"E{128+S0}": f"E{c0}", f"C{114+S0}": f"C{bratio}", f"D{114+S0}": f"D{bratio}"}

    def fix_chart(x):
        def one(cm):
            c1_, r1, c2_, r2 = cm.group(1), cm.group(2), cm.group(3), cm.group(4)
            key = f"{c1_}{r1}"
            if c2_ is None:
                if key in single:
                    ref = single[key]
                    return f"<c:f>dashboard!${ref[0]}${ref[1:]}</c:f>"
                return cm.group(0)
            if key in layout:
                a, b, col = layout[key]
                return f"<c:f>dashboard!${col}${a}:${col}${b}</c:f>"
            return cm.group(0)
        x = re.sub(r"<c:f>dashboard!\$([A-Z]+)\$(\d+)(?::\$([A-Z]+)\$(\d+))?</c:f>", one, x)
        x = re.sub(r"<c:(?:str|num)Cache>.*?</c:(?:str|num)Cache>", "", x, flags=re.S)
        return x

    new_charts = {k: fix_chart(v) for k, v in charts.items()}
    info = {"collectors": nc, "feedback": nf, "buckets": nb, "transitions": npairs, "added_buckets": [b for b in buckets if b not in BASE_BUCKETS]}
    return out, new_charts, warns, info
