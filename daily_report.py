"""منطق «التقرير اليومي»: تعبئة أعمدة شيت data في تقارير الأداء. بدون Streamlit عشان نقدر نختبره."""
from __future__ import annotations

import io
import re
import zipfile
from datetime import date, datetime
from xml.sax.saxutils import escape

import numpy as np
import openpyxl
import pandas as pd

from processing import norm_key

# ---------------------------------------------------------------- ثوابت
FB_PROGRESS = "under progress"
FB_PAID = "Paid"
FB_PFP = "Processing fee paid"
FB_PARTIAL = "Partial payment"
FB_PTP = "PTP"
FB_BP = "Broken Promise"

NOTE_BY_FB = {FB_PAID: "تم السداد", FB_PFP: "سدد مبلغ المعالجة", FB_PARTIAL: "سدد جزء"}

# الأعمدة اللي بتتفضّى وتتملى في شيت data (بالاسم، من غير حساسية لحالة الحروف)
TARGET_COLS = [
    "feedback", "New_DPD", "New_overdue", "تحديث فئة العميل - التمويل",
    "تاريخ تحديث التقرير الشامل - التمويل", "حالة المعالجة - التمويل", "Last Note", "promise date",
]

# عمود «حالة الوصول» (موجود في القوالب الجديدة بس): تم الوصول لو الـ feedback الأصلي من الحالات دي، وغير كده «لم يتم الوصول»
OPTIONAL_COLS = ["حالة الوصول"]
REACHED, NOT_REACHED = "تم الوصول", "لم يتم الوصول"
DEFAULT_REACHED = [
    "PTP", "Broken Promise", "Other", "Refused to pay", "Tanfeeth restrictions", "Blocked Account Fraud",
    "Rescheduled loan", "Paid", "Partial payment", "Processing fee paid",
]

# ترجمة Sub State العربي لتصنيفات الـ feedback الإنجليزي (مستنتجة من تقاريرك القديمة، وتتعدّل من الواجهة)
DEFAULT_SUBSTATE_MAP = {
    "لا يجيب": "No answer", "لا يرد": "No answer", "لايرد مع التكرار": "No answer",
    "الجوال مغلق": "Number Out of Service", "مغلق مع التكرار": "Number Out of Service",
    "مفصول": "Number Out of Service", "مفصول من الخدمة": "Number Out of Service",
    "الرقم غير صحيح": "Wrong number", "الرقم المحدث غير صحيح": "Wrong number",
    "بيانات غير صحيحة": "Wrong number", "الرقم لا يخص العميل": "Wrong number",
    "رافض السداد": "Refused to pay", "*رافض السداد": "Refused to pay",
    "مماطل": "Refused to pay", "*مماطل": "Refused to pay",
    "ذهب ولم يعد": "Final exit",
    "واعد بالسداد": "PTP", "وعد بسداد كامل المتأخرات": "PTP", "وعد بسداد قسط": "PTP",
    "وعد بسداد كامل المديونية": "PTP", "وعد بسداد جزء من المتأخرات": "PTP", "وعد بسداد مبلغ المعالجة": "PTP",
    "سدد كامل المديونية": "Paid", "Paid-Buyout": "Paid",
    "وعد بسداد تسوية": "PTP", "Rescheduled loan": "Other",
    "جدولة": "Other", "جدولة مقفلة": "Other", "جاري البحث": "Other",
}


def clean_text(v):
    """يشيل الحروف الخفية (زي ⁠) والمسافات من أول وآخر النص."""
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return None
    s = str(v).replace("\u2060", "").replace("\u200f", "").replace("\u200e", "").strip()
    return s or None


# الأعمدة الخمسة اللي بتيجي من المحفظة الكاملة (الاسم القانوني: الأسماء المقبولة بالترتيب، من غير حساسية لحالة الحروف)
PORTFOLIO_UPDATE_COLS = {
    "New_DPD": ["New_DPD", "x_New_DPD"],
    "New_overdue": ["New_overdue", "x_New_overdue"],
    "تحديث فئة العميل - التمويل": ["تحديث فئة العميل - التمويل"],
    "تاريخ تحديث التقرير الشامل - التمويل": ["تاريخ تحديث التقرير الشامل - التمويل"],
    "حالة المعالجة - التمويل": ["حالة المعالجة - التمويل"],
}


# ---------------------------------------------------------------- القراءة
def _to_date(v):
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return pd.NaT
    try:
        return pd.Timestamp(v).normalize()
    except Exception:
        return pd.NaT


def read_report_data(report_bytes: bytes) -> pd.DataFrame:
    """شيت data من التقرير + رقم الصف الأصلي في العمود _row."""
    wb = openpyxl.load_workbook(io.BytesIO(report_bytes), read_only=True, data_only=True)
    if "data" not in wb.sheetnames:
        raise ValueError("الملف مفيهوش شيت اسمه data")
    rows = list(wb["data"].iter_rows(values_only=True))
    wb.close()
    headers = [h for h in rows[0]]
    df = pd.DataFrame(rows[1:], columns=headers)
    df["_row"] = np.arange(2, 2 + len(df))
    df = df[df["Opportunity"].notna()].reset_index(drop=True)
    df["_key"] = df["Opportunity"].map(norm_key)
    return df


def read_portfolio(b: bytes) -> pd.DataFrame:
    df = pd.read_excel(io.BytesIO(b))
    df = df[df["Opportunity"].notna()].copy()
    df["_key"] = df["Opportunity"].map(norm_key)
    for c in ["Expected Closing", "Follow up Due Date"]:
        df[c] = df[c].map(_to_date)
    lower = {str(c).strip().lower(): c for c in df.columns}
    missing = []
    for canon, options in PORTFOLIO_UPDATE_COLS.items():
        found = next((lower[o.lower()] for o in options if o.lower() in lower), None)
        if found is None:
            missing.append(canon)
        elif found != canon:
            df[canon] = df[found]
    if missing:
        raise ValueError("المحفظة الكاملة ناقصها الأعمدة دي: " + " ، ".join(missing))
    return df.drop_duplicates("_key", keep="last").set_index("_key")


def read_followup_last_note(b: bytes) -> pd.Series:
    """آخر ملاحظة لكل Claim بعد الترتيب بـ Created on."""
    df = pd.read_excel(io.BytesIO(b))
    df["_key"] = df["Claim"].map(norm_key)
    df["Notes"] = df["Notes"].map(clean_text)
    df = df[df["_key"].notna() & df["Notes"].notna()].copy()
    df["Created on"] = pd.to_datetime(df["Created on"], errors="coerce")
    df = df.sort_values("Created on", kind="stable")
    return df.groupby("_key")["Notes"].last()


def read_followup_claims(b: bytes) -> set:
    """كل الحسابات اللي ليها أي نشاط في الملف (Claim)، حتى لو من غير ملاحظة."""
    df = pd.read_excel(io.BytesIO(b), usecols=["Claim"])
    return set(df["Claim"].map(norm_key).dropna())


# ---------------------------------------------------------------- الحساب
def unmapped_substates(portfolios: pd.DataFrame, mapping: dict) -> list[str]:
    """Sub State اللي مش إنجليزي معروف ومش في الـ mapping — عشان نعرضها للمراجعة."""
    known_en = {"No answer", "PTP", "Other", "Paid", "Partial payment", "Number Out of Service", "Wrong number",
                "Refused to pay", "Busy", "Broken Promise", "Tanfeeth restrictions", "Final exit", "left message",
                "Exit-Re-entry", "Processing fee paid", FB_PROGRESS}
    vals = {clean_text(v) for v in portfolios["Sub State"].dropna().unique()}
    return sorted(v for v in vals if v and v not in mapping and v not in known_en)


def all_feedback_states(P: pd.DataFrame, mapping: dict) -> list[str]:
    """كل حالات الـ feedback الممكنة (بعد الترجمة) عشان تتعرض في اختيار «تم الوصول»."""
    vals = {mapping.get(clean_text(v), clean_text(v)) for v in P["Sub State"].dropna().unique() if clean_text(v)}
    vals |= {FB_PAID, FB_PFP, FB_PARTIAL, FB_PTP, FB_BP, FB_PROGRESS} | set(DEFAULT_REACHED)
    return sorted(v for v in vals if v)


def build_new_columns(data: pd.DataFrame, P: pd.DataFrame, notes: pd.Series, mapping: dict, today: date, reached_states=None, activity_keys=None):
    """يرجّع (DataFrame بالأعمدة الثمانية بنفس ترتيب data, إحصائيات)."""
    today_ts = pd.Timestamp(today).normalize()
    k = data["_key"]
    out = pd.DataFrame(index=data.index)
    in_p = k.isin(P.index)

    # --- 1) الأعمدة الخمسة من المحفظة الكاملة عن طريق Opportunity
    def from_p(col):
        v = P[col].reindex(k.values)
        v.index = data.index
        return v

    new_dpd = pd.to_numeric(from_p("New_DPD"), errors="coerce")
    new_od = pd.to_numeric(from_p("New_overdue"), errors="coerce")
    bucket = from_p("تحديث فئة العميل - التمويل").map(clean_text).astype("object")
    status = from_p("حالة المعالجة - التمويل").map(clean_text).astype("object")
    upd_date = from_p("تاريخ تحديث التقرير الشامل - التمويل").map(_to_date)

    # --- 2) feedback من Sub State عن طريق Opportunity
    in_p = k.isin(P.index)
    sub = P["Sub State"].reindex(k.values).map(clean_text)
    sub.index = data.index
    fb = sub.map(lambda v: mapping.get(v, v) if v else None)
    fb[~in_p | fb.isna()] = FB_PROGRESS

    # --- 3) حالة المعالجة: معالج / مسدد أقل من القسط
    done = status == "معالج"
    partial = status == "مسدد اقل من قيمة القسط"
    processed = done | partial

    # حساب مالوش أي نشاط في ملف النشاط ومفيهوش معالجة ولا مسدد أقل = under progress حتى لو له feedback
    act = set(notes.index) if activity_keys is None else set(activity_keys)
    has_activity = k.isin(act)
    forced = ~has_activity & ~processed & (fb != FB_PROGRESS)
    fb[~has_activity & ~processed] = FB_PROGRESS

    # بعد كده نظبط الـ feedback حسب المعالجة
    fb[done & (bucket == "Current")] = FB_PAID
    fb[done & (bucket != "Current")] = FB_PFP
    fb[partial] = FB_PARTIAL

    # --- 4) Last Note + تعبئة النوت الناقصة للحالات اللي اتغيرت
    last_note = k.map(notes)
    last_note.index = data.index
    need_note = last_note.isna() & fb.isin(NOTE_BY_FB.keys())
    last_note[need_note] = fb[need_note].map(NOTE_BY_FB)

    # --- 5) promise date لـ PTP / Broken Promise بس + إعادة التصنيف حسب التاريخ
    promise = pd.Series(pd.NaT, index=data.index, dtype="datetime64[ns]")
    exp = P["Expected Closing"].reindex(k.values)
    fud = P["Follow up Due Date"].reindex(k.values)
    exp.index = fud.index = data.index
    cand = exp.where(exp.notna(), fud)
    is_pr = fb.isin([FB_PTP, FB_BP])
    has = is_pr & cand.notna()
    promise[has] = cand[has]
    fb[has & (cand < today_ts)] = FB_BP
    fb[has & (cand >= today_ts)] = FB_PTP

    # --- حالة الوصول: على الـ feedback النهائي (بعد النشاط والمعالجة وتصنيف PTP / Broken Promise)
    reached_set = set(DEFAULT_REACHED if reached_states is None else reached_states)
    reach = pd.Series(np.where(fb.isin(reached_set), REACHED, NOT_REACHED), index=data.index)

    out["feedback"] = fb
    out["New_DPD"] = new_dpd
    out["New_overdue"] = new_od
    out["تحديث فئة العميل - التمويل"] = bucket
    out["تاريخ تحديث التقرير الشامل - التمويل"] = upd_date
    out["حالة المعالجة - التمويل"] = status
    out["Last Note"] = last_note
    out["promise date"] = promise
    out["حالة الوصول"] = reach

    stats = {
        "rows": len(data),
        "not_in_portfolio": int((~in_p).sum()),
        "no_update_data": int((in_p & (new_dpd.isna() | status.isna())).sum()),
        "pr_without_date": int((is_pr & cand.isna()).sum()),
        "notes_filled": int(need_note.sum()),
        "no_note_left": int(last_note.isna().sum()),
        "reached": int((reach == REACHED).sum()),
        "forced_progress": int(forced.sum()),
    }
    return out, stats


# ---------------------------------------------------------------- الكتابة
_ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def col_to_idx(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n


def idx_to_col(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def excel_serial(ts) -> float:
    return (pd.Timestamp(ts) - pd.Timestamp("1899-12-30")).days


def _cell_xml(ref: str, style: str | None, value, kind: str) -> str:
    s_attr = f' s="{style}"' if style else ""
    if value is None or (isinstance(value, float) and np.isnan(value)) or value is pd.NaT:
        return f'<c r="{ref}"{s_attr}/>'
    if kind == "num":
        f = float(value)
        txt = str(int(f)) if f.is_integer() else repr(f)
        return f'<c r="{ref}"{s_attr}><v>{txt}</v></c>'
    if kind == "date":
        return f'<c r="{ref}"{s_attr}><v>{excel_serial(value)}</v></c>'
    text = escape(_ILLEGAL.sub("", str(value)))
    return f'<c r="{ref}"{s_attr} t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>'


_CELL_RE = re.compile(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>.*?</c>)', re.S)
_ROW_RE = re.compile(r'(<row r="(\d+)"[^>]*>)(.*?)(</row>)', re.S)


def _sheet_path(z: zipfile.ZipFile, sheet_name: str) -> str:
    wb = z.read("xl/workbook.xml").decode("utf8")
    rid = re.search(r'<sheet name="%s"[^>]*r:id="([^"]+)"' % re.escape(sheet_name), wb).group(1)
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf8")
    m = re.search(r'<Relationship [^>]*Id="%s"[^>]*>' % re.escape(rid), rels).group(0)
    target = re.search(r'Target="([^"]+)"', m).group(1)
    return target.lstrip("/") if target.startswith("/") else "xl/" + target


def patch_report(report_bytes: bytes, data: pd.DataFrame, new: pd.DataFrame, report_date_text: str = "", update_dashboard: bool = True):
    """يكتب الأعمدة الجديدة في شيت data جوه ملف التقرير مباشرة (XML) من غير ما يلمس البيفوت/الشارتس/السلايسر."""
    zin = zipfile.ZipFile(io.BytesIO(report_bytes))
    path = _sheet_path(zin, "data")
    xml = zin.read(path).decode("utf8")

    # أماكن الأعمدة من الهيدر
    wbk = openpyxl.load_workbook(io.BytesIO(report_bytes), read_only=True)
    header = [c for c in next(wbk["data"].iter_rows(min_row=1, max_row=1, values_only=True))]
    wbk.close()
    col_of = {}
    for i, h in enumerate(header, start=1):
        if h is not None:
            col_of[str(h).strip().lower()] = i
    targets = []
    for name in TARGET_COLS + [c for c in OPTIONAL_COLS if c.lower() in col_of and c in new.columns]:
        idx = col_of.get(name.lower())
        if idx is None:
            raise ValueError(f"العمود '{name}' مش موجود في شيت data")
        kind = {"New_DPD": "num", "New_overdue": "num", "promise date": "date"}.get(name, "str")
        targets.append((name, idx, kind))

    row_pos = {int(r): i for i, r in zip(data.index, data["_row"])}

    # ستايل التاريخ لعمود promise date: الأكثر استخداماً في العمود، وإلا أول ستايل تنسيقه تاريخ في styles.xml
    date_style = None
    promise_idx = next(i for n, i, _ in targets if n == "promise date")
    from collections import Counter
    cnt = Counter()
    for cm in _CELL_RE.finditer(xml):
        if col_to_idx(cm.group(1)) == promise_idx and cm.group(2) != "1":
            sm = re.search(r'\ss="(\d+)"', cm.group(3))
            if sm:
                cnt[sm.group(1)] += 1
    if cnt:
        date_style = cnt.most_common(1)[0][0]
    else:
        st = zin.read("xl/styles.xml").decode("utf8")
        xfs = re.search(r"<cellXfs[^>]*>(.*?)</cellXfs>", st, re.S).group(1)
        for i, xf in enumerate(re.findall(r"<xf [^>]*?(?:/>|>.*?</xf>)", xfs, re.S)):
            if re.search(r'numFmtId="(14|15|16|17)"', xf):
                date_style = str(i)
                break

    def patch_row(m):
        open_tag, rnum, body, close = m.group(1), int(m.group(2)), m.group(3), m.group(4)
        if rnum not in row_pos:
            return m.group(0)
        pos = row_pos[rnum]
        cells = {}
        for cm in _CELL_RE.finditer(body):
            cells[col_to_idx(cm.group(1))] = (cm.group(0), cm.group(3))
        for name, idx, kind in targets:
            old = cells.get(idx)
            style = None
            if old:
                sm = re.search(r'\ss="(\d+)"', old[1])
                style = sm.group(1) if sm else None
            if kind == "date" and style is None:
                style = date_style
            val = new.at[pos, name]
            if name == "تاريخ تحديث التقرير الشامل - التمويل":
                val = None if pd.isna(val) else pd.Timestamp(val).strftime("%Y-%m-%d")
                kind_use = "str"
            else:
                kind_use = kind
            cells[idx] = (_cell_xml(f"{idx_to_col(idx)}{rnum}", style, val, kind_use), "")
        new_body = "".join(cells[i][0] for i in sorted(cells))
        return open_tag + new_body + close

    start = xml.index("<sheetData>")
    end = xml.index("</sheetData>")
    patched = xml[:start] + _ROW_RE.sub(patch_row, xml[start:end]) + xml[end:]

    # ---- الداشبورد: نعيد بناء القوائم المتغيرة ونعدّل مراجع الشارتس
    warnings, dash_info = [], None
    replaced = {}
    if update_dashboard:
        try:
            from dashboard_patch import build_frame, patch_dashboard
            dpath = _sheet_path(zin, "dashboard")
            charts = {n: zin.read(n).decode("utf8") for n in zin.namelist() if re.match(r"xl/charts/chart\d+\.xml$", n)}
            charts = {n: x for n, x in charts.items() if "dashboard!" in x}
            dxml, new_charts, warnings, dash_info = patch_dashboard(zin.read(dpath).decode("utf8"), charts, build_frame(data, new))
            replaced[dpath] = dxml.encode("utf8")
            for n, x in new_charts.items():
                replaced[n] = x.encode("utf8")
        except Exception as e:  # لو الشكل مختلف نسيب الداشبورد زي ما هي
            warnings = [f"الداشبورد ما اتعدلتش (القوائم فيها محتاجة تحديث يدوي): {e}"]
            replaced = {}

    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if replaced and item.filename == "xl/calcChain.xml":
                continue  # بيتعمل من جديد تلقائياً في Excel
            raw = zin.read(item.filename)
            if item.filename in replaced:
                raw = replaced[item.filename]
            elif replaced and item.filename in ("[Content_Types].xml", "xl/_rels/workbook.xml.rels"):
                t = raw.decode("utf8")
                t = re.sub(r'<Override [^>]*calcChain[^>]*/>', "", t)
                t = re.sub(r'<Relationship [^>]*calcChain[^>]*/>', "", t)
                raw = t.encode("utf8")
            elif item.filename == path:
                raw = patched.encode("utf8")
            elif item.filename == "xl/workbook.xml":
                t = raw.decode("utf8")
                t = re.sub(r"<calcPr ([^>]*?)/>", lambda m: m.group(0) if "fullCalcOnLoad" in m.group(1) else f'<calcPr {m.group(1)} fullCalcOnLoad="1"/>', t)
                raw = t.encode("utf8")
            elif item.filename.startswith("xl/pivotCache/pivotCacheDefinition"):
                t = raw.decode("utf8")
                if 'type="worksheet"' in t and "refreshOnLoad" not in t:
                    t = t.replace("<pivotCacheDefinition ", '<pivotCacheDefinition refreshOnLoad="1" ', 1)
                raw = t.encode("utf8")
            zout.writestr(item, raw)
    return out.getvalue(), warnings, dash_info


def data_only_xlsx(data: pd.DataFrame, new: pd.DataFrame) -> bytes:
    """نسخة احتياطية: شيت data لوحده بالأعمدة الجديدة (للنسخ واللصق)."""
    df = data.drop(columns=[c for c in data.columns if str(c).startswith("_")]).copy()
    lower = {str(c).lower(): c for c in df.columns}
    for name in TARGET_COLS + [c for c in OPTIONAL_COLS if c.lower() in lower and c in new.columns]:
        df[lower[name.lower()]] = new[name].values
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl", datetime_format="yyyy-mm-dd", date_format="yyyy-mm-dd") as w:
        df.to_excel(w, sheet_name="data", index=False)
    return buf.getvalue()
