"""قراءة ملفات Excel / Word / PDF + فحص الأخطاء + تسعير البنود بأسعار اليوم عبر Gemini."""
import os, re, json, datetime
from openpyxl import load_workbook
from docx import Document
from google import genai
from google.genai import types

MODEL = os.environ.get("GEMINI_MODEL", "gemini-2.5-flash")
COUNTRY = os.environ.get("COUNTRY", "مصر")
CURRENCY = os.environ.get("CURRENCY", "جنيه مصري")


def _client():
    key = os.environ.get("GEMINI_API_KEY")
    if not key:
        raise RuntimeError("GEMINI_API_KEY غير مضاف في ملف .env")
    return genai.Client(api_key=key)


def to_num(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("٫", ".").replace("٬", "")
    s = s.translate(str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789"))
    try:
        return float(s)
    except ValueError:
        return None


def parse_json(text):
    text = (text or "").strip()
    text = re.sub(r"^```(?:json)?|```$", "", text, flags=re.M).strip()
    a, b = text.find("{"), text.rfind("}")
    if a == -1 or b == -1:
        raise ValueError("رد Gemini مش JSON صالح")
    return json.loads(text[a:b + 1])


# ---------- قراءة الملفات ----------
def excel_to_text(path, max_rows=500):
    wb = load_workbook(path, data_only=True)
    out = []
    for ws in wb.worksheets:
        out.append(f"## Sheet: {ws.title}")
        for i, row in enumerate(ws.iter_rows(values_only=True), 1):
            if i > max_rows:
                out.append("...(تم الاختصار)")
                break
            cells = ["" if c is None else str(c) for c in row]
            if any(cells):
                out.append(f"R{i}: " + " | ".join(cells))
    return "\n".join(out)


def docx_to_text(path):
    d = Document(path)
    out = [p.text for p in d.paragraphs if p.text.strip()]
    for ti, t in enumerate(d.tables, 1):
        out.append(f"## Table {ti}")
        for r in t.rows:
            out.append(" | ".join(c.text.strip() for c in r.cells))
    return "\n".join(out)


# ---------- فحص حسابي محلي للإكسيل (كمية × سعر = إجمالي) ----------
TOTAL_K = ("الاجمالي", "الإجمالي", "إجمالي", "اجمالي", "total", "amount", "القيمة")
PRICE_K = ("السعر", "سعر", "الفئة", "فئة", "rate", "price")
QTY_K = ("الكمية", "كمية", "qty", "quantity")


def _find(header, keys, exclude=()):
    for i, h in enumerate(header):
        s = str(h or "").strip().lower()
        if i not in exclude and s and any(k in s for k in keys):
            return i
    return None


def excel_checks(path, name):
    issues = []
    wb = load_workbook(path, data_only=True)
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        for r_i, row in enumerate(rows, 1):
            for c in row:
                if isinstance(c, str) and c.strip() in ("#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#N/A"):
                    issues.append({"severity": "high", "file": name, "location": f"{ws.title} / سطر {r_i}",
                                   "problem": f"خطأ في معادلة ({c})", "suggestion": "راجع المعادلة في الخلية"})
        header_idx = None
        for r_i, row in enumerate(rows[:40]):
            t = _find(row, TOTAL_K)
            if t is None:
                continue
            p = _find(row, PRICE_K, exclude=(t,))
            q = _find(row, QTY_K, exclude=(t,))
            if p is not None and q is not None:
                header_idx, cols = r_i, (q, p, t)
                break
        if header_idx is None:
            continue
        q, p, t = cols
        for r_i in range(header_idx + 1, len(rows)):
            row = rows[r_i]
            qv, pv, tv = (to_num(row[x]) if x < len(row) else None for x in (q, p, t))
            if None in (qv, pv, tv):
                continue
            expected = qv * pv
            if abs(expected - tv) > max(1.0, abs(tv) * 0.005):
                issues.append({"severity": "high", "file": name,
                               "location": f"{ws.title} / سطر {r_i + 1}",
                               "problem": f"الإجمالي {tv:,.2f} لا يساوي الكمية × السعر = {expected:,.2f}",
                               "suggestion": "صحح الإجمالي أو الكمية أو السعر"})
    return issues


# ---------- التحليل ----------
ANALYZE_PROMPT = """أنت مهندس مقايسات ومراجع كميات في شركة مقاولات. أمامك ملفات مشروع (Excel / Word / PDF ورسومات).
المطلوب:
1) استخرج كل بنود الأعمال (المقايسة) في قائمة موحدة: الوصف، الوحدة، الكمية، وسعر الوحدة إن وُجد في الملفات.
2) اربط الملفات ببعض: قارن الكميات والمواصفات بين المقايسة والمواصفات والرسومات (مثلاً: كمية خرسانة في الإكسيل مقابل الرسم، بند مذكور في ملف ومفقود في آخر، اختلاف وحدات، اختلاف مواصفات مثل رتبة الخرسانة أو قطر الحديد).
3) اكتشف أي أخطاء: بنود مكررة، وحدات غلط، كميات مشكوك فيها، بنود ناقصة، تناقضات بين الملفات، أخطاء حسابية.
اكتب كل شيء بالعربية. لا تخترع بيانات؛ لو غير متأكد اكتب ذلك في المشكلة.
رد بـ JSON فقط بهذا الشكل بالضبط:
{"summary":"ملخص قصير للمشروع",
 "items":[{"code":"","description":"","unit":"","quantity":0,"file_price":null}],
 "issues":[{"severity":"high|medium|low","file":"اسم الملف","location":"الشيت/الصفحة/البند","problem":"","suggestion":""}]}"""


def analyze(files):
    contents, local = [ANALYZE_PROMPT], []
    for name, path in files:
        ext = name.rsplit(".", 1)[-1].lower()
        if ext in ("xlsx", "xlsm"):
            contents.append(f"\n### ملف Excel: {name}\n{excel_to_text(path)}")
            local += excel_checks(path, name)
        elif ext == "docx":
            contents.append(f"\n### ملف Word: {name}\n{docx_to_text(path)}")
        elif ext == "pdf":
            contents.append(f"\n### ملف PDF (مرفق): {name}")
            with open(path, "rb") as f:
                contents.append(types.Part.from_bytes(data=f.read(), mime_type="application/pdf"))
    resp = _client().models.generate_content(
        model=MODEL, contents=contents,
        config=types.GenerateContentConfig(response_mime_type="application/json", temperature=0.1))
    result = parse_json(resp.text)
    result["issues"] = local + (result.get("issues") or [])
    return result


# ---------- التسعير بأسعار اليوم ----------
def price_items(items, chunk=20):
    today = datetime.date.today().strftime("%Y-%m-%d")
    materials = {}
    for s in range(0, len(items), chunk):
        part = [{"i": s + k, "description": it["description"], "unit": it.get("unit"), "quantity": it.get("quantity")}
                for k, it in enumerate(items[s:s + chunk])]
        prompt = f"""اليوم {today}. ابحث في الإنترنت عن أسعار السوق الحالية في {COUNTRY} بالعملة ({CURRENCY}).
لكل بند من بنود المقاولات التالية حدد سعر الوحدة الحالي (توريد وتنفيذ شامل الخامات والعمالة ما لم يذكر غير ذلك)،
واذكر في note أساس التسعير بإيجاز (مثلاً: سعر طن الأسمنت اليوم كذا، طن الحديد كذا).
وأضف في materials أسعار الخامات الرئيسية المستخدمة اليوم (أسمنت/طن، حديد تسليح/طن، رمل/م3، زلط/م3، طوب... إلخ) مع المصدر.
لا تخترع أرقاماً؛ لو لم تجد سعراً موثوقاً ضع unit_price = null واشرح في note.
البنود: {json.dumps(part, ensure_ascii=False)}
رد بـ JSON فقط:
{{"items":[{{"i":0,"unit_price":0,"note":""}}],"materials":[{{"name":"","unit":"","price":0,"source":""}}]}}"""
        resp = _client().models.generate_content(
            model=MODEL, contents=prompt,
            config=types.GenerateContentConfig(tools=[types.Tool(google_search=types.GoogleSearch())], temperature=0.1))
        data = parse_json(resp.text)
        for r in data.get("items", []):
            i = r.get("i")
            if isinstance(i, int) and 0 <= i < len(items):
                items[i]["unit_price"] = to_num(r.get("unit_price"))
                items[i]["note"] = r.get("note", "")
        for m in data.get("materials", []):
            if m.get("name"):
                materials[m["name"]] = m
    return items, list(materials.values())
