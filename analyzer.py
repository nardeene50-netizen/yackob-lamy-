"""قراءة ملفات Excel / Word / PDF وفحصها وتسعير البنود عبر Gemini."""

import os
import re
import json
import math
import datetime

from openpyxl import load_workbook
from docx import Document
from google import genai
from google.genai import types

MODEL = os.environ.get(
    "GEMINI_MODEL",
    "gemini-2.5-flash"
)

COUNTRY = os.environ.get("COUNTRY", "مصر")
CURRENCY = os.environ.get("CURRENCY", "جنيه مصري")


def _client():
    key = os.environ.get("GEMINI_API_KEY")

    if not key:
        raise RuntimeError(
            "GEMINI_API_KEY غير مضاف في إعدادات البيئة"
        )

    return genai.Client(api_key=key)


def to_num(value):
    if value is None or value == "":
        return None

    if isinstance(value, (int, float)):
        number = float(value)
        return number if math.isfinite(number) else None

    text = (
        str(value)
        .strip()
        .replace(",", "")
        .replace("٫", ".")
        .replace("٬", "")
    )

    text = text.translate(
        str.maketrans(
            "٠١٢٣٤٥٦٧٨٩",
            "0123456789"
        )
    )

    try:
        number = float(text)

        return (
            number
            if math.isfinite(number)
            else None
        )

    except ValueError:
        return None


def parse_json(text):
    text = (text or "").strip()

    text = re.sub(
        r"^```(?:json)?\s*|\s*```$",
        "",
        text,
        flags=re.I
    ).strip()

    start = text.find("{")
    end = text.rfind("}")

    if start < 0 or end < start:
        raise ValueError(
            "رد Gemini ليس JSON صالحًا"
        )

    return json.loads(
        text[start:end + 1]
    )


def excel_to_text(path, max_rows=1000):
    workbook = load_workbook(
        path,
        data_only=True,
        read_only=True
    )

    output = []

    try:
        for sheet in workbook.worksheets:
            output.append(
                f"## Sheet: {sheet.title}"
            )

            for row_number, row in enumerate(
                sheet.iter_rows(values_only=True),
                1
            ):
                if row_number > max_rows:
                    output.append(
                        "...(تم اختصار بقية الصفوف)"
                    )
                    break

                cells = [
                    "" if cell is None else str(cell)
                    for cell in row
                ]

                if any(cells):
                    output.append(
                        f"R{row_number}: "
                        + " | ".join(cells)
                    )

    finally:
        workbook.close()

    return "\n".join(output)


def docx_to_text(path):
    document = Document(path)

    output = [
        paragraph.text
        for paragraph in document.paragraphs
        if paragraph.text.strip()
    ]

    for table_number, table in enumerate(
        document.tables,
        1
    ):
        output.append(
            f"## Table {table_number}"
        )

        for row in table.rows:
            output.append(
                " | ".join(
                    cell.text.strip()
                    for cell in row.cells
                )
            )

    return "\n".join(output)


TOTAL_K = (
    "الاجمالي",
    "الإجمالي",
    "إجمالي",
    "اجمالي",
    "total",
    "amount"
)

PRICE_K = (
    "سعر الوحدة",
    "سعر",
    "السعر",
    "unit price",
    "unit rate",
    "rate",
    "price"
)

QTY_K = (
    "الكمية",
    "كمية",
    "qty",
    "quantity"
)


def _find(header, keys, exclude=()):
    for index, value in enumerate(header):
        label = str(value or "").strip().lower()

        if (
            index not in exclude
            and label
            and any(key in label for key in keys)
        ):
            return index

    return None


def excel_checks(path, filename):
    issues = []

    values_book = load_workbook(
        path,
        data_only=True,
        read_only=True
    )

    formulas_book = load_workbook(
        path,
        data_only=False,
        read_only=True
    )

    try:
        for value_sheet, formula_sheet in zip(
            values_book.worksheets,
            formulas_book.worksheets
        ):
            rows = list(
                value_sheet.iter_rows(values_only=True)
            )

            formula_rows = list(
                formula_sheet.iter_rows(values_only=True)
            )

            for row_index, row in enumerate(rows):
                for col_index, cell in enumerate(row):
                    formula = (
                        formula_rows[row_index][col_index]
                        if (
                            row_index < len(formula_rows)
                            and col_index < len(formula_rows[row_index])
                        )
                        else None
                    )

                    if (
                        isinstance(cell, str)
                        and cell.strip() in (
                            "#REF!",
                            "#VALUE!",
                            "#DIV/0!",
                            "#NAME?",
                            "#N/A"
                        )
                    ):
                        issues.append({
                            "severity": "high",
                            "file": filename,
                            "location": (
                                f"{value_sheet.title} / "
                                f"سطر {row_index + 1}"
                            ),
                            "problem": (
                                f"خطأ Excel ظاهر: {cell}"
                            ),
                            "suggestion": (
                                "راجع المعادلة أو مرجع الخلية."
                            ),
                        })

                    elif (
                        isinstance(formula, str)
                        and formula.startswith("=")
                        and isinstance(cell, str)
                        and cell.startswith("#")
                    ):
                        issues.append({
                            "severity": "high",
                            "file": filename,
                            "location": (
                                f"{value_sheet.title} / "
                                f"سطر {row_index + 1}"
                            ),
                            "problem": (
                                f"نتيجة معادلة غير سليمة: {cell}"
                            ),
                            "suggestion": (
                                "افتح الملف في Excel وأعد حساب المعادلات."
                            ),
                        })

            header_index = None
            columns = None

            for row_index, row in enumerate(rows[:40]):
                total_col = _find(row, TOTAL_K)

                if total_col is None:
                    continue

                price_col = _find(
                    row,
                    PRICE_K,
                    exclude=(total_col,)
                )

                qty_col = _find(
                    row,
                    QTY_K,
                    exclude=(total_col,)
                )

                if (
                    price_col is not None
                    and qty_col is not None
                ):
                    header_index = row_index
                    columns = (
                        qty_col,
                        price_col,
                        total_col
                    )
                    break

            if header_index is None:
                continue

            qty_col, price_col, total_col = columns

            for row_index in range(
                header_index + 1,
                len(rows)
            ):
                row = rows[row_index]

                qty, price, total = (
                    to_num(row[col])
                    if col < len(row)
                    else None
                    for col in (
                        qty_col,
                        price_col,
                        total_col
                    )
                )

                if None in (qty, price, total):
                    continue

                expected = qty * price

                if abs(expected - total) > max(
                    1.0,
                    abs(total) * 0.005
                ):
                    issues.append({
                        "severity": "medium",
                        "file": filename,
                        "location": (
                            f"{value_sheet.title} / "
                            f"سطر {row_index + 1}"
                        ),
                        "problem": (
                            f"الإجمالي المسجل {total:,.2f} "
                            f"بينما الكمية × السعر = {expected:,.2f}"
                        ),
                        "suggestion": (
                            "راجع الصف؛ قد يكون هناك تقريب "
                            "أو خصم أو معادلة إضافية."
                        ),
                    })

    finally:
        values_book.close()
        formulas_book.close()

    return issues


ANALYZE_PROMPT = """
أنت مهندس مقايسات ومراجع كميات في شركة مقاولات.
حلل الملفات المرفقة:

1) استخرج بنود الأعمال في قائمة موحدة:
الكود والوصف والوحدة والكمية وسعر الوحدة الموجود بالملف فقط.

2) قارن المواصفات والكميات بين الملفات،
واذكر اختلاف الوحدات أو البنود الناقصة أو المتكررة.

3) اكتشف الأخطاء الحسابية والكميات المشكوك فيها والتناقضات.

اكتب بالعربية ولا تخترع بيانات.
عند عدم التأكد اذكر ذلك صراحة.

أعد JSON فقط:

{
  "summary": "ملخص",
  "items": [
    {
      "code": "",
      "description": "",
      "unit": "",
      "quantity": 0,
      "file_price": null
    }
  ],
  "issues": [
    {
      "severity": "high|medium|low",
      "file": "",
      "location": "",
      "problem": "",
      "suggestion": ""
    }
  ]
}
"""


def analyze(files):
    contents = [ANALYZE_PROMPT]
    local_issues = []

    for filename, path in files:
        extension = filename.rsplit(
            ".",
            1
        )[-1].lower()

        if extension in ("xlsx", "xlsm"):
            contents.append(
                f"\n### ملف Excel: {filename}\n"
                f"{excel_to_text(path)}"
            )

            local_issues.extend(
                excel_checks(path, filename)
            )

        elif extension == "docx":
            contents.append(
                f"\n### ملف Word: {filename}\n"
                f"{docx_to_text(path)}"
            )

        elif extension == "pdf":
            with open(path, "rb") as stream:
                contents.append(
                    f"\n### ملف PDF: {filename}"
                )

                contents.append(
                    types.Part.from_bytes(
                        data=stream.read(),
                        mime_type="application/pdf"
                    )
                )

        else:
            raise ValueError(
                f"امتداد غير مدعوم: {extension}"
            )

    response = _client().models.generate_content(
        model=MODEL,
        contents=contents,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            temperature=0.1
        ),
    )

    result = parse_json(response.text)

    if not isinstance(result, dict):
        raise ValueError(
            "صيغة نتيجة التحليل غير متوقعة"
        )

    result["items"] = (
        result.get("items")
        if isinstance(result.get("items"), list)
        else []
    )

    result["issues"] = local_issues + (
        result.get("issues")
        if isinstance(result.get("issues"), list)
        else []
    )

    return result


def price_items(items, chunk=15):
    today = datetime.date.today().strftime(
        "%Y-%m-%d"
    )

    materials = {}

    for start in range(0, len(items), chunk):
        part = [
            {
                "i": start + offset,
                "description": item.get(
                    "description",
                    ""
                ),
                "unit": item.get("unit", ""),
                "quantity": item.get("quantity"),
            }
            for offset, item in enumerate(
                items[start:start + chunk]
            )
        ]

        prompt = f"""
التاريخ {today}.
ابحث عن أسعار سوق تقريبية وحديثة في {COUNTRY}
بعملة {CURRENCY}.

لكل بند قدم سعر وحدة فقط إذا وجدت أساسًا مناسبًا،
ووضح في note هل السعر توريد أم توريد وتنفيذ
وما الافتراضات المهمة.

لا تعتبر السعر عرض سعر ملزمًا ولا تخترع مصدرًا.

إذا لم تجد سعرًا موثوقًا اجعل unit_price = null.

أعد JSON فقط:

{{
  "items": [
    {{
      "i": 0,
      "unit_price": null,
      "note": ""
    }}
  ],
  "materials": [
    {{
      "name": "",
      "unit": "",
      "price": null,
      "source": ""
    }}
  ]
}}

البنود:
{json.dumps(part, ensure_ascii=False)}
"""

        response = _client().models.generate_content(
            model=MODEL,
            contents=prompt,
            config=types.GenerateContentConfig(
                tools=[
                    types.Tool(
                        google_search=types.GoogleSearch()
                    )
                ],
                response_mime_type="application/json",
                temperature=0.1
            ),
        )

        data = parse_json(response.text)

        for result in data.get("items", []):
            index = result.get("i")

            if (
                isinstance(index, int)
                and 0 <= index < len(items)
            ):
                items[index]["unit_price"] = to_num(
                    result.get("unit_price")
                )

                items[index]["note"] = str(
                    result.get("note") or ""
                )

        for material in data.get("materials", []):
            if material.get("name"):
                materials[material["name"]] = material

    return items, list(materials.values())
