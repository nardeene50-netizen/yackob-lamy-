ENG / Yacoub Lamy — نظام المقايسات والتسعير
تطبيق Flask لإدارة مشروعات المقاولات ورفع ملفات Excel وWord وPDF وتحليل البنود والملاحظات بمساعدة Gemini، ثم اقتراح أسعار ومساعدة المستخدم في حساب الربح والضريبة.
> **تنبيه:** نتائج الذكاء الاصطناعي والأسعار تقديرية وليست مستندًا تعاقديًا أو عرض سعر ملزمًا. راجع الكميات والمواصفات والأسعار والمصادر مع مهندس وموردين قبل الاعتماد.
التشغيل محليًا
```bash
python -m venv .venv
# Windows:
.venv\Scripts\activate
# macOS/Linux:
source .venv/bin/activate

pip install -r requirements.txt
```
انسخ `.env.example` إلى `.env` وضع:
`ADMIN_USER`
`ADMIN_PASSWORD` (12 حرفًا على الأقل)
`SECRET_KEY` عشوائيًا طويلًا (32 حرفًا على الأقل)
`GEMINI_API_KEY`
احصل على مفتاح Gemini من https://aistudio.google.com/apikey ثم شغّل:
```bash
python app.py
```
افتح http://127.0.0.1:5000
الرفع إلى GitHub
```bash
git init
git add .
git commit -m "Update construction estimation app"
git branch -M main
git remote add origin https://github.com/USERNAME/REPO.git
git push -u origin main
```
لا ترفع ملف `.env` أو مجلد `data/` أو أي مفاتيح سرية. ملف `.gitignore` يستثنيها.
GitHub Pages لا يشغّل تطبيقات Python/Flask؛ GitHub يحفظ الكود فقط.
النشر على Render
أنشئ Web Service واربط مستودع GitHub.
Build Command: `pip install -r requirements.txt`
Start Command: `gunicorn app:app --timeout 300 --workers 1 --threads 4`
أضف متغيرات البيئة المذكورة أعلاه في إعدادات Render.
أضف Persistent Disk واربطه مثلًا على `/var/data`، واضبط `DATA_DIR=/var/data`.
اضبط `SESSION_COOKIE_SECURE=1` عند استخدام HTTPS.
الصيغ المدعومة
Excel: `.xlsx` و`.xlsm`
Word: `.docx`
PDF: `.pdf`
ملفات Excel القديمة `.xls` وملفات AutoCAD `.dwg` غير مدعومة.
ملاحظات
فحص Excel الحسابي آلي ومبدئي؛ قد تختلف النتائج بسبب الخصومات أو الضرائب أو التقريب أو المعادلات المركبة.
قراءة Excel تعتمد على القيم المحفوظة في الملف؛ افتح الملف في Excel وأعد حسابه وحفظه إذا ظهرت نتائج معادلات فارغة.
تحليل الرسومات من PDF يعتمد على قدرة نموذج Gemini وحجم الملف.
الحماية من CSRF مفعّلة. استخدم HTTPS في النشر الفعلي.
تسجيل الدخول الحالي لحساب إداري واحد، وليس نظام صلاحيات متعدد المستخدمين.
