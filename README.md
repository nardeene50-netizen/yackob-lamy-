# ENG / Yacoub Lamy — نظام المقايسات والتسعير

نظام ويب (Flask) بيوزر وباسورد: ترفع ملفات المشروع (Excel / Word / PDF)، يقراها ويربطها ببعض ويطلعلك الأخطاء، يجيب أسعار اليوم عن طريق Gemini + بحث جوجل، يضيف الربح والضريبة ويحفظ كل مشروع في «المشاريع السابقة».

## التشغيل على جهازك
```bash
python -m venv venv
venv\Scripts\activate        # ويندوز   (لينكس/ماك: source venv/bin/activate)
pip install -r requirements.txt
copy .env.example .env       # (لينكس/ماك: cp)  ثم عدّل القيم داخل .env
python app.py
```
افتح http://localhost:5000

مفتاح Gemini من: https://aistudio.google.com/apikey

## الرفع على GitHub
```bash
git init
git add .
git commit -m "first version"
git branch -M main
git remote add origin https://github.com/USERNAME/REPO.git
git push -u origin main
```
> ملف `.env` متضاف في `.gitignore` — **ماترفعوش أبداً** عشان مفتاح Gemini والباسورد.
> **GitHub Pages مابيشغلش Python**؛ GitHub هنا مكان تخزين الكود فقط.

## النشر أونلاين (مثال Render)
1. New → Web Service → اربطه بالـ repo.
2. Build: `pip install -r requirements.txt` — Start: `gunicorn app:app --timeout 300 --workers 1 --threads 4`
3. Environment: أضف نفس متغيرات `.env` (ADMIN_USER, ADMIN_PASSWORD, GEMINI_API_KEY ...).
4. أضف Disk (مثلاً mount على `/var/data`) وخلي `DATA_DIR=/var/data` عشان الملفات والمشاريع ماتضيعش.
5. فعّل `SESSION_COOKIE_SECURE=1`.

## ملاحظات مهمة
- أسعار اليوم نتيجة بحث وذكاء اصطناعي: **راجعها وعدّلها** قبل ما تعتمد عليها (الخانات قابلة للتعديل).
- الفحص الحسابي (كمية × سعر = إجمالي) بيتعمل بالكود نفسه، والباقي (تناقض الملفات والرسومات) بيعتمد على Gemini.
- Excel المدعوم: xlsx / xlsm (لو عندك xls قديم احفظه xlsx).
- الرسومات: بتتقرا من ملفات PDF فقط (Gemini بيقرا الصفحات كصور). DWG مش مدعوم.
