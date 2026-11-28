<div dir="rtl">

# دليل تشغيل إضافة جيميناي في Excel 365 (خطوة بخطوة)

## الخطوة 1: الحصول على مفتاح Gemini API (مجاني)
1. افتح موقع [Google AI Studio](https://aistudio.google.com/apikey).
2. سجل دخول بحسابك في Google.
3. اضغط **Create API Key** وانسخ المفتاح (يبدأ بـ `AIza...`).

---

## الخطوة 2: رفع ملفات الإضافة مجاناً على GitHub Pages (3 دقائق)
1. افتح [github.com](https://github.com) وأنشئ مستودعاً جديداً (New Repository) باسم: `excel-gemini-addin` واجعله **Public**.
2. ارفع جميع ملفات هذا المجلد إليه (`index.html`, `functions.js`, `functions.json`, `manifest.xml`, ومجلد `assets`).
3. من داخل المستودع اذهب إلى **Settings** ← **Pages**.
4. تحت **Branch** اختر `main` و `/ (root)` ثم اضغط **Save**.
5. بعد دقيقة واحدة سيظهر رابطك المجاني مثل:
   `https://YOUR-GITHUB-USERNAME.github.io/excel-gemini-addin/`

---

## الخطوة 3: تحديث اسم المستخدم في `manifest.xml`
1. افتح ملف `manifest.xml` الموجود على جهازك.
2. استبدل كلمة `YOUR-GITHUB-USERNAME` باسم حسابك على GitHub (في جميع الأماكن داخل الملف) واحفظه.

---

## الخطوة 4: تركيب الإضافة داخل Excel 365 (مرة واحدة فقط)
1. أنشئ مجلداً على جهازك (مثلاً `C:\ExcelAddins`) وضع فيه ملف `manifest.xml` المعدّل.
2. اضغط بالزر الأيمن على مجلد `C:\ExcelAddins` ← **Properties** ← **Sharing** ← **Share** ← شاركه مع حسابك وانسخ مسار الشبكة (مثل `\\DESKTOP-XXXX\ExcelAddins`).
3. افتح **Excel 365** ← **File** ← **Options** ← **Trust Center** ← **Trust Center Settings** ← **Trusted Add-in Catalogs**.
4. الصق مسار الشبكة في خانة **Catalog Url** ← اضغط **Add catalog** ← فعّل مربع **Show in Menu** ← اضغط **OK** ثم أعد تشغيل إكسل.
5. في إكسل اذهب إلى **Home** ← **Add-ins** ← **More Add-ins** ← تبويب **SHARED FOLDER** ← اختر **مساعد جيميناي (Gemini AI)** ← اضغط **Add**!

---

## الدوال المتاحة داخل خلايا إكسل
- `=GEMINI.ASK("لخص هذا النص في 5 كلمات", A2)`
- `=GEMINI.TRANSLATE(A2, "English")`
- `=GEMINI.EXTRACT(A2, "رقم الهاتف")`
- `=GEMINI.CLEAN(A2)`
- `=GEMINI.CLASSIFY(A2, "صيدلية، مذخر، عيادة")`

</div>
