# برنامج الأرشفة الإلكترونية
الشركة العامة للفحص والتأهيل الهندسي

برنامج Google Apps Script لأرشفة الكتب الرسمية والأوامر الإدارية والمذكرات الداخلية وإضبارات العقود وأخرى،
مع القراءة الذكية (Gemini) والسحب من السكانر.

## الملفات
- `Code.gs` — الجزء الخلفي (Google Apps Script)
- `Index.html` — واجهة البرنامج
- `appsscript.json` — إعدادات المشروع
- `scanner/` — برنامج ربط السكانر بالحاسبة (Python)
- `js/Code.js` — نسخة JavaScript من Code.gs
- `js/Index.js` — كود JavaScript الموجود داخل Index.html

## النشر
1. انسخي الملفات الثلاثة إلى مشروع Apps Script.
2. Deploy ← Manage deployments ← ✏️ ← New version ← Deploy.
