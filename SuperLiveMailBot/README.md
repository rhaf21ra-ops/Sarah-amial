# SuperLive Mail Bot (Telegram)

بوت تيليجرام بديل لتطبيق SuperLive Mail (إدارة حسابات Outlook + فحص رسائل SuperLive).

هذا البوت ينفّذ وظائف تطبيق الأندرويد الأساسية عبر تيليجرام:
- إضافة حساب Outlook عبر Microsoft Device Code
- استيراد حسابات من ملف TXT (يدعم: `email` أو `email|password|refresh_token|client_id` أو صيغة `----`)
- عرض الحسابات / حذف حساب / اختبار التفويض
- جلب آخر رسالة لحساب
- فحص رسالة SuperLive لحساب واحد (بحث عن رسائل من `noreply@superlivellc.com`)
- **فحص جميع الحسابات** بالتتابع (حساباً بحساب) مع:
  - نسبة التقدم
  - حالة الفحص الحالية
  - إيقاف الفحص واستكماله
  - تمييز النتيجة (موجود / غير موجود / خطأ)
  - عرض عناوين البريد التي وُجدت فيها رسالة SuperLive
- بعد اكتمال فحص الملف/الحسابات يتم إرسال **3 ملفات TXT بنفس صيغة الملف الأصلية**:
  - `superlive_found.txt` (الحسابات التي وُجدت فيها رسالة SuperLive)
  - `superlive_not_found.txt` (الحسابات التي لم يُعثر فيها على رسالة SuperLive)
  - `superlive_errors.txt` (الحسابات التي حدث لها خطأ أثناء الفحص)

> ملاحظة: ميزة "الملء التلقائي OTP عبر Accessibility" الموجودة في تطبيق الأندرويد لا يمكن تنفيذها داخل تيليجرام، لأن Accessibility ميزة خاصة بنظام أندرويد.

## المتطلبات

- Python 3.10+
- توكن بوت تيليجرام من BotFather

## التشغيل

1. ثبّت المتطلبات:

```bash
pip install -r requirements.txt
```

2. أنشئ ملف `.env` (أو استخدم متغيرات البيئة):

```bash
cp .env.example .env
```

ثم عدّل القيم:
- `BOT_TOKEN` = توكن البوت
- `ALLOWED_IDS` = رقم Telegram user ID الخاص بك (مهم للأمان)
- `OUTLOOK_CLIENT_ID` (اختياري)

3. شغّل البوت:

```bash
python bot.py
```

## الأوامر

- `/start` — القائمة الرئيسية
- `/add email@example.com` — إضافة حساب Outlook
- `/import` — استيراد حسابات من ملف TXT (ثم أرسل الملف)
- `/accounts` — عرض الحسابات
- `/checkall` — فحص جميع الحسابات بحثاً عن رسائل SuperLive
- `/stop` — إيقاف الفحص
- `/resume` — استكمال الفحص
- `/status` — حالة الفحص
- `/setclient <CLIENT_ID>` — تغيير Client ID
- `/cancel` — إلغاء

## ملاحظات أمنية

- لا تشارك `BOT_TOKEN` أو ملفات TXT أو refresh tokens.
- البوت يحفظ البيانات محلياً في مجلد `data/` (SQLite + كاش توكنات).
- يفضّل تشغيله على جهاز/سيرفر خاص بك وتقييده بـ `ALLOWED_IDS`.
