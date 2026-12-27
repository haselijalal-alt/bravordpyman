# اصلاح نمایش فرم تبلیغاتی — مرحله اول

این پوشه شامل اصلاحیه زمان‌بندی فرم تبلیغاتی فایل BIMCalCULOTOR-REV03.xlsm است.

## فایل‌ها
- `modStartupAd.bas`: ماژول زمان‌بندی بسته‌شدن فرم تبلیغاتی.
- `ThisWorkbook.cls`: مرجع کد رویدادهای ThisWorkbook؛ آن را به‌عنوان ماژول عادی Import نکنید.

## نصب امن
1. از فایل اصلی یک نسخه آزمایشی جداگانه تهیه کنید.
2. در Excel کلیدهای Alt+F11 را بزنید.
3. از File > Import File، فایل modStartupAd.bas را وارد کنید.
4. در Project Explorer روی ThisWorkbook دوبار کلیک کنید.
5. کد موجود ThisWorkbook را با کد فایل ThisWorkbook.cls جایگزین کنید. تابع UniChar و رویداد Workbook_SheetChange در این نسخه حفظ شده‌اند.
6. از Debug > Compile VBAProject استفاده کنید.
7. فایل آزمایشی را ذخیره، ببندید و دوباره باز کنید.

فرم UserForm6 به‌صورت Modeless نمایش داده می‌شود و با Application.OnTime پس از حدود پنج ثانیه بسته می‌شود؛ حلقه انتظار و DoEvents حذف شده است. این اصلاح هنوز باید در Excel دسکتاپ آزمایش شود. فایل اصلی مخزن عمداً دست‌نخورده باقی مانده است.
