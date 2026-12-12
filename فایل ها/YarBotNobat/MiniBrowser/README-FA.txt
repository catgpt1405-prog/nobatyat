Nobat Mini Browser — نسخه آزمایشی ۰.۱

این پروژه یک نمونه مستقل و بومی ویندوز برای نمایش محدود صفحات HTML است.
هیچ کنترل WebView، WebView2، Edge، Chrome، Firefox یا موتور مرورگر ثالثی در این پروژه استفاده نشده است.

امکانات فعلی
- رابط WinForms بومی ویندوز با نوار نشانی، بازگشت، جلو و بازخوانی.
- دریافت صفحات HTTP و HTTPS با HttpClient و اعتبارسنجی پیش‌فرض گواهی TLS ویندوز/.NET.
- نگهداری کوکی فقط در حافظه و تا زمان بسته‌شدن برنامه.
- نمایش متنی عنوان‌ها، بندها، فهرست‌ها و پیوندهای اصلی HTML با کنترل‌های بومی.
- محدودیت حجم هر پاسخ به ۵ مگابایت و مهلت درخواست ۲۵ ثانیه.
- عدم اجرای JavaScript یا محتوای فعال صفحه؛ HTML به کنترل‌های بومی تبدیل می‌شود.

محدودیت‌های مهم
این موتور مرورگر کامل نیست. CSS، JavaScript، DOM، تصویر، ویدئو، iframe، ورودی‌ها و ارسال فرم، ذخیره‌سازی وب، دانلود و CAPTCHA پشتیبانی نمی‌شوند.
به همین دلیل این نسخه برای فرم واقعی نوبت‌دهی یا هر سایتی که به JavaScript و فرم‌های پویا وابسته است مناسب نیست و نباید جایگزین مرورگر فعلی برنامه شود.

ساخت در Windows
در پوشه MiniBrowser اجرا کنید:
  dotnet publish NobatMiniBrowser.csproj -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -o publish

فایل خروجی:
  publish/NobatMiniBrowser.exe

این برنامه یک prototype برای توسعهٔ تدریجی renderer اختصاصی است، نه ادعای تحویل یک موتور وب کامل.
