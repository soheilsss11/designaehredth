# قالب قابل‌ویرایش پروپوزال آرون — وضعیت و راهنما

این پروژه در حال ساخت صفحه‌به‌صفحه بر اساس `0208405-proposal dotone -aroun.pdf` است. **قالب خودکار کامل ۳۸صفحه‌ای هنوز آماده نیست.** سازندهٔ متنی فعلی صفحات ۱ تا ۲۶ را با ورودی ساختارمند می‌سازد؛ چهار محور فعلی را پوشش می‌دهد ولی بخش‌های بعدی را هنوز نمی‌سازد. برای سند جدید، نتیجه هنوز به تطبیق محتوایی و کنترل بصری نیاز دارد و نباید بدون بررسی نهایی تحویل شود.

## فونت و مجوز

در PDF مرجع، فونت تعبیه‌شده `YekanBakhVF` است. مقایسه متریک زیرمجموعه‌ها با فایل‌های اصلی نشان می‌دهد نسخه‌های استفاده‌شده شامل Regular، Bold، ExtraBold و ExtraBlack هستند؛ به‌طور نمونه متن عادی صفحات ۴ و ۷ تا ۹ حدود ۸٫۳pt، عنوان صفحه ۵ حدود ۲۵٫۴pt، عنوان فصل حدود ۲۸pt و شماره صفحه حدود ۹٫۶pt است. به علت محدودیت نام/وزن فونت در Word، تبدیل کنونی از خانوادهٔ نصب‌شدهٔ `Yekan Bakh` با وضعیت عادی/ضخیم استفاده می‌کند و تمام وزن‌های متغیر را دقیقاً بازتولید نمی‌کند. اندازه‌های خروجی نیز با توجه به حجم متن مشتری باید کنترل شوند.

فونت‌ها به درخواست کاربر در مسیر `font/` شاخه `main` قرار گرفته‌اند و این کد آنها را در Word جاسازی یا همراه ابزار کپی نمی‌کند. برای استفاده، خانوادهٔ Yekan Bakh باید در سیستم Word نصب و مجوز مورد نیاز استفاده و انتشار بررسی شود. فایل‌های فونت را مستقل از مجوزشان توزیع نکنید. PDF رندرشده ممکن است زیرمجموعه فونت را جاسازی کند. آزمایش فعلی LibreOffice در این محیط حتی برای متن bold نیز نسخه‌ای با مشخصات وزن ۴۰۰ در PDF تولید کرده؛ نبود فونت گمشده به معنی صحت وزن نیست. نتیجه و مرکز اعداد باید در Microsoft Word با فونت نصب‌شده نیز بررسی شوند.

## ساخت خروجی متنی (فقط ۲۶ صفحه نخست)

وابستگی: Python 3 و بسته‌های `python-docx`، `lxml` و `Pillow`.

```bash
python tools/proposal_from_text.py \
  --input examples/proposal-text.json \
  --logo assets/pasargad-mark.png \
  --output output/first-twenty-six.docx
```

فایل JSON نمونه نام و نقش تمام ورودی‌ها را نشان می‌دهد. صفحات ۱۲ تا ۱۹ به‌ترتیب عنوان و توضیح محورهای الف، ب، ج و د را می‌سازند؛ عنوان‌ها باید با `الف.`، `ب.`، `ج.` و `د.` آغاز شوند. صفحات ۲۰ تا ۲۳ مطابق نقشهٔ تأییدشده فقط طراحی دارند؛ برای محورهای پنجم و ششم متن ساختگی وارد نمی‌شود. صفحات ۲۴ و ۲۵ دو پاراگراف جمع‌بندی و صفحه ۲۶ نام کوتاه فصل راه‌حل را نمایش می‌دهند؛ عنوان کامل و شماره‌دار منبع در صفحه ۲۷ که هنوز ساخته نشده می‌آید. برای هر یک از سه محور `theme_1` تا `theme_3` یک عنوان کوتاه، یک `:` و سپس متن وارد کنید. تصویر باید PNG دارای شفافیت باشد؛ کادر شفاف اضافی حذف می‌شود و نسبت تصویر حفظ می‌شود. برنامه برای برخی ورودی‌های طولانی به جای حذف متن خطا می‌دهد؛ گذشتن از این محدودیت‌ها به معنی تضمین جا شدن متن نیست.

**پاورقی:** ساخت فقط از JSON پاورقی ایجاد نمی‌کند. اگر متن از Word با همین ساختار پاراگرافی آمده، `--source-docx path/to/source.docx` را نیز بدهید؛ برنامه پیش از استفاده، پاراگراف‌های ۳ تا ۲۵ را با JSON مقایسه می‌کند و در صورت تطابق از Word اصلی استفاده می‌کند. ساختار متفاوت یا پاورقی‌های اضافی باید به‌صورت اختصاصی تطبیق و بررسی شوند. نسخهٔ فعلی ورودی‌های متفاوت را به‌طور خودکار صفحه‌بندی نمی‌کند.

```bash
python tools/proposal_from_text.py --input examples/proposal-text.json \
  --source-docx original.docx --logo assets/pasargad-mark.png \
  --output output/first-twenty-six.docx
```

برای ادامهٔ فعلی پاسارگاد با همان منبع:

```bash
python tools/build_pasargad_pages_10_11.py original.docx pasargad-pages-1-9.docx output/first-11-raw.docx
python tools/typography_yekan.py output/first-11-raw.docx output/first-11.docx
python tools/build_proposal_pages_12_14.py original.docx output/first-11.docx output/first-14-raw.docx
python tools/build_proposal_pages_15_17.py original.docx output/first-14-raw.docx output/first-17-raw.docx
python tools/build_proposal_pages_18_20.py original.docx output/first-17-raw.docx output/first-20-raw.docx
python tools/build_proposal_pages_21_23.py original.docx output/first-20-raw.docx output/first-23-raw.docx
python tools/build_proposal_pages_24_26.py original.docx output/first-23-raw.docx output/first-26-raw.docx
python tools/typography_yekan.py output/first-26-raw.docx output/first-26.docx
```

صفحهٔ ۲۷ به بعد و تعداد محورهای متغیر هنوز در سازندهٔ عمومی پیاده‌سازی نشده‌اند. فایل `plans/pasargad-dotone-pages.json` نقشهٔ محتوایی نسخهٔ پاسارگاد است، نه یک صفحه‌ساز عمومی. به‌خصوص محورهای الف تا د و سایر سندها باید بر اساس محتوای واقعی ساخته شوند، نه با تکرار یا ساخت متن.

## رندر و کنترل

رندر محلی موجود از موتور LibreOffice استفاده می‌کند و معادل تأیید در Microsoft Word نیست؛ شکل‌های VML جلد و نشان صفحه ۳ ممکن است در آن نادرست یا ناپدید شوند. برای بازتولید با فونت‌های محلی (فایل خروجی نباید از قبل موجود باشد):

```bash
npm install --prefix .cache/renderer --ignore-scripts --no-audit --no-fund @deepseek-ai/libreoffice-kit@0.2.5
node tools/render_yekan.mjs output/first-twenty-six.docx output/check.pdf
```

خروجی رندر فهرست فونت‌های شناسایی‌نشده و تعداد صفحه‌ها را چاپ می‌کند و اگر فونتی پیدا نشود، کد خطا می‌دهد. متن و پاورقی را از XML با منبع تطبیق دهید، هر صفحه را در PDF مرجع و خروجی ببینید، بیرون‌زدگی متن و مرکز شماره‌ها را کنترل کنید و سپس نتیجه را در Word نیز بررسی کنید. `tools/compare_reference_render.py` مقایسهٔ پیکسلی تشخیصی است، نه تضمین تطابق.
