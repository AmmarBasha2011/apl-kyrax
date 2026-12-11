# مكتبة kyrax للغة APL

مكتبة kyrax للغة APL. كلمات عربية للغة APL تلف حزمة Python الحقيقية `kyrax`.

## التثبيت

```
عمار مكتبة تحميل kyrax
```

أو من داخل مشروعك:

```apl
استورد kyrax
```

## الاستخدام

المكتبة بتلف حزمة Python اسمها `kyrax`، فلازم تكون متسطبة:

```
pip install kyrax
```

## الكلمات اللي بتضيفها

**70 عنصراً عربياً** (الدوال: 69، الثوابت: 1).

| الكلمة | تقابل في Python | النوع |
|---|---|---|
| `كيراكس_اقرأ_يكسيل` | `kyrax.read_excel` | دالة |
| `كيراكس_اقرأ_يكسيل_توربو` | `kyrax.read_excel_turbo` | دالة |
| `كيراكس_اكتب_يكسيل_توربو` | `kyrax.write_excel_turbo` | دالة |
| `كيراكس_اكتب_يكسيل_توربو_بايتات` | `kyrax.write_excel_turbo_bytes` | دالة |
| `كيراكس_اكتب_يكسيل_توربو_تدفق` | `kyrax.write_excel_turbo_stream` | دالة |
| `كيراكس_توربو_ريدير` | `kyrax.TurboReader` | دالة |
| `كيراكس_توربو_ريدير_بيرسونس` | `kyrax.TurboReader.persons` | دالة |
| `كيراكس_توربو_ريدير_تابليس` | `kyrax.TurboReader.tables` | دالة |
| `كيراكس_توربو_ريدير_حمّل_شيت` | `kyrax.TurboReader.load_sheet` | دالة |
| `كيراكس_توربو_ريدير_ديفينيد_ناميس` | `kyrax.TurboReader.defined_names` | دالة |
| `كيراكس_توربو_ريدير_فبا_بروجيكت` | `kyrax.TurboReader.vba_project` | دالة |
| `كيراكس_توربو_ريدير_وركبوك_بروبس` | `kyrax.TurboReader.workbook_props` | دالة |
| `كيراكس_توربو_شيت` | `kyrax.TurboSheet` | دالة |
| `كيراكس_توربو_شيت_إلى_ارو` | `kyrax.TurboSheet.to_arrow` | دالة |
| `كيراكس_توربو_شيت_اوتو_صفّي` | `kyrax.TurboSheet.auto_filter` | دالة |
| `كيراكس_توربو_شيت_باج_سيتوب` | `kyrax.TurboSheet.page_setup` | دالة |
| `كيراكس_توربو_شيت_باج_مارجينس` | `kyrax.TurboSheet.page_margins` | دالة |
| `كيراكس_توربو_شيت_بروتيكتيون` | `kyrax.TurboSheet.protection` | دالة |
| `كيراكس_توربو_شيت_برينت_خيارات` | `kyrax.TurboSheet.print_options` | دالة |
| `كيراكس_توربو_شيت_بيانات_فاليداتيونس` | `kyrax.TurboSheet.data_validations` | دالة |
| `كيراكس_توربو_شيت_بيفوتس` | `kyrax.TurboSheet.pivots` | دالة |
| `كيراكس_توربو_شيت_تابليس` | `kyrax.TurboSheet.tables` | دالة |
| `كيراكس_توربو_شيت_تشارتس` | `kyrax.TurboSheet.charts` | دالة |
| `كيراكس_توربو_شيت_ثريديد_كومينتس` | `kyrax.TurboSheet.threaded_comments` | دالة |
| `كيراكس_توربو_شيت_رو_ديمينسيونس` | `kyrax.TurboSheet.row_dimensions` | دالة |
| `كيراكس_توربو_شيت_ستيل_تابل` | `kyrax.TurboSheet.style_table` | دالة |
| `كيراكس_توربو_شيت_ستيل_ينديسيس` | `kyrax.TurboSheet.style_indices` | دالة |
| `كيراكس_توربو_شيت_سيل_يرورس` | `kyrax.TurboSheet.cell_errors` | دالة |
| `كيراكس_توربو_شيت_شيت_عرض` | `kyrax.TurboSheet.sheet_view` | دالة |
| `كيراكس_توربو_شيت_شيت_فورمات` | `kyrax.TurboSheet.sheet_format` | دالة |
| `كيراكس_توربو_شيت_فريز_بانيس` | `kyrax.TurboSheet.freeze_panes` | دالة |
| `كيراكس_توربو_شيت_فورمولاس` | `kyrax.TurboSheet.formulas` | دالة |
| `كيراكس_توربو_شيت_كولومن_ديمينسيونس` | `kyrax.TurboSheet.column_dimensions` | دالة |
| `كيراكس_توربو_شيت_كومينت_اوثورس` | `kyrax.TurboSheet.comment_authors` | دالة |
| `كيراكس_توربو_شيت_كومينتس` | `kyrax.TurboSheet.comments` | دالة |
| `كيراكس_توربو_شيت_كونديتيونال_فورماتينج` | `kyrax.TurboSheet.conditional_formatting` | دالة |
| `كيراكس_توربو_شيت_ميرجيس` | `kyrax.TurboSheet.merges` | دالة |
| `كيراكس_توربو_شيت_ناميد_ستيليس` | `kyrax.TurboSheet.named_styles` | دالة |
| `كيراكس_توربو_شيت_هيبيرلينكس` | `kyrax.TurboSheet.hyperlinks` | دالة |
| `كيراكس_توربو_شيت_هيدير_فوتير` | `kyrax.TurboSheet.header_footer` | دالة |
| `كيراكس_توربو_شيت_يماجيس` | `kyrax.TurboSheet.images` | دالة |
| `كيراكس_حمّل_وركبوك` | `kyrax.load_workbook` | دالة |
| `كيراكس_ريبير_يكسيل` | `kyrax.repair_excel` | دالة |
| `كيراكس_فاليدات_يكسيل` | `kyrax.validate_excel` | دالة |
| `كيراكس_فورمولاس_ديبيندينسيس` | `kyrax.formulas.dependencies` | دالة |
| `كيراكس_فورمولاس_ريكالكولات` | `kyrax.formulas.recalculate` | دالة |
| `كيراكس_فورمولاس_قائمة_فونكتيونس` | `kyrax.formulas.list_functions` | دالة |
| `كيراكس_فورمولاس_يفالوات` | `kyrax.formulas.evaluate` | دالة |
| `كيراكس_هل_ينكريبتيد` | `kyrax.is_encrypted` | دالة |
| `كيراكس_يكسيل_تابل` | `kyrax.ExcelTable` | دالة |
| `كيراكس_يكسيل_تابل_إلى_ارو` | `kyrax.ExcelTable.to_arrow` | دالة |
| `كيراكس_يكسيل_تابل_إلى_بانداس` | `kyrax.ExcelTable.to_pandas` | دالة |
| `كيراكس_يكسيل_تابل_إلى_بولارس` | `kyrax.ExcelTable.to_polars` | دالة |
| `كيراكس_يكسيل_تابل_افيلابل_كولومنس` | `kyrax.ExcelTable.available_columns` | دالة |
| `كيراكس_يكسيل_ريدير` | `kyrax.ExcelReader` | دالة |
| `كيراكس_يكسيل_ريدير_تابل_ناميس` | `kyrax.ExcelReader.table_names` | دالة |
| `كيراكس_يكسيل_ريدير_حمّل_تابل` | `kyrax.ExcelReader.load_table` | دالة |
| `كيراكس_يكسيل_ريدير_حمّل_شيت` | `kyrax.ExcelReader.load_sheet` | دالة |
| `كيراكس_يكسيل_ريدير_حمّل_شيت_حسب_اسم` | `kyrax.ExcelReader.load_sheet_by_name` | دالة |
| `كيراكس_يكسيل_ريدير_حمّل_شيت_حسب_يدكس` | `kyrax.ExcelReader.load_sheet_by_idx` | دالة |
| `كيراكس_يكسيل_ريدير_حمّل_شيت_يجير` | `kyrax.ExcelReader.load_sheet_eager` | دالة |
| `كيراكس_يكسيل_ريدير_ديفينيد_ناميس` | `kyrax.ExcelReader.defined_names` | دالة |
| `كيراكس_يكسيل_شيت` | `kyrax.ExcelSheet` | دالة |
| `كيراكس_يكسيل_شيت_إلى_ارو` | `kyrax.ExcelSheet.to_arrow` | دالة |
| `كيراكس_يكسيل_شيت_إلى_ارو_ويث_يرورس` | `kyrax.ExcelSheet.to_arrow_with_errors` | دالة |
| `كيراكس_يكسيل_شيت_إلى_بانداس` | `kyrax.ExcelSheet.to_pandas` | دالة |
| `كيراكس_يكسيل_شيت_إلى_بولارس` | `kyrax.ExcelSheet.to_polars` | دالة |
| `كيراكس_يكسيل_شيت_افيلابل_كولومنس` | `kyrax.ExcelSheet.available_columns` | دالة |
| `كيراكس_ينكريبتيون_معلومات` | `kyrax.encryption_info` | دالة |
| `كيراكس_TYPE_تشيكينج` | `kyrax.TYPE_CHECKING` | ثابت |
