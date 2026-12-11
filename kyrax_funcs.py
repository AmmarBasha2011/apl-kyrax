"""مولّد تلقائياً — مكتبة kyrax لـ APL.

مكتبة kyrax للغة APL.

كل الأسماء وُلّدت آلياً من معرّفات الحزمة الحقيقية kyrax، وتُرجم كل اسم إلى مسار
Python كامل. كل عنصر يشير إلى كائن Python حقيقي في الحزمة.
"""

import re

KYRAX_FUNCS = {
    "كيراكس_اقرأ_يكسيل": "kyrax.read_excel",
    "كيراكس_اقرأ_يكسيل_توربو": "kyrax.read_excel_turbo",
    "كيراكس_اكتب_يكسيل_توربو": "kyrax.write_excel_turbo",
    "كيراكس_اكتب_يكسيل_توربو_بايتات": "kyrax.write_excel_turbo_bytes",
    "كيراكس_اكتب_يكسيل_توربو_تدفق": "kyrax.write_excel_turbo_stream",
    "كيراكس_توربو_ريدير": "kyrax.TurboReader",
    "كيراكس_توربو_ريدير_بيرسونس": "kyrax.TurboReader.persons",
    "كيراكس_توربو_ريدير_تابليس": "kyrax.TurboReader.tables",
    "كيراكس_توربو_ريدير_حمّل_شيت": "kyrax.TurboReader.load_sheet",
    "كيراكس_توربو_ريدير_ديفينيد_ناميس": "kyrax.TurboReader.defined_names",
    "كيراكس_توربو_ريدير_فبا_بروجيكت": "kyrax.TurboReader.vba_project",
    "كيراكس_توربو_ريدير_وركبوك_بروبس": "kyrax.TurboReader.workbook_props",
    "كيراكس_توربو_شيت": "kyrax.TurboSheet",
    "كيراكس_توربو_شيت_إلى_ارو": "kyrax.TurboSheet.to_arrow",
    "كيراكس_توربو_شيت_اوتو_صفّي": "kyrax.TurboSheet.auto_filter",
    "كيراكس_توربو_شيت_باج_سيتوب": "kyrax.TurboSheet.page_setup",
    "كيراكس_توربو_شيت_باج_مارجينس": "kyrax.TurboSheet.page_margins",
    "كيراكس_توربو_شيت_بروتيكتيون": "kyrax.TurboSheet.protection",
    "كيراكس_توربو_شيت_برينت_خيارات": "kyrax.TurboSheet.print_options",
    "كيراكس_توربو_شيت_بيانات_فاليداتيونس": "kyrax.TurboSheet.data_validations",
    "كيراكس_توربو_شيت_بيفوتس": "kyrax.TurboSheet.pivots",
    "كيراكس_توربو_شيت_تابليس": "kyrax.TurboSheet.tables",
    "كيراكس_توربو_شيت_تشارتس": "kyrax.TurboSheet.charts",
    "كيراكس_توربو_شيت_ثريديد_كومينتس": "kyrax.TurboSheet.threaded_comments",
    "كيراكس_توربو_شيت_رو_ديمينسيونس": "kyrax.TurboSheet.row_dimensions",
    "كيراكس_توربو_شيت_ستيل_تابل": "kyrax.TurboSheet.style_table",
    "كيراكس_توربو_شيت_ستيل_ينديسيس": "kyrax.TurboSheet.style_indices",
    "كيراكس_توربو_شيت_سيل_يرورس": "kyrax.TurboSheet.cell_errors",
    "كيراكس_توربو_شيت_شيت_عرض": "kyrax.TurboSheet.sheet_view",
    "كيراكس_توربو_شيت_شيت_فورمات": "kyrax.TurboSheet.sheet_format",
    "كيراكس_توربو_شيت_فريز_بانيس": "kyrax.TurboSheet.freeze_panes",
    "كيراكس_توربو_شيت_فورمولاس": "kyrax.TurboSheet.formulas",
    "كيراكس_توربو_شيت_كولومن_ديمينسيونس": "kyrax.TurboSheet.column_dimensions",
    "كيراكس_توربو_شيت_كومينت_اوثورس": "kyrax.TurboSheet.comment_authors",
    "كيراكس_توربو_شيت_كومينتس": "kyrax.TurboSheet.comments",
    "كيراكس_توربو_شيت_كونديتيونال_فورماتينج": "kyrax.TurboSheet.conditional_formatting",
    "كيراكس_توربو_شيت_ميرجيس": "kyrax.TurboSheet.merges",
    "كيراكس_توربو_شيت_ناميد_ستيليس": "kyrax.TurboSheet.named_styles",
    "كيراكس_توربو_شيت_هيبيرلينكس": "kyrax.TurboSheet.hyperlinks",
    "كيراكس_توربو_شيت_هيدير_فوتير": "kyrax.TurboSheet.header_footer",
    "كيراكس_توربو_شيت_يماجيس": "kyrax.TurboSheet.images",
    "كيراكس_حمّل_وركبوك": "kyrax.load_workbook",
    "كيراكس_ريبير_يكسيل": "kyrax.repair_excel",
    "كيراكس_فاليدات_يكسيل": "kyrax.validate_excel",
    "كيراكس_فورمولاس_ديبيندينسيس": "kyrax.formulas.dependencies",
    "كيراكس_فورمولاس_ريكالكولات": "kyrax.formulas.recalculate",
    "كيراكس_فورمولاس_قائمة_فونكتيونس": "kyrax.formulas.list_functions",
    "كيراكس_فورمولاس_يفالوات": "kyrax.formulas.evaluate",
    "كيراكس_هل_ينكريبتيد": "kyrax.is_encrypted",
    "كيراكس_يكسيل_تابل": "kyrax.ExcelTable",
    "كيراكس_يكسيل_تابل_إلى_ارو": "kyrax.ExcelTable.to_arrow",
    "كيراكس_يكسيل_تابل_إلى_بانداس": "kyrax.ExcelTable.to_pandas",
    "كيراكس_يكسيل_تابل_إلى_بولارس": "kyrax.ExcelTable.to_polars",
    "كيراكس_يكسيل_تابل_افيلابل_كولومنس": "kyrax.ExcelTable.available_columns",
    "كيراكس_يكسيل_ريدير": "kyrax.ExcelReader",
    "كيراكس_يكسيل_ريدير_تابل_ناميس": "kyrax.ExcelReader.table_names",
    "كيراكس_يكسيل_ريدير_حمّل_تابل": "kyrax.ExcelReader.load_table",
    "كيراكس_يكسيل_ريدير_حمّل_شيت": "kyrax.ExcelReader.load_sheet",
    "كيراكس_يكسيل_ريدير_حمّل_شيت_حسب_اسم": "kyrax.ExcelReader.load_sheet_by_name",
    "كيراكس_يكسيل_ريدير_حمّل_شيت_حسب_يدكس": "kyrax.ExcelReader.load_sheet_by_idx",
    "كيراكس_يكسيل_ريدير_حمّل_شيت_يجير": "kyrax.ExcelReader.load_sheet_eager",
    "كيراكس_يكسيل_ريدير_ديفينيد_ناميس": "kyrax.ExcelReader.defined_names",
    "كيراكس_يكسيل_شيت": "kyrax.ExcelSheet",
    "كيراكس_يكسيل_شيت_إلى_ارو": "kyrax.ExcelSheet.to_arrow",
    "كيراكس_يكسيل_شيت_إلى_ارو_ويث_يرورس": "kyrax.ExcelSheet.to_arrow_with_errors",
    "كيراكس_يكسيل_شيت_إلى_بانداس": "kyrax.ExcelSheet.to_pandas",
    "كيراكس_يكسيل_شيت_إلى_بولارس": "kyrax.ExcelSheet.to_polars",
    "كيراكس_يكسيل_شيت_افيلابل_كولومنس": "kyrax.ExcelSheet.available_columns",
    "كيراكس_ينكريبتيون_معلومات": "kyrax.encryption_info",
}

KYRAX_CONSTS = {
    "كيراكس_TYPE_تشيكينج": "kyrax.TYPE_CHECKING",
}

IMPORT_MODULES = ['kyrax', 'kyrax.formulas']
IMPORT_CHECK = r"(?<![\w.])(?:kyrax)\."
IMPORT_STATEMENT = "import " + ", ".join(IMPORT_MODULES)

KYRAX_HELP = [
    "# kyrax - مكتبة kyrax للغة APL",
]

_KYRAX_TOKEN = re.compile(
    r"(?P<dot>\.)?"
    r"(?P<word>(?!\d)[\w\u064B-\u065F\u0670]+)"
    r"(?P<open>\s*\()?"
)

USER_NAMES = set()


def _kyrax_replace(match):
    dot = match.group("dot")
    word = match.group("word")
    open_paren = match.group("open")
    if word in USER_NAMES:
        return match.group(0)
    if dot:
        return match.group(0)
    if word in KYRAX_CONSTS:
        return KYRAX_CONSTS[word]
    if word in KYRAX_FUNCS:
        return KYRAX_FUNCS[word] + (open_paren or "")
    return match.group(0)


def KYRAX_SUBSTITUTE(text):
    """يترجم كلمات المكتبة في نص واحد ويُرجع المترجم."""
    if not text:
        return text
    return _KYRAX_TOKEN.sub(_kyrax_replace, text)
