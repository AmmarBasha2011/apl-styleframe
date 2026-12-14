"""مولّد تلقائياً — مكتبة styleframe لـ APL.

مكتبة styleframe للغة APL.

كل الأسماء وُلّدت آلياً من معرّفات الحزمة الحقيقية styleframe، وتُرجم كل اسم إلى مسار
Python كامل. كل عنصر يشير إلى كائن Python حقيقي في الحزمة.
"""

import re

STYLEFRAME_FUNCS = {
    "ستيليفرام_ديبريكاتيونس_ديبريكاتيد_كوارجس": "styleframe.deprecations.deprecated_kwargs",
    "ستيليفرام_ديبريكاتيونس_فورماتوارنينج": "styleframe.deprecations.formatwarning",
    "ستيليفرام_ستيل_فرام_ستيل_فرام": "styleframe.style_frame.StyleFrame",
    "ستيليفرام_ستيل_فرام_ستيل_فرام_أضف_كولور_سكال_كونديتيونال_فورماتينج": "styleframe.style_frame.StyleFrame.add_color_scale_conditional_formatting",
    "ستيليفرام_ستيل_فرام_ستيل_فرام_إلى_يكسيل": "styleframe.style_frame.StyleFrame.to_excel",
    "ستيليفرام_ستيل_فرام_ستيل_فرام_ابلي_ستيل_حسب_ينديكسيس": "styleframe.style_frame.StyleFrame.apply_style_by_indexes",
    "ستيليفرام_ستيل_فرام_ستيل_فرام_ابلي_كولومن_ستيل": "styleframe.style_frame.StyleFrame.apply_column_style",
    "ستيليفرام_ستيل_فرام_ستيل_فرام_ابلي_هيديرس_ستيل": "styleframe.style_frame.StyleFrame.apply_headers_style",
    "ستيليفرام_ستيل_فرام_ستيل_فرام_اقرأ_يكسيل": "styleframe.style_frame.StyleFrame.read_excel",
    "ستيليفرام_ستيل_فرام_ستيل_فرام_اقرأ_يكسيل_اس_تيمبلات": "styleframe.style_frame.StyleFrame.read_excel_as_template",
    "ستيليفرام_ستيل_فرام_ستيل_فرام_رينام": "styleframe.style_frame.StyleFrame.rename",
    "ستيليفرام_ستيل_فرام_ستيل_فرام_ستيل_التيرنات_روس": "styleframe.style_frame.StyleFrame.style_alternate_rows",
    "ستيليفرام_ستيل_فرام_ستيل_فرام_ضبط_رو_هيغت": "styleframe.style_frame.StyleFrame.set_row_height",
    "ستيليفرام_ستيل_فرام_ستيل_فرام_ضبط_رو_هيغت_قاموس": "styleframe.style_frame.StyleFrame.set_row_height_dict",
    "ستيليفرام_ستيل_فرام_ستيل_فرام_ضبط_كولومن_ويدث": "styleframe.style_frame.StyleFrame.set_column_width",
    "ستيليفرام_ستيل_فرام_ستيل_فرام_ضبط_كولومن_ويدث_قاموس": "styleframe.style_frame.StyleFrame.set_column_width_dict",
    "ستيليفرام_ستيل_فرام_ستيل_فرام_يكسيل_وريتير": "styleframe.style_frame.StyleFrame.ExcelWriter",
    "ستيليفرام_ستيلير_ستيلير": "styleframe.styler.Styler",
    "ستيليفرام_ستيلير_ستيلير_إلى_وبينبيكسل_ستيل": "styleframe.styler.Styler.to_openpyxl_style",
    "ستيليفرام_ستيلير_ستيلير_إنشاء_ستيل": "styleframe.styler.Styler.create_style",
    "ستيليفرام_ستيلير_ستيلير_افتراضي_هيدير_ستيل": "styleframe.styler.Styler.default_header_style",
    "ستيليفرام_ستيلير_ستيلير_جينيرات_كومينت": "styleframe.styler.Styler.generate_comment",
    "ستيليفرام_ستيلير_ستيلير_فروم_وبينبيكسل_ستيل": "styleframe.styler.Styler.from_openpyxl_style",
    "ستيليفرام_ستيلير_ستيلير_كومبين": "styleframe.styler.Styler.combine",
    "ستيليفرام_ستيلير_كولور_سكال_كونديتيونال_فورمات_رول": "styleframe.styler.ColorScaleConditionalFormatRule",
    "ستيليفرام_سيريس_سيريس": "styleframe.series.Series",
    "ستيليفرام_سيريس_سيريس_نوتنول": "styleframe.series.Series.notnull",
    "ستيليفرام_سيريس_سيريس_يسنول": "styleframe.series.Series.isnull",
    "ستيليفرام_فيرسيون_جلب_بانداس_فيرسيون": "styleframe.version.get_pandas_version",
    "ستيليفرام_فيرسيون_جلب_بيثون_فيرسيون": "styleframe.version.get_python_version",
    "ستيليفرام_فيرسيون_جلب_كل_فيرسيونس": "styleframe.version.get_all_versions",
    "ستيليفرام_فيرسيون_جلب_وبينبيكسل_فيرسيون": "styleframe.version.get_openpyxl_version",
    "ستيليفرام_كوماند_سطر_كوماندلين_جلب_كلي_ارجس": "styleframe.command_line.commandline.get_cli_args",
    "ستيليفرام_كوماند_سطر_كوماندلين_كوماند_سطر_ينتيرفاك": "styleframe.command_line.commandline.CommandLineInterface",
    "ستيليفرام_كوماند_سطر_كوماندلين_كوماند_سطر_ينتيرفاك_بارس_اس_جسون": "styleframe.command_line.commandline.CommandLineInterface.parse_as_json",
    "ستيليفرام_كوماند_سطر_كوماندلين_يكسيكوت_فروم_كوماند_سطر": "styleframe.command_line.commandline.execute_from_command_line",
    "ستيليفرام_كونتينير_كونتينير": "styleframe.container.Container",
    "ستيليفرام_وتيلس_أساس_ديف_كلاس": "styleframe.utils.BaseDefClass",
    "ستيليفرام_وتيلس_أساس_ديف_كلاس_جلب": "styleframe.utils.BaseDefClass.get",
    "ستيليفرام_وتيلس_بوردير_لوكاتيونس": "styleframe.utils.border_locations",
    "ستيليفرام_وتيلس_بورديرس": "styleframe.utils.borders",
    "ستيليفرام_وتيلس_رقم_فورماتس": "styleframe.utils.number_formats",
    "ستيليفرام_وتيلس_رقم_فورماتس_ديسيمال_ويث_نوم_من_ديجيتس": "styleframe.utils.number_formats.decimal_with_num_of_digits",
    "ستيليفرام_وتيلس_فونتس": "styleframe.utils.fonts",
    "ستيليفرام_وتيلس_فيرتيكال_اليجنمينتس": "styleframe.utils.vertical_alignments",
    "ستيليفرام_وتيلس_فيل_باتيرن_أنواع": "styleframe.utils.fill_pattern_types",
    "ستيليفرام_وتيلس_كولورس": "styleframe.utils.colors",
    "ستيليفرام_وتيلس_كونديتيونال_فورماتينج_أنواع": "styleframe.utils.conditional_formatting_types",
    "ستيليفرام_وتيلس_هل_هيكس_كولور_نص": "styleframe.utils.is_hex_color_string",
    "ستيليفرام_وتيلس_هوريزونتال_اليجنمينتس": "styleframe.utils.horizontal_alignments",
    "ستيليفرام_وتيلس_ونديرلين": "styleframe.utils.underline",
}

STYLEFRAME_CONSTS = {
    "ستيليفرام_ستيل_فرام_ستيل_فرام_A_عامل": "styleframe.style_frame.StyleFrame.A_FACTOR",
    "ستيليفرام_ستيل_فرام_ستيل_فرام_P_عامل": "styleframe.style_frame.StyleFrame.P_FACTOR",
}

IMPORT_MODULES = ['styleframe', 'styleframe.command_line.commandline', 'styleframe.container', 'styleframe.deprecations', 'styleframe.series', 'styleframe.style_frame', 'styleframe.styler', 'styleframe.utils', 'styleframe.version']
IMPORT_CHECK = r"(?<![\w.])(?:styleframe)\."
IMPORT_STATEMENT = "import " + ", ".join(IMPORT_MODULES)

STYLEFRAME_HELP = [
    "# styleframe - مكتبة styleframe للغة APL",
]

_STYLEFRAME_TOKEN = re.compile(
    r"(?P<dot>\.)?"
    r"(?P<word>(?!\d)[\w\u064B-\u065F\u0670]+)"
    r"(?P<open>\s*\()?"
)

USER_NAMES = set()


def _styleframe_replace(match):
    dot = match.group("dot")
    word = match.group("word")
    open_paren = match.group("open")
    if word in USER_NAMES:
        return match.group(0)
    if dot:
        return match.group(0)
    if word in STYLEFRAME_CONSTS:
        return STYLEFRAME_CONSTS[word]
    if word in STYLEFRAME_FUNCS:
        return STYLEFRAME_FUNCS[word] + (open_paren or "")
    return match.group(0)


def STYLEFRAME_SUBSTITUTE(text):
    """يترجم كلمات المكتبة في نص واحد ويُرجع المترجم."""
    if not text:
        return text
    return _STYLEFRAME_TOKEN.sub(_styleframe_replace, text)
