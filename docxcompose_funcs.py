"""مولّد تلقائياً — مكتبة docxcompose لـ APL.

مكتبة docxcompose للغة APL.

كل الأسماء وُلّدت آلياً من معرّفات الحزمة الحقيقية docxcompose، وتُرجم كل اسم إلى مسار
Python كامل. كل عنصر يشير إلى كائن Python حقيقي في الحزمة.
"""

import re

DOCXCOMPOSE_FUNCS = {
    "دوكسكومبوس_بروبيرتيس_سيمبل_فيلد": "docxcompose.properties.SimpleField",
    "دوكسكومبوس_بروبيرتيس_سيمبل_فيلد_حدّث": "docxcompose.properties.SimpleField.update",
    "دوكسكومبوس_بروبيرتيس_سيمبل_فيلد_ريبلاك_فيلد_ويث_قيمة": "docxcompose.properties.SimpleField.replace_field_with_value",
    "دوكسكومبوس_بروبيرتيس_فت_2_قيمة": "docxcompose.properties.vt2value",
    "دوكسكومبوس_بروبيرتيس_فيلد_أساس": "docxcompose.properties.FieldBase",
    "دوكسكومبوس_بروبيرتيس_فيلد_أساس_حدّث": "docxcompose.properties.FieldBase.update",
    "دوكسكومبوس_بروبيرتيس_فيلد_أساس_ريبلاك_فيلد_ويث_قيمة": "docxcompose.properties.FieldBase.replace_field_with_value",
    "دوكسكومبوس_بروبيرتيس_قيمة_2_فت": "docxcompose.properties.value2vt",
    "دوكسكومبوس_بروبيرتيس_كوستوم_بروبيرتيس": "docxcompose.properties.CustomProperties",
    "دوكسكومبوس_بروبيرتيس_كوستوم_بروبيرتيس_أضف": "docxcompose.properties.CustomProperties.add",
    "دوكسكومبوس_بروبيرتيس_كوستوم_بروبيرتيس_جد_دوكبروبس_ين_دوكومينت": "docxcompose.properties.CustomProperties.find_docprops_in_document",
    "دوكسكومبوس_بروبيرتيس_كوستوم_بروبيرتيس_جلب": "docxcompose.properties.CustomProperties.get",
    "دوكسكومبوس_بروبيرتيس_كوستوم_بروبيرتيس_جلب_دوك_لانجواج": "docxcompose.properties.CustomProperties.get_doc_language",
    "دوكسكومبوس_بروبيرتيس_كوستوم_بروبيرتيس_حدّث": "docxcompose.properties.CustomProperties.update",
    "دوكسكومبوس_بروبيرتيس_كوستوم_بروبيرتيس_حدّث_كل": "docxcompose.properties.CustomProperties.update_all",
    "دوكسكومبوس_بروبيرتيس_كوستوم_بروبيرتيس_ديسولف_فيلدس": "docxcompose.properties.CustomProperties.dissolve_fields",
    "دوكسكومبوس_بروبيرتيس_كوستوم_بروبيرتيس_ضبط_بروبيرتيس": "docxcompose.properties.CustomProperties.set_properties",
    "دوكسكومبوس_بروبيرتيس_كوستوم_بروبيرتيس_عناصر": "docxcompose.properties.CustomProperties.items",
    "دوكسكومبوس_بروبيرتيس_كوستوم_بروبيرتيس_قيم": "docxcompose.properties.CustomProperties.values",
    "دوكسكومبوس_بروبيرتيس_كوستوم_بروبيرتيس_مفاتيح": "docxcompose.properties.CustomProperties.keys",
    "دوكسكومبوس_بروبيرتيس_كوستوم_بروبيرتيس_نوليفي": "docxcompose.properties.CustomProperties.nullify",
    "دوكسكومبوس_بروبيرتيس_كومبليكس_فيلد": "docxcompose.properties.ComplexField",
    "دوكسكومبوس_بروبيرتيس_كومبليكس_فيلد_جلب_رونس_إلى_ريبلاك_فيلد_ويث_قيمة": "docxcompose.properties.ComplexField.get_runs_to_replace_field_with_value",
    "دوكسكومبوس_بروبيرتيس_كومبليكس_فيلد_جلب_رونس_فور_حدّث": "docxcompose.properties.ComplexField.get_runs_for_update",
    "دوكسكومبوس_بروبيرتيس_كومبليكس_فيلد_جلب_سيبارات_شغّل": "docxcompose.properties.ComplexField.get_separate_run",
    "دوكسكومبوس_بروبيرتيس_كومبليكس_فيلد_حدّث": "docxcompose.properties.ComplexField.update",
    "دوكسكومبوس_بروبيرتيس_كومبليكس_فيلد_ريبلاك_فيلد_ويث_قيمة": "docxcompose.properties.ComplexField.replace_field_with_value",
    "دوكسكومبوس_بروبيرتيس_لوير_كاس": "docxcompose.properties.lower_case",
    "دوكسكومبوس_بروبيرتيس_هل_نص_بروبيرتي": "docxcompose.properties.is_text_property",
    "دوكسكومبوس_بروبيرتيس_ينفاليد_كومبليكس_فيلد": "docxcompose.properties.InvalidComplexField",
    "دوكسكومبوس_سدت_ستروكتوريد_دوكومينت_تاجس": "docxcompose.sdt.StructuredDocumentTags",
    "دوكسكومبوس_سدت_ستروكتوريد_دوكومينت_تاجس_تاجس_حسب_الياس": "docxcompose.sdt.StructuredDocumentTags.tags_by_alias",
    "دوكسكومبوس_سدت_ستروكتوريد_دوكومينت_تاجس_جلب_نص": "docxcompose.sdt.StructuredDocumentTags.get_text",
    "دوكسكومبوس_سدت_ستروكتوريد_دوكومينت_تاجس_ضبط_نص": "docxcompose.sdt.StructuredDocumentTags.set_text",
    "دوكسكومبوس_سيرفير_إنشاء_اب": "docxcompose.server.create_app",
    "دوكسكومبوس_سيرفير_تدفق_ملف": "docxcompose.server.stream_file",
    "دوكسكومبوس_سيرفير_ساف_جزء_إلى_ملف": "docxcompose.server.save_part_to_file",
    "دوكسكومبوس_سيرفير_كومبوس": "docxcompose.server.compose",
    "دوكسكومبوس_سيرفير_كومبوس_خيارات": "docxcompose.server.compose_options",
    "دوكسكومبوس_سيرفير_مين": "docxcompose.server.main",
    "دوكسكومبوس_سيرفير_هيلثتشيك": "docxcompose.server.healthcheck",
    "دوكسكومبوس_كوماند_بارس_ارجس": "docxcompose.command.parse_args",
    "دوكسكومبوس_كوماند_ريكوير_فاليد_ملف": "docxcompose.command.require_valid_file",
    "دوكسكومبوس_كوماند_سيتوب_بارسير": "docxcompose.command.setup_parser",
    "دوكسكومبوس_كوماند_كومبوس_فيليس": "docxcompose.command.compose_files",
    "دوكسكومبوس_كوماند_مين": "docxcompose.command.main",
    "دوكسكومبوس_كومبوسير_كومبوسير": "docxcompose.composer.Composer",
    "دوكسكومبوس_كومبوسير_كومبوسير_أدرج": "docxcompose.composer.Composer.insert",
    "دوكسكومبوس_كومبوسير_كومبوسير_أضف_دياجرامس": "docxcompose.composer.Composer.add_diagrams",
    "دوكسكومبوس_كومبوسير_كومبوسير_أضف_ريفيرينسيد_أجزاء": "docxcompose.composer.Composer.add_referenced_parts",
    "دوكسكومبوس_كومبوسير_كومبوسير_أضف_ريلاتيونشيب": "docxcompose.composer.Composer.add_relationship",
    "دوكسكومبوس_كومبوسير_كومبوسير_أضف_ستيليس": "docxcompose.composer.Composer.add_styles",
    "دوكسكومبوس_كومبوسير_كومبوسير_أضف_ستيليس_فروم_وثير_أجزاء": "docxcompose.composer.Composer.add_styles_from_other_parts",
    "دوكسكومبوس_كومبوسير_كومبوسير_أضف_شابيس": "docxcompose.composer.Composer.add_shapes",
    "دوكسكومبوس_كومبوسير_كومبوسير_أضف_فوتنوتيس": "docxcompose.composer.Composer.add_footnotes",
    "دوكسكومبوس_كومبوسير_كومبوسير_أضف_لينكيد_ستيليس": "docxcompose.composer.Composer.add_linked_styles",
    "دوكسكومبوس_كومبوسير_كومبوسير_أضف_نومبيرينجس": "docxcompose.composer.Composer.add_numberings",
    "دوكسكومبوس_كومبوسير_كومبوسير_أضف_يماجيس": "docxcompose.composer.Composer.add_images",
    "دوكسكومبوس_كومبوسير_كومبوسير_ألحق": "docxcompose.composer.Composer.append",
    "دوكسكومبوس_كومبوسير_كومبوسير_ألحق_فهرس": "docxcompose.composer.Composer.append_index",
    "دوكسكومبوس_كومبوسير_كومبوسير_احذف_هيدير_اند_فوتير_ريفيرينسيس": "docxcompose.composer.Composer.remove_header_and_footer_references",
    "دوكسكومبوس_كومبوسير_كومبوسير_ريتين_فورماتينج_فروم_افتراضي_ستيليس": "docxcompose.composer.Composer.retain_formatting_from_default_styles",
    "دوكسكومبوس_كومبوسير_كومبوسير_ريستارت_أول_نومبيرينج": "docxcompose.composer.Composer.restart_first_numbering",
    "دوكسكومبوس_كومبوسير_كومبوسير_ريسيت_ريفيرينك_مابينج": "docxcompose.composer.Composer.reset_reference_mapping",
    "دوكسكومبوس_كومبوسير_كومبوسير_رينومبير_بوكماركس": "docxcompose.composer.Composer.renumber_bookmarks",
    "دوكسكومبوس_كومبوسير_كومبوسير_رينومبير_دوكبر_يدس": "docxcompose.composer.Composer.renumber_docpr_ids",
    "دوكسكومبوس_كومبوسير_كومبوسير_رينومبير_نفبيكبر_يدس": "docxcompose.composer.Composer.renumber_nvpicpr_ids",
    "دوكسكومبوس_كومبوسير_كومبوسير_ساف": "docxcompose.composer.Composer.save",
    "دوكسكومبوس_كومبوسير_كومبوسير_فوتنوت_جزء": "docxcompose.composer.Composer.footnote_part",
    "دوكسكومبوس_كومبوسير_كومبوسير_فوتير_جزء": "docxcompose.composer.Composer.footer_part",
    "دوكسكومبوس_كومبوسير_كومبوسير_فيكس_سيكتيون_أنواع": "docxcompose.composer.Composer.fix_section_types",
    "دوكسكومبوس_كومبوسير_كومبوسير_فيكس_هيدير_اند_فوتيرس": "docxcompose.composer.Composer.fix_header_and_footers",
    "دوكسكومبوس_كومبوسير_كومبوسير_مابيد_ستيل_يد": "docxcompose.composer.Composer.mapped_style_id",
    "دوكسكومبوس_كومبوسير_كومبوسير_نومبيرينج_جزء": "docxcompose.composer.Composer.numbering_part",
    "دوكسكومبوس_كومبوسير_كومبوسير_هيدير_جزء": "docxcompose.composer.Composer.header_part",
    "دوكسكومبوس_وتيلس_إلى_منطقي": "docxcompose.utils.to_bool",
    "دوكسكومبوس_وتيلس_كسباث": "docxcompose.utils.xpath",
    "دوكسكومبوس_وتيلس_كسمل_يليمينت_سيجناتور": "docxcompose.utils.xml_element_signature",
    "دوكسكومبوس_وتيلس_كسمل_يليمينتس_يكوال": "docxcompose.utils.xml_elements_equal",
    "دوكسكومبوس_وتيلس_كلمة_إلى_بيثون_تاريخ_فورمات": "docxcompose.utils.word_to_python_date_format",
    "دوكسكومبوس_وتيلس_نورماليز_نص": "docxcompose.utils.normalize_text",
    "دوكسكومبوس_وتيلس_ينكريمينت_اسم": "docxcompose.utils.increment_name",
    "دوكسكومبوس_يماج_يماج_غلاف": "docxcompose.image.ImageWrapper",
}

DOCXCOMPOSE_CONSTS = {
    "دوكسكومبوس_بروبيرتيس_MIN_PID": "docxcompose.properties.MIN_PID",
    "دوكسكومبوس_بروبيرتيس_كوستوم_بروبيرتي_FMTID": "docxcompose.properties.CUSTOM_PROPERTY_FMTID",
    "دوكسكومبوس_بروبيرتيس_كومبليكس_فيلد_XPATH_TEXTS": "docxcompose.properties.ComplexField.XPATH_TEXTS",
    "دوكسكومبوس_بروبيرتيس_كومبليكس_فيلد_XPATH_بريسيدينج_بيجينس": "docxcompose.properties.ComplexField.XPATH_PRECEDING_BEGINS",
    "دوكسكومبوس_بروبيرتيس_كومبليكس_فيلد_XPATH_فولوينج_ENDS": "docxcompose.properties.ComplexField.XPATH_FOLLOWING_ENDS",
    "دوكسكومبوس_بروبيرتيس_كومبليكس_فيلد_XPATH_فولوينج_سيباراتيس": "docxcompose.properties.ComplexField.XPATH_FOLLOWING_SEPARATES",
    "دوكسكومبوس_سيرفير_CHUNK_SIZE": "docxcompose.server.CHUNK_SIZE",
}

IMPORT_MODULES = ['docxcompose', 'docxcompose.command', 'docxcompose.composer', 'docxcompose.image', 'docxcompose.properties', 'docxcompose.sdt', 'docxcompose.server', 'docxcompose.utils']
IMPORT_CHECK = r"(?<![\w.])(?:docxcompose)\."
IMPORT_STATEMENT = "import " + ", ".join(IMPORT_MODULES)

DOCXCOMPOSE_HELP = [
    "# docxcompose - مكتبة docxcompose للغة APL",
]

_DOCXCOMPOSE_TOKEN = re.compile(
    r"(?P<dot>\.)?"
    r"(?P<word>(?!\d)[\w\u064B-\u065F\u0670]+)"
    r"(?P<open>\s*\()?"
)

USER_NAMES = set()


def _docxcompose_replace(match):
    dot = match.group("dot")
    word = match.group("word")
    open_paren = match.group("open")
    if word in USER_NAMES:
        return match.group(0)
    if dot:
        return match.group(0)
    if word in DOCXCOMPOSE_CONSTS:
        return DOCXCOMPOSE_CONSTS[word]
    if word in DOCXCOMPOSE_FUNCS:
        return DOCXCOMPOSE_FUNCS[word] + (open_paren or "")
    return match.group(0)


def DOCXCOMPOSE_SUBSTITUTE(text):
    """يترجم كلمات المكتبة في نص واحد ويُرجع المترجم."""
    if not text:
        return text
    return _DOCXCOMPOSE_TOKEN.sub(_docxcompose_replace, text)
