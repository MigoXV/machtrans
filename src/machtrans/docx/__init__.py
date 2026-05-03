def export_translation_units(*args, **kwargs):
    from machtrans.docx.bilingual_docx import export_translation_units as impl

    return impl(*args, **kwargs)


def apply_translation_jsonl(*args, **kwargs):
    from machtrans.docx.bilingual_docx import apply_translation_jsonl as impl

    return impl(*args, **kwargs)


def verify_translation_jsonl(*args, **kwargs):
    from machtrans.docx.bilingual_docx import verify_translation_jsonl as impl

    return impl(*args, **kwargs)


def make_default_output_path(*args, **kwargs):
    from machtrans.docx.bilingual_docx import make_default_output_path as impl

    return impl(*args, **kwargs)


def merge_translation_chunks(*args, **kwargs):
    from machtrans.docx.bilingual_docx import merge_translation_chunks as impl

    return impl(*args, **kwargs)


__all__ = [
    "apply_translation_jsonl",
    "export_translation_units",
    "make_default_output_path",
    "merge_translation_chunks",
    "verify_translation_jsonl",
]
