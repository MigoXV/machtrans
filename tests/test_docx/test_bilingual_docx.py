from __future__ import annotations

import json
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree

from machtrans.docx.bilingual_docx import (
    apply_translation_jsonl,
    export_translation_units,
    merge_translation_chunks,
    verify_translation_jsonl,
)
from machtrans.docx.writer import load_translation_records
from machtrans.docx.segment import split_translation_units
from machtrans.translate.schema import TranslationUnitRecord


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"w": W_NS}


CONTENT_TYPES_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
</Types>
"""


PACKAGE_RELS_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
"""


DOCUMENT_RELS_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
</Relationships>
"""


DOCUMENT_XML = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}">
  <w:body>
    <w:p>
      <w:pPr>
        <w:pStyle w:val="Heading1"/>
      </w:pPr>
      <w:r>
        <w:rPr><w:b/></w:rPr>
        <w:t>一、背景</w:t>
      </w:r>
    </w:p>
    <w:p>
      <w:r><w:t>第一句。</w:t></w:r>
      <w:r><w:t>第二句。</w:t></w:r>
    </w:p>
    <w:tbl>
      <w:tr>
        <w:tc>
          <w:p><w:r><w:t>项目</w:t></w:r></w:p>
        </w:tc>
        <w:tc>
          <w:p><w:r><w:t>说明</w:t></w:r></w:p>
        </w:tc>
      </w:tr>
    </w:tbl>
    <w:p>
      <w:r><w:br w:type="page"/></w:r>
    </w:p>
    <w:sectPr>
      <w:footerReference w:type="default" r:id="rId7"/>
    </w:sectPr>
  </w:body>
</w:document>
"""


FOOTER_XML = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="{W_NS}">
  <w:p>
    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
    <w:r><w:instrText>PAGE   \\* MERGEFORMAT</w:instrText></w:r>
    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
    <w:r><w:t>1</w:t></w:r>
    <w:r><w:fldChar w:fldCharType="end"/></w:r>
  </w:p>
</w:ftr>
"""


def test_split_translation_units_handles_titles_and_sentences() -> None:
    assert [span.text for span in split_translation_units("附录1公路工程检测参数表")] == [
        "附录1公路工程检测参数表"
    ]
    assert [span.text for span in split_translation_units("第一句。第二句。")] == [
        "第一句。",
        "第二句。",
    ]


def test_export_apply_and_verify_round_trip(tmp_path: Path) -> None:
    input_docx = tmp_path / "sample.docx"
    export_jsonl = tmp_path / "units.jsonl"
    output_docx = tmp_path / "sample_fr-zh-bilingual.docx"

    _write_sample_docx(input_docx)
    exported_count = export_translation_units(input_docx, export_jsonl)
    assert exported_count == 4

    exported_records = [json.loads(line) for line in export_jsonl.read_text(encoding="utf-8").splitlines()]
    assert TranslationUnitRecord.model_validate(exported_records[0]).unit_id == "unit-0001"
    assert exported_records[0]["sentences"] == ["一、背景"]
    assert exported_records[1]["sentences"] == ["第一句。", "第二句。"]

    for record in exported_records:
        record["fr_sentences"] = [f"FR::{sentence}" for sentence in record["sentences"]]
    export_jsonl.write_text(
        "\n".join(json.dumps(record, ensure_ascii=False) for record in exported_records) + "\n",
        encoding="utf-8",
    )

    verify_report = verify_translation_jsonl(input_docx, export_jsonl)
    assert verify_report["missing_unit_ids"] == []
    assert verify_report["mismatched_unit_ids"] == []

    result = apply_translation_jsonl(input_docx, export_jsonl, output_docx)
    assert result["unit_count"] == 4

    with ZipFile(input_docx) as input_archive, ZipFile(output_docx) as output_archive:
        assert input_archive.read("word/footer1.xml") == output_archive.read("word/footer1.xml")
        document_root = etree.fromstring(output_archive.read("word/document.xml"))

    paragraphs = document_root.xpath("./w:body/w:p", namespaces=NS)
    assert paragraphs[0].xpath(".//w:t/text()", namespaces=NS) == ["FR::一、背景", "一、背景"]
    assert len(paragraphs[0].xpath("./w:r/w:br", namespaces=NS)) == 1

    assert paragraphs[1].xpath(".//w:t/text()", namespaces=NS) == [
        "FR::第一句。",
        "第一句。",
        "FR::第二句。",
        "第二句。",
    ]
    assert len(paragraphs[1].xpath("./w:r/w:br", namespaces=NS)) == 3
    assert len(paragraphs[2].xpath(".//w:br[@w:type='page']", namespaces=NS)) == 1

    table_paragraphs = document_root.xpath("./w:body/w:tbl/w:tr/w:tc/w:p", namespaces=NS)
    assert table_paragraphs[0].xpath(".//w:t/text()", namespaces=NS) == ["FR::项目", "项目"]
    assert table_paragraphs[1].xpath(".//w:t/text()", namespaces=NS) == ["FR::说明", "说明"]


def test_merge_translation_chunks(tmp_path: Path) -> None:
    chunks_dir = tmp_path / "chunks"
    output_jsonl = tmp_path / "merged.jsonl"
    chunks_dir.mkdir()
    (chunks_dir / "chunk_002.jsonl").write_text('{"unit_id":"unit-0002"}\n\n', encoding="utf-8")
    (chunks_dir / "chunk_001.jsonl").write_text('{"unit_id":"unit-0001"}\n', encoding="utf-8")

    result = merge_translation_chunks(chunks_dir, output_jsonl)

    assert result == {"chunk_count": 2, "line_count": 2}
    assert output_jsonl.read_text(encoding="utf-8").splitlines() == [
        '{"unit_id":"unit-0001"}',
        '{"unit_id":"unit-0002"}',
    ]


def test_load_translation_records_validates_intermediate_jsonl(tmp_path: Path) -> None:
    translations_jsonl = tmp_path / "translations.jsonl"
    translations_jsonl.write_text(
        json.dumps(
            {
                "unit_id": "unit-0001",
                "location": "body/p[0]",
                "raw_text": "原文",
                "sentences": ["原文"],
                "sentence_spans": [{"start": 0, "end": 2, "text": "原文"}],
                "fr_sentences": "Texte source",
            },
            ensure_ascii=False,
        )
        + "\n",
        encoding="utf-8",
    )

    try:
        load_translation_records(translations_jsonl)
    except ValueError as exc:
        assert "invalid translation record" in str(exc)
    else:
        raise AssertionError("Expected invalid translation JSONL to fail validation")


def _write_sample_docx(output_path: Path) -> None:
    with ZipFile(output_path, "w", compression=ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", CONTENT_TYPES_XML)
        archive.writestr("_rels/.rels", PACKAGE_RELS_XML)
        archive.writestr("word/document.xml", DOCUMENT_XML)
        archive.writestr("word/_rels/document.xml.rels", DOCUMENT_RELS_XML)
        archive.writestr("word/footer1.xml", FOOTER_XML)
