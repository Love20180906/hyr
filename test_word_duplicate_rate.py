from word_duplicate_rate import analyze_texts


def test_exact_thirteen_character_match_counts_as_duplicate():
    result = analyze_texts("甲乙丙丁戊己庚辛壬癸子丑寅X", "Y甲乙丙丁戊己庚辛壬癸子丑寅", 13)

    assert result.doc1_duplicate_chars == 13
    assert result.doc2_duplicate_chars == 13
    assert result.doc1_duplicate_rate == 13 / 14
    assert result.doc2_duplicate_rate == 13 / 14
    assert result.overall_duplicate_rate == 26 / 28


def test_shorter_than_threshold_is_not_duplicate():
    result = analyze_texts("abcdefghijkl", "abcdefghijkl", 13)

    assert result.doc1_duplicate_chars == 0
    assert result.doc2_duplicate_chars == 0
    assert result.overall_duplicate_rate == 0


def test_overlapping_windows_are_merged_into_one_long_duplicate_segment():
    result = analyze_texts("00abcdefghijklmnop99", "xxabcdefghijklmnopzz", 13)

    assert result.doc1_duplicate_chars == 16
    assert result.doc2_duplicate_chars == 16


def test_extract_docx_text_from_bytes_reads_word_document_xml():
    import io
    import zipfile

    from word_duplicate_rate import extract_docx_text_from_bytes

    xml = """<?xml version='1.0' encoding='UTF-8'?>
    <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:body><w:p><w:r><w:t>第一段</w:t><w:tab/><w:t>第二段</w:t></w:r></w:p></w:body>
    </w:document>
    """.encode()
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        archive.writestr("word/document.xml", xml)

    assert extract_docx_text_from_bytes(buffer.getvalue(), "upload.docx") == "第一段\t第二段"
