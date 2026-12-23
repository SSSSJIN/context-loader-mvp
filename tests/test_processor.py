import io
import unittest
import zipfile

import docx
from pptx import Presentation
from pptx.util import Inches

from engine.processor import (
    LEVEL_BASIC,
    LEVEL_NONE,
    LEVEL_STRICT,
    ContextFormatter,
)


def _build_minimal_xlsx_bytes() -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "xl/workbook.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheets><sheet name="Summary" sheetId="1" r:id="rId1"/></sheets>'
            "</workbook>",
        )
        zf.writestr(
            "xl/_rels/workbook.xml.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            "</Relationships>",
        )
        zf.writestr(
            "xl/sharedStrings.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2">'
            "<si><t>Item</t></si><si><t>Price</t></si>"
            "</sst>",
        )
        zf.writestr(
            "xl/worksheets/sheet1.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            "<sheetData>"
            '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>'
            '<row r="2"><c r="A2" t="inlineStr"><is><t>Widget</t></is></c><c r="B2"><v>5000</v></c></row>'
            "</sheetData>"
            "</worksheet>",
        )
    return buf.getvalue()


class TestContextFormatter(unittest.TestCase):
    def test_clean_text_preserves_markdown_and_punctuation(self):
        raw = "# 제목 : 테스트\n진척률: 85% / 링크: https://example.com/a?b=1\n\n\n\n| A | B |\n|---|---|\n| 1 | 2 |"
        cleaned = ContextFormatter.clean_text(raw)
        self.assertIn("# 제목 : 테스트", cleaned)
        self.assertIn("85%", cleaned)
        self.assertIn("https://example.com/a?b=1", cleaned)
        self.assertIn("| A | B |", cleaned)
        self.assertNotIn("\n\n\n", cleaned)

    def test_decode_text_bytes_cp949_and_utf8(self):
        sample = "한글 인코딩 테스트 123"
        self.assertEqual(ContextFormatter.decode_text_bytes(sample.encode("cp949")), sample)
        self.assertEqual(ContextFormatter.decode_text_bytes(sample.encode("utf-8-sig")), sample)

    def test_reversible_masking_and_rehydration(self):
        text = (
            "담당자 홍길동(hong@example.com, 010-1234-5678, 900101-1234567)이 "
            "사업자 123-45-67890으로 견적 1,500만원 및 $2,500를 보냈습니다. "
            "다시 hong@example.com 으로 회신했고 카드 4111-1111-1111-1111 사용. "
            "부품코드 1234-5678-9012-3450 은 카드가 아닙니다."
        )
        res = ContextFormatter.mask_with_audit(
            text=text,
            level=LEVEL_STRICT,
            custom_keywords="홍길동",
            reversible=True,
        )
        # Same email should reuse [EMAIL_1]
        self.assertEqual(res.masked_text.count("[EMAIL_1]"), 2)
        self.assertIn("[TERM_1]", res.masked_text)
        self.assertIn("[PHONE_1]", res.masked_text)
        self.assertIn("[RRN_1]", res.masked_text)
        self.assertIn("[BIZ_NO_1]", res.masked_text)
        self.assertIn("[CARD_1]", res.masked_text)
        # Invalid Luhn number must NOT be masked as a card
        self.assertIn("1234-5678-9012-3450", res.masked_text)
        # Amounts masked
        self.assertNotIn("1,500만원", res.masked_text)
        self.assertNotIn("$2,500", res.masked_text)
        self.assertGreaterEqual(res.counts.get("AMOUNT", 0), 2)
        # Round-trip rehydration recovers original text identically
        restored = ContextFormatter.rehydrate_text(res.masked_text, res.mapping)
        self.assertEqual(restored, text)

    def test_static_masking_backward_compat_and_longest_keyword_first(self):
        text = "AlphaCore와 Alpha가 test@test.com 으로 연락함"
        masked = ContextFormatter.apply_security_masking(
            text=text,
            level=LEVEL_BASIC,
            custom_keywords="Alpha, AlphaCore",
            mask_text="[기밀]",
        )
        self.assertEqual(masked, "[기밀]와 [기밀]가 [기밀] 으로 연락함")

    def test_level_none_only_applies_custom_keywords(self):
        text = "SecretCode 이메일 user@domain.com"
        res = ContextFormatter.mask_with_audit(text, LEVEL_NONE, custom_keywords="secretcode", reversible=True)
        self.assertIn("[TERM_1]", res.masked_text)
        self.assertIn("user@domain.com", res.masked_text)

    def test_extract_docx_preserves_document_order(self):
        d = docx.Document()
        d.add_paragraph("첫 번째 문단")
        tbl = d.add_table(rows=2, cols=2)
        tbl.cell(0, 0).text = "항목"
        tbl.cell(0, 1).text = "값|비고"
        tbl.cell(1, 0).text = "속도"
        tbl.cell(1, 1).text = "100"
        d.add_paragraph("마지막 문단")
        buf = io.BytesIO()
        d.save(buf)

        out = ContextFormatter.extract_from_docx(buf.getvalue())
        idx_first = out.index("첫 번째 문단")
        idx_table = out.index("| 항목 | 값\\|비고 |")
        idx_last = out.index("마지막 문단")
        self.assertTrue(idx_first < idx_table < idx_last)

    def test_extract_pptx_with_table_and_notes(self):
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        title = slide.shapes.title
        title.text = "슬라이드 제목"
        tbl_shape = slide.shapes.add_table(2, 2, Inches(1), Inches(2), Inches(4), Inches(1))
        tbl_shape.table.cell(0, 0).text = "ColA"
        tbl_shape.table.cell(0, 1).text = "ColB"
        tbl_shape.table.cell(1, 0).text = "X"
        tbl_shape.table.cell(1, 1).text = "Y"
        slide.notes_slide.notes_text_frame.text = "발표자 메모 내용"
        buf = io.BytesIO()
        prs.save(buf)

        out = ContextFormatter.extract_from_pptx(buf.getvalue(), include_notes=True)
        self.assertIn("[Slide 1]", out)
        self.assertIn("슬라이드 제목", out)
        self.assertIn("| ColA | ColB |", out)
        self.assertIn("발표자 메모 내용", out)

    def test_extract_csv_and_xlsx(self):
        csv_bytes = "이름,금액\n홍길동,1000원\n".encode("cp949")
        csv_out = ContextFormatter.extract_by_extension("sample.csv", csv_bytes)
        self.assertIn("| 이름 | 금액 |", csv_out)
        self.assertIn("| 홍길동 | 1000원 |", csv_out)

        xlsx_out = ContextFormatter.extract_by_extension("sample.xlsx", _build_minimal_xlsx_bytes())
        self.assertIn("[Sheet: Summary]", xlsx_out)
        self.assertIn("| Item | Price |", xlsx_out)
        self.assertIn("| Widget | 5000 |", xlsx_out)

    def test_extract_xlsx_with_openpyxl_workbook(self):
        import openpyxl

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Budget"
        ws.append(["부서", "예산"])
        ws.append(["개발팀", 12000000])
        buf = io.BytesIO()
        wb.save(buf)

        out = ContextFormatter.extract_by_extension("budget.xlsx", buf.getvalue())
        self.assertIn("[Sheet: Budget]", out)
        self.assertIn("| 부서 | 예산 |", out)
        self.assertIn("| 개발팀 | 12000000 |", out)

    def test_estimate_tokens(self):
        self.assertEqual(ContextFormatter.estimate_tokens(""), 0)
        self.assertGreater(ContextFormatter.estimate_tokens("안녕하세요 hello world"), 5)

    def test_extended_identifier_detection(self):
        text = (
            "외국인 900101-5234567, 붙여쓴 번호 9001011234567, 부품코드 1234567890123\n"
            "카드 4111111111111111 / 3782 822463 10005, 도면번호 1234-5678-9012-3456\n"
            "인터넷전화 070-1234-5678"
        )
        result = ContextFormatter.mask_with_audit(text, LEVEL_BASIC)
        self.assertEqual(result.counts.get("RRN"), 2)
        self.assertIn("1234567890123", result.masked_text)  # 날짜가 아닌 13자리 숫자는 유지
        self.assertEqual(result.counts.get("CARD"), 2)
        self.assertIn("1234-5678-9012-3456", result.masked_text)  # Luhn 불일치 유지
        self.assertEqual(result.counts.get("PHONE"), 1)
        self.assertNotIn("070-1234-5678", result.masked_text)

    def test_passport_and_driver_license_detection(self):
        text = "여권번호: M123A4567, Passport no. S12345678, 부품코드 M12345678, 운전면허 11-23-123456-78"
        result = ContextFormatter.mask_with_audit(text, LEVEL_BASIC)
        self.assertEqual(result.counts.get("PASSPORT"), 2)
        self.assertIn("부품코드 M12345678", result.masked_text)  # 키워드 없는 코드는 유지
        self.assertEqual(result.counts.get("DRIVER_LICENSE"), 1)
        restored = ContextFormatter.rehydrate_text(result.masked_text, result.mapping)
        self.assertEqual(restored, text)

    def test_same_entity_with_different_formatting_shares_token(self):
        text = "담당 010-1234-5678, 문자 01012345678, 해외 +82 10-1234-5678, 메일 Kim@Example.com / kim@example.com"
        result = ContextFormatter.mask_with_audit(text, LEVEL_BASIC)
        self.assertEqual(result.counts.get("PHONE"), 3)
        self.assertEqual([k for k in result.mapping if k.startswith("[PHONE_")], ["[PHONE_1]"])
        self.assertEqual([k for k in result.mapping if k.startswith("[EMAIL_")], ["[EMAIL_1]"])

    def test_rehydrate_tolerates_llm_token_variants(self):
        mapping = {"[EMAIL_1]": "kim@example.com", "[BIZ_NO_1]": "123-45-67890", "[TERM_12]": "가나상사"}
        llm_output = "연락 [EMAIL 1], 등록 [ biz_no-1 ], 고객 TERM_12 및 [TERM_99] 유지"
        restored = ContextFormatter.rehydrate_text(llm_output, mapping)
        self.assertIn("kim@example.com", restored)
        self.assertIn("123-45-67890", restored)
        self.assertIn("고객 가나상사", restored)
        self.assertIn("[TERM_99]", restored)


class TestMaskingFormats261224(unittest.TestCase):
    def _mask(self, text, level=LEVEL_STRICT):
        return ContextFormatter.mask_with_audit(text, level)

    def test_landline_with_parenthesized_area_code_and_country_code(self):
        for text in ("02)123-4567", "(02) 123-4567", "(031)123-4567", "+82-2-123-4567"):
            with self.subTest(text=text):
                self.assertEqual(self._mask(text, LEVEL_BASIC).masked_text, "[PHONE_1]")
        # 표기가 달라도 같은 번호는 같은 토큰
        self.assertEqual(self._mask("02-123-4567 / (02)123-4567 / +82-2-123-4567").masked_text,
                         "[PHONE_1] / [PHONE_1] / [PHONE_1]")

    def test_compound_and_unitless_korean_amounts(self):
        for text in ("1억 2천만원", "1억 2,000만원", "2.5억", "1억 2천만", "3천만원", "1,200만원"):
            with self.subTest(text=text):
                self.assertEqual(self._mask(text).masked_text, "[AMOUNT_1]")

    def test_quantities_and_serials_are_not_masked(self):
        for text in ("1억 개", "2억 건 처리", "1억 2천만 개", "3조 편성", "코드(02)", "항목 2) 100-2000"):
            with self.subTest(text=text):
                self.assertEqual(self._mask(text).masked_text, text)


if __name__ == "__main__":
    unittest.main()
