from __future__ import annotations

import csv
import io
import re
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field

import docx
from docx.table import Table as DocxTable
from docx.text.paragraph import Paragraph as DocxParagraph
from pptx import Presentation

try:
    import pypdf as _pdf_lib
except ImportError:
    import PyPDF2 as _pdf_lib


LEVEL_NONE = "Level 0 (마스킹 없음)"
LEVEL_BASIC = "Level 1 (기본: 개인정보/연락처/식별번호)"
LEVEL_STRICT = "Level 2 (강력: 금액/단가 포함)"

# Legacy UI label aliases for backward compatibility
_LEVEL_BASIC_ALIASES = {LEVEL_BASIC, "Level 1 (기본: 전화번호/이메일)"}
_LEVEL_STRICT_ALIASES = {LEVEL_STRICT, "Level 2 (강력: 금액/단가 포함)"}


@dataclass
class MaskingResult:
    masked_text: str
    counts: dict[str, int] = field(default_factory=dict)
    mapping: dict[str, str] = field(default_factory=dict)

    @property
    def total_masked(self) -> int:
        return sum(self.counts.values())


def _is_valid_luhn(number_str: str) -> bool:
    digits = [int(ch) for ch in number_str if ch.isdigit()]
    if len(digits) < 13 or len(digits) > 19:
        return False
    checksum = 0
    parity = len(digits) % 2
    for idx, d in enumerate(digits):
        if idx % 2 == parity:
            d *= 2
            if d > 9:
                d -= 9
        checksum += d
    return checksum % 10 == 0


def _is_valid_rrn_date(value: str) -> bool:
    """주민·외국인등록번호 앞 6자리(YYMMDD)가 실제 날짜 범위인지 확인해 일반 13자리 숫자 오탐을 줄입니다."""
    digits = re.sub(r"\D", "", value)
    if len(digits) != 13:
        return False
    month, day = int(digits[2:4]), int(digits[4:6])
    return 1 <= month <= 12 and 1 <= day <= 31


_DIGIT_NORMALIZED_CATEGORIES = {"PHONE", "CARD", "RRN", "BIZ_NO", "PASSPORT", "DRIVER_LICENSE"}


def _normalize_entity(category: str, value: str) -> str:
    """하이픈·공백·대소문자 표기만 다른 같은 대상이 같은 토큰을 받도록 비교용 키를 정규화합니다."""
    if category == "PHONE":
        digits = re.sub(r"\D", "", value)
        return "0" + digits[2:] if digits.startswith("82") else digits
    if category in _DIGIT_NORMALIZED_CATEGORIES:
        return re.sub(r"[\s\-.]", "", value).upper()
    if category == "EMAIL":
        return value.lower()
    return value


def _escape_md_cell(text: str) -> str:
    cleaned = re.sub(r"\s+", " ", (text or "").replace("\r", " ").replace("\n", " ")).strip()
    return cleaned.replace("|", "\\|")


def _rows_to_markdown_table(rows: list[list[str]]) -> str:
    non_empty = [r for r in rows if any((c or "").strip() for c in r)]
    if not non_empty:
        return ""
    max_cols = max(len(r) for r in non_empty)
    lines: list[str] = []
    for row_idx, row in enumerate(non_empty):
        padded = list(row) + [""] * (max_cols - len(row))
        cells = [_escape_md_cell(c) for c in padded]
        lines.append("| " + " | ".join(cells) + " |")
        if row_idx == 0:
            lines.append("|" + "|".join(["---"] * max_cols) + "|")
    return "\n" + "\n".join(lines) + "\n"


class ContextFormatter:
    """텍스트 데이터의 가독성을 높이고 보안 마스킹 및 가역적 복원을 제공하는 모듈입니다."""

    @staticmethod
    def decode_text_bytes(file_bytes: bytes) -> str:
        """UTF-8, CP949, EUC-KR, UTF-16 등 다양한 인코딩을 안전하게 디코딩합니다."""
        if not file_bytes:
            return ""
        for enc in ("utf-8-sig", "utf-8", "cp949", "euc-kr", "utf-16"):
            try:
                return file_bytes.decode(enc)
            except UnicodeDecodeError:
                continue
        return file_bytes.decode("utf-8", errors="replace")

    @staticmethod
    def clean_text(text: str) -> str:
        """마크다운 구조와 특수기호(:, /, %, #, 통화기호 등)를 보존하면서 노이즈만 정제합니다."""
        if not text:
            return ""
        text = text.replace("\r\n", "\n").replace("\r", "\n")
        # Remove non-printable control characters except newline and tab
        text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", text)
        # Normalize horizontal spaces per line while preserving markdown tables and headings
        cleaned_lines = []
        for line in text.split("\n"):
            stripped = re.sub(r"[ \t]+", " ", line).strip()
            cleaned_lines.append(stripped)
        text = "\n".join(cleaned_lines)
        text = re.sub(r"\n{3,}", "\n\n", text)
        return text.strip()

    @staticmethod
    def estimate_tokens(text: str) -> int:
        """한국어와 영문 혼합 텍스트의 LLM 토큰 수를 추정합니다."""
        if not text:
            return 0
        ko_chars = len(re.findall(r"[가-힣]", text))
        other_chars = len(text) - ko_chars
        # Approximate: Korean ~0.65 token/char, ASCII/English ~0.25 token/char
        return max(1, int(round(ko_chars * 0.65 + other_chars * 0.25)))

    @staticmethod
    def mask_with_audit(
        text: str,
        level: str,
        custom_keywords: str = "",
        mask_text: str = "[기밀]",
        reversible: bool = True,
        case_insensitive_keywords: bool = True,
    ) -> MaskingResult:
        """
        민감정보를 탐지·마스킹하고 카테고리별 건수와 로컬 복원용 매핑 테이블을 반환합니다.
        reversible=True이면 [EMAIL_1], [AMOUNT_1] 등 가역적 플레이스홀더를 사용합니다.
        """
        if not text:
            return MaskingResult(masked_text="", counts={}, mapping={})

        counts: dict[str, int] = {}
        mapping: dict[str, str] = {}
        reverse_lookup: dict[tuple[str, str], str] = {}
        type_seq: dict[str, int] = {}

        def _allocate_token(category: str, original: str) -> str:
            counts[category] = counts.get(category, 0) + 1
            if not reversible:
                return mask_text
            key = (category, _normalize_entity(category, original))
            if key not in reverse_lookup:
                type_seq[category] = type_seq.get(category, 0) + 1
                placeholder = f"[{category}_{type_seq[category]}]"
                reverse_lookup[key] = placeholder
                mapping[placeholder] = original
            return reverse_lookup[key]

        def _sub_pattern(current_text: str, pattern: str, category: str, flags: int = 0, validator=None) -> str:
            def _repl(match: re.Match) -> str:
                val = match.group(0)
                if validator is not None and not validator(val):
                    return val
                return _allocate_token(category, val)

            return re.sub(pattern, _repl, current_text, flags=flags)

        result_text = text

        # 1. 수동 키워드 마스킹 (긴 키워드 우선 적용해 부분 치환 충돌 방지)
        if custom_keywords:
            keywords = sorted(
                {k.strip() for k in custom_keywords.split(",") if k.strip()},
                key=len,
                reverse=True,
            )
            kw_flags = re.IGNORECASE if case_insensitive_keywords else 0
            for kw in keywords:
                result_text = _sub_pattern(result_text, re.escape(kw), "TERM", flags=kw_flags)

        if level == LEVEL_NONE:
            return MaskingResult(masked_text=result_text, counts=counts, mapping=mapping)

        is_basic_or_above = level in _LEVEL_BASIC_ALIASES or level in _LEVEL_STRICT_ALIASES
        is_strict = level in _LEVEL_STRICT_ALIASES

        # 2. Level 1 & 2: 개인정보 및 식별번호 마스킹
        if is_basic_or_above:
            # 이메일
            result_text = _sub_pattern(
                result_text,
                r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}",
                "EMAIL",
            )
            # 주민등록번호·외국인등록번호 (뒷자리 첫 숫자 1~8, 하이픈 생략 허용, 앞 6자리 날짜 검증)
            result_text = _sub_pattern(
                result_text,
                r"(?<!\d)\d{6}[-\s]?[1-8]\d{6}(?!\d)",
                "RRN",
                validator=_is_valid_rrn_date,
            )
            # 운전면허번호 (지역 2자리-2자리-6자리-2자리, 하이픈 형식만: Microsoft Purview SIT 정의 기준)
            result_text = _sub_pattern(
                result_text,
                r"(?<!\d)(?:1[1-9]|2[0-6]|28)-\d{2}-\d{6}-\d{2}(?!\d)",
                "DRIVER_LICENSE",
            )
            # 여권번호 (구형 M12345678, 신형 M123A4567). 부품코드 오탐 방지를 위해 '여권/passport' 키워드 뒤 15자 이내만
            passport_pattern = re.compile(
                r"((?:여권|passport)[^\n]{0,15}?)(?<![A-Za-z0-9])([MSROD](?:\d{8}|\d{3}[A-Z]\d{4}))(?![A-Za-z0-9])",
                re.IGNORECASE,
            )
            result_text = passport_pattern.sub(
                lambda m: m.group(1) + _allocate_token("PASSPORT", m.group(2).upper()), result_text
            )
            # 사업자등록번호 (3-2-5)
            result_text = _sub_pattern(
                result_text,
                r"(?<!\d)\d{3}-\d{2}-\d{5}(?!\d)",
                "BIZ_NO",
            )
            # 신용카드번호 (Luhn 체크섬 검증으로 일반 부품번호 오탐 방지)
            # 16자리(구분자 생략 허용, 주요 브랜드 시작 숫자 3~6)와 15자리 AMEX(4-6-5)
            result_text = _sub_pattern(
                result_text,
                r"(?<!\d)(?:[3-6]\d{3}[-\s]?(?:\d{4}[-\s]?){2}\d{4}|3[47]\d{2}[-\s]?\d{6}[-\s]?\d{5})(?!\d)",
                "CARD",
                validator=_is_valid_luhn,
            )
            # 휴대전화·유선전화(+82 국가번호 허용), 괄호 지역번호 "02)"·"(02)", 인터넷전화(070), 안심번호(050X)
            result_text = _sub_pattern(
                result_text,
                r"(?<![\d+])(?:(?:\+82[-\s.]?|0)1[016789][-\s.]?\d{3,4}[-\s.]?\d{4}"
                r"|\(?0(?:2|[3-6]\d|70|50\d)\)[-\s.]?\d{3,4}[-\s.]?\d{4}"
                r"|(?:\+82[-\s.]?(?:2|[3-6]\d|70)|0(?:2|[3-6]\d|70|50\d))[-\s.]\d{3,4}[-\s.]\d{4})(?!\d)",
                "PHONE",
            )

        # 3. Level 2: 비즈니스 금액 및 단가 마스킹
        if is_strict:
            # 통화 기호/코드 선행 금액 ($, ₩, €, ¥, USD, KRW, EUR)
            result_text = _sub_pattern(
                result_text,
                r"(?:[\$₩€¥]|(?:USD|KRW|EUR|JPY)\s*)\s*[0-9][0-9,\.]*(?:\s*[천백십만억조KMBkmb])?",
                "AMOUNT",
            )
            # 숫자 + 한글/외화 단위 금액 ("1억 2천만원"처럼 띄어 쓴 복합 금액은 한 덩어리로)
            result_text = _sub_pattern(
                result_text,
                r"(?<!\d)(?:[0-9][0-9,\.]*\s*[천백십만억조]+\s*)*[0-9][0-9,\.]*(?:\s*[천백십만억조])*\s*(?:백만원|천만원|천원|만원|억원|원|달러|유로|USD|KRW|EUR)(?![가-힣a-zA-Z])",
                "AMOUNT",
            )
            # '원'을 생략한 억 단위 금액 (2.5억, 1억 2천만). 수량 단위가 뒤따르면 제외
            result_text = _sub_pattern(
                result_text,
                r"(?<![\d.,])[0-9][0-9,\.]*\s*억(?:\s*[0-9][0-9,\.]*\s*[천백십]?\s*만)?"
                r"(?!\s*(?:[0-9천백십만]|개|명|건|회|대|톤|주|배|년|장|병|정))",
                "AMOUNT",
            )

        return MaskingResult(masked_text=result_text, counts=counts, mapping=mapping)

    @staticmethod
    def apply_security_masking(
        text: str,
        level: str,
        custom_keywords: str = "",
        mask_text: str = "[기밀]",
    ) -> str:
        """하위 호환용 정적 마스킹 래퍼입니다."""
        return ContextFormatter.mask_with_audit(
            text=text,
            level=level,
            custom_keywords=custom_keywords,
            mask_text=mask_text,
            reversible=False,
        ).masked_text

    @staticmethod
    def rehydrate_text(text: str, mapping: dict[str, str]) -> str:
        """LLM 응답 속 가역적 플레이스홀더([TERM_1] 등)를 로컬 매핑 테이블로 원복합니다."""
        if not text or not mapping:
            return text
        restored = text
        for placeholder in sorted(mapping.keys(), key=len, reverse=True):
            restored = restored.replace(placeholder, mapping[placeholder])

        # LLM이 토큰 모양을 바꾼 경우([EMAIL 1], [ email-1 ], 괄호 없는 EMAIL_1) 보조 복원
        canonical = {}
        for placeholder, original in mapping.items():
            m = re.fullmatch(r"\[([A-Z_]+?)_(\d+)\]", placeholder)
            if m:
                canonical[(m.group(1), m.group(2))] = original
        if not canonical:
            return restored
        categories = "|".join(sorted({re.escape(c) for c, _ in canonical}, key=len, reverse=True))
        variant = re.compile(
            rf"\[\s*({categories})[\s_\-]*(\d+)\s*\]|(?<![A-Za-z0-9_])({categories})_(\d+)(?![A-Za-z0-9_])",
            re.IGNORECASE,
        )

        def _variant_repl(match: re.Match) -> str:
            cat = (match.group(1) or match.group(3)).upper()
            num = match.group(2) or match.group(4)
            return canonical.get((cat, num), match.group(0))

        return variant.sub(_variant_repl, restored)

    @staticmethod
    def _parse_pptx_table(shape) -> str:
        """PPTX 내의 표를 Markdown 형식으로 변환합니다."""
        rows = [[cell.text for cell in row.cells] for row in shape.table.rows]
        return _rows_to_markdown_table(rows)

    @staticmethod
    def _extract_pptx_shapes(shapes) -> list[str]:
        """그룹 도형 내부까지 재귀적으로 탐색해 텍스트와 표를 추출합니다."""
        extracted: list[str] = []
        for shape in shapes:
            if getattr(shape, "has_table", False):
                md_table = ContextFormatter._parse_pptx_table(shape)
                if md_table.strip():
                    extracted.append(md_table)
            elif hasattr(shape, "shapes"):
                extracted.extend(ContextFormatter._extract_pptx_shapes(shape.shapes))
            elif getattr(shape, "has_text_frame", False):
                text = (shape.text or "").strip()
                if text:
                    extracted.append(text)
        return extracted

    @staticmethod
    def extract_from_pptx(file_bytes: bytes, include_notes: bool = True) -> str:
        """슬라이드 번호, 그룹 도형, 표(마크다운), 발표자 노트를 포함해 텍스트를 추출합니다."""
        try:
            prs = Presentation(io.BytesIO(file_bytes))
            text_runs: list[str] = []

            for i, slide in enumerate(prs.slides, 1):
                slide_parts = ContextFormatter._extract_pptx_shapes(slide.shapes)
                if include_notes and slide.has_notes_slide:
                    notes_frame = slide.notes_slide.notes_text_frame
                    if notes_frame and notes_frame.text.strip():
                        slide_parts.append(f"[Slide {i} Notes]\n{notes_frame.text.strip()}")

                if slide_parts:
                    text_runs.append(f"\n\n[Slide {i}]\n" + "\n".join(slide_parts))

            return ContextFormatter.clean_text("".join(text_runs))
        except Exception as e:
            return f"PPTX 텍스트 추출 중 오류가 발생했습니다: {e}"

    @staticmethod
    def extract_from_docx(file_bytes: bytes) -> str:
        """DOCX에서 단락과 표(마크다운)를 문서 원문 순서대로 추출합니다."""
        try:
            doc = docx.Document(io.BytesIO(file_bytes))
            text_runs: list[str] = []

            if hasattr(doc, "iter_inner_content"):
                for block in doc.iter_inner_content():
                    if isinstance(block, DocxParagraph):
                        if block.text.strip():
                            text_runs.append(block.text.strip())
                    elif isinstance(block, DocxTable):
                        rows = [[cell.text for cell in row.cells] for row in block.rows]
                        md_table = _rows_to_markdown_table(rows)
                        if md_table.strip():
                            text_runs.append(md_table)
            else:
                for paragraph in doc.paragraphs:
                    if paragraph.text.strip():
                        text_runs.append(paragraph.text.strip())
                for table in doc.tables:
                    rows = [[cell.text for cell in row.cells] for row in table.rows]
                    md_table = _rows_to_markdown_table(rows)
                    if md_table.strip():
                        text_runs.append(md_table)

            return ContextFormatter.clean_text("\n".join(text_runs))
        except Exception as e:
            return f"DOCX 텍스트 추출 중 오류가 발생했습니다: {e}"

    @staticmethod
    def extract_from_pdf(file_bytes: bytes) -> str:
        """PDF에서 페이지 번호와 함께 텍스트를 추출하며 스캔본(텍스트 없음) 여부를 안내합니다."""
        try:
            reader = _pdf_lib.PdfReader(io.BytesIO(file_bytes))
            text_runs: list[str] = []
            for i, page in enumerate(reader.pages, 1):
                extracted_text = page.extract_text() or ""
                if extracted_text.strip():
                    text_runs.append(f"\n\n[Page {i}]\n" + extracted_text)
            if not text_runs:
                return "[주의] 추출 가능한 텍스트가 없습니다. 스캔 이미지 기반 PDF일 수 있습니다."
            return ContextFormatter.clean_text("".join(text_runs))
        except Exception as e:
            return f"PDF 텍스트 추출 중 오류가 발생했습니다: {e}"

    @staticmethod
    def extract_from_csv(file_bytes: bytes) -> str:
        """CSV 파일을 마크다운 표로 변환합니다."""
        try:
            decoded = ContextFormatter.decode_text_bytes(file_bytes)
            reader = csv.reader(io.StringIO(decoded))
            rows = list(reader)
            return ContextFormatter.clean_text(_rows_to_markdown_table(rows))
        except Exception as e:
            return f"CSV 텍스트 추출 중 오류가 발생했습니다: {e}"

    @staticmethod
    def extract_from_xlsx(file_bytes: bytes) -> str:
        """XLSX 시트 데이터를 마크다운 표로 추출합니다(openpyxl 우선, 표준 라이브러리 XML 폴백)."""
        try:
            try:
                import openpyxl  # type: ignore

                wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
                sections: list[str] = []
                for sheet_name in wb.sheetnames:
                    ws = wb[sheet_name]
                    rows = [["" if v is None else str(v) for v in row] for row in ws.iter_rows(values_only=True)]
                    md_table = _rows_to_markdown_table(rows)
                    if md_table.strip():
                        sections.append(f"\n\n[Sheet: {sheet_name}]{md_table}")
                wb.close()
                return ContextFormatter.clean_text("".join(sections))
            except Exception:
                return ContextFormatter._extract_xlsx_stdlib(file_bytes)
        except Exception as e:
            return f"XLSX 텍스트 추출 중 오류가 발생했습니다: {e}"

    @staticmethod
    def _extract_xlsx_stdlib(file_bytes: bytes) -> str:
        """외부 패키지 없이 표준 라이브러리(zipfile + ElementTree)로 XLSX 시트를 파싱합니다."""
        ns = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        with zipfile.ZipFile(io.BytesIO(file_bytes)) as zf:
            shared_strings: list[str] = []
            if "xl/sharedStrings.xml" in zf.namelist():
                ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
                for si in ss_root.findall("main:si", ns):
                    parts = [t.text or "" for t in si.findall(".//main:t", ns)]
                    shared_strings.append("".join(parts))

            sheet_entries: list[tuple[str, str]] = []
            if "xl/workbook.xml" in zf.namelist() and "xl/_rels/workbook.xml.rels" in zf.namelist():
                wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
                rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
                rel_map = {
                    rel.attrib.get("Id", ""): rel.attrib.get("Target", "")
                    for rel in rels_root
                    if rel.attrib.get("Id")
                }
                for sheet in wb_root.findall(".//main:sheet", ns):
                    name = sheet.attrib.get("name", "Sheet")
                    rel_id = sheet.attrib.get(
                        "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id", ""
                    )
                    target = rel_map.get(rel_id, "")
                    if target:
                        target_path = target.lstrip("/")
                        if not target_path.startswith("xl/"):
                            target_path = "xl/" + target_path
                        if target_path in zf.namelist():
                            sheet_entries.append((name, target_path))

            if not sheet_entries:
                sheet_entries = [
                    (f"Sheet{idx}", p)
                    for idx, p in enumerate(sorted(n for n in zf.namelist() if n.startswith("xl/worksheets/sheet")), 1)
                ]

            sections: list[str] = []
            for sheet_name, sheet_path in sheet_entries:
                ws_root = ET.fromstring(zf.read(sheet_path))
                rows: list[list[str]] = []
                for row_el in ws_root.findall(".//main:sheetData/main:row", ns):
                    row_vals: list[str] = []
                    for cell in row_el.findall("main:c", ns):
                        c_type = cell.attrib.get("t", "")
                        if c_type == "inlineStr":
                            val = "".join(t.text or "" for t in cell.findall(".//main:t", ns))
                        else:
                            v_el = cell.find("main:v", ns)
                            raw_val = v_el.text if v_el is not None and v_el.text is not None else ""
                            if c_type == "s" and raw_val.isdigit():
                                idx = int(raw_val)
                                val = shared_strings[idx] if 0 <= idx < len(shared_strings) else raw_val
                            else:
                                val = raw_val
                        row_vals.append(val)
                    rows.append(row_vals)
                md_table = _rows_to_markdown_table(rows)
                if md_table.strip():
                    sections.append(f"\n\n[Sheet: {sheet_name}]{md_table}")
            return ContextFormatter.clean_text("".join(sections))

    @staticmethod
    def extract_by_extension(file_name: str, file_bytes: bytes, include_pptx_notes: bool = True) -> str:
        """파일 확장자에 따라 적절한 추출기를 호출합니다."""
        ext = file_name.rsplit(".", 1)[-1].lower() if "." in file_name else ""
        if ext == "pptx":
            return ContextFormatter.extract_from_pptx(file_bytes, include_notes=include_pptx_notes)
        if ext == "pdf":
            return ContextFormatter.extract_from_pdf(file_bytes)
        if ext == "docx":
            return ContextFormatter.extract_from_docx(file_bytes)
        if ext == "csv":
            return ContextFormatter.extract_from_csv(file_bytes)
        if ext == "xlsx":
            return ContextFormatter.extract_from_xlsx(file_bytes)
        return ContextFormatter.clean_text(ContextFormatter.decode_text_bytes(file_bytes))
