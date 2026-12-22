import streamlit as st
try:
    from config.settings import APP_TITLE
except ImportError:  # config/settings.py는 .gitignore 대상이라 새로 받은 저장소에는 없음
    APP_TITLE = "Context Loader MVP 🚀"
from engine.processor import (
    LEVEL_BASIC,
    LEVEL_NONE,
    LEVEL_STRICT,
    ContextFormatter,
)


CATEGORY_LABELS = {
    "TERM": "수동 키워드",
    "EMAIL": "이메일",
    "PHONE": "전화번호",
    "RRN": "주민등록번호",
    "BIZ_NO": "사업자등록번호",
    "CARD": "신용카드번호",
    "AMOUNT": "금액/단가",
}


def render_ui():
    st.set_page_config(page_title=APP_TITLE, layout="wide")
    st.header(f"🚀 {APP_TITLE}")
    st.caption("로컬 전용 문서 정제 및 민감정보 가역적 마스킹(Detect -> Pseudonymize -> Rehydrate) 도구")

    # --- 사이드바 보안 설정 ---
    st.sidebar.header("🛡️ 보안 설정 (Security Settings)")
    security_level = st.sidebar.radio(
        "자동 마스킹 레벨을 선택하세요:",
        (LEVEL_NONE, LEVEL_BASIC, LEVEL_STRICT),
        index=1,
    )
    st.sidebar.caption("※ Level 1 : 이메일/전화/주민·외국인등록·여권·운전면허·사업자·카드번호 | Level 2 : 금액/단가 포함")

    masking_mode = st.sidebar.radio(
        "마스킹 방식:",
        ("가역적 토큰화 ([EMAIL_1] 등, 복원 가능)", "일괄 블라인드 ([기밀])"),
        index=0,
    )
    reversible = masking_mode.startswith("가역적")

    st.sidebar.markdown("---")
    st.sidebar.subheader("✍️ 수동 키워드 블라인드")
    custom_keywords = st.sidebar.text_input(
        "가리고 싶은 특정 단어 (쉼표로 구분)",
        placeholder="예: 프로젝트A, 내부코드, 홍길동",
    )
    case_insensitive = st.sidebar.checkbox("수동 키워드 대소문자 무시", value=True)
    mask_text = st.sidebar.text_input(
        "일괄 블라인드 대체 텍스트",
        value="[기밀]",
        disabled=reversible,
    )

    st.sidebar.markdown("---")
    include_pptx_notes = st.sidebar.checkbox("PPTX 발표자 노트 포함", value=True)

    if "cleaned_context" not in st.session_state:
        st.session_state.cleaned_context = ""
    if "masking_counts" not in st.session_state:
        st.session_state.masking_counts = {}
    if "masking_map" not in st.session_state:
        st.session_state.masking_map = {}

    tab_clean, tab_restore = st.tabs(["📄 문서 정제 및 마스킹", "🔁 LLM 응답 로컬 복원"])

    with tab_clean:
        uploaded_files = st.file_uploader(
            "분석할 파일을 업로드하세요 (TXT, MD, PPTX, PDF, DOCX, CSV, XLSX — 다중 선택 가능)",
            type=["txt", "md", "pptx", "pdf", "docx", "csv", "xlsx"],
            accept_multiple_files=True,
        )

        if uploaded_files:
            if st.button("데이터 정제 시작", type="primary"):
                with st.spinner("파일을 분석하고 문맥을 정제하는 중입니다..."):
                    combined_sections = []
                    for uf in uploaded_files:
                        raw_bytes = uf.read()
                        extracted = ContextFormatter.extract_by_extension(
                            uf.name,
                            raw_bytes,
                            include_pptx_notes=include_pptx_notes,
                        )
                        if len(uploaded_files) > 1:
                            combined_sections.append(f"=== [File: {uf.name}] ===\n{extracted}")
                        else:
                            combined_sections.append(extracted)

                    merged_text = "\n\n".join(combined_sections)
                    mask_result = ContextFormatter.mask_with_audit(
                        text=merged_text,
                        level=security_level,
                        custom_keywords=custom_keywords,
                        mask_text=mask_text,
                        reversible=reversible,
                        case_insensitive_keywords=case_insensitive,
                    )

                    st.session_state.cleaned_context = mask_result.masked_text
                    st.session_state.masking_counts = mask_result.counts
                    st.session_state.masking_map = mask_result.mapping
                    st.success(
                        f"✅ 문맥 정제 완료! ({security_level.split(' ')[0]} / 총 {mask_result.total_masked}건 마스킹)"
                    )

        if st.session_state.cleaned_context:
            st.subheader("✅ 정제된 문맥 (Context)")

            estimated_tokens = ContextFormatter.estimate_tokens(st.session_state.cleaned_context)
            total_masked = sum(st.session_state.masking_counts.values())
            st.caption(
                f"예상 토큰 수 : 약 {estimated_tokens:,} 토큰 | "
                f"문자 수 : {len(st.session_state.cleaned_context):,}자 | "
                f"마스킹 건수 : {total_masked}건"
            )

            if st.session_state.masking_counts:
                summary_parts = [
                    f"{CATEGORY_LABELS.get(k, k)} {v}건"
                    for k, v in st.session_state.masking_counts.items()
                ]
                st.info("마스킹 감사 요약 : " + " / ".join(summary_parts))

            st.text_area("결과 복사하기", st.session_state.cleaned_context, height=400)

            col1, col2 = st.columns(2)
            with col1:
                st.download_button(
                    label="📥 .txt 파일로 다운로드",
                    data=st.session_state.cleaned_context,
                    file_name="cleaned_context.txt",
                    mime="text/plain",
                )
            with col2:
                st.download_button(
                    label="📥 .md 파일로 다운로드",
                    data=st.session_state.cleaned_context,
                    file_name="cleaned_context.md",
                    mime="text/markdown",
                )

    with tab_restore:
        st.subheader("🔁 LLM 응답 로컬 복원 (Rehydration)")
        st.caption(
            "가역적 토큰화 모드로 정제한 문서를 LLM에 입력한 뒤, 돌아온 답변을 아래에 붙여넣으면 "
            "플레이스홀더([TERM_1], [AMOUNT_1] 등)를 로컬 메모리에서만 원문으로 되돌립니다."
        )

        if not st.session_state.masking_map:
            st.warning("현재 세션에 저장된 가역적 매핑 테이블이 없습니다. 먼저 '가역적 토큰화' 모드로 문서를 정제하세요.")
        else:
            st.success(f"현재 세션 복원 매핑 준비 완료 : 고유 항목 {len(st.session_state.masking_map)}개")
            llm_response = st.text_area("LLM 응답 붙여넣기", height=220, placeholder="여기에 LLM이 생성한 답변을 붙여넣으세요...")
            if st.button("원문으로 복원하기", type="primary"):
                restored = ContextFormatter.rehydrate_text(llm_response, st.session_state.masking_map)
                st.text_area("복원된 최종 텍스트", restored, height=260)
                st.download_button(
                    label="📥 복원 결과 .md 다운로드",
                    data=restored,
                    file_name="restored_response.md",
                    mime="text/markdown",
                )
