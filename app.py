import streamlit as st
from google import genai
from google.genai import types
import pypdf
import docx
import zipfile
import xml.etree.ElementTree as ET

# ---------------------------------------------------------
# 1. 유틸리티 함수 (파일 텍스트 추출 & 나이스 바이트 계산)
# ---------------------------------------------------------

def extract_text_from_file(uploaded_file):
    """업로드된 파일(PDF, DOCX, HWPX, TXT)에서 텍스트를 추출합니다."""
    file_ext = uploaded_file.name.split('.')[-1].lower()
    text = ""
    
    try:
        if file_ext == "txt":
            text = uploaded_file.read().decode("utf-8")
            
        elif file_ext == "pdf":
            reader = pypdf.PdfReader(uploaded_file)
            for page in reader.pages:
                extracted = page.extract_text()
                if extracted:
                    text += extracted + "\n"
                    
        elif file_ext == "docx":
            doc = docx.Document(uploaded_file)
            for para in doc.paragraphs:
                text += para.text + "\n"
                
        elif file_ext == "hwpx":
            # HWPX는 ZIP 압축된 XML 구조이므로 내장 라이브러리로 추출 가능
            with zipfile.ZipFile(uploaded_file, 'r') as z:
                for filename in sorted(z.namelist()):
                    if filename.startswith('Contents/section') and filename.endswith('.xml'):
                        xml_content = z.read(filename)
                        root = ET.fromstring(xml_content)
                        for elem in root.iter():
                            if (elem.tag.endswith('}t') or elem.tag == 't') and elem.text:
                                text += elem.text
                        text += "\n"
        else:
            return f"[지원하지 않는 파일 형식: {uploaded_file.name}]"
            
    except Exception as e:
        return f"[파일 읽기 오류 ({uploaded_file.name}): {str(e)}]"
        
    return text.strip()

def calculate_neis_bytes(text):
    """나이스(NEIS) 기준 바이트 계산 (한글 3B, 영문/숫자/기호/공백 1B, 줄바꿈 2B)"""
    byte_count = 0
    for char in text:
        if char == '\n':
            byte_count += 2
        elif ord(char) > 127:
            byte_count += 3
        else:
            byte_count += 1
    return byte_count

# ---------------------------------------------------------
# 2. Streamlit 웹 화면 구성
# ---------------------------------------------------------

st.set_page_config(page_title="고등학교 창체 특기사항 초안 생성기", layout="wide")

st.title("📝 고등학교 창체 특기사항 초안 작성 도우미")
st.caption("학생 보고서와 교사 관찰 내용을 바탕으로 나이스(NEIS) 기재 요령에 맞는 초안을 생성합니다.")

# 사이드바: 설정 및 API 키 입력
with st.sidebar:
    st.header("⚙️ 설정")
    api_key = st.text_input("Gemini API Key 입력", type="password", help="Google AI Studio에서 발급받은 키를 입력하세요.")
    
    area = st.selectbox(
        "창체 영역 선택",
        ["자율활동", "동아리활동", "진로활동"]
    )
    
    # 영역별 최대 바이트 설정
    max_bytes = 2100 if area == "진로활동" else 1500
    target_chars = st.slider(
        "목표 글자 수 (공백 포함 대략치)",
        min_value=150,
        max_value=700 if area == "진로활동" else 500,
        value=450 if area != "진로활동" else 600,
        step=50
    )
    
    st.divider()
    st.warning(
        "**🔒 개인정보 보호 주의**\n\n"
        "외부 AI API를 사용하므로 학생의 **실명, 학번, 전화번호 등 개인정보는 입력하지 마시고** "
        "비식별화하여 사용해 주세요."
    )

# 메인 화면: 좌측(입력) / 우측(결과) 2단 구성
col1, col2 = st.columns([1, 1])

with col1:
    st.subheader("1. 학생 활동 자료 입력")
    
    career_interest = st.text_input("학생 희망 진로 / 관심 분야 (선택)", placeholder="예: 컴퓨터공학, 생명과학, 경영학, 간호학 등")
    
    uploaded_files = st.file_uploader(
        "학생 보고서 / 소감문 파일 업로드 (복수 선택 가능)",
        type=["pdf", "docx", "hwpx", "txt"],
        accept_multiple_files=True,
        help="구형 한글(.hwp) 파일은 한글 프로그램에서 .hwpx 또는 .pdf로 저장 후 업로드하세요."
    )
    
    teacher_notes = st.text_area(
        "교사 관찰 내용 및 활동 개요 (직접 입력)",
        height=180,
        placeholder=(
            "보고서에 없는 교사의 관찰 내용이나 강조할 역량을 자유롭게 적어주세요.\n"
            "예:\n- 학급 반장으로서 갈등 조정 능력이 뛰어남\n"
            "- 발표 시 질의응답에 논리적으로 대응함\n"
            "- 보고서 작성 후 친구들과 피드백을 나누며 내용을 보완함"
        )
    )
    
    # 업로드된 파일 텍스트 미리보기
    extracted_reports_text = ""
    if uploaded_files:
        for f in uploaded_files:
            content = extract_text_from_file(f)
            extracted_reports_text += f"\n--- [파일명: {f.name}] ---\n{content}\n"
            
        with st.expander(f"📄 추출된 보고서 텍스트 확인 ({len(uploaded_files)}개 파일)"):
            st.text(extracted_reports_text[:3000] + ("\n... (이하 생략)" if len(extracted_reports_text) > 3000 else ""))

    generate_btn = st.button("✨ 특기사항 초안 생성하기", type="primary", use_container_width=True)

# 세션 상태 초기화
if "draft_result" not in st.session_state:
    st.session_state.draft_result = ""

# 초안 생성 로직
if generate_btn:
    if not api_key:
        st.error("좌측 사이드바에 Gemini API Key를 먼저 입력해 주세요.")
    elif not extracted_reports_text and not teacher_notes:
        st.warning("보고서 파일을 업로드하거나 교사 관찰 내용을 입력해 주세요.")
    else:
        with st.spinner("보고서를 분석하여 나이스 규정에 맞는 초안을 작성 중입니다..."):
            try:
                client = genai.Client(api_key=api_key)
                
                system_instruction = f"""
당신은 대한민국 고등학교의 베테랑 교사이자 생활기록부 기재 전문가입니다.
제공된 학생의 보고서 내용과 교사의 관찰 메모를 바탕으로 '{area}' 특기사항 초안을 작성하세요.

[필수 작성 규칙]
1. 문체: 모든 문장은 반드시 나이스(NEIS) 특기사항 형식인 명사형 종결 어미('~함.', '~임.', '~보임.', '~기여함.', '~드러냄.' 등)로 끝맺으세요.
2. 분량: 공백 포함 약 {target_chars}자 내외 (절대 {max_bytes}바이트를 초과하지 않도록 작성).
3. 내용 구성:
   - 활동 계기 및 동기 -> 구체적인 탐구/활동 과정(보고서의 핵심 개념, 탐구 방법, 결과 등을 구체적으로 녹여냄) -> 활동을 통해 배우고 성장한 점(역량 및 태도 변화).
   - 학생의 희망 진로가 주어진 경우, 억지스럽지 않게 자연스럽게 연계하세요.
4. 객관성 및 구체성:
   - '성실함', '우수함' 같은 추상적 미사여구만 나열하지 말고, 보고서 내용에 근거한 구체적인 행동과 사고 과정을 서술하세요.
   - 보고서 원문을 그대로 베끼지 말고 교사가 학생을 관찰하고 평가한 시점으로 재구성하세요.
5. 기재 금지 사항 절대 엄수:
   - 특정 대학명, 기관명, 상호명, 강사명 기재 금지.
   - 교외상, 공인어학성적, 모의고사 성적, 사교육 유발 요소, 부모의 사회경제적 지위 암시 내용 제외.
   - 학생의 실명은 적지 마세요(주어 생략).
6. 출력 형식: 불필요한 인사말이나 제목 없이, 나이스에 바로 복사해서 붙여넣을 수 있는 본문 텍스트(단일 문단)만 출력하세요.
"""
                user_prompt = f"""
[창체 영역]: {area}
[학생 희망 진로]: {career_interest if career_interest else "미지정"}

[교사 관찰 내용]:
{teacher_notes if teacher_notes else "없음"}

[학생 보고서 추출 내용]:
{extracted_reports_text if extracted_reports_text else "없음"}
"""
                response = client.models.generate_content(
                    model="gemini-2.5-flash",
                    contents=user_prompt,
                    config=types.GenerateContentConfig(
                        system_instruction=system_instruction,
                        temperature=0.5,
                    )
                )
                st.session_state.draft_result = response.text.strip()
                
            except Exception as e:
                st.error(f"생성 중 오류가 발생했습니다: {str(e)}")

with col2:
    st.subheader("2. 생성된 특기사항 초안 (수정 가능)")
    
    edited_draft = st.text_area(
        "초안 확인 및 수정 (수정 후 바깥 영역을 클릭하거나 Ctrl+Enter를 누르면 바이트 수가 갱신됩니다)",
        value=st.session_state.draft_result,
        height=350
    )
    
    # 실시간 바이트 및 글자 수 계산
    current_bytes = calculate_neis_bytes(edited_draft)
    current_chars = len(edited_draft)
    
    # 바이트 상태 표시
    metric_col1, metric_col2 = st.columns(2)
    metric_col1.metric("글자 수 (공백 포함)", f"{current_chars} 자")
    
    byte_delta = f"여유 {max_bytes - current_bytes} B" if current_bytes <= max_bytes else f"초과 {current_bytes - max_bytes} B"
    metric_col2.metric(
        f"나이스 바이트 (최대 {max_bytes} B)",
        f"{current_bytes} B",
        delta=byte_delta,
        delta_color="normal" if current_bytes <= max_bytes else "inverse"
    )
    
    if current_bytes > max_bytes:
        st.error(f"⚠️ 나이스 입력 제한({max_bytes} 바이트)을 초과했습니다. 내용을 조금 줄여주세요.")
    elif current_bytes > 0:
        st.success("✅ 나이스 입력 가능 분량입니다.")

    st.info("💡 AI가 생성한 초안은 반드시 선생님의 실제 관찰 사실과 대조하여 팩트 체크 및 윤문 후 사용해 주세요.")