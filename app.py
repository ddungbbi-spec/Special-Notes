import streamlit as st
from openai import OpenAI
import pypdf
import docx
import zipfile
import xml.etree.ElementTree as ET
import pandas as pd
import io
import re
import json
import time
import base64
import urllib.request
import urllib.error
from openpyxl.styles import Alignment

try:
    import fitz  # PyMuPDF (PDF -> 이미지 변환용)
    HAS_PYMUPDF = True
except ImportError:
    HAS_PYMUPDF = False

# ---------------------------------------------------------
# 1. 교사 관찰 체크리스트 & 활동/교과별 프롬프트 템플릿 정의
# ---------------------------------------------------------

TEACHER_OBSERVATION_CHECKLIST = {
    "📘 수업 참여 · 탐구 태도": [
        "핵심 개념 이해도가 높고 수업 중 예리한 질문을 자주 함",
        "호기심을 바탕으로 심화 자료를 자기주도적으로 추가 탐색함",
        "수업 활동과 탐구 과제를 기한 내 성실하고 꼼꼼하게 완성함",
        "다양한 관점에서 문제를 바라보며 비판적·창의적 사고력을 발휘함",
    ],
    "🔬 실험 · 데이터 · 문제 해결": [
        "실험 설계와 변인 통제를 체계적으로 수행하고 안전 수칙을 준수함",
        "실험 오차 원인을 과학적·논리적으로 분석하고 개선 방안을 도출함",
        "데이터·표·그래프를 정확하게 해석하고 정량적으로 분석하는 역량이 뛰어남",
        "예상치 못한 오류나 문제 상황에서도 끝까지 원인을 규명하는 끈기를 보임",
    ],
    "🗣️ 발표 · 소통 · 협업 · 시각화": [
        "발표 시 핵심 내용을 조리 있게 전달하고 질의응답에 논리적으로 대응함",
        "모둠 활동에서 동료의 의견을 경청하고 갈등이나 역할을 원만히 조율함",
        "어려운 개념을 친구들에게 알기 쉽게 설명하며 협력적 학습 분위기를 조성함",
        "도식·그래프·인포그래픽 등 시각 자료를 활용해 정보를 직관적으로 구조화함",
    ],
}

PROMPT_TEMPLATES = {
    "교과 세특 (과학)": {
        "max_bytes": 1500,
        "default_chars": 450,
        "subtypes": {
            "통합과학1 - 통합 개념·주제 탐구형": {
                "desc": "2022 개정 통합과학1(과학의 기초·물질과 규칙성·시스템과 상호작용) 다학문 통합 사고 및 주제 탐구 강조",
                "guide": """- 2022 개정 통합과학1의 핵심 영역(과학의 기초: 측정·단위·신호변환 / 물질과 규칙성: 원소 생성·주기율·화학결합·신소재 / 시스템과 상호작용: 지구·역학적·생명시스템) 중 학생 자료에 나타난 개념을 정확히 반영하여 서술할 것.
- 물리·화학·생명과학·지구과학의 개념을 개별적으로 암기하는 수준을 넘어, 자연 현상을 통합적이고 시스템적인 관점으로 연결하여 이해한 사고 과정을 부각할 것.
- 학생 보고서·설문·인포그래픽·관찰 자료에 실제로 제시된 활동과 개념만을 근거로 작성하며, 자료에 없는 단원이나 실험을 임의로 추가하지 말 것.
- 희망 진로가 제시된 경우 교과 개념 이해에서 출발한 자연스러운 확장 탐구로만 연결할 것."""
            },
            "통합과학1 - 실험·관찰·데이터 분석형": {
                "desc": "통합과학1 탐구 실험(측정·센서, 물질의 성질, 충돌과 안전, 세포막·효소 등) 수행 및 데이터·오차 분석 강조",
                "guide": """- 통합과학1 탐구 실험 과정에서 문제 인식, 가설 설정, 독립·종속·통제 변인 설정 등 과학적 탐구 절차를 충실히 수행한 모습을 구체적으로 서술할 것.
- 측정값의 단위·유효숫자·오차 범위를 고려하거나 표·그래프로 자료를 변환하여 규칙성과 상관관계를 논리적으로 해석한 역량을 부각할 것.
- 실험 결과가 예상과 달랐을 때 측정 오차나 통제 변인의 한계를 스스로 진단하고 개선 방안을 모색한 탐구 태도를 강조할 것.
- 학생 자료에 실제로 등장한 실험 주제와 결과만을 근거로 작성할 것."""
            },
            "통합과학2 - 변화·환경·미래사회 탐구형": {
                "desc": "2022 개정 통합과학2(변화와 다양성·환경과 에너지·과학과 미래사회) 사회 문제 해결 및 과학적 의사결정 강조",
                "guide": """- 2022 개정 통합과학2의 핵심 영역(변화와 다양성: 지질시대·자연선택·생물다양성·산화환원·산염기 / 환경과 에너지: 생태계 평형·기후변화·신재생에너지 / 과학과 미래사회: 감염병·빅데이터·AI·과학윤리) 중 학생 자료에 드러난 개념을 정확히 반영할 것.
- 기후변화, 에너지 전환, 감염병, AI 활용 등 현대 사회의 복합적 문제를 과학적 증거와 데이터에 기반하여 분석하고 합리적 해결 방안이나 윤리적 대안을 제시한 역량을 부각할 것.
- 과학·기술·사회(STS)의 상호작용을 비판적으로 성찰하며 지속가능한 발전을 고민하는 과학적 소양을 드러낼 것.
- 학생 자료에 실제로 나타난 주제와 근거만을 사용하여 객관적으로 서술할 것."""
            },
            "통합과학2 - 실험·에너지 효율 분석형": {
                "desc": "통합과학2 화학 변화(산화환원·중화반응) 및 에너지 전환·발전·열효율 실험의 정량적 분석 강조",
                "guide": """- 화학 변화(산화·환원, 산·염기 중화, 열출입) 또는 에너지 전환(전자기 유도, 전력 수송, 발전·열효율) 관련 실험 및 탐구에서 원리를 적용해 현상을 정량적으로 해석한 과정을 서술할 것.
- 에너지 손실 요인이나 반응 조건 변화에 따른 결과 차이를 과학적 근거로 설명하고, 효율을 높이거나 조건을 최적화하기 위한 대안을 탐색한 사고력을 부각할 것.
- 실험 안전 수칙 준수, 모둠 내 역할 분담 및 데이터 공유를 통한 협력적 탐구 태도를 자연스럽게 포함할 것.
- 제공된 학생 자료에 없는 실험 내용은 절대 지어내지 말 것."""
            },
            "물질과 에너지 - 입자·정량 심화 탐구형": {
                "desc": "2022 개정 진로선택 '물질과 에너지'(상태·용액의 총괄성·반응 엔탈피·반응 속도) 미시적 모형 및 정량 분석 강조",
                "guide": """- 2022 개정 진로 선택 과목 '물질과 에너지'의 핵심 개념(기체 법칙·이상기체 방정식·분자 간 상호작용·액체와 고체·상평형 / 용액의 농도·묽은 용액의 총괄성 / 반응 엔탈피·열화학 반응식·헤스 법칙 / 반응 속도·활성화 에너지·촉매) 중 학생 자료에 나타난 개념을 정확하고 전문적으로 반영할 것.
- 거시적인 물질의 성질이나 에너지 변화를 미시적인 입자 수준의 상호작용(분자 간 인력, 유효 충돌, 에너지 장벽 등)과 논리적으로 연결하여 설명하는 화학적 모델링 역량을 핵심으로 부각할 것.
- 수식·그래프·정량적 데이터를 활용해 조건 변화에 따른 결과를 예측·검증한 수리적 사고력과 심화 탐구 역량을 드러낼 것.
- 진로 선택 과목의 특성을 살려, 자료에 진로 연계 내용이 있다면 화학 원리에 기반한 전공 적합성으로 자연스럽게 연결하고, 자료에 없는 개념은 임의로 추가하지 말 것."""
            },
            "물질과 에너지 - 화학 실험·오차 규명형": {
                "desc": "'물질과 에너지' 정량 화학 실험(열량계, 총괄성, 기체, 반응 속도)의 정밀 측정 및 이론값-측정값 오차 분석 강조",
                "guide": """- '물질과 에너지' 교과 관련 정량 실험(기체 압력·부피·분자량 측정, 끓는점 오름·어는점 내림·삼투, 간이 열량계 반응 엔탈피 측정, 농도·온도·촉매에 따른 반응 속도 측정 등) 중 학생이 수행한 실험의 설계와 조작 능력을 구체적으로 서술할 것.
- 실험 측정값과 이론값 사이의 오차 원인(예: 열량계 열손실, 실제 기체와 이상 기체의 차이, 농도 오차, 용매 증발 등)을 화학적 원리에 근거하여 정밀하게 분석하고 실험 설계 개선안을 도출한 과정을 핵심으로 강조할 것.
- 반복 측정을 통한 신뢰성 확보, 데이터 그래프화 및 정량 계산의 정확성, 실험실 안전 수칙 준수 태도를 균형 있게 서술할 것.
- 반드시 제공된 학생 자료에 등장한 실제 실험과 데이터만을 근거로 작성할 것."""
            }
        }
    },
    "창체 - 자율활동": {
        "max_bytes": 1500,
        "default_chars": 450,
        "subtypes": {
            "학급 자치 / 리더십 중심": {
                "desc": "임원 활동, 학급 회의, 공동체 문제 해결 및 소통·배려 역량 강조",
                "guide": """- 학급 내 맡은 역할(또는 자발적 참여)과 책임감 있는 수행 태도를 구체적 사례와 함께 서술할 것.
- 구성원 간의 의견 충돌이나 공동체 문제를 파악하고, 경청·조율·설득을 통해 해결한 과정을 부각할 것.
- 추상적인 '리더십이 뛰어남' 대신 구체적인 행동과 그로 인해 학급 공동체에 미친 긍정적 변화를 제시할 것."""
            },
            "학교 행사 / 주제 탐구 중심": {
                "desc": "학교 특색 프로그램, 강연, 계기교육 후 심화 탐구 및 성장 강조",
                "guide": """- 학교 행사, 특강, 계기교육 등에서 단순 참여에 그치지 않고 스스로 품은 호기심과 문제의식을 부각할 것.
- 행사 이후 보고서 작성, 추가 자료 조사 등 자기주도적 후속 탐구로 확장한 과정을 논리적으로 연결할 것.
- 활동을 통해 인식의 지평이 넓어지거나 가치관·태도가 성장한 지점을 명확히 드러낼 것."""
            }
        }
    },
    "창체 - 동아리활동": {
        "max_bytes": 1500,
        "default_chars": 450,
        "subtypes": {
            "과학 실험 / 공학·코딩 실습형": {
                "desc": "가설 설정, 변인 통제, 실험/알고리즘 설계 및 오류 수정(디버깅) 강조",
                "guide": """- 실험 설계(가설 설정, 변인 통제) 또는 프로젝트 개발(설계, 코딩, 프로토타입 제작)에서의 구체적인 탐구 절차를 드러낼 것.
- 예상과 다른 실험 결과나 실행 오류(버그)가 발생했을 때 원인을 분석하고 대안을 적용해 개선한 문제 해결 과정을 핵심으로 서술할 것.
- 실험 안전 수칙 준수, 데이터 기반의 객관적 해석, 팀 내 기술적 기여도를 균형 있게 반영할 것."""
            },
            "학술 / 탐구·토론형": {
                "desc": "문헌 조사, 논거 구성, 비판적 사고 및 보고서 심화 탐구 강조",
                "guide": """- 동아리 주제와 관련된 탐구 질문을 스스로 설정하고, 신뢰성 있는 자료를 분석·종합한 과정을 구체적으로 서술할 것.
- 토론 및 발표 과정에서 논리적인 근거를 제시하거나, 타인의 의견을 경청하고 건설적인 질문을 던진 태도를 강조할 것.
- 동아리원과의 피드백을 통해 탐구 내용의 완성도를 높인 협력적 학술 역량을 드러낼 것."""
            },
            "예체능 / 창작·미디어 제작형": {
                "desc": "기획 의도, 표현 기법 적용, 피드백 반영 및 작품 완성도 향상 강조",
                "guide": """- 작품·공연·콘텐츠의 기획 의도와 이를 효과적으로 전달하기 위해 선택한 표현 기법·매체 활용 능력을 구체적으로 서술할 것.
- 제작/연습 과정에서 겪은 기술적·표현적 한계를 극복하기 위해 기울인 노력과 동료 피드백 수용 과정을 부각할 것.
- 창의적 발상과 심미적 감수성, 팀 작업에서의 조율 및 협업 능력을 자연스럽게 녹여낼 것."""
            },
            "시사 / 봉사·캠페인형": {
                "desc": "사회적 문제의식, 캠페인 기획·실행력, 공동체 의식 및 실천 태도 강조",
                "guide": """- 사회·환경·교내 현안에 대한 깊이 있는 문제의식과 공감 능력을 바탕으로 활동을 기획한 계기를 제시할 것.
- 캠페인, 홍보물 제작, 나눔 활동 등을 주도적으로 준비하고 대상자의 눈높이에 맞춰 실행한 구체적 과정을 서술할 것.
- 일회성 참여가 아닌 지속적인 관심과 실천 의지, 공동체 기여를 통한 내면적 성장을 강조할 것."""
            }
        }
    },
    "창체 - 진로활동": {
        "max_bytes": 2100,
        "default_chars": 600,
        "subtypes": {
            "전공 연계 심화 탐구형": {
                "desc": "희망 전공 분야의 핵심 이슈 탐구, 해결 방안 모색 및 진로 역량 심화 강조",
                "guide": """- 희망 진로/전공 분야에 대한 구체적인 관심사에서 출발하여, 관련 사회·학문적 이슈를 심층 탐구한 과정을 상세히 서술할 것.
- 보고서·인포그래픽·설문에 나타난 전문 개념의 이해도, 탐구 방법의 타당성, 자신만의 대안이나 통찰을 도출한 사고의 깊이를 드러낼 것.
- 탐구 결과를 통해 희망 진로에 필요한 핵심 역량을 인식하고 향후 학업 계획을 구체화한 모습을 강조할 것."""
            },
            "진로 탐색 / 체험 설계형": {
                "desc": "적성·흥미 이해, 직업 세계 탐색, 특강/체험을 통한 자기주도 진로 설계 강조",
                "guide": """- 진로 검사, 직업체험, 전문가 특강 등을 통해 자신의 흥미·적성·가치관을 객관적으로 성찰한 과정을 서술할 것.
- 다양한 직업 세계와 학문 분야를 폭넓게 탐색하며 막연했던 진로 목표를 구체화해 나가는 변화 과정을 드러낼 것.
- 탐색에서 얻은 통찰을 바탕으로 스스로 학습 목표나 진로 로드맵을 수립하는 자기주도성을 강조할 것."""
            }
        }
    }
}

# ---------------------------------------------------------
# 2. 유틸리티 · 파일 처리 · 구글 드라이브 연동 · 데이터 수합 함수
# ---------------------------------------------------------

def get_openrouter_client(api_key):
    """OpenRouter API 클라이언트 생성"""
    return OpenAI(
        base_url="https://openrouter.ai/api/v1",
        api_key=api_key,
        default_headers={
            "HTTP-Referer": "http://localhost:8501",
            "X-Title": "HighSchool Unified Record Helper",
        }
    )

def fetch_openrouter_models(free_only=False):
    """OpenRouter 공개 API에서 최신 모델 목록 조회"""
    url = "https://openrouter.ai/api/v1/models"
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=15) as response:
        payload = json.loads(response.read().decode("utf-8"))
        
    models = []
    for item in payload.get("data", []):
        m_id = item.get("id", "")
        if not m_id:
            continue
        if free_only:
            pricing = item.get("pricing", {}) or {}
            is_free = (":free" in m_id) or (
                str(pricing.get("prompt", "")) == "0" and str(pricing.get("completion", "")) == "0"
            )
            if not is_free:
                continue
        models.append(m_id)
        
    models = sorted(list(set(models)))
    if "openrouter/free" in models:
        models.remove("openrouter/free")
        models.insert(0, "openrouter/free")
    return models

def read_csv_safely(raw_bytes):
    """UTF-8 / CP949(한글 엑셀 CSV) 인코딩을 자동 처리해 CSV 로드"""
    for enc in ["utf-8-sig", "utf-8", "cp949", "euc-kr"]:
        try:
            return pd.read_csv(io.BytesIO(raw_bytes), dtype=str, encoding=enc)
        except Exception:
            continue
    return pd.read_csv(io.BytesIO(raw_bytes), dtype=str, encoding="utf-8", errors="ignore")

def load_survey_from_uploaded_file(uploaded_file):
    """업로드된 설문 응답 파일(.xlsx / .csv)을 DataFrame으로 로드"""
    uploaded_file.seek(0)
    raw_bytes = uploaded_file.read()
    if uploaded_file.name.lower().endswith(".csv"):
        return read_csv_safely(raw_bytes)
    return pd.read_excel(io.BytesIO(raw_bytes), dtype=str)

def load_survey_from_google_url(url):
    """
    구글 스프레드시트 공유 URL 또는 구글 드라이브 파일(.xlsx/.csv) 공유 URL에서
    설문 응답 데이터를 DataFrame으로 불러옵니다.
    """
    url = url.strip()
    sheet_match = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", url)
    drive_file_match = re.search(r"/file/d/([a-zA-Z0-9-_]+)", url) or re.search(r"[?&]id=([a-zA-Z0-9-_]+)", url)

    if sheet_match:
        sheet_id = sheet_match.group(1)
        match_gid = re.search(r"gid=(\d+)", url)
        gid_param = f"&gid={match_gid.group(1)}" if match_gid else ""
        download_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv{gid_param}"
    elif drive_file_match:
        file_id = drive_file_match.group(1)
        download_url = f"https://drive.google.com/uc?export=download&id={file_id}"
    else:
        raise ValueError(
            "올바른 구글 스프레드시트 또는 구글 드라이브 공유 URL이 아닙니다.\n"
            "(예: https://docs.google.com/spreadsheets/d/... 또는 https://drive.google.com/file/d/...)"
        )

    req = urllib.request.Request(download_url, headers={"User-Agent": "Mozilla/5.0"})
    try:
        with urllib.request.urlopen(req, timeout=15) as response:
            raw_bytes = response.read()
    except urllib.error.HTTPError as e:
        raise PermissionError(f"구글 드라이브/시트 접근 실패 (HTTP {e.code}). 공유 설정을 확인하거나 파일을 내려받아 업로드해 주세요.")

    # 비공개 파일(로그인 HTML 반환) 검사
    head_preview = raw_bytes[:300].decode("utf-8", errors="ignore").lower()
    if "<html" in head_preview or "<!doctype html" in head_preview:
        raise PermissionError(
            "비공개 구글 드라이브/시트 파일입니다.\n"
            "구글 드라이브에서 공유 설정을 '링크가 있는 모든 사용자(뷰어)'로 변경하거나, "
            "파일을 내려받아 [📁 파일 업로드] 방식을 사용해 주세요."
        )

    # 엑셀(.xlsx) ZIP 헤더(PK) 자동 판별
    if raw_bytes[:2] == b"PK":
        return pd.read_excel(io.BytesIO(raw_bytes), dtype=str)
    return read_csv_safely(raw_bytes)

def extract_text_from_file(uploaded_file):
    """문서 파일(PDF, DOCX, HWPX, TXT)에서 텍스트 추출"""
    uploaded_file.seek(0)
    file_ext = uploaded_file.name.split('.')[-1].lower()
    text = ""
    
    try:
        if file_ext == "txt":
            text = uploaded_file.read().decode("utf-8", errors="ignore")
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

def render_infographic_to_images(uploaded_file, max_pages=2, max_px=1600):
    """인포그래픽 PDF/이미지를 Vision AI 전송용 [(mime, bytes), ...]로 변환"""
    uploaded_file.seek(0)
    raw_bytes = uploaded_file.read()
    ext = uploaded_file.name.split('.')[-1].lower()
    images = []

    if ext == "pdf":
        if not HAS_PYMUPDF:
            raise ImportError("PDF 인포그래픽 시각 분석을 위해 'pymupdf' 설치가 필요합니다. (pip install pymupdf)")
        doc = fitz.open(stream=raw_bytes, filetype="pdf")
        try:
            for i in range(min(len(doc), max_pages)):
                page = doc.load_page(i)
                rect = page.rect
                longest = max(rect.width, rect.height)
                zoom = min(2.0, max_px / longest) if longest > 0 else 1.5
                pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
                images.append(("image/jpeg", pix.tobytes("jpeg")))
        finally:
            doc.close()
    elif ext in ["png", "jpg", "jpeg", "webp"]:
        mime = "image/jpeg" if ext in ["jpg", "jpeg"] else f"image/{ext}"
        images.append((mime, raw_bytes))
    else:
        raise ValueError(f"지원하지 않는 인포그래픽 파일 형식입니다: {uploaded_file.name}")

    return images

def calculate_neis_bytes(text):
    """나이스(NEIS) 기준 바이트 계산 (한글 3B, 영문/숫자/기호/공백 1B, 줄바꿈 2B)"""
    if not isinstance(text, str):
        return 0
    byte_count = 0
    for char in text:
        if char == '\n':
            byte_count += 2
        elif ord(char) > 127:
            byte_count += 3
        else:
            byte_count += 1
    return byte_count

def mask_student_name(text, student_name):
    """텍스트 내 학생 실명을 '학생'으로 비식별화"""
    if not text or not student_name or pd.isna(student_name):
        return text
    name_str = str(student_name).strip()
    if len(name_str) >= 2:
        return text.replace(name_str, "학생")
    return text

def normalize_student_id(raw_id):
    """학번/번호 비교용 정규화 키 생성"""
    if raw_id is None or pd.isna(raw_id):
        return ""
    s = str(raw_id).strip()
    if s.endswith(".0"):
        s = s[:-2]
    if s.isdigit():
        return s.lstrip("0") or "0"
    return s

def extract_leading_digits(filename):
    """파일명 맨 앞의 학번/번호 숫자 추출"""
    base = filename.rsplit('.', 1)[0].strip()
    m = re.match(r"^(\d+)(?=\D|$)", base)
    return m.group(1) if m else ""

def create_sample_excel():
    """학급 통합 수합용 기본 명단·교사관찰 엑셀 양식 생성"""
    sample_df = pd.DataFrame({
        "번호": ["10101", "10102", "10103"],
        "이름(AI미전송)": ["김OO", "이OO", "박OO"],
        "희망진로": ["화학공학", "생명과학", "신소재공학"],
        "교사관찰내용": [
            "간이 열량계 실험 시 열손실 오차 원인을 스스로 분석하고 이중 단열을 제안함. 발표 시 논리적으로 응답함.",
            "운동량과 충격량 단원 탐구 시 충돌 시간과 평균 힘의 관계를 그래프로 시각화하고 친구들에게 알기 쉽게 설명함.",
            "기후변화와 에너지 전환 단원에서 지역 전력 통계를 해석하며 신재생 에너지의 효율 개선 방안을 적극적으로 발표함."
        ]
    })
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        sample_df.to_excel(writer, index=False, sheet_name="명단입력")
        ws = writer.sheets["명단입력"]
        ws.column_dimensions['A'].width = 12
        ws.column_dimensions['B'].width = 16
        ws.column_dimensions['C'].width = 18
        ws.column_dimensions['D'].width = 72
    return output.getvalue()

def export_result_excel(df):
    """결과 DataFrame을 보기 좋은 서식으로 엑셀 변환"""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="통합초안결과")
        ws = writer.sheets["통합초안결과"]
        
        width_rules = {
            "번호": 12, "이름": 14, "희망진로": 16,
            "수합된 자료": 34, "인포그래픽 시각 분석": 55,
            "생성된 초안": 78, "글자수": 10, "나이스 바이트": 14, "검토상태": 14
        }
        for idx, col_name in enumerate(df.columns, start=1):
            col_letter = ws.cell(row=1, column=idx).column_letter
            ws.column_dimensions[col_letter].width = width_rules.get(col_name, 20)
                
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
    return output.getvalue()

def aggregate_student_records(excel_df, survey_df, survey_cfg, report_files, infographic_files):
    """4가지 입력 소스를 학번(번호) 및 이름 기준으로 학생별 단일 레코드로 통합 수합"""
    records = {}

    def ensure_record(norm_id, display_id):
        if norm_id not in records:
            records[norm_id] = {
                "norm_id": norm_id,
                "display_id": display_id,
                "name": "",
                "career": "",
                "teacher_notes": "",
                "survey_qa": [],
                "report_files": [],
                "infographic_files": [],
            }
        return records[norm_id]

    if excel_df is not None and "번호" in excel_df.columns:
        name_col = next((c for c in excel_df.columns if "이름" in c or "성명" in c), None)
        for _, row in excel_df.iterrows():
            raw_id = row["번호"]
            norm_id = normalize_student_id(raw_id)
            if not norm_id:
                continue
            disp_id = str(raw_id).strip()
            if disp_id.endswith(".0"):
                disp_id = disp_id[:-2]
            rec = ensure_record(norm_id, disp_id)
            
            if name_col and pd.notna(row[name_col]) and str(row[name_col]).strip():
                rec["name"] = str(row[name_col]).strip()
            if "희망진로" in excel_df.columns and pd.notna(row["희망진로"]) and str(row["희망진로"]).strip():
                rec["career"] = str(row["희망진로"]).strip()
            if "교사관찰내용" in excel_df.columns and pd.notna(row["교사관찰내용"]) and str(row["교사관찰내용"]).strip():
                rec["teacher_notes"] = str(row["교사관찰내용"]).strip()

    if survey_df is not None and survey_cfg:
        id_col = survey_cfg["id_col"]
        name_col_sel = survey_cfg["name_col"]
        career_col_sel = survey_cfg["career_col"]
        qa_cols = survey_cfg["qa_cols"]
        dedup_latest = survey_cfg.get("dedup_latest", True)

        for idx, row in survey_df.iterrows():
            raw_id = row[id_col] if (id_col in survey_df.columns and pd.notna(row[id_col])) else f"설문행{idx+1}"
            norm_id = normalize_student_id(raw_id)
            if not norm_id:
                continue
            disp_id = str(raw_id).strip()
            if disp_id.endswith(".0"):
                disp_id = disp_id[:-2]
            rec = ensure_record(norm_id, disp_id)

            if not rec["name"] and name_col_sel != "(선택 안 함)" and pd.notna(row[name_col_sel]):
                rec["name"] = str(row[name_col_sel]).strip()
            if not rec["career"] and career_col_sel != "(선택 안 함)" and pd.notna(row[career_col_sel]):
                rec["career"] = str(row[career_col_sel]).strip()

            qa_list = []
            for q_col in qa_cols:
                if q_col in survey_df.columns and pd.notna(row[q_col]) and str(row[q_col]).strip():
                    qa_list.append((q_col, str(row[q_col]).strip()))

            if qa_list:
                if dedup_latest:
                    rec["survey_qa"] = qa_list
                else:
                    rec["survey_qa"].extend(qa_list)

    def attach_files(files, target_key):
        if not files:
            return
        for uf in files:
            matched_norm = None
            lead_digits = extract_leading_digits(uf.name)
            if lead_digits:
                cand_norm = normalize_student_id(lead_digits)
                if cand_norm not in records:
                    ensure_record(cand_norm, lead_digits)
                matched_norm = cand_norm
            else:
                for k, r in records.items():
                    if r["name"] and len(r["name"]) >= 2 and r["name"] in uf.name:
                        matched_norm = k
                        break
                if matched_norm is None:
                    fallback_id = uf.name.rsplit('.', 1)[0].strip()
                    ensure_record(fallback_id, fallback_id)
                    matched_norm = fallback_id

            records[matched_norm][target_key].append(uf)

    attach_files(report_files, "report_files")
    attach_files(infographic_files, "infographic_files")

    def sort_key(item):
        k = item["norm_id"]
        return (0, int(k), "") if k.isdigit() else (1, 0, k)

    return sorted(records.values(), key=sort_key)

# ---------------------------------------------------------
# 3. 2단계 연쇄 생성 엔진
# ---------------------------------------------------------

def analyze_infographic_stage1(client, images, main_cat, sub_type, common_context,
                               model_name="google/gemini-2.5-flash"):
    """[1단계] 인포그래픽 이미지를 시각적·내용적으로 정밀 분석합니다."""
    system_instruction = f"""
당신은 대한민국 고등학교의 2022 개정 교육과정 및 시각 자료(인포그래픽) 평가 전문가입니다.
첨부된 학생 인포그래픽 이미지를 꼼꼼히 읽고, '{main_cat} ({sub_type})' 관점에서 작품의 내용과 시각화 역량을 객관적으로 분석하세요.

[분석 원칙]
1. 이미지에서 실제로 확인되는 제목, 소제목, 본문 텍스트, 수치·통계, 그래프, 도식, 입자 모형, 흐름도, 아이콘, 색상 대비 등만을 근거로 구체적으로 기술하세요.
2. 이미지에 없는 내용은 절대 추측하거나 지어내지 마세요.
3. 이미지에 학생 이름이나 학번이 적혀 있더라도 출력에는 실명과 학번을 절대 포함하지 마세요.
4. 아래 4개 항목 형식으로 간결하고 명확하게 작성하세요:
- 핵심 주제 및 교과 개념: (인포그래픽에서 다룬 구체적 주제, 과학/교과 핵심 용어 및 개념 이해도)
- 시각화 및 정보 구조화 전략: (도표, 그래프, 모형, 흐름도, 색상·배치 등 복잡한 정보를 직관적으로 표현한 구체적 방식)
- 우수한 역량 및 창의성: (생기부 초안에 반영할 만한 학생만의 탐구력·표현력·창의적 강점)
- 보완 및 지도 포인트(교사 참고용): (초안에는 쓰지 않지만 지도 시 참고할 보완점 1가지)
"""
    user_text = f"""
[대상 영역]: {main_cat} > {sub_type}
[공통 활동/수행평가 배경]: {common_context if common_context else "별도 지정 없음"}

첨부된 인포그래픽 작품 이미지({len(images)}장)를 정밀 분석해 주세요.
"""
    user_content = [{"type": "text", "text": user_text}]
    for mime, img_bytes in images:
        b64 = base64.b64encode(img_bytes).decode("utf-8")
        user_content.append({
            "type": "image_url",
            "image_url": {"url": f"data:{mime};base64,{b64}"}
        })

    for attempt in range(2):
        try:
            response = client.chat.completions.create(
                model=model_name,
                messages=[
                    {"role": "system", "content": system_instruction},
                    {"role": "user", "content": user_content},
                ],
                temperature=0.35,
            )
            result_text = (response.choices[0].message.content or "").strip()
            if not result_text:
                raise RuntimeError(
                    f"모델(`{model_name}`)이 인포그래픽 분석 결과를 빈 값으로 반환했습니다. "
                    f"`google/gemini-2.5-flash` 또는 `openai/gpt-4o-mini` 등 비전 지원 모델을 선택해 주세요."
                )
            return result_text
        except Exception as e:
            err_msg = str(e)
            if "429" in err_msg and attempt == 0:
                time.sleep(15)
                continue
            if any(k in err_msg.lower() for k in ["image", "vision", "multimodal", "unsupported"]):
                raise RuntimeError(
                    f"선택하신 모델(`{model_name}`)이 인포그래픽 이미지(비전) 입력을 지원하지 않을 수 있습니다. "
                    f"좌측에서 `google/gemini-2.5-flash`, `openai/gpt-4o-mini`, `anthropic/claude-3.5-sonnet` 등 비전 지원 모델을 선택해 주세요.\n(원본 오류: {err_msg})"
                )
            raise e

def generate_final_draft_stage2(client, main_cat, sub_type, max_bytes, target_chars,
                                template_guide, common_context, career, teacher_notes,
                                survey_text="", reports_text="", infographic_analysis="",
                                model_name="google/gemini-2.5-flash"):
    """[2단계] 모든 수합 자료 + [1단계 인포그래픽 시각 분석 결과]를 통합해 최종 나이스 초안을 생성합니다."""
    has_info_analysis = bool(infographic_analysis and infographic_analysis.strip())

    infographic_mandatory_rule = """
[인포그래픽 분석 결과 필수 반영 규칙]
- [⑥ 인포그래픽 작품 시각 분석 결과]에 정리된 핵심 탐구 주제, 교과 개념, 구체적인 시각화 기법(도식화, 그래프·입자 모형 활용, 정보 구조화, 직관적 전달력 등)과 창의적 강점을 **최종 초안에 반드시 구체적으로 녹여내세요.**
- 다른 자료(보고서·설문·교사관찰)와 함께 하나의 흐름으로 자연스럽게 연결하되, 인포그래픽 제작을 통해 드러난 시각적 소통 역량과 정보 재구성 능력이 뚜렷하게 드러나야 합니다.
- 단, 분석 결과의 '보완 및 지도 포인트(교사 참고용)'에 적힌 단점은 생기부 초안에 부정적으로 기재하지 마세요.
""" if has_info_analysis else ""

    system_instruction = f"""
당신은 대한민국 고등학교의 베테랑 교사이자 2022 개정 교육과정 학교생활기록부(나이스) 기재 전문가입니다.
학생 1명에 대해 수합된 모든 자료(교사 관찰 체크/메모, 구글 설문지 응답, 탐구/실험 보고서, 인포그래픽 시각 분석 결과, 공통 활동 배경)를 유기적으로 종합하여 '{main_cat} ({sub_type})' 특기사항 최종 초안을 작성하세요.

[영역 및 활동 유형별 특화 작성 지침]
{template_guide}

[다중 자료 통합 수합 원칙]
1. 근거 조화: 교사 관찰 체크 항목(최우선 사실 근거) + 보고서(탐구 논리·정량 분석) + 인포그래픽 분석 결과(시각화·정보 구조화 역량) + 구글 설문 응답(활동 동기·어려움 극복·자기 성찰)을 균형 있게 통합하세요.
2. 중복 제거 및 서사 구조: 교사 관찰 체크 항목들을 단순 나열하지 말고, 보고서·설문·인포그래픽의 구체적 사례와 결합하여 '탐구 동기·계기 → 구체적 탐구·실험 및 시각화·제작 과정 → 배운 점과 역량 성장'의 매끄러운 하나의 문단으로 완성하세요.
3. 사실 기반 및 객관화:
   - 수합된 자료에 없는 개념, 실험, 활동은 절대 임의로 지어내지 마세요.
   - 학생 설문의 주관적·과장된 표현이나 구어체는 구체적 사실에 기반한 객관적 교사 관찰 어조로 순화하세요.
{infographic_mandatory_rule}
[나이스(NEIS) 공통 필수 규칙]
- 문체: 모든 문장은 반드시 명사형 종결 어미('~함.', '~임.', '~보임.', '~드러냄.', '~기여함.' 등)로 끝맺을 것.
- 분량: 공백 포함 약 {target_chars}자 내외 (절대 {max_bytes}바이트 초과 금지).
- 기재 금지 사항: 특정 대학명, 외부 기관명, 상호명, 강사명, 교외 대회·수상 실적, 공인어학성적, 모의고사 성적, 사교육 유발 요소, 부모 직업 암시 내용 제외. '논문/소논문'은 '탐구 보고서/주제 탐구'로 순화. 학생 실명 기재 금지(주어 생략).
- 출력 형식: 불필요한 제목, 번호, 인사말, 마크다운 기호 없이 나이스에 바로 붙여넣을 수 있는 단일 문단 한국어 본문만 출력하세요.
"""
    safe_reports = reports_text[:12000] + ("\n... (이하 분량 축약)" if len(reports_text) > 12000 else "")

    user_prompt = f"""
[작성 영역]: {main_cat} > {sub_type}

[① 전체 학생 공통 활동 배경 / 교과 성취기준]:
{common_context if common_context else "별도 지정 없음"}

[② 학생 희망 진로 / 관심 분야]:
{career if career else "미지정"}

[③ 교사 관찰 체크 항목 및 메모 (최우선 근거)]:
{teacher_notes if teacher_notes else "없음"}

[④ 학생 구글 설문지 응답 (자기평가 기초자료)]:
{survey_text if survey_text else "없음"}

[⑤ 학생 제출 보고서 추출 내용]:
{safe_reports if safe_reports else "없음"}

[⑥ 인포그래픽 작품 시각 분석 결과 (강점 및 시각화 역량 필수 반영)]:
{infographic_analysis if has_info_analysis else "없음"}
"""
    for attempt in range(2):
        try:
            response = client.chat.completions.create(
                model=model_name,
                messages=[
                    {"role": "system", "content": system_instruction},
                    {"role": "user", "content": user_prompt},
                ],
                temperature=0.45,
            )
            draft_text = (response.choices[0].message.content or "").strip()
            if not draft_text:
                raise RuntimeError(f"모델(`{model_name}`)이 초안을 빈 값으로 반환했습니다. 다시 시도하거나 다른 모델을 선택해 주세요.")
            return draft_text
        except Exception as e:
            if "429" in str(e) and attempt == 0:
                time.sleep(15)
                continue
            raise e

# ---------------------------------------------------------
# 4. Streamlit UI 구성
# ---------------------------------------------------------

st.set_page_config(page_title="고등학교 생기부 통합 수합 초안 작성 도우미", layout="wide")

st.title("📝 고등학교 생기부(창체·과학 세특) 통합 수합 초안 작성 프로그램")
st.caption("교사 관찰 체크 + 구글 설문(파일/드라이브 연동) + 탐구 보고서 + 인포그래픽 시각 분석 결과를 통합하여 초안을 생성합니다.")

# 사이드바 설정
with st.sidebar:
    st.header("⚙️ OpenRouter API 및 모델 설정")
    api_key = st.text_input(
        "OpenRouter API Key 입력",
        type="password",
        placeholder="sk-or-v1-...",
        help="https://openrouter.ai/keys 에서 발급받은 API 키를 입력하세요."
    )
    
    if "openrouter_models" not in st.session_state:
        st.session_state.openrouter_models = [
            "google/gemini-2.5-flash",
            "openai/gpt-4o-mini",
            "openai/gpt-4o",
            "anthropic/claude-3.5-sonnet",
            "anthropic/claude-3.7-sonnet",
            "openrouter/free",
        ]

    free_only_chk = st.checkbox("무료 모델(:free)만 조회", value=False)
    if st.button("🔍 OpenRouter 최신 모델 목록 불러오기", use_container_width=True):
        try:
            with st.spinner("OpenRouter 모델 목록을 불러오는 중..."):
                fetched = fetch_openrouter_models(free_only=free_only_chk)
            if fetched:
                st.session_state.openrouter_models = fetched
                st.success(f"{len(fetched)}개 모델을 불러왔습니다.")
            else:
                st.warning("조건에 맞는 모델이 없습니다.")
        except Exception as e:
            st.error(f"모델 목록 조회 실패: {e}")

    search_kw = st.text_input(
        "🔎 모델 검색 필터 (예: google, claude, gpt, free)",
        placeholder="검색어 입력 시 아래 목록이 필터링됩니다"
    ).strip().lower()

    filtered_models = [
        m for m in st.session_state.openrouter_models
        if search_kw in m.lower()
    ] if search_kw else st.session_state.openrouter_models

    if not filtered_models:
        st.warning("검색 결과가 없습니다. 검색어를 지우거나 모델 목록을 불러와 주세요.")
        model_name = "google/gemini-2.5-flash"
    else:
        model_name = st.selectbox("사용할 AI 모델 선택", filtered_models)

    st.caption(f"현재 적용 모델: `{model_name}`")
    st.caption("※ 인포그래픽(PDF) 포함 시 `gemini-2.5-flash`, `gpt-4o-mini`, `claude-3.5-sonnet` 등 비전 지원 모델 권장")

    st.divider()
    st.header("🧩 템플릿 및 분량 설정")
    main_category = st.selectbox("1. 대분류 영역 선택", list(PROMPT_TEMPLATES.keys()))
    
    cat_info = PROMPT_TEMPLATES[main_category]
    sub_type = st.selectbox("2. 세부 교과 / 활동 유형 선택", list(cat_info["subtypes"].keys()))
    
    selected_template = cat_info["subtypes"][sub_type]
    st.info(f"**📌 선택된 템플릿 핵심:**\n{selected_template['desc']}")
    
    max_bytes = cat_info["max_bytes"]
    max_chars_slider = 700 if max_bytes == 2100 else 500
    target_chars = st.slider(
        "목표 글자 수 (공백 포함 대략치)",
        min_value=150,
        max_value=max_chars_slider,
        value=cat_info["default_chars"],
        step=50
    )
    
    st.divider()
    st.warning(
        "**🔒 개인정보 보호 안내**\n\n"
        "- 설문·보고서 내 학생 실명은 자동으로 `'학생'`으로 치환됩니다.\n"
        "- 구글 드라이브/시트는 비공개 상태 유지가 필요할 경우 **파일 다운로드 후 업로드** 방식을 권장합니다."
    )

# 템플릿 변경 동기화 및 콜백
current_tpl_key = f"{main_category}::{sub_type}"
if st.session_state.get("last_tpl_key") != current_tpl_key:
    st.session_state.last_tpl_key = current_tpl_key
    st.session_state.editable_guide = selected_template["guide"]

def reset_template_guide(default_guide):
    st.session_state["editable_guide"] = default_guide

def reset_single_checklist(total_cb_count):
    for i in range(total_cb_count):
        st.session_state[f"s_obs_cb_{i}"] = False
    st.session_state["u_s_extra_note"] = ""

# 상단 공통 배경 & 프롬프트 편집 패널
with st.expander(f"🛠️ [공통 배경 및 프롬프트] 전체 학생 공통 개요·성취기준 입력 / '{sub_type}' 지침 수정", expanded=False):
    p_col1, p_col2 = st.columns([1, 1])
    with p_col1:
        common_context = st.text_area(
            "공통 활동 개요 / 단원 성취기준 / 수행평가 주제 (선택)",
            height=180,
            placeholder=(
                "학급·교과·동아리 전체 학생에게 공통으로 적용되는 배경을 한 번만 적어두세요.\n"
                "예 (통합과학1): '3단원 시스템과 상호작용 - 운동량과 충격량 원리 탐구 보고서 및 인포그래픽 제작 수행평가'\n"
                "예 (물질과 에너지): '2단원 화학 반응과 에너지 - 간이 열량계 반응 엔탈피 측정 및 열손실 오차 분석'"
            )
        )
    with p_col2:
        st.text_area(
            f"'{sub_type}' 전용 프롬프트 지침 (직접 수정 가능)",
            key="editable_guide",
            height=150
        )
        st.button(
            "🔄 기본 프롬프트로 복원",
            on_click=reset_template_guide,
            args=(selected_template["guide"],),
            use_container_width=True
        )

# 메인 2개 통합 탭
tab_single, tab_batch = st.tabs([
    "👤 개별 학생 통합 작성 (All-in-One)",
    "👥 학급 전체 통합 수합 · 일괄 생성 (All-in-One)"
])

# =========================================================
# TAB 1: 개별 학생 통합 작성
#   - 교사 관찰: 체크리스트 형태 (+ 선택 1줄 추가 메모)
#   - 학생 설문: 구글 설문 파일 업로드 / 구글 드라이브 URL 연동 / 직접 입력
#   - 보고서 + 인포그래픽(1단계 시각 분석 -> 2단계 통합 초안 반영)
# =========================================================
with tab_single:
    st.session_state.setdefault("u_single_analysis", "")
    st.session_state.setdefault("u_single_draft", "")
    st.session_state.setdefault("u_single_survey_df", None)

    st.subheader(f"개별 학생 모든 자료 통합 수합 ({main_category} > {sub_type})")
    
    in_col, out_col = st.columns([1.08, 0.92])

    with in_col:
        # -------------------------------------------------
        # ① 학생 설문 응답 연동 (구글 설문 파일 / 구글 드라이브 / 직접 입력)
        #    (학생 선택 시 희망진로·이름 마스킹까지 자동 연동되도록 상단 배치)
        # -------------------------------------------------
        st.markdown("##### ① 학생 설문 응답 연동 (구글 설문 파일 / 구글 드라이브)")
        s_survey_mode = st.radio(
            "설문 연동 방식",
            ["📁 설문 파일 업로드 (.xlsx/.csv)", "🔗 구글 드라이브 / 시트 URL 연동", "✍️ 직접 입력"],
            horizontal=True,
            key="u_s_survey_mode"
        )

        s_survey = ""
        selected_student_name = ""
        detected_survey_career = ""
        survey_qa_count = 0

        if s_survey_mode.startswith("📁"):
            s_survey_file = st.file_uploader(
                "구글 설문지 응답 시트 업로드 (.xlsx, .csv)",
                type=["xlsx", "csv"],
                key="u_s_survey_file",
                help="한 번 올려두면 아래 학생 드롭다운에서 학번만 바꿔가며 연속 작성할 수 있습니다."
            )
            if s_survey_file is not None:
                try:
                    st.session_state["u_single_survey_df"] = load_survey_from_uploaded_file(s_survey_file)
                except Exception as e:
                    st.error(f"설문 파일 읽기 오류: {e}")

        elif s_survey_mode.startswith("🔗"):
            g_col1, g_col2 = st.columns([3.3, 1])
            with g_col1:
                s_drive_url = st.text_input(
                    "구글 스프레드시트 또는 구글 드라이브 파일 공유 URL",
                    placeholder="https://docs.google.com/spreadsheets/d/... 또는 https://drive.google.com/file/d/...",
                    key="u_s_drive_url"
                )
            with g_col2:
                st.write("")
                st.write("")
                if st.button("🔄 연동하기", key="u_s_drive_btn", use_container_width=True):
                    if not s_drive_url.strip():
                        st.warning("URL을 입력해 주세요.")
                    else:
                        try:
                            with st.spinner("구글 드라이브/시트에서 설문 응답을 불러오는 중..."):
                                st.session_state["u_single_survey_df"] = load_survey_from_google_url(s_drive_url)
                            st.success(f"✅ 설문 응답 {len(st.session_state['u_single_survey_df'])}건을 연동했습니다.")
                        except Exception as e:
                            st.error(str(e))
        else:
            s_survey = st.text_area(
                "학생 설문 응답 / 자기평가 직접 붙여넣기",
                height=100,
                placeholder="학생이 작성한 활동 동기, 탐구 과정, 성장 내용을 붙여넣으세요.",
                key="u_s_survey_manual"
            )

        # 파일 또는 구글 드라이브에서 설문이 로드된 경우 학생 선택 UI 표시
        if not s_survey_mode.startswith("✍️") and st.session_state["u_single_survey_df"] is not None:
            sdf = st.session_state["u_single_survey_df"]
            if not sdf.empty:
                scols = list(sdf.columns)
                def _find_col(keywords, add_none=False):
                    opts = (["(선택 안 함)"] + scols) if add_none else scols
                    for idx_c, cname in enumerate(opts):
                        if any(k in str(cname) for k in keywords):
                            return idx_c
                    return 0

                with st.expander(f"⚙️ 설문 열 매핑 설정 (총 {len(sdf)}명 연동됨 · 자동 인식)", expanded=False):
                    mc1, mc2, mc3 = st.columns(3)
                    with mc1:
                        s_id_c = st.selectbox("학번/번호 열", scols, index=_find_col(["학번", "번호"]), key="u_s_map_id")
                    with mc2:
                        s_name_c = st.selectbox("이름 열(마스킹용)", ["(선택 안 함)"] + scols, index=_find_col(["이름", "성명"], True), key="u_s_map_name")
                    with mc3:
                        s_career_c = st.selectbox("희망 진로 열", ["(선택 안 함)"] + scols, index=_find_col(["진로", "관심"], True), key="u_s_map_career")

                    excl_c = {s_id_c, s_name_c, s_career_c}
                    default_qa = [
                        c for c in scols
                        if c not in excl_c and not any(sk in str(c).lower() for sk in ["타임스탬프", "timestamp", "이메일", "email"])
                    ]
                    s_qa_c = st.multiselect("참조할 설문 문항", scols, default=default_qa, key="u_s_map_qa")

                # 학생 선택 드롭다운 생성
                student_options = ["(설문 학생 선택 안 함)"]
                for r_idx, r_row in sdf.iterrows():
                    r_id = str(r_row[s_id_c]).strip() if pd.notna(r_row[s_id_c]) else f"행{r_idx+1}"
                    if r_id.endswith(".0"):
                        r_id = r_id[:-2]
                    r_name = str(r_row[s_name_c]).strip() if (s_name_c != "(선택 안 함)" and pd.notna(r_row[s_name_c])) else ""
                    label = f"{r_id} - {r_name}" if r_name else r_id
                    student_options.append(f"[{r_idx + 1}] {label}")

                chosen_student_idx = st.selectbox(
                    "👤 설문 응답을 불러올 학생 선택",
                    range(len(student_options)),
                    format_func=lambda i: student_options[i],
                    key="u_s_pick_student"
                )

                if chosen_student_idx > 0:
                    target_row = sdf.iloc[chosen_student_idx - 1]
                    if s_name_c != "(선택 안 함)" and pd.notna(target_row[s_name_c]):
                        selected_student_name = str(target_row[s_name_c]).strip()
                    if s_career_c != "(선택 안 함)" and pd.notna(target_row[s_career_c]):
                        detected_survey_career = str(target_row[s_career_c]).strip()

                    qa_lines = []
                    for qc in s_qa_c:
                        val = target_row[qc]
                        if pd.notna(val) and str(val).strip():
                            masked_val = mask_student_name(str(val).strip(), selected_student_name)
                            qa_lines.append(f"[질문] {qc}\n[학생 답변] {masked_val}")
                    s_survey = "\n\n".join(qa_lines)
                    survey_qa_count = len(qa_lines)

                    with st.expander(f"📋 선택한 학생의 설문 응답 미리보기 ({survey_qa_count}문항 · 실명 자동 마스킹)", expanded=False):
                        if s_survey:
                            st.text(s_survey)
                        else:
                            st.caption("선택된 문항에 응답 내용이 없습니다.")

        # -------------------------------------------------
        # ② 희망 진로 (설문 자동 감지 지원)
        # -------------------------------------------------
        career_placeholder = (
            f"비워두면 설문 응답('{detected_survey_career}')이 자동 적용됩니다"
            if detected_survey_career else "예: 화학공학, 생명과학, 의약학, 물리학 등"
        )
        s_career_input = st.text_input("② 학생 희망 진로 / 관심 분야 (선택)", placeholder=career_placeholder, key="u_s_career")
        s_career = s_career_input.strip() if s_career_input.strip() else detected_survey_career
        if not s_career_input.strip() and detected_survey_career:
            st.caption(f"↳ 설문에서 자동 연동된 희망 진로: **{detected_survey_career}**")

        # -------------------------------------------------
        # ③ 교사 관찰 체크리스트 (체크 방식 + 선택 1줄 메모)
        # -------------------------------------------------
        total_obs_items = sum(len(v) for v in TEACHER_OBSERVATION_CHECKLIST.values())
        with st.expander("③ 교사 관찰 체크리스트 (해당 역량 클릭하여 체크)", expanded=True):
            cb_idx = 0
            checked_observations = []
            for cat_title, items in TEACHER_OBSERVATION_CHECKLIST.items():
                st.markdown(f"**{cat_title}**")
                for item_text in items:
                    cb_key = f"s_obs_cb_{cb_idx}"
                    if st.checkbox(item_text, key=cb_key):
                        checked_observations.append(item_text)
                    cb_idx += 1

            extra_c1, extra_c2 = st.columns([3.2, 1])
            with extra_c1:
                s_extra_note = st.text_input(
                    "➕ 추가 특이사항 (선택 · 1줄 메모)",
                    placeholder="체크 항목 외에 꼭 넣고 싶은 구체적 사례가 있을 때만 입력",
                    key="u_s_extra_note"
                )
            with extra_c2:
                st.write("")
                st.write("")
                st.button(
                    "🔄 체크 초기화",
                    on_click=reset_single_checklist,
                    args=(total_obs_items,),
                    use_container_width=True
                )

        # 체크된 관찰 항목과 추가 메모 결합
        obs_lines = [f"- {item}" for item in checked_observations]
        if s_extra_note.strip():
            obs_lines.append(f"- (교사 추가 관찰) {mask_student_name(s_extra_note.strip(), selected_student_name)}")
        s_notes = "\n".join(obs_lines)

        # -------------------------------------------------
        # ④ 보고서 파일 & ⑤ 인포그래픽 작품 파일
        # -------------------------------------------------
        f_col1, f_col2 = st.columns(2)
        with f_col1:
            s_report_files = st.file_uploader(
                "④ 탐구·실험 보고서 (텍스트 추출)",
                type=["pdf", "docx", "hwpx", "txt"],
                accept_multiple_files=True,
                key="u_s_reports"
            )
        with f_col2:
            s_info_files = st.file_uploader(
                "⑤ 인포그래픽 작품 (1단계 시각 분석 → 2단계 초안 반영)",
                type=["pdf", "png", "jpg", "jpeg", "webp"],
                accept_multiple_files=True,
                key="u_s_infographics"
            )

        s_max_pages = 2
        if s_info_files:
            if not HAS_PYMUPDF and any(f.name.lower().endswith(".pdf") for f in s_info_files):
                st.error("⚠️ PDF 인포그래픽 분석을 위해 `pip install pymupdf` 설치가 필요합니다.")
            s_max_pages = st.slider("인포그래픽 파일당 최대 분석 페이지 수", 1, 5, 2, key="u_s_max_p")

        s_reports_text = ""
        if s_report_files:
            for rf in s_report_files:
                raw_rep = extract_text_from_file(rf)
                s_reports_text += f"\n--- [보고서: {rf.name}] ---\n{mask_student_name(raw_rep, selected_student_name)}\n"
            with st.expander(f"📄 추출된 보고서 텍스트 확인 ({len(s_report_files)}건)"):
                st.text(s_reports_text[:2500] + ("\n... (이하 생략)" if len(s_reports_text) > 2500 else ""))

        s_info_images = []
        if s_info_files:
            try:
                for inf in s_info_files:
                    s_info_images.extend(render_infographic_to_images(inf, max_pages=s_max_pages))
                with st.expander(f"🖼️ 인포그래픽 작품 미리보기 (총 {len(s_info_images)}페이지)", expanded=True):
                    for idx_im, (_, im_bytes) in enumerate(s_info_images):
                        st.image(im_bytes, caption=f"인포그래픽 이미지 {idx_im + 1}", use_container_width=True)
            except Exception as e:
                st.error(f"인포그래픽 변환 오류: {e}")

        # 현재 수합 현황 요약 배지
        summary_badges = []
        if checked_observations or s_extra_note.strip():
            obs_cnt_txt = f"{len(checked_observations)}개 체크" + ("+메모" if s_extra_note.strip() else "")
            summary_badges.append(f"✅ 교사관찰({obs_cnt_txt})")
        if s_survey.strip():
            sv_txt = f"{survey_qa_count}문항" if survey_qa_count > 0 else "직접입력"
            summary_badges.append(f"✅ 설문({sv_txt})")
        if s_report_files:
            summary_badges.append(f"✅ 보고서({len(s_report_files)}건)")
        if s_info_images:
            summary_badges.append(f"✅ 인포그래픽({len(s_info_images)}p)")
        
        if summary_badges:
            st.success("**현재 수합된 자료:** " + "  |  ".join(summary_badges))
        else:
            st.info("위 항목 중 보유하신 자료를 1개 이상 체크·선택 또는 업로드해 주세요.")

        gen_single_btn = st.button(
            "✨ 전체 수합 자료로 통합 초안 생성 (인포그래픽 분석 자동 반영)",
            type="primary", use_container_width=True, key="u_s_gen"
        )

        # 생성 실행 (우측 out_col 위젯 생성 전에 session_state 갱신)
        if gen_single_btn:
            if not api_key:
                st.error("좌측 사이드바에 OpenRouter API Key를 먼저 입력해 주세요.")
            elif not summary_badges:
                st.warning("최소 1개 이상의 자료를 선택·체크 또는 업로드해 주세요.")
            else:
                progress_notice = st.empty()
                try:
                    client = get_openrouter_client(api_key)
                    analysis_text = ""

                    if s_info_images:
                        progress_notice.info(f"🎨 [1/2단계] 인포그래픽({len(s_info_images)}p) 시각 분석 중... ({model_name})")
                        analysis_text = analyze_infographic_stage1(
                            client, s_info_images, main_category, sub_type,
                            common_context, model_name=model_name
                        )
                        st.session_state["u_single_analysis"] = analysis_text
                        progress_notice.info("✅ [1/2단계 완료] 인포그래픽 분석 결과를 바탕으로 [2/2단계] 통합 초안 생성 중...")
                    else:
                        st.session_state["u_single_analysis"] = ""
                        progress_notice.info(f"📝 수합된 자료로 통합 초안 생성 중... ({model_name})")

                    draft_out = generate_final_draft_stage2(
                        client, main_category, sub_type, max_bytes, target_chars,
                        st.session_state.editable_guide, common_context,
                        s_career, s_notes,
                        survey_text=s_survey,
                        reports_text=s_reports_text,
                        infographic_analysis=analysis_text,
                        model_name=model_name
                    )
                    st.session_state["u_single_draft"] = draft_out
                    progress_notice.success("🎉 생성 완료! 우측에서 1단계 분석 결과와 2단계 통합 초안을 확인하세요.")
                except Exception as e:
                    progress_notice.empty()
                    st.error(f"생성 중 오류: {str(e)}")

    with out_col:
        st.subheader("🎨 1단계: 인포그래픽 시각 분석 결과 (초안에 자동 반영됨)")
        edited_u_analysis = st.text_area(
            "인포그래픽 분석 내용을 직접 수정하거나 보완한 뒤 아래 버튼으로 초안만 다시 생성할 수 있습니다.",
            height=210,
            key="u_single_analysis",
            placeholder="인포그래픽(PDF/이미지)을 올리고 생성하면 시각 분석 결과가 여기에 먼저 채워지며, 최종 초안에 자동으로 반영됩니다."
        )
        
        if edited_u_analysis.strip():
            if st.button("🔄 수정한 인포그래픽 분석 반영하여 초안만 다시 생성", use_container_width=True, key="u_s_regen_from_analysis"):
                if not api_key:
                    st.error("OpenRouter API Key를 먼저 입력해 주세요.")
                else:
                    try:
                        client = get_openrouter_client(api_key)
                        with st.spinner("📝 수정된 인포그래픽 분석 내용을 반영하여 초안을 다시 작성 중입니다..."):
                            st.session_state["u_single_draft"] = generate_final_draft_stage2(
                                client, main_category, sub_type, max_bytes, target_chars,
                                st.session_state.editable_guide, common_context,
                                s_career, s_notes,
                                survey_text=s_survey,
                                reports_text=s_reports_text,
                                infographic_analysis=edited_u_analysis,
                                model_name=model_name
                            )
                        st.success("✅ 수정된 인포그래픽 분석 내용이 초안에 반영되었습니다.")
                    except Exception as e:
                        st.error(f"재생성 중 오류: {str(e)}")

        st.divider()
        st.subheader("📝 2단계: 최종 통합 나이스(NEIS) 초안 (수정 가능)")
        edited_u_single = st.text_area(
            "초안 확인 및 수정 (수정 후 바깥 영역 클릭 시 바이트 갱신)",
            height=300,
            key="u_single_draft"
        )
        
        sb = calculate_neis_bytes(edited_u_single)
        sc = len(edited_u_single)
        sm1, sm2 = st.columns(2)
        sm1.metric("글자 수 (공백 포함)", f"{sc} 자")
        s_delta = f"여유 {max_bytes - sb} B" if sb <= max_bytes else f"초과 {sb - max_bytes} B"
        sm2.metric(f"나이스 바이트 (최대 {max_bytes} B)", f"{sb} B", delta=s_delta,
                   delta_color="normal" if sb <= max_bytes else "inverse")
        
        if sb > max_bytes:
            st.error(f"⚠️ 나이스 입력 제한({max_bytes} B)을 초과했습니다.")
        elif sb > 0:
            st.success("✅ 나이스 입력 가능 분량입니다.")

# =========================================================
# TAB 2: 학급 전체 통합 수합 · 일괄 생성 (2단계 연쇄 처리)
# =========================================================
with tab_batch:
    st.subheader(f"1단계: 학급 전체 자료 한 번에 올리기 (적용 템플릿: {sub_type})")
    st.caption(
        "4가지 자료 중 **가지고 계신 것만 선택적으로 업로드**하면 학번(번호)·이름 기준으로 자동 수합됩니다. "
        "인포그래픽이 있는 학생은 **1단계 시각 분석 → 2단계 분석 결과 반영 통합 초안** 순으로 자동 처리됩니다."
    )

    r1_c1, r1_c2 = st.columns(2)
    with r1_c1:
        st.markdown("##### ① 학생 명단 & 교사 관찰 엑셀 (선택)")
        st.download_button(
            label="📥 명단·관찰 입력 양식 다운로드 (.xlsx)",
            data=create_sample_excel(),
            file_name="생기부_통합수합_명단양식.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="u_b_sample_dl"
        )
        b_excel_file = st.file_uploader("명단·교사관찰 엑셀 (.xlsx)", type=["xlsx"], key="u_b_excel")

    with r1_c2:
        st.markdown("##### ② 구글 설문지 응답 (선택)")
        s_load_mode = st.radio(
            "설문 불러오기 방식",
            ["📁 파일 업로드 (.xlsx/.csv) 권장", "🔗 구글 드라이브 / 시트 URL"],
            horizontal=True,
            key="u_b_survey_mode"
        )
        if s_load_mode.startswith("📁"):
            b_survey_file = st.file_uploader("구글 설문 응답 시트 (.xlsx, .csv)", type=["xlsx", "csv"], key="u_b_survey_file")
            if b_survey_file is not None:
                try:
                    st.session_state.u_batch_survey_df = load_survey_from_uploaded_file(b_survey_file)
                except Exception as e:
                    st.error(f"설문 파일 읽기 오류: {e}")
            else:
                st.session_state.u_batch_survey_df = None
        else:
            su1, su2 = st.columns([3, 1])
            with su1:
                b_gsheet_url = st.text_input("구글 드라이브 / 시트 URL", placeholder="https://docs.google.com/spreadsheets/d/...", key="u_b_gs_url")
            with su2:
                st.write("")
                st.write("")
                if st.button("🔄 불러오기", key="u_b_gs_btn", use_container_width=True) and b_gsheet_url:
                    try:
                        st.session_state.u_batch_survey_df = load_survey_from_google_url(b_gsheet_url)
                        st.success(f"설문 {len(st.session_state.u_batch_survey_df)}건 로드 완료")
                    except Exception as e:
                        st.error(str(e))

    r2_c1, r2_c2 = st.columns(2)
    with r2_c1:
        st.markdown("##### ③ 학생 탐구·실험 보고서 파일들 (선택 · 텍스트 추출)")
        b_report_files = st.file_uploader(
            "보고서 파일 일괄 업로드 (PDF, DOCX, HWPX, TXT)",
            type=["pdf", "docx", "hwpx", "txt"],
            accept_multiple_files=True,
            key="u_b_reports"
        )
    with r2_c2:
        st.markdown("##### ④ 학생 인포그래픽·포스터 작품들 (선택 · 시각 분석 후 초안 반영)")
        b_info_files = st.file_uploader(
            "인포그래픽 파일 일괄 업로드 (PDF, PNG, JPG, WEBP)",
            type=["pdf", "png", "jpg", "jpeg", "webp"],
            accept_multiple_files=True,
            key="u_b_infographics"
        )
        if b_info_files and not HAS_PYMUPDF and any(f.name.lower().endswith(".pdf") for f in b_info_files):
            st.error("⚠️ PDF 인포그래픽 분석을 위해 `pip install pymupdf` 설치가 필요합니다.")

    b_excel_df = None
    if b_excel_file is not None:
        try:
            b_excel_df = pd.read_excel(b_excel_file, dtype={"번호": str})
            if "번호" not in b_excel_df.columns:
                st.error("명단 엑셀에 '번호' 열이 없습니다. 양식을 확인해 주세요.")
                b_excel_df = None
        except Exception as e:
            st.error(f"명단 엑셀 읽기 오류: {e}")

    b_survey_df = st.session_state.get("u_batch_survey_df", None)
    b_survey_cfg = None
    if b_survey_df is not None and not b_survey_df.empty:
        with st.expander(f"📋 구글 설문지 문항 매핑 설정 (총 {len(b_survey_df)}건 불러옴)", expanded=True):
            s_cols = list(b_survey_df.columns)
            def find_idx(keywords, add_none=False):
                opts = (["(선택 안 함)"] + s_cols) if add_none else s_cols
                for i, c in enumerate(opts):
                    if any(k in str(c) for k in keywords):
                        return i
                return 0

            sc1, sc2, sc3 = st.columns(3)
            with sc1:
                s_id_col = st.selectbox("학번 / 번호 열", s_cols, index=find_idx(["학번", "번호"]), key="u_b_s_id")
            with sc2:
                s_name_col = st.selectbox("이름 열 (AI 미전송)", ["(선택 안 함)"] + s_cols, index=find_idx(["이름", "성명"], True), key="u_b_s_name")
            with sc3:
                s_career_col = st.selectbox("희망 진로 열", ["(선택 안 함)"] + s_cols, index=find_idx(["진로", "관심"], True), key="u_b_s_career")

            excl = {s_id_col, s_name_col, s_career_col}
            def_qa = [c for c in s_cols if c not in excl and not any(sk in str(c).lower() for sk in ["타임스탬프", "timestamp", "이메일", "email"])]
            s_qa_cols = st.multiselect("통합 초안에 참조할 설문 문항 선택", options=s_cols, default=def_qa, key="u_b_s_qa")
            s_dedup = st.checkbox("동일 학번이 설문을 여러 번 제출한 경우 최신 응답만 사용", value=True, key="u_b_s_dedup")

            b_survey_cfg = {
                "id_col": s_id_col,
                "name_col": s_name_col,
                "career_col": s_career_col,
                "qa_cols": s_qa_cols,
                "dedup_latest": s_dedup,
            }

    aggregated_list = aggregate_student_records(
        b_excel_df, b_survey_df, b_survey_cfg, b_report_files, b_info_files
    )

    if aggregated_list:
        st.divider()
        st.subheader(f"2단계: 학생별 통합 수합 현황 확인 (총 {len(aggregated_list)}명)")

        agg_preview = []
        for rec in aggregated_list:
            has_any = bool(rec["teacher_notes"] or rec["survey_qa"] or rec["report_files"] or rec["infographic_files"])
            agg_preview.append({
                "번호": rec["display_id"],
                "이름": rec["name"] if rec["name"] else "-",
                "희망진로": rec["career"] if rec["career"] else "-",
                "교사관찰": "있음" if rec["teacher_notes"] else "-",
                "구글설문": f"{len(rec['survey_qa'])}문항" if rec["survey_qa"] else "-",
                "보고서(텍스트)": ", ".join([f.name for f in rec["report_files"]]) if rec["report_files"] else "-",
                "인포그래픽(시각)": ", ".join([f.name for f in rec["infographic_files"]]) if rec["infographic_files"] else "-",
                "수합상태": "생성 가능" if has_any else "자료 없음(건너뜀)"
            })

        st.dataframe(pd.DataFrame(agg_preview), use_container_width=True, hide_index=True)

        with st.expander("🔍 특정 학생 수합 원문 미리보기 (생성 전 점검용)"):
            sel_labels = [f"{r['display_id']} ({r['name'] or '이름미입력'})" for r in aggregated_list]
            chosen_idx = st.selectbox("확인할 학생 선택", range(len(sel_labels)), format_func=lambda i: sel_labels[i], key="u_b_peek")
            peek_rec = aggregated_list[chosen_idx]
            st.markdown(f"**희망 진로:** {peek_rec['career'] or '미지정'}")
            st.markdown(f"**교사 관찰 메모:** {peek_rec['teacher_notes'] or '없음'}")
            if peek_rec["survey_qa"]:
                st.markdown("**구글 설문 응답:**")
                for q, a in peek_rec["survey_qa"]:
                    st.markdown(f"- *{q}*: {a}")
            if peek_rec["report_files"]:
                st.markdown(f"**매칭된 보고서:** {', '.join([f.name for f in peek_rec['report_files']])}")
            if peek_rec["infographic_files"]:
                st.markdown(f"**매칭된 인포그래픽:** {', '.join([f.name for f in peek_rec['infographic_files']])}")

        b_opt1, b_opt2 = st.columns(2)
        with b_opt1:
            b_delay = st.number_input("API 호출 간 대기 시간(초)", min_value=0.5, max_value=10.0, value=2.5, step=0.5, key="u_b_delay")
        with b_opt2:
            b_max_info_pages = st.slider("인포그래픽 파일당 최대 분석 페이지 수", min_value=1, max_value=4, value=2, key="u_b_info_pages")

        if st.button(f"🚀 수합된 자료로 총 {len(aggregated_list)}명 통합 초안 일괄 생성 시작", type="primary", use_container_width=True, key="u_b_start"):
            if not api_key:
                st.error("좌측 사이드바에 OpenRouter API Key를 먼저 입력해 주세요.")
            else:
                client = get_openrouter_client(api_key)
                progress_bar = st.progress(0)
                status_text = st.empty()
                final_results = []
                total = len(aggregated_list)

                for idx, rec in enumerate(aggregated_list):
                    sid = rec["display_id"]
                    sname = rec["name"]
                    career = rec["career"]
                    notes = mask_student_name(rec["teacher_notes"], sname)

                    qa_blocks = [
                        f"[질문] {q}\n[학생 답변] {mask_student_name(a, sname)}"
                        for q, a in rec["survey_qa"]
                    ]
                    combined_survey = "\n\n".join(qa_blocks)

                    combined_reports = ""
                    for rf in rec["report_files"]:
                        masked_r = mask_student_name(extract_text_from_file(rf), sname)
                        combined_reports += f"\n--- [보고서: {rf.name}] ---\n{masked_r}\n"

                    combined_images = []
                    info_render_err = ""
                    for inf in rec["infographic_files"]:
                        try:
                            imgs = render_infographic_to_images(inf, max_pages=b_max_info_pages)
                            combined_images.extend(imgs)
                        except Exception as e:
                            info_render_err = str(e)
                    combined_images = combined_images[:4]

                    src_tags = []
                    if notes:
                        src_tags.append("관찰")
                    if qa_blocks:
                        src_tags.append(f"설문({len(qa_blocks)})")
                    if rec["report_files"]:
                        src_tags.append(f"보고서({len(rec['report_files'])})")
                    if combined_images:
                        src_tags.append(f"인포그래픽({len(combined_images)}p)")
                    src_summary = " + ".join(src_tags) if src_tags else "자료 없음"

                    if not src_tags:
                        analysis_res = ""
                        draft_res = f"[인포그래픽 변환 오류: {info_render_err}]" if info_render_err else ""
                        note_status = "오류" if info_render_err else "자료 없음(건너뜀)"
                    else:
                        analysis_res = ""
                        try:
                            if combined_images:
                                status_text.info(f"🎨 ({idx + 1}/{total}) {sid}번 학생 [1/2단계] 인포그래픽 시각 분석 중...")
                                analysis_res = analyze_infographic_stage1(
                                    client, combined_images, main_category, sub_type,
                                    common_context, model_name=model_name
                                )
                                time.sleep(min(b_delay, 2.0))

                            step_txt = "[2/2단계] 인포그래픽 분석 포함 통합 초안 생성 중..." if analysis_res else "통합 초안 생성 중..."
                            status_text.info(f"📝 ({idx + 1}/{total}) {sid}번 학생 {step_txt} [{src_summary}]")
                            draft_res = generate_final_draft_stage2(
                                client, main_category, sub_type, max_bytes, target_chars,
                                st.session_state.editable_guide, common_context,
                                career, notes,
                                survey_text=combined_survey,
                                reports_text=combined_reports,
                                infographic_analysis=analysis_res,
                                model_name=model_name
                            )
                            b_len = calculate_neis_bytes(draft_res)
                            note_status = "적합" if b_len <= max_bytes else f"바이트 초과(+{b_len - max_bytes}B)"
                        except Exception as e:
                            draft_res = f"[오류 발생: {str(e)}]"
                            note_status = "오류"

                        if idx < total - 1:
                            time.sleep(b_delay)

                    final_results.append({
                        "번호": sid,
                        "이름": sname,
                        "희망진로": career,
                        "수합된 자료": src_summary,
                        "인포그래픽 시각 분석": analysis_res,
                        "생성된 초안": draft_res,
                        "글자수": len(draft_res),
                        "나이스 바이트": calculate_neis_bytes(draft_res),
                        "검토상태": note_status
                    })
                    progress_bar.progress((idx + 1) / total)

                st.session_state.u_batch_result_df = pd.DataFrame(final_results)
                status_text.success(f"🎉 총 {total}명의 통합 수합 초안 생성이 완료되었습니다!")

    if "u_batch_result_df" in st.session_state and not st.session_state.u_batch_result_df.empty:
        st.divider()
        st.subheader("3단계: 통합 초안 결과 확인·수정 및 엑셀 다운로드")

        edited_final = st.data_editor(
            st.session_state.u_batch_result_df,
            use_container_width=True,
            num_rows="fixed",
            key="u_b_result_editor",
            column_config={
                "인포그래픽 시각 분석": st.column_config.TextColumn(width="medium"),
                "생성된 초안": st.column_config.TextColumn(width="large"),
                "글자수": st.column_config.NumberColumn(disabled=True),
                "나이스 바이트": st.column_config.NumberColumn(disabled=True),
            }
        )
        edited_final["글자수"] = edited_final["생성된 초안"].apply(lambda x: len(str(x)) if pd.notna(x) else 0)
        edited_final["나이스 바이트"] = edited_final["생성된 초안"].apply(calculate_neis_bytes)
        edited_final["검토상태"] = edited_final["나이스 바이트"].apply(
            lambda b: "비어있음" if b == 0 else ("적합" if b <= max_bytes else f"초과(+{b - max_bytes}B)")
        )

        safe_fname = f"통합수합_{main_category}_{sub_type}_초안.xlsx".replace(" ", "").replace("/", "_")
        st.download_button(
            label=f"💾 최종 통합 초안 엑셀 다운로드 ({safe_fname})",
            data=export_result_excel(edited_final),
            file_name=safe_fname,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
            key="u_b_download"
        )