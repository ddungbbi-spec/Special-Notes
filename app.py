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
# 1. 활동별 / 교과별 프롬프트 템플릿 정의 (총 14종)
# ---------------------------------------------------------

PROMPT_TEMPLATES = {
    "교과 세특 (과학)": {
        "max_bytes": 1500,
        "default_chars": 450,
        "subtypes": {
            "통합과학1 - 통합 개념·주제 탐구형": {
                "desc": "2022 개정 통합과학1(과학의 기초·물질과 규칙성·시스템과 상호작용) 다학문 통합 사고 및 주제 탐구 강조",
                "guide": """- 2022 개정 통합과학1의 핵심 영역(과학의 기초: 측정·단위·신호변환 / 물질과 규칙성: 원소 생성·주기율·화학결합·신소재 / 시스템과 상호작용: 지구·역학적·생명시스템) 중 학생 자료에 나타난 개념을 정확히 반영하여 서술할 것.
- 물리·화학·생명과학·지구과학의 개념을 개별적으로 암기하는 수준을 넘어, 자연 현상을 통합적이고 시스템적인 관점으로 연결하여 이해한 사고 과정을 부각할 것.
- 학생 보고서·설문·작품·관찰 자료에 실제로 제시된 활동과 개념만을 근거로 작성하며, 자료에 없는 단원이나 실험을 임의로 추가하지 말 것.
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
- 보고서 및 설문에 나타난 전문 개념의 이해도, 탐구 방법의 타당성, 자신만의 대안이나 통찰을 도출한 사고의 깊이를 드러낼 것.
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
# 2. 유틸리티 및 OpenRouter 연동 함수
# ---------------------------------------------------------

def get_openrouter_client(api_key):
    """OpenRouter API 클라이언트 생성"""
    return OpenAI(
        base_url="https://openrouter.ai/api/v1",
        api_key=api_key,
        default_headers={
            "HTTP-Referer": "http://localhost:8501",
            "X-Title": "HighSchool Changche Setaek Helper",
        }
    )

def fetch_openrouter_models(free_only=False):
    """OpenRouter 공개 API에서 최신 모델 목록을 조회합니다."""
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

def extract_text_from_file(uploaded_file):
    """업로드된 파일(PDF, DOCX, HWPX, TXT)에서 텍스트를 추출합니다."""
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

def render_infographic_to_images(uploaded_file, max_pages=3, max_px=1600):
    """
    인포그래픽 PDF 또는 이미지 파일을 Vision AI 전송용 이미지 바이트 리스트[(mime, bytes), ...]로 변환합니다.
    긴 변을 최대 max_px로 맞춰 작은 한글 텍스트는 선명하게 유지하면서 용량을 최적화합니다.
    """
    uploaded_file.seek(0)
    raw_bytes = uploaded_file.read()
    ext = uploaded_file.name.split('.')[-1].lower()
    images = []

    if ext == "pdf":
        if not HAS_PYMUPDF:
            raise ImportError("PDF 인포그래픽 시각 분석을 위해 'pymupdf' 설치가 필요합니다. (pip install pymupdf)")
        doc = fitz.open(stream=raw_bytes, filetype="pdf")
        try:
            page_count = min(len(doc), max_pages)
            for i in range(page_count):
                page = doc.load_page(i)
                rect = page.rect
                longest = max(rect.width, rect.height)
                zoom = min(2.0, max_px / longest) if longest > 0 else 1.5
                mat = fitz.Matrix(zoom, zoom)
                pix = page.get_pixmap(matrix=mat, alpha=False)
                img_bytes = pix.tobytes("jpeg")
                images.append(("image/jpeg", img_bytes))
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
    """텍스트에 포함된 학생 실명을 '학생'으로 비식별화합니다."""
    if not text or not student_name or pd.isna(student_name):
        return text
    name_str = str(student_name).strip()
    if len(name_str) >= 2:
        return text.replace(name_str, "학생")
    return text

def match_files_for_student(student_id, uploaded_files):
    """파일명이 학생 번호(또는 학번)로 시작하는 파일들을 매칭합니다."""
    if pd.isna(student_id) or not uploaded_files:
        return []
    
    sid = str(student_id).strip()
    if sid.endswith(".0"):
        sid = sid[:-2]
        
    sid_no_zero = sid.lstrip('0') or '0'
    pattern = re.compile(rf"^0*{re.escape(sid_no_zero)}(?=\D|$)")
    
    return [f for f in uploaded_files if pattern.match(f.name.strip())]

def extract_id_from_filename(filename):
    """파일명 앞부분에서 학번/번호(숫자)를 추출합니다. 없으면 파일명(확장자 제외) 반환."""
    base = filename.rsplit('.', 1)[0].strip()
    m = re.match(r"^(\d+)", base)
    return m.group(1) if m else base

def load_google_sheet_from_url(sheet_url):
    """구글 스프레드시트 공유 링크에서 데이터를 DataFrame으로 불러옵니다."""
    match_id = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", sheet_url)
    if not match_id:
        raise ValueError("올바른 구글 스프레드시트 URL이 아닙니다. ('/spreadsheets/d/...' 형태여야 합니다.)")
    
    sheet_id = match_id.group(1)
    match_gid = re.search(r"gid=(\d+)", sheet_url)
    gid_param = f"&gid={match_gid.group(1)}" if match_gid else ""
    
    export_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv{gid_param}"
    
    req = urllib.request.Request(export_url, headers={"User-Agent": "Mozilla/5.0"})
    try:
        with urllib.request.urlopen(req, timeout=15) as response:
            raw_bytes = response.read()
    except urllib.error.HTTPError as e:
        raise PermissionError(f"구글 시트 접근 실패 (HTTP {e.code}). 시트가 비공개 상태라면 파일을 다운로드해 업로드해 주세요.")
        
    head_preview = raw_bytes[:300].decode("utf-8", errors="ignore").lower()
    if "<html" in head_preview or "<!doctype html" in head_preview:
        raise PermissionError(
            "비공개 구글 시트입니다. 보안을 위해 구글 시트에서 [파일 > 다운로드 > .xlsx 또는 .csv]로 내려받아 "
            "'파일 업로드' 방식을 사용해 주세요."
        )
        
    return pd.read_csv(io.BytesIO(raw_bytes), dtype=str)

def create_sample_excel():
    """일괄 작성용 샘플 엑셀 파일 생성"""
    sample_df = pd.DataFrame({
        "번호": ["10101", "10102", "10103"],
        "이름(AI미전송)": ["김OO", "이OO", "박OO"],
        "희망진로": ["화학공학", "생명과학", "신소재공학"],
        "교사관찰내용": [
            "간이 열량계 실험 시 열손실 오차의 원인을 스스로 분석하고 스티로폼 이중 단열을 제안하여 실험 정확도를 높임.",
            "운동량과 충격량 단원 탐구 시 충돌 시간과 평균 힘의 관계를 그래프로 시각화하고 논리적으로 발표함.",
            "기후변화와 에너지 전환 단원에서 지역 전력 소비 통계를 해석하며 신재생 에너지의 장단점을 균형 있게 비교함."
        ]
    })
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        sample_df.to_excel(writer, index=False, sheet_name="명단입력")
        ws = writer.sheets["명단입력"]
        ws.column_dimensions['A'].width = 12
        ws.column_dimensions['B'].width = 16
        ws.column_dimensions['C'].width = 18
        ws.column_dimensions['D'].width = 70
    return output.getvalue()

def export_result_excel(df):
    """결과 DataFrame을 컬럼명 기반으로 가독성 좋게 서식 적용하여 엑셀로 변환"""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="초안결과")
        ws = writer.sheets["초안결과"]
        
        width_rules = {
            "번호": 12, "학번/파일": 16, "이름": 14, "희망진로": 16,
            "참고 보고서": 25, "참고 자료": 25, "파일명": 26,
            "작품 시각 분석": 55, "생성된 초안": 75,
            "글자수": 10, "나이스 바이트": 14, "검토상태": 14
        }
        for idx, col_name in enumerate(df.columns, start=1):
            col_letter = ws.cell(row=1, column=idx).column_letter
            ws.column_dimensions[col_letter].width = width_rules.get(col_name, 20)
                
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
    return output.getvalue()

def generate_draft(client, main_cat, sub_type, max_bytes, target_chars,
                   template_guide, common_context, career, teacher_notes,
                   reports_text="", survey_text="", model_name="openrouter/free"):
    """텍스트 기반(보고서·설문·관찰 메모) 초안 생성"""
    system_instruction = f"""
당신은 대한민국 고등학교의 베테랑 교사이자 2022 개정 교육과정 학교생활기록부(나이스) 기재 전문가입니다.
제공된 학생의 보고서, 구글 설문지 기초자료(자기평가), 교사 관찰 메모, 공통 활동 배경을 종합하여 '{main_cat} ({sub_type})' 특기사항 초안을 작성하세요.

[영역 및 활동 유형별 특화 작성 지침]
{template_guide}

[나이스(NEIS) 공통 필수 규칙]
1. 문체: 모든 문장은 반드시 명사형 종결 어미('~함.', '~임.', '~보임.', '~드러냄.', '~기여함.' 등)로 끝맺으세요.
2. 분량: 공백 포함 약 {target_chars}자 내외로 작성하며, 절대 {max_bytes}바이트를 초과하지 않도록 조절하세요.
3. 사실 기반 및 설문 응답 처리:
   - 제공된 자료에 없는 실험, 개념, 활동은 절대 임의로 지어내지 마세요.
   - 학생이 구글 설문에 적은 주관적·과장된 표현이나 구어체는 구체적 활동 사실에 기반한 객관적 교사 관찰 시점으로 순화·재구성하세요.
4. 기재 금지 사항 및 용어 순화 절대 엄수:
   - 특정 대학명, 외부 기관명, 상호명, 강사명, 교외 대회·수상 실적, 공인어학성적, 모의고사 성적, 사교육 유발 요소, 부모의 직업 암시 내용 절대 제외.
   - '논문', '소논문' 같은 표현은 반드시 '탐구 보고서', '주제 탐구' 등으로 순화하세요.
   - 학생의 실명은 절대 적지 마세요(주어 생략).
5. 출력 형식: 불필요한 제목, 번호, 인사말, 마크다운 기호 없이 나이스에 바로 붙여넣을 수 있는 단일 문단 한국어 본문만 출력하세요.
"""
    user_prompt = f"""
[작성 영역]: {main_cat} > {sub_type}

[전체 학생 공통 활동 배경 / 교과 성취기준]:
{common_context if common_context else "별도 지정 없음"}

[학생 희망 진로 / 관심 분야]:
{career if career else "미지정"}

[교사 개별 관찰 내용]:
{teacher_notes if teacher_notes else "없음"}

[학생 구글 설문지 응답 (자기평가 기초자료)]:
{survey_text if survey_text else "없음"}

[학생 제출 보고서 추출 내용]:
{reports_text if reports_text else "없음"}
"""
    for attempt in range(2):
        try:
            response = client.chat.completions.create(
                model=model_name,
                messages=[
                    {"role": "system", "content": system_instruction},
                    {"role": "user", "content": user_prompt},
                ],
                temperature=0.5,
            )
            content = response.choices[0].message.content
            return content.strip() if content else ""
        except Exception as e:
            if "429" in str(e) and attempt == 0:
                time.sleep(15)
                continue
            raise e

def analyze_infographic_vision(client, images, main_cat, sub_type, max_bytes, target_chars,
                               template_guide, common_context, career, teacher_notes,
                               model_name="google/gemini-2.5-flash"):
    """
    OpenRouter Vision 모델을 이용해 인포그래픽 이미지(PDF 렌더링 포함)의
    ① 시각적·내용적 정밀 분석 리포트와 ② 나이스 특기사항 초안을 동시에 생성합니다.
    """
    system_instruction = f"""
당신은 대한민국 고등학교의 베테랑 교사이자 2022 개정 교육과정 학교생활기록부(나이스) 및 시각 자료(인포그래픽) 평가 전문가입니다.
학생이 제출한 인포그래픽 작품 이미지를 시각적·내용적으로 정밀 분석한 뒤, '{main_cat} ({sub_type})' 기준에 맞는 평가 분석과 나이스 특기사항 초안을 작성하세요.

[영역 및 활동 유형별 특화 작성 지침]
{template_guide}

[인포그래픽 평가 핵심 관점]
1. 교과/탐구 개념의 정확성: 작품에 담긴 핵심 주제, 과학/교과 원리, 통계·데이터 인용의 타당성과 깊이.
2. 정보 구조화 및 시각화 전략: 제목-소제목 위계, 도표·그래프·다이어그램·입자 모형·흐름도·아이콘·색상 대비 등을 활용해 복잡한 정보를 직관적으로 재구성한 능력.
3. 창의성 및 전달력: 독자의 이해를 돕는 구성력, 실생활·사회·진로 연계성.
4. 사실 기반 원칙: 이미지에서 실제로 확인되는 텍스트, 도식, 그래프, 내용만을 근거로 작성하며 보이지 않는 내용은 절대 추측하거나 지어내지 말 것.

[나이스(NEIS) 초안 필수 규칙]
- 모든 문장은 반드시 명사형 종결 어미('~함.', '~임.', '~보임.', '~드러냄.' 등)로 끝맺을 것.
- 초안 분량은 공백 포함 약 {target_chars}자 내외 (절대 {max_bytes}바이트 초과 금지).
- 인포그래픽 이미지 안에 학생의 이름·학번이 적혀 있더라도 출력에는 실명과 학번을 절대 포함하지 말 것(주어 생략).
- 대학명, 교외상, 사교육, 논문/소논문 등 기재 금지어 절대 제외.

[필수 출력 형식 — 구분자 정확히 유지]
===분석===
- **핵심 주제 및 개념 정확도:** (작품에서 파악된 핵심 주제와 교과 개념 이해도)
- **시각화 및 정보 구조화 전략:** (그래프·도식·레이아웃·색상·아이콘 등 시각 표현의 특징)
- **우수한 점 및 창의성:** (학생만의 돋보이는 역량)
- **보완 및 지도 포인트:** (교사가 학생에게 줄 수 있는 피드백 1~2가지)
===초안===
(나이스에 바로 붙여넣을 수 있는 단일 문단 한국어 본문만 작성, 마크다운 기호 금지)
"""
    user_text = f"""
[작성 영역]: {main_cat} > {sub_type}
[전체 학생 공통 활동 배경 / 교과 성취기준]: {common_context if common_context else "별도 지정 없음"}
[학생 희망 진로 / 관심 분야]: {career if career else "미지정"}
[교사 개별 관찰 메모 (발표·제작 과정 등)]: {teacher_notes if teacher_notes else "없음"}

첨부된 인포그래픽 작품 이미지({len(images)}장)를 꼼꼼히 읽고 시각화 요소와 내용을 분석하여 지정된 형식(===분석===, ===초안===)으로 출력해 주세요.
"""
    # OpenAI / OpenRouter 멀티모달 메시지 구성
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
                temperature=0.4,
            )
            raw_output = (response.choices[0].message.content or "").strip()
            
            # 구분자 파싱
            analysis_part = ""
            draft_part = raw_output
            if "===초안===" in raw_output:
                parts = raw_output.split("===초안===", 1)
                analysis_part = parts[0].replace("===분석===", "").strip()
                draft_part = parts[1].strip()
            elif "===분석===" in raw_output:
                analysis_part = raw_output.replace("===분석===", "").strip()
                draft_part = ""
                
            return analysis_part, draft_part
        except Exception as e:
            err_msg = str(e)
            if "429" in err_msg and attempt == 0:
                time.sleep(15)
                continue
            if any(k in err_msg.lower() for k in ["image", "vision", "multimodal", "unsupported"]):
                raise RuntimeError(
                    f"선택하신 모델(`{model_name}`)이 이미지(비전) 분석을 지원하지 않을 수 있습니다. "
                    f"좌측 사이드바에서 `google/gemini-2.5-flash`, `openai/gpt-4o-mini`, `anthropic/claude-3.5-sonnet` 등 비전 지원 모델을 선택해 주세요.\n(원본 오류: {err_msg})"
                )
            raise e

# ---------------------------------------------------------
# 3. Streamlit UI 구성
# ---------------------------------------------------------

st.set_page_config(page_title="고등학교 생기부(과학 세특·창체·인포그래픽) 초안 작성 도우미", layout="wide")

st.title("📝 고등학교 창체 · 과학 세특 초안 작성 프로그램")
st.caption("통합과학1·2, 물질과 에너지 및 창체 영역별 맞춤 템플릿 + 인포그래픽(PDF) 시각 분석 지원")

# 사이드바 설정
with st.sidebar:
    st.header("⚙️ OpenRouter API 및 모델 설정")
    api_key = st.text_input(
        "OpenRouter API Key 입력",
        type="password",
        placeholder="sk-or-v1-...",
        help="https://openrouter.ai/keys 에서 발급받은 API 키를 입력하세요."
    )
    
    # 비전 분석까지 안정적으로 지원하는 모델들을 기본 상단에 배치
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
        st.warning("검색 결과가 없습니다. 검색어를 지우거나 최신 모델 목록을 불러와 주세요.")
        model_name = "google/gemini-2.5-flash"
    else:
        model_name = st.selectbox("사용할 AI 모델 선택", filtered_models)

    st.caption(f"현재 적용 모델: `{model_name}`")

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
        "- 텍스트 기반 작성 시 학생 실명은 자동으로 `'학생'`으로 치환됩니다.\n"
        "- 인포그래픽 이미지 분석 시에도 AI가 출력문에 실명을 적지 않도록 제한하지만, 민감 정보는 가급적 가리고 업로드하는 것을 권장합니다."
    )

# 템플릿 변경 동기화
current_tpl_key = f"{main_category}::{sub_type}"
if st.session_state.get("last_tpl_key") != current_tpl_key:
    st.session_state.last_tpl_key = current_tpl_key
    st.session_state.editable_guide = selected_template["guide"]

# 상단 공통 설정 패널
with st.expander(f"🛠️ [공통 설정] 전체 학생 공통 배경·성취기준 입력 및 '{sub_type}' 프롬프트 확인/수정", expanded=False):
    p_col1, p_col2 = st.columns([1, 1])
    with p_col1:
        common_context = st.text_area(
            "공통 활동 개요 / 단원 성취기준 / 수행평가 주제 (선택 입력)",
            height=180,
            placeholder=(
                "학급·교과·동아리 전체 학생에게 공통으로 적용되는 배경을 한 번만 적어두세요.\n"
                "예 (통합과학1): '3단원 시스템과 상호작용 - 운동량과 충격량 원리 인포그래픽 제작 수행평가'\n"
                "예 (물질과 에너지): '2단원 화학 반응과 에너지 - 간이 열량계 반응 엔탈피 측정 및 열손실 오차 분석'"
            )
        )
    with p_col2:
        st.text_area(
            f"'{sub_type}' 전용 프롬프트 지침 (직접 수정 가능)",
            key="editable_guide",
            height=150
        )
        if st.button("🔄 기본 프롬프트로 복원", use_container_width=True):
            st.session_state.editable_guide = selected_template["guide"]
            st.rerun()

# 메인 4개 탭 구성
tab_single, tab_batch, tab_survey, tab_infographic = st.tabs([
    "👤 개별 학생 작성",
    "👥 엑셀 일괄 작성",
    "📋 구글 설문지 응답 연동",
    "🎨 인포그래픽(PDF) 작품 분석"
])

# =========================================================
# TAB 1: 개별 학생 작성
# =========================================================
with tab_single:
    col1, col2 = st.columns([1, 1])

    with col1:
        st.subheader(f"1. 학생 자료 입력 ({main_category} > {sub_type})")
        single_career = st.text_input("학생 희망 진로 / 관심 분야 (선택)", placeholder="예: 화학공학, 생명과학, 의약학, 물리학 등")
        
        single_files = st.file_uploader(
            "학생 보고서 / 실험 활동지 업로드 (복수 선택 가능)",
            type=["pdf", "docx", "hwpx", "txt"],
            accept_multiple_files=True,
            key="single_uploader"
        )
        
        single_notes = st.text_area(
            "교사 관찰 내용 / 수업·실험 태도 메모",
            height=180,
            placeholder="교사의 직접 관찰 내용이나 학생의 활동 소감문을 자유롭게 적어주세요."
        )
        
        single_extracted_text = ""
        if single_files:
            for f in single_files:
                single_extracted_text += f"\n--- [파일명: {f.name}] ---\n{extract_text_from_file(f)}\n"
            with st.expander(f"📄 추출된 보고서 텍스트 미리보기 ({len(single_files)}개)"):
                st.text(single_extracted_text[:3000] + ("\n... (이하 생략)" if len(single_extracted_text) > 3000 else ""))

        single_btn = st.button("✨ 선택된 템플릿으로 초안 생성", type="primary", use_container_width=True)

    if "single_draft" not in st.session_state:
        st.session_state.single_draft = ""

    if single_btn:
        if not api_key:
            st.error("좌측 사이드바에 OpenRouter API Key를 먼저 입력해 주세요.")
        elif not single_extracted_text and not single_notes:
            st.warning("보고서 파일을 업로드하거나 관찰 내용을 입력해 주세요.")
        else:
            with st.spinner(f"[{model_name}] '{sub_type}' 템플릿으로 초안을 작성 중입니다..."):
                try:
                    client = get_openrouter_client(api_key)
                    st.session_state.single_draft = generate_draft(
                        client, main_category, sub_type, max_bytes, target_chars,
                        st.session_state.editable_guide, common_context,
                        single_career, single_notes,
                        reports_text=single_extracted_text,
                        model_name=model_name
                    )
                except Exception as e:
                    st.error(f"생성 중 오류: {str(e)}")

    with col2:
        st.subheader("2. 생성된 초안 (수정 가능)")
        edited_single = st.text_area(
            "초안 확인 및 수정 (수정 후 바깥 영역 클릭 시 바이트 갱신)",
            value=st.session_state.single_draft,
            height=350
        )
        
        c_bytes = calculate_neis_bytes(edited_single)
        c_chars = len(edited_single)
        
        m1, m2 = st.columns(2)
        m1.metric("글자 수 (공백 포함)", f"{c_chars} 자")
        delta_txt = f"여유 {max_bytes - c_bytes} B" if c_bytes <= max_bytes else f"초과 {c_bytes - max_bytes} B"
        m2.metric(f"나이스 바이트 (최대 {max_bytes} B)", f"{c_bytes} B", delta=delta_txt,
                  delta_color="normal" if c_bytes <= max_bytes else "inverse")
        
        if c_bytes > max_bytes:
            st.error(f"⚠️ 나이스 입력 제한({max_bytes} B)을 초과했습니다.")
        elif c_bytes > 0:
            st.success("✅ 나이스 입력 가능 분량입니다.")

# =========================================================
# TAB 2: 엑셀 일괄 작성
# =========================================================
with tab_batch:
    st.subheader(f"1단계: 엑셀 명단 및 보고서 일괄 업로드 (적용 템플릿: {sub_type})")
    
    st.download_button(
        label="📥 일괄 작성용 엑셀 양식 다운로드 (.xlsx)",
        data=create_sample_excel(),
        file_name="생기부_일괄작성_양식.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    
    b_col1, b_col2 = st.columns([1, 1])
    with b_col1:
        excel_file = st.file_uploader("① 작성 완료된 학생 명단 엑셀 (.xlsx)", type=["xlsx"], key="batch_excel")
    with b_col2:
        batch_reports = st.file_uploader(
            "② 전체 학생 보고서 파일 업로드 (파일명 앞에 학번/번호 필수)",
            type=["pdf", "docx", "hwpx", "txt"],
            accept_multiple_files=True,
            key="batch_uploader"
        )

    if excel_file is not None:
        try:
            df_students = pd.read_excel(excel_file, dtype={"번호": str})
            required_cols = ["번호", "희망진로", "교사관찰내용"]
            missing_cols = [c for c in required_cols if c not in df_students.columns]
            
            if missing_cols:
                st.error(f"엑셀 파일에 필수 열이 누락되었습니다: {', '.join(missing_cols)}")
            else:
                name_col = next((c for c in df_students.columns if "이름" in c), None)
                
                preview_rows = []
                matched_map = {}
                for idx, row in df_students.iterrows():
                    sid = str(row["번호"]).strip()
                    matched_files = match_files_for_student(sid, batch_reports)
                    matched_map[idx] = matched_files
                    has_notes = pd.notna(row["교사관찰내용"]) and str(row["교사관찰내용"]).strip() != ""
                    
                    preview_rows.append({
                        "번호": sid,
                        "이름": row[name_col] if name_col and pd.notna(row[name_col]) else "-",
                        "희망진로": row["희망진로"] if pd.notna(row["희망진로"]) else "-",
                        "매칭된 보고서 파일": ", ".join([f.name for f in matched_files]) if matched_files else "(없음)",
                        "교사관찰": "있음" if has_notes else "없음",
                        "상태": "준비됨" if (matched_files or has_notes) else "자료 없음(건너뜀)"
                    })
                
                st.subheader("2단계: 학생별 파일 매칭 확인")
                st.dataframe(pd.DataFrame(preview_rows), use_container_width=True, hide_index=True)
                
                opt_col1, _ = st.columns([1, 2])
                with opt_col1:
                    delay_sec = st.number_input(
                        "학생 1명당 대기 시간(초)", min_value=0.5, max_value=10.0, value=3.0, step=0.5,
                        key="batch_delay"
                    )
                
                if st.button(f"🚀 총 {len(df_students)}명 엑셀 기반 일괄 생성", type="primary", use_container_width=True, key="batch_start"):
                    if not api_key:
                        st.error("좌측 사이드바에 OpenRouter API Key를 먼저 입력해 주세요.")
                    else:
                        client = get_openrouter_client(api_key)
                        progress_bar = st.progress(0)
                        status_text = st.empty()
                        results = []
                        total = len(df_students)
                        
                        for idx, row in df_students.iterrows():
                            sid = str(row["번호"]).strip()
                            sname = str(row[name_col]).strip() if (name_col and pd.notna(row[name_col])) else ""
                            career = str(row["희망진로"]).strip() if pd.notna(row["희망진로"]) else ""
                            notes = str(row["교사관찰내용"]).strip() if pd.notna(row["교사관찰내용"]) else ""
                            m_files = matched_map.get(idx, [])
                            
                            status_text.info(f"⏳ ({idx + 1}/{total}) {sid}번 학생 초안 생성 중...")
                            
                            combined_reports = ""
                            for mf in m_files:
                                masked_text = mask_student_name(extract_text_from_file(mf), sname)
                                combined_reports += f"\n--- [보고서] ---\n{masked_text}\n"
                            masked_notes = mask_student_name(notes, sname)
                            
                            if not combined_reports and not masked_notes:
                                draft_text, note_status = "", "자료 없음(건너뜀)"
                            else:
                                try:
                                    draft_text = generate_draft(
                                        client, main_category, sub_type, max_bytes, target_chars,
                                        st.session_state.editable_guide, common_context,
                                        career, masked_notes,
                                        reports_text=combined_reports,
                                        model_name=model_name
                                    )
                                    b_len = calculate_neis_bytes(draft_text)
                                    note_status = "적합" if b_len <= max_bytes else f"바이트 초과(+{b_len - max_bytes}B)"
                                except Exception as e:
                                    draft_text, note_status = f"[오류 발생: {str(e)}]", "오류"
                                if idx < total - 1:
                                    time.sleep(delay_sec)
                            
                            results.append({
                                "번호": sid, "이름": sname, "희망진로": career,
                                "참고 보고서": ", ".join([f.name for f in m_files]),
                                "생성된 초안": draft_text,
                                "글자수": len(draft_text),
                                "나이스 바이트": calculate_neis_bytes(draft_text),
                                "검토상태": note_status
                            })
                            progress_bar.progress((idx + 1) / total)
                        
                        st.session_state.batch_result_df = pd.DataFrame(results)
                        status_text.success(f"🎉 총 {total}명의 초안 작성이 완료되었습니다!")
                        
        except Exception as e:
            st.error(f"엑셀 파일 처리 중 오류: {str(e)}")

    if "batch_result_df" in st.session_state and not st.session_state.batch_result_df.empty:
        st.divider()
        st.subheader("3단계: 결과 확인 및 엑셀 다운로드")
        edited_df = st.data_editor(
            st.session_state.batch_result_df, use_container_width=True, num_rows="fixed", key="batch_editor",
            column_config={"생성된 초안": st.column_config.TextColumn(width="large")}
        )
        edited_df["글자수"] = edited_df["생성된 초안"].apply(lambda x: len(str(x)) if pd.notna(x) else 0)
        edited_df["나이스 바이트"] = edited_df["생성된 초안"].apply(calculate_neis_bytes)
        edited_df["검토상태"] = edited_df["나이스 바이트"].apply(
            lambda b: "비어있음" if b == 0 else ("적합" if b <= max_bytes else f"초과(+{b - max_bytes}B)")
        )
        safe_filename = f"{main_category}_{sub_type}_초안.xlsx".replace(" ", "").replace("/", "_")
        st.download_button(
            label=f"💾 엑셀 다운로드 ({safe_filename})", data=export_result_excel(edited_df),
            file_name=safe_filename, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary", use_container_width=True, key="batch_download"
        )

# =========================================================
# TAB 3: 구글 설문지 응답 연동
# =========================================================
with tab_survey:
    st.subheader(f"1단계: 구글 설문지 응답 불러오기 (적용 템플릿: {sub_type})")
    
    load_mode = st.radio(
        "구글 설문지 응답 불러오기 방식 선택",
        ["📁 응답 시트 파일 업로드 (.xlsx / .csv) - 보안 권장", "🔗 구글 스프레드시트 URL 실시간 연동"],
        horizontal=True
    )
    
    if load_mode.startswith("📁"):
        st.caption("구글 설문지에 연결된 구글 스프레드시트에서 **[파일 > 다운로드 > Microsoft Excel(.xlsx) 또는 CSV]**로 저장한 파일을 그대로 올리세요.")
        survey_file = st.file_uploader("구글 설문지 응답 파일 업로드 (.xlsx, .csv)", type=["xlsx", "csv"], key="survey_file_uploader")
        if survey_file is not None:
            try:
                if survey_file.name.endswith(".csv"):
                    st.session_state.loaded_survey_df = pd.read_csv(survey_file, dtype=str)
                else:
                    st.session_state.loaded_survey_df = pd.read_excel(survey_file, dtype=str)
            except Exception as e:
                st.error(f"파일 읽기 오류: {str(e)}")
    else:
        st.caption("구글 시트 공유 설정이 '링크가 있는 모든 사용자(뷰어)'인 경우 바로 불러올 수 있습니다. (실명 없는 설문에만 권장)")
        u_col1, u_col2 = st.columns([4, 1])
        with u_col1:
            gsheet_url = st.text_input("구글 스프레드시트 URL 입력", placeholder="https://docs.google.com/spreadsheets/d/...")
        with u_col2:
            st.write("")
            st.write("")
            fetch_btn = st.button("🔄 시트 불러오기", use_container_width=True)
            
        if fetch_btn and gsheet_url:
            try:
                with st.spinner("구글 시트 데이터를 불러오는 중입니다..."):
                    st.session_state.loaded_survey_df = load_google_sheet_from_url(gsheet_url)
                st.success(f"✅ 총 {len(st.session_state.loaded_survey_df)}건의 설문 응답을 불러왔습니다.")
            except Exception as e:
                st.error(str(e))
                
    if "loaded_survey_df" in st.session_state and st.session_state.loaded_survey_df is not None:
        survey_df = st.session_state.loaded_survey_df
        cols = list(survey_df.columns)
        
        st.divider()
        st.subheader("2단계: 설문 문항(열) 매핑 및 추가 보고서 업로드")
        
        def find_default_col(keywords, include_none=False):
            options = (["(선택 안 함)"] + cols) if include_none else cols
            for i, c in enumerate(options):
                if any(k in str(c) for k in keywords):
                    return i
            return 0
            
        m_col1, m_col2, m_col3 = st.columns(3)
        with m_col1:
            id_col = st.selectbox("학번 / 번호 열", cols, index=find_default_col(["학번", "번호"]))
        with m_col2:
            name_opts = ["(선택 안 함)"] + cols
            name_col_sel = st.selectbox("이름 열 (AI 미전송 · 자동 마스킹)", name_opts, index=find_default_col(["이름", "성명"], include_none=True))
        with m_col3:
            career_opts = ["(선택 안 함)"] + cols
            career_col_sel = st.selectbox("희망 진로 열 (선택)", career_opts, index=find_default_col(["진로", "관심"], include_none=True))
            
        exclude_set = {id_col, name_col_sel, career_col_sel}
        default_qa_cols = [
            c for c in cols
            if c not in exclude_set and not any(skip in str(c).lower() for skip in ["타임스탬프", "timestamp", "이메일", "email"])
        ]
        
        selected_qa_cols = st.multiselect(
            "초안 작성에 참조할 설문 문항 선택 (복수 선택 가능)",
            options=cols,
            default=default_qa_cols
        )
        
        survey_reports = st.file_uploader(
            "➕ (선택) 학생 보고서 파일 함께 참조하기 (학번으로 시작하는 파일 자동 매칭)",
            type=["pdf", "docx", "hwpx", "txt"],
            accept_multiple_files=True,
            key="survey_reports_uploader"
        )
        
        survey_preview = []
        survey_matched_map = {}
        for idx, row in survey_df.iterrows():
            sid = str(row[id_col]).strip() if pd.notna(row[id_col]) else f"행{idx+1}"
            sname = str(row[name_col_sel]).strip() if (name_col_sel != "(선택 안 함)" and pd.notna(row[name_col_sel])) else "-"
            m_files = match_files_for_student(sid, survey_reports)
            survey_matched_map[idx] = m_files
            
            answered_cnt = sum(1 for c in selected_qa_cols if pd.notna(row[c]) and str(row[c]).strip() != "")
            survey_preview.append({
                "학번/번호": sid,
                "이름": sname,
                "응답 완료 문항 수": f"{answered_cnt} / {len(selected_qa_cols)}",
                "추가 매칭 보고서": ", ".join([f.name for f in m_files]) if m_files else "(없음)"
            })
            
        with st.expander(f"📋 불러온 설문 응답 및 보고서 매칭 미리보기 (총 {len(survey_df)}명)", expanded=True):
            st.dataframe(pd.DataFrame(survey_preview), use_container_width=True, hide_index=True)
            
        s_opt1, _ = st.columns([1, 2])
        with s_opt1:
            survey_delay = st.number_input(
                "학생 1명당 대기 시간(초)", min_value=0.5, max_value=10.0, value=3.0, step=0.5,
                key="survey_delay"
            )
            
        if st.button(f"🚀 설문 응답 기반 총 {len(survey_df)}명 일괄 초안 생성", type="primary", use_container_width=True, key="survey_start"):
            if not api_key:
                st.error("좌측 사이드바에 OpenRouter API Key를 먼저 입력해 주세요.")
            elif not selected_qa_cols and not survey_reports:
                st.warning("참조할 설문 문항을 하나 이상 선택하거나 보고서 파일을 업로드해 주세요.")
            else:
                client = get_openrouter_client(api_key)
                progress_bar = st.progress(0)
                status_text = st.empty()
                results = []
                total = len(survey_df)
                
                for idx, row in survey_df.iterrows():
                    sid = str(row[id_col]).strip() if pd.notna(row[id_col]) else f"행{idx+1}"
                    sname = str(row[name_col_sel]).strip() if (name_col_sel != "(선택 안 함)" and pd.notna(row[name_col_sel])) else ""
                    career = str(row[career_col_sel]).strip() if (career_col_sel != "(선택 안 함)" and pd.notna(row[career_col_sel])) else ""
                    m_files = survey_matched_map.get(idx, [])
                    
                    status_text.info(f"⏳ ({idx + 1}/{total}) {sid}번 학생 설문 기반 초안 생성 중...")
                    
                    qa_blocks = []
                    for q_col in selected_qa_cols:
                        ans = row[q_col]
                        if pd.notna(ans) and str(ans).strip():
                            masked_ans = mask_student_name(str(ans).strip(), sname)
                            qa_blocks.append(f"[질문] {q_col}\n[학생 답변] {masked_ans}")
                    combined_survey_text = "\n\n".join(qa_blocks)
                    
                    combined_reports = ""
                    for mf in m_files:
                        masked_rep = mask_student_name(extract_text_from_file(mf), sname)
                        combined_reports += f"\n--- [보고서] ---\n{masked_rep}\n"
                        
                    if not combined_survey_text and not combined_reports:
                        draft_text, note_status = "", "응답 없음(건너뜀)"
                    else:
                        try:
                            draft_text = generate_draft(
                                client, main_category, sub_type, max_bytes, target_chars,
                                st.session_state.editable_guide, common_context,
                                career, teacher_notes="",
                                reports_text=combined_reports,
                                survey_text=combined_survey_text,
                                model_name=model_name
                            )
                            b_len = calculate_neis_bytes(draft_text)
                            note_status = "적합" if b_len <= max_bytes else f"바이트 초과(+{b_len - max_bytes}B)"
                        except Exception as e:
                            draft_text, note_status = f"[오류 발생: {str(e)}]", "오류"
                        if idx < total - 1:
                            time.sleep(survey_delay)
                            
                    results.append({
                        "번호": sid,
                        "이름": sname,
                        "희망진로": career,
                        "참고 자료": f"설문({len(qa_blocks)}문항)" + (f" + 보고서({len(m_files)}건)" if m_files else ""),
                        "생성된 초안": draft_text,
                        "글자수": len(draft_text),
                        "나이스 바이트": calculate_neis_bytes(draft_text),
                        "검토상태": note_status
                    })
                    progress_bar.progress((idx + 1) / total)
                    
                st.session_state.survey_result_df = pd.DataFrame(results)
                status_text.success(f"🎉 총 {total}명의 구글 설문 기반 초안 작성이 완료되었습니다!")

    if "survey_result_df" in st.session_state and not st.session_state.survey_result_df.empty:
        st.divider()
        st.subheader("3단계: 설문 기반 초안 확인 및 엑셀 다운로드")
        
        edited_survey_df = st.data_editor(
            st.session_state.survey_result_df, use_container_width=True, num_rows="fixed", key="survey_editor",
            column_config={"생성된 초안": st.column_config.TextColumn(width="large")}
        )
        edited_survey_df["글자수"] = edited_survey_df["생성된 초안"].apply(lambda x: len(str(x)) if pd.notna(x) else 0)
        edited_survey_df["나이스 바이트"] = edited_survey_df["생성된 초안"].apply(calculate_neis_bytes)
        edited_survey_df["검토상태"] = edited_survey_df["나이스 바이트"].apply(
            lambda b: "비어있음" if b == 0 else ("적합" if b <= max_bytes else f"초과(+{b - max_bytes}B)")
        )
        
        safe_filename = f"설문연동_{main_category}_{sub_type}_초안.xlsx".replace(" ", "").replace("/", "_")
        st.download_button(
            label=f"💾 설문 기반 초안 엑셀 다운로드 ({safe_filename})",
            data=export_result_excel(edited_survey_df),
            file_name=safe_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
            key="survey_download"
        )

# =========================================================
# TAB 4: 인포그래픽(PDF·이미지) 시각 분석
# =========================================================
with tab_infographic:
    st.subheader(f"🎨 인포그래픽(PDF·이미지) 작품 시각 분석 ({main_category} > {sub_type})")
    
    if not HAS_PYMUPDF:
        st.error(
            "⚠️ **PDF 인포그래픽 변환 라이브러리(`pymupdf`)가 설치되어 있지 않습니다.**\n\n"
            "터미널에서 `pip install pymupdf` 를 실행한 뒤 프로그램을 다시 시작해 주세요. "
            "(PNG/JPG 이미지 파일은 지금도 바로 분석 가능합니다.)"
        )
        
    st.info(
        "**💡 비전(Vision) 모델 안내:** 인포그래픽의 그래프·도식·레이아웃·이미지 속 글씨를 정확히 읽으려면 "
        "좌측 사이드바에서 **`google/gemini-2.5-flash`**, **`openai/gpt-4o-mini`**, **`openai/gpt-4o`**, **`anthropic/claude-3.5-sonnet`** 등 "
        "이미지 인식을 지원하는 모델을 선택해 주세요."
    )

    info_mode = st.radio(
        "분석 모드 선택",
        ["🔍 개별 작품 정밀 분석 (미리보기 + 분석 리포트 + 초안)", "📦 여러 학생 인포그래픽 PDF 일괄 분석 (엑셀 저장)"],
        horizontal=True,
        key="info_mode_radio"
    )

    # -----------------------------------------------------
    # 4-A. 개별 인포그래픽 정밀 분석
    # -----------------------------------------------------
    if info_mode.startswith("🔍"):
        i_col1, i_col2 = st.columns([1, 1])

        with i_col1:
            info_file = st.file_uploader(
                "인포그래픽 작품 파일 업로드 (PDF, PNG, JPG, WEBP)",
                type=["pdf", "png", "jpg", "jpeg", "webp"],
                key="info_single_file"
            )
            
            max_pages_single = st.slider("PDF 최대 분석 페이지 수", min_value=1, max_value=5, value=2, key="info_max_pages")
            info_career = st.text_input("학생 희망 진로 / 관심 분야 (선택)", key="info_single_career", placeholder="예: 화학공학, 환경공학, 의학 등")
            info_notes = st.text_area(
                "교사 관찰 메모 (선택: 발표 태도, 제작 과정 등)",
                height=110,
                key="info_single_notes",
                placeholder="예: 모둠 발표에서 인포그래픽의 에너지 효율 그래프를 청중 눈높이에 맞춰 명확히 설명함."
            )

            rendered_images = []
            if info_file is not None:
                try:
                    rendered_images = render_infographic_to_images(info_file, max_pages=max_pages_single)
                    with st.expander(f"🖼️ 작품 미리보기 ({len(rendered_images)}페이지)", expanded=True):
                        for idx_img, (_, img_bytes) in enumerate(rendered_images):
                            st.image(img_bytes, caption=f"{info_file.name} - {idx_img + 1}페이지", use_container_width=True)
                except Exception as e:
                    st.error(f"작품 불러오기 오류: {str(e)}")

            analyze_info_btn = st.button("🎨 인포그래픽 시각 분석 및 초안 생성", type="primary", use_container_width=True, key="info_single_btn")

        if "info_analysis" not in st.session_state:
            st.session_state.info_analysis = ""
        if "info_draft" not in st.session_state:
            st.session_state.info_draft = ""

        if analyze_info_btn:
            if not api_key:
                st.error("좌측 사이드바에 OpenRouter API Key를 먼저 입력해 주세요.")
            elif not rendered_images:
                st.warning("분석할 인포그래픽 PDF 또는 이미지 파일을 먼저 업로드해 주세요.")
            else:
                with st.spinner(f"[{model_name}] 인포그래픽의 시각화 요소와 교과 개념을 정밀 분석 중입니다..."):
                    try:
                        client = get_openrouter_client(api_key)
                        analysis_res, draft_res = analyze_infographic_vision(
                            client, rendered_images, main_category, sub_type,
                            max_bytes, target_chars,
                            st.session_state.editable_guide, common_context,
                            info_career, info_notes,
                            model_name=model_name
                        )
                        st.session_state.info_analysis = analysis_res
                        st.session_state.info_draft = draft_res
                    except Exception as e:
                        st.error(f"분석 중 오류: {str(e)}")

        with i_col2:
            st.subheader("1. 인포그래픽 작품 정밀 분석 (채점·피드백 참고용)")
            if st.session_state.info_analysis:
                st.markdown(st.session_state.info_analysis)
            else:
                st.caption("좌측에서 인포그래픽을 업로드하고 분석 버튼을 누르면 시각화 전략과 개념 분석 결과가 여기에 표시됩니다.")

            st.divider()
            st.subheader("2. 나이스(NEIS) 특기사항 초안 (수정 가능)")
            edited_info_draft = st.text_area(
                "초안 확인 및 수정 (수정 후 바깥 영역 클릭 시 바이트 갱신)",
                value=st.session_state.info_draft,
                height=260,
                key="info_draft_editor"
            )
            
            ib = calculate_neis_bytes(edited_info_draft)
            ic = len(edited_info_draft)
            im1, im2 = st.columns(2)
            im1.metric("글자 수 (공백 포함)", f"{ic} 자")
            idelta = f"여유 {max_bytes - ib} B" if ib <= max_bytes else f"초과 {ib - max_bytes} B"
            im2.metric(f"나이스 바이트 (최대 {max_bytes} B)", f"{ib} B", delta=idelta,
                       delta_color="normal" if ib <= max_bytes else "inverse")
            
            if ib > max_bytes:
                st.error(f"⚠️ 나이스 입력 제한({max_bytes} B)을 초과했습니다.")
            elif ib > 0:
                st.success("✅ 나이스 입력 가능 분량입니다.")

    # -----------------------------------------------------
    # 4-B. 여러 학생 인포그래픽 PDF 일괄 분석
    # -----------------------------------------------------
    else:
        st.caption(
            "학생들이 제출한 인포그래픽 PDF/이미지 파일들을 한 번에 올리면 파일별로 시각 분석 요약과 나이스 초안을 일괄 생성합니다. "
            "(파일명 앞에 학번이 있으면 자동으로 번호를 인식하며, 선택적으로 엑셀 명단을 함께 올려 희망진로·관찰메모를 연동할 수 있습니다.)"
        )
        
        ib_col1, ib_col2 = st.columns([1, 1])
        with ib_col1:
            batch_info_files = st.file_uploader(
                "① 인포그래픽 작품 파일들 일괄 업로드 (PDF, PNG, JPG)",
                type=["pdf", "png", "jpg", "jpeg", "webp"],
                accept_multiple_files=True,
                key="info_batch_files"
            )
        with ib_col2:
            info_opt_excel = st.file_uploader(
                "② (선택) 학생 명단 엑셀 (.xlsx - 번호 기준 진로·관찰메모 자동 연동)",
                type=["xlsx"],
                key="info_batch_excel"
            )

        opt_i1, opt_i2 = st.columns(2)
        with opt_i1:
            max_pages_batch = st.slider("파일당 최대 분석 페이지 수", min_value=1, max_value=4, value=2, key="info_batch_pages")
        with opt_i2:
            info_delay = st.number_input("작품 1건당 대기 시간(초)", min_value=0.5, max_value=10.0, value=3.0, step=0.5, key="info_batch_delay")

        # 선택적 엑셀 정보 매핑 딕셔너리 생성
        excel_meta_map = {}
        if info_opt_excel is not None:
            try:
                df_meta = pd.read_excel(info_opt_excel, dtype={"번호": str})
                if "번호" in df_meta.columns:
                    m_name_col = next((c for c in df_meta.columns if "이름" in c), None)
                    for _, r in df_meta.iterrows():
                        key_id = str(r["번호"]).strip().lstrip('0') or '0'
                        excel_meta_map[key_id] = {
                            "이름": str(r[m_name_col]).strip() if (m_name_col and pd.notna(r[m_name_col])) else "",
                            "희망진로": str(r["희망진로"]).strip() if ("희망진로" in df_meta.columns and pd.notna(r["희망진로"])) else "",
                            "교사관찰내용": str(r["교사관찰내용"]).strip() if ("교사관찰내용" in df_meta.columns and pd.notna(r["교사관찰내용"])) else "",
                        }
                    st.success(f"엑셀 명단 {len(excel_meta_map)}명의 정보를 연동 준비했습니다.")
                else:
                    st.warning("엑셀 파일에 '번호' 열이 없어 명단 연동을 건너뜁니다.")
            except Exception as e:
                st.error(f"엑셀 읽기 오류: {str(e)}")

        if batch_info_files:
            st.write(f"📂 업로드된 인포그래픽 작품: **총 {len(batch_info_files)}개**")
            
            if st.button(f"🚀 인포그래픽 {len(batch_info_files)}건 일괄 시각 분석 시작", type="primary", use_container_width=True, key="info_batch_start"):
                if not api_key:
                    st.error("좌측 사이드바에 OpenRouter API Key를 먼저 입력해 주세요.")
                else:
                    client = get_openrouter_client(api_key)
                    progress_bar = st.progress(0)
                    status_text = st.empty()
                    info_results = []
                    total = len(batch_info_files)

                    for idx, uf in enumerate(batch_info_files):
                        sid = extract_id_from_filename(uf.name)
                        lookup_key = sid.lstrip('0') or '0'
                        meta = excel_meta_map.get(lookup_key, {})
                        sname = meta.get("이름", "")
                        career = meta.get("희망진로", "")
                        notes = mask_student_name(meta.get("교사관찰내용", ""), sname)

                        status_text.info(f"🎨 ({idx + 1}/{total}) '{uf.name}' 시각 분석 및 초안 작성 중...")

                        try:
                            imgs = render_infographic_to_images(uf, max_pages=max_pages_batch)
                            analysis_res, draft_res = analyze_infographic_vision(
                                client, imgs, main_category, sub_type,
                                max_bytes, target_chars,
                                st.session_state.editable_guide, common_context,
                                career, notes,
                                model_name=model_name
                            )
                            b_len = calculate_neis_bytes(draft_res)
                            note_status = "적합" if b_len <= max_bytes else f"바이트 초과(+{b_len - max_bytes}B)"
                        except Exception as e:
                            analysis_res = ""
                            draft_res = f"[오류 발생: {str(e)}]"
                            note_status = "오류"

                        if idx < total - 1:
                            time.sleep(info_delay)

                        info_results.append({
                            "학번/파일": sid,
                            "이름": sname,
                            "파일명": uf.name,
                            "작품 시각 분석": analysis_res,
                            "생성된 초안": draft_res,
                            "글자수": len(draft_res),
                            "나이스 바이트": calculate_neis_bytes(draft_res),
                            "검토상태": note_status
                        })
                        progress_bar.progress((idx + 1) / total)

                    st.session_state.info_batch_df = pd.DataFrame(info_results)
                    status_text.success(f"🎉 총 {total}건의 인포그래픽 시각 분석 및 초안 생성이 완료되었습니다!")

        if "info_batch_df" in st.session_state and not st.session_state.info_batch_df.empty:
            st.divider()
            st.subheader("일괄 인포그래픽 분석 결과 확인 및 엑셀 다운로드")
            edited_info_batch = st.data_editor(
                st.session_state.info_batch_df,
                use_container_width=True,
                num_rows="fixed",
                key="info_batch_editor",
                column_config={
                    "작품 시각 분석": st.column_config.TextColumn(width="medium"),
                    "생성된 초안": st.column_config.TextColumn(width="large"),
                }
            )
            edited_info_batch["글자수"] = edited_info_batch["생성된 초안"].apply(lambda x: len(str(x)) if pd.notna(x) else 0)
            edited_info_batch["나이스 바이트"] = edited_info_batch["생성된 초안"].apply(calculate_neis_bytes)
            edited_info_batch["검토상태"] = edited_info_batch["나이스 바이트"].apply(
                lambda b: "비어있음" if b == 0 else ("적합" if b <= max_bytes else f"초과(+{b - max_bytes}B)")
            )
            safe_filename = f"인포그래픽_{main_category}_{sub_type}_초안.xlsx".replace(" ", "").replace("/", "_")
            st.download_button(
                label=f"💾 인포그래픽 분석 결과 엑셀 다운로드 ({safe_filename})",
                data=export_result_excel(edited_info_batch),
                file_name=safe_filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
                key="info_batch_download"
            )