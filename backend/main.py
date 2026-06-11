from fastapi import FastAPI, UploadFile, File, Form
from fastapi.middleware.cors import CORSMiddleware
from pptx import Presentation
from openai import OpenAI
import pdfplumber
import os

client = OpenAI(
    api_key=os.environ.get("OPENAI_API_KEY")
)

app = FastAPI()

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

UPLOAD_DIR = "uploads"
os.makedirs(UPLOAD_DIR, exist_ok=True)


def extract_pptx_text(file_path):
    prs = Presentation(file_path)

    full_text = ""

    for slide_num, slide in enumerate(prs.slides, start=1):
        full_text += f"\n[슬라이드 {slide_num}]\n"

        for shape in slide.shapes:
            if hasattr(shape, "text"):
                text = shape.text.strip()

                if text:
                    full_text += text + "\n"

    return full_text


def extract_pdf_text(file_path):
    full_text = ""

    with pdfplumber.open(file_path) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            text = page.extract_text()

            if text:
                full_text += f"\n[페이지 {page_num}]\n"
                full_text += text + "\n"

    return full_text


def analyze_documents(
    rfp_text,
    proposal_text,
    focus_requirements
):

    prompt = f"""
너는 공공기관 정보화사업, 스마트공장, SW구축사업, 유지관리사업 제안서 평가 경험이 풍부한 평가위원 및 PMO 검수 전문가다.

평가원의 입장으로 아래 집중 검수 요구사항을 최우선 기준으로 검토하라.

[집중 검수 요구사항]
{focus_requirements}

[RFP]
{rfp_text[:15000]}

[제안서]
{proposal_text[:15000]}

다음 원칙에 따라 평가를 수행한다.

1. 제안서에 명시적으로 작성된 내용만 인정한다.
2. 추정 또는 가정하지 않는다.
3. RFP 요구사항과 제안서 내용을 직접 비교하여 판단한다.
4. 요구사항 미기술, 근거 부족, 정량지표 부재, 수행방안 미흡 항목은 감점 요인으로 판단한다.
5. 공공기관 평가위원 관점에서 실제 감점 가능성을 분석한다.
6. 만일 분석한 요구사항 번호의 내용이 다른 요구사항 번호에 있다면 통과하며 어떤 요구사항 번호의 내용이 함께 기재되어 있는건지 분석하여 피드백한다.

==================================================

[요구사항별 검토]

집중 검수 요구사항별로 아래 형식으로 작성한다.

■ 요구사항 번호

* 요구사항 요약 :
* 제안서 대응 여부 : (완전 대응 / 부분 대응 / 미대응)
* 대응 슬라이드 또는 페이지 :
* 누락 여부 :
* 부족한 점 :
* 보완 의견 :
* 감점 위험도 : (상 / 중 / 하)
* 예상 감점 : (0~5점)

==================================================

[점수 산정 기준]

* 완전 대응 : 감점 없음
* 부분 대응 : 1~3점 감점
* 미대응 : 3~5점 감점
* 정량 목표 부재 : 추가 감점 가능
* 수행절차 부족 : 추가 감점 가능
* 조직 및 역할 부재 : 추가 감점 가능
* RFP 핵심 요구사항 미반영 : 중요도에 따라 감점 1.5배 적용

총점은 100점 기준으로 산정한다.

==================================================

[종합 평가]

1. 주요 강점

2. 주요 약점

3. 누락 요구사항 목록

4. 발표평가 시 예상 질의사항

5. 우선 보완 필요 항목 TOP 5

==================================================

[수주 위험도 분석]

* 치명적 누락 : O건
* 고위험 감점 : O건
* 중위험 감점 : O건
* 저위험 감점 : O건

현재 상태 예상 수주 경쟁력 :

★★★★★
★★★★☆
★★★☆☆
★★☆☆☆
★☆☆☆☆

중 하나를 선택하고 그 이유를 설명한다.

==================================================

[예상 평가점수]

* 요구사항 충족도 : XX점 / 100점
* 기술평가 통과 가능성 : 높음 / 보통 / 낮음
* 예상 평가등급 : A / B / C / D
* 최종 예상점수 : XX점 / 100점

반드시 감점 근거를 먼저 설명한 후 최종 점수를 산정한다.

점수는 관대하게 평가하지 말고 실제 공공기관 평가위원 수준으로 보수적으로 평가하며 피드백 사항을 제시한다.

"""

    response = client.chat.completions.create(
        model="gpt-4.1-mini",
        messages=[
            {
                "role": "user",
                "content": prompt
            }
        ]
    )

    return response.choices[0].message.content


@app.post("/upload")
async def upload_files(
    proposal_file: UploadFile = File(...),
    rfp_file: UploadFile = File(...),
    focus_requirements: str = Form("")
):

    proposal_path = f"{UPLOAD_DIR}/{proposal_file.filename}"
    rfp_path = f"{UPLOAD_DIR}/{rfp_file.filename}"

    with open(proposal_path, "wb") as f:
        f.write(await proposal_file.read())

    with open(rfp_path, "wb") as f:
        f.write(await rfp_file.read())

    proposal_text = ""
    rfp_text = ""

    if proposal_file.filename.endswith(".pptx"):
        proposal_text = extract_pptx_text(proposal_path)

    elif proposal_file.filename.endswith(".pdf"):
        proposal_text = extract_pdf_text(proposal_path)

    if rfp_file.filename.endswith(".pptx"):
        rfp_text = extract_pptx_text(rfp_path)

    elif rfp_file.filename.endswith(".pdf"):
        rfp_text = extract_pdf_text(rfp_path)

    print("===== GPT 분석 시작 =====")

    analysis_result = analyze_documents(
        rfp_text,
        proposal_text,
        focus_requirements
    )

    print("===== GPT 분석 완료 =====")

    return {
        "message": "AI 검수 완료",
        "proposal_preview": proposal_text[:2000],
        "rfp_preview": rfp_text[:2000],
        "analysis": analysis_result
    }

