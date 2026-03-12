import os
import json
import base64
import fitz  # PyMuPDF 패키지 (pip install pymupdf)
from openai import OpenAI
import win32com.client as win32

# ==========================================
# 1. API 및 파일 경로 설정
# ==========================================
OPENAI_API_KEY =
client = OpenAI(api_key=OPENAI_API_KEY)

pdf_file_path = r"200129038_Mersen A2D30R.pdf"
hwp_template_path = os.path.abspath("구매시방서(LLM)_1.hwp")
hwp_output_path = os.path.abspath("구매시방서_완성본.hwp")

# ==========================================
# 2. PDF를 이미지로 변환 (OCR을 위해 LLM의 눈 역할을 함)
# ==========================================
print("1. PDF 문서를 이미지로 변환 중입니다...")
doc = fitz.open(pdf_file_path)
base64_images = []

for page_num in range(len(doc)):
    page = doc.load_page(page_num)
    # 문서를 고화질 이미지(pixmap)로 변환
    pix = page.get_pixmap(dpi=150) #dpi 크기에 따른 시간 걸림
    img_bytes = pix.tobytes("png")
    # LLM에게 전송하기 위해 이미지를 텍스트 코드로 인코딩
    base64_img = base64.b64encode(img_bytes).decode("utf-8")
    base64_images.append(base64_img)

print(f"총 {len(base64_images)}장의 페이지 이미지를 추출했습니다.")

# ==========================================
# 3. OpenAI Vision LLM에 이미지 분석 요청
# ==========================================
print("2. OpenAI LLM이 이미지를 눈으로 읽고 분석 중입니다...")

prompt_text = """
너는 원자력 발전소 및 전력 기기 부품 사양서를 분석하는 전문가야.
첨부된 사양서 이미지들을 읽고, 빈칸에 들어갈 알맞은 데이터를 추출해줘.

[규칙]
- 문서는 영어로 되어 있으니, 한국어로 번역해서 작성해.
- 문서를 보고 해당 사항이 없는 항목은 '해당사항 없음'이라고 적어.
- 설계요건은 6.1, 6.2 처럼 번호를 매기고 개행(\n)을 포함해.
- 결과는 반드시 아래의 JSON 키를 가진 순수 JSON 형식으로만 반환해. 마크다운(```json 등) 기호는 절대 쓰지 마.
- CODE & STANDARD 여러개가 나오면 개행해서 넣어줄래? 개요번호 넣어서 해줘 6.1 머머 6.2 머머 이런 식으로
- 아니 그.. 적용 기술기준이 5번이잖아 그럼 5.1 5.2 CODE & STANDARD를 이렇게 해야겟지?
- 등급은 Q로 넣어줘.
- 품명은 그 퓨즈 제품 이름을 넣어줘야해

[JSON 출력 양식 (키 값)]
{
  "item_name": "품명",
  "Qualification_Grade": "품질등급",
  "model_name": "부품의 모델명",
  "item_type": "형식",
  "EA": "수량",
  "tech_standards": "적용 기술기준",
  "design_req": "설계요건 (정격전압 등)",
  "terminal_type": "단자 종류",
  "Contact_rated": "접점정격",
  "Pole_no": "극수",
  "Coil_Rated_voltage": "코일 정격전압"
}
"""

# 텍스트 명령 세팅
messages = [
    {
        "role": "user",
        "content": [{"type": "text", "text": prompt_text}]
    }
]

# 추출한 이미지들을 메시지에 차곡차곡 첨부
for b64_img in base64_images:
    messages[0]["content"].append({
        "type": "image_url",
        "image_url": {"url": f"data:image/png;base64,{b64_img}"}
    })

# API 전송
response = client.chat.completions.create(
    model="gpt-4o",
    messages=messages,
    temperature=0.1
)

extracted_data_text = response.choices[0].message.content.strip()

print("--- LLM 실제 응답 ---")
print(extracted_data_text)
print("---------------------")

# 마크다운 찌꺼기 제거 후 JSON 변환
clean_text = extracted_data_text.replace("```json", "").replace("```", "").strip()
parsed_data = json.loads(clean_text)

# ==========================================
# 4. 한글 문서 찾아 바꾸기
# ==========================================
print("3. 한글 문서에 찾아 바꾸기를 실행합니다...")

hwp = win32.gencache.EnsureDispatch("HWPFrame.HwpObject")
hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
hwp.XHwpWindows.Item(0).Visible = True
hwp.Open(hwp_template_path)

def replace_text_in_hwp(hwp_obj, find_str, replace_str):
    hwp_obj.MovePos(2) # 문서 맨 위로 커서 이동
    hwp_obj.HAction.GetDefault("AllReplace", hwp_obj.HParameterSet.HFindReplace.HSet)
    hwp_obj.HParameterSet.HFindReplace.FindString = find_str
    hwp_obj.HParameterSet.HFindReplace.ReplaceString = replace_str
    hwp_obj.HParameterSet.HFindReplace.IgnoreMessage = 1
    hwp_obj.HAction.Execute("AllReplace", hwp_obj.HParameterSet.HFindReplace.HSet)

for field_name, value in parsed_data.items():
    if value:
        replace_text_in_hwp(hwp, field_name, str(value))

hwp.SaveAs(hwp_output_path)
print(f"모든 작업이 끝났습니다. 열려있는 한글 문서를 확인해보세요!")