import os
import zipfile
import shutil
import base64
import io
import threading
from pdf2image import convert_from_path
from PIL import Image
import openai
import tkinter as tk
from tkinter import Tk, filedialog, messagebox, StringVar, ttk

# ✅ OpenAI API 키 설정

GPT_API_KEY = os.environ.get("OPENAI_API_KEY")
print("GPT API Key:", GPT_API_KEY)  # 디버깅용 출력
openai.api_key = GPT_API_KEY  # ✅ OpenAI 라이브러리 키 등록

# ✅ Poppler 경로 설정
poppler_path = r"C:\\poppler-25.07.0\\Library\\bin"

# 전역 변수
selected_zip_path = None
work_dir = ""
zip_name = ""
base_dir = ""
cancel_event = threading.Event()

# GUI 초기화
root = Tk()
root.title("ZIP ➔ PDF ➔ GPT Vision ESG 평가기")
root.geometry("650x400")
root.resizable(False, False)

frame_top = tk.Frame(root)
frame_top.pack(pady=10)

status_label = tk.Label(frame_top, text="현재 진행 상태:")
status_label.pack()

progress = ttk.Progressbar(frame_top, orient="horizontal", length=500, mode="determinate")
progress.pack(pady=5)

status_var = StringVar()
status_var.set("파일을 선택해주세요.")
status_text = tk.Label(frame_top, textvariable=status_var, fg="blue", wraplength=550, justify="center")
status_text.pack(pady=10)

def update_status(text):
    status_var.set(text)
    root.update_idletasks()

def update_progress(current, total):
    progress["maximum"] = total
    progress["value"] = current
    root.update_idletasks()

def reset_progress():
    progress["value"] = 0
    root.update_idletasks()

def request_cancel():
    cancel_event.set()
    update_status("🚫 작업이 사용자의 요청으로 취소되었습니다.")

def select_zip_file():
    global selected_zip_path, zip_name, base_dir, work_dir
    cancel_event.clear()
    zip_path = filedialog.askopenfilename(filetypes=[("ZIP files", "*.zip")])
    if zip_path:
        print(f"📂 ZIP 파일 선택됨: {zip_path}")
        selected_zip_path = zip_path
        zip_name = os.path.splitext(os.path.basename(zip_path))[0]
        base_dir = os.path.dirname(zip_path)
        work_dir = os.path.join(base_dir, f"{zip_name}_extracted")

        if os.path.exists(work_dir):
            shutil.rmtree(work_dir)
        os.makedirs(work_dir, exist_ok=True)

        with zipfile.ZipFile(zip_path, 'r') as zip_ref:
            zip_ref.extractall(work_dir)

        update_status(f"✅ ZIP 해제 완료: {zip_path}")
        convert_button.config(state="normal")
    else:
        update_status("⚠️ ZIP 파일이 선택되지 않았습니다.")

def encode_image(img: Image.Image) -> dict:
    with io.BytesIO() as buffer:
        if img.mode == 'RGBA':
            img = img.convert('RGB')
        img.save(buffer, format="JPEG")
        b64 = base64.b64encode(buffer.getvalue()).decode("utf-8")
        return {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{b64}"}}

def gpt_send(images: list[Image.Image], description: str) -> str:
    instruction = (
        "\n\n"
        "다음 이미지는 ESG 평가를 위한 증빙 문서 중 연속된 여러 페이지입니다.\n"
        "각 페이지의 내용을 기준으로 다음 항목을 충실히 분석해 주세요:\n\n"
        "1. 문서의 전체 목적 및 주요 내용\n"
        "2. 문서가 포함하는 정책, 절차, 계획 등의 구체적 설명\n"
        "3. 정량적 수치, 달성 목표, KPI, 실행 일정 등이 포함되었는가?\n"
        "4. 시각 자료(표, 다이어그램, 조직도 등)에 대한 설명\n"
        "5. OCR 가능한 전체 텍스트\n\n"
        "각 항목은 최대한 자세히 작성해 주세요. 요약은 최소화하고, 원문 정보를 최대한 반영해 주세요."
    )

    full_description = description + instruction

    content = [{"type": "text", "text": full_description}] + [encode_image(img) for img in images]

    try:
        response = openai.chat.completions.create(
            model="gpt-4.1-mini",
            messages=[{"role": "user", "content": content}],
            max_tokens=4096
        )
        return response.choices[0].message.content.strip()
    except Exception as e:
        print(f"❌ GPT Vision 오류: {e}")
        return ""

def process_folder(folder_path):
    results = []

    pdf_images = []
    original_images = []

    for file in os.listdir(folder_path):
        file_path = os.path.join(folder_path, file)
        if file.lower().endswith(".pdf"):
            try:
                print(f"🔍 PDF 변환 시작: {file_path}")
                images = convert_from_path(file_path, dpi=200, poppler_path=poppler_path)
                pdf_images.extend(images)
                print(f"✅ PDF 변환 완료: {file_path}")
            except Exception as e:
                print(f"❌ PDF 변환 오류: {file_path} → {e}")
        elif file.lower().endswith((".jpg", ".jpeg", ".png")):
            try:
                print(f"🔍 원본 이미지 로딩 시작: {file_path}")
                img = Image.open(file_path)
                original_images.append(img)
                print(f"✅ 원본 이미지 로딩 완료: {file_path}")
            except Exception as e:
                print(f"❌ 이미지 로딩 오류: {file_path} → {e}")

    total_requests = (len(pdf_images) - 1) // 10 + 1 + len(original_images)
    current_request = 0

    for i in range(0, len(pdf_images), 10):
        if cancel_event.is_set():
            break
        batch = pdf_images[i:i+10]
        update_progress(current_request, total_requests)
        print(f"🧠 PDF 변환 이미지 전송 (p.{i+1}~{i+len(batch)})")
        result = gpt_send(batch, "다음 이미지는 PDF 문서에서 변환된 증빙 자료입니다.")
        results.append(result)
        current_request += 1

    for img in original_images:
        if cancel_event.is_set():
            break
        update_progress(current_request, total_requests)
        print(f"🖼️ 원본 이미지 파일 전송")
        result = gpt_send([img], "다음 이미지는 원래 제출된 증빙 이미지 파일입니다.")
        results.append(result)
        current_request += 1

    if results:
        folder_name = os.path.basename(folder_path)
        output_file = os.path.join(folder_path, f"{folder_name}_gpt_result.txt")
        with open(output_file, "w", encoding="utf-8") as f:
            f.write("\n\n---\n\n".join(results))
        print(f"✅ 결과 저장: {output_file}")

# ✅ 수정된 convert_and_eval 함수
def convert_and_eval():
    cancel_event.clear()
    
    folders = [os.path.join(work_dir, d) for d in os.listdir(work_dir) if os.path.isdir(os.path.join(work_dir, d))]

    # 중첩 폴더가 1개일 경우, 그 하위 폴더를 탐색
    if len(folders) == 1:
        nested_dir = folders[0]
        nested_folders = [os.path.join(nested_dir, d) for d in os.listdir(nested_dir) if os.path.isdir(os.path.join(nested_dir, d))]
        if nested_folders:
            folders = nested_folders

    if not folders:
        update_status("⚠️ 평가 항목 폴더가 없습니다.")
        return

    update_status("📄 GPT Vision 분석 중...")

    for folder in folders:
        if cancel_event.is_set():
            break
        print(f"📂 평가 항목 처리: {folder}")
        process_folder(folder)

    reset_progress()
    if not cancel_event.is_set():
        update_status("✅ GPT Vision 분석 완료!")

def start_background_thread():
    thread = threading.Thread(target=convert_and_eval)
    thread.start()

# 버튼 프레임 구성
btn_frame = tk.Frame(root)
btn_frame.pack(pady=10)

zip_button = tk.Button(btn_frame, text="📂 ZIP 파일 선택", command=select_zip_file, width=25)
zip_button.grid(row=0, column=0, padx=5, pady=5)

convert_button = tk.Button(btn_frame, text="🧠 PDF ➔ GPT Vision 분석", command=start_background_thread, width=25, state="disabled")
convert_button.grid(row=0, column=1, padx=5, pady=5)

cancel_button = tk.Button(root, text="🚫 취소", command=request_cancel, width=15, fg="red")
cancel_button.pack(pady=10)

# Tkinter 이벤트 루프 실행
root.mainloop()
