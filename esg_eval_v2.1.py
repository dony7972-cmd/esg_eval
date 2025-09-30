import os
import re
import time
import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
from openai import OpenAI
import docx
import olefile


GPT_API_KEY = os.environ.get("OPENAI_API_KEY")
client = OpenAI(api_key=GPT_API_KEY)   # ← 문자열이 아니라 OpenAI 클라이언트로!

class ESGApp:
    def __init__(self, master):
        self.master = master
        self.master.title("ESG 평가 자동화")
        self.criteria_df = None

        self.criteria_btn = tk.Button(master, text="ESG 평가 기준 엑셀 선택", command=self.load_criteria)
        self.criteria_btn.pack(padx=10, pady=10)
        self.folder_btn = tk.Button(master, text="증빙 폴더 선택", command=self.select_folder, state="disabled")
        self.folder_btn.pack(padx=10, pady=10)
        self.eval_btn = tk.Button(master, text="ESG 평가 실행", command=self.run_eval, state="disabled")
        self.eval_btn.pack(padx=10, pady=10)

        frame = tk.Frame(master)
        frame.pack(fill="both", expand=True, padx=10, pady=10)

        self.result_text = tk.Text(frame, height=15)
        self.result_text.pack(side="left", fill="both", expand=True)

        scrollbar = tk.Scrollbar(frame, command=self.result_text.yview)
        scrollbar.pack(side="right", fill="y")
        self.result_text.config(yscrollcommand=scrollbar.set)

        self.folder_path = None

    def normalize(self, text):
        return re.sub(r'[^\w가-힣]', '', str(text)).lower()

    def extract_docx(self, filepath):
        try:
            doc = docx.Document(filepath)
            texts = []
            texts.extend([para.text for para in doc.paragraphs])
            for table in doc.tables:
                for row in table.rows:
                    row_text = [cell.text.strip() for cell in row.cells]
                    texts.append(" | ".join(row_text))
            return "\n".join(texts)
        except Exception as e:
            print(f"❗ docx 파일 오류: {filepath} - {e}")
            return ""

    def extract_hwp(self, filepath):
        try:
            if olefile.isOleFile(filepath):
                ole = olefile.OleFileIO(filepath)
                if ole.exists('PrvText'):
                    with ole.openstream('PrvText') as f:
                        return f.read().decode('utf-16')
        except Exception as e:
            print(f"❗ hwp 파일 오류: {filepath} - {e}")
        return ""

    def load_criteria(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
        if not file_path:
            return
        df = pd.read_excel(file_path, header=0)
        df.columns = [str(c).strip().replace('\n', '').replace('\r', '') for c in df.columns]

        평가항목_컬럼 = next((c for c in df.columns if "평가항목" in c), None)
        평가기준_컬럼 = next((c for c in df.columns if "기준" in c), None)
        추가고려_컬럼 = next((c for c in df.columns if "추가고려" in c or "추가 고려" in c), None)

        if not 평가항목_컬럼 or not 평가기준_컬럼:
            messagebox.showerror("에러", "평가 기준 또는 평가항목 컬럼을 찾을 수 없습니다.")
            return

        self.criteria_df = df[[평가항목_컬럼, 평가기준_컬럼] + ([추가고려_컬럼] if 추가고려_컬럼 else [])].copy()
        self.criteria_df.columns = ["평가항목", "기준"] + (["추가고려"] if 추가고려_컬럼 else [])
        self.criteria_df["key"] = self.criteria_df["평가항목"].apply(self.normalize)

        print("✅ 평가 기준 로드 완료")
        self.result_text.insert(tk.END, "✅ 평가 기준 불러오기 완료\n")
        self.folder_btn.config(state="normal")

    def select_folder(self):
        folder_path = filedialog.askdirectory()
        if folder_path:
            self.folder_path = folder_path
            print(f"✅ 증빙 폴더 선택: {folder_path}")
            self.result_text.insert(tk.END, f"✅ 증빙 폴더 선택됨: {folder_path}\n")
            self.eval_btn.config(state="normal")

    def run_eval(self):
        if self.criteria_df is None or not self.folder_path:
            messagebox.showerror("에러", "먼저 평가 기준과 증빙 폴더를 선택해주세요.")
            return

        results = []
        for folder_name in os.listdir(self.folder_path):
            folder_path_full = os.path.join(self.folder_path, folder_name)
            if not os.path.isdir(folder_path_full):
                continue

            _, raw_name = folder_name.split('_', 1) if '_' in folder_name else ("", folder_name)
            key = self.normalize(raw_name)
            print(f"\n📂 평가 항목: {raw_name} ({key})")
            self.result_text.insert(tk.END, f"▶ 평가 중: {raw_name}\n")
            self.result_text.update()

            row = self.criteria_df[self.criteria_df['key'] == key]
            if row.empty:
                print(f"❗ 평가 기준 없음: {raw_name}")
                self.result_text.insert(tk.END, f"❗ 기준 없음: {raw_name}\n")
                self.result_text.update()
                continue

            기준 = row.iloc[0]['기준']
            추가고려 = row.iloc[0]['추가고려'] if '추가고려' in row.columns else ""

            text_data = ""
            for fname in os.listdir(folder_path_full):
                full_path = os.path.join(folder_path_full, fname)
                try:
                    if fname.lower().endswith(".txt"):
                        base_name = fname.rsplit('.', 1)[0]
                        matched_files = [f for f in os.listdir(folder_path_full)
                                         if f.lower().startswith(base_name.lower()) and f.lower().endswith(('.pdf', '.jpg', '.jpeg', '.png'))]
                        with open(full_path, encoding='utf-8', errors='ignore') as f:
                            text = f.read()
                        if matched_files:
                            source_note = f" → OCR 원본: {matched_files[0]}"
                        else:
                            source_note = f" → OCR 원본 추정: {base_name}.pdf 또는 이미지"
                        text_data += f"\n[📄 OCR 파일: {fname}{source_note}]\n{text}\n"

                    elif fname.lower().endswith(".docx"):
                        doc_text = self.extract_docx(full_path)
                        text_data += f"\n[📄 Word 파일: {fname}]\n{doc_text}\n"

                    elif fname.lower().endswith(".hwp"):
                        hwp_text = self.extract_hwp(full_path)
                        text_data += f"\n[📄 HWP 파일: {fname}]\n{hwp_text}\n"

                    elif fname.lower().endswith((".xlsx", ".xls")):
                        try:
                            sheets = pd.read_excel(full_path, sheet_name=None)
                            for sheet_name, df in sheets.items():
                                text_data += f"\n[📄 Excel 파일: {fname} - 시트: {sheet_name}]\n"
                                text_data += df.astype(str).to_string(index=False) + "\n"
                        except Exception as e:
                            print(f"❗ 엑셀 파일 오류: {fname} - {e}")
                    else:
                        text_data += f"\n[📄 기타 첨부파일: {fname}]\n"
                except Exception as e:
                    print(f"❗ 파일 오류: {fname} - {e}")

            input_text = text_data.strip()
            token_estimate = len(input_text) // 4
            print(f"⌛ 예상 토큰: {token_estimate}")
            if token_estimate > 6000:
                time.sleep(10)
            elif token_estimate > 3000:
                time.sleep(5)

            print("🚀 GPT 평가 요청 전송 중...")
            등급, 의견 = self.gpt_evaluate(기준, 추가고려, input_text)
            results.append({"평가항목": raw_name, "등급": 등급, "평가의견": 의견})
            self.result_text.insert(tk.END, f"✅ 완료: {raw_name} → {등급}\n")
            self.result_text.update()

        if results:
            df_result = pd.DataFrame(results)
            save_path = filedialog.asksaveasfilename(defaultextension='.xlsx', filetypes=[('Excel files', '*.xlsx')])
            if save_path:
                try:
                    df_result.to_excel(save_path, index=False)
                    print(f"💾 평가 결과 저장 완료: {save_path}")
                    self.result_text.insert(tk.END, f"💾 결과 저장 완료: {save_path}\n")
                except Exception as e:
                    print(f"❗ 평가 결과 저장 실패: {e}")
                    messagebox.showerror("저장 실패", f"엑셀 저장 중 오류 발생:\n{e}")

    def gpt_evaluate(self, 기준, 추가고려, 내용):
        def extract_grade_from_output(output):
            cleaned = re.sub(r'\*\*', '', output)
            match = re.search(r"등급\s*[:：]?\s*(L[0-3])", cleaned, re.IGNORECASE)
            if match:
                return match.group(1).upper()
            matches = re.finditer(r"\bL[0-3]\b", cleaned)
            for m in matches:
                return m.group(0).upper()
            return "L0"

        for attempt in range(2):
            try:
                response = client.chat.completions.create(
                    model="gpt-4.1",
                    messages=[
                        {"role": "system", "content": "당신은 ESG 평가 전문가입니다."},
                        {"role": "user", "content": f"""
다음은 ESG 평가 기준입니다:\n{기준}

추가 고려사항:\n{추가고려}

증빙 문서 내용:\n{내용}\n\n
이 기준과 고려사항을 바탕으로 이행 수준을 평가하고 아래 형식으로 응답하세요:
- 등급: L0, L1, L2, L3 중 하나
- 평가 의견 요약 (1~2 문장)
"""}
                    ],
                    temperature=0.2
                )
                output = response.choices[0].message.content.strip()
                등급 = extract_grade_from_output(output)
                return 등급, output
            except Exception as e:
                time.sleep(3)
                if attempt == 1:
                    return "L0", f"GPT 오류: {str(e)}"

if __name__ == "__main__":
    root = tk.Tk()
    app = ESGApp(root)
    root.mainloop()
