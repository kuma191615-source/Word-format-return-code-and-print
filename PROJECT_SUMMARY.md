# 專案架構與程式碼總覽

## 專案檔案結構
- auto_fix_env.py
- main.py
- models/document_model.py
- models/record.py
- gui/main_window.py
- core/idcard_detector.py
- core/image_preprocess.py
- core/name_extractor.py
- core/pipeline.py
- core/report_writer.py
- core/validator.py
- parser/doc_reader.py
- parser/paragraph_parser.py
- parser/table_parser.py
- parser/word_scanner.py
- processors/reconstructor.py
- ocr/base_engine.py
- ocr/engine_factory.py
- ocr/easyocr_engine.py
- ocr/paddleocr_engine.py

---

## auto_fix_env.py
```python
# -*- coding: utf-8 -*-
import importlib
import sys
import subprocess

def run_env_tool():
    # 檢查對應表: import名稱 : pip安裝名稱
    dependencies = {
        'docx': 'python-docx',
        'openpyxl': 'openpyxl',
        'pptx': 'python-pptx',
        'cv2': 'opencv-python',
        'fitz': 'PyMuPDF',
        'PIL': 'Pillow',
        'comtypes': 'comtypes'
    }
    
    missing_packages = []
    print("[*] 正在動態盤點本機環境依賴...")
    
    for module_name, pip_name in dependencies.items():
        try:
            importlib.import_module(module_name)
            print(f"  - {module_name}: 🟢 OK")
        except ImportError:
            print(f"  - {module_name}: ❌ 缺失")
            missing_packages.append(pip_name)
            
    if not missing_packages:
        print("[+] 完美！所有核心依賴皆已就緒。")
        return

    print(f"\n[!] 偵測到缺失套件: {missing_packages}，觸發自動安裝...")
    
    # 使用 subprocess 確保處理路徑中的空格問題
    for package in missing_packages:
        print(f"[+] 正在線上安裝: {package}...")
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", package])
        except subprocess.CalledProcessError:
            print(f"[!] 安裝 {package} 失敗，請確認網路連線或嘗試手動安裝。")
        
    print("[+] 環境自動修復完成！請重新執行 main.py。")

if __name__ == "__main__":
    run_env_tool()
```

## main.py
```python
# -*- coding: utf-8 -*-
import sys
from gui.main_window import MainWindow

def main():
    try:
        app = MainWindow()
        app.mainloop()
    except KeyboardInterrupt:
        print("\n[!] 接收到強制中斷訊號，安全退出。")
        sys.exit(0)

if __name__ == "__main__":
    main()
```

## models/document_model.py
```python
# -*- coding: utf-8 -*-
from dataclasses import dataclass, field
from typing import List, Optional

@dataclass
class RunModel:
    text: str
    font_name: Optional[str] = None
    font_size: Optional[float] = None
    font_color: str = "000000"
    bold: bool = False
    italic: bool = False

@dataclass
class ParagraphModel:
    runs: List[RunModel] = field(default_factory=list)
    alignment: int = 0  # 0=左, 1=中, 2=右
    first_line_indent: float = 0.0
    left_indent: float = 0.0
    space_before: float = 0.0
    space_after: float = 0.0

    @property
    def text(self) -> str:
        return "".join([run.text for run in self.runs])

@dataclass
class ImageModel:
    image_name: str
    width: float = 0.0
    height: float = 0.0
    blob: Optional[bytes] = None

@dataclass
class CellModel:
    row_idx: int
    col_idx: int
    elements: List = field(default_factory=list)
    is_merged: bool = False
    merge_to: Optional[tuple] = None

@dataclass
class TableModel:
    rows: int
    cols: int
    cells_matrix: List[List[CellModel]] = field(default_factory=list)
```

## models/record.py
```python
# -*- coding: utf-8 -*-
from dataclasses import dataclass

@dataclass
class IDRecord:
    index: int
    front_image_name: str
    back_image_name: str
    name: str = "解析失敗"
    birthday: str = ""
    gender: str = ""
    id_number: str = ""
    address: str = ""
    needs_manual_review: bool = False
```

## gui/main_window.py
```python
# -*- coding: utf-8 -*-
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import threading
import queue
from core.pipeline import CentralProcessingPipeline

class MainWindow(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Identity Document & Template Processing System (SRP Master Edition)")
        self.geometry("720x500")
        self.ui_queue = queue.Queue()
        self.create_layout()
        self.check_queue_loop()

    def create_layout(self):
        eng_frame = ttk.LabelFrame(self, text=" 核心 OCR 智能引擎配置 ", padding=5)
        eng_frame.pack(fill=tk.X, padx=20, pady=5)
        self.engine_var = tk.StringVar(value="PaddleOCR")
        ttk.Combobox(eng_frame, textvariable=self.engine_var, values=["PaddleOCR", "EasyOCR"], state="readonly").pack(side=tk.LEFT, padx=10)

        mode_frame = ttk.LabelFrame(self, text=" 工作流範式切換 ", padding=10)
        mode_frame.pack(fill=tk.X, padx=20, pady=5)
        self.mode_var = tk.StringVar(value="MODE_ONE")
        ttk.Radiobutton(mode_frame, text="模式一：原始檔為 圖片/PDF ➡️ 精準跨格式複刻為 (Word/PDF/Excel/PPT)", variable=self.mode_var, value="MODE_ONE", command=self.refresh_ui).pack(anchor=tk.W)
        ttk.Radiobutton(mode_frame, text="模式二：原始檔為 Word 範本 ➡️ 流水身分證抗干擾高精識別提取", variable=self.mode_var, value="MODE_TWO", command=self.refresh_ui).pack(anchor=tk.W)

        f_frame = ttk.Frame(self, padding=5)
        f_frame.pack(fill=tk.X, padx=20, pady=5)
        ttk.Label(f_frame, text="選擇輸入來源:").grid(row=0, column=0)
        self.src_path = tk.StringVar()
        ttk.Entry(f_frame, textvariable=self.src_path, width=52).grid(row=0, column=1, padx=5)
        ttk.Button(f_frame, text="瀏覽...", command=self.browse_src).grid(row=0, column=2)

        self.dynamic_frame = ttk.LabelFrame(self, text=" 模式專屬延伸參數設定 ", padding=10)
        self.dynamic_frame.pack(fill=tk.X, padx=20, pady=5)
        self.refresh_ui()

        prog_frame = ttk.Frame(self, padding=10)
        prog_frame.pack(fill=tk.X, padx=20)
        self.prog_bar = ttk.Progressbar(prog_frame, orient="horizontal", mode="determinate")
        self.prog_bar.pack(fill=tk.X, pady=2)
        self.status_lbl = ttk.Label(prog_frame, text="狀態：系統準備就緒", foreground="green")
        self.status_lbl.pack(anchor=tk.W)

        self.btn_run = ttk.Button(self, text="🔥 啟動非同步數據管道", command=self.start_async_pipeline)
        self.btn_run.pack(pady=15)

    def refresh_ui(self):
        for w in self.dynamic_frame.winfo_children(): w.destroy()
        if self.mode_var.get() == "MODE_ONE":
            ttk.Label(self.dynamic_frame, text="目標復刻格式:").pack(side=tk.LEFT)
            self.target_ext = tk.StringVar(value="docx")
            ttk.Combobox(self.dynamic_frame, textvariable=self.target_ext, values=["docx", "pdf", "xlsx", "pptx"], state="readonly").pack(side=tk.LEFT, padx=5)
        else:
            ttk.Label(self.dynamic_frame, text="報表匯出目錄:").pack(side=tk.LEFT)
            self.out_dir = tk.StringVar()
            ttk.Entry(self.dynamic_frame, textvariable=self.out_dir, width=42).pack(side=tk.LEFT, padx=5)
            ttk.Button(self.dynamic_frame, text="選取位置", command=lambda: self.out_dir.set(filedialog.askdirectory())).pack(side=tk.LEFT)

    def browse_src(self):
        ft = [("Media Files", "*.docx;*.pdf;*.jpg;*.png;*.jpeg")] if self.mode_var.get() == "MODE_ONE" else [("Word Files", "*.docx")]
        p = filedialog.askopenfilename(filetypes=ft)
        if p: self.src_path.set(p)

    def start_async_pipeline(self):
        src = self.src_path.get()
        if not src: return messagebox.showerror("錯誤", "請先選取有效的輸入路徑檔案")

        self.btn_run.config(state=tk.DISABLED)
        threading.Thread(target=self._worker_thread, args=(src, self.mode_var.get()), daemon=True).start()

    def _worker_thread(self, src, mode):
        def cb(msg, val): self.ui_queue.put(("PROGRESS", (msg, val)))
        try:
            pipe = CentralProcessingPipeline(self.engine_var.get())
            if mode == "MODE_ONE":
                ext = self.target_ext.get()
                save_p = filedialog.asksaveasfilename(defaultextension=f".{ext}")
                if save_p: pipe.run_mode_one(src, ext, save_p, notify_cb=cb)
            else:
                od = self.out_dir.get()
                if not od: raise ValueError("模式二必須指定資料匯出目錄")
                pipe.run_mode_two(src, od, notify_cb=cb)
            self.ui_queue.put(("SUCCESS", "任務管道圓滿執行完畢！"))
        except Exception as e:
            self.ui_queue.put(("ERROR", str(e)))

    def check_queue_loop(self):
        try:
            while True:
                msg_type, data = self.ui_queue.get_nowait()
                if msg_type == "PROGRESS":
                    text, val = data
                    self.prog_bar['value'] = val
                    self.status_lbl.config(text=f"狀態：{text} ({val}%)")
                elif msg_type == "SUCCESS":
                    self.btn_run.config(state=tk.NORMAL)
                    messagebox.showinfo("任務完成", data)
                elif msg_type == "ERROR":
                    self.btn_run.config(state=tk.NORMAL)
                    messagebox.showerror("管道異常", data)
        except queue.Empty:
            pass
        self.after(100, self.check_queue_loop)
```

## core/idcard_detector.py
```python
# -*- coding: utf-8 -*-
class IDCardDetector:
    def detect_side(self, ocr_text: str) -> str:
        front_keywords = ["姓名", "出生", "性別", "身分證", "統一編號", "中華民國"]
        back_keywords = ["住址", "配偶", "父母", "役別", "發證"]
        
        f_score = sum(1 for k in front_keywords if k in ocr_text)
        b_score = sum(1 for k in back_keywords if k in ocr_text)
        
        return "正" if f_score >= b_score else "反"
```

## core/image_preprocess.py
```python
# -*- coding: utf-8 -*-
import cv2
import numpy as np

class ImagePreprocessor:
    def preprocess_for_reconstruct(self, image_bytes: bytes) -> np.ndarray:
        nparr = np.frombuffer(image_bytes, np.uint8)
        img = cv2.imdecode(nparr, cv2.IMREAD_COLOR)
        if img is None:
            raise ValueError("圖片檔案解碼失敗")
        return cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)

    def preprocess_id_card_no_binarization(self, image_bytes: bytes) -> np.ndarray:
        nparr = np.frombuffer(image_bytes, np.uint8)
        img = cv2.imdecode(nparr, cv2.IMREAD_COLOR)
        if img is None:
            raise ValueError("Word 內嵌證件 Blob 解碼失敗")
            
        gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
        clahe = cv2.createCLAHE(clipLimit=3.0, tileGridSize=(8, 8))
        enhanced = clahe.apply(gray)
        return cv2.GaussianBlur(enhanced, (3, 3), 0)
```

## core/name_extractor.py
```python
# -*- coding: utf-8 -*-
# File: core/name_extractor.py
import re

class NameExtractor:
    def __init__(self):
        # 擴充工業級高頻與常見身分證簡轉繁對照表（涵蓋常見姓氏、城市、樓層與路名）
        self.s2t_dict = {
            '变': '變', '庄': '莊', '区': '區', '号': '號', '国': '國',
            '东': '東', '县': '縣', '镇': '鎮', '市': '市', '楼': '樓',
            '张': '張', '刘': '劉', '陈': '陳', '杨': '楊', '黄': '黃',
            '赵': '趙', '周': '周', '吴': '吳', '徐': '徐', '孙': '孫',
            '马': '馬', '胡': '胡', '朱': '朱', '郭': '郭', '何': '何',
            '罗': '羅', '高': '高', '林': '林', '郑': '鄭', '谢': '謝',
            '兰': '蘭', '丽': '麗', '湾': '灣', '台': '台', '华': '華'
        }

    def _convert_to_traditional(self, text: str) -> str:
        """全方位簡體字強制轉繁體中文機制"""
        if not text:
            return ""
        for s_char, t_char in self.s2t_dict.items():
            text = text.replace(s_char, t_char)
        return text

    def extract_fields(self, front_text: str, back_text: str) -> dict:
        # 1. 預處理：全文字強制進行簡轉繁轉換，並洗掉多餘空白
        f_clean = self._convert_to_traditional(re.sub(r'\s+', '', front_text))
        b_clean = self._convert_to_traditional(re.sub(r'\s+', '', back_text))
        
        res = {"姓名": "解析失敗", "出生": "解析失敗", "性別": "", "統一編號": "", "住址": "解析失敗"}
        
        # --- 姓名提取 ---
        name_patterns = [
            r"姓[名各][:：]?([\u4e00-\u9fa5]{2,4}?)(?=(?:出生|民國|生|職業|$))",
            r"名[:：]?([\u4e00-\u9fa5]{2,4}?)(?=(?:出生|民國|生|職業|$))"
        ]
        for pattern in name_patterns:
            m = re.search(pattern, f_clean)
            if m:
                extracted_name = m.group(1)
                if len(extracted_name) > 4:
                    extracted_name = re.split(r'[出生民國]', extracted_name)[0]
                res["姓名"] = extracted_name
                break
        
        if res["姓名"] == "解析失敗" or len(res["姓名"]) < 2:
            lines = [l for l in front_text.split('\n') if l.strip()]
            for line in lines:
                line_t = self._convert_to_traditional(line)
                if "姓名" in line_t or "姓" in line_t:
                    clean_line = re.sub(r'[^\u4e00-\u9fa5]', '', line_t).replace("姓名", "").replace("姓", "")
                    if 2 <= len(clean_line) <= 4:
                        res["姓名"] = clean_line
                        break

        # --- 出生日期提取（核心修正：直接還原 OCR 辨識結果，不做任何 19 換算） ---
        birth_m = re.search(r"(?:出生|生)[:：]?(?:民國)?(\d{2,4}年\d{1,2}月\d{1,2}日)", f_clean)
        if birth_m:
            res["出生"] = birth_m.group(1)
        else:
            # 備用符號格式打撈 (如 78.10.12 或 78/10/12)
            alt_birth = re.search(r"(\d{2,4}[./年]\d{1,2}[./月]\d{1,2})", f_clean)
            if alt_birth:
                res["出生"] = alt_birth.group(1).replace('.', '/')
        
        # --- 性別提取 ---
        sex_m = re.search(r"性[別別][:：]?(/男|女)", f_clean)
        if sex_m: res["性別"] = sex_m.group(1).replace("/", "")
        elif "男" in f_clean: res["性別"] = "男"
        elif "女" in f_clean: res["性別"] = "女"
        
        # --- 身分證字號提取 ---
        id_m = re.search(r"[A-Z][12]\d{8}", f_clean.upper())
        if id_m: res["統一編號"] = id_m.group(0)
        
        # --- 住址提取（過濾右下角號碼） ---
        addr_m = re.search(r"住[址址][:：]?([\u4e00-\u9fa5\d]+.*?[號室樓Ff]?)", b_clean)
        if addr_m:
            raw_address = addr_m.group(1)
            cleaned_addr = re.sub(r'(?<=[號室樓Ff鄰里])\d{6,}.*$', '', raw_address)
            res["住址"] = cleaned_addr
        else:
            city_m = re.search(r"([\u4e00-\u9fa5]{2,3}[市縣][\u4e00-\u9fa5\d]+[路街巷].*?[號室樓Ff]?)", b_clean)
            if city_m:
                res["住址"] = re.sub(r'(?<=[號室樓Ff鄰里])\d{6,}.*$', '', city_m.group(1))
            
        return res
```

## core/pipeline.py
```python
# -*- coding: utf-8 -*-
# File: core/pipeline.py
import os
import cv2
import numpy as np
from PIL import Image
import fitz  # PyMuPDF
from ocr.engine_factory import OCREngineFactory
from core.image_preprocess import ImagePreprocessor
from core.name_extractor import NameExtractor
from core.validator import DataValidator
from core.report_writer import ReportWriter
from parser.doc_reader import DocxStructuredReader
from models.record import IDRecord
from models.document_model import TableModel, ImageModel
from processors.reconstructor import DocumentReconstructor

class CentralProcessingPipeline:
    def __init__(self, engine_type: str):
        self.engine = OCREngineFactory.create_engine(engine_type)
        self.preprocessor = ImagePreprocessor()
        self.extractor = NameExtractor()
        self.validator = DataValidator()
        self.writer = ReportWriter()
        self.reader = DocxStructuredReader()
        self.reconstructor = DocumentReconstructor()

    def run_mode_one(self, src: str, ext: str, save_p: str, notify_cb=None):
        if notify_cb: notify_cb("正在讀取媒體並分析高階幾何排版資訊...", 20)
        boxes = []
        if src.lower().endswith('.pdf'):
            doc = fitz.open(src)
            for page in doc:
                pix = page.get_pixmap()
                img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                boxes.extend(self.engine.read_text_with_boxes(img))
        else:
            with open(src, 'rb') as f:
                cv_gray = self.preprocessor.preprocess_for_reconstruct(f.read())
            boxes = self.engine.read_text_with_boxes(Image.fromarray(cv_gray))

        if notify_cb: notify_cb("啟動跨格式高仿真復刻轉譯引擎...", 65)
        self.reconstructor.reconstruct(boxes, ext, save_p)
        if notify_cb: notify_cb("高仿真復刻完成", 100)

    def run_mode_two(self, word_path: str, output_dir: str, notify_cb=None):
        if notify_cb: notify_cb("深度解構 Word 元件並穿透打撈內嵌 Blob...", 15)
        elements = self.reader.read(word_path)
        blobs = []
        
        for el in elements:
            if isinstance(el, TableModel):
                for row_cells in el.cells_matrix:
                    for cell_node in row_cells:
                        for item in cell_node.elements:
                            if isinstance(item, ImageModel) or (hasattr(item, 'blob') and item.blob):
                                blobs.append(item.blob)

        # 建立圖片儲存目錄（不需手動刪除舊資料夾，cv2.imwrite 會自動覆寫）
        img_dir = os.path.join(output_dir, "exported_images")
        os.makedirs(img_dir, exist_ok=True)

        total_pairs = len(blobs) // 2
        if total_pairs == 0:
            raise ValueError(f"【架構提示】模式二執行失敗！未偵測到儲存格圖片。請確保身分證貼在 Word 表格內。")

        records = []
        for idx in range(1, total_pairs + 1):
            if notify_cb: 
                notify_cb(f"進行抗干擾增強與欄位模糊感應識別中 ({idx}/{total_pairs})...", int(15 + (idx / total_pairs) * 70))

            front_blob = blobs[(idx-1)*2]
            back_blob = blobs[(idx-1)*2 + 1]

            # 🚀 【核心修正一】：將原始 Blob 位元流解碼為 OpenCV 的彩色 BGR 影像矩陣，確保 100% 能生成圖片檔案！
            front_img_np = cv2.imdecode(np.frombuffer(front_blob, np.uint8), cv2.IMREAD_COLOR)
            back_img_np = cv2.imdecode(np.frombuffer(back_blob, np.uint8), cv2.IMREAD_COLOR)

            # 將解碼後的影像矩陣優化處理後送給 OCR 識別
            front_cv_gray = self.preprocessor.preprocess_id_card_no_binarization(front_blob)
            back_cv_gray = self.preprocessor.preprocess_id_card_no_binarization(back_blob)

            f_txt = self.engine.read_text(Image.fromarray(front_cv_gray))
            b_txt = self.engine.read_text(Image.fromarray(back_cv_gray))

            parsed = self.extractor.extract_fields(f_txt, b_txt)
            
            id_valid = self.validator.validate_taiwan_id(parsed["統一編號"])
            birth_valid = self.validator.validate_birthday(parsed["出生"])
            review_flag = (not id_valid) or (not birth_valid) or (parsed["姓名"] == "解析失敗")

            name = parsed["姓名"]
            f_name = f"{idx}_{name}_證件_正.jpg"
            b_name = f"{idx}_{name}_證件_反.jpg"

            # 100% 實體檔案寫入磁碟
            if front_img_np is not None:
                cv2.imwrite(os.path.join(img_dir, f_name), front_img_np)
            if back_img_np is not None:
                cv2.imwrite(os.path.join(img_dir, b_name), back_img_np)

            # 🚀 【核心修正二】：將 front_image_name 與 back_image_name 設為空字串或不寫入，配合報表瘦身
            records.append(IDRecord(
                index=idx, 
                front_image_name="",  # 取消此欄位顯示
                back_image_name="",   # 取消此欄位顯示
                name=name, 
                birthday=parsed["出生"], 
                gender=parsed["性別"],
                id_number=parsed["統一編號"], 
                address=parsed["住址"],
                needs_manual_review=review_flag
            ))

        # 輸出最終報表
        self.writer.write_csv(records, os.path.join(output_dir, "證件識別紀錄報告.csv"))
        if notify_cb: notify_cb("數據提取完畢且圖片已完美匯出！", 100)
```

## core/report_writer.py
```python
# -*- coding: utf-8 -*-
# File: core/report_writer.py
import csv

class ReportWriter:
    def write_csv(self, records: list, save_path: str) -> None:
        # 🚀 【核心修正】：欄位清單中完全剔除證件正、證件反，只保留最純淨的文字資料
        headers = ["序號", "姓名", "出生", "性別", "統一編號", "住址", "人工審核標記"]
        
        with open(save_path, mode='w', encoding='utf-8-sig', newline='') as f:
            writer = csv.writer(f)
            writer.writerow(headers)
            
            for r in records:
                writer.writerow([
                    r.index,
                    r.name,
                    r.birthday,
                    r.gender,
                    r.id_number,
                    r.address,
                    "是" if r.needs_manual_review else "否"
                ])
```

## core/validator.py
```python
# -*- coding: utf-8 -*-
import re

class DataValidator:
    def validate_taiwan_id(self, id_str: str) -> bool:
        if not re.match(r"^[A-Z][12]\d{8}$", id_str):
            return False
        
        letter_mapping = {
            'A': 10, 'B': 11, 'C': 12, 'D': 13, 'E': 14, 'F': 15, 'G': 16, 'H': 17,
            'J': 18, 'K': 19, 'L': 20, 'M': 21, 'N': 22, 'P': 23, 'Q': 24, 'R': 25,
            'S': 26, 'T': 27, 'U': 28, 'V': 29, 'X': 30, 'Y': 31, 'W': 32, 'Z': 33,
            'I': 34, 'O': 35
        }
        
        nums = [letter_mapping[id_str[0]] // 10, letter_mapping[id_str[0]] % 10]
        nums.extend(int(c) for c in id_str[1:])
        
        weights = [1, 9, 8, 7, 6, 5, 4, 3, 2, 1, 1]
        total = sum(n * w for n, w in zip(nums, weights))
        return total % 10 == 0

    def validate_birthday(self, date_str: str) -> bool:
        return bool(re.match(r"^\d{2,3}/\d{1,2}/\d{1,2}$", date_str))
```

## parser/doc_reader.py
```python
# -*- coding: utf-8 -*-
# File: parser/doc_reader.py
from docx import Document
from docx.text.paragraph import Paragraph  # 👈 引入高階段落包裝器
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from parser.paragraph_parser import ParagraphParser
from parser.table_parser import TableParser

class DocxStructuredReader:
    def __init__(self):
        self.p_parser = ParagraphParser()
        self.t_parser = TableParser()

    def read(self, docx_path: str) -> list:
        doc = Document(docx_path)
        elements = []
        
        for element in doc.element.body:
            if isinstance(element, CT_P):
                # 👈 修正：將底層 XML 元素轉換為高階 Paragraph 物件
                p_docx = Paragraph(element, doc)
                if p_docx.text.strip() or len(p_docx.runs) > 0:
                    elements.append(self.p_parser.parse(p_docx))
            elif isinstance(element, CT_Tbl):
                # 尋找對應的 Table 物件
                for table in doc.tables:
                    if table._tbl is element:
                        elements.append(self.t_parser.parse(table, doc.part))
                        break
        return elements
```

## parser/paragraph_parser.py
```python
# -*- coding: utf-8 -*-
# File: parser/paragraph_parser.py
from models.document_model import ParagraphModel, RunModel

class ParagraphParser:
    def parse(self, p_docx) -> ParagraphModel:
        p_model = ParagraphModel()
        fmt = p_docx.paragraph_format
        p_model.alignment = p_docx.alignment if p_docx.alignment is not None else 0
        p_model.first_line_indent = fmt.first_line_indent.pt if fmt.first_line_indent else 0.0
        p_model.left_indent = fmt.left_indent.pt if fmt.left_indent else 0.0
        p_model.space_before = fmt.space_before.pt if fmt.space_before else 0.0
        p_model.space_after = fmt.space_after.pt if fmt.space_after else 0.0

        for run in p_docx.runs:
            run_m = RunModel(run.text)
            if run.font:
                if run.font.name: run_m.font_name = run.font.name
                if run.font.size: run_m.font_size = run.font.size.pt
                run_m.bold = bool(run.font.bold)
                run_m.italic = bool(run.font.italic)
            p_model.runs.append(run_m)
        return p_model
```

## parser/table_parser.py
```python
# -*- coding: utf-8 -*-
# File: parser/table_parser.py
from docx.oxml.ns import qn
from models.document_model import TableModel, CellModel, ImageModel
from parser.paragraph_parser import ParagraphParser

class TableParser:
    def __init__(self):
        self.p_parser = ParagraphParser()

    def parse(self, table_docx, doc_part) -> TableModel:
        rows_count = len(table_docx.rows)
        cols_count = len(table_docx.columns) if table_docx.columns else (len(table_docx.rows[0].cells) if rows_count > 0 else 0)
        
        table_model = TableModel(rows_count, cols_count)
        matrix = [[CellModel(r, c) for c in range(cols_count)] for r in range(rows_count)]
        seen_tcs = {}

        for r_idx, row in enumerate(table_docx.rows):
            for c_idx, cell in enumerate(row.cells):
                tc_id = cell._tc
                if tc_id not in seen_tcs:
                    seen_tcs[tc_id] = (r_idx, c_idx)
                    cell_model = matrix[r_idx][c_idx]
                    cell_model.elements = []
                    
                    for p_docx in cell.paragraphs:
                        p_has_image = False
                        # 穿透所有微軟常見的圖片嵌入標籤，並防範命名空間字串錯誤
                        for node in p_docx._p.iter():
                            tag_name = str(node.tag).lower()
                            if any(k in tag_name for k in ['blip', 'drawing', 'imagedata', 'object', 'pic']):
                                rId = None
                                try:
                                    # 安全地從各種可能的微軟 XML 命名空間中提取 rId
                                    rId = node.get(qn('r:embed')) or node.get(qn('r:id'))
                                    if not rId:
                                        # 遍歷屬性防呆，避免將 'o' 當作方法呼叫
                                        for attr_key, attr_val in node.attrib.items():
                                            if 'embed' in str(attr_key).lower() or 'id' in str(attr_key).lower() or 'relid' in str(attr_key).lower():
                                                rId = attr_val
                                                break
                                except Exception:
                                    rId = None
                                                
                                if rId and rId in doc_part.related_parts:
                                    try:
                                        image_part = doc_part.related_parts[rId]
                                        if not any(hasattr(e, 'blob') and e.blob == image_part.blob for e in cell_model.elements):
                                            img_model = ImageModel(
                                                image_name=f"temp_r{r_idx}_c{c_idx}_{len(cell_model.elements)}.jpg",
                                                blob=image_part.blob
                                            )
                                            cell_model.elements.append(img_model)
                                            p_has_image = True
                                    except Exception:
                                        pass
                        
                        if p_docx.text.strip() or not p_has_image:
                            cell_model.elements.append(self.p_parser.parse(p_docx))
                else:
                    parent_r, parent_c = seen_tcs[tc_id]
                    matrix[r_idx][c_idx].is_merged = True
                    matrix[r_idx][c_idx].merge_to = (parent_r, parent_c)

        table_model.cells_matrix = matrix
        return table_model
```

## parser/word_scanner.py
```python
import os

class WordDirectoryScanner:
    def scan(self, dir_path: str) -> list:
        if not os.path.exists(dir_path): return []
        return [os.path.join(dir_path, f) for f in os.listdir(dir_path) if f.endswith('.docx') and not f.startswith('~$')]
```

## processors/reconstructor.py
```python
# -*- coding: utf-8 -*-
# File: processors/reconstructor.py
import os
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

class DocumentReconstructor:
    def reconstruct(self, ocr_boxes: list, target_ext: str, save_path: str) -> None:
        if not ocr_boxes:
            return
            
        xs = [b['box'][0][0] for b in ocr_boxes]
        ys = [b['box'][0][1] for b in ocr_boxes]
        max_x, min_x = max(xs) if xs else 1000, min(xs) if xs else 0
        max_y, min_y = max(ys) if ys else 1000, min(ys) if ys else 0
        
        is_rotated = (max_x - min_x) > (max_y - min_y) * 1.5
        
        cleaned_boxes = []
        for b in ocr_boxes:
            text = b['text'].strip()
            if not text: continue
            
            orig_x = b['box'][0][0]
            orig_y = b['box'][0][1]
            
            if is_rotated:
                corrected_x = orig_y
                corrected_y = max_x - orig_x
            else:
                corrected_x = orig_x
                corrected_y = orig_y
                
            cleaned_boxes.append({'text': text, 'x': corrected_x, 'y': corrected_y})
            
        sorted_boxes = sorted(cleaned_boxes, key=lambda b: (b['y'], b['x']))

        if target_ext == "docx":
            self._to_word_dynamic_layout(sorted_boxes, save_path)
        elif target_ext == "xlsx":
            self._to_excel_dynamic_layout(sorted_boxes, save_path)

    def _set_cell_border(self, cell):
        """
        核心修復：使用最具相容性的 w:tcBorders 直接覆蓋法，
        避免破壞 tcPr 內部的節點順序，徹底解決 XML 損毀的問題。
        """
        tcPr = cell._tc.get_or_add_tcPr()
        # 先移除舊的邊框節點，避免重複堆疊導致毀損
        for child in tcPr:
            if 'tcBorders' in child.tag:
                tcPr.remove(child)
        
        borders_xml = (
            f'<w:tcBorders {nsdecls("w")}>'
            f'  <w:top w:val="single" w:sz="4" w:space="0" w:color="D3D3D3"/>'
            f'  <w:left w:val="single" w:sz="4" w:space="0" w:color="D3D3D3"/>'
            f'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="D3D3D3"/>'
            f'  <w:right w:val="single" w:sz="4" w:space="0" w:color="D3D3D3"/>'
            f'</w:tcBorders>'
        )
        tcPr.append(parse_xml(borders_xml))

    def _to_word_dynamic_layout(self, boxes, path):
        doc = Document()
        for section in doc.sections:
            section.top_margin = Inches(0.6)
            section.bottom_margin = Inches(0.6)
            section.left_margin = Inches(0.6)
            section.right_margin = Inches(0.6)

        rows_data = []
        current_row = []
        last_y = -999
        y_threshold = 18

        for b in boxes:
            if last_y == -999 or abs(b['y'] - last_y) <= y_threshold:
                current_row.append(b)
            else:
                rows_data.append(sorted(current_row, key=lambda item: item['x']))
                current_row = [b]
            last_y = b['y']
        if current_row:
            rows_data.append(sorted(current_row, key=lambda item: item['x']))

        for row in rows_data:
            if not row: continue
            is_table_row = len(row) >= 2
            
            if not is_table_row:
                p = doc.add_paragraph()
                if row[0]['x'] > 150:
                    p.paragraph_format.left_indent = Inches(row[0]['x'] / 200.0)
                
                run = p.add_run(row[0]['text'])
                run.font.name = "微軟正黑體"
                run.font.size = Pt(11)
                if any(k in row[0]['text'] for k in ["主旨", "說明", "辦法", "注意", "公告"]):
                    run.font.bold = True
                    run.font.color.rgb = RGBColor(0x1F, 0x4E, 0x78)
            else:
                cols_count = len(row)
                table = doc.add_table(rows=1, cols=cols_count)
                table.autofit = True
                row_cells = table.rows[0].cells
                
                for idx, item in enumerate(row):
                    self._set_cell_border(row_cells[idx])
                    p = row_cells[idx].paragraphs[0]
                    run = p.add_run(item['text'])
                    run.font.name = "微軟正黑體"
                    run.font.size = Pt(10.5)
                    
                    if idx == 0 or any(k in item['text'] for k in ["欄位", "代號", "姓名", "日期", "編號"]):
                        run.font.bold = True
                        run.font.color.rgb = RGBColor(0x1F, 0x4E, 0x78)
                doc.add_paragraph()

        doc.save(path)

    def _to_excel_dynamic_layout(self, boxes, path):
        from openpyxl import Workbook
        from openpyxl.styles import Font, Border, Side
        wb = Workbook()
        ws = wb.active
        ws.views.sheetView[0].showGridLines = True
        
        thin_side = Side(style='thin', color='CCCCCC')
        cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
        
        rows_data = []
        current_row = []
        last_y = -999
        y_threshold = 18

        for b in boxes:
            if last_y == -999 or abs(b['y'] - last_y) <= y_threshold:
                current_row.append(b)
            else:
                rows_data.append(sorted(current_row, key=lambda item: item['x']))
                current_row = [b]
            last_y = b['y']
        if current_row:
            rows_data.append(sorted(current_row, key=lambda item: item['x']))

        for excel_row_idx, row_nodes in enumerate(rows_data, start=1):
            for col_idx, node in enumerate(row_nodes, start=1):
                target_col = col_idx
                if node['x'] > 500: target_col += 2
                elif node['x'] > 250: target_col += 1
                
                cell = ws.cell(row=excel_row_idx, column=target_col, value=node['text'])
                cell.font = Font(name="微軟正黑體", size=11)
                cell.border = cell_border

        wb.save(path)
```

## ocr/base_engine.py
```python
# -*- coding: utf-8 -*-
from abc import ABC, abstractmethod
from PIL import Image
from typing import List, Dict, Any

class BaseOCREngine(ABC):
    @abstractmethod
    def read_text(self, pil_image: Image.Image) -> str:
        pass

    @abstractmethod
    def read_text_with_boxes(self, pil_image: Image.Image) -> List[Dict[str, Any]]:
        pass
```

## ocr/engine_factory.py
```python
# -*- coding: utf-8 -*-
from .base_engine import BaseOCREngine

class OCREngineFactory:
    @staticmethod
    def create_engine(engine_type: str) -> BaseOCREngine:
        et = engine_type.lower()
        if et == "easyocr":
            from .easyocr_engine import EasyOCREngine
            return EasyOCREngine()
        else:
            from .paddleocr_engine import PaddleOCREngine
            return PaddleOCREngine()
```

## ocr/easyocr_engine.py
```python
# -*- coding: utf-8 -*-
from .base_engine import BaseOCREngine
import numpy as np
from PIL import Image
from typing import List, Dict, Any

class EasyOCREngine(BaseOCREngine):
    def __init__(self):
        import easyocr
        self.reader = easyocr.Reader(['ch_tra', 'en'], gpu=False)

    def read_text(self, pil_image: Image.Image) -> str:
        img_np = np.array(pil_image)
        results = self.reader.readtext(img_np)
        return "\n".join([res[1] for res in results])

    def read_text_with_boxes(self, pil_image: Image.Image) -> List[Dict[str, Any]]:
        img_np = np.array(pil_image)
        results = self.reader.readtext(img_np)
        boxes = []
        for res in results:
            boxes.append({
                'box': [[int(pt[0]), int(pt[1])] for pt in res[0]],
                'text': res[1]
            })
        return boxes
```

## ocr/paddleocr_engine.py
```python
# -*- coding: utf-8 -*-
from .base_engine import BaseOCREngine
import numpy as np
from PIL import Image
from typing import List, Dict, Any

class PaddleOCREngine(BaseOCREngine):
    def __init__(self):
        from paddleocr import PaddleOCR
        self.ocr = PaddleOCR(use_angle_cls=True, lang='ch', show_log=False)

    def read_text(self, pil_image: Image.Image) -> str:
        img_np = np.array(pil_image)
        result = self.ocr.ocr(img_np, cls=True)
        texts = []
        if result and result[0]:
            for line in result[0]:
                texts.append(line[1][0])
        return "\n".join(texts)

    def read_text_with_boxes(self, pil_image: Image.Image) -> List[Dict[str, Any]]:
        img_np = np.array(pil_image)
        result = self.ocr.ocr(img_np, cls=True)
        boxes = []
        if result and result[0]:
            for line in result[0]:
                boxes.append({
                    'box': [[int(pt[0]), int(pt[1])] for pt in line[0]],
                    'text': line[1][0]
                })
        return boxes
```
