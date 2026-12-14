from fastapi import FastAPI, File, UploadFile, Form
from fastapi.responses import HTMLResponse, JSONResponse
import uvicorn
import re
from datetime import datetime
from openpyxl import load_workbook
from pathlib import Path
import os
import socket
from rapidocr import RapidOCR

app = FastAPI(title="Receipt OCR Hybrid")

# ========== 設定 ==========
EXCEL_FILE = Path("Tina Expenses Claims 202609 ex.xlsx")
SHEET_NAME = "SUMMARY 202604-202703"
# ==========================

print("正在初始化 RapidOCR...")
ocr_engine = RapidOCR()
print("OCR 就緒")

def get_local_ip():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except:
        return "127.0.0.1"

def extract_amount(text: str) -> float:
    patterns = [
        r'[￥¥$]\s*([\d,]+\.?\d*)',
        r'合计[:：]?\s*([\d,]+\.?\d*)',
        r'總[計額额][:：]?\s*([\d,]+\.?\d*)',
        r'总[计額额][:：]?\s*([\d,]+\.?\d*)',
        r'金額[:：]?\s*([\d,]+\.?\d*)',
        r'金额[:：]?\s*([\d,]+\.?\d*)',
        r'([\d,]+\.\d{2})',
        r'([\d,]+\.\d{1})'
    ]
    amounts = []
    for pattern in patterns:
        matches = re.findall(pattern, text)
        for m in matches:
            try:
                num = float(m.replace(",", ""))
                if 0.01 < num < 1000000:
                    amounts.append(num)
            except:
                pass
    return max(amounts) if amounts else 0.0

def extract_date(text: str) -> str:
    patterns = [
        r'(\d{4}[-/年]\d{1,2}[-/月]\d{1,2})',
        r'(\d{1,2}[-/]\d{1,2}[-/]\d{4})',
        r'(\d{4}\d{2}\d{2})'
    ]
    for pattern in patterns:
        match = re.search(pattern, text)
        if match:
            date_str = match.group(1)
            date_str = date_str.replace("年", "-").replace("月", "-").replace("日", "")
            return date_str
    return datetime.now().strftime("%Y-%m-%d")

def guess_category(text: str) -> str:
    text_lower = text.lower()

    # 優先：餐飲相關（即使有八達通也算餐飲）
    meal_keywords = [
        "餐", "飯", "餐廳", "饭店", "食肆", "茶餐廳", "茶餐厅", "cafe", "coffee",
        "餐廳", "food", "lunch", "dinner", "早餐", "午餐", "晚餐", "小食", "麵", "面"
    ]
    for kw in meal_keywords:
        if kw.lower() in text_lower or kw in text:
            return "Meals & Entertainment"

    # 其他單據類型
    type_mapping = {
        "汽油": "Gasoline", "油費": "Gasoline", "油费": "Gasoline", "gas": "Gasoline", "petrol": "Gasoline",
        "的士": "Taxi", "出租车": "Taxi", "taxi": "Taxi", "uber": "Taxi",
        "泊車": "Car Park", "停车": "Car Park", "parking": "Car Park", "停車場": "Car Park",
        "保險": "Car Insurance", "保险": "Car Insurance",
        "維修": "Car Maintenance", "维修": "Car Maintenance", "保養": "Car Maintenance",
        "住宿": "Accommodation", "酒店": "Accommodation", "hotel": "Accommodation",
        "管理費": "Management Fees", "管理费": "Management Fees",
        "文具": "Stationery",
        "醫療": "Medical", "医疗": "Medical", "診所": "Medical", "医院": "Medical", "clinic": "Medical",
    }
    for kw, cat in type_mapping.items():
        if kw.lower() in text_lower or kw in text:
            return cat

    # 最後才看付款方式
    if any(kw in text or kw.lower() in text_lower for kw in ["八達通", "八达通", "octopus"]):
        return "Octopus"

    return "未分類"

def find_next_row(ws):
    for row in range(3, ws.max_row + 2):
        if ws.cell(row, 1).value is None or str(ws.cell(row, 1).value).strip() == "":
            return row
    return ws.max_row + 1

def append_to_excel(amount, date_str, category):
    if not EXCEL_FILE.exists():
        raise FileNotFoundError(f"找不到 Excel 檔案：{EXCEL_FILE}")

    wb = load_workbook(EXCEL_FILE)
    if SHEET_NAME not in wb.sheetnames:
        raise ValueError(f"找不到工作表：{SHEET_NAME}")

    ws = wb[SHEET_NAME]
    next_row = find_next_row(ws)

    ws.cell(next_row, 1, amount)

    try:
        if isinstance(date_str, str):
            for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y", "%d-%m-%Y"):
                try:
                    dt = datetime.strptime(date_str, fmt).date()
                    break
                except:
                    dt = None
            if dt is None:
                dt = datetime.now().date()
        else:
            dt = date_str
        cell = ws.cell(next_row, 2, dt)
        cell.number_format = "YYYY-MM-DD"
    except:
        ws.cell(next_row, 2, date_str)

    month_cell = ws.cell(next_row, 3)
    if month_cell.value is None or not str(month_cell.value).startswith("="):
        month_cell.value = f"=MONTH(B{next_row})"

    ws.cell(next_row, 4, category)
    wb.save(EXCEL_FILE)
    return next_row

@app.get("/", response_class=HTMLResponse)
async def index():
    html_path = Path(__file__).parent / "index.html"
    if html_path.exists():
        return html_path.read_text(encoding="utf-8")
    return "<h1>index.html not found</h1>"

@app.post("/upload")
async def upload(file: UploadFile = File(...), multiply: str = Form("0")):
    try:
        contents = await file.read()
        temp_path = "temp_receipt.jpg"
        with open(temp_path, "wb") as f:
            f.write(contents)

        result = ocr_engine(temp_path)
        raw_text = "\n".join(result.txts) if result and result.txts else ""

        if os.path.exists(temp_path):
            os.remove(temp_path)

        if not raw_text.strip():
            return JSONResponse({
                "success": False,
                "message": "辨識失敗：無法讀取文字，請重新拍照（光線充足、文字清晰）"
            })

        amount = extract_amount(raw_text)
        if amount <= 0:
            return JSONResponse({
                "success": False,
                "message": "辨識失敗：找不到有效金額，請重新拍照"
            })

        do_multiply = multiply == "1"
        final_amount = round(amount * 1.18, 2) if do_multiply else round(amount, 2)
        date_str = extract_date(raw_text)
        category = guess_category(raw_text)

        append_to_excel(final_amount, date_str, category)

        status = "unclassified" if category == "未分類" else "success"
        msg = "已寫入 Excel" if status == "success" else "已寫入 Excel（分類為「未分類」，請稍後檢查）"

        return JSONResponse({
            "success": True,
            "status": status,
            "message": msg,
            "amount": final_amount,
            "date": date_str,
            "category": category,
            "multiplied": do_multiply
        })

    except Exception as e:
        return JSONResponse({
            "success": False,
            "message": f"處理錯誤：{str(e)}"
        })

if __name__ == "__main__":
    ip = get_local_ip()
    print("\n" + "="*50)
    print("服務已啟動！（混合模式 - 快速）")
    print(f"電腦本機： http://127.0.0.1:8000")
    print(f"手機請開： http://{ip}:8000")
    print("="*50 + "\n")
    uvicorn.run(app, host="0.0.0.0", port=8000)
