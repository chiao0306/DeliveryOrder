import os
import json
import base64
import re
import time
import requests
import io
import openpyxl
from dotenv import load_dotenv
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import JSONResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from fastapi.responses import RedirectResponse
from pydantic import BaseModel
from typing import Dict, Any, List, Literal, Tuple

class GeminiAPIError(Exception):
    """封裝 Gemini API 與辨識流程的結構化錯誤資訊"""

    def __init__(
        self,
        status_code: int,
        code: str,
        title: str,
        reason: str,
        suggestions: List[str],
        raw_detail: str = "",
    ):
        super().__init__(title)
        self.status_code = status_code
        self.code = code
        self.title = title
        self.reason = reason
        self.suggestions = suggestions
        self.raw_detail = raw_detail

    def to_response(self) -> JSONResponse:
        return JSONResponse(
            status_code=self.status_code,
            content={
                "detail": self.title,
                "error": {
                    "status_code": self.status_code,
                    "code": self.code,
                    "title": self.title,
                    "reason": self.reason,
                    "suggestions": self.suggestions,
                    "raw_detail": self.raw_detail,
                },
            },
        )


# ==========================================
# 模組 1：影像辨識模組（支援多圖/跨頁）
# ==========================================
class ReportOCRRecognizer:
    """處理圖檔與 Gemini API 溝通的 OCR 辨識模組，支援多頁/多張圖片合併分析"""

    PROMPT = """
你是工廠軋輥維修報表的資料擷取助手。請依照上傳順序分析「軋輥組裝報表」圖片，可能包含多頁連續報表。

擷取規則：
1. 只讀取印刷表格資料列。報表可能旋轉，請先辨認欄位方向。忽略手寫備註、勾選、簽名、日期、頁首手寫編號、箭頭修改、圈選，以及「車修數量、再生數量、拆裝數量、驅動拆裝」等統計列。
2. 每筆實際輥輪資料列輸出一個 record，依圖片頁面及表格由上到下的順序排列。不可將一列拆開、合併、重排，或把某欄數值配到其他列。
3. 輥輪型號只能取自印刷的「輥輪型號：」標記，不可從編號、日期、尺寸或常見型號推測。型號標記印在該組資料列下方，代表它上方、自前一個型號標記（或表頭）之後的所有資料列。若某頁底部的資料列下方尚未出現型號標記，表示該組延續至下一頁，請將這些資料列與下一頁頂部的資料列一併歸屬於下一個出現的「輥輪型號：」標記（不要套用前一個已結束的型號）。型號標記及「輥輪總計」列都不是資料列。
4. 每筆 record 的 operations 必須逐欄抄錄以下所有欄位，不可分類整理或省略空格：
   - 粗車：Roll 粗車尺寸，非軸位
   - 再生：Roll 再生尺寸
   - 精車：Roll 精車尺寸
   - 軸位粗車：軸位粗車尺寸
   - 軸位再生：軸位再生尺寸
   - 軸位精車：軸位精車尺寸
   - 圓度：表格最右側「圓度」
   - 軸位數量：表格「軸位數量」
5. 數值（含小數）以字串原樣輸出，保留前導零及小數位。X 輸出為 "X"，空白輸出為空字串 ""。不要把 X 或空白改成數字，也不要用相鄰格的值填補。
6. 重複編號也要各自輸出一筆，不要自行加流水號；由程式處理重複鍵。
7. 型號或編號模糊時，輸出最接近的可讀文字，不可憑空建立型號或編號。

只輸出符合以下結構的 JSON，不要加 markdown：
{"records":[{"model":"輥輪型號","id":"輥輪編號","operations":{"粗車":"數值或X或空字串","再生":"數值或X或空字串","精車":"數值或X或空字串","軸位粗車":"數值或X或空字串","軸位再生":"數值或X或空字串","軸位精車":"數值或X或空字串","圓度":"數值或X或空字串","軸位數量":"數值或X或空字串"}}]}
    """.strip()

    THINKING_LEVELS = {"low", "medium", "high"}
    MEDIA_RESOLUTION = "MEDIA_RESOLUTION_HIGH"

    def __init__(self, api_key: str, model: str, thinking_level: str = "medium"):
        if not api_key:
            raise GeminiAPIError(
                status_code=500,
                code="MISSING_API_KEY",
                title="尚未設定 GEMINI_API_KEY",
                reason="伺服器環境變數或 .env 檔案中未設定 GEMINI_API_KEY，因此無法呼叫 Gemini API。",
                suggestions=[
                    "請在專案根目錄的 .env 檔案或部署環境變數中設定 GEMINI_API_KEY。",
                    "設定完成後重新啟動伺服器再試。",
                ],
            )
        if thinking_level not in self.THINKING_LEVELS:
            raise GeminiAPIError(
                status_code=400,
                code="INVALID_THINKING_LEVEL",
                title="Thinking level 參數不正確",
                reason="指定的 thinking level 不在允許範圍內（僅支援 low、medium、high）。",
                suggestions=["請重新選擇下拉選單中的 Thinking level 後再試。"],
            )
        self.api_key = api_key
        self.model = model
        self.thinking_level = thinking_level
        self.api_url = f"https://generativelanguage.googleapis.com/v1beta/models/{self.model}:generateContent"

    def _get_mime_type(self, filename: str) -> str:
        fname = filename.lower()
        if fname.endswith(".pdf"):
            return "application/pdf"
        elif fname.endswith(".png"):
            return "image/png"
        return "image/jpeg"

    def _encode_image(self, file_content: bytes) -> str:
        return base64.b64encode(file_content).decode("utf-8")

    def _build_payload(self, files: List[Tuple[bytes, str]]) -> dict:
        parts = []
        for content, filename in files:
            mime_type = self._get_mime_type(filename)
            b64_data = self._encode_image(content)
            parts.append({"inline_data": {"mime_type": mime_type, "data": b64_data}})

        parts.append({"text": self.PROMPT})

        return {
            "contents": [
                {
                    "parts": parts
                }
            ],
            "generationConfig": {
                "responseMimeType": "application/json",
                "mediaResolution": self.MEDIA_RESOLUTION,
                "thinkingConfig": {"thinkingLevel": self.thinking_level},
            },
        }

    def _extract_api_error_message(self, resp: requests.Response) -> str:
        try:
            body = resp.json()
            err = body.get("error", {})
            if isinstance(err, dict):
                status_text = err.get("status", "")
                msg = err.get("message", "")
                if status_text and msg:
                    return f"{status_text}: {msg}"
                if msg:
                    return msg
        except ValueError:
            pass
        return resp.reason or f"HTTP {resp.status_code}"

    def _build_http_error(self, resp: requests.Response) -> "GeminiAPIError":
        status_code = resp.status_code
        raw_detail = self._extract_api_error_message(resp)

        if status_code == 503:
            return GeminiAPIError(
                status_code=503,
                code="SERVICE_UNAVAILABLE",
                title="模型伺服器暫時過載（503）",
                reason=(
                    f"目前選用的 {self.model} 在 Google 伺服器端流量過高或暫時過載。"
                    "Free Tier 請求在尖峰時段較容易被延遲或直接拒絕。"
                ),
                suggestions=[
                    "稍候 10～30 秒後再重新送出一次。",
                    "切換為較輕量、負載較低的 Gemini 3.5 Flash-Lite 或 Gemini 3.6 Flash。",
                    "將 Thinking level 調低為「低」，縮短模型運算時間以降低逾時與 503 機率。",
                ],
                raw_detail=raw_detail,
            )

        if status_code == 429:
            return GeminiAPIError(
                status_code=429,
                code="RESOURCE_EXHAUSTED",
                title="已達免費額度或速率限制（429）",
                reason=(
                    "短時間內送出過多請求（RPM）、每分鐘輸入／思考 Token 過高（TPM，例如一次上傳多張高解析度圖片），"
                    "或已達到本日 Free Tier 請求上限（RPD，每日於太平洋時間午夜重置）。"
                ),
                suggestions=[
                    "等待約 1 分鐘後再試，或減少單次上傳的頁數。",
                    "切換成其他模型（不同模型的免費額度是分開計算的，可優先改用 Gemini 3.5 Flash-Lite）。",
                    "將 Thinking level 調低為「低」，大幅減少思考過程消耗的 Token。",
                    "可至 Google AI Studio 的 Rate Limits 儀表板查看目前剩餘額度。",
                ],
                raw_detail=raw_detail,
            )

        if status_code == 400:
            return GeminiAPIError(
                status_code=400,
                code="INVALID_ARGUMENT",
                title="請求參數或檔案格式錯誤（400）",
                reason="上傳的圖片／PDF 可能損毀、受密碼保護、檔案過大，或所選模型不支援目前的 API 參數設定。",
                suggestions=[
                    "確認檔案為可正常開啟的 JPG、PNG 或未加密 PDF。",
                    "若一次上傳多張高解析度圖片，請減少頁數或縮小圖片尺寸後再試。",
                    "確認所選模型與 Thinking level 組合是否正常。",
                ],
                raw_detail=raw_detail,
            )

        if status_code in (401, 403):
            return GeminiAPIError(
                status_code=status_code,
                code="AUTH_ERROR",
                title=f"API Key 驗證失敗或權限不足（{status_code}）",
                reason="GEMINI_API_KEY 可能填寫錯誤、已遭撤銷／過期，或目前專案／地區沒有權限存取此模型。",
                suggestions=[
                    "檢查 .env 或伺服器環境變數中的 GEMINI_API_KEY 是否正確無誤。",
                    "前往 Google AI Studio 確認該 API Key 仍為啟用狀態且未受地區限制。",
                ],
                raw_detail=raw_detail,
            )

        if status_code == 404:
            return GeminiAPIError(
                status_code=404,
                code="MODEL_NOT_FOUND",
                title="找不到指定的模型（404）",
                reason=f"模型 {self.model} 可能已停用、下架，或目前 API 版本尚未開放存取。",
                suggestions=[
                    "請從下拉選單切換其他模型後再試。",
                    "確認 Google AI Studio 官方文件最新的可用模型 ID。",
                ],
                raw_detail=raw_detail,
            )

        if status_code in (500, 502, 504):
            return GeminiAPIError(
                status_code=status_code,
                code="UPSTREAM_SERVER_ERROR",
                title=f"Gemini 伺服器暫時異常或處理逾時（{status_code}）",
                reason="Google 伺服器端發生暫時性內部錯誤，或因為多頁圖片加上高 Thinking level 導致處理時間過長而逾時。",
                suggestions=[
                    "將 Thinking level 調低為「低」，加快辨識速度。",
                    "將多頁報表拆成較少頁數分批辨識，或改用 Gemini 3.5 Flash-Lite。",
                    "稍候幾秒後再重試。",
                ],
                raw_detail=raw_detail,
            )

        return GeminiAPIError(
            status_code=status_code,
            code="API_ERROR",
            title=f"Gemini API 回傳錯誤（{status_code}）",
            reason="呼叫 Gemini API 時發生未預期的錯誤回應。",
            suggestions=[
                "請先稍候再試，或切換其他模型與較低的 Thinking level。",
                "若持續發生，請展開下方技術細節作為排查依據。",
            ],
            raw_detail=raw_detail,
        )

    REQUEST_TIMEOUT_SECONDS = 75
    RETRY_BACKOFF_SECONDS = (2, 4)

    def analyze(self, files: List[Tuple[bytes, str]]) -> str:
        payload = self._build_payload(files)
        headers = {
            "Content-Type": "application/json",
            "x-goog-api-key": self.api_key,
        }

        resp = None
        max_attempts = len(self.RETRY_BACKOFF_SECONDS) + 1
        for attempt in range(max_attempts):
            try:
                resp = requests.post(
                    self.api_url,
                    headers=headers,
                    json=payload,
                    timeout=self.REQUEST_TIMEOUT_SECONDS,
                )
            except requests.exceptions.Timeout:
                raise GeminiAPIError(
                    status_code=504,
                    code="TIMEOUT",
                    title="辨識等待逾時（Timeout）",
                    reason=(
                        f"等待 Gemini API 回應超過 {self.REQUEST_TIMEOUT_SECONDS} 秒。"
                        "通常是圖片頁數過多、解析度過高，或 Thinking level 設得太高導致運算過久。"
                    ),
                    suggestions=[
                        "將 Thinking level 調低為「低」，可大幅縮短回應時間。",
                        "改用速度最快的 Gemini 3.5 Flash-Lite，或將多頁報表分批上傳。",
                    ],
                    raw_detail=f"Request timed out after {self.REQUEST_TIMEOUT_SECONDS} seconds.",
                )
            except requests.exceptions.RequestException as e:
                raise GeminiAPIError(
                    status_code=502,
                    code="CONNECTION_ERROR",
                    title="無法連線至 Gemini API",
                    reason="伺服器與 Google Gemini API 之間的網路連線中斷或無法建立連線。",
                    suggestions=[
                        "確認執行伺服器的網路連線是否正常。",
                        "稍候幾秒後重新嘗試。",
                    ],
                    raw_detail=type(e).__name__,
                )

            if resp.status_code == 503 and attempt < len(self.RETRY_BACKOFF_SECONDS):
                time.sleep(self.RETRY_BACKOFF_SECONDS[attempt])
                continue
            break

        if not resp.ok:
            raise self._build_http_error(resp)

        data = resp.json()
        candidates = data.get("candidates") or []
        if not candidates:
            block_reason = data.get("promptFeedback", {}).get("blockReason", "")
            raise GeminiAPIError(
                status_code=502,
                code="EMPTY_RESPONSE",
                title="Gemini 未回傳任何辨識內容",
                reason="模型成功回應但未產生任何文字結果，可能是圖片內容無法判讀或觸發安全過濾。",
                suggestions=[
                    "確認上傳的圖片清晰且為正常的報表內容。",
                    "嘗試切換其他模型後重新辨識。",
                ],
                raw_detail=f"blockReason={block_reason}" if block_reason else "No candidates returned.",
            )

        parts = candidates[0].get("content", {}).get("parts") or []
        text_parts = [
            part.get("text", "")
            for part in parts
            if isinstance(part, dict) and not part.get("thought") and part.get("text")
        ]
        raw_text = "".join(text_parts).strip()
        if not raw_text:
            finish_reason = candidates[0].get("finishReason", "")
            raise GeminiAPIError(
                status_code=502,
                code="EMPTY_TEXT",
                title="Gemini 回傳內容為空",
                reason="模型未輸出可解析的文字內容，可能是輸出被截斷或思考過程耗盡上限。",
                suggestions=[
                    "將 Thinking level 調低為「低」或「中」後重試。",
                    "若頁數較多，請拆成較少頁數分批辨識。",
                ],
                raw_detail=f"finishReason={finish_reason}" if finish_reason else "Empty text in response parts.",
            )
        return raw_text

# ==========================================
# 模組 2：資料清洗與轉換模組
# ==========================================
class ReportDataProcessor:
    """負責將 OCR 字串清洗並轉置為標準 JSON 結構"""

    def __init__(self):
        self.standard_cats = ["粗車", "再生", "精車", "軸位粗車", "軸位再生", "軸位精車", "圓度", "軸位數量"]

    def process(self, raw_text: str) -> dict:
        clean_text = self._strip_markdown(raw_text)
        parsed_data = json.loads(clean_text)
        if not isinstance(parsed_data, dict):
            raise ValueError("Gemini 回傳的 JSON 根節點必須是物件。")
        if "records" in parsed_data:
            return self._normalize_records(parsed_data["records"])
        return self._normalize(parsed_data)

    def _strip_markdown(self, text: str) -> str:
        if text.startswith("```"):
            text = text.split("```")[1]
            if text.startswith("json"):
                text = text[4:]
        return text.strip()

    def _normalize(self, parsed_data: dict) -> dict:
        if any(cat in parsed_data for cat in self.standard_cats):
            return parsed_data
            
        raw_data = parsed_data
        if "軋輥維修報表" in parsed_data:
            raw_data = parsed_data["軋輥維修報表"]
        elif len(parsed_data) == 1:
            first_key = list(parsed_data.keys())[0]
            raw_data = parsed_data[first_key]

        normalized = {cat: {} for cat in self.standard_cats}
        
        if isinstance(raw_data, dict):
            for model, rollers in raw_data.items():
                if not isinstance(rollers, dict): 
                    continue
                for r_id, operations in rollers.items():
                    if not isinstance(operations, dict): 
                        continue
                    for op_name, value in operations.items():
                        if op_name in normalized:
                            if model not in normalized[op_name]:
                                normalized[op_name][model] = {}
                            normalized[op_name][model][r_id] = str(value)
                        
        return normalized

    def _normalize_records(self, records: Any) -> dict:
        if not isinstance(records, list):
            raise ValueError("Gemini 回傳的 records 必須是陣列。")
        if not records:
            raise ValueError("Gemini 未擷取到任何輥輪資料列。")

        validated_records = []
        duplicate_totals = {}
        for index, record in enumerate(records, start=1):
            if not isinstance(record, dict):
                raise ValueError(f"第 {index} 筆 record 必須是物件。")

            model = record.get("model")
            roller_id = record.get("id")
            operations = record.get("operations")
            if not isinstance(model, str) or not model.strip():
                raise ValueError(f"第 {index} 筆 record 缺少有效型號。")
            if not isinstance(roller_id, str) or not roller_id.strip():
                raise ValueError(f"第 {index} 筆 record 缺少有效編號。")
            if not isinstance(operations, dict):
                raise ValueError(f"第 {index} 筆 record 的 operations 必須是物件。")
            missing_categories = set(self.standard_cats) - operations.keys()
            if missing_categories:
                missing = "、".join(sorted(missing_categories))
                raise ValueError(f"第 {index} 筆 record 缺少欄位：{missing}。")

            model = model.strip()
            roller_id = roller_id.strip()
            duplicate_key = (model, roller_id)
            duplicate_totals[duplicate_key] = duplicate_totals.get(duplicate_key, 0) + 1
            validated_records.append((model, roller_id, operations))

        normalized = {cat: {} for cat in self.standard_cats}
        duplicate_occurrences = {}
        for model, roller_id, operations in validated_records:
            duplicate_key = (model, roller_id)
            if duplicate_totals[duplicate_key] > 1:
                duplicate_occurrences[duplicate_key] = (
                    duplicate_occurrences.get(duplicate_key, 0) + 1
                )
                normalized_id = f"{roller_id}_{duplicate_occurrences[duplicate_key]}"
            else:
                normalized_id = roller_id

            for category in self.standard_cats:
                value = operations.get(category, "")
                if value is None:
                    value = ""
                if type(value) not in (str, int, float):
                    raise ValueError(
                        f"編號 {roller_id} 的「{category}」欄位必須是字串或數值。"
                    )
                value = str(value).strip()
                if not value or value.upper() == "X":
                    continue
                normalized[category].setdefault(model, {})[normalized_id] = value

        return normalized

# ==========================================
# 模組 3：Excel 報表產出模組
# ==========================================
class ExcelReportGenerator:
    """負責將標準化 JSON 資料渲染並匯出為 Excel"""

    def __init__(self, parsed_data: dict):
        self.parsed_data = parsed_data
        self.wb = openpyxl.Workbook()
        self.ws = self.wb.active
        self.ws.title = "軋輥組裝報表"
        
        self.font_header = Font(name="標楷體", size=10, bold=True, color="FFFFFF")
        self.font_body = Font(name="標楷體", size=10)
        self.font_bold = Font(name="標楷體", size=10, bold=True)
        self.fill_header_main = PatternFill(start_color="2C3E50", end_color="2C3E50", fill_type="solid")
        self.fill_pair_1 = PatternFill(start_color="16A085", end_color="16A085", fill_type="solid")
        self.fill_pair_2 = PatternFill(start_color="1ABC9C", end_color="1ABC9C", fill_type="solid")
        self.fill_yellow = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        self.align_center = Alignment(horizontal="center", vertical="center")
        
        self.category_end_rows: List[int] = []

    def _setup_headers(self):
        for col in range(1, 31):
            cell = self.ws.cell(row=1, column=col)
            cell.font = self.font_header
            cell.alignment = self.align_center

        self.ws.cell(row=1, column=1, value="施工項目").fill = self.fill_header_main
        self.ws.cell(row=1, column=2, value="型號").fill = self.fill_header_main
        
        for i in range(7):
            col_id = 3 + i * 4
            col_val = 5 + i * 4
            current_pair_fill = self.fill_pair_1 if i % 2 == 0 else self.fill_pair_2
            
            self.ws.cell(row=1, column=col_id, value="編號")
            self.ws.merge_cells(start_row=1, start_column=col_id, end_row=1, end_column=col_id+1)
            self.ws.cell(row=1, column=col_val, value="尺寸")
            self.ws.merge_cells(start_row=1, start_column=col_val, end_row=1, end_column=col_val+1)
            
            for c in range(col_id, col_id + 2):
                self.ws.cell(row=1, column=c).fill = current_pair_fill
            for c in range(col_val, col_val + 2):
                self.ws.cell(row=1, column=c).fill = current_pair_fill

    def _write_data(self) -> int:
        # 1. 將「真圓度」調整為第一個項目
        categories_order = [
            ("真圓度", "圓度"),
            ("本體銲補", "再生"),
            ("軸頸銲補", "軸位再生"),
            ("本體未再生車修", "粗車"),
            ("軸頸未再生車修", "軸位粗車"),
            ("本體再生車修", "精車"),
            ("軸頸再生車修", "軸位精車")
        ]

        current_row = 2
        self.category_end_rows = []

        for display_cat, json_cat in categories_order:
            if json_cat not in self.parsed_data or not self.parsed_data[json_cat]:
                continue
                
            model_dict = self.parsed_data[json_cat]
            is_first_cat_row = True
            cat_start_row = current_row
            
            for model, rollers in model_dict.items():
                if not rollers:
                    continue
                    
                items = []
                is_shaft_cat = json_cat in ["軸位再生", "軸位粗車", "軸位精車"]
                qty_data = self.parsed_data.get("軸位數量", {}).get(model, {})
                
                for r_id, r_val in rollers.items():
                    display_id = re.sub(r"_\d+$", "", r_id)
                    if is_shaft_cat and str(qty_data.get(r_id)) == "2":
                        items.append((display_id, r_val, True))
                        items.append((display_id, r_val, True))
                    else:
                        items.append((display_id, r_val, False))
                        
                if not items:
                    continue
                
                for chunk_idx in range(0, len(items), 7):
                    chunk = items[chunk_idx:chunk_idx+7]
                    
                    cell_a = self.ws.cell(row=current_row, column=1)
                    if is_first_cat_row:
                        cell_a.value = display_cat
                        cell_a.font = self.font_bold
                        is_first_cat_row = False
                    cell_a.alignment = self.align_center
                    
                    cell_b = self.ws.cell(row=current_row, column=2)
                    if chunk_idx == 0:
                        cell_b.value = model
                        cell_b.font = self.font_bold
                    cell_b.alignment = self.align_center
                    
                    for pair_idx, (r_id, r_val, is_yellow) in enumerate(chunk):
                        col_id = 3 + pair_idx * 4
                        col_val = 5 + pair_idx * 4
                        
                        cell_id = self.ws.cell(row=current_row, column=col_id, value=r_id)
                        self.ws.merge_cells(start_row=current_row, start_column=col_id, end_row=current_row, end_column=col_id+1)
                        
                        has_decimal = '.' in str(r_val)
                        try:
                            val_num = float(r_val) if has_decimal else int(r_val)
                        except ValueError:
                            val_num = r_val
                            
                        cell_val = self.ws.cell(row=current_row, column=col_val, value=val_num)
                        self.ws.merge_cells(start_row=current_row, start_column=col_val, end_row=current_row, end_column=col_val+1)
                        
                        cell_id.font = self.font_body
                        cell_id.alignment = self.align_center
                        cell_val.font = self.font_body
                        cell_val.alignment = self.align_center
                        
                        if isinstance(val_num, (int, float)) and has_decimal:
                            cell_val.number_format = '0.00'
                        elif isinstance(val_num, int):
                            cell_val.number_format = '0'
                            
                        if is_yellow:
                            for c in range(col_id, col_id + 2):
                                self.ws.cell(row=current_row, column=c).fill = self.fill_yellow
                            for c in range(col_val, col_val + 2):
                                self.ws.cell(row=current_row, column=c).fill = self.fill_yellow
                    
                    for empty_idx in range(len(chunk), 7):
                        empty_col_id = 3 + empty_idx * 4
                        empty_col_val = 5 + empty_idx * 4
                        self.ws.merge_cells(start_row=current_row, start_column=empty_col_id, end_row=current_row, end_column=empty_col_id+1)
                        self.ws.merge_cells(start_row=current_row, start_column=empty_col_val, end_row=current_row, end_column=empty_col_val+1)

                    current_row += 1

            # 記錄該施工項目的結束列位置（用於繪製底部隔線）
            if current_row > cat_start_row:
                self.category_end_rows.append(current_row - 1)

        return current_row - 1

    def _apply_borders(self, max_row: int):
        """為整個表格區域添加最外框線，並在各施工項目間添加分隔線"""
        thin_border = Side(style='thin', color='000000')

        for r in range(1, max_row + 1):
            for c in range(1, 31):
                cell = self.ws.cell(row=r, column=c)

                # 判定最外框線（上、下、左、右邊緣）
                top = thin_border if r == 1 else None
                bottom = thin_border if r == max_row else None
                left = thin_border if c == 1 else None
                right = thin_border if c == 30 else None

                # 施工項目分隔線與表頭底線
                if r == 1:
                    bottom = thin_border
                elif r in self.category_end_rows and r != max_row:
                    bottom = thin_border

                cell.border = Border(top=top, bottom=bottom, left=left, right=right)

    def _auto_fit_columns(self):
        for col in self.ws.columns:
            max_width = 0
            for cell in col:
                if cell.value:
                    text = str(cell.value)
                    cell_width = sum(2.2 if ord(c) > 255 else 1.1 for c in text)
                    if cell_width > max_width:
                        max_width = cell_width
            
            col_idx = col[0].column
            padding = 0.5 if col_idx == 1 else 3
            
            if col_idx >= 3:
                final_width = (max_width + padding) / 2
            else:
                final_width = max_width + padding
                
            self.ws.column_dimensions[get_column_letter(col_idx)].width = max(final_width, 5)

    def export(self) -> io.BytesIO:
        self._setup_headers()
        max_row = self._write_data()
        self._apply_borders(max_row)
        self._auto_fit_columns()
        
        output = io.BytesIO()
        self.wb.save(output)
        output.seek(0)
        return output

# ==========================================
# FastAPI 伺服器與路由
# ==========================================
app = FastAPI(title="Gemini OCR API")

app.mount("/static", StaticFiles(directory="static"), name="static")

@app.get("/")
async def root():
    return RedirectResponse(url="/static/index.html")

@app.get("/api/config")
async def get_config():
    return {"media_resolution": ReportOCRRecognizer.MEDIA_RESOLUTION}

load_dotenv(os.path.join(os.path.dirname(__file__), ".env"))
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "")

@app.post("/api/ocr")
async def analyze_ocr(
    files: List[UploadFile] = File(...),
    model: str = Form(...),
    thinking_level: Literal["low", "medium", "high"] = Form("medium"),
):
    """支援單張或多張報表圖片同時辨識"""
    if not GEMINI_API_KEY:
        return GeminiAPIError(
            status_code=500,
            code="MISSING_API_KEY",
            title="尚未設定 GEMINI_API_KEY",
            reason="伺服器環境變數或 .env 檔案中未設定 GEMINI_API_KEY，因此無法呼叫 Gemini API。",
            suggestions=[
                "請在專案根目錄的 .env 檔案或部署環境變數中設定 GEMINI_API_KEY。",
                "設定完成後重新啟動伺服器再試。",
            ],
        ).to_response()

    if not files:
        return GeminiAPIError(
            status_code=400,
            code="NO_FILES",
            title="尚未上傳報表檔案",
            reason="請求中未包含任何圖片或 PDF 檔案。",
            suggestions=["請至少選擇、拖曳或貼上一張報表圖片後再開始辨識。"],
        ).to_response()

    file_tuples = []
    for file in files:
        content = await file.read()
        file_tuples.append((content, file.filename))
    
    try:
        recognizer = ReportOCRRecognizer(
            api_key=GEMINI_API_KEY,
            model=model,
            thinking_level=thinking_level,
        )
        raw_text = recognizer.analyze(file_tuples)
        
        processor = ReportDataProcessor()
        normalized_data = processor.process(raw_text)

        return JSONResponse(content=normalized_data)

    except GeminiAPIError as e:
        return e.to_response()
    except json.JSONDecodeError as e:
        return GeminiAPIError(
            status_code=502,
            code="JSON_PARSE_ERROR",
            title="辨識結果 JSON 解析失敗",
            reason="Gemini 回傳的文字內容不是合法的 JSON 格式（可能夾雜說明文字或輸出中途被截斷）。",
            suggestions=[
                "確認報表圖片清晰且包含完整表格，再重新辨識一次。",
                "若頁數較多，請拆成較少頁數分批上傳，避免輸出長度被截斷。",
                "可切換為 Gemini 3.8 Flash 或 Gemini 4 Hydrogen 提高結構化輸出穩定度。",
            ],
            raw_detail=str(e),
        ).to_response()
    except ValueError as e:
        return GeminiAPIError(
            status_code=422,
            code="INVALID_OCR_DATA",
            title="辨識結果缺少必要欄位或格式不符",
            reason=f"模型有回傳 JSON，但內容未完全符合報表欄位規範：{str(e)}",
            suggestions=[
                "確認上傳的圖片為完整的「軋輥組裝報表」，且型號、編號與欄位清晰可辨識。",
                "若圖片模糊或旋轉角度不佳，建議重新拍攝／截圖後再試。",
                "可嘗試提高 Thinking level 或切換至較高精度的模型重試。",
            ],
            raw_detail=str(e),
        ).to_response()
    except Exception as e:
        return GeminiAPIError(
            status_code=500,
            code="UNEXPECTED_ERROR",
            title="辨識過程發生未預期錯誤",
            reason="伺服器處理辨識請求時發生未預期的內部異常。",
            suggestions=[
                "請先稍候並重新嘗試一次。",
                "若問題持續發生，請查看下方技術細節或伺服器日誌。",
            ],
            raw_detail=f"{type(e).__name__}: {str(e)}",
        ).to_response()

@app.post("/api/export-excel")
async def export_excel(data: Dict[str, Any]):
    try:
        generator = ExcelReportGenerator(data)
        excel_file = generator.export()
        
        headers = {
            'Content-Disposition': 'attachment; filename="report.xlsx"',
            'Access-Control-Expose-Headers': 'Content-Disposition'
        }
        return StreamingResponse(
            excel_file, 
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", 
            headers=headers
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

if __name__ == "__main__":
    import uvicorn
    port = int(os.environ.get("PORT", 8080))
    uvicorn.run(app, host="0.0.0.0", port=port)