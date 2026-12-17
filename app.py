from flask import Flask, render_template, request, redirect, url_for, send_from_directory, flash
from paddleocr import PaddleOCR
from openpyxl import load_workbook, Workbook
import os
import re
from datetime import datetime
from pathlib import Path
from PIL import Image, ImageEnhance, ImageFilter
import sqlite3
import secrets

# =========================
# APP 與雲端儲存路徑設定
# =========================
app = Flask(__name__)
# 部署時請在主機設定 SECRET_KEY 環境變數；本機未設定時使用隨機值。
app.secret_key = os.environ.get("SECRET_KEY") or secrets.token_hex(32)
app.config["MAX_CONTENT_LENGTH"] = 12 * 1024 * 1024  # 單張圖片上限 12 MB

BASE_DIR = Path(__file__).resolve().parent
# 雲端若有掛載永久磁碟，可將 OCR_DATA_DIR 設為掛載路徑。
DATA_DIR = Path(os.environ.get("OCR_DATA_DIR", str(BASE_DIR))).expanduser().resolve()
DATA_DIR.mkdir(parents=True, exist_ok=True)

DATABASE = str(DATA_DIR / "inventory.db")
EXCEL_FILE = str(DATA_DIR / "inventory.xlsx")
UPLOAD_FOLDER = str(DATA_DIR / "uploads")
Path(UPLOAD_FOLDER).mkdir(parents=True, exist_ok=True)

# 暫存尚未確認的 OCR 結果；部署啟動命令請維持單一 worker。
pending_scans = {}
processing_scans = set()


def get_db_connection():
    conn = sqlite3.connect(DATABASE, timeout=30)
    conn.row_factory = sqlite3.Row
    return conn


def initialize_database():
    """首次啟動時建立空白資料表；既有資料庫不會被覆蓋。"""
    conn = get_db_connection()
    try:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                product_name TEXT,
                category TEXT,
                subcategory TEXT,
                quantity REAL,
                unit TEXT,
                expiry_date TEXT,
                image_filename TEXT,
                image_path TEXT,
                ocr_text TEXT,
                ocr_confidence REAL,
                scan_time TEXT,
                scan_token TEXT,
                updated_time TEXT
            )
            """
        )
        conn.execute(
            "CREATE INDEX IF NOT EXISTS idx_items_scan_time ON items(scan_time)"
        )
        conn.commit()
    finally:
        conn.close()
    print("SQLite 資料庫初始化完成：", DATABASE)


def initialize_excel():
    """若 Excel 不存在，建立符合系統欄位需求的空白範本。"""
    if os.path.exists(EXCEL_FILE):
        return
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "掃描紀錄"
    worksheet.append([
        "掃描時間", "商品名稱", "數量", "單位",
        "保存期限", "圖片檔名", "資料庫ID"
    ])
    workbook.save(EXCEL_FILE)
    workbook.close()
    print("已建立空白 Excel 範本：", EXCEL_FILE)


initialize_database()
initialize_excel()


# =========================
# 初始化 PaddleOCR（使用 Tiny 輕量模型）
# =========================
print("正在載入 PaddleOCR Tiny 模型...")

ocr = PaddleOCR(
    text_detection_model_name="PP-OCRv6_tiny_det",
    text_recognition_model_name="PP-OCRv6_tiny_rec",
    enable_mkldnn=False,
    use_doc_orientation_classify=False,
    use_doc_unwarping=False,
    use_textline_orientation=False
)

print("PaddleOCR Tiny 模型載入完成！")



def get_expiry_status(expiry_date):
    """根據保存期限判斷物品狀態。"""

    if not expiry_date:
        return {
            "label": "未設定期限",
            "status": "unknown",
            "days_left": None
        }

    try:
        expiry = datetime.strptime(
            expiry_date.strip(),
            "%Y-%m-%d"
        ).date()
    except (ValueError, AttributeError):
        return {
            "label": "日期格式錯誤",
            "status": "unknown",
            "days_left": None
        }

    today = datetime.now().date()
    days_left = (expiry - today).days

    if days_left < 0:
        label = "已過期"
        status = "expired"
    elif days_left <= 30:
        label = "即將到期"
        status = "expiring"
    else:
        label = "期限正常"
        status = "normal"

    return {
        "label": label,
        "status": status,
        "days_left": days_left
    }

def get_expiry_summary():
    """統計資料庫中所有物品的保存期限狀態。"""
    conn = get_db_connection()
    rows = conn.execute(
        "SELECT expiry_date FROM items"
    ).fetchall()
    conn.close()

    summary = {
        "total": len(rows),
        "expired": 0,
        "expiring": 0,
        "normal": 0,
        "unknown": 0
    }

    for row in rows:
        status = get_expiry_status(row["expiry_date"])["status"]
        summary[status] += 1

    return summary

@app.route("/health")
def health():
    return "ok", 200


# =========================
# 首頁
# =========================
@app.route("/")
def index():
    return render_template("index.html")


@app.route("/records")
def records():
    selected_date = request.args.get("date", "").strip()

    # 取得所有物品的保存期限統計
    expiry_summary = get_expiry_summary()

    conn = get_db_connection()

    if selected_date:
        items = conn.execute(
            """
            SELECT *
            FROM items
            WHERE scan_time LIKE ?
            ORDER BY scan_time DESC
            """,
            (selected_date + "%",)
        ).fetchall()

        conn.close()

        return render_template(
            "records.html",
            grouped_items={},
            selected_date=selected_date,
            selected_items=items,
            get_expiry_status=get_expiry_status,
            expiry_summary=expiry_summary
        )

    items = conn.execute(
        """
        SELECT *
        FROM items
        ORDER BY scan_time DESC
        """
    ).fetchall()

    conn.close()

    grouped_items = {}

    for item in items:
        date = item["scan_time"][:10]

        if date not in grouped_items:
            grouped_items[date] = []

        grouped_items[date].append(item)

    return render_template(
        "records.html",
        grouped_items=grouped_items,
        selected_date="",
        selected_items=[],
        get_expiry_status=get_expiry_status,
        expiry_summary=expiry_summary
    )



@app.route("/item/<int:item_id>")
def item_detail(item_id):

    conn = get_db_connection()

    item = conn.execute(
        """
        SELECT *
        FROM items
        WHERE id = ?
        """,
        (item_id,)
    ).fetchone()

    conn.close()

    if item is None:
        return "找不到這筆物品紀錄", 404

    return render_template(
        "item_detail.html",
        item=item
    )


@app.route("/item/<int:item_id>/edit", methods=["GET", "POST"])
def edit_item(item_id):
    conn = get_db_connection()

    item = conn.execute(
        "SELECT * FROM items WHERE id = ?",
        (item_id,)
    ).fetchone()

    if item is None:
        conn.close()
        return "找不到這筆物品紀錄", 404

    if request.method == "POST":
        product_name = request.form.get("product_name", "").strip()
        category = request.form.get("category", "").strip()
        subcategory = request.form.get("subcategory", "").strip()
        quantity = request.form.get("quantity", "").strip()
        unit = request.form.get("unit", "").strip()
        expiry_date = request.form.get("expiry_date", "").strip()

        # 檢查數量格式
        try:
            quantity_value = float(quantity) if quantity else None
            if quantity_value is not None and quantity_value < 0:
                raise ValueError
        except ValueError:
            conn.close()
            flash("數量必須是大於或等於 0 的數字。")
            return redirect(url_for("edit_item", item_id=item_id))

        # 檢查日期格式；空白日期是允許的
        if expiry_date:
            try:
                datetime.strptime(expiry_date, "%Y-%m-%d")
            except ValueError:
                conn.close()
                flash("保存期限格式不正確。")
                return redirect(url_for("edit_item", item_id=item_id))

        updated_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        try:
            # 先更新 SQLite
            conn.execute(
                """
                UPDATE items
                SET
                    product_name = ?,
                    category = ?,
                    subcategory = ?,
                    quantity = ?,
                    unit = ?,
                    expiry_date = ?,
                    updated_time = ?
                WHERE id = ?
                """,
                (
                    product_name,
                    category,
                    subcategory,
                    quantity_value,
                    unit,
                    expiry_date,
                    updated_time,
                    item_id
                )
            )
            conn.commit()

        except Exception:
            conn.rollback()
            conn.close()
            raise

        finally:
            # finally 會在這裡關閉連線；
            # 若前面已關閉，SQLite connection 的 close 可重複呼叫。
            try:
                conn.close()
            except Exception:
                pass

        
        # 同步更新 Excel 中具有相同資料庫 ID 的列
        import os
        from openpyxl import load_workbook

        excel_synced = False
        excel_path = os.path.abspath(EXCEL_FILE)
        wb = None

        try:
            app.logger.info(
                "開始同步 Excel：ID=%s，檔案=%s",
                item_id,
                excel_path
            )

            if not os.path.isfile(excel_path):
                raise FileNotFoundError(
                    f"找不到 Excel 檔案：{excel_path}"
                )

            wb = load_workbook(excel_path)

            sheet_name = "掃描紀錄"

            if sheet_name not in wb.sheetnames:
                raise ValueError(
                    f"找不到工作表「{sheet_name}」；"
                    f"現有工作表：{wb.sheetnames}"
                )

            ws = wb[sheet_name]

            # 確認資料庫 ID 欄位標題
            header = ws.cell(row=1, column=7).value

            if header != "資料庫ID":
                raise ValueError(
                    f"Excel 第 7 欄標題不正確：{header!r}"
                )

            # 以資料庫 ID 尋找唯一對應列，不以商品名稱比對
            matched_rows = []

            for row in range(2, ws.max_row + 1):
                excel_id = ws.cell(row=row, column=7).value

                if excel_id is not None:
                    if str(excel_id).strip() == str(item_id):
                        matched_rows.append(row)

            if len(matched_rows) == 0:
                raise ValueError(
                    f"Excel 中找不到資料庫 ID {item_id}"
                )

            if len(matched_rows) > 1:
                raise ValueError(
                    f"Excel 中有多筆資料庫 ID {item_id}，"
                    f"列號為 {matched_rows}；為避免誤改，停止同步"
                )

            row = matched_rows[0]

            # 更新對應列的商品資料
            ws.cell(row=row, column=2, value=product_name)
            ws.cell(row=row, column=3, value=quantity_value)
            ws.cell(row=row, column=4, value=unit)
            ws.cell(
                row=row,
                column=5,
                value=expiry_date if expiry_date else None
            )

            # 寫入檔案
            wb.save(excel_path)
            wb.close()
            wb = None

            # 重新開啟檔案，確認儲存後的內容
            check_wb = load_workbook(
                excel_path,
                read_only=True,
                data_only=True
            )

            try:
                check_ws = check_wb[sheet_name]

                saved_name = check_ws.cell(row=row, column=2).value
                saved_quantity = check_ws.cell(row=row, column=3).value
                saved_unit = check_ws.cell(row=row, column=4).value
                saved_expiry = check_ws.cell(row=row, column=5).value

                if (
                    saved_name != product_name
                    or saved_quantity != quantity_value
                    or saved_unit != unit
                    or (
                        str(saved_expiry or "").strip()
                        != str(expiry_date or "").strip()
                    )
                ):
                    raise ValueError(
                        f"Excel 第 {row} 列儲存後驗證不一致："
                        f"商品={saved_name!r}，"
                        f"數量={saved_quantity!r}，"
                        f"單位={saved_unit!r}，"
                        f"保存期限={saved_expiry!r}"
                    )

            finally:
                check_wb.close()

            excel_synced = True

            app.logger.info(
                "Excel 同步成功：ID=%s，列=%s，檔案=%s",
                item_id,
                row,
                excel_path
            )
            flash("物品資料與 Excel 已同步更新。")

        except Exception as exc:
            app.logger.exception(
                "Excel 同步失敗：ID=%s，檔案=%s",
                item_id,
                excel_path
            )
            flash(
                f"資料庫已更新，但 Excel 同步失敗：{exc}"
            )

        finally:
            if wb is not None:
                wb.close()

        if not excel_synced:
            app.logger.warning(
                "Excel 未同步成功：物品 ID=%s。請查看上方錯誤紀錄。",
                item_id
            )

        return render_template(
            "edit_success.html",
            item_id=item_id
        )

    conn.close()

    return render_template(
        "edit_item.html",
        item=item
    )




@app.route("/item/<int:item_id>/delete", methods=["POST"])
def delete_item(item_id):

    conn = get_db_connection()

    item = conn.execute(
        """
        SELECT image_filename
        FROM items
        WHERE id = ?
        """,
        (item_id,)
    ).fetchone()

    if item is None:
        conn.close()
        return "找不到這筆物品紀錄", 404

    image_filename = item["image_filename"]

    try:
        conn.execute(
            """
            DELETE FROM items
            WHERE id = ?
            """,
            (item_id,)
        )

        conn.commit()

    except Exception:
        conn.rollback()
        conn.close()
        raise

    conn.close()

    if image_filename:
        import os
        from werkzeug.utils import secure_filename

        safe_filename = secure_filename(image_filename)
        upload_folder = os.path.abspath(UPLOAD_FOLDER)
        image_path = os.path.abspath(
            os.path.join(upload_folder, safe_filename)
        )

        if (
            safe_filename == image_filename
            and os.path.dirname(image_path) == upload_folder
            and os.path.isfile(image_path)
        ):
            os.remove(image_path)

    flash("物品紀錄已成功刪除！", "success")
    
    return redirect(url_for("records"))


@app.route("/search")
def search():
    keyword = request.args.get("keyword", "").strip()

    conn = get_db_connection()

    if keyword:
        items = conn.execute(
            """
            SELECT *
            FROM items
            WHERE product_name LIKE ?
               OR category LIKE ?
               OR subcategory LIKE ?
            ORDER BY id DESC
            """,
            (
                f"%{keyword}%",
                f"%{keyword}%",
                f"%{keyword}%"
            )
        ).fetchall()
    else:
        items = []

    conn.close()

    return render_template(
        "search.html",
        items=items,
        keyword=keyword
    )


# =========================
# 顯示上傳的圖片
# =========================
@app.route("/uploads/<filename>")
def uploaded_file(filename):
    return send_from_directory(
        UPLOAD_FOLDER,
        filename
    )


# =========================
# 接收圖片並進行 OCR
# =========================
@app.route("/scan", methods=["POST"])
def scan():

    # 確認有沒有收到圖片
    if "image" not in request.files:
        return "沒有收到圖片"

    image = request.files["image"]

    if image.filename == "":
        return "沒有選擇圖片"

    # =========================
    # 建立唯一檔名
    # =========================
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    filename = f"scan_{timestamp}.jpg"

    filepath = os.path.join(
        UPLOAD_FOLDER,
        filename
    )

    # =========================
    # 儲存原始圖片
    # =========================
    image.save(filepath)

    print(f"圖片已儲存：{filepath}")


    # =========================
    # OCR
    # =========================
    print("開始影像前處理...")

    
    # =========================
    # 影像前處理
    # =========================

    image = Image.open(filepath).convert("RGB")

    original_width, original_height = image.size

    print(
        f"原始圖片大小："
        f"{original_width} x {original_height}"
    )

    # =========================
    # 1. 自動調整圖片大小
    # =========================

    # 將最大邊長提高至 1280
    # 保留更多商品標籤上的小字細節

    max_side = 960

    scale = min(
        1.0,
        max_side / max(original_width, original_height)
    )

    new_width = int(original_width * scale)
    new_height = int(original_height * scale)

    image = image.resize(
        (new_width, new_height),
        Image.Resampling.LANCZOS
    )

    print(
        f"前處理後圖片大小："
        f"{new_width} x {new_height}"
    )

    # =========================
    # 2. 適度提升對比度
    # =========================

    contrast_enhancer = ImageEnhance.Contrast(image)

    image = contrast_enhancer.enhance(1.2)

    # =========================
    # 3. 適度提升清晰度
    # =========================

    #sharpness_enhancer = ImageEnhance.Sharpness(image)

    #image = sharpness_enhancer.enhance(1.5)

    # =========================
    # 4. 輕微提升亮度
    # =========================

    brightness_enhancer = ImageEnhance.Brightness(image)

    image = brightness_enhancer.enhance(1.05)

    # =========================
    # 5. 儲存前處理圖片
    # =========================

    processed_filename = (
        f"processed_{filename}"
    )

    processed_filepath = os.path.join(
        UPLOAD_FOLDER,
        processed_filename
    )

    image.save(
        processed_filepath,
        quality=95
    )

    print(
        f"前處理圖片已儲存："
        f"{processed_filepath}"
    )

    # =========================
    # 使用前處理後圖片進行 OCR
    # =========================

    print("開始 OCR 辨識...")

    result = ocr.predict(
        processed_filepath
    )

    # =========================
    # 檢查 PaddleOCR 輸出欄位
    # =========================

    print("===== PaddleOCR 輸出檢查 =====")

    print("結果資料型態：", type(result))

    for i, res in enumerate(result):

        print(f"第 {i + 1} 筆辨識結果")

        print("資料型態：", type(res))

        if isinstance(res, dict):

            print("輸出欄位：", list(res.keys()))

            print("辨識文字：", res.get("rec_texts", []))

            print("信心度：", res.get("rec_scores", []))

            print("文字位置：", res.get("rec_polys", None))

            print("文字框：", res.get("rec_boxes", None))

    print("===== 輸出檢查結束 =====")
    
    # =========================
    # 取得 OCR 文字
    # =========================
    texts = []
    scores = []

    for res in result:

        if isinstance(res, dict):

            rec_texts = res.get(
                "rec_texts",
                []
            )

            rec_scores = res.get(
                "rec_scores",
                []
            )

            texts.extend(rec_texts)
            scores.extend(rec_scores)


    print("OCR 辨識結果：")
    print("文字：", texts)
    print("信心度：", scores)

    print("OCR 辨識完成！")


    # =========================
    # 自動解析 OCR 文字
    # =========================

    # =========================
    # OCR 結果自動解析
    # =========================

    product_name = ""
    quantity = ""
    unit = ""
    expiry_date = ""

    
    
    # =========================
    # 1. 解析保存期限
    # =========================

    date_pattern = (
        r"(20\d{2})\s*[./-]\s*"
        r"(\d{1,2})\s*[./-]\s*(\d{1,2})"
    )

    all_ocr_text = "\n".join(texts)

    expiry_labels = [
        "保存期限",
        "有效期限",
        "有效日期",
        "到期日"
    ]

    # 先尋找標籤與完整日期在同一段的情況
    for i, text in enumerate(texts):
        if any(label in text for label in expiry_labels):
            nearby_text = " ".join(texts[i:i + 4])

            match = re.search(date_pattern, nearby_text)

            if match:
                year, month, day = map(int, match.groups())

                try:
                    expiry_date = datetime(
                        year, month, day
                    ).strftime("%Y-%m-%d")
                except ValueError:
                    expiry_date = ""

            # 處理「保存期限2030」＋「01」＋「09」
            if not expiry_date:
                year_match = re.search(
                    r"(20\d{2})\s*$",
                    text
                )

                if year_match and i + 2 < len(texts):
                    month_text = texts[i + 1].strip()
                    day_text = texts[i + 2].strip()

                    if (
                        re.fullmatch(r"\d{1,2}", month_text)
                        and re.fullmatch(r"\d{1,2}", day_text)
                    ):
                        year = int(year_match.group(1))
                        month = int(month_text)
                        day = int(day_text)

                        try:
                            expiry_date = datetime(
                                year, month, day
                            ).strftime("%Y-%m-%d")
                        except ValueError:
                            expiry_date = ""

            if expiry_date:
                break

    # 最後再嘗試從合併文字中尋找完整日期
    if not expiry_date:
        match = re.search(
            r"(?:保存期限|有效期限|有效日期|到期日)"
            r"\s*[:：]?\s*" + date_pattern,
            all_ocr_text
        )

        if match:
            year, month, day = map(int, match.groups())

            try:
                expiry_date = datetime(
                    year, month, day
                ).strftime("%Y-%m-%d")
            except ValueError:
                expiry_date = ""

    # =========================
    # 2. 解析數量
    # =========================

    quantity_indexes = set()

    quantity_labels = ["數量", "数量"]

    # ---------------------------------
    # 先處理「數量12包」、「数量6瓶」
    # ---------------------------------

    for i, text in enumerate(texts):

        match = re.search(
            r"(?:數量|数量)\s*(\d+(?:\.\d+)?)\s*([^\d\s]+)?",
            text
        )

        if match:

            quantity = match.group(1)

            if match.group(2):
                unit = match.group(2)

            quantity_indexes.add(i)

    # ---------------------------------
    # 找到「數量 / 数量」標籤
    # 再往前後尋找數字與單位
    # ---------------------------------

    for i, text in enumerate(texts):

        if text not in quantity_labels:
            continue

        quantity_indexes.add(i)

        nearby_indexes = []

        # 往前找最多 3 個 OCR 結果
        for j in range(
            max(0, i - 3),
            i
        ):
            nearby_indexes.append(j)

        # 往後找最多 3 個 OCR 結果
        for j in range(
            i + 1,
            min(len(texts), i + 4)
        ):
            nearby_indexes.append(j)

        # -----------------------------
        # 先找數字
        # -----------------------------

        for j in nearby_indexes:

            candidate = texts[j].strip()

            # 日期不能當數量
            if re.search(
                r"\d{4}[/-]\d{1,2}[/-]\d{1,2}",
                candidate
            ):
                continue

            # 純數字，例如「6」
            number_match = re.fullmatch(
                r"(\d+(?:\.\d+)?)",
                candidate
            )

            if number_match:

                quantity = number_match.group(1)
                quantity_indexes.add(j)
                break

            # 數字＋單位，例如「6瓶」
            number_unit_match = re.fullmatch(
                r"(\d+(?:\.\d+)?)\s*([^\d\s]+)",
                candidate
            )

            if number_unit_match:

                quantity = number_unit_match.group(1)
                unit = number_unit_match.group(2)

                quantity_indexes.add(j)
                break

        # -----------------------------
        # 再找單位
        # -----------------------------

        if quantity and not unit:

            for j in nearby_indexes:

                candidate = texts[j].strip()

                # 不能把數字當單位
                if re.fullmatch(
                    r"\d+(?:\.\d+)?",
                    candidate
                ):
                    continue

                # 不能把日期當單位
                if re.fullmatch(
                    r"\d{4}[/-]\d{1,2}[/-]\d{1,2}",
                    candidate
                ):
                    continue

                # 找純文字單位
                if re.fullmatch(
                    r"[^\d\s]+",
                    candidate
                ):

                    # 排除其他標籤
                    if candidate not in [
                        "數量",
                        "数量",
                        "保存期限"
                    ]:

                        unit = candidate
                        quantity_indexes.add(j)
                        break

    # ---------------------------------
    # 最後再處理「6瓶 → 數量」
    # ---------------------------------

    if not quantity:

        for i, text in enumerate(texts):

            match = re.fullmatch(
                r"\s*(\d+(?:\.\d+)?)\s*([^\d\s]+)\s*",
                text
            )

            if not match:
                continue

            # 前後 2 個 OCR 區段尋找數量標籤
            nearby = list(
                range(
                    max(0, i - 2),
                    min(len(texts), i + 3)
                )
            )

            for j in nearby:

                if j == i:
                    continue

                if texts[j] in quantity_labels:

                    quantity = match.group(1)
                    unit = match.group(2)

                    quantity_indexes.add(i)
                    quantity_indexes.add(j)

                    break

            if quantity:
                break

    # =========================
    # 3. 找商品名稱
    # =========================

    product_candidates = []

    for i, text in enumerate(texts):

        # 排除數量標籤
        if text in quantity_labels:
            continue

        # 排除已經判定為數量或單位的 OCR 區段
        if i in quantity_indexes:
            continue

        # 排除保存期限
        if "保存期限" in text:
            continue

        # 排除日期
        if re.fullmatch(
            r"\d{4}[/-]\d{1,2}[/-]\d{1,2}",
            text
        ):
            continue

        # 排除純數字
        if re.fullmatch(
            r"[\d\s./:-]+",
            text
        ):
            continue

        if text not in product_candidates:

            product_candidates.append(text)

    if product_candidates:

        product_name = "".join(
            product_candidates
        )

        # =========================
        # 商品名稱校正
        # =========================

        product_corrections = {
            "YOI酸性水": "YOI鹼性水"
        }

        if product_name in product_corrections:

            product_name = product_corrections[
                product_name
            ]

    # =========================
    # 顯示自動解析結果
    # =========================

    print("===== 自動解析結果 =====")
    print("商品名稱：", product_name)
    print("數量：", quantity)
    print("單位：", unit)
    print("保存期限：", expiry_date)

    # =========================
    # 儲存到 SQLite
    # =========================

    scan_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ocr_text = "\n".join(texts)
    ocr_confidence = sum(scores) / len(scores) if scores else 0

    token = secrets.token_urlsafe(24)
    pending_scans[token] = {
        "filename": filename,
        "filepath": filepath,
        "texts": texts,
        "scores": scores,
        "product_name": product_name,
        "quantity": quantity,
        "unit": unit,
        "expiry_date": expiry_date,
        "ocr_text": ocr_text,
        "ocr_confidence": ocr_confidence,
        "scan_time": scan_time,
    }

    return render_template(
        "result.html",
        token=token,
        filename=filename,
        texts=texts,
        scores=scores,
        product_name=product_name,
        quantity=quantity,
        unit=unit,
        expiry_date=expiry_date,
    )


# =========================
# 啟動 Flask
# =========================




@app.route("/confirm_scan", methods=["POST"])
def confirm_scan():
    token = request.form.get("token", "").strip()

    if not token:
        return "缺少掃描識別碼，請重新掃描。", 400

    if token in processing_scans:
        return "這筆資料正在處理或已送出，請勿重複提交。", 409

    data = pending_scans.get(token)
    if data is None:
        return "待確認資料已失效，請重新掃描。", 400

    product_name = request.form.get("product_name", "").strip()
    quantity_text = request.form.get("quantity", "").strip()
    unit = request.form.get("unit", "").strip()
    expiry_date = request.form.get("expiry_date", "").strip()

    if not product_name:
        flash("請輸入商品名稱。")
        return redirect(url_for("index"))

    try:
        quantity = float(quantity_text)
        if quantity < 0:
            raise ValueError
    except ValueError:
        flash("數量必須是大於或等於 0 的數字。")
        return redirect(url_for("index"))

    if expiry_date:
        try:
            datetime.strptime(expiry_date, "%Y-%m-%d")
        except ValueError:
            flash("保存期限格式不正確。")
            return redirect(url_for("index"))

    # 先鎖定此 token，避免同一個掃描被同時處理
    processing_scans.add(token)

    try:
        # 第一次提交時才新增資料庫紀錄。
        # 若 Excel 先前寫入失敗，重試時沿用同一筆資料庫紀錄。
        if "saved_item_id" not in data:
            conn = get_db_connection()
            try:
                existing = conn.execute(
                    "SELECT id FROM items WHERE scan_token = ?",
                    (token,),
                ).fetchone()

                if existing is not None:
                    data["saved_item_id"] = existing["id"]
                else:
                    cursor = conn.execute(
                        """
                        INSERT INTO items (
                            product_name, category, subcategory, quantity, unit,
                            expiry_date, image_filename, image_path, ocr_text,
                            ocr_confidence, scan_time, scan_token
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            product_name, "", "", quantity, unit, expiry_date,
                            data["filename"], data["filepath"], data["ocr_text"],
                            data["ocr_confidence"], data["scan_time"], token,
                        ),
                    )
                    conn.commit()
                    data["saved_item_id"] = cursor.lastrowid

            except Exception:
                conn.rollback()
                raise
            finally:
                conn.close()

        # 以資料庫中的唯一 ID 確認 Excel 是否已經有這筆資料。
        # Excel 第 7 欄若不存在，會先建立欄位標題。
        wb = load_workbook(EXCEL_FILE)
        ws = wb["掃描紀錄"]

        if ws.cell(row=1, column=7).value != "資料庫ID":
            ws.cell(row=1, column=7, value="資料庫ID")

        saved_item_id = data["saved_item_id"]
        already_in_excel = any(
            ws.cell(row=row, column=7).value == saved_item_id
            for row in range(2, ws.max_row + 1)
        )

        if not already_in_excel:
            ws.append([
                data["scan_time"], product_name, quantity, unit,
                expiry_date, data["filename"], saved_item_id,
            ])

        wb.save(EXCEL_FILE)
        wb.close()

        pending_scans.pop(token, None)
        flash("商品資料已確認並儲存。")
        return redirect(url_for("records"))

    except Exception:
        app.logger.exception("確認儲存失敗")
        flash("儲存過程發生錯誤，請檢查資料庫與 Excel 後再重試。")
        return redirect(url_for("records"))
    
    finally:
        processing_scans.discard(token)

if __name__ == "__main__":

    app.run(
        host="0.0.0.0",
        port=int(os.environ.get("PORT", "5000")),
        debug=False
    )
