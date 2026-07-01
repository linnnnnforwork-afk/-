"""
品質改正通知單 自動填表系統 - Flask伺服器
地端測試版 (之後部署到NAS時路徑需調整)

執行方式: python app.py
瀏覽器開啟: http://127.0.0.1:5000  (同網段手機: http://你的電腦IP:5000)
"""
import os
import copy
import uuid
import shutil
from datetime import datetime
from flask import Flask, request, jsonify, render_template, send_from_directory
from docx import Document
from docx.shared import Cm, Pt
from docx.oxml.ns import qn

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_PATH = os.path.join(BASE_DIR, "template", "表7-3品質改正通知單(空白).docx")
UPLOAD_DIR = os.path.join(BASE_DIR, "static", "uploads")
OUTPUT_DIR = os.path.join(BASE_DIR, "output")

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 單次最多50MB(多筆+多張照片)


# ---------- docx 填表邏輯 (沿用地端測試驗證過的邏輯) ----------

def _set_run_font(run):
    run.font.name = "標楷體"
    run.font.size = Pt(12)
    # 設定東亞字型 (Word 內部用 eastAsia)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn("w:eastAsia"), "標楷體")


def _overwrite_paragraph(paragraph, new_text):
    if paragraph.runs:
        paragraph.runs[0].text = new_text
        _set_run_font(paragraph.runs[0])
        for r in paragraph.runs[1:]:
            r._element.getparent().remove(r._element)
    else:
        run = paragraph.add_run(new_text)
        _set_run_font(run)


def _clear_row_images(row):
    cell0 = row.cells[0]
    for p in cell0.paragraphs:
        for run in p.runs:
            drawing = run._element.find(qn('w:drawing'))
            if drawing is not None:
                run._element.remove(drawing)


def _fill_photo_row(row, photo_path, caption):
    cell_photo = row.cells[0]
    p = cell_photo.paragraphs[0]
    for r in list(p.runs):
        r._element.getparent().remove(r._element)
    run = p.add_run()
    pic = run.add_picture(photo_path)
    max_w, max_h = Cm(8), Cm(6)
    if pic.width > max_w or pic.height > max_h:
        scale = min(max_w / pic.width, max_h / pic.height)
        pic.width  = int(pic.width  * scale)
        pic.height = int(pic.height * scale)

    cell_text = row.cells[1]
    target_p = cell_text.paragraphs[0]
    _overwrite_paragraph(target_p, caption)


def fill_page1(doc, item):
    # 填入表單編號（文件第4個段落 para3）
    _overwrite_paragraph(doc.paragraphs[3], f"表單編號：{item['form_no']}")

    table = doc.tables[0]
    _overwrite_paragraph(table.rows[1].cells[0].paragraphs[0], f"二、查驗部分：{item['location']}")
    _overwrite_paragraph(table.rows[2].cells[0].paragraphs[0], f"三、查驗項目：{item['inspection_item']}")

    cell4 = table.rows[3].cells[0]
    if len(cell4.paragraphs) > 1:
        _overwrite_paragraph(cell4.paragraphs[1], item["correction"])
    else:
        cell4.add_paragraph(item["correction"])

    nested = cell4.tables[0]
    _overwrite_paragraph(nested.rows[0].cells[1].paragraphs[0], item["due_year"])
    _overwrite_paragraph(nested.rows[0].cells[2].paragraphs[0], item["due_month"])
    _overwrite_paragraph(nested.rows[0].cells[3].paragraphs[0], item["due_day"])


def fill_page2(doc, item):
    table = doc.tables[1]
    _overwrite_paragraph(table.rows[1].cells[1].paragraphs[0], f"編號: {item['form_no']}")
    _overwrite_paragraph(table.rows[2].cells[0].paragraphs[0], f"位置: {item['location']}")
    _overwrite_paragraph(table.rows[2].cells[1].paragraphs[0], f"日期: {item['date']}")

    photos = item["photos"]  # list of {"path":..., "caption":...}
    template_row_el = table.rows[3]._tr
    tbl_el = table._tbl

    if len(photos) > 0:
        _fill_photo_row(table.rows[3], photos[0]["path"], photos[0]["caption"])
    if len(photos) > 1:
        _fill_photo_row(table.rows[4], photos[1]["path"], photos[1]["caption"])
    if len(photos) > 2:
        _fill_photo_row(table.rows[5], photos[2]["path"], photos[2]["caption"])

    for extra in photos[3:]:
        new_tr = copy.deepcopy(template_row_el)
        tbl_el.append(new_tr)
        new_row = table.rows[-1]
        _clear_row_images(new_row)
        _fill_photo_row(new_row, extra["path"], extra["caption"])


def build_defect_doc(item, index=0):
    """單筆缺失資料 -> 產出一份docx，回傳輸出檔案路徑"""
    doc = Document(TEMPLATE_PATH)
    fill_page1(doc, item)
    fill_page2(doc, item)

    safe_no = (item["form_no"] or "").replace("/", "-").replace("\\", "-").strip()
    location = (item["location"] or "").replace(" ", "").strip()
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    # 用表單編號+位置命名；若兩者皆空則用時間戳+序號避免覆蓋
    if safe_no or location:
        base_name = f"{safe_no}_{location}" if safe_no and location else (safe_no or location)
    else:
        base_name = f"未命名_{timestamp}_{index+1}"

    photo_dir = os.path.join(UPLOAD_DIR, base_name)
    os.makedirs(photo_dir, exist_ok=True)

    # 依上傳順序重新命名照片
    for seq, photo in enumerate(item["photos"], start=1):
        src = photo["path"]
        ext = os.path.splitext(src)[1] or ".jpg"
        dst = os.path.join(photo_dir, f"{seq:02d}{ext}")
        if os.path.exists(src):
            shutil.move(src, dst)
        photo["path"] = dst

    # 若同名檔已存在則加時間戳避免覆蓋
    filename = f"{base_name}.docx"
    out_path = os.path.join(OUTPUT_DIR, filename)
    if os.path.exists(out_path):
        filename = f"{base_name}_{timestamp}.docx"
        out_path = os.path.join(OUTPUT_DIR, filename)

    doc.save(out_path)
    return filename


# ---------- 路由 ----------

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/ping")
def ping():
    """給前端網路偵測用: 真實打一次API,確認能不能連到伺服器,而不只是看訊號格數"""
    return jsonify({"ok": True, "server_time": datetime.now().isoformat()})


@app.route("/api/upload_photo", methods=["POST"])
def upload_photo():
    """單張照片上傳,回傳暫存檔名(供之後批次送出時引用)"""
    if "photo" not in request.files:
        return jsonify({"ok": False, "error": "沒有收到照片"}), 400
    f = request.files["photo"]
    ext = os.path.splitext(f.filename)[1] or ".jpg"
    temp_name = f"{uuid.uuid4().hex}{ext}"
    save_path = os.path.join(UPLOAD_DIR, temp_name)
    f.save(save_path)
    return jsonify({"ok": True, "filename": temp_name})


@app.route("/api/submit_batch", methods=["POST"])
def submit_batch():
    """
    一次送出多筆缺失資料 (沒網路時補登模式 / 有網路時也走同一條路徑)
    request JSON 格式:
    {
      "items": [
        {
          "location": "...", "inspection_item": "...", "correction": "...",
          "due_year": "115", "due_month": "07", "due_day": "10",
          "form_no": "缺1150630-01", "date": "115.06.30",
          "photos": [{"filename": "abc123.jpg", "caption": "..."}]
        },
        ...
      ]
    }
    回傳每一筆的成功/失敗狀態,讓前端清楚標示是哪一筆出問題
    """
    data = request.get_json(force=True)
    items = data.get("items", [])
    results = []

    for idx, raw_item in enumerate(items):
        try:
            photos = []
            for p in raw_item.get("photos", []):
                photo_path = os.path.join(UPLOAD_DIR, p["filename"])
                if not os.path.exists(photo_path):
                    raise FileNotFoundError(f"找不到照片: {p['filename']}")
                photos.append({"path": photo_path, "caption": p.get("caption", "")})

            item = {
                "location": raw_item["location"],
                "inspection_item": raw_item["inspection_item"],
                "correction": raw_item["correction"],
                "due_year": raw_item.get("due_year", ""),
                "due_month": raw_item.get("due_month", ""),
                "due_day": raw_item.get("due_day", ""),
                "form_no": raw_item["form_no"],
                "date": raw_item["date"],
                "photos": photos,
            }
            filename = build_defect_doc(item, index=idx)
            results.append({"index": idx, "ok": True, "filename": filename})
        except Exception as e:
            results.append({"index": idx, "ok": False, "error": str(e)})

    all_ok = all(r["ok"] for r in results)
    return jsonify({"ok": all_ok, "results": results})


if __name__ == "__main__":
    os.makedirs(UPLOAD_DIR, exist_ok=True)
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    # host=0.0.0.0 讓同網段手機可以連線測試; 正式上NAS後再依環境調整
    app.run(host="0.0.0.0", port=5000, debug=True)
