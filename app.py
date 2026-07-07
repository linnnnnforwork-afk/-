"""
品質改正通知單 自動填表系統 - Flask伺服器
地端測試版 (之後部署到NAS時路徑需調整)

執行方式: python app.py
瀏覽器開啟: http://127.0.0.1:5000  (同網段手機: http://你的電腦IP:5000)
"""
import os
import copy
import math
import uuid
import shutil
from datetime import datetime
from flask import Flask, request, jsonify, render_template, send_from_directory
from docx import Document
from docx.shared import Cm, Pt
from docx.oxml.ns import qn

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_PATH = os.path.join(BASE_DIR, "template", "表7-3品質改正通知單(空白).docx")
SAFETY_TEMPLATE_PATH = os.path.join(BASE_DIR, "template", "表2-49 施工安全衛生查核缺失改善通知紀錄表.docx")
UPLOAD_DIR = os.path.join(BASE_DIR, "static", "uploads")
OUTPUT_DIR = r"\\data1429.bioarch.com.tw\Public1429\011 二級抽查及檢驗紀錄表(二級)\07_不合格改善通知及追蹤\缺失單小幫手(bake)"
# 若NAS無法連線時的備援本機路徑
OUTPUT_DIR_FALLBACK = os.path.join(BASE_DIR, "output")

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
    # 填入表單編號（文件第4個段落 para3）；機電用 QB-流水號_日期 格式
    page1_no = item.get("form_no_page1") or item["form_no"]
    _overwrite_paragraph(doc.paragraphs[3], f"表單編號：{page1_no}")

    table = doc.tables[0]
    _overwrite_paragraph(table.rows[1].cells[0].paragraphs[0], f"二、查驗部分：{item['location']}")
    _overwrite_paragraph(table.rows[2].cells[0].paragraphs[0], f"三、查驗項目：{item['inspection_item']}")

    cell4 = table.rows[3].cells[0]
    if len(cell4.paragraphs) > 1:
        _overwrite_paragraph(cell4.paragraphs[1], item["correction"])
    else:
        cell4.add_paragraph(item["correction"])

    # 巢狀表格的年月日是含標籤的格子，填「值+標籤」保留原標籤文字
    nested = cell4.tables[0]
    _overwrite_paragraph(nested.rows[0].cells[1].paragraphs[0], f"{item['due_year']}年")
    _overwrite_paragraph(nested.rows[0].cells[2].paragraphs[0], f"{item['due_month']}月")
    _overwrite_paragraph(nested.rows[0].cells[3].paragraphs[0], f"{item['due_day']}日")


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


def fill_safety(doc, item):
    """填寫表2-49 施工安全衛生查核缺失改善通知紀錄表"""
    t = doc.tables[0]

    # 查核日期 / 限定完成改善日期 (該列最後一格)
    _overwrite_paragraph(t.rows[1].cells[-1].paragraphs[0], item.get("qc_date", ""))
    due = f"{item.get('due_year','')}.{item.get('due_month','')}.{item.get('due_day','')}"
    _overwrite_paragraph(t.rows[2].cells[-1].paragraphs[0], "" if due == ".." else due)

    # 缺失事項: 一行一條，接在標題段落之後
    cell = t.rows[3].cells[0]
    lines = [l.strip() for l in (item.get("qc_items") or "").splitlines() if l.strip()]
    for i, line in enumerate(lines):
        pi = i + 1
        if pi < len(cell.paragraphs):
            _overwrite_paragraph(cell.paragraphs[pi], line)
        else:
            p = cell.add_paragraph()
            _set_run_font(p.add_run(line))

    # 缺失情形: 貼上全部照片，整體不超過 16cm(寬) x 9cm(高)
    photos = item["photos"]
    if photos:
        from PIL import Image as PILImage
        aspects = []
        for photo in photos:
            try:
                with PILImage.open(photo["path"]) as im:
                    aspects.append(im.width / im.height)
            except OSError:
                aspects.append(4 / 3)

        # 從大到小嘗試高度，模擬換行排版，找出能塞進 16x9 的最大尺寸
        MAX_W, MAX_H = 15.8, 8.8
        img_h = 1.5
        for h in [x / 10 for x in range(45, 14, -1)]:  # 4.5cm -> 1.5cm
            row_w, rows = 0.0, 1
            for a in aspects:
                w = a * h + 0.15  # 加圖片間距
                if row_w + w > MAX_W:
                    rows += 1
                    row_w = w
                else:
                    row_w += w
            if rows * h <= MAX_H:
                img_h = h
                break

        cell2 = t.rows[4].cells[0]
        p = cell2.paragraphs[1] if len(cell2.paragraphs) > 1 else cell2.add_paragraph()
        for r in list(p.runs):
            r._element.getparent().remove(r._element)
        for photo in photos:
            run = p.add_run()
            run.add_picture(photo["path"], height=Cm(img_h))
            p.add_run(" ")


def build_defect_doc(item, index=0):
    """單筆缺失資料 -> 產出一份docx，回傳輸出檔案路徑"""
    category = item.get("category", "土建")

    def sanitize(text):
        """移除Windows檔名不允許的字元"""
        for ch in '/\\:*?"<>|':
            text = text.replace(ch, "-")
        return text.replace(" ", "").strip()

    safe_no = sanitize(item["form_no"] or "")
    location = sanitize(item["location"] or "")
    insp_item = sanitize(item["inspection_item"] or "")
    now = datetime.now()
    roc_date = f"{now.year - 1911}{now.strftime('%m%d')}"  # 民國日期，例: 1150706
    timestamp = now.strftime("%Y%m%d_%H%M%S")

    # 依類型組出檔名與表內編號
    if category == "職安":
        # 民國日期QC-當天編號-流水編號第一條缺失事項(等N項)
        lines = [l.strip() for l in (item.get("qc_items") or "").splitlines() if l.strip()]
        first = sanitize(lines[0]) if lines else f"未填缺失事項_{index+1}"
        daily = sanitize(item.get("qc_daily") or "01")
        serial = sanitize(item.get("qc_serial") or "")
        base_name = f"{roc_date}QC-{daily}-{serial}{first}"
        if len(lines) > 1:
            base_name += f"等{len(lines)}項"
    elif category == "機電":
        # QB-流水號_民國日期_查驗項目_品質改正通知單
        serial = safe_no if safe_no.upper().startswith("QB-") else f"QB-{safe_no or '未編'}"
        base_name = f"{serial}_{roc_date}_{insp_item or location or '未填項目'}_品質改正通知單"
        item["form_no"] = serial                     # 第二頁 編號: QB-流水號
        item["form_no_page1"] = f"{serial}_{roc_date}"  # 第一頁 表單編號: QB-流水號_日期
    else:
        # 土建: 缺民國日期-查驗項目
        base_name = f"缺{roc_date}-{insp_item or location or f'未填項目_{index+1}'}"

    # 填表（編號組好之後才填）
    if category == "職安":
        doc = Document(SAFETY_TEMPLATE_PATH)
        fill_safety(doc, item)
    else:
        doc = Document(TEMPLATE_PATH)
        fill_page1(doc, item)
        fill_page2(doc, item)

    # NAS優先，無法寫入時備援到本機output資料夾
    # NAS結構: 缺失單小幫手(bake)\WORD 放文件、缺失單小幫手(bake)\照片 放照片
    try:
        word_dir = os.path.join(OUTPUT_DIR, "WORD")
        photo_root = os.path.join(OUTPUT_DIR, "照片")
        os.makedirs(word_dir, exist_ok=True)
        os.makedirs(photo_root, exist_ok=True)
    except OSError:
        word_dir = OUTPUT_DIR_FALLBACK
        photo_root = UPLOAD_DIR
        os.makedirs(word_dir, exist_ok=True)

    # 若同名檔已存在則加時間戳避免覆蓋
    filename = f"{base_name}.docx"
    out_path = os.path.join(word_dir, filename)
    if os.path.exists(out_path):
        filename = f"{base_name}_{timestamp}.docx"
        out_path = os.path.join(word_dir, filename)

    note = ""
    try:
        doc.save(out_path)
    except OSError:
        # NAS中途斷線等情況，退回本機
        os.makedirs(OUTPUT_DIR_FALLBACK, exist_ok=True)
        out_path = os.path.join(OUTPUT_DIR_FALLBACK, filename)
        doc.save(out_path)
        photo_root = UPLOAD_DIR
        note = "（存於本機output，NAS無法寫入）"

    # 存檔成功後才搬移照片（避免失敗時照片遺失）
    photo_dir = os.path.join(photo_root, base_name)
    try:
        os.makedirs(photo_dir, exist_ok=True)
    except OSError:
        photo_dir = os.path.join(UPLOAD_DIR, base_name)
        os.makedirs(photo_dir, exist_ok=True)
    for seq, photo in enumerate(item["photos"], start=1):
        src = photo["path"]
        ext = os.path.splitext(src)[1] or ".jpg"
        dst = os.path.join(photo_dir, f"{seq:02d}{ext}")
        try:
            if os.path.exists(src):
                shutil.move(src, dst)
            photo["path"] = dst
        except OSError:
            pass  # 照片搬移失敗不影響建檔結果，留在原地

    return filename + note


# ---------- 路由 ----------

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/ca.pem")
@app.route("/ca.crt")
def ca_cert():
    """讓手機下載mkcert根憑證以信任本站HTTPS（一次性設定）
    iOS 需要 application/x-x509-ca-cert 才會觸發描述檔安裝流程"""
    return send_from_directory(os.path.join(BASE_DIR, "static"), "rootCA.pem",
                               mimetype="application/x-x509-ca-cert",
                               as_attachment=False, download_name="rootCA.crt")


@app.route("/sw.js")
def service_worker():
    """Service Worker 必須由根路徑提供，scope 才能涵蓋整個站台"""
    return send_from_directory(os.path.join(BASE_DIR, "static"), "sw.js")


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
                "category": raw_item.get("category", "土建"),
                "qc_date": raw_item.get("qc_date", ""),
                "qc_daily": raw_item.get("qc_daily", "01"),
                "qc_serial": raw_item.get("qc_serial", ""),
                "qc_items": raw_item.get("qc_items", ""),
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
    os.makedirs(OUTPUT_DIR_FALLBACK, exist_ok=True)
    try:
        os.makedirs(OUTPUT_DIR, exist_ok=True)
        print(f"輸出目錄(NAS): {OUTPUT_DIR}")
    except OSError:
        print(f"警告: NAS無法連線，改用本機輸出: {OUTPUT_DIR_FALLBACK}")
    # host=0.0.0.0 讓同網段手機可以連線測試
    # HTTPS: 供 Service Worker 離線功能使用 (mkcert 憑證)
    cert_path = os.path.join(BASE_DIR, "certs", "server.pem")
    key_path = os.path.join(BASE_DIR, "certs", "server-key.pem")
    if os.path.exists(cert_path) and os.path.exists(key_path):
        app.run(host="0.0.0.0", port=5000, debug=True, ssl_context=(cert_path, key_path))
    else:
        print("警告: 找不到憑證，以HTTP啟動（離線功能無法使用）")
        app.run(host="0.0.0.0", port=5000, debug=True)
