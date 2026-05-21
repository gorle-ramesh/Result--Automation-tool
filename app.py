from flask import Flask, render_template, request, jsonify, send_file, Response
import openpyxl
import re
import threading
import os
import json
import time
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import Select, WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.chrome.service import Service
from werkzeug.utils import secure_filename

app = Flask(__name__)
UPLOAD_FOLDER = "uploads"
OUTPUT_FOLDER = "outputs"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# ── Global state (single-user tool) ──────────────────────
state = {
    "running":     False,
    "progress":    0,
    "status":      "Ready.",
    "output_file": None,
    "error":       None,
}

# ── PIN Reader ────────────────────────────────────────────
def read_pins_from_excel(filepath):
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active
    pins = []
    for row in ws.iter_rows(values_only=True):
        for cell in row:
            if cell is None:
                continue
            value = str(cell).strip()
            if re.fullmatch(r'\d{5}-[A-Z]{1,4}-\d{3}', value):
                pins.append(value)
    return pins

# ── Helper ────────────────────────────────────────────────
def to_num(val):
    try:
        return int(val)
    except (ValueError, TypeError):
        pass
    try:
        return float(val)
    except (ValueError, TypeError):
        pass
    return val

# ── Scraper ───────────────────────────────────────────────
def fetch_results(pins, semester, url, input_filepath):
    global state
    results = []

    options = Options()
    options.add_argument("--headless")          # Run hidden (no browser window)
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--window-size=1920,1080")

    driver = webdriver.Chrome(
        service=Service("/usr/bin/chromedriver"),
        options=options
    )

    try:
        for i, pin in enumerate(pins):
            state["status"]   = f"Fetching result for {pin} ({i+1}/{len(pins)})..."
            state["progress"] = int((i / len(pins)) * 100)

            driver.get(url)
            wait = WebDriverWait(driver, 15)

            pin_field = wait.until(
                EC.presence_of_element_located((By.NAME, "aadhar1")))
            pin_field.clear()
            pin_field.send_keys(pin)

            sem_select = Select(driver.find_element(By.TAG_NAME, "select"))
            sem_select.select_by_visible_text(semester)

            driver.find_element(By.XPATH, "//input[@value='SUBMIT']").click()
            time.sleep(1)

            try:
                error_elements = driver.find_elements(
                    By.XPATH,
                    "//*[contains(@style,'color:red') or "
                    "contains(@style,'color: red') or "
                    "contains(@class,'error') or "
                    "contains(@class,'alert')]"
                )
                for el in error_elements:
                    txt = el.text.strip()
                    if txt and ("NOT REGISTERED" in txt.upper() or
                                "NOT ELIGIBLE"   in txt.upper() or
                                "INVALID"        in txt.upper()):
                        raise Exception(txt)

                try:
                    alert = driver.switch_to.alert
                    alert_text = alert.text.strip()
                    alert.accept()
                    raise Exception(alert_text)
                except Exception as ae:
                    if "no such alert" not in str(ae).lower():
                        raise ae

                name = branch = grand_total = gpa = result_status = month_year = ""
                subjects = []
                all_rows = driver.find_elements(By.XPATH, "//table//tr")

                for row in all_rows:
                    ths = row.find_elements(By.TAG_NAME, "th")
                    tds = row.find_elements(By.TAG_NAME, "td")
                    if len(ths) == 1 and len(tds) >= 1:
                        label = ths[0].text.strip()
                        value = tds[0].text.strip()
                        if label == "Name":               name          = value
                        elif label == "Branch Name":      branch        = value
                        elif label == "Grand Total":      grand_total   = value
                        elif label == "GPA":              gpa           = value
                        elif label == "Result":           result_status = value
                        elif label == "Month & Year":     month_year    = value
                        elif re.fullmatch(r'\d{3}', label) and len(tds) >= 7:
                            subjects.append({
                                "paper":        label,
                                "external":     tds[0].text.strip(),
                                "internal":     tds[1].text.strip(),
                                "total":        tds[2].text.strip(),
                                "grade_points": tds[3].text.strip(),
                                "credits":      tds[4].text.strip(),
                                "grade":        tds[5].text.strip(),
                                "sub_result":   tds[6].text.strip(),
                            })

                if not name:
                    raise Exception("Result not available")

                results.append({
                    "pin": pin, "name": name, "branch": branch,
                    "grand_total": grand_total, "gpa": gpa,
                    "result": result_status, "month_year": month_year,
                    "subjects": subjects
                })

            except Exception as e:
                reason = str(e).strip() or "Unknown error"
                results.append({
                    "pin": pin, "name": "NOT AVAILABLE", "branch": reason,
                    "grand_total": "-", "gpa": "-",
                    "result": "N/A", "month_year": "-", "subjects": []
                })
                state["status"] = f"⚠️ {pin} — {reason[:60]}  Skipping..."
                time.sleep(1)

    finally:
        driver.quit()

    state["progress"] = 100
    state["status"]   = "✅ Extraction complete! Saving Excel..."

    try:
        output_path = save_to_excel(results, input_filepath, semester)
        state["output_file"] = os.path.basename(output_path)
        state["status"]      = f"✅ Done! File ready to download."
    except Exception as ex:
        state["error"]  = str(ex)
        state["status"] = f"❌ Save failed: {ex}"

    state["running"] = False


# ── Excel Export ──────────────────────────────────────────
def save_to_excel(results, input_filepath, semester):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.pagebreak import Break

    branch_code = "Results"
    for r in results:
        match = re.search(r'\d{5}-([A-Z]{1,4})-\d{3}', r["pin"])
        if match:
            branch_code = match.group(1)
            break

    filename    = f"{branch_code}_{semester}_Results.xlsx"
    output_path = os.path.join(OUTPUT_FOLDER, filename)
    wb          = openpyxl.Workbook()

    HEADER_BG    = "1F4E79"; HEADER_FG = "FFFFFF"
    SUBHDR_BG    = "2E75B6"; ALT_ROW_BG = "DEEAF1"
    BORDER_COLOR = "B8CCE4"; FAIL_BG = "FFC7CE"; FAIL_FG = "9C0006"
    FULL_BG      = "C6EFCE"; FULL_FG = "276221"; NA_BG = "F2F2F2"
    HDR_FONT = 9; DATA_FONT = 9; SUM_FONT = 10
    HDR_H1 = 22; HDR_H2 = 16; DATA_H = 15; ROWS_PER_PAGE = 30

    def thin_border():
        s = Side(style="thin", color=BORDER_COLOR)
        return Border(left=s, right=s, top=s, bottom=s)

    def header_cell(ws, row, col, value, bg=HEADER_BG, fg=HEADER_FG,
                    bold=True, center=True, size=HDR_FONT):
        c = ws.cell(row=row, column=col, value=value)
        c.font      = Font(name="Calibri", bold=bold, color=fg, size=size)
        c.fill      = PatternFill("solid", start_color=bg)
        c.alignment = Alignment(horizontal="center" if center else "left",
                                vertical="center", wrap_text=True)
        c.border    = thin_border()
        return c

    def data_cell(ws, row, col, value, bold=False, bg=None,
                  fg="000000", center=True, size=DATA_FONT):
        c = ws.cell(row=row, column=col, value=to_num(value))
        c.font      = Font(name="Calibri", bold=bold, color=fg, size=size)
        if bg:
            c.fill  = PatternFill("solid", start_color=bg)
        c.alignment = Alignment(horizontal="center" if center else "left",
                                vertical="center")
        c.border    = thin_border()
        return c

    all_papers = sorted({
        s["paper"]
        for r in results if r["result"] != "N/A"
        for s in r["subjects"]
    })
    passed_sorted = sorted(
        [r for r in results if r["result"] == "PASS"],
        key=lambda x: float(x["grand_total"])
                      if x["grand_total"] not in ("", "-") else 0,
        reverse=True
    )
    rank_map = {r["pin"]: i + 1 for i, r in enumerate(passed_sorted)}

    def is_full_marks(s):
        try:    return int(s["total"]) == 100
        except: return False

    # Sheet 1 — Detailed Results
    ws1 = wb.active
    ws1.title = "Detailed Results"
    ws1.freeze_panes = "D3"
    ws1.row_dimensions[1].height = HDR_H1
    ws1.row_dimensions[2].height = HDR_H2
    ws1.print_title_rows = "1:2"

    base_headers = ["S.No", "PIN", "Name", "Grand\nTotal", "Result", "GPA"]
    for ci, h in enumerate(base_headers, 1):
        header_cell(ws1, 1, ci, h)

    col = len(base_headers) + 1
    paper_start_cols = {}
    for p in all_papers:
        paper_start_cols[p] = col
        ws1.merge_cells(start_row=1, start_column=col,
                        end_row=1, end_column=col + 3)
        header_cell(ws1, 1, col, f"Paper {p}", bg=SUBHDR_BG)
        for sub_h in ["EXT", "INT", "TOT", "RES"]:
            header_cell(ws1, 2, col, sub_h, bg=SUBHDR_BG, bold=False)
            col += 1

    header_cell(ws1, 1, col, "Failed\nPapers")
    ws1.merge_cells(start_row=1, start_column=col, end_row=2, end_column=col)
    col += 1
    header_cell(ws1, 1, col, "Rank")
    ws1.merge_cells(start_row=1, start_column=col, end_row=2, end_column=col)
    last_col = col

    for ci in range(1, len(base_headers) + 1):
        ws1.merge_cells(start_row=1, start_column=ci, end_row=2, end_column=ci)

    for i, r in enumerate(results):
        row_num = i + 3
        ws1.row_dimensions[row_num].height = DATA_H
        is_na   = r["result"] == "N/A"
        is_pass = r["result"] == "PASS"
        row_bg  = NA_BG if is_na else (ALT_ROW_BG if (i % 2 == 1) else None)
        sub_map = {s["paper"]: s for s in r["subjects"]}
        failed_count = sum(1 for s in r["subjects"]
                           if s.get("sub_result", "") == "F")
        if is_na:      res_bg, res_fg = "BFBFBF", "000000"
        elif is_pass:  res_bg, res_fg = "C6EFCE", "276221"
        else:          res_bg, res_fg = "FFC7CE", "9C0006"

        data_cell(ws1, row_num, 1, i + 1,           bg=row_bg)
        data_cell(ws1, row_num, 2, r["pin"],         bg=row_bg)
        data_cell(ws1, row_num, 3, r["name"],        bg=row_bg, center=False,
                  fg="595959" if is_na else "000000")
        data_cell(ws1, row_num, 4, r["grand_total"], bg=row_bg, bold=True)
        data_cell(ws1, row_num, 5, r["result"],      bg=res_bg, fg=res_fg, bold=True)
        data_cell(ws1, row_num, 6, r["gpa"],         bg=row_bg)

        for p in all_papers:
            sc = paper_start_cols[p]
            if p in sub_map and not is_na:
                s = sub_map[p]
                is_fail = s.get("sub_result", "") == "F"
                is_full = is_full_marks(s)
                if is_fail:   cbg, cfg = FAIL_BG, FAIL_FG
                elif is_full: cbg, cfg = FULL_BG, FULL_FG
                else:         cbg, cfg = row_bg, "000000"
                data_cell(ws1, row_num, sc,   s["external"],           bg=cbg, fg=cfg)
                data_cell(ws1, row_num, sc+1, s["internal"],           bg=cbg, fg=cfg)
                data_cell(ws1, row_num, sc+2, s["total"], bold=is_fail,bg=cbg, fg=cfg)
                data_cell(ws1, row_num, sc+3, s.get("sub_result", ""),
                          bold=True, bg=cbg, fg=cfg)
            else:
                for offset in range(4):
                    data_cell(ws1, row_num, sc + offset,
                              "N/A" if is_na else "-", bg=row_bg, fg="595959")

        fc_bg = "FFC7CE" if failed_count > 0 else row_bg
        fc_fg = "9C0006" if failed_count > 0 else "000000"
        data_cell(ws1, row_num, last_col - 1,
                  "-" if is_na else failed_count,
                  bold=(failed_count > 0), bg=fc_bg, fg=fc_fg)
        data_cell(ws1, row_num, last_col,
                  "-" if is_na else rank_map.get(r["pin"], ""),
                  bold=True, bg=row_bg)
        if (i + 1) % ROWS_PER_PAGE == 0 and (i + 1) < len(results):
            ws1.row_breaks.append(Break(id=row_num))

    ws1.column_dimensions["A"].width = 5
    ws1.column_dimensions["B"].width = 15
    ws1.column_dimensions["C"].width = 22
    ws1.column_dimensions["D"].width = 7
    ws1.column_dimensions["E"].width = 8
    ws1.column_dimensions["F"].width = 6
    for p in all_papers:
        sc = paper_start_cols[p]
        for offset, w in enumerate([6, 5, 6, 5]):
            ws1.column_dimensions[get_column_letter(sc + offset)].width = w
    ws1.column_dimensions[get_column_letter(last_col - 1)].width = 7
    ws1.column_dimensions[get_column_letter(last_col)].width = 6

    # Sheet 2 — Overall Class Summary
    ws2 = wb.create_sheet("Overall_Class_Summary")
    ws2.column_dimensions["A"].width = 35
    ws2.column_dimensions["B"].width = 20
    ws2.row_dimensions[1].height = 25
    header_cell(ws2, 1, 1, "Metric", size=SUM_FONT)
    header_cell(ws2, 1, 2, "Value",  size=SUM_FONT)

    valid    = [r for r in results if r["result"] != "N/A"]
    na_count = len(results) - len(valid)
    total    = len(valid)
    p_count  = sum(1 for r in valid if r["result"] == "PASS")
    f_count  = total - p_count
    pass_pct = f"{(p_count / total * 100):.2f} %" if total else "0 %"

    for ri, (label, val) in enumerate([
        ("Total PINs Processed",          len(results)),
        ("Results Available",             total),
        ("Not Registered / Not Eligible", na_count),
        ("No. of Students Passed",        p_count),
        ("No. of Students Failed",        f_count),
        ("Overall Pass Percentage",       pass_pct),
    ], 2):
        ws2.row_dimensions[ri].height = 20
        data_cell(ws2, ri, 1, label, center=False, size=SUM_FONT)
        data_cell(ws2, ri, 2, val,   bold=True,    size=SUM_FONT)

    # Sheet 3 — Subject Wise Summary
    ws3 = wb.create_sheet("Subject_Wise_Summary")
    for col_letter, w in zip(["A","B","C","D","E"], [14, 13, 11, 11, 18]):
        ws3.column_dimensions[col_letter].width = w
    ws3.row_dimensions[1].height = 25
    for ci, h in enumerate(["Subject","Appeared","Passed","Failed","Pass %"], 1):
        header_cell(ws3, 1, ci, h, size=SUM_FONT)

    for ri, p in enumerate(all_papers, 2):
        appeared = sum(1 for r in results
                       if r["result"] != "N/A" and
                       p in {s["paper"] for s in r["subjects"]})
        p_passed = sum(1 for r in results for s in r["subjects"]
                       if s["paper"] == p and s.get("sub_result", "") == "P")
        p_failed = appeared - p_passed
        pct      = f"{(p_passed / appeared * 100):.2f} %" if appeared else "0 %"
        ws3.row_dimensions[ri].height = 18
        data_cell(ws3, ri, 1, p,        bold=True,           size=SUM_FONT)
        data_cell(ws3, ri, 2, appeared,                      size=SUM_FONT)
        data_cell(ws3, ri, 3, p_passed,                      size=SUM_FONT)
        data_cell(ws3, ri, 4, p_failed, bold=(p_failed > 0), size=SUM_FONT,
                  fg="9C0006" if p_failed > 0 else "000000")
        data_cell(ws3, ri, 5, pct,                           size=SUM_FONT)

    wb.save(output_path)
    return output_path


# ── Flask Routes ──────────────────────────────────────────
@app.route("/")
def index():
    return render_template("index.html")


@app.route("/upload", methods=["POST"])
def upload():
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400
    f = request.files["file"]
    if not f.filename.endswith((".xlsx", ".xls")):
        return jsonify({"error": "Please upload an Excel (.xlsx/.xls) file"}), 400
    filename  = secure_filename(f.filename)
    filepath  = os.path.join(UPLOAD_FOLDER, filename)
    f.save(filepath)
    pins = read_pins_from_excel(filepath)
    if not pins:
        return jsonify({"error": "No valid PINs found in the Excel file"}), 400
    return jsonify({"pins": len(pins), "filepath": filepath})


@app.route("/start", methods=["POST"])
def start():
    global state
    if state["running"]:
        return jsonify({"error": "Extraction already running!"}), 400

    data     = request.json
    filepath = data.get("filepath")
    semester = data.get("semester")
    url      = data.get("url", "").strip()

    if not filepath or not os.path.exists(filepath):
        return jsonify({"error": "Uploaded file not found. Please re-upload."}), 400
    if not url:
        return jsonify({"error": "URL is required."}), 400
    if not (url.startswith("http://") or url.startswith("https://")):
        return jsonify({"error": "URL must start with http:// or https://"}), 400

    pins = read_pins_from_excel(filepath)
    if not pins:
        return jsonify({"error": "No valid PINs found."}), 400

    state.update({
        "running": True, "progress": 0,
        "status": "Starting...", "output_file": None, "error": None
    })

    threading.Thread(
        target=fetch_results,
        args=(pins, semester, url, filepath),
        daemon=True
    ).start()

    return jsonify({"message": "Extraction started", "total_pins": len(pins)})


@app.route("/progress")
def progress():
    """Server-Sent Events for real-time progress."""
    def generate():
        while True:
            data = json.dumps({
                "progress": state["progress"],
                "status":   state["status"],
                "running":  state["running"],
                "file":     state["output_file"],
                "error":    state["error"],
            })
            yield f"data: {data}\n\n"
            if not state["running"]:
                break
            time.sleep(1)
    return Response(generate(), mimetype="text/event-stream")


@app.route("/download/<filename>")
def download(filename):
    path = os.path.join(OUTPUT_FOLDER, filename)
    if not os.path.exists(path):
        return "File not found", 404
    return send_file(path, as_attachment=True)


if __name__ == "__main__":
    import os
    port = int(os.environ.get("PORT", 5000))
    app.run(debug=False, host="0.0.0.0", port=port)
