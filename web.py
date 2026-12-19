"""หน้าเว็บอัปโหลดไฟล์ Report + Master เพื่อจับคู่ แล้วดาวน์โหลดผลลัพธ์ Excel กลับ"""
import base64
import html
import os
import re
import shutil
import tempfile
from datetime import datetime

from flask import Blueprint, request

from match_bot import match_files, get_file_data_date, logger

web = Blueprint("web", __name__)

ALLOWED_EXT = (".xls", ".xlsx")
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

PAGE = """<!DOCTYPE html>
<html lang="th">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>จับคู่ยอดชำระเงิน (PJ, V)</title>
<style>
  body { font-family: "Segoe UI", Tahoma, sans-serif; background:#f3f6fa; margin:0; color:#1f2937; }
  .wrap { max-width:720px; margin:40px auto; padding:0 16px; }
  .card { background:#fff; border-radius:12px; padding:28px; box-shadow:0 2px 10px rgba(0,0,0,.06); margin-bottom:20px; }
  h1 { font-size:22px; margin:0 0 6px; color:#1F4E79; }
  p.sub { margin:0 0 22px; color:#6b7280; font-size:14px; }
  .lbl { display:block; font-weight:600; margin:16px 0 6px; }
  .hint { font-weight:400; color:#6b7280; font-size:13px; }
  .drop { position:relative; display:flex; align-items:center; gap:14px; padding:22px 18px; border:2px dashed #9ca3af;
          border-radius:10px; background:#fafafa; cursor:pointer; transition:all .15s; }
  .drop:hover { border-color:#1F4E79; background:#f5f9fd; }
  .drop.over { border-color:#1F4E79; background:#e8f1fa; }
  .drop.has { border-style:solid; border-color:#2e7d32; background:#f1f8f1; }
  .drop input[type=file] { position:absolute; width:1px; height:1px; opacity:0; }
  .drop .ico { font-size:28px; }
  .drop .txt b { display:block; }
  .drop .txt span { color:#6b7280; font-size:13px; }
  .drop.has .txt span { color:#2e7d32; font-weight:600; }
  button, a.btn { display:inline-block; margin-top:22px; background:#1F4E79; color:#fff; border:0; border-radius:8px;
           padding:12px 22px; font-size:15px; cursor:pointer; text-decoration:none; }
  button:hover, a.btn:hover { background:#16395a; }
  .err { background:#fdecea; color:#a12622; padding:12px 14px; border-radius:8px; margin-bottom:16px; }
  table { width:100%; border-collapse:collapse; margin-top:8px; }
  td { padding:8px 6px; border-bottom:1px solid #eee; }
  td.n { text-align:right; font-weight:700; }
  .ok { color:#2e7d32; } .warn { color:#c65911; } .nf { color:#bf8f00; } .mu { color:#595959; }
</style>
</head>
<body><div class="wrap">{body}</div></body>
</html>"""

FORM = """
<div class="card">
  <h1>📊 จับคู่ยอดชำระเงิน (PJ, V)</h1>
  <p class="sub">ลากไฟล์มาวาง หรือคลิกเพื่อเลือกไฟล์ ลากทั้ง 2 ไฟล์มาวางพร้อมกันได้ ระบบจะแยกช่องให้เองจากชื่อไฟล์</p>
  {error}
  <form method="post" action="/match" enctype="multipart/form-data" id="f">
    <span class="lbl">1. ไฟล์ Report (รายการรับเงิน) <span class="hint">เช่น Report_20261218_170000.xlsx</span></span>
    <label class="drop" data-side="report">
      <input type="file" name="report" accept=".xlsx" required>
      <span class="ico">📥</span>
      <span class="txt"><b>ลากไฟล์ Report มาวางที่นี่</b><span>หรือคลิกเพื่อเลือกไฟล์ (.xlsx)</span></span>
    </label>
    <span class="lbl">2. ไฟล์ Master (บิลขายประจำวัน) <span class="hint">เช่น 18-12.xls</span></span>
    <label class="drop" data-side="master">
      <input type="file" name="master" accept=".xls,.xlsx" required>
      <span class="ico">📥</span>
      <span class="txt"><b>ลากไฟล์ Master มาวางที่นี่</b><span>หรือคลิกเพื่อเลือกไฟล์ (.xls, .xlsx)</span></span>
    </label>
    <button type="submit">จับคู่เอกสาร</button>
  </form>
</div>
<script>
(function () {
  var zones = {};
  document.querySelectorAll('.drop').forEach(function (z) { zones[z.dataset.side] = z; });
  var defaults = {};
  Object.keys(zones).forEach(function (k) {
    defaults[k] = [zones[k].querySelector('.txt b').textContent, zones[k].querySelector('.txt span').textContent];
  });

  function show(side) {
    var z = zones[side], inp = z.querySelector('input'), bt = z.querySelector('.txt b'), sp = z.querySelector('.txt span');
    if (inp.files.length) {
      z.classList.add('has'); z.querySelector('.ico').textContent = '✅';
      bt.textContent = inp.files[0].name; sp.textContent = 'พร้อมแล้ว · ลากไฟล์ใหม่มาวางหรือคลิกเพื่อเปลี่ยน';
    } else {
      z.classList.remove('has'); z.querySelector('.ico').textContent = '📥';
      bt.textContent = defaults[side][0]; sp.textContent = defaults[side][1];
    }
  }
  function put(side, file) {
    var dt = new DataTransfer(); dt.items.add(file);
    zones[side].querySelector('input').files = dt.files; show(side);
  }
  function isExcel(f) { return /\\.xlsx?$/i.test(f.name); }
  function looksReport(f) { return /report/i.test(f.name); }

  function handle(files, droppedOn) {
    files = Array.prototype.filter.call(files, isExcel);
    if (!files.length) { alert('กรุณาวางไฟล์ Excel (.xls หรือ .xlsx)'); return; }
    if (files.length >= 2) {
      var rep = files.filter(looksReport)[0], mas = files.filter(function (f) { return !looksReport(f); })[0];
      if (!rep || !mas) { rep = files[0]; mas = files[1]; }
      put('report', rep); put('master', mas); return;
    }
    var f = files[0], side = droppedOn;
    if (looksReport(f)) side = 'report';
    else if (droppedOn === 'report' && /\\.xls$/i.test(f.name)) side = 'master';
    put(side, f);
  }

  Object.keys(zones).forEach(function (side) {
    var z = zones[side];
    z.querySelector('input').addEventListener('change', function () { show(side); });
    ['dragenter', 'dragover'].forEach(function (ev) {
      z.addEventListener(ev, function (e) { e.preventDefault(); z.classList.add('over'); });
    });
    ['dragleave', 'drop'].forEach(function (ev) {
      z.addEventListener(ev, function (e) { e.preventDefault(); z.classList.remove('over'); });
    });
    z.addEventListener('drop', function (e) { handle(e.dataTransfer.files, side); });
  });
  // วางไฟล์ตรงไหนของหน้าก็ได้ ไม่ให้เบราว์เซอร์เปิดไฟล์แทน
  window.addEventListener('dragover', function (e) { e.preventDefault(); });
  window.addEventListener('drop', function (e) {
    e.preventDefault();
    if (!e.target.closest || !e.target.closest('.drop')) handle(e.dataTransfer.files, 'report');
  });
})();
</script>
"""


def _render_form(error=None):
    err_html = f'<div class="err">❌ {html.escape(error)}</div>' if error else ""
    return PAGE.replace("{body}", FORM.replace("{error}", err_html))


def _safe_name(name, default):
    base = os.path.basename(name or "").strip()
    base = re.sub(r"[^\w.\-ก-๙ ]", "_", base)
    return base or default


@web.route("/", methods=["GET"])
def index():
    return _render_form()


@web.route("/match", methods=["POST"])
def match():
    rep = request.files.get("report")
    mast = request.files.get("master")
    if not rep or not rep.filename or not mast or not mast.filename:
        return _render_form("กรุณาแนบไฟล์ให้ครบทั้ง Report และ Master"), 400

    rep_name = _safe_name(rep.filename, "report.xlsx")
    mast_name = _safe_name(mast.filename, "master.xls")
    if not rep_name.lower().endswith(".xlsx"):
        return _render_form("ไฟล์ Report ต้องเป็น .xlsx"), 400
    if not mast_name.lower().endswith(ALLOWED_EXT):
        return _render_form("ไฟล์ Master ต้องเป็น .xls หรือ .xlsx"), 400

    tmp = tempfile.mkdtemp(prefix="match_")
    try:
        # ตั้งชื่อไฟล์ให้มีคำว่า report เสมอ เพราะตัวอ่านวันที่ใช้ชื่อไฟล์แยกฝั่ง
        rep_path = os.path.join(tmp, rep_name if "report" in rep_name.lower() else f"Report_{rep_name}")
        mast_dir = os.path.join(tmp, "master")
        os.makedirs(mast_dir)
        mast_path = os.path.join(mast_dir, mast_name)
        rep.save(rep_path)
        mast.save(mast_path)

        date_str, _ = get_file_data_date(rep_path)
        tag = (date_str or datetime.now().strftime("%d/%m")).replace("/", "-")
        out_name = f"match_result_{tag}.xlsx"
        out_path = os.path.join(tmp, out_name)

        try:
            result = match_files(rep_path, mast_path, out_path)
        except Exception as e:
            logger.error(f"จับคู่ไฟล์จากเว็บไม่สำเร็จ: {e}", exc_info=True)
            return _render_form(
                f"อ่านไฟล์ไม่สำเร็จ ({e}) กรุณาตรวจว่าแนบไฟล์ถูกช่องและเป็นไฟล์ต้นฉบับจากระบบ"
            ), 400

        if result["total_report_pj"] == 0 or result["total_master_pj"] == 0:
            side = "Report" if result["total_report_pj"] == 0 else "Master"
            return _render_form(
                f"ไม่พบรายการบิลในไฟล์ {side} เลย กรุณาตรวจว่าแนบไฟล์ถูกช่อง (ไม่สลับ Report กับ Master)"
            ), 400

        with open(out_path, "rb") as f:
            b64 = base64.b64encode(f.read()).decode("ascii")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    n_report = result["total_report_pj"]

    rows = [
        ("ok", "✅ ข้อมูลตรงกัน", len(result["matched"])),
        ("warn", "⚠️ ยอดเงินไม่ตรงกัน", len(result["mismatched"])),
        ("nf", "🔍 ไม่พบใน Master", len(result["not_found_report"])),
        ("", "📋 รวมรายการ Report ที่ตรวจเช็ค", n_report),
        ("mu", "📌 บิล Master ที่ไม่มีใน Report", len(result["not_in_report"])),
        ("", "รวมบิล Master ทั้งหมด", result["total_master_pj"]),
    ]
    table = "".join(f'<tr><td class="{c}">{l}</td><td class="n">{v:,}</td></tr>' for c, l, v in rows)
    date_line = f" (ข้อมูลวันที่ {html.escape(date_str)})" if date_str else ""
    body = f"""
<div class="card">
  <h1>📊 ผลการจับคู่เอกสาร{date_line}</h1>
  <p class="sub">Report: <b>{html.escape(rep_name)}</b><br>Master: <b>{html.escape(mast_name)}</b></p>
  <table>{table}</table>
  <a class="btn" download="{html.escape(out_name)}" href="data:{XLSX_MIME};base64,{b64}">⬇️ ดาวน์โหลด {html.escape(out_name)}</a>
</div>
<a href="/">← จับคู่ไฟล์ชุดใหม่</a>
"""
    return PAGE.replace("{body}", body)
