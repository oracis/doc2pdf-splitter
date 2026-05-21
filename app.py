import os
import uuid
import copy
import threading
import time
import subprocess
import sys
from pathlib import Path
from flask import Flask, request, send_file, jsonify, render_template_string

# ── 确保 pypdf 可用 ─────────────────────────────────────────────
try:
    from pypdf import PdfReader, PdfWriter
    from pypdf.generic import RectangleObject
except ImportError:
    subprocess.check_call([sys.executable, "-m", "pip", "install", "pypdf", "-q"])
    from pypdf import PdfReader, PdfWriter
    from pypdf.generic import RectangleObject

app = Flask(__name__)

UPLOAD_DIR = Path(__file__).parent / "uploads"
OUTPUT_DIR = Path(__file__).parent / "outputs"
UPLOAD_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)

# ── 工具函数 ────────────────────────────────────────────────────

def doc_to_pdf_via_powershell(doc_path: str, pdf_path: str) -> None:
    """用 PowerShell 调 Word COM 将 .doc/.docx 转为 PDF"""
    ps_script = f"""
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {{
    $doc = $word.Documents.Open("{doc_path}")
    $doc.ExportAsFixedFormat("{pdf_path}", 17)
    $doc.Close($false)
}} finally {{
    $word.Quit()
}}
"""
    result = subprocess.run(
        ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps_script],
        capture_output=True, text=True, timeout=120
    )
    if not os.path.exists(pdf_path):
        raise RuntimeError(f"PDF 转换失败\nstdout: {result.stdout}\nstderr: {result.stderr}")


def split_pdf_a4(src_pdf: str, dst_pdf: str, split_direction: str = "auto") -> dict:
    """
    将 PDF 每页从中线切成两半（适用于 A3→A4 分割）。
    split_direction: "vertical"=左右切, "horizontal"=上下切, "auto"=根据页面方向自动判断
    返回 {'pages': int, 'size_mm': [w, h]}
    """
    reader = PdfReader(src_pdf)
    writer = PdfWriter()
    info = {}

    for page in reader.pages:
        mb = page.mediabox
        w = float(mb.width)
        h = float(mb.height)

        # auto: 宽 > 高 → 横向页面 → 左右切；否则上下切
        if split_direction == "auto":
            do_vertical = w > h
        else:
            do_vertical = (split_direction == "vertical")

        if do_vertical:
            mid = w / 2
            for left, right in [(mb.left, mb.left + mid), (mb.left + mid, mb.right)]:
                p = copy.copy(page)
                p.mediabox = RectangleObject([left, mb.bottom, right, mb.top])
                p.cropbox  = RectangleObject([left, mb.bottom, right, mb.top])
                writer.add_page(p)
            info = {"split": "vertical", "size_mm": [round(mid * 0.3528, 1), round(h * 0.3528, 1)]}
        else:
            mid = h / 2
            for bottom, top in [(mb.bottom, mb.bottom + mid), (mb.bottom + mid, mb.top)]:
                p = copy.copy(page)
                p.mediabox = RectangleObject([mb.left, bottom, mb.right, top])
                p.cropbox  = RectangleObject([mb.left, bottom, mb.right, top])
                writer.add_page(p)
            info = {"split": "horizontal", "size_mm": [round(w * 0.3528, 1), round(mid * 0.3528, 1)]}

    with open(dst_pdf, "wb") as f:
        writer.write(f)

    info["pages"] = len(writer.pages)
    info["original_pages"] = len(reader.pages)
    return info


def cleanup_file(path: str, delay: int = 300):
    """延迟删除临时文件（5分钟后）"""
    def _del():
        time.sleep(delay)
        try:
            os.unlink(path)
        except Exception:
            pass
    threading.Thread(target=_del, daemon=True).start()


# ── HTML 模板 ───────────────────────────────────────────────────

HTML = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>A3试卷 → A4打印分割</title>
<style>
  *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
  body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
         background: #f5f4f0; min-height: 100vh;
         display: flex; align-items: center; justify-content: center; padding: 2rem; }
  .card { background: #fff; border-radius: 16px; border: 0.5px solid rgba(0,0,0,0.12);
          padding: 2rem 2.5rem; width: 100%; max-width: 520px; }
  h1 { font-size: 18px; font-weight: 500; margin-bottom: 4px; color: #1a1a1a; }
  .sub { font-size: 13px; color: #888; margin-bottom: 1.5rem; }
  .drop-zone { border: 1.5px dashed #c0bfba; border-radius: 12px;
               padding: 2.5rem 1rem; text-align: center; cursor: pointer;
               transition: border-color .2s, background .2s; background: #fafaf8; }
  .drop-zone:hover, .drop-zone.dragover { border-color: #534AB7; background: #EEEDFE; }
  .drop-zone .icon { font-size: 32px; margin-bottom: 8px; display: block; }
  .drop-zone p { font-size: 14px; color: #555; }
  .drop-zone .hint { font-size: 12px; color: #aaa; margin-top: 4px; }
  #fileInput { display: none; }
  .options { margin-top: 1.25rem; display: flex; gap: 8px; align-items: center;
             font-size: 13px; color: #555; }
  .options select { font-size: 13px; padding: 5px 8px; border-radius: 8px;
                    border: 0.5px solid rgba(0,0,0,0.2); background: #fff; }
  .btn { display: block; width: 100%; margin-top: 1.25rem; padding: 11px;
         background: #534AB7; color: #fff; border: none; border-radius: 10px;
         font-size: 14px; font-weight: 500; cursor: pointer; transition: opacity .2s; }
  .btn:hover { opacity: .88; }
  .btn:disabled { opacity: .45; cursor: not-allowed; }
  .progress { display: none; margin-top: 1.25rem; }
  .progress-bar-wrap { height: 6px; background: #eee; border-radius: 99px; overflow: hidden; }
  .progress-bar { height: 100%; background: #534AB7; border-radius: 99px;
                  width: 0; transition: width .3s; }
  .status { font-size: 12px; color: #888; margin-top: 6px; text-align: center; }
  .result { display: none; margin-top: 1.25rem; padding: 1rem 1.25rem;
            background: #EAF3DE; border-radius: 10px; }
  .result p { font-size: 13px; color: #27500A; margin-bottom: 8px; }
  .dl-btn { display: inline-block; padding: 8px 18px; background: #3B6D11;
            color: #fff; border-radius: 8px; text-decoration: none;
            font-size: 13px; font-weight: 500; }
  .error { display: none; margin-top: 1.25rem; padding: 1rem 1.25rem;
           background: #FCEBEB; border-radius: 10px;
           font-size: 13px; color: #A32D2D; }
  .filename-tag { display: inline-block; margin-top: 10px; padding: 4px 10px;
                  background: #EEEDFE; color: #3C3489; border-radius: 6px;
                  font-size: 12px; max-width: 100%; overflow: hidden;
                  text-overflow: ellipsis; white-space: nowrap; }
</style>
</head>
<body>
<div class="card">
  <h1>A3试卷 → A4打印分割</h1>
  <p class="sub">上传 .doc / .docx 文件，自动分割为 A4 可打印 PDF</p>

  <div class="drop-zone" id="dropZone">
    <span class="icon">📄</span>
    <p>点击选择文件，或拖拽到此处</p>
    <p class="hint">支持 .doc / .docx，单文件最大 50MB</p>
    <div id="fileTag" style="display:none"></div>
  </div>
  <input type="file" id="fileInput" accept=".doc,.docx">

  <div class="options">
    <span>分割方向：</span>
    <select id="splitDir">
      <option value="auto">自动（推荐）</option>
      <option value="vertical">左右分割（横向A3）</option>
      <option value="horizontal">上下分割（纵向A3）</option>
    </select>
  </div>

  <button class="btn" id="convertBtn" disabled>转换并下载 PDF</button>

  <div class="progress" id="progress">
    <div class="progress-bar-wrap"><div class="progress-bar" id="progressBar"></div></div>
    <p class="status" id="statusText">正在处理...</p>
  </div>

  <div class="result" id="result">
    <p id="resultText"></p>
    <a href="#" id="dlLink" class="dl-btn">下载分割后的 PDF</a>
  </div>

  <div class="error" id="errorBox"></div>
</div>

<script>
const drop = document.getElementById('dropZone');
const fileInput = document.getElementById('fileInput');
const convertBtn = document.getElementById('convertBtn');
const splitDir = document.getElementById('splitDir');
const progress = document.getElementById('progress');
const progressBar = document.getElementById('progressBar');
const statusText = document.getElementById('statusText');
const resultDiv = document.getElementById('result');
const resultText = document.getElementById('resultText');
const dlLink = document.getElementById('dlLink');
const errorBox = document.getElementById('errorBox');
const fileTag = document.getElementById('fileTag');

let selectedFile = null;

drop.addEventListener('click', () => fileInput.click());
drop.addEventListener('dragover', e => { e.preventDefault(); drop.classList.add('dragover'); });
drop.addEventListener('dragleave', () => drop.classList.remove('dragover'));
drop.addEventListener('drop', e => {
  e.preventDefault(); drop.classList.remove('dragover');
  const f = e.dataTransfer.files[0];
  if (f) setFile(f);
});
fileInput.addEventListener('change', () => { if (fileInput.files[0]) setFile(fileInput.files[0]); });

function setFile(f) {
  const ext = f.name.split('.').pop().toLowerCase();
  if (!['doc','docx'].includes(ext)) {
    showError('只支持 .doc / .docx 文件');
    return;
  }
  selectedFile = f;
  fileTag.innerHTML = '<span class="filename-tag">' + escHtml(f.name) + '</span>';
  fileTag.style.display = 'block';
  convertBtn.disabled = false;
  resultDiv.style.display = 'none';
  errorBox.style.display = 'none';
}

function escHtml(s) {
  return s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
}

function showError(msg) {
  errorBox.textContent = msg;
  errorBox.style.display = 'block';
  resultDiv.style.display = 'none';
  progress.style.display = 'none';
}

convertBtn.addEventListener('click', async () => {
  if (!selectedFile) return;
  convertBtn.disabled = true;
  resultDiv.style.display = 'none';
  errorBox.style.display = 'none';
  progress.style.display = 'block';
  progressBar.style.width = '20%';
  statusText.textContent = '正在上传文件...';

  const fd = new FormData();
  fd.append('file', selectedFile);
  fd.append('split', splitDir.value);

  try {
    progressBar.style.width = '40%';
    statusText.textContent = '正在转换为 PDF（Word 处理中）...';

    const resp = await fetch('/convert', { method: 'POST', body: fd });
    progressBar.style.width = '85%';

    const data = await resp.json();
    if (!resp.ok || data.error) {
      showError(data.error || '转换失败，请重试');
      convertBtn.disabled = false;
      return;
    }

    progressBar.style.width = '100%';
    statusText.textContent = '完成！';
    setTimeout(() => { progress.style.display = 'none'; }, 800);

    resultText.textContent =
      `转换成功！原 ${data.original_pages} 页 → 分割后 ${data.pages} 页 A4（每页约 ${data.size_mm[0]} × ${data.size_mm[1]} mm）`;
    dlLink.href = '/download/' + data.token;
    dlLink.download = data.filename;
    resultDiv.style.display = 'block';
  } catch (e) {
    showError('网络错误：' + e.message);
  }
  convertBtn.disabled = false;
});
</script>
</body>
</html>
"""

# ── 路由 ────────────────────────────────────────────────────────

@app.route("/")
def index():
    return render_template_string(HTML)


@app.route("/convert", methods=["POST"])
def convert():
    f = request.files.get("file")
    if not f or not f.filename:
        return jsonify({"error": "未收到文件"}), 400

    ext = Path(f.filename).suffix.lower()
    if ext not in (".doc", ".docx"):
        return jsonify({"error": "只支持 .doc / .docx 文件"}), 400

    split_dir = request.form.get("split", "auto")
    token = uuid.uuid4().hex

    doc_path = str(UPLOAD_DIR / f"{token}{ext}")
    pdf_path = str(UPLOAD_DIR / f"{token}.pdf")
    out_path = str(OUTPUT_DIR / f"{token}_A4.pdf")

    try:
        f.save(doc_path)

        # Step 1: doc → pdf
        doc_to_pdf_via_powershell(
            doc_path.replace("/", "\\"),
            pdf_path.replace("/", "\\")
        )

        # Step 2: split
        info = split_pdf_a4(pdf_path, out_path, split_dir)

        # 清理上传的原始文件和中间 PDF（5分钟后）
        cleanup_file(doc_path)
        cleanup_file(pdf_path)
        # 输出文件 10 分钟后清理
        cleanup_file(out_path, delay=600)

        stem = Path(f.filename).stem
        return jsonify({
            "token": token,
            "filename": f"{stem}_A4分割.pdf",
            "pages": info["pages"],
            "original_pages": info["original_pages"],
            "size_mm": info["size_mm"],
        })

    except Exception as e:
        # 清理残留文件
        for p in [doc_path, pdf_path, out_path]:
            try:
                os.unlink(p)
            except Exception:
                pass
        return jsonify({"error": str(e)}), 500


@app.route("/download/<token>")
def download(token):
    # 简单验证 token 格式（32位十六进制）
    if len(token) != 32 or not all(c in "0123456789abcdef" for c in token):
        return "无效的下载链接", 404

    path = OUTPUT_DIR / f"{token}_A4.pdf"
    if not path.exists():
        return "文件已过期或不存在", 404

    return send_file(str(path), as_attachment=True,
                     download_name=f"A4分割_{token[:6]}.pdf",
                     mimetype="application/pdf")


if __name__ == "__main__":
    print("=" * 50)
    print("  A3 → A4 分割打印工具")
    print("  访问: http://localhost:5050")
    print("=" * 50)
    app.run(host="0.0.0.0", port=5050, debug=False)
