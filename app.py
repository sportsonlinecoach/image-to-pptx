import re
import tempfile
import webbrowser
from pathlib import Path
from threading import Timer
from typing import List

from flask import Flask, render_template_string, request, send_file
from pptx import Presentation
from pptx.util import Emu

app = Flask(__name__)

# 16:9 PowerPoint 標準ワイド (33.867cm × 19.05cm)
SLIDE_WIDTH_EMU = 12192000
SLIDE_HEIGHT_EMU = 6858000

HTML = """<!DOCTYPE html>
<html lang="ja">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Image → PPTX</title>
  <style>
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body {
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
      background: #f0f2f5;
      min-height: 100vh;
      display: flex;
      align-items: center;
      justify-content: center;
      padding: 24px;
    }
    .card {
      background: #fff;
      border-radius: 16px;
      box-shadow: 0 4px 24px rgba(0,0,0,0.10);
      padding: 40px;
      max-width: 640px;
      width: 100%;
    }
    h1 { font-size: 1.6rem; font-weight: 700; margin-bottom: 6px; color: #1a1a2e; }
    .subtitle { color: #666; font-size: 0.9rem; margin-bottom: 28px; }
    .drop-area {
      border: 2.5px dashed #6c63ff;
      border-radius: 12px;
      padding: 48px 24px;
      text-align: center;
      cursor: pointer;
      transition: background 0.2s;
      background: #faf9ff;
    }
    .drop-area.drag-over { background: #ece9ff; }
    .drop-icon { font-size: 3rem; margin-bottom: 12px; }
    .drop-label { color: #6c63ff; font-weight: 600; font-size: 1rem; }
    .drop-sub { color: #999; font-size: 0.82rem; margin-top: 6px; }
    input[type=file] { display: none; }
    .file-count {
      margin-top: 16px;
      font-size: 0.9rem;
      color: #444;
      min-height: 20px;
    }
    .btn {
      display: block;
      width: 100%;
      margin-top: 24px;
      padding: 14px;
      background: #6c63ff;
      color: #fff;
      border: none;
      border-radius: 10px;
      font-size: 1rem;
      font-weight: 600;
      cursor: pointer;
      transition: background 0.2s;
    }
    .btn:hover { background: #5549e0; }
    .btn:disabled { background: #b0abf5; cursor: not-allowed; }
    .status {
      margin-top: 16px;
      padding: 12px 16px;
      border-radius: 8px;
      font-size: 0.9rem;
      display: none;
    }
    .status.success { background: #e6f9f0; color: #1a7f4b; display: block; }
    .status.error   { background: #fef0f0; color: #c0392b; display: block; }
    .note { margin-top: 20px; font-size: 0.78rem; color: #999; text-align: center; }
  </style>
</head>
<body>
<div class="card">
  <h1>🖼️ Image → PPTX</h1>
  <p class="subtitle">スライド画像（16:9）をまとめてドラッグ&amp;ドロップ → PowerPoint を生成</p>

  <form id="form" method="post" action="/generate" enctype="multipart/form-data">
    <div class="drop-area" id="dropArea">
      <div class="drop-icon">📂</div>
      <div class="drop-label">ここにファイルをドロップ</div>
      <div class="drop-sub">または クリックして選択（複数可）</div>
      <input type="file" id="fileInput" name="images" multiple accept="image/*">
    </div>
    <div class="file-count" id="fileCount"></div>
    <button class="btn" id="submitBtn" type="submit" disabled>PPTX を生成 ▶</button>
  </form>

  {% if status == 'error' %}
  <div class="status error">❌ {{ message }}</div>
  {% endif %}

  <p class="note">対応形式: PNG / JPEG / WebP　・　ファイル名の数字順に並びます</p>
</div>

<script>
  const dropArea  = document.getElementById('dropArea');
  const fileInput = document.getElementById('fileInput');
  const fileCount = document.getElementById('fileCount');
  const submitBtn = document.getElementById('submitBtn');
  const form      = document.getElementById('form');

  let selectedFiles = new DataTransfer();

  function updateCount() {
    const n = selectedFiles.files.length;
    fileCount.textContent = n > 0 ? `✅ ${n} 枚のファイルが選択されています` : '';
    submitBtn.disabled = n === 0;
  }

  dropArea.addEventListener('click', () => fileInput.click());

  dropArea.addEventListener('dragover', e => {
    e.preventDefault();
    dropArea.classList.add('drag-over');
  });
  dropArea.addEventListener('dragleave', () => dropArea.classList.remove('drag-over'));
  dropArea.addEventListener('drop', e => {
    e.preventDefault();
    dropArea.classList.remove('drag-over');
    for (const f of e.dataTransfer.files) selectedFiles.items.add(f);
    fileInput.files = selectedFiles.files;
    updateCount();
  });

  fileInput.addEventListener('change', () => {
    for (const f of fileInput.files) selectedFiles.items.add(f);
    fileInput.files = selectedFiles.files;
    updateCount();
  });

  form.addEventListener('submit', () => {
    submitBtn.disabled = true;
    submitBtn.textContent = '生成中...';
  });
</script>
</body>
</html>
"""


def natural_sort_key(name: str) -> list:
    return [
        int(chunk) if chunk.isdigit() else chunk.lower()
        for chunk in re.split(r"(\d+)", name)
    ]


def build_pptx(files: list) -> Path:
    prs = Presentation()
    prs.slide_width = Emu(SLIDE_WIDTH_EMU)
    prs.slide_height = Emu(SLIDE_HEIGHT_EMU)
    blank = prs.slide_layouts[6]

    for f in files:
        slide = prs.slides.add_slide(blank)
        slide.shapes.add_picture(
            f,
            left=0, top=0,
            width=prs.slide_width,
            height=prs.slide_height,
        )

    out = Path(tempfile.mkdtemp()) / "output.pptx"
    prs.save(str(out))
    return out


@app.route("/", methods=["GET"])
def index():
    return render_template_string(HTML)


@app.route("/generate", methods=["POST"])
def generate():
    uploaded = request.files.getlist("images")
    if not uploaded or all(f.filename == "" for f in uploaded):
        return render_template_string(HTML, status="error", message="ファイルが選択されていません。")

    tmp_dir = Path(tempfile.mkdtemp())
    saved: List[tuple] = []
    for f in uploaded:
        dest = tmp_dir / f.filename
        f.save(str(dest))
        saved.append((f.filename, dest))

    sorted_paths = [str(p) for _, p in sorted(saved, key=lambda x: natural_sort_key(x[0]))]

    try:
        out_path = build_pptx(sorted_paths)
    except Exception as e:
        return render_template_string(HTML, status="error", message=str(e))

    return send_file(
        str(out_path),
        as_attachment=True,
        download_name="output.pptx",
        mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
    )


if __name__ == "__main__":
    Timer(1.0, lambda: webbrowser.open("http://127.0.0.1:5000")).start()
    print("🚀  http://127.0.0.1:5000 で起動しました")
    app.run(host="127.0.0.1", port=5000, debug=False)
