# -*- coding: utf-8 -*-
import os
import re
import shutil
import tempfile
import traceback
import zipfile
from pathlib import Path
from flask import Flask, request, render_template_string, send_file, jsonify, after_this_request

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # حداکثر حجم مجاز فایل: ۵۰ مگابایت


def _safe_remove_tree(folder_path):
    if folder_path and os.path.exists(folder_path):
        shutil.rmtree(folder_path, ignore_errors=True)


def _open_pdf_checked(path):
    import pymupdf

    if not os.path.isfile(path):
        raise FileNotFoundError("فایل PDF یافت نشد.")

    doc = pymupdf.open(path)
    if doc.is_encrypted:
        doc.close()
        raise ValueError("فایل PDF رمزگذاری شده است. ابتدا قفل آن را باز کنید.")
    if len(doc) < 1:
        doc.close()
        raise ValueError("فایل PDF صفحه‌ای ندارد یا معتبر نیست.")
    return pymupdf, doc


def _parse_pages(text, total):
    selected = set()
    normalized = (
        (text or "")
        .replace("،", ",")
        .replace("؛", ",")
        .replace("−", "-")
        .replace("–", "-")
        .replace("—", "-")
    )
    for item in normalized.split(","):
        item = item.strip()
        if not item:
            continue
        if "-" in item:
            parts = item.split("-")
            if len(parts) != 2:
                raise ValueError(f"فرمت بازه صفحات نامعتبر است: {item}")
            try:
                first, last = int(parts[0].strip()), int(parts[1].strip())
            except ValueError as exc:
                raise ValueError(f"شماره صفحه نامعتبر است: {item}") from exc
            if first > last:
                raise ValueError(f"بازه نامعتبر است: {item}")
            selected.update(range(first, last + 1))
        else:
            try:
                selected.add(int(item))
            except ValueError as exc:
                raise ValueError(f"شماره صفحه نامعتبر است: {item}") from exc

    for n in selected:
        if n < 1 or n > total:
            raise ValueError(f"صفحه {n} معتبر نیست؛ تعداد کل صفحات {total} است.")
    return selected


def run_pdf_job(mode, pdf_path, work_dir, pages_text=""):
    if mode == "images":
        pymupdf, doc = _open_pdf_checked(pdf_path)
        img_dir = os.path.join(work_dir, "images")
        os.makedirs(img_dir, exist_ok=True)
        zip_path = os.path.join(work_dir, "pdf_images.zip")
        try:
            total = len(doc)
            for i in range(total):
                page = doc.load_page(i)
                rect = page.rect
                scale = 150 / 72
                longest = max(rect.width, rect.height) * scale
                if longest > 5000:
                    scale *= 5000 / longest

                pix = page.get_pixmap(
                    matrix=pymupdf.Matrix(scale, scale),
                    colorspace=pymupdf.csRGB,
                    alpha=False,
                )
                out_img = os.path.join(img_dir, f"page_{i + 1:04d}.jpg")
                pix.save(out_img)
                pix = None

            with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
                for fname in sorted(os.listdir(img_dir)):
                    zf.write(os.path.join(img_dir, fname), arcname=fname)

            return zip_path, "pdf_images.zip"
        finally:
            doc.close()

    elif mode == "remove":
        pymupdf, source = _open_pdf_checked(pdf_path)
        result_doc = pymupdf.open()
        out_pdf = os.path.join(work_dir, "edited.pdf")
        try:
            total = len(source)
            pages_to_delete = _parse_pages(pages_text, total)
            if not pages_to_delete:
                raise ValueError("لطفاً شماره صفحه‌هایی که باید حذف شوند را وارد کنید.")

            keep = [i for i in range(total) if (i + 1) not in pages_to_delete]
            if not keep:
                raise ValueError("حداقل یک صفحه باید در فایل PDF باقی بماند.")

            ranges = []
            first = previous = keep[0]
            for index in keep[1:]:
                if index == previous + 1:
                    previous = index
                else:
                    ranges.append((first, previous))
                    first = previous = index
            ranges.append((first, previous))

            for f_idx, l_idx in ranges:
                result_doc.insert_pdf(source, from_page=f_idx, to_page=l_idx)

            result_doc.save(out_pdf, garbage=3, deflate=True)
            base_name = re.sub(r"[^\w\-. ]", "_", Path(pdf_path).stem) or "output"
            return out_pdf, f"{base_name}_edited.pdf"
        finally:
            source.close()
            result_doc.close()

    elif mode == "word":
        _, check_doc = _open_pdf_checked(pdf_path)
        check_doc.close()

        from pdf2docx import Converter

        out_docx = os.path.join(work_dir, "converted.docx")
        converter = Converter(pdf_path)
        try:
            converter.convert(out_docx)
            if not os.path.isfile(out_docx) or os.path.getsize(out_docx) == 0:
                raise RuntimeError("فایل Word خروجی ساخته نشد.")
            base_name = re.sub(r"[^\w\-. ]", "_", Path(pdf_path).stem) or "output"
            return out_docx, f"{base_name}.docx"
        finally:
            converter.close()

    else:
        raise ValueError("نوع عملیات انتخاب‌شده نامعتبر است.")


HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="fa" dir="rtl">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>PDF PRO | مدیریت و تبدیل فایل‌های PDF</title>
<style>
  :root {
    --bg: #EDF2F8;
    --navy: #092556;
    --navy-light: #12387A;
    --blue: #1A66DB;
    --blue-dark: #1252B8;
    --text: #0F254A;
    --muted: #64748B;
    --white: #FFFFFF;
    --surface: #F8FAFD;
    --border: #DCE5F1;
    --border-strong: #8CB8F2;
    --pale: #EEF5FF;
    --teal: #10B981;
    --danger: #EF4444;
  }
  * { box-sizing: border-box; font-family: Tahoma, "Segoe UI", sans-serif; }
  body { margin: 0; background: var(--bg); color: var(--text); }
  .header {
    background: var(--navy); color: var(--white);
    padding: 14px 24px; display: flex; align-items: center; justify-content: space-between;
  }
  .brand { display: flex; align-items: center; gap: 14px; }
  .logo-box {
    width: 54px; height: 54px; background: var(--white); border-radius: 14px;
    display: flex; align-items: center; justify-content: center; position: relative;
  }
  .logo-inner {
    width: 44px; height: 44px; background: var(--blue); border-radius: 10px;
    display: flex; align-items: center; justify-content: center; color: #fff;
    font-size: 24px; font-weight: bold;
  }
  .badge {
    background: var(--navy-light); border: 1px solid #2C58A6; color: #DCEBFF;
    padding: 6px 14px; border-radius: 999px; font-size: 13px; font-weight: bold;
  }
  .accent-bar { height: 4px; background: var(--blue); }
  .shell {
    max-width: 900px; margin: 18px auto; background: var(--white);
    border: 1px solid var(--border); border-radius: 12px; padding: 24px;
  }
  .section-title { display: flex; align-items: center; gap: 10px; font-size: 17px; font-weight: bold; margin-bottom: 14px; }
  .num-box {
    width: 28px; height: 28px; background: var(--blue); color: #fff;
    border-radius: 8px; display: inline-flex; align-items: center; justify-content: center; font-size: 14px;
  }
  .cards { display: grid; grid-template-columns: repeat(3, 1fr); gap: 14px; margin-bottom: 24px; }
  @media (max-width: 650px) { .cards { grid-template-columns: 1fr; } }
  .card {
    background: var(--white); border: 1px solid var(--border); border-radius: 16px;
    padding: 18px 14px; text-align: center; cursor: pointer; transition: 0.15s; position: relative;
  }
  .card:hover { border-color: var(--border-strong); background: #F4F8FF; }
  .card.active { background: var(--pale); border: 2px solid var(--blue); }
  .check {
    position: absolute; top: 10px; left: 10px; width: 22px; height: 22px;
    border-radius: 50%; background: var(--teal); color: #fff; font-size: 12px;
    display: none; align-items: center; justify-content: center;
  }
  .card.active .check { display: flex; }
  .card-title { font-weight: bold; font-size: 15px; margin-top: 8px; }
  .card-hint { color: var(--muted); font-size: 12px; margin-top: 4px; }
  .dropzone {
    background: var(--surface); border: 1.5px dashed var(--border-strong);
    border-radius: 16px; padding: 26px 16px; text-align: center; cursor: pointer; margin-bottom: 14px;
  }
  .dropzone:hover { border-color: var(--blue); background: #F4F8FF; }
  .pages-box { display: none; margin-bottom: 16px; }
  .pages-box input {
    width: 100%; padding: 10px 12px; border: 1px solid var(--border-strong);
    border-radius: 10px; font-size: 14px; margin-top: 6px;
  }
  .btn-main {
    display: block; width: 100%; max-width: 420px; margin: 18px auto;
    background: var(--blue); color: #fff; border: none; border-radius: 14px;
    padding: 15px 20px; font-size: 16px; font-weight: bold; cursor: pointer;
  }
  .btn-main:hover { background: var(--blue-dark); }
  .btn-main:disabled { background: #A7B9D4; cursor: not-allowed; }
  .status-box {
    background: var(--surface); border: 1px solid var(--border);
    border-radius: 12px; padding: 14px 16px; font-size: 13px; color: var(--muted);
  }
  .progress-row {
    display: flex;
    align-items: center;
    gap: 12px;
    margin-top: 12px;
  }
  .progress-percent {
    font-weight: bold;
    color: var(--blue);
    min-width: 58px;
    text-align: left;
  }
  .progress-wrap {
    flex: 1;
    height: 16px;
    background: #DCE5F1;
    border-radius: 999px;
    overflow: hidden;
    position: relative;
    border: 1px solid #C6D4E6;
  }
  .progress-fill {
    height: 100%;
    width: 0%;
    background: var(--blue);
    border-radius: 999px;
    transition: width 0.25s ease;
  }
  .progress-fill.running {
    width: 36%;
    animation: slideBar 1.1s ease-in-out infinite alternate;
  }
  .progress-fill.done {
    width: 100%;
    animation: none;
    background: var(--teal);
  }
  .progress-fill.err {
    width: 100%;
    animation: none;
    background: var(--danger);
  }
  @keyframes slideBar {
    0% { margin-right: 0%; width: 34%; }
    100% { margin-right: 66%; width: 34%; }
  }
  .error { color: var(--danger); font-weight: bold; }
  .success { color: var(--teal); font-weight: bold; }
</style>
</head>
<body>
  <div class="header">
    <div class="brand">
      <div class="logo-box"><div class="logo-inner">P</div></div>
      <div>
        <div style="font-size:22px;font-weight:bold;">PDF PRO</div>
        <div style="font-size:12px;color:#CBE0FF;">مجموعه ابزارهای مدیریت و تبدیل فایل‌های PDF</div>
      </div>
    </div>
    <div class="badge">نسخه وب</div>
  </div>
  <div class="accent-bar"></div>

  <div class="shell">
    <form id="pdfForm">
      <div class="section-title"><span class="num-box">۱</span> نوع عملیات را انتخاب کنید</div>
      <div class="cards">
        <div class="card active" data-mode="images" data-btn="شروع تبدیل به تصویر">
          <div class="check">✓</div>
          <div style="font-size:28px;">🖼️</div>
          <div class="card-title">PDF به تصویر</div>
          <div class="card-hint">خروجی باکیفیت JPG (فایل ZIP)</div>
        </div>
        <div class="card" data-mode="word" data-btn="شروع تبدیل به Word">
          <div class="check">✓</div>
          <div style="font-size:28px;">📝</div>
          <div class="card-title">PDF به Word</div>
          <div class="card-hint">سند قابل ویرایش DOCX</div>
        </div>
        <div class="card" data-mode="remove" data-btn="انتخاب صفحات و حذف">
          <div class="check">✓</div>
          <div style="font-size:28px;">✂️</div>
          <div class="card-title">حذف صفحات PDF</div>
          <div class="card-hint">حذف صفحات انتخابی</div>
        </div>
      </div>
      <input type="hidden" name="mode" id="modeInput" value="images">

      <div class="section-title"><span class="num-box">۲</span> فایل موردنظر را اضافه کنید</div>
      <div class="dropzone" id="dropzone">
        <input type="file" name="pdf_file" id="pdfInput" accept=".pdf,application/pdf" style="display:none;">
        <div style="font-size:28px;color:var(--blue);">⬆️</div>
        <div id="fileLabel" style="font-weight:bold;margin-top:8px;">برای انتخاب فایل PDF اینجا کلیک کنید</div>
        <div style="font-size:12px;color:var(--muted);margin-top:4px;">پشتیبانی از فایل‌های PDF استاندارد و غیررمزدار — فایل‌ها پس از پردازش بلافاصله پاک می‌شوند</div>
      </div>

      <div class="pages-box" id="pagesBox">
        <label for="pagesInput" style="font-weight:bold;font-size:14px;">شماره صفحه‌هایی که باید حذف شوند (مثال: 2,4,7-9):</label>
        <input type="text" name="pages" id="pagesInput" placeholder="مثلاً: 1, 3-5">
      </div>

      <button type="submit" class="btn-main" id="submitBtn">▶ شروع تبدیل به تصویر</button>
    </form>

    <div class="status-box" id="statusBox">
      <div id="statusText">نوار پیشرفت و وضعیت پردازش — آماده انجام عملیات؛ لطفاً یک فایل PDF انتخاب کنید.</div>
      <div class="progress-row">
        <div class="progress-wrap">
          <div class="progress-fill" id="progressFill"></div>
        </div>
        <div class="progress-percent" id="progressPercent">0%</div>
      </div>
    </div>
  </div>

<script>
  const cards = document.querySelectorAll('.card');
  const modeInput = document.getElementById('modeInput');
  const submitBtn = document.getElementById('submitBtn');
  const pagesBox = document.getElementById('pagesBox');
  const dropzone = document.getElementById('dropzone');
  const pdfInput = document.getElementById('pdfInput');
  const fileLabel = document.getElementById('fileLabel');
  const statusText = document.getElementById('statusText');
  const progressFill = document.getElementById('progressFill');
  const progressPercent = document.getElementById('progressPercent');
  const form = document.getElementById('pdfForm');

  function setProgressState(state) {
    progressFill.classList.remove('running', 'done', 'err');
    progressFill.style.marginRight = '0%';
    if (state === 'running') {
      progressFill.classList.add('running');
      progressPercent.textContent = 'در حال اجرا';
      progressPercent.style.color = 'var(--blue)';
    } else if (state === 'done') {
      progressFill.classList.add('done');
      progressFill.style.width = '100%';
      progressPercent.textContent = '100%';
      progressPercent.style.color = 'var(--teal)';
    } else if (state === 'err') {
      progressFill.classList.add('err');
      progressFill.style.width = '100%';
      progressPercent.textContent = 'خطا';
      progressPercent.style.color = 'var(--danger)';
    } else {
      progressFill.style.width = '0%';
      progressPercent.textContent = '0%';
      progressPercent.style.color = 'var(--blue)';
    }
  }

  cards.forEach(card => {
    card.addEventListener('click', () => {
      cards.forEach(c => c.classList.remove('active'));
      card.classList.add('active');
      const mode = card.dataset.mode;
      modeInput.value = mode;
      submitBtn.textContent = '▶ ' + card.dataset.btn;
      pagesBox.style.display = mode === 'remove' ? 'block' : 'none';
    });
  });

  dropzone.addEventListener('click', () => pdfInput.click());
  pdfInput.addEventListener('change', () => {
    if (pdfInput.files.length > 0) {
      fileLabel.textContent = 'فایل انتخاب‌شده: ' + pdfInput.files[0].name;
      setProgressState('idle');
      statusText.textContent = 'فایل آماده پردازش است. دکمه شروع را بزنید.';
    }
  });

  form.addEventListener('submit', async (e) => {
    e.preventDefault();
    if (!pdfInput.files.length) {
      setProgressState('err');
      statusText.innerHTML = '<span class="error">ابتدا یک فایل PDF انتخاب کنید.</span>';
      return;
    }

    submitBtn.disabled = true;
    setProgressState('running');
    statusText.textContent = 'در حال آپلود و پردازش فایل... لطفاً صبر کنید.';

    const formData = new FormData(form);
    try {
      const res = await fetch('/process', { method: 'POST', body: formData });
      if (!res.ok) {
        const errData = await res.json().catch(() => ({ error: 'خطا در پردازش فایل.' }));
        throw new Error(errData.error || 'خطا در پردازش فایل.');
      }

      const disposition = res.headers.get('Content-Disposition') || '';
      const match = disposition.match(/filename="?([^"]+)"?/);
      const filename = match ? match[1] : 'output_file';

      const blob = await res.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);

      setProgressState('done');
      statusText.innerHTML = '<span class="success">عملیات با موفقیت انجام شد، فایل دانلود شد و اطلاعات موقت از سرور پاک شدند.</span>';
    } catch (err) {
      setProgressState('err');
      statusText.innerHTML = '<span class="error">خطا: ' + err.message + '</span>';
    } finally {
      submitBtn.disabled = false;
    }
  });
</script>
</body>
</html>
"""


@app.route("/", methods=["GET"])
def index():
    return render_template_string(HTML_TEMPLATE)


@app.route("/process", methods=["POST"])
def process_file():
    work_dir = tempfile.mkdtemp(prefix="pdfpro_")

    @after_this_request
    def cleanup(response):
        _safe_remove_tree(work_dir)
        return response

    try:
        uploaded = request.files.get("pdf_file")
        if not uploaded or not uploaded.filename:
            return jsonify({"error": "فایل PDF ارسال نشده است."}), 400

        mode = request.form.get("mode", "images")
        pages_text = request.form.get("pages", "")
        input_pdf = os.path.join(work_dir, "input.pdf")
        uploaded.save(input_pdf)

        output_file, download_name = run_pdf_job(mode, input_pdf, work_dir, pages_text)
        return send_file(output_file, as_attachment=True, download_name=download_name)

    except Exception as exc:
        traceback.print_exc()
        _safe_remove_tree(work_dir)
        return jsonify({"error": str(exc)}), 400


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5050, debug=False)
