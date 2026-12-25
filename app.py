import os
import glob
import uuid
from flask import Flask, request, jsonify, send_file, render_template_string
from PIL import Image
import docx2pdf
import pythoncom

app = Flask(__name__)

# Папки для входящих и готовых файлов (создадутся сами, если их нет)
UPLOAD_DIR = "uploads"
CONVERTED_DIR = "converted"
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(CONVERTED_DIR, exist_ok=True)

# Разрешённые пары: исходный формат -> целевой формат
ALLOWED = {
    ("png", "jpeg"),
    ("png", "jpg"),
    ("jpg", "png"),
    ("jpeg", "png"),
    ("docx", "pdf"),
}

# Простая HTML-страница с формой загрузки (менять код ниже не нужно)
PAGE = """
<h2>Конвертер файлов (учебный REST API)</h2>
<form id="f">
  <input type="file" id="file" required><br><br>
  <label>Конвертировать в:</label>
  <select id="fmt">
    <option value="jpeg">JPEG</option>
    <option value="png">PNG</option>
    <option value="pdf">PDF</option>
  </select><br><br>
  <button type="submit">Конвертировать</button>
</form>
<h3>Ответ API:</h3>
<pre id="out"></pre>
<div id="link"></div>
<script>
  document.getElementById('f').addEventListener('submit', async (e) => {
    e.preventDefault();
    const fd = new FormData();
    fd.append('file', document.getElementById('file').files[0]);
    fd.append('target_format', document.getElementById('fmt').value);
    const r = await fetch('/convert', { method: 'POST', body: fd });
    const data = await r.json();
    document.getElementById('out').textContent = JSON.stringify(data, null, 2);
    document.getElementById('link').innerHTML = data.download_url
      ? '<a href="' + data.download_url + '">⬇ Скачать результат</a>' : '';
  });
</script>
"""

@app.route("/")
def index():
    return render_template_string(PAGE)

@app.route("/convert", methods=["POST"])
def convert():
    # 1. Проверили, что файл вообще прислали
    if "file" not in request.files:
        return jsonify({"status": "error", "message": "Файл не загружен"}), 400
    f = request.files["file"]
    if f.filename == "":
        return jsonify({"status": "error", "message": "Не выбран файл"}), 400

    # 2. Определили расширение исходника и целевой формат
    ext_in = f.filename.rsplit(".", 1)[-1].lower()
    target = request.form.get("target_format", "").lower()

    # 3. Проверили, что такая пара форматов поддерживается
    if (ext_in, target) not in ALLOWED:
        return jsonify({
            "status": "error",
            "message": f"Не поддерживается: {ext_in} -> {target}. "
                       f"Можно: PNG<->JPEG, DOCX->PDF"
        }), 400

    # 4. Сохранили входной файл под уникальным id
    task_id = uuid.uuid4().hex[:12]
    in_path = os.path.join(UPLOAD_DIR, f"{task_id}.{ext_in}")
    f.save(in_path)

    # 5. Конвертируем в зависимости от типа
    try:
        if ext_in in ("png", "jpg", "jpeg"):
            out_ext = "jpg" if target in ("jpeg", "jpg") else "png"
            out_path = os.path.join(CONVERTED_DIR, f"{task_id}.{out_ext}")
            img = Image.open(in_path)
            # JPEG не поддерживает прозрачность, поэтому переводим в RGB
            if out_ext == "jpg":
                img = img.convert("RGB")
            img.save(out_path)
        elif ext_in == "docx" and target == "pdf":
            out_path = os.path.join(CONVERTED_DIR, f"{task_id}.pdf")
            pythoncom.CoInitialize()   # "будим" COM в этом потоке
            try:
                docx2pdf.convert(in_path, out_path)
            finally:
                pythoncom.CoUninitialize()
        else:
            return jsonify({"status": "error", "message": "Неизвестный формат"}), 400
    except Exception as e:
        return jsonify({"status": "error", "message": f"Ошибка конвертации: {e}"}), 500

    # 6. Всё ок — возвращаем id и ссылку на скачивание
    return jsonify({
        "status": "done",
        "task_id": task_id,
        "download_url": f"/download/{task_id}"
    })

@app.route("/download/<task_id>")
def download(task_id):
    # Ищем готовый файл с этим id в папке converted
    matches = glob.glob(os.path.join(CONVERTED_DIR, f"{task_id}.*"))
    if not matches:
        return jsonify({"status": "error", "message": "Файл не найден"}), 404
    return send_file(matches[0], as_attachment=True)

if __name__ == "__main__":
    app.run(debug=True)