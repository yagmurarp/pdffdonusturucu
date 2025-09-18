from flask import Flask, render_template, request, send_file, redirect, url_for, flash
import os
import io
import pandas as pd
import pdfplumber
from docx import Document
from PyPDF2 import PdfReader
from werkzeug.utils import secure_filename

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "dev-secret")  # for flash messages

UPLOAD_DIR = os.environ.get("UPLOAD_DIR", "/tmp/uploads")
os.makedirs(UPLOAD_DIR, exist_ok=True)

def save_upload(file_storage):
    filename = secure_filename(file_storage.filename)
    path = os.path.join(UPLOAD_DIR, filename)
    file_storage.save(path)
    return path, filename

@app.route("/")
def index():
    return render_template("index.html")

@app.post("/pdf-to-word")
def pdf_to_word():
    if "file" not in request.files or request.files["file"].filename == "":
        flash("PDF dosyası seçmedin 🙈")
        return redirect(url_for("index"))
    file = request.files["file"]
    pdf_path, filename = save_upload(file)

    # Basit PDF->DOCX: satır metinlerini sayfa sayfa docx'e yaz
    doc = Document()
    try:
        with pdfplumber.open(pdf_path) as pdf:
            for i, page in enumerate(pdf.pages, 1):
                text = page.extract_text() or ""
                doc.add_paragraph(text if text.strip() else f"(Sayfa {i}: metin bulunamadı)")
    except Exception:
        # fallback: PyPDF2 metin çıkarımı
        try:
            reader = PdfReader(pdf_path)
            for i, page in enumerate(reader.pages, 1):
                text = page.extract_text() or ""
                doc.add_paragraph(text if text.strip() else f"(Sayfa {i}: metin bulunamadı)")
        except Exception as e:
            flash(f"Dönüşüm hata verdi: {e}")
            return redirect(url_for("index"))

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    outname = os.path.splitext(filename)[0] + ".docx"
    return send_file(output, as_attachment=True, download_name=outname)

@app.post("/pdf-to-excel")
def pdf_to_excel():
    if "file" not in request.files or request.files["file"].filename == "":
        flash("PDF dosyası seçmedin 🙈")
        return redirect(url_for("index"))
    file = request.files["file"]
    pdf_path, filename = save_upload(file)

    # Basit tablo çıkarımı: tüm sayfalardaki tabloları ardışık sayfalara yaz
    writer_buf = io.BytesIO()
    with pd.ExcelWriter(writer_buf, engine="openpyxl") as writer:
        sheet_idx = 1
        try:
            with pdfplumber.open(pdf_path) as pdf:
                found_any = False
                for page in pdf.pages:
                    tables = page.extract_tables() or []
                    for t in tables:
                        found_any = True
                        df = pd.DataFrame(t)
                        df.to_excel(writer, index=False, sheet_name=f"Sayfa{sheet_idx}")
                        sheet_idx += 1
                if not found_any:
                    # Tablolar yoksa her sayfanın metnini dökelim
                    texts = []
                    for i, page in enumerate(pdf.pages, 1):
                        texts.append({"sayfa": i, "metin": page.extract_text() or ""})
                    df = pd.DataFrame(texts)
                    df.to_excel(writer, index=False, sheet_name="Metin")
        except Exception as e:
            # Hata durumunda kullanıcıyı bilgilendir
            df = pd.DataFrame([{"hata": str(e)}])
            df.to_excel(writer, index=False, sheet_name="Hata")

    writer_buf.seek(0)
    outname = os.path.splitext(filename)[0] + ".xlsx"
    return send_file(writer_buf, as_attachment=True, download_name=outname)

@app.post("/excel-to-word")
def excel_to_word():
    if "file" not in request.files or request.files["file"].filename == "":
        flash("Excel dosyası seçmedin 🙈")
        return redirect(url_for("index"))
    file = request.files["file"]
    xls_path, filename = save_upload(file)

    # Excel tüm sayfaları sırayla dokümana paragraf paragraf yaz
    doc = Document()
    try:
        xls = pd.ExcelFile(xls_path)
        for sheet in xls.sheet_names:
            doc.add_heading(sheet, level=1)
            df = xls.parse(sheet)
            # Basit tablo dökümü
            doc.add_paragraph(df.to_string(index=False))
            doc.add_page_break()
    except Exception as e:
        doc.add_paragraph(f"Dönüşüm sırasında hata: {e}")

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    outname = os.path.splitext(filename)[0] + ".docx"
    return send_file(output, as_attachment=True, download_name=outname)

if __name__ == "__main__":
    import os
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)
