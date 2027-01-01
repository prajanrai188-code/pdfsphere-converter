import os
import shutil
import subprocess
import tempfile
from flask import Flask, jsonify, request, send_file

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB max upload


def _cleanup(path: str) -> None:
    try:
        shutil.rmtree(path, ignore_errors=True)
    except Exception:
        pass


def _office_to_pdf(file_storage, out_name: str):
    workdir = tempfile.mkdtemp(prefix="pdfsphere_")
    try:
        in_path = os.path.join(workdir, file_storage.filename or "input")
        file_storage.save(in_path)

        subprocess.run(
            [
                "soffice",
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                workdir,
                in_path,
            ],
            check=True,
            timeout=120,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )

        base = os.path.splitext(os.path.basename(in_path))[0]
        pdf_path = os.path.join(workdir, f"{base}.pdf")
        if not os.path.exists(pdf_path):
            return jsonify({"error": "Conversion output not generated"}), 500

        with open(pdf_path, "rb") as f:
            data = f.read()

        out_path = os.path.join(workdir, out_name)
        with open(out_path, "wb") as f:
            f.write(data)

        resp = send_file(
            out_path,
            mimetype="application/pdf",
            as_attachment=True,
            download_name=out_name,
        )
        resp.call_on_close(lambda: _cleanup(workdir))
        return resp
    except Exception as exc:
        _cleanup(workdir)
        return jsonify({"error": str(exc)}), 500


@app.get("/health")
def health():
    return jsonify({"status": "ok", "service": "PDFSphere Conversion API"})


@app.post("/api/v1/word-to-pdf")
def word_to_pdf():
    f = request.files.get("file")
    if not f:
        return jsonify({"error": "Missing file"}), 400
    base = os.path.splitext(f.filename or "document")[0]
    return _office_to_pdf(f, f"PDFsphere_{base}.pdf")


@app.post("/api/v1/excel-to-pdf")
def excel_to_pdf():
    f = request.files.get("file")
    if not f:
        return jsonify({"error": "Missing file"}), 400
    base = os.path.splitext(f.filename or "workbook")[0]
    return _office_to_pdf(f, f"PDFsphere_{base}.pdf")


@app.post("/api/v1/powerpoint-to-pdf")
def powerpoint_to_pdf():
    f = request.files.get("file")
    if not f:
        return jsonify({"error": "Missing file"}), 400
    base = os.path.splitext(f.filename or "slides")[0]
    return _office_to_pdf(f, f"PDFsphere_{base}.pdf")


@app.post("/api/v1/pdf-to-word")
def pdf_to_word():
    f = request.files.get("file")
    if not f:
        return jsonify({"error": "Missing file"}), 400
    workdir = tempfile.mkdtemp(prefix="pdfsphere_")
    try:
        from pdf2docx import Converter

        in_path = os.path.join(workdir, "input.pdf")
        base = os.path.splitext(f.filename or "document")[0]
        out_name = f"PDFsphere_{base}.docx"
        out_path = os.path.join(workdir, out_name)
        f.save(in_path)

        cv = Converter(in_path)
        cv.convert(out_path)
        cv.close()

        resp = send_file(
            out_path,
            mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            as_attachment=True,
            download_name=out_name,
        )
        resp.call_on_close(lambda: _cleanup(workdir))
        return resp
    except Exception as exc:
        _cleanup(workdir)
        return jsonify({"error": str(exc)}), 500


@app.post("/api/v1/pdf-to-excel")
def pdf_to_excel():
    f = request.files.get("file")
    if not f:
        return jsonify({"error": "Missing file"}), 400
    workdir = tempfile.mkdtemp(prefix="pdfsphere_")
    try:
        import openpyxl
        import pdfplumber

        in_path = os.path.join(workdir, "input.pdf")
        base = os.path.splitext(f.filename or "spreadsheet")[0]
        out_name = f"PDFsphere_{base}.xlsx"
        out_path = os.path.join(workdir, out_name)
        f.save(in_path)

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "PDFSphere"

        with pdfplumber.open(in_path) as pdf:
            for page in pdf.pages:
                tables = page.extract_tables() or []
                if tables:
                    for table in tables:
                        for row in table:
                            ws.append([cell or "" for cell in row])
                        ws.append([])
                else:
                    text = page.extract_text() or ""
                    for line in text.splitlines():
                        ws.append([line])

        wb.save(out_path)
        resp = send_file(
            out_path,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name=out_name,
        )
        resp.call_on_close(lambda: _cleanup(workdir))
        return resp
    except Exception as exc:
        _cleanup(workdir)
        return jsonify({"error": str(exc)}), 500


@app.post("/api/v1/pdf-to-powerpoint")
def pdf_to_powerpoint():
    f = request.files.get("file")
    if not f:
        return jsonify({"error": "Missing file"}), 400
    workdir = tempfile.mkdtemp(prefix="pdfsphere_")
    try:
        import fitz  # PyMuPDF
        from pptx import Presentation
        from pptx.util import Inches

        in_path = os.path.join(workdir, "input.pdf")
        base = os.path.splitext(f.filename or "presentation")[0]
        out_name = f"PDFsphere_{base}.pptx"
        out_path = os.path.join(workdir, out_name)
        f.save(in_path)

        doc = fitz.open(in_path)
        prs = Presentation()
        blank = prs.slide_layouts[6]

        for page in doc:
            pix = page.get_pixmap(dpi=150)
            img_path = os.path.join(workdir, f"page_{page.number}.png")
            pix.save(img_path)

            prs.slide_width = Inches(page.rect.width / 72.0)
            prs.slide_height = Inches(page.rect.height / 72.0)
            slide = prs.slides.add_slide(blank)
            slide.shapes.add_picture(
                img_path, 0, 0, width=prs.slide_width, height=prs.slide_height
            )

        doc.close()
        prs.save(out_path)

        resp = send_file(
            out_path,
            mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            as_attachment=True,
            download_name=out_name,
        )
        resp.call_on_close(lambda: _cleanup(workdir))
        return resp
    except Exception as exc:
        _cleanup(workdir)
        return jsonify({"error": str(exc)}), 500


@app.post("/api/v1/compress-pdf")
def compress_pdf():
    f = request.files.get("file")
    if not f:
        return jsonify({"error": "Missing file"}), 400

    workdir = tempfile.mkdtemp(prefix="pdfsphere_compress_")
    try:
        in_path = os.path.join(workdir, "input.pdf")
        base = os.path.splitext(f.filename or "document")[0]
        out_name = f"PDFsphere_Compressed_{base}.pdf"
        out_path = os.path.join(workdir, out_name)
        f.save(in_path)

        orig_size = os.path.getsize(in_path)

        # Parse custom adjuster parameters safely
        try:
            dpi = int(float(request.form.get("dpi", "96")))
        except ValueError:
            dpi = 96
        dpi = max(40, min(300, dpi))

        try:
            quality = int(float(request.form.get("quality", "50")))
        except ValueError:
            quality = 50
        quality = max(10, min(95, quality))

        level = (request.form.get("level", "custom") or "custom").lower()
        if level == "extreme":
            pdf_settings = "/screen"
            dpi = min(dpi, 72)
            quality = min(quality, 35)
        elif level == "recommended":
            pdf_settings = "/ebook"
            dpi = min(dpi, 120)
            quality = min(quality, 55)
        elif level == "low":
            pdf_settings = "/printer"
            dpi = min(dpi, 150)
            quality = min(quality, 75)
        else:
            pdf_settings = "/ebook"

        cmd_with_out = [
            "gs",
            "-sDEVICE=pdfwrite",
            "-dCompatibilityLevel=1.4",
            f"-dPDFSETTINGS={pdf_settings}",
            "-dNOPAUSE",
            "-dQUIET",
            "-dBATCH",
            "-dSAFER",
            "-dDetectDuplicateImages=true",
            "-dCompressFonts=true",
            "-dSubsetFonts=true",
            "-dColorImageDownsampleType=/Bicubic",
            f"-dColorImageResolution={dpi}",
            "-dGrayImageDownsampleType=/Bicubic",
            f"-dGrayImageResolution={dpi}",
            "-dMonoImageDownsampleType=/Subsample",
            f"-dMonoImageResolution={max(dpi, 150)}",
            "-dDownsampleColorImages=true",
            "-dDownsampleGrayImages=true",
            "-dDownsampleMonoImages=true",
            f"-dJPEGQ={quality}",
            f"-sOutputFile={out_path}",
            in_path,
        ]

        subprocess.run(
            cmd_with_out,
            check=True,
            timeout=120,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )

        # Fallback: also try PyMuPDF garbage collection + deflate if needed
        best_path = out_path if os.path.exists(out_path) and os.path.getsize(out_path) > 0 else in_path
        best_size = os.path.getsize(best_path)

        try:
            import fitz

            mupdf_path = os.path.join(workdir, "mupdf_out.pdf")
            doc = fitz.open(in_path)
            doc.save(
                mupdf_path,
                garbage=4,
                deflate=True,
                clean=True,
                deflate_images=True,
                deflate_fonts=True,
            )
            doc.close()
            if os.path.exists(mupdf_path) and 0 < os.path.getsize(mupdf_path) < best_size:
                best_path = mupdf_path
                best_size = os.path.getsize(mupdf_path)
        except Exception:
            pass

        # Never return a file larger than the original
        if best_size >= orig_size:
            best_path = in_path
            best_size = orig_size

        resp = send_file(
            best_path,
            mimetype="application/pdf",
            as_attachment=True,
            download_name=out_name,
        )
        resp.headers["X-Original-Size"] = str(orig_size)
        resp.headers["X-Compressed-Size"] = str(best_size)
        resp.call_on_close(lambda: _cleanup(workdir))
        return resp
    except Exception as exc:
        _cleanup(workdir)
        return jsonify({"error": str(exc)}), 500


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 7860)))
