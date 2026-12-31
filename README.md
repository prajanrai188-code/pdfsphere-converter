---
title: PDFSphere Converter
emoji: 📄
colorFrom: blue
colorTo: indigo
sdk: docker
app_port: 7860
pinned: false
---

# PDFSphere LibreOffice Conversion API (Free Docker Server)

Desktop-grade **Word / Excel / PowerPoint ↔ PDF** conversion powered by free open-source tools:
- **LibreOffice (`soffice --headless`)** for Word/Excel/PPT → PDF
- **`pdf2docx`** for PDF → Word (`.docx`)
- **`pdfplumber` + `openpyxl`** for PDF → Excel (`.xlsx`)
- **`PyMuPDF` + `python-pptx`** for PDF → PowerPoint (`.pptx`)

## Endpoints
- `GET /health`
- `POST /api/v1/word-to-pdf`
- `POST /api/v1/excel-to-pdf`
- `POST /api/v1/powerpoint-to-pdf`
- `POST /api/v1/pdf-to-word`
- `POST /api/v1/pdf-to-excel`
- `POST /api/v1/pdf-to-powerpoint`

Files are processed inside a temporary directory and deleted immediately after each response completes.
