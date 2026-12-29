import io
import os
import re
import zipfile
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
from pydantic import BaseModel
from docx import Document
from bs4 import BeautifulSoup, NavigableString

app = FastAPI(title="AlifboKonvert API", version="2.0.0")

# Frontend (index.html) dan so'rovlar o'tishi uchun CORS ruxsati
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# ================= ALIFBO QOIDALARI =================

APOSTROPHE_RE = r"['‘’`ʻʼ]"

CYR_TO_NEW_MAP = {
    "А": "A", "а": "a", "Б": "B", "б": "b", "В": "V", "в": "v",
    "Г": "G", "г": "g", "Д": "D", "д": "d", "Е": "E", "е": "e",
    "Ё": "Yo", "ё": "yo", "Ж": "J", "ж": "j", "З": "Z", "з": "z",
    "И": "I", "и": "i", "Й": "Y", "й": "y", "К": "K", "к": "k",
    "Л": "L", "л": "l", "М": "M", "м": "m", "Н": "N", "н": "n",
    "О": "O", "о": "o", "П": "P", "п": "p", "Р": "R", "р": "r",
    "С": "S", "с": "s", "Т": "T", "т": "t", "У": "U", "у": "u",
    "Ф": "F", "ф": "f", "Х": "X", "х": "x", "Ц": "Ts", "ц": "ts",
    "Ч": "Ç", "ч": "ç", "Ш": "Ş", "ш": "ş", "Ъ": "’", "ъ": "’",
    "Ь": "", "ь": "", "Э": "E", "э": "e", "Ю": "Yu", "ю": "yu",
    "Я": "Ya", "я": "ya", "Ў": "Ö", "ў": "ö", "Қ": "Q", "қ": "q",
    "Ғ": "Ğ", "ғ": "ğ", "Ҳ": "H", "ҳ": "h"
}

TEXT_EXTS = {
    ".txt", ".md", ".csv", ".tsv", ".json", ".yaml", ".yml",
    ".ini", ".cfg", ".conf", ".log", ".sql", ".srt", ".vtt",
    ".py", ".js", ".ts", ".css", ".env", ".rtf"
}
HTML_LIKE_EXTS = {".html", ".htm", ".xml", ".xhtml", ".svg"}


def old_to_new_latin(text: str, fix_quotes: bool = True) -> str:
    if not text:
        return ""
    res = re.sub(f"O{APOSTROPHE_RE}", "Ö", text)
    res = re.sub(f"o{APOSTROPHE_RE}", "ö", res)
    res = re.sub(f"G{APOSTROPHE_RE}", "Ğ", res)
    res = re.sub(f"g{APOSTROPHE_RE}", "ğ", res)
    res = res.replace("SH", "Ş").replace("Sh", "Ş").replace("sh", "ş")
    res = res.replace("CH", "Ç").replace("Ch", "Ç").replace("ch", "ç")
    if fix_quotes:
        res = res.replace("«", "“").replace("»", "”")
    return res


def cyrillic_to_new_latin(text: str, fix_quotes: bool = True) -> str:
    if not text:
        return ""
    text = re.sub(r"(^|[\s\W])Е", r"\1Ye", text)
    text = re.sub(r"(^|[\s\W])е", r"\1ye", text)
    res = "".join(CYR_TO_NEW_MAP.get(ch, ch) for ch in text)
    if fix_quotes:
        res = res.replace("«", "“").replace("»", "”")
    return res


def convert_text_logic(text: str, from_cyrillic: bool = False, fix_quotes: bool = True) -> str:
    return cyrillic_to_new_latin(text, fix_quotes) if from_cyrillic else old_to_new_latin(text, fix_quotes)


def convert_html_logic(html_text: str, from_cyrillic: bool = False, fix_quotes: bool = True) -> str:
    soup = BeautifulSoup(html_text, "html.parser")
    skip_tags = {"script", "style", "noscript", "code", "pre", "textarea"}
    for element in soup.descendants:
        if isinstance(element, NavigableString):
            if element.parent and element.parent.name not in skip_tags:
                if element.strip():
                    element.replace_with(
                        convert_text_logic(str(element), from_cyrillic, fix_quotes)
                    )
    return str(soup)


def convert_docx_bytes(data: bytes, from_cyrillic: bool = False, fix_quotes: bool = True) -> bytes:
    doc = Document(io.BytesIO(data))
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            if run.text:
                run.text = convert_text_logic(run.text, from_cyrillic, fix_quotes)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        if run.text:
                            run.text = convert_text_logic(run.text, from_cyrillic, fix_quotes)
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


def is_binary_bytes(data: bytes) -> bool:
    if not data:
        return False
    # Null-bayt bor bo'lsa, odatda binar fayl (rasm, audio, video, exe...)
    return b"\x00" in data[:4096]


def decode_text(data: bytes) -> tuple[str, str]:
    for enc in ("utf-8", "utf-8-sig", "cp1251", "latin-1"):
        try:
            return data.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace"), "utf-8"


def convert_any_bytes(filename: str, data: bytes, from_cyrillic: bool, fix_quotes: bool) -> bytes:
    ext = os.path.splitext(filename.lower())[1]

    if ext == ".docx":
        return convert_docx_bytes(data, from_cyrillic, fix_quotes)

    if ext in HTML_LIKE_EXTS:
        text, enc = decode_text(data)
        target_enc = enc if enc != "latin-1" else "utf-8"
        return convert_html_logic(text, from_cyrillic, fix_quotes).encode(target_enc)

    if ext == ".zip":
        in_buf = io.BytesIO(data)
        out_buf = io.BytesIO()
        with zipfile.ZipFile(in_buf, "r") as zin, zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                item_data = zin.read(item.filename)
                if item.is_dir():
                    zout.writestr(item, item_data)
                    continue
                converted_item = convert_any_bytes(item.filename, item_data, from_cyrillic, fix_quotes)
                zout.writestr(item.filename, converted_item)
        return out_buf.getvalue()

    if ext in TEXT_EXTS or not is_binary_bytes(data):
        text, _ = decode_text(data)
        return convert_text_logic(text, from_cyrillic, fix_quotes).encode("utf-8")

    # Binar fayl (rasm, audio, video, pdf...) — o'zgarishsiz qaytariladi
    return data


# ================= API MODELLARI =================

class TextRequest(BaseModel):
    text: str
    from_cyrillic: bool = False
    fix_quotes: bool = True


# ================= ENDPOINTLAR =================

@app.get("/")
def root():
    return {"status": "ok", "service": "AlifboKonvert API", "version": "2.0.0"}


# 1. Oddiy matnni o'girish
@app.post("/api/convert-text")
def api_convert_text(payload: TextRequest):
    converted = convert_text_logic(payload.text, payload.from_cyrillic, payload.fix_quotes)
    return {
        "original_length": len(payload.text),
        "converted_text": converted
    }


# 2. HTML kodni teglarga tegmasdan o'girish
@app.post("/api/convert-html")
def api_convert_html(payload: TextRequest):
    converted_html = convert_html_logic(payload.text, payload.from_cyrillic, payload.fix_quotes)
    return {"converted_html": converted_html}


# 3. DOCX (Word) faylni formatini buzmasdan o'girish
@app.post("/api/convert-docx")
async def api_convert_docx(
    file: UploadFile = File(...),
    from_cyrillic: bool = Form(False),
    fix_quotes: bool = Form(True)
):
    if not file.filename.lower().endswith(".docx"):
        raise HTTPException(status_code=400, detail="Faqat .docx formatidagi fayllar qabul qilinadi.")

    content = await file.read()
    out_bytes = convert_docx_bytes(content, from_cyrillic, fix_quotes)

    return StreamingResponse(
        io.BytesIO(out_bytes),
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f'attachment; filename="yangi_{file.filename}"'}
    )


# 4. TXT faylni o'girish
@app.post("/api/convert-txt")
async def api_convert_txt(
    file: UploadFile = File(...),
    from_cyrillic: bool = Form(False),
    fix_quotes: bool = Form(True)
):
    content = await file.read()
    text, _ = decode_text(content)
    converted = convert_text_logic(text, from_cyrillic, fix_quotes)

    return StreamingResponse(
        io.BytesIO(converted.encode("utf-8")),
        media_type="text/plain; charset=utf-8",
        headers={"Content-Disposition": f'attachment; filename="yangi_{file.filename}"'}
    )


# 5. ZIP (butun sayt papkasi) ni o'girib, ZIP qilib qaytarish
@app.post("/api/convert-zip")
async def api_convert_zip(
    file: UploadFile = File(...),
    from_cyrillic: bool = Form(False),
    fix_quotes: bool = Form(True)
):
    if not file.filename.lower().endswith(".zip"):
        raise HTTPException(status_code=400, detail="Faqat .zip formatidagi fayllar qabul qilinadi.")

    content = await file.read()
    out_bytes = convert_any_bytes(file.filename, content, from_cyrillic, fix_quotes)

    return StreamingResponse(
        io.BytesIO(out_bytes),
        media_type="application/zip",
        headers={"Content-Disposition": f'attachment; filename="yangi_{file.filename}"'}
    )


# 6. ISTALGAN FORMATDAGI FAYLNI QABUL QILISH
@app.post("/api/convert-any")
async def api_convert_any(
    file: UploadFile = File(...),
    from_cyrillic: bool = Form(False),
    fix_quotes: bool = Form(True)
):
    content = await file.read()
    filename = file.filename or "fayl"
    ext = os.path.splitext(filename.lower())[1]

    out_bytes = convert_any_bytes(filename, content, from_cyrillic, fix_quotes)

    if ext == ".docx":
        media_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    elif ext == ".zip":
        media_type = "application/zip"
    else:
        media_type = "application/octet-stream"

    return StreamingResponse(
        io.BytesIO(out_bytes),
        media_type=media_type,
        headers={"Content-Disposition": f'attachment; filename="yangi_{filename}"'}
    )