import datetime
import importlib.util
import io
import os
import re
import tempfile
import traceback
import struct
import zipfile
import zlib
from urllib.parse import urljoin

import numpy as np
import pandas as pd
import requests
from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont, ImageOps
import streamlit as st
from bs4 import BeautifulSoup

try:
    import pdfplumber
except Exception as e:
    pdfplumber = None
    PDF_IMPORT_ERROR = str(e)

try:
    from pdf2docx import Converter
except Exception as e:
    Converter = None
    PDF2DOCX_ERROR = str(e)

try:
    from docx import Document
except Exception as e:
    Document = None
    DOCX_ERROR = str(e)

try:
    import pymupdf as fitz
except Exception:
    try:
        import fitz
    except Exception:
        fitz = None

try:
    import pypdfium2 as pdfium
except Exception as e:
    pdfium = None
    PDFIUM_ERROR = str(e)

try:
    import cv2
except Exception as e:
    cv2 = None
    CV2_ERROR = str(e)

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/124.0 Safari/537.36",
    "Accept": "text/html,application/pdf,*/*",
}
DEFAULT_URL = "Hello yaha link Paste karo"


def fetch(url, timeout=60):
    r = requests.get(url, headers=HEADERS, timeout=timeout, verify=False)
    r.raise_for_status()
    return r


def get_notice_info(url):
    html = fetch(url).text
    soup = BeautifulSoup(html, "html.parser")

    title = ""
    for h1 in soup.find_all("h1"):
        t = h1.get_text(strip=True)
        if t and t.lower() != "notice viewer" and "college" not in t.lower():
            title = t
            break

    m = re.search(r"Published on\s+([^\n<]+)", soup.get_text("\n"))
    date = m.group(1).strip() if m else ""

    pdf_url = ""
    found = re.findall(r"""["'(=\s]([^"'\s()<>]*?/media/notices/[^"'\s()<>]*?\.pdf)""", html, flags=re.I)
    if found:
        pdf_url = urljoin(url, found[0])
    else:
        for tag, attr in (("a", "href"), ("iframe", "src"), ("embed", "src"), ("object", "data")):
            for el in soup.find_all(tag):
                link = el.get(attr, "")
                if ".pdf" in link.lower() and "/static/images/" not in link.lower():
                    pdf_url = urljoin(url, link)
                    break
            if pdf_url:
                break
    return {"title": title, "date": date, "page_url": url, "pdf_url": pdf_url}


def _norm(x):
    return re.sub(r"[^a-z0-9\u0900-\u097f]", "", str(x).lower())


def std_header(h):
    """Alag-alag PDF ke header ko ek jaise naam do, taki combine karne par data ek hi column me aaye."""
    n = _norm(h)
    if not n:
        return ""
    if n in ("sno", "srno", "slno", "serialno", "serialnumber", "sr", "sl", "no", "क्र", "क्रमांक", "क्रसं", "क्रम") \
            or n.startswith(("sno", "srno", "slno", "serialno", "क्र")):
        return "S. No."
    if "father" in n or "mother" in n or "guardian" in n or "पिता" in n or "माता" in n:
        return "Father/Mother Name"
    if "name" in n or "नाम" in n:
        return "Student Name"
    if "enrol" in n or "enrl" in n:
        return "Enrollment No."
    if "roll" in n or "रोल" in n:
        return "Roll No."
    return str(h).strip()


def _is_header_row(row):
    hit = {std_header(c) for c in row}
    return "Student Name" in hit or ("S. No." in hit and len(hit & {"Roll No.", "Enrollment No.", "Father/Mother Name"}) > 0)


def extract_table(pdf_bytes):
    if pdfplumber is None:
        raise RuntimeError(f"pdfplumber import nahi hua: {PDF_IMPORT_ERROR}")
    rows = []
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            # Kuch PDF me text do baar ek ke upar chhapa hota hai (fake bold), jisse TTAANNUU jaisa aata hai.
            # dedupe_chars overlap hue duplicate akshar hata deta hai.
            try:
                page = page.dedupe_chars(tolerance=3)
            except Exception:
                pass  # purana pdfplumber ho to skip (pip install -U pdfplumber)
            tables = page.extract_tables()
            if tables:
                for table in tables:
                    for row in table:
                        rows.append([(c or "").replace("\n", " ").strip() for c in row])
            else:
                for line in (page.extract_text() or "").splitlines():
                    parts = re.split(r"\s{2,}", line.strip())
                    if parts and any(parts):
                        rows.append(parts)

    rows = [r for r in rows if any(c for c in r)]
    if not rows:
        raise RuntimeError("PDF me text/table nahi mili (scanned image PDF ho sakti hai).")

    width = max(len(r) for r in rows)
    rows = [r + [""] * (width - len(r)) for r in rows]

    # Asli header row dhundo (title/college ke naam wali upar ki rows ko chhodo)
    h_idx = next((i for i, r in enumerate(rows[:25]) if _is_header_row(r)), None)
    if h_idx is not None:
        raw = rows[h_idx]
        header = [std_header(c) for c in raw]
        # Agar ek hi table me do column "Father/Mother Name" ban rahe hon (Father alag, Mother alag), to unhe alag naam do
        idx = [i for i, h in enumerate(header) if h == "Father/Mother Name"]
        if len(idx) > 1:
            for i in idx:
                r = _norm(raw[i])
                if "mother" in r or "माता" in r:
                    header[i] = "Mother Name"
                elif "father" in r or "पिता" in r:
                    header[i] = "Father Name"
        body = rows[h_idx + 1:]
    elif rows[0][0].strip().isdigit():
        # Header hai hi nahi, seedha data: pehla column S. No., doosra Student Name maano
        header = ["S. No.", "Student Name"] + [f"Column {i + 1}" for i in range(2, width)]
        body = rows
    else:
        header = [std_header(c) for c in rows[0]]
        body = rows[1:]

    header = [h if h else f"Column {i + 1}" for i, h in enumerate(header)]
    seen, uniq = {}, []
    for h in header:
        seen[h] = seen.get(h, 0) + 1
        uniq.append(h if seen[h] == 1 else f"{h}_{seen[h]}")

    # Har page par dobara aane wali header rows hatao
    hn = [_norm(std_header(c)) for c in header]
    body = [r for r in body if [_norm(std_header(c)) for c in r] != hn]
    return pd.DataFrame(body, columns=uniq)


def add_title(df, title):
    df = df.copy()
    df["Title"] = title
    return df


def to_excel_bytes(df, status_df):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="All Data", index=False)
        status_df.to_excel(writer, sheet_name="Notice Info", index=False)
        for ws in writer.book.worksheets:
            for col in ws.columns:
                longest = max(len(str(c.value)) if c.value is not None else 0 for c in col)
                ws.column_dimensions[col[0].column_letter].width = min(longest + 2, 60)
    return buf.getvalue()


def show_result(frames, status_rows):
    status_df = pd.DataFrame(status_rows)
    st.subheader("Status")
    st.dataframe(status_df, use_container_width=True)
    if not frames:
        st.error("Kisi bhi link/PDF se data nahi mila.")
        return
    big = pd.concat(frames, ignore_index=True).fillna("")
    st.success(f"Total {len(big)} rows, {len(frames)} notice se")
    st.dataframe(big, use_container_width=True)
    st.download_button(
        "⬇️ Excel download karo",
        data=to_excel_bytes(big, status_df),
        file_name="notices_data.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


def safe_name(text, default="notice"):
    return re.sub(r"[^A-Za-z0-9._-]+", "_", text or default).strip("_") or default


def pdf_to_docx_bytes(pdf_bytes):
    """Original PDF jaisa layout rakhte hue PDF ko Word (.docx) me badlo."""
    if Converter is None:
        raise RuntimeError(f"pdf2docx install nahi hai: {PDF2DOCX_ERROR}")
    with tempfile.TemporaryDirectory() as tmp:
        pdf_path = os.path.join(tmp, "in.pdf")
        docx_path = os.path.join(tmp, "out.docx")
        with open(pdf_path, "wb") as f:
            f.write(pdf_bytes)
        cv = Converter(pdf_path)
        try:
            cv.convert(docx_path)
        finally:
            cv.close()
        with open(docx_path, "rb") as f:
            return f.read()


def tables_to_docx_bytes(frames_with_titles):
    """Har notice ki table ko Word table me daalo (title heading ke saath), sab ek hi file me."""
    if Document is None:
        raise RuntimeError(f"python-docx install nahi hai: {DOCX_ERROR}")
    doc = Document()
    for n, (title, df) in enumerate(frames_with_titles):
        if n:
            doc.add_page_break()
        doc.add_heading(title or "Notice", level=1)
        cols = [c for c in df.columns if c != "Title"]
        table = doc.add_table(rows=1, cols=len(cols))
        table.style = "Table Grid"
        for i, c in enumerate(cols):
            table.rows[0].cells[i].text = str(c)
            for p in table.rows[0].cells[i].paragraphs:
                for r in p.runs:
                    r.bold = True
        for _, row in df.iterrows():
            cells = table.add_row().cells
            for i, c in enumerate(cols):
                cells[i].text = str(row[c])
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def make_zip(files):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in files:
            z.writestr(name, data)
    return buf.getvalue()


def download_pdfs_from_links(text):
    """Links se PDF download karo. Return: [(title, pdf_bytes)], status_rows"""
    urls = [u.strip() for u in text.splitlines() if u.strip()]
    pdfs, status = [], []
    bar = st.progress(0.0)
    for i, u in enumerate(urls, 1):
        row = {"Link": u, "Title": "", "Result": ""}
        try:
            info = get_notice_info(u)
            row["Title"] = info["title"]
            if not info["pdf_url"]:
                raise RuntimeError("PDF link nahi mila")
            pdfs.append((info["title"] or f"notice_{i}", fetch(info["pdf_url"]).content))
            row["Result"] = "PDF mil gayi"
        except Exception as e:
            row["Result"] = f"Error: {e}"
        status.append(row)
        bar.progress(i / len(urls))
    return pdfs, status


def convert_and_offer(pdfs, status, zip_name):
    """PDFs ko Word me badlo aur download button do (ek ho to .docx, zyada ho to .zip)."""
    outputs = []
    for title, data in pdfs:
        row = next((r for r in status if r.get("Title") == title or r.get("Link") == title), None)
        try:
            outputs.append((safe_name(title) + ".docx", pdf_to_docx_bytes(data)))
            if row is not None:
                row["Result"] = "Word ban gaya"
        except Exception as e:
            if row is not None:
                row["Result"] = f"Error: {e}"
            else:
                status.append({"Link": title, "Title": title, "Result": f"Error: {e}"})
    st.subheader("Status")
    st.dataframe(pd.DataFrame(status), use_container_width=True)
    DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    if not outputs:
        st.error("Koi Word file nahi bani.")
    elif len(outputs) == 1:
        st.download_button("⬇️ Word download karo", data=outputs[0][1], file_name=outputs[0][0], mime=DOCX_MIME)
    else:
        st.download_button("⬇️ Sab Word files (ZIP) download karo", data=make_zip(outputs),
                           file_name=zip_name, mime="application/zip")



# ======================= SIZE BADLO / FORMAT BADLO =======================
UNITS = {"KB": 1024, "MB": 1024 ** 2, "GB": 1024 ** 3}
MAX_PAD = 200 * 1024 ** 2  # size badhane ki seema (server memory ke liye)
MIME = {
    "pdf": "application/pdf", "jpg": "image/jpeg", "jpeg": "image/jpeg", "png": "image/png",
    "webp": "image/webp", "bmp": "image/bmp", "tiff": "image/tiff", "zip": "application/zip",
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
}


def human(n):
    n = float(n)
    for u in ("B", "KB", "MB", "GB"):
        if n < 1024 or u == "GB":
            return f"{n:.0f} {u}" if u == "B" else f"{n:.2f} {u}"
        n /= 1024


def _open_img(data):
    im = Image.open(io.BytesIO(data))
    im.load()
    return im


def _flatten(im):
    """Transparent image ko safed background par RGB banao (JPG/BMP ke liye)."""
    if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
        im = im.convert("RGBA")
        bg = Image.new("RGB", im.size, (255, 255, 255))
        bg.paste(im, mask=im.split()[3])
        return bg
    return im.convert("RGB")


def _jpeg_bytes(im, q):
    b = io.BytesIO()
    im.save(b, "JPEG", quality=q, optimize=True)
    return b.getvalue()


def _png_bytes(im, quantize=False):
    b = io.BytesIO()
    if quantize:
        if im.mode in ("RGBA", "LA", "P"):
            im = im.convert("RGBA").quantize(colors=256, method=Image.Quantize.FASTOCTREE)
        else:
            im = im.convert("RGB").quantize(colors=256)
    im.save(b, "PNG", optimize=True)
    return b.getvalue()


def _scaled(im, scale):
    if scale == 1.0:
        return im
    return im.resize((max(1, int(im.width * scale)), max(1, int(im.height * scale))), Image.LANCZOS)


def shrink_image(data, fmt, target):
    im = _open_img(data)
    scale = 1.0
    if fmt == "JPEG":
        base = _flatten(im)
        while True:
            cur = _scaled(base, scale)
            lo, hi, best = 5, 95, None
            while lo <= hi:
                mid = (lo + hi) // 2
                out = _jpeg_bytes(cur, mid)
                if len(out) <= target:
                    best, lo = out, mid + 1
                else:
                    hi = mid - 1
            if best:
                return best
            scale *= 0.85
            if min(base.width, base.height) * scale < 24:
                return _jpeg_bytes(cur, 5)
    while True:  # PNG
        cur = _scaled(im, scale)
        out = _png_bytes(cur, False)
        if len(out) <= target:
            return out
        out = _png_bytes(cur, True)
        if len(out) <= target:
            return out
        scale *= 0.9
        if min(im.width, im.height) * scale < 24:
            return out


def pad_jpeg(data, extra):
    pos = 2
    if data[2:4] == b"\xff\xe0":  # JFIF APP0 ke baad comment jodo
        pos = 4 + struct.unpack(">H", data[4:6])[0]
    segs, remaining = bytearray(), extra
    while remaining >= 5:
        p = min(65533, remaining - 4)
        segs += b"\xff\xfe" + struct.pack(">H", p + 2) + bytes(p)
        remaining -= p + 4
    return data[:pos] + bytes(segs) + data[pos:] + bytes(remaining)


def pad_png(data, extra):
    if extra < 20 or data[-12:-8] != b"\x00\x00\x00\x00" or data[-8:-4] != b"IEND":
        return data + bytes(extra)
    payload = b"Padding\x00" + bytes(extra - 12 - 8)
    chunk = struct.pack(">I", len(payload)) + b"tEXt" + payload
    chunk += struct.pack(">I", zlib.crc32(b"tEXt" + payload) & 0xFFFFFFFF)
    return data[:-12] + chunk + data[-12:]


def pad_pdf(data, extra):
    if fitz is not None and extra > 4000:
        try:
            doc = fitz.open(stream=data, filetype="pdf")
            doc.embfile_add("padding.bin", os.urandom(extra - 3000))
            out = doc.tobytes()
            doc.close()
            if len(out) <= len(data) + extra:
                return out + b"\n%" + b"0" * (len(data) + extra - len(out) - 2) if len(data) + extra - len(out) > 2 else out
        except Exception:
            pass
    return data + b"\n%" + b"0" * (extra - 2) if extra > 2 else data + bytes(extra)


def _zip_rebuild(data, media_fn=None):
    zin = zipfile.ZipFile(io.BytesIO(data))
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as zout:
        for item in zin.infolist():
            b = zin.read(item.filename)
            low = item.filename.lower()
            if media_fn and "/media/" in low and low.endswith((".jpg", ".jpeg", ".png")):
                try:
                    b = media_fn(low, b)
                except Exception:
                    pass
            zout.writestr(item.filename, b)
    return buf.getvalue()


def _recompress_media(name, b, scale, q):
    im = _open_img(b)
    cur = _scaled(im, scale)
    if name.endswith(".png"):
        out = _png_bytes(cur, quantize=(scale < 1 or q < 60))
    else:
        out = _jpeg_bytes(_flatten(cur), q)
    return out if len(out) < len(b) else b


def shrink_office(data, target):
    best = _zip_rebuild(data)
    if len(best) <= target:
        return best, "Lossless compress"
    for scale, q in [(1, 85), (1, 70), (.8, 60), (.7, 50), (.6, 40), (.5, 30), (.4, 25), (.3, 20)]:
        out = _zip_rebuild(data, lambda n, b: _recompress_media(n, b, scale, q))
        if len(out) < len(best):
            best = out
        if len(out) <= target:
            return out, f"Andar ki images compress ki (quality {q}, size {int(scale * 100)}%)"
    return best, "images compress karne ke baad bhi target tak nahi pahunch paya"


def pad_office(data, extra):
    zin = zipfile.ZipFile(io.BytesIO(data))

    def build(pad_len):
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as zout:
            for item in zin.infolist():
                b = zin.read(item.filename)
                if item.filename == "[Content_Types].xml" and b'Extension="bin"' not in b and b"<Default " in b:
                    b = b.replace(b"<Default ", b'<Default Extension="bin" ContentType="application/octet-stream"/><Default ', 1)
                zout.writestr(item.filename, b)
            if pad_len is not None:
                zi = zipfile.ZipInfo("customXml/padding.bin")
                zi.compress_type = zipfile.ZIP_STORED
                zout.writestr(zi, bytes(pad_len))
        return buf.getvalue()

    target = len(data) + extra
    s0, s1 = len(build(None)), len(build(1))
    header = s1 - s0 - 1
    pad_len = max(target - s0 - header, 0)
    return build(pad_len)


def shrink_pdf(data, target):
    best, note = data, ""
    if fitz is not None:
        try:
            doc = fitz.open(stream=data, filetype="pdf")
            out = doc.tobytes(garbage=4, deflate=True, clean=True)
            doc.close()
            if len(out) <= target:
                return out, "Lossless compress (text jaisa ka taisa)"
            if len(out) < len(best):
                best = out
        except Exception:
            pass
    if pdfium is None:
        return best, f"pypdfium2 nahi hai: {PDFIUM_ERROR}"
    pdf = pdfium.PdfDocument(data)
    base = [pdf[i].render(scale=150 / 72).to_pil().convert("RGB") for i in range(len(pdf))]
    for dpi, q in [(150, 75), (120, 60), (100, 50), (80, 40), (60, 30), (50, 25)]:
        imgs = [_scaled(im, dpi / 150) for im in base]
        buf = io.BytesIO()
        imgs[0].save(buf, "PDF", save_all=True, append_images=imgs[1:], quality=q, resolution=dpi)
        out = buf.getvalue()
        if len(out) < len(best):
            best = out
        if len(out) <= target:
            return out, f"Pages image me badal kar compress kiya ({dpi} dpi, quality {q}). Ab text select/copy nahi hoga."
    return best, "bahut compress karne ke baad bhi target tak nahi pahunch paya"


def resize_file(name, data, target):
    """File ko target bytes ke paas laao. Return: (new_bytes, note)"""
    ext = name.rsplit(".", 1)[-1].lower()
    cur = len(data)
    if abs(target - cur) <= 16:
        return data, "Size pehle se hi itna hai"
    if target > cur:
        extra = target - cur
        if extra > MAX_PAD:
            raise RuntimeError(f"Size badhane ki seema {human(MAX_PAD)} hai")
        if ext in ("jpg", "jpeg"):
            return pad_jpeg(data, extra), "Size badhaya (extra bytes jode, quality same)"
        if ext == "png":
            return pad_png(data, extra), "Size badhaya (extra bytes jode, quality same)"
        if ext == "pdf":
            return pad_pdf(data, extra), "Size badhaya (extra bytes jode, content same)"
        if ext in ("docx", "xlsx"):
            return pad_office(data, extra), "Size badhaya (extra data jodkar, content same)"
        raise RuntimeError("Ye file type support nahi hai")
    if ext in ("jpg", "jpeg"):
        return shrink_image(data, "JPEG", target), "Compress kiya"
    if ext == "png":
        return shrink_image(data, "PNG", target), "Compress kiya"
    if ext == "pdf":
        return shrink_pdf(data, target)
    if ext in ("docx", "xlsx"):
        return shrink_office(data, target)
    raise RuntimeError("Ye file type support nahi hai")


IMG_FORMATS = {"JPG": ("JPEG", "jpg"), "PNG": ("PNG", "png"), "WEBP": ("WEBP", "webp"),
               "BMP": ("BMP", "bmp"), "TIFF": ("TIFF", "tiff")}


def convert_image(data, key):
    fmt, _ = IMG_FORMATS[key]
    im = _open_img(data)
    if fmt in ("JPEG", "BMP"):
        im = _flatten(im)
    elif im.mode not in ("RGB", "RGBA", "L", "P"):
        im = im.convert("RGBA")
    buf = io.BytesIO()
    kw = {"quality": 95} if fmt in ("JPEG", "WEBP") else {}
    if fmt in ("JPEG", "PNG"):
        kw["optimize"] = True
    im.save(buf, fmt, **kw)
    return buf.getvalue()


def images_to_pdf(images_bytes):
    imgs = [_flatten(_open_img(b)) for b in images_bytes]
    buf = io.BytesIO()
    imgs[0].save(buf, "PDF", save_all=True, append_images=imgs[1:], resolution=100)
    return buf.getvalue()


def pdf_to_images(pdf_bytes, key, dpi):
    if pdfium is None:
        raise RuntimeError(f"pypdfium2 install nahi hai: {PDFIUM_ERROR}")
    fmt, ext = IMG_FORMATS[key]
    pdf = pdfium.PdfDocument(pdf_bytes)
    out = []
    for i in range(len(pdf)):
        im = pdf[i].render(scale=dpi / 72).to_pil()
        im = _flatten(im) if fmt == "JPEG" else im.convert("RGB")
        buf = io.BytesIO()
        im.save(buf, fmt, **({"quality": 92} if fmt == "JPEG" else {}))
        out.append((i + 1, ext, buf.getvalue()))
    return out


def offer_download(files, zip_name, label="Download karo"):
    """files = [(name, bytes)]. Ek ho to seedha file, zyada ho to ZIP."""
    if not files:
        return
    if len(files) == 1:
        name, data = files[0]
        st.download_button(label, data=data, file_name=name,
                           mime=MIME.get(name.rsplit(".", 1)[-1].lower(), "application/octet-stream"),
                           key=f"dl_{zip_name}_{name}")
    else:
        st.download_button(f"{label} (ZIP, {len(files)} files)", data=make_zip(files), file_name=zip_name,
                           mime="application/zip", key=f"dl_{zip_name}")



# ============================ PASSPORT PHOTO ============================
PHOTO_SIZES = {
    "35 × 45 mm (sabse common)": (35, 45),
    "2 × 2 inch / 51 × 51 mm": (50.8, 50.8),
    "PAN card 25 × 35 mm": (25, 35),
    "Stamp size 20 × 25 mm": (20, 25),
    "33 × 48 mm": (33, 48),
    "Apna size (mm me)": None,
}
PHOTO_BG = {"Safed": "#FFFFFF", "Neela": "#2F6FB5", "Halka grey": "#E6E8EB", "Apna rang": None}
PAPERS = {"4 × 6 inch": (101.6, 152.4), "5 × 7 inch": (127.0, 177.8), "A4": (210.0, 297.0)}


def _flatten_on(im, bg):
    if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
        im = im.convert("RGBA")
        canvas = Image.new("RGB", im.size, bg)
        canvas.paste(im, mask=im.split()[3])
        return canvas
    return im.convert("RGB")


HAS_REMBG = importlib.util.find_spec("rembg") is not None
AI_MODELS = {"Halka aur tez (silueta)": "silueta", "Behtar, par bhaari (u2net_human_seg)": "u2net_human_seg"}


def cutout_simple(img, tol=60):
    """Ek rang ke (plain) background ko hatao. Kinare se shuru karke milte-julte rang ko transparent karta hai.
    Return: (RGBA image, hataye gaye hisse ka fraction)"""
    rgb = img.convert("RGB")
    w, h = rgb.size
    sc = min(1.0, 700 / max(w, h))
    small = rgb.resize((max(1, int(w * sc)), max(1, int(h * sc))), Image.BILINEAR)
    sw, sh = small.size
    arr = np.asarray(small).astype(int)
    border = np.concatenate([arr[:3].reshape(-1, 3), arr[:, :3].reshape(-1, 3), arr[:, -3:].reshape(-1, 3)])
    bgc = np.median(border, axis=0)
    work = small.copy()
    mark = (255, 0, 255)
    seeds = ([(x, 0) for x in range(0, sw, 2)] + [(x, sh - 1) for x in range(0, sw, 2)]
             + [(0, y) for y in range(0, sh, 2)] + [(sw - 1, y) for y in range(0, sh, 2)])
    for xy in seeds:
        px = work.getpixel(xy)
        if px == mark:
            continue
        if sum(abs(px[i] - bgc[i]) for i in range(3)) <= tol * 1.5:
            ImageDraw.floodfill(work, xy, mark, thresh=tol)
    bgmask = (np.asarray(work) == np.array(mark)).all(axis=2)
    frac = float(bgmask.mean())
    m = Image.fromarray((bgmask * 255).astype("uint8"), "L")
    m = m.filter(ImageFilter.MaxFilter(3)).filter(ImageFilter.GaussianBlur(1.1))  # kinara thoda andar + naram
    alpha = ImageChops.invert(m.resize((w, h), Image.BICUBIC))
    out = img.convert("RGBA")
    out.putalpha(alpha)
    return out, frac


HAS_CV2 = importlib.util.find_spec("cv2") is not None


def cutout_smart(img, edge=1):
    """Aadmi ko pehchankar kisi bhi background par se alag karo (OpenCV GrabCut + chehra pehchan).
    Return: (RGBA image, hataye gaye hisse ka fraction)"""
    import cv2
    rgb = np.asarray(img.convert("RGB"))
    h, w = rgb.shape[:2]
    sc = min(1.0, 640 / max(h, w))
    small = cv2.resize(rgb, (max(1, int(w * sc)), max(1, int(h * sc))), interpolation=cv2.INTER_AREA)
    sh, sw = small.shape[:2]

    face = None
    try:
        casc = cv2.CascadeClassifier(cv2.data.haarcascades + "haarcascade_frontalface_default.xml")
        gray = cv2.cvtColor(small, cv2.COLOR_RGB2GRAY)
        found = casc.detectMultiScale(gray, 1.1, 5, minSize=(int(sw * 0.12), int(sw * 0.12)))
        if len(found):
            face = max(found, key=lambda f: f[2] * f[3])
    except Exception:
        face = None

    mask = np.full((sh, sw), cv2.GC_BGD, np.uint8)
    if face is not None:
        fx, fy, fw, fh = [int(v) for v in face]
        mask[max(0, fy - int(.7 * fh)):sh, max(0, fx - fw):min(sw, fx + 2 * fw)] = cv2.GC_PR_FGD
        mask[fy + int(.15 * fh):fy + int(.9 * fh), fx + int(.15 * fw):fx + int(.85 * fw)] = cv2.GC_FGD
        if fy + int(1.5 * fh) < sh:
            mask[fy + int(1.5 * fh):sh, fx + int(.1 * fw):fx + int(.9 * fw)] = cv2.GC_FGD
    else:  # chehra nahi mila: maan lo aadmi beech me hai
        mask[int(.06 * sh):sh, int(.12 * sw):int(.88 * sw)] = cv2.GC_PR_FGD
        mask[int(.35 * sh):int(.9 * sh), int(.35 * sw):int(.65 * sw)] = cv2.GC_FGD

    bgd, fgd = np.zeros((1, 65)), np.zeros((1, 65))
    cv2.grabCut(cv2.cvtColor(small, cv2.COLOR_RGB2BGR), mask, None, bgd, fgd, 5, cv2.GC_INIT_WITH_MASK)
    fg = np.where((mask == cv2.GC_FGD) | (mask == cv2.GC_PR_FGD), 255, 0).astype("uint8")

    n, lab, stats, _ = cv2.connectedComponentsWithStats(fg)       # sirf sabse bada hissa rakho
    if n > 1:
        fg = np.where(lab == 1 + int(np.argmax(stats[1:, cv2.CC_STAT_AREA])), 255, 0).astype("uint8")
    pad = cv2.copyMakeBorder(fg, 1, 1, 1, 1, cv2.BORDER_CONSTANT, value=0)   # andar ke chhed bharo
    ff = pad.copy()
    cv2.floodFill(ff, np.zeros((sh + 4, sw + 4), np.uint8), (0, 0), 255)
    fg = fg | cv2.bitwise_not(ff)[1:-1, 1:-1]
    if edge > 0:
        fg = cv2.erode(fg, np.ones((2 * int(edge) + 1,) * 2, np.uint8))
    fg = cv2.GaussianBlur(fg, (0, 0), 1.2)
    alpha = cv2.resize(fg, (w, h), interpolation=cv2.INTER_CUBIC)
    out = img.convert("RGBA")
    out.putalpha(Image.fromarray(alpha))
    return out, 1.0 - float(alpha.mean()) / 255.0


def cutout_ai(img, session):
    from rembg import remove
    out = remove(img.convert("RGB"), session=session).convert("RGBA")
    frac = 1.0 - float(np.asarray(out.split()[3]).mean()) / 255.0
    return out, frac


def _font(size):
    for p in ("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf", "DejaVuSans-Bold.ttf",
              "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf", "arialbd.ttf"):
        try:
            return ImageFont.truetype(p, size)
        except Exception:
            pass
    try:
        return ImageFont.load_default(size=size)
    except TypeError:
        return ImageFont.load_default()


def _fit_font(draw, text, max_w, size):
    size = max(10, int(size))
    while size > 10:
        f = _font(size)
        if draw.textlength(text, font=f) <= max_w:
            return f
        size -= 2
    return _font(10)


def _crop_to(src, w_mm, h_mm, zoom, off_x, off_y, bg, dpi):
    W, H = round(w_mm / 25.4 * dpi), round(h_mm / 25.4 * dpi)
    aspect = w_mm / h_mm
    bh = min(src.height, src.width / aspect) / zoom
    bw = bh * aspect
    cx = src.width / 2 + off_x / 100 * (src.width / 2)
    cy = src.height / 2 + off_y / 100 * (src.height / 2)
    x0, y0 = int(round(cx - bw / 2)), int(round(cy - bh / 2))
    canvas = Image.new("RGB", (max(1, int(round(bw))), max(1, int(round(bh)))), bg)
    canvas.paste(src, (-x0, -y0))
    return canvas.resize((W, H), Image.LANCZOS)


def make_passport(img, w_mm, h_mm, zoom, off_x, off_y, bg, dpi=300, lines=None, mode="inside", strip_mm=7.0):
    """Photo ko w_mm x h_mm me katkar do. zoom<1 par kinare bg rang se bhar jate hain.
    lines: photo ke neeche likhne wali lines (naam/date). mode: 'inside' = size same, strip photo ke andar;
    'below' = strip photo ke neeche alag se judti hai."""
    src = _flatten_on(img, bg)
    lines = [l for l in (lines or []) if str(l).strip()]
    if not lines:
        return _crop_to(src, w_mm, h_mm, zoom, off_x, off_y, bg, dpi)
    strip_px = round(strip_mm / 25.4 * dpi)
    main = _crop_to(src, w_mm, (h_mm - strip_mm) if mode == "inside" else h_mm, zoom, off_x, off_y, bg, dpi)
    canvas = Image.new("RGB", (main.width, main.height + strip_px), "white")
    canvas.paste(main, (0, 0))
    draw = ImageDraw.Draw(canvas)
    line_h = strip_px / len(lines)
    pad = max(4, int(main.width * 0.04))
    for i, text in enumerate(lines):
        f = _fit_font(draw, text, main.width - 2 * pad, line_h * 0.78)
        cy = main.height + line_h * (i + 0.5)
        try:
            draw.text((main.width / 2, cy), text, fill="black", font=f, anchor="mm")
        except Exception:
            draw.text((pad, cy - line_h * 0.4), text, fill="black", font=f)
    return canvas


def make_sheet(photo, paper, copies=None, guides=True, dpi=300, margin_mm=2.0, gap_mm=1.0):
    """Photo ki copies ek print sheet par lagao. Return: (sheet_image, max_fit)"""
    pw_mm, ph_mm = PAPERS[paper]
    mm = lambda v: round(v / 25.4 * dpi)
    w, h = photo.size

    def fit(PW, PH):
        cols = int((mm(PW) - 2 * mm(margin_mm) + mm(gap_mm)) // (w + mm(gap_mm)))
        rows = int((mm(PH) - 2 * mm(margin_mm) + mm(gap_mm)) // (h + mm(gap_mm)))
        return max(cols, 0), max(rows, 0)

    c1, r1 = fit(pw_mm, ph_mm)
    c2, r2 = fit(ph_mm, pw_mm)
    if c2 * r2 > c1 * r1:
        PW, PH, cols, rows = ph_mm, pw_mm, c2, r2
    else:
        PW, PH, cols, rows = pw_mm, ph_mm, c1, r1
    if cols * rows == 0:
        raise RuntimeError("Is paper par ek bhi photo nahi aati. Bada paper chuniye.")
    n = cols * rows if copies is None else max(1, min(int(copies), cols * rows))
    gap = mm(gap_mm)
    used_cols, used_rows = min(cols, n), -(-n // cols)
    grid_w = used_cols * w + (used_cols - 1) * gap
    grid_h = used_rows * h + (used_rows - 1) * gap
    sheet = Image.new("RGB", (mm(PW), mm(PH)), "white")
    ox, oy = (sheet.width - grid_w) // 2, (sheet.height - grid_h) // 2
    draw = ImageDraw.Draw(sheet)
    for i in range(n):
        r, c = divmod(i, cols)
        x, y = ox + c * (w + gap), oy + r * (h + gap)
        sheet.paste(photo, (x, y))
        if guides:
            draw.rectangle([x - 1, y - 1, x + w, y + h], outline="#9AA3B2")
    return sheet, cols * rows



# ---------- background badlo (cutout) ----------
def _largest_filled(mask):
    """Sabse bada hissa rakho aur uske andar ke chhed bhar do."""
    cnts, _ = cv2.findContours(mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    if not cnts:
        return mask
    big = max(cnts, key=cv2.contourArea)
    out = np.zeros_like(mask)
    cv2.drawContours(out, [big], -1, 255, thickness=-1)
    return out


def _mask_simple(arr, tol):
    """Plain background: kinare ke rang jaisa jo hissa kinare se juda ho, wo background."""
    h, w, _ = arr.shape
    t = max(2, int(min(h, w) * 0.03))
    border = np.concatenate([arr[:t].reshape(-1, 3), arr[-t:].reshape(-1, 3),
                             arr[:, :t].reshape(-1, 3), arr[:, -t:].reshape(-1, 3)])
    bgc = np.median(border, axis=0)
    dist = np.sqrt(((arr.astype(np.float32) - bgc) ** 2).sum(axis=2))
    cand = (dist < tol).astype(np.uint8)
    _, lab = cv2.connectedComponents(cand, connectivity=4)
    edge_labels = set(np.unique(np.concatenate([lab[0], lab[-1], lab[:, 0], lab[:, -1]]))) - {0}
    bg = np.isin(lab, list(edge_labels)) if edge_labels else np.zeros(cand.shape, bool)
    person = (~bg).astype(np.uint8) * 255
    person = cv2.morphologyEx(person, cv2.MORPH_OPEN, np.ones((3, 3), np.uint8))
    return _largest_filled(person)


def _mask_grabcut(arr):
    """Kisi bhi background ke liye: GrabCut (beech me insaan hone ka andaza lagata hai)."""
    h, w, _ = arr.shape
    sc = 640 / max(h, w) if max(h, w) > 640 else 1.0
    small = cv2.resize(arr, (max(1, int(w * sc)), max(1, int(h * sc))), interpolation=cv2.INTER_AREA) if sc < 1 else arr.copy()
    sh, sw, _ = small.shape
    m = np.full((sh, sw), cv2.GC_PR_BGD, np.uint8)
    m[int(sh * .04):int(sh * .98), int(sw * .06):int(sw * .94)] = cv2.GC_PR_FGD
    m[int(sh * .45):int(sh * .95), int(sw * .40):int(sw * .60)] = cv2.GC_FGD
    bt = max(2, int(min(sh, sw) * .02))
    m[:bt] = cv2.GC_BGD
    m[-bt:] = cv2.GC_BGD
    m[:, :bt] = cv2.GC_BGD
    m[:, -bt:] = cv2.GC_BGD
    bgd, fgd = np.zeros((1, 65)), np.zeros((1, 65))
    cv2.grabCut(cv2.cvtColor(small, cv2.COLOR_RGB2BGR), m, None, bgd, fgd, 5, cv2.GC_INIT_WITH_MASK)
    fg = ((m == cv2.GC_FGD) | (m == cv2.GC_PR_FGD)).astype(np.uint8) * 255
    fg = cv2.morphologyEx(fg, cv2.MORPH_OPEN, np.ones((3, 3), np.uint8))
    fg = _largest_filled(fg)
    return cv2.resize(fg, (w, h), interpolation=cv2.INTER_LINEAR)


def cutout_from_bytes(data, mode, tol=45, shrink=1):
    """Purana background hatao. Return: (RGBA image, kitna hissa insaan maana gaya 0-1)"""
    if cv2 is None:
        raise RuntimeError(f"opencv install nahi hai: {CV2_ERROR}")
    im = ImageOps.exif_transpose(Image.open(io.BytesIO(data)))
    im.load()
    rgb = _flatten_on(im, "#FFFFFF")
    if max(rgb.size) > 1400:
        rgb.thumbnail((1400, 1400), Image.LANCZOS)
    arr = np.array(rgb)
    mask = _mask_simple(arr, tol) if mode == "simple" else _mask_grabcut(arr)
    if shrink > 0:
        mask = cv2.erode(mask, np.ones((3, 3), np.uint8), iterations=int(shrink))
    mask = cv2.GaussianBlur(mask, (0, 0), 1.2)
    rgba = rgb.convert("RGBA")
    rgba.putalpha(Image.fromarray(mask))
    return rgba, float(mask.mean() / 255.0)


# ---------- naam / date ki patti ----------
def _font(size):
    for path in ("DejaVuSans-Bold.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
                 "LiberationSans-Bold.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"):
        try:
            return ImageFont.truetype(path, size)
        except Exception:
            continue
    try:
        return ImageFont.load_default(size=size)
    except TypeError:
        return ImageFont.load_default()


def make_passport_caption(img, w_mm, h_mm, zoom, off_x, off_y, bg, lines, inside=True, dpi=300):
    """Photo ke niche safed patti par naam aur date likho."""
    if not lines:
        return make_passport(img, w_mm, h_mm, zoom, off_x, off_y, bg, dpi)
    n = len(lines)
    W, H = round(w_mm / 25.4 * dpi), round(h_mm / 25.4 * dpi)
    strip = round(H * (0.085 * n + 0.03))
    if inside:
        photo = make_passport(img, w_mm, h_mm * (H - strip) / H, zoom, off_x, off_y, bg, dpi)
    else:
        photo = make_passport(img, w_mm, h_mm, zoom, off_x, off_y, bg, dpi)
    strip = (H - photo.height) if inside else strip
    canvas = Image.new("RGB", (photo.width, photo.height + strip), "white")
    canvas.paste(photo, (0, 0))
    draw = ImageDraw.Draw(canvas)
    line_h = strip / n
    for i, text in enumerate(lines):
        size = max(8, int(line_h * 0.72))
        font = _font(size)
        while size > 8 and draw.textbbox((0, 0), text, font=font)[2] > canvas.width - 12:
            size -= 2
            font = _font(size)
        box = draw.textbbox((0, 0), text, font=font)
        x = (canvas.width - (box[2] - box[0])) // 2 - box[0]
        y = photo.height + int(i * line_h + (line_h - (box[3] - box[1])) / 2) - box[1]
        draw.text((x, y), text, fill="black", font=font)
    return canvas


def _jpg(im, dpi=300, q=95):
    b = io.BytesIO()
    im.save(b, "JPEG", quality=q, dpi=(dpi, dpi), optimize=True)
    return b.getvalue()


def _pdf(im, dpi=300):
    b = io.BytesIO()
    im.save(b, "PDF", resolution=dpi)
    return b.getvalue()


st.set_page_config(page_title="Notice se Excel aur Word", page_icon="📄", layout="centered")

CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Bricolage+Grotesque:opsz,wght@12..96,600;12..96,800&family=Hind:wght@400;500;600&display=swap');

:root{
  --ink:#14213D; --muted:#5B6678; --paper:#F4F6F9; --card:#FFFFFF; --line:#D9DFE8;
  --xl:#1D6F42; --wd:#2B579A; --pdf:#B3261E; --teal:#0E7C86; --amber:#B26A00; --plum:#6B3FA0;
}
html, body, .stApp, [class*="css"]{ font-family:'Hind','Noto Sans Devanagari',sans-serif; color:var(--ink); }
.stApp{ background:var(--paper); }
.block-container{ max-width:780px; padding-top:1.8rem; padding-bottom:4rem; }
#MainMenu, footer{ visibility:hidden; }

/* file-shaped badge: poore app ka ek hi motif */
.fs{ flex:none; display:flex; align-items:flex-end; width:46px; height:56px; padding:0 0 6px 6px;
     background:var(--c); color:#fff; font:600 .7rem/1.05 'Hind',sans-serif; border-radius:3px;
     clip-path:polygon(0 0,68% 0,100% 24%,100% 100%,0 100%); }
.fs.big{ width:56px; height:68px; font-size:.82rem; padding:0 0 7px 8px; }

/* hero */
.hero{ margin:.2rem 0 1.8rem 0; }
.hero .files{ position:relative; height:88px; margin-bottom:.5rem; }
.hero .fs{ position:absolute; top:6px; }
.hero .fs:nth-child(1){ left:8px;  transform:rotate(-6deg); }
.hero .fs:nth-child(2){ left:58px; top:10px; transform:rotate(3deg); }
.hero .fs:nth-child(3){ left:108px; top:4px; transform:rotate(-2deg); }
.hero h1{ font-family:'Bricolage Grotesque',sans-serif; font-weight:800; font-size:2.4rem; line-height:1.07;
          letter-spacing:-.8px; margin:0 0 .65rem 0; padding:0; max-width:680px; text-wrap:balance; }
.hero p{ font-size:1.07rem; line-height:1.5; color:var(--muted); max-width:520px; margin:0; }

/* tool tiles: upar jaankari, neeche rang wala "Kholo" button */
[class*="st-key-tile_"]{ gap:0 !important; margin-bottom:.4rem; }
.tile{ display:flex; align-items:center; gap:1rem; background:var(--card); border:1px solid var(--line); border-bottom:0;
       border-radius:14px 14px 0 0; padding:1rem 1.1rem; min-height:94px; border-left:5px solid var(--c); }
.tile b{ display:block; font-family:'Bricolage Grotesque',sans-serif; font-weight:600; font-size:1.14rem; line-height:1.2; }
.tile .d{ display:block; margin-top:.2rem; color:var(--muted); font-size:.93rem; line-height:1.35; }
[class*="st-key-open_"] .stButton, [class*="st-key-open_"] .stButton > button{ width:100%; }
[class*="st-key-open_"] .stButton > button{ border:0; border-radius:0 0 14px 14px; color:#fff; font-weight:600; min-height:2.6rem; }
[class*="st-key-open_"] .stButton > button:hover{ filter:brightness(.88); color:#fff; }
.st-key-open_excel button{ background:var(--xl) !important; }
.st-key-open_word button{ background:var(--wd) !important; }
.st-key-open_pdf button{ background:var(--pdf) !important; }
.st-key-open_size button{ background:var(--ink) !important; }
.st-key-open_convert button{ background:var(--teal) !important; }
.st-key-open_photo button{ background:var(--amber) !important; }
.st-key-open_merge button{ background:var(--plum) !important; }

/* tool page */
.st-key-back button{ background:none; border:0; color:var(--muted); padding:0; min-height:0; font-weight:600; }
.st-key-back button:hover{ color:var(--ink); text-decoration:underline; background:none; }
.thead{ display:flex; align-items:center; gap:1rem; margin:.7rem 0 1.1rem 0; }
.thead h2{ font-family:'Bricolage Grotesque',sans-serif; font-weight:800; font-size:1.9rem; letter-spacing:-.5px; line-height:1.1; margin:0; padding:0; }
.thead p{ margin:.25rem 0 0 0; color:var(--muted); font-size:1rem; }
.st-key-panel{ background:var(--card); border:1px solid var(--line); border-radius:14px; padding:1.3rem 1.4rem 1.5rem 1.4rem; }

/* inputs */
.stTextArea textarea{ background:#FBFCFE; border:1px solid var(--line); border-radius:10px;
     font-family:ui-monospace,Menlo,Consolas,monospace; font-size:.84rem; line-height:1.55; }
.stTextArea textarea:focus{ border-color:var(--ink); box-shadow:0 0 0 2px rgba(20,33,61,.12); }
[data-testid="stFileUploaderDropzone"]{ background:#FBFCFE; border:1.5px dashed #9AA7BD; border-radius:12px; }
div[role="radiogroup"]{ gap:.5rem; margin-bottom:.3rem; }
.hint{ color:var(--muted); font-size:.95rem; margin:.1rem 0 .9rem 0; }

/* buttons: har tool ka apna rang */
.stButton > button, .stDownloadButton > button{ border-radius:10px; font-weight:600; padding:.55rem 1.3rem; min-height:2.8rem; }
[class*="st-key-go_x"] button{ background:var(--xl);   border:1px solid var(--xl);   color:#fff; }
[class*="st-key-go_w"] button{ background:var(--wd);   border:1px solid var(--wd);   color:#fff; }
[class*="st-key-go_p"] button{ background:var(--pdf);  border:1px solid var(--pdf);  color:#fff; }
[class*="st-key-go_s"] button{ background:var(--ink);  border:1px solid var(--ink);  color:#fff; }
[class*="st-key-go_c"] button{ background:var(--teal); border:1px solid var(--teal); color:#fff; }
[class*="st-key-go_m"] button{ background:var(--plum) !important; border:1px solid var(--plum) !important; color:#fff !important; }
.chip{ display:inline-block; background:#EEF1F6; border:1px solid var(--line); border-radius:999px;
       padding:.1rem .6rem; margin:0 .25rem .35rem 0; font-size:.85rem; }
.chip.key{ background:#FFF3CD; border-color:#E0B100; font-weight:600; }
.chip.new{ background:#DFF5E1; border-color:#2E9E4F; }
.chip.old{ background:#E3ECFB; border-color:#3B6FD4; }
.plan{ border:1px solid var(--line); border-radius:12px; padding:.7rem .9rem; margin:.4rem 0 .7rem 0; background:var(--card); }
.plan b.t{ display:block; margin-bottom:.35rem; }
[class*="st-key-go_"] button:hover{ filter:brightness(.88); color:#fff; }
.stDownloadButton > button{ background:var(--card); border:1.5px solid var(--ink); color:var(--ink); }
.stDownloadButton > button:hover{ background:var(--ink); color:#fff; border-color:var(--ink); }

/* results */
[data-testid="stDataFrame"]{ border:1px solid var(--line); border-radius:10px; overflow:hidden; }
[data-testid="stAlert"]{ border-radius:10px; }
h3{ font-family:'Bricolage Grotesque',sans-serif; font-weight:600; letter-spacing:-.2px; }

@media (max-width:640px){
  .hero h1{ font-size:1.9rem; }
  .thead h2{ font-size:1.55rem; }
  .st-key-panel{ padding:1rem 1rem 1.2rem 1rem; }
}

/* ===== LOGIN + DATA MILAO redesign ===== */
.login-hero{ text-align:center; margin:.4rem 0 1.1rem 0; }
.login-hero .lock{ width:68px; height:68px; margin:0 auto .8rem auto; border-radius:20px; display:grid; place-items:center;
     font-size:2rem; background:linear-gradient(135deg,var(--plum),#9B6FD6); box-shadow:0 8px 22px rgba(107,63,160,.32); }
.login-hero h3{ font-family:'Bricolage Grotesque',sans-serif; font-weight:800; font-size:1.6rem; letter-spacing:-.4px; margin:0; padding:0; }
.login-hero p{ color:var(--muted); margin:.3rem 0 0 0; font-size:1rem; }
.st-key-login_card{ max-width:430px; margin:1rem auto 0 auto; background:var(--card); border:1px solid var(--line);
     border-radius:20px; padding:1.6rem 1.6rem 1.3rem 1.6rem; box-shadow:0 10px 34px rgba(20,33,61,.09); border-top:5px solid var(--plum); }
.st-key-login_card [data-testid="stForm"]{ border:0; padding:0; }
.st-key-login_card .stFormSubmitButton button{ background:var(--plum); border:1px solid var(--plum); color:#fff; min-height:3rem; font-size:1.02rem; }
.st-key-login_card .stFormSubmitButton button:hover{ filter:brightness(.88); color:#fff; }
.login-foot{ text-align:center; color:var(--muted); font-size:.85rem; margin-top:.7rem; }

.userbar{ display:flex; align-items:center; gap:.7rem; background:#F3ECFB; border:1px solid #DCCBF0; border-radius:14px; padding:.55rem .8rem; }
.userbar .av{ width:36px; height:36px; border-radius:50%; background:var(--plum); color:#fff; display:grid; place-items:center; font-weight:600; }
.userbar .t{ line-height:1.15; } .userbar .t small{ color:var(--muted); display:block; }
.st-key-logout button{ background:#fff; border:1.5px solid var(--plum); color:var(--plum); min-height:2.6rem; padding:.3rem .8rem; }
.st-key-logout button:hover{ background:var(--plum); color:#fff; }

.prog{ display:flex; gap:.4rem; margin:1rem 0 .4rem 0; }
.prog .p{ flex:1; text-align:center; font-size:.8rem; padding:.35rem .2rem; border-radius:999px; background:#EEF1F6; color:var(--muted); border:1px solid var(--line); }
.prog .p.done{ background:#DFF5E1; border-color:#2E9E4F; color:#1D6F42; font-weight:600; }
.prog .p.now{ background:var(--plum); border-color:var(--plum); color:#fff; font-weight:600; }

.step{ display:flex; align-items:center; gap:.7rem; margin:1.5rem 0 .6rem 0; }
.step .n{ flex:none; width:32px; height:32px; border-radius:50%; background:var(--plum); color:#fff; display:grid; place-items:center; font-weight:600; }
.step b{ font-family:'Bricolage Grotesque',sans-serif; font-size:1.18rem; line-height:1.15; display:block; }
.step small{ color:var(--muted); display:block; line-height:1.2; }
.upl{ font-weight:600; margin-bottom:.2rem; }
.okbox{ background:#DFF5E1; border:1px solid #2E9E4F; color:#1D6F42; border-radius:12px; padding:.7rem 1rem; font-weight:600; margin:.6rem 0; }
.stTabs [data-baseweb="tab"]{ font-weight:600; }
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)

SRC = ["Notice links", "PDF upload"]
LINKS_LABEL = "Notice links"
LINKS_HINT = '<div class="hint">Har line me ek link. 10 ya usse zyada bhi daal sakte hain.</div>'


def ui_links_to_excel():
    st.markdown(LINKS_HINT, unsafe_allow_html=True)
    links = st.text_area(LINKS_LABEL, value=DEFAULT_URL, height=200, key="links_x", label_visibility="collapsed")
    if st.button("Excel banao", key="go_x_links"):
        urls = [u.strip() for u in links.splitlines() if u.strip()]
        if not urls:
            st.error("Pehle kam se kam ek notice link daaliye.")
            return
        frames, status_rows = [], []
        bar = st.progress(0.0)
        for i, u in enumerate(urls, 1):
            row = {"Link": u, "Title": "", "Rows": 0, "Result": ""}
            try:
                info = get_notice_info(u)
                row["Title"] = info["title"]
                if not info["pdf_url"]:
                    raise RuntimeError("PDF link nahi mila")
                df = extract_table(fetch(info["pdf_url"]).content)
                frames.append(add_title(df, info["title"]))
                row["Rows"] = len(df)
                row["Result"] = "OK"
            except Exception as e:
                row["Result"] = f"Error: {e}"
            status_rows.append(row)
            bar.progress(i / len(urls))
        show_result(frames, status_rows)


def ui_pdf_to_excel():
    ups = st.file_uploader("PDF chuniye (ek ya zyada)", type=["pdf"], accept_multiple_files=True, key="up_x")
    if ups and st.button("Excel banao", key="go_x_pdf"):
        frames, status_rows = [], []
        for up in ups:
            title = up.name.rsplit(".", 1)[0]
            row = {"Link": up.name, "Title": title, "Rows": 0, "Result": ""}
            try:
                df = extract_table(up.read())
                frames.append(add_title(df, title))
                row["Rows"] = len(df)
                row["Result"] = "OK"
            except Exception as e:
                row["Result"] = f"Error: {e}"
            status_rows.append(row)
        show_result(frames, status_rows)


def ui_links_to_word():
    st.markdown(LINKS_HINT, unsafe_allow_html=True)
    links = st.text_area(LINKS_LABEL, value=DEFAULT_URL, height=200, key="links_w", label_visibility="collapsed")
    if st.button("Word banao", key="go_w_links"):
        if not links.strip():
            st.error("Pehle kam se kam ek notice link daaliye.")
            return
        pdfs, status = download_pdfs_from_links(links)
        with st.spinner("Word me convert ho raha hai..."):
            convert_and_offer(pdfs, status, "notices_word.zip")


def ui_pdf_to_word():
    ups = st.file_uploader("PDF chuniye (ek ya zyada)", type=["pdf"], accept_multiple_files=True, key="up_w")
    if ups and st.button("Word banao", key="go_w_pdf"):
        pdfs = [(u.name.rsplit(".", 1)[0], u.read()) for u in ups]
        status = [{"Link": t, "Title": t, "Result": ""} for t, _ in pdfs]
        with st.spinner("Word me convert ho raha hai..."):
            convert_and_offer(pdfs, status, "pdf_to_word.zip")


def ui_table_to_word():
    st.markdown(
        '<div class="hint">Saare notice ek hi Word file me aayenge. Har notice naye page par, apne title ke saath.</div>',
        unsafe_allow_html=True,
    )
    links = st.text_area(LINKS_LABEL, value="", height=130, key="links_t", label_visibility="collapsed",
                         placeholder="Notice links yahan daaliye (har line me ek)")
    ups = st.file_uploader("Ya PDF chuniye", type=["pdf"], accept_multiple_files=True, key="up_t")
    if st.button("Word banao", key="go_w_table"):
        items, status = [], []
        if links.strip():
            pdfs, status = download_pdfs_from_links(links)
            items += pdfs
        items += [(u.name.rsplit(".", 1)[0], u.read()) for u in (ups or [])]
        if not items:
            st.error("Link daaliye ya PDF chuniye.")
            return
        results = []
        for title, data in items:
            try:
                results.append((title, extract_table(data)))
            except Exception as e:
                status.append({"Link": title, "Title": title, "Result": f"Error: {e}"})
        if status:
            st.dataframe(pd.DataFrame(status), use_container_width=True)
        if results:
            st.success(f"{len(results)} notice ki table taiyar hai")
            st.download_button(
                "Word download karo",
                data=tables_to_docx_bytes(results),
                file_name="notices_tables.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        else:
            st.error("Kisi bhi notice se table nahi mili.")


def ui_links_to_pdf():
    st.markdown(LINKS_HINT, unsafe_allow_html=True)
    links = st.text_area(LINKS_LABEL, value=DEFAULT_URL, height=200, key="links_p", label_visibility="collapsed")
    if st.button("PDF nikalo", key="go_p_links"):
        if not links.strip():
            st.error("Pehle kam se kam ek notice link daaliye.")
            return
        pdfs, status = download_pdfs_from_links(links)
        files = []
        for i, (title, data) in enumerate(pdfs, 1):
            name = safe_name(title, f"notice_{i}") + ".pdf"
            files.append((name, data))
        for r in status:
            if r["Result"] == "PDF mil gayi":
                r["Result"] = "OK"
        st.subheader("Status")
        st.dataframe(pd.DataFrame(status), use_container_width=True)
        if files:
            st.success(f"{len(files)} PDF taiyar")
            offer_download(files, "notice_pdfs.zip", "PDF download karo")
        else:
            st.error("Kisi bhi link se PDF nahi mili.")


def ui_resize():
    st.markdown('<div class="hint">PDF, Word (.docx), Excel (.xlsx), JPG, JPEG ya PNG chuniye aur batayiye kitna size chahiye.</div>',
                unsafe_allow_html=True)
    ups = st.file_uploader("File chuniye", type=["pdf", "docx", "xlsx", "jpg", "jpeg", "png"],
                           accept_multiple_files=True, key="up_s")
    c1, c2 = st.columns([2, 1])
    val = c1.number_input("Kitna size chahiye", min_value=1.0, value=100.0, step=10.0, key="val_s")
    unit = c2.selectbox("Unit", list(UNITS), key="unit_s")
    st.caption(f"Bade se chhota karne par compress hoga. Chhote se bada karne par extra data jodkar size badhega (max {human(MAX_PAD)}).")
    if ups and st.button("Size badlo", key="go_s"):
        target = int(val * UNITS[unit])
        outputs, rows = [], []
        for up in ups:
            data = up.read()
            row = {"File": up.name, "Pehle": human(len(data)), "Ab": "", "Result": ""}
            try:
                with st.spinner(f"{up.name} ..."):
                    new, note = resize_file(up.name, data, target)
                outputs.append((up.name, new))
                row["Ab"] = human(len(new))
                row["Result"] = note
            except Exception as e:
                row["Result"] = f"Error: {e}"
            rows.append(row)
        st.subheader("Natija")
        st.dataframe(pd.DataFrame(rows), use_container_width=True)
        offer_download(outputs, "resized_files.zip", "Download karo")


def ui_convert():
    mode = st.radio("Kya badalna hai?", ["Image se Image", "Image se PDF", "PDF se Image"], horizontal=True, key="mode_c")
    img_types = ["jpg", "jpeg", "png", "webp", "bmp", "tif", "tiff"]
    if mode == "Image se Image":
        ups = st.file_uploader("Image chuniye (ek ya zyada)", type=img_types, accept_multiple_files=True, key="up_c1")
        key = st.selectbox("Kis format me badalna hai?", list(IMG_FORMATS), key="fmt_c1")
        if ups and st.button("Convert karo", key="go_c1"):
            outs, rows = [], []
            for up in ups:
                row = {"File": up.name, "Result": ""}
                try:
                    new = convert_image(up.read(), key)
                    outs.append((up.name.rsplit(".", 1)[0] + "." + IMG_FORMATS[key][1], new))
                    row["Result"] = f"OK ({human(len(new))})"
                except Exception as e:
                    row["Result"] = f"Error: {e}"
                rows.append(row)
            st.dataframe(pd.DataFrame(rows), use_container_width=True)
            offer_download(outs, "converted_images.zip", "Download karo")
    elif mode == "Image se PDF":
        ups = st.file_uploader("Images chuniye (jis order me upload karoge, usi order me pages banenge)",
                               type=img_types, accept_multiple_files=True, key="up_c2")
        one = st.checkbox("Sab images ko ek hi PDF me jodo", value=True, key="one_c2")
        if ups and st.button("PDF banao", key="go_c2"):
            try:
                blobs = [(u.name, u.read()) for u in ups]
                if one:
                    outs = [("images.pdf", images_to_pdf([b for _, b in blobs]))]
                else:
                    outs = [(n.rsplit(".", 1)[0] + ".pdf", images_to_pdf([b])) for n, b in blobs]
                st.success(f"{len(outs)} PDF taiyar")
                offer_download(outs, "images_pdf.zip", "PDF download karo")
            except Exception as e:
                st.error(f"Error: {e}")
    else:
        ups = st.file_uploader("PDF chuniye (ek ya zyada)", type=["pdf"], accept_multiple_files=True, key="up_c3")
        c1, c2 = st.columns(2)
        key = c1.selectbox("Image format", ["JPG", "PNG"], key="fmt_c3")
        dpi = c2.selectbox("Quality (dpi)", [100, 150, 200, 300], index=1, key="dpi_c3")
        if ups and st.button("Images banao", key="go_c3"):
            outs, rows = [], []
            for up in ups:
                row = {"File": up.name, "Pages": 0, "Result": ""}
                try:
                    pages = pdf_to_images(up.read(), key, dpi)
                    base = up.name.rsplit(".", 1)[0]
                    for n, ext, b in pages:
                        outs.append((f"{base}_page{n}.{ext}", b))
                    row["Pages"], row["Result"] = len(pages), "OK"
                except Exception as e:
                    row["Result"] = f"Error: {e}"
                rows.append(row)
            st.dataframe(pd.DataFrame(rows), use_container_width=True)
            offer_download(outs, "pdf_pages.zip", "Images download karo")


def ui_excel():
    src = st.radio("Data kahan se aayega?", SRC, horizontal=True, key="src_x")
    if src == SRC[0]:
        ui_links_to_excel()
    else:
        ui_pdf_to_excel()


def ui_word():
    kind = st.radio("Word kaisa chahiye?", ["PDF jaisa layout", "Saaf table"], horizontal=True, key="kind_w")
    if kind == "Saaf table":
        ui_table_to_word()
    else:
        src_w = st.radio("Data kahan se aayega?", SRC, horizontal=True, key="src_w")
        if src_w == SRC[0]:
            ui_links_to_word()
        else:
            ui_pdf_to_word()


cached_cutout = st.cache_data(show_spinner="Background hata rahe hain...")(cutout_from_bytes)


@st.cache_resource(show_spinner="AI model load ho raha hai (pehli baar thoda time lagta hai)...")
def _ai_session(model):
    from rembg import new_session
    return new_session(model)


@st.cache_data(show_spinner="Background hata raha hu...", max_entries=6)
def cut_cached(data, method, tol, model, edge):
    img = ImageOps.exif_transpose(Image.open(io.BytesIO(data)))
    img.load()
    img.thumbnail((3000, 3000))
    if method == "ai":
        return cutout_ai(img, _ai_session(model))
    if method == "smart" and HAS_CV2:
        return cutout_smart(img, edge)
    return cutout_simple(img, tol)


def slider_pm(label, lo, hi, default, step, key, help=None, box=None):
    """Slider ke saath - aur + button (ek-ek step se badlane ke liye)."""
    box = box or st
    if key not in st.session_state:
        st.session_state[key] = default

    def bump(d):
        v = st.session_state[key] + d
        v = min(hi, max(lo, v))
        st.session_state[key] = round(v, 4) if isinstance(step, float) else int(v)

    val = box.slider(label, lo, hi, step=step, key=key, help=help)
    b1, b2, _ = box.columns([1, 1, 4])
    b1.button("−", key=key + "_minus", on_click=bump, args=(-step,), use_container_width=True)
    b2.button("+", key=key + "_plus", on_click=bump, args=(step,), use_container_width=True)
    return val


def ui_passport():
    st.markdown('<div class="hint">Photo upload kijiye. Background badal sakte hain, neeche naam aur date likh sakte hain, aur print sheet bana sakte hain.</div>',
                unsafe_allow_html=True)
    up = st.file_uploader("Photo chuniye", type=["jpg", "jpeg", "png", "webp"], key="up_f")
    if up is None:
        return
    data = up.getvalue()
    try:
        img = ImageOps.exif_transpose(Image.open(io.BytesIO(data)))
        img.load()
        img.thumbnail((3000, 3000))
    except Exception as e:
        st.error(f"Photo khul nahi payi: {e}")
        return

    # ---- 1. size ----
    st.markdown("**1. Photo ka size**")
    preset = st.selectbox("Size", list(PHOTO_SIZES), key="size_f", label_visibility="collapsed")
    dims = PHOTO_SIZES[preset]
    if dims is None:
        d1, d2 = st.columns(2)
        dims = (d1.number_input("Chaudai (mm)", 10.0, 200.0, 35.0, 1.0, key="w_f"),
                d2.number_input("Lambai (mm)", 10.0, 200.0, 45.0, 1.0, key="h_f"))

    # ---- background ----
    st.markdown("**2. Background badlo**")
    change_bg = st.checkbox("Purana background hatakar naya background lagao", value=True, key="chbg_f")
    bgname = st.selectbox("Naya background rang", list(PHOTO_BG), key="bg_f")
    bg = PHOTO_BG[bgname] or st.color_picker("Rang chuniye", "#FFFFFF", key="bgc_f")
    work = img
    if change_bg:
        METHODS = ([("smart", "Smart (kisi bhi background par, aadmi ko pehchankar)")] if HAS_CV2 else []) + \
                  [("simple", "Simple (sirf ek rang ka saaf background)")] + \
                  ([("ai", "AI (rembg)")] if HAS_REMBG else [])
        labels = [m[1] for m in METHODS]
        method = METHODS[labels.index(st.radio("Background kaise hataye?", labels, key="method_f"))][0]
        tol, model, edge = 60, "silueta", 1
        if method == "ai":
            model = AI_MODELS[st.selectbox("AI model", list(AI_MODELS), key="model_f")]
        elif method == "simple":
            tol = slider_pm("Kitna background hataye", 10, 150, 60, 5, "tol_f",
                            help="Kinare kate-phate ya background bacha ho to badlaiye. Kam = kam hatata hai, zyada = zyada hatata hai.")
        else:
            edge = slider_pm("Kinara andar karo", 0, 4, 1, 1, "edge_f",
                             help="Purane background ki halki line bachi ho to badhaiye.")
            st.caption("Aadmi frame ke beech me aur chehra saaf dikhna chahiye.")
        try:
            work, frac = cut_cached(data, method, tol, model, edge)
            if frac < 0.03:
                st.warning("Background pehchana nahi gaya. Dusra tareeka ya slider try kijiye.")
            elif frac > 0.9:
                st.warning("Bahut zyada hat gaya (chehra bhi). Slider kam kijiye ya dusra tareeka chuniye.")
            else:
                st.caption(f"Background hat gaya ({frac * 100:.0f}% hissa). Naya rang neeche preview me dikhega.")
        except Exception as e:
            st.error(f"Background nahi hat paya: {e}")
            work = img
    else:
        st.caption("Background nahi badla jayega. Ye rang sirf tab dikhega jab zoom 1 se kam karoge.")

    # ---- 2. naam aur date ----
    st.markdown("**2. Photo ke neeche naam aur date**")
    want_text = st.checkbox("Photo ke neeche naam / date likhni hai", key="txt_f")
    lines, mode, strip_mm = [], "inside", 7.0
    if want_text:
        name = st.text_input("Naam", key="name_f", placeholder="jaise RAHUL KUMAR")
        t1, t2 = st.columns(2)
        want_date = t1.checkbox("Date likhni hai", value=True, key="wd_f")
        upper = t2.checkbox("Naam CAPITAL letters me", value=True, key="up2_f")
        if upper:
            name = name.upper()
        if name.strip():
            lines.append(name.strip())
        if want_date:
            d = st.date_input("Date", value=datetime.date.today(), format="DD/MM/YYYY", key="date_f")
            lines.append(d.strftime("%d-%m-%Y"))
        mode_label = st.radio("Strip kahan rakhein?", ["Photo ke andar (size same rahega)", "Photo ke neeche alag se (photo thodi lambi hogi)"],
                              key="mode_f")
        mode = "inside" if mode_label.startswith("Photo ke andar") else "below"
        strip_mm = slider_pm("Strip ki unchai (mm)", 4.0, 12.0, 7.0, 0.5, "strip_f")
        st.caption("Naam English (Roman) letters me likhna best hai.")

    # ---- 3. chehra set karo ----
    st.markdown("**3. Chehra frame me set karo**")
    st.caption("Chehra beech me aaye, isliye zoom aur position se adjust kijiye. Zoom 1 se kam karne par kinare naye rang se bhar jate hain.")
    zoom = slider_pm("Zoom", 0.5, 3.0, 1.0, 0.05, "zoom_f")
    s1, s2 = st.columns(2)
    off_x = slider_pm("Left / Right", -100, 100, 0, 1, "ox_f", box=s1)
    off_y = slider_pm("Upar / Neeche", -100, 100, 0, 1, "oy_f", box=s2)

    photo = make_passport(work, dims[0], dims[1], zoom, off_x, off_y, bg, lines=lines, mode=mode, strip_mm=strip_mm)
    st.image(photo, width=min(300, photo.width // 2),
             caption=f"{photo.width / 300 * 25.4:.0f} × {photo.height / 300 * 25.4:.0f} mm  ({photo.width} × {photo.height} px, 300 dpi)")

    # ---- 4. print sheet ----
    st.markdown("**4. Print sheet**")
    p1, p2 = st.columns(2)
    paper = p1.selectbox("Paper", list(PAPERS), key="paper_f")
    guides = p2.checkbox("Katne ke liye line", value=True, key="guides_f")
    _, max_fit = make_sheet(photo, paper, 1, guides)
    allcopies = st.checkbox(f"Jitni aa sake utni (is paper par {max_fit})", value=True, key="all_f")
    copies = None if allcopies else st.number_input("Kitni copies", 1, max(max_fit, 1), min(6, max_fit), key="copies_f")
    sheet, _ = make_sheet(photo, paper, copies, guides)

    limit_on = st.checkbox("Photo ka file size set karna hai (jaise form me 20 se 50 KB)", key="lim_f")
    photo_bytes = _jpg(photo)
    if limit_on:
        kb = st.number_input("Photo ka size (KB)", 5, 5000, 50, 5, key="kb_f")
        try:
            photo_bytes, note = resize_file("photo.jpg", photo_bytes, int(kb * 1024))
            st.caption(f"Photo file: {human(len(photo_bytes))}")
        except Exception as e:
            st.error(f"Error: {e}")

    st.image(sheet, caption=f"{paper} sheet", use_container_width=True)
    d1, d2, d3 = st.columns(3)
    d1.download_button("Photo (JPG)", photo_bytes, "passport_photo.jpg", "image/jpeg", key="dl_f1")
    d2.download_button("Sheet (JPG)", _jpg(sheet), "passport_sheet.jpg", "image/jpeg", key="dl_f2")
    d3.download_button("Sheet (PDF)", _pdf(sheet), "passport_sheet.pdf", "application/pdf", key="dl_f3")


# ===================== LOGIN + DATA MILAO (MERGE) =====================
import hmac

NEW_COL = "➕ Naya column banao"
NUM_RE = re.compile(r"^-?(0|[1-9]\d{0,14})(\.\d+)?$")


def _login_pairs():
    """Login ID/password: Streamlit secrets me [logins] ho to wahan se, warna default."""
    try:
        if "logins" in st.secrets:
            return {str(k): str(v) for k, v in st.secrets["logins"].items()}
    except Exception:
        pass
    return {"admin": "admin15master"}


def login_box():
    if st.session_state.get("auth_user"):
        return True
    pairs = _login_pairs()
    with tile_box("login_card"):
        st.markdown(
            '<div class="login-hero"><div class="lock">🔒</div><h3>Login karo</h3>'
            '<p>Data milao tool use karne ke liye apna naam chuno aur password daalo.</p></div>',
            unsafe_allow_html=True)
        try:
            _form = st.form("login_form", border=False)
        except TypeError:  # purana Streamlit
            _form = st.form("login_form")
        with _form:
            u = st.selectbox("👤 User name", list(pairs), index=None, placeholder="Apna naam chuno...")
            p = st.text_input("🔑 Password", type="password", placeholder="Password daalo")
            ok = st.form_submit_button("Login karo  →", use_container_width=True)
        st.markdown('<div class="login-foot">Password bhool gaye? Admin se poochho.</div>', unsafe_allow_html=True)
    if ok:
        if not u:
            st.error("Pehle list se apna naam chuno.")
            return False
        pw = pairs.get(u.strip())
        if pw is not None and hmac.compare_digest(p, pw):
            st.session_state["auth_user"] = u.strip()
            st.rerun()
        else:
            st.error("User name ya password galat hai.")
    return False


def _sheet_names(data, name):
    if name.lower().endswith((".csv", ".txt")):
        return []
    try:
        return pd.ExcelFile(io.BytesIO(data)).sheet_names
    except Exception:
        return []


@st.cache_data(show_spinner=False)
def read_table(data, name, sheet=None, header_line=1):
    hdr = max(int(header_line) - 1, 0)
    if name.lower().endswith((".csv", ".txt")):
        df = None
        for enc in ("utf-8-sig", "utf-16", "cp1252", "latin-1"):
            try:
                df = pd.read_csv(io.BytesIO(data), dtype=str, header=hdr, encoding=enc, sep=None, engine="python")
                break
            except Exception:
                continue
        if df is None:
            raise ValueError("CSV padh nahi paye")
    else:
        df = pd.read_excel(io.BytesIO(data), sheet_name=sheet if sheet else 0, dtype=str, header=hdr)
    df = df.dropna(how="all").dropna(axis=1, how="all")
    cols, seen = [], {}
    for i, c in enumerate(df.columns):
        c = re.sub(r"\s+", " ", str(c)).strip()
        if not c or c.lower().startswith("unnamed:"):
            c = f"Column {i + 1}"
        if c in seen:
            seen[c] += 1
            c = f"{c} ({seen[c]})"
        else:
            seen[c] = 1
        cols.append(c)
    df.columns = cols
    df = df.fillna("").map(lambda v: v.strip() if isinstance(v, str) else v) if hasattr(df, "map") \
        else df.fillna("").applymap(lambda v: v.strip() if isinstance(v, str) else v)
    return df.reset_index(drop=True)


def norm_key(v, loose=True):
    s = "" if v is None else str(v).strip()
    if s.lower() in ("nan", "none"):
        s = ""
    if re.fullmatch(r"-?\d+\.0+", s):
        s = s.split(".")[0]
    if loose:
        s = re.sub(r"\s+", "", s).upper()
        if s.isdigit():
            s = s.lstrip("0") or "0"  # 0101 aur 101 ek hi maano
    return s


def make_keys(df, cols, loose):
    if not cols:
        return pd.Series([""] * len(df), index=df.index)
    parts = [df[c].map(lambda v: norm_key(v, loose)) for c in cols]
    out = parts[0]
    for p in parts[1:]:
        out = out + "||" + p
    # agar koi bhi part khali hai to key khali maano
    empty = pd.concat([p == "" for p in parts], axis=1).any(axis=1)
    out[empty] = ""
    return out


def _to_numbers(df):
    out = df.copy()
    for c in out.columns:
        vals = out[c].astype(str)
        filled = vals[vals != ""]
        if len(filled) and filled.map(lambda v: bool(NUM_RE.match(v))).all():
            out[c] = pd.to_numeric(out[c].replace("", np.nan), errors="coerce")
    return out


def merge_files(main_df, main_keys, others, loose=True, overwrite=False, add_unmatched=False, add_source=True):
    """others: list of dict(name, df, keys, mapping{other_col: target_col})."""
    master = main_df.copy()
    mkey = make_keys(master, main_keys, loose)
    report, unmatched_frames = [], []
    if add_source:
        master["Data kahan se mila"] = ""

    for o in others:
        df, mapping = o["df"], o["mapping"]
        if not mapping:
            report.append({"File": o["name"], "Kul rows": len(df), "Match hui": 0, "Nahi mili": len(df),
                           "Bhari gayi cells": 0, "Note": "Koi column chuna nahi"})
            continue
        okey = make_keys(df, o["keys"], loose)
        dups = int(okey[okey != ""].duplicated().sum())
        # ek key ki kai rows ho to har column ka pehla bhara hua value lo
        tmp = df[list(mapping)].copy()
        tmp["__k"] = okey
        tmp = tmp[tmp["__k"] != ""]
        lookup = tmp.replace("", np.nan).groupby("__k", sort=False).first()

        for src, tgt in mapping.items():
            if tgt not in master.columns:
                master[tgt] = ""
        hit = mkey.isin(lookup.index) & (mkey != "")
        filled_cells = 0
        for src, tgt in mapping.items():
            new_vals = mkey[hit].map(lookup[src])
            new_vals = new_vals[new_vals.notna() & (new_vals.astype(str) != "")]
            if not overwrite:
                cur = master.loc[new_vals.index, tgt].astype(str).str.strip()
                new_vals = new_vals[cur == ""]
            master.loc[new_vals.index, tgt] = new_vals.astype(str).values
            filled_cells += len(new_vals)
            if add_source and len(new_vals):
                idx = new_vals.index
                prev = master.loc[idx, "Data kahan se mila"]
                master.loc[idx, "Data kahan se mila"] = [
                    p if o["name"] in p.split(", ") else (f"{p}, {o['name']}" if p else o["name"]) for p in prev]

        matched_other = okey.isin(set(mkey[mkey != ""])) & (okey != "")
        not_found = df[~matched_other].copy()
        if len(not_found):
            not_found.insert(0, "File", o["name"])
            unmatched_frames.append(not_found)
            if add_unmatched:
                add = pd.DataFrame("", index=range(len(not_found)), columns=master.columns)
                for mc, oc in zip(main_keys, o["keys"]):
                    add[mc] = not_found[oc].values
                for src, tgt in mapping.items():
                    add[tgt] = not_found[src].values
                if add_source:
                    add["Data kahan se mila"] = o["name"] + " (nayi row)"
                master = pd.concat([master, add], ignore_index=True)
                mkey = make_keys(master, main_keys, loose)

        report.append({"File": o["name"], "Kul rows": len(df), "Match hui": int(matched_other.sum()),
                       "Nahi mili": int((~matched_other).sum()), "Bhari gayi cells": filled_cells,
                       "Note": f"{dups} duplicate key (pehla value liya)" if dups else ""})

    main_nomatch = int(((mkey == "") | ~mkey.isin(
        set().union(*[set(make_keys(o["df"], o["keys"], loose)) for o in others]) if others else set())).sum())
    unmatched = pd.concat(unmatched_frames, ignore_index=True) if unmatched_frames else pd.DataFrame()
    if add_source:
        master = master[[c for c in master.columns if c != "Data kahan se mila"] + ["Data kahan se mila"]]
    return master, pd.DataFrame(report), unmatched, main_nomatch


def master_excel_bytes(master, report, unmatched):
    bio = io.BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as xw:
        _to_numbers(master).to_excel(xw, sheet_name="Master", index=False)
        report.to_excel(xw, sheet_name="Report", index=False)
        if len(unmatched):
            unmatched.to_excel(xw, sheet_name="Match nahi hue", index=False)
        from openpyxl.styles import Font, PatternFill
        for ws in xw.book.worksheets:
            ws.freeze_panes = "A2"
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="14213D")
            for col in ws.columns:
                width = max((len(str(c.value)) for c in list(col)[:300] if c.value is not None), default=8)
                ws.column_dimensions[col[0].column_letter].width = min(max(width + 2, 8), 45)
    return bio.getvalue()


def _file_settings(f, key):
    data = f.getvalue()
    sheets = _sheet_names(data, f.name)
    c1, c2 = st.columns(2)
    sheet = c1.selectbox("Sheet", sheets, key=f"sh_{key}") if len(sheets) > 1 else (sheets[0] if sheets else None)
    hl = c2.number_input("Heading kaunsi line me hai", 1, 50, 1, key=f"hl_{key}",
                         help="Agar upar title likha hai to heading wali line ka number do")
    return read_table(data, f.name, sheet, hl)


def _chips(cols, cls=""):
    import html as _h
    return " ".join(f'<span class="chip {cls}">{_h.escape(str(c))}</span>' for c in cols)


def _columns_overview(main_f, main_df, other_dfs):
    """Saari files ke column ek hi jagah, saaf-saaf alag alag dikhao."""
    st.markdown("**📋 Saari files ke column ek nazar me**")
    html = '<div class="plan"><b class="t">📗 Main: ' + main_f.name + f' ({len(main_df.columns)} column)</b>' \
           + _chips(main_df.columns, "old") + "</div>"
    for name, df, i in other_dfs:
        html += f'<div class="plan"><b class="t">📄 File {i + 1}: {name} ({len(df.columns)} column)</b>' \
                + _chips(df.columns) + "</div>"
    st.markdown(html, unsafe_allow_html=True)


def _show_plan(main_df, main_keys, others, loose, add_source):
    """Button dabane se pehle dikhao: kis column se match hoga, kaunse column judenge, master me kya banega."""
    import html as _h
    st.markdown("**👀 Aise match hoga aur aise Master banegi** (button dabane se pehle check kar lo)")
    mkey = make_keys(main_df, main_keys, loose)
    main_set = set(mkey[mkey != ""])
    master_cols = list(main_df.columns)
    new_cols = []
    for o in others:
        okey = make_keys(o["df"], o["keys"], loose)
        matched = int(((okey != "") & okey.isin(main_set)).sum())
        pairs = " &nbsp;+&nbsp; ".join(f"<b>{_h.escape(mk)}</b> = <b>{_h.escape(ok)}</b>"
                                      for mk, ok in zip(main_keys, o["keys"]))
        if o["mapping"]:
            lines = ""
            for src, tgt in o["mapping"].items():
                is_new = tgt not in master_cols
                if is_new and tgt not in new_cols:
                    new_cols.append(tgt)
                tag = "naya column" if is_new else "main ka column bharega"
                lines += (f'<span class="chip">{_h.escape(src)}</span> → '
                          f'<span class="chip {"new" if is_new else "old"}">{_h.escape(tgt)}</span> '
                          f'<small>({tag})</small><br>')
        else:
            lines = "<i>Koi column nahi chuna, ye file kuch nahi jodegi.</i>"
        st.markdown(
            f'<div class="plan"><b class="t">📄 {_h.escape(o["name"])}</b>'
            f'🔑 Match: {pairs}<br>'
            f'✅ Match hone wali rows: <b>{matched}</b> / {len(o["df"])}<br>'
            f'➕ Jo column judenge:<br>{lines}</div>', unsafe_allow_html=True)

    final = (_chips(main_key_cols := [c for c in master_cols if c in main_keys], "key")
             + _chips([c for c in master_cols if c not in main_keys], "old")
             + _chips(new_cols, "new")
             + (_chips(["Data kahan se mila"], "new") if add_source else ""))
    st.markdown(
        '<div class="plan"><b class="t">📑 Master file ke column</b>' + final +
        '<br><small>🟨 match wala column &nbsp; 🟦 main file ke column &nbsp; 🟩 naye column</small></div>',
        unsafe_allow_html=True)


def _step(n, title, sub=""):
    st.markdown(f'<div class="step"><span class="n">{n}</span><div><b>{title}</b>'
                f'{"<small>" + sub + "</small>" if sub else ""}</div></div>', unsafe_allow_html=True)


def _progress(done):
    labels = ["Files chuno", "Match column", "Check karo", "Master file"]
    cur = next((i for i, d in enumerate(done) if not d), len(done))
    html = '<div class="prog">'
    for i, l in enumerate(labels):
        cls = "done" if done[i] else ("now" if i == cur else "")
        html += f'<div class="p {cls}">{"✓ " if done[i] else str(i + 1) + ". "}{l}</div>'
    st.markdown(html + "</div>", unsafe_allow_html=True)


def _short(name, n=16):
    return name if len(name) <= n else name[:n - 1] + "…"


def ui_merge():
    if not login_box():
        return
    user = st.session_state["auth_user"]
    try:
        c1, c2 = st.columns([4, 1], vertical_alignment="center")
    except TypeError:  # purana Streamlit
        c1, c2 = st.columns([4, 1])
    c1.markdown(f'<div class="userbar"><div class="av">{user[:1].upper()}</div>'
                f'<div class="t"><b>{user}</b><small>Login hai</small></div></div>', unsafe_allow_html=True)
    if c2.button("Logout", key="logout", use_container_width=True):
        st.session_state.pop("auth_user", None)
        st.rerun()

    ss = st.session_state
    f1 = bool(ss.get("m_main")) and bool(ss.get("m_others"))
    f2 = f1 and bool(ss.get("mk"))
    f4 = "merge_out" in ss
    _progress([f1, f2, f2 and f1, f4])

    types = ["xlsx", "xls", "csv"]

    # ---------- 1. files ----------
    _step(1, "Files chuno", "Ek main file, aur jitni chaho utni dusri files")
    u1, u2 = st.columns(2)
    with u1:
        st.markdown('<div class="upl">📗 Main file</div>', unsafe_allow_html=True)
        st.caption("Isi me data bhara jayega")
        main_f = st.file_uploader("Main file", type=types, key="m_main", label_visibility="collapsed")
    with u2:
        st.markdown('<div class="upl">📄 Dusri files</div>', unsafe_allow_html=True)
        st.caption("Ek saath kai files chun sakte ho")
        other_fs = st.file_uploader("Dusri files", type=types, accept_multiple_files=True, key="m_others",
                                    label_visibility="collapsed")
    if not main_f or not other_fs:
        st.info("👆 Dono jagah file daalo: left me main file, right me ek ya zyada dusri files.")
        return

    # ---------- files padho ----------
    labels = ["📗 Main"] + [f"📄 {i + 1}. {_short(f.name)}" for i, f in enumerate(other_fs)]
    tabs = st.tabs(labels)
    try:
        with tabs[0]:
            st.caption(main_f.name)
            main_df = _file_settings(main_f, "main")
            st.caption(f"{len(main_df)} rows · {len(main_df.columns)} columns")
            st.dataframe(main_df.head(5), use_container_width=True, hide_index=True)
    except Exception as e:
        st.error(f"Main file padh nahi paye: {e}")
        return

    other_dfs = []
    for i, f in enumerate(other_fs):
        with tabs[i + 1]:
            try:
                st.caption(f.name)
                df = _file_settings(f, f"o{i}")
                st.caption(f"{len(df)} rows · {len(df.columns)} columns")
                st.dataframe(df.head(5), use_container_width=True, hide_index=True)
                other_dfs.append((f.name, df, i))
            except Exception as e:
                st.error(f"{f.name} padh nahi paye: {e}")
    if not other_dfs:
        return

    _columns_overview(main_f, main_df, other_dfs)
    sig = (main_f.name, main_f.size, tuple((f.name, f.size) for f in other_fs))
    if ss.get("merge_sig") != sig:
        ss["merge_sig"] = sig
        ss.pop("merge_out", None)

    # ---------- 2. match column ----------
    _step(2, "Kis column se milana hai", "Ek baar chuno, wahi sabhi dusri files par lagega")
    main_cols = list(main_df.columns)
    n_files = len(other_dfs)

    # dusri files ke column, jo sabse zyada files me hain wo pehle
    freq = {}
    for _, df, _i in other_dfs:
        for c in df.columns:
            freq[c] = freq.get(c, 0) + 1
    all_ocols = sorted(freq, key=lambda c: -freq[c])
    fmt = lambda c: f"{c}   ({freq[c]}/{n_files} files me)"

    guess = [c for c in main_cols if re.search(r"roll|reg|enrol|aadhaar|aadhar|id\b|mobile|code", c, re.I)][:1]
    with st.container(border=True):
        k1, k2 = st.columns(2)
        with k1:
            st.markdown("**📗 Main file me kaunsa column?**")
            main_keys = st.multiselect("Main file ka column", main_cols, default=guess or main_cols[:1],
                                       key="mk", label_visibility="collapsed",
                                       help="Ek se zyada column bhi chun sakte ho (jaise Roll No. + Class)")
        if not main_keys:
            k2.markdown("**📄 Dusri files me kaunsa column?**")
            k2.info("Pehle left me main file ka column chuno.")
            return
        glob = []
        with k2:
            st.markdown("**📄 Sabhi dusri files me kaunsa column?**")
            for j, mk in enumerate(main_keys):
                default = next((c for c in all_ocols if norm_key(c) == norm_key(mk)), all_ocols[0])
                glob.append(st.selectbox(f"'{mk}' ke saamne", all_ocols, index=all_ocols.index(default),
                                         format_func=fmt, key=f"gk_{j}", label_visibility="collapsed"
                                         if len(main_keys) == 1 else "visible"))
        pairs_txt = " + ".join(f"**{mk}** = **{g}**" for mk, g in zip(main_keys, glob))
        st.success(f"Match aise hoga: {pairs_txt}  \nUpload ki gayi **{n_files} files** ka ye column main file ke column se milaya jayega.")

    others = []
    bad = [n for n, df, _i in other_dfs if any(g not in df.columns for g in glob)]
    st.markdown("**Har file ka match column**" + (f"  — ⚠ {len(bad)} file me column nahi mila" if bad else "  — ✓ sabme mil gaya"))
    for name, df, i in other_dfs:
        ocols = list(df.columns)
        missing = [g for g in glob if g not in ocols]
        title = f"📄 {name}" + ("   ⚠ match column nahi mila" if missing else "   ✓")
        with st.expander(title, expanded=bool(missing)):
            okeys = []
            if missing:
                st.warning("Is file me " + ", ".join(f"'{m}'" for m in missing) +
                           " column nahi hai. Neeche is file ka sahi column chuno.")
                override = True
            else:
                override = st.checkbox("Is file me column ka naam alag hai, alag chunna hai", key=f"ovr_{i}")
            for j, (mk, g) in enumerate(zip(main_keys, glob)):
                if override or g not in ocols:
                    okeys.append(st.selectbox(f"🔑 '{mk}' ke saamne (is file me)", ocols,
                                              index=ocols.index(g) if g in ocols else 0, key=f"ok_{i}_{j}"))
                else:
                    okeys.append(g)
        others.append({"name": name, "df": df, "keys": okeys, "mapping": {}})

    # ---------- 3. check + options ----------
    _step(3, "Check karo aur column chuno", "Main ke sab column aayenge; dusri files se jo chahiye wo chuno")
    with st.container(border=True):
        st.markdown(f"**📗 Main file ke sab {len(main_cols)} column master me aayenge**")
        st.markdown(_chips(main_cols, "old"), unsafe_allow_html=True)

    # dusri files ke wo column jo match column nahi hain
    ofreq = {}
    for o in others:
        for c in o["df"].columns:
            if c not in o["keys"]:
                ofreq[c] = ofreq.get(c, 0) + 1
    avail = sorted(ofreq, key=lambda c: -ofreq[c])
    with st.container(border=True):
        st.markdown("**📄 Dusri files se kaunse column master me chahiye?**")
        take_all = st.checkbox("Sab column le lo", value=False, key="takeall")
        picked = st.multiselect("Column chuno", avail, default=avail if take_all else [],
                                format_func=lambda c: f"{c}   ({ofreq[c]}/{n_files} files me)",
                                key=f"picked_{int(take_all)}", label_visibility="collapsed",
                                placeholder="Yahan se wo column chuno jo master file me chahiye...")
        tmap = {}
        if picked:
            with st.expander("Master me column ka naam / jagah badalni ho to (optional)", expanded=False):
                tgt_opts = [NEW_COL] + main_cols
                for c in picked:
                    same = next((m for m in main_cols if norm_key(m) == norm_key(c)), None)
                    t = st.selectbox(c, tgt_opts, index=tgt_opts.index(same) if same else 0, key=f"tg_{c}")
                    tmap[c] = c if t == NEW_COL else t
            tg = list(tmap.values())
            if len(tg) != len(set(tg)):
                st.warning("Do column ek hi target column me ja rahe hain, baad wala hi bharega.")
        else:
            st.info("Abhi koi column nahi chuna. Upar se wo column chuno jo master file me chahiye.")
    for o in others:
        o["mapping"] = {c: tmap[c] for c in picked if c in o["df"].columns and c not in o["keys"]}

    loose = ss.get("loose_m", True)
    add_source = ss.get("src_m", True)
    _show_plan(main_df, main_keys, others, loose, add_source)

    with st.container(border=True):
        mode = st.radio("Main file me pehle se data ho to", ["Sirf khali jagah bharo", "Purana data badal do"],
                        horizontal=True, key="mode_m")
        o1, o2 = st.columns(2)
        loose = o1.checkbox("Space / chhote-bade akshar ka farak na dekho", value=True, key="loose_m",
                            help="ABC 12 = abc12, 0101 = 101")
        add_source = o2.checkbox("'Data kahan se mila' column jodo", value=True, key="src_m")
        add_unmatched = o1.checkbox("Jo rows main me nahi hain, unhe neeche jod do", value=False, key="addun_m")
        out_name = o2.text_input("Master file ka naam", "master_file", key="name_m")

    # ---------- 4. master ----------
    _step(4, "Master file banao")
    done_now = False
    if not picked:
        st.warning("Pehle Step 3 me dusri files ke kam se kam ek column chuno.")
    elif st.button("🚀 Data milao aur Master file banao", key="go_m", use_container_width=True):
        with st.spinner("Data mila rahe hain..."):
            try:
                master, report, unmatched, main_nomatch = merge_files(
                    main_df, main_keys, others, loose=loose, overwrite=(mode == "Purana data badal do"),
                    add_unmatched=add_unmatched, add_source=add_source)
                ss["merge_out"] = (master, report, unmatched, main_nomatch, safe_name(out_name, "master_file"))
                done_now = True
            except Exception as e:
                st.error(f"Error: {e}")
                st.code(traceback.format_exc())
        if done_now:
            st.rerun()

    if "merge_out" in ss:
        master, report, unmatched, main_nomatch, fname = ss["merge_out"]
        st.markdown(f'<div class="okbox">✅ Master file taiyar: {len(master)} rows, {len(master.columns)} columns</div>',
                    unsafe_allow_html=True)
        m1, m2, m3 = st.columns(3)
        m1.metric("Bhari gayi cells", int(report["Bhari gayi cells"].sum()) if len(report) else 0)
        m2.metric("Main ki rows bina match", main_nomatch)
        m3.metric("Dusri files ki rows bina match", len(unmatched))
        d1, d2 = st.columns(2)
        d1.download_button("⬇ Master Excel", master_excel_bytes(master, report, unmatched), f"{fname}.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           key="dl_m1", use_container_width=True)
        d2.download_button("⬇ Master CSV", master.to_csv(index=False).encode("utf-8-sig"), f"{fname}.csv",
                           "text/csv", key="dl_m2", use_container_width=True)
        rt = st.tabs(["📑 Master", "📊 Report"] + ([f"⚠ Match nahi hue ({len(unmatched)})"] if len(unmatched) else []))
        with rt[0]:
            st.dataframe(master.head(200), use_container_width=True, hide_index=True)
        with rt[1]:
            st.dataframe(report, use_container_width=True, hide_index=True)
        if len(unmatched):
            with rt[2]:
                st.dataframe(unmatched.head(200), use_container_width=True, hide_index=True)


TOOLS = [
    {"id": "excel", "name": "Excel banao", "badge": ".xlsx", "color": "var(--xl)", "fn": ui_excel,
     "desc": "Notice ki roll list ka Excel, links ya PDF se"},
    {"id": "word", "name": "Word banao", "badge": ".docx", "color": "var(--wd)", "fn": ui_word,
     "desc": "PDF jaisa layout ya saaf table, Word me"},
    {"id": "pdf", "name": "Link se PDF", "badge": ".pdf", "color": "var(--pdf)", "fn": ui_links_to_pdf,
     "desc": "Notice ki PDF seedha download karo"},
    {"id": "size", "name": "Size badlo", "badge": "KB<br>MB", "color": "var(--ink)", "fn": ui_resize,
     "desc": "PDF, Word, Excel aur image ka size chhota ya bada karo"},
    {"id": "convert", "name": "Format badlo", "badge": "JPG<br>PNG", "color": "var(--teal)", "fn": ui_convert,
     "desc": "Image aur PDF ko ek dusre me badlo"},
    {"id": "photo", "name": "Passport photo", "badge": "35×<br>45", "color": "var(--amber)", "fn": ui_passport,
     "desc": "Background badlo, naam-date lagao, print sheet banao"},
    {"id": "merge", "name": "Data milao 🔒", "badge": "A+B<br>=M", "color": "var(--plum)", "fn": ui_merge,
     "desc": "Login karke main file me dusri files ka data match karke bharo, Master file pao"},
]
TOOL_BY_ID = {t["id"]: t for t in TOOLS}

if "tool" not in st.session_state:
    st.session_state["tool"] = None


def open_tool(tool_id):
    st.session_state["tool"] = tool_id


def tile_box(key):
    try:
        return st.container(key=key)
    except TypeError:  # purana Streamlit
        return st.container()


def show_home():
    st.markdown(
        """
<div class="hero">
  <div class="files">
    <span class="fs big" style="--c:var(--xl)">.xlsx</span>
    <span class="fs big" style="--c:var(--wd)">.docx</span>
    <span class="fs big" style="--c:var(--pdf)">.pdf</span>
  </div>
  <h1>Notice aur files ke kaam, ek hi jagah</h1>
  <p>Roll list ka Excel ya Word banao, PDF nikalo, file ka size badlo, passport photo banao, ya files ka data milao.</p>
</div>
""",
        unsafe_allow_html=True,
    )
    for i in range(0, len(TOOLS), 2):
        cols = st.columns(2)
        for col, t in zip(cols, TOOLS[i:i + 2]):
            with col:
                with tile_box(f"tile_{t['id']}"):
                    st.markdown(
                        f'<div class="tile" style="--c:{t["color"]}"><span class="fs">{t["badge"]}</span>'
                        f'<div><b>{t["name"]}</b><span class="d">{t["desc"]}</span></div></div>',
                        unsafe_allow_html=True,
                    )
                    st.button("Kholo", key=f"open_{t['id']}", on_click=open_tool, args=(t["id"],))


def show_tool(t):
    st.button("← Saare tools", key="back", on_click=open_tool, args=(None,))
    st.markdown(
        f'<div class="thead" style="--c:{t["color"]}"><span class="fs big">{t["badge"]}</span>'
        f'<div><h2>{t["name"]}</h2><p>{t["desc"]}</p></div></div>',
        unsafe_allow_html=True,
    )
    with tile_box("panel"):
        t["fn"]()


current = TOOL_BY_ID.get(st.session_state["tool"])
if current is None:
    show_home()
else:
    show_tool(current)
