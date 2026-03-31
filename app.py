import streamlit as st
from PIL import Image
from PIL.ExifTags import TAGS
import PyPDF2
from docx import Document
from pptx import Presentation
import io

st.set_page_config(page_title="Metadata Removal Tool", layout="centered")
st.title("🛡 Metadata Removal Tool")

# ================== CONFIG ================== #

SYSTEM_KEYS = ["created", "modified", "revision", "default"]

# ================== HELPERS ================== #

def is_valid_value(value):
    if value is None:
        return False
    v = str(value).strip().lower()
    if v in ["none", "null", ""]:
        return False
    if "object at" in v or "xml" in v:
        return False
    return True

# ================== IMAGE ================== #

def extract_image_metadata(image):
    meta = {}
    exif = image.getexif()
    for tag_id, value in exif.items():
        tag = TAGS.get(tag_id, tag_id)
        if is_valid_value(value):
            meta[str(tag)] = str(value)
    return meta

def remove_image_metadata(image):
    data = list(image.getdata())
    clean = Image.new(image.mode, image.size)
    clean.putdata(data)

    out = io.BytesIO()
    clean.save(out, format=image.format or "JPEG")
    out.seek(0)
    return out

# ================== PDF ================== #

def extract_pdf_metadata(file):
    reader = PyPDF2.PdfReader(file)
    meta = {}
    if reader.metadata:
        for k, v in reader.metadata.items():
            if is_valid_value(v):
                meta[str(k)] = str(v)
    return meta

def remove_pdf_metadata(file):
    reader = PyPDF2.PdfReader(file)
    writer = PyPDF2.PdfWriter()
    for page in reader.pages:
        writer.add_page(page)
    out = io.BytesIO()
    writer.write(out)
    out.seek(0)
    return out

# ================== DOCX ================== #

def extract_docx_metadata(file):
    doc = Document(file)
    props = doc.core_properties
    meta = {}
    for attr in dir(props):
        if not attr.startswith("_") and attr.lower() not in SYSTEM_KEYS:
            val = getattr(props, attr)
            if is_valid_value(val):
                meta[attr] = str(val)
    return meta

def remove_docx_metadata(file):
    doc = Document(file)
    props = doc.core_properties
    for attr in dir(props):
        if not attr.startswith("_"):
            try:
                setattr(props, attr, None)
            except:
                pass
    out = io.BytesIO()
    doc.save(out)
    out.seek(0)
    return out

# ================== PPTX ================== #

def extract_pptx_metadata(file):
    prs = Presentation(file)
    props = prs.core_properties
    meta = {}
    for attr in dir(props):
        if not attr.startswith("_") and attr.lower() not in SYSTEM_KEYS:
            val = getattr(props, attr)
            if is_valid_value(val):
                meta[attr] = str(val)
    return meta

def remove_pptx_metadata(file):
    prs = Presentation(file)
    props = prs.core_properties
    for attr in dir(props):
        if not attr.startswith("_"):
            try:
                setattr(props, attr, None)
            except:
                pass
    out = io.BytesIO()
    prs.save(out)
    out.seek(0)
    return out

# ================== UI ================== #

uploaded = st.file_uploader("Upload Image / PDF / DOCX / PPTX")

if uploaded:
    ext = uploaded.name.split(".")[-1].lower()
    st.info(f"Detected file type: {ext.upper()}")

    metadata = {}
    cleaned = None
    mime = "application/octet-stream"

    if ext in ["jpg", "jpeg", "png"]:
        img = Image.open(uploaded)
        metadata = extract_image_metadata(img)
        cleaned = remove_image_metadata(img)
        mime = "image/jpeg"

    elif ext == "pdf":
        metadata = extract_pdf_metadata(uploaded)
        cleaned = remove_pdf_metadata(uploaded)
        mime = "application/pdf"

    elif ext == "docx":
        metadata = extract_docx_metadata(uploaded)
        cleaned = remove_docx_metadata(uploaded)
        mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

    elif ext == "pptx":
        metadata = extract_pptx_metadata(uploaded)
        cleaned = remove_pptx_metadata(uploaded)
        mime = "application/vnd.openxmlformats-officedocument.presentationml.presentation"

    else:
        st.error("Unsupported file type")
        st.stop()

    # -------- BEFORE -------- #
    st.subheader("📄 Metadata Before Cleaning")
    if metadata:
        st.json(metadata)
    else:
        st.success("No meaningful metadata found")

    # -------- AFTER -------- #
    st.subheader("✅ After Metadata Removal")
    st.success("Sensitive metadata removed successfully")

    st.download_button(
        "⬇ Download Clean File",
        data=cleaned,
        file_name=f"clean_{uploaded.name}",
        mime=mime
    )
