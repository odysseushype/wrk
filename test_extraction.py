"""Test script for extraction logic - not part of the app."""
import fitz, re, io
from rapidocr_onnxruntime import RapidOCR
from PIL import Image

def get_ocr_engine():
    return RapidOCR()

def _ocr_image(img):
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    ocr = get_ocr_engine()
    result, _ = ocr(buf.getvalue())
    if not result:
        return []
    items = [{"y": r[0][0][1], "x": r[0][0][0], "text": r[1], "conf": r[2]} for r in result]
    items.sort(key=lambda i: (i["y"], i["x"]))
    return items

def detect_rotation(img_orig):
    ocr = get_ocr_engine()
    buf0 = io.BytesIO(); img_orig.save(buf0, format="PNG")
    res0, _ = ocr(buf0.getvalue()); count_0 = len(res0) if res0 else 0
    img_90 = img_orig.rotate(90, expand=True)
    buf90 = io.BytesIO(); img_90.save(buf90, format="PNG")
    res90, _ = ocr(buf90.getvalue()); count_90 = len(res90) if res90 else 0
    print("count_0=%d, count_90=%d" % (count_0, count_90))
    return 90 if count_90 > count_0 else 0

def _extract_cartao(page):
    clip = fitz.Rect(55, 775, 400, 825)
    pix = page.get_pixmap(dpi=600, clip=clip)
    img = Image.open(io.BytesIO(pix.tobytes("png")))
    items = _ocr_image(img)
    combined = " ".join(i["text"] for i in items).upper()
    print("Cartao OCR:", repr(combined[:200]))
    if re.search(r"318\s*G|318\s*/|KLAM|DUPLEX|D3\s*WST|ARTAO\s*D|CARTAO\s*D", combined):
        return "KB 318"
    return ""

with open("template/581624.pdf", "rb") as f:
    pdf_bytes = f.read()

doc = fitz.open(stream=pdf_bytes, filetype="pdf")
page = doc[0]
pix = page.get_pixmap(dpi=400)
img_orig = Image.open(io.BytesIO(pix.tobytes("png")))
rotation = detect_rotation(img_orig)
print("Rotation:", rotation)
cartao = _extract_cartao(page)
print("Cartao:", cartao)
img_read = img_orig.rotate(rotation, expand=True) if rotation else img_orig
doc.close()

items = _ocr_image(img_read)
all_text = " ".join(i["text"] for i in items)

# PRODUTO
produto_pattern = re.compile(r"(\d+\s*LT\s*\d+\s*ml\s*FM\s+[\w]+\s+[\w]+)", re.IGNORECASE)
produto = ""
for item in items:
    m = produto_pattern.search(item["text"])
    if m:
        c = m.group(1).strip()
        if len(c) > len(produto): produto = c
print("Produto:", repr(produto))

# CLIENTE
cliente = ""
if produto:
    fm = re.search(r"FM\s+(\w+)", produto, re.IGNORECASE)
    if fm: cliente = fm.group(1).upper()
print("Cliente:", cliente)

# CODIGO
codigo = ""
for item in items:
    if "Parc" in item["text"] and len(item["text"]) < 20:
        x_label = item["x"]; y_label = item["y"]
        candidates = []
        for other in items:
            if abs(other["x"] - x_label) < 400 and abs(other["y"] - y_label) < 300:
                m = re.match(r"^(\d{3,5})$", other["text"].strip())
                if m: candidates.append((abs(other["y"] - y_label), other["text"]))
        if candidates: candidates.sort(); codigo = candidates[0][1]
        break
print("Codigo:", codigo)

# OS
os_numbers = []
for item in items:
    t = item["text"].strip()
    m = re.search(r"O\.?S\.?\s*:?\s*(\d{5,7})", t)
    if m: os_numbers.append(m.group(1))
    elif re.match(r"^5\d{5}$", t): os_numbers.append(t)
unique_os = sorted(set(os_numbers))
op = unique_os[-1] if unique_os else ""
print("OS numbers:", unique_os, "-> OP:", op)

# TIRAGEM
tiragem = ""
for item in items:
    if item["text"].strip().rstrip(":").upper() == "TIRAGEM":
        y_t = item["y"]; x_t = item["x"]
        qty_candidates = []
        for other in items:
            if abs(other["y"] - y_t) < 200 and other["text"] != item["text"]:
                m = re.match(r"^[\d.,]+$", other["text"].strip())
                if m and len(other["text"].strip()) >= 3:
                    qty_candidates.append((abs(other["x"] - x_t), other["text"]))
        if qty_candidates: qty_candidates.sort(); tiragem = qty_candidates[0][1]
        break

if not tiragem:
    for item in items:
        if "QUANT" in item["text"].upper() and "TOTAL" in item["text"].upper():
            y_q = item["y"]
            for other in items:
                if abs(other["y"] - y_q) < 120:
                    m = re.match(r"^[\d.,]+$", other["text"].strip())
                    if m and len(other["text"].strip()) > 3:
                        tiragem = other["text"].strip(); break
            break
print("Tiragem:", tiragem)
print()
print("=== SUMMARY ===")
print("Cliente:", cliente)
print("Codigo:", codigo)
print("Produto:", produto)
print("OP:", op)
print("Cartao:", cartao)
print("Tiragem:", tiragem)

