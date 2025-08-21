import io
import os
import platform
import pdfplumber
from PIL import Image
import numpy as np
import pypdfium2 as pdfium
import pytesseract
import re

# Autodetección de Tesseract en Windows (si no está en PATH)
if os.name == 'nt':
	default_cmd = r"C:\\Program Files\\Tesseract-OCR\\tesseract.exe"
	if os.path.exists(default_cmd):
		pytesseract.pytesseract.tesseract_cmd = default_cmd
	elif os.environ.get("TESSERACT_CMD"):
		pytesseract.pytesseract.tesseract_cmd = os.environ["TESSERACT_CMD"]

try:
	_TESS_VERSION = str(pytesseract.get_tesseract_version())
	_TESS_OK = True
except Exception:
	_TESS_VERSION = None
	_TESS_OK = False


def _images_from_pdf_bytes(data: bytes, max_pages: int = 5, scale: float = 3.0):
	"""Renderiza cada página del PDF a imagen PIL usando pypdfium2 (sin Poppler)."""
	doc = pdfium.PdfDocument(io.BytesIO(data))
	imgs = []
	try:
		page_count = min(len(doc), max_pages)
		for i in range(page_count):
			page = doc[i]
			# mayor escala para mejorar OCR (~216-300 DPI)
			bitmap = page.render(scale=scale).to_pil()
			imgs.append(bitmap.convert("RGB"))
	finally:
		doc.close()
	return imgs


def _preprocess_for_ocr(img: Image.Image) -> Image.Image:
	"""Preprocesa imagen para OCR: escala, grises, binarización ligera."""
	g = img.convert("L")
	# Binarización simple
	bw = g.point(lambda x: 255 if x > 180 else 0, mode='1')
	return bw.convert("L")


def extract_text_from_pdf(pdf_file) -> str:
	"""
	1) Intenta texto nativo con pdfplumber.
	2) Si es insuficiente, rasteriza con pypdfium2 y aplica Tesseract OCR por página.
	Acepta path, file-like o bytes.
	"""
	# Leer bytes
	if hasattr(pdf_file, 'read'):
		data = pdf_file.read()
	elif isinstance(pdf_file, (str, bytes, bytearray)):
		if isinstance(pdf_file, str):
			with open(pdf_file, 'rb') as f:
				data = f.read()
		else:
			data = bytes(pdf_file)
	else:
		with open(str(pdf_file), 'rb') as f:
			data = f.read()

	# 1) Texto nativo
	text = ""
	try:
		with pdfplumber.open(io.BytesIO(data)) as pdf:
			for page in pdf.pages:
				t = page.extract_text() or ""
				text += t + "\n"
	except Exception:
		text = ""

	if len(text.strip()) >= 50:
		return text

	# 2) OCR con Tesseract (no necesita Poppler)
	if not _TESS_OK:
		raise RuntimeError("Tesseract no está instalado o no está en PATH. Instálalo y reinicia la app.")
	ocr_text = []
	for img in _images_from_pdf_bytes(data):
		try:
			proc = _preprocess_for_ocr(img)
			txt = pytesseract.image_to_string(proc, lang="spa+eng", config="--oem 1 --psm 6")
			if len((txt or "").strip()) < 30:
				# intenta otro modo de segmentación
				txt = pytesseract.image_to_string(proc, lang="spa+eng", config="--oem 1 --psm 4")
			ocr_text.append(txt)
		except pytesseract.TesseractNotFoundError:
			# Sin Tesseract, regresa texto nativo (posible vacío)
			return text
	return "\n".join(ocr_text)


def _read_pdf_bytes(pdf_file) -> bytes:
	if hasattr(pdf_file, 'read'):
		return pdf_file.read()
	elif isinstance(pdf_file, (str, bytes, bytearray)):
		if isinstance(pdf_file, str):
			with open(pdf_file, 'rb') as f:
				return f.read()
		return bytes(pdf_file)
	else:
		with open(str(pdf_file), 'rb') as f:
			return f.read()


def get_value_below_label(pdf_file, label_regex: str, y_gap: float = 50.0, x_margin: float = 10.0) -> str | None:
	"""Busca un valor textual directamente debajo de un label (por ejemplo INCOTERM) usando coordenadas.
	- label_regex: regex del texto del label (ej. r"\\bINCOTERM(S)?\\b")
	- y_gap: altura máxima debajo del label para buscar
	- x_margin: margen lateral para incluir texto debajo
	"""
	data = _read_pdf_bytes(pdf_file)
	try:
		with pdfplumber.open(io.BytesIO(data)) as pdf:
			for page in pdf.pages:
				words = page.extract_words() or []
				# Normalizar y buscar el label
				for w in words:
					txt = (w.get('text') or '').strip()
					if re.search(label_regex, txt, flags=re.IGNORECASE):
						x0 = float(w.get('x0', 0.0)) - x_margin
						x1 = float(w.get('x1', 0.0)) + x_margin
						y0 = float(w.get('bottom', 0.0))
						y1 = y0 + y_gap
						# Buscar palabras dentro de la caja debajo del label
						below = []
						for ww in words:
							wx0 = float(ww.get('x0', 0.0))
							wx1 = float(ww.get('x1', 0.0))
							wtop = float(ww.get('top', 0.0))
							wbot = float(ww.get('bottom', 0.0))
							if wx0 >= x0 and wx1 <= x1 and wtop >= y0 and wbot <= y1:
								below.append(ww)
						if below:
							below = sorted(below, key=lambda a: (a.get('top', 0.0), a.get('x0', 0.0)))
							candidate = ' '.join((b.get('text') or '').strip() for b in below).strip()
							# Tomar primer token tipo código corto
							for token in re.split(r"\s+", candidate):
								token_clean = re.sub(r"[^A-Za-z0-9]", "", token)
								if 2 <= len(token_clean) <= 6:
									return token_clean.upper()
							if candidate:
								return candidate.strip()
	except Exception:
		return None
	return None


