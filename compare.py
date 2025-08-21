import io
import re
import os
from pathlib import Path
import numpy as np
import pandas as pd

from extractor import extract_text_from_pdf

# ==== Parámetros claves ====
INVOICE_KEYS = {
	"Factura": r"Invoice\s*ID\s*:\s*(?P<val>.+)",
	"Fecha Factura": r"Date\s*:\s*(?P<val>.+)",
	# DESCRIPTION: el valor (Núm. de Parte) está EN LA LÍNEA DE ABAJO → se maneja aparte
	# Para UNIT PRICE y Quantity SHP el valor puede estar debajo, por eso añadimos fallback más abajo
	"Precio Unitario": r"UNIT\s*PRICE[\s\n]*:?\s*(?P<val>[-\d\.,]+)",
	"Cantidad": r"Quantity\s*SHP[\s\n]*:?\s*(?P<val>[-\d\.,]+)",
}

PEDIMENTO_KEYS = {
	"Pedimento": r"NUM\.\s*PEDIMENTO\s*:?\s*(?P<val>[\d\-\s]+)",
	"Tipo de Cambio": r"TIPO\s*CAMBIO\s*:?\s*(?P<val>[-\d\.,]+)",
	"Valor Comercial MN Pedimento": r"PRECIO\s*PAGADO[\/\s]*VALOR\s*COMERCIAL\s*:?\s*(?P<val>[-\d\.,]+)",
	"Valor Aduana MN Pedimento": r"VALOR\s*ADUANA\s*:?\s*(?P<val>[-\d\.,]+)",
	"Factor Moneda": r"FACTOR\s*MON\.?\s*FACT\s*:?\s*(?P<val>[-\d\.,]+)",
	"Incoterms": r"INCOTERM[S]?\s*:?\s*(?P<val>\w+)",
	"Cove": r"\bCOVE[\w\d]+",
	"Secuencia": r"\bSEC\b[\s\n]*?(?P<val>[-\d]+)",
	"Moneda": r"MONEDA\s*FACT[\s\n]*?(?P<val>[A-Z]{3})",
	"Valor Moneda Facturación": r"VAL\.?\s*MON\.?\s*FACT[\s\n]*?(?P<val>[-\d\.,]+)",
	"Valor Dólares": r"VALOR\s*D[OÓ]LARES\s*:?\s*(?P<val>[-\d\.,]+)",
}

# ==== Utilidades ====

def normalize(s: str) -> str:
	if s is None:
		return ""
	return re.sub(r"\s+", " ", str(s)).strip()

def contains_ok(excel_val, expected: str) -> bool:
	ex = normalize(excel_val).replace(" ", "").upper()
	exp = normalize(expected).replace(" ", "").upper()
	return exp != "" and exp in ex

# ==== Carga Excel ====

def load_catalogs(file_like, sheet_name: str = "Catálogos") -> dict:
	"""Carga catálogos de Unidad e Incoterms desde la hoja especificada."""
	try:
		df_cat = pd.read_excel(file_like, sheet_name=sheet_name, header=None, dtype=object)
		catalogs = {"Incoterms": {}, "Unidad": {}}
		
		# Buscar sección Incoterms
		for i in range(len(df_cat)):
			for j in range(len(df_cat.columns)):
				cell = str(df_cat.iloc[i, j]).upper().strip()
				if "INCOTERM" in cell:
					# Leer tabla de incoterms debajo
					start_row = i + 2  # saltar encabezado
					for row_idx in range(start_row, min(start_row + 20, len(df_cat))):
						code = str(df_cat.iloc[row_idx, j]).strip()
						desc = str(df_cat.iloc[row_idx, j + 1]).strip() if j + 1 < len(df_cat.columns) else ""
						if code and code != "nan" and len(code) <= 5:
							catalogs["Incoterms"][code.upper()] = desc
					break
		return catalogs
	except Exception:
		return {"Incoterms": {}, "Unidad": {}}


def load_master_excel(file_like, sheet_name: str) -> pd.DataFrame:
	# Lectura sin encabezado para autodetectar la fila de títulos
	raw = pd.read_excel(file_like, sheet_name=sheet_name, header=None, dtype=object)
	# Normalizador de celdas
	def _norm_cell(x):
		return normalize(x).upper()
	# Candidatos a nombres de columnas esperadas
	expected = {
		"PEDIMENTO","FECHA","TIPO DE CAMBIO","VALOR COMERCIAL MN PEDIMENTO","VALOR ADUANA MN PEDIMENTO",
		"FACTURA","FECHA FACTURA","FACTOR MONEDA","NÚMERO DE PARTE","UNIDAD","PRECIO UNITARIO","CANTIDAD",
		"INCOTERMS","COVE","SECUENCIA","MONEDA","VALOR MONEDA FACTURACIÓN","VALOR DÓLARES",
		"PRECIO UNITAR+BG3+BU3+BG3+BU3","FACT.INC","VALOR DLS 20 CAMPOS"
	}
	header_row = 0
	best_score = -1
	max_scan_rows = min(10, len(raw))
	for i in range(max_scan_rows):
		row_vals = [_norm_cell(v) for v in list(raw.iloc[i].values)]
		score = sum(1 for v in row_vals if v in expected)
		if score > best_score:
			best_score = score
			header_row = i
	# Construir DF con esa fila como encabezado sin re-leer el archivo
	cols = [normalize(v) for v in list(raw.iloc[header_row].values)]

	# Deduplicar nombres de columnas conservando la primera
	seen: dict[str, int] = {}
	unique_cols: list[str] = []
	for name in cols:
		key = name if name != "" else "COL"
		count = seen.get(key, 0)
		unique_cols.append(key if count == 0 else f"{key}.{count+1}")
		seen[key] = count + 1

	df = raw.iloc[header_row+1:].copy()
	df.columns = unique_cols
	df.reset_index(drop=True, inplace=True)
	return df

# ==== Recorrer carpetas ====

def walk_month_folders(root: Path):
	# Busca recursivamente todos los PDFs y devuelve los directorios padre únicos
	parents: set[Path] = set()
	for pdf in root.rglob("*.pdf"):
		try:
			parents.add(pdf.parent)
		except Exception:
			pass
	for parent in sorted(parents):
		yield parent

# ==== Clasificación por nombre ====

def classify_pdf_kind(filename: str) -> str | None:
	name = filename.lower()
	# FACTURA: empieza con 3_ O contiene NOTA_Q O FACO (revisar primero)
	if name.startswith("3_") or "nota_q" in name or "faco" in name:
		return "factura"
	# PEDIMENTO: múltiples patrones
	if (name.startswith("1_") and "ped_q" in name) or name.startswith("ped_") or name.startswith("ped-"):
		return "pedimento"
	# Fallback para cualquier archivo que contenga PED_Q o PED- (pero no FACO)
	if ("ped_q" in name or "ped-" in name) and "faco" not in name:
		return "pedimento"
	return None

# ==== Extracción campos Factura ====

def _next_line_after(text: str, label_regex: str) -> str | None:
	"""Devuelve la primera línea no vacía DESPUÉS de la etiqueta (regex)."""
	for m in re.finditer(label_regex, text, flags=re.IGNORECASE):
		tail = text[m.end():].splitlines()
		for ln in tail[:6]:
			ln = normalize(ln)
			if ln:
				return ln
	return None


def extract_invoice_fields(pdf_file) -> dict:
	"""Extrae campos SOLO de facturas (archivos 3_, NOTA_Q, FACO)"""
	text = extract_text_from_pdf(pdf_file)
	data = {}
	
	# Campos específicos de FACTURA
	factura_fields = {
		"Factura": r"Invoice\s*ID\s*:\s*(?P<val>.+)",
		"Fecha Factura": r"Date\s*:\s*(?P<val>.+)",
		"Precio Unitario": r"UNIT\s*PRICE[\s\n]*:?\s*(?P<val>[-\d\.,]+)",
		"Cantidad": r"Quantity\s*SHP[\s\n]*:?\s*(?P<val>[-\d\.,]+)",
	}
	
	for col, pattern in factura_fields.items():
		m = re.search(pattern, text, flags=re.IGNORECASE)
		if m:
			data[col] = normalize(m.group("val"))
		else:
			# Fallback para valores en la siguiente línea
			if col == "Precio Unitario":
				v = _next_line_after(text, r"\bUNIT\s*PRICE\b")
				if v and re.search(r"[-\d\.,]", v):
					data[col] = normalize(v)
			elif col == "Cantidad":
				v = _next_line_after(text, r"\bQuantity\s*SHP\b")
				if v and re.search(r"[-\d\.,]", v):
					data[col] = normalize(v)
	
	# DESCRIPTION → Número de Parte: tomar la línea debajo de 'DESCRIPTION'
	part = _next_line_after(text, r"\bDESCRIPTION\b")
	if part:
		data["Número de Parte"] = part

	# Fallback: si no hay número de factura en texto, intentar desde el nombre del archivo
	if "Factura" not in data:
		fname = None
		if hasattr(pdf_file, 'name'):
			fname = getattr(pdf_file, 'name')
		elif isinstance(pdf_file, (str, Path)):
			fname = str(pdf_file)
		if fname:
			base = fname.split("/")[-1].split("\\")[-1]
			m1 = re.search(r"faco[-_\s]?([\d\-]+)", base, flags=re.I)
			m2 = re.search(r"^3[_-]([\w\-]+)", base, flags=re.I)
			fid = m1.group(1) if m1 else (m2.group(1) if m2 else None)
			if fid:
				data["Factura"] = fid
	return data

# ==== Extracción campos Pedimento ====

def extract_pedimento_fields(pdf_file, catalogs: dict = None) -> dict:
	"""Extrae campos SOLO de pedimentos (archivos 1_ con PED_Q)"""
	text = extract_text_from_pdf(pdf_file)
	data = {}
	
	# DEBUG: Guardar texto extraído para revisar
	data["__DEBUG_TEXT__"] = text[:500] + "..." if len(text) > 500 else text
	# Fecha: está bajo "Fechas" → tomamos la primera línea no vacía después de "Fechas"
	fecha = None
	for tag in [r"\bFechas\b", r"\bFECHAS\b", r"\bFecha\b"]:
		for m in re.finditer(tag, text, flags=re.IGNORECASE):
			tail = text[m.end():].splitlines()
			for ln in tail[:4]:  # mirar pocas líneas debajo
				ln = normalize(ln)
				if re.search(r"\d{2}/\d{2}/\d{4}|\d{4}-\d{2}-\d{2}", ln):
					fecha = ln
					break
			if fecha:
				break
		if fecha:
			break
	if fecha:
		data["Fecha"] = fecha

	# Campos por patrones
	for col, pattern in PEDIMENTO_KEYS.items():
		if col == "Cove":
			m = re.search(pattern, text, flags=re.IGNORECASE)
			if m:
				# capturar token tipo COVE********
				data[col] = normalize(m.group(0))
			continue
		m = re.search(pattern, text, flags=re.IGNORECASE)
		if m:
			data[col] = normalize(m.group("val"))
		else:
			# Fallbacks por línea siguiente para ciertos campos
			if col == "Incoterms":
				# FORZAR búsqueda de DAP específicamente como se ve en la imagen
				inco_found = None
				
				# Estrategia directa: buscar DAP en todo el texto
				if re.search(r"\bDAP\b", text, flags=re.IGNORECASE):
					inco_found = "DAP"
				
				# Estrategia 1: Buscar INCOTERM en tabla con valor debajo (más flexible)
				if not inco_found:
					for pattern in [r"\bINCOTERM(S)?\b", r"\bINCOTERM\b", r"INCOTERM"]:
						v = _next_line_after(text, pattern)
						if v:
							# Tomar primera palabra que sea código válido
							words = v.split()
							for word in words:
								clean_word = re.sub(r"[^\w]", "", word).upper()
								if len(clean_word) >= 2 and len(clean_word) <= 5:
									inco_found = clean_word
									break
							if inco_found:
								break
				
				# Estrategia 1.b: por coordenadas debajo del label usando pdfplumber
				if not inco_found:
					try:
						from extractor import get_value_below_label
						coord_val = get_value_below_label(pdf_file, r"\bINCOTERM(S)?\b", y_gap=60.0, x_margin=15.0)
						if coord_val and 2 <= len(coord_val) <= 6:
							inco_found = coord_val.upper()
					except Exception:
						pass
				
				# Estrategia 2: Buscar todos los códigos conocidos
				if not inco_found:
					known_incoterms = ["CFR", "CIF", "CIP", "CPT", "DAF", "DAP", "DAT", "DDP", "DDU", "DEQ", "DES", "EXW", "FAS", "FCA", "FOB"]
					for inco in known_incoterms:
						if re.search(rf"\b{inco}\b", text, flags=re.IGNORECASE):
							inco_found = inco
							break
				
				# DEBUG: Mostrar búsquedas
				debug_info = []
				debug_info.append(f"Texto contiene INCOTERM: {bool(re.search(r'INCOTERM', text, re.I))}")
				debug_info.append(f"Texto contiene DAP: {bool(re.search(r'DAP', text, re.I))}")
				debug_info.append(f"Primeras líneas: {text[:200]}")
				data["__DEBUG_INCOTERM__"] = " | ".join(debug_info)
				
				# Asignar resultado
				if inco_found:
					data[col] = inco_found
			elif col == "Factor Moneda":
				v = _next_line_after(text, r"\bFACTOR\s*MON\.?\s*FACT\b")
				if v:
					data[col] = normalize(v)
			elif col == "Moneda":
				v = _next_line_after(text, r"\bMONEDA\s*FACT\b")
				if v:
					# tomar token de 3 letras si existe
					m3 = re.search(r"\b[A-Z]{3}\b", v, flags=re.IGNORECASE)
					data[col] = normalize(m3.group(0) if m3 else v)

	# Número de Factura y su Fecha (FECHA al lado de NUM.FACTURA)
	# Buscamos el bloque NUM.FACTURA ... FECHA ...
	block = re.search(r"NUM\.\s*FACTURA[\s\S]{0,60}?FECHA[\s\S]{0,40}", text, flags=re.IGNORECASE)
	if block:
		blk = text[block.start():block.end()]
		# valor debajo de NUM.FACTURA
		lines = blk.splitlines()
		# heurística: siguiente línea no vacía tras NUM.FACTURA → factura, tras FECHA → fecha
		factura_val, fecha_fact_val = None, None
		try:
			idx_fact = next(i for i,l in enumerate(lines) if re.search(r"NUM\.\s*FACTURA", l, re.I))
			for ln in lines[idx_fact+1:idx_fact+5]:
				ln = normalize(ln)
				if ln:
					factura_val = ln
					break
		except StopIteration:
			pass
		try:
			idx_fecha = next(i for i,l in enumerate(lines) if re.search(r"\bFECHA\b", l, re.I))
			for ln in lines[idx_fecha+1:idx_fecha+5]:
				ln = normalize(ln)
				if ln:
					fecha_fact_val = ln
					break
		except StopIteration:
			pass
		if factura_val:
			data["Factura"] = factura_val
		if fecha_fact_val:
			data["Fecha Factura"] = fecha_fact_val

	# Número de Parte: N.P. (valor después)
	m = re.search(r"\bN\.\s*P\.[\s:]*([\w\-\./]+)", text, flags=re.IGNORECASE)
	if m:
		data["Número de Parte"] = normalize(m.group(1))

	# Precio Unitario del pedimento ("PRECIO UNIT.")
	m = re.search(r"PRECIO\s*UNIT\.?[\s\n]*([\-\d\.,]+)", text, flags=re.IGNORECASE)
	if m:
		data["Precio Unitario"] = normalize(m.group(1))
	else:
		v = _next_line_after(text, r"\bPRECIO\s*UNIT\.?\b")
		if v:
			mnum = re.search(r"[\-\d\.,]+", v)
			if mnum:
				data["Precio Unitario"] = normalize(mnum.group(0))

	# Cantidad: intentamos capturar un número grande cerca de PARTIDAS o Quantity
	m = re.search(r"\b(CANTIDAD|QTY|CANT)\b[\s\n]*([\-\d\.,]+)", text, flags=re.IGNORECASE)
	if m:
		data["Cantidad"] = normalize(m.group(2))

	return data

# ==== Reglas, comparación y salida ====

NEEDED_COLS = [
	"Pedimento","Fecha","Tipo de Cambio","Valor Comercial MN Pedimento","Valor Aduana MN Pedimento",
	"Factura","Fecha Factura","Factor Moneda","Número de Parte","Unidad","Precio Unitario","Cantidad",
	"Incoterms","Cove","Secuencia","Moneda","Valor Moneda Facturación","Valor Dólares",
	"PRECIO UNITAR+BG3+BU3+BG3+BU3","FACT.INC","VALOR DLS 20 CAMPOS"
]

SHARED_FIELDS = ["Número de Parte","Cantidad","Factura"]


def ensure_columns_and_rules(row: pd.Series) -> pd.Series:
	# Deduplicar índice si viene con encabezados repetidos
	try:
		if hasattr(row.index, "duplicated") and row.index.duplicated().any():
			row = row[~row.index.duplicated(keep='first')]
	except Exception:
		pass
	# asegura columnas y aplica regla de PRECIO UNITARIO SIN EB
	for c in NEEDED_COLS:
		if c not in row.index:
			row.loc[c] = np.nan
	# Regla: si Valor Comercial MN = 0 → PRECIO UNITAR+BG3+BU3+BG3+BU3 = 0.5; si no, en blanco
	try:
		vc = float(str(row.get("Valor Comercial MN Pedimento", "0")).replace(",", ""))
	except ValueError:
		vc = 0.0
	# Usa row.get para leer un valor existente de la Serie
	existing_pu = row.get("PRECIO UNITAR+BG3+BU3+BG3+BU3", np.nan)
	row.loc["PRECIO UNITAR+BG3+BU3+BG3+BU3"] = 0.5 if vc == 0 else existing_pu
	return row


def compare_record(excel_row: pd.Series, ped_data: dict, inv_data: dict):
	# Construcción de checks ✓/✗ (si contiene)
	checks = {}
	discrepancies = {}

	# Factura (campos mínimos)
	for col in ["Factura","Fecha Factura","Número de Parte","Precio Unitario","Cantidad"]:
		if col in inv_data and col in excel_row.index:
			excel_val = str(excel_row[col]) if pd.notna(excel_row[col]) else ""
			pdf_val = str(inv_data[col])
			is_ok = contains_ok(excel_row[col], inv_data[col])
			checks[f"Factura::{col} OK"] = is_ok
			# Agregar columnas de discrepancia
			if not is_ok:
				discrepancies[f"Excel_{col}"] = excel_val
				discrepancies[f"PDF_{col}"] = pdf_val

	# Pedimento (lista ampliada)
	for col in [
		"Pedimento","Fecha","Tipo de Cambio","Valor Comercial MN Pedimento","Valor Aduana MN Pedimento",
		"Factura","Fecha Factura","Factor Moneda","Número de Parte","Precio Unitario","Cantidad",
		"Incoterms","Cove","Secuencia","Moneda","Valor Moneda Facturación","Valor Dólares"
	]:
		if col in ped_data and col in excel_row.index:
			excel_val = str(excel_row[col]) if pd.notna(excel_row[col]) else ""
			pdf_val = str(ped_data[col])
			is_ok = contains_ok(excel_row[col], ped_data[col])
			checks[f"Pedimento::{col} OK"] = is_ok
			# Agregar columnas de discrepancia
			if not is_ok:
				discrepancies[f"Excel_{col}"] = excel_val
				discrepancies[f"PDF_{col}"] = pdf_val

	# Estatus
	status = "AUDITADO" if checks and all(checks.values()) else "PROCESADO"

	# Armar salida
	out = excel_row.copy()
	out.loc["STATUS"] = status
	for k,v in checks.items():
		out.loc[k] = "✓" if v else "✗"
	for k,v in discrepancies.items():
		out.loc[k] = v
	
	# Agregar posición original en Excel (número de fila)
	if hasattr(excel_row, 'name') and excel_row.name is not None:
		out.loc["FILA_EXCEL"] = excel_row.name + 1  # +1 porque Excel empieza en 1

	return out, checks


def write_report(df: pd.DataFrame, filename: str) -> str:
	out_path = Path(filename)
	with pd.ExcelWriter(out_path, engine="xlsxwriter") as writer:
		df.to_excel(writer, index=False, sheet_name="Resultado")
		workbook  = writer.book
		ws = writer.sheets["Resultado"]

		# Formatos
		fmt_ok = workbook.add_format({"bg_color": "#C6EFCE", "font_color": "#006100"})  # verde
		fmt_warn = workbook.add_format({"bg_color": "#FFEB9C"})  # amarillo
		fmt_status_ok = workbook.add_format({"bg_color": "#C6EFCE"})
		fmt_status_proc = workbook.add_format({"bg_color": "#FFEB9C"})

		# Dimensiones
		nrows = len(df)
		headers = list(df.columns)

		# 1) Ocultar columnas de chequeo (..::.. OK)
		for cidx, cname in enumerate(headers):
			if cname.endswith(" OK"):
				ws.set_column(cidx, cidx, 2, None, {"hidden": True})

		# 2) Resaltar columnas base según sus checks: verde si ✓, amarillo si existe check y no ✓
		for cidx, cname in enumerate(headers):
			chk_fact = f"Factura::{cname} OK"
			chk_ped  = f"Pedimento::{cname} OK"
			has_fact = chk_fact in df.columns
			has_ped  = chk_ped  in df.columns
			if not (has_fact or has_ped):
				continue
			# Construir fórmulas con INDIRECT(ADDRESS(ROW(),col)) para referenciar la celda del check
			conds_ok = []
			conds_bad = []
			if has_fact:
				fact_col_idx = headers.index(chk_fact) + 1  # 1-based para ADDRESS
				conds_ok.append(f'INDIRECT(ADDRESS(ROW(),{fact_col_idx}))="✓"')
				conds_bad.append(f'INDIRECT(ADDRESS(ROW(),{fact_col_idx}))<>"✓"')
			if has_ped:
				ped_col_idx = headers.index(chk_ped) + 1
				conds_ok.append(f'INDIRECT(ADDRESS(ROW(),{ped_col_idx}))="✓"')
				conds_bad.append(f'INDIRECT(ADDRESS(ROW(),{ped_col_idx}))<>"✓"')
			# Verde si alguno es ✓
			formula_ok = "OR(" + ",".join(conds_ok) + ")"
			ws.conditional_format(1, cidx, nrows, cidx, {"type": "formula", "criteria": f'={formula_ok}', "format": fmt_ok})
			# Amarillo si existen checks y ninguno es ✓
			formula_bad = "AND(" + ",".join(conds_bad) + ")" if len(conds_bad) > 1 else conds_bad[0]
			ws.conditional_format(1, cidx, nrows, cidx, {"type": "formula", "criteria": f'={formula_bad}', "format": fmt_warn})

		# 3) Resaltar STATUS
		if "STATUS" in df.columns:
			st_col = headers.index("STATUS")
			ws.conditional_format(1, st_col, nrows, st_col, {"type": "cell", "criteria": "equal to", "value": '"AUDITADO"', "format": fmt_status_ok})
			ws.conditional_format(1, st_col, nrows, st_col, {"type": "cell", "criteria": "equal to", "value": '"PROCESADO"', "format": fmt_status_proc})

	return str(out_path)


