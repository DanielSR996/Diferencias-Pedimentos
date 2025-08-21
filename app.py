import streamlit as st
import pandas as pd
import numpy as np
import re
import os
from pathlib import Path
from datetime import datetime

from compare import (
	load_master_excel,
	load_catalogs,
	walk_month_folders,
	classify_pdf_kind,
	extract_invoice_fields,
	extract_pedimento_fields,
	compare_record,
	ensure_columns_and_rules,
	write_report
)

st.set_page_config(page_title="Comparador Pedimentos/Facturas", layout="wide")
st.title("Comparador de Pedimentos y Facturas")

with st.sidebar:
	st.header("Configuración")
	root_dir = st.text_input(
		"Ruta de la carpeta raíz (contiene carpetas por mes)",
		value=""
	)
	master_file = st.file_uploader("Excel maestro", type=["xlsx", "xls"])  # o ruta local
	sheet_name = st.text_input("Hoja del Excel maestro", value="Ejemplo")
	catalogs_sheet = st.text_input("Hoja catálogos (para Unidad/Incoterm)", value="Catálogos")
	debug_logs = st.checkbox("Mostrar logs de proceso", value=True)
	run_btn = st.button("Ejecutar comparación")

if run_btn:
	if not master_file:
		st.error("Sube el Excel maestro.")
		st.stop()

	try:
		df = load_master_excel(master_file, sheet_name)
		catalogs = load_catalogs(master_file, catalogs_sheet)
		if catalogs["Incoterms"]:
			st.info(f"Catálogo cargado: {len(catalogs['Incoterms'])} Incoterms")
	except Exception as e:
		st.exception(e)
		st.stop()

	st.success(f"Excel cargado: {df.shape[0]} filas, {df.shape[1]} columnas")

	# Recorrer estructura de carpetas (mes -> pedimento)
	rows = []
	if root_dir:
		root = Path(root_dir)
		if not root.exists():
			st.error("La ruta indicada no existe.")
			st.stop()
		ped_dirs = list(walk_month_folders(root))
		if not ped_dirs:
			st.warning("No se encontraron PDFs dentro de la ruta indicada (búsqueda recursiva).")
		else:
			st.info(f"Se detectaron {len(ped_dirs)} carpetas con PDFs. Iniciando...")
			progress = st.progress(0)
			status = st.empty()
			for idx, ped_path in enumerate(ped_dirs, start=1):
				status.text(f"Procesando carpeta: {ped_path}")
				pdfs = list(ped_path.glob("*.pdf"))
				if not pdfs:
					if debug_logs:
						st.info(f"Sin PDFs en: {ped_path}")
					progress.progress(int(idx * 100 / len(ped_dirs)))
					continue
				# Clasificar y extraer
				ped_pdf = None
				inv_pdf = None
				for p in pdfs:
					kind = classify_pdf_kind(p.name)
					if debug_logs:
						st.info(f"Archivo: {p.name} → Clasificado como: {kind}")
					if kind == "pedimento" and ped_pdf is None:
						ped_pdf = p
					elif kind == "factura" and inv_pdf is None:
						inv_pdf = p
				
				# Si solo hay un archivo, determinar qué tipo es y procesar solo ese
				if len(pdfs) == 1:
					single_pdf = pdfs[0]
					kind = classify_pdf_kind(single_pdf.name)
					if kind == "factura":
						inv_pdf = single_pdf
						ped_pdf = None
					elif kind == "pedimento":
						ped_pdf = single_pdf
						inv_pdf = None
				
				# Fallback solo si hay múltiples archivos sin clasificar
				if len(pdfs) >= 2 and not ped_pdf and not inv_pdf:
					ped_pdf = pdfs[0]
					inv_pdf = pdfs[1]
				
				if not ped_pdf and not inv_pdf:
					if debug_logs:
						st.warning(f"No se pudo identificar pedimento/factura en: {ped_path}")
					progress.progress(int(idx * 100 / len(ped_dirs)))
					continue

				try:
					ped_data = extract_pedimento_fields(ped_pdf, catalogs) if ped_pdf else {}
				except Exception as e:
					ped_data = {}
					if debug_logs:
						st.warning(f"Error extrayendo pedimento en {ped_pdf}: {e}")
				try:
					inv_data = extract_invoice_fields(inv_pdf) if inv_pdf else {}
				except Exception as e:
					inv_data = {}
					if debug_logs:
						st.warning(f"Error extrayendo factura en {inv_pdf}: {e}")

				# Buscar fila candidata en Excel por pedimento/factura
				candidate = pd.DataFrame()
				if ped_data.get("Pedimento"):
					candidate = df[df["Pedimento"].astype(str).str.contains(ped_data["Pedimento"], na=False)]
				if candidate.empty and inv_data.get("Factura"):
					candidate = df[df["Factura"].astype(str).str.contains(str(inv_data["Factura"]), na=False)]

				if candidate.empty:
					# Fila "huérfana": no encontrada en Excel
					base = ensure_columns_and_rules(pd.Series(dtype="object"))
					base.loc["STATUS"] = "PROCESADO"  # no se puede auditar sin fila
					base.loc["__PATH_PEDIMENTO"] = str(ped_pdf) if ped_pdf else ""
					base.loc["__PATH_FACTURA"] = str(inv_pdf) if inv_pdf else ""
					base.loc["__INFO"] = "Sin coincidencia en Excel"
					rows.append(base)
					progress.progress(int(idx * 100 / len(ped_dirs)))
					continue

				# Usar primera coincidencia (o podrías iterar todas)
				r = candidate.iloc[0].copy()
				r = ensure_columns_and_rules(r)

				# Comparar
				out_row, details = compare_record(r, ped_data, inv_data)
				out_row["__PATH_PEDIMENTO"] = str(ped_pdf) if ped_pdf else ""
				out_row["__PATH_FACTURA"] = str(inv_pdf) if inv_pdf else ""
				rows.append(out_row)
				progress.progress(int(idx * 100 / len(ped_dirs)))

	# Modo alterno: permitir subir PDFs sueltos (sin carpetas)
	st.subheader("Subir PDFs sueltos (opcional)")
	pdfs = st.file_uploader("Arrastra pedimento/factura (varios)", type=["pdf"], accept_multiple_files=True)
	if pdfs:
		# agrupar por nombre similar (heurística simple)
		buckets = {}
		for up in pdfs:
			kind = classify_pdf_kind(up.name)
			key = re.sub(r"[^A-Za-z0-9]", "", up.name)[:16]
			buckets.setdefault(key, {})[kind or "unknown"] = up
		for key, pair in buckets.items():
			with st.spinner(f"Procesando grupo {key}..."):
				ped_pdf = pair.get("pedimento") or pair.get("unknown")
				inv_pdf = pair.get("factura")
				try:
					ped_data = extract_pedimento_fields(ped_pdf, catalogs) if ped_pdf else {}
				except Exception as e:
					ped_data = {}
					if debug_logs:
						st.warning(f"Error extrayendo pedimento {getattr(ped_pdf,'name','')}: {e}")
				try:
					inv_data = extract_invoice_fields(inv_pdf) if inv_pdf else {}
				except Exception as e:
					inv_data = {}
					if debug_logs:
						st.warning(f"Error extrayendo factura {getattr(inv_pdf,'name','')}: {e}")
			candidate = pd.DataFrame()
			if ped_data.get("Pedimento"):
				candidate = df[df["Pedimento"].astype(str).str.contains(ped_data["Pedimento"], na=False)]
			if candidate.empty and inv_data.get("Factura"):
				candidate = df[df["Factura"].astype(str).str.contains(str(inv_data["Factura"]), na=False)]

			if candidate.empty:
				base = ensure_columns_and_rules(pd.Series(dtype="object"))
				base.loc["STATUS"] = "PROCESADO"
				base.loc["__PATH_PEDIMENTO"] = getattr(ped_pdf, 'name', '')
				base.loc["__PATH_FACTURA"] = getattr(inv_pdf, 'name', '')
				base.loc["__INFO"] = "Sin coincidencia en Excel"
				rows.append(base)
				continue

			r = candidate.iloc[0].copy()
			r = ensure_columns_and_rules(r)
			out_row, details = compare_record(r, ped_data, inv_data)
			out_row["__PATH_PEDIMENTO"] = getattr(ped_pdf, 'name', '')
			out_row["__PATH_FACTURA"] = getattr(inv_pdf, 'name', '')
			rows.append(out_row)

	if not rows:
		st.warning("No se generaron filas (verifica carpetas o sube PDFs)")
		st.stop()

	report = pd.DataFrame(rows)
	# Limitar columnas visibles a las requeridas
	required_cols = [
		"Pedimento","Fecha","Tipo de Cambio","Valor Comercial MN Pedimento","Valor Aduana MN Pedimento",
		"Factura","Fecha Factura","Factor Moneda","Número de Parte","Unidad","Precio Unitario","Cantidad",
		"Incoterms","Cove","Secuencia","Moneda","Valor Moneda Facturación","Valor Dólares",
		"PRECIO UNITAR+BG3+BU3+BG3+BU3","FACT.INC","VALOR DLS 20 CAMPOS","STATUS","FILA_EXCEL",
		"__PATH_PEDIMENTO","__PATH_FACTURA","__INFO","__DEBUG_TEXT__","__DEBUG_INCOTERM__"
	]
	visible_cols = [c for c in required_cols if c in report.columns]
	if visible_cols:
		report = report[visible_cols]
	st.dataframe(report, use_container_width=True)
	try:
		aud = int((report["STATUS"] == "AUDITADO").sum())
	except Exception:
		aud = 0
	st.caption(f"Filas: {len(report)} · Auditadas: {aud} · Procesadas: {len(report) - aud}")

	out_path = write_report(report, "Reporte_Comparacion.xlsx")
	st.success("Reporte generado")
	st.download_button("Descargar Reporte", data=open(out_path, "rb").read(), file_name="Reporte_Comparacion.xlsx")


