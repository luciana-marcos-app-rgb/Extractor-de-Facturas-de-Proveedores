from __future__ import annotations

import io
import re
import tempfile
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Iterable

import fitz  # PyMuPDF
import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image

try:
    import pytesseract
except Exception:  # OCR is optional; PDFs with embedded text do not need it.
    pytesseract = None

TEXT_COLUMNS = {
    "Codigo",
    "Punto de venta",
    "Numero",
    "Comprobante completo",
    "CUIT emisor",
    "CUIT proveedor",
    "CAE",
}

COLUMNS = [
    "Archivo",
    "Tipo comprobante",
    "Codigo",
    "Punto de venta",
    "Numero",
    "Comprobante completo",
    "Fecha de emision",
    "Periodo desde",
    "Periodo hasta",
    "Vencimiento de pago",
    "Emisor",
    "CUIT emisor",
    "Domicilio emisor",
    "Condicion IVA emisor",
    "Proveedor",
    "CUIT proveedor",
    "Domicilio proveedor",
    "Condicion IVA proveedor",
    "Condicion de venta",
    "Concepto",
    "Importe gravado USD",
    "Importe no gravado USD",
    "Importe exento USD",
    "IVA 27 USD",
    "IVA 21 USD",
    "IVA 10.5 USD",
    "IVA 5 USD",
    "IVA 2.5 USD",
    "Otros tributos USD",
    "Moneda",
    "Subtotal USD",
    "Total USD",
    "Tipo de cambio",
    "Total ARS calculado",
    "Total ARS informado",
    "CAE",
    "Vto. CAE",
]


@dataclass
class ExtractionResult:
    row: dict
    text: str


def only_digits(value: str | None) -> str:
    return re.sub(r"\D", "", value or "")


def normalize_lines(text: str) -> list[str]:
    return [line.strip() for line in text.replace("\r", "\n").split("\n") if line.strip()]


def first_match(pattern: str, text: str, flags: int = re.IGNORECASE) -> str:
    match = re.search(pattern, text, flags)
    return match.group(1).strip() if match else ""


def money_to_float(value: str | None) -> float | None:
    if not value:
        return None
    clean = value.strip().replace("$", "").replace("USD", "").replace(" ", "")
    if "," in clean and "." in clean:
        clean = clean.replace(".", "").replace(",", ".")
    elif "," in clean:
        clean = clean.replace(",", ".")
    try:
        return float(clean)
    except ValueError:
        return None


def find_value_after_label(lines: list[str], label: str, max_lookahead: int = 8) -> str:
    label_norm = label.lower()
    for idx, line in enumerate(lines):
        if label_norm in line.lower():
            after = line.split(":", 1)[1].strip() if ":" in line else ""
            if after:
                return after
            for candidate in lines[idx + 1 : idx + 1 + max_lookahead]:
                if not candidate.endswith(":") and candidate.lower() != label_norm:
                    return candidate
    return ""


def collect_dates(text: str) -> list[str]:
    return re.findall(r"\b\d{2}/\d{2}/\d{4}\b", text)


def collect_until_label(lines: list[str], start: int, stop_pattern: str) -> str:
    parts = []
    for line in lines[start:]:
        if re.search(stop_pattern, line, re.IGNORECASE):
            break
        parts.append(line)
    return " ".join(parts).strip()


def extract_concept(lines: list[str]) -> str:
    start = next((i for i, line in enumerate(lines) if re.search(r"Producto\s*/\s*Servicio", line, re.I)), None)
    if start is None:
        return ""

    header_pattern = re.compile(
        r"C[oó]digo|Producto\s*/\s*Servicio|Cantidad|U\.\s*Medida|Precio\s+Unit|Bonif|Subtotal",
        re.I,
    )
    pieces = []
    seen_detail = False
    for line in lines[start + 1 : start + 16]:
        if header_pattern.search(line):
            continue
        if re.match(r"^\d+[,.]\d+$", line) or re.search(r"^unidades$|^Subtotal:$|Importe Otros Tributos|Importe Total|CAE", line, re.I):
            if seen_detail:
                break
            continue
        pieces.append(line)
        seen_detail = True
    return " ".join(pieces).replace(" - ", " - ").strip()


def amount_after_label(text: str, label_pattern: str) -> float | None:
    match = re.search(label_pattern + r"[\s:]*\$?\s*(?:USD)?\s*([\d.,]+)", text, re.IGNORECASE)
    return money_to_float(match.group(1)) if match else None


def iva_amount(text: str, rate_pattern: str) -> float:
    value = amount_after_label(text, rf"IVA\s*{rate_pattern}\s*%?")
    return value if value is not None else 0.0


def extract_text_from_pdf(data: bytes) -> str:
    doc = fitz.open(stream=data, filetype="pdf")
    parts = []
    for page in doc:
        page_text = page.get_text().strip()
        if page_text:
            parts.append(page_text)
    text = "\n".join(parts).strip()
    if text or pytesseract is None:
        return text

    ocr_parts = []
    for page in doc:
        pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
        img = Image.open(io.BytesIO(pix.tobytes("png")))
        ocr_parts.append(pytesseract.image_to_string(img, lang="spa"))
    return "\n".join(ocr_parts).strip()


def extract_text_from_image(data: bytes) -> str:
    if pytesseract is None:
        return ""
    img = Image.open(io.BytesIO(data))
    return pytesseract.image_to_string(img, lang="spa").strip()


def extract_text(uploaded_file) -> str:
    data = uploaded_file.getvalue()
    suffix = Path(uploaded_file.name).suffix.lower()
    if suffix == ".pdf":
        return extract_text_from_pdf(data)
    if suffix in {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp"}:
        return extract_text_from_image(data)
    return ""


def parse_invoice(filename: str, text: str) -> ExtractionResult:
    lines = normalize_lines(text)
    joined = "\n".join(lines)
    dates = collect_dates(joined)

    codigo = first_match(r"C[OÓ]D\.?\s*(\d+)", joined)
    pv = only_digits(find_value_after_label(lines, "Punto de Venta"))
    numero = only_digits(find_value_after_label(lines, "Comp. Nro"))

    # Common AFIP filenames include CUIT_codigo_pv_numero; when present, this is
    # more reliable than PDF text order because AFIP PDFs often extract in columns.
    file_match = re.search(r"(\d{11})_(\d{3})_(\d{5})_(\d{8})", filename)
    if file_match:
        codigo = file_match.group(2)
        pv = file_match.group(3)
        numero = file_match.group(4)

    codigo = codigo.zfill(3) if codigo else ""
    pv = pv.zfill(5) if pv else ""
    numero = numero.zfill(8) if numero else ""

    tipo = ""
    tipo_match = re.search(r"\bFACTURA\b\s*\n?\s*([A-Z])", joined, re.IGNORECASE)
    if tipo_match:
        tipo = f"Factura {tipo_match.group(1).upper()}"
    elif "FACTURA" in joined.upper():
        tipo = "Factura"

    cuit_values = re.findall(r"\b\d{11}\b", joined)
    cuit_emisor = file_match.group(1) if file_match else (cuit_values[0] if cuit_values else "")
    cuit_proveedor = ""
    explicit_cuits = re.findall(r"CUIT:\s*(\d{11})", joined, re.IGNORECASE)
    if explicit_cuits:
        cuit_proveedor = explicit_cuits[-1]
    elif len(cuit_values) > 1:
        cuit_proveedor = cuit_values[-1]

    emisor = ""
    domicilio_emisor = ""
    for i, line in enumerate(lines[:-1]):
        if line.upper() in {"ORIGINAL", "DUPLICADO", "TRIPLICADO"}:
            emisor = lines[i + 1]
            domicilio_emisor = collect_until_label(lines, i + 2, r"Periodo|Período|Fecha de Vto|Condici[oó]n|Apellido|CUIT|Ingresos")
            break
    if cuit_emisor and not emisor:
        for i, line in enumerate(lines):
            if cuit_emisor in line:
                prev = lines[max(0, i - 8) : i]
                candidates = [
                    x
                    for x in prev
                    if len(x) > 5
                    and not re.fullmatch(r"\d{2}/\d{2}/\d{4}|\d+", x)
                    and not re.search(r"fecha|periodo|hasta|cuit|iva|venta|domicilio|factura|cod", x, re.I)
                ]
                if candidates:
                    emisor = candidates[-1]
                    break
    if not emisor and len(lines) > 2:
        emisor = lines[2] if lines[1].upper() in {"ORIGINAL", "DUPLICADO", "TRIPLICADO"} else lines[1]

    proveedor = ""
    domicilio_proveedor = ""
    if cuit_emisor:
        for i, line in enumerate(lines):
            if line == cuit_emisor and i + 1 < len(lines):
                proveedor = lines[i + 1]
                domicilio_proveedor = collect_until_label(lines, i + 2, r"Contado|CUIT:|Punto de Venta|Comp\. Nro|Domicilio Comercial|Raz[oó]n Social|Condici[oó]n")
                break
    if not proveedor and cuit_proveedor:
        for i, line in enumerate(lines):
            if cuit_proveedor in line:
                prev = lines[max(0, i - 8) : i]
                candidates = [x for x in prev if len(x) > 5 and not re.search(r"fecha|periodo|hasta|cuit|iva|venta|domicilio|factura|cod", x, re.I)]
                if candidates:
                    proveedor = candidates[-1]
                    break

    currency = first_match(r"Moneda:\s*([^\n]+)", joined)
    exchange_rate = money_to_float(first_match(r"tipo de cambio\s*consignado de\s*([\d.,]+)", joined))
    cae_candidates = re.findall(r"\b\d{14}\b", joined)
    cae = cae_candidates[-1] if cae_candidates else only_digits(first_match(r"CAE\s*N[°º]?:\s*\n?\s*(\d+)", joined))

    amounts = [money_to_float(x) for x in re.findall(r"\b\d{1,3}(?:\.\d{3})*,\d{2}\b|\b\d+,\d{2}\b", joined)]
    amounts = [x for x in amounts if x is not None]
    usd_amounts = [x for x in amounts if x <= 100000] or amounts
    total = max(usd_amounts) if usd_amounts else None
    ars_amounts = [x for x in amounts if x and x > 100000]
    total_ars = max(ars_amounts) if ars_amounts else (total * exchange_rate if total and exchange_rate else None)
    concepto = extract_concept(lines)
    importe_gravado = amount_after_label(joined, r"Importe\s+Neto\s+Gravado")
    importe_no_gravado = amount_after_label(joined, r"Importe\s+No\s+Gravado")
    importe_exento = amount_after_label(joined, r"Importe\s+Exento")
    otros_tributos = amount_after_label(joined, r"Importe\s+Otros\s+Tributos") or 0.0
    iva_27 = iva_amount(joined, r"27")
    iva_21 = iva_amount(joined, r"21")
    iva_105 = iva_amount(joined, r"10[,.]5")
    iva_5 = iva_amount(joined, r"5")
    iva_25 = iva_amount(joined, r"2[,.]5")

    if tipo.upper() == "FACTURA C" and total is not None:
        importe_gravado = 0.0 if importe_gravado is None else importe_gravado
        importe_no_gravado = total if importe_no_gravado is None else importe_no_gravado
        importe_exento = 0.0 if importe_exento is None else importe_exento
    else:
        importe_gravado = total if importe_gravado is None and total is not None else importe_gravado
        importe_no_gravado = 0.0 if importe_no_gravado is None else importe_no_gravado
        importe_exento = 0.0 if importe_exento is None else importe_exento

    row = {column: "" for column in COLUMNS}
    row.update(
        {
            "Archivo": filename,
            "Tipo comprobante": tipo,
            "Codigo": codigo,
            "Punto de venta": pv,
            "Numero": numero,
            "Comprobante completo": f"{pv}-{numero}" if pv and numero else "",
            "Fecha de emision": dates[2] if len(dates) >= 3 else (dates[0] if dates else ""),
            "Periodo desde": dates[0] if len(dates) >= 1 else "",
            "Periodo hasta": dates[1] if len(dates) >= 2 else "",
            "Vencimiento de pago": dates[3] if len(dates) >= 4 else "",
            "Emisor": emisor,
            "CUIT emisor": cuit_emisor,
            "Domicilio emisor": domicilio_emisor,
            "Condicion IVA emisor": "Responsable Monotributo" if re.search(r"Responsable Monotributo", joined, re.I) else "",
            "Proveedor": proveedor,
            "CUIT proveedor": cuit_proveedor,
            "Domicilio proveedor": domicilio_proveedor,
            "Condicion IVA proveedor": "IVA Responsable Inscripto" if re.search(r"IVA Responsable Inscripto", joined, re.I) else "",
            "Condicion de venta": "Contado" if re.search(r"\bContado\b", joined, re.I) else find_value_after_label(lines, "Condicion de venta"),
            "Concepto": concepto,
            "Importe gravado USD": importe_gravado,
            "Importe no gravado USD": importe_no_gravado,
            "Importe exento USD": importe_exento,
            "IVA 27 USD": iva_27,
            "IVA 21 USD": iva_21,
            "IVA 10.5 USD": iva_105,
            "IVA 5 USD": iva_5,
            "IVA 2.5 USD": iva_25,
            "Otros tributos USD": otros_tributos,
            "Moneda": currency,
            "Subtotal USD": total,
            "Total USD": total,
            "Tipo de cambio": exchange_rate,
            "Total ARS calculado": "",
            "Total ARS informado": total_ars,
            "CAE": cae,
            "Vto. CAE": dates[-1] if dates else "",
        }
    )
    return ExtractionResult(row=row, text=text)


def build_excel(rows: list[dict], texts: list[tuple[str, str]]) -> bytes:
    output = io.BytesIO()
    df = pd.DataFrame(rows, columns=COLUMNS)
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Comprobantes")
        pd.DataFrame(texts, columns=["Archivo", "Texto extraido"]).to_excel(writer, index=False, sheet_name="Texto extraido")

    output.seek(0)
    wb = load_workbook(output)
    header_fill = PatternFill("solid", fgColor="8A0050")
    base_font = Font(name="Arial", size=8)
    white_font = Font(name="Arial", size=8, color="FFFFFF", bold=True)
    thin = Side(style="thin", color="D9E2EC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws = wb["Comprobantes"]
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = white_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    text_col_indexes = {idx + 1 for idx, name in enumerate(COLUMNS) if name in TEXT_COLUMNS}
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            cell.font = base_font
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if cell.column in text_col_indexes:
                cell.value = "" if cell.value is None else str(cell.value)
                cell.data_type = "s"
                cell.number_format = "@"
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    header_indexes = {ws.cell(1, col).value: col for col in range(1, ws.max_column + 1)}
    calculated_col = header_indexes.get("Total ARS calculado")
    total_usd_col = header_indexes.get("Total USD")
    exchange_col = header_indexes.get("Tipo de cambio")
    money_columns = {
        idx
        for name, idx in header_indexes.items()
        if name
        and (
            name.endswith("USD")
            or name in {"Tipo de cambio", "Total ARS calculado", "Total ARS informado"}
        )
    }
    for row_idx in range(2, ws.max_row + 1):
        if calculated_col and total_usd_col and exchange_col:
            ws.cell(row_idx, calculated_col).value = f"={get_column_letter(total_usd_col)}{row_idx}*{get_column_letter(exchange_col)}{row_idx}"
        for col_idx in money_columns:
            if col_idx:
                ws.cell(row_idx, col_idx).number_format = "#,##0.00"
    widths = {
        "A": 34,
        "B": 18,
        "C": 10,
        "D": 16,
        "E": 16,
        "F": 24,
        "G": 16,
        "H": 16,
        "I": 16,
        "J": 18,
        "K": 34,
        "L": 16,
        "M": 42,
        "N": 24,
        "O": 44,
        "P": 16,
        "Q": 52,
        "R": 26,
        "S": 18,
        "T": 38,
        "U": 18,
        "V": 20,
        "W": 18,
        "X": 14,
        "Y": 14,
        "Z": 16,
        "AA": 14,
        "AB": 14,
        "AC": 18,
        "AD": 28,
        "AJ": 20,
        "AK": 14,
    }
    for col in range(1, ws.max_column + 1):
        letter = get_column_letter(col)
        ws.column_dimensions[letter].width = widths.get(letter, 18)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.sheet_view.showGridLines = False

    wt = wb["Texto extraido"]
    for cell in wt[1]:
        cell.fill = header_fill
        cell.font = white_font
        cell.alignment = Alignment(horizontal="center")
        cell.border = border
    for row in wt.iter_rows(min_row=2, max_row=wt.max_row, min_col=1, max_col=2):
        for cell in row:
            cell.font = base_font
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    wt.column_dimensions["A"].width = 34
    wt.column_dimensions["B"].width = 110
    wt.sheet_view.showGridLines = False

    final = io.BytesIO()
    wb.save(final)
    final.seek(0)
    return final.getvalue()


st.set_page_config(page_title="Extractor de facturas", layout="wide")
st.title("Extractor de facturas de proveedores")

uploaded_files = st.file_uploader(
    "Subi uno o varios comprobantes PDF o imagen",
    type=["pdf", "png", "jpg", "jpeg", "tif", "tiff", "bmp", "webp"],
    accept_multiple_files=True,
)

if uploaded_files:
    results = []
    texts = []
    with st.spinner("Extrayendo datos..."):
        for uploaded in uploaded_files:
            text = extract_text(uploaded)
            result = parse_invoice(uploaded.name, text)
            results.append(result.row)
            texts.append((uploaded.name, text))

    df = pd.DataFrame(results, columns=COLUMNS)
    st.dataframe(df, use_container_width=True, hide_index=True)

    xlsx = build_excel(results, texts)
    col_download, col_save = st.columns([1, 1])
    with col_download:
        st.download_button(
            "Descargar Excel",
            data=xlsx,
            file_name="facturas_proveedores_extraidas.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    with col_save:
        if st.button("Guardar Excel en carpeta"):
            output_dir = Path.cwd() / "outputs"
            output_dir.mkdir(parents=True, exist_ok=True)
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_path = output_dir / f"facturas_proveedores_extraidas_{timestamp}.xlsx"
            output_path.write_bytes(xlsx)
            st.success(f"Excel guardado en: {output_path}")
else:
    st.info("Subi comprobantes para generar el Excel consolidado.")

with st.expander("Notas"):
    st.write(
        "Los campos Codigo, Punto de venta, Numero, CUIT y CAE se guardan como texto para preservar ceros iniciales. "
        "Para comprobantes escaneados o imagenes, la PC debe tener Tesseract OCR instalado."
    )
