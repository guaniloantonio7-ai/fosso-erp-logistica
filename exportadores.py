from io import BytesIO
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image as RLImage
from PIL import Image, ImageDraw, ImageFont

EXCEL_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _fmt_moneda_excel(val) -> str:
    n = float(val or 0)
    s = f"{n:,.2f}".replace(",", "X").replace(".", ",").replace("X", " ")
    return f"S/ {s}"


def _fmt_cant_excel(val) -> float:
    try:
        return round(float(str(val).replace(",", ".")), 2)
    except Exception:
        return 0.0


def presupuesto_a_excel_formato_fosso(
    df_presupuesto: pd.DataFrame,
    rubro_titulo: str = "PRESUPUESTO",
    proveedor_titulo: str = "PROVEEDOR",
    sheet_name: str = "Presupuesto_FOSSO",
) -> bytes:
    """
    Estructura superior:
      - Fila 1: RUBRO (combinada A1:F1)
      - Fila 2: PROVEEDOR (combinada A2:F2)
      - Fila 3: Cabeceras de tabla -> INSUMO | UND | CANT | PRECIO | TOTAL | OBSERVACION
    """
    wb = Workbook()
    ws = wb.active
    ws.title = (sheet_name or "Presupuesto_FOSSO")[:31]
    ws.views.sheetView[0].showGridLines = True

    fill_rubro = PatternFill("solid", fgColor="1B6B3A")
    fill_prov = PatternFill("solid", fgColor="F4B8B8")
    fill_header = PatternFill("solid", fgColor="F7C6C7")
    fill_total_celda = PatternFill("solid", fgColor="00B0F0")
    fill_total_fila = PatternFill("solid", fgColor="00B0F0")

    font_rubro = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    font_prov = Font(name="Calibri", size=11, bold=True, color="000000")
    font_header = Font(name="Calibri", size=11, bold=True, color="000000")
    font_body = Font(name="Calibri", size=11, bold=False, color="000000")
    font_total = Font(name="Calibri", size=11, bold=True, color="000000")

    thin = Side(style="thin", color="808080")
    borde_celda = Border(left=thin, right=thin, top=thin, bottom=thin)

    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    align_right = Alignment(horizontal="right", vertical="center", wrap_text=True)

    # Fila 1: RUBRO en la parte superior
    ws.merge_cells("A1:F1")
    ws["A1"] = str(rubro_titulo or "PRESUPUESTO").strip().upper()
    ws["A1"].font = font_rubro
    ws["A1"].fill = fill_rubro
    ws["A1"].alignment = align_center
    ws.row_dimensions[1].height = 24
    for col_idx in range(1, 7):
        ws.cell(row=1, column=col_idx).border = borde_celda

    # Fila 2: PROVEEDOR justo debajo del rubro (encima de la tabla)
    prov_limpio = str(proveedor_titulo or "").strip().upper()
    if not prov_limpio or prov_limpio == "TODOS":
        if df_presupuesto is not None and not df_presupuesto.empty and "proveedor" in df_presupuesto.columns:
            provs_unicos = [str(x).strip().upper() for x in df_presupuesto["proveedor"].dropna().unique() if str(x).strip()]
            prov_limpio = provs_unicos[0] if len(provs_unicos) == 1 else ("VARIOS PROVEEDORES" if provs_unicos else "PROVEEDOR")
        else:
            prov_limpio = "PROVEEDOR"

    ws.merge_cells("A2:F2")
    ws["A2"] = f"PROVEEDOR: {prov_limpio}"
    ws["A2"].font = font_prov
    ws["A2"].fill = fill_prov
    ws["A2"].alignment = align_center
    ws.row_dimensions[2].height = 22
    for col_idx in range(1, 7):
        ws.cell(row=2, column=col_idx).border = borde_celda

    # Fila 3: Encabezados de detalle (sin PROVEEDOR a la izquierda)
    headers = ["INSUMO", "UND", "CANT", "PRECIO", "TOTAL", "OBSERVACION"]
    ws.row_dimensions[3].height = 22
    for col_idx, h in enumerate(headers, start=1):
        celda = ws.cell(row=3, column=col_idx, value=h)
        celda.font = font_header
        celda.fill = fill_header
        celda.alignment = align_center
        celda.border = borde_celda

    fila_actual = 4
    suma_total = 0.0

    if df_presupuesto is not None and not df_presupuesto.empty:
        for _, r in df_presupuesto.iterrows():
            insumo = str(r.get("insumo") or "").strip()
            unidad = str(r.get("unidad") or "").strip()
            cant = _fmt_cant_excel(r.get("cantidad") or 0)
            precio = float(r.get("precio") or 0)
            descuento = float(r.get("descuento") or 0)

            if "total" in r and pd.notna(r.get("total")):
                total_item = float(r.get("total") or 0)
            else:
                total_item = round((cant * precio) - descuento, 2)

            suma_total += total_item

            estado = str(r.get("estado_pago") or "").strip()
            factura = str(r.get("numero_factura") or "").strip()
            partes_obs = []
            if descuento > 0:
                partes_obs.append(f"Desc: {_fmt_moneda_excel(descuento)}")
            if estado:
                partes_obs.append(estado)
            if factura:
                partes_obs.append(f"Fact: {factura}")
            obs_texto = " | ".join(partes_obs)

            valores_fila = [
                insumo,
                unidad,
                cant,
                _fmt_moneda_excel(precio),
                _fmt_moneda_excel(total_item),
                obs_texto,
            ]

            ws.row_dimensions[fila_actual].height = 20
            for col_idx, val in enumerate(valores_fila, start=1):
                c = ws.cell(row=fila_actual, column=col_idx, value=val)
                c.font = font_body
                c.border = borde_celda
                if col_idx == 1:
                    c.alignment = align_left
                elif col_idx in (2, 3):
                    c.alignment = align_center
                elif col_idx in (4, 5):
                    c.alignment = align_right
                    if col_idx == 5:
                        c.fill = fill_total_celda
                else:
                    c.alignment = align_left

            fila_actual += 1

    # Fila final de TOTAL
    ws.row_dimensions[fila_actual].height = 22
    for col_idx in range(1, 7):
        c = ws.cell(row=fila_actual, column=col_idx)
        c.font = font_total
        c.border = borde_celda
        if col_idx == 5:
            c.value = _fmt_moneda_excel(round(suma_total, 2))
            c.fill = fill_total_fila
            c.alignment = align_right
        else:
            c.alignment = align_center

    anchos = {
        1: 38,
        2: 12,
        3: 10,
        4: 15,
        5: 16,
        6: 28,
    }
    for col_idx, ancho in anchos.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = ancho

    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio.getvalue()


def df_a_excel_bytes(df: pd.DataFrame, sheet_name: str = "Datos") -> bytes:
    bio = BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=(sheet_name or "Datos")[:31])
    bio.seek(0)
    return bio.getvalue()


def tabla_a_pdf_bytes(
    titulo: str,
    subtitulo: str,
    df: pd.DataFrame,
    apaisado: bool = False,
    logo_path: str | None = None,
) -> bytes:
    bio = BytesIO()
    pagesize = landscape(A4) if apaisado else A4
    doc = SimpleDocTemplate(bio, pagesize=pagesize, leftMargin=24, rightMargin=24, topMargin=24, bottomMargin=24)
    styles = getSampleStyleSheet()
    elementos = []

    if logo_path:
        try:
            img = RLImage(logo_path, width=110, height=40)
            img.hAlign = "LEFT"
            elementos.append(img)
            elementos.append(Spacer(1, 6))
        except Exception:
            pass

    elementos.append(Paragraph(f"<b>{titulo}</b>", styles["Title"]))
    if subtitulo:
        elementos.append(Paragraph(subtitulo, styles["Normal"]))
    elementos.append(Spacer(1, 10))

    if df is not None and not df.empty:
        data = [list(df.columns)] + df.astype(str).values.tolist()
        tabla = Table(data, repeatRows=1)
        tabla.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B6B3A")),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (-1, -1), 8),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F4F7F5")]),
                ]
            )
        )
        elementos.append(tabla)

    doc.build(elementos)
    bio.seek(0)
    return bio.getvalue()


def orden_a_imagen_bytes(titulo: str, subtitulo: str, df: pd.DataFrame) -> bytes:
    filas = [list(df.columns)] + df.astype(str).values.tolist() if df is not None and not df.empty else [["Sin datos"]]
    ancho = 1100
    alto = 140 + len(filas) * 36
    img = Image.new("RGB", (ancho, alto), "white")
    draw = ImageDraw.Draw(img)
    font = ImageFont.load_default()

    draw.rectangle([0, 0, ancho, 55], fill=(27, 107, 58))
    draw.text((20, 12), titulo, fill="white", font=font)
    draw.text((20, 32), subtitulo, fill=(255, 220, 185), font=font)

    y = 75
    for idx_f, fila in enumerate(filas):
        x = 20
        es_cab = idx_f == 0
        if es_cab:
            draw.rectangle([15, y - 4, ancho - 15, y + 24], fill=(247, 198, 199))
        for col in fila:
            draw.text((x, y), str(col)[:45], fill="black", font=font)
            x += 180
        y += 32

    bio = BytesIO()
    img.save(bio, format="PNG")
    bio.seek(0)
    return bio.getvalue()
