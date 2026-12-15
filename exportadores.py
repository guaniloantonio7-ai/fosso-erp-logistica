from io import BytesIO
import os
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
from PIL import Image, ImageDraw
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Image as RLImage, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

EXCEL_MIME = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)


def _fmt_num_coma(valor) -> str:
  num = float(valor or 0)
  if num.is_integer():
    return str(int(num))
  return f"{num:.2f}".rstrip("0").rstrip(".").replace(".", ",")


def _fmt_moneda_coma(valor) -> str:
  num = float(valor or 0)
  partes = f"{num:,.2f}".replace(",", "X").replace(".", ",").replace("X", " ")
  return f"S/ {partes}"


def df_a_excel_bytes(df: pd.DataFrame, sheet_name: str = "Datos") -> bytes:
  output = BytesIO()
  with pd.ExcelWriter(output, engine="openpyxl") as writer:
    df.to_excel(writer, index=False, sheet_name=sheet_name[:31])
  output.seek(0)
  return output.getvalue()


def presupuesto_a_excel_formato_fosso(
    df_presupuesto: pd.DataFrame,
    rubro_titulo: str = "ABARROTES",
    columna_proveedor: str = "PROVEEDOR",
    sheet_name: str = "Presupuesto",
) -> bytes:
  """Genera un archivo .xlsx real con formato FOSSO (encabezado de rubro, columnas, S/ y total)."""
  wb = openpyxl.Workbook()
  ws = wb.active
  ws.title = str(sheet_name)[:31] or "Presupuesto"

  fill_rosado = PatternFill(
      start_color="F4B0B0", end_color="F4B0B0", fill_type="solid"
  )
  fill_celeste = PatternFill(
      start_color="00B0F0", end_color="00B0F0", fill_type="solid"
  )
  thin = Side(style="thin", color="808080")
  borde = Border(left=thin, right=thin, top=thin, bottom=thin)

  font_titulo = Font(name="Calibri", size=11, bold=True, color="000000")
  font_cabecera = Font(name="Calibri", size=10, bold=True, color="000000")
  font_celda = Font(name="Calibri", size=10, bold=False, color="000000")
  font_total = Font(name="Calibri", size=10, bold=True, color="000000")

  ws.merge_cells("A1:F1")
  ws["A1"] = str(rubro_titulo or "PRESUPUESTO").upper()
  ws["A1"].font = font_titulo
  ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
  for col_idx in range(1, 7):
    cel = ws.cell(row=1, column=col_idx)
    cel.fill = fill_rosado
    cel.border = borde

  headers = [
      str(columna_proveedor or "PROVEEDOR").upper(),
      "UND",
      "CANT",
      "PRECIO",
      "TOTAL",
      "OBSERVACION",
  ]
  for col_idx, h in enumerate(headers, start=1):
    cell = ws.cell(row=2, column=col_idx, value=h)
    cell.font = font_cabecera
    cell.fill = fill_rosado
    cell.border = borde
    cell.alignment = Alignment(horizontal="center", vertical="center")

  suma_total = 0.0
  fila_actual = 3
  if df_presupuesto is not None and not df_presupuesto.empty:
    for _, r in df_presupuesto.iterrows():
      insumo = str(r.get("insumo") or "")
      unidad = str(r.get("unidad") or "")
      cant = float(r.get("cantidad") or 0)
      precio = float(r.get("precio") or 0)
      descuento = float(r.get("descuento") or 0)
      total_fila = (
          float(r["total"])
          if "total" in r and pd.notna(r["total"])
          else round((cant * precio) - descuento, 2)
      )
      suma_total += total_fila

      obs_partes = []
      if r.get("numero_factura"):
        obs_partes.append(str(r.get("numero_factura")))
      if descuento > 0:
        obs_partes.append(f"Desc: S/ {_fmt_num_coma(descuento)}")
      if r.get("estado_pago"):
        obs_partes.append(str(r.get("estado_pago")))
      observacion = " | ".join(obs_partes)

      valores = [
          insumo,
          unidad,
          _fmt_num_coma(cant),
          _fmt_moneda_coma(precio),
          _fmt_moneda_coma(total_fila),
          observacion,
      ]
      for col_idx, val in enumerate(valores, start=1):
        c = ws.cell(row=fila_actual, column=col_idx, value=val)
        c.font = font_celda
        c.border = borde
        if col_idx == 5:
          c.fill = fill_celeste
          c.alignment = Alignment(horizontal="right", vertical="center")
        elif col_idx in (2, 3):
          c.alignment = Alignment(horizontal="center", vertical="center")
        elif col_idx == 4:
          c.alignment = Alignment(horizontal="right", vertical="center")
        else:
          c.alignment = Alignment(horizontal="left", vertical="center")
      fila_actual += 1

  celda_total = ws.cell(
      row=fila_actual, column=5, value=_fmt_moneda_coma(suma_total)
  )
  celda_total.font = font_total
  celda_total.fill = fill_celeste
  celda_total.border = borde
  celda_total.alignment = Alignment(horizontal="right", vertical="center")

  anchos = {
      "A": 34,
      "B": 12,
      "C": 10,
      "D": 14,
      "E": 16,
      "F": 26,
  }
  for col_letra, ancho in anchos.items():
    ws.column_dimensions[col_letra].width = ancho

  output = BytesIO()
  wb.save(output)
  output.seek(0)
  return output.getvalue()


def tabla_a_pdf_bytes(
    titulo: str,
    subtitulo: str,
    df: pd.DataFrame,
    apaisado: bool = False,
    logo_path: str = "logo_fosso.png",
) -> bytes:
  output = BytesIO()
  pagesize = landscape(A4) if apaisado else A4
  doc = SimpleDocTemplate(
      output,
      pagesize=pagesize,
      rightMargin=24,
      leftMargin=24,
      topMargin=24,
      bottomMargin=24,
  )
  styles = getSampleStyleSheet()
  elementos = []

  if logo_path and os.path.exists(logo_path):
    img = RLImage(logo_path, width=110, height=45)
    img.hAlign = "LEFT"
    elementos.append(img)
    elementos.append(Spacer(1, 6))

  elementos.append(Paragraph(f"<b>{titulo}</b>", styles["Title"]))
  elementos.append(Paragraph(subtitulo, styles["Normal"]))
  elementos.append(Spacer(1, 12))

  data = [list(df.columns)] + df.astype(str).values.tolist()
  tabla = Table(data, repeatRows=1)
  tabla.setStyle(
      TableStyle([
          ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B6B3A")),
          ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
          ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
          ("FONTSIZE", (0, 0), (-1, -1), 8),
          ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
          (
              "ROWBACKGROUNDS",
              (0, 1),
              (-1, -1),
              [colors.white, colors.HexColor("#F4F7F5")],
          ),
          ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
      ])
  )
  elementos.append(tabla)
  doc.build(elementos)
  return output.getvalue()


def orden_a_imagen_bytes(
    titulo: str, subtitulo: str, df: pd.DataFrame
) -> bytes:
  filas = [list(df.columns)] + df.astype(str).values.tolist()
  alto = 120 + len(filas) * 34
  ancho = 900
  img = Image.new("RGB", (ancho, alto), color=(255, 255, 255))
  draw = ImageDraw.Draw(img)

  draw.text((25, 20), titulo, fill=(27, 107, 58))
  draw.text((25, 48), subtitulo, fill=(80, 80, 80))

  y = 85
  for idx, fila in enumerate(filas):
    es_cabecera = idx == 0
    bg = (27, 107, 58) if es_cabecera else (245, 248, 246)
    fg = (255, 255, 255) if es_cabecera else (20, 20, 20)
    draw.rectangle(
        [25, y, ancho - 25, y + 30], fill=bg, outline=(200, 200, 200)
    )
    x = 35
    ancho_col = (ancho - 70) // max(len(fila), 1)
    for celda in fila:
      draw.text((x, y + 8), str(celda)[:32], fill=fg)
      x += ancho_col
    y += 32

  out = BytesIO()
  img.save(out, format="PNG")
  return out.getvalue()
