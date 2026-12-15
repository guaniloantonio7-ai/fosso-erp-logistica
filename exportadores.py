from io import BytesIO
import pandas as pd
from PIL import Image, ImageDraw, ImageFont
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


def df_a_excel_bytes(df: pd.DataFrame, sheet_name: str = "Datos") -> bytes:
  output = BytesIO()
  with pd.ExcelWriter(output, engine="openpyxl") as writer:
    df.to_excel(writer, index=False, sheet_name=sheet_name[:31])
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
      output, pagesize=pagesize, rightMargin=24, leftMargin=24, topMargin=24, bottomMargin=24
  )
  styles = getSampleStyleSheet()
  elementos = []

  if logo_path and os.path.exists(logo_path):
    from reportlab.platypus import Image as RLImage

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
    draw.rectangle([25, y, ancho - 25, y + 30], fill=bg, outline=(200, 200, 200))
    x = 35
    ancho_col = (ancho - 70) // max(len(fila), 1)
    for celda in fila:
      draw.text((x, y + 8), str(celda)[:32], fill=fg)
      x += ancho_col
    y += 32

  out = BytesIO()
  img.save(out, format="PNG")
  return out.getvalue()
