import json
import os
import time
from google import genai
from google.genai import types
from google.genai.errors import ClientError, ServerError
import streamlit as st

MODELOS_CANDIDATOS = [
    "gemini-3.5-flash-lite",
    "gemini-3.8-flash",
    "gemini-2.5-flash",
]


def analizar_factura_con_ia(
    file_bytes: bytes, mime_type: str, catalogo_existente: list
):
  api_key = st.secrets.get("GEMINI_API_KEY") or os.getenv("GEMINI_API_KEY")
  if not api_key or not str(api_key).strip():
    raise RuntimeError(
        "Falta GEMINI_API_KEY en Secrets de Streamlit Cloud o en"
        " .streamlit/secrets.toml."
    )

  client = genai.Client(api_key=str(api_key).strip())
  resumen_catalogo = [
      {
          "insumo": c["insumo"],
          "unidad": c["unidad"],
          "rubro": c["rubro"],
          "ultimo_precio": float(c["ultimo_precio"] or 0),
      }
      for c in catalogo_existente[:150]
  ]

  prompt = f"""
    Analiza esta factura (imagen o PDF) y extrae cada ítem comprado.
    Compara cada ítem con este catálogo histórico de insumos y prioriza el nombre estándar y unidad del catálogo si es equivalente:
    {json.dumps(resumen_catalogo, ensure_ascii=False)}

    Devuelve ÚNICAMENTE un JSON válido con esta estructura exacta:
    {{
      "numero_factura": "string o vacío",
      "proveedor_detectado": "string o vacío",
      "items": [
        {{
          "insumo": "string",
          "unidad": "string",
          "cantidad": 1.0,
          "precio": 0.0,
          "descuento": 0.0,
          "rubro_sugerido": "uno de: Cárnicos aves, Delivery, Embutidos y queso, EPPs y uniformes, Gas de cocina, Gastos para festividad, Insumos menores, Kiosco, Panadería, Plásticos / envases, Productos de limpieza, Servicios por terceros, Utensilios de cocina, Verduras y frutas"
        }}
      ]
    }}
    """

  errores = []
  for modelo in MODELOS_CANDIDATOS:
    for intento in range(2):
      try:
        response = client.models.generate_content(
            model=modelo,
            contents=[
                types.Part.from_bytes(data=file_bytes, mime_type=mime_type),
                prompt,
            ],
        )
        texto = (response.text or "").strip()
        if texto.startswith("```"):
          texto = texto.split("\n", 1)[1]
          if texto.endswith("```"):
            texto = texto.rsplit("```", 1)[0]
        return json.loads(texto.strip())
      except ServerError as e:
        errores.append(f"{modelo} (intento {intento + 1}): 503/ServerError")
        if intento == 0:
          time.sleep(2)
        continue
      except ClientError as e:
        errores.append(f"{modelo}: {e}")
        break

  raise RuntimeError(
      "Los servidores de Gemini tuvieron alta demanda en este momento. Espera"
      " unos segundos y vuelve a pulsar el botón.\nDetalle: "
      + " | ".join(errores)
  )
