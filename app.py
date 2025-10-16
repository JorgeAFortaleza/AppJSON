import io, json, base64
import pandas as pd
import numpy as np
import streamlit as st

# ------------------------------
# Configuración de la página
# ------------------------------
st.set_page_config(
    page_title="Generador JSON + Base64 desde Plantilla Excel Para Seprelad",
    page_icon="📄",
    layout="centered"
)

st.title("Generador de JSON + Base64 desde Excel")
st.caption("Subí un archivo .xlsx, elegí la hoja y descargá el JSON estructurado y su versión Base64.")

# ------------------------------
# Configuración / Listas de columnas
# ------------------------------
cols_tel = [
    "compradorNumeroCelular", "vendedorNumeroCelular",
    "compradorNumeroTelefono", "vendedorNumeroTelefono",
    "compradorNumeroDocumento", "vendedorNumeroDocumento"
]

NA_LIKE = r"^\s*(nan|NaN|None|NULL|<NA>|N/A|-|—)\s*$"

cols_texto = [
    "fechaOperacion","tipoInmueble","clasificacion","ctaCteCatastral","modalidadOperacion",
    "formaPago","nombreEdificio","tipoOperacion","pisoNumero",
    "compradorTipoPersona","compradorTipoDocumento","compradorNumeroDocumento",
    "compradorDenominacion","compradorNumeroTelefono","compradorPep","compradorNumeroCelular",
    "vendedorTipoPersona","vendedorTipoDocumento","vendedorNumeroDocumento",
    "vendedorDenominacion","vendedorNumeroTelefono","vendedorPep",
    "compradorActividad","compradorNacionalidadCodigo","compradorResidenciaCodigo",
    "vendedorActividad","vendedorNacionalidadCodigo","vendedorResidenciaCodigo",
    "monedaOperacionCodigo","vendedorNumeroCelular"
]

tipos_esperados = {
    "item": int,
    "fechaOperacion": str,
    "tipoInmueble": str,
    "clasificacion": str,
    "ctaCteCatastral": str,
    "modalidadOperacion": str,
    "formaPago": str,
    "nombreEdificio": str,
    "tipoOperacion": str,
    "pisoNumero": int,
    "montoEntrega": int,
    "montoFinanciado": int,
    "cantidadCuotas": int,
    "montoCompensacion": int,
    "compradorTipoPersona": str,
    "compradorTipoDocumento": str,
    "compradorNumeroDocumento": str,
    "compradorDenominacion": str,
    "compradorNumeroTelefono": str,
    "compradorPep": str,
    "compradorNumeroCelular": str,
    "vendedorTipoPersona": str,
    "vendedorTipoDocumento": str,
    "vendedorNumeroDocumento": str,
    "vendedorDenominacion": str,
    "vendedorNumeroTelefono": str,
    "vendedorPep": str,
    "compradorActividad": str,
    "compradorNacionalidadCodigo": str,
    "compradorResidenciaCodigo": str,
    "compradorCiudadCodigo": int,
    "vendedorActividad": str,
    "vendedorNacionalidadCodigo": str,
    "vendedorResidenciaCodigo": str,
    "vendedorCiudadCodigo": int,
    "vendedorNumeroCelular": str,
    "ciudadCodigo": int,
    "monedaOperacionCodigo": str
}

# ------------------------------
# Lógica principal (tu limpieza + serialización)
# ------------------------------
def procesar_excel(file_bytes: bytes, sheet_name: str | None = None):
    excel_file = pd.ExcelFile(io.BytesIO(file_bytes))
    hoja = sheet_name or excel_file.sheet_names[0]
    df = pd.read_excel(excel_file, sheet_name=hoja)

    # Normalización de columnas "tel/documento": texto puro, sin .0 ni espacios
    for c in cols_tel:
        if c in df.columns:
            df[c] = (
                df[c].astype(str).str.strip()
                .str.replace(r"\.0$", "", regex=True)
            )

    # Limpieza robusta para columnas de texto (nan, NULL, etc. → "", quita .0 finales)
    for c in cols_texto:
        if c in df.columns:
            df[c] = (
                df[c].astype(str)
                .str.replace(NA_LIKE, "", regex=True)
                .str.replace(r"\.0$", "", regex=True)
                .str.strip()
            )

    # Fechas a YYYY-MM-DD o ""
    if "fechaOperacion" in df.columns:
        df["fechaOperacion"] = pd.to_datetime(df["fechaOperacion"], errors="coerce")
        df["fechaOperacion"] = df["fechaOperacion"].dt.strftime("%Y-%m-%d").fillna("")

    # Preparar columnas según tipos esperados
    n_rows = len(df)
    for col, tipo in tipos_esperados.items():
        if col not in df.columns:
            if tipo == int:
                df[col] = pd.Series([pd.NA]*n_rows, dtype="Int64")  # int anulable
            else:
                df[col] = ""
        else:
            if tipo == int:
                # Coerce a numérico y mantener nulos (sin fillna(0)), Int64 anulable
                df[col] = pd.to_numeric(df[col], errors="coerce").astype("Int64")
            elif tipo == str:
                df[col] = df[col].astype(str).where(~df[col].isna(), "")

    # Si fechaOperacion quedó string, reintentar formateo
    if "fechaOperacion" in df.columns and not pd.api.types.is_datetime64_any_dtype(df["fechaOperacion"]):
        try:
            tmp = pd.to_datetime(df["fechaOperacion"], errors="coerce")
            df["fechaOperacion"] = tmp.dt.strftime("%Y-%m-%d").fillna("")
        except Exception:
            pass

    # Serialización controlada: ints vacíos -> "" ; ints con dato -> int
    def serialize_value(col, val):
        tipo = tipos_esperados[col]
        if tipo == int:
            if pd.isna(val) or str(val).strip() == "":
                return ""
            try:
                return int(val)
            except Exception:
                return ""
        else:
            return "" if pd.isna(val) else str(val)

    registros = []
    for i, registro in enumerate(df.to_dict(orient="records"), start=1):
        registro["item"] = i  # item consecutivo
        ordenado = {c: serialize_value(c, registro.get(c, "")) for c in tipos_esperados.keys()}
        registros.append(ordenado)

    estructura = {
        "cantidadRegistros": len(registros),
        "data": {"listaRegistros": registros}
    }

    # JSON bytes y Base64
    json_bytes = json.dumps(estructura, ensure_ascii=False, indent=4).encode("utf-8")
    b64_str = base64.b64encode(json_bytes).decode("utf-8")

    return hoja, estructura, json_bytes, b64_str, excel_file.sheet_names

# ------------------------------
# UI (Streamlit)
# ------------------------------
archivo = st.file_uploader("Subí tu Excel (.xlsx)", type=["xlsx"])

if archivo is not None:
    # Detectar hojas
    xl = pd.ExcelFile(io.BytesIO(archivo.read()))
    sheets = xl.sheet_names
    st.success(f"Hojas detectadas: {', '.join(sheets)}")
    hoja_sel = st.selectbox("Elegí la hoja a procesar", options=sheets, index=0)

    if st.button("Procesar"):
        archivo.seek(0)  # volver al inicio del buffer
        hoja, estructura, json_bytes, b64_str, _ = procesar_excel(archivo.read(), hoja_sel)

        st.subheader("✅ Procesado correcto")
        st.write(f"**Hoja:** {hoja} — **Registros:** {estructura['cantidadRegistros']}")

        st.download_button(
            "📄 Descargar JSON estructurado",
            data=json_bytes,
            file_name="salida.json",
            mime="application/json"
        )
        st.download_button(
            "🔐 Descargar Base64 (json/txt)",
            data=b64_str,
            file_name="salida_base64.json",
            mime="application/json"
        )

        with st.expander("Vista previa del JSON"):
            st.code(json.dumps(estructura, ensure_ascii=False, indent=2), language="json")

        with st.expander("Vista previa del Base64 (primeros 200 chars)"):
            st.text(b64_str[:200] + "…")
else:
    st.info("👆 Subí un archivo .xlsx para comenzar.")
