from datetime import datetime
from io import BytesIO
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import requests
import streamlit as st

UMBRAL_POR_DEFECTO = 5
API_URL = "https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent"

st.set_page_config(page_title="Inventario PATITO S.R.L.", layout="wide")
st.markdown("""
<style>
    .stApp { background-color: #F2F3F5; }
    h1 { color: #0F2A44 !important; font-size: 28px !important; }
    h2, h3 { color: #0F2A44 !important; }
    .stButton > button { background-color: #0F2A44; color: white; border-radius: 4px; }
</style>
""", unsafe_allow_html=True)
st.markdown("### PATITO S.R.L.")
st.markdown("**Sistema de Control y Reposición de Inventario**")
st.markdown("---")


def cargar_y_validar_excel(archivo_subido) -> tuple[pd.DataFrame, pd.DataFrame, list[str]]:
    avisos = []
    inv = pd.read_excel(archivo_subido, sheet_name="inventario")
    ven = pd.read_excel(archivo_subido, sheet_name="ventas")

    cols_inv = {"Nombre", "Autor", "Precio de compra", "Proveedor", "Categoria"}
    cols_ven = {"Nombre", "Autor", "Proveedor", "Precio de compra", "Precio de venta", "Cantidad disponible"}

    if not cols_inv.issubset(inv.columns):
        raise ValueError(f"Faltan columnas en 'inventario': {cols_inv - set(inv.columns)}")
    if not cols_ven.issubset(ven.columns):
        raise ValueError(f"Faltan columnas en 'ventas': {cols_ven - set(ven.columns)}")

    precios_invalidos = ven[ven["Precio de venta"] <= ven["Precio de compra"]]
    if not precios_invalidos.empty:
        avisos.append(f"{len(precios_invalidos)} libro(s) tienen precio de venta menor o igual al precio de compra.")

    return inv, ven, avisos


def limpiar_datos(inv: pd.DataFrame, ven: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    inv = inv.copy()
    ven = ven.copy()

    for col in ["Nombre", "Autor", "Proveedor", "Categoria"]:
        inv[col] = inv[col].astype(str).str.strip()
    for col in ["Nombre", "Autor", "Proveedor"]:
        ven[col] = ven[col].astype(str).str.strip()

    inv["Nombre"] = inv["Nombre"].apply(lambda s: s[0].upper() + s[1:] if s else s)
    ven["Nombre"] = ven["Nombre"].apply(lambda s: s[0].upper() + s[1:] if s else s)
    return inv, ven


def consolidar_y_calcular(inv: pd.DataFrame, ven: pd.DataFrame, umbral: int) -> pd.DataFrame:
    df = pd.merge(
        inv[["Nombre", "Autor", "Proveedor", "Categoria", "Precio de compra"]],
        ven[["Nombre", "Autor", "Proveedor", "Precio de venta", "Cantidad disponible"]],
        on=["Nombre", "Autor", "Proveedor"],
        how="outer",
    )

    df["Margen_unitario"] = df["Precio de venta"] - df["Precio de compra"]
    df["Margen_pct"] = (df["Margen_unitario"] / df["Precio de compra"]).round(4)
    df["Valor_stock_compra"] = df["Precio de compra"] * df["Cantidad disponible"]
    df["Valor_stock_venta"] = df["Precio de venta"] * df["Cantidad disponible"]
    df["Ganancia_potencial"] = df["Margen_unitario"] * df["Cantidad disponible"]

    def clasificar_stock(cantidad: float) -> str:
        if pd.isna(cantidad) or cantidad <= 0:
            return "Agotado"
        elif cantidad <= umbral:
            return "Stock bajo"
        return "Normal"

    df["Estado_stock"] = df["Cantidad disponible"].apply(clasificar_stock)
    return df


def generar_resumenes(df: pd.DataFrame, umbral: int) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    reposicion = (
        df[df["Cantidad disponible"] <= umbral]
        .sort_values(by=["Proveedor", "Cantidad disponible", "Nombre"], ascending=[True, True, True])
        .copy()
    )

    def agrupar_por(columna: str) -> pd.DataFrame:
        return (
            df.groupby(columna, as_index=False)
            .agg(
                Titulos=("Nombre", "count"),
                Unidades_disponibles=("Cantidad disponible", "sum"),
                Valor_compra=("Valor_stock_compra", "sum"),
                Valor_venta=("Valor_stock_venta", "sum"),
                Ganancia_potencial=("Ganancia_potencial", "sum"),
                Titulos_agotados=("Cantidad disponible", lambda s: (s == 0).sum()),
                Titulos_stock_bajo=("Cantidad disponible", lambda s: ((s > 0) & (s <= umbral)).sum()),
            )
            .sort_values(by="Ganancia_potencial", ascending=False)
        )

    return reposicion, agrupar_por("Categoria"), agrupar_por("Proveedor")


def consultar_gemini(api_key: str, df_consolidado: pd.DataFrame, reposicion: pd.DataFrame, resumen_prov: pd.DataFrame, umbral: int) -> str:
    contexto = (
        f"Total títulos: {len(df_consolidado)}, "
        f"Total unidades: {int(df_consolidado['Cantidad disponible'].sum())}, "
        f"Valor compra: {df_consolidado['Valor_stock_compra'].sum():.2f}, "
        f"Valor venta: {df_consolidado['Valor_stock_venta'].sum():.2f}, "
        f"Ganancia potencial: {df_consolidado['Ganancia_potencial'].sum():.2f}, "
        f"Títulos a reponer (<= {umbral}): {len(reposicion)}.\n"
        f"Resumen por proveedor:\n{resumen_prov.to_string(index=False)}"
    )
    prompt = (
        "Analiza este resumen de inventario de libros y dame 4 recomendaciones "
        "breves y accionables de reposición y rentabilidad:\n\n" + contexto
    )
    headers = {"Content-Type": "application/json", "x-goog-api-key": api_key.strip()}
    payload = {"contents": [{"parts": [{"text": prompt}]}]}

    resp = requests.post(API_URL, json=payload, headers=headers, timeout=25)
    resp.raise_for_status()
    data = resp.json()
    candidatos = data.get("candidates", [])
    if candidatos:
        partes = candidatos[0].get("content", {}).get("parts", [])
        if partes and "text" in partes[0]:
            return partes[0]["text"]
    return "La API no devolvió texto legible."


def construir_excel_en_memoria(
    consolidado: pd.DataFrame,
    reposicion: pd.DataFrame,
    resumen_cat: pd.DataFrame,
    resumen_prov: pd.DataFrame,
    recomendaciones_ia: str | None = None,
) -> bytes:
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        consolidado.to_excel(writer, sheet_name="Consolidado", index=False)
        reposicion.to_excel(writer, sheet_name="Reposicion", index=False)
        resumen_cat.to_excel(writer, sheet_name="Resumen_Categoria", index=False)
        resumen_prov.to_excel(writer, sheet_name="Resumen_Proveedor", index=False)

    buffer.seek(0)
    wb = openpyxl.load_workbook(buffer)

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    alert_agotado = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    alert_bajo = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
    borde_fino = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )
    cols_moneda = {
        "Precio de compra", "Precio de venta", "Margen_unitario",
        "Valor_stock_compra", "Valor_stock_venta", "Ganancia_potencial",
        "Valor_compra", "Valor_venta",
    }

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        ws.freeze_panes = "A2"
        headers = [cell.value for cell in ws[1]]

        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for row_idx in range(2, ws.max_row + 1):
            for col_idx, col_name in enumerate(headers, start=1):
                celda = ws.cell(row=row_idx, column=col_idx)
                celda.border = borde_fino
                if col_name in cols_moneda:
                    celda.number_format = "#,##0.00"
                elif col_name == "Margen_pct":
                    celda.number_format = "0.0%"
                elif col_name == "Estado_stock":
                    celda.alignment = Alignment(horizontal="center")
                    if celda.value == "Agotado":
                        celda.fill = alert_agotado
                    elif celda.value == "Stock bajo":
                        celda.fill = alert_bajo

        for col in ws.columns:
            col_letter = get_column_letter(col[0].column)
            max_len = max((len(str(c.value or "")) for c in col), default=10)
            ws.column_dimensions[col_letter].width = max_len + 4

    if recomendaciones_ia:
        ws_ia = wb.create_sheet(title="Recomendaciones_IA")
        ws_ia.freeze_panes = "A2"
        ws_ia.append(["Fecha_Hora", "Recomendacion_IA"])
        for cell in ws_ia[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = borde_fino

        fecha_actual = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        lineas = [ln.strip() for ln in recomendaciones_ia.splitlines() if ln.strip()] or [recomendaciones_ia]
        for idx, linea in enumerate(lineas, start=2):
            c1 = ws_ia.cell(row=idx, column=1, value=fecha_actual)
            c2 = ws_ia.cell(row=idx, column=2, value=linea)
            c1.alignment = Alignment(horizontal="center", vertical="top")
            c2.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            c1.border = borde_fino
            c2.border = borde_fino

        ws_ia.column_dimensions["A"].width = 22
        ws_ia.column_dimensions["B"].width = 110

    salida_final = BytesIO()
    wb.save(salida_final)
    return salida_final.getvalue()


with st.sidebar:
    st.header("Parámetros")
    umbral = st.number_input("Umbral de stock bajo", min_value=0, max_value=100, value=UMBRAL_POR_DEFECTO, step=1)
    usar_ia = st.checkbox("Consultar recomendaciones con Gemini", value=False)
    api_key = st.text_input("API Key de Gemini (opcional)", type="password") if usar_ia else ""

archivo = st.file_uploader("Sube el archivo 'inventario_libros.xlsx'", type=["xlsx"])

if archivo is not None:
    try:
        inv, ven, avisos = cargar_y_validar_excel(archivo)
        for av in avisos:
            st.warning(av)

        inv, ven = limpiar_datos(inv, ven)
        df_consolidado = consolidar_y_calcular(inv, ven, int(umbral))
        reposicion, resumen_cat, resumen_prov = generar_resumenes(df_consolidado, int(umbral))

        col1, col2, col3, col4 = st.columns(4)
        col1.metric("Títulos consolidados", len(df_consolidado))
        col2.metric("Agotados", int((df_consolidado["Estado_stock"] == "Agotado").sum()))
        col3.metric("Stock bajo", int((df_consolidado["Estado_stock"] == "Stock bajo").sum()))
        col4.metric("Ganancia potencial", f"{df_consolidado['Ganancia_potencial'].sum():,.2f}")

        texto_ia = None
        if usar_ia:
            if not api_key.strip():
                st.info("Ingresa tu API Key en la barra lateral para obtener recomendaciones de Gemini.")
            else:
                with st.spinner("Consultando recomendaciones a Gemini..."):
                    try:
                        texto_ia = consultar_gemini(api_key, df_consolidado, reposicion, resumen_prov, int(umbral))
                        st.subheader("Recomendaciones de Gemini")
                        st.markdown(texto_ia)
                    except requests.RequestException as e:
                        detalle = e.response.text if getattr(e, "response", None) is not None else str(e)
                        st.error(f"No se pudo obtener respuesta de la API: {detalle}")

        tab1, tab2, tab3, tab4 = st.tabs(["Consolidado", "Reposición", "Por Categoría", "Por Proveedor"])
        with tab1:
            st.dataframe(df_consolidado, use_container_width=True)
        with tab2:
            st.dataframe(reposicion, use_container_width=True)
        with tab3:
            st.dataframe(resumen_cat, use_container_width=True)
        with tab4:
            st.dataframe(resumen_prov, use_container_width=True)

        excel_bytes = construir_excel_en_memoria(
            df_consolidado, reposicion, resumen_cat, resumen_prov, texto_ia
        )
        st.download_button(
            label="Descargar reporte_inventario_automatizado.xlsx",
            data=excel_bytes,
            file_name="reporte_inventario_automatizado.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    except Exception as e:
        st.error(f"Error al procesar el archivo: {e}")