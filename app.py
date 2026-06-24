import streamlit as st
import pandas as pd
import io

st.set_page_config(
    page_title="Comparador de Existencias",
    page_icon="📦",
    layout="centered"
)

st.title("📦 Comparador de Existencias")
st.subheader("Hospital General IGSS Jalapa")

archivo_bodega = st.sidebar.file_uploader(
    "1. Inventario de Bodega",
    type=["xlsx"]
)

archivo_farmacia = st.sidebar.file_uploader(
    "2. Inventario de Farmacia",
    type=["xlsx"]
)


def leer_excel_limpio(archivo, palabras_clave):
    df_sucio = pd.read_excel(
        archivo,
        header=None,
        keep_default_na=False
    )

    fila_encabezado = 0

    for i, fila in df_sucio.iterrows():
        fila_texto = [
            str(x).strip().upper()
            for x in fila
            if str(x).strip() != ""
        ]

        if any(any(p in columna for p in palabras_clave) for columna in fila_texto):
            fila_encabezado = i
            break

    df = pd.read_excel(
        archivo,
        skiprows=fila_encabezado,
        keep_default_na=False
    )

    df.columns = [
        str(c).strip().upper().replace("\n", " ")
        for c in df.columns
    ]

    return df


def buscar_columna(df, opciones):
    for opcion in opciones:
        for col in df.columns:
            if opcion in str(col).upper():
                return col
    return None


def normalizar_codigo(valor):
    if pd.isna(valor):
        return ""
    try:
        return str(int(float(str(valor).strip())))
    except:
        return str(valor).strip()


def normalizar_lote(valor):
    if pd.isna(valor):
        return ""
    return str(valor).strip().upper()


def preparar_inventario(df):
    col_codigo = buscar_columna(df, ["COD ARTICULO", "CÓD ARTICULO", "CODIGO", "CÓDIGO", "COD"])
    col_lote = buscar_columna(df, ["NO LOTE", "LOTE"])
    col_fecha = buscar_columna(df, ["FECHA VENCIMIENTO", "VENCIMIENTO", "FECHA"])
    col_cantidad = buscar_columna(df, ["CANTIDAD", "EXISTENCIA"])
    col_medicamento = buscar_columna(df, ["MEDICAMENTO", "DESCRIPCION", "DESCRIPCIÓN"])

    faltantes = []
    if col_codigo is None:
        faltantes.append("Código")
    if col_lote is None:
        faltantes.append("Lote")
    if col_fecha is None:
        faltantes.append("Fecha de vencimiento")
    if col_cantidad is None:
        faltantes.append("Cantidad")

    if faltantes:
        raise Exception("Faltan columnas: " + ", ".join(faltantes))

    resultado = pd.DataFrame()

    resultado["CODIGO"] = df[col_codigo].apply(normalizar_codigo)
    resultado["LOTE"] = df[col_lote].apply(normalizar_lote)

    resultado["FECHA_VENCIMIENTO"] = pd.to_datetime(
        df[col_fecha],
        dayfirst=True,
        errors="coerce"
    )

    resultado["CANTIDAD"] = pd.to_numeric(
        df[col_cantidad],
        errors="coerce"
    ).fillna(0)

    if col_medicamento:
        resultado["MEDICAMENTO"] = df[col_medicamento].astype(str).str.strip()
    else:
        resultado["MEDICAMENTO"] = ""

    resultado = resultado[
        (resultado["CODIGO"] != "") &
        (resultado["LOTE"] != "") &
        (resultado["CANTIDAD"] > 0)
    ].copy()

    return resultado


if archivo_bodega and archivo_farmacia:
    if st.button("🚀 Generar Comparativo", type="primary", use_container_width=True):
        try:
            with st.spinner("Procesando inventarios..."):

                df_bodega_raw = leer_excel_limpio(
                    archivo_bodega,
                    ["COD", "ARTICULO", "LOTE"]
                )

                df_farmacia_raw = leer_excel_limpio(
                    archivo_farmacia,
                    ["COD", "ARTICULO", "LOTE"]
                )

                bodega = preparar_inventario(df_bodega_raw)
                farmacia = preparar_inventario(df_farmacia_raw)

                bodega = bodega.rename(columns={
                    "CANTIDAD": "BODEGA"
                })

                farmacia = farmacia.rename(columns={
                    "CANTIDAD": "FARMACIA"
                })

                resultado = pd.merge(
                    bodega,
                    farmacia[
                        [
                            "CODIGO",
                            "LOTE",
                            "FECHA_VENCIMIENTO",
                            "FARMACIA"
                        ]
                    ],
                    on=["CODIGO", "LOTE"],
                    how="outer",
                    suffixes=("_BODEGA", "_FARMACIA")
                )

                resultado["FECHA_FINAL"] = resultado["FECHA_VENCIMIENTO_BODEGA"].combine_first(
                    resultado["FECHA_VENCIMIENTO_FARMACIA"]
                )

                resultado["BODEGA"] = resultado["BODEGA"].fillna(0).astype(int)
                resultado["FARMACIA"] = resultado["FARMACIA"].fillna(0).astype(int)

                resultado["EXISTENCIA TOTAL"] = resultado["BODEGA"] + resultado["FARMACIA"]

                resultado["FECHA_FINAL"] = resultado["FECHA_FINAL"].dt.strftime("%d/%m/%Y")

                # Convertir código a número para ordenar correctamente
                resultado["CODIGO_NUM"] = pd.to_numeric(
                    resultado["CODIGO"],
                    errors="coerce"
                )
                
                resultado = resultado.sort_values(
                    by=[
                        "CODIGO_NUM",
                        "FECHA_FINAL",
                        "LOTE"
                    ],
                    ascending=[
                        True,
                        True,
                        True
                    ]
                ).reset_index(drop=True)
                
                # Eliminar columna auxiliar
                resultado = resultado.drop(
                    columns=["CODIGO_NUM"],
                    errors="ignore"
                )

                resultado.insert(
                    0,
                    "No.",
                    range(1, len(resultado) + 1)
                )

                resultado = resultado[
                    [
                        "No.",
                        "CODIGO",
                        "BODEGA",
                        "FARMACIA",
                        "FECHA_FINAL",
                        "LOTE",
                        "EXISTENCIA TOTAL"
                    ]
                ]

                resultado.columns = [
                    "No.",
                    "Código",
                    "Bodega",
                    "Farmacia interna",
                    "Fecha de vencimiento",
                    "No. de Lote",
                    "Existencia total"
                ]

                output = io.BytesIO()

                with pd.ExcelWriter(output, engine="openpyxl") as writer:
                    resultado.to_excel(
                        writer,
                        index=False,
                        sheet_name="Existencia Física"
                    )

                st.success("✅ Comparativo generado correctamente.")

                st.download_button(
                    label="📥 Descargar Excel",
                    data=output.getvalue(),
                    file_name="Existencia_Fisica.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )

                st.dataframe(resultado, use_container_width=True)

        except Exception as e:
            st.error(f"Ocurrió un error: {str(e)}")

else:
    st.info("💡 Carga el inventario de Bodega y Farmacia para iniciar.")
