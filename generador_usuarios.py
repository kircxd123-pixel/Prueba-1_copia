import pandas as pd
import streamlit as st
import re
import unicodedata
from io import BytesIO

# --- FUNCIONES AUXILIARES ---
def limpiar_texto(txt):
    if not isinstance(txt, str):
        return ""
    txt = txt.strip()
    txt = txt.replace("Ñ", "N").replace("ñ", "n")
    txt = re.sub(r"\s+", " ", txt)
    return txt

def normalizar_para_user(txt):
    """
    Quita acentos y caracteres no alfanuméricos, deja solo letras/dígitos ASCII.
    """
    txt = limpiar_texto(txt)
    txt = unicodedata.normalize('NFKD', txt)
    txt = txt.encode('ascii', 'ignore').decode('ascii')  # quita acentos
    txt = re.sub(r'[^A-Za-z0-9]', '', txt)  # solo alfanuméricos
    return txt.lower()

def obtener_primer_apellido(apellidos_raw):
    """
    Detecta y omite prefijos comunes en apellidos compuestos:
    Ej: 'de la Cruz' → 'Cruz'
    """
    if not apellidos_raw:
        return ""
    
    apellidos_raw = limpiar_texto(apellidos_raw)
    partes = apellidos_raw.split()

    # Lista de partículas comunes
    prefijos = {"de", "del", "de la", "de los", "la", "los", "san", "santa", "van", "von", "van der"}

    if not partes:
        return ""

    # Revisar combinaciones de 2 palabras (ej: "de la", "van der")
    if len(partes) >= 3 and f"{partes[0].lower()} {partes[1].lower()}" in prefijos:
        return partes[2]  # ejemplo: de la Cruz → Cruz
    elif len(partes) >= 2 and partes[0].lower() in prefijos:
        return partes[1]  # ejemplo: del Río → Río
    else:
        return partes[0]  # caso normal

def generar_user_desde_partes(primer_nombre, primer_apellido):
    n = normalizar_para_user(primer_nombre)
    a = normalizar_para_user(primer_apellido)
    if not n or not a:
        return ""
    return f"{n}.{a}"

def generar_contraseña_desde_partes(primer_nombre, primer_apellido, dni):
    n = normalizar_para_user(primer_nombre)
    a = normalizar_para_user(primer_apellido)
    dni = str(dni) if dni is not None else ""
    if len(n) >= 2 and len(a) >= 2 and len(dni) >= 4:
        return f"{n[:2].capitalize()}{a[:2].lower()}{dni[-4:]}.*"
    return "clave.invalida"

# --- INTERFAZ STREAMLIT ---
st.title("Generador Masivo de Usuarios :v")

archivo = st.file_uploader("Sube el archivo Excel con datos", type=["xlsx", "xls"])
dominio = st.selectbox("Selecciona el dominio de correo:", ["xdc.com.pe", "xdc.com.co", "xdcve.com"])

if archivo is not None:
    df = pd.read_excel(archivo)

    # Detectar columnas relevantes
    posibles_nombres = ["NOMBRE COMPLETO", "NOMBRE", "NOMBRES", "APELLIDOS Y NOMBRES"]
    posibles_apellidos = ["APELLIDOS", "APELLIDO", "APELLIDOS PATERNO", "APELLIDO_PATERNO"]
    posibles_documentos = ["DNI", "DNI/CE", "CEDULA", "NO. DOCUMENTO", "DOCUMENTO"]

    nombre_col = None
    apellido_col = None
    doc_col = None

    for col in df.columns:
        cu = col.strip().upper()
        if cu in [p.upper() for p in posibles_nombres] and nombre_col is None:
            nombre_col = col
        if cu in [p.upper() for p in posibles_apellidos] and apellido_col is None:
            apellido_col = col
        if cu in [p.upper() for p in posibles_documentos] and doc_col is None:
            doc_col = col

    if not nombre_col and not apellido_col:
        st.error("No se encontraron columnas de NOMBRES ni APELLIDOS válidas en el archivo.")
        st.stop()

    # Generar usuarios
    usuarios_generados = []
    duplicados = []
    usuarios_vistos = set()

    for _, fila in df.iterrows():
        # Obtener primer nombre y apellido correctamente
        if nombre_col and apellido_col:
            nombres_raw = limpiar_texto(str(fila[nombre_col]))
            apellidos_raw = limpiar_texto(str(fila[apellido_col]))

            primer_nombre = nombres_raw.split()[0] if nombres_raw else ""
            primer_apellido = obtener_primer_apellido(apellidos_raw)

        elif nombre_col:  # solo una columna (nombre completo)
            full = limpiar_texto(str(fila[nombre_col]))
            partes = full.split()
            primer_nombre = partes[0] if len(partes) >= 1 else ""
            primer_apellido = partes[1] if len(partes) >= 2 else ""
        else:
            primer_nombre = ""
            primer_apellido = ""

        documento = str(fila[doc_col]) if doc_col else ""
        user = generar_user_desde_partes(primer_nombre, primer_apellido)
        correo = f"{user}@{dominio}" if user else ""
        contraseña = generar_contraseña_desde_partes(primer_nombre, primer_apellido, documento)

        registro = {
            'DNI': documento,
            'NOMBRES': fila[nombre_col] if nombre_col else "",
            'APELLIDOS': fila[apellido_col] if apellido_col else "",
            'USER': user,
            'CORREO EMPRESARIAL': correo,
            'CONTRASEÑA': contraseña
        }

        if user in usuarios_vistos:
            duplicados.append(registro)
        else:
            usuarios_vistos.add(user)
            usuarios_generados.append(registro)

    resultado_df = pd.DataFrame(usuarios_generados)
    st.subheader("Usuarios generados")
    st.dataframe(resultado_df)

    if duplicados:
        st.subheader("Usuarios duplicados")
        duplicados_df = pd.DataFrame(duplicados)
        st.dataframe(duplicados_df)

    # Guardar en un archivo Excel en memoria con dos hojas
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        resultado_df.to_excel(writer, index=False, sheet_name='Usuarios')
        if duplicados:
            duplicados_df.to_excel(writer, index=False, sheet_name='Duplicados')
    output.seek(0)

    st.download_button(
        label="Descargar Excel",
        data=output,
        file_name="usuarios_generados.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
