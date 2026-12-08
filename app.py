import streamlit as st
import zipfile, io, json, os, subprocess, tempfile, math, re, shutil, time
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.pagebreak import Break, RowBreak
from PIL import Image, ImageOps, ExifTags
from google import genai
from google.genai import types
from pydantic import BaseModel

st.set_page_config(page_title="Generador F20 - Aterramiento", layout="wide")
st.title("⚡ Automatización F20: Informe Técnico de Telecomunicaciones")

# --- PANEL PRINCIPAL: CONFIGURACIÓN MULTICLAVE DE API ---
with st.expander("🔑 Configuración de Claves API de Gemini (Multiclave y Respaldo)", expanded=True):
    secret_keys = ""
    try:
        secret_keys = (
            st.secrets.get("GEMINI_API_KEYS", "")
            or st.secrets.get("GEMINI_API_KEY", "")
            or os.environ.get("GEMINI_API_KEYS", "")
            or os.environ.get("GEMINI_API_KEY", "")
        )
    except Exception:
        secret_keys = os.environ.get("GEMINI_API_KEYS", "") or os.environ.get("GEMINI_API_KEY", "")

    col_api1, col_api2 = st.columns([3, 1])
    with col_api1:
        raw_api_keys = st.text_area(
            "Pega una o varias Gemini API Keys (una por línea o separadas por comas):",
            value=secret_keys,
            height=85,
            placeholder="AIzaSyClave1...\nAIzaSyClave2...",
            help="El sistema rotará automáticamente entre tus claves y usará modelos de respaldo si hay saturación (503/429)."
        )
    with col_api2:
        modelo_principal = st.selectbox(
            "Modelo principal:",
            ["gemini-3.5-flash-lite", "gemini-2.5-flash", "gemini-2.5-flash-lite"],
            index=0
        )
        lista_claves = [k.strip() for k in re.split(r"[\n,;]+", raw_api_keys) if k.strip()]
        if lista_claves:
            st.success(f"✅ {len(lista_claves)} clave(s) activa(s)")
        else:
            st.warning("⚠️ Ingresa al menos 1 clave API")

if not os.path.exists("plantilla_f20.xlsx"):
    st.error("❌ No se encontró el archivo 'plantilla_f20.xlsx' en la carpeta del proyecto.")
    st.stop()

# --- LEER VALORES BASE DE CONTRATISTA DESDE LA PLANTILLA ---
@st.cache_data
def leer_datos_contratista_plantilla() -> dict:
    wb = openpyxl.load_workbook("plantilla_f20.xlsx", data_only=True)
    ws = wb.active
    def val_celda(coord):
        cell = ws[coord]
        for rng in ws.merged_cells.ranges:
            if cell.coordinate in rng:
                v = ws.cell(row=rng.min_row, column=rng.min_col).value
                return str(v) if v is not None else ""
        return str(cell.value) if cell.value is not None else ""

    return {
        "c9": val_celda("C9"),
        "h9": val_celda("H9"),
        "c10": val_celda("C10"),
        "h10": val_celda("H10"),
        "k10": val_celda("K10"),
    }

datos_prov_base = leer_datos_contratista_plantilla()

# --- MODELOS PYDANTIC ---
class DatosDetectados(BaseModel):
    nombre_sitio: str
    codigo_siterra: str
    direccion_coordenadas: str
    distrito: str
    provincia: str
    departamento: str
    tipo_torre: str
    altura_torre: str
    tipo_sitio: str
    ticket_atencion: str
    fecha_inicio: str
    fecha_termino: str
    hora_apertura: str
    hora_cierre: str
    dias_ejecucion: int

class FotoItem(BaseModel):
    incluir: bool
    archivo: str
    bloque: int
    codigo: str
    descripcion: str
    combinar_con_siguiente: bool

class RespuestaCompleta(BaseModel):
    datos_sitio: DatosDetectados
    v1_lineas: list[str]
    v2_lineas: list[str]
    fotos: list[FotoItem]

# --- FUNCIONES AUXILIARES ---
def seleccionar_carpeta_dialogo() -> str:
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.wm_attributes("-topmost", 1)
        folder = filedialog.askdirectory(master=root, title="Selecciona la carpeta de la intervención")
        root.destroy()
        return folder or ""
    except Exception:
        return ""

def extraer_exif_basico(img: Image.Image) -> str:
    info = []
    try:
        exif = img.getexif()
        if exif:
            for tag_id, val in exif.items():
                tag = ExifTags.TAGS.get(tag_id, tag_id)
                if tag in ("DateTimeOriginal", "DateTime", "GPSInfo"):
                    info.append(f"{tag}: {val}")
    except Exception:
        pass
    return " | ".join(info)

def buscar_imagen_en_dict(nombre_buscado: str, imagenes_dict: dict) -> bytes | None:
    if not nombre_buscado:
        return None
    if nombre_buscado in imagenes_dict:
        return imagenes_dict[nombre_buscado]
    base_buscado = nombre_buscado.replace("\\", "/").split("/")[-1].strip().lower()
    for k, v in imagenes_dict.items():
        if k.replace("\\", "/").split("/")[-1].strip().lower() == base_buscado:
            return v
    return None

def obtener_ancho_columna_px(ws, col_letter: str) -> float:
    dim = ws.column_dimensions.get(col_letter)
    ancho_chars = dim.width if (dim and dim.width is not None) else 8.43
    return ancho_chars * 6.35

def insertar_imagen_centrada(ws, img_bytes: bytes, col_letras: list[str], fila_inicio: int, alto_filas_pts: float, margen_px: int = 16):
    anchos_cols = [obtener_ancho_columna_px(ws, c) for c in col_letras]
    box_w_px = sum(anchos_cols)
    box_h_px = alto_filas_pts * (96.0 / 72.0)

    max_w = max(40, int(box_w_px - (margen_px * 2)))
    max_h = max(40, int(box_h_px - (margen_px * 2)))

    pil_im = ImageOps.exif_transpose(Image.open(io.BytesIO(img_bytes))).convert("RGB")
    orig_w, orig_h = pil_im.size
    ratio = min(max_w / orig_w, max_h / orig_h)
    new_w = max(1, int(orig_w * ratio))
    new_h = max(1, int(orig_h * ratio))

    resized_im = pil_im.resize((new_w, new_h), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    resized_im.save(buf, format="JPEG", quality=88)
    buf.seek(0)

    xl_img = XLImage(buf)
    xl_img.width = new_w
    xl_img.height = new_h

    offset_x_total = max(margen_px, (box_w_px - new_w) / 2.0)
    offset_y_total = max(margen_px, (box_h_px - new_h) / 2.0)

    col_idx_base = openpyxl.utils.column_index_from_string(col_letras[0]) - 1
    acum_x = 0.0
    col_offset_idx = col_idx_base
    rem_x = offset_x_total

    for idx_c, w_c in enumerate(anchos_cols):
        if acum_x + w_c > offset_x_total:
            col_offset_idx = col_idx_base + idx_c
            rem_x = offset_x_total - acum_x
            break
        acum_x += w_c

    mitad_alto_px = box_h_px / 2.0
    if offset_y_total >= mitad_alto_px:
        row_offset_idx = fila_inicio
        rem_y = offset_y_total - mitad_alto_px
    else:
        row_offset_idx = fila_inicio - 1
        rem_y = offset_y_total

    marker = AnchorMarker(
        col=col_offset_idx,
        colOff=pixels_to_EMU(rem_x),
        row=row_offset_idx,
        rowOff=pixels_to_EMU(rem_y)
    )
    size = XDRPositiveSize2D(cx=pixels_to_EMU(new_w), cy=pixels_to_EMU(new_h))
    xl_img.anchor = OneCellAnchor(_from=marker, ext=size)
    ws.add_image(xl_img)

def conservar_solo_logos_superiores(ws, fila_limite: int = 4):
    logos = []
    for img in ws._images:
        try:
            if hasattr(img.anchor, "_from") and img.anchor._from.row < fila_limite:
                logos.append(img)
        except Exception:
            pass
    ws._images = logos

def descombinar_rango_seguro(ws, min_row: int):
    rangos_a_quitar = [r for r in list(ws.merged_cells.ranges) if r.min_row >= min_row]
    for r in rangos_a_quitar:
        try:
            ws.unmerge_cells(str(r))
        except KeyError:
            if r in ws.merged_cells.ranges:
                ws.merged_cells.ranges.remove(r)

def escribir_celda_segura(ws, coord: str, valor):
    cell = ws[coord]
    for rng in ws.merged_cells.ranges:
        if cell.coordinate in rng:
            ws.cell(row=rng.min_row, column=rng.min_col, value=valor)
            return
    cell.value = valor

def calcular_ancho_caracteres_fila(ws, col_ini: str = "A", col_fin: str = "L", factor_fuente: float = 1.48) -> int:
    idx_ini = openpyxl.utils.column_index_from_string(col_ini)
    idx_fin = openpyxl.utils.column_index_from_string(col_fin)
    ancho_total_chars = 0.0
    for c_idx in range(idx_ini, idx_fin + 1):
        letra = openpyxl.utils.get_column_letter(c_idx)
        dim = ws.column_dimensions.get(letra)
        ancho_total_chars += dim.width if (dim and dim.width is not None) else 8.43
    return max(80, int(ancho_total_chars * factor_fuente))

def calcular_alto_fila_texto_real(texto: str, max_chars_linea: int, alto_linea: float = 8.4, minimo: float = 13.0, margen_extra: float = 3.0) -> float:
    if not texto:
        return minimo
    total_lineas = 0
    for parrafo in texto.split("\n"):
        palabras = parrafo.split(" ")
        linea_actual = 0
        lineas_parrafo = 1
        for palabra in palabras:
            largo = len(palabra)
            if linea_actual == 0:
                linea_actual = largo
            elif linea_actual + 1 + largo <= max_chars_linea:
                linea_actual += 1 + largo
            else:
                lineas_parrafo += 1
                linea_actual = largo
        total_lineas += lineas_parrafo
    return max(minimo, round(total_lineas * alto_linea + margen_extra, 1))

def ajustar_cantidad_fotos(fotos_lista: list[dict], objetivo_str: str) -> list[dict]:
    if not fotos_lista:
        return fotos_lista

    mapa_objetivo = {
        "6 fotos": 6,
        "10 fotos": 10,
        "14 fotos": 14,
        "20 fotos": 20,
        "26 fotos": 26,
        "30 fotos": 30,
        "34 fotos": 34,
        "40 fotos": 40,
        "46 fotos": 46,
        "50 fotos": 50,
    }
    meta = mapa_objetivo.get(objetivo_str, None)
    total_disp = len(fotos_lista)

    if meta is None:
        activas = sum(1 for f in fotos_lista if f.get("incluir", True))
        if activas < min(6, total_disp):
            meta = min(6, total_disp)
        elif activas > 50:
            meta = 50
        else:
            return fotos_lista

    meta_real = min(meta, total_disp)
    indices_prioritarios = [i for i, f in enumerate(fotos_lista) if f.get("incluir", True)]
    indices_secundarios = [i for i, f in enumerate(fotos_lista) if not f.get("incluir", True)]
    seleccion_final = set((indices_prioritarios + indices_secundarios)[:meta_real])

    for idx, f in enumerate(fotos_lista):
        f["incluir"] = idx in seleccion_final
    return fotos_lista

def cargar_archivos_desde_zip(zip_bytes: bytes):
    imagenes_dict = {}
    textos_internos = []
    rutas_validas = []
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as z:
        for name in sorted(z.namelist()):
            if "__MACOSX" in name or name.split("/")[-1].startswith("._") or name.endswith("/"):
                continue
            if name.lower().endswith((".txt", ".csv", ".json")):
                try:
                    textos_internos.append(f"Nota ({name}): " + z.read(name).decode("utf-8", errors="ignore"))
                except Exception:
                    pass
            elif name.lower().endswith((".jpg", ".jpeg", ".png", ".webp")):
                imagenes_dict[name] = z.read(name)
                rutas_validas.append(name)
    return imagenes_dict, textos_internos, rutas_validas

def cargar_archivos_desde_uploaders(archivos_subidos: list):
    imagenes_dict = {}
    textos_internos = []
    rutas_validas = []

    for up_file in archivos_subidos:
        nombre = up_file.name
        raw_bytes = up_file.read()

        if nombre.lower().endswith(".zip"):
            imgs_z, txts_z, rutas_z = cargar_archivos_desde_zip(raw_bytes)
            imagenes_dict.update(imgs_z)
            textos_internos.extend(txts_z)
            rutas_validas.extend(rutas_z)
        elif nombre.lower().endswith((".txt", ".csv", ".json")):
            try:
                textos_internos.append(f"Nota ({nombre}): " + raw_bytes.decode("utf-8", errors="ignore"))
            except Exception:
                pass
        elif nombre.lower().endswith((".jpg", ".jpeg", ".png", ".webp")):
            imagenes_dict[nombre] = raw_bytes
            rutas_validas.append(nombre)

    rutas_validas = list(dict.fromkeys(rutas_validas))
    return imagenes_dict, textos_internos, rutas_validas

def cargar_archivos_desde_carpeta(ruta_carpeta: str):
    imagenes_dict = {}
    textos_internos = []
    rutas_validas = []
    for root_dir, _, files in os.walk(ruta_carpeta):
        for fname in sorted(files):
            if fname.startswith("._"):
                continue
            full_path = os.path.join(root_dir, fname)
            rel_path = os.path.relpath(full_path, ruta_carpeta).replace("\\", "/")
            if fname.lower().endswith((".txt", ".csv", ".json")):
                try:
                    with open(full_path, "r", encoding="utf-8", errors="ignore") as f:
                        textos_internos.append(f"Nota ({rel_path}): " + f.read())
                except Exception:
                    pass
            elif fname.lower().endswith((".jpg", ".jpeg", ".png", ".webp")):
                try:
                    with open(full_path, "rb") as f:
                        imagenes_dict[rel_path] = f.read()
                    rutas_validas.append(rel_path)
                except Exception:
                    pass
    return imagenes_dict, textos_internos, rutas_validas

def generar_con_rotacion_multiclave(claves: list[str], modelo_pref: str, prompt_parts: list):
    if "rotacion_idx" not in st.session_state:
        st.session_state["rotacion_idx"] = 0

    start = st.session_state["rotacion_idx"] % len(claves)
    claves_rotadas = claves[start:] + claves[:start]
    st.session_state["rotacion_idx"] = (start + 1) % len(claves)

    modelos_orden = [modelo_pref]
    for m_respaldo in ["gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-3.5-flash-lite"]:
        if m_respaldo not in modelos_orden:
            modelos_orden.append(m_respaldo)

    ultimo_error = None
    for idx_k, api_k in enumerate(claves_rotadas):
        client = genai.Client(api_key=api_k)
        for modelo_actual in modelos_orden:
            for intento in range(2):
                try:
                    resp = client.models.generate_content(
                        model=modelo_actual,
                        contents=prompt_parts,
                        config=types.GenerateContentConfig(
                            response_mime_type="application/json",
                            response_schema=RespuestaCompleta,
                            temperature=0.15
                        )
                    )
                    if resp and resp.text:
                        return json.loads(resp.text), modelo_actual, idx_k + 1
                except Exception as e:
                    ultimo_error = e
                    err_str = str(e)
                    if "503" in err_str or "429" in err_str:
                        time.sleep(1.5 * (intento + 1))
                        continue
                    break
    raise RuntimeError(f"Todas las claves/modelos fallaron. Último detalle: {ultimo_error}")

def guardar_copia_en_raiz(nombre_archivo: str, contenido_bytes: bytes) -> str:
    carpeta_destino = st.session_state.get("carpeta_raiz_activa", "")
    if not carpeta_destino or not os.path.isdir(carpeta_destino):
        carpeta_destino = os.path.join(os.getcwd(), "SALIDA_F20")
        os.makedirs(carpeta_destino, exist_ok=True)
    ruta_final = os.path.join(carpeta_destino, nombre_archivo)
    with open(ruta_final, "wb") as f:
        f.write(contenido_bytes)
    return ruta_final

def buscar_ejecutable_libreoffice() -> str | None:
    soffice_bin = shutil.which("libreoffice") or shutil.which("soffice")
    if soffice_bin:
        return soffice_bin

    base_dir = os.path.dirname(os.path.abspath(__file__))
    cwd_dir = os.getcwd()
    rutas_posibles = [
        os.path.join(base_dir, "LibreOfficePortable", "App", "libreoffice", "program", "soffice.exe"),
        os.path.join(cwd_dir, "LibreOfficePortable", "App", "libreoffice", "program", "soffice.exe"),
        os.path.join(base_dir, "LibreOffice", "program", "soffice.exe"),
        os.path.join(cwd_dir, "LibreOffice", "program", "soffice.exe"),
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for r in rutas_posibles:
        if os.path.exists(r):
            return r
    return None

# --- INTERFAZ DE CARGA (IMÁGENES / ZIP O CARPETA LOCAL) ---
col_modo, col_opt = st.columns([2, 1])
with col_modo:
    modo_origen = st.radio(
        "📂 Origen de las evidencias:",
        ["Subir Imágenes y/o .ZIP (Nube / Local)", "Examinar carpeta local (Solo en PC)"],
        horizontal=True
    )

with col_opt:
    opciones_cantidad = [
        "6 fotos",
        "10 fotos",
        "14 fotos",
        "20 fotos",
        "26 fotos",
        "30 fotos",
        "34 fotos",
        "40 fotos",
        "46 fotos",
        "50 fotos",
        "Automático (6 a 50 según el trabajo)"
    ]
    cantidad_elegida = st.selectbox(
        "📸 Cantidad de fotos a incluir:",
        opciones_cantidad,
        index=2
    )

uploaded_files = None
ruta_carpeta_local = ""

if modo_origen == "Subir Imágenes y/o .ZIP (Nube / Local)":
    uploaded_files = st.file_uploader(
        "Sube una o varias imágenes (.JPG, .PNG, .WEBP), notas (.TXT) y/o archivos .ZIP de la intervención:",
        type=["zip", "jpg", "jpeg", "png", "webp", "txt", "csv", "json"],
        accept_multiple_files=True
    )
else:
    if "ruta_carpeta_pc" not in st.session_state:
        st.session_state["ruta_carpeta_pc"] = ""

    c_ruta, c_btn_exp = st.columns([4, 1])
    with c_btn_exp:
        st.write("")
        st.write("")
        if st.button("📁 Elegir carpeta...", use_container_width=True):
            elegida = seleccionar_carpeta_dialogo()
            if elegida:
                st.session_state["ruta_carpeta_pc"] = elegida
            else:
                st.toast("No se abrió el explorador (si estás en servidor web, usa el modo de subida).", icon="ℹ️")
    with c_ruta:
        ruta_carpeta_local = st.text_input(
            "Ruta de la carpeta en tu PC (ej. D:\\TRABAJOS\\SITIO_01):",
            key="ruta_carpeta_pc"
        )

# --- OPCIÓN DE LISTA MANUAL DE TRABAJOS REALIZADOS ---
usar_lista_trabajos = st.checkbox(
    "📝 Especificar lista de trabajos realizados (si se deja desmarcado, el sistema detecta automáticamente qué trabajos se realizaron)",
    value=False
)
lista_trabajos_manual = ""
if usar_lista_trabajos:
    lista_trabajos_manual = st.text_area(
        "Escribe o pega aquí la lista de trabajos/partidas ejecutadas:",
        height=110,
        placeholder="Ejemplo:\n- Suministro e instalación de cable de bajada de cobre 50mm2\n- Instalación de barra equipotencial en base de torre\n- Mantenimiento y ajuste de pozo a tierra\n- Limpieza y desbroce de perímetro"
    )

listo_para_analizar = (bool(uploaded_files)) or (bool(ruta_carpeta_local.strip()) and os.path.isdir(ruta_carpeta_local.strip()))

if listo_para_analizar and st.button("🚀 Analizar Evidencias y Autocompletar Todo", type="primary"):
    if not lista_claves:
        st.error("❌ Por favor, ingresa al menos una Gemini API Key en el cuadro superior antes de continuar.")
        st.stop()

    with st.spinner("Extrayendo metadatos, leyendo Timestamp Camera y redactando informe técnico..."):
        if uploaded_files:
            nombre_origen = uploaded_files[0].name if len(uploaded_files) == 1 else f"Lote_{len(uploaded_files)}_archivos"
            imagenes_dict, textos_internos, rutas_validas = cargar_archivos_desde_uploaders(uploaded_files)
            st.session_state["carpeta_raiz_activa"] = ""
        else:
            carpeta_limpia = ruta_carpeta_local.strip()
            nombre_origen = os.path.basename(os.path.normpath(carpeta_limpia))
            imagenes_dict, textos_internos, rutas_validas = cargar_archivos_desde_carpeta(carpeta_limpia)
            st.session_state["carpeta_raiz_activa"] = carpeta_limpia

        if not rutas_validas:
            st.error("❌ No se encontraron imágenes (.jpg, .png, .webp) en los archivos seleccionados.")
            st.stop()

        instruccion_cant = (
            f"SELECCIONA EXACTAMENTE {cantidad_elegida.upper()} (o el total disponible si hay menos) distribuidas equilibradamente en los 7 bloques "
            if cantidad_elegida != "Automático (6 a 50 según el trabajo)"
            else "SELECCIONA ENTRE 6 Y 50 FOTOS PUNTUALES según la complejidad del trabajo distribuidas en los 7 bloques "
        )

        if usar_lista_trabajos and lista_trabajos_manual.strip():
            bloque_actividad = (
                "LISTA OBLIGATORIA DE TRABAJOS REALIZADOS PROPORCIONADA POR EL USUARIO:\n"
                f"{lista_trabajos_manual.strip()}\n"
                "INSTRUCCIÓN CRÍTICA DE SELECCIÓN: Debes escoger prioritariamente las fotografías que evidencien cada uno de los trabajos/actividades listados arriba (antes, durante el proceso y resultado final instalado) y redactar la Sección V detallando exactamente esos trabajos."
            )
        else:
            bloque_actividad = (
                "DETECCIÓN AUTOMÁTICA DE TRABAJOS: Observa detenidamente todas las fotografías y notas internas para identificar qué trabajos técnicos de telecomunicaciones se ejecutaron en el sitio (ej. suministro e instalación de aterramiento, cable de bajada, barras equipotenciales, mantenimiento preventivo/correctivo, limpieza, pintura, equipos, etc.). Selecciona las fotos que mejor evidencien cada actividad detectada y redacta la Sección V acorde a los trabajos reales observados."
            )

        prompt_parts = [
            f"Actúa como un Ingeniero Especialista Senior en Infraestructura de Telecomunicaciones y Sistemas de Puesta a Tierra. "
            f"Nombre de la carpeta/archivo de intervención: '{nombre_origen}'. "
            f"{bloque_actividad} "
            "1) DETECTA AUTOMÁTICAMENTE desde el nombre del archivo/carpeta, notas internas, metadatos EXIF y marcas de agua de Timestamp Camera: "
            "Nombre del Sitio, Código Siterra, Dirección y Coordenadas, Distrito, Provincia, Departamento, Tipo de Torre, Altura, Tipo de Sitio, Ticket, "
            "Fecha Inicio (foto más antigua), Fecha Término (foto más reciente), Horas y Días de ejecución. Si algún dato no aparece, pon '[COMPLETAR]'. "
            f"2) {instruccion_cant} y devuelve TODAS las fotos ordenadas por relevancia técnica en los 7 bloques: "
            "1=Panorámica del Site, 2=Site General, 3=Equipos, 4=Antes, 5=Proceso de Instalación/Ejecución, "
            "6=Después (Trabajos y Componentes Instalados), 7=Finales Panorámicas. "
            "Marca incluir=True en las mejores fotos de cada bloque hasta cumplir la cantidad solicitada y incluir=False en repetidas o secundarias. "
            "Cuando 2 fotos complementen una misma partida o detalle técnico (ej. crimpeado + termocontraíble, detalle de barra + conexión), marca combinar_con_siguiente=True en la primera. "
            "Asigna códigos numéricos correlativos por bloque (1.01, 1.02, 2.01...) y descripciones técnicas en MAYÚSCULAS. "
            "3) REDACTA LA SECCIÓN V CON ALTO NIVEL TÉCNICO DE INGENIERÍA DE CAMPO EN MAYÚSCULAS (sin textos genéricos ni cortos): "
            "- v1_lineas (3 párrafos extensos y detallados): "
            "  Párrafo 1 (ANTECEDENTES E INSPECCIÓN INICIAL): Detallar estado encontrado de la estructura e instalaciones existentes antes de la intervención. "
            "  Párrafo 2 (ACCIONES CORRECTIVAS Y EJECUCIÓN TÉCNICA): Detallar paso a paso los trabajos ejecutados en campo, materiales, herramientas, fijaciones, conexiones y acabados técnicos. "
            "  Párrafo 3 (VERIFICACIÓN Y RESULTADOS): Detallar inspección mecánica, pruebas de continuidad/operatividad, limpieza del área intervenida y conformidad final. "
            "- v2_lineas (3 párrafos técnicos de ACCIONES PREVENTIVAS FUTURAS): Recomendaciones periódicas de inspección mecánica, limpieza/protección anticorrosiva y mediciones técnicas normativas."
        ]

        for name in rutas_validas:
            raw = imagenes_dict[name]
            pil_img = Image.open(io.BytesIO(raw))
            exif_str = extraer_exif_basico(pil_img)

            img = ImageOps.exif_transpose(pil_img)
            img.thumbnail((340, 340))
            buf = io.BytesIO()
            img.convert("RGB").save(buf, format="JPEG", quality=48)

            prompt_parts.append(f"Archivo: {name} | Metadatos EXIF: {exif_str}")
            prompt_parts.append(types.Part.from_bytes(data=buf.getvalue(), mime_type="image/jpeg"))

        if textos_internos:
            prompt_parts.append("Archivos de texto encontrados:\n" + "\n".join(textos_internos))

        st.session_state["imagenes_dict"] = imagenes_dict

        try:
            resultado_json, modelo_usado, clave_usada = generar_con_rotacion_multiclave(
                lista_claves, modelo_principal, prompt_parts
            )
            fotos_ia = resultado_json.get("fotos", [])

            existentes = {f.get("archivo", "").replace("\\", "/").split("/")[-1].lower() for f in fotos_ia}
            for r in rutas_validas:
                if r.replace("\\", "/").split("/")[-1].lower() not in existentes:
                    fotos_ia.append({
                        "incluir": False,
                        "archivo": r,
                        "bloque": 5,
                        "codigo": "5.99",
                        "descripcion": "EVIDENCIA ADICIONAL DE TRABAJOS EN CAMPO",
                        "combinar_con_siguiente": False
                    })

            resultado_json["fotos"] = ajustar_cantidad_fotos(fotos_ia, cantidad_elegida)
            st.session_state["resultado"] = resultado_json
            st.session_state["ultima_cantidad_aplicada"] = cantidad_elegida
            st.session_state["info_ejecucion"] = f"Procesado con {modelo_usado} (Clave #{clave_usada})"
            st.session_state.pop("excel_listo", None)
            st.session_state.pop("pdf_listo", None)
            st.session_state.pop("paginas_preview", None)
        except Exception as e:
            st.error(f"Detalle del error de API: {e}")
            st.stop()

# --- CONSTRUCCIÓN DE EXCEL Y PDF ---
def construir_excel_bytes(
    sitio, siterra, ticket, direccion, distrito, provincia, departamento,
    t_torre, altura, t_sitio, f_inicio, f_termino, dias, h_apertura, h_cierre,
    editar_prov, prov_c9, prov_h9, prov_c10, prov_h10, prov_k10,
    v1_edit, v2_edit, fotos_editadas, imagenes_dict
) -> bytes:
    wb = openpyxl.load_workbook("plantilla_f20.xlsx")
    ws = wb.active

    conservar_solo_logos_superiores(ws, fila_limite=4)
    ws.title = f"F20 - {sitio}"[:31]

    # Sección I y III: Datos del sitio
    escribir_celda_segura(ws, "C4", sitio)
    escribir_celda_segura(ws, "J4", siterra)
    escribir_celda_segura(ws, "C5", direccion)
    escribir_celda_segura(ws, "C6", distrito)
    escribir_celda_segura(ws, "G6", provincia)
    escribir_celda_segura(ws, "J6", departamento)
    escribir_celda_segura(ws, "C7", t_torre)
    escribir_celda_segura(ws, "G7", altura)
    escribir_celda_segura(ws, "J7", t_sitio)

    # Sección II: Solo sobrescribir si el usuario activó la edición
    if editar_prov:
        escribir_celda_segura(ws, "C9", prov_c9)
        escribir_celda_segura(ws, "H9", prov_h9)
        escribir_celda_segura(ws, "C10", prov_c10)
        escribir_celda_segura(ws, "H10", prov_h10)
        escribir_celda_segura(ws, "K10", prov_k10)

    # Sección IV: Fechas y ticket
    escribir_celda_segura(ws, "D12", f_inicio)
    escribir_celda_segura(ws, "H12", ticket)
    escribir_celda_segura(ws, "J12", h_apertura)
    escribir_celda_segura(ws, "L12", h_cierre)
    escribir_celda_segura(ws, "D14", f_inicio)
    escribir_celda_segura(ws, "H14", f_termino)
    escribir_celda_segura(ws, "J14", dias)

    font_seccion_v = Font(name="Calibri", size=6, bold=True)
    max_chars_seccion_v = calcular_ancho_caracteres_fila(ws, "A", "L", factor_fuente=1.48)

    lineas_v1 = [l.strip().upper() for l in v1_edit.split("\n") if l.strip()]
    for idx in range(3):
        fila = 17 + idx
        txt = lineas_v1[idx] if idx < len(lineas_v1) else ""
        if f"A{fila}:L{fila}" not in [str(r) for r in ws.merged_cells.ranges]:
            try:
                ws.merge_cells(f"A{fila}:L{fila}")
            except Exception:
                pass
        escribir_celda_segura(ws, f"A{fila}", txt)
        ws[f"A{fila}"].font = font_seccion_v
        ws[f"A{fila}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[fila].height = calcular_alto_fila_texto_real(
            txt, max_chars_linea=max_chars_seccion_v, alto_linea=8.4, minimo=13.0, margen_extra=3.0
        )

    lineas_v2 = [l.strip().upper() for l in v2_edit.split("\n") if l.strip()]
    for idx in range(3):
        fila = 21 + idx
        txt = lineas_v2[idx] if idx < len(lineas_v2) else ""
        if f"A{fila}:L{fila}" not in [str(r) for r in ws.merged_cells.ranges]:
            try:
                ws.merge_cells(f"A{fila}:L{fila}")
            except Exception:
                pass
        escribir_celda_segura(ws, f"A{fila}", txt)
        ws[f"A{fila}"].font = font_seccion_v
        ws[f"A{fila}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[fila].height = calcular_alto_fila_texto_real(
            txt, max_chars_linea=max_chars_seccion_v, alto_linea=8.4, minimo=13.0, margen_extra=3.0
        )

    fotos_filtradas = sorted(
        [dict(f) for f in fotos_editadas if f.get("incluir", True)],
        key=lambda x: int(x.get("bloque", 5))
    )
    fotos_reserva = sorted(
        [dict(f) for f in fotos_editadas if not f.get("incluir", True)],
        key=lambda x: int(x.get("bloque", 5))
    )

    cuadros = []
    i = 0
    while i < len(fotos_filtradas):
        actual = fotos_filtradas[i]
        desc_actual = str(actual.get("descripcion", "")).strip().upper()
        bloque_actual = int(actual.get("bloque", 5))
        if actual.get("combinar_con_siguiente") and i + 1 < len(fotos_filtradas):
            siguiente = fotos_filtradas[i + 1]
            cuadros.append({
                "bloque": bloque_actual,
                "descripcion": desc_actual,
                "archivos": [actual["archivo"], siguiente["archivo"]]
            })
            i += 2
        else:
            cuadros.append({
                "bloque": bloque_actual,
                "descripcion": desc_actual,
                "archivos": [actual["archivo"]]
            })
            i += 1

    if len(cuadros) % 2 != 0:
        if fotos_reserva:
            extra = fotos_reserva[0]
            cuadros.append({
                "bloque": int(extra.get("bloque", 7)),
                "descripcion": str(extra.get("descripcion", "VISTA PANORÁMICA ADICIONAL DEL SITIO")).strip().upper(),
                "archivos": [extra["archivo"]]
            })
        elif len(cuadros) >= 2 and len(cuadros[-1]["archivos"]) == 1 and len(cuadros[-2]["archivos"]) == 1:
            penultimo = cuadros.pop(-2)
            ultimo = cuadros.pop(-1)
            cuadros.append({
                "bloque": penultimo["bloque"],
                "descripcion": f"{penultimo['descripcion']} / {ultimo['descripcion']}",
                "archivos": [penultimo["archivos"][0], ultimo["archivos"][0]]
            })

    cuadros.sort(key=lambda x: x["bloque"])
    contadores_bloque = {}
    for c in cuadros:
        b = c["bloque"]
        contadores_bloque[b] = contadores_bloque.get(b, 0) + 1
        c["codigo"] = f"{b}.{contadores_bloque[b]:02d}"

    descombinar_rango_seguro(ws, min_row=27)
    if ws.max_row >= 27:
        ws.delete_rows(27, ws.max_row - 26)

    thin = Side(border_style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill_header_item = PatternFill(start_color="B4C6E7", end_color="B4C6E7", fill_type="solid")
    fill_item = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_rojo = PatternFill(start_color="C00000", end_color="C00000", fill_type="solid")
    font_rojo_header = Font(name="Calibri", size=7, bold=True, color="FFFFFF")
    font_item_6 = Font(name="Calibri", size=6, bold=True)
    font_desc_6 = Font(name="Calibri", size=6, bold=True)

    ws.row_breaks = RowBreak()

    alto_encabezado_pts = sum((ws.row_dimensions[r].height or 16.0) for r in range(1, 27))
    ALTO_FILA_IMG = 95.0
    ALTO_BLOQUE_IMG = ALTO_FILA_IMG * 2.0
    ALTO_FILA_SUBHEADER = 12.0
    ALTO_FILA_DESC = 20.0
    ALTO_SEPARADOR = 5.0
    ALTO_TARJETA_COMPLETA = ALTO_BLOQUE_IMG + ALTO_FILA_SUBHEADER + ALTO_FILA_DESC + ALTO_SEPARADOR

    espacio_disponible_pag1 = 745.0 - alto_encabezado_pts
    filas_fotos_pag1 = 2 if espacio_disponible_pag1 >= (ALTO_TARJETA_COMPLETA * 2) else 1

    fila_actual = 27
    total_filas_fotos = math.ceil(len(cuadros) / 2)
    cols_con_borde = [1, 2, 3, 4, 5, 7, 8, 9, 10, 11, 12]

    for num_fila_foto, idx in enumerate(range(0, len(cuadros), 2)):
        if num_fila_foto == filas_fotos_pag1 or (
            num_fila_foto > filas_fotos_pag1 and (num_fila_foto - filas_fotos_pag1) % 3 == 0
        ):
            ws.row_breaks.append(Break(id=fila_actual - 1))

        par = cuadros[idx:idx+2]
        ws.row_dimensions[fila_actual].height = ALTO_FILA_IMG
        ws.row_dimensions[fila_actual + 1].height = ALTO_FILA_IMG
        ws.row_dimensions[fila_actual + 2].height = ALTO_FILA_SUBHEADER
        ws.row_dimensions[fila_actual + 3].height = ALTO_FILA_DESC

        configs_lados = [
            ("A", "B", "E", ["A", "B", "C", "D", "E"]),
            ("G", "H", "L", ["G", "H", "I", "J", "K", "L"])
        ]

        for lado in range(2):
            col_item, col_desc_ini, col_desc_fin, cols_bloque = configs_lados[lado]
            ws.merge_cells(f"{col_item}{fila_actual}:{col_desc_fin}{fila_actual+1}")

            if lado < len(par):
                cuadro = par[lado]
                fila_sub = fila_actual + 2
                fila_desc = fila_actual + 3

                ws[f"{col_item}{fila_sub}"] = "ÍTEM"
                ws[f"{col_item}{fila_sub}"].fill = fill_header_item
                ws[f"{col_item}{fila_sub}"].font = font_item_6
                ws[f"{col_item}{fila_sub}"].alignment = Alignment(horizontal="center", vertical="center")

                ws[f"{col_desc_ini}{fila_sub}"] = "PARTIDA"
                ws[f"{col_desc_ini}{fila_sub}"].fill = fill_header_item
                ws[f"{col_desc_ini}{fila_sub}"].font = font_item_6
                ws[f"{col_desc_ini}{fila_sub}"].alignment = Alignment(horizontal="center", vertical="center")
                ws.merge_cells(f"{col_desc_ini}{fila_sub}:{col_desc_fin}{fila_sub}")

                ws[f"{col_item}{fila_desc}"] = cuadro["codigo"]
                ws[f"{col_item}{fila_desc}"].fill = fill_item
                ws[f"{col_item}{fila_desc}"].font = font_item_6
                ws[f"{col_item}{fila_desc}"].alignment = Alignment(horizontal="center", vertical="center")

                ws[f"{col_desc_ini}{fila_desc}"] = cuadro["descripcion"]
                ws[f"{col_desc_ini}{fila_desc}"].fill = fill_item
                ws[f"{col_desc_ini}{fila_desc}"].font = font_desc_6
                ws[f"{col_desc_ini}{fila_desc}"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                ws.merge_cells(f"{col_desc_ini}{fila_desc}:{col_desc_fin}{fila_desc}")

                imgs_pil = []
                for arch in cuadro["archivos"]:
                    raw_img = buscar_imagen_en_dict(arch, imagenes_dict)
                    if raw_img:
                        im = ImageOps.exif_transpose(Image.open(io.BytesIO(raw_img))).convert("RGB")
                        imgs_pil.append(im)

                if imgs_pil:
                    if len(imgs_pil) == 2:
                        h_target = 600
                        r1 = imgs_pil[0].resize((int(imgs_pil[0].width * h_target / imgs_pil[0].height), h_target))
                        r2 = imgs_pil[1].resize((int(imgs_pil[1].width * h_target / imgs_pil[1].height), h_target))
                        final_im = Image.new("RGB", (r1.width + r2.width + 20, h_target), (255, 255, 255))
                        final_im.paste(r1, (0, 0))
                        final_im.paste(r2, (r1.width + 20, 0))
                    else:
                        final_im = imgs_pil[0]

                    comp_buf = io.BytesIO()
                    final_im.save(comp_buf, format="JPEG", quality=90)
                    insertar_imagen_centrada(
                        ws,
                        comp_buf.getvalue(),
                        cols_bloque,
                        fila_actual,
                        ALTO_BLOQUE_IMG,
                        margen_px=16
                    )
            else:
                ws.merge_cells(f"{col_item}{fila_actual+2}:{col_desc_fin}{fila_actual+2}")
                ws.merge_cells(f"{col_item}{fila_actual+3}:{col_desc_fin}{fila_actual+3}")

        for r in range(fila_actual, fila_actual + 4):
            for c in cols_con_borde:
                ws.cell(row=r, column=c).border = border_all

        fila_sep = fila_actual + 4
        ws.row_dimensions[fila_sep].height = ALTO_SEPARADOR
        fila_actual += 5

    if total_filas_fotos <= filas_fotos_pag1:
        filas_en_ultima_pag = total_filas_fotos
        cabe_firma_en_ultima_pag = (filas_en_ultima_pag < filas_fotos_pag1) or (
            espacio_disponible_pag1 >= (ALTO_TARJETA_COMPLETA * filas_en_ultima_pag + 54.0)
        )
    else:
        filas_en_ultima_pag = (total_filas_fotos - filas_fotos_pag1) % 3 or 3
        cabe_firma_en_ultima_pag = (filas_en_ultima_pag <= 2)

    fila_fin_impresion = fila_actual - 1

    if cabe_firma_en_ultima_pag:
        contratista_val = prov_c9 if editar_prov else (ws["C9"].value or "")
        responsable_val = prov_h10 if editar_prov else (ws["H10"].value or "")

        ws.row_dimensions[fila_actual].height = 15
        ws[f"A{fila_actual}"] = f"ELABORADO POR (CONTRATISTA - {contratista_val})"
        ws[f"G{fila_actual}"] = "CONFORMIDAD / SUPERVISIÓN"
        ws[f"A{fila_actual}"].fill = fill_rojo
        ws[f"G{fila_actual}"].fill = fill_rojo
        ws[f"A{fila_actual}"].font = font_rojo_header
        ws[f"G{fila_actual}"].font = font_rojo_header
        ws[f"A{fila_actual}"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"G{fila_actual}"].alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(f"A{fila_actual}:E{fila_actual}")
        ws.merge_cells(f"G{fila_actual}:L{fila_actual}")

        ws.row_dimensions[fila_actual + 1].height = 34
        ws[f"A{fila_actual+1}"] = f"________________________________________\n{responsable_val}\n{contratista_val}"
        ws[f"G{fila_actual+1}"] = "________________________________________\nSUPERVISOR / CLIENTE\nFIRMA Y SELLO"
        ws[f"A{fila_actual+1}"].font = Font(name="Calibri", size=6, bold=False)
        ws[f"G{fila_actual+1}"].font = Font(name="Calibri", size=6, bold=False)
        ws[f"A{fila_actual+1}"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws[f"G{fila_actual+1}"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.merge_cells(f"A{fila_actual+1}:E{fila_actual+1}")
        ws.merge_cells(f"G{fila_actual+1}:L{fila_actual+1}")

        for r in [fila_actual, fila_actual + 1]:
            for c in cols_con_borde:
                ws.cell(row=r, column=c).border = border_all

        fila_fin_impresion = fila_actual + 1

    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_margins.left = 0.20
    ws.page_margins.right = 0.20
    ws.page_margins.top = 0.22
    ws.page_margins.bottom = 0.22
    ws.page_margins.header = 0.08
    ws.page_margins.footer = 0.08
    ws.print_options.horizontalCentered = True
    ws.print_area = f"A1:L{fila_fin_impresion}"

    excel_out = io.BytesIO()
    wb.save(excel_out)
    return excel_out.getvalue()

def convertir_excel_a_pdf(excel_bytes: bytes) -> bytes | None:
    soffice_bin = buscar_ejecutable_libreoffice()
    if not soffice_bin:
        st.error(
            "❌ No se encontró LibreOffice en el sistema ni en la carpeta `LibreOfficePortable`.\n\n"
            "**Solución definitiva:** Ejecuta `1_instalar_libreoffice.bat` (o instala LibreOffice con "
            "`winget install --id TheDocumentFoundation.LibreOffice -e`) y vuelve a presionar el botón."
        )
        return None

    tmpdir = tempfile.mkdtemp(prefix="f20_pdf_")
    xlsx_path = os.path.abspath(os.path.join(tmpdir, "reporte.xlsx"))
    pdf_path = os.path.abspath(os.path.join(tmpdir, "reporte.pdf"))

    try:
        with open(xlsx_path, "wb") as f:
            f.write(excel_bytes)

        cmd = [
            soffice_bin,
            "--headless",
            "--nologo",
            "--nofirststartwizard",
            "--convert-to", "pdf",
            "--outdir", tmpdir,
            xlsx_path
        ]
        if os.name != "nt":
            user_profile = os.path.join(tmpdir, "lo_profile")
            cmd.insert(1, f"-env:UserInstallation=file://{user_profile}")

        res = subprocess.run(cmd, capture_output=True, text=True, timeout=90)
        if os.path.exists(pdf_path):
            with open(pdf_path, "rb") as f:
                return f.read()
        else:
            st.error(f"❌ LibreOffice no pudo generar el PDF.\nDetalle: {res.stderr or res.stdout}")
            return None
    except Exception as e:
        st.error(f"❌ Error ejecutando LibreOffice: {e}")
        return None
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)

def renderizar_vista_previa_pdf(pdf_bytes: bytes, zoom: float = 1.8) -> list[bytes]:
    paginas_img = []
    try:
        import fitz  # PyMuPDF
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        mat = fitz.Matrix(zoom, zoom)
        for page in doc:
            pix = page.get_pixmap(matrix=mat, alpha=False)
            paginas_img.append(pix.tobytes("png"))
        doc.close()
    except Exception as e:
        st.warning(f"⚠️ No se pudo renderizar la vista previa visual ({e}). Instala 'pymupdf' (pip install pymupdf) para ver las hojas aquí.")
    return paginas_img

# --- EDICIÓN Y EXPORTACIÓN ---
if "resultado" in st.session_state:
    res = st.session_state["resultado"]
    ds = res["datos_sitio"]

    if st.session_state.get("ultima_cantidad_aplicada") != cantidad_elegida:
        res["fotos"] = ajustar_cantidad_fotos(res["fotos"], cantidad_elegida)
        st.session_state["ultima_cantidad_aplicada"] = cantidad_elegida

    info_extra = st.session_state.get("info_ejecucion", "")
    st.success(f"✅ Datos técnicos extraídos ({info_extra}). Revisa o ajusta cualquier campo antes de exportar:")

    with st.expander("📋 Sección I, III y IV: Datos Detectados del Sitio y Fechas (Editable)", expanded=True):
        c1, c2, c3 = st.columns(3)
        sitio = c1.text_input("Nombre del Sitio", ds["nombre_sitio"])
        siterra = c2.text_input("Código Siterra", ds["codigo_siterra"])
        ticket = c3.text_input("N° Ticket Atención", ds["ticket_atencion"])

        direccion = st.text_input("Dirección y Coordenadas", ds["direccion_coordenadas"])

        c4, c5, c6 = st.columns(3)
        distrito = c4.text_input("Distrito", ds["distrito"])
        provincia = c5.text_input("Provincia", ds["provincia"])
        departamento = c6.text_input("Departamento", ds["departamento"])

        c7, c8, c9 = st.columns(3)
        t_torre = c7.text_input("Tipo de Torre", ds["tipo_torre"])
        altura = c8.text_input("Altura Torre", ds["altura_torre"])
        t_sitio = c9.text_input("Tipo de Sitio", ds["tipo_sitio"])

        c10, c11, c12, c13, c14 = st.columns(5)
        f_inicio = c10.text_input("Fecha Inicio", ds["fecha_inicio"])
        f_termino = c11.text_input("Fecha Término", ds["fecha_termino"])
        dias = c12.number_input("Días Ejecución", value=max(1, int(ds["dias_ejecucion"])), min_value=1)
        h_apertura = c13.text_input("Hora Apertura", ds["hora_apertura"])
        h_cierre = c14.text_input("Hora Cierre", ds["hora_cierre"])

    with st.expander("🏢 Sección II: Datos del Proveedor / Contratista", expanded=False):
        editar_prov = st.checkbox(
            "✏️ Activar edición de datos de Proveedor / Contratista",
            value=False,
            help="Si está desmarcado, se mantienen intactos los datos fijos de tu plantilla base."
        )
        p1, p2 = st.columns(2)
        prov_c9 = p1.text_input("Empresa Contratista (C9)", datos_prov_base["c9"], disabled=not editar_prov)
        prov_h9 = p2.text_input("RUC / Código Proveedor (H9)", datos_prov_base["h9"], disabled=not editar_prov)

        p3, p4, p5 = st.columns(3)
        prov_c10 = p3.text_input("Supervisor / Contacto (C10)", datos_prov_base["c10"], disabled=not editar_prov)
        prov_h10 = p4.text_input("Responsable de Campo / Firma (H10)", datos_prov_base["h10"], disabled=not editar_prov)
        prov_k10 = p5.text_input("Teléfono / Correo (K10)", datos_prov_base["k10"], disabled=not editar_prov)

    st.subheader("📝 Sección V: Redacción Técnica de Ingeniería (Editable)")
    v1_edit = st.text_area("V1. Antecedentes y Acciones Correctivas (3 párrafos técnicos)", "\n".join(res["v1_lineas"]), height=180)
    v2_edit = st.text_area("V2. Acciones Preventivas Futuras (3 párrafos técnicos)", "\n".join(res["v2_lineas"]), height=140)

    st.subheader("🖼️ Sección VI: Selección de Fotografías")
    total_disponibles = len(res["fotos"])
    st.caption(f"Total de fotografías encontradas: **{total_disponibles}**. Puedes marcar/desmarcar la casilla **incluir** o cambiar el selector superior (**{cantidad_elegida}**).")

    fotos_editadas = st.data_editor(
        res["fotos"],
        column_order=["incluir", "bloque", "codigo", "descripcion", "combinar_con_siguiente", "archivo"],
        num_rows="dynamic",
        use_container_width=True
    )

    seleccionadas_final = sum(1 for f in fotos_editadas if f.get("incluir", True))
    st.info(f"📸 Se incluirán **{seleccionadas_final} fotografías** centradas con margen interno de 16 px.")

    nombre_base_limpio = re.sub(r'[\\/*?:"<>|]', "_", f"F20_{siterra}_{sitio.replace(' ', '_')}")

    st.divider()
    st.subheader("👁️ Vista Previa del Informe F20 y Descarga")

    if st.button("👁️ Generar Vista Previa Tal Cual (y preparar Excel / PDF)", type="primary", use_container_width=True):
        try:
            with st.spinner("Construyendo documento F20 y renderizando vista previa exacta..."):
                excel_bytes = construir_excel_bytes(
                    sitio, siterra, ticket, direccion, distrito, provincia, departamento,
                    t_torre, altura, t_sitio, f_inicio, f_termino, dias, h_apertura, h_cierre,
                    editar_prov, prov_c9, prov_h9, prov_c10, prov_h10, prov_k10,
                    v1_edit, v2_edit, fotos_editadas, st.session_state["imagenes_dict"]
                )
                nombre_xlsx = f"{nombre_base_limpio}.xlsx"
                ruta_copia_xlsx = guardar_copia_en_raiz(nombre_xlsx, excel_bytes)
                st.session_state["excel_listo"] = excel_bytes
                st.session_state["nombre_xlsx"] = nombre_xlsx
                st.session_state["ruta_copia_xlsx"] = ruta_copia_xlsx

                pdf_bytes = convertir_excel_a_pdf(excel_bytes)
                if pdf_bytes:
                    nombre_pdf = f"{nombre_base_limpio}.pdf"
                    ruta_copia_pdf = guardar_copia_en_raiz(nombre_pdf, pdf_bytes)
                    st.session_state["pdf_listo"] = pdf_bytes
                    st.session_state["nombre_pdf"] = nombre_pdf
                    st.session_state["ruta_copia_pdf"] = ruta_copia_pdf
                    st.session_state["paginas_preview"] = renderizar_vista_previa_pdf(pdf_bytes)
                else:
                    st.session_state.pop("pdf_listo", None)
                    st.session_state.pop("paginas_preview", None)
        except Exception as e:
            st.error(f"❌ Error al generar el documento: {e}")

    if "excel_listo" in st.session_state or "pdf_listo" in st.session_state:
        col_dl1, col_dl2 = st.columns(2)
        with col_dl1:
            if "excel_listo" in st.session_state:
                st.success(f"💾 Copia Excel guardada en: `{st.session_state['ruta_copia_xlsx']}`")
                st.download_button(
                    label=f"⬇️ Descargar Excel ({st.session_state['nombre_xlsx']})",
                    data=st.session_state["excel_listo"],
                    file_name=st.session_state["nombre_xlsx"],
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
        with col_dl2:
            if "pdf_listo" in st.session_state:
                st.success(f"💾 Copia PDF guardada en: `{st.session_state['ruta_copia_pdf']}`")
                st.download_button(
                    label=f"⬇️ Descargar PDF ({st.session_state['nombre_pdf']})",
                    data=st.session_state["pdf_listo"],
                    file_name=st.session_state["nombre_pdf"],
                    mime="application/pdf",
                    use_container_width=True
                )

    if st.session_state.get("paginas_preview"):
        paginas = st.session_state["paginas_preview"]
        with st.expander(f"📄 Vista Previa del Documento ({len(paginas)} página(s) A4)", expanded=True):
            for idx_p, img_pag in enumerate(paginas, start=1):
                st.caption(f"Página {idx_p} de {len(paginas)}")
                st.image(img_pag, use_container_width=True)
                if idx_p < len(paginas):
                    st.divider()
