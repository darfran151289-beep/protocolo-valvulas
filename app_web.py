from io import BytesIO
import os
from pathlib import Path
import subprocess
import tempfile

import docx
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches
import streamlit as st

CARPETA = Path(__file__).resolve().parent
ARCHIVO_BASE = CARPETA / "base.docx"

MARCA_CHECK = "✓"
TEXTO_NA = "No aplica"
NUM_OBS_OPCIONALES = 5

ITEMS_CHECKLIST = [
    (
        1,
        (
            "Verificación de las válvulas instaladas en piping contra planos de"
            " interfaz mecánica, con foco en el TAG, Tamaño y Modelo."
        ),
    ),
    (
        2,
        (
            "Verificación del estado general de la válvula, se debe verificar"
            " que tanto la válvula como el actuador no han sido dañados durante"
            " las labores de traslado a sitio desde la bodega de proyecto y"
            " durante el montaje."
        ),
    ),
    (
        3,
        (
            "Verificación de la hoja de registro de torque realizado por el"
            " personal de montaje para unir la brida de la válvula con el piping"
            " el cual debe estar de acuerdo con lo consignado en el manual IOM."
        ),
    ),
    (
        4,
        (
            "Verificar que la lubricación de las partes blandas de cada válvula"
            " haya sido realizada utilizando Molykote 111."
        ),
    ),
    (
        5,
        (
            "Verificación del cableado punto a punto de acuerdo contra ingeniería"
            " aprobada."
        ),
    ),
    (
        6,
        (
            "Verificación del cableado, marcas colores, terminal, estado"
            " general, realizado desde JB, RIO o Sala de control hacia el"
            " actuador."
        ),
    ),
    (
        7,
        (
            "Verificar que la alimentación del actuador ha sido realizada de"
            " acuerdo con el plano de conexionado del mismo ya sea desde JB, o"
            " TDF o sala CCM"
        ),
    ),
    (
        8,
        (
            "Habilitar alimentación eléctrica en TDF aguas arriba del disyuntor"
            " que ha de alimentar el actuador, de ser correcto el valor de"
            ' acuerdo con diseño se podrá poner el disyuntor en la posición "ON"'
        ),
    ),
    (
        9,
        (
            "Poner el actuador en modalidad local y operar la válvula siempre en"
            " consideración con operaciones planta, en forma local, realizado"
            " tres ciclos de apertura y cierre."
        ),
    ),
    (
        10,
        (
            "Poner el actuador en modalidad remota y operar la válvula siempre en"
            " consideración con operaciones planta, en forma local, realizado"
            " tres ciclos de apertura y cierre."
        ),
    ),
    (
        11,
        (
            "De no cumplirse los puntos 9 y 10 de forma adecuada (movimiento"
            " lineal, continuo y suave de la válvula), volver a revisar desde el"
            " punto N°5."
        ),
    ),
]

ITEMS_VISUAL = [
    ("Sello Siento", "NA", "No se puede revisar, equipo montado en piping"),
    ("Sello superior", "C", ""),
    ("Husillo", "C", ""),
    ("Guillotina", "C", ""),
    ("Cuerpo", "C", ""),
    ("Reductor", "C", ""),
    ("Actuador", "C", ""),
]

ITEMS_PRUEBAS = [
    "Apertura/Local",
    "Cierre/Local",
    "Apertura/Remoto",
    "Cierre/Remoto",
    "Torque",
    "Estatus de Apertura/Remoto",
    "Estatus de Cierre/Remoto",
    "Estatus de Falla",
]


def escribir_celda(celda, texto, centrar=False):
  if centrar:
    celda.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

  for i, p in enumerate(celda.paragraphs):
    if centrar:
      p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if i == 0:
      if p.runs:
        p.runs[0].text = texto
        for r in p.runs[1:]:
          r.text = ""
      else:
        p.add_run(texto)
    else:
      for r in p.runs:
        r.text = ""


def _limpiar_y_escribir_celda_vacia(celda, texto, centrar=True):
  if celda.text.strip():
    return False
  celda.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
  p = celda.paragraphs[0]
  if centrar:
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
  for r in p.runs:
    r.text = ""
  p.text = texto
  return True


def aplicar_estado_dos_columnas(celda_cumple, celda_no_cumple, estado):
  if estado == "NA":
    escribir_celda(celda_cumple, TEXTO_NA, centrar=True)
    escribir_celda(celda_no_cumple, TEXTO_NA, centrar=True)
  elif estado == "C":
    escribir_celda(celda_cumple, MARCA_CHECK, centrar=True)
    escribir_celda(celda_no_cumple, "", centrar=True)
  elif estado == "NC":
    escribir_celda(celda_cumple, "", centrar=True)
    escribir_celda(celda_no_cumple, MARCA_CHECK, centrar=True)
  else:
    escribir_celda(celda_cumple, "", centrar=True)
    escribir_celda(celda_no_cumple, "", centrar=True)


def _ocultar_bordes_tabla(tabla):
  tblPr = tabla._tbl.tblPr
  borders = OxmlElement("w:tblBorders")
  for borde in ("top", "left", "bottom", "right", "insideH", "insideV"):
    el = OxmlElement(f"w:{borde}")
    el.set(qn("w:val"), "none")
    borders.append(el)
  tblPr.append(borders)


def _insertar_imagen_en_celda(celda, img_bytes_io, ancho_pulgadas=0.65):
  if img_bytes_io is None:
    return
  raw = img_bytes_io.getvalue()
  if not raw:
    return

  celda.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
  for p in celda.paragraphs[1:]:
    p._element.getparent().remove(p._element)
  p = celda.paragraphs[0]
  p.alignment = WD_ALIGN_PARAGRAPH.CENTER
  for r in p.runs:
    r.text = ""

  buf = BytesIO(raw)
  buf.seek(0)
  p.add_run().add_picture(buf, width=Inches(ancho_pulgadas))


def _celdas_unicas_fila(fila):
  unicas = []
  vistos = set()
  for c in fila.cells:
    if id(c._tc) not in vistos:
      vistos.add(id(c._tc))
      unicas.append(c)
  return unicas


def rellenar_firmas_cierre(
    doc,
    ejecutor="",
    fecha_cierre="",
    firma_ejecutor=None,
    cliente="",
    fecha_cliente="",
    firma_cliente=None,
):
  for tabla in doc.tables:
    texto_tabla = " ".join(
        c.text.strip().lower() for fila in tabla.rows for c in fila.cells
    )
    if "ejecutor" in texto_tabla and "fecha" in texto_tabla:
      for idx_f, fila in enumerate(tabla.rows):
        celdas_enc = [c.text.strip().lower() for c in fila.cells]
        if "ejecutor" in celdas_enc and "fecha" in celdas_enc:
          if idx_f + 1 < len(tabla.rows):
            fila_datos = tabla.rows[idx_f + 1]
            idx_firma = (
                celdas_enc.index("firma") if "firma" in celdas_enc else None
            )
            idx_ejecutor = celdas_enc.index("ejecutor")
            idx_fecha = celdas_enc.index("fecha")

            if ejecutor.strip() and idx_ejecutor < len(fila_datos.cells):
              _limpiar_y_escribir_celda_vacia(
                  fila_datos.cells[idx_ejecutor], ejecutor.strip(), centrar=True
              )
            if fecha_cierre.strip() and idx_fecha < len(fila_datos.cells):
              _limpiar_y_escribir_celda_vacia(
                  fila_datos.cells[idx_fecha],
                  fecha_cierre.strip(),
                  centrar=True,
              )

            if firma_ejecutor is not None:
              if idx_firma is not None and idx_firma < len(fila_datos.cells):
                _insertar_imagen_en_celda(
                    fila_datos.cells[idx_firma],
                    firma_ejecutor,
                    ancho_pulgadas=0.65,
                )
              elif idx_ejecutor > 0 and idx_ejecutor - 1 < len(
                  fila_datos.cells
              ):
                _insertar_imagen_en_celda(
                    fila_datos.cells[idx_ejecutor - 1],
                    firma_ejecutor,
                    ancho_pulgadas=0.65,
                )

        fila_txt = " ".join(c.text.strip().lower() for c in fila.cells)
        if "recibí conforme" in fila_txt:
          for sig_idx in range(idx_f + 1, len(tabla.rows)):
            celdas_cli = _celdas_unicas_fila(tabla.rows[sig_idx])
            if len(celdas_cli) >= 3:
              if firma_cliente is not None:
                _insertar_imagen_en_celda(
                    celdas_cli[0], firma_cliente, ancho_pulgadas=0.65
                )
              if cliente.strip():
                _limpiar_y_escribir_celda_vacia(
                    celdas_cli[1], cliente.strip(), centrar=True
                )
              if fecha_cliente.strip():
                _limpiar_y_escribir_celda_vacia(
                    celdas_cli[2], fecha_cliente.strip(), centrar=True
                )
              break
            elif len(celdas_cli) == 2:
              if cliente.strip():
                _limpiar_y_escribir_celda_vacia(
                    celdas_cli[0], cliente.strip(), centrar=True
                )
              if fecha_cliente.strip():
                _limpiar_y_escribir_celda_vacia(
                    celdas_cli[1], fecha_cliente.strip(), centrar=True
                )
              break

    if firma_cliente is not None:
      for fila in tabla.rows:
        celdas_f = _celdas_unicas_fila(fila)
        if len(celdas_f) >= 2 and celdas_f[0].text.strip().lower() == "cliente":
          _insertar_imagen_en_celda(
              celdas_f[1], firma_cliente, ancho_pulgadas=0.65
          )
          return


def insertar_fotos_en_docx(doc, fotos):
  if not fotos:
    return

  for inicio in range(0, len(fotos), 4):
    if inicio > 0:
      doc.add_page_break()

    lote = fotos[inicio : inicio + 4]
    tabla = doc.add_table(rows=2, cols=2)
    tabla.autofit = False
    _ocultar_bordes_tabla(tabla)

    for idx, (stream_foto, pie) in enumerate(lote):
      fila_idx = idx // 2
      col_idx = idx % 2
      celda = tabla.cell(fila_idx, col_idx)
      celda.width = Inches(3.2)
      celda.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

      p_img = celda.paragraphs[0]
      p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
      p_img.paragraph_format.space_before = Inches(0.05)
      p_img.paragraph_format.space_after = Inches(0.02)

      buf_foto = BytesIO(stream_foto.getvalue())
      buf_foto.seek(0)
      p_img.add_run().add_picture(buf_foto, width=Inches(2.8))

      texto_pie = str(pie or "").strip()
      if texto_pie:
        p_pie = celda.add_paragraph(texto_pie)
        p_pie.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_pie.paragraph_format.space_before = Inches(0.0)
        p_pie.paragraph_format.space_after = Inches(0.08)
        if p_pie.runs:
          p_pie.runs[0].bold = True


def convertir_docx_a_pdf_bytes(docx_bytes):
  with tempfile.TemporaryDirectory() as tmpdir:
    ruta_docx = os.path.join(tmpdir, "protocolo.docx")
    ruta_pdf = os.path.join(tmpdir, "protocolo.pdf")

    data = docx_bytes.getvalue() if hasattr(docx_bytes, "getvalue") else docx_bytes
    with open(ruta_docx, "wb") as f:
      f.write(data)

    subprocess.run(
        [
            "libreoffice",
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            tmpdir,
            ruta_docx,
        ],
        check=True,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    )

    if not os.path.exists(ruta_pdf):
      return None

    with open(ruta_pdf, "rb") as f:
      return f.read()


def generar_docx_bytes(datos):
  doc = docx.Document(ARCHIVO_BASE)

  for p in doc.paragraphs:
    txt = p.text.strip()
    if txt.startswith("Tag Válvula:"):
      p.text = f"Tag Válvula: {datos['tag_valvula']}  ACT: {datos['actuador']}"
    elif txt.startswith("Marca:") and "Modelo:" in txt:
      p.text = f"Marca: {datos['marca']}  Modelo: {datos['modelo']}"
    elif "pertinente al proyecto" in txt or "perteneciente al proyecto" in txt:
      p.text = (
          "El presente procedimiento tiene por objetivo establecer una"
          " metodología clara y detallada para la realización de las pruebas"
          " operacionales de suministro perteneciente al proyecto:"
          f" {datos['proyecto']}."
      )

  if len(doc.tables) > 0:
    for fila in doc.tables[0].rows:
      if len(fila.cells) >= 2:
        etiqueta = fila.cells[0].text.strip().lower()
        if "tag" in etiqueta:
          escribir_celda(
              fila.cells[1], f"{datos['tag_valvula']}  ACT: {datos['actuador']}"
          )
        elif "marca" in etiqueta:
          escribir_celda(fila.cells[1], datos["marca"])
        elif "modelo" in etiqueta:
          escribir_celda(fila.cells[1], datos["modelo"])
        elif "documento" in etiqueta or "documeno" in etiqueta:
          escribir_celda(fila.cells[1], datos["documento"])

  if len(doc.tables) > 1:
    for fila in doc.tables[1].rows:
      if len(fila.cells) >= 2:
        etiqueta = fila.cells[0].text.strip().lower()
        if "documento" in etiqueta or "documeno" in etiqueta:
          escribir_celda(fila.cells[1], datos["documento"])
        elif "rev" in etiqueta:
          escribir_celda(fila.cells[1], datos["rev"])
        elif "fecha" in etiqueta:
          escribir_celda(fila.cells[1], datos["fecha"])
        elif "proyecto" in etiqueta:
          escribir_celda(fila.cells[1], datos["proyecto"])

  if len(doc.tables) > 2:
    for fila in doc.tables[2].rows[1:]:
      if len(fila.cells) >= 4:
        nro_txt = fila.cells[0].text.strip()
        if nro_txt.isdigit():
          nro = int(nro_txt)
          if nro in datos["checklist"]:
            estado, _comentario = datos["checklist"][nro]
            aplicar_estado_dos_columnas(fila.cells[2], fila.cells[3], estado)

  if len(doc.tables) > 3:
    nombre_cliente = (datos.get("cliente") or "").strip()
    if (
        nombre_cliente
        and len(doc.tables[3].rows) > 1
        and len(doc.tables[3].rows[1].cells) >= 4
    ):
      if not doc.tables[3].rows[1].cells[3].text.strip():
        escribir_celda(doc.tables[3].rows[1].cells[3], nombre_cliente, centrar=True)

    for fila in doc.tables[3].rows[2:]:
      if len(fila.cells) >= 5 and fila.cells[0].text.strip().isdigit():
        if datos.get("codigo_cliente"):
          escribir_celda(fila.cells[3], datos["codigo_cliente"], centrar=True)
        if datos.get("codigo_emerson"):
          escribir_celda(fila.cells[4], datos["codigo_emerson"], centrar=True)

  if len(doc.tables) > 4:
    for fila in doc.tables[4].rows[2:]:
      if len(fila.cells) >= 4:
        nombre = fila.cells[0].text.strip()
        if nombre in datos["inspeccion_visual"]:
          estado, obs = datos["inspeccion_visual"][nombre]
          aplicar_estado_dos_columnas(fila.cells[1], fila.cells[2], estado)
          escribir_celda(fila.cells[3], obs)

  if len(doc.tables) > 5:
    filas_pruebas = doc.tables[5].rows[2:]
    idx_fila = 0
    for nombre in ITEMS_PRUEBAS:
      if idx_fila >= len(filas_pruebas):
        break
      estado, obs = datos["pruebas_operacionales"].get(nombre, ("", ""))
      fila = filas_pruebas[idx_fila]
      if len(fila.cells) >= 4:
        escribir_celda(fila.cells[0], nombre)
        aplicar_estado_dos_columnas(fila.cells[1], fila.cells[2], estado)
        escribir_celda(fila.cells[3], obs)
      idx_fila += 1

    if idx_fila < len(filas_pruebas) and datos.get("tiempo_apertura"):
      fila = filas_pruebas[idx_fila]
      if len(fila.cells) >= 4:
        escribir_celda(fila.cells[0], "Tiempo de apertura")
        escribir_celda(fila.cells[3], datos["tiempo_apertura"])
      idx_fila += 1

    if idx_fila < len(filas_pruebas) and datos.get("tiempo_cierre"):
      fila = filas_pruebas[idx_fila]
      if len(fila.cells) >= 4:
        escribir_celda(fila.cells[0], "Tiempo de cierre")
        escribir_celda(fila.cells[3], datos["tiempo_cierre"])
      idx_fila += 1

  if len(doc.tables) > 6:
    obs_extras = datos.get("observaciones_adicionales", [])
    for idx_obs, texto_obs in enumerate(obs_extras):
      fila_idx = 2 + idx_obs
      if fila_idx < len(doc.tables[6].rows):
        escribir_celda(doc.tables[6].rows[fila_idx].cells[0], texto_obs)

  rellenar_firmas_cierre(
      doc,
      ejecutor=datos.get("ejecutor", ""),
      fecha_cierre=datos.get("fecha_cierre", ""),
      firma_ejecutor=datos.get("firma_ejecutor"),
      cliente=datos.get("cliente", ""),
      fecha_cliente=datos.get("fecha_cliente", ""),
      firma_cliente=datos.get("firma_cliente"),
  )

  insertar_fotos_en_docx(doc, datos.get("fotos", []))

  buf = BytesIO()
  doc.save(buf)
  buf.seek(0)
  return buf.getvalue()


def main():
  st.set_page_config(page_title="Protocolo Válvulas", layout="wide")
  st.title("Formulario Protocolo Válvulas")

  if not ARCHIVO_BASE.exists():
    st.error(f"No se encontró {ARCHIVO_BASE.name} en {CARPETA}")
    return

  tab1, tab2, tab3, tab4 = st.tabs([
      "1. Datos y Tiempos",
      "2. Checklist Previo",
      "3. Inspección Visual y Pruebas",
      "4. Fotos y Descarga",
  ])

  with tab1:
    cliente = st.text_input("Cliente (Codelco / BHP):", value="Codelco")
    empresa_ejecutora = st.text_input("Empresa ejecutora:", value="Emerson")
    proyecto = st.text_input(
        "Proyecto:",
        value="3346699 - OC 4600028669 - Válvulas Cuchillas - Codelco TOVE IV",
    )
    documento = st.text_input(
        "Documento:",
        value="Protocolo de verificación y puesta en marcha - Válvula de cuchilla",
    )
    col_c1, col_c2 = st.columns(2)
    with col_c1:
      codigo_cliente = st.text_input("Código Cliente (Codelco / BHP):", value="")
    with col_c2:
      codigo_emerson = st.text_input("Código Plano EMERSON:", value="")

    col_d1, col_d2 = st.columns(2)
    with col_d1:
      rev = st.text_input("Revisión:", value="1")
    with col_d2:
      fecha = st.text_input("Fecha:", value="07-12-2026")

    col_v1, col_v2 = st.columns(2)
    with col_v1:
      tag_valvula = st.text_input("Tag Válvula:", value='4"-VKN-413')
    with col_v2:
      actuador = st.text_input("ACT / Actuador:", value="5913-HV-0241")

    col_m1, col_m2 = st.columns(2)
    with col_m1:
      marca = st.text_input("Marca:", value="Clarkson/XTE3000")
    with col_m2:
      modelo = st.text_input("Modelo:", value="KS-01/XTE_010/30")

    col_t1, col_t2 = st.columns(2)
    with col_t1:
      tiempo_apertura = st.text_input("Tiempo de apertura:", value="18 seg")
    with col_t2:
      tiempo_cierre = st.text_input("Tiempo de cierre:", value="18 seg")

  checklist_data = {}
  with tab2:
    st.subheader("Checklist previo (1 a 11)")
    for nro, descripcion in ITEMS_CHECKLIST:
      c_desc, c_est, c_com = st.columns([5, 1.5, 3])
      c_desc.write(f"**{nro}.** {descripcion}")
      est = c_est.selectbox(
          "Estado",
          ["", "C", "NC", "NA"],
          index=0,
          key=f"chk_est_{nro}",
          label_visibility="collapsed",
      )
      com = c_com.text_input(
          "Comentario",
          value="",
          key=f"chk_com_{nro}",
          label_visibility="collapsed",
          placeholder="Comentario",
      )
      checklist_data[nro] = (est, com)

  visual_data = {}
  pruebas_data = {}
  obs_opcionales_vals = []
  with tab3:
    st.subheader("Inspección visual")
    for nombre, est_ini, obs_ini in ITEMS_VISUAL:
      v_nom, v_est, v_obs = st.columns([3, 1.5, 5])
      v_nom.write(nombre)
      idx_def = ["", "C", "NC", "NA"].index(est_ini) if est_ini in [
          "",
          "C",
          "NC",
          "NA",
      ] else 0
      est = v_est.selectbox(
          f"Est {nombre}",
          ["", "C", "NC", "NA"],
          index=idx_def,
          key=f"vis_est_{nombre}",
          label_visibility="collapsed",
      )
      obs = v_obs.text_input(
          f"Obs {nombre}",
          value=obs_ini,
          key=f"vis_obs_{nombre}",
          label_visibility="collapsed",
          placeholder="Observación",
      )
      visual_data[nombre] = (est, obs)

    st.divider()
    st.subheader("Pruebas operacionales")
    for nombre in ITEMS_PRUEBAS:
      p_nom, p_est, p_obs = st.columns([3, 1.5, 5])
      p_nom.write(nombre)
      est = p_est.selectbox(
          f"Prb {nombre}",
          ["", "C", "NC"],
          index=0,
          key=f"prb_est_{nombre}",
          label_visibility="collapsed",
      )
      obs = p_obs.text_input(
          f"Obs prb {nombre}",
          value="",
          key=f"prb_obs_{nombre}",
          label_visibility="collapsed",
          placeholder="Observación",
      )
      pruebas_data[nombre] = (est, obs)

    st.divider()
    st.subheader("Observaciones adicionales opcionales")
    for idx_o in range(NUM_OBS_OPCIONALES):
      val_o = st.text_input(
          f"Observación {idx_o + 1} (opcional):",
          value="",
          key=f"obs_opt_{idx_o}",
      )
      obs_opcionales_vals.append(val_o)

  with tab4:
    st.subheader("Fotos del protocolo")
    archivos_subidos = st.file_uploader(
        "Seleccionar o tomar fotos",
        type=["jpg", "jpeg", "png", "bmp"],
        accept_multiple_files=True,
    )
    fotos_preparadas = []
    for idx_f, up_file in enumerate(archivos_subidos or []):
      pie = st.text_input(
          f"Pie de foto para {up_file.name}:",
          value="",
          key=f"pie_foto_{idx_f}",
      )
      fotos_preparadas.append((BytesIO(up_file.getvalue()), pie))

    st.divider()
    st.subheader("Cierre y firmas")
    col_ej, col_fc = st.columns(2)
    with col_ej:
      ejecutor = st.text_input("Ejecutor:", value="Darío López")
    with col_fc:
      fecha_cierre = st.text_input("Fecha de cierre:", value=fecha)

    col_fe, col_fcli = st.columns(2)
    firma_ejecutor_bytes = None
    firma_cliente_bytes = None

    with col_fe:
      archivo_firma = st.file_uploader(
          "Subir imagen de firma del Ejecutor (PNG / JPG):",
          type=["png", "jpg", "jpeg"],
          key="subir_firma_ejecutor",
      )
      if archivo_firma is not None:
        st.image(archivo_firma, caption="Firma Ejecutor", width=140)
        firma_ejecutor_bytes = BytesIO(archivo_firma.getvalue())
        firma_ejecutor_bytes.seek(0)

    with col_fcli:
      archivo_firma_cliente = st.file_uploader(
          "Subir imagen de firma del Cliente (PNG / JPG):",
          type=["png", "jpg", "jpeg"],
          key="subir_firma_cliente",
      )
      if archivo_firma_cliente is not None:
        st.image(archivo_firma_cliente, caption="Firma Cliente", width=140)
        firma_cliente_bytes = BytesIO(archivo_firma_cliente.getvalue())
        firma_cliente_bytes.seek(0)

    col_ncli, col_fc_cli = st.columns(2)
    with col_ncli:
      cliente_cierre = st.text_input("Nombre del Cliente:", value=cliente)
    with col_fc_cli:
      fecha_cliente = st.text_input("Fecha del Cliente:", value=fecha)

    st.divider()
    if st.button("Generar documento Word", type="primary"):
      obs_adicionales = [
          (
              f"- Revisión y pruebas ejecutadas por {empresa_ejecutora.strip()};"
              " equipo probado de manera local y remota, operacionalmente queda"
              " liberado."
          ),
      ]
      for linea in obs_opcionales_vals:
        limpia = linea.strip()
        if limpia:
          obs_adicionales.append(
              limpia if limpia.startswith("-") else f"- {limpia}"
          )

      cliente_final = (cliente_cierre or cliente or "").strip()

      datos = {
          "cliente": cliente_final,
          "empresa_ejecutora": empresa_ejecutora.strip(),
          "proyecto": proyecto.strip(),
          "documento": documento.strip(),
          "codigo_cliente": codigo_cliente.strip(),
          "codigo_emerson": codigo_emerson.strip(),
          "rev": rev.strip(),
          "fecha": fecha.strip(),
          "tag_valvula": tag_valvula.strip(),
          "actuador": actuador.strip(),
          "marca": marca.strip(),
          "modelo": modelo.strip(),
          "tiempo_apertura": tiempo_apertura.strip(),
          "tiempo_cierre": tiempo_cierre.strip(),
          "checklist": checklist_data,
          "inspeccion_visual": visual_data,
          "pruebas_operacionales": pruebas_data,
          "observaciones_adicionales": obs_adicionales,
          "fotos": fotos_preparadas,
          "ejecutor": ejecutor.strip(),
          "fecha_cierre": fecha_cierre.strip(),
          "firma_ejecutor": firma_ejecutor_bytes,
          "fecha_cliente": fecha_cliente.strip(),
          "firma_cliente": firma_cliente_bytes,
      }

      docx_bytes = generar_docx_bytes(datos)
      nombre_act = actuador.strip() or "SIN_ACTUADOR"
      nombre_archivo = f"Protocolo_{nombre_act}.docx"

      st.success("Documento generado correctamente.")
      st.download_button(
          label=f"Descargar {nombre_archivo}",
          data=docx_bytes,
          file_name=nombre_archivo,
          mime=(
              "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
          ),
      )

      nombre_pdf = f"Protocolo_{nombre_act}.pdf"
      pdf_bytes = convertir_docx_a_pdf_bytes(docx_bytes)
      if pdf_bytes:
        st.download_button(
            label=f"Descargar {nombre_pdf}",
            data=pdf_bytes,
            file_name=nombre_pdf,
            mime="application/pdf",
        )
      else:
        st.warning("No se pudo generar el PDF en este momento.")


if __name__ == "__main__":
  main()
