# -*- coding: utf-8 -*-
"""
Generador de presentaciones PowerPoint desde un Excel de configuración.

Resumen:
- Lee un archivo Excel de configuración con la hoja 'Presentación' y las hojas
  adicionales para tablas y gráficos.
- Usa una plantilla .pptx para crear diapositivas con texto formateado,
  imágenes (con modos de ajuste/recorte), tablas (con estilos) y gráficos.
- Mantiene variables globales de configuración asignadas con `configurar_variables`.

Nota:
- No se cambiaron nombres de funciones ni de variables clave para preservar la compatibilidad.
- Requisitos: python-pptx, pandas, openpyxl
"""

# =========================================================
# IMPORTACIONES
# =========================================================
import os
import re
import shutil
import warnings
import locale
from datetime import datetime
from tkinter import messagebox

import pandas as pd
import openpyxl
from pptx import Presentation
from pptx.util import Pt, Cm
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.dml import MSO_LINE_DASH_STYLE

# =========================================================
# CONFIGuración regional y gestión de warnings
# =========================================================
# Intenta configurar locale a español para formateo de fechas
try:
    locale.setlocale(locale.LC_TIME, 'es_ES.UTF-8')
except Exception:
    # En algunos entornos (Windows) puede fallar; ignoramos para mantener continuidad.
    pass

# Ignorar warnings específicos de openpyxl que no afectan el flujo principal
warnings.filterwarnings("ignore", category=UserWarning, module='openpyxl')

# =========================================================
# CONFIGURACIÓN DE USUARIO (Se rellenan mediante `configurar_variables`)
# =========================================================
# Estas variables se asignarán dinámicamente antes de ejecutar `main`.
INPUT_PPTX_TEMPLATE = None
INPUT_EXCEL_CFG = None
OUTPUT_PATH = None
OUTPUT_FILE_NAME = None

# =========================================================
# CONSTANTES: IDs de estilos de tabla para aplicar estilos en PPTX
# =========================================================
TABLE_STYLE_ID_DICT = {
    "SinEstiloSinContorno":         '{2D5ABB26-0587-4C30-8999-92F81FD0307C}',
    "EstiloTematico1Acento1":       '{3C2FFA5D-87B4-456A-9821-1D50468CF0F}',
    "EstiloTematico1Acento2":       '{284E427A-3D55-4303-BF80-6455036E1DE7}',
    "EstiloTematico1Acento3":       '{69C7853C-536D-4A76-A0AE-DD22124D55A5}',
    "EstiloTematico1Acento4":       '{775DCB02-9BB8-47FD-8907-85C794F793BA}',
    "EstiloTematico1Acento5":       '{35758FB7-9AC5-4552-8A53-C91805E547FA}',
    "EstiloTematico1Acento6":       '{08FB837D-C827-4EFA-A057-4D05807E0F7C}',
    "SinEstiloContornoTabla":       '{5940675A-B579-460E-94D1-54222C63F5DA}',
    "EstiloTematico2Acento1":       '{D113A9D2-9D6B-4929-AA2D-F23B5EE8CBE7}',
    "EstiloTematico2Acento2":       '{18603FDC-E32A-4AB5-989C-0864C3EAD2B8}',
    "EstiloTematico2Acento3":       '{306799F8-075E-4A3A-A7F6-7FBC6576F1A4}',
    "EstiloTematico2Acento4":       '{E269D01E-BC32-4049-B463-5C60D7B0CCD2}',
    "EstiloTematico2Acento5":       '{327F97BB-C833-4FB7-BDE5-3F7075034690}',
    "EstiloTematico2Acento6":       '{638B1855-1B75-4FBE-930C-398BA8C253C6}',
    "EstiloClaro1":                 '{9D7B26C5-4107-4FEC-AEDC-1716B250A1EF}',
    "EstiloClaro1Acento1":          '{3B4B98B0-60AC-42C2-AFA5-B58CD77FA1E5}',
    "EstiloClaro1Acento2":          '{0E3FDE45-AF77-4B5C-9715-49D594BDF05E}',
    "EstiloClaro1Acento3":          '{C083E6E3-FA7D-4D7B-A595-EF9225AFEA82}',
    "EstiloClaro1Acento4":          '{D27102A9-8310-4765-A935-A1911B00CA55}',
    "EstiloClaro1Acento5":          '{5FD0F851-EC5A-4D38-B0AD-8093EC10F338}',
    "EstiloClaro1Acento6":          '{68D230F3-CF80-4859-8CE7-A43EE81993B5}',
    "EstiloClaro2":                 '{7E9639D4-E3E2-4D34-9284-5A2195B3D0D7}',
    "EstiloClaro2Acento1":          '{69012ECD-51FC-41F1-AA8D-1B2483CD663E}',
    "EstiloClaro2Acento2":          '{72833802-FEF1-4C79-8D5D-14CF1EAF98D9}',
    "EstiloClaro2Acento3":          '{F2DE63D5-997A-4646-A377-4702673A728D}',
    "EstiloClaro2Acento4":          '{17292A2E-F333-43FB-9621-5CBBE7FDCDCB}',
    "EstiloClaro2Acento5":          '{5A111915-BE36-4E01-A7E5-04B1672EAD32}',
    "EstiloClaro2Acento6":          '{912C8C85-51F0-491E-9774-3900AFEF0FD7}',
    "EstiloClaro3":                 '{616DA210-FB5B-4158-B5E0-FEB733F419BA}',
    "EstiloClaro3Acento1":          '{BC89EF96-8CEA-46FF-86C4-4CE0E7609802}',
    "EstiloClaro3Acento2":          '{5DA37D80-6434-44D0-A028-1B22A696006F}',
    "EstiloClaro3Acento3":          '{8799B23B-EC83-4686-B30A-512413B5E67A}',
    "EstiloClaro3Acento4":          '{ED083AE6-46FA-4A59-8FB0-9F97EB10719F}',
    "EstiloClaro3Acento5":          '{BDBED569-4797-4DF1-A0F4-6AAB3CD982D8}',
    "EstiloClaro3Acento6":          '{E8B1032C-EA38-4F05-BA0D-38AFFFC7BED3}',
    "EstiloMedio1":                 '{793D81CF-94F2-401A-BA57-92F5A7B2D0C5}',
    "EstiloMedio1Acento1":          '{B301B821-A1FF-4177-AEE7-76D212191A09}',
    "EstiloMedio1Acento2":          '{9DCAF9ED-07DC-4A11-8D7F-57B35C25682E}',
    "EstiloMedio1Acento3":          '{1FECB4D8-DB02-4DC6-A0A2-4F2EBAE1DC90}',
    "EstiloMedio1Acento4":          '{1E171933-4619-4E11-9A3F-F7608DF75F80}',
    "EstiloMedio1Acento5":          '{FABFCF23-3B69-468F-B69F-88F6DE6A72F2}',
    "EstiloMedio1Acento6":          '{10A1B5D5-9B99-4C35-A422-299274C87663}',
    "EstiloMedio2":                 '{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}',
    "EstiloMedio2Acento1":          '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}',
    "EstiloMedio2Acento2":          '{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}',
    "EstiloMedio2Acento3":          '{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}',
    "EstiloMedio2Acento4":          '{00A15C55-8517-42AA-B614-E9B94910E393}',
    "EstiloMedio2Acento5":          '{7DF18680-E054-41AD-8BC1-D1AEF772440D}',
    "EstiloMedio2Acento6":          '{93296810-A885-4BE3-A3E7-6D5BEEA58F35}',
    "EstiloMedio3":                 '{8EC20E35-A176-4012-BC5E-935CFFF8708E}',
    "EstiloMedio3Acento1":          '{6E25E649-3F16-4E02-A733-19D2CDBF48F0}',
    "EstiloMedio3Acento2":          '{85BE263C-DBD7-4A20-BB59-AAB30ACAA65A}',
    "EstiloMedio3Acento3":          '{EB344D84-9AFB-497E-A393-DC336BA19D2E}',
    "EstiloMedio3Acento4":          '{EB9631B5-78F2-41C9-869B-9F39066F8104}',
    "EstiloMedio3Acento5":          '{74C1A8A3-306A-4EB7-A6B1-4F7E0EB9C5D6}',
    "EstiloMedio3Acento6":          '{2A488322-F2BA-4B5B-9748-0D474271808F}',
    "EstiloMedio4":                 '{D7AC3CCA-C797-4891-BE02-D94E43425B78}',
    "EstiloMedio4Acento1":          '{69CF1AB2-1976-4502-BF36-3FF5EA218861}',
    "EstiloMedio4Acento2":          '{8A107856-5554-42FB-B03E-39F5DBC370BA}',
    "EstiloMedio4Acento3":          '{0505E3EF-67EA-436B-97B2-0124C06EBD24}',
    "EstiloMedio4Acento4":          '{C4B1156A-380E-4F78-BDF5-A606A8083BF9}',
    "EstiloMedio4Acento5":          '{22838BEF-8BB2-4498-84A7-C5851F593DF1}',
    "EstiloMedio4Acento6":          '{16D9F66E-5EB9-4882-86FB-DCBF35E3C3E4}',
    "EstiloOscuro1":                '{E8034E78-7F5D-4C2E-B375-FC64B27BC917}',
    "EstiloOscuro1Acento1":         '{125E5076-3810-47DD-B79F-674D7AD40C01}',
    "EstiloOscuro1Acento2":         '{37CE84F3-28C3-443E-9E96-99CF82512B78}',
    "EstiloOscuro1Acento3":         '{D03447BB-5D67-496B-8E87-E561075AD55C}',
    "EstiloOscuro1Acento4":         '{E929F9F4-4A8F-4329-A1B4-22849713DDAB}',
    "EstiloOscuro1Acento5":         '{8FD4443E-F989-4FC4-A0C8-D5A2AF1F390B}',
    "EstiloOscuro1Acento6":         '{AF606853-7671-496A-8E4F-DF71F8EC918B}',
    "EstiloOscuro2":                '{5202B0CA-FC54-4496-8BCA-5EF66A818D29}',
    "EstiloOscuro2Acento1Acento2":  '{0660B408-B3CF-4A94-85FC-2B1E0A45F4A2}',
    "EstiloOscuro2Acento3Acento4":  '{91EBBBCC-DAD2-459C-BE2E-F6DE35CF9A28}',
    "EstiloOscuro2Acento5Acento6":  '{46F890A9-2807-4EBB-B81D-B2AA78EC7F39}'
}

# =========================================================
# UTILIDADES (funciones auxiliares generales)
# =========================================================
def HexToRgb(hex_color):
    """
    Convierte un color hexadecimal (string) a una lista [R, G, B] de enteros (0-255).
    Acepta formatos con o sin '#'.
    """
    hex_color = hex_color.lstrip('#')
    return [int(hex_color[i:i+2], 16) for i in (0, 2, 4)]


def RestaurarCarpeta(folder_path):
    """
    Elimina una carpeta si existe y la crea de nuevo vacía.
    Útil para limpiar directorios temporales.
    """
    if os.path.exists(folder_path):
        shutil.rmtree(folder_path)
    os.makedirs(folder_path)


def configurar_variables(input_pptx, input_excel, output_path, output_file_name):
    """
    Configura las variables globales usadas por el script:
    INPUT_PPTX_TEMPLATE, INPUT_EXCEL_CFG, OUTPUT_PATH, OUTPUT_FILE_NAME.
    """
    global INPUT_PPTX_TEMPLATE, INPUT_EXCEL_CFG, OUTPUT_PATH, OUTPUT_FILE_NAME
    INPUT_PPTX_TEMPLATE = input_pptx
    INPUT_EXCEL_CFG = input_excel
    OUTPUT_PATH = output_path
    OUTPUT_FILE_NAME = output_file_name


def guardar_presentacion(prs, output_path, output_file_name):
    """
    Guarda la presentación `prs` en la ruta especificada, creando la carpeta si es necesario.
    """
    if not os.path.exists(output_path):
        os.makedirs(output_path)
    output_file = os.path.join(output_path, output_file_name)
    prs.save(output_file)
    print(f"La presentación se ha guardado correctamente en: {output_file}")


def listar_diseños(input_pptx):
    """
    Devuelve una lista con los nombres de los layouts (diseños) presentes en la plantilla PPTX.
    """
    prs = Presentation(input_pptx)
    nombres_diseños = []
    for idx, layout in enumerate(prs.slide_master.slide_layouts):
        nombres_diseños.append(layout.name)
    return nombres_diseños


# =========================================================
# FUNCIONES PARA CREAR/EDITAR DIAPOSITIVAS
# =========================================================
def CrearDiapositiva(presentacion, layout_id):
    """
    Crea y devuelve una nueva diapositiva a partir del layout indicado.
    """
    slide_layout = presentacion.slide_layouts[layout_id]
    slide = presentacion.slides.add_slide(slide_layout)
    return slide


def AñadirRunAlParrafo(paragraph, run_dict):
    """
    Añade un 'run' (segmento formateado) al párrafo PPTX con las propiedades dadas.
    run_dict keys esperadas: 'texto', 'negrita', 'cursiva', 'subrayado', 'tamaño_txt', 'color_txt', 'fuente'
    """
    run = paragraph.add_run()
    run.text = run_dict['texto']

    # Formatos básicos
    if "negrita" in run_dict:
        run.font.bold = run_dict["negrita"]
    if "cursiva" in run_dict:
        run.font.italic = run_dict["cursiva"]
    if "subrayado" in run_dict:
        run.font.underline = run_dict["subrayado"]

    # Tamaño
    if "tamaño_txt" in run_dict and run_dict['tamaño_txt'] != None:
        run.font.size = Pt(run_dict["tamaño_txt"])

    # Color
    if "color_txt" in run_dict and run_dict['color_txt'] != None:
        run.font.color.rgb = RGBColor(*run_dict["color_txt"])

    # Fuente
    if "fuente" in run_dict and run_dict['fuente'] != None:
        run.font.name = run_dict["fuente"]


def AñadirTextoPlaceholder(slide, placeholder_id, runs_list, nivel=0, paragraph_idx=0):
    """
    Añade texto a un placeholder (por índice) de una diapositiva.
    runs_list: lista de diccionarios con los runs a insertar (ver AñadirRunAlParrafo).
    nivel: nivel de lista (indentación).
    paragraph_idx: si 0 reutiliza el párrafo 0, si >0 crea párrafos adicionales.
    """
    body_shape = slide.shapes.placeholders[placeholder_id]
    tf = body_shape.text_frame

    if paragraph_idx == 0:
        p = tf.paragraphs[0]
    else:
        p = tf.add_paragraph()

    p.level = nivel

    for run_dict in runs_list:
        AñadirRunAlParrafo(p, run_dict)


# =========================================================
# EDICIÓN/INSERCIÓN DE IMÁGENES
# =========================================================
def AñadirImagenPlaceholder(slide, img_path, placeholder, img_param_dict):
    """
    Inserta una imagen en la diapositiva y la ajusta según el diccionario img_param_dict.
    img_param_dict keys:
      - img_modo: "RECORTAR PARA ENCAJAR" | "ANCHO/ALTO AUTOMATICO" | "TAMAÑO PERSONALIZADO"
      - rec_offset_izq_porc, rec_offset_der_porc, rec_offset_sup_porc, rec_offset_inf_porc
      - ancho_img_cm, alto_img_cm
      - img_alinear_v: "IZQUIERDA"|"DERECHA"|"CENTRO"
      - img_alinear_h: "ARRIBA"|"ABAJO"|"CENTRO"
    """
    # Insertar la imagen inicialmente en la posición del placeholder
    img = slide.shapes.add_picture(img_path, placeholder.left, placeholder.top)

    # Aspect ratios
    placeholder_aspect_ratio = placeholder.width / placeholder.height
    img_aspect_ratio = img.width / img.height

    # -----------------------------------------------------
    # Modo: RECORTAR PARA ENCAJAR
    # -----------------------------------------------------
    if img_param_dict['img_modo'] == "RECORTAR PARA ENCAJAR":
        # Ajustar ancho/alto al placeholder
        img.height = placeholder.height
        img.width = placeholder.width

        if img_aspect_ratio > placeholder_aspect_ratio:
            image_prop_width = int(img.height * img_aspect_ratio)
            crop_value = ((image_prop_width - img.width) / image_prop_width) / 2
            img.crop_left = crop_value
            img.crop_right = crop_value
        else:
            image_prop_height = int(img.width / img_aspect_ratio)
            crop_value = ((image_prop_height - img.height) / image_prop_height) / 2
            img.crop_top = crop_value
            img.crop_bottom = crop_value

        # Aplicar offsets de recorte personalizados (porcentaje)
        img.crop_left += img_param_dict['rec_offset_der_porc'] - img_param_dict['rec_offset_izq_porc']
        img.crop_right += img_param_dict['rec_offset_izq_porc'] - img_param_dict['rec_offset_der_porc']
        img.crop_top += img_param_dict['rec_offset_inf_porc'] - img_param_dict['rec_offset_sup_porc']
        img.crop_bottom += img_param_dict['rec_offset_sup_porc'] - img_param_dict['rec_offset_inf_porc']

    # -----------------------------------------------------
    # Modo: ANCHO/ALTO AUTOMATICO -> escala manteniendo aspecto
    # -----------------------------------------------------
    elif img_param_dict['img_modo'] == "ANCHO/ALTO AUTOMATICO":
        if img_aspect_ratio > placeholder_aspect_ratio:
            scale_factor = placeholder.width / img.width
        else:
            scale_factor = placeholder.height / img.height
        img.width = int(img.width * scale_factor)
        img.height = int(img.height * scale_factor)

    # -----------------------------------------------------
    # Modo: TAMAÑO PERSONALIZADO
    # -----------------------------------------------------
    elif img_param_dict['img_modo'] == "TAMAÑO PERSONALIZADO":
        if (img_param_dict['ancho_img_cm'] != None) and (img_param_dict['alto_img_cm'] != None):
            img.width = Cm(img_param_dict['ancho_img_cm'])
            img.height = Cm(img_param_dict['alto_img_cm'])
        elif (img_param_dict['ancho_img_cm'] != None) and (img_param_dict['alto_img_cm'] == None):
            img.height = Cm(img_param_dict['ancho_img_cm'] * (img.height / img.width))
            img.width = Cm(img_param_dict['ancho_img_cm'])
        elif (img_param_dict['ancho_img_cm'] == None) and (img_param_dict['alto_img_cm'] != None):
            img.width = Cm(img_param_dict['alto_img_cm'] * (img.width / img.height))
            img.height = Cm(img_param_dict['alto_img_cm'])
        else:
            raise ValueError(
                f"El modo de imagen TAMAÑO PERSONALIZADO debe tener uno o todos los campos \"ALTO_IMG_CM\" y/o \"ANCHO_IMG_CM\" definidos "
                f"para la imagen: {img_path}"
            )

    # -----------------------------------------------------
    # Alineación horizontal (IZQUIERDA / DERECHA / CENTRO)
    # -----------------------------------------------------
    if img_param_dict['img_alinear_v'] == "DERECHA":
        width_diff = placeholder.width - img.width
        img.left = placeholder.left + width_diff
    elif img_param_dict['img_alinear_v'] == "CENTRO":
        width_diff = placeholder.width - img.width
        img.left = placeholder.left + int(width_diff / 2)

    # -----------------------------------------------------
    # Alineación vertical (ARRIBA / ABAJO / CENTRO)
    # -----------------------------------------------------
    if img_param_dict['img_alinear_h'] == "ABAJO":
        height_diff = placeholder.height - img.height
        img.top = placeholder.top + height_diff
    elif img_param_dict['img_alinear_h'] == "CENTRO":
        height_diff = placeholder.height - img.height
        img.top = placeholder.top + int(height_diff / 2)


# =========================================================
# UTILIDADES PARA CELDAS Y TABLAS
# =========================================================
def AñadirTextoFormatoCelda(cell, raw_text):
    """
    Extrae posibles formatos incrustados en el texto de la celda y aplica estilos
    al contenido del cell (pptx.table.cell). Los formatos se buscan con la expresión {key=value, ...}
    Ejemplos de formato soportado en la celda:
       "Texto {negrita=Sí, tamaño=12, color=#FF0000}"
    """
    patron = re.compile(r'{(.*?)}')

    texto = str(raw_text)
    formato = {}

    match = patron.search(texto)
    if match:
        formato_str = match.group(1)
        # crear diccionario de opciones (clave=valor) cuando aplique
        formato = {item.split('=')[0].strip(): item.split('=')[1].strip() for item in formato_str.split(', ') if '=' in item}
        # quitar parte de formato del texto
        texto = patron.sub('', texto).strip()

    # asignar texto limpio (si raw_text es NaN, dejar vacío)
    cell.text = texto if pd.notna(raw_text) else ''

    # aplicar formato a cada párrafo de la celda
    for paragraph in cell.text_frame.paragraphs:
        if 'negrita' in formato and formato['negrita'] == 'Sí':
            paragraph.font.bold = True
        if 'cursiva' in formato and formato['cursiva'] == 'Sí':
            paragraph.font.italic = True
        if 'subrayado' in formato and formato['subrayado'] == 'Sí':
            paragraph.font.underline = True
        if 'tamaño' in formato:
            try:
                paragraph.font.size = Pt(float(formato['tamaño']))
            except ValueError:
                print(f"Error: Tamaño de texto no válido en {formato['tamaño']}")
        if 'color' in formato:
            color_rgb = HexToRgb(formato['color'])
            paragraph.font.color.rgb = RGBColor(*color_rgb)


def AñadirTablaPlaceholder(slide, placeholder_idx, elem_params):
    """
    Añade una tabla al slide dentro del placeholder indicado.
    elem_params debe contener:
      - 'tabla': lista de filas (cada fila = lista de celdas)
      - 'estilo_tabla': clave que existe en TABLE_STYLE_ID_DICT (opcional)
      - 'tamaño_txt': tamaño de texto por defecto (opcional)
      - 'fuente': fuente por defecto (opcional)
    """
    placeholder = slide.placeholders[placeholder_idx]

    tabla = elem_params['tabla']
    estilo_tabla = elem_params['estilo_tabla']
    tamaño_texto = elem_params['tamaño_txt']
    fuente = elem_params['fuente']

    nrows = len(tabla)
    ncols = len(tabla[0]) if nrows > 0 else 0

    table_shape = slide.shapes.add_table(nrows, ncols, placeholder.left, placeholder.top, placeholder.width, placeholder.height)
    table = table_shape.table

    # Aplicar estilo de tabla si se proporcionó
    if(estilo_tabla):
        tbl = table_shape._element.graphic.graphicData.tbl
        style_id = TABLE_STYLE_ID_DICT[estilo_tabla]
        tbl[0][-1].text = style_id

    # Llenar tabla
    for row_idx, row in enumerate(tabla):
        for col_idx, cell_value in enumerate(row):
            cell = table.cell(row_idx, col_idx)
            AñadirTextoFormatoCelda(cell, cell_value)

            for paragraph in cell.text_frame.paragraphs:
                if tamaño_texto and not(paragraph.font.size):
                    paragraph.font.size = Pt(tamaño_texto)
                if fuente and not(paragraph.font.name):
                    paragraph.font.name = fuente
                paragraph.alignment = PP_ALIGN.CENTER
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE


# =========================================================
# FUNCIONES PARA GRÁFICOS
# =========================================================
def AñadirGraficoPlaceholder(slide, placeholder_id, elem_dict):
    """
    Crea un gráfico en el placeholder indicado usando un DataFrame pasado en elem_dict['df_datos_graf'].
    elem_dict keys (resumen):
      - df_datos_graf, titulo_graf, espacio_titulo_cm, tipo_graf,
      - graf_col_categorias, graf_col_datos, inv_orden_datos_graf,
      - colores_graf, pos_leyenda, estilo_grid, negrita, tamaño_texto, fuente
    """
    placeholder = slide.placeholders[placeholder_id]
    df_datos_graf = elem_dict['df_datos_graf']
    titulo_graf = elem_dict['titulo_graf']
    espacio_titulo_cm = elem_dict['espacio_titulo_cm']
    tipo_graf = elem_dict['tipo_graf']
    graf_col_categorias = elem_dict['graf_col_categorias']
    graf_col_datos = elem_dict['graf_col_datos']
    inv_orden_datos_graf = elem_dict['inv_orden_datos_graf']
    colores_graf = elem_dict['colores_graf']
    pos_leyenda = elem_dict['pos_leyenda']
    estilo_grid = elem_dict['estilo_grid']
    negrita = elem_dict['negrita']
    tamaño_texto = elem_dict['tamaño_texto']
    fuente = elem_dict['fuente']

    chart_data = CategoryChartData()

    categorias = df_datos_graf[graf_col_categorias].tolist()

    if inv_orden_datos_graf and (tipo_graf in ['GRÁFICO DE COLUMNAS', 'GRÁFICO DE BARRAS', 'GRÁFICO DE LÍNEAS']):
        categorias = categorias[::-1]

    chart_data.categories = categorias

    # Preparar columnas y colores para las series
    if tipo_graf == 'GRÁFICO DE BARRAS':
        columnas_datos = [col.strip() for col in reversed(graf_col_datos.split(','))]
        colores_series = [RGBColor(*HexToRgb(color.strip())) for color in reversed(colores_graf.split(','))] if colores_graf else []
    else:
        columnas_datos = [col.strip() for col in graf_col_datos.split(',')]
        colores_series = [RGBColor(*HexToRgb(color.strip())) for color in colores_graf.split(',')] if colores_graf else []

    for columna in columnas_datos:
        datos = df_datos_graf[columna].tolist()
        if inv_orden_datos_graf and (tipo_graf in ['GRÁFICO DE COLUMNAS', 'GRÁFICO DE BARRAS', 'GRÁFICO DE LÍNEAS']):
            datos = datos[::-1]
        # Para gráficos circulares, el nombre de la serie suele quedar vacío
        chart_data.add_series(columna, datos) if tipo_graf != 'GRÁFICO CIRCULAR' else chart_data.add_series('', datos)

    chart_type_dict = {
        'GRÁFICO DE BARRAS': XL_CHART_TYPE.BAR_CLUSTERED,
        'GRÁFICO DE COLUMNAS': XL_CHART_TYPE.COLUMN_CLUSTERED,
        'GRÁFICO DE LÍNEAS': XL_CHART_TYPE.LINE,
        'GRÁFICO CIRCULAR': XL_CHART_TYPE.PIE,
    }
    chart_type = chart_type_dict.get(tipo_graf)
    if not chart_type:
        raise ValueError(f"Tipo de gráfico no soportado: {tipo_graf}")

    chart_shape = slide.shapes.add_chart(
        chart_type,
        placeholder.left, placeholder.top + Cm(espacio_titulo_cm),
        placeholder.width, placeholder.height - Cm(espacio_titulo_cm),
        chart_data
    )

    chart = chart_shape.chart
    chart.has_title = False

    # Colorear series (no circulares)
    if tipo_graf != "GRÁFICO CIRCULAR" and colores_graf:
        for i, serie in enumerate(chart.series):
            color = colores_series[i % len(colores_series)]
            if tipo_graf == "GRÁFICO DE LÍNEAS":
                serie.format.line.color.rgb = color
            else:
                serie.format.fill.solid()
                serie.format.fill.fore_color.rgb = color

    # Colorear gráfico circular (cada punto)
    elif tipo_graf == "GRÁFICO CIRCULAR" and colores_graf:
        for i, point in enumerate(chart.series[0].points):
            color = colores_series[i % len(colores_series)]
            point.format.fill.solid()
            point.format.fill.fore_color.rgb = color

    # Leyenda
    if pos_leyenda and pos_leyenda.upper() != "SIN LEYENDA":
        chart.has_legend = True
        pos_leyenda_dict = {
            'ARRIBA': XL_LEGEND_POSITION.TOP,
            'ABAJO': XL_LEGEND_POSITION.BOTTOM,
            'IZQUIERDA': XL_LEGEND_POSITION.LEFT,
            'DERECHA': XL_LEGEND_POSITION.RIGHT,
        }
        chart.legend.position = pos_leyenda_dict.get(pos_leyenda.upper(), XL_LEGEND_POSITION.BOTTOM)
        chart.legend.include_in_layout = False
    else:
        chart.has_legend = False

    # Añadir título como textbox separado
    if titulo_graf:
        left = placeholder.left
        top = placeholder.top
        width = placeholder.width
        height = Cm(espacio_titulo_cm)

        title_box = slide.shapes.add_textbox(left, top, width, height)
        text_frame = title_box.text_frame
        p = text_frame.paragraphs[0]
        p.text = titulo_graf

        run = p.runs[0]
        if negrita:
            run.font.bold = True
        if tamaño_texto:
            run.font.size = Pt(tamaño_texto)
        if fuente:
            run.font.name = fuente

        p.alignment = PP_ALIGN.CENTER

    # Configurar estilo de grid (ejes)
    if tipo_graf not in ['GRÁFICO CIRCULAR']:
        # obtener ejes (si existen)
        value_axis = getattr(chart, 'value_axis', None)
        category_axis = getattr(chart, 'category_axis', None)

        if estilo_grid == 'SIN_GRID':
            # hacer líneas de grid invisibles (se usa transparencia total)
            if value_axis != None:
                value_axis.major_gridlines.visible = True
                value_axis.major_gridlines.format.line.color.rgb = RGBColor(255, 255, 255)
                value_axis.major_gridlines.format.line.transparency = 1.0
            if category_axis != None:
                category_axis.major_gridlines.visible = True
                category_axis.major_gridlines.format.line.color.rgb = RGBColor(255, 255, 255)
                category_axis.major_gridlines.format.line.transparency = 1.0
        else:
            estilo, brillo = estilo_grid.split('-') if '-' in estilo_grid else (estilo_grid, None)
            color_rgb = RGBColor(200, 200, 200) if brillo == 'CLARO' else RGBColor(100, 100, 100)

            if value_axis != None:
                value_axis.major_gridlines.visible = True
                if estilo == 'PUNTOS':
                    value_axis.major_gridlines.format.line.dash_style = MSO_LINE_DASH_STYLE.DASH
                    value_axis.major_gridlines.format.line.width = Pt(0.75)
                elif estilo == 'BÁSICO':
                    value_axis.major_gridlines.format.line.dash_style = MSO_LINE_DASH_STYLE.SOLID
                    value_axis.major_gridlines.format.line.width = Pt(0.75)
                elif estilo == 'LÍNEAS':
                    value_axis.major_gridlines.format.line.dash_style = MSO_LINE_DASH_STYLE.SOLID
                    value_axis.major_gridlines.format.line.width = Pt(1.5)
                value_axis.major_gridlines.format.line.color.rgb = color_rgb

            if category_axis != None:
                category_axis.major_gridlines.visible = True
                if estilo == 'PUNTOS':
                    category_axis.major_gridlines.format.line.dash_style = MSO_LINE_DASH_STYLE.DASH
                    category_axis.major_gridlines.format.line.width = Pt(0.75)
                elif estilo == 'BÁSICO':
                    category_axis.major_gridlines.format.line.dash_style = MSO_LINE_DASH_STYLE.SOLID
                    category_axis.major_gridlines.format.line.width = Pt(0.75)
                elif estilo == 'LÍNEAS':
                    category_axis.major_gridlines.format.line.dash_style = MSO_LINE_DASH_STYLE.SOLID
                    category_axis.major_gridlines.format.line.width = Pt(1.5)
                category_axis.major_gridlines.format.line.color.rgb = color_rgb


# =========================================================
# UTILIDADES PARA FORMATOS AVANZADOS (FECHAS, NÚMEROS)
# =========================================================
def ExtraerFormatosAvanzados(df):
    """
    Analiza los nombres de columnas del DataFrame `df` para detectar formatos avanzados
    indicados entre llaves { ... } en el nombre de la columna.
    Devuelve:
      - formatos: dict donde la key es el título original y el value es un dict de opciones o None
      - el DataFrame con columnas renombradas (sin la parte entre llaves)
    Ejemplo de título con formato: "Ventas {decimales=2, simbolo=$}"
    """
    formatos = {}
    nuevos_titulos = {}
    patron = re.compile('{(.*?)}')

    for titulo in df.columns:
        match = patron.search(titulo)
        if match:
            formato_str = match.group(1)
            opciones = {}
            for item in formato_str.split(', '):
                if '=' in item:
                    clave, valor = item.split('=', 1)
                    opciones[clave] = valor
                else:
                    opciones['fecha'] = item
            formatos[titulo] = opciones
            nuevo_titulo = patron.sub('', titulo).strip()
            nuevos_titulos[titulo] = nuevo_titulo
        else:
            formatos[titulo] = None
            nuevos_titulos[titulo] = titulo

    df.rename(columns=nuevos_titulos, inplace=True)
    return formatos, df


def TraducirFormatoFecha(formato_simplificado):
    """
    Traduce formatos simplificados (ej. 'dd/mm/yyyy') a códigos de strftime.
    Devuelve '%d/%m/%Y' por defecto si no lo encuentra.
    """
    formatos_fecha = {
        'dd/mm/yyyy': '%d/%m/%Y',
        'mm/dd/yyyy': '%m/%d/%Y',
        'dd-mmm-yyyy': '%d-%b-%Y',
        'yyyy-mm-dd': '%Y-%m-%d',
        'd de mmm de yyyy': '%d de %B de %Y',
        'dd/mmm/yyyy hh:mm': '%d/%b/%Y %H:%M',
        'dd-mmm-yyyy hh:mm': '%d-%b-%Y %H:%M',
    }
    return formatos_fecha.get(formato_simplificado, '%d/%m/%Y')


def AplicarFormatoAvanzado(valor, formato):
    """
    Aplica formato avanzado a un valor basándose en `formato` (diccionario).
    Soporta:
      - formato de fecha (clave 'fecha')
      - número con decimales, separador decimal, símbolo y posición
    Si no puede convertir a número/fecha, devuelve el valor original.
    """
    if formato and pd.notna(valor):
        # Fechas
        if 'fecha' in formato:
            formato_fecha = TraducirFormatoFecha(formato['fecha'])
            if isinstance(valor, (pd.Timestamp, datetime)):
                return valor.strftime(formato_fecha)

        # Números
        try:
            patron = re.compile(r'{(.*?)}')
            match = patron.search(str(valor))
            valor_sin_formato = valor
            texto_formato = ''
            if match:
                valor_sin_formato = patron.sub('', valor).strip()
                texto_formato = valor.replace(valor_sin_formato, '')

                valor_sin_formato = valor_sin_formato.replace(',', '.')

            valor_float = float(valor_sin_formato)

            decimales = int(formato.get('decimales', 0))
            valor = f"{valor_float:.{decimales}f}"

            sep_decimal = formato.get('sep_decimal', '.')
            sep_miles = ',' if sep_decimal == '.' else '.'

            if sep_decimal == ',':
                valor_formateado = f"{valor_float:,.{decimales}f}".replace(',', 'X').replace('.', ',').replace('X', sep_miles)
            else:
                valor_formateado = f"{valor_float:,.{decimales}f}".replace(',', sep_miles)

            if 'posicion' in formato:
                if formato['posicion'] == 'f':
                    return f"{valor_formateado}{formato['simbolo']}{texto_formato}"
                elif formato['posicion'] == 'i':
                    return f"{formato['simbolo']}{valor_formateado}{texto_formato}"

            return valor_formateado

        except Exception:
            # Si falla la conversión a float, devolvemos el valor tal cual
            pass

    return valor


# =========================================================
# LECTURA DEL ARCHIVO EXCEL Y CREACIÓN DE ESTRUCTURA DE SLIDES
# =========================================================
def ImportarDatosExcel(prs):
    """
    Lee el archivo Excel `INPUT_EXCEL_CFG` y construye la estructura `slide_list`
    que describe las diapositivas, placeholders y elementos a insertar.
    Retorna slide_list.
    """
    if not INPUT_EXCEL_CFG:
        raise ValueError("INPUT_EXCEL_CFG no está configurado.")

    slide_list = []

    # Leer la hoja principal 'Presentación' con pandas y openpyxl (para colores de celda)
    df = pd.read_excel(INPUT_EXCEL_CFG, sheet_name='Presentación')
    wb = openpyxl.load_workbook(INPUT_EXCEL_CFG)
    ws = wb['Presentación']

    for index, row in df.iterrows():
        nombre_layout = row['DISEÑO_DIAPOSITIVA']
        placeholder_id = row['NUM_MARCADOR']
        nivel = int(row['NIVEL_TEXTO'].replace("N", "")) if pd.notna(row['NIVEL_TEXTO']) else None
        texto_run = str(row['TEXTO']) if pd.notna(row['TEXTO']) else ""
        negrita = row['NEGRITA'] == "Sí"
        cursiva = row['CURSIVA'] == "Sí"
        subrayado = row['SUBRAYADO'] == "Sí"
        tamaño_texto = int(row['TAMAÑO_TXT']) if pd.notna(row['TAMAÑO_TXT']) else None
        fuente = row['FUENTE'] if pd.notna(row['FUENTE']) else None
        img_path = row['IMG_PATH'] if pd.notna(row['IMG_PATH']) else None
        img_modo = row['IMG_MODO'] if pd.notna(row['IMG_MODO']) else None
        rec_offset_izq_porc = float(row['REC_OFFSET_IZQ_PORC']) if pd.notna(row['REC_OFFSET_IZQ_PORC']) else 0.0
        rec_offset_der_porc = float(row['REC_OFFSET_DER_PORC']) if pd.notna(row['REC_OFFSET_DER_PORC']) else 0.0
        rec_offset_sup_porc = float(row['REC_OFFSET_SUP_PORC']) if pd.notna(row['REC_OFFSET_SUP_PORC']) else 0.0
        rec_offset_inf_porc = float(row['REC_OFFSET_INF_PORC']) if pd.notna(row['REC_OFFSET_INF_PORC']) else 0.0
        ancho_img_cm = float(row['ANCHO_IMG_CM']) if pd.notna(row['ANCHO_IMG_CM']) else None
        alto_img_cm = float(row['ALTO_IMG_CM']) if pd.notna(row['ALTO_IMG_CM']) else None
        img_alinear_v = row['IMG_ALINEAR_V'] if pd.notna(row['IMG_ALINEAR_V']) else None
        img_alinear_h = row['IMG_ALINEAR_H'] if pd.notna(row['IMG_ALINEAR_H']) else None
        tabla = row['TABLA'] if pd.notna(row['TABLA']) else None
        estilo_tabla = row['ESTILO_TABLA'] if pd.notna(row['ESTILO_TABLA']) else None
        hoja_graf = row['HOJA_GRAF'] if pd.notna(row['HOJA_GRAF']) else None
        titulo_graf = row['TITULO_GRAF'] if pd.notna(row['TITULO_GRAF']) else None
        espacio_titulo_cm = row['ESPACIO_TITULO_CM'] if pd.notna(row['ESPACIO_TITULO_CM']) else 2
        tipo_graf = row['TIPO_GRAF'] if pd.notna(row['TIPO_GRAF']) else None
        graf_col_categorias = row['GRAF_COL_CATEGORIAS'] if pd.notna(row['GRAF_COL_CATEGORIAS']) else None
        graf_col_datos = row['GRAF_COL_DATOS'] if pd.notna(row['GRAF_COL_DATOS']) else None
        inv_orden_datos_graf = row['INV_ORDEN_DATOS_GRAF'] == "Sí"
        colores_graf = row['COLORES_GRAF'] if pd.notna(row['COLORES_GRAF']) else None
        pos_leyenda = row['POS_LEYENDA'] if pd.notna(row['POS_LEYENDA']) else None
        estilo_grid = row['ESTILO_GRID'] if pd.notna(row['ESTILO_GRID']) else None

        # Leer color de la celda COLOR_TXT usando openpyxl (fila index+2; pandas header ocupa fila 1)
        cell = ws.cell(row=index + 2, column=df.columns.get_loc('COLOR_TXT') + 1)
        color_celda = cell.fill.fgColor
        r, g, b = None, None, None

        if getattr(color_celda, 'type', None) == "rgb" and isinstance(getattr(color_celda, 'rgb', None), str):
            color_hex = color_celda.rgb
            if len(color_hex) == 8 and color_hex != "00000000":
                r, g, b = HexToRgb(color_hex[2:])  # quitar canal alpha si existe
        elif getattr(color_celda, 'type', None) == "theme":
            raise ValueError(
                f"El color en la fila {index + 2} columna 'COLOR_TXT' es un color de tema. "
                f"Por favor, cambie el color a un valor explícito (no de tema) en el archivo Excel."
            )

        # -----------------------------------------------------
        # Casos detectados en la fila del Excel
        # -----------------------------------------------------
        if pd.notna(nombre_layout):
            # Buscar layout_id dentro de prs.slidelayouts por nombre
            layout_id = None
            for i, layout in enumerate(prs.slide_layouts):
                if layout.name == nombre_layout:
                    layout_id = i
                    break
            if layout_id is None:
                row_error = 2 + index
                raise ValueError(f"No se encontró un diseño de diapositiva con el nombre: {nombre_layout} - FILA {row_error} / COLUMNA \"DISEÑO_DIAPOSITIVA\"")
            print(f"{nombre_layout} - Idx: {layout_id}")
            slide_list.append({
                'layout_name': nombre_layout,
                'layout': layout_id,
                'placeholders': []
            })

        elif pd.notna(placeholder_id):
            layout_id = slide_list[-1]['layout']
            valid_placeholder_ids = [ph.placeholder_format.idx for ph in prs.slide_layouts[layout_id].placeholders]
            if placeholder_id not in valid_placeholder_ids:
                row_error = 2 + index
                raise ValueError(f"No se encontró el marcaddor con ID {int(placeholder_id)} en el diseño de diapositiva \"{slide_list[-1]['layout_name']}\" - FILA {row_error} / COLUMNA \"NUM_MARCADOR\"")
            slide_list[-1]['placeholders'].append({
                'placeholder_id': placeholder_id,
                'elementos': []
            })

        elif nivel != None:
            slide_list[-1]['placeholders'][-1]['elementos'].append({
                'runs': [],
                'nivel': nivel
            })

        elif texto_run != "":
            slide_list[-1]['placeholders'][-1]['elementos'][-1]['runs'].append(
                {
                    'texto': texto_run,
                    'negrita': negrita,
                    'cursiva': cursiva,
                    'subrayado': subrayado,
                    'tamaño_txt': tamaño_texto,
                    'color_txt': [r, g, b] if r != None else None,
                    'fuente': fuente
                })

        elif img_path != None:
            slide_list[-1]['placeholders'][-1]['elementos'].append({
                'img_path': img_path,
                'img_param_dict': {
                    'img_modo': img_modo,
                    'rec_offset_izq_porc': rec_offset_izq_porc,
                    'rec_offset_der_porc': rec_offset_der_porc,
                    'rec_offset_sup_porc': rec_offset_sup_porc,
                    'rec_offset_inf_porc': rec_offset_inf_porc,
                    'ancho_img_cm': ancho_img_cm,
                    'alto_img_cm': alto_img_cm,
                    'img_alinear_v': img_alinear_v,
                    'img_alinear_h': img_alinear_h,
                }
            })

        elif tabla != None:
            df_tabla = pd.read_excel(INPUT_EXCEL_CFG, sheet_name=tabla)
            formatos, df_tabla = ExtraerFormatosAvanzados(df_tabla)
            tabla_format = []
            tabla_format.append(list(df_tabla.columns))
            for row_idx in range(df_tabla.shape[0]):
                row_values = []
                for col_idx in range(df_tabla.shape[1]):
                    titulo_original = list(formatos.keys())[col_idx]
                    formato = formatos[titulo_original]
                    valor = df_tabla.iloc[row_idx, col_idx]
                    valor_formateado = AplicarFormatoAvanzado(valor, formato)
                    row_values.append(valor_formateado)
                tabla_format.append(row_values)
            slide_list[-1]['placeholders'][-1]['elementos'].append({
                'tabla': tabla_format,
                'estilo_tabla': estilo_tabla,
                'tamaño_txt': tamaño_texto,
                'fuente': fuente,
            })

        elif hoja_graf != None:
            df_datos_graf = pd.read_excel(INPUT_EXCEL_CFG, sheet_name=hoja_graf)
            slide_list[-1]['placeholders'][-1]['elementos'].append({
                'df_datos_graf': df_datos_graf,
                'titulo_graf': titulo_graf,
                'espacio_titulo_cm': espacio_titulo_cm,
                'tipo_graf': tipo_graf,
                'graf_col_categorias': graf_col_categorias,
                'graf_col_datos': graf_col_datos,
                'inv_orden_datos_graf': inv_orden_datos_graf,
                'colores_graf': colores_graf,
                'pos_leyenda': pos_leyenda,
                'estilo_grid': estilo_grid,
                'negrita': negrita,
                'tamaño_texto': tamaño_texto,
                'fuente': fuente,
            })

    return slide_list


# =========================================================
# UTILIDAD: IMPRIMIR NOMBRES DE LAYOUTS (AYUDA)
# =========================================================
def ImprimirDiseñosPresentacion(prs):
    """
    Imprime por consola los nombres de los layouts de la presentación `prs`.
    Útil para depurar y encontrar el nombre de layout que se desea usar.
    """
    print("LISTA DE DISEÑOS DE DIAPOSITIVAS:")
    for layout in prs.slide_layouts:
        print(layout.name)
    print("")


def ExportarNombrePlaceholders(input_pptx, output_path):
    """
    Crea una presentación que contiene números y nombres de placeholders de cada layout de la plantilla.
    Guarda el archivo 'Marcadores.pptx' en output_path.
    """
    if not input_pptx or not output_path:
        raise ValueError("Debe configurar las rutas de entrada y salida antes de exportar marcadores.")

    prs = Presentation(input_pptx)
    for layout_id, layout in enumerate(prs.slide_layouts):
        slide = CrearDiapositiva(prs, layout_id)
        for ph in layout.placeholders:
            try:
                text = str(ph.placeholder_format.idx) + " - " + ph.name
                runs_list = [{'texto': text}]
                AñadirTextoPlaceholder(slide, ph.placeholder_format.idx, runs_list, 0, 0)
            except KeyError:
                pass

    marcadores_path = os.path.join(output_path, "Marcadores.pptx")
    prs.save(marcadores_path)
    print(f"Marcadores guardados en: {marcadores_path}")


# =========================================================
# RUTINA PRINCIPAL
# =========================================================
def main():
    """
    Flujo principal:
      - Verifica configuración global
      - Crea prs desde plantilla
      - Importa la configuración desde Excel
      - Itera slide_list para crear cada diapositiva y sus elementos
      - Guarda la presentación final
    """
    global INPUT_PPTX_TEMPLATE, INPUT_EXCEL_CFG, OUTPUT_PATH, OUTPUT_FILE_NAME

    if not INPUT_PPTX_TEMPLATE or not INPUT_EXCEL_CFG or not OUTPUT_PATH or not OUTPUT_FILE_NAME:
        raise ValueError("Las rutas de entrada, salida y el nombre del archivo deben configurarse antes de ejecutar.")

    prs = Presentation(INPUT_PPTX_TEMPLATE)
    slide_list = ImportarDatosExcel(prs)

    for slide_dict in slide_list:
        layout_id = slide_dict['layout']
        slide = CrearDiapositiva(prs, layout_id)

        for ph_dict in slide_dict['placeholders']:
            placeholder_id = ph_dict['placeholder_id']

            for elem_idx, elem_dict in enumerate(ph_dict['elementos']):
                if ('nivel' in elem_dict):
                    nivel = elem_dict['nivel']
                    runs_list = elem_dict['runs']
                    AñadirTextoPlaceholder(slide, placeholder_id, runs_list, nivel, elem_idx)

                elif ('img_path' in elem_dict):
                    ph = slide.placeholders[placeholder_id]
                    AñadirImagenPlaceholder(slide, elem_dict['img_path'], ph, elem_dict['img_param_dict'])

                elif ('tabla' in elem_dict):
                    AñadirTablaPlaceholder(slide, placeholder_id, elem_dict)

                elif ('df_datos_graf' in elem_dict):
                    AñadirGraficoPlaceholder(slide, placeholder_id, elem_dict)

    guardar_presentacion(prs, OUTPUT_PATH, OUTPUT_FILE_NAME)
    print("La presentación se ha creado correctamente.")


if __name__ == '__main__':
    main()
