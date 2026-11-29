# -*- coding: utf-8 -*-
"""
Construye el documento Word (.docx) de:
'Ejercicios de pruebas de Correlación, Regresión Lineal Simple, Regresión lineal múltiple y modelos de regresión no lineales'
preservando al 100% el formato institucional de la Universidad Privada de Tacna,
incorporando las tablas de IBM SPSS Statistics en alta resolución y los gráficos
con la paleta de colores de Fabrizio (#4A7BB7, #72A868, #DFAF5B), además de la
metodología de 'Modelos de regresiones no lineales.docx' resuelta con el docente.
"""

import os
import copy
import docx
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn
from docx.parts.document import DocumentPart


def _custom_next_id(self):
    used_ids = set()
    for part in self.package.parts:
        if hasattr(part, "_element") and part._element is not None:
            for s in part._element.xpath("//@id"):
                if s.isdigit():
                    val = int(s)
                    if val < 1000000:
                        used_ids.add(val)
    return (max(used_ids) + 1) if used_ids else 2000


DocumentPart.next_id = property(_custom_next_id)

BASE_DIR = r"c:\Users\PC\Desktop\Estats"
TEMPLATE_DOCX = os.path.join(BASE_DIR, "Ejercicios U Mann-Whitney_Original.docx")
OUT_RESUELTO_DOCX = os.path.join(BASE_DIR, "Ejercicio correlaciones y regresiones_Resuelto.docx")
OUT_MAIN_DOCX = os.path.join(BASE_DIR, "Ejercicio correlaciones y regresiones.docx")
OUT_NLR_DOCX = os.path.join(BASE_DIR, "Modelos de regresiones no lineales_Resuelto.docx")
IMG_DIR = os.path.join(BASE_DIR, "generated_corr_reg_images")


def build_document():
    doc = docx.Document(TEMPLATE_DOCX)

    p1_pPr_xml = copy.deepcopy(doc.paragraphs[1]._p.pPr)  # Título 14pt centrado
    p3_pPr_xml = copy.deepcopy(doc.paragraphs[3]._p.pPr)  # Banner gris #D4D4D4
    p4_pPr_xml = copy.deepcopy(doc.paragraphs[4]._p.pPr)  # Lista numerada (1., 2., ...)
    tbl_template = copy.deepcopy(doc.tables[1]._tbl)

    body = doc._body._element
    for child in list(body):
        tag = child.tag.split("}")[-1]
        if tag in ("p", "tbl"):
            body.remove(child)

    def set_run_font(run, font_size=11, bold=False, italic=False, subscript=False, superscript=False):
        run.font.name = "Calibri"
        run.font.size = Pt(font_size)
        run.bold = bold
        run.italic = italic
        run.font.subscript = subscript
        run.font.superscript = superscript
        rPr = run._r.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        rFonts.set(qn("w:ascii"), "Calibri")
        rFonts.set(qn("w:hAnsi"), "Calibri")
        rFonts.set(qn("w:cs"), "Calibri")

    def add_p(text="", bold_prefix="", pPr_template=None, space_before=4, space_after=4,
              align=WD_ALIGN_PARAGRAPH.JUSTIFY, font_size=11, bold=False, indent_left=Inches(0.25),
              hypothesis=None):
        p = doc.add_paragraph()
        if pPr_template is not None:
            if p._p.pPr is not None:
                p._p.remove(p._p.pPr)
            p._p.insert(0, copy.deepcopy(pPr_template))
        else:
            p.alignment = align
            p.paragraph_format.space_before = Pt(space_before)
            p.paragraph_format.space_after = Pt(space_after)
            p.paragraph_format.line_spacing = 1.15
            if indent_left is not None:
                p.paragraph_format.left_indent = indent_left

        if hypothesis is not None:
            sub_digit, body_txt = hypothesis
            r1 = p.add_run("H")
            set_run_font(r1, font_size=font_size, bold=False)
            r2 = p.add_run(sub_digit)
            set_run_font(r2, font_size=font_size, bold=False, subscript=True)
            r3 = p.add_run(f": {body_txt}")
            set_run_font(r3, font_size=font_size, bold=False)
            return p

        if bold_prefix:
            rb = p.add_run(bold_prefix)
            set_run_font(rb, font_size=font_size, bold=True)
        if text:
            rt = p.add_run(text)
            set_run_font(rt, font_size=font_size, bold=bold)
        return p

    def add_formula_quad_p(prefix_text, x_str, suffix_sq="2", indent_left=Inches(0.5)):
        """Escribe fórmulas del tipo y = b0 + b1x + b2x² con superíndice como en el doc del docente."""
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.left_indent = indent_left

        r_main = p.add_run(f"{prefix_text}{x_str}")
        set_run_font(r_main, font_size=11, bold=False)
        if suffix_sq:
            r_sup = p.add_run(suffix_sq)
            set_run_font(r_sup, font_size=11, bold=False, superscript=True)
        return p

    def add_multi_row_table(rows_matrix, font_size=10.5):
        nrows = len(rows_matrix)
        ncols = max(len(r) for r in rows_matrix)
        tbl = doc.add_table(rows=nrows, cols=ncols)

        tbl._tbl.remove(tbl._tbl.tblPr)
        tbl._tbl.insert(0, copy.deepcopy(tbl_template.tblPr))
        if tbl._tbl.tblGrid is not None:
            tbl._tbl.remove(tbl._tbl.tblGrid)

        for r_idx, r_vals in enumerate(rows_matrix):
            row = tbl.rows[r_idx]
            for c_idx in range(ncols):
                val_str = str(r_vals[c_idx]) if c_idx < len(r_vals) else ""
                cell = row.cells[c_idx]
                tcPr = cell._tc.get_or_add_tcPr()
                for old_w in tcPr.xpath("./w:tcW"):
                    tcPr.remove(old_w)
                tcPr.insert(0, parse_xml(f'<w:tcW {nsdecls("w")} w:w="0" w:type="auto"/>'))
                borders_xml = parse_xml(
                    f'<w:tcBorders {nsdecls("w")}>'
                    '<w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
                    '<w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
                    '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
                    '<w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
                    "</w:tcBorders>"
                )
                tcPr.append(borders_xml)
                if ncols <= 11:
                    tcPr.append(parse_xml(f'<w:noWrap {nsdecls("w")}/>'))
                tcPr.append(parse_xml(f'<w:vAlign {nsdecls("w")} w:val="center"/>'))

                p = cell.paragraphs[0]
                p.paragraph_format.space_before = Pt(1)
                p.paragraph_format.space_after = Pt(1)
                p.paragraph_format.line_spacing = 1.05
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
                r = p.add_run(val_str)
                set_run_font(r, font_size=font_size, bold=False)
        return tbl

    def add_img(img_name, width_inches=4.8):
        img_path = os.path.join(IMG_DIR, img_name)
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(6)
        r = p.add_run()
        r.add_picture(img_path, width=Inches(width_inches))
        return p

    # =========================================================================
    # TÍTULO PRINCIPAL DEL DOCUMENTO
    # =========================================================================
    add_p(
        "Ejercicios de pruebas de Correlación, Regresión Lineal Simple, Regresión lineal múltiple y modelos de regresión no lineales",
        pPr_template=p1_pPr_xml,
        font_size=14,
        bold=True,
    )
    add_p("", space_before=0, space_after=4, indent_left=None)

    # =========================================================================
    # SECCIÓN 1: PRUEBAS DE CORRELACIÓN
    # =========================================================================
    add_p("Pruebas de correlación", pPr_template=p3_pPr_xml, bold=True)

    # --- EJERCICIO 1 ---
    add_p(
        "En una empresa, se desea analizar la relación entre el uso de la CPU y la latencia de respuesta en sus servidores web. Se tiene un conjunto de datos que incluye el uso de la CPU (en porcentaje) y la latencia de respuesta (en milisegundos) de varios servidores durante un periodo de tiempo.",
        pPr_template=p4_pPr_xml,
    )
    add_multi_row_table([
        ["Uso de CPU (%)", 18, 32, 42, 49, 58, 72, 81, 93],
        ["Latencia de Respuesta (ms)", 41, 63, 67, 71, 78, 87, 94, 125],
    ])
    add_p("a)  Realizar la prueba de hipótesis (Ritual de la significancia estadística)", bold=True, space_before=6)
    add_p("PASO 1: Planteamiento de hipótesis", bold=True, indent_left=Inches(0.35))
    add_p(hypothesis=("0", "No existe relación significativa entre el uso de la CPU y la latencia de respuesta en los servidores web (r = 0)."), indent_left=Inches(0.35))
    add_p(hypothesis=("1", "Existe relación significativa entre el uso de la CPU y la latencia de respuesta en los servidores web (r ≠ 0)."), indent_left=Inches(0.35))
    add_p("PASO 2: Determinar el nivel de significancia", bold=True, indent_left=Inches(0.35))
    add_p("5% (0.05)", indent_left=Inches(0.35))
    add_p("PASO 3: Prueba de normalidad (Shapiro-Wilk)", bold=True, indent_left=Inches(0.35))
    add_img("ex1_normality.png", width_inches=4.9)
    add_p("Dado que los p-valores de Shapiro-Wilk para Uso de CPU (0.976) y Latencia de Respuesta (0.867) son mayores que el nivel de significancia (0.05), se concluye que ambas variables presentan distribución normal.", indent_left=Inches(0.35))
    add_p("PASO 4: Determinar la prueba estadística", bold=True, indent_left=Inches(0.35))
    add_p("Coeficiente de correlación r de Pearson (prueba paramétrica).", indent_left=Inches(0.35))
    add_p("PASO 5: Contrastación de hipótesis", bold=True, indent_left=Inches(0.35))
    add_img("ex1_corr.png", width_inches=4.8)
    add_p("Dado que, el p valor (0.000) es menor que el nivel de significancia (0.05), es probable que se rechace la hipótesis nula.", indent_left=Inches(0.35))
    add_p("PASO 6: Conclusión estadística", bold=True, indent_left=Inches(0.35))
    add_p("A un margen de error del 5% se concluye que, existe una relación lineal directa y estadísticamente significativa entre el uso de la CPU y la latencia de respuesta en los servidores web.", indent_left=Inches(0.35))
    add_p("PASO 7: Conclusión administrativa", bold=True, indent_left=Inches(0.35))
    add_p("Es favorable implementar políticas de balanceo de carga y monitoreo de CPU en los servidores web, porque ha mostrado efectividad en los datos mostrados y en sus respectivas pruebas, uno de los factores fue el alto grado de asociación lineal encontrado entre la saturación de CPU y la latencia (96.4%).", indent_left=Inches(0.35))

    add_p("b)  Interpretar el coeficiente de correlación entre el uso de la CPU y la latencia de respuesta.", bold=True, space_before=6)
    add_p("El coeficiente de correlación de Pearson es r = 0.964 (p < 0.001), lo que indica una correlación lineal positiva muy alta (96.4% de asociación lineal directa) entre el porcentaje de uso de la CPU y la latencia de respuesta en milisegundos.", indent_left=Inches(0.35))

    add_p("c)  Interpreta el resultado: ¿existe una relación fuerte entre el uso de la CPU y la latencia de respuesta? ¿Es positiva o negativa?", bold=True, space_before=6)
    add_p("Sí, existe una relación lineal muy fuerte y positiva (r = 0.964 > 0.90): a medida que aumenta el porcentaje de uso de la CPU en el servidor web, la latencia de respuesta se incrementa de manera directa y proporcional.", indent_left=Inches(0.35), space_after=10)

    # --- EJERCICIO 2 ---
    add_p(
        "Un ingeniero de sistemas está evaluando la eficiencia de un nuevo algoritmo de compresión de datos. Tiene datos sobre el tamaño del archivo original (en MB) y el tamaño del archivo comprimido (en MB) para varios archivos de prueba.",
        pPr_template=p4_pPr_xml,
    )
    add_multi_row_table([
        ["Tamaño Original (MB)", 48, 77, 98, 120, 135, 151, 177, 192, 199, 205],
        ["Tamaño Comprimido (MB)", 27, 31, 43, 55, 63, 73, 85, 93, 98, 110],
    ])
    add_p("a)  Realizar la prueba de hipótesis (Ritual de la significancia estadística)", bold=True, space_before=6)
    add_p("PASO 1: Planteamiento de hipótesis", bold=True, indent_left=Inches(0.35))
    add_p(hypothesis=("0", "No existe relación significativa entre el tamaño del archivo original y el tamaño del archivo comprimido (r = 0)."), indent_left=Inches(0.35))
    add_p(hypothesis=("1", "Existe relación significativa entre el tamaño del archivo original y el tamaño del archivo comprimido (r ≠ 0)."), indent_left=Inches(0.35))
    add_p("PASO 2: Determinar el nivel de significancia", bold=True, indent_left=Inches(0.35))
    add_p("5% (0.05)", indent_left=Inches(0.35))
    add_p("PASO 3: Prueba de normalidad (Shapiro-Wilk)", bold=True, indent_left=Inches(0.35))
    add_img("ex2_normality.png", width_inches=4.9)
    add_p("Dado que los p-valores de Shapiro-Wilk para Tamaño Original (0.567) y Tamaño Comprimido (0.725) son mayores que el nivel de significancia (0.05), los datos presentan distribución normal.", indent_left=Inches(0.35))
    add_p("PASO 4: Determinar la prueba estadística", bold=True, indent_left=Inches(0.35))
    add_p("Coeficiente de correlación r de Pearson (prueba paramétrica).", indent_left=Inches(0.35))
    add_p("PASO 5: Contrastación de hipótesis", bold=True, indent_left=Inches(0.35))
    add_img("ex2_corr.png", width_inches=4.8)
    add_p("Dado que, el p valor (0.000) es menor que el nivel de significancia (0.05), es probable que se rechace la hipótesis nula.", indent_left=Inches(0.35))
    add_p("PASO 6: Conclusión estadística", bold=True, indent_left=Inches(0.35))
    add_p("A un margen de error del 5% se concluye que, existe una relación lineal directa y estadísticamente significativa entre el tamaño del archivo original y el tamaño del archivo comprimido.", indent_left=Inches(0.35))
    add_p("PASO 7: Conclusión administrativa", bold=True, indent_left=Inches(0.35))
    add_p("Es favorable implementar el nuevo algoritmo de compresión de datos, porque ha mostrado efectividad en los datos mostrados y en sus respectivas pruebas, uno de los factores fue la proporción constante de compresión alcanzada con una correlación de 98.9%.", indent_left=Inches(0.35))

    add_p("b)  Calcula el coeficiente de correlación entre el tamaño del archivo original y el tamaño del archivo comprimido.", bold=True, space_before=6)
    add_p("El coeficiente de correlación lineal de Pearson calculado en SPSS es r = 0.989 (con p-valor < 0.001).", indent_left=Inches(0.35))

    add_p("c)  Interpreta el resultado: ¿es el algoritmo de compresión eficiente en términos de mantener una relación proporcional entre los tamaños original y comprimido?", bold=True, space_before=6)
    add_p("Sí, al presentar un coeficiente r = 0.989 (muy cercano a 1.000), el algoritmo mantiene una relación altamente proporcional y estable entre el tamaño de entrada y el tamaño comprimido (comprimiendo los archivos a cerca del 48%–54% de su tamaño original de manera predecible).", indent_left=Inches(0.35))

    add_p("d)  ¿Qué conclusión podrías sacar sobre la efectividad del algoritmo a partir de la correlación?", bold=True, space_before=6)
    add_p("Se concluye que el algoritmo de compresión es altamente efectivo, estable y escalable, dado que su rendimiento no sufre distorsiones ni pérdida de proporcionalidad conforme los archivos crecen desde 48 MB hasta 205 MB.", indent_left=Inches(0.35), space_after=10)

    # --- EJERCICIO 3 ---
    add_p(
        "Una empresa de tecnología quiere evaluar la relación entre la carga del servidor (número de procesos en ejecución) y los tiempos de respuesta del sistema. Los datos recolectados no presentan una distribución normal, con valores que varían ampliamente.",
        pPr_template=p4_pPr_xml,
    )
    add_multi_row_table([
        ["Carga del servidor", 10, 20, 15, 30, 25, 5, 40, 35, 50, 100],
        ["Tiempo de respuesta (ms)", 150, 200, 180, 250, 230, 120, 300, 280, 350, 330],
    ])
    add_p("a)  Realizar la prueba de hipótesis (Ritual de la significancia estadística)", bold=True, space_before=6)
    add_p("PASO 1: Planteamiento de hipótesis", bold=True, indent_left=Inches(0.35))
    add_p(hypothesis=("0", "No existe relación monótona significativa entre la carga del servidor y los tiempos de respuesta del sistema (ρ = 0)."), indent_left=Inches(0.35))
    add_p(hypothesis=("1", "Existe relación monótona significativa entre la carga del servidor y los tiempos de respuesta del sistema (ρ ≠ 0)."), indent_left=Inches(0.35))
    add_p("PASO 2: Determinar el nivel de significancia", bold=True, indent_left=Inches(0.35))
    add_p("5% (0.05)", indent_left=Inches(0.35))
    add_p("PASO 3: Prueba de normalidad (Shapiro-Wilk)", bold=True, indent_left=Inches(0.35))
    add_img("ex3_normality.png", width_inches=4.9)
    add_p("Dado que el p-valor de Shapiro-Wilk para la variable Carga del servidor (0.044) es menor que el nivel de significancia (0.05), se confirma que los datos no presentan una distribución normal.", indent_left=Inches(0.35))
    add_p("PASO 4: Determinar la prueba estadística", bold=True, indent_left=Inches(0.35))
    add_p("Coeficiente de correlación por rangos Rho de Spearman (prueba no paramétrica).", indent_left=Inches(0.35))
    add_p("PASO 5: Contrastación de hipótesis", bold=True, indent_left=Inches(0.35))
    add_img("ex3_corr.png", width_inches=5.1)
    add_p("Dado que, el p valor (0.000) es menor que el nivel de significancia (0.05), es probable que se rechace la hipótesis nula.", indent_left=Inches(0.35))
    add_p("PASO 6: Conclusión estadística", bold=True, indent_left=Inches(0.35))
    add_p("A un margen de error del 5% se concluye que, existe una relación monótona directa y estadísticamente significativa entre la carga del servidor y los tiempos de respuesta del sistema.", indent_left=Inches(0.35))
    add_p("PASO 7: Conclusión administrativa", bold=True, indent_left=Inches(0.35))
    add_p("Es favorable implementar un control de concurrencia de procesos en el servidor, porque ha mostrado efectividad en los datos mostrados y en sus respectivas pruebas, uno de los factores fue la alta correlación por rangos entre la carga de procesos y el tiempo de respuesta (98.8%).", indent_left=Inches(0.35))

    add_p("b)  Calcula el coeficiente de correlación de entre la carga del servidor y el tiempo de respuesta.", bold=True, space_before=6)
    add_p("El coeficiente de correlación no paramétrico Rho de Spearman es ρ = 0.988 (p < 0.001).", indent_left=Inches(0.35))

    add_p("c)  Interpreta el resultado: ¿existe una relación monótona entre la carga del servidor y los tiempos de respuesta? ¿Es esta relación positiva o negativa?", bold=True, space_before=6)
    add_p("Sí, existe una relación monótona muy fuerte y positiva (ρ = 0.988): a medida que se incrementa el número de procesos en ejecución (carga del servidor), los tiempos de respuesta del sistema aumentan de forma consistente.", indent_left=Inches(0.35), space_after=10)

    # =========================================================================
    # SECCIÓN 2: REGRESIONES LINEAL SIMPLE Y MÚLTIPLE
    # =========================================================================
    add_p("Regresiones lineal simple y múltiple", pPr_template=p3_pPr_xml, bold=True)

    # --- EJERCICIO 4 ---
    add_p(
        "Un ingeniero de sistemas desea predecir el consumo de memoria (en GB) de una aplicación en función del número de usuarios activos. Los datos recolectados son los siguientes:",
        pPr_template=p4_pPr_xml,
    )
    add_multi_row_table([
        ["Usuarios Activos", 45, 123, 164, 198, 225, 305, 351, 401, 135, 553],
        ["Consumo de Memoria (GB)", 2.4, 3.0, 3.3, 4.0, 4.5, 5.1, 5.5, 5.8, 6.5, 7.4],
    ])
    add_p("a)  Realiza una regresión lineal simple para predecir el consumo de memoria en función del número de usuarios activos.", bold=True, space_before=6)
    add_p("PASO 1: Planteamiento de hipótesis del modelo lineal", bold=True, indent_left=Inches(0.35))
    add_p(hypothesis=("0", "El número de usuarios activos no influye linealmente de forma significativa en el consumo de memoria (β₁ = 0)."), indent_left=Inches(0.35))
    add_p(hypothesis=("1", "El número de usuarios activos influye linealmente de forma significativa en el consumo de memoria (β₁ ≠ 0)."), indent_left=Inches(0.35))
    add_p(" 5% (0.05)", bold_prefix="PASO 2: Nivel de significancia:", indent_left=Inches(0.35))
    add_p("PASO 3: Tablas de regresión lineal en IBM SPSS", bold=True, indent_left=Inches(0.35))
    add_img("ex4_model.png", width_inches=4.7)
    add_p("Ecuación de regresión lineal simple ajustada:", bold=True, indent_left=Inches(0.35))
    add_p("y = b0 + b1x", indent_left=Inches(0.5))
    add_p("y = 2.691 + 0.008(x)    (Con precisión completa: y = 2.6908 + 0.008237x)", indent_left=Inches(0.5))
    add_p("Contrastación y conclusión estadística:", bold=True, indent_left=Inches(0.35))
    add_p("Dado que el p-valor del ANOVA y de la pendiente (0.007) es menor que el nivel de significancia (0.05), se rechaza la hipótesis nula. A un margen de error del 5% se concluye que el modelo de regresión lineal simple es estadísticamente significativo (F = 12.742, R² = 0.614).", indent_left=Inches(0.35))

    add_p("b)  Interpreta la pendiente y el intercepto de la regresión, y explica qué indican sobre la relación entre el número de usuarios activos y el consumo de memoria.", bold=True, space_before=6)
    add_p("• Intercepto (b0 = 2.691 GB): Indica el consumo base de memoria RAM de la aplicación cuando no hay usuarios activos conectados (0 usuarios), correspondiente a la carga base del sistema operativo y servicios de la aplicación.", indent_left=Inches(0.35))
    add_p("• Pendiente (b1 = 0.0082 GB/usuario ≈ 0.008 GB): Indica que por cada usuario activo adicional conectado a la aplicación, el consumo de memoria RAM aumenta en promedio 0.0082 GB (aproximadamente 8.24 MB por usuario, o 0.824 GB por cada 100 usuarios activos). El coeficiente de determinación R² = 0.614 indica que el número de usuarios activos explica el 61.4% de la variación en el consumo de memoria.", indent_left=Inches(0.35))

    add_p("c)  Utiliza el modelo de regresión para predecir el consumo de memoria cuando hay 375 usuarios activos.", bold=True, space_before=6)
    add_p("Reemplazando x = 375 usuarios activos en la ecuación de regresión:", indent_left=Inches(0.35))
    add_p("y = b0 + b1x", indent_left=Inches(0.5))
    add_p("y = b0 + b1(375)", indent_left=Inches(0.5))
    add_p("y = 2.691 + 0.008(375) = 5.691 GB", indent_left=Inches(0.5))
    add_p("(Empleando todos los decimales exactos del estimador: y = 2.6908 + 0.008237(375) = 5.780 GB).", indent_left=Inches(0.5), space_after=10)

    # --- EJERCICIO 5 ---
    add_p(
        "Una empresa quiere predecir el consumo de energía en sus centros de datos en función del número de servidores y la carga de trabajo. Los datos incluyen el número de servidores, la carga de trabajo (en porcentaje) y el consumo de energía (en kWh).",
        pPr_template=p4_pPr_xml,
    )
    add_multi_row_table([
        ["Número de Servidores", 10, 20, 30, 40, 50, 60, 70, 80],
        ["Carga de Trabajo (%)", 20, 25, 35, 52, 63, 71, 79, 87],
        ["Consumo de Energía (kWh)", 510, 580, 625, 735, 860, 910, 1050, 1120],
    ])
    add_p("a)  Realiza una regresión lineal múltiple para predecir el consumo de energía en función del número de servidores y la carga de trabajo.", bold=True, space_before=6)
    add_p("Tablas de regresión lineal múltiple en IBM SPSS:", bold=True, indent_left=Inches(0.35))
    add_img("ex5_model.png", width_inches=4.8)
    add_p("Ecuación del modelo de regresión lineal múltiple:", bold=True, indent_left=Inches(0.35))
    add_p("y = b0 + b1(x1) + b2(x2)", indent_left=Inches(0.5))
    add_p("y = 378.976 + 7.442(Número de Servidores) + 1.572(Carga de Trabajo %)", indent_left=Inches(0.5))

    add_p("b)  Analiza los resultados y determina cómo cada variable afecta el consumo de energía.", bold=True, space_before=6)
    add_p("• Ajuste global del modelo: El modelo de regresión lineal múltiple es altamente significativo a nivel global (F = 216.623, p < 0.001) y explica el 98.9% (R² = 0.989, R² ajustado = 0.984) de la variabilidad en el consumo de energía del centro de datos.", indent_left=Inches(0.35))
    add_p("• Constante (b0 = 378.976 kWh): Representa el consumo energético fijo o basal de la infraestructura del centro de datos (climatización, iluminación, redes).", indent_left=Inches(0.35))
    add_p("• Efecto del Número de Servidores (b1 = 7.442 kWh/servidor, Beta = 0.818): Manteniendo constante la carga de trabajo, cada servidor adicional incrementa el consumo energético en 7.442 kWh. Su coeficiente estandarizado Beta = 0.818 demuestra que el número de servidores es el factor con mayor impacto sobre el consumo de energía.", indent_left=Inches(0.35))
    add_p("• Efecto de la Carga de Trabajo (b2 = 1.572 kWh/%, Beta = 0.178): Manteniendo constante el número de servidores, por cada punto porcentual (1%) de incremento en la carga de trabajo, el consumo de energía aumenta en 1.572 kWh.", indent_left=Inches(0.35))
    add_p("• Conclusión administrativa: Es favorable implementar la consolidación y virtualización de servidores físicos en el centro de datos, porque ha mostrado efectividad en los datos mostrados y en sus respectivas pruebas, uno de los factores fue el mayor peso relativo del número de servidores activos (Beta = 81.8%) en el consumo energético total.", indent_left=Inches(0.35), space_after=10)

    # --- EJERCICIO 6 ---
    add_p(
        "Se desea predecir el rendimiento de un sistema de gestión de bases de datos (SGBD) en función del tamaño de la base de datos, el número de usuarios concurrentes, el tipo de SGBD (MySQL, PostgreSQL, Oracle) y la configuración de hardware (Básico, Intermedio, Avanzado). Los datos incluyen estas variables y el rendimiento del SGBD medido en operaciones por segundo.",
        pPr_template=p4_pPr_xml,
    )
    add_multi_row_table([
        ["Tamaño de la Base de Datos (GB)", 50, 75, 100, 125, 150, 175, 200, 225, 250],
        ["Usuarios Concurrentes", 10, 20, 30, 40, 50, 60, 70, 80, 90],
        ["Consumo de Energía (kWh)", 510, 580, 625, 735, 860, 910, 1050, 1120, ""],
        ["Tipo de SGBD", "MySQL", "PostgreSQL", "Oracle", "MySQL", "PostgreSQL", "Oracle", "MySQL", "PostgreSQL", "Oracle"],
        ["Configuración de Hardware", "Básico", "Intermedio", "Avanzado", "Básico", "Intermedio", "Avanzado", "Básico", "Intermedio", "Avanzado"],
        ["Rendimiento (Operaciones por Segundo)", 1000, 2000, 3000, 1200, 2200, 3200, 1300, 2300, 3400],
    ], font_size=9.5)

    add_p("a)  Realiza una regresión lineal múltiple para predecir el rendimiento del SGBD en función del tamaño de la base de datos, el número de usuarios concurrentes, el tipo de SGBD y la configuración de hardware (las variables cualitativas (tipo de SGBD y configuración de hardware) deben ser codificadas como variables dummy antes del análisis).", bold=True, space_before=6)
    add_p("Codificación de variables Dummy (tomando como categoría base de referencia MySQL = 0 y Hardware Básico = 0):", bold=True, indent_left=Inches(0.35))
    add_p("• Dummy_PostgreSQL (D1): 1 si el SGBD es PostgreSQL (Hardware Intermedio), 0 en otro caso.", indent_left=Inches(0.35))
    add_p("• Dummy_Oracle (D2): 1 si el SGBD es Oracle (Hardware Avanzado), 0 en otro caso.", indent_left=Inches(0.35))
    add_p("(Nota técnica de SPSS: En el diseño experimental de la tabla, el tipo de SGBD y la configuración de hardware varían de manera conjunta [MySQL=Básico, PostgreSQL=Intermedio, Oracle=Avanzado] y Usuarios Concurrentes es colineal con Tamaño de BD [Tamaño = 25 + 2.5 × Usuarios], por lo que SPSS retiene los predictores linealmente independientes con tolerancia > 0).", indent_left=Inches(0.35))
    add_img("ex6_model.png", width_inches=5.0)
    add_p("Ecuación del modelo de regresión lineal múltiple con variables Dummy:", bold=True, indent_left=Inches(0.35))
    add_p("y = 888.889 + 2.222(Tamaño_BD) + 944.444(Dummy_PostgreSQL) + 1922.222(Dummy_Oracle)", indent_left=Inches(0.45))
    add_p("(O expresado en función de Usuarios Concurrentes: y = 944.444 + 5.556(Usuarios) + 944.444(Dummy_PostgreSQL) + 1922.222(Dummy_Oracle)).", indent_left=Inches(0.45))

    add_p("b)  Interpreta los coeficientes de la regresión y evalúa qué variables (cuantitativas y cualitativas) tienen un mayor impacto en el rendimiento del SGBD.", bold=True, space_before=6)
    add_p("• Ajuste del modelo: El modelo explica el 99.9% de la varianza del rendimiento del SGBD (R² = 0.999, F = 1592.222, p < 0.001).", indent_left=Inches(0.35))
    add_p("• Impacto de las variables cualitativas (Tipo de SGBD y Configuración de Hardware): Son las variables con mayor impacto en el rendimiento. Respecto a la categoría base MySQL con hardware Básico (constante b0 = 888.889 op/s), el uso de PostgreSQL con hardware Intermedio incrementa el rendimiento en +944.444 op/s (Beta = 0.529, p < 0.001), mientras que el uso de Oracle con hardware Avanzado incrementa el rendimiento en +1922.222 op/s (Beta = 1.077, p < 0.001).", indent_left=Inches(0.35))
    add_p("• Impacto de las variables cuantitativas (Tamaño de BD / Usuarios Concurrentes): Por cada GB adicional en el tamaño de la base de datos (asociado al incremento de usuarios concurrentes en la muestra), el volumen de operaciones procesadas aumenta en +2.222 op/s (o +5.556 op/s por cada usuario concurrente adicional, Beta = 0.170, p < 0.001).", indent_left=Inches(0.35))
    add_p("• Conclusión administrativa: Es favorable implementar el motor de base de datos Oracle sobre una configuración de hardware Avanzado, porque ha mostrado efectividad en los datos mostrados y en sus respectivas pruebas, uno de los factores fue el incremento superior en rendimiento (+1922.222 operaciones por segundo) frente a las demás configuraciones.", indent_left=Inches(0.35), space_after=10)

    # =========================================================================
    # SECCIÓN 3: MODELO DE REGRESIONES NO LINEAL
    # (Siguiendo exactamente el formato de 'Modelos de regresiones no lineales.docx')
    # =========================================================================
    add_p("Modelo de Regresiones no lineal", pPr_template=p3_pPr_xml, bold=True)

    # --- EJERCICIO 7 (Resuelto en clase con el docente) ---
    add_p(
        "Se quiere predecir el consumo de energía de un servidor en función del uso de la CPU. La relación entre el uso de la CPU y el consumo de energía no es lineal y se sospecha que sigue una relación exponencial.",
        pPr_template=p4_pPr_xml,
    )
    add_multi_row_table([
        ["Uso de CPU (%)", 10, 20, 30, 40, 50, 60, 70, 80, 90, 100],
        ["Consumo de Energía (kWh)", 20, 30, 45, 70, 110, 160, 230, 320, 440, 600],
    ])
    add_p("a)  Ajusta una regresión no lineal para predecir el consumo de energía en función del uso de la CPU.", bold=True, space_before=6)
    add_p("Modelo de regresión no lineal Cuadrático (Estimación curvilínea en SPSS y predicción para x = 110):", bold=True, indent_left=Inches(0.35))
    add_formula_quad_p("y = b0 + b1x + b2", "x", "2")
    add_formula_quad_p("y = b0 + b1(110) + b2", "(110)", "2")
    add_formula_quad_p("y = 62.250 - 3.588(110) + 0.088", "(110)", "2")
    add_p("y = 732.37 kWh", indent_left=Inches(0.5))
    add_p("Modelo de regresión no lineal Exponencial en SPSS:", bold=True, indent_left=Inches(0.35))
    add_p("y = b0 · e^(b1·x)  →  y = 14.679 · e^(0.038·x)", indent_left=Inches(0.5))

    add_p("b)  Evalúa el modelo ajustado y analiza cómo se relacionan el uso de la CPU y el consumo de energía.", bold=True, space_before=6)
    add_img("ex7_curve_table.png", width_inches=5.2)
    add_p("Evaluación e interpretación del modelo:", bold=True, indent_left=Inches(0.35))
    add_p("• Tanto el modelo cuadrático (R² = 0.996, F = 837.406, Sig. < 0.001) como el modelo exponencial (R² = 0.996, F = 1950.435, Sig. < 0.001) explican el 99.6% de la variabilidad del consumo de energía.", indent_left=Inches(0.35))
    add_p("• Relación entre variables: El uso de la CPU y el consumo de energía presentan una relación creciente acelerada (convexa): en niveles bajos de uso de CPU (10%–30%) el consumo energético crece lentamente, pero al superar el 50% de uso de CPU el consumo de energía se dispara aceleradamente hasta alcanzar 600 kWh al 100% de CPU.", indent_left=Inches(0.35), space_after=10)

    # --- EJERCICIO 8 ---
    add_p(
        "Se desea predecir el rendimiento de una red en función del ancho de banda disponible. Se sospecha que la relación entre el ancho de banda y el rendimiento sigue una relación exponencial.",
        pPr_template=p4_pPr_xml,
    )
    add_multi_row_table([
        ["Ancho de Banda (Mbps)", 10, 20, 30, 40, 50, 60, 70, 80, 90, 100],
        ["Rendimiento (Mbps)", 2, 5, 9, 15, 22, 30, 40, 52, 66, 82],
    ])
    add_p("a)  Ajusta una regresión no lineal para predecir el rendimiento de la red en función del ancho de banda.", bold=True, space_before=6)
    add_p("Modelo de regresión no lineal Cuadrático (Estimación curvilínea en SPSS y predicción para x = 110 Mbps):", bold=True, indent_left=Inches(0.35))
    add_formula_quad_p("y = b0 + b1x + b2", "x", "2")
    add_formula_quad_p("y = b0 + b1(110) + b2", "(110)", "2")
    add_formula_quad_p("y = 1.800 - 0.008(110) + 0.008", "(110)", "2")
    add_p("y = 97.72 Mbps", indent_left=Inches(0.5))
    add_p("Modelo de regresión no lineal Exponencial en SPSS:", bold=True, indent_left=Inches(0.35))
    add_p("y = b0 · e^(b1·x)  →  y = 2.403 · e^(0.038·x)", indent_left=Inches(0.5))

    add_p("b)  Evalúa la idoneidad del modelo no lineal para representar la relación entre el ancho de banda y el rendimiento de la red.", bold=True, space_before=6)
    add_img("ex8_curve_table.png", width_inches=5.2)
    add_p("Evaluación e interpretación del modelo:", bold=True, indent_left=Inches(0.35))
    add_p("• El modelo no lineal es altamente idóneo y estadísticamente significativo (p < 0.001): la estimación cuadrática alcanza un ajuste prácticamente perfecto del 100% (R² = 1.000, F = 10295.919, Sig. < 0.001), mientras que el modelo exponencial alcanza un R² = 0.945 (94.5%, F = 138.503, Sig. < 0.001).", indent_left=Inches(0.35))
    add_p("• A medida que se amplía el ancho de banda disponible, el rendimiento efectivo de la red crece de manera acelerada (coeficiente cuadrático positivo b2 = 0.008), aprovechando de forma más eficiente la capacidad del canal en anchos de banda altos.", indent_left=Inches(0.35), space_after=10)

    # --- EJERCICIO 9 ---
    add_p(
        "Se quiere modelar el consumo de memoria RAM de un sistema en función del uso combinado de varias aplicaciones. Se sospecha que la relación entre el uso de aplicaciones y el consumo de memoria sigue una relación polinómica.",
        pPr_template=p4_pPr_xml,
    )
    add_multi_row_table([
        ["Uso de Aplicaciones (%)", 10, 20, 30, 40, 50, 60, 70, 80, 90, 100],
        ["Consumo de Memoria (GB)", 4, 5, 6, 7, 8, 9, 10, 11, 12, 13],
    ])
    add_p("a)  Ajusta una regresión no lineal polinómica para estimar el consumo de memoria en función del uso de aplicaciones.", bold=True, space_before=6)
    add_p("Modelo de regresión Polinómica de segundo grado (Cuadrático en SPSS y predicción para x = 110):", bold=True, indent_left=Inches(0.35))
    add_formula_quad_p("y = b0 + b1x + b2", "x", "2")
    add_formula_quad_p("y = b0 + b1(110) + b2", "(110)", "2")
    add_formula_quad_p("y = 3.000 + 0.100(110) + 0.000", "(110)", "2")
    add_p("y = 14.00 GB", indent_left=Inches(0.5))

    add_p("b)  Analiza la forma de la curva polinómica y discute cómo el aumento del uso de aplicaciones afecta el consumo de memoria.", bold=True, space_before=6)
    add_img("ex9_curve_table.png", width_inches=5.2)
    add_p("Evaluación e interpretación del modelo:", bold=True, indent_left=Inches(0.35))
    add_p("• El modelo polinómico cuadrático presenta un ajuste exacto del 100% (R² = 1.000, Sig. < 0.001), con parámetros Constante (b0) = 3.000 GB, término lineal (b1) = 0.100 GB/% y término cuadrático (b2) = 0.000.", indent_left=Inches(0.35))
    add_p("• Análisis de la curva: Dado que el coeficiente cuadrático es nulo (b2 = 0.000), la curva polinómica carece de curvatura (concavidad cero) y se reduce a una progresión constante: el sistema parte de un consumo base de 3.000 GB de RAM y por cada 10% de incremento en el uso de aplicaciones el consumo de memoria RAM aumenta exactamente en 1.000 GB.", indent_left=Inches(0.35), space_after=10)

    # --- EJERCICIO 10 ---
    add_p(
        "Se desea predecir el tiempo de respuesta de un servidor en función de la carga del servidor (número de procesos en ejecución). La relación entre la carga y el tiempo de respuesta no es lineal y se sospecha que sigue una relación logística.",
        pPr_template=p4_pPr_xml,
    )
    add_multi_row_table([
        ["Carga del Servidor", 10, 20, 30, 40, 50, 60, 70, 80, 90, 100],
        ["Tiempo de Respuesta (ms)", 100, 120, 150, 180, 200, 210, 215, 220, 225, 230],
    ])
    add_p("a)  Ajusta una regresión no lineal logística para predecir el tiempo de respuesta en función de la carga del servidor.", bold=True, space_before=6)
    add_p("Modelo de regresión no lineal Cuadrático (Estimación curvilínea en SPSS y predicción para x = 110):", bold=True, indent_left=Inches(0.35))
    add_formula_quad_p("y = b0 + b1x + b2", "x", "2")
    add_formula_quad_p("y = b0 + b1(110) + b2", "(110)", "2")
    add_formula_quad_p("y = 62.250 + 3.624(110) - 0.020", "(110)", "2")
    add_p("y = 218.89 ms", indent_left=Inches(0.5))
    add_p("Modelo de regresión no lineal Logístico en SPSS (con cota superior de saturación u = 235 ms):", bold=True, indent_left=Inches(0.35))
    add_p("y = 1 / (1/u + b0 · b1^x)  →  y = 1 / (1/235 + 0.009 · (0.957)^x)", indent_left=Inches(0.5))

    add_p("b)  Interpreta los parámetros del modelo logístico y evalúa su capacidad para predecir el tiempo de respuesta en diferentes niveles de carga.", bold=True, space_before=6)
    add_img("ex10_curve_table.png", width_inches=5.2)
    add_p("Evaluación e interpretación del modelo:", bold=True, indent_left=Inches(0.35))
    add_p("• Tanto el modelo cuadrático (R² = 0.990, F = 350.123, Sig. < 0.001) como el modelo logístico (R² = 0.989, F = 699.855, Sig. < 0.001) presentan una altísima capacidad predictiva, explicando el 99.0% y 98.9% de la variación en el tiempo de respuesta.", indent_left=Inches(0.35))
    add_p("• Interpretación de parámetros: En el modelo logístico, el factor b1 = 0.957 (< 1) refleja la tasa de desaceleración hacia la asíntota o techo de saturación del servidor (~230–235 ms), mientras que en el modelo cuadrático el coeficiente negativo b2 = -0.020 confirma la concavidad hacia abajo (desaceleración): entre 10 y 50 procesos el tiempo de respuesta sube rápidamente de 100 ms a 200 ms, pero a partir de 60 procesos la curva se estabiliza gradualmente entre 210 ms y 230 ms.", indent_left=Inches(0.35))

    # Eliminar párrafos vacíos finales si existen
    while doc.paragraphs and not doc.paragraphs[-1].text.strip() and not doc.paragraphs[-1]._p.xpath(".//w:drawing"):
        p_el = doc.paragraphs[-1]._p
        p_el.getparent().remove(p_el)

    doc.save(OUT_RESUELTO_DOCX)
    print("Saved:", OUT_RESUELTO_DOCX)
    try:
        doc.save(OUT_MAIN_DOCX)
        print("Saved:", OUT_MAIN_DOCX)
    except PermissionError:
        print("Note: OUT_MAIN_DOCX is currently open in Word, skipped overwriting it.")


if __name__ == "__main__":
    build_document()
