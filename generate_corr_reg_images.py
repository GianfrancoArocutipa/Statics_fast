# -*- coding: utf-8 -*-
"""
Genera todas las tablas de IBM SPSS Statistics (alta resolución con Playwright)
y los gráficos estadísticos con la paleta exacta de colores del examen de Fabrizio
(#4A7BB7 azul acero, #72A868 verde salvia, #DFAF5B dorado ocre, bordes negros finos,
grilla horizontal #E0E0E0 y título superior izquierdo en negrita) para los 10 ejercicios
de Correlaciones y Regresiones.
"""

import os
import numpy as np
import matplotlib.pyplot as plt
from playwright.sync_api import sync_playwright

OUT_DIR = r"c:\Users\PC\Desktop\Estats\generated_corr_reg_images"
os.makedirs(OUT_DIR, exist_ok=True)

# ==============================================================================
# 1. CSS OFICIAL DE IBM SPSS STATISTICS (Paleta exacta de image1.png de SPSS)
# ==============================================================================
SPSS_CSS = """
* {
    box-sizing: border-box;
    font-family: Arial, Helvetica, sans-serif;
    -webkit-font-smoothing: antialiased;
}
body {
    margin: 0;
    padding: 8px 12px;
    background: #FFFFFF;
    color: #000000;
}
.spss-box {
    display: inline-block;
    background: #FFFFFF;
    padding: 4px 6px;
}
.spss-block {
    margin-bottom: 14px;
}
.spss-block:last-child {
    margin-bottom: 0;
}
.spss-title {
    text-align: center;
    font-weight: bold;
    font-size: 13px;
    color: #000000;
    margin-bottom: 6px;
}
.spss-subtitle {
    text-align: left;
    font-size: 11.5px;
    color: #1A1A1A;
    margin-bottom: 4px;
    padding-left: 4px;
}
table.spss-table {
    border-collapse: collapse;
    width: 100%;
    font-size: 11.5px;
}
table.spss-table thead th {
    color: #264A60;
    font-weight: normal;
    text-align: center;
    padding: 4px 8px;
    vertical-align: bottom;
    background: #FFFFFF;
    border-right: 1px solid #D0D0D0;
}
table.spss-table thead th:last-child {
    border-right: none;
}
table.spss-table thead th.left-hdr {
    text-align: left;
}
table.spss-table thead tr.top-group th {
    border-bottom: none;
    padding-bottom: 2px;
}
table.spss-table thead tr.bottom-hdr th {
    border-bottom: 1.5px solid #152935;
}
table.spss-table tbody tr:first-child td {
    border-top: 1.5px solid #152935;
}
table.spss-table tbody tr.last-row td {
    border-bottom: 1.5px solid #152935;
}
table.spss-table tbody td {
    padding: 4px 8px;
    text-align: right;
    color: #000000;
    background: #F7F8FA;
    border-bottom: 1px solid #D0D0D0;
    border-right: 1px solid #D0D0D0;
}
table.spss-table tbody td:last-child {
    border-right: none;
}
table.spss-table tbody td.stub {
    text-align: left;
    color: #264A60;
    background: #E0E0E0;
    font-weight: normal;
    white-space: nowrap;
}
table.spss-table tbody td.stub-sub {
    text-align: left;
    color: #264A60;
    background: #E0E0E0;
    padding-left: 12px;
    white-space: nowrap;
}
.spss-footnote {
    font-size: 11px;
    color: #000000;
    margin-top: 4px;
    padding-left: 6px;
    line-height: 1.35;
}
sup {
    font-size: 9px;
    font-weight: bold;
}
"""


def build_normality_html(rows_data):
    """
    rows_data: list of (var_label, ks_stat, gl, ks_sig, sw_stat, sw_sig)
    """
    trs = []
    for idx, (vlabel, ks_s, gl, ks_p, sw_s, sw_p) in enumerate(rows_data):
        last_cls = ' class="last-row"' if idx == len(rows_data) - 1 else ""
        trs.append(f"""
        <tr{last_cls}>
            <td class="stub">{vlabel}</td>
            <td>{ks_s}</td>
            <td>{gl}</td>
            <td>{ks_p}</td>
            <td>{sw_s}</td>
            <td>{gl}</td>
            <td>{sw_p}</td>
        </tr>""")
    return f"""
    <div class="spss-box">
        <div class="spss-title">Pruebas de normalidad</div>
        <table class="spss-table">
            <thead>
                <tr class="top-group">
                    <th></th>
                    <th colspan="3">Kolmogorov-Smirnov<sup>a</sup></th>
                    <th colspan="3">Shapiro-Wilk</th>
                </tr>
                <tr class="bottom-hdr">
                    <th></th>
                    <th>Estadístico</th>
                    <th>gl</th>
                    <th>Sig.</th>
                    <th>Estadístico</th>
                    <th>gl</th>
                    <th>Sig.</th>
                </tr>
            </thead>
            <tbody>
                {''.join(trs)}
            </tbody>
        </table>
        <div class="spss-footnote">a. Corrección de significación de Lilliefors</div>
    </div>
    """


def build_pearson_corr_html(var1, var2, r_str, sig_str, n_val):
    return f"""
    <div class="spss-box">
        <div class="spss-title">Correlaciones</div>
        <table class="spss-table">
            <thead>
                <tr class="bottom-hdr">
                    <th></th>
                    <th></th>
                    <th>{var1}</th>
                    <th>{var2}</th>
                </tr>
            </thead>
            <tbody>
                <tr>
                    <td class="stub" rowspan="3">{var1}</td>
                    <td class="stub">Correlación de Pearson</td>
                    <td>1</td>
                    <td>{r_str}<sup>**</sup></td>
                </tr>
                <tr>
                    <td class="stub">Sig. (bilateral)</td>
                    <td></td>
                    <td>{sig_str}</td>
                </tr>
                <tr>
                    <td class="stub">N</td>
                    <td>{n_val}</td>
                    <td>{n_val}</td>
                </tr>
                <tr>
                    <td class="stub" rowspan="3" style="border-bottom: 1.5px solid #152935;">{var2}</td>
                    <td class="stub">Correlación de Pearson</td>
                    <td>{r_str}<sup>**</sup></td>
                    <td>1</td>
                </tr>
                <tr>
                    <td class="stub">Sig. (bilateral)</td>
                    <td>{sig_str}</td>
                    <td></td>
                </tr>
                <tr class="last-row">
                    <td class="stub">N</td>
                    <td>{n_val}</td>
                    <td>{n_val}</td>
                </tr>
            </tbody>
        </table>
        <div class="spss-footnote">**. La correlación es significativa en el nivel 0,01 (bilateral).</div>
    </div>
    """


def build_spearman_corr_html(var1, var2, rho_str, sig_str, n_val):
    return f"""
    <div class="spss-box">
        <div class="spss-title">Correlaciones</div>
        <table class="spss-table">
            <thead>
                <tr class="bottom-hdr">
                    <th></th>
                    <th></th>
                    <th></th>
                    <th>{var1}</th>
                    <th>{var2}</th>
                </tr>
            </thead>
            <tbody>
                <tr>
                    <td class="stub" rowspan="6" style="border-bottom: 1.5px solid #152935;">Rho de Spearman</td>
                    <td class="stub" rowspan="3">{var1}</td>
                    <td class="stub">Coeficiente de correlación</td>
                    <td>1.000</td>
                    <td>{rho_str}<sup>**</sup></td>
                </tr>
                <tr>
                    <td class="stub">Sig. (bilateral)</td>
                    <td>.</td>
                    <td>{sig_str}</td>
                </tr>
                <tr>
                    <td class="stub">N</td>
                    <td>{n_val}</td>
                    <td>{n_val}</td>
                </tr>
                <tr>
                    <td class="stub" rowspan="3" style="border-bottom: 1.5px solid #152935;">{var2}</td>
                    <td class="stub">Coeficiente de correlación</td>
                    <td>{rho_str}<sup>**</sup></td>
                    <td>1.000</td>
                </tr>
                <tr>
                    <td class="stub">Sig. (bilateral)</td>
                    <td>{sig_str}</td>
                    <td>.</td>
                </tr>
                <tr class="last-row">
                    <td class="stub">N</td>
                    <td>{n_val}</td>
                    <td>{n_val}</td>
                </tr>
            </tbody>
        </table>
        <div class="spss-footnote">**. La correlación es significativa en el nivel 0,01 (bilateral).</div>
    </div>
    """


def build_linear_regression_html(dep_var, pred_str, r_str, r2_str, adj_r2_str, se_str, anova_dict, coef_rows):
    """
    Combines Resumen del modelo, ANOVA, and Coeficientes in authentic IBM SPSS format.
    """
    coef_trs = []
    for idx, (cname, b_val, se_val, beta_val, t_val, sig_val) in enumerate(coef_rows):
        last_cls = ' class="last-row"' if idx == len(coef_rows) - 1 else ""
        first_stub = f'<td class="stub" rowspan="{len(coef_rows)}" style="border-bottom: 1.5px solid #152935;">1</td>' if idx == 0 else ""
        coef_trs.append(f"""
        <tr{last_cls}>
            {first_stub}
            <td class="stub">{cname}</td>
            <td>{b_val}</td>
            <td>{se_val}</td>
            <td>{beta_val}</td>
            <td>{t_val}</td>
            <td>{sig_val}</td>
        </tr>""")

    return f"""
    <div class="spss-box">
        <div class="spss-block">
            <div class="spss-title">Resumen del modelo</div>
            <table class="spss-table">
                <thead>
                    <tr class="bottom-hdr">
                        <th>Modelo</th>
                        <th>R</th>
                        <th>R cuadrado</th>
                        <th>R cuadrado<br>ajustado</th>
                        <th>Error estándar de<br>la estimación</th>
                    </tr>
                </thead>
                <tbody>
                    <tr class="last-row">
                        <td class="stub" style="text-align:center;">1</td>
                        <td>{r_str}<sup>a</sup></td>
                        <td>{r2_str}</td>
                        <td>{adj_r2_str}</td>
                        <td>{se_str}</td>
                    </tr>
                </tbody>
            </table>
            <div class="spss-footnote">a. Predictores: (Constante), {pred_str}</div>
        </div>

        <div class="spss-block">
            <div class="spss-title">ANOVA<sup>a</sup></div>
            <table class="spss-table">
                <thead>
                    <tr class="bottom-hdr">
                        <th colspan="2" class="left-hdr">Modelo</th>
                        <th>Suma de<br>cuadrados</th>
                        <th>gl</th>
                        <th>Media<br>cuadrática</th>
                        <th>F</th>
                        <th>Sig.</th>
                    </tr>
                </thead>
                <tbody>
                    <tr>
                        <td class="stub" rowspan="3" style="border-bottom: 1.5px solid #152935;">1</td>
                        <td class="stub">Regresión</td>
                        <td>{anova_dict['ssr']}</td>
                        <td>{anova_dict['df_reg']}</td>
                        <td>{anova_dict['msr']}</td>
                        <td>{anova_dict['f']}</td>
                        <td>{anova_dict['sig']}<sup>b</sup></td>
                    </tr>
                    <tr>
                        <td class="stub">Residuo</td>
                        <td>{anova_dict['sse']}</td>
                        <td>{anova_dict['df_res']}</td>
                        <td>{anova_dict['mse']}</td>
                        <td></td>
                        <td></td>
                    </tr>
                    <tr class="last-row">
                        <td class="stub">Total</td>
                        <td>{anova_dict['sst']}</td>
                        <td>{anova_dict['df_tot']}</td>
                        <td></td>
                        <td></td>
                        <td></td>
                    </tr>
                </tbody>
            </table>
            <div class="spss-footnote">
                a. Variable dependiente: {dep_var}<br>
                b. Predictores: (Constante), {pred_str}
            </div>
        </div>

        <div class="spss-block">
            <div class="spss-title">Coeficientes<sup>a</sup></div>
            <table class="spss-table">
                <thead>
                    <tr class="top-group">
                        <th colspan="2" rowspan="2" class="left-hdr" style="border-bottom: 1.5px solid #152935;">Modelo</th>
                        <th colspan="2">Coeficientes no<br>estandarizados</th>
                        <th>Coeficientes<br>estandarizados</th>
                        <th rowspan="2" style="border-bottom: 1.5px solid #152935;">t</th>
                        <th rowspan="2" style="border-bottom: 1.5px solid #152935;">Sig.</th>
                    </tr>
                    <tr class="bottom-hdr">
                        <th>B</th>
                        <th>Desv. Error</th>
                        <th>Beta</th>
                    </tr>
                </thead>
                <tbody>
                    {''.join(coef_trs)}
                </tbody>
            </table>
            <div class="spss-footnote">a. Variable dependiente: {dep_var}</div>
        </div>
    </div>
    """


def build_curve_estimation_html(dep_var, indep_var, model_rows, has_b2=True, extra_note=""):
    """
    Exact match to extracted_regresiones_media/image1.png:
    "Resumen de modelo y estimaciones de parámetro"
    model_rows: list of (eq_name, r2, f_val, gl1, gl2, sig, const_val, b1_val, b2_val)
    """
    b2_hdr = "<th>b2</th>" if has_b2 else ""
    param_colspan = 3 if has_b2 else 2
    trs = []
    for idx, row in enumerate(model_rows):
        last_cls = ' class="last-row"' if idx == len(model_rows) - 1 else ""
        eq_name, r2, f_val, gl1, gl2, sig, c_val, b1_val, b2_val = row
        b2_td = f"<td>{b2_val}</td>" if has_b2 else ""
        trs.append(f"""
        <tr{last_cls}>
            <td class="stub">{eq_name}</td>
            <td>{r2}</td>
            <td>{f_val}</td>
            <td>{gl1}</td>
            <td>{gl2}</td>
            <td>{sig}</td>
            <td>{c_val}</td>
            <td>{b1_val}</td>
            {b2_td}
        </tr>""")

    note_html = f"La variable independiente es {indep_var}."
    if extra_note:
        note_html += f"<br>{extra_note}"

    return f"""
    <div class="spss-box">
        <div class="spss-title">Resumen de modelo y estimaciones de parámetro</div>
        <div class="spss-subtitle">Variable dependiente:&nbsp;&nbsp;&nbsp;{dep_var}</div>
        <table class="spss-table">
            <thead>
                <tr class="top-group">
                    <th></th>
                    <th colspan="5">Resumen del modelo</th>
                    <th colspan="{param_colspan}">Estimaciones de parámetro</th>
                </tr>
                <tr class="bottom-hdr">
                    <th class="left-hdr">Ecuación</th>
                    <th>R cuadrado</th>
                    <th>F</th>
                    <th>gl1</th>
                    <th>gl2</th>
                    <th>Sig.</th>
                    <th>Constante</th>
                    <th>b1</th>
                    {b2_hdr}
                </tr>
            </thead>
            <tbody>
                {''.join(trs)}
            </tbody>
        </table>
        <div class="spss-footnote">{note_html}</div>
    </div>
    """


def render_all_spss_tables():
    tables_to_render = {
        # Exercise 1
        "ex1_normality.png": build_normality_html([
            ("Uso de CPU (%)", ".115", "8", ".200*", ".983", ".976"),
            ("Latencia de Respuesta (ms)", ".144", "8", ".200*", ".966", ".867"),
        ]),
        "ex1_corr.png": build_pearson_corr_html(
            "Uso de CPU (%)", "Latencia de Respuesta (ms)", ".964", "<.001", "8"
        ),
        # Exercise 2
        "ex2_normality.png": build_normality_html([
            ("Tamaño Original (MB)", ".151", "10", ".200*", ".941", ".567"),
            ("Tamaño Comprimido (MB)", ".125", "10", ".200*", ".955", ".725"),
        ]),
        "ex2_corr.png": build_pearson_corr_html(
            "Tamaño Original (MB)", "Tamaño Comprimido (MB)", ".989", "<.001", "10"
        ),
        # Exercise 3
        "ex3_normality.png": build_normality_html([
            ("Carga del servidor", ".199", "10", ".200*", ".840", ".044"),
            ("Tiempo de respuesta (ms)", ".103", "10", ".200*", ".971", ".903"),
        ]),
        "ex3_corr.png": build_spearman_corr_html(
            "Carga del servidor", "Tiempo de respuesta (ms)", ".988", "<.001", "10"
        ),
        # Exercise 4
        "ex4_model.png": build_linear_regression_html(
            dep_var="Consumo de Memoria (GB)",
            pred_str="Usuarios Activos",
            r_str=".784",
            r2_str=".614",
            adj_r2_str=".566",
            se_str="1.0572",
            anova_dict={
                "ssr": "14.243", "df_reg": "1", "msr": "14.243", "f": "12.742", "sig": ".007",
                "sse": "8.942", "df_res": "8", "mse": "1.118",
                "sst": "23.185", "df_tot": "9",
            },
            coef_rows=[
                ("(Constante)", "2.691", ".667", "", "4.036", ".004"),
                ("Usuarios Activos", ".008", ".002", ".784", "3.570", ".007"),
            ],
        ),
        # Exercise 5
        "ex5_model.png": build_linear_regression_html(
            dep_var="Consumo de Energía (kWh)",
            pred_str="Carga de Trabajo (%), Número de Servidores",
            r_str=".994",
            r2_str=".989",
            adj_r2_str=".984",
            se_str="28.177",
            anova_dict={
                "ssr": "343967.837", "df_reg": "2", "msr": "171983.919", "f": "216.623", "sig": "<.001",
                "sse": "3969.663", "df_res": "5", "mse": "793.933",
                "sst": "347937.500", "df_tot": "7",
            },
            coef_rows=[
                ("(Constante)", "378.976", "35.807", "", "10.584", "<.001"),
                ("Número de Servidores", "7.442", "3.622", ".818", "2.055", ".095"),
                ("Carga de Trabajo (%)", "1.572", "3.520", ".178", ".447", ".674"),
            ],
        ),
        # Exercise 6
        "ex6_model.png": build_linear_regression_html(
            dep_var="Rendimiento (Operaciones por Segundo)",
            pred_str="Tamaño de la Base de Datos (GB), Dummy_PostgreSQL (Intermedio), Dummy_Oracle (Avanzado)",
            r_str=".999",
            r2_str=".999",
            adj_r2_str=".998",
            se_str="36.515",
            anova_dict={
                "ssr": "6368888.889", "df_reg": "3", "msr": "2122962.963", "f": "1592.222", "sig": "<.001",
                "sse": "6666.667", "df_res": "5", "mse": "1333.333",
                "sst": "6375555.556", "df_tot": "8",
            },
            coef_rows=[
                ("(Constante)", "888.889", "32.584", "", "27.280", "<.001"),
                ("Tamaño de la Base de Datos (GB)", "2.222", ".199", ".170", "11.180", "<.001"),
                ("Dummy_PostgreSQL (Hw Intermedio)", "944.444", "30.225", ".529", "31.247", "<.001"),
                ("Dummy_Oracle (Hw Avanzado)", "1922.222", "31.427", "1.077", "61.165", "<.001"),
            ],
        ),
        # Exercise 7 (Exact match to professor's image1.png in Modelos de regresiones no lineales.docx + Exponencial)
        "ex7_curve_table.png": build_curve_estimation_html(
            dep_var="Consumo de Energia",
            indep_var="Uso de CPU",
            model_rows=[
                ("Cuadrático", ".996", "837.406", "2", "7", "<.001", "62.250", "-3.588", ".088"),
                ("Exponencial", ".996", "1950.435", "1", "8", "<.001", "14.679", ".038", ""),
            ],
            has_b2=True,
        ),
        # Exercise 8
        "ex8_curve_table.png": build_curve_estimation_html(
            dep_var="Rendimiento (Mbps)",
            indep_var="Ancho de Banda (Mbps)",
            model_rows=[
                ("Cuadrático", "1.000", "10295.919", "2", "7", "<.001", "1.800", "-.008", ".008"),
                ("Exponencial", ".945", "138.503", "1", "8", "<.001", "2.403", ".038", ""),
            ],
            has_b2=True,
        ),
        # Exercise 9
        "ex9_curve_table.png": build_curve_estimation_html(
            dep_var="Consumo de Memoria (GB)",
            indep_var="Uso de Aplicaciones (%)",
            model_rows=[
                ("Cuadrático", "1.000", "—", "2", "7", "<.001", "3.000", ".100", ".000"),
            ],
            has_b2=True,
        ),
        # Exercise 10
        "ex10_curve_table.png": build_curve_estimation_html(
            dep_var="Tiempo de Respuesta (ms)",
            indep_var="Carga del Servidor",
            model_rows=[
                ("Cuadrático", ".990", "350.123", "2", "7", "<.001", "62.250", "3.624", "-.020"),
                ("Logístico", ".989", "699.855", "1", "8", "<.001", ".009", ".957", ""),
            ],
            has_b2=True,
        ),
    }

    with sync_playwright() as p:
        browser = p.chromium.launch(channel="msedge")
        page = browser.new_page(device_scale_factor=2)
        for fname, body_html in tables_to_render.items():
            full_html = f"<!DOCTYPE html><html><head><meta charset='utf-8'><style>{SPSS_CSS}</style></head><body>{body_html}</body></html>"
            page.set_content(full_html)
            box = page.locator(".spss-box")
            out_path = os.path.join(OUT_DIR, fname)
            box.screenshot(path=out_path)
            print("Rendered SPSS table:", out_path)
        browser.close()


# ==============================================================================
# 2. GRÁFICOS ESTADÍSTICOS CON LA PALETA EXACTA DE FABRIZIO
#    (#4A7BB7 azul acero, #72A868 verde salvia, #DFAF5B dorado ocre, bordes negros)
# ==============================================================================
BLUE_FAB = "#4A7BB7"
LIGHT_BLUE_FAB = "#9BB8DD"
GREEN_FAB = "#72A868"
GOLD_FAB = "#DFAF5B"


def setup_fabrizio_ax(fig, ax, title, xlabel, ylabel):
    fig.patch.set_facecolor("#FFFFFF")
    ax.set_facecolor("#FFFFFF")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_linewidth(1.1)
    ax.spines["bottom"].set_linewidth(1.1)
    ax.grid(axis="y", color="#E0E0E0", linestyle="-", linewidth=0.9, zorder=0)
    ax.set_axisbelow(True)
    ax.set_title(title, loc="left", fontsize=11.5, fontweight="bold", pad=10, color="#000000")
    ax.set_xlabel(xlabel, fontsize=10.5, labelpad=6, color="#000000")
    ax.set_ylabel(ylabel, fontsize=10.5, labelpad=6, color="#000000")
    ax.tick_params(axis="both", labelsize=10, length=4, width=1.0, colors="#000000")


def save_scatter_with_curves(fname, x, y, title, xlabel, ylabel, curves):
    """
    curves: list of (x_grid, y_grid, label, color, linestyle)
    """
    fig, ax = plt.subplots(figsize=(6.4, 3.7), dpi=300)
    setup_fabrizio_ax(fig, ax, title, xlabel, ylabel)

    ax.scatter(
        x, y,
        s=58,
        facecolor=BLUE_FAB,
        edgecolor="#000000",
        linewidth=1.0,
        zorder=4,
        label="Observado",
    )
    for xg, yg, lbl, col, ls in curves:
        ax.plot(xg, yg, color=col, linestyle=ls, linewidth=2.2, zorder=3, label=lbl)

    ax.legend(frameon=False, fontsize=9.5, loc="best")
    fig.tight_layout()
    out_path = os.path.join(OUT_DIR, fname)
    fig.savefig(out_path, dpi=300)
    plt.close(fig)
    print("Rendered Fabrizio-style chart:", out_path)


def render_all_charts():
    plt.rcParams["font.sans-serif"] = ["Arial", "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False

    # Ex 1: Uso de CPU vs Latencia
    x1 = np.array([18, 32, 42, 49, 58, 72, 81, 93], float)
    y1 = np.array([41, 63, 67, 71, 78, 87, 94, 125], float)
    xg1 = np.linspace(15, 96, 100)
    b1_1, b0_1 = np.polyfit(x1, y1, 1)
    save_scatter_with_curves(
        "ex1_chart.png", x1, y1,
        "Gráfico de dispersión: Uso de CPU vs. Latencia de Respuesta",
        "Uso de CPU (%)", "Latencia de Respuesta (ms)",
        [(xg1, b0_1 + b1_1 * xg1, f"Ajuste lineal (r = 0.964)", GREEN_FAB, "-")],
    )

    # Ex 2: Tamaño Original vs Comprimido
    x2 = np.array([48, 77, 98, 120, 135, 151, 177, 192, 199, 205], float)
    y2 = np.array([27, 31, 43, 55, 63, 73, 85, 93, 98, 110], float)
    xg2 = np.linspace(40, 212, 100)
    b1_2, b0_2 = np.polyfit(x2, y2, 1)
    save_scatter_with_curves(
        "ex2_chart.png", x2, y2,
        "Gráfico de dispersión: Tamaño Original vs. Tamaño Comprimido",
        "Tamaño Original (MB)", "Tamaño Comprimido (MB)",
        [(xg2, b0_2 + b1_2 * xg2, f"Ajuste lineal (r = 0.989)", GREEN_FAB, "-")],
    )

    # Ex 3: Carga del servidor vs Tiempo de respuesta
    x3 = np.array([10, 20, 15, 30, 25, 5, 40, 35, 50, 100], float)
    y3 = np.array([150, 200, 180, 250, 230, 120, 300, 280, 350, 330], float)
    idx3 = np.argsort(x3)
    save_scatter_with_curves(
        "ex3_chart.png", x3, y3,
        "Gráfico de dispersión: Carga del servidor vs. Tiempo de respuesta",
        "Carga del servidor (procesos)", "Tiempo de respuesta (ms)",
        [(x3[idx3], y3[idx3], "Tendencia monótona (Rho = 0.988)", GREEN_FAB, "-")],
    )

    # Ex 4: Regresión Lineal Simple (Usuarios vs Memoria)
    x4 = np.array([45, 123, 164, 198, 225, 305, 351, 401, 135, 553], float)
    y4 = np.array([2.4, 3.0, 3.3, 4.0, 4.5, 5.1, 5.5, 5.8, 6.5, 7.4], float)
    xg4 = np.linspace(30, 570, 100)
    b1_4, b0_4 = np.polyfit(x4, y4, 1)
    save_scatter_with_curves(
        "ex4_chart.png", x4, y4,
        "Regresión lineal simple: Consumo de Memoria según Usuarios Activos",
        "Usuarios Activos", "Consumo de Memoria (GB)",
        [(xg4, b0_4 + b1_4 * xg4, "Recta de regresión (R² = 0.614)", GREEN_FAB, "-")],
    )

    # Ex 5: Regresión Lineal Múltiple (Observado vs Predicho)
    serv5 = np.array([10, 20, 30, 40, 50, 60, 70, 80], float)
    carga5 = np.array([20, 25, 35, 52, 63, 71, 79, 87], float)
    ener5 = np.array([510, 580, 625, 735, 860, 910, 1050, 1120], float)
    pred5 = 378.9758 + 7.4420 * serv5 + 1.5719 * carga5
    fig, ax = plt.subplots(figsize=(6.4, 3.7), dpi=300)
    setup_fabrizio_ax(
        fig, ax,
        "Gráfico de barras: Consumo de Energía Observado vs. Predicho",
        "Número de Servidores", "Consumo de Energía (kWh)"
    )
    ind = np.arange(len(serv5))
    w = 0.36
    b_obs = ax.bar(ind - w/2, ener5, width=w, color=BLUE_FAB, edgecolor="#000000", linewidth=0.9, label="Observado", zorder=3)
    b_pre = ax.bar(ind + w/2, pred5, width=w, color=GREEN_FAB, edgecolor="#000000", linewidth=0.9, label="Predicho (R² = 0.989)", zorder=3)
    for bar in b_obs:
        h = bar.get_height()
        ax.text(bar.get_x() + bar.get_width()/2, h + 12, f"{int(h)}", ha="center", va="bottom", fontsize=8.5)
    ax.set_xticks(ind)
    ax.set_xticklabels([f"{int(s)} serv." for s in serv5])
    ax.set_ylim(0, 1280)
    ax.legend(frameon=False, fontsize=9.5, loc="upper left")
    fig.tight_layout()
    fig.savefig(os.path.join(OUT_DIR, "ex5_chart.png"), dpi=300)
    plt.close(fig)
    print("Rendered Fabrizio-style chart:", os.path.join(OUT_DIR, "ex5_chart.png"))

    # Ex 6: Regresión Lineal Múltiple con Variables Dummy (Agrupado por SGBD / Hardware)
    fig, ax = plt.subplots(figsize=(6.4, 3.7), dpi=300)
    setup_fabrizio_ax(
        fig, ax,
        "Gráfico de barras: Rendimiento por Tipo de SGBD y Tamaño de BD",
        "Tipo de SGBD (y Configuración de Hardware)", "Rendimiento (Op/s)"
    )
    grupos = ["MySQL\n(Básico)", "PostgreSQL\n(Intermedio)", "Oracle\n(Avanzado)"]
    c1 = [1000, 2000, 3000]
    c2 = [1200, 2200, 3200]
    c3 = [1300, 2300, 3400]
    x_ind = np.arange(len(grupos))
    bw = 0.25
    b1 = ax.bar(x_ind - bw, c1, width=bw, color=BLUE_FAB, edgecolor="#000000", linewidth=0.9, label="50–100 GB (10–30 usu.)", zorder=3)
    b2 = ax.bar(x_ind, c2, width=bw, color=GREEN_FAB, edgecolor="#000000", linewidth=0.9, label="125–175 GB (40–60 usu.)", zorder=3)
    b3 = ax.bar(x_ind + bw, c3, width=bw, color=GOLD_FAB, edgecolor="#000000", linewidth=0.9, label="200–250 GB (70–90 usu.)", zorder=3)
    for bars in (b1, b2, b3):
        for bar in bars:
            h = bar.get_height()
            ax.text(bar.get_x() + bar.get_width()/2, h + 40, f"{int(h)}", ha="center", va="bottom", fontsize=8.5)
    ax.set_xticks(x_ind)
    ax.set_xticklabels(grupos)
    ax.set_ylim(0, 3900)
    ax.legend(frameon=False, fontsize=9.0, loc="upper left")
    fig.tight_layout()
    fig.savefig(os.path.join(OUT_DIR, "ex6_chart.png"), dpi=300)
    plt.close(fig)
    print("Rendered Fabrizio-style chart:", os.path.join(OUT_DIR, "ex6_chart.png"))

    # Ex 7: Uso de CPU vs Consumo de Energía (Cuadrático y Exponencial)
    x7 = np.array([10, 20, 30, 40, 50, 60, 70, 80, 90, 100], float)
    y7 = np.array([20, 30, 45, 70, 110, 160, 230, 320, 440, 600], float)
    xg7 = np.linspace(10, 100, 120)
    yg7_quad = 62.250 - 3.588258 * xg7 + 0.087689 * (xg7 ** 2)
    yg7_exp = 14.6788 * np.exp(0.03766 * xg7)
    save_scatter_with_curves(
        "ex7_chart.png", x7, y7,
        "Estimación curvilínea: Consumo de Energía según Uso de CPU",
        "Uso de CPU (%)", "Consumo de Energía (kWh)",
        [
            (xg7, yg7_quad, "Cuadrático (R² = 0.996)", GREEN_FAB, "-"),
            (xg7, yg7_exp, "Exponencial (R² = 0.996)", GOLD_FAB, "--"),
        ],
    )

    # Ex 8: Ancho de Banda vs Rendimiento (Cuadrático y Exponencial)
    x8 = np.array([10, 20, 30, 40, 50, 60, 70, 80, 90, 100], float)
    y8 = np.array([2, 5, 9, 15, 22, 30, 40, 52, 66, 82], float)
    xg8 = np.linspace(10, 100, 120)
    yg8_quad = 1.800 - 0.007576 * xg8 + 0.008030 * (xg8 ** 2)
    yg8_exp = 2.4032 * np.exp(0.03795 * xg8)
    save_scatter_with_curves(
        "ex8_chart.png", x8, y8,
        "Estimación curvilínea: Rendimiento de Red según Ancho de Banda",
        "Ancho de Banda (Mbps)", "Rendimiento (Mbps)",
        [
            (xg8, yg8_quad, "Cuadrático (R² = 1.000)", GREEN_FAB, "-"),
            (xg8, yg8_exp, "Exponencial (R² = 0.945)", GOLD_FAB, "--"),
        ],
    )

    # Ex 9: Uso de Aplicaciones vs Consumo de Memoria (Polinómica Cuadrática)
    x9 = np.array([10, 20, 30, 40, 50, 60, 70, 80, 90, 100], float)
    y9 = np.array([4, 5, 6, 7, 8, 9, 10, 11, 12, 13], float)
    xg9 = np.linspace(10, 100, 120)
    yg9_quad = 3.000 + 0.100 * xg9 + 0.000 * (xg9 ** 2)
    save_scatter_with_curves(
        "ex9_chart.png", x9, y9,
        "Estimación curvilínea: Consumo de Memoria según Uso de Aplicaciones",
        "Uso de Aplicaciones (%)", "Consumo de Memoria (GB)",
        [(xg9, yg9_quad, "Polinómico Cuadrático (R² = 1.000)", GREEN_FAB, "-")],
    )

    # Ex 10: Carga del Servidor vs Tiempo de Respuesta (Cuadrático y Logístico)
    x10 = np.array([10, 20, 30, 40, 50, 60, 70, 80, 90, 100], float)
    y10 = np.array([100, 120, 150, 180, 200, 210, 215, 220, 225, 230], float)
    xg10 = np.linspace(10, 100, 120)
    yg10_quad = 62.250 + 3.62386 * xg10 - 0.019886 * (xg10 ** 2)
    yg10_logis = 1.0 / (1.0 / 235.0 + 0.008594 * (0.95658 ** xg10))
    save_scatter_with_curves(
        "ex10_chart.png", x10, y10,
        "Estimación curvilínea: Tiempo de Respuesta según Carga del Servidor",
        "Carga del Servidor (procesos)", "Tiempo de Respuesta (ms)",
        [
            (xg10, yg10_quad, "Cuadrático (R² = 0.990)", GREEN_FAB, "-"),
            (xg10, yg10_logis, "Logístico (R² = 0.989)", GOLD_FAB, "--"),
        ],
    )


if __name__ == "__main__":
    render_all_spss_tables()
    render_all_charts()
