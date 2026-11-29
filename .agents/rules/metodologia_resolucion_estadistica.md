# Metodología de Resolución de Ejercicios de Estadística Inferencial

Esta guía define las reglas estrictas de formato y metodología para la resolución de guías de ejercicios de Estadística Inferencial (ANOVA, Kruskal-Wallis, Chi-cuadrado, Mann-Whitney, etc.) dictadas por el docente (Dr. Luis A. Fernández Vizcarra - Universidad Privada de Tacna).

## 1. Estructura General del Documento y Preservación de Formato
- **Regla de Oro:** Siempre que se parta de un documento `.docx` base o plantilla proporcionada, se debe **mantener todo el formato original al 100%** (colores de texto, fondos/sombreados de celda, fuentes, tamaños, márgenes, bordes, espaciados y encabezados). Únicamente se debe reemplazar la información y los datos.
- **Página y Márgenes:** Formato A4 (210 x 297 mm), márgenes superior e inferior de 0.7 pulgadas, laterales de 0.85 pulgadas.
- **Encabezado institucional:**
  ```text
  Universidad Privada de Tacna
  Facultad de Ingeniería
  Escuela Profesional de Ingeniería de Sistemas
  ```
- **Tipografía:** Calibri 10.5 pt para cuerpo de texto, interlineado 1.12 a 1.15, títulos en negrita 12-13 pt.

## 2. Pasos Obligatorios para Pruebas de 3 o más grupos (Kruskal-Wallis / ANOVA)
Para cada ejercicio, seguir estrictamente la siguiente secuencia:

1. **Paso 1: Formación de hipótesis**
   - H0: Las Promedios de los grupos son iguales ($\bar{x}_i = \bar{x}_y$)
   - H1: Por lo menos los Promedios de 2 grupos son diferentes ($\bar{x}_i \neq \bar{x}_y$)
2. **Paso 2: Determinar el nivel de significancia**
   - N.S = X% (ejemplo: 5% (0.05), 4% (0.04), 3% (0.03))
3. **Paso 3: Hallar estadísticos descriptivos**
   - Insertar tabla auténtica de SPSS "Informe" (Media, N, Desv. estándar, Total).
4. **Paso 4: Prueba de Distribución normal**
   - H0: Los datos de los grupos presentan distribución normal
   - H1: Por lo menos los datos de un grupo no presentan distribución normal
   - Insertar tabla auténtica de SPSS "Pruebas de normalidad" (Shapiro-Wilk: Estadístico, gl, Sig.).
   - Justificación con p-valores: "Dado que los p-valores de los grupos [...] son mayores que el nivel de significancia, pero el grupo [...] es menor [o menor o igual] al nivel de significancia por lo que es probable que se rechace la hipótesis nula"
   - Conclusión: "A un margen de error de X % se concluye que , los datos de los grupos [...], no presentan Distribución normal" (o sí presentan).
5. **Paso 5: Elegir la prueba estadística**
   - Si no hay normalidad: "Dado que los datos del grupo [...] no presentan distribución normal se aplicara la prueba Kruskal-Wallis (Prueba no paramétrica)"
     - Insertar tabla SPSS "Rangos" (N, Rango promedio).
     - Insertar tabla SPSS "Estadísticos de prueba" (H de Kruskal-Wallis, gl, Sig. asin.).
   - Si sí hay normalidad: Evaluar homogeneidad de varianzas con Levene (Paso 5.A) y aplicar ANOVA (Prueba paramétrica).
6. **Paso 6: Contrastación de Hipótesis**
   - "Dado que el p-valor de Kruskal-Wallis (X.XXX) es menor [o mayor] que el nivel de significancia (X.XX), se rechaza [o no se rechaza] la hipótesis nula."
7. **Paso 7: Conclusión** (REGLA CRÍTICA: NO EXPANDIRSE, MAXIMO 1-2 LÍNEAS DIRECTAS)
   - Formato exacto:  
     "A un margen de error del X% se concluye que, por lo menos los [nombres de variable/métrica] de 2 [grupos] son diferentes."
     (o si no se rechaza H0: "A un margen de error del X% se concluye que, Las Promedios de los grupos son iguales.")

## 2.B. Pasos Obligatorios para Pruebas de Contingencia / Categóricas y Conclusión Administrativa (PASO 7)
En ejercicios de Chi cuadrado (Independencia, Homogeneidad), McNemar, Índice de Kappa de Cohen y Prueba exacta de Fisher:
1. **PASO 1: Planteamiento de hipótesis** ($H_0$ y $H_1$)
2. **PASO 2: Determinar el nivel de significancia** (`5% (0.05)`)
3. **PASO 3: Presentación de tablas de contingencia** (Tabla cruzada de SPSS)
4. **PASO 4: Determinar la prueba estadística**
5. **PASO 5: Contrastación de hipótesis** (Tabla SPSS de la prueba + decisión con $p$-valor)
6. **PASO 6: Conclusión estadística** (Una oración directa: *"A un margen de error del 5% se concluye que, ..."*)
7. **PASO 7: Conclusión administrativa** (Seguir estrictamente los dos formatos hechos por el docente según el contexto del problema):
   - **Formato 1 (Cuando $p > \alpha$, no se rechaza $H_0$ y los sistemas/opciones son iguales u homogéneos — Ejemplo Problema 2 del docente):**
     ```text
     Dado que los [N] [sistemas/grupos], con respecto a [la métrica/variable] son iguales, se podría sugerir adquirir cualquiera de estos sistemas. El factor diferenciador se podría estar considerando:

     1.Costos
     2.Garantias
     3.Interaccion
     ```
   - **Formato 2 (Cuando $p \le \alpha$, se rechaza $H_0$ y existe mejora, efectividad, asociación o concordancia significativa — Ejemplo Problema 3 del docente):**
     ```text
     Es favorable implementar [el sistema / lenguaje / algoritmo / opción], porque a mostrado efectividad en los datos mostrados y en sus respectivas pruebas, uno de los factores fue [la reducción de porcentajes de errores (X%) / el mayor porcentaje de éxito o coincidencia (X%)].
     ```

## 3. Generación de Tablas SPSS (Sin gráficos adicionales)
- Utilizar Playwright a escala `2x` y CSS fiel al visor de IBM SPSS Statistics (`#264A60` en encabezados y etiquetas, `#E0E0E0` en columna lateral de variables, `#F7F8FA` en celdas de datos, bordes `#152935` y `#D0D0D0`, fuente Arial) guardadas en PNG e insertadas en el Word.
- No añadir gráficos de barras o dispersión externos, para que el documento parezca elaborado íntegramente por el estudiante en SPSS.
- En **Regresiones No Lineales (Estimación curvilínea)** seguir el formato del docente en clase: ecuación $y = b_0 + b_1 x + b_2 x^2$, reemplazo numérico paso a paso y tabla SPSS `Resumen de modelo y estimaciones de parámetro`.

## 4. Regla de Entrega por Defecto (Solo Word `.docx`) y Archivos SPSS bajo Solicitud
- **Entrega por defecto:** Cuando el usuario envíe un documento (Word o PDF) para resolver, compilar y entregar **únicamente el archivo Word (`.docx`) resuelto** preservando el 100% del formato institucional.
- **Archivos SPSS (`.sav` y `.spv`) bajo solicitud:** Generar y entregar los archivos `Ejercicio0X_GF.sav` (datos con etiquetas de valor usando `pyreadstat`) y `Ejercicio0X.spv` (visor de resultados, sin crear archivos `.sps`) **solo cuando el usuario los pida explícitamente**.

