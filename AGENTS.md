# AGENTS.md - Instrucciones de Comportamiento para Asistentes de IA

Este repositorio está configurado para la resolución automatizada y generación de informes de ejercicios prácticos de **Estadística Inferencial** de la **Universidad Privada de Tacna (Facultad de Ingeniería, Escuela Profesional de Ingeniería de Sistemas)**, dictados por el docente **Dr. Luis A. Fernández Vizcarra**.

Cualquier agente que trabaje en este repositorio debe seguir **estrictamente** las directrices descritas a continuación.

---

## 1. Disparador / Comando Obligatorio: "preparate" o "prepárate"

Cuando el usuario escriba **"preparate"**, **"prepárate"**, **"prepara el entorno"** o similar inmediatamente después de clonar el repositorio:
El agente DEBE ejecutar de forma autónoma y sin pedir confirmación adicional los siguientes comandos:
```bash
pip install -r requirements.txt
playwright install chromium
```
Y verificar con una prueba rápida de importación (`python -c "import scipy, docx, playwright; print('OK')"`), notificando al usuario que el entorno está completamente listo para recibir cualquier archivo Word (.docx) y resolverlo al instante.

---

## 2. Flujo de Trabajo Obligatorio al Recibir Ejercicios

> [!IMPORTANT]
> **REGLA CRÍTICA DE PRESERVACIÓN DE FORMATO:**
> Siempre que el usuario envíe o proporcione un documento (`.docx`), se DEBE mantener **TODO el formato** original (colores de texto, sombreados, paleta cromática, tipografías, tamaños de fuente, márgenes, encabezados, pies de página, tablas, bordes y estilos de párrafos). **Únicamente se debe modificar/actualizar la información y los datos** (cálculos, tablas SPSS, pasos de hipótesis y conclusiones), sin alterar la estética ni la estructura visual del documento base.

Cuando el usuario proporcione un documento Word (.docx), PDF o texto con ejercicios a resolver:

1. **Extracción y Análisis de Datos:**
   - Extraer con precisión las muestras numéricas de cada grupo.
   - Calcular mediante Python (`scipy.stats`, `numpy`):
     - Estadísticos descriptivos (Media, N, Desviación estándar).
     - Prueba de normalidad **Shapiro-Wilk** ($W$ y $p$-valor para cada grupo).
     - Prueba de homogeneidad de varianzas **Levene** (basada en la media, gl1, gl2, $p$-valor).
     - Prueba no paramétrica **Kruskal-Wallis** ($H$, gl, $p$-valor asintótico, rangos promedio) si falla la normalidad en algún grupo ($p < \alpha$).
     - Prueba paramétrica **ANOVA** ($F$, gl, $p$-valor, medias cuadráticas) y post hoc **Tukey** si se cumple la normalidad en todos los grupos ($p \ge \alpha$).

2. **Generación de Tablas con Estilo SPSS Auténtico (Sin gráficos adicionales):**
   - No usar tablas genéricas de Word ni agregar gráficos de barras/dispersión externos para que el documento parezca hecho 100% por el estudiante en IBM SPSS.
   - Utilizar el motor de renderizado HTML + Playwright (como en `generate_corr_reg_images.py`, `generate_chi2_part2_images.py` o `generate_kruskal_images.py`) a escala `2x` para producir imágenes `.png` idénticas a las salidas del visor de IBM SPSS Statistics 26-29:
     - Encabezados y etiquetas en azul pizarra (`#264A60`), columna lateral gris suave (`#E0E0E0`), celdas de datos en `#F7F8FA`, bordes de tabla `#152935` y `#D0D0D0`, título centrado en negrita (`#000000`), fuente Arial.
   - Generar para cada ejercicio únicamente las tablas SPSS correspondientes:
     - Pruebas de medias/medianas: `Informe` (Descriptivos), `Pruebas de normalidad` (Shapiro-Wilk), `Rangos` y `Estadísticos de prueba` (Kruskal-Wallis / Mann-Whitney / Wilcoxon) O `ANOVA` y `Comparaciones múltiples` (Tukey).
     - Tablas de contingencia: `Tabla cruzada` y `Pruebas de chi-cuadrado` / `Medidas simétricas` (Kappa).
     - Correlaciones y Regresiones: `Pruebas de normalidad`, `Correlaciones` (Pearson o Rho de Spearman), `Resumen del modelo` + `ANOVA` + `Coeficientes` (Regresión lineal simple y múltiple / variables Dummy) y `Resumen de modelo y estimaciones de parámetro` (Regresión no lineal / Estimación curvilínea con ecuación $y = b_0 + b_1 x + b_2 x^2$).

3. **Estructura Estricta de Resolución (Paso a Paso):**
   - **Paso 1: Formación de hipótesis**
     - $H_0$: Las Promedios de los grupos son iguales ($\bar{x}_i = \bar{x}_y$)
     - $H_1$: Por lo menos los Promedios de 2 grupos son diferentes ($\bar{x}_i \neq \bar{x}_y$)
   - **Paso 2: Determinar el nivel de significancia**
     - N.S = X% (ej: 5% (0.05), 4% (0.04), 3% (0.03))
   - **Paso 3: Hallar estadísticos descriptivos**
     - Insertar la imagen de la tabla SPSS `Informe`.
   - **Paso 4: Prueba de Distribución normal**
     - $H_0$: Los datos de los grupos [...] presentan distribución normal
     - $H_1$: Por lo menos los datos de un grupo [...] no presentan distribución normal
     - Insertar imagen de la tabla SPSS `Pruebas de normalidad`.
     - Texto de decisión: *"Dado que los p-valores de los grupos [...] son mayores que el nivel de significancia, pero el grupo [...] es menor [o igual] al nivel de significancia por lo que es probable que se rechace la hipótesis nula"*
     - Conclusión: *"Conclusión: A un margen de error de X % se concluye que , los datos de los grupos [...], no presentan Distribución normal"*
   - **Paso 5: Elegir la prueba estadística**
     - *"Dado que los datos del grupo [...] no presentan distribución normal se aplicara la prueba Kruskal-Wallis (Prueba no paramétrica)"*
     - Insertar imágenes de las tablas SPSS `Rangos` y `Estadísticos de prueba`.
   - **Paso 6: Contrastación de Hipótesis**
     - *"Dado que el p -valor de Kruskal -Wallis (X.XXX) es menor que el nivel de significancia (X.XX), se rechaza la hipótesis nula."*
   - **Paso 7: Conclusión (REGLA CRÍTICA: NO EXPANDIRSE)**
     - Mantener la conclusión en **una sola oración directa**, sin añadir párrafos descriptivos adicionales de quién tuvo mayor o menor puntaje, siguiendo el estilo exacto de los ejercicios 1 y 2 resueltos por el docente:
     - Formato:  
       `A un margen de error del X% se concluye que, por lo menos los [métrica] de 2 [unidades/grupos] son diferentes.`

   - **Estructura de 7 Pasos para Pruebas de Contingencia / Categóricas (Chi cuadrado de Independencia, Homogeneidad, McNemar, Kappa de Cohen, Exacta de Fisher) y Formato Obligatorio del PASO 7 (Conclusión administrativa):**
     - **PASO 1: Planteamiento de hipótesis** ($H_0$ y $H_1$)
     - **PASO 2: Determinar el nivel de significancia** (`5% (0.05)`)
     - **PASO 3: Presentación de tablas de contingencia** (Imagen SPSS `Tabla cruzada`)
     - **PASO 4: Determinar la prueba estadística** (`Chi cuadrado de independencia`, `Chi cuadrado de homogenidad`, `Chi cuadrado de Mc Nemar`, `Índice de Kappa de Cohen`, `Prueba exacta de Fisher`)
     - **PASO 5: Contrastación de hipótesis** (Imagen SPSS de la prueba + *"Dado que, el p valor (X.XXX) es [menor/mayor] que nivel de significancia (0.05), es probable que [se rechace / no se rechace] la hipótesis nula."*)
     - **PASO 6: Conclusión estadística** (*"A un margen de error del 5% se concluye que, ..."*)
     - **PASO 7: Conclusión administrativa (REGLA CRÍTICA - Usar estrictamente uno de los 2 formatos del docente según el resultado y contexto del problema):**
       - **Caso A — Cuando NO se rechaza $H_0$ ($p > \alpha$, los sistemas/grupos son iguales u homogéneos, modelo Problema 2 del docente):**
         ```text
         Dado que los [N] [sistemas/grupos], con respecto a [la métrica/variable evaluada] son iguales, se podría sugerir adquirir cualquiera de estos sistemas. El factor diferenciador se podría estar considerando:

         1.Costos
         2.Garantias
         3.Interaccion
         ```
       - **Caso B — Cuando SÍ se rechaza $H_0$ ($p \le \alpha$, existe mejora, asociación, diferencia o concordancia significativa favorable, modelo Problema 3 del docente):**
         ```text
         Es favorable implementar [el sistema / lenguaje / algoritmo / opción], porque a mostrado efectividad en los datos mostrados y en sus respectivas pruebas, uno de los factores fue [la reducción de porcentajes de errores (X%) / el mayor porcentaje de éxito o coincidencia (X%)].
         ```

4. **Compilación y Entrega del Documento Word (.docx por defecto):**
   - Usar `python-docx` para compilar el archivo `.docx` en formato A4 conservando el 100% del formato original y encabezado institucional:
     ```text
     Universidad Privada de Tacna
     Facultad de Ingeniería
     Escuela Profesional de Ingeniería de Sistemas
     ```
   - **REGLA DE ENTREGA POR DEFECTO:** Cuando el usuario pase un documento (Word o PDF) para resolver, **entregar por defecto únicamente el archivo Word (`.docx`) resuelto** con enlace markdown clickeable. Solo exportar a `.pdf` si el usuario lo solicita explícitamente.

5. **Generación de Archivos SPSS (.sav y .spv — Solo bajo solicitud del usuario):**
   - **Únicamente cuando el usuario pida los archivos de SPSS**, generar para cada ejercicio dentro de la carpeta `Spss Archivos/` (o subcarpeta designada):
     1. **Archivo de Datos (.sav):** Archivo nativo de SPSS generado con `pyreadstat` estructurando todas las variables, tipos de datos, escalas de medida y etiquetas de valor (Value Labels), nombrado: `Ejercicio0X_GF.sav` (donde `_GF` son las iniciales del estudiante Gian Franco).
     2. **Archivo de Visor de Resultados de SPSS (.spv):** Archivo de visor de resultados SPSS (`Ejercicio0X.spv`), **sin crear archivos `.sps`** a menos que el usuario lo pida expresamente.

---

## 3. Ejercicios y Proyectos de Circuitos en Tinkercad (Arduino / Electrónica)

Cuando el usuario proporcione un documento, guía o enunciado donde deba **crear o simular un circuito en Tinkercad**:
1. **Lista exacta de componentes:** Detallar cada componente tal como aparece en el buscador de Tinkercad (Arduino Uno R3, placa de pruebas pequeña/protoboard, resistencias con su valor en $\Omega$ o $\text{k}\Omega$, LEDs, sensores, servomotores, pantallas LCD, etc.).
2. **Paso a paso de conexiado (Cableado pin por pin):**
   - Explicar de forma clara, ordenada y sin ambigüedades qué terminal/pata de cada componente se conecta a qué pin del Arduino (`5V`, `GND`, pines digitales `D2–D13`, pines analógicos `A0–A5`) o fila/riel de la protoboard (`+` y `-`), indicando incluso colores de cable sugeridos.
3. **Código 100% Funcional (Modo Texto C++ en Tinkercad):**
   - Entregar el código completo, comentado, probado y 100% compatible con el simulador de Tinkercad (usando únicamente librerías nativas soportadas por Tinkercad como `<Servo.h>`, `<LiquidCrystal.h>`, `<LiquidCrystal_I2C.h>`, `<Keypad.h>`, etc.) cuyos pines coincidan exactamente con el paso a paso del cableado.
4. **Resolución del documento (si aplica):** Si el documento incluye preguntas, tablas o informe a rellenar, entregar también el documento `.docx` y `.pdf` resuelto manteniendo el 100% de su formato original.


