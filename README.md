# De las revelaciones a la censura: la crisis política de José Jerí

Trabajo final grupal del curso Taller de Manejo de Información, Pontificia Universidad Católica del Perú (2026). Autores: Estefanía Apaza Díaz, Sebastian Parihuana Marin y Diego Luyo León.

**Pregunta.** ¿Cómo pasó la crisis política de José Jerí de la revelación de reuniones no registradas, el 11 de enero de 2026, a su censura el 17 de febrero, y qué bancadas impulsaron las mociones que llevaron a esa votación?

Este repositorio contiene las tablas de respaldo, el código que genera las dos figuras del informe y las figuras resultantes.

## Figuras

**Figura 1.** De las reuniones no registradas a la censura y la sucesión presidencial (26 de diciembre de 2025 – 18 de febrero de 2026).

![Figura 1: línea de tiempo de la crisis](01_figura_linea_de_tiempo.png)

**Figura 2.** Bancadas firmantes, siete mociones de censura y votación conjunta del 17 de febrero de 2026.

![Figura 2: mapa de actores](02_figura_mapa_de_actores.png)

## Archivos

| Archivo | Contenido |
| --- | --- |
| `01_excel_linea_de_tiempo.xlsx` | Tabla de respaldo de la Figura 1. Hojas: Hitos y periodos, Declaraciones y Discrepancias y límites. Cada fila indica fecha, actor, descripción, fuente, enlace o página y elemento de la figura. |
| `01_script_linea_de_tiempo.py` | Genera la Figura 1 a partir de la hoja Hitos y periodos. |
| `01_figura_linea_de_tiempo.png`, `01_editable_linea_de_tiempo.svg` | Figura 1 en imagen y en versión editable. |
| `02_excel_mapa_de_actores.xlsx` | Tabla de respaldo de la Figura 2: firmantes de las siete mociones de censura (hojas Matriz firmas, Suscripciones y Siete mociones). |
| `02_script_mapa_de_actores.py` | Genera la Figura 2 y la tabla de vínculos. Antes de dibujar, comprueba que la matriz de firmas cuadre con la Agenda del Pleno y con la hoja Suscripciones. |
| `02_figura_mapa_de_actores.png`, `02_editable_mapa_de_actores.svg` | Figura 2 en imagen y en versión editable. |
| `02_enlaces_bancada_mocion.xlsx` | Los 52 vínculos entre bancadas y mociones de la Figura 2 (BM01–BM52), con los congresistas, la página y la fuente de cada uno. |

Códigos de las tablas: A (antecedentes), H (hitos), P (intervalos), F (etapas), D (publicaciones en X), T (testimonios), O (discrepancias) y BM (vínculos entre bancadas y mociones).

## Cómo reproducir las figuras

Se necesita Python 3 y las librerías de `requirements.txt`. La librería `cairosvg`, que usa el primer script, requiere además la biblioteca Cairo instalada en el sistema.

```
pip install -r requirements.txt
python 01_script_linea_de_tiempo.py
python 02_script_mapa_de_actores.py
```

Cada script lee el Excel que está en su misma carpeta y guarda ahí sus resultados.

## Fuentes principales

- Congreso de la República. Agenda del Pleno de la sesión extraordinaria del 17 de febrero de 2026, pp. 2–4. https://www.congreso.gob.pe/Storage/modsnw/pdf/15825-Fs0Pl7Sr1Ub8Qv4.pdf
- Congreso de la República. Temas tratados en la sesión del Pleno del 17 de febrero de 2026, pp. 2–5. https://www3.congreso.gob.pe/Docs/legislativo/TemasTratados/files/ctt_17.feb.2026.pdf
- Centro de Noticias del Congreso. Aprobación de las mociones de censura contra José Jerí, 17 de febrero de 2026. https://comunicaciones.congreso.gob.pe/noticias/congreso-aprueba-mociones-de-censura-contra-el-presidente-de-la-republica-jose-jeri-ore/

Las demás fuentes figuran, con su enlace, en cada fila de las tablas de respaldo.
