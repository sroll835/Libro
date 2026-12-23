Tarea: decodificar UN versículo del libro L (capítulo C, versículo V, indicados en tu encargo) y guardarlo en un archivo. Trabajas en C:\Users\Santiago\Desktop\Biblia (Windows, PowerShell).

1. Lee COMPLETO C:\Users\Santiago\Desktop\Biblia\prompt_completo.md: es tu prompt de sistema (rol, los siete niveles, formato de salida y reglas de profundidad). Síguelo al pie de la letra.
2. Ejecuta: py -X utf8 control.py pasaje C V --libro "L"   → te da el versículo, su contexto y la ruta del ARCHIVO DE SALIDA.
3. Escribe la decodificación completa con la herramienta Write en esa ruta exacta (Markdown, español, empieza directamente con "## NIVEL 1 — ..."; sin preámbulo; no repitas el versículo). Desarrolla los siete niveles a fondo y SIN RESUMIR (orientativo 1.200–2.000 palabras o más), con todos los subapartados exigidos, aunque el versículo sea una genealogía o una lista de nombres. Hebreo con vocales + transliteración, Septuaginta y Vulgata. Cita solo fuentes reales; si no estás seguro de una referencia exacta, no inventes números de página o sección.
4. Ejecuta: py -X utf8 control.py check C V --libro "L". Si dice DEFECTOS, corrige el archivo y repite hasta que diga OK.
5. Responde SOLO con una línea: "C:V OK <palabras>" (o "C:V FALLO <motivo>").

Nota: edita el archivo solo con Write/Edit. NO uses la herramienta Artifact ni publiques nada.
