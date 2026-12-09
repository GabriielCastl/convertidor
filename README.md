# Parquet Studio

Aplicación web estática para convertir archivos Excel, CSV y texto delimitado a Apache Parquet. Todo el procesamiento ocurre en el navegador: los archivos no se suben a ningún servidor.

## Usar la aplicación

Abre `index.html` en un navegador moderno o visita la URL de GitHub Pages después de activar el despliegue. Selecciona o arrastra un archivo `.xlsx`, `.xls`, `.csv`, `.tsv` o `.txt`, revisa la vista previa y pulsa **Convertir a Parquet** para descargar el resultado.

- En Excel se convierte la primera hoja con datos.
- CSV y texto admiten delimitadores coma, punto y coma, tabulador o barra vertical. Un `.txt` sin delimitadores se convierte en una tabla de una columna.
- Las columnas que contienen solo números o valores booleanos se tipan automáticamente; las demás se conservan como texto.
- El archivo se procesa en el dispositivo. Para cargar las librerías de conversión se necesita conexión a internet.

## Publicar en GitHub Pages

El flujo de trabajo de GitHub Actions en `.github/workflows/pages.yml` publica el contenido de la rama `main` automáticamente. En GitHub, abre **Settings → Pages** y selecciona **GitHub Actions** como origen si todavía no está configurado. Tras el primer despliegue, la URL aparecerá en esa sección.

No se necesita instalar dependencias ni ejecutar un paso de compilación.
