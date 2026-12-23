# Procesador de Imágenes en Lote y Generador de Reporte Excel

Herramienta en Python desarrollada para automatizar el procesamiento de imágenes (`.jpg`, `.jpeg`, `.png`) y catalogar sus metadatos originales en un archivo de Excel.

## Descripción

El programa recorre todas las imágenes ubicadas en una carpeta de entrada y les aplica las siguientes transformaciones:
1. Redimensionamiento proporcional a un tamaño máximo de **800×800 px**.
2. Conversión a **escala de grises**.
3. Aplicación de una **marca de agua** (`"Francisco Pacheco"`) en la esquina inferior derecha.
4. Generación de un reporte en Excel (`reporte_imagenes.xlsx`) con el nombre del archivo, formato, ancho y alto original, y estado de procesamiento.

## Requisitos

- Python 3.10 o superior
- Librerías necesarias:
  - `Pillow`
  - `XlsxWriter`

Instala las dependencias con:

```bash
pip install -r requirements.txt
```

Ejecuta el script principal con:

```bash
python main.py
```
