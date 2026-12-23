import os
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont
import xlsxwriter


def process_images(
    input_dir: str = "img_entrada",
    output_dir: str = "img_salida",
    watermark_text: str = "Francisco Pacheco",
    report_filename: str = "reporte_imagenes.xlsx",
) -> None:
    """Procesa un lote de imágenes aplicándoles redimensionamiento, escala de grises y marca de agua.

    Recorre los archivos con extensiones válidas (``.jpg``, ``.jpeg``, ``.png``) dentro del
    directorio de entrada, los redimensiona manteniendo su proporción (máximo 800x800 px),
    los convierte a escala de grises, les estampa una marca de agua en la esquina inferior
    derecha y guarda el resultado en el directorio de salida. Al finalizar, genera un reporte
    en Excel con los metadatos originales de cada imagen procesada.

    Si el directorio de entrada no existe, la función lo crea y termina su ejecución para que
    el usuario pueda colocar las imágenes.

    Args:
        input_dir (str, optional): Ruta de la carpeta con las imágenes originales.
            Por defecto ``"img_entrada"``.
        output_dir (str, optional): Ruta de la carpeta donde se guardarán las imágenes
            procesadas. Por defecto ``"img_salida"``.
        watermark_text (str, optional): Texto de la marca de agua que se aplicará a cada
            imagen. Por defecto ``"Francisco Pacheco"``.
        report_filename (str, optional): Nombre o ruta del archivo Excel de salida.
            Por defecto ``"reporte_imagenes.xlsx"``.
    """
    input_path = Path(input_dir)
    output_path = Path(output_dir)

    if not input_path.exists():
        os.makedirs(input_path)
        print(f"Se creó '{input_dir}'. Coloca imágenes .jpg o .png allí y vuelve a ejecutar.")
        return

    output_path.mkdir(parents=True, exist_ok=True)
    valid_extensions = {".jpg", ".jpeg", ".png"}
    report_rows = []

    for file_path in sorted(input_path.iterdir()):
        if not file_path.is_file() or file_path.suffix.lower() not in valid_extensions:
            continue

        try:
            with Image.open(file_path) as img:
                original_format = img.format or file_path.suffix.replace(".", "").upper()
                original_width, original_height = img.size
                processed_img = img.copy()
                processed_img.thumbnail((800, 800), Image.Resampling.LANCZOS)
                grayscale_img = processed_img.convert("L")
                watermarked_rgba = grayscale_img.convert("RGBA")
                txt_layer = Image.new("RGBA", watermarked_rgba.size, (255, 255, 255, 0))
                draw = ImageDraw.Draw(txt_layer)
                font_size = max(16, watermarked_rgba.width // 28)
                try:
                    font = ImageFont.truetype("arial.ttf", font_size)
                except OSError:
                    font = ImageFont.load_default()
                bbox = draw.textbbox((0, 0), watermark_text, font=font)
                text_width = bbox[2] - bbox[0]
                text_height = bbox[3] - bbox[1]
                margin = 15
                x = max(margin, watermarked_rgba.width - text_width - margin)
                y = max(margin, watermarked_rgba.height - text_height - margin)
                draw.text((x + 1, y + 1), watermark_text, font=font, fill=(0, 0, 0, 160))
                draw.text((x, y), watermark_text, font=font, fill=(255, 255, 255, 200))
                combined = Image.alpha_composite(watermarked_rgba, txt_layer)
                final_img = combined.convert("L")
                save_target = output_path / file_path.name
                final_img.save(save_target)
                report_rows.append(
                    {
                        "filename": file_path.name,
                        "format": original_format,
                        "width": original_width,
                        "height": original_height,
                        "status": "Procesada",
                    }
                )
                print(
                    f"[OK] {file_path.name} "
                    f"({original_width}x{original_height} -> {final_img.size[0]}x{final_img.size[1]})"
                )

        except Exception as error:
            print(f"[ERROR] No se pudo procesar '{file_path.name}': {error}")
    generate_excel_report(report_rows, report_filename)


def generate_excel_report(rows: list[dict], report_filename: str) -> None:
    """Genera un reporte en formato Excel con el catálogo de imágenes procesadas.

    Crea un libro de trabajo con una hoja llamada ``"Catálogo de Imágenes"`` que incluye
    encabezados con formato y una fila por cada imagen con su nombre original, formato,
    dimensiones originales (ancho y alto) y estado de procesamiento.

    Args:
        rows (list[dict]): Lista de diccionarios donde cada elemento representa una imagen
            y debe contener las claves ``"filename"``, ``"format"``, ``"width"``,
            ``"height"`` y ``"status"``.
        report_filename (str): Nombre o ruta del archivo ``.xlsx`` que se creará.
    """
    workbook = xlsxwriter.Workbook(report_filename)
    worksheet = workbook.add_worksheet("Catálogo de Imágenes")
    header_format = workbook.add_format(
        {
            "bold": True,
            "font_color": "#FFFFFF",
            "bg_color": "#2C3E50",
            "border": 1,
            "align": "center",
            "valign": "vcenter",
        }
    )
    cell_format = workbook.add_format({"border": 1, "align": "left"})
    center_format = workbook.add_format({"border": 1, "align": "center"})
    status_format = workbook.add_format(
        {
            "border": 1,
            "align": "center",
            "bold": True,
            "font_color": "#1E8449",
            "bg_color": "#EAFAF1",
        }
    )

    headers = [
        "Nombre del archivo original",
        "Formato de la imagen",
        "Ancho original",
        "Alto original",
        "Estado",
    ]
    worksheet.set_row(0, 24)
    for col_idx, title in enumerate(headers):
        worksheet.write(0, col_idx, title, header_format)

    for row_idx, item in enumerate(rows, start=1):
        worksheet.write(row_idx, 0, item["filename"], cell_format)
        worksheet.write(row_idx, 1, item["format"], center_format)
        worksheet.write(row_idx, 2, item["width"], center_format)
        worksheet.write(row_idx, 3, item["height"], center_format)
        worksheet.write(row_idx, 4, item["status"], status_format)

    worksheet.set_column(0, 0, 32)
    worksheet.set_column(1, 1, 22)
    worksheet.set_column(2, 3, 16)
    worksheet.set_column(4, 4, 16)
    workbook.close()
    print(f"\nReporte generado exitosamente: '{report_filename}' ({len(rows)} imágenes registradas).")


if __name__ == "__main__":
    process_images()