#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
PhotoToWord - Создание Word документа из фотографий с EXIF данными
"""

import sys
import os
import argparse
import traceback
from pathlib import Path
from datetime import datetime
from typing import List, Dict, Optional, Tuple
import logging
import math

# Импорт библиотек
try:
    from docx import Document
    from docx.shared import Inches, Cm, Pt, RGBColor
    from docx.enum.section import WD_ORIENT, WD_SECTION
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    from PIL import Image, ImageOps
    import exifread
except ImportError as e:
    print(f"Ошибка: Не установлены необходимые библиотеки. Установите: pip install -r requirements.txt")
    print(f"Детали: {e}")
    sys.exit(1)

# Настройка логирования
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('phototoword.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


class PhotoToWordConverter:
    def __init__(self, output_path: Optional[str] = None):
        """Инициализация конвертера"""
        self.supported_formats = ['.jpg', '.jpeg', '.png', '.tiff', '.tif', '.bmp', '.gif']
        self.output_path = output_path

        # Настройки страницы (альбомная A4)
        self.page_width_cm = 29.7  # Ширина альбомной A4
        self.page_height_cm = 21.0  # Высота альбомной A4
        self.margin_cm = 2.0  # Отступы со всех сторон

        # Расчет доступной области для контента
        self.content_width_cm = self.page_width_cm - (2 * self.margin_cm)
        self.content_height_cm = self.page_height_cm - (2 * self.margin_cm)

        # Высота под EXIF данные (примерно 3 см)
        self.exif_height_cm = 3.0

        # Максимальная высота изображения
        self.max_image_height_cm = self.content_height_cm - self.exif_height_cm - 1.0  # минус отступ

        # Максимальная ширина изображения
        self.max_image_width_cm = self.content_width_cm

        # Только важные EXIF поля
        self.important_exif_fields = {
            'Image Model': 'Камера',
            'Image Make': 'Производитель',
            'EXIF DateTimeOriginal': 'Дата съемки',
            'EXIF DateTimeDigitized': 'Дата оцифровки',
            'EXIF FocalLength': 'Фокусное расстояние',
            'EXIF FNumber': 'Диафрагма',
            'EXIF ExposureTime': 'Выдержка',
            'EXIF ISOSpeedRatings': 'ISO',
            'EXIF LensModel': 'Объектив'
        }

    def get_image_files(self, folder_path: str) -> List[Path]:
        """Получение списка изображений в папке"""
        folder = Path(folder_path)
        if not folder.exists():
            raise FileNotFoundError(f"Папка не найдена: {folder_path}")

        image_files = []
        for ext in self.supported_formats:
            image_files.extend(folder.glob(f'*{ext}'))
            image_files.extend(folder.glob(f'*{ext.upper()}'))

        # Убираем дубликаты (на случай если регистр повлиял)
        image_files = list(set(image_files))

        # Сортировка по имени файла
        image_files.sort(key=lambda x: x.name.lower())

        logger.info(f"Найдено {len(image_files)} изображений")
        return image_files

    def get_exif_data(self, image_path: Path) -> Dict[str, str]:
        """Извлечение только важных EXIF данных из изображения"""
        exif_data = {}

        try:
            with open(image_path, 'rb') as f:
                tags = exifread.process_file(f, details=False)

                for tag_key, tag_value in tags.items():
                    tag_str = str(tag_key)
                    if tag_str in self.important_exif_fields:
                        display_name = self.important_exif_fields[tag_str]
                        value_str = str(tag_value)

                        # Форматируем значения
                        if '/' in value_str and ' ' not in value_str:
                            try:
                                parts = value_str.split('/')
                                if len(parts) == 2:
                                    num, den = int(parts[0]), int(parts[1])
                                    if den != 0:
                                        if num == 1:
                                            value_str = f"1/{den}"
                                        else:
                                            value_str = f"{num}/{den}"
                            except:
                                pass
                        elif tag_str == 'EXIF DateTimeOriginal' or tag_str == 'EXIF DateTimeDigitized':
                            try:
                                # Пытаемся красиво отформатировать дату
                                value_str = value_str.replace(':', '-', 2)
                            except:
                                pass
                        elif tag_str == 'EXIF FocalLength':
                            try:
                                if ' ' in value_str:
                                    parts = value_str.split()
                                    if len(parts) == 2 and parts[1] == 'mm':
                                        value_str = parts[0] + ' мм'
                            except:
                                pass

                        exif_data[display_name] = value_str

        except Exception as e:
            logger.warning(f"Не удалось прочитать EXIF из {image_path.name}: {e}")

        return exif_data

    def calculate_image_size(self, image_path: Path) -> Tuple[float, float]:
        """Расчет оптимального размера изображения для вставки в Word"""
        try:
            with Image.open(image_path) as img:
                # Получаем размеры в пикселях
                width_px, height_px = img.size

                # Получаем DPI
                dpi_x, dpi_y = img.info.get('dpi', (72, 72))

                # Конвертируем в сантиметры
                width_cm = (width_px / dpi_x) * 2.54
                height_cm = (height_px / dpi_y) * 2.54

                # Проверяем, нужно ли масштабировать
                scale_factor = 1.0

                # Проверяем по высоте
                if height_cm > self.max_image_height_cm:
                    scale_factor = min(scale_factor, self.max_image_height_cm / height_cm)

                # Проверяем по ширине
                if width_cm > self.max_image_width_cm:
                    scale_factor = min(scale_factor, self.max_image_width_cm / width_cm)

                # Применяем масштаб
                if scale_factor < 1.0:
                    width_cm *= scale_factor
                    height_cm *= scale_factor

                return width_cm, height_cm

        except Exception as e:
            logger.warning(f"Не удалось рассчитать размер {image_path.name}: {e}")
            # Возвращаем максимальный размер по умолчанию
            return self.max_image_width_cm, self.max_image_height_cm

    def create_word_document(self, image_files: List[Path], output_path: Optional[Path] = None) -> Path:
        """Создание Word документа с фотографиями и EXIF данными"""

        if not image_files:
            raise ValueError("Нет изображений для обработки")

        # Определяем путь для сохранения
        if output_path:
            output_file = Path(output_path)
        elif self.output_path:
            output_file = Path(self.output_path)
        else:
            folder = image_files[0].parent
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_file = folder / f"Фотографии_с_EXIF_{timestamp}.docx"

        # Создаем документ
        doc = Document()

        # Настройка шрифта по умолчанию
        style = doc.styles['Normal']
        style.font.name = 'Calibri'
        style.font.size = Pt(11)

        # Первая страница - титульная (можно пропустить, если не нужна)
        # doc.add_heading('Каталог фотографий', 0)
        # doc.add_paragraph(f"Дата создания: {datetime.now().strftime('%d.%m.%Y %H:%M')}")
        # doc.add_paragraph(f"Количество фотографий: {len(image_files)}")
        # doc.add_paragraph(f"Папка: {image_files[0].parent}")
        # doc.add_page_break()

        # Обработка каждой фотографии
        for idx, img_path in enumerate(image_files, 1):
            logger.info(f"Обработка {idx}/{len(image_files)}: {img_path.name}")

            try:
                # Добавляем новый раздел с альбомной ориентацией для КАЖДОЙ фотографии
                if idx == 1:
                    # Первый раздел
                    section = doc.sections[0]
                else:
                    # Добавляем новый раздел
                    doc.add_section(WD_SECTION.NEW_PAGE)
                    section = doc.sections[-1]

                # Настраиваем раздел
                section.orientation = WD_ORIENT.LANDSCAPE
                section.page_width = Cm(self.page_width_cm)
                section.page_height = Cm(self.page_height_cm)
                section.left_margin = Cm(self.margin_cm)
                section.right_margin = Cm(self.margin_cm)
                section.top_margin = Cm(self.margin_cm)
                section.bottom_margin = Cm(self.margin_cm)

                # Заголовок с номером (небольшой)
                heading = doc.add_heading(level=2)
                run = heading.add_run(f'Фото {idx}: {img_path.name}')
                run.font.size = Pt(12)
                run.bold = True

                # Добавляем изображение с расчетом размера
                try:
                    # Рассчитываем оптимальный размер
                    width_cm, height_cm = self.calculate_image_size(img_path)

                    # Вставляем изображение
                    paragraph = doc.add_paragraph()
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    run = paragraph.add_run()

                    # Вставляем изображение с конкретными размерами
                    run.add_picture(str(img_path), width=Cm(width_cm))

                    # Добавляем пустую строку для отступа
                    doc.add_paragraph()

                except Exception as e:
                    logger.error(f"Не удалось вставить изображение {img_path.name}: {e}")
                    doc.add_paragraph(f"[Ошибка загрузки изображения: {img_path.name}]")

                # Добавляем EXIF данные (только важные)
                exif_data = self.get_exif_data(img_path)

                if exif_data:
                    # Создаем таблицу для EXIF данных (2 колонки)
                    table = doc.add_table(rows=0, cols=2)
                    table.style = 'Table Grid'
                    table.autofit = False

                    # Настраиваем ширину колонок
                    for cell in table.columns[0].cells:
                        cell.width = Cm(5)
                    for cell in table.columns[1].cells:
                        cell.width = Cm(8)

                    # Порядок отображения полей
                    display_order = [
                        'Дата съемки',
                        'Камера',
                        'Производитель',
                    ]

                    # Добавляем только существующие поля в нужном порядке
                    for field in display_order:
                        if field in exif_data:
                            row_cells = table.add_row().cells
                            row_cells[0].text = field + ":"
                            row_cells[1].text = exif_data[field]

                            # Жирный шрифт для названий полей
                            for paragraph in row_cells[0].paragraphs:
                                for run in paragraph.runs:
                                    run.bold = True

                else:
                    doc.add_paragraph('EXIF данные не найдены').alignment = WD_ALIGN_PARAGRAPH.CENTER

                # Если это не последняя фотография, добавляем разрыв страницы
                # (но у нас уже каждый раздел - новая страница)

            except Exception as e:
                logger.error(f"Ошибка при обработке {img_path.name}: {e}")
                doc.add_paragraph(f"Ошибка обработки файла: {img_path.name}")
                continue

        # Сохраняем документ
        try:
            doc.save(str(output_file))
            logger.info(f"Документ успешно создан: {output_file}")
            return output_file

        except Exception as e:
            logger.error(f"Ошибка сохранения документа: {e}")
            raise

    def process_folder(self, folder_path: str) -> Path:
        """Основной метод обработки папки"""
        logger.info(f"Начало обработки папки: {folder_path}")

        try:
            # Получаем изображения
            image_files = self.get_image_files(folder_path)

            if not image_files:
                logger.warning("В указанной папке не найдено изображений")
                raise ValueError("Изображения не найдены")

            # Создаем документ
            output_file = self.create_word_document(image_files)

            return output_file

        except Exception as e:
            logger.error(f"Ошибка обработки: {e}")
            raise


def main():
    """Точка входа в программу"""

    parser = argparse.ArgumentParser(
        description='Создание Word документа из фотографий с EXIF данными',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''
Примеры использования:
  PhotoToWord.exe "C:\\Мои фото\\Отпуск"
  PhotoToWord.exe "C:\\Фотографии" --output "C:\\Отчет.docx"
  PhotoToWord.exe --help
        '''
    )

    parser.add_argument(
        'folder',
        nargs='?',
        default='.',
        help='Путь к папке с фотографиями (по умолчанию текущая папка)'
    )

    parser.add_argument(
        '--output', '-o',
        help='Путь для сохранения Word документа'
    )

    parser.add_argument(
        '--verbose', '-v',
        action='store_true',
        help='Подробный вывод'
    )

    parser.add_argument(
        '--notitle',
        action='store_true',
        help='Не создавать титульную страницу'
    )

    args = parser.parse_args()

    # Настраиваем уровень логирования
    if args.verbose:
        logger.setLevel(logging.DEBUG)

    print("\n" + "=" * 60)
    print("   PhotoToWord - Конвертер фотографий в Word с EXIF")
    print("=" * 60)

    try:
        # Создаем конвертер
        converter = PhotoToWordConverter(args.output)

        # Обрабатываем папку
        output_file = converter.process_folder(args.folder)

        print(f"\n✅ Готово! Документ создан:")
        print(f"📄 {output_file}")
        print(f"\n📊 Обработано фотографий: {len(list(Path(args.folder).glob('*.jpg')))}")

        # Спрашиваем, открыть ли документ
        if sys.platform == 'win32':
            try:
                import subprocess
                response = input("\nОткрыть документ? (y/n): ").lower()
                if response in ('y', 'yes', 'д', 'да'):
                    os.startfile(output_file)
            except:
                pass

    except Exception as e:
        print(f"\n❌ Ошибка: {e}")
        print("\nПодробности в файле phototoword.log")
        logger.error(traceback.format_exc())
        input("\nНажмите Enter для выхода...")
        sys.exit(1)


if __name__ == "__main__":
    main()