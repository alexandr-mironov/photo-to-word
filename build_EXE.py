#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Скрипт для сборки EXE файла
"""

import os
import sys
import subprocess
import shutil
from pathlib import Path


def install_requirements():
    """Установка зависимостей"""
    print("Установка зависимостей...")

    requirements = [
        "python-docx>=1.0.0",
        "Pillow>=10.0.0",
        "exifread>=3.0.0",
        "pyinstaller>=6.0.0"
    ]

    # Устанавливаем по одной библиотеке для лучшего контроля
    for req in requirements:
        print(f"Установка {req}...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", req])


def build_exe():
    """Сборка EXE файла с помощью PyInstaller"""
    print("\nСборка EXE файла...")

    # Удаляем старые папки сборки
    for folder in ['build', 'dist', '__pycache__']:
        if Path(folder).exists():
            shutil.rmtree(folder)
            print(f"Удалена папка: {folder}")

    # Создаем команду PyInstaller без spec файла
    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--name=PhotoToWord",
        "--onefile",
        "--clean",
        "--noconfirm",
        "--distpath=dist",
        "--workpath=build",
        "--add-data=README.txt;.",
        "--hidden-import=docx",
        "--hidden-import=docx.opc",
        "--hidden-import=docx.oxml",
        "--hidden-import=PIL",
        "--hidden-import=exifread",
        "--hidden-import=PIL._tkinter_finder",
        "main.py"
    ]

    # Добавляем иконку если есть
    if Path("icon.ico").exists():
        cmd.insert(8, "--icon=icon.ico")
        cmd.insert(8, "--windowed")  # Используем windowed с иконкой

    print(f"Команда: {' '.join(cmd)}")

    try:
        subprocess.check_call(cmd)
        print("\n✅ Сборка завершена успешно!")

    except subprocess.CalledProcessError as e:
        print(f"\n❌ Ошибка сборки: {e}")

        # Пробуем альтернативный способ
        print("\nПробуем альтернативный способ сборки...")
        build_exe_simple()
        return

    # Копируем README в dist
    if Path("README.txt").exists():
        try:
            shutil.copy("README.txt", "dist/README.txt")
            print("📝 README скопирован в dist")
        except:
            pass

    # Создаем ярлык
    if sys.platform == 'win32':
        create_shortcut()

    print(f"\n📁 EXE файл находится в: {os.path.abspath('dist')}")
    print(f"📄 Файл: {os.path.abspath('dist/PhotoToWord.exe')}")


def build_exe_simple():
    """Простой способ сборки - напрямую через PyInstaller API"""
    try:
        import PyInstaller.__main__

        args = [
            'main.py',
            '--name=PhotoToWord',
            '--onefile',
            '--clean',
            '--noconfirm',
            '--distpath=dist',
            '--workpath=build',
            '--hidden-import=docx',
            '--hidden-import=docx.opc',
            '--hidden-import=docx.oxml',
            '--hidden-import=PIL',
            '--hidden-import=exifread',
        ]

        if Path("icon.ico").exists():
            args.append('--icon=icon.ico')

        PyInstaller.__main__.run(args)
        print("\n✅ Сборка завершена (альтернативный способ)!")

    except Exception as e:
        print(f"\n❌ Ошибка альтернативной сборки: {e}")
        manual_build_instructions()


def manual_build_instructions():
    """Инструкция для ручной сборки"""
    print("\n" + "=" * 60)
    print("   РУЧНАЯ СБОРКА:")
    print("=" * 60)
    print("\n1. Откройте командную строку в этой папке")
    print("\n2. Выполните команду:")
    print("\n   pyinstaller --onefile --name PhotoToWord main.py")
    print("\n3. Добавьте иконку (если есть):")
    print("   --icon=icon.ico")
    print("\n4. EXE файл будет в папке 'dist'")
    print("\n" + "=" * 60)


def create_shortcut():
    """Создание ярлыка на рабочем столе (Windows)"""
    try:
        import winshell
        from win32com.client import Dispatch

        desktop = winshell.desktop()
        target_path = os.path.abspath("dist/PhotoToWord.exe")

        if not Path(target_path).exists():
            print(f"Файл {target_path} не найден!")
            return

        shortcut_path = os.path.join(desktop, "PhotoToWord.lnk")

        shell = Dispatch('WScript.Shell')
        shortcut = shell.CreateShortCut(shortcut_path)
        shortcut.Targetpath = target_path
        shortcut.WorkingDirectory = os.path.dirname(target_path)
        shortcut.IconLocation = target_path
        shortcut.save()

        print(f"📝 Ярлык создан на рабочем столе: {shortcut_path}")

    except ImportError:
        print("Для создания ярлыка установите: pip install winshell pypiwin32")
        print("Или создайте ярлык вручную через ПКМ -> Создать ярлык")
    except Exception as e:
        print(f"Не удалось создать ярлык: {e}")


def create_sample_files():
    """Создание примеров файлов если их нет"""

    # Создаем README если нет
    if not Path("README.txt").exists():
        readme_content = """PhotoToWord - Конвертер фотографий в Word с EXIF

ИНСТРУКЦИЯ:

1. ПРОСТОЙ СПОСОБ:
   - Перетащите папку с фотографиями на файл PhotoToWord.exe
   - Дождитесь завершения обработки
   - Word документ будет создан в той же папке

2. ЧЕРЕЗ КОМАНДНУЮ СТРОКУ:
   PhotoToWord.exe "C:\\Мои фото\\Отпуск"
   PhotoToWord.exe "C:\\Фотографии" --output "C:\\Отчет.docx"

3. НАСТРОЙКИ:
   --output, -o  : Указать путь для сохранения документа
   --verbose, -v : Подробный вывод процесса

ПОДДЕРЖИВАЕМЫЕ ФОРМАТЫ:
   JPG, JPEG, PNG, TIFF, BMP, GIF

ВЫХОДНОЙ ДОКУМЕНТ:
   - Каждая фотография на отдельной странице
   - Альбомная ориентация
   - EXIF данные под каждой фотографией
   - Автоматическое изменение размера изображений
"""
        with open("README.txt", "w", encoding="utf-8") as f:
            f.write(readme_content)
        print("📝 Создан файл README.txt")

    # Создаем requirements.txt если нет
    if not Path("requirements.txt").exists():
        with open("requirements.txt", "w", encoding="utf-8") as f:
            f.write("python-docx>=1.0.0\nPillow>=10.0.0\nexifread>=3.0.0\n")
        print("📝 Создан файл requirements.txt")

    # Создаем пустой config.json если нужен
    if not Path("config.json").exists():
        config = {
            "max_image_width_inches": 6.5,
            "default_font": "Calibri",
            "page_margin_cm": 2
        }
        import json
        with open("config.json", "w", encoding="utf-8") as f:
            json.dump(config, f, indent=2, ensure_ascii=False)
        print("📝 Создан файл config.json")


def main():
    """Основная функция сборки"""
    print("=" * 60)
    print("   Сборка PhotoToWord EXE")
    print("=" * 60)

    # Создаем необходимые файлы
    create_sample_files()

    # Устанавливаем зависимости
    print("\n1. Проверка зависимостей...")
    install_requirements()

    # Проверяем основной скрипт
    print("\n2. Проверка основного скрипта...")
    if not Path("main.py").exists():
        print("❌ Ошибка: Файл main.py не найден!")
        print("Создайте файл main.py с основным кодом")
        return

    # Собираем EXE
    print("\n3. Сборка EXE файла...")
    build_exe()

    # Финальные инструкции
    print("\n" + "=" * 60)
    print("   ИНСТРУКЦИЯ ПО ИСПОЛЬЗОВАНИЮ:")
    print("=" * 60)
    print("\n🚀 СПОСОБ 1 - Перетаскивание:")
    print("   Перетащите папку с фото на PhotoToWord.exe")

    print("\n🖥️  СПОСОБ 2 - Командная строка:")
    print('   PhotoToWord.exe "C:\\Путь\\к\\папке"')
    print('   PhotoToWord.exe "C:\\Фото" --output "C:\\Отчет.docx"')

    print("\n⚙️  ДОПОЛНИТЕЛЬНЫЕ ОПЦИИ:")
    print("   --help              Показать справку")
    print("   --verbose / -v      Подробный вывод")
    print("   --output / -o       Указать путь сохранения")

    print("\n📊 ПОДДЕРЖИВАЕМЫЕ ФОРМАТЫ:")
    print("   JPG, JPEG, PNG, TIFF, BMP, GIF")

    print("\n" + "=" * 60)
    print("   ✅ СБОРКА ЗАВЕРШЕНА")
    print("=" * 60)

    input("\nНажмите Enter для выхода...")


if __name__ == "__main__":
    main()
