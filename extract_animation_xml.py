#!/usr/bin/env python3
"""
Извлекает XML слайдов PowerPoint и связи к ним для анализа анимаций.

Как использовать:
1. Положите этот скрипт рядом с файлом «Презентация.pptx».
2. Запустите: py extract_animation_xml.py
3. Отправьте получившийся файл animation-dump.txt.

Исходная презентация не изменяется. Используются только библиотеки Python,
входящие в стандартную поставку.
"""

from pathlib import Path
from zipfile import ZipFile, BadZipFile
import re
import sys
import xml.dom.minidom
import xml.etree.ElementTree as ET


PPTX_NAME = "Презентация.pptx"
OUTPUT_NAME = "animation-dump.txt"


def natural_key(value: str):
    """Сортировка slide2.xml перед slide10.xml."""
    return [
        int(part) if part.isdigit() else part.lower()
        for part in re.split(r"(\d+)", value)
    ]


def pretty_xml(data: bytes) -> str:
    """Форматирует XML, сохраняя исходные данные."""
    try:
        text = data.decode("utf-8")
        return xml.dom.minidom.parseString(text).toprettyxml(indent="  ")
    except (UnicodeDecodeError, ET.ParseError, Exception):
        return data.decode("utf-8", errors="replace")


def main():
    folder = Path(__file__).resolve().parent
    pptx_path = folder / PPTX_NAME
    output_path = folder / OUTPUT_NAME

    if not pptx_path.is_file():
        candidates = sorted(folder.glob("*.pptx"))
        if len(candidates) == 1:
            pptx_path = candidates[0]
        elif not candidates:
            print(f"Не найден файл {PPTX_NAME} и рядом нет других .pptx-файлов.")
            return 1
        else:
            print("Найдено несколько презентаций. Положите нужную рядом со скриптом")
            print(f"и назовите её {PPTX_NAME}.")
            for item in candidates:
                print(f"  - {item.name}")
            return 1

    try:
        with ZipFile(pptx_path, "r") as archive:
            names = archive.namelist()
            slide_files = sorted(
                (
                    name for name in names
                    if re.fullmatch(r"ppt/slides/slide\d+\.xml", name)
                ),
                key=natural_key,
            )

            if not slide_files:
                print("В архиве не найдены XML-файлы слайдов.")
                return 1

            with output_path.open("w", encoding="utf-8", newline="\n") as out:
                out.write("POWERPOINT ANIMATION XML DUMP\n")
                out.write(f"Презентация: {pptx_path.name}\n")
                out.write(f"Размер файла: {pptx_path.stat().st_size} байт\n")
                out.write(f"Количество XML-слайдов: {len(slide_files)}\n")
                out.write("=" * 90 + "\n")

                # Порядок слайдов и их XML-содержимое.
                for index, slide_name in enumerate(slide_files, start=1):
                    out.write("\n\n")
                    out.write("#" * 90 + "\n")
                    out.write(f"СЛАЙД {index}: {slide_name}\n")
                    out.write("#" * 90 + "\n\n")
                    out.write(pretty_xml(archive.read(slide_name)))

                    rels_name = (
                        "ppt/slides/_rels/"
                        + Path(slide_name).name
                        + ".rels"
                    )
                    if rels_name in names:
                        out.write("\n\n")
                        out.write("-" * 90 + "\n")
                        out.write(f"СВЯЗИ СЛАЙДА: {rels_name}\n")
                        out.write("-" * 90 + "\n\n")
                        out.write(pretty_xml(archive.read(rels_name)))

                # SmartArt хранится отдельно от XML слайдов в ppt/diagrams.
                # Выгружаем XML диаграмм и связи, чтобы проследить изображения.
                diagram_files = sorted(
                    (
                        name for name in names
                        if name.startswith("ppt/diagrams/")
                        and (name.endswith(".xml") or name.endswith(".rels"))
                    ),
                    key=natural_key,
                )
                out.write("\\n\\n")
                out.write("=" * 90 + "\\n")
                out.write(f"ФАЙЛЫ SMARTART (ppt/diagrams): {len(diagram_files)}\\n")
                out.write("=" * 90 + "\\n")
                for diagram_name in diagram_files:
                    out.write("\\n\\n")
                    out.write("#" * 90 + "\\n")
                    out.write(f"SMARTART: {diagram_name}\\n")
                    out.write("#" * 90 + "\\n\\n")
                    out.write(pretty_xml(archive.read(diagram_name)))

                # Перечень медиафайлов нужен, чтобы проверить, какие изображения
                # присутствуют в PPTX и на какие из них ссылаются rels SmartArt.
                media_files = sorted(
                    (
                        name for name in names
                        if name.startswith("ppt/media/") and not name.endswith("/")
                    ),
                    key=natural_key,
                )
                out.write("\\n\\n")
                out.write("=" * 90 + "\\n")
                out.write(f"МЕДИАФАЙЛЫ (ppt/media): {len(media_files)}\\n")
                out.write("=" * 90 + "\\n")
                for media_name in media_files:
                    info = archive.getinfo(media_name)
                    out.write(f"{media_name} | {info.file_size} байт\\n")

                # Типы содержимого помогут определить формат частей SmartArt.
                content_types_name = "[Content_Types].xml"
                if content_types_name in names:
                    out.write("\\n\\n")
                    out.write("#" * 90 + "\\n")
                    out.write(f"ТИПЫ СОДЕРЖИМОГО: {content_types_name}\\n")
                    out.write("#" * 90 + "\\n\\n")
                    out.write(pretty_xml(archive.read(content_types_name)))

                # Общая схема и список слайдов могут помочь сопоставить
                # внутренние номера слайдов и их порядок в презентации.
                for extra_name in (
                    "ppt/presentation.xml",
                    "ppt/_rels/presentation.xml.rels",
                ):
                    if extra_name in names:
                        out.write("\n\n")
                        out.write("#" * 90 + "\n")
                        out.write(f"ДОПОЛНИТЕЛЬНЫЙ ФАЙЛ: {extra_name}\n")
                        out.write("#" * 90 + "\n\n")
                        out.write(pretty_xml(archive.read(extra_name)))

    except BadZipFile:
        print("Файл не является корректным PPTX/ZIP-архивом.")
        return 1
    except OSError as error:
        print(f"Ошибка чтения или записи файла: {error}")
        return 1

    print("Готово.")
    print(f"Презентация: {pptx_path.name}")
    print(f"Слайдов обработано: {len(slide_files)}")
    print(f"Результат: {output_path}")
    print("Исходная презентация не изменялась.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
