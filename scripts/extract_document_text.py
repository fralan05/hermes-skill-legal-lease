#!/usr/bin/env python3
"""
Извлечение текста из PDF и DOCX договоров.
Поддерживает cp1251, utf-8, кириллицу.
Запуск: python extract_document_text.py <путь_к_файлу>
"""

import sys, os, io
from pathlib import Path

# ─── PDF ───────────────────────────────────────────────────────────────────

def extract_pdf_text(path: str) -> str:
    """Извлечение текста из PDF через pdftotext (poppler)"""
    import subprocess
    try:
        r = subprocess.run(
            ["pdftotext", path, "-", "-enc", "UTF-8"],
            capture_output=True, timeout=30, encoding="utf-8"
        )
        if r.returncode == 0 and r.stdout.strip():
            return r.stdout
        # fallback — latin-1 → cp1251
        r2 = subprocess.run(
            ["pdftotext", path, "-", "-enc", "Latin1"],
            capture_output=True, timeout=30
        )
        return r2.stdout.decode("cp1251", errors="replace")
    except FileNotFoundError:
        return "ERROR: pdftotext не найден. Установи: apt install poppler-utils / brew install poppler"
    except subprocess.TimeoutExpired:
        return "ERROR: pdftotext превысил таймаут"
    except Exception as e:
        return f"ERROR: {e}"


def extract_pdf_pypdf2(path: str) -> str:
    """Резервный метод — через PyPDF2 если установлен"""
    try:
        from PyPDF2 import PdfReader
        reader = PdfReader(path)
        parts = []
        for page in reader.pages:
            t = page.extract_text()
            if t and t.strip():
                parts.append(t.strip())
        return "\n\n---\n\n".join(parts)
    except ImportError:
        return None
    except Exception as e:
        return f"ERROR(pypdf2): {e}"


# ─── DOCX ──────────────────────────────────────────────────────────────────

def extract_docx_text(path: str) -> str:
    """Извлечение текста из DOCX через прямой разбор XML"""
    from zipfile import ZipFile
    from xml.etree.ElementTree import parse

    with ZipFile(path) as z:
        # Основной документ
        xml = parse(z.open("word/document.xml"))
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

        parts = []
        for p in xml.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p"):
            texts = []
            for t in p.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t"):
                if t.text:
                    texts.append(t.text)
            if texts:
                parts.append("".join(texts))
            else:
                parts.append("")  # пустая строка — перенос абзаца

        text = "\n".join(parts)

        # Попробуем достать таблицы
        tables_text = []
        for tbl in xml.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tbl"):
            rows = []
            for row in tbl.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tr"):
                cells = []
                for cell in row.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tc"):
                    cell_text = []
                    for t in cell.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t"):
                        if t.text:
                            cell_text.append(t.text)
                    cells.append(" ".join(cell_text))
                rows.append(" | ".join(cells))
            tables_text.append("\n".join(rows))

        if tables_text:
            text += "\n\n=== ТАБЛИЦЫ ===\n" + "\n\n---\n\n".join(tables_text)

        return text


# ─── MAIN ──────────────────────────────────────────────────────────────────

def detect_encoding(path: str) -> str:
    """Автоопределение кодировки текстового файла"""
    import chardet
    try:
        with open(path, "rb") as f:
            raw = f.read(4096)
            result = chardet.detect(raw)
            return result.get("encoding", "utf-8") or "utf-8"
    except ImportError:
        return "utf-8"


def main():
    if len(sys.argv) < 2:
        print("Использование: python extract_document_text.py <путь_к_файлу>")
        sys.exit(1)

    path = sys.argv[1]
    if not os.path.exists(path):
        print(f"ERROR: Файл не найден: {path}")
        sys.exit(1)

    ext = Path(path).suffix.lower()

    text = ""

    if ext == ".pdf":
        text = extract_pdf_text(path)
        # если pdftotext не сработал — пробуем PyPDF2
        if text.startswith("ERROR"):
            fallback = extract_pdf_pypdf2(path)
            if fallback:
                text = fallback
    elif ext == ".docx":
        text = extract_docx_text(path)
    elif ext in (".txt", ""):
        enc = detect_encoding(path)
        with open(path, "r", encoding=enc, errors="replace") as f:
            text = f.read()
    else:
        print(f"ERROR: Неподдерживаемый формат: {ext}")
        sys.exit(1)

    # Очистка
    lines = text.split("\n")
    cleaned = [l.rstrip() for l in lines if l.strip() or l == "\n"]
    result = "\n".join(cleaned).strip()

    if not result:
        print("ERROR: Не удалось извлечь текст из документа")
        sys.exit(1)

    print(result)


if __name__ == "__main__":
    main()
