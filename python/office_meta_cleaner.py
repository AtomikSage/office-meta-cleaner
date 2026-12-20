#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
office_meta_cleaner.py — очистка документов Word / Excel / PowerPoint от сведений
об авторе и о том, кто сохранил файл.

Что удаляется:
  * docProps/core.xml      — dc:creator (Автор), cp:lastModifiedBy (Кем сохранено),
                             dc:title (Название), dc:subject (Тема), dc:description,
                             cp:keywords (Ключевые слова), cp:category,
                             cp:contentStatus, cp:version, dcterms:created,
                             dcterms:modified, cp:revision
  * docProps/app.xml       — Company (Организация), Manager (Руководитель),
                             LastModifiedBy (Автор последнего сохранения),
                             Application/AppVersion (версия программы),
                             HyperlinkBase, Template
  * docProps/custom.xml    — все настраиваемые свойства
  * word/comments.xml и др.— атрибут w:author (имя автора примечания/правки)
  * word/settings.xml,
    word/document.xml      — идентификаторы редакций w:rsid* (метка «кто правил»),
                             w:documentProtection / w:writeProtection
  * xl/workbook.xml        — атрибут userId (кто последним сохранил книгу)
  * PDF                    — /Author, /Creator, /Producer, /Title, XMP-метаданные
  * Изображения (jpg/png/tiff/webp) — EXIF/XMP/IPTC (Artist, Copyright, Software)
  * --extended             — атрибуты NTFS: «Автор»/«Кем сохранено», владелец,
                             метка «Из интернета» (Zone.Identifier)

Применяется и к целой папке (с рекурсией), и к отдельным файлам.

Режимы запуска
--------------
    python3 office_meta_cleaner.py                        # веб-интерфейс в браузере (Windows: python)
    python3 office_meta_cleaner.py --web                  # то же самое явно
    python3 office_meta_cleaner.py --gui                  # окно tkinter (если установлен)
    python3 office_meta_cleaner.py "папка"                # консольная очистка папки
    python3 office_meta_cleaner.py "папка" -r             # папка + все подпапки
    python3 office_meta_cleaner.py a.docx b.xlsx c.pptx   # отдельные файлы
    python3 office_meta_cleaner.py "папка" -n             # только показать план
    python3 office_meta_cleaner.py --self-test

GUI по умолчанию — веб-интерфейс: программа поднимает локальный HTTP-сервер
(только стандартная библиотека Python) и открывает браузер. Так интерфейс
работает «из коробки» и на Windows, и на ALT Linux без установки чего-либо —
нужен лишь Python 3.8+ и браузер. Вся логика очистки остаётся в этом же файле.

По умолчанию перед изменением каждого файла создаётся резервная копия
в папке _backup (рядом с обрабатываемой папкой, структура подпапок сохраняется).

Для Office-файлов внешние библиотеки не нужны. Для PDF и картинок —
необязательные pypdf/Pillow.
"""

from __future__ import annotations

import ctypes


def _hide_console() -> None:
    """На Windows прячет консольное окно — утилита живёт в браузере."""
    if sys.platform.startswith("win"):
        try:
            ctypes.windll.user32.ShowWindow(ctypes.windll.kernel32.GetConsoleWindow(), 0)
        except Exception:
            pass


import argparse
import time
import json
import os
import queue
import shutil
import stat
import subprocess
import sys
import threading
import traceback
import zipfile
from dataclasses import dataclass, field
from xml.etree import ElementTree as ET

# Вывод кириллицы при перенаправлении (например, `--json > report.json`):
# на Windows кодировка потока по умолчанию может быть не UTF-8, из-за чего
# русские строки ломаются. При перенаправлении принудительно пишем UTF-8,
# интерактивную консоль не трогаем (она и так корректно выводит Юникод).
for _stream in (sys.stdout, sys.stderr):
    if not getattr(_stream, "isatty", lambda: True)() and hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

APP_NAME = "Очистка метаданных Office"
APP_VERSION = "1.0"
BACKUP_DIR_NAME = "_backup"
TMP_PREFIX = ".omc_tmp_"

# ---------------------------------------------------------------------------
# Поддерживаемые форматы
# ---------------------------------------------------------------------------

OOXML_EXTS = {".docx", ".docm", ".dotx", ".dotm",
              ".xlsx", ".xlsm", ".xltx", ".xltm",
              ".pptx", ".pptm", ".potx", ".ppsx"}
IMAGE_EXTS = {".jpg", ".jpeg", ".jpe", ".png", ".tif", ".tiff", ".webp"}
PDF_EXTS = {".pdf"}
# Старые двоичные форматы: чистить нельзя, сообщаем об этом явно.
LEGACY_EXTS = {".doc", ".xls", ".ppt", ".dot", ".xlt"}
SUPPORTED_EXTS = OOXML_EXTS | IMAGE_EXTS | PDF_EXTS

# ---------------------------------------------------------------------------
# Пространства имён OOXML
# ---------------------------------------------------------------------------

NS_CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
NS_DC = "http://purl.org/dc/elements/1.1/"
NS_DCTERMS = "http://purl.org/dc/terms/"
NS_DCMITYPE = "http://purl.org/dc/dcmitype/"
NS_XSI = "http://www.w3.org/2001/XMLSchema-instance"
NS_EP = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
NS_VT = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
NS_CUSTOM = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"

# Префиксы, под которыми пространства имён должны попадать обратно в файл.
# Если их не зарегистрировать, ElementTree переименует всё в ns0, ns1, … —
# Office такие файлы читает неохотно.
NAMESPACE_PREFIXES = {
    NS_CP: "cp",
    NS_DC: "dc",
    NS_DCTERMS: "dcterms",
    NS_DCMITYPE: "dcmitype",
    NS_XSI: "xsi",
    NS_EP: "ep",
    NS_VT: "vt",
    NS_CUSTOM: "cust",
    NS_W: "w",
    NS_CT: "ct",
    "http://schemas.openxmlformats.org/package/2006/relationships": "",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships": "r",
    "http://schemas.openxmlformats.org/wordprocessingml/2006/wordprocessingDrawing": "wp",
    "http://schemas.openxmlformats.org/markup-compatibility/2006": "mc",
    "http://schemas.microsoft.com/office/word/2010/wordml": "w14",
    "http://schemas.openxmlformats.org/drawingml/2006/main": "a",
    "http://schemas.openxmlformats.org/presentationml/2006/main": "p",
    "http://schemas.openxmlformats.org/spreadsheetml/2006/main": "x",
}


def register_namespaces() -> None:
    """Фиксируем привычные префиксы, чтобы не получить ns0/ns1 в готовом файле."""
    for uri, prefix in NAMESPACE_PREFIXES.items():
        register_prefix(prefix, uri)


def register_prefix(prefix: str, uri: str) -> None:
    if not prefix or not uri:
        return
    try:
        ET.register_namespace(prefix, uri)
    except (ValueError, KeyError):
        pass


register_namespaces()

# ---------------------------------------------------------------------------
# Что именно удаляем
# ---------------------------------------------------------------------------

# docProps/core.xml -> {локальное имя: требуется ли флаг "author"}
CORE_TAGS = {
    "creator": True,
    "lastModifiedBy": True,
    "revision": True,
    "title": False,
    "subject": False,
    "description": False,
    "keywords": False,
    "category": False,
    "contentStatus": False,
    "version": False,
    "created": False,
    "modified": False,
    "language": False,
    "lastPrinted": False,
}

# docProps/app.xml -> {локальное имя: требуется ли флаг}
APP_TAGS = {
    "Company": False,
    "Manager": False,
    "LastModifiedBy": True,
    "Application": False,
    "AppVersion": False,
    "HyperlinkBase": False,
    "Template": False,
}

# Персональные атрибуты Word / Excel / PowerPoint (локальное имя без префикса).
# Сюда попадают авторы примечаний, правок, сносок и «людей» в общих документах.
AUTHOR_ATTR_NAMES = {
    "author", "initials", "userId", "providerId", "presenceInfoId",
    "lastKnownProvider", "personId", "commentId", "threadId",
}

# Элементы, которые несут авторство правок (режим «Исправления»).
REDLINE_TAGS = {
    "ins", "del", "moveFrom", "moveTo", "moveFromRangeStart", "moveFromRangeEnd",
    "moveToRangeStart", "moveToRangeEnd", "cellIns", "cellDel", "cellMerge",
    "customXmlInsRangeStart", "customXmlInsRangeEnd",
    "customXmlDelRangeStart", "customXmlDelRangeEnd",
}

# Части документа Word, где встречается авторство.
PARTS_COMMENTS = {
    "comments.xml", "commentsExtended.xml", "commentsIds.xml", "commentsExtensible.xml",
    "people.xml",
}
PARTS_NOTES = {"footnotes.xml", "endnotes.xml"}

# Части с содержимым, где могут быть правки и идентификаторы редакций.
PARTS_CONTENT = {
    "document.xml", "document2.xml", "header1.xml", "header2.xml", "header3.xml",
    "header4.xml", "header5.xml", "header6.xml", "footer1.xml", "footer2.xml",
    "footer3.xml", "footer4.xml", "footer5.xml", "footer6.xml",
    "footnotes.xml", "endnotes.xml", "comments.xml",
}

# Атрибуты-идентификаторы редакций (w:rsidR, w:rsidRDefault, ...)
RSID_LOCAL_NAMES = {
    "rsid", "rsidR", "rsidRDefault", "rsidRPr", "rsidDel", "rsidP", "rsidTr",
    "rsidSect", "rsidRoot", "rsidTrPr",
}
RSID_ATTRS = {"{%s}%s" % (NS_W, n) for n in RSID_LOCAL_NAMES}


@dataclass
class Options:
    """Какие группы данных вычищать."""
    author: bool = True          # автор / кем сохранено
    docprops: bool = True        # остальные свойства документа
    revisions: bool = True       # rsid, защита документа, авторы примечаний/правок
    custom: bool = True          # настраиваемые свойства
    extended: bool = False       # NTFS-атрибуты, EXIF у картинок, PDF
    backup: bool = True
    recursive: bool = False
    dry_run: bool = False
    keep_timestamps: bool = False

    def any_content(self) -> bool:
        return self.author or self.docprops or self.revisions or self.custom


@dataclass
class Result:
    path: str
    status: str = "unchanged"    # cleaned | unchanged | skipped | error | planned
    kind: str = ""
    parts: list = field(default_factory=list)
    removed: list = field(default_factory=list)
    messages: list = field(default_factory=list)
    backup: str = ""
    old_size: int = 0
    new_size: int = 0
    saved: int = 0
    error: str = ""
    fs_cleaned: bool = False

    @property
    def changed(self) -> bool:
        return self.status in ("cleaned", "planned")


# ---------------------------------------------------------------------------
# Вспомогательные функции
# ---------------------------------------------------------------------------

def human_size(num: float) -> str:
    for unit in ("Б", "КБ", "МБ", "ГБ"):
        if abs(num) < 1024.0 or unit == "ГБ":
            return ("%.0f %s" % (num, unit)) if unit == "Б" else ("%.1f %s" % (num, unit))
        num /= 1024.0
    return "%.1f ГБ" % num


def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def sniff_kind(path: str) -> str:
    """Определяем тип файла по расширению и по содержимому."""
    ext = os.path.splitext(path)[1].lower()
    try:
        with open(path, "rb") as fh:
            head = fh.read(8)
    except OSError:
        return "unknown"

    if head.startswith(b"%PDF-"):
        return "pdf"
    if head.startswith(b"\xd0\xcf\x11\xe0"):      # OLE2: .doc/.xls/.ppt старого формата
        return "legacy"
    if head.startswith(b"PK\x03\x04") or head.startswith(b"PK\x05\x06"):
        if ext in OOXML_EXTS:
            return "ooxml"
        if _looks_like_ooxml(path):
            return "ooxml"
        return "zip"
    if ext in IMAGE_EXTS:
        return "image"
    if ext in LEGACY_EXTS:
        return "legacy"
    return "unknown"


def _looks_like_ooxml(path: str) -> bool:
    try:
        with zipfile.ZipFile(path) as zf:
            names = set(zf.namelist())
    except Exception:
        return False
    return ("docProps/core.xml" in names
            or "[Content_Types].xml" in names
            or "word/document.xml" in names
            or "xl/workbook.xml" in names
            or "ppt/presentation.xml" in names)


def clear_readonly(path: str) -> bool:
    """Снимаем атрибут «только чтение», если он стоит. True — снимали."""
    try:
        mode = os.stat(path).st_mode
    except OSError:
        return False
    if mode & stat.S_IWRITE:
        return False
    try:
        os.chmod(path, mode | stat.S_IWRITE)
        return True
    except OSError:
        return False


_SID_CACHE = []


def current_user_sid() -> str:
    """SID текущего пользователя (для сброса владельца файла)."""
    if _SID_CACHE:
        return _SID_CACHE[0]
    if os.name != "nt":
        return ""
    try:
        import subprocess
        out = subprocess.run(
            ["whoami", "/user", "/fo", "csv", "/nh"],
            capture_output=True, text=True, timeout=15, check=False)
        text = (out.stdout or "").strip().strip('"')
        parts = [p.strip('"') for p in text.split('","')]
        for part in parts:
            if part.upper().startswith("S-1-"):
                _SID_CACHE.append(part)
                return part
    except Exception:
        pass
    _SID_CACHE.append("")
    return ""



def unique_path(path: str) -> str:
    if not os.path.exists(path):
        return path
    stem, ext = os.path.splitext(path)
    i = 1
    while True:
        cand = "%s__%d%s" % (stem, i, ext)
        if not os.path.exists(cand):
            return cand
        i += 1


def make_backup(path: str, backup_root: str, rel: str = "") -> str:
    """Копия файла в backup_root; rel — относительный путь для сохранения структуры."""
    if rel:
        dest = os.path.join(backup_root, rel)
    else:
        dest = os.path.join(backup_root, os.path.basename(path))
    dest = unique_path(dest)
    os.makedirs(os.path.dirname(dest) or ".", exist_ok=True)
    shutil.copy2(path, dest)
    return dest


def open_in_file_manager(path: str) -> None:
    """Открыть папку/файл в системном файловом менеджере (кросс-платформенно)."""
    try:
        if os.name == "nt":
            os.startfile(path)  # noqa: S606
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            # Linux и прочие POSIX: xdg-open (в ALT Linux обычно установлен),
            # при его отсутствии пробуем другие распространённые открыватели.
            for opener in ("xdg-open", "gio", "gnome-open", "kde-open"):
                if shutil.which(opener):
                    subprocess.Popen([opener, path])
                    return
    except Exception:
        pass



# ---------------------------------------------------------------------------
# Работа с XML
# ---------------------------------------------------------------------------

def tostring(root: ET.Element, original: bytes = b"") -> bytes:
    """Сериализация с сохранением префиксов и уже существующих XML-сущностей."""
    import re

    if original:
        restore_prefixes(original)

    def keep_entities(match):
        return match.group(0)

    entity_re = re.compile(r"&#?\w+;")

    def fix(value: str) -> str:
        value = entity_re.sub(keep_entities, value)
        return (value.replace("&", "&amp;")
                     .replace("<", "&lt;")
                     .replace("\t", "&#9;")
                     .replace("\n", "&#10;")
                     .replace("\r", "&#13;"))

    for elem in root.iter():
        for key, val in list(elem.attrib.items()):
            elem.attrib[key] = fix(val)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def restore_prefixes(data: bytes) -> None:
    """Возвращаем те же префиксы пространств имён, что были в исходном файле.

    Без этого ElementTree переименовал бы w15, mc, wps и прочие в ns0, ns1, …
    """
    import re
    text = data[:60000].decode("utf-8", "ignore")
    pairs = re.findall(r'xmlns:([A-Za-z_][\w.\-]*)\s*=\s*"([^"]*)"', text)
    for prefix, uri in pairs:
        register_prefix(prefix, uri)


def declared_prefixes(data: bytes) -> dict:
    """Карта {префикс: URI} по объявлениям xmlns в исходном XML."""
    import re
    text = data[:20000].decode("utf-8", "ignore")
    pairs = re.findall(r'xmlns:([A-Za-z_][\w.\-]*)\s*=\s*"([^"]*)"', text)
    return {prefix: uri for prefix, uri in pairs}


def clean_ignorable(root: ET.Element, data: bytes) -> int:
    """Убираем из mc:Ignorable ссылки на префиксы, которых в файле больше нет.

    Такие «висячие» ссылки появляются, когда мы вырезаем элементы из чужих
    пространств имён (rsid, примечания). Word к ним терпим, но лучше не оставлять.
    """
    MC_IGNORABLE = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable"
    declared = declared_prefixes(data)
    if not declared:
        return 0

    # Какие URI реально остались в дереве (элементы и атрибуты)
    live_uris = set()
    for elem in root.iter():
        if not isinstance(elem.tag, str):
            continue
        if elem.tag.startswith("{"):
            live_uris.add(elem.tag[1:].split("}", 1)[0])
        for key in elem.attrib:
            if isinstance(key, str) and key.startswith("{"):
                live_uris.add(key[1:].split("}", 1)[0])

    fixed = 0
    for elem in root.iter():
        for key in list(elem.attrib):
            if key == MC_IGNORABLE or local_name(key) == "Ignorable":
                words = [p for p in elem.attrib[key].split() if p]
                keep = [p for p in words
                        if p not in declared or declared.get(p) in live_uris]
                if len(keep) != len(words):
                    fixed += len(words) - len(keep)
                    if keep:
                        elem.attrib[key] = " ".join(keep)
                    else:
                        del elem.attrib[key]
    return fixed


def strip_comments(elem: ET.Element) -> None:
    """Удаляем XML-комментарии (в них иногда остаётся автор)."""
    parents = [node for node in elem.iter()]
    for parent in parents:
        for child in list(parent):
            if not isinstance(child.tag, str):
                parent.remove(child)



def content_root(data: bytes, path: str):
    """Возвращает (корень, ET) или None, если это не XML."""
    try:
        return ET.fromstring(data)
    except ET.ParseError as exc:
        raise ValueError("не удалось разобрать XML в %s: %s" % (path, exc))


def count_comments(elem: ET.Element) -> int:
    total = 0
    for node in elem.iter():
        for child in node:
            if not isinstance(child.tag, str):
                total += 1
    return total


def finish_xml(root: ET.Element, data: bytes, hits: int) -> int:
    """Общая доводка после правки: XML-комментарии и висячие ссылки mc:Ignorable."""
    comments = count_comments(root)
    if comments:
        strip_comments(root)
        hits += comments
    hits += clean_ignorable(root, data)
    return hits


def strip_author_attrs(root: ET.Element, opts: Options,
                       with_revisions: bool = True) -> int:
    """Убираем имена авторов: атрибуты author/initials/userId и правки w:ins/w:del.

    Возвращает число удалённых атрибутов. Атрибуты правок снимаются только
    вместе с группой «следы правок», иначе имена авторов остались бы в файле.
    """
    hits = 0
    for elem in root.iter():
        if not isinstance(elem.tag, str):
            continue
        for attr in list(elem.attrib):
            name = local_name(attr)
            if name in RSID_LOCAL_NAMES or name == "Ignorable":
                continue
            remove = False
            if name in AUTHOR_ATTR_NAMES:
                remove = opts.author
            elif with_revisions and local_name(elem.tag) in REDLINE_TAGS:
                remove = opts.revisions
            if remove:
                del elem.attrib[attr]
                hits += 1
    return hits


# ---------------------------------------------------------------------------
# Очистка OOXML (docx / xlsx / pptx и их варианты)
# ---------------------------------------------------------------------------

def clean_ooxml(path: str, opts: Options, result: Result) -> None:
    removed = []
    parts = []
    with zipfile.ZipFile(path) as zin:
        entries = zin.infolist()
        payload = {}
        for info in entries:
            payload[info.filename] = zin.read(info.filename)

        new_payload = {}
        for info in entries:
            name = info.filename
            data = payload[name]
            lname = name.replace("\\", "/")
            base = os.path.basename(lname)

            # --- docProps/core.xml ------------------------------------------
            if base == "core.xml" and "docProps" in lname and (opts.author or opts.docprops):
                root = content_root(data, name)
                if root is not None and root.tag.startswith("{%s}" % NS_CP):
                    hits = []
                    for child in list(root):
                        ln = local_name(child.tag)
                        if opts.keep_timestamps and ln in ("created", "modified",
                                                           "lastPrinted"):
                            continue
                        need = CORE_TAGS.get(ln)
                        if need is None:
                            continue
                        if (need and opts.author) or (not need and opts.docprops):
                            root.remove(child)
                            hits.append(ln)
                            removed.append("core.xml: <%s>" % ln)
                    if finish_xml(root, data, len(hits)):
                        new_payload[name] = tostring(root, data)
                        parts.append("docProps/core.xml")
                        continue

            # --- docProps/app.xml -------------------------------------------
            elif base == "app.xml" and "docProps" in lname and (opts.author or opts.docprops):
                root = content_root(data, name)
                if root is not None and root.tag.startswith("{%s}" % NS_EP):
                    hits = []
                    for child in list(root):
                        ln = local_name(child.tag)
                        need = APP_TAGS.get(ln)
                        if need is None:
                            continue
                        if (need and opts.author) or (not need and opts.docprops):
                            root.remove(child)
                            hits.append(ln)
                            removed.append("app.xml: <%s>" % ln)
                    if finish_xml(root, data, len(hits)):
                        new_payload[name] = tostring(root, data)
                        parts.append("docProps/app.xml")
                        continue

            # --- docProps/custom.xml ----------------------------------------
            elif base == "custom.xml" and "docProps" in lname and opts.custom:
                root = content_root(data, name)
                if root is not None and root.tag.startswith("{%s}" % NS_CUSTOM):
                    hits = list(root)
                    for child in hits:
                        removed.append("custom.xml: %s" % (child.get("name") or "свойство"))
                        root.remove(child)
                    if hits:
                        new_payload[name] = tostring(root, data)
                        parts.append("docProps/custom.xml")
                        continue

            # --- примечания, «люди», сноски: имена авторов -------------------
            elif opts.author and (base in PARTS_COMMENTS or base in PARTS_NOTES):
                root = content_root(data, name)
                if root is not None:
                    hits = strip_author_attrs(root, opts, with_revisions=opts.revisions)
                    if base == "people.xml":
                        for elem in list(root):
                            root.remove(elem)
                            hits += 1
                    hits = finish_xml(root, data, hits)
                    if hits:
                        removed.append("%s: имена авторов (%d)" % (lname, hits))
                        new_payload[name] = tostring(root, data)
                        parts.append(lname)
                        continue

            # --- содержимое (document, колонтитулы): правки и rsid -----------
            elif (opts.author or opts.revisions) and (
                    base in PARTS_CONTENT or base.startswith(("header", "footer"))):
                root = content_root(data, name)
                if root is not None:
                    hits = strip_author_attrs(root, opts, with_revisions=True)
                    if opts.revisions:
                        for elem in root.iter():
                            for attr in list(elem.attrib):
                                if local_name(attr) in RSID_LOCAL_NAMES:
                                    del elem.attrib[attr]
                                    hits += 1
                    hits = finish_xml(root, data, hits)
                    if hits:
                        removed.append("%s: правки и идентификаторы редакций (%d)"
                                       % (lname, hits))
                        new_payload[name] = tostring(root, data)
                        parts.append(lname)
                        continue

            # --- settings.xml: rsid, защита документа -----------------------
            elif opts.revisions and base == "settings.xml":
                root = content_root(data, name)
                if root is not None:
                    hits = 0
                    for child in list(root):
                        ln = local_name(child.tag)
                        if ln.startswith("rsid"):
                            root.remove(child)
                            hits += 1
                            removed.append("settings.xml: <%s>" % ln)
                        elif ln in ("documentProtection", "writeProtection"):
                            root.remove(child)
                            hits += 1
                            removed.append("settings.xml: <%s>" % ln)
                    for elem in root.iter():
                        for attr in list(elem.attrib):
                            if local_name(attr) in RSID_LOCAL_NAMES:
                                del elem.attrib[attr]
                                hits += 1
                    hits = finish_xml(root, data, hits)
                    if hits:
                        new_payload[name] = tostring(root, data)
                        parts.append("word/settings.xml")
                        continue

            # --- xl/workbook.xml: кто последним сохранил книгу --------------
            elif opts.author and base == "workbook.xml" and lname.startswith("xl/"):
                root = content_root(data, name)
                if root is not None and "userId" in root.attrib:
                    root.attrib.pop("userId", None)
                    new_payload[name] = tostring(root, data)
                    removed.append("xl/workbook.xml: атрибут userId")
                    parts.append("xl/workbook.xml")
                    continue

            new_payload[name] = data

        # .docx/.xlsx тоже содержат "settings": проверяем остальные XML не нужно
        old_size = sum(len(v) for v in payload.values())
        new_size = sum(len(v) for v in new_payload.values())

        if not parts:
            result.status = "unchanged"
            result.messages.append("метаданных об авторе не найдено")
            return

        result.parts = sorted(set(parts))
        result.removed = removed
        result.old_size = old_size
        result.new_size = new_size

        if opts.dry_run:
            result.status = "planned"
            return

        tmp_fd, tmp_path = _temp_beside(path)
        try:
            with os.fdopen(tmp_fd, "wb") as out:
                with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED, allowZip64=True) as zout:
                    for info in entries:
                        data = new_payload[info.filename]
                        try:
                            zout.writestr(info, data)
                        except (ValueError, zipfile.BadZipFile):
                            ninfo = zipfile.ZipInfo(info.filename, date_time=(1980, 1, 1, 0, 0, 0))
                            ninfo.compress_type = info.compress_type
                            ninfo.external_attr = info.external_attr
                            zout.writestr(ninfo, data)
            _replace_original(tmp_path, path, result)
        except BaseException:
            _cleanup_tmp(tmp_path)
            raise


def _temp_beside(path: str):
    directory = os.path.dirname(os.path.abspath(path))
    os.makedirs(directory, exist_ok=True)
    import tempfile
    fd, tmp_path = tempfile.mkstemp(prefix=TMP_PREFIX, suffix=".tmp", dir=directory)
    return fd, tmp_path


def _replace_original(tmp_path: str, target: str, result: Result) -> None:
    """Ставим очищенную версию на место исходного файла.

    Сначала пробуем атомарную замену. Если система её не разрешает
    (файл занят антивирусом, индексатором, синхронизацией, или выданы
    особые права), переписываем содержимое прямо в исходный файл —
    результат тот же, просто без атомарности.
    """
    with open(tmp_path, "rb") as fh:
        payload = fh.read()
    clear_readonly(target)
    try:
        os.replace(tmp_path, target)
    except OSError:
        try:
            with open(target, "wb") as fh:
                fh.write(payload)
        except OSError as exc:
            _cleanup_tmp(tmp_path)
            raise OSError(
                "не удалось перезаписать файл (%s). Закройте его в Office "
                "и повторите" % exc) from exc
        _cleanup_tmp(tmp_path)
    result.status = "cleaned"
    result.new_size = os.path.getsize(target)
    result.saved = max(0, result.old_size - result.new_size)


def _cleanup_tmp(tmp_path: str) -> None:
    try:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)
    except OSError:
        pass


# ---------------------------------------------------------------------------
# PDF
# ---------------------------------------------------------------------------

def clean_pdf(path: str, opts: Options, result: Result) -> None:
    try:
        from pypdf import PdfReader, PdfWriter
    except ImportError:
        try:
            from PyPDF2 import PdfReader, PdfWriter  # type: ignore
        except ImportError:
            result.status = "skipped"
            result.messages.append("нужен модуль pypdf — выполните: pip install pypdf")
            return

    reader = PdfReader(path)
    writer = PdfWriter(clone_from=path)

    hits = []
    try:
        md = reader.metadata or {}
        for key in list(md.keys()):
            hits.append(str(key))
    except Exception:
        pass

    writer.add_metadata({})
    try:
        writer.metadata = None  # type: ignore[assignment]
    except Exception:
        pass
    for page in writer.pages:
        try:
            page.xmp_metadata = None  # type: ignore[assignment]
        except Exception:
            pass
    try:
        writer.xmp_metadata = None  # type: ignore[assignment]
    except Exception:
        pass

    if not hits:
        result.status = "unchanged"
        result.messages.append("метаданных в PDF не найдено")
        return

    result.parts = ["Info + XMP"]
    result.removed = ["PDF: %s" % ", ".join(sorted(hits))]
    result.old_size = os.path.getsize(path)

    if opts.dry_run:
        result.status = "planned"
        return

    _, tmp_path = _temp_beside(path)
    with open(tmp_path, "wb") as out:
        writer.write(out)
    _replace_original(tmp_path, path, result)


# ---------------------------------------------------------------------------
# Изображения (EXIF / XMP / IPTC)
# ---------------------------------------------------------------------------

def clean_image(path: str, opts: Options, result: Result) -> None:
    try:
        from PIL import Image
    except ImportError:
        result.status = "skipped"
        result.messages.append("нужен модуль Pillow — выполните: pip install Pillow")
        return

    with Image.open(path) as img:
        hits = []
        if img.info.get("exif"):
            hits.append("EXIF")
        if img.info.get("icc_profile"):
            hits.append("ICC-профиль")
        for key in ("Artist", "Copyright", "Software", "ImageDescription",
                    "XPTitle", "XPComment", "XPKeywords", "XPSubject", "XML:com.adobe.xmp"):
            if img.info.get(key) is not None:
                hits.append(key)
        for key in list(getattr(img, "text", {}) or {}):
            hits.append("PNG:%s" % key)
        if getattr(img, "tag_v2", None):
            tags = getattr(img, "tag_v2")
            for key in ("Artist", "Copyright", "Software", "HostComputer",
                        "ImageDescription", "Make", "Model"):
                if tags.get(key):
                    hits.append("TIFF:%s" % key)

        if not hits:
            result.status = "unchanged"
            result.messages.append("метаданных об авторе не найдено")
            return

        result.parts = ["метаданные изображения"]
        result.removed = hits
        result.old_size = os.path.getsize(path)

        if opts.dry_run:
            result.status = "planned"
            return

        fmt = img.format
        data = list(img.getdata())
        mode = img.mode
        size = img.size
        clean = Image.new(mode, size)
        clean.putdata(data)
        params = {}
        if fmt == "JPEG":
            params["quality"] = 95
            params["subsampling"] = 0
            params["optimize"] = True
            if img.info.get("progressive"):
                params["progressive"] = True
        elif fmt == "PNG":
            params["optimize"] = True
        elif fmt == "WEBP":
            params["quality"] = 95

        _, tmp_path = _temp_beside(path)
        with open(tmp_path, "wb") as out:
            clean.save(out, format=fmt, **params)
    _replace_original(tmp_path, path, result)


# ---------------------------------------------------------------------------
# NTFS-атрибуты (Windows, --extended)
# ---------------------------------------------------------------------------

def clean_filesystem_attrs(path: str, opts: Options, result: Result) -> None:
    """NTFS-обвязка: альтернативные потоки и владелец файла («Автор» в свойствах)."""
    if os.name != "nt":
        return
    notes = []
    for stream in ("Zone.Identifier", "SmartScreen",
                   "{4c8cc155-6c1e-11d1-8e41-00c04fb9386d}"):
        try:
            with open("%s:%s" % (path, stream), "rb"):
                pass
        except OSError:
            continue
        try:
            os.remove("%s:%s" % (path, stream))
            notes.append("удалён поток %s" % stream)
        except OSError:
            pass

    sid = current_user_sid()
    if sid:
        try:
            import subprocess
            out = subprocess.run(["icacls", path, "/setowner", "*%s" % sid],
                                 capture_output=True, text=True, timeout=30,
                                 check=False)
            if out.returncode == 0:
                notes.append("владелец файла («Автор») сброшен")
            elif os.environ.get("OMC_DEBUG"):
                notes.append("не удалось сменить владельца: %s"
                             % (out.stderr or out.stdout or "").strip()[:120])
        except Exception:
            pass

    if notes:
        result.removed.extend("NTFS: " + n for n in notes)
        result.parts.append("атрибуты NTFS")



# ---------------------------------------------------------------------------
# Обработка одного файла
# ---------------------------------------------------------------------------

def process_file(path: str, opts: Options, backup_root: str = "",
                 backup_base: str = "") -> Result:
    result = Result(path=os.path.abspath(path))
    try:
        if not os.path.isfile(path):
            result.status = "skipped"
            result.messages.append("не файл или не найден")
            return result

        kind = sniff_kind(path)
        result.kind = kind

        if kind == "legacy":
            result.status = "skipped"
            result.messages.append("старый двоичный формат (.doc/.xls/.ppt) — "
                                   "сохраните файл как .docx/.xlsx/.pptx и повторите")
            return result
        if kind in ("unknown", "zip"):
            result.status = "skipped"
            result.messages.append("формат не поддерживается")
            return result

        # чистка по существу
        if kind == "ooxml":
            if not opts.any_content() and not opts.extended:
                result.status = "skipped"
                result.messages.append("все группы свойств отключены")
                return result
            clean_ooxml(path, opts, result)
        elif kind == "pdf":
            clean_pdf(path, opts, result)
        elif kind == "image":
            clean_image(path, opts, result)

        # NTFS-обвязка (альтернативные потоки, владелец) — по запросу
        if opts.extended and result.status != "error":
            parts_before = len(result.parts)
            clean_filesystem_attrs(path, opts, result)
            if len(result.parts) > parts_before:
                result.fs_cleaned = True
                if result.status in ("unchanged", "skipped"):
                    result.status = "cleaned"

        # резервная копия — только если файл реально изменился
        if result.status == "cleaned" and opts.backup:
            if backup_root:
                rel = ""
                if backup_base and result.path.lower().startswith(backup_base.lower()):
                    rel = os.path.relpath(result.path, backup_base)
                result.backup = make_backup(result.path, backup_root, rel)
            else:
                root = os.path.join(os.path.dirname(result.path), BACKUP_DIR_NAME)
                result.backup = make_backup(result.path, root)
    except Exception as exc:  # noqa: BLE001 — сообщаем и идём дальше
        result.status = "error"
        result.error = "%s: %s" % (type(exc).__name__, exc)
        result.messages.append(result.error)
    return result


# ---------------------------------------------------------------------------
# Сбор файлов и пакетная обработка
# ---------------------------------------------------------------------------

def iter_targets(paths, recursive: bool, exts=None):
    """Разворачиваем список путей (файлы и папки) в список файлов.

    Явно указанный файл попадает в список всегда — даже с «неподходящим»
    расширением, чтобы программа объяснила, почему он не обрабатывается.
    При обходе папок фильтр по расширениям действует.
    """
    exts = {e.lower() for e in exts} if exts else None
    seen = set()
    out = []

    def add(candidate: str, explicit: bool = False):
        low = candidate.lower()
        if low.endswith(".tmp") or os.path.basename(candidate).startswith(TMP_PREFIX):
            return
        if os.path.basename(os.path.dirname(candidate)) == BACKUP_DIR_NAME:
            return
        if not explicit and exts is not None:
            if os.path.splitext(candidate)[1].lower() not in exts:
                return
        real = os.path.abspath(candidate).lower()
        if real in seen:
            return
        seen.add(real)
        out.append(os.path.abspath(candidate))

    for p in paths:
        if os.path.isdir(p):
            if recursive:
                for root, dirs, files in os.walk(p):
                    dirs[:] = [d for d in dirs if d != BACKUP_DIR_NAME]
                    for f in sorted(files):
                        add(os.path.join(root, f))
            else:
                for f in sorted(os.listdir(p)):
                    full = os.path.join(p, f)
                    if os.path.isfile(full):
                        add(full)
        else:
            add(p, explicit=True)
    return out


def process_paths(paths, opts: Options, backup_root: str = "", on_file=None,
                  backup_base: str = ""):
    """Обрабатывает список путей. on_file(result) вызывается после каждого файла."""
    results = []
    if not isinstance(paths, (list, tuple)):
        paths = [paths]
    for path in iter_targets(paths, opts.recursive, SUPPORTED_EXTS):
        res = process_file(path, opts, backup_root, backup_base)
        results.append(res)
        if on_file:
            on_file(res)
    return results


def summarize(results) -> dict:
    return {
        "total": len(results),
        "cleaned": sum(1 for r in results if r.status == "cleaned"),
        "planned": sum(1 for r in results if r.status == "planned"),
        "unchanged": sum(1 for r in results if r.status == "unchanged"),
        "skipped": sum(1 for r in results if r.status == "skipped"),
        "errors": sum(1 for r in results if r.status == "error"),
        "saved": sum(r.saved for r in results),
        "backups": sum(1 for r in results if r.backup),
    }


# ---------------------------------------------------------------------------
# Консольный режим
# ---------------------------------------------------------------------------

STATUS_LABEL = {
    "cleaned": "ОЧИЩЕН",
    "planned": "БУДЕТ ОЧИЩЕН",
    "unchanged": "без изменений",
    "skipped": "пропущен",
    "error": "ОШИБКА",
}


def print_result(res: Result, verbose: bool) -> None:
    label = STATUS_LABEL.get(res.status, res.status)
    line = "[%s] %s" % (label, res.path)
    print(line)
    if res.removed and (verbose or res.status == "planned"):
        for item in res.removed[:40]:
            print("    - %s" % item)
        if len(res.removed) > 40:
            print("    ... ещё %d" % (len(res.removed) - 40))
    for msg in res.messages:
        print("    %s" % msg)
    if res.backup:
        print("    копия: %s" % res.backup)


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(
        prog="office_meta_cleaner.py",
        description="Удаление из файлов сведений об авторе и о том, кем сохранён файл.",
        epilog="Без аргументов открывается веб-интерфейс в браузере.")
    parser.add_argument("paths", nargs="*", help="файлы и/или папки для обработки")
    parser.add_argument("-r", "--recursive", action="store_true",
                        help="обходить папки вместе со всеми подпапками")
    parser.add_argument("-n", "--dry-run", action="store_true",
                        help="только показать, что будет удалено, ничего не менять")
    parser.add_argument("--no-backup", action="store_true",
                        help="не создавать резервные копии")
    parser.add_argument("--backup-dir", default="",
                        help="куда класть резервные копии (по умолчанию папка _backup)")
    parser.add_argument("--extended", action="store_true",
                        help="дополнительно: NTFS-атрибуты, EXIF у картинок, PDF")
    parser.add_argument("--only-author", action="store_true",
                        help="удалять только автора и «кем сохранено», "
                             "остальные свойства не трогать")
    parser.add_argument("--keep-timestamps", action="store_true",
                        help="не удалять даты создания/изменения из свойств документа")
    parser.add_argument("--json", action="store_true", help="отчёт в формате JSON")
    parser.add_argument("-v", "--verbose", action="store_true",
                        help="показывать полный список удалённых полей")
    parser.add_argument("-q", "--quiet", action="store_true", help="только итог")
    parser.add_argument("--web", action="store_true",
                        help="открыть веб-интерфейс в браузере (по умолчанию)")
    parser.add_argument("--gui", action="store_true",
                        help="открыть графическое окно tkinter (если установлен)")
    parser.add_argument("--self-test", action="store_true",
                        help="проверить работу на временных файлах и выйти")
    parser.add_argument("--version", action="version", version="%(prog)s " + APP_VERSION)
    args = parser.parse_args(argv)

    if args.self_test:
        return run_self_test()

    if args.gui:
        code = run_gui(args)
        if code == 3:  # нет tkinter / не открылось окно — переходим в браузер
            print("Переключаюсь на веб-интерфейс…", file=sys.stderr)
            return run_web_gui()
        return code
    if args.web or not args.paths:
        return run_web_gui()

    opts = Options(
        author=True,
        docprops=not args.only_author,
        revisions=not args.only_author,
        custom=not args.only_author,
        extended=args.extended,
        backup=not args.no_backup,
        recursive=args.recursive,
        dry_run=args.dry_run,
        keep_timestamps=args.keep_timestamps,
    )

    targets = iter_targets(args.paths, opts.recursive, SUPPORTED_EXTS)
    if not targets:
        print("Не найдено файлов поддерживаемых форматов.", file=sys.stderr)
        return 2

    backup_root = args.backup_dir
    backup_base = ""
    if backup_root:
        dirs = [os.path.abspath(p) for p in args.paths if os.path.isdir(p)]
        backup_base = dirs[0] if dirs else os.path.dirname(targets[0])
        if not args.json:
            print("Резервные копии: %s" % os.path.abspath(backup_root))

    def on_file(res: Result):
        if args.quiet or args.json:
            return
        print_result(res, args.verbose)

    results = process_paths(args.paths, opts, backup_root, on_file=on_file,
                            backup_base=backup_base)

    stats = summarize(results)
    if args.json:
        print(json.dumps({"summary": stats,
                          "files": [r.__dict__ for r in results]},
                         ensure_ascii=False, indent=2))
    else:
        print("\nИтог: файлов %d | очищено %d | без изменений %d | пропущено %d | ошибок %d"
              % (stats["total"], stats["cleaned"] + stats["planned"],
                 stats["unchanged"], stats["skipped"], stats["errors"]))
        if stats["saved"]:
            print("Удалено данных: %s" % human_size(stats["saved"]))
        if stats["backups"]:
            print("Резервных копий: %d" % stats["backups"])
        if args.dry_run:
            print("Режим проверки: файлы не изменялись.")
    return 1 if stats["errors"] else 0


# ---------------------------------------------------------------------------
# Самопроверка
# ---------------------------------------------------------------------------

DOCX_CORE = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="{cp}" xmlns:dc="{dc}" xmlns:dcterms="{dcterms}"
 xmlns:dcmitype="{dcmitype}" xmlns:xsi="{xsi}">
<dc:title>Секретный отчёт</dc:title><dc:subject>Тема</dc:subject>
<dc:creator>Иван Петров</dc:creator><cp:keywords>ключ1, ключ2</cp:keywords>
<dc:description>Описание</dc:description><cp:lastModifiedBy>Мария Сидорова</cp:lastModifiedBy>
<cp:revision>7</cp:revision>
<dcterms:created xsi:type="dcterms:W3CDTF">2024-01-01T10:00:00Z</dcterms:created>
<dcterms:modified xsi:type="dcterms:W3CDTF">2024-02-02T11:00:00Z</dcterms:modified>
<cp:category>Категория</cp:category><cp:contentStatus>Черновик</cp:contentStatus>
</cp:coreProperties>"""

DOCX_APP = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="{ep}" xmlns:vt="{vt}">
<Application>Microsoft Office Word</Application><AppVersion>16.0000</AppVersion>
<Company>ООО Ромашка</Company><Manager>Пётр Начальников</Manager>
<LastModifiedBy>Мария Сидорова</LastModifiedBy><Template>Normal.dotm</Template>
<Pages>1</Pages><Words>10</Words></Properties>"""

DOCX_CUSTOM = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="{custom}" xmlns:vt="{vt}">
<property fmtid="{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}" pid="2" name="Автор отчёта">
<vt:lpwstr>Иван Петров</vt:lpwstr></property></Properties>"""

DOCX_DOCUMENT = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{w}"><w:body>
<w:p w:rsidR="00A12B34" w:rsidRDefault="00A12B34"><w:r><w:t>Текст</w:t></w:r></w:p>
<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>"""

DOCX_SETTINGS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="{w}"><w:zoom w:percent="100"/>
<w:rsids><w:rsidRoot w:val="00A12B34"/><w:rsid w:val="00A12B34"/></w:rsids>
<w:documentProtection w:edit="readOnly" w:enforcement="0"/>
<w:defaultTabStop w:val="708"/></w:settings>"""

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="{ct}">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>
</Types>"""

RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/>
</Relationships>"""

DOC_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
<Relationship Id="rIdC1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>
<Relationship Id="rIdC3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/people" Target="people.xml"/>
</Relationships>"""

DOCX_COMMENTS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="{w}"><w:comment w:id="1" w:author="Иван Петров"
 w:date="2024-03-01T10:00:00Z" w:initials="ИП"><w:p><w:r>
<w:t>Проверить цифры в таблице</w:t></w:r></w:p></w:comment></w:comments>"""

DOCX_PEOPLE = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w15:people xmlns:w15="{w15}"><w15:person w15:author="Иван Петров">
<w15:presenceInfo w15:providerId="None" w15:userId="Иван Петров"/>
</w15:person></w15:people>"""

DOCX_DOCUMENT_TRACKED = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{w}" xmlns:mc="{mc}" xmlns:w14="{w14}"
 mc:Ignorable="w14"><w:body>
<w:p w:rsidR="00A12B34" w:rsidRDefault="00A12B34"><w:r><w:t>Основной текст</w:t></w:r>
<w:ins w:id="10" w:author="Мария Сидорова" w:date="2024-03-02T12:00:00Z">
<w:r><w:t>вставлено Марией</w:t></w:r></w:ins>
<w:del w:id="11" w:author="Мария Сидорова" w:date="2024-03-02T12:05:00Z">
<w:r><w:delText>удалено Марией</w:delText></w:r></w:del></w:p>
<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>"""


def build_sample_docx(path: str, tracked: bool = False) -> None:
    """Синтетический .docx со всеми местами, где Word хранит автора.

    tracked=True добавляет примечание, people.xml и правки w:ins/w:del —
    то есть ровно то, что бывает в настоящих файлах из Word.
    """
    fmt = dict(cp=NS_CP, dc=NS_DC, dcterms=NS_DCTERMS, dcmitype=NS_DCMITYPE, xsi=NS_XSI,
               ep=NS_EP, vt=NS_VT, custom=NS_CUSTOM, w=NS_W, ct=NS_CT,
               w15="http://schemas.microsoft.com/office/word/2012/wordml",
               mc="http://schemas.openxmlformats.org/markup-compatibility/2006",
               w14="http://schemas.microsoft.com/office/word/2010/wordml")
    content_types = CONTENT_TYPES
    if tracked:
        content_types = content_types.replace(
            "</Types>",
            '<Override PartName="/word/comments.xml" ContentType="application/'
            'vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>'
            '<Override PartName="/word/people.xml" ContentType="application/'
            'vnd.ms-word.people+xml"/></Types>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types.format(**fmt))
        zf.writestr("_rels/.rels", RELS)
        document = DOCX_DOCUMENT_TRACKED if tracked else DOCX_DOCUMENT
        zf.writestr("word/document.xml", document.format(**fmt))
        zf.writestr("word/settings.xml", DOCX_SETTINGS.format(**fmt))
        zf.writestr("word/_rels/document.xml.rels", DOC_RELS)
        zf.writestr("docProps/core.xml", DOCX_CORE.format(**fmt))
        zf.writestr("docProps/app.xml", DOCX_APP.format(**fmt))
        zf.writestr("docProps/custom.xml", DOCX_CUSTOM.format(**fmt))
        if tracked:
            zf.writestr("word/comments.xml", DOCX_COMMENTS.format(**fmt))
            zf.writestr("word/people.xml", DOCX_PEOPLE.format(**fmt))


def _sample_still_has_author(path: str):
    with zipfile.ZipFile(path) as zf:
        blob = b"".join(zf.read(n) for n in zf.namelist()).decode("utf-8", "ignore")
    leaks = [s for s in ("Иван Петров", "Мария Сидорова", "ООО Ромашка", "Пётр Начальников")
             if s in blob]
    return leaks


def run_self_test() -> int:
    import tempfile
    ok = True
    with tempfile.TemporaryDirectory(prefix="omc_selftest_") as tmp:
        # 1. Автор действительно удаляется
        src = os.path.join(tmp, "тест.docx")
        build_sample_docx(src)
        leaks_before = _sample_still_has_author(src)
        opts = Options(dry_run=True)
        res = process_file(src, opts)
        assert res.status == "planned", res.status
        assert res.removed, "не найдено что удалять"

        opts = Options(dry_run=False)
        res = process_file(src, opts)
        assert res.status == "cleaned", res.status
        assert res.backup and os.path.exists(res.backup), "нет резервной копии"
        leaks_after = _sample_still_has_author(src)
        # ФИО удалены; Microsoft Office Word/16.0000 остаются (это не персональные данные)
        bad = [x for x in leaks_after if x in ("Иван Петров", "Мария Сидорова",
                                               "ООО Ромашка", "Пётр Начальников")]
        print("До очистки найдено ФИО: %d, после: %d" % (len(leaks_before), len(bad)))
        if bad:
            print("ОШИБКА: остались %s" % bad)
            ok = False

        # структура архива не повреждена
        with zipfile.ZipFile(src) as zf:
            bad_zip = zf.testzip()
            names = set(zf.namelist())
        if bad_zip:
            print("ОШИБКА: повреждён ZIP (%s)" % bad_zip)
            ok = False
        for must in ("[Content_Types].xml", "_rels/.rels", "word/document.xml",
                     "docProps/core.xml"):
            if must not in names:
                print("ОШИБКА: потеряна часть %s" % must)
                ok = False

        # 2. Повторный прогон ничего не находит
        res2 = process_file(src, Options())
        if res2.status not in ("unchanged",):
            print("ОШИБКА: повторная очистка должна давать 'без изменений', получено %s"
                  % res2.status)
            ok = False

        # 2б. Пространства имён сохранены (никаких ns0/ns1)
        with zipfile.ZipFile(src) as zf:
            for part in ("docProps/core.xml", "docProps/app.xml", "docProps/custom.xml"):
                blob = zf.read(part).decode("utf-8")
                if "ns0:" in blob or "ns1:" in blob or "ns2:" in blob:
                    print("ОШИБКА: в %s потеряны префиксы пространств имён" % part)
                    ok = False
            core_xml = zf.read("docProps/core.xml").decode("utf-8")
            app_xml = zf.read("docProps/app.xml").decode("utf-8")
        if "cp:coreProperties" not in core_xml:
            print("ОШИБКА: корень core.xml не в пространстве core-properties")
            ok = False
        for must_keep in ("<ep:Pages>", "<ep:Words>"):
            if must_keep not in app_xml:
                print("ОШИБКА: в app.xml потерян служебный элемент %s" % must_keep)
                ok = False

        # 3. Режим «только автор» сохраняет остальные свойства
        src3 = os.path.join(tmp, "только_автор.docx")
        build_sample_docx(src3)
        process_file(src3, Options(author=True, docprops=False, revisions=False,
                                   custom=False, backup=False))
        with zipfile.ZipFile(src3) as zf:
            core = zf.read("docProps/core.xml").decode("utf-8")
        if "Секретный отчёт" not in core:
            print("ОШИБКА: --only-author удалил название документа")
            ok = False
        if "Иван Петров" in core or "Мария Сидорова" in core:
            print("ОШИБКА: --only-author не удалил автора")
            ok = False

        # 4. Обработка папки
        folder = os.path.join(tmp, "папка")
        os.makedirs(os.path.join(folder, "вложенная"), exist_ok=True)
        build_sample_docx(os.path.join(folder, "a.docx"))
        build_sample_docx(os.path.join(folder, "вложенная", "b.docx"))
        build_sample_docx(os.path.join(folder, "вложенная", "c.docx"))
        results = process_paths([folder], Options(recursive=True))
        cleaned = sum(1 for r in results if r.status == "cleaned")
        print("Папка: обработано %d, очищено %d" % (len(results), cleaned))
        if cleaned != 3:
            print("ОШИБКА: ожидалось 3 очищенных файла")
            ok = False

        # 5. Читаемость XML после чистки
        for root, _dirs, files in os.walk(folder):
            for f in files:
                if not f.endswith(".docx"):
                    continue
                with zipfile.ZipFile(os.path.join(root, f)) as zf:
                    for name in zf.namelist():
                        if name.endswith(".xml") or name.endswith(".rels"):
                            data = zf.read(name)
                            try:
                                ET.fromstring(data)
                            except ET.ParseError as exc:
                                print("ОШИБКА: битый XML %s в %s: %s" % (name, f, exc))
                                ok = False
                            if b"ns0:" in data or b"ns1:" in data:
                                print("ОШИБКА: префиксы ns0/ns1 в %s файла %s" % (name, f))
                                ok = False

        # 6. Настоящий docx с примечанием, правками и people.xml
        trk = os.path.join(tmp, "правки.docx")
        build_sample_docx(trk, tracked=True)
        r = process_file(trk, Options(backup=False))
        print("Word с правками: %s, затронуто частей: %d" % (r.status, len(r.parts)))
        if r.status != "cleaned":
            print("ОШИБКА: docx с правками не очищен (%s)" % r.error)
            ok = False
        with zipfile.ZipFile(trk) as zf:
            parts = {n: zf.read(n) for n in zf.namelist()}
        blob = b"".join(parts.values()).decode("utf-8", "ignore")
        for who in ("Иван Петров", "Мария Сидорова"):
            if who in blob:
                print("ОШИБКА: в docx осталось имя %s" % who)
                ok = False
        # содержимое документа и текст примечания не должны пострадать
        for keep in ("Основной текст", "вставлено Марией", "удалено Марией",
                     "Проверить цифры в таблице"):
            if keep not in blob:
                print("ОШИБКА: потерян текст документа: %s" % keep)
                ok = False
        if "w:rsidR=" in blob or "w:author" in blob:
            print("ОШИБКА: в docx остались w:rsid* или w:author")
            ok = False
        if "<w15:" not in parts.get("word/people.xml", b"").decode("utf-8", "ignore"):
            print("ОШИБКА: в people.xml потерян префикс w15")
            ok = False
        if "ns0:" in blob or "ns1:" in blob or "ns2:" in blob:
            print("ОШИБКА: в docx появились обезличенные префиксы ns0/ns1")
            ok = False
        if b"comments" not in parts.get("[Content_Types].xml", b""):
            print("ОШИБКА: из [Content_Types].xml пропали части примечаний")
            ok = False

        # 6б. Режим «только автор»: название документа и содержимое не трогаем
        trk2 = os.path.join(tmp, "правки_только_автор.docx")
        build_sample_docx(trk2, tracked=True)
        process_file(trk2, Options(docprops=False, revisions=False,
                                   custom=True, backup=False))
        with zipfile.ZipFile(trk2) as zf:
            blob2 = b"".join(zf.read(n) for n in zf.namelist()).decode("utf-8", "ignore")
            core2 = zf.read("docProps/core.xml").decode("utf-8")
        if "Иван Петров" in blob2:
            print("ОШИБКА: --only-author не убрал автора из docx")
            ok = False
        if "Секретный отчёт" not in core2:
            print("ОШИБКА: --only-author удалил название документа")
            ok = False
        if "вставлено Марией" not in blob2 or "Основной текст" not in blob2:
            print("ОШИБКА: --only-author повредил содержимое документа")
            ok = False

        # 7. Реальные файлы Excel и PowerPoint, если есть библиотеки
        try:
            import openpyxl
            book = openpyxl.Workbook()
            book.active["A1"] = "данные"
            book.properties.creator = "Иван Петров"
            book.properties.lastModifiedBy = "Мария Сидорова"
            book.properties.title = "Секретная книга"
            xls = os.path.join(tmp, "книга.xlsx")
            book.save(xls)
            r = process_file(xls, Options(backup=False))
            print("Excel: %s, удалено полей: %d" % (r.status, len(r.removed)))
            if r.status != "cleaned":
                print("ОШИБКА: xlsx не очищен (%s)" % r.error)
                ok = False
            book2 = openpyxl.load_workbook(xls)
            # openpyxl при чтении файла без автора подставляет имя библиотеки,
            # поэтому проверяем, что исходные ФИО не вернулись
            leaks = [v for v in (book2.properties.creator, book2.properties.lastModifiedBy)
                     if v in ("Иван Петров", "Мария Сидорова")]
            if leaks:
                print("ОШИБКА: в xlsx остались свойства: %s" % leaks)
                ok = False
            with zipfile.ZipFile(xls) as zf:
                if b"userId" in zf.read("xl/workbook.xml"):
                    print("ОШИБКА: в xl/workbook.xml остался userId")
                    ok = False
                core = zf.read("docProps/core.xml").decode("utf-8")
            if "Секретная книга" in core:
                print("ОШИБКА: в core.xml осталось название книги")
                ok = False
        except ImportError:
            print("openpyxl не установлен — проверка xlsx пропущена")

        try:
            from pptx import Presentation
            pres = Presentation()
            pres.slides.add_slide(pres.slide_layouts[0])
            pres.core_properties.author = "Иван Петров"
            pres.core_properties.last_modified_by = "Мария Сидорова"
            pres.core_properties.title = "Секретная презентация"
            ppt = os.path.join(tmp, "доклад.pptx")
            pres.save(ppt)
            r = process_file(ppt, Options(backup=False))
            print("PowerPoint: %s, удалено полей: %d" % (r.status, len(r.removed)))
            if r.status != "cleaned":
                print("ОШИБКА: pptx не очищен (%s)" % r.error)
                ok = False
            pres2 = Presentation(ppt)
            leaks = [v for v in (pres2.core_properties.author,
                                 pres2.core_properties.last_modified_by)
                     if v]
            if leaks:
                print("ОШИБКА: в pptx остались свойства: %s" % leaks)
                ok = False
        except ImportError:
            print("python-pptx не установлен — проверка pptx пропущена")

    print("\nСамопроверка: %s" % ("УСПЕХ" if ok else "ЕСТЬ ОШИБКИ"))
    return 0 if ok else 1


# ---------------------------------------------------------------------------
# Веб-интерфейс (браузер как GUI — работает и на Windows, и на Linux без
# каких-либо внешних библиотек: только стандартная библиотека Python + браузер)
# ---------------------------------------------------------------------------

WEB_HTML = r"""<!doctype html>
<html lang="ru">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Очистка метаданных Office</title>
<style>
:root{--accent:#388bfd;--bg:#0d1117;--card:rgba(22,27,34,.92);--line:#30363d;--text:#e6edf3;--muted:#8b949e;--ok:#3fb950;--err:#f85149}
*{box-sizing:border-box}
body{margin:0;font-family:'Segoe UI',system-ui,-apple-system,Roboto,Arial,sans-serif;background:radial-gradient(1200px 600px at 20% 10%,#1b2a4a 0%,#0d1117 55%);color:var(--text);line-height:1.45;min-height:100vh}
header{background:linear-gradient(135deg,#0d1117,#161b22);border-bottom:1px solid var(--line);color:#fff;padding:18px 22px}
header h1{margin:0 0 4px;font-size:20px;color:#79c0ff}
header p{margin:0;font-size:13px;color:var(--muted)}
main{max-width:960px;margin:18px auto;padding:0 14px 60px}
.card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:16px 18px;margin-bottom:14px;box-shadow:0 10px 30px rgba(0,0,0,.45);backdrop-filter:blur(8px)}
.card h2{margin:0 0 10px;font-size:15px;color:#79c0ff}
label.chk{display:flex;align-items:center;gap:8px;font-size:13.5px;padding:3px 0;cursor:pointer;color:var(--text)}
.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(300px,1fr));gap:2px 14px}
.row{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-top:8px}
input[type=text]{flex:1;min-width:240px;padding:9px 10px;border:1px solid var(--line);border-radius:7px;font-size:13.5px;background:#0d1117;color:var(--text)}
input[type=text]:focus{outline:none;border-color:var(--accent)}
input[type=checkbox]{accent-color:#1f6feb;width:15px;height:15px}
button{border:1px solid var(--line);background:#21262d;color:#c9d1d9;border-radius:7px;padding:8px 13px;font-size:13.5px;cursor:pointer;transition:.15s}
button:hover{background:#30363d}
button.primary{background:linear-gradient(135deg,#1f6feb,#388bfd);border:none;color:#fff;font-weight:600}
button.primary:hover{background:linear-gradient(135deg,#388bfd,#58a6ff)}
button:disabled{opacity:.5;cursor:not-allowed}
#dropzone{border:2px dashed var(--line);border-radius:10px;padding:22px;text-align:center;color:var(--muted);font-size:14px;transition:.15s}
#dropzone.over{border-color:var(--accent);background:rgba(31,111,235,.12)}
#file-list{margin-top:10px;font-size:13px}
.file-row{padding:3px 0;border-bottom:1px dotted var(--line)}
.status{font-size:13px;margin-bottom:4px}
.status .dot{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:6px;vertical-align:middle}
.dot.ok{background:var(--ok)}.dot.no{background:var(--err)}
.hint{color:var(--muted);font-size:12.5px;margin:8px 0 0}
pre#log{background:#010409;border:1px solid var(--line);color:#7ee787;font-family:Consolas,monospace;border-radius:8px;padding:12px;font-size:12.5px;max-height:320px;overflow:auto;white-space:pre-wrap;word-break:break-word}
.footer{display:flex;justify-content:flex-end;margin-top:10px}
a{color:#58a6ff}
</style>
</head>
<body>
<header>
<h1>Очистка метаданных Office</h1>
<p>Удаляет автора и «кем сохранено» из Word / Excel / PowerPoint. Работает локально (127.0.0.1), файлы никуда не отправляются.</p>
</header>
<main>
  <div class="card">
    <h2>Что удалять</h2>
    <div class="grid">
      <label class="chk"><input type="checkbox" id="opt-author" checked> Автор и «Кем сохранено»</label>
      <label class="chk"><input type="checkbox" id="opt-docprops" checked> Свойства документа (название, тема, даты…)</label>
      <label class="chk"><input type="checkbox" id="opt-revisions" checked> Следы правок (rsid, примечания, защита)</label>
      <label class="chk"><input type="checkbox" id="opt-custom" checked> Настраиваемые свойства (custom.xml)</label>
      <label class="chk"><input type="checkbox" id="opt-extended"> Дополнительно: EXIF картинок, PDF (нужны pypdf/Pillow)</label>
      <label class="chk"><input type="checkbox" id="opt-keep-dates"> Сохранять даты документа</label>
      <label class="chk"><input type="checkbox" id="opt-backup" checked> Резервные копии (только при очистке «на месте»)</label>
    </div>
  </div>

  <div class="card">
    <h2>1. Очистить на месте (по пути)</h2>
    <div class="row">
      <input type="text" id="path-input" placeholder="Путь к папке или файлу, например C:\Документы или /home/user/Документы">
      <label class="chk"><input type="checkbox" id="opt-recursive" checked> Включая подпапки</label>
    </div>
    <div class="row">
      <button id="btn-scan">Показать файлы</button>
      <button id="btn-preview">Проверить (ничего не менять)</button>
      <button id="btn-clean" class="primary">Очистить</button>
    </div>
  </div>

  <div class="card">
    <h2>2. Обработать копии (не трогая оригиналы)</h2>
    <div id="dropzone">Перетащите сюда файлы или папку<br>или
      <button id="btn-pick-files" type="button">выберите файлы</button>
      <button id="btn-pick-folder" type="button">выберите папку</button>
    </div>
    <div id="file-list"></div>
    <div class="row">
      <button id="btn-upload-preview" disabled>Проверить</button>
      <button id="btn-upload-clean" class="primary" disabled>Очистить и скачать</button>
      <button id="btn-reset" disabled>Очистить список</button>
    </div>
    <p class="hint">Файлы загружаются на локальный сервер, очищаются, и вы скачиваете архив с результатом. Оригиналы на диске не изменяются.</p>
  </div>

  <div class="card">
    <h2>Отчёт</h2>
    <pre id="log"></pre>
    <div class="footer"><button id="btn-shutdown">Завершить</button></div>
  </div>
</main>
<input type="file" id="file-input" multiple hidden>
<input type="file" id="folder-input" webkitdirectory hidden>
<script>
const TOKEN = new URLSearchParams(location.search).get('token') || '';
const $ = id => document.getElementById(id);
const logEl = $('log');
function log(s){ logEl.textContent += s + '\n'; logEl.scrollTop = logEl.scrollHeight; }
function fmtSize(n){
  if(n < 1024) return n + ' Б';
  const u = ['КБ','МБ','ГБ'];
  let v = n, i = -1;
  do { v /= 1024; i++; } while(v >= 1024 && i < u.length - 1);
  return v.toFixed(1) + ' ' + u[i];
}
async function api(path, body){
  const r = await fetch(path, {
    method: 'POST',
    headers: {'Content-Type': 'application/json', 'X-OMC-Token': TOKEN},
    body: body === undefined ? undefined : JSON.stringify(body)
  });
  const ct = r.headers.get('content-type') || '';
  let data = {};
  if(ct.indexOf('application/json') !== -1) data = await r.json().catch(()=>({}));
  if(!r.ok) throw new Error(data.error || ('HTTP ' + r.status));
  return data;
}
function opts(){
  return {
    author: $('opt-author').checked,
    docprops: $('opt-docprops').checked,
    revisions: $('opt-revisions').checked,
    custom: $('opt-custom').checked,
    extended: $('opt-extended').checked,
    backup: $('opt-backup').checked,
    recursive: $('opt-recursive').checked,
    keep_timestamps: $('opt-keep-dates').checked
  };
}
function renderReport(summary, files){
  log('Итог: файлов ' + summary.total + ' | очищено ' + (summary.cleaned + summary.planned)
    + ' | без изменений ' + summary.unchanged + ' | пропущено ' + summary.skipped + ' | ошибок ' + summary.errors);
  (files || []).forEach(f => {
    const st = {cleaned:'ОЧИЩЕН', planned:'БУДЕТ ОЧИЩЕН', unchanged:'без изменений', skipped:'пропущен', error:'ОШИБКА'}[f.status] || f.status;
    log('[' + st + '] ' + f.path);
    (f.removed || []).forEach(r => log('    - ' + r));
    (f.messages || []).forEach(m => log('    ' + m));
  });
}
function pathVal(){ return $('path-input').value.trim(); }

$('btn-scan').onclick = async () => {
  const p = pathVal(); if(!p){ log('Введите путь к папке или файлу.'); return; }
  log('Сканирование: ' + p);
  try {
    const r = await api('/api/scan', {paths:[p], recursive: $('opt-recursive').checked});
    log('Найдено файлов: ' + r.count);
    r.files.forEach(f => log('  - ' + f.path + ' (' + f.kind + ')'));
  } catch(e){ log('Ошибка: ' + e.message); }
};
$('btn-preview').onclick = () => runPath(true);
$('btn-clean').onclick = async () => {
  const p = pathVal(); if(!p){ log('Введите путь.'); return; }
  const msg = 'Очистить на месте?\n\nФайл(ы) будут изменены. ' + ($('opt-backup').checked ? 'Перед изменением создаются резервные копии в папке _backup.' : 'ВНИМАНИЕ: резервные копии отключены.');
  if(!confirm(msg)) return;
  await runPath(false);
};
async function runPath(dry){
  const p = pathVal(); if(!p){ log('Введите путь.'); return; }
  log(dry ? 'Проверка (файлы не меняются)…' : 'Очистка…');
  try {
    const r = await api(dry ? '/api/preview' : '/api/clean', {paths:[p], options: opts()});
    renderReport(r.summary, r.files);
  } catch(e){ log('Ошибка: ' + e.message); }
}

let selected = [];
function addFiles(list){
  for(const f of list) selected.push({file: f, rel: f.webkitRelativePath || f.name});
  renderList();
}
function renderList(){
  const box = $('file-list');
  box.innerHTML = '';
  let total = 0;
  selected.forEach(s => {
    total += s.file.size;
    const d = document.createElement('div');
    d.className = 'file-row';
    d.textContent = s.rel + '  (' + fmtSize(s.file.size) + ')';
    box.appendChild(d);
  });
  $('btn-upload-clean').disabled = selected.length === 0;
  $('btn-upload-preview').disabled = selected.length === 0;
  $('btn-reset').disabled = selected.length === 0;
  if(selected.length) log('Выбрано файлов: ' + selected.length + ' (' + fmtSize(total) + ')');
}
$('btn-pick-files').onclick = () => $('file-input').click();
$('file-input').onchange = e => { addFiles(e.target.files); e.target.value = ''; };
$('btn-pick-folder').onclick = () => $('folder-input').click();
$('folder-input').onchange = e => { addFiles(e.target.files); e.target.value = ''; };
$('btn-reset').onclick = async () => {
  selected = []; $('file-list').innerHTML = '';
  try { await api('/api/reset'); } catch(e) {}
  log('Список очищен.');
};
const dz = $('dropzone');
['dragover','dragenter'].forEach(ev => dz.addEventListener(ev, e => { e.preventDefault(); dz.classList.add('over'); }));
['dragleave','drop'].forEach(ev => dz.addEventListener(ev, e => { e.preventDefault(); dz.classList.remove('over'); }));
dz.addEventListener('drop', async e => {
  e.preventDefault();
  const items = e.dataTransfer.items;
  if(!items) return;
  const out = [];
  for(const item of items){
    const entry = item.webkitGetAsEntry ? item.webkitGetAsEntry() : null;
    if(entry) await collectEntry(entry, '', out);
    else { const f = item.getAsFile ? item.getAsFile() : null; if(f) out.push({file: f, rel: f.name}); }
  }
  out.forEach(o => selected.push(o));
  renderList();
});
async function collectEntry(entry, base, out){
  if(entry.isFile){
    out.push({file: await new Promise(res => entry.file(res)), rel: base ? (base + '/' + entry.name) : entry.name});
  } else if(entry.isDirectory){
    const reader = entry.createReader();
    let batch;
    do {
      batch = await new Promise(res => reader.readEntries(res));
      for(const e of batch) await collectEntry(e, base ? (base + '/' + entry.name) : entry.name, out);
    } while(batch.length);
  }
}
async function uploadAll(){
  await api('/api/reset');
  for(let i = 0; i < selected.length; i++){
    const s = selected[i];
    log('Загрузка ' + (i+1) + '/' + selected.length + ': ' + s.rel);
    const r = await fetch('/api/upload', {
      method: 'POST',
      headers: {'X-OMC-Token': TOKEN, 'X-Rel-Path': encodeURIComponent(s.rel)},
      body: s.file
    });
    if(!r.ok){
      const j = await r.json().catch(()=>({}));
      throw new Error(j.error || ('Ошибка загрузки ' + r.status));
    }
  }
}
$('btn-upload-preview').onclick = async () => {
  if(!selected.length) return;
  try {
    await uploadAll();
    const r = await api('/api/process-uploaded', {files: selected.map(s => s.rel), options: opts(), dry_run: true});
    renderReport(r.summary, r.files);
  } catch(e){ log('Ошибка: ' + e.message); }
};
$('btn-upload-clean').onclick = async () => {
  if(!selected.length) return;
  try {
    await uploadAll();
    log('Очистка…');
    const r = await fetch('/api/process-uploaded', {
      method: 'POST',
      headers: {'Content-Type': 'application/json', 'X-OMC-Token': TOKEN},
      body: JSON.stringify({files: selected.map(s => s.rel), options: opts(), dry_run: false})
    });
    const ct = r.headers.get('content-type') || '';
    if(ct.indexOf('application/zip') !== -1){
      const blob = await r.blob();
      downloadBlob(blob, 'очищенные_файлы.zip');
      log('Готово. Скачан архив с очищенными файлами.');
    } else {
      const j = await r.json().catch(()=>({}));
      if(!r.ok) throw new Error(j.error || ('HTTP ' + r.status));
      renderReport(j.summary, j.files);
    }
  } catch(e){ log('Ошибка: ' + e.message); }
};
function downloadBlob(blob, name){
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = name;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 8000);
}
$('btn-shutdown').onclick = async () => {
  try { await api('/api/shutdown'); } catch(e) {}
  log('Сервер остановлен. Вкладку можно закрыть.');
};
setInterval(() => { try { fetch('/api/heartbeat'); } catch(e) {} }, 3000);
</script>
</body>
</html>
"""


def run_web_gui(args=None) -> int:
    """Запускает браузерный интерфейс на локальном HTTP-сервере.

    Нужна только стандартная библиотека Python и браузер (есть на Windows
    и на ALT Linux по умолчанию). Вся логика очистки остаётся в этом же файле.
    """
    _hide_console()
    import http.server
    import io
    import secrets
    import tempfile
    import urllib.parse
    import webbrowser

    token = secrets.token_urlsafe(24)
    upload_dir = tempfile.mkdtemp(prefix="omc_web_")

    def _safe_rel(rel: str) -> str:
        """Нормализуем относительный путь загруженного файла, убираем '../'."""
        rel = (rel or "").replace("\\", "/").lstrip("/")
        parts = [p for p in rel.split("/") if p not in ("", ".", "..")]
        return "/".join(parts)

    class Handler(http.server.BaseHTTPRequestHandler):
        server_version = "OfficeMetaCleaner/" + APP_VERSION

        def log_message(self, fmt, *args):  # тихий лог
            pass

        def _ok(self) -> bool:
            return self.headers.get("X-OMC-Token", "") == self.server.token

        def _send(self, code, body, ctype="application/json; charset=utf-8",
                  extra=()):
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            for k, v in extra:
                self.send_header(k, v)
            self.end_headers()
            if self.command != "HEAD":
                self.wfile.write(body)

        def _json(self, obj, code=200):
            self._send(code, json.dumps(obj, ensure_ascii=False).encode("utf-8"))

        def _read(self) -> dict:
            n = int(self.headers.get("Content-Length", 0) or 0)
            if n <= 0:
                return {}
            return json.loads(self.rfile.read(n).decode("utf-8"))

        def _options(self, opts) -> Options:
            return Options(
                author=opts.get("author", True),
                docprops=opts.get("docprops", True),
                revisions=opts.get("revisions", True),
                custom=opts.get("custom", True),
                extended=opts.get("extended", False),
                backup=opts.get("backup", True),
                recursive=opts.get("recursive", True),
                dry_run=bool(opts.get("dry_run", False)),
                keep_timestamps=opts.get("keep_timestamps", False),
            )

        def do_GET(self):
            path = urllib.parse.urlparse(self.path).path
            if path in ("/", "/index.html"):
                self._send(200, WEB_HTML.encode("utf-8"), "text/html; charset=utf-8")
            elif path == "/api/heartbeat":
                state["beat"] = time.time()
                self._json({"ok": True})
            else:
                self._json({"error": "not found"}, 404)

        def do_POST(self):
            if not self._ok():
                self._json({"error": "unauthorized"}, 403)
                return
            route = urllib.parse.urlparse(self.path).path
            try:
                if route == "/api/scan":
                    req = self._read()
                    files = [{"path": p, "kind": sniff_kind(p)}
                             for p in iter_targets(req.get("paths", []),
                                                   req.get("recursive", True),
                                                   SUPPORTED_EXTS)]
                    self._json({"count": len(files), "files": files})
                elif route == "/api/preview":
                    self._json(self._run(self._read(), True))
                elif route == "/api/clean":
                    self._json(self._run(self._read(), False))
                elif route == "/api/upload":
                    self._upload()
                elif route == "/api/reset":
                    for root, dirs, files in os.walk(upload_dir):
                        for f in files:
                            try:
                                os.remove(os.path.join(root, f))
                            except OSError:
                                pass
                        for d in dirs:
                            shutil.rmtree(os.path.join(root, d), ignore_errors=True)
                    self._json({"ok": True})
                elif route == "/api/process-uploaded":
                    self._process_uploaded(self._read())
                elif route == "/api/shutdown":
                    self._json({"ok": True})
                    threading.Thread(target=self.server.shutdown, daemon=True).start()
                else:
                    self._json({"error": "not found"}, 404)
            except Exception as exc:  # noqa: BLE001 — сообщаем в браузер
                self._json({"error": "%s: %s" % (type(exc).__name__, exc)}, 500)

        def _run(self, req, dry_run):
            opts = self._options(req.get("options", {}))
            opts.dry_run = dry_run
            results = process_paths(req.get("paths", []), opts)
            return {"summary": summarize(results),
                    "files": [r.__dict__ for r in results]}

        def _upload(self):
            rel = urllib.parse.unquote(self.headers.get("X-Rel-Path", "") or "")
            safe = _safe_rel(rel)
            if not safe:
                self._json({"error": "недопустимый путь"}, 400)
                return
            n = int(self.headers.get("Content-Length", 0) or 0)
            dest = unique_path(os.path.join(upload_dir, safe))
            os.makedirs(os.path.dirname(dest) or upload_dir, exist_ok=True)
            with open(dest, "wb") as fh:
                remaining = n
                while remaining > 0:
                    chunk = self.rfile.read(min(remaining, 1 << 16))
                    if not chunk:
                        break
                    fh.write(chunk)
                    remaining -= len(chunk)
            self._json({"ok": True, "name": os.path.basename(safe),
                        "rel": os.path.relpath(dest, upload_dir).replace("\\", "/")})

        def _process_uploaded(self, req):
            opts = self._options(req.get("options", {}))
            dry_run = bool(req.get("dry_run", False))
            opts.backup = False  # оригиналы и так не трогаются (это копии)
            opts.dry_run = dry_run
            targets = []
            for rel in req.get("files", []):
                p = os.path.join(upload_dir, _safe_rel(rel))
                if os.path.isfile(p):
                    targets.append(p)
            results = [process_file(p, opts) for p in targets]
            if dry_run:
                self._json({"summary": summarize(results),
                            "files": [r.__dict__ for r in results]})
                return
            buf = io.BytesIO()
            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, allowZip64=True) as zf:
                for p in targets:
                    if os.path.isfile(p):
                        zf.write(p, os.path.relpath(p, upload_dir).replace("\\", "/"))
            data = buf.getvalue()
            self._send(200, data, "application/zip",
                       [("Content-Disposition", 'attachment; filename="cleaned.zip"')])

    server = http.server.ThreadingHTTPServer(
        ("127.0.0.1", int(os.environ.get("EMBED_PORT", "0"))), Handler)
    server.token = token
    server.upload_dir = upload_dir
    port = server.server_address[1]
    url = "http://127.0.0.1:%d/?token=%s" % (port, token)

    print("Очистка метаданных Office — веб-интерфейс.")
    if os.environ.get("EMBEDDED"):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                               "_url_%s.txt" % os.environ.get("EMBED_PORT", "0")),
                  "w", encoding="utf-8") as fh:
            fh.write(url)
        print("Встроенный режим, адрес: %s" % url)
    else:
        print("Открываю в браузере: %s" % url)
        try:
            opened = webbrowser.open(url)
        except Exception:
            opened = False
        if not opened:
            print("Не удалось открыть браузер автоматически — скопируйте адрес в браузер вручную.")
    print("Для завершения закройте вкладку и нажмите Ctrl+C, либо нажмите «Завершить» в интерфейсе.")
    # heartbeat: пока открыта вкладка, браузер стучится каждые 3 сек;
    # нет стука 15 сек — выключаемся сами
    state = {"beat": time.time()}

    def _watchdog():
        while True:
            time.sleep(3)
            if time.time() - state["beat"] > 15:
                os._exit(0)

    threading.Thread(target=_watchdog, daemon=True).start()


    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
        shutil.rmtree(upload_dir, ignore_errors=True)
    return 0


# ---------------------------------------------------------------------------
# Графический интерфейс
# ---------------------------------------------------------------------------

_LAST_GUI_APP = []   # последние созданные окна (для отладки и автотестов)


def print_console_hint() -> None:
    """Показывает, как запустить консольный режим (когда графики нет)."""
    py = "python" if os.name == "nt" else "python3"
    print("\nЗапустите в консольном режиме:", file=sys.stderr)
    print("  %s office_meta_cleaner.py --help" % py, file=sys.stderr)
    print("  %s office_meta_cleaner.py \"папка\" -r" % py, file=sys.stderr)
    print("  %s office_meta_cleaner.py \"папка\" -r -n   # только показать план"
          % py, file=sys.stderr)


def run_gui(args=None) -> int:
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox, ttk
    except ImportError as exc:
        print("Не установлен модуль tkinter, графическое окно недоступно: %s"
              % exc, file=sys.stderr)
        print_console_hint()
        return 3

    class App:
        def __init__(self, root):
            self.root = root
            root.title("%s %s" % (APP_NAME, APP_VERSION))
            root.geometry("980x680")
            root.minsize(820, 560)

            self.targets = []          # файлы и папки
            self.queue = queue.Queue()
            self.worker = None
            self.busy = False

            self.var_author = tk.BooleanVar(value=True)
            self.var_docprops = tk.BooleanVar(value=True)
            self.var_revisions = tk.BooleanVar(value=True)
            self.var_custom = tk.BooleanVar(value=True)
            self.var_extended = tk.BooleanVar(value=False)
            self.var_backup = tk.BooleanVar(value=True)
            self.var_recursive = tk.BooleanVar(value=True)
            self.var_verbose = tk.BooleanVar(value=False)
            self.var_keep_dates = tk.BooleanVar(value=False)

            self._build()
            self.root.after(120, self._drain_queue)

        # ---------------- интерфейс ----------------
        def _build(self):
            pad = dict(padx=8, pady=4)
            outer = ttk.Frame(self.root)
            outer.pack(fill="both", expand=True)

            # --- выбор объектов ---
            top = ttk.LabelFrame(outer, text="1. Что обрабатывать")
            top.pack(fill="x", **pad)

            btns = ttk.Frame(top)
            btns.pack(fill="x", padx=6, pady=6)
            ttk.Button(btns, text="Добавить файлы…", command=self.add_files)\
                .pack(side="left", padx=2)
            ttk.Button(btns, text="Добавить папку…", command=self.add_folder)\
                .pack(side="left", padx=2)
            ttk.Button(btns, text="Убрать выбранное", command=self.remove_selected)\
                .pack(side="left", padx=2)
            ttk.Button(btns, text="Очистить список", command=self.clear_list)\
                .pack(side="left", padx=2)
            ttk.Checkbutton(btns, text="Включая подпапки", variable=self.var_recursive)\
                .pack(side="right", padx=6)

            listbox_frame = ttk.Frame(top)
            listbox_frame.pack(fill="both", expand=False, padx=6, pady=(0, 6))
            self.listbox = tk.Listbox(listbox_frame, height=6, selectmode="extended")
            sb = ttk.Scrollbar(listbox_frame, orient="vertical", command=self.listbox.yview)
            self.listbox.configure(yscrollcommand=sb.set)
            self.listbox.pack(side="left", fill="both", expand=True)
            sb.pack(side="right", fill="y")
            self.listbox.bind("<Double-Button-1>", lambda e: self.preview_selected())

            # --- что чистить ---
            mid = ttk.LabelFrame(outer, text="2. Что удалять")
            mid.pack(fill="x", **pad)
            grid = ttk.Frame(mid)
            grid.pack(fill="x", padx=6, pady=6)
            ttk.Checkbutton(grid, text="Автор (dc:creator) и «Кем сохранено» "
                                       "(cp:lastModifiedBy, xl userId)",
                            variable=self.var_author).grid(row=0, column=0, sticky="w")
            ttk.Checkbutton(grid, text="Свойства документа: название, тема, ключевые слова, "
                                       "категория, даты, номер редакции",
                            variable=self.var_docprops).grid(row=1, column=0, sticky="w")
            ttk.Checkbutton(grid, text="Организация, руководитель, шаблон, версия программы "
                                       "(app.xml)",
                            variable=self.var_docprops).grid(row=2, column=0, sticky="w")
            ttk.Checkbutton(grid, text="Следы правок: w:rsid, защита документа, "
                                       "авторы примечаний",
                            variable=self.var_revisions).grid(row=3, column=0, sticky="w")
            ttk.Checkbutton(grid, text="Настраиваемые свойства (custom.xml)",
                            variable=self.var_custom).grid(row=4, column=0, sticky="w")
            ttk.Checkbutton(grid, text="Дополнительно: NTFS «Автор»/владелец, "
                                       "EXIF картинок, PDF",
                            variable=self.var_extended).grid(row=5, column=0, sticky="w")

            # --- прочее ---
            opts_frame = ttk.LabelFrame(outer, text="3. Как выполнять")
            opts_frame.pack(fill="x", **pad)
            ttk.Checkbutton(opts_frame, text="Создавать резервные копии в папке _backup",
                            variable=self.var_backup).pack(side="left", padx=6, pady=6)
            ttk.Checkbutton(opts_frame, text="Сохранять даты создания/изменения",
                            variable=self.var_keep_dates).pack(side="left", padx=6)
            ttk.Checkbutton(opts_frame, text="Подробный отчёт",
                            variable=self.var_verbose).pack(side="left", padx=6)

            run_frame = ttk.Frame(outer)
            run_frame.pack(fill="x", **pad)
            self.btn_check = ttk.Button(run_frame, text="Проверить (ничего не менять)",
                                        command=lambda: self.start(dry_run=True))
            self.btn_check.pack(side="left", padx=2)
            self.btn_run = ttk.Button(run_frame, text="Очистить…",
                                      command=lambda: self.start(dry_run=False))
            self.btn_run.pack(side="left", padx=2)
            ttk.Button(run_frame, text="Сохранить отчёт…", command=self.save_report)\
                .pack(side="left", padx=2)
            self.progress = ttk.Progressbar(run_frame, mode="determinate", length=220)
            self.progress.pack(side="right", padx=6)
            self.status = tk.StringVar(value="Готово. Добавьте папку или файлы.")
            ttk.Label(run_frame, textvariable=self.status).pack(side="right", padx=6)

            # --- отчёт ---
            rep = ttk.LabelFrame(outer, text="Отчёт")
            rep.pack(fill="both", expand=True, **pad)
            self.text = tk.Text(rep, wrap="word", height=18)
            tsb = ttk.Scrollbar(rep, orient="vertical", command=self.text.yview)
            self.text.configure(yscrollcommand=tsb.set, state="disabled")
            self.text.pack(side="left", fill="both", expand=True, padx=(6, 0), pady=6)
            tsb.pack(side="right", fill="y", pady=6)

        # ---------------- действия со списком ----------------
        def add_files(self):
            files = filedialog.askopenfilenames(
                title="Выберите файлы",
                filetypes=[("Документы Office, PDF, изображения",
                            "*.docx *.docm *.dotx *.xlsx *.xlsm *.pptx *.pptm "
                            "*.pdf *.jpg *.jpeg *.png *.tif *.tiff *.webp"),
                           ("Все файлы", "*.*")])
            self._add(list(files))

        def add_folder(self):
            folder = filedialog.askdirectory(title="Выберите папку")
            if folder:
                self._add([folder])

        def _add(self, items):
            for it in items:
                it = os.path.abspath(it)
                if it not in self.targets:
                    self.targets.append(it)
                    self.listbox.insert("end", it)
            self.status.set("В списке объектов: %d" % len(self.targets))

        def remove_selected(self):
            for idx in sorted(self.listbox.curselection(), reverse=True):
                self.listbox.delete(idx)
                del self.targets[idx]
            self.status.set("В списке объектов: %d" % len(self.targets))

        def clear_list(self):
            self.listbox.delete(0, "end")
            self.targets = []
            self.status.set("Список пуст")

        def preview_selected(self):
            """Двойной щелчок — показать, что будет удалено из файла."""
            sel = self.listbox.curselection()
            if not sel:
                return
            path = self.targets[sel[0]]
            if os.path.isdir(path):
                messagebox.showinfo(APP_NAME, "Это папка. Нажмите «Проверить».")
                return
            res = process_file(path, self._options(dry_run=True))
            self._write("=== %s ===\n" % res.path)
            self._write("Статус: %s\n" % STATUS_LABEL.get(res.status, res.status))
            for item in res.removed:
                self._write("  - %s\n" % item)
            for msg in res.messages:
                self._write("  %s\n" % msg)
            self._write("\n")

        # ---------------- запуск ----------------
        def _options(self, dry_run: bool) -> Options:
            return Options(
                author=self.var_author.get(),
                docprops=self.var_docprops.get(),
                revisions=self.var_revisions.get(),
                custom=self.var_custom.get(),
                extended=self.var_extended.get(),
                backup=self.var_backup.get(),
                recursive=self.var_recursive.get(),
                dry_run=dry_run,
                keep_timestamps=self.var_keep_dates.get(),
            )

        def start(self, dry_run: bool):
            if self.busy:
                return
            if not self.targets:
                messagebox.showwarning(APP_NAME, "Сначала добавьте файлы или папку.")
                return

            opts = self._options(dry_run)
            targets = iter_targets(self.targets, opts.recursive, SUPPORTED_EXTS)
            if not targets:
                messagebox.showwarning(APP_NAME, "Не найдено файлов поддерживаемых форматов.")
                return

            if not dry_run:
                answer = messagebox.askyesno(
                    APP_NAME,
                    "Будет изменено файлов: %d.\n\n%s\n\nПродолжить?"
                    % (len(targets),
                       "Резервные копии будут сохранены в папке _backup."
                       if opts.backup else
                       "ВНИМАНИЕ: резервные копии отключены, откат невозможен."))
                if not answer:
                    return

            self.busy = True
            self.btn_run.configure(state="disabled")
            self.btn_check.configure(state="disabled")
            self.progress.configure(maximum=len(targets), value=0)
            self.text.configure(state="normal")
            self.text.delete("1.0", "end")
            self.text.configure(state="disabled")
            self._write("Режим: %s\n" % ("проверка (файлы не меняются)" if dry_run
                                         else "очистка"))
            self.status.set("Обработка…")

            self.worker = threading.Thread(
                target=self._work, args=(targets, opts), daemon=True)
            self.worker.start()

        def _work(self, targets, opts):
            results = []
            try:
                for path in targets:
                    res = process_file(path, opts)
                    results.append(res)
                    self.queue.put(("file", res))
            except Exception:  # noqa: BLE001
                self.queue.put(("fatal", traceback.format_exc()))
            self.queue.put(("done", results))

        def _drain_queue(self):
            try:
                while True:
                    kind, payload = self.queue.get_nowait()
                    if kind == "file":
                        self._show_file(payload)
                        self.progress.step(1)
                        self.status.set("Обработано: %d" % int(self.progress["value"]))
                    elif kind == "done":
                        self._finish(payload)
                    elif kind == "fatal":
                        self._write("НЕПРЕДВИДЕННАЯ ОШИБКА:\n%s\n" % payload)
            except queue.Empty:
                pass
            self.root.after(120, self._drain_queue)

        def _show_file(self, res: Result):
            verbose = self.var_verbose.get()
            if res.status == "unchanged" and not verbose:
                return
            label = STATUS_LABEL.get(res.status, res.status)
            self._write("[%s] %s\n" % (label, res.path))
            if res.status in ("planned", "cleaned") or verbose:
                for item in res.removed:
                    self._write("    - %s\n" % item)
            for msg in res.messages:
                self._write("    %s\n" % msg)
            if res.backup:
                self._write("    копия: %s\n" % res.backup)

        def _finish(self, results):
            self.busy = False
            self.btn_run.configure(state="normal")
            self.btn_check.configure(state="normal")
            stats = summarize(results)
            self._write("\n" + "=" * 70 + "\n")
            self._write("Итог: файлов %d | %s %d | без изменений %d | "
                        "пропущено %d | ошибок %d\n"
                        % (stats["total"],
                           "будет очищено" if stats["planned"] else "очищено",
                           stats["cleaned"] + stats["planned"],
                           stats["unchanged"], stats["skipped"], stats["errors"]))
            if stats["saved"]:
                self._write("Удалено данных: %s\n" % human_size(stats["saved"]))
            if stats["backups"]:
                self._write("Резервных копий: %d (папка %s)\n"
                            % (stats["backups"], BACKUP_DIR_NAME))
            self.last_results = results
            self.status.set("Готово.")

            backups = [r.backup for r in results if r.backup]
            if backups and messagebox.askyesno(
                    APP_NAME, "Обработка завершена.\nОткрыть папку с резервными копиями?"):
                open_in_file_manager(os.path.dirname(backups[0]))
            if stats["errors"]:
                messagebox.showwarning(APP_NAME, "Файлов с ошибками: %d.\n"
                                                 "Подробности в отчёте." % stats["errors"])

        def _write(self, chunk: str):
            self.text.configure(state="normal")
            self.text.insert("end", chunk)
            self.text.see("end")
            self.text.configure(state="disabled")

        def save_report(self):
            content = self.text.get("1.0", "end").strip()
            if not content:
                messagebox.showinfo(APP_NAME, "Отчёт пуст.")
                return
            path = filedialog.asksaveasfilename(
                title="Сохранить отчёт", defaultextension=".txt",
                filetypes=[("Текстовый файл", "*.txt"), ("Все файлы", "*.*")])
            if path:
                with open(path, "w", encoding="utf-8") as fh:
                    fh.write(content)
                self.status.set("Отчёт сохранён: %s" % path)

    try:
        root = tk.Tk()
    except tk.TclError as exc:
        print("Не удалось открыть графическое окно: %s" % exc, file=sys.stderr)
        print_console_hint()
        return 3

    app = App(root)
    _LAST_GUI_APP.append(app)   # ссылка для отладки и автотестов
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
