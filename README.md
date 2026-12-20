# Office Metadata Cleaner — `office_meta_cleaner.py`

The program removes information about the **author** and **last saved by** from
Word / Excel / PowerPoint files. It works the same on **Windows** and
**Linux (including ALT Linux)**, with a whole folder (including subfolders) and
with individual files.

**Key point: the interface is the browser.** The program starts a local web
server (Python standard library only) and opens a page in the browser, so the
GUI works "out of the box" on both systems **without installing anything** — you
only need Python 3.8+ and a browser (present by default on Windows and ALT Linux).

For Office files (`.docx`/`.xlsx`/`.pptx` and their variants) no external
libraries are needed. PDF and images are cleaned optionally (`pypdf`, `Pillow`).

---

## System requirements

| Component | Windows | ALT Linux / Linux |
|---|---|---|
| Python | 3.8+ ([python.org](https://www.python.org/downloads/), check **"Add python.exe to PATH"**) | 3.8+ (usually already installed: `python3 --version`) |
| Browser | present (Edge) | present (Firefox, etc.) |
| Libraries for Office | not needed | not needed |
| PDF / images (optional) | `pip install pypdf Pillow` | `pip3 install --user pypdf Pillow` |

---

## Run

### Windows

Double-click **`office_meta_cleaner.bat`** — the browser will open with the interface.
Or in the command line:

```bat
python office_meta_cleaner.py
```

### ALT Linux / Linux

```bash
chmod +x office_meta_cleaner.sh
./office_meta_cleaner.sh            # the browser will open with the interface
# or
python3 office_meta_cleaner.py
```

Console mode (without the browser) is still available: pass a path as an argument —
`python3 office_meta_cleaner.py "~/Documents" -r`.

---

## Interface (browser)

The interface has two modes:

### 1. Clean in place (by path)
Enter a path to a folder or file → "Show files" / "Check" / "Clean".
Files are modified on disk; backups are created in `_backup` before modification.

### 2. Process copies (without touching the originals)
Drag files or a folder into the window (or select via the buttons) → "Clean and download".
Files are uploaded to the local server (`127.0.0.1`), cleaned, and you download
an archive with the result. **Originals on disk are not modified.**

Nothing is sent to the internet — the server listens only on the local address
`127.0.0.1`, and requests are protected by a random token.

The **"Shut down"** button stops the server (or just close the tab and press
Ctrl+C in the terminal).

> If you want the old tkinter window: `python office_meta_cleaner.py --gui`
> (works where tkinter is installed; on Windows it is available out of the box).

---

## Quick start (console)

| What you need | Windows | Linux |
|---|---|---|
| Web interface | `python office_meta_cleaner.py` | `python3 office_meta_cleaner.py` |
| Clean a folder | `python office_meta_cleaner.py "C:\Docs"` | `python3 office_meta_cleaner.py ~/Docs` |
| Folder + subfolders | add `-r` | add `-r` |
| Only show the plan | add `-n` | add `-n` |
| Only author and "last saved by" | add `--only-author` | add `--only-author` |
| Test the program | `python office_meta_cleaner.py --self-test` | `python3 office_meta_cleaner.py --self-test` |

---

## What exactly is removed

### Author and "last saved by"
* `docProps/core.xml` — `<dc:creator>` (Author), `<cp:lastModifiedBy>` (Last saved by),
  `<cp:revision>`
* `docProps/app.xml` — `<LastModifiedBy>` (author of the last save)
* `xl/workbook.xml` — the `userId` attribute (who last saved the Excel workbook)
* docx, comments and revisions: `w:author`/`w:initials` in `word/comments.xml` etc.;
  `w:author` in `w:ins`/`w:del` (track changes) inside `word/document.xml`,
  headers/footers and footnotes; `word/people.xml`; footnotes `footnotes.xml`/`endnotes.xml`

### Other document properties
* `core.xml` — title, subject, keywords, category, description, status,
  version, creation/modification dates
* `app.xml` — Company, Manager, template,
  application name and version (`Application`, `AppVersion`), hyperlink base
* `docProps/custom.xml` — all custom properties

### Traces of edits
* `word/settings.xml` — `w:rsid*`, `w:documentProtection`, `w:writeProtection`
* `word/document.xml`, headers/footers, footnotes — attributes `w:rsidR`, `w:rsidRDefault`,
  `w:rsidP`, `w:rsidTr` and others; dangling references in `mc:Ignorable`

### Additionally (`--extended` / checkbox in the interface)
* **Windows (NTFS)**: the "file from the internet" mark (`Zone.Identifier`) and other
  alternate streams; reset of the file owner — "Author" in Explorer properties.
  This step is not performed on Linux (no NTFS attributes).
* images (jpg/png/tiff/webp) — EXIF, XMP, IPTC, PNG text chunks
* PDF — `/Author`, `/Creator`, `/Producer`, `/Title`, XMP metadata

---

## Command-line parameters

| Parameter | Meaning |
|---|---|
| `paths` | files and/or folders; without them the web interface opens |
| `--web` | open the web interface in the browser (default) |
| `--gui` | open the tkinter window (if installed) |
| `-r`, `--recursive` | traverse folders including all subfolders |
| `-n`, `--dry-run` | only show the plan, change nothing |
| `--only-author` | remove only the author and "last saved by" |
| `--keep-timestamps` | keep creation/modification dates in the properties |
| `--extended` | NTFS attributes (Windows), image EXIF, PDF metadata |
| `--no-backup` | do not create backups |
| `--backup-dir FOLDER` | where to put backups (default: `_backup` nearby) |
| `--json` | report in JSON format |
| `-v`, `--verbose` | full list of removed fields |
| `-q`, `--quiet` | summary only |
| `--self-test` | self-test on temporary files |
| `--version` | program version |

Exit codes: `0` — success, `1` — there were errors on files, `2` — no suitable
files found, `3` — failed to open the graphical window (tkinter).

---

## Backups

Before modifying a file ("in place" mode), a copy is created with dates preserved:

```
Documents/Report.docx        →  Documents/_backup/Report.docx
Documents/2024/Estimate.docx →  Documents/2024/_backup/Estimate.docx
```

* The `_backup` folder is skipped during scanning — a re-run will not touch the copies.
* Disable backups: `--no-backup` (in the interface — the "Backups" checkbox).
* The file is overwritten safely: first a temporary copy next to it, then it takes
  the place of the original. If the file is open in Office with a lock — you will
  get an error asking to close it.

---

## Examples

```bash
# See what would be removed from a folder with subfolders
python3 office_meta_cleaner.py ~/Reports -r -n -v

# Clean a folder, backups nearby
python3 office_meta_cleaner.py ~/Reports -r

# Remove only the author, keep document dates
python3 office_meta_cleaner.py ~/Reports -r --only-author --keep-timestamps

# JSON report for further processing
python3 office_meta_cleaner.py ~/Reports -r --json > report.json
```

---

## Supported formats

| Format | What happens |
|---|---|
| `.docx` `.docm` `.dotx` `.dotm` | full cleaning: properties, comments, revisions, `people.xml`, footnotes, `rsid` |
| `.xlsx` `.xlsm` `.xltx` `.xltm` | full cleaning |
| `.pptx` `.pptm` `.potx` `.ppsx` | full cleaning |
| `.pdf` | requires `pypdf` |
| `.jpg` `.jpeg` `.png` `.tif` `.tiff` `.webp` | requires `Pillow` |
| `.doc` `.xls` `.ppt` (old binary) | not supported — save in the new format |

The other parts of the document archive (text, styles, images, relationships,
`[Content_Types].xml`) are not modified, namespace prefixes are preserved —
the document opens in Office as usual.

---

## Verification

```bash
python3 office_meta_cleaner.py --self-test
```

The self-test builds documents with fictional names and verifies the cleaning of
Word/Excel/PowerPoint, backup creation, a re-run (which finds nothing left)
and the preservation of namespace prefixes.

---

## Notes and limitations

* A cleaned document cannot be "un-cleaned" — restore from `_backup`.
* PDF is rebuilt by the `pypdf` library: page content is preserved, but with
  very complex files (signatures, interactive forms) check the result on a copy.
* Images are re-saved during cleaning, the size may change (JPEG — quality 95).
* Resetting the file owner (`--extended`, Windows/NTFS only) may fail without
  administrator rights — the program will note this in the report.
* Author information inside the document text itself, in headers/footers or in
  the names of embedded objects is not searched for — the program cleans file properties.

---

# Очистка метаданных Office — `office_meta_cleaner.py`

Программа удаляет из файлов Word / Excel / PowerPoint сведения об **авторе** и о том,
**кем сохранён** файл. Работает одинаково на **Windows** и **Linux (в т.ч. ALT Linux)**,
с целой папкой (с подпапками) и с отдельными файлами.

**Главное: интерфейс — браузер.** Программа поднимает локальный веб-сервер
(только стандартная библиотека Python) и открывает страницу в браузере, поэтому
GUI работает «из коробки» на обеих системах **без установки чего-либо** — нужны
лишь Python 3.8+ и браузер (есть на Windows и ALT Linux по умолчанию).

Для Office-файлов (`.docx`/`.xlsx`/`.pptx` и их вариантов) внешние библиотеки
не нужны. PDF и картинки чистятся опционально (`pypdf`, `Pillow`).

---

## Системные требования

| Компонент | Windows | ALT Linux / Linux |
|---|---|---|
| Python | 3.8+ ([python.org](https://www.python.org/downloads/), отметить **«Add python.exe to PATH»**) | 3.8+ (обычно уже есть: `python3 --version`) |
| Браузер | есть (Edge) | есть (Firefox и др.) |
| Библиотеки для Office | не нужны | не нужны |
| PDF / картинки (опционально) | `pip install pypdf Pillow` | `pip3 install --user pypdf Pillow` |

---

## Запуск

### Windows

Дважды щёлкните **`office_meta_cleaner.bat`** — откроется браузер с интерфейсом.
Или в командной строке:

```bat
python office_meta_cleaner.py
```

### ALT Linux / Linux

```bash
chmod +x office_meta_cleaner.sh
./office_meta_cleaner.sh            # откроется браузер с интерфейсом
# или
python3 office_meta_cleaner.py
```

Консольный режим (без браузера) остался: укажите путь в аргументах —
`python3 office_meta_cleaner.py "~/Документы" -r`.

---

## Интерфейс (браузер)

В интерфейсе два режима:

### 1. Очистить на месте (по пути)
Вводите путь к папке или файлу → «Показать файлы» / «Проверить» / «Очистить».
Файлы изменяются на диске, перед изменением создаются резервные копии в `_backup`.

### 2. Обработать копии (не трогая оригиналы)
Перетащите файлы или папку в окно (или выберите через кнопки) → «Очистить и скачать».
Файлы загружаются на локальный сервер (`127.0.0.1`), очищаются, и вы скачиваете
архив с результатом. **Оригиналы на диске не изменяются.**

Ничего не отправляется в интернет — сервер слушает только локальный адрес
`127.0.0.1`, а запросы защищены случайным токеном.

Кнопка **«Завершить»** останавливает сервер (или просто закройте вкладку и нажмите
Ctrl+C в терминале).

> Если хотите старое окно tkinter: `python office_meta_cleaner.py --gui`
> (работает там, где установлен tkinter; на Windows он есть сразу).

---

## Быстрый старт (консоль)

| Что нужно | Windows | Linux |
|---|---|---|
| Веб-интерфейс | `python office_meta_cleaner.py` | `python3 office_meta_cleaner.py` |
| Очистить папку | `python office_meta_cleaner.py "C:\Док"` | `python3 office_meta_cleaner.py ~/Док` |
| Папка + подпапки | добавить `-r` | добавить `-r` |
| Только показать план | добавить `-n` | добавить `-n` |
| Только автор и «кем сохранено» | добавить `--only-author` | добавить `--only-author` |
| Проверить программу | `python office_meta_cleaner.py --self-test` | `python3 office_meta_cleaner.py --self-test` |

---

## Что именно удаляется

### Автор и «кем сохранено»
* `docProps/core.xml` — `<dc:creator>` (Автор), `<cp:lastModifiedBy>` (Кем сохранено),
  `<cp:revision>`
* `docProps/app.xml` — `<LastModifiedBy>` (Автор последнего сохранения)
* `xl/workbook.xml` — атрибут `userId` (кто последним сохранил книгу Excel)
* docx, примечания и правки: `w:author`/`w:initials` в `word/comments.xml` и др.;
  `w:author` в `w:ins`/`w:del` (режим «Исправления») внутри `word/document.xml`,
  колонтитулов и сносок; `word/people.xml`; сноски `footnotes.xml`/`endnotes.xml`

### Прочие свойства документа
* `core.xml` — название, тема, ключевые слова, категория, описание, состояние,
  версия, даты создания/изменения
* `app.xml` — Организация (`Company`), Руководитель (`Manager`), шаблон,
  имя и версия программы (`Application`, `AppVersion`), база гиперссылок
* `docProps/custom.xml` — все настраиваемые свойства

### Следы правок
* `word/settings.xml` — `w:rsid*`, `w:documentProtection`, `w:writeProtection`
* `word/document.xml`, колонтитулы, сноски — атрибуты `w:rsidR`, `w:rsidRDefault`,
  `w:rsidP`, `w:rsidTr` и др.; висячие ссылки в `mc:Ignorable`

### Дополнительно (`--extended` / галочка в интерфейсе)
* **Windows (NTFS)**: пометка «файл из интернета» (`Zone.Identifier`) и другие
  альтернативные потоки; сброс владельца файла — «Автор» в свойствах Проводника.
  На Linux этот пункт не выполняется (нет NTFS-атрибутов).
* изображения (jpg/png/tiff/webp) — EXIF, XMP, IPTC, текстовые чанки PNG
* PDF — `/Author`, `/Creator`, `/Producer`, `/Title`, XMP-метаданные

---

## Параметры командной строки

| Параметр | Значение |
|---|---|
| `пути` | файлы и/или папки; без них открывается веб-интерфейс |
| `--web` | открыть веб-интерфейс в браузере (по умолчанию) |
| `--gui` | открыть окно tkinter (если установлен) |
| `-r`, `--recursive` | обходить папки вместе со всеми подпапками |
| `-n`, `--dry-run` | только показать план, ничего не менять |
| `--only-author` | удалить только автора и «кем сохранено» |
| `--keep-timestamps` | сохранить даты создания/изменения в свойствах |
| `--extended` | NTFS-атрибуты (Windows), EXIF картинок, метаданные PDF |
| `--no-backup` | не создавать резервные копии |
| `--backup-dir ПАПКА` | куда складывать копии (по умолчанию `_backup` рядом) |
| `--json` | отчёт в формате JSON |
| `-v`, `--verbose` | полный список удалённых полей |
| `-q`, `--quiet` | только итог |
| `--self-test` | автотест на временных файлах |
| `--version` | версия программы |

Коды возврата: `0` — успех, `1` — были ошибки на файлах, `2` — не найдено
подходящих файлов, `3` — не удалось открыть графическое окно (tkinter).

---

## Резервные копии

Перед изменением файла (режим «на месте») создаётся копия с сохранением дат:

```
Документы/Отчёт.docx        →  Документы/_backup/Отчёт.docx
Документы/2024/Смета.docx   →  Документы/2024/_backup/Смета.docx
```

* Папка `_backup` при сканировании пропускается — повторный запуск не тронет копии.
* Отключить копии: `--no-backup` (в интерфейсе — галочка «Резервные копии»).
* Файл перезаписывается безопасно: сначала временная копия рядом, затем она встаёт
  на место исходного. Если файл открыт в Office с блокировкой — будет ошибка
  с просьбой закрыть его.

---

## Примеры

```bash
# Посмотреть, что будет удалено из папки с подпапками
python3 office_meta_cleaner.py ~/Отчёты -r -n -v

# Очистить папку, копии рядом
python3 office_meta_cleaner.py ~/Отчёты -r

# Убрать только автора, даты документа оставить
python3 office_meta_cleaner.py ~/Отчёты -r --only-author --keep-timestamps

# Отчёт в JSON для дальнейшей обработки
python3 office_meta_cleaner.py ~/Отчёты -r --json > report.json
```

---

## Поддерживаемые форматы

| Формат | Что происходит |
|---|---|
| `.docx` `.docm` `.dotx` `.dotm` | полная очистка: свойства, примечания, правки, `people.xml`, сноски, `rsid` |
| `.xlsx` `.xlsm` `.xltx` `.xltm` | полная очистка |
| `.pptx` `.pptm` `.potx` `.ppsx` | полная очистка |
| `.pdf` | нужен `pypdf` |
| `.jpg` `.jpeg` `.png` `.tif` `.tiff` `.webp` | нужен `Pillow` |
| `.doc` `.xls` `.ppt` (старый двоичный) | не поддерживается — сохраните в новом формате |

Остальные части архива документа (текст, стили, картинки, связи,
`[Content_Types].xml`) не изменяются, префиксы пространств имён сохраняются —
документ открывается в Office как обычно.

---

## Проверка

```bash
python3 office_meta_cleaner.py --self-test
```

Автотест собирает документы с вымышленными ФИО и проверяет очистку Word/Excel/
PowerPoint, создание резервной копии, повторный запуск (уже ничего не находит)
и сохранность префиксов пространств имён.

---

## Замечания и ограничения

* Очищенный документ нельзя «расчистить обратно» — восстанавливайте из `_backup`.
* PDF пересобирается библиотекой `pypdf`: содержимое страниц сохраняется, но при
  очень сложных файлах (подписи, интерактивные формы) проверьте результат на копии.
* Картинки при очистке пересохраняются, размер может измениться (JPEG — качество 95).
* Сброс владельца файла (`--extended`, только Windows/NTFS) может не сработать без
  прав администратора — программа отметит это в отчёте.
* Информация об авторе внутри самого текста документа, в колонтитулах или в именах
  вставленных объектов не ищется — программа чистит свойства файла.
