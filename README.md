# safu-docgen

Кроссплатформенный генератор учебных и научных документов **САФУ** (РГР, курсовые работы и проекты, отчёты по лабораторным работам и практике) в формате `.docx` строго по требованиям **СТО САФУ 2026**.

Работает на **Linux**, **macOS** и **Windows** — как вручную из терминала, так и через ИИ-агентов (**Antigravity**, **Codex CLI**, **Claude Code** и др.).

---

## Возможности

- **5 типов документов СТО САФУ 2026:**
  - `rgr` — расчётно-графическая работа
  - `coursework` — курсовая работа
  - `course_project` — курсовой проект
  - `lab` — отчёт по лабораторной работе
  - `practice` — отчёт о прохождении практики
- **Нативный лист индивидуального задания (`assignment_sheet`):** текст цели, задач, исходных данных и таблицы варианта автоматически оформляются встроенными средствами Word (без вставки «картинки из PDF», если скан не запрошен явно).
- **Точная автопагинация в оглавлении:** двухпроходная сборка через headless LibreOffice + `pdftotext` вычисляет реальные номера страниц заголовков, а при обновлении в Word (`Ctrl+A` → `F9`) поля остаются стандартными полями `PAGEREF`.
- **Терминальные скриншоты 300 DPI:** вставка `.ansi` / ANSI-текста сразу преобразуется в чёткий цветной PNG без рамки через headless Chrome / Chromium / Edge.
- **Автоматический линтер (`safu-docgen check`):** проверяет ссылки в тексте на рисунки, таблицы, листинги и приложения, запрет точек в номерах библиографии, отступы, шрифты, отсутствие заглушек `...` в оглавлении и др.
- **Общий профиль студента (`profile.yaml`):** ФИО, институт, кафедра, направление, группа и город подставляются автоматически.

---

## Системные требования

| Компонент | Зачем нужен | Обязательность |
|---|---|---|
| **Python >= 3.10** (`python-docx`, `PyYAML`, `Pillow`) | Работа CLI и генерация `.docx` | Обязательно |
| **LibreOffice** (`soffice` / `libreoffice`) | 2-й проход расчёта страниц оглавления и `--pdf` | Рекомендуется (без него возможна сборка с `settings.two_pass_pdf: false` и `--no-lint`) |
| **Poppler** (`pdftotext`) | Чтение номеров страниц из промежуточного PDF | То же, что для LibreOffice |
| **Chromium / Google Chrome / Microsoft Edge** | Рендер цветных `.ansi` скриншотов в PNG (`ansi2png`) | Только если вставляете ANSI-вывод терминала |
| **Шрифты** (`Times New Roman` или `Liberation Serif`, моноширинный шрифт) | Точный расчёт переносов строк при пагинации в LibreOffice | Рекомендуется |

Генератор сам ищет `soffice` / `pdftotext` / `chrome` / `chromium` / `msedge` в стандартных путях Linux, macOS (`/Applications/*.app`) и Windows (`Program Files`, `AppData`, Scoop, Chocolatey). При нестандартном расположении можно задать переменные окружения:

- `SAFU_LIBREOFFICE_BIN` — путь к `soffice` / `soffice.exe`
- `SAFU_PDFTOTEXT_BIN` — путь к `pdftotext` / `pdftotext.exe`
- `SAFU_BROWSER_BIN` — путь к `chromium` / `chrome.exe` / `msedge.exe`
- `SAFU_DOCGEN_BIN` — путь к бинарнику `safu-docgen` для скриптов навыка

---

## Полное развёртывание (Linux, macOS, Windows)

### Быстрый способ через `Makefile` (1 команда)

[Makefile](./Makefile) сам определяет ОС (Linux `pacman`/`apt`/`dnf`, macOS `brew`, Windows `winget`/`scoop`), подтягивает системные зависимости, создаёт `.venv`, ставит пакет, копирует навык агентам, создаёт профиль студента и запускает тесты:

```bash
mkdir -p ~/Projects && cd ~/Projects
git clone https://github.com/kanef1/narfu_sto.git safu-docgen
cd safu-docgen

# Полная установка «под ключ» (системные утилиты + .venv + навыки + профиль + тесты):
make setup
```

Если вы работаете **только в Microsoft Word** и не хотите устанавливать LibreOffice/Poppler/Chromium, используйте минимальную установку:

```bash
make setup-min
```
*(В этом режиме собирайте документы с `settings.two_pass_pdf: false` и `--no-lint`, а в Word обновляйте оглавление через `Ctrl+A` → `F9`.)*

> **На Windows** удобнее всего запускать `make` из **Git Bash** (идёт вместе с Git for Windows) или поставить Make одной командой: `winget install ezwinports.make` / `scoop install make`.

#### Основные команды `Makefile`

| Команда | Что делает |
|---|---|
| `make help` | Показывает список всех целей |
| `make setup` | Полная развёртка (`deps` + `install` + `skills` + `profile` + `test`) |
| `make setup-min` | Только Python/`.venv` + навыки + профиль (без LibreOffice/Poppler) |
| `make deps` | Ставит системные утилиты (Python, LibreOffice, Poppler, браузер, шрифты) |
| `make install` | Создаёт `.venv` и ставит `safu-docgen` + `pytest` (`-e ".[dev]"`) |
| `make skills` | Ставит навык в `~/.agents/skills/` (Antigravity/Codex) и `~/.claude/skills/` (Claude Code) |
| `make profile` | Создаёт `profile.yaml`, если его ещё нет (`profile-force` перезаписывает) |
| `make test` | Прогоняет автотесты (`pytest -v`) |
| `make sample` | Собирает демо-РГР в `_verify/rgr_sample.docx` |
| `make build SPEC=report.yaml OUT=Out.docx` | Собирает работу из YAML/JSON |
| `make check FILE=Out.docx` | Проверяет готовый `.docx` по СТО 2026 |
| `make clean` | Удаляет временные файлы (`distclean` удаляет ещё и `.venv`) |

---

### Ручная установка (если без `make`)

#### 1. Linux

**Системные зависимости:**

*Arch Linux / Manjaro / Omarchy:*
```bash
sudo pacman -S --needed git python libreoffice-fresh poppler chromium ttf-liberation
```

*Ubuntu / Debian:*
```bash
sudo apt update
sudo apt install -y git python3 python3-venv python3-pip libreoffice poppler-utils chromium fonts-liberation
```

*Fedora:*
```bash
sudo dnf install -y git python3 libreoffice poppler-utils chromium liberation-fonts
```

**Установка `safu-docgen`:**

```bash
mkdir -p ~/Projects && cd ~/Projects
git clone https://github.com/kanef1/narfu_sto.git safu-docgen
cd safu-docgen

python3 -m venv .venv
.venv/bin/pip install --upgrade pip
.venv/bin/pip install -e ".[dev]"

# Проверка и создание профиля студента
.venv/bin/safu-docgen init-profile
```

*(Опционально — чтобы `safu-docgen` вызывался без пути `.venv/bin/` из любой папки:)*
```bash
mkdir -p ~/.local/bin
ln -sf ~/Projects/safu-docgen/.venv/bin/safu-docgen ~/.local/bin/safu-docgen
```

---

#### 2. macOS (Apple Silicon / Intel)

**Системные зависимости через [Homebrew](https://brew.sh/):**

```bash
brew install git python poppler
brew install --cask libreoffice
# Установите Google Chrome (если ещё не установлен) или Chromium:
brew install --cask google-chrome
```

> На macOS `safu-docgen` автоматически находит `/Applications/LibreOffice.app/Contents/MacOS/soffice`, `/opt/homebrew/bin/pdftotext` и `/Applications/Google Chrome.app/Contents/MacOS/Google Chrome` — добавлять их вручную в `PATH` не требуется.

**Установка `safu-docgen`:**

```bash
mkdir -p ~/Projects && cd ~/Projects
git clone https://github.com/kanef1/narfu_sto.git safu-docgen
cd safu-docgen

python3 -m venv .venv
.venv/bin/pip install --upgrade pip
.venv/bin/pip install -e ".[dev]"

# Проверка и создание профиля студента
.venv/bin/safu-docgen init-profile
```

*(Опционально — ссылка в PATH:)*
```bash
mkdir -p ~/.local/bin
ln -sf ~/Projects/safu-docgen/.venv/bin/safu-docgen ~/.local/bin/safu-docgen
# Убедитесь, что ~/.local/bin есть в ~/.zshrc
```

---

#### 3. Windows 10 / 11 (PowerShell)

**Системные зависимости:**

Установите [Python 3.10+](https://www.python.org/downloads/) (при установке отметьте **Add python.exe to PATH**), [Git](https://git-scm.com/), [LibreOffice](https://www.libreoffice.org/) и Poppler:

```powershell
# Через winget (встроен в Windows 10/11):
winget install -e --id Git.Git
winget install -e --id Python.Python.3.12
winget install -e --id TheDocumentFoundation.LibreOffice

# Poppler (pdftotext.exe) проще всего поставить через Scoop или Chocolatey:
# Вариант 1 (Scoop):
scoop install poppler
# Вариант 2 (Chocolatey):
choco install poppler -y
```

> Отдельный Chromium на Windows обычно **не нужен** — `safu-docgen` автоматически находит встроенный **Microsoft Edge** (`msedge.exe`) или Google Chrome, а также стандартные пути `C:\Program Files\LibreOffice\program\soffice.exe` и `scoop/shims/pdftotext.exe`.
> Если Poppler распакован вручную (например, с GitHub `poppler-windows`), укажите путь к `pdftotext.exe` в переменной среды `SAFU_PDFTOTEXT_BIN` или добавьте папку `Library\bin` в `PATH`.

**Установка `safu-docgen`:**

```powershell
New-Item -ItemType Directory -Force "$HOME\Projects" | Out-Null
Set-Location "$HOME\Projects"
git clone https://github.com/kanef1/narfu_sto.git safu-docgen
Set-Location safu-docgen

py -m venv .venv
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\pip.exe install -e ".[dev]"

# Создание профиля студента
.\.venv\Scripts\safu-docgen.exe init-profile
```

---

## Настройка профиля студента

Команда `make profile` (или `safu-docgen init-profile`) создаёт файл профиля с вашими постоянными реквизитами:
- **Linux / macOS:** `~/.config/safu-docgen/profile.yaml`
- **Windows:** `%USERPROFILE%\.config\safu-docgen\profile.yaml`

Заполните его один раз:
```yaml
title_page:
  institute: Высшая школа информационных технологий и автоматизированных систем
  student: Иванов Иван Иванович
  direction: 09.03.02 Информационные системы и технологии
  profile: Прикладная информатика
  course: '3'
  group: '352412'
  city: Архангельск
settings:
  font_name: Times New Roman
  font_size_pt: 12
  line_spacing: 1.5
  margin_left_cm: 3.0
  margin_right_cm: 1.5
  margin_top_cm: 2.0
  margin_bottom_cm: 2.0
```
После этого при создании новой работы достаточно указать только тип, тему, дисциплину, руководителя и содержимое.

---

## Использование с ИИ-агентами

Репозиторий сразу готов для мультиагентной работы: в корне лежат [AGENTS.md](./AGENTS.md), [CLAUDE.md](./CLAUDE.md) и полный навык [skills/safu-docgen/](./skills/safu-docgen/).

### Совместимость по агентам

| Агент / среда | Как работает с `safu-docgen` | Как подключить |
|---|---|---|
| **Antigravity (`agy`)** | Полный цикл: читает методички/PDF/код, сам вызывает CLI и проверяет линтером | Скопировать `skills/safu-docgen` в `~/.agents/skills/safu-docgen` (Linux/macOS) или `%USERPROFILE%\.agents\skills\safu-docgen` (Windows) |
| **OpenAI Codex CLI** | Полный цикл: автоматически читает `AGENTS.md` и навыки `~/.agents/skills/` | Запускать внутри папки репозитория или скопировать `skills/safu-docgen` в `~/.agents/skills/safu-docgen` |
| **Claude Code** | Полный цикл: автоматически читает `CLAUDE.md` и локальные/глобальные навыки | Запускать в папке проекта или скопировать `skills/safu-docgen` в `~/.claude/skills/safu-docgen` |
| **Веб-чаты (Grok, ChatGPT, Claude web)** | Частичный (у браузера нет доступа к вашему ПК и LibreOffice): генерирует `report.yaml`, а сборку запускаете вы локально | Загрузить в чат файлы из `skills/safu-docgen/references/` (`yaml_schema.md`, `cto_2026_rules.md`) + задание, получить `report.yaml` и выполнить `safu-docgen build report.yaml` |

### Установка глобального навыка для Antigravity / Codex / Claude Code

**Linux / macOS:**
```bash
mkdir -p ~/.agents/skills
cp -r ~/Projects/safu-docgen/skills/safu-docgen ~/.agents/skills/safu-docgen
chmod +x ~/.agents/skills/safu-docgen/scripts/run.sh

# Если пользуетесь Claude Code:
mkdir -p ~/.claude/skills
cp -r ~/Projects/safu-docgen/skills/safu-docgen ~/.claude/skills/safu-docgen
```

**Windows (PowerShell):**
```powershell
New-Item -ItemType Directory -Force "$HOME\.agents\skills" | Out-Null
Copy-Item -Recurse -Force "$HOME\Projects\safu-docgen\skills\safu-docgen" "$HOME\.agents\skills\safu-docgen"

# Если пользуетесь Claude Code:
New-Item -ItemType Directory -Force "$HOME\.claude\skills" | Out-Null
Copy-Item -Recurse -Force "$HOME\Projects\safu-docgen\skills\safu-docgen" "$HOME\.claude\skills\safu-docgen"
```

### Пример запроса к агенту

> «Напиши курсовую работу по дисциплине "Базы данных", тема — "...", руководитель — к. тех. н., доцент Петров И.И. Файл индивидуального задания лежит в `task.pdf`, исходники проекта — в `src/`. Выгрузи задание в нативный блок Word и собери только `.docx` по СТО САФУ 2026.»

---

## Ручной запуск из командной строки (CLI)

Примеры команд (на Windows замените `.venv/bin/safu-docgen` на `.venv\Scripts\safu-docgen.exe`):

```bash
# Собрать .docx из YAML/JSON (с двухпроходным расчётом страниц и проверкой СТО)
.venv/bin/safu-docgen build examples/rgr_sample.yaml -o RGR_Output.docx

# Собрать .docx + .pdf для визуальной проверки
.venv/bin/safu-docgen build examples/coursework_sample.yaml -o Coursework.docx --pdf

# Быстрая сборка без LibreOffice (страницы оглавления обновляются вручную в Word: Ctrl+A -> F9)
.venv/bin/safu-docgen build report.yaml -o Output.docx --no-lint

# Проверить любой готовый .docx на соответствие СТО 2026
.venv/bin/safu-docgen check Output.docx
.venv/bin/safu-docgen check Output.docx --pdf

# Конвертировать .ansi-вывод терминала (или папку с .ansi) в PNG 300 DPI
.venv/bin/safu-docgen ansi2png capture.ansi -o screenshot.png
```

---

## Структура репозитория

```text
safu-docgen/
├── Makefile                    # Авторазвёртка (make setup / make setup-min / make test)
├── AGENTS.md                   # Инструкция для Codex CLI / Antigravity
├── CLAUDE.md                   # Инструкция для Claude Code
├── README.md                   # Документация и развёртывание
├── pyproject.toml              # Конфигурация пакета и pytest
├── docs/
│   └── CTO_2026.pdf            # Официальный стандарт СТО САФУ 2026 (первоисточник для агентов)
├── examples/                   # Примеры YAML-спецификаций (РГР, курсовая)
├── skills/safu-docgen/         # Переносимый пакет навыка и правил СТО 2026
│   ├── SKILL.md
│   ├── references/
│   │   ├── cto_2026_rules.md
│   │   └── yaml_schema.md
│   └── scripts/
│       ├── run.sh              # Лаунчер для Linux / macOS
│       └── run.ps1             # Лаунчер для Windows PowerShell
├── src/safu_docgen/
│   ├── cli.py                  # Команды build, check, ansi2png, init-profile
│   ├── schema.py               # Нормализация YAML/JSON и загрузка profile.yaml
│   ├── platform_tools.py       # Поиск LibreOffice, Poppler, Chrome/Edge на 3 ОС
│   ├── builder.py              # Двухпроходный сборщик .docx
│   ├── title_pages.py          # Титульные листы по Приложению Б СТО 2026
│   ├── front_back.py           # Задание, реферат, содержание, источники, приложения
│   ├── ooxml.py                # Низкоуровневый XML (поля WORD, рамки, межстрочный интервал)
│   ├── ansi_render.py          # Рендер ANSI-вывода терминала в PNG 300 DPI
│   └── linter.py               # Автопроверка СТО 2026
└── tests/                      # Автотесты pytest
```

---

## Тестирование

```bash
# Linux / macOS
.venv/bin/pip install pytest
.venv/bin/pytest -v

# Windows PowerShell
.\.venv\Scripts\pip.exe install pytest
.\.venv\Scripts\pytest.exe -v
```
