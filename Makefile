.DEFAULT_GOAL := help

ifeq ($(OS),Windows_NT)
	UNAME_S := Windows
	HOME ?= $(subst \,/,$(USERPROFILE))
	VENV_BIN := .venv/Scripts
	EXE := .exe
	PYTHON_SYS ?= python
	SUDO :=
else
	UNAME_S := $(shell uname -s)
	VENV_BIN := .venv/bin
	EXE :=
	PYTHON_SYS ?= python3
	SUDO := $(shell [ "$$(id -u)" -eq 0 ] && echo "" || echo "sudo")
endif

PYTHON := $(VENV_BIN)/python$(EXE)
PIP := $(VENV_BIN)/pip$(EXE)
PYTEST := $(VENV_BIN)/pytest$(EXE)
SAFU_BIN := $(VENV_BIN)/safu-docgen$(EXE)
PROFILE_FILE := $(HOME)/.config/safu-docgen/profile.yaml
AGENTS_SKILL_DIR := $(HOME)/.agents/skills/safu-docgen
CLAUDE_SKILL_DIR := $(HOME)/.claude/skills/safu-docgen

.PHONY: help setup setup-min deps install skills profile profile-force test sample build check clean distclean

help: ## Показать список команд
	@echo "Доступные цели Makefile ($(UNAME_S)):"
	@echo "  make setup          - Полная развёртка (deps + install + skills + profile + test)"
	@echo "  make setup-min      - Минимальная развёртка (только Python/.venv + skills + profile, для MS Word)"
	@echo "  make deps           - Установить системные пакеты (LibreOffice, Poppler, Chromium/Chrome, шрифты)"
	@echo "  make install        - Создать .venv и установить safu-docgen + pytest"
	@echo "  make skills         - Установить навык в ~/.agents/skills и ~/.claude/skills"
	@echo "  make profile        - Создать ~/.config/safu-docgen/profile.yaml (если ещё не создан)"
	@echo "  make profile-force  - Перезаписать ~/.config/safu-docgen/profile.yaml по умолчанию"
	@echo "  make test           - Запустить автотесты pytest"
	@echo "  make sample         - Собрать тестовый пример в _verify/rgr_sample.docx"
	@echo "  make build SPEC=... - Собрать указанный YAML/JSON (опционально OUT=...)"
	@echo "  make check FILE=... - Проверить .docx на соответствие СТО 2026"
	@echo "  make clean          - Удалить временные файлы (_verify, __pycache__, .pytest_cache)"
	@echo "  make distclean      - Удалить временные файлы и .venv"

setup: deps install skills profile test ## Полная установка «под ключ»

setup-min: install skills profile ## Установка без LibreOffice/Poppler/Chromium (режим MS Word)

deps: ## Установить системные зависимости для текущей ОС
ifeq ($(UNAME_S),Linux)
	@if command -v pacman >/dev/null 2>&1; then \
		$(SUDO) pacman -S --needed --noconfirm python libreoffice-fresh poppler chromium ttf-liberation; \
	elif command -v apt-get >/dev/null 2>&1; then \
		$(SUDO) apt-get update && $(SUDO) apt-get install -y python3 python3-venv python3-pip libreoffice poppler-utils chromium fonts-liberation; \
	elif command -v dnf >/dev/null 2>&1; then \
		$(SUDO) dnf install -y python3 libreoffice poppler-utils chromium liberation-fonts; \
	else \
		echo "Неизвестный пакетный менеджер Linux. Установите вручную: python3, libreoffice, poppler, chromium, liberation-fonts."; \
		exit 1; \
	fi
else ifeq ($(UNAME_S),Darwin)
	@command -v brew >/dev/null 2>&1 || { echo "Сначала установите Homebrew: https://brew.sh"; exit 1; }
	brew install python poppler
	brew install --cask libreoffice
	@if [ ! -d "/Applications/Google Chrome.app" ] && [ ! -d "/Applications/Chromium.app" ]; then \
		brew install --cask google-chrome; \
	fi
else ifeq ($(UNAME_S),Windows)
	powershell -NoProfile -Command '\
		if (-not (Get-Command winget -ErrorAction SilentlyContinue)) { Write-Error "Не найден winget. Установите зависимости вручную (см. README.md)."; exit 1 } \
		if (-not (Get-Command python -ErrorAction SilentlyContinue) -and -not (Get-Command py -ErrorAction SilentlyContinue)) { winget install -e --id Python.Python.3.12 --accept-package-agreements --accept-source-agreements } \
		winget install -e --id TheDocumentFoundation.LibreOffice --accept-package-agreements --accept-source-agreements; \
		if (Get-Command scoop -ErrorAction SilentlyContinue) { scoop install poppler } \
		elseif (Get-Command choco -ErrorAction SilentlyContinue) { choco install poppler -y } \
		else { Write-Warning "Poppler (pdftotext.exe) не установлен автоматически: поставьте scoop (`scoop install poppler`) или укажите SAFU_PDFTOTEXT_BIN." }'
else
	@echo "Неподдерживаемая ОС: $(UNAME_S)"
	@exit 1
endif

install: ## Создать .venv и установить пакет в editable-режиме
	@if [ ! -f "$(PYTHON)" ]; then \
		$(PYTHON_SYS) -m venv .venv; \
	fi
	"$(PYTHON)" -m pip install --upgrade pip
	"$(PIP)" install -e ".[dev]"

skills: ## Скопировать навык для Antigravity, Codex CLI и Claude Code
	rm -rf "$(AGENTS_SKILL_DIR)" "$(CLAUDE_SKILL_DIR)"
	mkdir -p "$(dir $(AGENTS_SKILL_DIR))" "$(dir $(CLAUDE_SKILL_DIR))"
	cp -r skills/safu-docgen "$(AGENTS_SKILL_DIR)"
	cp -r skills/safu-docgen "$(CLAUDE_SKILL_DIR)"
	chmod +x "$(AGENTS_SKILL_DIR)/scripts/run.sh" "$(CLAUDE_SKILL_DIR)/scripts/run.sh"

profile: ## Создать профиль студента, если он ещё отсутствует
	@if [ ! -f "$(PROFILE_FILE)" ]; then \
		"$(SAFU_BIN)" init-profile; \
	else \
		echo "[SKIP] Профиль уже существует: $(PROFILE_FILE)"; \
	fi

profile-force: ## Пересоздать профиль студента со значениями по умолчанию
	"$(SAFU_BIN)" init-profile

test: ## Запустить pytest
	"$(PYTEST)" -v

sample: ## Собрать демонстрационную РГР в _verify/rgr_sample.docx
	mkdir -p _verify
	"$(SAFU_BIN)" build examples/rgr_sample.yaml -o _verify/rgr_sample.docx

build: ## Собрать спецификацию: make build SPEC=report.yaml [OUT=Output.docx]
	@test -n "$(SPEC)" || { echo "Укажите SPEC=путь/к/файлу.yaml"; exit 1; }
	@if [ -n "$(OUT)" ]; then \
		"$(SAFU_BIN)" build "$(SPEC)" -o "$(OUT)"; \
	else \
		"$(SAFU_BIN)" build "$(SPEC)"; \
	fi

check: ## Проверить .docx: make check FILE=Output.docx
	@test -n "$(FILE)" || { echo "Укажите FILE=путь/к/документу.docx"; exit 1; }
	"$(SAFU_BIN)" check "$(FILE)"

clean: ## Очистить кэши и временные файлы
	rm -rf _verify .pytest_cache .safu_cache build dist
	find . -type d -name "__pycache__" -exec rm -rf {} + 2>/dev/null || true

distclean: clean ## Полная очистка включая .venv
	rm -rf .venv src/*.egg-info
