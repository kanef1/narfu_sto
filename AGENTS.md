# Инструкция для AI-агентов (`safu-docgen`)

Этот репозиторий генерирует учебные и научные работы САФУ (РГР, курсовые работы и проекты, отчёты по лабораторным работам и практике) в формате `.docx` строго по требованиям **СТО САФУ 2026**.

## Как работать с проектом

1. **Прочитайте навык и справочники** внутри репозитория:
   - [skills/safu-docgen/SKILL.md](./skills/safu-docgen/SKILL.md)
   - [skills/safu-docgen/references/yaml_schema.md](./skills/safu-docgen/references/yaml_schema.md)
   - [skills/safu-docgen/references/cto_2026_rules.md](./skills/safu-docgen/references/cto_2026_rules.md)

2. **Профиль студента**:
   - Генератор автоматически читает профиль из `~/.config/safu-docgen/profile.yaml` (Linux/macOS) или `%USERPROFILE%\.config\safu-docgen\profile.yaml` (Windows).
   - Спрашивайте у пользователя только недостающие реквизиты (`work_type`, дисциплина, тема, руководитель).

3. **Индивидуальное задание (`assignment_sheet`)**:
   - Если пользователь указал файл задания (PDF, DOCX, изображение/скриншот), извлеките из него формулировку цели, задач, исходных данных и варианта в **нативный текстовый блок Word** (`assignment_sheet.mode: native`).
   - Не вставляйте PDF/скан картинкой (`mode: image`), кроме случаев, когда пользователь явно попросил сохранить бланк с живой подписью или печатью.

4. **Сборка и проверка (Linux / macOS / Windows)**:
   - Сборка только `.docx`:
     `safu-docgen build report.yaml -o Output.docx`
   - Сборка + проверка линтером СТО 2026 происходят автоматически; дополнительно можно прогнать:
     `safu-docgen check Output.docx` (или `--pdf` для проверки вёрстки через LibreOffice).
   - Для вывода терминала передавайте `ansi_path` / `ansi_text` в блок `type: figure`, чтобы получить цветной скриншот 300 DPI.
   - Не оставляйте промежуточные `.pdf` и временные файлы в каталоге пользователя, если PDF не запрашивался.
