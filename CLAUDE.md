# CLAUDE.md — Инструкция для Claude Code

При работе с учебными и научными документами САФУ следуйте регламенту из [AGENTS.md](./AGENTS.md) и используйте навык [skills/safu-docgen/SKILL.md](./skills/safu-docgen/SKILL.md).

Краткий цикл:
1. Извлеките требования, код, логи и задание пользователя (индивидуальное задание всегда адаптируйте в нативный Word через `assignment_sheet.mode: native`, если явно не запрошен скан с подписью).
2. Составьте YAML-спецификацию по [skills/safu-docgen/references/yaml_schema.md](./skills/safu-docgen/references/yaml_schema.md) и правилам [skills/safu-docgen/references/cto_2026_rules.md](./skills/safu-docgen/references/cto_2026_rules.md). При любых спорных или нестандартных требованиях обязательно сверяйтесь с официальным стандартом [docs/CTO_2026.pdf](./docs/CTO_2026.pdf).
3. Соберите `.docx`:
   - Linux / macOS: `.venv/bin/safu-docgen build report.yaml -o Output.docx` (или глобально `safu-docgen build ...`)
   - Windows: `.venv\Scripts\safu-docgen.exe build report.yaml -o Output.docx` (или `safu-docgen build ...`)
4. Убедитесь, что `[LINT] Проверка СТО 2026 пройдена без ошибок` выведено без ошибок.
