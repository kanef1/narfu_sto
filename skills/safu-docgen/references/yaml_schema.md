# Схема входного YAML-файла `safu-docgen`

```yaml
work_type: rgr  # rgr | coursework | course_project | lab | practice

settings:        # опционально: по умолчанию Times New Roman, 14 пт, интервал 1.5
  font_size_pt: 14

title_page:
  # Данные студента, ВШ, направления, группы, курса автоматически берутся из ~/.config/safu-docgen/profile.yaml
  discipline_label: "По модулю"   # По дисциплине / По модулю / По междисциплинарному курсу
  discipline: "Название предмета"
  topic: "Тема работы"
  supervisor: "Фамилия Имя Отчество, должность"
  year: 2026
  # Для practice: practice_kind, practice_type, practice_base, practice_dates

assignment_sheet:
  enabled: true
  mode: native   # ВСЕГДА native, кроме явного запроса пользователя на скан-копию (image)
  variant: "Вариант № 1"
  source_data:   # словарь ключ: значение (рендерится таблицей) ИЛИ список строк ИЛИ строка
    "Параметр": "Значение"
  tasks:
    - "Задача 1"
    - "Задача 2"
  date_issued: "01.10.2026"
  date_due: "08.12.2026"

review_sheet: true  # Лист для замечаний
toc: true           # Оглавление

abstract:           # Опционально (реферат/аннотация)
  title: "Реферат"
  keywords: ["ключевое1", "ключевое2"]
  text:
    - "Абзац 1..."

normative_refs:
  items:
    - "СТО САФУ. ..."

abbreviations:
  items:
    - term: "API"
      definition: "программный интерфейс приложения"

introduction:
  - "Текст введения..."

sections:
  - title: "Название раздела 1"
    blocks:
      - "Обычный абзац (строка)"
      - type: paragraph
        text: "Жирный абзац"
        bold: true
      - type: list
        style: dash    # dash | letter | number
        items:
          - "элемент списка;"
          - text: "элемент с вложенным списком:"
            subitems: ["подпункт 1;", "подпункт 2."]
      - type: table
        caption: "Название таблицы"
        headers: ["Колонка 1", "Колонка 2"]
        rows:
          - ["Значение 1", "Значение 2"]
        units: "В мм"         # опционально
        note: "Примечание"    # опционально
      - type: figure             # рисунки и скриншоты всегда вставляются без рамки
        path: "images/pic.png"   # либо ansi_path: "cap.ansi", либо ansi_text: "..."
        caption: "Подпись рисунка"
        legend: ["a – элемент 1; b – элемент 2"]
      - type: listing
        caption: "Название листинга"
        language: "python"
        code: |
          print("hello")
      - type: formula
        formula: "y = k × x + b"
        where:
          - symbol: "k"
            text: "угловой коэффициент"
    subsections:
      - title: "Название подраздела 1.1"
        blocks: ["..."]

conclusion:
  - "Текст заключения..."

bibliography:
  sort: alphabetical
  items:
    - type: web        # web | book | article
      title: "Заглавие"
      publisher: "Организация"
      url: "https://..."
      accessed: "08.12.2026"
    - type: book
      author: "Фамилия, И. О."
      title: "Название книги"
      city: "Москва"
      publisher: "Издательство"
      year: 2025
      pages: 200

appendices:
  - status: "обязательное"
    title: "Название приложения"
    blocks: ["..."]

independence_declaration:
  enabled: false
  delivery: "загружен на платформу Sakai"
```
