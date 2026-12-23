# Leo Godnik Sheets Skill для Hermes Agent

Красивые живые таблицы `.xlsx` для Google Таблиц и Excel: формулы, диаграммы, 12 готовых стилей или свой
стиль по образцу. Можно оформить и готовую таблицу, не меняя данных и формул.

## Установка

```
hermes skills install leogodnik/leo-godnik-sheets-skill/skills/leo-godnik-sheets-skill
```

Hermes скопирует папку навыка целиком. Нужен Python 3 и модуль `openpyxl` (навык подскажет, как его поставить).

Hermes проверит навык и спросит, ставить ли его: ответьте `y`.

Поставить заново поверх уже установленного навыка: сначала удалите его командой
`hermes skills uninstall leo-godnik-sheets-skill`, затем повторите команду установки.
Сохранённый стиль при этом остаётся.

## Как пользоваться

Напишите боту «сделай таблицу». Он спросит по одному: стиль, нужны ли диаграммы, где открывать таблицу.
Готовый файл придёт в чат документом.

Сохранённый стиль лежит в `~/.hermes/leo-sheets/style.json`. Другое место можно задать настройкой
`skills.config.leo_sheets.style_path` в `config.yaml`.

## Другие сервисы

Навык для Claude, ChatGPT и Kimi Code (архивы и инструкция по установке):
https://leogodnik.me/materials/podarok-skill-tablic

## Как собрана папка

`skills/leo-godnik-sheets-skill/` содержит `SKILL.md` для Hermes и те же `scripts/`, `references/`, `assets/`,
что в сборках для Claude, ChatGPT и Kimi Code.
