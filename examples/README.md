# Эталонный пример: ведомость щитов (по мотивам `uzvmodeltoxlsx`)

| Файл | Назначение |
| :--- | :--- |
| `templates/panel-report.xlsx` | Эталонный шаблон с тегами (листы данных, расчетов и служебные листы `*SET`). |
| `data/panel-report.json` | Данные в JSON: `variables` (скалярные переменные) и `tables` (массивы строк). |
| `data/panel-report.xml` | Те же таблицы как `DataSet.WriteXml(..., XmlWriteMode.WriteSchema)` — с типами колонок. |
| `AncadXlsx.Example/` | Консольная программа: рендеринг шаблона, вывод отчета, обратное чтение результата в `DataSet`. |

## Запуск

```bash
dotnet run --project examples/AncadXlsx.Example -c Release                 # JSON-данные
dotnet run --project examples/AncadXlsx.Example -c Release -- --data examples/data/panel-report.xml
dotnet run --project examples/AncadXlsx.Example -c Release -- --strict     # код 1 при наличии предупреждений
dotnet run --project examples/AncadXlsx.Example -c Release -- --dump examples/output/panel-report_ЭМ-2025-01.xlsx
```

Результат: `examples/output/panel-report_ЭМ-2025-01.xlsx` (суффикс `_{{ProjectCode}}` задан в `<workbook>SET`;
папка `output/` не хранится в git). Пример вывода:

```text
Generated sheets:  4
Inserted rows:     23
Formulas computed: True
Warnings:          0
```

Ключи: `--template`, `--data`, `--output`, `--dump`, `--strict`, `--create-template` (пересоздать шаблон из
`TemplateBuilder.cs`), `--create-data` (пересоздать JSON/XML из `SampleData.cs`), `--help`.

## Данные

* `Settings` (1 строка) — `Object`, `Author`, `Organization` → `{{Settings.Author}}` и т.п.
* `Panels` — щиты: `NMO_Name`, `Room`, `Voltage`, `DemandFactor`.
* `Devices` — электроприемники: `Panel`, `Name`, `Qty`, `Power`, `CosPhi`, `Note`.
* `Cables` — кабели: `Mark`, `From`, `To`, `Type`, `Length`.
* Переменные: `ProjectName`, `ProjectCode`, `ReportDate`.

## Листы шаблона

| Лист | Что демонстрирует |
| :--- | :--- |
| `Титул` | Скалярные подстановки `{{ProjectName}}`, `{{Settings.Object}}`, дата с форматом ячейки; формулы-ссылки на другие листы (`=COUNTA(Щиты!C4:C4)`, `=Щиты!G5`, `='<all>Кабельный_журнал'!F5`), которые сдвигаются при вставке строк и переписываются при клонировании. |
| `Щиты` | `<zquery source="Panels" sort="NMO_Name" hideTags="true">`, нумерация `={index}`, `SUMIF` по листу «Устройства», итог `=SUM(G4:G4)`, растягиваемый до всех строк. |
| `Устройства` | `<zquery source="Devices" sort="Panel, Name">`, формула строки `=E{row}*F{row}`, пустые значения (`DBNull`) → пустые ячейки. |
| `<panel>SET` + `<panel>Расчет` | Режим итерации: для каждой строки `Panels` создается лист `ЩО-1Расчет`, … с `{{CurrentPanel.Room}}`, выборкой `filter="Panel = '{key}'"` и расчетом нагрузок (`SUM`, `SUMPRODUCT`, `ROUND`, `SQRT`). |
| `<all>SET` + `<all>Кабельный_журнал` | Одиночный режим: лист копируется как `Кабельный_журнал`, ссылка с титула переписывается на копию. |
| `<workbook>SET` | `suffix`, `delete` эталонных листов по маске `<panel>*`, `<all>*`, `hide` самого листа настроек, `recalculate`. |

Подробное описание тегов — [docs/template-syntax.md](../docs/template-syntax.md).
Тест `tests/AncadXlsx.Tests/ExampleTemplateTests.cs` рендерит этот шаблон и проверяет вычисленные значения.
