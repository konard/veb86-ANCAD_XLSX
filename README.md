# ANCAD_XLSX

Импорт и экспорт данных из информационной модели в XLSX.

**AncadXlsx.Core** — легкая автономная библиотека для `.NET Framework 4.8` и `.NET 8`, которая:

* формирует многолистовые отчеты `.xlsx` по шаблонам Excel с тегами разметки
  (`<workbook>SET`, `<tag>SET`, `<zquery …>…</zquery>`, `{{Переменная}}`) — развитие идей модуля
  `uzvmodeltoxlsx` из ZCAD;
* вычисляет формулы Excel в памяти (без Microsoft Excel) и сохраняет посчитанные значения в файл;
* читает листы и «умные» таблицы `.xlsx` обратно в `DataSet` / `DataTable` с приведением типов.

Библиотека не зависит от AutoCAD, WPF, WinForms и COM/Interop — единственная зависимость
[ClosedXML](https://github.com/ClosedXML/ClosedXML) (MIT).

Полное техническое задание — [TZ.md](TZ.md), синтаксис шаблонов — [docs/template-syntax.md](docs/template-syntax.md),
эталонный пример — [examples/](examples/README.md).

## Сборка и тесты

Требуется .NET SDK 8 или новее (на Windows для `net48` — Developer Pack 4.8, обычно уже установлен вместе с Visual Studio).

```bash
dotnet build -c Release
dotnet test -c Release            # net8.0; на Windows дополнительно net48
dotnet pack src/AncadXlsx.Core -c Release -o artifacts
```

Чтобы создать выпуск, обновите `<Version>` в [Directory.Build.props](Directory.Build.props) и отправьте изменение
в основную ветку. После тестов и проверки архива на Windows процесс
[CI](.github/workflows/ci.yml) создаст тег `v<версия>` на проверенном коммите и опубликует выпуск этой версии.
Повторные коммиты с уже выпущенной версией не создают новый выпуск. Отправка тега `v*` также запускает
публикацию, используя версию из тега. Процесс CI можно запустить вручную на основной ветке или теге.

В [GitHub Releases](https://github.com/veb86/ANCAD_XLSX/releases) выкладываются архив ручной установки AutoCAD,
DLL библиотеки и пакеты NuGet для `net48` и `net8.0`. Пакет `AncadXlsx.Core` также публикуется в GitHub Packages.

## Ручная установка в AutoCAD 2020–2027

Скачайте архив `ANCAD_XLSX-manual-install-v<версия>.zip` из [GitHub Releases](https://github.com/veb86/ANCAD_XLSX/releases)
и скопируйте папку `ANCAD_XLSX.bundle` в `%APPDATA%\Autodesk\ApplicationPlugins`.
Установка в профиль пользователя не требует прав администратора. AutoCAD загружает пакет при запуске.
В открытом чертеже выполните `ANCADXLSXCHECK` и убедитесь, что появилось сообщение `ANCAD_XLSX: OK`.
Требования к Windows и .NET Framework, настройки доверенного расположения, обновление и удаление
описаны в [INSTALL.md](packaging/autocad/INSTALL.md), который также входит в архив.

## Выгрузка XDATA из AutoCAD

1. Введите `ANCADXLSXEXPORT` в командной строке открытого чертежа.
2. Выберите `Selected` и выделите примитивы или выберите `All` для обхода модели и всех листов чертежа.
3. Откройте шаблон `.xlsx`, затем выберите имя готового отчёта. Плагин предложит имя чертежа и суффикс шаблона.
   Предупреждения о данных и формулах выводятся в командную строку.

В таблице `Entities` каждая строка представляет примитив с XDATA. В строке шаблона
`<zquery source="Entities">` справа от открывающего тега укажите идентификаторы параметров
[acadPaletteSetXDATA](https://github.com/veb86/acadPaletteSetXDATA). Готовый шаблон и сценарий заполнения чертежа
описаны в [examples/](examples/README.md#выгрузка-xdata-из-autocad).
Для `BobrovXDATA` v2 экспорт читает схему из `NOD/VELEC` и дополняет параметры назначенного
`TEMPLATE`: сохранённое значение → умолчание шаблона → умолчание параметра. Поэтому `SYSTEMTYPE`,
`DeviceType` и другие умолчания доступны даже без соответствующих пар в XDATA примитива.
[Пример с умолчаниями](examples/README.md#умолчания-схемы-и-шаблона) использует схему из задачи #7.

Имена таблиц для `Table` и `Repeat` приведены в [описании XDATA в шаблонах](docs/template-syntax.md#данные-xdata-из-autocad).

## Быстрый старт: экспорт по шаблону

```csharp
using System.Data;
using AncadXlsx.Core;

var data = new DataSet();
var devices = data.Tables.Add("Devices");
devices.Columns.Add("NMO_Name", typeof(string));
devices.Columns.Add("Power", typeof(double));
devices.Rows.Add("Светильник", 0.036);
devices.Rows.Add("Розетка", 0.3);

IXlsxTemplateEngine engine = new XlsxTemplateEngine();
ExportReport report = engine.Render(new TemplateExportRequest
{
    TemplatePath = "template.xlsx",
    OutputPath = "result.xlsx",
    Data = data,
    Variables = new Dictionary<string, object?> { ["ProjectName"] = "Жилой дом", ["Date"] = DateTime.Today },
    RecalculateFormulas = true,     // по умолчанию; может быть переопределено ключом recalculate в <workbook>SET
});

Console.WriteLine(report.OutputFilePath);       // result_<suffix>.xlsx, если в <workbook>SET задан suffix
Console.WriteLine(report.GeneratedSheetsCount); // число листов, созданных по <tag>SET
Console.WriteLine(report.InsertedRowsCount);    // число строк, выведенных блоками zquery
foreach (var warning in report.Warnings)        // неизвестные таблицы/колонки, ошибки формул и т.п.
    Console.WriteLine(warning);
```

Шаблон (`template.xlsx`, лист «Спецификация»):

| | A | B | C | D |
|---|---|---|---|---|
| 1 | `{{ProjectName}}` | | | |
| 2 | | Наименование | Мощность | |
| 3 | `<zquery source="Devices" sort="NMO_Name">` | `NMO_Name` | `Power` | `</zquery>` |
| 4 | | Итого: | `=SUM(C3:C3)` | |

После рендеринга строки 3–4 содержат устройства (с нативным типом `double`), итог в строке 5 превращается
в `=SUM(C3:C4)` и уже посчитан (0,336). Этот пример проверяется тестом `tests/AncadXlsx.Tests/ReadmeTests.cs`.

Другие варианты вызова `XlsxTemplateEngine`:

* `Render(Stream template, Stream output, DataSet data, variables, recalculateFormulas, culture)` — работа с потоками
  (суффикс из `<workbook>SET` возвращается в `ExportReport.FileNameSuffix`);
* `RenderWorkbook(XLWorkbook workbook, DataSet data, …)` — обработка уже открытой книги ClosedXML в памяти;
* `TemplateExportRequest.Culture` — культура для форматирования текста в подстановках (по умолчанию текущая).

## Синтаксис шаблонов (кратко)

| Элемент | Назначение |
| :--- | :--- |
| Лист `<workbook>SET` | Колонка A — ключ, B — значение: `suffix`, `hide`, `delete` (имена листов, поддерживаются `*` и `?`), `recalculate`. |
| Лист `<tag>SET` | Клонирование эталонных листов, содержащих `<tag>` в имени. Без `source` — одиночный режим (`<all>Журнал` → `Журнал`), с `source="Panels" key="NMO_Name"` — по копии на каждую строку таблицы (`<panel>Расчет` → `ЩО-1Расчет`), включая замену `<panel>` в формулах всех листов. |
| `<zquery source="…" filter="…" sort="…" hideTags="true" onEmpty="delete\|clear">` … `</zquery>` | Вывод строк таблицы с копированием стилей, объединений и высоты строки; в ячейках — имена колонок, формулы (`=D{row}*E{row}`), текст с `{Column}`, `{index}`, `{key}`. |
| `{{Var}}`, `{{Table.Column}}`, `{{CurrentPanel.Column}}`, `{{Var:формат}}` | Скалярные подстановки из `Variables`, первой строки таблицы или текущего объекта клонирования. |

Значения записываются с нативным типом (`int`, `double`, `decimal`, `bool`, `DateTime`, `string`; `DBNull` → пустая ячейка),
перед сохранением выполняется `RecalculateAllFormulas()`. Подробно — [docs/template-syntax.md](docs/template-syntax.md).

## Обратный импорт: `.xlsx` → `DataSet`

```csharp
IXlsxDataReader reader = new XlsxDataReader();
DataSet ds = reader.ReadToDataSet("result.xlsx", new XlsxReadOptions
{
    Sheets = new[] { "Спецификация" },  // листы; если Sheets и Tables равны null — все видимые листы
    Tables = null,                      // имена «умных» таблиц Excel (ListObject)
    HeaderRowNumber = 2,                // строка заголовков (по умолчанию — первая занятая строка)
    FirstColumnNumber = 2,              // первая колонка диапазона (по умолчанию — первая занятая)
    RecalculateFormulas = true,         // пересчитать формулы перед чтением
    SkipEmptyRows = true,
    InferColumnTypes = true,            // double/bool/DateTime/TimeSpan, при смешанных значениях — string
    ColumnTypes = new Dictionary<string, Type> { ["Мощность"] = typeof(decimal) },
    IncludeHiddenSheets = false,
    Culture = CultureInfo.InvariantCulture, // для преобразования текста в ColumnTypes
});

foreach (var warning in XlsxDataReader.GetWarnings(ds))
    Console.WriteLine(warning);
```

* Каждый лист → `DataTable` с именем листа, каждая «умная» таблица → `DataTable` с именем таблицы.
* Первая строка диапазона — имена колонок (пустые имена заменяются на `ColumnN`, повторяющиеся — на `Имя_2`).
* Для формул читается вычисленное значение, пустые ячейки → `DBNull.Value`.
* Есть перегрузки `ReadToDataSet(Stream, …)` и `ReadToDataSet(IXLWorkbook, …)`.

## Диагностика

* `ExportReport.Warnings` и `XlsxDataReader.GetWarnings(dataSet)` — список предупреждений (неизвестная таблица в `source`,
  несуществующая колонка, ошибка в формуле или в `filter`/`sort`, недопустимое имя листа и т.д.).
  Предупреждения не прерывают генерацию.
* `AncadXlsxTrace.Source` — `System.Diagnostics.TraceSource` с подробной трассировкой (по умолчанию выключена):

```csharp
AncadXlsxTrace.Source.Switch.Level = SourceLevels.Verbose;
AncadXlsxTrace.Source.Listeners.Add(new ConsoleTraceListener());
```

## Ограничения

* Формулы вычисляет движок ClosedXML: поддерживаются распространенные функции (`SUM`, `SUMIF`, `SUMPRODUCT`, `COUNTIF`,
  `IF`, `ROUND`, `SQRT`, …). Если функция не поддерживается, в отчет добавляется предупреждение, а в файле
  включается полный пересчет при открытии (`fullCalcOnLoad`), поэтому Excel/LibreOffice досчитают значения сами.
* В режиме итерации `<panel>SET` ссылки на эталонный лист `<panel>…` с обычных листов не переписываются
  (неизвестно, на какую из копий ссылаться) — используйте `SUMIF` по листу данных или одиночный режим.

## Структура репозитория

```text
ANCAD_XLSX/
├── .github/workflows/       # CI: сборка, тесты, публикация NuGet и ZIP для AutoCAD
├── docs/                    # Синтаксис тегов шаблонов
├── examples/                # Эталонный шаблон .xlsx, данные JSON/XML, консольный пример
├── experiments/             # Проверки поведения ClosedXML и проверка архива AutoCAD
├── packaging/autocad/       # Манифест, инструкция и сборка архива ручной установки
├── src/AncadXlsx.AutoCAD/   # Точка входа AutoCAD 2020–2024
├── src/AncadXlsx.Core/      # Библиотека
├── tests/AncadXlsx.Tests/   # Unit-тесты (xUnit)
├── AncadXlsx.sln
├── Directory.Build.props
├── README.md
└── TZ.md
```

## Лицензия

[Unlicense](LICENSE) — общественное достояние.
