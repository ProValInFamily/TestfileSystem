# TestfileSistem — файловый менеджер с редактором документов

![.NET Framework](https://img.shields.io/badge/.NET%20Framework-4.8-512BD4?logo=dotnet&logoColor=white) ![C#](https://img.shields.io/badge/C%23-WPF-239120?logo=csharp&logoColor=white) ![WPF](https://img.shields.io/badge/UI-WPF-0078D4?logo=windows&logoColor=white) ![Open XML](https://img.shields.io/badge/DocumentFormat.OpenXml-3.5.1-2B579A?logo=microsoftoffice&logoColor=white) ![Word Interop](https://img.shields.io/badge/Word%20Interop-15.0-185ABD?logo=microsoftword&logoColor=white)

> Учебное WPF-приложение: просмотр дерева папок и файлов, чтение и редактирование текстовых файлов, документов Word (`.docx`) и таблиц Excel (`.xlsx`).

---

## Содержание

- [О проекте](#о-проекте)
- [Возможности](#возможности)
- [Технологический стек](#технологический-стек)
- [Архитектура](#архитектура)
- [Структура проекта](#структура-проекта)
- [Запуск](#запуск)
- [Известные ограничения](#известные-ограничения)
- [Автор](#автор)

---

## О проекте

**TestfileSistem** — настольное приложение для работы с файлами выбранной папки. Слева строится дерево каталогов с системными иконками, справа открывается содержимое файла:

- обычные текстовые файлы — в текстовом редакторе;
- `.docx` — текст документа Word с возможностью сохранения;
- `.xlsx` — таблицы по листам с редактированием ячеек и сохранением обратно в книгу.

Приложение также показывает статистику по тексту (символы, пробелы, слова, строки) и количество листов/строк/ячеек для Excel-файлов.

---

## Возможности

- **Выбор папки**
  - через диалог `FolderBrowserDialog` («Обзор…»);
  - автоматический поиск папки `testFolder` рядом с исполняемым файлом при старте (`ShowTreeLoad`).
- **Дерево файлов и папок**
  - рекурсивное построение (`BuildNode`), сортировка по имени;
  - системные иконки файлов и папок через `SHGetFileInfo` (`shell32.dll`, P/Invoke);
  - корректная обработка папок без прав доступа (`UnauthorizedAccessException`).
- **Просмотр и редактирование**
  - **текстовые файлы** — чтение в `EditorBox`, сохранение через `File.WriteAllText`;
  - **`.docx`** — чтение абзацев через `DocumentFormat.OpenXml` (`WordprocessingDocument`), сохранение через **Word Interop** (`Word.Application`, `SaveAs2`);
  - **`.xlsx`** — чтение всех листов в `DataTable` и отображение в `DataGrid` на отдельных вкладках; сохранение изменений обратно в книгу (`SpreadsheetDocument`, `SheetData`, `SharedStringTable`).
- **Статистика**
  - для текста: символы, пробелы, пробельные символы, слова, строки;
  - для Excel: количество листов, строк и ячеек.
- **Статусная строка** с результатом операций и понятными сообщениями об ошибках.

---

## Технологический стек

| Слой | Технологии |
|---|---|
| Язык | C# |
| Платформа | .NET Framework 4.8 |
| UI | WPF: `TreeView`, `DataGrid`, `TabControl`, `TextBox` |
| Диалоги | `System.Windows.Forms.FolderBrowserDialog`, `MessageBox` |
| Office (чтение/запись) | `DocumentFormat.OpenXml` 3.5.1 (Spreadsheet + Wordprocessing) |
| Word | `Microsoft.Office.Interop.Word` 15.0 (сохранение `.docx`) |
| Win32 | P/Invoke: `shell32.dll` (`SHGetFileInfo`), `user32.dll` (`DestroyIcon`) |
| Среда | Visual Studio 2022 |

---

## Архитектура

Приложение состоит из одного окна `MainWindow`; логика реализована в code-behind и разделена на методы по операциям.

```mermaid
flowchart TD
    Start[MainWindow<br/>ShowTreeLoad] -->|поиск testFolder| Tree[Дерево папок и файлов<br/>BuildNode + GetIcon]
    Browse[Кнопка «Обзор…»] -->|FolderBrowserDialog| Path[FolderPathBox]
    Path --> Load[«Показать дерево»<br/>BuildNode]
    Load --> Tree
    Tree -->|выбран файл| Ext{Расширение}
    Ext -->|.xlsx| XRead[ReadXlsxSheets<br/>DataTable по листам]
    XRead --> Grid[DataGrid на вкладках<br/>ExcelTabControl]
    Ext -->|.docx| DRead[ReadDocxText<br/>OpenXml Wordprocessing]
    Ext -->|другое| TRead[File.ReadAllText]
    DRead --> Edit[EditorBox]
    TRead --> Edit
    Edit --> Stats[ShowStats<br/>символы / слова / строки]
    Grid --> Save[Кнопка «Сохранить»]
    Edit --> Save
    Save -->|.xlsx| XSave[SaveXlsx<br/>перезапись SheetData]
    Save -->|.docx| DSave[SaveDocx<br/>Word Interop]
    Save -->|другое| TSave[File.WriteAllText]
```

### Модели

| Класс | Назначение |
|---|---|
| `ExcelSheet` (`Models/ExcelSheet.cs`) | лист книги: `Name` + `Data` (`DataTable`) |

### Ключевые методы `MainWindow`

| Метод | Назначение |
|---|---|
| `BrowseButton_Click` | выбор папки через `FolderBrowserDialog` |
| `LoadButton_Click` | построение дерева по указанному пути |
| `BuildNode` | рекурсивное создание узлов `TreeView` с иконками |
| `GetIcon` | получение системной иконки через `SHGetFileInfo` |
| `FolderTreeView_SelectedItemChanged` | открытие выбранного файла по расширению |
| `ReadXlsxSheets` / `ShowExcel` | чтение книги Excel и отображение листов в `DataGrid` |
| `SaveXlsx` | запись изменений обратно в `.xlsx` (числа и общие строки) |
| `ReadDocxText` / `SaveDocx` | чтение и сохранение документа Word |
| `ShowStats` / `ShowText` | статистика текста и переключение режимов просмотра |
| `FindFolderPath` / `ShowTreeLoad` | поиск папки `testFolder` рядом с приложением при запуске |

---

## Структура проекта

```text
TestfileSystem/
├── TestfileSistem.sln
├── TestfileSistem/
│   ├── App.xaml(.cs)                # точка входа
│   ├── MainWindow.xaml(.cs)         # интерфейс и вся логика приложения
│   ├── Models/
│   │   └── ExcelSheet.cs            # модель листа Excel (Name + DataTable)
│   ├── Properties/                  # AssemblyInfo, ресурсы, настройки
│   ├── App.config
│   ├── packages.config
│   └── TestfileSistem.csproj
└── README.md
```

---

## Запуск

### Требования
- Windows 10/11;
- Visual Studio 2022 с рабочей нагрузкой **«Разработка классических приложений .NET»**;
- .NET Framework 4.8;
- **Microsoft Word** (для сохранения `.docx` через Interop);
- доступ в интернет для восстановления NuGet-пакетов.

### Шаги
1. Клонировать репозиторий:
   ```bash
   git clone https://github.com/ProValInFamily/TestfileSystem.git
   ```
2. Открыть `TestfileSistem.sln` в Visual Studio 2022.
3. Восстановить NuGet-пакеты.
4. Нажать **F5**.

### Как пользоваться
1. При старте приложение ищет папку `testFolder` рядом с `.exe`; при необходимости выберите другую папку кнопкой **«Обзор…»**.
2. Нажмите **«Показать дерево»**.
3. Выберите файл в дереве — он откроется в редакторе (или в виде вкладок Excel).
4. Внесите изменения и нажмите **«Сохранить»**.

---

## Известные ограничения

- Сохранение `.docx` требует установленного Microsoft Word (используется COM Interop).
- При сохранении `.xlsx` перезаписываются только значения ячеек: формулы, стили и форматирование книги не сохраняются.
- Логика сосредоточена в code-behind одного окна; MVVM и тесты отсутствуют.
- В `packages.config` указан пакет `Xamarin.Forms` 5.0.0, который в проекте не используется (наследие шаблона).

---

## Автор

**Валера Проць** (GitHub: [@ProValInFamily](https://github.com/ProValInFamily)) — учебный проект.
