# PC Data Bridge — надстройка Excel / PowerPoint для Project Controls

**Одна цифра везде:** база КСП в Excel-файле → метки `{{P101.Прогресс}}` в отчётах Excel и PowerPoint → «Обновить всё» → одинаковые цифры во всех документах, расхождения и ручные правки видны сразу.
Без входа, без SharePoint, без ИТ — файл базы читается локально и никуда не отправляется.

- Как оформить базу и пользоваться: [`docs/EXCEL_BASE.md`](docs/EXCEL_BASE.md)
- Пример базы и шаблоны отчётов (выдуманные данные): `pilot/templates/`. Та же база загружается кнопкой «Демо-база»
- Пилот в собственном тенанте Microsoft 365 со SharePoint: [`docs/PILOT_SETUP.md`](docs/PILOT_SETUP.md)
- Идеи и план развития: [`docs/IDEAS.md`](docs/IDEAS.md)

## Структура

| Файл | Что это |
|---|---|
| `manifest.xml` | манифест надстройки (Excel + PowerPoint) |
| `index.html`, `script.js`, `style.css` | панель надстройки |
| `js/pc-xlsx.js` | чтение .xlsx/.csv без внешних библиотек |
| `js/pc-core.js` | переменные, ряды по датам (прогресс, физобъёмы), форматы, подстановка меток |
| `lib/pptxgen.bundle.js` | PptxGenJS 4.0.1 (MIT) — слайды с диаграммами для PowerPoint, грузится только при вставке графика |
| `tests/core.test.mjs` | тесты ядра: `node --test tests/core.test.mjs` |
| `tools/make_samples.py` | генерация примера базы и шаблонов из `pilot/data/*.csv` |

## Как определяется пользователь

| Способ | Excel | PowerPoint | Что нужно |
|---|---|---|---|
| Комментарий Excel (временный, сразу удаляется) | ✔ | — | ничего |
| NAA / MSAL (Entra ID) | ✔ | ✔ | регистрация приложения, `CLIENT_ID` в `script.js` |
| Ручной ввод (запоминается в браузере) | ✔ | ✔ | ничего |

## Публикация (GitHub Pages)

1. Залить файлы в ветку `main` репозитория `ZzAkonzZ/MS-Add-in`.
2. Settings → Pages → Source: `Deploy from a branch`, Branch: `main` / `(root)`.
3. Проверить, что открывается `https://zzakonzz.github.io/MS-Add-in/index.html` и `.../icon-32.png`.

## Загрузка в Excel / PowerPoint в браузере

1. Открыть файл в Excel/PowerPoint Online (файл должен лежать в OneDrive/SharePoint).
2. Главная → **Надстройки** → **Дополнительные параметры / Мои надстройки** → **Отправить мою надстройку** (Upload My Add-in).
3. Выбрать `manifest.xml`. Появится вкладка **Project Controls**.

Кнопки на вкладке **Project Controls → Данные КСП**:

| Кнопка | Что делает |
|---|---|
| База | открывает панель на разделе базы: загрузить файл или «Демо-база» |
| Обновить всё | подставляет свежие цифры во все метки и перестраивает графики |
| Проверить | показывает статусы меток и графиков, документ не меняет |
| График | открывает вставку графика с превью |
| Реестр | отчёты, слайды, метки и журнал изменений |
| Панель | просто открывает панель |

Кнопки работают в общей среде с панелью (shared runtime): панель открывается, действие выполняется в ней.

Если пункта «Отправить мою надстройку» нет — загрузку отключил администратор, без ИТ тут не обойтись.

После изменений в `manifest.xml` увеличивайте `<Version>` и загружайте манифест заново.
Проверить манифест: `npx office-addin-manifest validate manifest.xml`.

## (Необязательно) Вход через Entra ID — NAA

Если в организации пользователям разрешено регистрировать приложения
(portal.azure.com → Microsoft Entra ID → App registrations → New registration):

1. Supported account types: «Accounts in this organizational directory only».
2. Redirect URI: платформа **Single-page application (SPA)**, значение `brk-multihub://zzakonzz.github.io`.
3. API permissions: `Microsoft Graph → User.Read` (delegated, обычно уже есть).
4. Скопировать **Application (client) ID** в `CLIENT_ID` в `script.js`.
