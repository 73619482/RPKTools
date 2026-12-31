# RPKTools Classic

**Early public source snapshot · v0.8.14.10 · CorelDRAW for Windows**

Инструменты для рекламщиков, дизайнеров вывесок и производственных мастерских. Проект возник из практической работы POSTER. Classic — прежняя версия с верхней панелью, а не новая разработка RPKTools.

## Верхняя панель Classic

Иконки ниже — оригинальные ресурсы старого макроса, а не макет нового интерфейса.

| | | | | |
|:---:|:---:|:---:|:---:|:---:|
| <img src="kit/Icons/Nest.png" width="32" alt="Компоновка"> <br>Компоновка | <img src="kit/Icons/Measure.png" width="32" alt="Периметр"> <br>Периметр | <img src="kit/Icons/MoreTools.png" width="32" alt="Баннеры"> <br>Баннеры | <img src="kit/Icons/PressDesk.png" width="32" alt="Печать"> <br>Печать | <img src="kit/Icons/SmartSplit.png" width="32" alt="Умное деление"> <br>Умное деление |
| <img src="kit/Icons/Simplify.png" width="32" alt="Кривые"> <br>Кривые | <img src="kit/Icons/LedFill.png" width="32" alt="Диоды"> <br>Диоды | <img src="kit/Icons/Neon.png" width="32" alt="Неон"> <br>Неон | <img src="kit/Icons/Cassette.png" width="32" alt="Кассеты"> <br>Кассеты | <img src="kit/Icons/PosterLogo.png" width="32" alt="КП"> <br>Блок для КП |
| <img src="kit/Icons/PosterFinSmartCut.png" width="32" alt="SmartCut"> <br>SmartCut | <img src="kit/Icons/PosterFinWeed.png" width="32" alt="Плоттер"> <br>Плоттер | <img src="kit/Icons/RPKCodes.png" width="32" alt="QR"> <br>QR и штрихкоды | | |

### Как развивалась компоновка

![Историческое сравнение тестовых результатов 0.7.8 и 0.7.9](docs/images/nesting-history-0.7.9.png)

*Это исторический тест на синтетических контурах ранней ветки 0.7.9, а не результат новой проверки 0.8.14.10 и не обещание экономии материала. Реальные скриншоты установленной версии будем добавлять по мере тестирования.*

### Возможности старой ветки

- Компоновка деталей на листах, периметр и площадь.
- Баннеры и люверсы, подготовка печати, умное деление и упрощение кривых.
- Диоды, неон, развёртки кассет.
- Блок для коммерческого предложения, SmartCut, плоттер, QR и штрихкоды.

### Попробовать без CorelDRAW

Откройте локально `kit/POSTER-Cut.html` в современном браузере. Для предварительной проверки компоновки можно загрузить `examples/demo-parts.svg`. Это специально созданный тестовый набор, а не рабочий заказ. Описание параметров и ограничений SVG содержится в `kit/TOOLS-RU.txt`.

### Установка тестовой версии

Скачайте **RPKTools-Classic-0.8.14.10-beta.exe** из раздела **Releases**. Это неподписанная бета-сборка для Windows; целевые версии — CorelDRAW 2018 и 2024 с VBA, COM и WebView2.

1. Начните с отдельной тестовой виртуальной машины или чистого тестового профиля CorelDRAW. Сделайте резервную копию и закройте все документы.
2. Запустите установщик, выберите версию CorelDRAW и нажмите «Установить». При необходимости установщик заменит старые компоненты **RPKTools**; автоматическое удаление eCut отключено.
3. Перезапустите CorelDRAW. Проверьте появление 13 инструментов в стандартной верхней панели (или отдельной панели, если встроенная недоступна).
4. Открывайте только тестовые копии макетов. Если что-то не работает, сообщите в Issues.

### Статус и исходники

Сборка дважды воспроизведена из закреплённых исторических ресурсов: EXE совпадают побайтно. 132 проверки поведения установщика в программной модели подтверждают сохранение eCut и его панели, отказ при открытых документах и откат при моделируемом сбое. Полная нативная проверка этой beta в реальном Windows/CorelDRAW **не выполнена**. Не устанавливайте в рабочую среду до собственной проверки.

В репозитории есть VBA, HTML, C#, исходник редактора WebView2 и тесты. В EXE используются закреплённые исторические комплекты ресурсов. Публичный исходный снимок пока не содержит всех старых комплектов и не позволяет независимо побайтно пересобрать весь установщик. Подробнее: [отчёт о сборке](docs/BUILD-RECEIPT.md).

Перед применением проверяйте габариты, зазоры, параметры материалов и резки на копиях документов. Компоновка эвристическая. Макрос не заменяет технологическую проверку.

### Обратная связь

Это первая открытая версия для обратной связи. Ошибки возможны; постараемся постепенно развивать инструмент, улучшать совместимость и удобство. Важно узнать, какие операции действительно экономят вам время и что мешает работать. Если обнаружили проблему, создайте Issue (вкладка **Issues**): укажите Windows/CorelDRAW, команду, шаги воспроизведения, ожидаемое и фактическое поведение. Приветствуются предложения и исправления. Не прикладывайте макеты клиентов, секреты или личные данные.

### English

RPKTools Classic is an early-stage toolkit for signmaking, print and fabrication preparation in CorelDRAW, originating from POSTER's practical workshop workflow. The classic upper toolbar contains 13 commands: nesting, perimeter/area, banners/eyelets, print prep, smart split, curve simplification, LED layout, neon paths, cassette unfoldings, quote block, SmartCut strips, plotter preparation, and QR/barcodes.

Try the standalone offline HTML tool at `kit/POSTER-Cut.html` with the synthetic SVG in `examples/`. The original Windows branch targeted CorelDRAW 2018/2024 with VBA/COM and WebView2. An unsigned experimental Windows installer is provided in Releases. Automatic eCut removal was eliminated; two deterministic packaging builds matched and a 132-assertion simulation suite passed. The exact beta has not been validated in native CorelDRAW. Use a disposable VM or test profile and backups, not production. The source snapshot contains the legacy editor bridge implementation but not all historical resource bundles; a complete independent installer rebuild is not yet verified. Test on copies and validate geometry before production.

The repository is newly public; we intend to maintain it openly, collect feedback from signmakers, and improve compatibility, geometric correctness, usability and reproducible testing. Contributions and reports are welcome. Codex could support code review, maintenance, documentation and regression checks. Do not include customer files or private data in reports.

## Third-party notices

See `THIRD_PARTY_NOTICES.md`. The POSTER name and logo are not granted as a trademark by a source-code license.

The original RPKTools Classic code in this snapshot is released under the MIT license; independent third-party code and font-derived material retain their respective terms and notices. No license is granted to other POSTER products, repositories, or unreleased versions.
