<div align="center">

# 🔥 HELL STATION

[English](README.md) · **Русский**

**Ретро-шутер от первого лица прямо в Microsoft Excel**

[![Excel for Windows](https://img.shields.io/badge/Excel-Windows-217346?style=flat-square)](https://github.com/0bYeb4t0r/hell-station-excel/releases/latest/download/DOOM_Excel.xlsm)
[![VBA + GDI](https://img.shields.io/badge/VBA-Win32%20GDI-384862?style=flat-square)](src/Engine.bas)
[![320 x 200](https://img.shields.io/badge/320%C3%97200-raycasting-c54221?style=flat-square)](src/Engine.bas#L250)
[![MIT + NO CLAUDE](https://img.shields.io/badge/License-MITNC--1.0-b2202a?style=flat-square)](LICENSE)

**[⬇️ Скачать игру (.xlsm)](https://github.com/0bYeb4t0r/hell-station-excel/releases/latest/download/DOOM_Excel.xlsm)** &nbsp;·&nbsp; [📦 ZIP + инструкция](https://github.com/0bYeb4t0r/hell-station-excel/releases/latest/download/HELL-STATION.zip) &nbsp;·&nbsp; [Все версии](https://github.com/0bYeb4t0r/hell-station-excel/releases)

<img src="screenshots/gameplay.png" alt="Выстрел из дробовика в стартовом отсеке. Видны лента Excel и игровая панель" width="100%">

**Одна палуба · 59 противников · Два вида оружия · Одна секретная комната**

[Главное меню](screenshots/menu.png) · [Код движка](src/Engine.bas)

</div>

С палубы 01 пропал сигнал. Между вами и спасательным шлюзом — стая когтистых тварей и боевые роботы. Начинайте с пистолета, а когда противник подберётся вплотную, доставайте дробовик.

## 🚀 Как запустить

1. Скачайте [DOOM_Excel.xlsm](https://github.com/0bYeb4t0r/hell-station-excel/releases/latest/download/DOOM_Excel.xlsm) и откройте книгу в **настольном Excel для Windows с VBA7**.
2. Игра использует макросы. Разрешайте их только для проверенной книги, если это допускают правила вашей организации. [Код макросов](src/) доступен для просмотра.
3. Нажмите **PLAY**. Для поворота мышью нажмите **M**. По умолчанию камера поворачивается стрелками.

Все ресурсы встроены в книгу. После скачивания игра работает без интернета, Python и дополнительных установок. Веб-версия Excel и Excel для macOS не поддерживаются.

## 🎮 Управление

| Действие | Клавиши |
| --- | --- |
| Движение и бег | <kbd>W</kbd> <kbd>A</kbd> <kbd>S</kbd> <kbd>D</kbd> · удерживайте <kbd>Shift</kbd> |
| Поворот | <kbd>←</kbd> <kbd>→</kbd> · <kbd>M</kbd> включает и отключает мышь |
| Стрельба | <kbd>Ctrl</kbd> или левая кнопка мыши |
| Пистолет / дробовик | <kbd>1</kbd> / <kbd>2</kbd> |
| Открыть дверь или осмотреть панель | <kbd>E</kbd> |
| Карта и текущая цель | <kbd>Tab</kbd> |
| Пауза / продолжение | <kbd>Esc</kbd> / <kbd>Enter</kbd> |
| Главное меню / перезапуск | <kbd>Esc</kbd> во время паузы / <kbd>R</kbd> |
| Звук / счётчик FPS | <kbd>F</kbd> / <kbd>F3</kbd> |

> 💡 По зелёной жидкости лучше не ходить. Она отнимает здоровье, а вот зелёные бочки безвредны и не взрываются.

## 🗝️ Путь к выходу

| Coolant · Отсек охлаждения | Evac Bay · Эвакуационный отсек |
| :---: | :---: |
| ![Мост через токсичную жидкость](screenshots/coolant.png) | ![Бой у эвакуационного шлюза](screenshots/evac.png) |

<details>
<summary>Застряли? Открыть подсказку и карту палубы</summary>

Из грузового зала **Freight Hall** идите на юг. Найдите золотую ключ-карту в отсеке **Coolant** и через западный шлюз вернитесь в зал. Откройте северную дверь. В **Evac Bay** уничтожьте шестерых охранников и нажмите **E** у зелёной двери **EXIT**.

![План палубы с отметками дверей, карты и выхода](screenshots/map.png)

</details>

## 🛠️ Как Excel рисует кадр

[Игровой цикл](src/Engine.bas#L1232) считывает клавиши, обновляет позиции с учётом прошедшего времени и формирует кадр **320 × 200** в памяти. [Трассировка лучей](src/Engine.bas#L250) определяет расстояние до стены для каждого столбца. [Отрисовка спрайтов](src/Engine.bas#L298) использует эти расстояния, чтобы противники исчезали за стенами. [Windows GDI](src/Engine.bas#L194) масштабирует готовый кадр и выводит его поверх листа.

На скрытом листе `Assets` лежат текстуры, спрайты, звуки, карта и данные освещения. [ThisWorkbook.vba](src/ThisWorkbook.vba) подбирает масштаб стартового меню при открытии книги. Импортировать файлы из `src` для игры не нужно.

<details>
<summary>📊 Проверка в Excel 16.0 для Windows · 59,18 FPS в среднем</summary>

| Сцена | Кадры | Средний FPS |
| --- | ---: | ---: |
| Berth 01 | 299 | 59,67 |
| Freight Hall | 279 | 55,71 |
| Coolant | 322 | 64,20 |
| Evac Bay | 286 | 57,14 |

В активном окне Excel движок вывел 1 186 кадров за 20,04 секунды при размере изображения 1416 × 885. Частота кадров зависит от компьютера и размера окна.

Тестовый маршрут с автоматическим наведением прошёл уровень за 4 минуты 16 секунд игрового времени, нашёл тайник и уничтожил 58 из 59 противников. Тестовый код в игровую книгу не входит.

</details>

## 👤 Автор и лицензия

**Александр Стёпин** · [@0bYeb4t0r](https://github.com/0bYeb4t0r)

Фон меню и спрайты созданы с помощью ImageGen, звуковые эффекты — с помощью Sound. Текстуры помещений, панель приборов и освещение подготовлены процедурно.

© 2026 Александр Стёпин (0bYeb4t0r). [MIT + NO CLAUDE (MITNC-1.0)](LICENSE) — лицензия на основе MIT с исключениями для Anthropic и связанных с ней сторон, определённых в разделе 2. [Справочный перевод](LICENSE.ru.md) · [Источник лицензии](https://github.com/the-shop/mitnc).
