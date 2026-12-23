<a id="top"></a>

<p align="center">
  <a href="https://rnsnwk-afk.github.io/bank-report/"><picture><source media="(max-width: 576px) and (prefers-color-scheme: light)" srcset="docs/look/compact-light.svg"><source media="(max-width: 576px)" srcset="docs/look/compact.svg"><source media="(prefers-color-scheme: light)" srcset="docs/look/cover-light.svg"><img src="docs/look/cover.svg" alt="Отчёт по выписке. Поступления и расходы" width="100%"></picture></a>
</p>

<p align="center">
  <a href="#start"><img src="docs/look/open.svg" alt="Установка" height="42"></a> &nbsp;
  <a href="#usage"><img src="docs/look/start.svg" alt="Примеры" height="42"></a> &nbsp;
  <a href="#more"><img src="docs/look/all.svg" alt="Другие скрипты" height="42"></a>
</p>

<p align="center">
  <strong>Раскладывает операции из банковской выписки по категориям и показывает, откуда пришли деньги и куда ушли.</strong>
</p>

<p align="center">
  <a href="https://github.com/rnsnwk-afk/bank-report/actions/workflows/tests.yml"><img src="https://github.com/rnsnwk-afk/bank-report/actions/workflows/tests.yml/badge.svg" alt="Тесты"></a>
  <img src="https://img.shields.io/badge/Python-3776AB?logo=python&amp;logoColor=white" alt="Python">
  <img src="https://img.shields.io/badge/openpyxl-168457" alt="openpyxl">
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-lightgrey" alt="MIT"></a>
</p>

<p align="center">
  <picture><source media="(prefers-color-scheme: light)" srcset="docs/look/flow-light.svg"><img src="docs/look/flow.svg" alt="Загрузи выписку · Задай категории · Открой отчёт" width="100%"></picture>
</p>

<a id="demo"></a>

<p align="center">
  <img width="100%" src="docs/screen.webp" alt="Отчёт: доходы и расходы по месяцам и категориям">
</p>

## <a><img src="docs/look/star.svg" width="34" alt="" align="absmiddle"></a>&nbsp; Что умеет

- **CSV, Excel и файл для 1С.** Колонки с датой, суммой и описанием программа находит сама.
- **Свои категории** в `rules.toml`: слово из описания и название.
- **Пересекающиеся выписки** складываются без двойного счёта.
- **Переводы между своими счетами** в доходы и расходы не попадают.
- **Отчёт** одной страницей: месяцы, категории, крупнейшие получатели и список того, что не удалось разложить.
- **Выписка остаётся у вас,** программа не обращается к интернету.

<a id="start"></a>

## <a><img src="docs/look/terminal.svg" width="34" alt="" align="absmiddle"></a>&nbsp; Установка

<p align="center">
  <picture><source media="(prefers-color-scheme: light)" srcset="docs/look/terminal-light.svg"><img src="docs/look/terminal.svg" alt="Как склонировать репозиторий" width="100%"></picture>
</p>

Нужен Python 3.12 или новее.

```bash
git clone https://github.com/rnsnwk-afk/bank-report
cd bank-report
pip install -r requirements.txt
```

<a id="usage"></a>

## <a><img src="docs/look/keys.svg" width="34" alt="" align="absmiddle"></a>&nbsp; Как пользоваться

```bash
python bankreport.py выписка.xlsx -o отчёт.html
python bankreport.py ноябрь.csv декабрь.csv --csv операции.csv
python bankreport.py выписка.txt --from 01.12.2026 --currency RUB
```

Попробовать на примере: `python bankreport.py example/выписка.csv`.

PDF не читается: скачайте в банке ту же выписку в Excel, CSV или для 1С. Все данные в `example` придуманы.

## <a><img src="docs/look/check.svg" width="34" alt="" align="absmiddle"></a>&nbsp; Тесты

```bash
python -m unittest discover -s tests
```

Лицензия MIT.

<p align="center">
  <img src="docs/look/line.svg" alt="" width="100%">
</p>

<details>

<summary><strong>Статистика проекта</strong></summary>

<p align="center">
  <a href="https://github.com/rnsnwk-afk/bank-report/commits/main"><img src="https://img.shields.io/github/last-commit/rnsnwk-afk/bank-report?style=flat&amp;color=24af9b" alt="Последний коммит"></a>
  <a href="https://github.com/rnsnwk-afk/bank-report/stargazers"><img src="https://img.shields.io/github/stars/rnsnwk-afk/bank-report?style=flat&amp;color=24af9b" alt="Звёзды"></a>
  <a href="https://github.com/rnsnwk-afk/bank-report/forks"><img src="https://img.shields.io/github/forks/rnsnwk-afk/bank-report?style=flat&amp;color=24af9b" alt="Форки"></a>
  <a href="https://github.com/rnsnwk-afk/bank-report/issues"><img src="https://img.shields.io/github/issues/rnsnwk-afk/bank-report?style=flat&amp;color=24af9b" alt="Открытые задачи"></a>
  <a href="https://github.com/rnsnwk-afk/bank-report/"><img src="https://img.shields.io/github/repo-size/rnsnwk-afk/bank-report?style=flat&amp;color=24af9b" alt="Размер репозитория"></a>
</p>

<p align="center">
  <a href="https://github.com/rnsnwk-afk/bank-report/graphs/contributors"><picture><source media="(prefers-color-scheme: light)" srcset="docs/showcase/chart-light.svg"><img src="docs/showcase/chart.svg" alt="Языки и коммиты проекта" width="100%"></picture></a>
</p>

<p align="center">
  <a href="https://github.com/rnsnwk-afk/bank-report/commits/main/"><picture><source media="(prefers-color-scheme: light)" srcset="docs/showcase/events-light.svg"><img src="docs/showcase/events.svg" alt="Коммиты за 30 дней" width="100%"></picture></a>
</p>

<p align="center">
  <a href="https://github.com/rnsnwk-afk/bank-report/commits/main/"><picture><source media="(prefers-color-scheme: light)" srcset="docs/showcase/grid-light.svg"><img src="docs/showcase/grid.svg" alt="Календарь коммитов" width="100%"></picture></a>
</p>

<p align="center">
  <sub>Графики на 23.12.2026 · <a href="docs/showcase/">Галерея оформления</a></sub>
</p>

</details>

<a id="more"></a>

<h3 align="center">Другие скрипты</h3>

<p align="center">
  <a href="https://github.com/rnsnwk-afk/table-cleaner"><img src="docs/look/tile-table-cleaner.svg" alt="Чистые таблицы" width="114"></a>
  <a href="https://github.com/rnsnwk-afk/photo-batch"><img src="docs/look/tile-photo-batch.svg" alt="Фото пачкой" width="114"></a>
  <a href="https://github.com/rnsnwk-afk/invoice-maker"><img src="docs/look/tile-invoice-maker.svg" alt="Счета и акты" width="114"></a>
  <a href="https://github.com/rnsnwk-afk/backup-keeper"><img src="docs/look/tile-backup-keeper.svg" alt="Резервные копии" width="114"></a>
  <a href="https://github.com/rnsnwk-afk/site-checker"><img src="docs/look/tile-site-checker.svg" alt="Проверка сайта" width="114"></a>
  <a href="https://github.com/rnsnwk-afk/price-watch"><img src="docs/look/tile-price-watch.svg" alt="Слежение за ценами" width="114"></a>
  <a href="https://github.com/rnsnwk-afk/file-tidy"><img src="docs/look/tile-file-tidy.svg" alt="Порядок в папке" width="114"></a>
</p>

<p align="center">
  <a href="https://rnsnwk-afk.github.io/bank-report/">Страница проекта</a> &nbsp;·&nbsp; <a href="https://rnsnwk-afk.github.io/rnsnwk-afk/?category=scripts#catalog">Скрипты</a> &nbsp;·&nbsp; <a href="https://github.com/rnsnwk-afk/bank-report/discussions">Обсуждения</a> &nbsp;·&nbsp; <a href="https://github.com/rnsnwk-afk/bank-report/releases/tag/showcase-2026.12">Скачать оформление</a>
</p>

<p align="center">
  <a href="https://github.com/rnsnwk-afk">Все проекты</a> · <a href="https://github.com/rnsnwk-afk/bank-report/issues">Сообщить об ошибке</a> · <a href="LICENSE">MIT</a>
</p>

<p align="center">
  <a href="#top"><picture><source media="(prefers-color-scheme: light)" srcset="docs/look/footer-light.svg"><img src="docs/look/footer.svg" alt="Наверх" width="100%"></picture></a>
</p>
