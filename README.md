# Gitee Review Statistics Tool

> **Статус: проект вытеснен.** Ту же задачу — сбор статистики разработки — закрывает
> [coding_statistics](https://github.com/uboy/coding_statistics): там восемь адаптеров
> источников (Gitee, GitCode, GitHub, GitLab, CodeHub, Gerrit, Jira), слоёная архитектура и
> тесты. Этот репозиторий остаётся живым по трём вещам, которых в `coding_statistics` нет:
> запись результатов в MySQL, детектор пропущенных дней по журналу запусков и готовый
> запуск по cron. Новые доработки идут в `coding_statistics`.

## Описание

`scripts/gitee_review.py` — скрипт для сбора статистики по Pull Request’ам из Gitee API по заданным веткам и репозиториям. Статистика сохраняется в MySQL, CSV/Эксель и логируется в базу.

## Функциональность

- Сбор данных о всех PR в указанных репозиториях/ветках за заданный период
- Выгрузка в MySQL
- Форматировка в CSV/отчёт Excel
- Проверка непрогонных дней (check missing days)
- Выгрузка всех PR из MySQL в Excel

---

## Запуск

### Сбор статистики:
```bash
python3 gitee_review.py -d 2025-07-01 -p org/project -b master
```

### Выгрузка всех PR из базы:
```bash
python3 gitee_review.py --dump-all-prs-excel
```

### Проверка пропущенных дней:
```bash
python3 gitee_review.py --check-missing --check_miss_date_start 2025-06-01 -p org/project -b master
```

## Аргументы

| Параметр | Обязательный | Описание |
|-----------|----------------|------------|
| `-d`, `--date` | ✔ | С какой даты собирать |
| `-u`, `--until` | ❌ | До какой даты |
| `-p`, `--project` | ✔ | Репозиторий: `org/project` |
| `-b`, `--branch` | ✔ | Ветка/ветки: `master,dev` |
| `--check-missing` | ❌ | Активировать проверку пропущенных дней |
| `--check_miss_date_start` | ❌ | Дата начала для проверки |
| `--check_miss_date_end` | ❌ | Дата конца проверки (default: сегодня) |
| `--dump-all-prs-excel` | ❌ | Выгрузить все PR из базы в Excel |

## Файл config.ini

Формат конфига:
```ini
[global]
member-list = members.xlsx

[gitee]
token = YOUR_GITEE_TOKEN
branch = master,dev
repository = org/project
url = https://gitee.com
enable_csv = yes
enable_excel = yes
enable_mysql = yes

[mysql]
host = localhost
user = username
password = secret
database = gitee_db
```

---

## Требования
- Python 3.7+
- Библиотеки: `requests`, `openpyxl`, `pymysql`, `tqdm`

---

## Два провайдера

- `gitee_review.py` — Gitee.
- `gitcode_review.py` — GitCode; помимо прочего считает добавленные и удалённые строки прямо
  из списка PR, без отдельного запроса по каждому.

Оба скрипта читают один и тот же `config.ini` и пишут в одну схему MySQL.

## Запуск по расписанию

В репозитории лежит `crontab` и обёртка `run_gitee.sh` — так сбор ставится на ежедневный
прогон. Каждый запуск пишется в журнальную таблицу; по ней же работает `--check-missing`:
если сбор в какой-то день не отработал, режим находит пропуск и печатает команду, которой
его добрать.

## Ограничения

Тестов нет. Токен и пароль MySQL лежат в `config.ini` — файл не коммитится, шаблон
`config.ini_template` в репозитории.
