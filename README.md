# «Ланцет» — запись на приём к специалисту

Учебный сервис варианта 3 по дисциплине «Оптимизация клиент-серверных
приложений». Ведёт расписание специалистов слотами, показывает свободные окна
под выбранную услугу, оформляет талон без наложения на другие приёмы, принимает
аннулирование и строит сводку загрузки и доли отмен.

Студент: Романенков Александр Дмитриевич, группа БИСТ-24-ПО-1.
Преподаватель: Жердев А. А.

## Требования

- Docker 29 и Docker Compose;
- около 4 ГБ оперативной памяти и 2 ГБ свободного места;
- PostgreSQL 16, Python 3.12, Gunicorn и psycopg 3 поставляются в контейнерах.

## Установка и запуск

    cd optimization/dz1
    docker compose up -d --build
    docker compose exec api python db/seed.py --volume small
    docker compose exec api pytest

Портал: http://localhost:30003. Служебные учётные записи: `registrar`, `doctor`,
`admin`; пароль у всех — `portal`.

Проверка:

    curl http://localhost:30003/healthz          # ok
    docker compose ps
    docker compose logs -f api

Остановка:

    docker compose down

Полное удаление данных стенда:

    docker compose down -v

## Переменные окружения

| Имя | Назначение | Пример |
|---|---|---|
| `DATABASE_URL` | строка подключения приложения | `postgresql://portal:portal@db:5432/aleksandr_romanenkov_dz1` |
| `SEED_DSN` | подключение для наполнения и инструментов | `postgresql://portal:portal@db:5432/aleksandr_romanenkov_dz1` |
| `DB_SCHEMA` | схема базы | `aleksandr_romanenkov` |
| `SECRET_KEY` | подпись куки сессии | `lancet-local-secret` |
| `PORT_API` | внешний порт портала | `30003` |
| `POOL_MIN`, `POOL_MAX` | размер пула соединений psycopg | `1`, `8` |

## Наполнение базы

    docker compose exec api python db/seed.py --volume small
    docker compose exec api python db/seed.py --volume large

| Объём | Специалисты | Услуги | Слоты | Записи |
|---|---:|---:|---:|---:|
| `small` | 10 | 20 | 500 | 300 |
| `large` | 200 | 20 | 200 000 | 80 000 |

Генератор детерминирован: опорная дата `2026-11-10`, фиксированные зёрна
`310017` и `840223`. Повторный запуск с тем же объёмом даёт те же строки и ту же
контрольную сумму генератора. Команда очищает таблицы и наполняет их заново.

## Программный интерфейс

| Метод и путь | Параметры | Ответ | Ошибки |
|---|---|---|---|
| GET /login | — | HTML-форма входа | — |
| POST /login | `login`, `password` (form) | 302 → `/appointments`, кука сессии | 401 |
| POST /logout | — | 302 → `/login` | — |
| GET /appointments | `page`, `size`, `status`, `specialist_id`, `date_from`, `date_to` | HTML-журнал, всего записей и страницы | 302, 422 |
| GET /appointments/{id} | — | HTML-карточка талона и приёмы специалиста в этот день | 302, 404 |
| GET /appointments/new | `service_id`, `date_from`, `date_to` | HTML-форма и свободные окна | 302, 422 |
| POST /appointments | `slot_id`, `service_id`, `patient_name` | 302 → карточка созданного талона | 302, 404, 409, 422 |
| POST /appointments/{id}/cancel | — | 302 → карточка, состояние `cancelled` | 302, 404, 409 |
| GET /summary | `date_from`, `date_to` | HTML-сводка за период | 302, 422 |
| GET /healthz | — | `ok` | 503 при недоступной базе |

Правила бронирования:

1. слот существует, услуга существует;
2. слот ещё не прошёл;
3. длительность услуги не больше свободного окна;
4. специалист оказывает выбранную услугу;
5. у специалиста нет активного талона на пересекающееся время;
6. имя пациента непустое.

Нарушения пунктов 1–2 дают 404, пунктов 3–5 — 409, пункта 6 — 422.
Аннулирование переводит талон в `cancelled`; окно снова доступно для записи.
Повторное аннулирование — 409, отсутствующий талон — 404.

## Тесты

    docker compose exec api pytest

Покрыты правила бронирования, отмены, наложений, длительности, прошлого
времени, расчёт сводки, а также коды ответов, фильтры, постраничный вывод,
поведение без авторизации и основные экраны.

## Измерения

Замеры выполняются внутри контейнера `api`, где есть psycopg и доступ к базе.

    docker compose exec api python tools/measure.py \
      --label small --repeats 30 \
      --json measurements/small.json --out measurements/small.txt

    docker compose exec api python tools/sloi.py \
      --label small --url "/summary" --repeats 15 \
      --json measurements/sloi-small-summary.json \
      --out measurements/sloi-small-summary.txt

Скриншоты снимаются с хоста:

    PLAYWRIGHT_BROWSERS_PATH=$PWD/.playwright-browsers \
      .venv/bin/python dz1/tools/screenshots.py --base http://localhost:30003

Графики:

    .venv/bin/python dz1/tools/plots.py

## Структура

    app/__init__.py        фабрика Flask, фильтры, обработчики ошибок
    app/auth.py            сессия и роли
    app/db.py              пул psycopg 3
    app/queries.py         SQL-запросы
    app/rules.py           бизнес-правила бронирования и сводки
    app/views/             blueprints: вход, талоны, аналитика
    app/templates/         Jinja2-шаблоны
    app/static/app.css     оформление без внешних библиотек
    db/schema.sql          схема без дополнительных индексов
    db/seed.py             воспроизводимое наполнение
    tests/                 pytest: правила и контракт
    tools/                 замеры, разложение, скриншоты, графики

## Ограничения первого задания

В схеме нет индексов сверх первичных и внешних ключей, нет кеширования,
очередей и фоновой обработки. Это исходное состояние для последующих заданий:
узкие места должны проявиться на рабочем объёме, а не быть устранены заранее.
