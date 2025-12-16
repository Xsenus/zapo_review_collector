# Zapo reviews collector

Скрипт регулярно собирает отзывы по заданным ссылкам и пишет их в SQLite, сохраняя:
- текст отзыва
- источник (сайт)
- ссылка на отзыв (если есть)
- дата публикации (если есть)

Фильтр: сохраняются только отзывы, где встречается **целое число из 3–9 цифр**.

## Установка

```bash
python -m venv .venv
# Windows:
.venv\Scripts\activate
# Linux/macOS:
source .venv/bin/activate

pip install -r requirements.txt
python -m playwright install chromium
```

> Playwright нужен только для Яндекс.Карт (страница с отзывами грузится JS-ом).

## Запуск (онлайн)

Один проход:

```bash
python collector.py --once --db reviews.sqlite --log-level INFO --log-dir logs
```

Постоянно (каждые 30 минут):

```bash
python collector.py --interval-sec 1800 --db reviews.sqlite --log-level INFO --log-dir logs
```

## Запуск на ваших HTML-снимках (offline)

```bash
python collector.py --once --offline \
  --offline-otzovik "Отзывы о Zapo.ru - интернет-магазин автозапчастей.html" \
  --offline-yandex-shop "ZAPO.RU — отзывы.html" \
  --offline-yandex-maps "Отзывы о «Zapo.ru» ... — Яндекс Карты.html" \
  --offline-2gis "Отзывы о Zapo.ru ... - 2ГИС.html" \
  --offline-zoon "Отзывы о магазине ... на Zoon.html" \
  --offline-tbank "Zapo - отзывы и оценки реальных клиентов о компании.html"
```

⚠️ Для **Яндекс.Карт** офлайн HTML обычно не содержит сами отзывы (они догружаются по API), поэтому офлайн режим для неё чаще всего бесполезен.

## Логи

- В консоль — уровень `--log-level`.
- В файл `logs/collector.log` — всегда максимально подробный (DEBUG).
