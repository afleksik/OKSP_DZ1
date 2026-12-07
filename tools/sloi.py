"""Разложение времени операции на базу данных и код приложения.

Запускается внутри контейнера api:

    python tools/sloi.py --label small --url "/summary" --repeats 5 \
        --out measurements/sloi-small-summary.txt

Метод: pg_stat_statements сбрасывается после прогрева, затем выполняется
несколько одинаковых запросов. Время страницы берётся из заголовка
X-Response-Time-ms, время базы — сумма total_exec_time по всем запросам,
число запросов — сумма calls. Оба показателя делятся на число повторов.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import statistics
import time
import urllib.parse
import urllib.request
from datetime import datetime
from http.cookiejar import CookieJar
from zoneinfo import ZoneInfo

MOSCOW = ZoneInfo("Europe/Moscow")
DSN = os.environ.get(
    "SEED_DSN",
    "postgresql://portal:portal@db:5432/aleksandr_romanenkov_dz1",
)
SCHEMA = os.environ.get("DB_SCHEMA", "aleksandr_romanenkov")


def sign_in(base: str, user: str, password: str):
    jar = CookieJar()
    opener = urllib.request.build_opener(
        urllib.request.HTTPCookieProcessor(jar)
    )
    opener.open(base + "/login", timeout=30).read()
    opener.open(
        base + "/login",
        data=urllib.parse.urlencode(
            {"login": user, "password": password}
        ).encode(),
        timeout=30,
    ).read()
    return opener


def one_request(opener, url: str):
    started = time.perf_counter()
    response = opener.open(url, timeout=60)
    response.read()
    wall = (time.perf_counter() - started) * 1000.0
    header = response.headers.get("X-Response-Time-ms")
    return float(header) if header is not None else wall, response.status


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--base", default="http://127.0.0.1:8000")
    parser.add_argument("--user", default="registrar")
    parser.add_argument("--password", default="portal")
    parser.add_argument("--url", required=True)
    parser.add_argument("--repeats", type=int, default=5)
    parser.add_argument("--top", type=int, default=10)
    parser.add_argument("--label", default="run")
    parser.add_argument("--json", default="")
    parser.add_argument("--out", default="")
    args = parser.parse_args()

    import psycopg

    opener = sign_in(args.base, args.user, args.password)
    one_request(opener, args.base + args.url)  # прогрев

    conn = psycopg.connect(DSN, autocommit=True)
    conn.execute(f"SET search_path TO {SCHEMA}")
    conn.execute("SELECT public.pg_stat_statements_reset()")

    page_times = []
    status = 0
    for _ in range(args.repeats):
        page_ms, status = one_request(opener, args.base + args.url)
        page_times.append(page_ms)

    rows = conn.execute(
        "SELECT calls, round(total_exec_time::numeric, 3) AS total_ms, "
        "       left(regexp_replace(query, '\\s+', ' ', 'g'), 90) AS query "
        "FROM public.pg_stat_statements "
        "WHERE strpos(query, 'FROM') > 0 "
        "  AND strpos(query, 'pg_stat_statements') = 0 "
        "ORDER BY total_exec_time DESC LIMIT %s",
        (args.top,),
    ).fetchall()
    total = conn.execute(
        "SELECT coalesce(sum(calls), 0) AS calls, "
        "       round(coalesce(sum(total_exec_time), 0)::numeric, 3) AS total_ms "
        "FROM public.pg_stat_statements "
        "WHERE strpos(query, 'FROM') > 0 "
        "  AND strpos(query, 'pg_stat_statements') = 0"
    ).fetchone()
    conn.close()

    repeats = args.repeats
    page_avg = sum(page_times) / repeats
    page_p50 = statistics.median(page_times)
    db_avg = float(total[1]) / repeats
    calls_avg = float(total[0]) / repeats
    code_avg = page_avg - db_avg

    lines = [
        f"операция: {args.url}",
        f"условия: {args.base}, учётная запись {args.user}, "
        f"повторов {repeats}, прогрев 1",
        "",
        "%8s %14s  %s" % ("вызовов", "суммарно, мс", "запрос"),
    ]
    for calls, total_ms, query in rows:
        lines.append("%8d %14s  %s" % (calls, total_ms, query))
    lines.append("%8s %14s  %s" % ("-" * 7, "-" * 12, "-" * 40))
    lines.append(
        "%8d %14s  всего за серию"
        % (int(total[0]), total[1])
    )
    lines.extend([
        "",
        "время страницы (среднее): %8.2f мс" % page_avg,
        "время страницы (медиана): %8.2f мс" % page_p50,
        "из них в базе:            %8.2f мс" % db_avg,
        "значит в коде:            %8.2f мс" % code_avg,
        "запросов на операцию:     %8.1f" % calls_avg,
        "HTTP-статус:              %8d" % status,
    ])
    text = "\n".join(lines) + "\n"
    print(text, end="")
    if args.out:
        with open(args.out, "w", encoding="utf-8") as handle:
            handle.write(text)
    payload = {
        "label": args.label,
        "url": args.url,
        "base": args.base,
        "user": args.user,
        "repeats": repeats,
        "timestamp": datetime.now(MOSCOW).isoformat(timespec="seconds"),
        "page_ms": round(page_avg, 2),
        "page_p50_ms": round(page_p50, 2),
        "db_ms": round(db_avg, 2),
        "code_ms": round(code_avg, 2),
        "queries_per_operation": round(calls_avg, 2),
        "queries": [
            {"calls": calls, "total_ms": float(total_ms), "query": query}
            for calls, total_ms, query in rows
        ],
    }
    if args.json:
        with open(args.json, "w", encoding="utf-8") as handle:
            json.dump(payload, handle, ensure_ascii=False, indent=2)


if __name__ == "__main__":
    main()
