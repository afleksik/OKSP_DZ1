"""Замер времени ответа операций сервиса «Ланцет».

Запускается внутри контейнера api, где есть psycopg и доступ к базе:

    python tools/measure.py --label small --repeats 30 \
        --json measurements/small.json --out measurements/small.txt

Для каждой операции выполняется прогрев (в расчёт не входит), затем серия
повторов. Время берётся из заголовка X-Response-Time-ms, который выставляет
сам сервис; параллельно сохраняется время по стенным часам.
"""
from __future__ import annotations

import argparse
import json
import math
import os
import re
import statistics
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timedelta
from http.cookiejar import CookieJar
from zoneinfo import ZoneInfo

MOSCOW = ZoneInfo("Europe/Moscow")
DSN = os.environ.get(
    "SEED_DSN",
    "postgresql://portal:portal@db:5432/aleksandr_romanenkov_dz1",
)
SCHEMA = os.environ.get("DB_SCHEMA", "aleksandr_romanenkov")


class NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


def make_opener(follow: bool = True):
    jar = CookieJar()
    handlers = [urllib.request.HTTPCookieProcessor(jar)]
    if not follow:
        handlers.append(NoRedirect())
    return urllib.request.build_opener(*handlers)


def post_opener(source):
    """Копия авторизованной сессии, которая не идёт по 302."""
    target = make_opener(follow=False)
    target_cookies = None
    for handler in target.handlers:
        if isinstance(handler, urllib.request.HTTPCookieProcessor):
            target_cookies = handler.cookiejar
    if target_cookies is None:
        raise RuntimeError("в opener нет обработчика куки")
    for handler in source.handlers:
        if isinstance(handler, urllib.request.HTTPCookieProcessor):
            for item in handler.cookiejar:
                target_cookies.set_cookie(item)
    return target


def sign_in(base: str, user: str, password: str):
    opener = make_opener(follow=True)
    opener.open(base + "/login", timeout=30).read()
    data = urllib.parse.urlencode(
        {"login": user, "password": password}
    ).encode()
    answer = opener.open(base + "/login", data=data, timeout=30)
    answer.read()
    if answer.status not in (200, 302):
        raise RuntimeError(f"вход не удался: HTTP {answer.status}")
    return opener


def timed(opener, url: str, data: bytes | None = None, timeout: int = 60):
    started = time.perf_counter()
    try:
        response = opener.open(url, data=data, timeout=timeout)
    except urllib.error.HTTPError as error:
        if error.code not in (301, 302, 303, 307, 308):
            raise
        response = error
    body = response.read()
    wall = (time.perf_counter() - started) * 1000.0
    server = response.headers.get("X-Response-Time-ms")
    server_ms = float(server) if server is not None else wall
    return server_ms, wall, len(body), response.status


def percentile(values: list[float], share: float) -> float:
    ordered = sorted(values)
    index = max(math.ceil(share * len(ordered)) - 1, 0)
    return ordered[index]


def summarize(name: str, times: list[float], walls: list[float],
              size: int, status: int):
    return {
        "operation": name,
        "p50": round(statistics.median(times), 1),
        "p95": round(percentile(times, 0.95), 1),
        "max": round(max(times), 1),
        "wall_p50": round(statistics.median(walls), 1),
        "size": size,
        "status": status,
        "samples": len(times),
    }


def measure_get(opener, base: str, name: str, path: str, repeats: int):
    timed(opener, base + path)  # прогрев
    times, walls = [], []
    size, status = 0, 0
    for _ in range(repeats):
        server, wall, size, status = timed(opener, base + path)
        times.append(server)
        walls.append(wall)
    return summarize(name, times, walls, size, status)


def db_connect():
    import psycopg

    conn = psycopg.connect(DSN, autocommit=True)
    conn.execute(f"SET search_path TO {SCHEMA}")
    return conn


def cleanup_measure_objects(conn) -> None:
    rows = conn.execute(
        "SELECT id FROM medics WHERE full_name LIKE '__measure__%'"
    ).fetchall()
    for (medic_id,) in rows:
        conn.execute("DELETE FROM visits WHERE medic_id = %s", (medic_id,))
        conn.execute("DELETE FROM time_slots WHERE medic_id = %s", (medic_id,))
        conn.execute(
            "DELETE FROM medic_procedures WHERE medic_id = %s", (medic_id,)
        )
        conn.execute("DELETE FROM medics WHERE id = %s", (medic_id,))
    conn.execute("DELETE FROM procedures WHERE field = '__measure__'")


def make_measure_case(conn):
    cleanup_measure_objects(conn)
    medic_id = conn.execute(
        "INSERT INTO medics (full_name, field, office, active) "
        "VALUES ('__measure__ Специалист', '__measure__', '000', true) "
        "RETURNING id"
    ).fetchone()[0]
    procedure_id = conn.execute(
        "INSERT INTO procedures (title, field, minutes, price_rub) "
        "VALUES ('__measure__ Услуга', '__measure__', 30, 1000) RETURNING id"
    ).fetchone()[0]
    conn.execute(
        "INSERT INTO medic_procedures (medic_id, procedure_id) VALUES (%s, %s)",
        (medic_id, procedure_id),
    )
    return medic_id, procedure_id


def drop_measure_case(conn, medic_id: int) -> None:
    conn.execute("DELETE FROM visits WHERE medic_id = %s", (medic_id,))
    conn.execute("DELETE FROM time_slots WHERE medic_id = %s", (medic_id,))
    conn.execute(
        "DELETE FROM medic_procedures WHERE medic_id = %s", (medic_id,)
    )
    conn.execute("DELETE FROM medics WHERE id = %s", (medic_id,))
    conn.execute("DELETE FROM procedures WHERE field = '__measure__'")


def vacant_service_id(conn) -> int:
    row = conn.execute(
        "SELECT p.id FROM procedures p "
        "JOIN medic_procedures mp ON mp.procedure_id = p.id "
        "JOIN time_slots ts ON ts.medic_id = mp.medic_id "
        "WHERE p.field <> '__measure__' AND ts.starts_at > now() "
        "  AND ts.minutes >= p.minutes "
        "  AND NOT EXISTS ("
        "      SELECT 1 FROM visits v JOIN time_slots b ON b.id = v.slot_id "
        "      WHERE v.state = 'booked' AND b.medic_id = ts.medic_id "
        "        AND b.starts_at < ts.starts_at "
        "            + make_interval(mins => ts.minutes) "
        "        AND b.starts_at + make_interval(mins => b.minutes) "
        "            > ts.starts_at) "
        "GROUP BY p.id ORDER BY count(*) DESC LIMIT 1"
    ).fetchone()
    if row is None:
        raise RuntimeError("нет услуги со свободными окнами")
    return row[0]


def first_visit_id(opener, base: str) -> int:
    body = opener.open(
        base + "/appointments?page=1&size=20", timeout=30
    ).read().decode("utf-8")
    found = re.search(r"/appointments/(\d+)", body)
    if not found:
        raise RuntimeError("в журнале нет ни одного талона")
    return int(found.group(1))


def measure_booking(opener, base: str, conn, medic_id: int,
                    procedure_id: int, repeats: int):
    opener_post = post_opener(opener)

    start = datetime.now(MOSCOW).replace(
        hour=8, minute=0, second=0, microsecond=0
    ) + timedelta(days=2)
    times, walls = [], []
    size, status = 0, 0
    for index in range(repeats + 1):
        slot_id = conn.execute(
            "INSERT INTO time_slots (medic_id, starts_at, minutes) "
            "VALUES (%s, %s, 30) RETURNING id",
            (medic_id, start + timedelta(minutes=45 * index)),
        ).fetchone()[0]
        data = urllib.parse.urlencode(
            {
                "slot_id": slot_id,
                "service_id": procedure_id,
                "patient_name": "Замерный Пациент",
            }
        ).encode()
        try:
            server, wall, size, status = timed(
                opener_post, base + "/appointments", data=data
            )
            if status != 302:
                raise RuntimeError(
                    f"бронирование вернуло HTTP {status} на слот {slot_id}"
                )
        finally:
            conn.execute("DELETE FROM visits WHERE slot_id = %s", (slot_id,))
            conn.execute("DELETE FROM time_slots WHERE id = %s", (slot_id,))
        if index:
            times.append(server)
            walls.append(wall)
    return summarize("Оформление талона (POST)", times, walls, size, status)


def measure_cancel(opener, base: str, conn, medic_id: int,
                   procedure_id: int, repeats: int):
    opener_post = post_opener(opener)

    start = datetime.now(MOSCOW).replace(
        hour=8, minute=0, second=0, microsecond=0
    ) + timedelta(days=2)
    times, walls = [], []
    size, status = 0, 0
    for index in range(repeats + 1):
        slot_id = conn.execute(
            "INSERT INTO time_slots (medic_id, starts_at, minutes) "
            "VALUES (%s, %s, 30) RETURNING id",
            (medic_id, start + timedelta(minutes=45 * index)),
        ).fetchone()[0]
        visit_id = conn.execute(
            "INSERT INTO visits (slot_id, medic_id, procedure_id, patient, "
            "state, booked_at) VALUES (%s, %s, %s, %s, 'booked', now()) "
            "RETURNING id",
            (slot_id, medic_id, procedure_id, "Замерный Пациент"),
        ).fetchone()[0]
        try:
            server, wall, size, status = timed(
                opener_post,
                base + f"/appointments/{visit_id}/cancel",
                data=b"",
            )
            if status != 302:
                raise RuntimeError(f"аннулирование вернуло HTTP {status}")
        finally:
            conn.execute("DELETE FROM visits WHERE id = %s", (visit_id,))
            conn.execute("DELETE FROM time_slots WHERE id = %s", (slot_id,))
        if index:
            times.append(server)
            walls.append(wall)
    return summarize("Аннулирование талона (POST)", times, walls, size, status)


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--base", default="http://127.0.0.1:8000")
    parser.add_argument("--user", default="registrar")
    parser.add_argument("--password", default="portal")
    parser.add_argument("--repeats", type=int, default=30)
    parser.add_argument("--label", default="run")
    parser.add_argument("--json", default="")
    parser.add_argument("--out", default="")
    args = parser.parse_args()

    conn = db_connect()
    cleanup_measure_objects(conn)
    opener = sign_in(args.base, args.user, args.password)
    visit_id = first_visit_id(opener, args.base)
    service_id = vacant_service_id(conn)
    medic_id, procedure_id = make_measure_case(conn)

    operations = [
        ("Журнал, фильтр по состоянию",
         f"/appointments?status=booked&page=1&size=20"),
        ("Журнал без фильтра", "/appointments?page=1&size=20"),
        ("Карточка талона", f"/appointments/{visit_id}"),
        ("Свободные окна услуги",
         f"/appointments/new?service_id={service_id}"),
        ("Сводка за 30 дней", "/summary"),
        ("Служебная проверка", "/healthz"),
    ]
    results = []
    for name, path in operations:
        results.append(measure_get(opener, args.base, name, path,
                                   args.repeats))
    results.append(measure_booking(opener, args.base, conn, medic_id,
                                   procedure_id, args.repeats))
    results.append(measure_cancel(opener, args.base, conn, medic_id,
                                  procedure_id, args.repeats))
    drop_measure_case(conn, medic_id)
    conn.close()

    conditions = {
        "label": args.label,
        "base": args.base,
        "user": args.user,
        "repeats": args.repeats,
        "warmup": 1,
        "timestamp": datetime.now(MOSCOW).isoformat(timespec="seconds"),
        "appointment_id": visit_id,
        "service_id": service_id,
    }
    if args.out:
        lines = [f"условия: {json.dumps(conditions, ensure_ascii=False)}"]
        lines.append(
            "%-32s %10s %10s %10s %12s %8s"
            % ("операция", "p50, мс", "p95, мс", "макс, мс",
               "ответ, байт", "статус")
        )
        for row in results:
            lines.append(
                "%-32s %10.1f %10.1f %10.1f %12d %8d"
                % (row["operation"], row["p50"], row["p95"], row["max"],
                   row["size"], row["status"])
            )
        lines.append(
            "прогрев: 1 запрос на операцию; время — заголовок "
            "X-Response-Time-ms; размер — тело ответа"
        )
        text = "\n".join(lines) + "\n"
        print(text, end="")
        with open(args.out, "w", encoding="utf-8") as handle:
            handle.write(text)

    payload = {"conditions": conditions, "operations": results}
    if args.json:
        with open(args.json, "w", encoding="utf-8") as handle:
            json.dump(payload, handle, ensure_ascii=False, indent=2)
    if not args.out:
        print(json.dumps(payload, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
