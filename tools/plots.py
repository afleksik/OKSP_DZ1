"""Графики к отчёту по ДЗ 1."""
from __future__ import annotations

import argparse
import json
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib import rcParams  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "measurements"

INK = "#211f1b"
MUTED = "#777167"
ACCENT = "#bd4f2c"
GOLD = "#d8a25a"
DARK = "#2b3038"
GRID = "#ddd4c4"

SHORT = {
    "Журнал, фильтр по состоянию": "Журнал\nс фильтром",
    "Журнал без фильтра": "Журнал\nбез фильтра",
    "Карточка талона": "Карточка\nталона",
    "Свободные окна услуги": "Свободные\nокна",
    "Сводка за 30 дней": "Сводка\nза 30 дней",
    "Служебная проверка": "Служебная\nпроверка",
    "Оформление талона (POST)": "Оформление\nталона",
    "Аннулирование талона (POST)": "Аннулирование\nталона",
}


def load(label: str):
    with open(OUT / f"{label}.json", encoding="utf-8") as handle:
        return json.load(handle)


def style():
    rcParams.update(
        {
            "font.family": "DejaVu Sans",
            "font.size": 9,
            "axes.edgecolor": GRID,
            "axes.labelcolor": INK,
            "text.color": INK,
            "xtick.color": MUTED,
            "ytick.color": MUTED,
            "axes.grid": True,
            "grid.color": "#ece5d8",
            "grid.linewidth": 0.7,
            "figure.facecolor": "#fffdf9",
            "axes.facecolor": "#fffdf9",
        }
    )


def response_chart(small, large):
    small_map = {row["operation"]: row for row in small["operations"]}
    large_map = {row["operation"]: row for row in large["operations"]}
    names = [name for name in SHORT if name in small_map and name in large_map]
    labels = [SHORT[name] for name in names]
    left = [small_map[name]["p50"] for name in names]
    right = [large_map[name]["p50"] for name in names]

    fig, ax = plt.subplots(figsize=(7.4, 4.6), dpi=200)
    y = range(len(names))
    height = 0.36
    bars1 = ax.barh([i + height / 2 for i in y], left, height,
                    color=GOLD, label="малое наполнение")
    bars2 = ax.barh([i - height / 2 for i in y], right, height,
                    color=ACCENT, label="рабочее наполнение")
    ax.set_yticks(list(y))
    ax.set_yticklabels(labels)
    ax.invert_yaxis()
    ax.set_xscale("log")
    ax.set_xlabel("медиана времени ответа, мс (логарифмическая шкала)")
    ax.set_xlim(0.15, 400)
    ax.grid(axis="y", visible=False)
    for bars, color in ((bars1, MUTED), (bars2, INK)):
        for bar in bars:
            width = bar.get_width()
            ax.text(width * 1.12, bar.get_y() + bar.get_height() / 2,
                    f"{width:.1f}", va="center", fontsize=7.5, color=color)
    ax.legend(loc="lower right", frameon=False)
    ax.set_title("Время ответа на двух объёмах данных", loc="left",
                 fontsize=11, fontweight="bold", pad=10)
    fig.tight_layout()
    fig.savefig(OUT / "fig-response.png", bbox_inches="tight")
    plt.close(fig)


def growth_chart(small, large):
    small_map = {row["operation"]: row for row in small["operations"]}
    large_map = {row["operation"]: row for row in large["operations"]}
    names = [name for name in SHORT if name in small_map and name in large_map]
    growth = [large_map[name]["p50"] / small_map[name]["p50"] for name in names]
    labels = [SHORT[name].replace("\n", " ") for name in names]
    colors = [ACCENT if value >= 10 else GOLD if value >= 3 else "#b9b1a3"
              for value in growth]

    fig, ax = plt.subplots(figsize=(7.4, 4.2), dpi=200)
    bars = ax.barh(labels, growth, color=colors, height=0.55)
    ax.invert_yaxis()
    ax.set_xlabel("во сколько раз выросла медиана (рабочее / малое)")
    ax.grid(axis="y", visible=False)
    ax.axvline(1, color=MUTED, linewidth=0.8, linestyle="--")
    for bar, value in zip(bars, growth):
        ax.text(value + 0.5, bar.get_y() + bar.get_height() / 2,
                f"×{value:.1f}", va="center", fontsize=7.5, color=INK)
    ax.set_xlim(0, max(growth) * 1.18)
    ax.set_title("Рост времени ответа при переходе к рабочему объёму",
                 loc="left", fontsize=11, fontweight="bold", pad=10)
    fig.tight_layout()
    fig.savefig(OUT / "fig-growth.png", bbox_inches="tight")
    plt.close(fig)


def breakdown_chart():
    files = [
        ("list", "Журнал\nс фильтром"),
        ("card", "Карточка\nталона"),
        ("new", "Свободные\nокна"),
        ("summary", "Сводка\nза 30 дней"),
    ]
    rows = []
    for key, label in files:
        with open(OUT / f"sloi-large-{key}.json", encoding="utf-8") as handle:
            data = json.load(handle)
        rows.append((label, data["page_ms"], data["db_ms"],
                     data["code_ms"], data["queries_per_operation"]))

    fig, ax = plt.subplots(figsize=(7.4, 3.4), dpi=200)
    y = range(len(rows))
    db = [row[2] for row in rows]
    code = [row[3] for row in rows]
    ax.barh(list(y), db, color=DARK, height=0.5, label="в базе данных")
    ax.barh(list(y), code, left=db, color=GOLD, height=0.5,
            label="в коде приложения")
    ax.set_yticks(list(y))
    ax.set_yticklabels([row[0] for row in rows])
    ax.invert_yaxis()
    ax.set_xlabel("среднее время операции, мс")
    ax.grid(axis="y", visible=False)
    for index, row in enumerate(rows):
        ax.text(row[1] + 3, index, f"{row[1]:.0f} мс · {row[4]:.0f} запр.",
                va="center", fontsize=7.5, color=INK)
    ax.set_xlim(0, max(row[1] for row in rows) * 1.3)
    ax.legend(loc="lower right", frameon=False)
    ax.set_title("Куда уходит время операции на рабочем объёме",
                 loc="left", fontsize=11, fontweight="bold", pad=10)
    fig.tight_layout()
    fig.savefig(OUT / "fig-breakdown.png", bbox_inches="tight")
    plt.close(fig)


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.parse_args()
    style()
    small = load("small")
    large = load("large")
    response_chart(small, large)
    growth_chart(small, large)
    breakdown_chart()
    print("готово:", OUT / "fig-response.png", OUT / "fig-growth.png",
          OUT / "fig-breakdown.png")


if __name__ == "__main__":
    main()
