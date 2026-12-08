#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Генерация рисунков для курсовых работ."""
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
plt.rcParams["font.family"] = "DejaVu Sans"
plt.rcParams["font.size"] = 11


def fig45():
    d = ROOT / "works" / "45-rangulov"
    d.mkdir(parents=True, exist_ok=True)

    labels = ["Транспортные\nзатраты", "Складские\nзатраты", "Содержание\nзапасов",
              "Административ-\nные затраты", "Потери"]
    sizes = [47.8, 25.0, 15.0, 8.0, 4.2]
    colors = ["#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5"]
    fig, ax = plt.subplots(figsize=(7.0, 4.4), dpi=150)
    w, _ = ax.pie(sizes, colors=colors, startangle=90,
                  wedgeprops=dict(width=0.42, edgecolor="white"))
    ax.legend(w, [f"{l.replace(chr(10), ' ')} — {s:.1f} %" for l, s in zip(labels, sizes)],
              loc="center left", bbox_to_anchor=(0.92, 0.5), frameon=False, fontsize=9)
    ax.set(aspect="equal")
    ax.set_title("Структура логистических затрат, 2024 г.", fontsize=12)
    fig.tight_layout()
    fig.savefig(d / "fig1.png", bbox_inches="tight")
    plt.close(fig)

    years = ["2022", "2023", "2024"]
    lz = [52.0, 58.7, 65.3]
    share = [8.1, 8.2, 8.4]
    fig, ax1 = plt.subplots(figsize=(7.0, 4.2), dpi=150)
    bars = ax1.bar(years, lz, width=0.45, color="#4472C4", label="Логистические затраты, млн руб.")
    ax1.bar_label(bars, fmt="%.1f", fontsize=10)
    ax1.set_ylabel("млн руб.")
    ax1.set_ylim(0, 80)
    ax2 = ax1.twinx()
    ax2.plot(years, share, color="#C00000", marker="o", linewidth=2,
             label="Доля в выручке, %")
    for x, y in zip(years, share):
        ax2.annotate(f"{y:.1f} %", (x, y), textcoords="offset points",
                     xytext=(0, 8), ha="center", fontsize=10, color="#C00000")
    ax2.set_ylabel("%")
    ax2.set_ylim(7.5, 9.0)
    ax1.grid(axis="y", linestyle=":", alpha=0.5)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", fontsize=9,
               frameon=False)
    ax1.set_title("Динамика логистических затрат предприятия", fontsize=12)
    fig.tight_layout()
    fig.savefig(d / "fig2.png", bbox_inches="tight")
    plt.close(fig)
    print("45-rangulov: fig1.png, fig2.png")


def fig19():
    d = ROOT / "works" / "19-negmatov"
    d.mkdir(parents=True, exist_ok=True)

    labels = ["Прочие", "Страховки и налоги", "Ремонт и ТО",
              "Амортизация и лизинг", "Оплата труда водителей", "Топливо"]
    vals = [4, 7, 11, 18, 22, 38]
    colors = ["#A5A5A5", "#FFC000", "#ED7D31", "#5B9BD5", "#70AD47", "#4472C4"]
    fig, ax = plt.subplots(figsize=(7.0, 4.2), dpi=150)
    bars = ax.barh(labels, vals, color=colors, height=0.6)
    ax.bar_label(bars, fmt="%d %%" , fontsize=10, padding=3)
    ax.set_xlim(0, 45)
    ax.set_xlabel("доля в эксплуатационных затратах, %")
    ax.grid(axis="x", linestyle=":", alpha=0.5)
    ax.set_title("Структура эксплуатационных затрат, 2024 г.", fontsize=12)
    fig.tight_layout()
    fig.savefig(d / "fig1.png", bbox_inches="tight")
    plt.close(fig)

    years = ["2022", "2023", "2024"]
    k_probega = [62, 64, 66]
    k_guzopod = [78, 80, 81]
    fig, ax = plt.subplots(figsize=(7.0, 4.2), dpi=150)
    ax.plot(years, k_probega, color="#4472C4", marker="o", linewidth=2,
            label="Коэффициент использования пробега")
    ax.plot(years, k_guzopod, color="#70AD47", marker="s", linewidth=2,
            label="Коэффициент использования грузоподъёмности")
    ax.axhline(80, color="#C00000", linestyle="--", linewidth=1.5,
               label="Норматив коэффициента пробега (80 %)")
    ax.axhline(85, color="#ED7D31", linestyle=":", linewidth=1.5,
               label="Норматив коэффициента грузоподъёмности (85 %)")
    for x, y in zip(years, k_probega):
        ax.annotate(f"{y}", (x, y), textcoords="offset points", xytext=(0, -14),
                    ha="center", fontsize=10, color="#4472C4")
    for x, y in zip(years, k_guzopod):
        ax.annotate(f"{y}", (x, y), textcoords="offset points", xytext=(0, 8),
                    ha="center", fontsize=10, color="#70AD47")
    ax.set_ylim(55, 95)
    ax.set_ylabel("%")
    ax.grid(axis="y", linestyle=":", alpha=0.5)
    ax.legend(loc="lower right", fontsize=8.5, frameon=False)
    ax.set_title("Показатели использования транспортных средств", fontsize=12)
    fig.tight_layout()
    fig.savefig(d / "fig2.png", bbox_inches="tight")
    plt.close(fig)
    print("19-negmatov: fig1.png, fig2.png")


def fig39():
    d = ROOT / "works" / "39-mamatkulov"
    d.mkdir(parents=True, exist_ok=True)

    labels = ["Пересортица при\nкомплектации", "Недостачи\nтовара",
              "Повреждение\nтовара", "Скидки и\nкомпенсации"]
    vals = [1.9, 1.1, 0.8, 0.6]
    colors = ["#4472C4", "#ED7D31", "#A5A5A5", "#FFC000"]
    fig, ax = plt.subplots(figsize=(7.0, 4.4), dpi=150)
    w, _ = ax.pie(vals, colors=colors, startangle=90,
                  wedgeprops=dict(width=0.42, edgecolor="white"))
    total = sum(vals)
    ax.legend(w, [f"{l.replace(chr(10), ' ')} — {v:.1f} млн руб. ({v/total*100:.1f} %)"
                  for l, v in zip(labels, vals)],
              loc="center left", bbox_to_anchor=(0.9, 0.5), frameon=False, fontsize=9)
    ax.set(aspect="equal")
    ax.set_title("Структура потерь от ошибок распределения, 2024 г.", fontsize=12)
    fig.tight_layout()
    fig.savefig(d / "fig1.png", bbox_inches="tight")
    plt.close(fig)

    fig, ax1 = plt.subplots(figsize=(7.0, 4.2), dpi=150)
    bars = ax1.bar(range(len(vals)), vals, width=0.55,
                   color=["#4472C4", "#ED7D31", "#A5A5A5", "#FFC000"])
    ax1.bar_label(bars, fmt="%.1f", fontsize=10)
    ax1.set_xticks(range(len(vals)))
    ax1.set_xticklabels(["Пересортица", "Недостачи", "Повреждения", "Просрочка"],
                        fontsize=9)
    ax1.set_ylabel("млн руб.")
    ax1.set_ylim(0, 2.3)
    cum, s = [], 0
    for v in vals:
        s += v
        cum.append(s / total * 100)
    ax2 = ax1.twinx()
    ax2.plot(range(len(vals)), cum, color="#C00000", marker="o", linewidth=2)
    for x, y in zip(range(len(vals)), cum):
        ax2.annotate(f"{y:.1f} %", (x, y), textcoords="offset points",
                     xytext=(6, 6), fontsize=9, color="#C00000")
    ax2.set_ylabel("накопленная доля, %")
    ax2.set_ylim(0, 115)
    ax1.grid(axis="y", linestyle=":", alpha=0.5)
    ax1.set_title("Диаграмма Парето потерь от ошибок распределения", fontsize=12)
    fig.tight_layout()
    fig.savefig(d / "fig2.png", bbox_inches="tight")
    plt.close(fig)
    print("39-mamatkulov: fig1.png, fig2.png")


if __name__ == "__main__":
    fig45()
    fig19()
    fig39()
