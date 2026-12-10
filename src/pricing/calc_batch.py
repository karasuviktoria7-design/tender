"""Автоматический подбор цен по индексу прайсов и генерация Excel-расчётов.

Использует price_index.py (SQLite-индекс прайсов).
Запуск: .venv/bin/python src/pricing/calc_batch.py
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

sys.path.insert(0, str(Path(__file__).resolve().parent))
from price_index import DEFAULT_INDEX_PATH, REPO_ROOT, search_position

DATA_DIR = REPO_ROOT / "src" / "data"
OUT_DIR = REPO_ROOT / "local_state" / "pricing_out"
OUT_DIR.mkdir(parents=True, exist_ok=True)

ST = {
    "ok": "Прайс поставщика",
    "site": "Сайт партнёра",
    "web": "Интернет",
    "est": "Оценка",
    "req": "Нужно запрашивать",
}
FILL = {
    "ok": "DCFCE7",
    "site": "DBEAFE",
    "web": "FEF3C7",
    "est": "FEF3C7",
    "req": "FEE2E2",
}


def build_excel(tender: dict, rows_out: list[dict], delivery_cost: int, out_path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Расчёт"
    bold = Font(bold=True)
    thin = Side(style="thin", color="CCCCCC")

    ws["A1"] = f"Просчёт закупки № {tender['id']} — {tender['name']}"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = f"Подача до {tender.get('deadline', '')} · {tender.get('organizer', '')}"
    dlv = tender.get("delivery") or {}
    ws["A3"] = f"Поставка: {dlv.get('terms', '')} {dlv.get('address', '')} (срок: {dlv.get('deadline') or 'по ТЗ'})"
    ws["A4"] = "НМЦ: не указана (скрыта/отсутствует)"

    hdr = [
        "№",
        "Позиция",
        "Кол-во",
        "Ед.",
        "НМЦ за ед. с НДС",
        "Закупка за ед. с НДС",
        "Закупка итого",
        "Наценка",
        "Цена продажи за ед.",
        "Продажа итого",
        "Где нашли цену",
        "Комментарий",
        "Точно по ТЗ / аналог",
        "Источник",
        "Артикул / модель",
    ]
    ws.append([])
    ws.append(hdr)
    h = 6
    for c in ws[h]:
        c.font = bold
        c.fill = PatternFill("solid", fgColor="E5E7EB")
        c.alignment = Alignment(wrap_text=True, vertical="center")

    ws["Q4"] = "Наценка по умолчанию"
    ws["R4"] = 0.15
    ws["R4"].number_format = "0%"

    for idx, r in enumerate(rows_out, 1):
        rr = h + idx
        ws.append(
            [
                idx,
                r["n"],
                r["q"],
                r["u"],
                None,
                r["c"],
                f"=C{rr}*F{rr}",
                "=$R$4",
                f"=F{rr}*(1+H{rr})",
                f"=C{rr}*I{rr}",
                ST[r["s"]],
                r["src"],
                r["m"],
                r["so"],
                r["a"],
            ]
        )
        ws[f"K{rr}"].fill = PatternFill("solid", fgColor=FILL[r["s"]])
        ws[f"H{rr}"].number_format = "0%"
        for col in "EFGIJ":
            ws[f"{col}{rr}"].number_format = "# ##0.00"

    last = h + len(rows_out)
    ws.append([])
    a = last + 2
    ws[f"B{a}"] = "Доставка (оценка ТК из Москвы)"
    ws[f"G{a}"] = delivery_cost
    ws[f"B{a+1}"] = "Итого закупка + доставка"
    ws[f"G{a+1}"] = f"=SUM(G{h+1}:G{last})+G{a}"
    ws[f"B{a+1}"].font = bold
    ws[f"B{a+2}"] = "Итого продажа (с наценкой 15%)"
    ws[f"J{a+2}"] = f"=SUM(J{h+1}:J{last})"
    ws[f"B{a+2}"].font = bold
    ws[f"B{a+3}"] = "Маржа, ₽"
    ws[f"J{a+3}"] = f"=J{a+2}-G{a+1}"

    for rr in range(a, a + 4):
        for col in "GJ":
            if ws[f"{col}{rr}"].number_format == "General":
                ws[f"{col}{rr}"].number_format = "# ##0"

    for col, w in zip("ABCDEFGHIJKLMNO", [5, 52, 8, 7, 14, 15, 15, 9, 15, 15, 18, 48, 16, 20, 32]):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=h, max_row=last):
        for c in row[:15]:
            c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
            c.alignment = Alignment(wrap_text=True, vertical="top")

    ws2 = wb.create_sheet("Важно")
    ws2.append([f"Оплата: {tender.get('payment', '')}"])
    ws2.append([f"Оговорки: {tender.get('disclaimers', '')}"])
    ws2.append(["Подача заявок выборочно по позициям — можно подавать только на позиции с найденной ценой."])
    ws2.column_dimensions["A"].width = 110

    wb.save(out_path)


def run() -> None:
    tenders = json.loads((DATA_DIR / "collected_2026-12-10.json").read_text(encoding="utf-8"))
    summary = []

    for t in tenders:
        rows_out = []
        nok = 0
        nreq = 0
        subtotal = 0.0
        for p in t["positions"]:
            hits = search_position(p["name"], index_path=DEFAULT_INDEX_PATH, limit=3)
            if hits:
                best = hits[0]
                price = best["price"]
                nok += 1
                subtotal += price * p["qty"]
                rows_out.append(
                    {
                        "n": p["name"],
                        "q": p["qty"],
                        "u": p["unit"],
                        "nmc": None,
                        "c": price,
                        "s": "ok",
                        "src": f"{best['supplier']}: {best['name']}" + (f" ({best['country']})" if best["country"] else ""),
                        "m": "Точно/прайс",
                        "so": best["supplier"],
                        "a": best["sku"],
                    }
                )
            else:
                nreq += 1
                rows_out.append(
                    {
                        "n": p["name"],
                        "q": p["qty"],
                        "u": p["unit"],
                        "nmc": None,
                        "c": None,
                        "s": "req",
                        "src": "Нет в прайсах — запросить у поставщика / проверить на сайте партнёра",
                        "m": "—",
                        "so": "не найдено",
                        "a": "",
                    }
                )

        # Оценка доставки из Москвы (~950 км до Кирово-Чепецка, ~1750 км до Верхней Салды)
        delivery_cost = 12000 if nok > 0 else 0
        total_cost = round(subtotal + delivery_cost)
        rec_price = round(total_cost * 1.15) if total_cost > 0 else None

        out_xlsx = OUT_DIR / f"{t['id']}_Расчёт_2026-12-10.xlsx"
        build_excel(t, rows_out, delivery_cost, out_xlsx)

        verdict = "wait" if nok > 0 else "req"
        org_short = t["organizer"].split('"')[1] if '"' in t["organizer"] else t["organizer"]
        item = {
            "no": str(t["id"]),
            "title": f"{org_short}: {t['name']}",
            "dl": t["deadline"],
            "nmc": None,
            "bids": "подача выборочно по позициям",
            "sub": f"{t['payment']}. {t['delivery']['terms']} {t['delivery']['address']}",
            "deliv": t["delivery"]["address"],
            "flags": [
                t["disclaimers"],
                f"Найдено в прайсах {nok} из {len(rows_out)} позиций; остальные {nreq} — запросить у поставщиков (подача выборочная, можно подать только на найденные).",
            ],
            "dcost": delivery_cost,
            "drows": [],
            "cost": total_cost,
            "nok": nok,
            "nsite": 0,
            "nest": 0,
            "nreq": nreq,
            "npos": len(rows_out),
            "full": nreq == 0,
            "verdict": verdict,
            "pos": rows_out,
        }
        summary.append(item)
        print(f"{t['id']} | {t['name'][:38]:38s} | прайс: {nok:2d}/{len(rows_out):2d} | закупка+дост: {total_cost:>9,} ₽ | +15%: {rec_price or 0:>9,} ₽")

    (OUT_DIR / "batch_pricing_2026-12-10.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=1), encoding="utf-8"
    )
    print("Saved:", OUT_DIR / "batch_pricing_2026-12-10.json")


if __name__ == "__main__":
    run()
