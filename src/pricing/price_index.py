"""Переносимый индексатор прайс-листов поставщиков (SQLite) и поиск цен.

Не привязан к ОС, локальным путям или конкретной нейросети.
Пути настраиваются через переменные окружения:
  TENDER_PRICES_DIR  — папка с прайсами (по умолчанию <repo>/local_state/prices)
  TENDER_INDEX_PATH  — путь к SQLite-индексу (по умолчанию <repo>/local_state/price_index.sqlite)
"""
from __future__ import annotations

import os
import re
import sqlite3
from pathlib import Path
from typing import Iterable

REPO_ROOT = Path(__file__).resolve().parent.parent.parent
DEFAULT_PRICES_DIR = Path(os.environ.get("TENDER_PRICES_DIR", REPO_ROOT / "local_state" / "prices"))
DEFAULT_INDEX_PATH = Path(os.environ.get("TENDER_INDEX_PATH", REPO_ROOT / "local_state" / "price_index.sqlite"))


def normalize_text(text: str) -> str:
    s = (text or "").lower().replace("ё", "е")
    s = re.sub(r"\bdn\s*[-–]?\s*(\d+)", r"ду\1", s)
    s = re.sub(r"\bду\s*[-–]?\s*(\d+)", r"ду\1", s)
    s = re.sub(r"\bpn\s*[-–]?\s*(\d+)", r"ру\1", s)
    s = re.sub(r"\bру\s*[-–]?\s*(\d+)", r"ру\1", s)
    s = re.sub(r"[^\wа-яa-z0-9.,/]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def to_float(val) -> float | None:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val) if val > 0 else None
    s = str(val).strip().replace("\xa0", "").replace(" ", "").replace(",", ".")
    s = re.sub(r"[^\d.]", "", s)
    if not s:
        return None
    try:
        v = float(s)
        return v if v > 0 else None
    except ValueError:
        return None


def iter_stk(path: Path) -> Iterable[tuple]:
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    for i, r in enumerate(ws.iter_rows(values_only=True)):
        if i == 0 or not r or len(r) < 10:
            continue
        code = str(r[0] or "").strip()
        name = str(r[1] or "").strip()
        spec = str(r[2] or "").strip()
        art = str(r[3] or "").strip()
        country = str(r[6] or "").strip()
        unit = str(r[7] or "шт").strip()
        price = to_float(r[9]) or to_float(r[8])
        stock = str(r[11] or "").strip() if len(r) > 11 else ""
        if not name or not price:
            continue
        full = " ".join(x for x in (name, spec, art) if x)
        sku = f"{code} / {art}".strip(" /")
        yield ("СТК", sku, full, normalize_text(full), unit, price, country, stock)
    wb.close()


def iter_danfoss(path: Path) -> Iterable[tuple]:
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    for i, r in enumerate(ws.iter_rows(values_only=True)):
        if i < 3 or not r or len(r) < 7:
            continue
        art = str(r[1] or "").strip()
        model = str(r[2] or "").strip()
        stock = str(r[5] or "").strip()
        price = to_float(r[6])
        if not model or not price:
            continue
        full = f"Danfoss {model} {art}".strip()
        yield ("Мотор Данфос", art, full, normalize_text(full), "шт", price, "", stock)
    wb.close()


def iter_trubozapor(path: Path) -> Iterable[tuple]:
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    for sheet in wb.sheetnames:
        if sheet.lower().startswith("услов"):
            continue
        ws = wb[sheet]
        for r in ws.iter_rows(values_only=True):
            if not r:
                continue
            for name_idx, price_idx in ((1, 2), (5, 6)):
                if len(r) > price_idx:
                    name = str(r[name_idx] or "").strip()
                    price = to_float(r[price_idx])
                    if name and price and len(name) > 4:
                        yield ("Трубозапор", sheet, name, normalize_text(name), "шт", price, "", "")
    wb.close()


def iter_valtec(path: Path) -> Iterable[tuple]:
    import xlrd

    wb = xlrd.open_workbook(path)
    ws = wb.sheet_by_index(0)
    for i in range(4, ws.nrows):
        r = ws.row_values(i)
        if len(r) < 17:
            continue
        art = str(r[4] or "").strip()
        name = str(r[7] or "").strip()
        unit = str(r[14] or "шт").strip()
        price = to_float(r[16]) or to_float(r[15])
        if not name or not price:
            continue
        full = f"{name} {art}".strip()
        yield ("Валтек (МОЦ)", art, full, normalize_text(full), unit, price, "", "")


def iter_vivaldo(path: Path) -> Iterable[tuple]:
    import xlrd

    wb = xlrd.open_workbook(path)
    ws = wb.sheet_by_index(0)
    for i in range(10, ws.nrows):
        r = ws.row_values(i)
        if len(r) < 9:
            continue
        art = str(r[1] or "").strip()
        name = str(r[2] or "").strip()
        stock = str(r[6] or "").strip()
        price = to_float(r[8])
        if not name or not price:
            continue
        yield ("Вивальдо", art, name, normalize_text(name), "шт", price, "", stock)


def iter_santim(path: Path) -> Iterable[tuple]:
    import xlrd

    wb = xlrd.open_workbook(path)
    for ws in wb.sheets():
        if ws.name.lower() in ("оглавление", "инструкция"):
            continue
        for i in range(ws.nrows):
            r = ws.row_values(i)
            if len(r) < 8:
                continue
            art = str(r[1] or "").strip()
            name = str(r[2] or "").strip()
            unit = str(r[3] or "шт").strip()
            price = to_float(r[7]) or to_float(r[6])
            if not name or not price or not art:
                continue
            yield ("Сантим", art, name, normalize_text(name), unit, price, "", "")


def build_index(prices_dir: Path = DEFAULT_PRICES_DIR, index_path: Path = DEFAULT_INDEX_PATH) -> dict[str, int]:
    index_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = index_path.with_suffix(".tmp.sqlite")
    if tmp_path.exists():
        tmp_path.unlink()

    conn = sqlite3.connect(tmp_path)
    cur = conn.cursor()
    cur.execute(
        """
        CREATE TABLE items (
            id INTEGER PRIMARY KEY,
            supplier TEXT,
            sku TEXT,
            name TEXT,
            name_norm TEXT,
            unit TEXT,
            price REAL,
            country TEXT,
            stock TEXT
        )
        """
    )

    counts: dict[str, int] = {}
    for p in sorted(prices_dir.iterdir()):
        low = p.name.lower()
        rows = None
        if "стк" in low and low.endswith(".xlsx"):
            rows = iter_stk(p)
        elif "данфос" in low and low.endswith(".xlsx"):
            rows = iter_danfoss(p)
        elif "трубозапор" in low and low.endswith(".xlsx"):
            rows = iter_trubozapor(p)
        elif "валтек" in low and low.endswith(".xls"):
            rows = iter_valtec(p)
        elif "вивальдо" in low and low.endswith(".xls"):
            rows = iter_vivaldo(p)
        elif "сантим" in low and low.endswith(".xls"):
            rows = iter_santim(p)
        if rows is None:
            continue
        batch = list(rows)
        cur.executemany(
            "INSERT INTO items (supplier, sku, name, name_norm, unit, price, country, stock) VALUES (?,?,?,?,?,?,?,?)",
            batch,
        )
        counts[p.name] = len(batch)

    cur.execute("CREATE INDEX idx_norm ON items(name_norm)")
    conn.commit()
    conn.close()
    os.replace(tmp_path, index_path)
    return counts


def extract_key_tokens(query: str) -> tuple[list[str], str | None, str | None, str | None]:
    norm = normalize_text(query)
    du = re.search(r"ду\d+", norm)
    ru = re.search(r"ру\d+", norm)
    du_tok = du.group(0) if du else None
    ru_tok = ru.group(0) if ru else None
    # Тип изделия (чтобы кран не матчил фланец или заглушку)
    kind = None
    for kw in ("задвижк", "клапан", "вентил", "кран", "затвор", "фланец", "отвод", "тройник", "переход", "насос", "манометр"):
        if kw in norm:
            kind = kw
            break
    # Выделяем марку арматуры, исключая марки стали (12х18н10т, 09г2с, 15хм и т.п.)
    raw_marks = re.findall(r"\b(?:\d{2}[а-я]{1,3}\d+[а-я0-9]*|кмф[а-я0-9-]*|кшх|квр[- ]?\d+|фб|пз\.\d+)\b", norm)
    marks = [m for m in raw_marks if not re.match(r"^(?:12х18|08х18|09г2|15хм|20х13|30хгса|ст\d+)", m)]
    return marks, du_tok, ru_tok, kind


def search_position(query: str, index_path: Path = DEFAULT_INDEX_PATH, limit: int = 5) -> list[dict]:
    marks, du_tok, ru_tok, kind = extract_key_tokens(query)
    if not marks:
        return []
    conn = sqlite3.connect(index_path)
    cur = conn.cursor()

    where: list[str] = []
    params: list[str] = []
    for m in marks[:2]:
        where.append("name_norm LIKE ?")
        params.append(f"%{m}%")
    if du_tok:
        where.append("name_norm LIKE ?")
        params.append(f"%{du_tok}%")

    sql = f"SELECT supplier, sku, name, unit, price, country, stock FROM items WHERE {' AND '.join(where)} ORDER BY price ASC LIMIT ?"
    rows = cur.execute(sql, params + [limit * 8]).fetchall()
    conn.close()

    # Фильтруем: точный Ду, совпадение типа изделия, без уценки (УЦ)
    results = []
    for sup, sku, name, unit, price, country, stock in rows:
        nn = normalize_text(name)
        if re.search(r"\bуц\b|уценк", nn):
            continue
        if du_tok and not re.search(rf"\b{re.escape(du_tok)}\b", nn):
            continue
        if kind:
            if kind in ("клапан", "вентил"):
                if "клапан" not in nn and "вентил" not in nn:
                    continue
            elif kind not in nn:
                continue
        ru_match = bool(ru_tok and re.search(rf"\b{re.escape(ru_tok)}\b", nn))
        results.append(
            {
                "supplier": sup,
                "sku": sku,
                "name": name,
                "unit": unit,
                "price": round(price, 2),
                "country": country,
                "stock": stock,
                "ru_match": ru_match,
            }
        )
    results.sort(key=lambda x: (not x["ru_match"], x["price"]))
    return results[:limit]


if __name__ == "__main__":
    counts = build_index()
    total = sum(counts.values())
    print(f"Indexed {total} rows:")
    for k, v in counts.items():
        print(f"  {k}: {v}")
