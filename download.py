#!/usr/bin/env python3
"""Скачивание таблиц ЕРСОП для спецификации «ранжирование проверок по риску».

Python 3.10, pip install requests
  python download_ersop.py --dry-run     # только размеры, ничего не качает
  python download_ersop.py               # спросит подтверждение и скачает
  python download_ersop.py --yes         # без вопроса
  python download_ersop.py --only OBJ    # только файлы, в имени которых есть OBJ

Что умеет: докачка оборванных загрузок (.part), пропуск уже скачанных файлов
с совпадающим размером, повторные попытки, проверка размера и места на диске,
manifest.json и первая строка каждого CSV (чтобы сверить колонки).
"""

import argparse
import json
import shutil
import sys
import time
from pathlib import Path
from urllib.parse import quote, urlsplit, urlunsplit

import requests

S3 = "s3.sdu.gov.kz/magda-datasets"


def both(path):
    """Один и тот же файл по http и https: в каталоге портала встречаются оба варианта."""
    return [f"http://{S3}/{path}", f"https://{S3}/{path}"]


# Ссылки на ERSOP_PROD_CHK_LIST_FC.csv и ERSOP_OBJ.xlsx взяты из профилей и страницы датасета.
# Ссылка на ERSOP_PROD_GET_CHK_FC.csv ВЫВЕДЕНА по шаблону имён (в каталоге есть таблица
# ERSOP_PROD_GET_CHK_FC без суффикса _preview); скрипт проверяет её HEAD-запросом.
TARGETS = [
    {
        "name": "ERSOP_PROD_GET_CHK_FC.csv",
        "why": "проверки: даты, BIN, тип, результат (обязательно для спеки)",
        "urls": both("ERSOP_PROD_GET_CHK_FC.csv"),
        "fallback": both("ERSOP_PROD_GET_CHK_FC_preview.csv"),
    },
    {
        "name": "ERSOP_PROD_CHK_LIST_FC.csv",
        "why": "проверочные листы, нарушения (≈2,4 ГБ)",
        "urls": both("ERSOP_PROD_CHK_LIST_FC.csv"),
    },
    {
        "name": "Проверочные листы завершенных проверок.csv",
        "why": "свежая версия листов, id уникален (для сверки G1)",
        "urls": both("ersop/Проверочные листы завершенных проверок.csv"),
    },
    {
        "name": "ERSOP_OBJ.xlsx",
        "why": "объекты проверок: REG_ID, адрес",
        "urls": both("ERSOP_OBJ.xlsx"),
    },
    {
        "name": "Проверочный лист.csv",
        "why": "возможно справочник листов (не проверялось)",
        "urls": both("ersop/Проверочный лист.csv"),
    },
]


def enc(url):
    p = urlsplit(url)
    return urlunsplit((p.scheme, p.netloc, quote(p.path), p.query, ""))


def probe(url):
    """Возвращает (размер в байтах, поддерживает ли Range) или None, если файла нет/недоступен."""
    u = enc(url)
    try:
        r = requests.head(u, allow_redirects=True, timeout=60)
        if r.status_code == 200 and r.headers.get("Content-Length", "").isdigit():
            return (
                int(r.headers["Content-Length"]),
                "bytes" in r.headers.get("Accept-Ranges", "").lower(),
            )
        if r.status_code == 404:
            return None
    except requests.RequestException:
        pass
    try:  # некоторые серверы не отвечают на HEAD
        with requests.get(
            u, headers={"Range": "bytes=0-0"}, timeout=60, stream=True
        ) as r:
            if r.status_code == 206 and "/" in r.headers.get("Content-Range", ""):
                total = r.headers["Content-Range"].split("/")[-1]
                if total.isdigit():
                    return int(total), True
            if r.status_code == 200 and r.headers.get("Content-Length", "").isdigit():
                return int(r.headers["Content-Length"]), False
    except requests.RequestException:
        pass
    return None


def human(n):
    return f"{n / 1e9:.2f} ГБ" if n >= 1e9 else f"{n / 1e6:.1f} МБ"


def download(url, dest, size, ranges, retries=6):
    part = dest.with_name(dest.name + ".part")
    have = part.stat().st_size if part.exists() else 0
    if have > size or (have and not ranges):
        part.unlink()
        have = 0
    last_print = -1
    for attempt in range(1, retries + 1):
        try:
            headers = {"Range": f"bytes={have}-"} if have else {}
            with requests.get(
                enc(url), headers=headers, stream=True, timeout=(30, 120)
            ) as r:
                if r.status_code == 416:  # уже скачано целиком
                    break
                r.raise_for_status()
                if have and r.status_code != 206:  # сервер проигнорировал Range
                    have = 0
                with open(part, "ab" if have else "wb") as f:
                    for chunk in r.iter_content(1 << 20):
                        f.write(chunk)
                        have += len(chunk)
                        pct = int(have * 100 / size) if size else 100
                        if pct // 10 != last_print:
                            last_print = pct // 10
                            print(
                                f"    {pct:3d}%  {human(have)} из {human(size)}",
                                flush=True,
                            )
            if have >= size:
                break
        except (requests.RequestException, OSError) as e:
            have = part.stat().st_size if part.exists() else 0
            print(
                f"    сбой ({type(e).__name__}: {e}); попытка {attempt}/{retries}, докачка с {human(have)}",
                flush=True,
            )
            time.sleep(min(30, 2**attempt))
    final = part.stat().st_size if part.exists() else 0
    if final != size:
        raise RuntimeError(
            f"размер {final} не совпал с ожидаемым {size}; файл оставлен как {part.name}, запусти скрипт ещё раз"
        )
    part.rename(dest)


def first_line(path):
    with open(path, "rb") as f:
        line = f.readline(200_000)
    text = line.decode("utf-8-sig", "replace").rstrip("\r\n")
    return text, text.count(",") + 1


def main():
    ap = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    ap.add_argument("--dest", default="data/raw/ersop_full")
    ap.add_argument("--only", help="подстрока в имени файла")
    ap.add_argument(
        "--dry-run", action="store_true", help="только проверить ссылки и размеры"
    )
    ap.add_argument("--yes", action="store_true", help="не спрашивать подтверждение")
    a = ap.parse_args()

    dest_dir = Path(a.dest)
    dest_dir.mkdir(parents=True, exist_ok=True)
    targets = [t for t in TARGETS if not a.only or a.only.lower() in t["name"].lower()]

    plan = []
    print("Проверяю ссылки и размеры...")
    for t in targets:
        found = None
        for u in t["urls"]:
            pr = probe(u)
            if pr:
                found = (u, *pr, False)
                break
        if not found:
            for u in t.get("fallback", []):
                pr = probe(u)
                if pr:
                    found = (u, *pr, True)
                    break
        if not found:
            print(
                f"  НЕ НАЙДЕН  {t['name']}: ни одна ссылка не открылась. Возьми ссылку со страницы датасета и добавь в TARGETS."
            )
            plan.append({**t, "status": "not_found"})
            continue
        u, size, ranges, is_fallback = found
        mark = (
            "  [ВНИМАНИЕ: только файл-превью, полного файла по этой ссылке нет]"
            if is_fallback
            else ""
        )
        print(f"  найден     {t['name']}: {human(size)}{mark}\n             {u}")
        row = {
            **t,
            "status": "ok",
            "url": u,
            "size": size,
            "ranges": ranges,
            "fallback_used": is_fallback,
        }
        if (
            is_fallback
        ):  # файл-превью не должен выглядеть как полный: сохраняем под своим именем
            row["name"] = Path(t["name"]).stem + "_preview" + Path(t["name"]).suffix
        plan.append(row)

    todo = []
    for p in plan:
        if p["status"] != "ok":
            continue
        dest = dest_dir / p["name"]
        if dest.exists() and dest.stat().st_size == p["size"]:
            p["status"] = "already_have"
        else:
            todo.append(p)
    need = sum(p["size"] for p in todo)
    print(f"\nК скачиванию: {len(todo)} файл(ов), {human(need)}")
    if a.dry_run or not todo:
        return
    free = shutil.disk_usage(dest_dir).free
    if free < need * 1.1:
        sys.exit(
            f"Мало места: свободно {human(free)}, нужно примерно {human(int(need * 1.1))}."
        )
    if not a.yes:
        if not sys.stdin.isatty() or input("Скачать? [y/N] ").strip().lower() not in (
            "y",
            "yes",
            "д",
            "да",
        ):
            sys.exit("Отменено (для запуска без вопроса используй --yes).")

    for p in todo:
        dest = dest_dir / p["name"]
        print(f"\n>> {p['name']} ({human(p['size'])})")
        try:
            download(p["url"], dest, p["size"], p["ranges"])
            p["status"] = "downloaded"
        except Exception as e:  # noqa: BLE001
            p["status"] = f"error: {e}"
            print(f"   ОШИБКА: {e}")

    manifest = []
    print("\nИтог:")
    for p in plan:
        dest = dest_dir / p["name"]
        row = {
            "name": p["name"],
            "status": p["status"],
            "url": p.get("url"),
            "bytes": p.get("size"),
            "path": str(dest) if dest.exists() else None,
            "fallback_used": p.get("fallback_used", False),
        }
        if dest.exists() and dest.suffix.lower() == ".csv":
            header, ncols = first_line(dest)
            row["header"], row["columns"] = header, ncols
            print(f"  {p['name']}: {p['status']}, колонок {ncols}\n    {header[:300]}")
        else:
            print(f"  {p['name']}: {p['status']}")
        manifest.append(row)
    (dest_dir / "manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    print(f"\nГотово: {dest_dir / 'manifest.json'}")


if __name__ == "__main__":
    main()
