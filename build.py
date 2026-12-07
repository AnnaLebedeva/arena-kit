#!/usr/bin/env python3
"""Generate a blind arena from a request and two answers in CSV, TSV, or XLSX."""
import argparse
import csv
from hashlib import sha256
import html
import os
import json
from pathlib import Path
import re
import secrets
from urllib.parse import urlencode, urlsplit, urlunsplit, parse_qsl


ROOT = Path(__file__).resolve().parent


def source_rows(path, tab, delimiter):
    if path.suffix.lower() == ".xlsx":
        try:
            from openpyxl import load_workbook
        except ImportError as exc:
            raise ValueError("Для XLSX установите openpyxl: python3 -m pip install -r requirements.txt") from exc
        book = load_workbook(path, read_only=True, data_only=True)
        try:
            if tab and tab not in book.sheetnames:
                raise ValueError(f"Лист «{tab}» не найден")
            sheet = book[tab] if tab else book.active
            for row_number, row in enumerate(sheet.values, 1):
                cells = ["" if value is None else str(value) for value in row]
                while len(cells) > 3 and cells[-1] == "":
                    cells.pop()
                yield row_number, cells
        finally:
            book.close()
        return
    if path.suffix.lower() not in {".csv", ".tsv"}:
        raise ValueError("Поддерживаются CSV, TSV и XLSX")
    if tab:
        raise ValueError("--sheet указан для текстового файла")
    with path.open(encoding="utf-8-sig", newline="") as stream:
        if delimiter is None:
            if path.suffix.lower() == ".tsv":
                delimiter = "\t"
            else:
                head = stream.read(65536)
                stream.seek(0)
                try:
                    delimiter = csv.Sniffer().sniff(head, delimiters=",;").delimiter
                except csv.Error:
                    delimiter = ","
        yield from enumerate(csv.reader(stream, delimiter=delimiter, strict=True), 1)


def read_pairs(path, has_header, sheet, delimiter):
    pairs, labels = [], ["Вариант 1", "Вариант 2"]
    needs_header = has_header
    for number, cells in source_rows(path, sheet, delimiter):
        if not any(cells):
            continue
        if len(cells) != 3:
            raise ValueError(
                f"Строка {number}: нужны три колонки «Запрос», «Ответ 1», «Ответ 2», найдено {len(cells)}"
            )
        if needs_header:
            labels = [value or fallback for value, fallback in zip(cells[-2:], labels)]
            needs_header = False
        elif cells[-2] or cells[-1]:
            if not cells[0].strip():
                raise ValueError(f"Строка {number}: заполните запрос для этой пары ответов")
            pairs.append([number, *cells])
    if not pairs:
        raise ValueError("В таблице нет пар с текстом хотя бы в одной колонке")
    return pairs, labels


def encode(value):
    return json.dumps(value, ensure_ascii=False, separators=(",", ":"))


def script_data(value):
    # The HTML parser must never see tags from dataset cells.
    return encode(value).replace("&", "\\u0026").replace("<", "\\u003c").replace(">", "\\u003e").replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")


def create_reviewers(count):
    reviewers, roster = [], {}
    for number in range(1, count + 1):
        key = secrets.token_hex(20)
        digest = sha256(key.encode()).hexdigest()
        label = f"Рецензент {number:02d}"
        roster[digest] = dict(id=f"reviewer-{number:02d}", label=label)
        reviewers.append(dict(label=label, key=key))
    return reviewers, roster


def build(args):
    if args.delimiter == "tab":
        args.delimiter = "\t"
    if args.google and not 1 <= args.reviewers <= 100:
        raise ValueError("--reviewers должен быть от 1 до 100")
    if not args.google and args.spreadsheet_id:
        raise ValueError("--spreadsheet-id предназначен для сборки Google Apps Script")
    if args.google and args.spreadsheet_id and not re.fullmatch(r"[\w-]+", args.spreadsheet_id):
        raise ValueError("Укажите ID Google Таблицы, а не ссылку")
    pairs, labels = read_pairs(args.source, not args.no_header, args.sheet, args.delimiter)
    if args.google and any(len(text.encode("utf-16-le")) > 100000 for row in pairs for text in row[1:]):
        raise ValueError("Google Sheets ограничивает длину одной ячейки 50 000 символов")
    key = sha256(encode([args.title, pairs, labels]).encode()).hexdigest()[:20]
    doc = (ROOT / "Index.template.html").read_text()
    substitutions = {
        "__ARENA_TITLE__": html.escape(args.title),
        "__ARENA_DATA__": script_data(dict(id=key, pairs=pairs, hosted=args.google)),
    }
    doc = re.sub(r"__ARENA_(?:TITLE|DATA)__", lambda match: substitutions[match[0]], doc)
    output = args.output
    output.mkdir(parents=True, exist_ok=True)
    targets = ["Index.html", "manifest.json"]
    if args.google:
        targets.extend(["Code.gs", "invites.json"])
    if any((output / file).exists() for file in targets):
        raise ValueError(f"Папка уже содержит результаты сборки. Выберите другую: {output}")
    (output / "Index.html").write_text(doc)
    (output / "manifest.json").write_text(encode(dict(
        title=args.title, pairs=len(pairs), input_columns=labels, dataset_id=key, google=args.google
    )) + "\n")
    if args.google:
        reviewers, roster = create_reviewers(args.reviewers)
        config = dict(title=args.title, rows=pairs, labels=labels, reviewers=roster,
                      spreadsheetId=args.spreadsheet_id or "", datasetId=key)
        code = (ROOT / "Code.template.gs").read_text().replace("__ARENA_CONFIG__", script_data(config))
        (output / "Code.gs").write_text(code)
        invite_file = output / "invites.json"
        with open(invite_file, "x", opener=lambda path, flags: os.open(path, flags, 0o600)) as stream:
            stream.write(encode(reviewers) + "\n")
    print(f"{len(pairs)} пар · {output / 'Index.html'}")


def links(args):
    value = urlsplit(args.web_app_url)
    if value.scheme != "https" or value.hostname != "script.google.com" or not value.path.endswith("/exec"):
        raise ValueError("Нужен адрес опубликованного Google Apps Script, оканчивающийся на /exec")
    for invite in json.loads(args.invites.read_text()):
        query = [(name, entry) for name, entry in parse_qsl(value.query) if name != "key"]
        query.append(("key", invite["key"]))
        url = urlunsplit(value._replace(query=urlencode(query)))
        print(f"{invite['label']}\t{url}")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(required=True)
    command = sub.add_parser("build", help="собрать арену")
    command.add_argument("source", type=Path)
    command.add_argument("--output", "-o", type=Path, default=Path("arena-output"))
    command.add_argument("--title", default="Арена сравнения")
    command.add_argument("--prompt", action="store_true", help=argparse.SUPPRESS)
    command.add_argument("--no-header", action="store_true")
    command.add_argument("--sheet", help="имя листа XLSX, по умолчанию активный")
    command.add_argument("--delimiter", choices=[",", ";", "tab"])
    command.add_argument("--local", dest="google", action="store_false", help="собрать локальный предпросмотр без Google Apps Script")
    command.add_argument("--spreadsheet-id", help="использовать существующую таблицу для голосов")
    command.add_argument("--reviewers", type=int, default=5)
    command.set_defaults(run=build)
    link_command = sub.add_parser("links", help="сформировать ссылки рецензентов")
    link_command.add_argument("web_app_url")
    link_command.add_argument("invites", type=Path)
    link_command.set_defaults(run=links)
    args = parser.parse_args()
    try:
        args.run(args)
    except (ValueError, csv.Error, OSError) as exc:
        parser.exit(2, f"Ошибка: {exc}\n")


if __name__ == "__main__":
    main()
