"""
Запуск:
    pip install openpyxl

Дополнительные периоды и связанные лица для одного решения пишите в Excel
отдельными строками под ним: заполняйте только колонки периода или лица.

GUID пакета и каждой записи создаются заново при каждом запуске,
значения ИДПакета и Решение_ИДЗаписи из Excel не используются.
"""
import csv
import io
import sys
import uuid
from datetime import date, datetime
from pathlib import Path

import openpyxl

PERIOD = "Решение_СведенияОНазначении_ПериодыНазначения_"
PERSON = "Решение_СведенияОНазначении_СвязанноеЛицо_"
PACKET = ("ПоставщикИнформации", "ИДПакета", "КоличествоЗаписей")
RECORD_ID = "Решение_ИДЗаписи"
MEASURE_ID = "Решение_СведенияОНазначении_ИДМеры"
# Из этих полей строится ИДМеры, если он пуст: при повторном запуске он не меняется
MEASURE_KEY = ("Решение_Получатель_СНИЛС",
               "Решение_РеквизитыРешения_НомерРешения", "Решение_КодЛМСЗ")

# Обязательные поля решения о назначении (ТипДокумента = 3), алгоритм СФР
S = "Решение_СведенияОНазначении_"
REQUIRED = [
    "Решение_Получатель_СНИЛС",
    "Решение_РеквизитыРешения_НомерРешения",
    "Решение_РеквизитыРешения_ДатаРешения",
    "Решение_РеквизитыРешения_ТехническиеДатаВремя",
    "Решение_КодМСЗ", "Решение_ТипДействия",
    S + "ОснованиеРешения", S + "ФормаПредоставления",
    S + "ПериодичностьПредоставления", S + "ИсточникФинансирования",
    S + "КодРегиона", S + "ЛМСЗ", S + "КатегорияПолучателяЛокальная",
]
REQUIRED_PERIOD = [PERIOD + n for n in ("СуммаКоличество", "ЕдИзмерения", "ДатаС")]

# Числовые коды, у которых Excel мог отбросить ведущие нули
WIDTH = {
    "Решение_ОНМСЗ_РеквизитыОНМСЗ_ИНН": 10,
    "Решение_ОНМСЗ_РеквизитыОНМСЗ_КПП": 9,
    "Решение_СведенияОНазначении_КодРегиона": 2,
    "Решение_СведенияОНазначении_ОКТМО": 8,
}
BOOLEANS = {"правда": "true", "истина": "true", "true": "true",
            "ложь": "false", "false": "false"}


def to_text(value, column):
    """Значение ячейки -> строка в формате CSV."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, (datetime, date)):
        if column.endswith("ТехническиеДатаВремя"):
            if not isinstance(value, datetime):
                value = datetime(value.year, value.month, value.day)
            return value.strftime("%Y-%m-%dT%H:%M:%S")
        return value.strftime("%Y-%m-%d")
    if isinstance(value, (int, float)):
        if column.endswith(("ДенежныйЭквивалент", "ПредельныйРазмерОплатыЭС",
                            "ПредельнаяСтоимостьЕдТРУ")):
            return f"{value:.2f}"
        if isinstance(value, float) and value.is_integer():
            value = int(value)
        return str(value).zfill(WIDTH.get(column, 0))
    text = str(value).strip()
    if "Признак" in column:
        return BOOLEANS.get(text.lower(), text)
    return text


def read_xlsx(path):
    sheet = openpyxl.load_workbook(path, data_only=True).worksheets[0]
    rows = sheet.iter_rows(values_only=True)
    header = [str(c).strip() if c is not None else "" for c in next(rows)]
    while header and not header[-1]:
        header.pop()
    missing = [c for c in (*PACKET, RECORD_ID) if c not in header]
    if missing:
        raise ValueError("нет колонок: " + ", ".join(missing))
    data = []
    for row in rows:
        item = {name: to_text(value, name) for name, value in zip(header, row)}
        if any(item.values()):
            data.append(item)
    return header, data


def check_required(records):
    """Не даёт создать CSV, если в назначениях пусты обязательные поля."""
    empty = {}  # колонка -> номера решений
    for number, (main, periods, _) in enumerate(records, 1):
        if main.get("Решение_ТипДокумента") != "3":
            continue
        for name in REQUIRED:
            if not main.get(name):
                empty.setdefault(name, []).append(number)
        for name in REQUIRED_PERIOD:
            if not periods or any(not p.get(name) for p in periods):
                empty.setdefault(name, []).append(number)
    if empty:
        lines = ["не заполнены обязательные поля, CSV не создан:"]
        for name, numbers in empty.items():
            shown = ", ".join(map(str, numbers[:5])) + (" ..." if len(numbers) > 5 else "")
            lines.append(f"  {name}: пусто в {len(numbers)} решениях (№ {shown})")
        raise ValueError("\n".join(lines))


def build_rows(header, data):
    packet = {}
    records = []  # [основная часть, периоды, связанные лица]
    for item in data:
        provider = item.get("ПоставщикИнформации")
        if provider:
            if packet.setdefault("ПоставщикИнформации", provider) != provider:
                raise ValueError("в файле несколько разных поставщиков информации")

        main = {k: v for k, v in item.items()
                if v and k not in PACKET and k != RECORD_ID
                and not k.startswith((PERIOD, PERSON))}
        period = {k: v for k, v in item.items() if v and k.startswith(PERIOD)}
        person = {k: v for k, v in item.items() if v and k.startswith(PERSON)}

        if main:
            main[RECORD_ID] = str(uuid.uuid4())
            records.append([main, [], []])
        elif (period or person) and not records:
            raise ValueError("период или связанное лицо стоят раньше первого решения")

        if period:
            records[-1][1].append(period)
        if person:
            records[-1][2].append(person)

    if "ПоставщикИнформации" not in packet:
        raise ValueError("не заполнено поле ПоставщикИнформации")
    packet["ИДПакета"] = str(uuid.uuid4())
    packet["КоличествоЗаписей"] = str(len(records))

    # ИДМеры обязателен для решения о назначении (ТипДокумента = 3)
    for main, _, _ in records:
        if main.get("Решение_ТипДокумента") == "3" and not main.get(MEASURE_ID):
            key = "|".join(main.get(name, "") for name in MEASURE_KEY)
            main[MEASURE_ID] = uuid.uuid5(uuid.NAMESPACE_OID, key).hex

    check_required(records)

    result = [packet]
    for main, periods, persons in records:
        result += [main, *periods, *persons]
    return [header] + [[row.get(name, "") for name in header] for row in result]


def convert(source, target):
    header, data = read_xlsx(source)
    rows = build_rows(header, data)
    buffer = io.StringIO()
    csv.writer(buffer, lineterminator="\r\n").writerows(rows)
    # как в образце: UTF-8 с BOM, CRLF, без пустой строки в конце
    target.write_bytes(buffer.getvalue().removesuffix("\r\n").encode("utf-8-sig"))
    print(f"Готово: {target} (решений: {rows[1][header.index('КоличествоЗаписей')]})")


def main():
    args = sys.argv[1:]
    if args:
        source = Path(args[0])
        target = Path(args[1]) if len(args) > 1 else source.with_suffix(".csv")
        jobs = [(source, target)]
    else:
        folder = Path(__file__).resolve().parent
        jobs = [(p, p.with_suffix(".csv")) for p in sorted(folder.glob("*.xlsx"))
                if not p.name.startswith("~$")]
        if not jobs:
            sys.exit("Положите .xlsx рядом со скриптом или укажите путь к файлу.")
    failed = False
    for source, target in jobs:
        try:
            convert(source, target)
        except Exception as error:
            failed = True
            print(f"Ошибка в {source.name}: {error}")
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    main()
