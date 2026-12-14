import csv
import io
import os
import re
from datetime import datetime
from urllib.error import HTTPError, URLError
from urllib.parse import parse_qs, urlencode, urlparse, urlunparse
from urllib.request import Request, urlopen


_LEGAL_FORM = re.compile(
    r"\b(?:мк|международная\s+компания|ооо|ао|пао|нао|ип|нпд|"
    r"общество\s+с\s+ограниченной\s+ответственностью|"
    r"акционерное\s+общество|публичное\s+акционерное\s+общество|"
    r"непубличное\s+акционерное\s+общество|"
    r"индивидуальный\s+предприниматель|самозанятый)\b",
    re.IGNORECASE,
)
_MALL_PREFIX = re.compile(r"^(?:тц|трц|трк|тд|тк|молл|твк|мтц|мтк|мц)\s*", re.IGNORECASE)


def _normalize_name(value):
    value = str(value or "").casefold().replace("ё", "е")
    value = _LEGAL_FORM.sub(" ", value)
    return re.sub(r"[^\w]+", " ", value, flags=re.UNICODE).strip()


def _normalize_mall(value):
    value = re.sub(r"\([^)]*\)", " ", str(value or "").strip())
    value = _MALL_PREFIX.sub("", value)
    return _normalize_name(value)


def _split_values(value):
    return [part.strip().strip("«»\"' ") for part in str(value or "").split(",") if part.strip()]


def _doc_name_only(value):
    value = re.sub(
        r"^\s*(?:поставщик(?:\s*\(\s*исполнитель\s*\))?|арендодатель|получатель)(?=\s|:|$)\s*:?\s*",
        "",
        str(value or ""),
        flags=re.IGNORECASE,
    )
    return re.split(
        r"(?:^|[\s,;])(?:инн|кпп|огрн|адрес|р/с|расчетный счет)(?=[\s:]|$)",
        value,
        maxsplit=1,
        flags=re.IGNORECASE,
    )[0].strip(" \t\r\n,:;")


def _doc_name_match_keys(value):
    value = _doc_name_only(value)
    keys = {_normalize_name(value)}
    legal_forms = list(_LEGAL_FORM.finditer(value))
    if legal_forms:
        # A branch supplier may list its parent entity after the branch name.
        parent_name = _normalize_name(value[legal_forms[-1].end():])
        if parent_name:
            keys.add(parent_name)
    return keys - {""}


def _sheet_csv_url(value, setting_name):
    parsed = urlparse(value.strip())
    if parsed.scheme != "https" or parsed.hostname != "docs.google.com":
        raise ValueError(f"{setting_name} must be a public Google Sheets URL.")

    match = re.search(r"/spreadsheets/d/([^/]+)", parsed.path)
    if not match:
        raise ValueError(f"{setting_name} is not a Google Sheets URL.")

    gid = parse_qs(parsed.query).get("gid", [None])[0]
    if not gid:
        gid = parse_qs(parsed.fragment).get("gid", [None])[0]
    query = {"format": "csv"}
    if gid:
        query["gid"] = gid

    export_path = f"/spreadsheets/d/{match.group(1)}/export"
    return urlunparse(("https", "docs.google.com", export_path, "", urlencode(query), ""))


def _fetch_sheet_rows(setting_name):
    source_url = os.environ.get(setting_name, "").strip()
    if not source_url:
        raise ValueError(f"Missing {setting_name} environment setting.")

    export_url = _sheet_csv_url(source_url, setting_name)
    request = Request(export_url, headers={"User-Agent": "DOOH invoice renamer"})
    try:
        with urlopen(request, timeout=20) as response:
            content = response.read().decode("utf-8-sig")
    except UnicodeDecodeError as error:
        raise ValueError(f"{setting_name} export is not valid UTF-8 CSV.") from error
    except HTTPError as error:
        raise RuntimeError(
            f"{setting_name} returned HTTP {error.code}; confirm the sheet is public."
        ) from error
    except (URLError, TimeoutError) as error:
        raise RuntimeError(f"Could not load {setting_name}: {error}") from error

    return list(csv.reader(io.StringIO(content)))


def _parse_sheet_date(value):
    value = str(value or "").strip()
    full_date = re.search(r"\d{2}\.\d{2}\.\d{4}", value)
    if full_date:
        value = full_date.group(0)
    for date_format in ("%d.%m.%Y", "%Y-%m-%d", "%m/%d/%Y"):
        try:
            return datetime.strptime(value, date_format).date().isoformat()
        except ValueError:
            continue
    return None


def _legal_entity_rows(doc_name):
    rows = _fetch_sheet_rows("LEGAL_ENTITIES")
    if not rows:
        raise ValueError("LEGAL_ENTITIES has no data.")

    headers = [header.strip().lstrip("\ufeff") for header in rows[0]]
    required = ("Контрагент", "ТЦ", "город")
    missing = [name for name in required if name not in headers]
    if missing:
        raise ValueError(
            "LEGAL_ENTITIES is missing required columns: " + ", ".join(missing)
        )

    wanted = _doc_name_match_keys(doc_name)
    matches = []
    for row in rows[1:]:
        values = {headers[i]: row[i].strip() if i < len(row) else "" for i in range(len(headers))}
        aliases = _split_values(values.get("Контрагент", ""))
        matched_alias = next(
            (alias for alias in aliases if _normalize_name(alias) in wanted),
            "",
        )
        if matched_alias:
            matches.append(
                {
                    "counterparty": values.get("Контрагент", ""),
                    "matched_alias": matched_alias,
                    "comment": values.get("комментарий", ""),
                    "mall_cell": values.get("ТЦ", ""),
                    "city": values.get("город", ""),
                }
            )
    return matches


def resolve_legal_entity_name(doc_name):
    legal_rows = _legal_entity_rows(doc_name)
    return {
        "legal_entity_found": bool(legal_rows),
        "matched_name": legal_rows[0]["matched_alias"] if legal_rows else "",
    }


def _expand_pairs(legal_rows):
    pairs = []
    seen = set()
    for row in legal_rows:
        city = row["city"].strip()
        if not city:
            continue
        for mall in _split_values(row["mall_cell"]):
            key = (_normalize_mall(mall), _normalize_name(city))
            if key[0] and key not in seen:
                pairs.append({"mall": mall, "city": city})
                seen.add(key)
    return pairs


def _phovo_matches(pairs, period_start):
    rows = _fetch_sheet_rows("PHOVO_LIST")
    if not rows:
        raise ValueError("PHOVO_LIST has no data.")

    requested_date = (
        datetime.fromisoformat(period_start).date() if period_start else None
    )
    indexed_rows = []
    for row_number, row in enumerate(rows[1:], start=2):
        if len(row) <= 9:
            continue
        brand, start_date, city, mall = (
            row[2].strip(),
            row[3].strip(),
            row[4].strip(),
            row[9].strip(),
        )
        if not any((brand, start_date, city, mall)):
            continue
        indexed_rows.append(
            {
                "row": row_number,
                "brand": brand,
                "start_date": start_date,
                "start_date_iso": _parse_sheet_date(start_date),
                "city": city,
                "mall": mall,
                "af": row[31].strip() if len(row) > 31 else "",
            }
        )

    def date_distance(row):
        if not requested_date or not row["start_date_iso"]:
            return float("inf")
        row_date = datetime.fromisoformat(row["start_date_iso"]).date()
        return abs((row_date - requested_date).days)

    results = []
    for pair_index, pair in enumerate(pairs):
        candidates = [
            row
            for row in indexed_rows
            if _normalize_mall(row["mall"]) == _normalize_mall(pair["mall"])
            and _normalize_name(row["city"]) == _normalize_name(pair["city"])
        ]
        exact_match = any(
            requested_date and row["start_date_iso"] == period_start
            for row in candidates
        )
        nearest_choices = sorted(
            candidates,
            key=lambda row: (date_distance(row), row["row"]),
        )[:6]
        choices = sorted(nearest_choices, key=lambda row: row["row"])
        results.append(
            (
                candidates[0]["row"] if candidates else float("inf"),
                pair_index,
                {
                    **pair,
                    "exact_match": bool(exact_match),
                    "choices": choices,
                },
            )
        )
    ordered_results = sorted(results, key=lambda item: (item[0], item[1]))
    return [result for _, _, result in ordered_results]


def lookup_invoice(doc_name, period_start):
    legal_rows = _legal_entity_rows(doc_name)
    if not legal_rows:
        return {"legal_entity_found": False, "legal_rows": [], "pairs": []}

    pairs = _expand_pairs(legal_rows)
    return {
        "legal_entity_found": True,
        "legal_rows": legal_rows,
        "pairs": _phovo_matches(pairs, period_start),
    }
