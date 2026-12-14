
"""Полный прогон и одна итоговая строка на ИНН."""

import argparse
from collections import Counter, defaultdict
from datetime import datetime, timezone
import getpass
import json
import os
from pathlib import Path
import re
import sys
import zipfile
from xml.etree.ElementTree import ParseError

from openpyxl import Workbook
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.utils.exceptions import InvalidFileException

from .dadata import DaDataClient
from .export import add_table, RECORD_COLUMNS
from .letters import (
    prepare_letters,
    postal_details,
    LETTER_COLUMNS,
)
from .input import list_sheets, read_records
from .manual_review import DEFAULT_STORE, apply_import, load_result, load_store, save_store, template_bytes, remember_cards
from .name_forms import forms_store_path, load_name_forms, save_name_forms
from .normalization import normalize
from .school_identity import candidate_key, describe_review_reasons, INCOMPATIBLE_REASONS, postal_candidate
from .pipeline import process
from .source_fill import fill_source_copies
from .workflow import search, write_log


def aggregate(result):
    by_name = result.get("identity") == "school"
    id_field = "school_id" if by_name else "inn"
    records = {
        r["record_id"]: r
        for r in result["records"]
    }

    buckets = defaultdict(list)
    review = []
    candidates_by_group = defaultdict(list)

    for candidate in result["resolution"].get("candidates", []):
        candidates_by_group[candidate["group_id"]].append(candidate)

    for resolution in result["resolution"]["groups"]:
        site = resolution["selected"]
        selected = postal_candidate(site, by_name)
        members = [
            records[i] for i in resolution["record_ids"]
        ]

        if selected:
            buckets[candidate_key(selected, by_name)].append(
                ({**resolution, "selected": selected}, members)
            )
        else:
            options = sorted(
                candidates_by_group[resolution["group_id"]],
                key=lambda c: (
                    c["eligible"],
                    c["score"],
                ),
                reverse=True,
            )

            top = {}

            for option in options:
                if by_name and INCOMPATIBLE_REASONS.intersection(option["reasons"]):
                    continue
                top.setdefault(
                    candidate_key(option, by_name), option
                )

            top = list(top.values())[:3]

            reasons = sorted({
                reason
                for option in (top or options[:3])
                for reason in option["reasons"]
            })
            if by_name:
                reasons = [*resolution.get("review_blockers", []), *reasons]
                if resolution.get("license_truncated") or resolution.get("registry_truncated") or resolution.get("dadata_truncated"):
                    reasons.insert(0, "НЕПОЛНАЯ_ВЫДАЧА")
            reason_text = describe_review_reasons(reasons) if by_name else "\n".join(reasons)
            if not options:
                default_reason = "Кандидаты не найдены"
            elif not by_name:
                default_reason = "Несколько подходящих ИНН"
            else:
                default_reason = "Нужен выбор учреждения" if top else "Нет подходящих кандидатов"

            review.append({
                **resolution,
                "region": members[0]["region"],
                "city": members[0]["city"],
                "students": "\n".join(
                    dict.fromkeys(
                        r.get("student_name", "")
                        for r in members
                        if r.get("student_name", "")
                    )
                ),
                "files": "\n".join(
                    dict.fromkeys(
                        r["personal_file_number"]
                        for r in members
                        if r["personal_file_number"]
                    )
                ),
                "reason": "\n".join(filter(None, (
                    resolution.get("processing_message", ""),
                    reason_text or default_reason,
                ))),
                "top_candidates": "\n\n".join(
                    f"{candidate_key(c, by_name)} | "
                    f"{c['candidate_name']} | "
                    f"{c['address']} | {c['source']} | балл {c['score']}"
                    for c in top
                ),
                "record_ids": "\n".join(
                    resolution["record_ids"]
                ),
            })

        for record in members:
            if by_name:
                record['site_school_id'] = candidate_key(site, True) if site else ''
                record['site_name'] = site.get('candidate_name', '') if site else ''
                record['site_address'] = site.get('address', '') if site else ''
            record['manual_comment'] = resolution.get('manual_comment', '')
            record['manual_reviewed_at'] = resolution.get('manual_reviewed_at', '')
            if by_name:
                evidence = resolution.get('manual_evidence') or {}
                record['manual_basis'] = evidence.get('basis', '')
                record['manual_source_record_id'] = evidence.get('source_record_id', '')
            record["school_id" if by_name else "resolved_inn"] = (
                candidate_key(selected, by_name)
                if selected else ""
            )
            record["resolution_status"] = resolution["status"]
            record["resolution_source"] = (
                site["source"]
                if site else ""
            )

    schools = []
    students = []

    for inn, groups in buckets.items():
        members = [
            record
            for _, group in groups
            for record in group
        ]

        selected = [
            group["selected"]
            for group, _ in groups
        ]

        preferred = [
            candidate
            for candidate in selected
            if candidate["source"] == "DaData"
        ] or selected

        candidate = preferred[0]

        addresses = {
            c["address"]
            for c in preferred
            if c["address"]
        }

        address = ""

        if len(addresses) == 1:
            source_address = next(iter(addresses))
            address_candidate = next(
                c for c in preferred
                if c["address"] == source_address
            )
            _, address, _ = postal_details(
                address_candidate
            )

        pairs = {}

        for record in members:
            name = record.get("student_name", "")
            personal_file = record["personal_file_number"]

            if name or personal_file:
                key = (
                    (normalize(name), personal_file)
                    if name and personal_file
                    else (record["record_id"],)
                )

                pairs.setdefault(
                    key,
                    {
                        "name": name,
                        "file": personal_file,
                        "record_ids": [],
                    },
                )["record_ids"].append(
                    record["record_id"]
                )

        people = sorted(
            pairs.values(),
            key=lambda p: (
                p["name"].casefold(),
                p["file"],
            ),
        )

        names_per_file = defaultdict(set)

        for person in people:
            if person["file"]:
                names_per_file[person["file"]].add(
                    normalize(person["name"])
                )

            students.append({
                "school_name": candidate["candidate_name"],
                id_field: inn,
                "address": address,
                "student": person["name"],
                "file": person["file"],
                "record_ids": "\n".join(
                    person["record_ids"]
                ),
            })

        people_by_name = {}
        for person in people:
            key = normalize(person["name"]).replace("ё", "е") if person["name"] else tuple(person["record_ids"])
            entry = people_by_name.setdefault(key, {"name": person["name"], "files": []})
            entry["files"].append(person["file"] or "Номер отсутствует")
        notes = []
        if any(entry["name"] and len(set(entry["files"]) - {"Номер отсутствует"}) > 1
               for entry in people_by_name.values()):
            notes.append("Одно ФИО связано с разными личными делами — проверить возможных тёзок")

        if any(
            len(names) > 1
            for names in names_per_file.values()
        ):
            notes.append(
                "Один номер дела связан с разными ФИО — проверить"
            )

        if len(addresses) != 1:
            notes.append(
                "Адрес отсутствует или есть противоречие — проверить"
            )

        if candidate.get('address_source') == 'DaData':
            pass
        elif candidate["source"] == "Реестр лицензий":
            notes.append("Адрес из реестра лицензий; актуальность адреса не подтверждена")
        elif candidate["source"] != "DaData":
            notes.append(
                "Адрес реестра аккредитации; "
                "актуальность юридического адреса "
                "не подтверждена"
            )

        missing = sum(
            not record.get("student_name", "")
            or not record["personal_file_number"]
            for record in members
        )

        if missing:
            notes.append(
                f"В {missing} исходных строках "
                "нет ФИО и/или номера дела"
            )

        schools.append({
            "school_name": candidate["candidate_name"],
            "address": address,
            "students": "\n".join(entry["name"] or "ФИО отсутствует" for entry in people_by_name.values()),
            "files": "\n".join(", ".join(entry["files"]) for entry in people_by_name.values()),
            "student_count": sum(bool(entry["name"]) for entry in people_by_name.values()),
            id_field: inn,
            "ogrn": candidate.get("candidate_ogrn", ""),
            "postal_code": candidate["postal_code"],
            "region": candidate["region"],
            "source": candidate["source"],
            "status": 'ПРОВЕРЕНО' if any(g.get('manual_decision') for g, _ in groups) else "Сопоставлено автоматически",
            "notes": "\n".join(notes),
            "aliases": "\n".join(
                sorted({
                    record["name"]
                    for record in members
                })
            ),
            "row_count": len(members),
            "record_ids": "\n".join(
                record["record_id"]
                for record in members
            ),
        })

    schools.sort(
        key=lambda row: (
            not bool(row["student_count"]),
            row["school_name"].casefold(),
        )
    )

    result.update(
        schools=schools,
        students=students,
        review=review,
    )

    groups = result["resolution"]["groups"]

    result["full_summary"] = {
        "Входных строк": len(result["records"]),
        "Отобрано строк": result["summary"]["selected_rows"],
        "Сопоставлено исходных строк": sum(
            row["row_count"] for row in schools
        ),
        "Исходных строк на проверку": sum(
            len(group["record_ids"])
            for group in groups
            if not group["selected"]
        ),
        ("Учреждений без повторов" if by_name else "Учреждений без повторов по ИНН"): len(schools),
        "Учреждений с адресом": sum(
            bool(row["address"]) for row in schools
        ),
        "Учреждений с данными учеников": sum(
            bool(row["student_count"]) for row in schools
        ),
        "Пар ФИО и номер дела после объединения": len(
            students
        ),
        "Поступивших по ФИО внутри учреждения": sum(row["student_count"] for row in schools),
        "Групп на проверку": len(review),
        "Групп сопоставлено через реестр лицензий": sum(
            bool(group["selected"])
            and group["selected"]["source"] == "Реестр лицензий"
            for group in groups
        ),
        "Групп сопоставлено через DaData": sum(
            bool(group["selected"])
            and group["selected"]["source"] == "DaData"
            for group in groups
        ),
        "Групп сопоставлено через реестр": sum(
            bool(group["selected"])
            and group["selected"]["source"] != "DaData"
            for group in groups
        ),
        "Групп проверено по реестру": sum(
            group["registry_used"]
            for group in groups
        ),
        "Групп проверено по реестру лицензий": sum(
            bool(group.get("license_used")) for group in groups
        ),
        "Запросов DaData в этом запуске":
            result["resolution"].get("latest_actual_requests", result["resolution"]["actual_requests"]),
        "Успешных уникальных запросов с учётом кэша": len({
            row["query"]
            for row in result["resolution"]["requests"]
            if row["status"] == "OK"
        }),
        "Ошибка или пропуск запроса": sum(
            row["status"] != "OK"
            for row in result["resolution"].get("latest_requests", result["resolution"]["requests"])
        ),
        "Строк без данных ученика": sum(
            not row.get("student_name", "")
            or not row["personal_file_number"]
            for row in result["records"]
        ),
    }

    return result


def _manual_review_rows(result):
    rows = []

    for item in result.get("review", []):
        if item.get("status") == "ПРОВЕРИТЬ" and result.get("identity") != "school":
            continue
        rows.append({
            "kind": "Сопоставление",
            "source_name": item.get("source_name", ""),
            "inn": "",
            "region": item.get("region", ""),
            "city": item.get("city", ""),
            "status": item.get("status", ""),
            "reason": item.get("reason", ""),
            "candidates": item.get("top_candidates", ""),
            "official_name": "",
            "genitive_name": "",
            "address": "",
            "postal_code": "",
            "dadata_query": "",
            "dadata_status": "",
            "dadata_candidates": "",
            "group_id": item.get("group_id", ""),
            "record_ids": item.get("record_ids", ""),
        })

    for record in result.get('records', []):
        if record.get('selection') == 'ПРОВЕРИТЬ_ОТБОР':
            rows.append({'kind': 'Отбор входной строки', 'source_name': record.get('name', ''),
                         'region': record.get('region', ''), 'city': record.get('city', ''),
                         'status': 'ВРУЧНАЯ', 'reason': record.get('selection_reason', ''),
                         'group_id': '', 'record_ids': record['record_id']})

    for item in result.get("letters_review", []):
        if item.get('match_status') not in {'АВТО', 'ПРОВЕРЕНО'}:
            continue
        rows.append({
            "kind": "Данные письма",
            "source_name": item.get("official_name", ""),
            "inn": item.get("inn", ""),
            "school_id": item.get("school_id", ""),
            "region": "",
            "city": "",
            "status": item.get("status", "Проверить"),
            "reason": item.get("checks", ""),
            "candidates": "",
            "official_name": item.get("official_name", ""),
            "genitive_name": item.get("genitive_name", ""),
            "address": item.get("address", ""),
            "postal_code": item.get("postal_code", ""),
            "dadata_query": "",
            "dadata_status": "",
            "dadata_candidates": "",
            "group_id": "",
            "record_ids": item.get("source_record_ids", ""),
        })

    for item in result.get("resolution", {}).get("requests", []):
        if item.get("status") == "OK":
            continue
        rows.append({
            "kind": "Проверка DaData",
            "source_name": "",
            "inn": "",
            "region": "",
            "city": "",
            "status": "Требует внимания",
            "reason": item.get("status", ""),
            "candidates": "",
            "official_name": "",
            "genitive_name": "",
            "address": "",
            "postal_code": "",
            "dadata_query": item.get("query", ""),
            "dadata_status": item.get("status", ""),
            "dadata_candidates": item.get("candidate_count", ""),
            "group_id": item.get("group_id", ""),
            "record_ids": "",
        })

    return rows


def _extend_task6_summary(result, source_fill):
    summary = result.setdefault("full_summary", {})
    requests = result.get("resolution", {}).get("requests", [])
    latest_requests = result.get("resolution", {}).get("latest_requests", requests)
    groups = result.get("resolution", {}).get("groups", [])
    request_statuses = Counter(row.get("status", "НЕИЗВЕСТНО") for row in latest_requests)
    group_statuses = Counter(row.get("status", "НЕИЗВЕСТНО") for row in groups)
    selection_statuses = Counter(
        row.get("selection", "НЕИЗВЕСТНО") for row in result.get("records", [])
    )
    status_rows = Counter()
    for group in groups:
        status_rows[group['status']] += len(group['record_ids'])
    summary.update({f'Поступивших — {status}': count for status, count in status_rows.items()})
    total = len(result.get('records', []))
    summary['Доля АВТО и ПРОВЕРИТЬ, %'] = round(100 * (status_rows['АВТО'] + status_rows['ПРОВЕРИТЬ']) / total, 2) if total else 0
    summary['Строк писем без индекса (все с флагом НЕТ_ИНДЕКСА)'] = sum(
        not row.get('postal_code') for row in result.get('letters_ready', []) + result.get('letters_review', [])
        if row.get('match_status') in {'АВТО', 'ПРОВЕРИТЬ', 'ПРОВЕРЕНО'})
    source_stats = result.get("sources", [])
    duplicate_count = sum(int(row.get("duplicates_removed", 0) or 0) for row in source_stats)
    field_labels = {
        "official_name": "Название в именительном падеже",
        "genitive_name": "Название в родительном падеже",
        "address": "Адрес",
        "postal_code": "Индекс",
        "inn": "ИНН",
    }

    summary["Дубли удалены до обработки"] = duplicate_count
    summary["Исключено по правилам отбора"] = result.get("summary", {}).get("excluded_rows", 0)
    summary["Строк требуют уточнения отбора"] = result.get("summary", {}).get("selection_review_rows", 0)
    summary["Групп на ручную проверку сопоставления"] = sum(g.get("status") != "ПРОВЕРИТЬ" for g in result.get("review", []))
    summary['Групп подтверждено оператором'] = sum(bool(g.get('manual_decision')) for g in groups)
    summary["Строк исходных книг для заполнения"] = source_fill.get("source_rows", 0)
    summary["Создано копий исходных книг"] = source_fill.get("copy_count", 0)

    for status, count in sorted(selection_statuses.items()):
        summary[f"Отбор — {status}"] = count
    for status, count in sorted(group_statuses.items()):
        summary[f"Сопоставление — {status}"] = count

    source_rows = int(source_fill.get("source_rows", 0) or 0)
    present = source_fill.get("present", {})
    written = source_fill.get("written", {})
    for field, label in field_labels.items():
        count = int(present.get(field, 0) or 0)
        percent = round(100 * count / source_rows, 1) if source_rows else 0
        summary[f"Заполнено в копиях — {label}"] = f"{count} из {source_rows} ({percent}%)"
        summary[f"Записано новых значений — {label}"] = int(written.get(field, 0) or 0)

    summary["DaData — записей запросов"] = len(requests)
    summary["DaData — успешных запросов"] = request_statuses.get("OK", 0)
    summary["DaData — не найдено"] = sum(
        row.get("status") == "OK" and row.get("candidate_count") == 0 for row in latest_requests
    )
    summary["DaData — ошибок и пропусков"] = sum(
        count for status, count in request_statuses.items()
        if status not in {"OK", "НЕ_НАЙДЕНО"}
    )
    summary["DaData — реальных внешних обращений"] = result.get("resolution", {}).get("actual_requests", 0)
    summary["DaData — запросов из кэша"] = sum(bool(row.get("cached")) for row in requests)
    summary["DaData — кандидатов получено"] = len(result.get("dadata_candidates", []))
    check_statuses = Counter(row.get("status", "НЕИЗВЕСТНО") for row in result.get("dadata_checks", []))
    for status, count in sorted(check_statuses.items()):
        summary[f"DaData — сверок {status}"] = count

    for index, item in enumerate(source_fill.get("copies", []), 1):
        summary[f"Копия исходного файла {index}"] = item.get("file", "")
    if source_fill.get("errors"):
        summary["Ошибки создания копий"] = "\n".join(source_fill["errors"])


def save(result, output, overrides=None, *, forms_store=None):
    identity = 'school' if result.get('identity') == 'school' else 'inn'
    approvals = load_name_forms(forms_store, identity)
    prepare_letters(result, overrides=overrides, approvals=approvals)
    if forms_store is not None and overrides:
        save_name_forms(forms_store, identity, {code: result['form_overrides'][code] for code in overrides})

    output = Path(output)
    output.mkdir(parents=True, exist_ok=True)

    by_name = result.get("identity") == "school"
    if by_name:
        letters = {row["school_id"]: row for row in result["letters_ready"] + result["letters_review"]
                   if row["school_id"] and row.get("match_status") in {"АВТО", "ПРОВЕРЕНО"}}
        for school in result["schools"]:
            letter = letters.get(school["school_id"])
            if letter:
                school.update(school_name=letter["official_name"],
                              genitive_name=letter["genitive_name"])
        for student in result["students"]:
            letter = letters.get(student["school_id"])
            if letter:
                student["school_name"] = letter["official_name"]
        for record in result["records"]:
            letter = letters.get(record.get("school_id"), {})
            for field in ("official_name", "genitive_name", "address", "postal_code"):
                record["found_" + field] = letter.get(field, "")
        result["full_summary"]["Писем с возможным неполным списком"] = sum(
            bool(row.get("pending_count")) for row in result["letters_ready"] + result["letters_review"])
    else:
        source_fill = fill_source_copies(result, output)
        result["source_fill"] = source_fill
        _extend_task6_summary(result, source_fill)

    def report_table(book, name, rows, columns):
        if by_name:
            columns = [("school_id", "Код учреждения") if key in {"inn", "candidate_inn"} else (key, label)
                       for key, label in columns if key not in {"confirmed_inn", "resolved_inn"}]
        return add_table(book, name, rows, columns)

    book = Workbook()
    book.remove(book.active)

    main = report_table(
        book,
        "Учреждения",
        result["schools"],
        [
            ("school_name", "Школа / учреждение"),
            ("address", "Адрес организации"),
            ("students", "ФИО учеников"),
            ("files", "Номера личных дел"),
            ("student_count", "Поступивших по ФИО"),
            ("postal_code", "Индекс"),
            ("inn", "ИНН"),
            ("source", "Источник адреса"),
            ("notes", "Примечания"),
            ("region", "Регион"),
            ("ogrn", "ОГРН"),
            ("status", "Статус сопоставления"),
            ("row_count", "Исходных строк"),
        ] + ([("genitive_name", "Название в родительном падеже")] if by_name else []),
    )

    for col, width in {
        "A": 65,
        "B": 55,
        "C": 35,
        "D": 23,
        "E": 15,
        "F": 12,
        "G": 18,
        "H": 28,
        "I": 65,
    }.items():
        main.column_dimensions[col].width = width

    report_table(
        book,
        "Ученики и дела",
        result["students"],
        [
            ("school_name", "Школа / учреждение"),
            ("address", "Адрес"),
            ("student", "ФИО ученика"),
            ("file", "Номер личного дела"),
            ("inn", "ИНН"),
            ("record_ids", "Исходные записи"),
        ],
    )

    all_letters = [row for row in result['letters_ready'] + result['letters_review']
                   if row.get('match_status') in {'АВТО', 'ПРОВЕРИТЬ', 'ПРОВЕРЕНО'}]
    for number, row in enumerate(all_letters, 1):
        row['letter_number'] = number
    letter_sheet = report_table(
        book,
        "Письма",
        all_letters,
        LETTER_COLUMNS + ([("pending_count", "Возможны пропуски — исходных строк"),
                           ("pending_record_ids", "Строки с возможными пропусками"),
                           ("pending_groups", "Группы с возможным неполным списком")] if by_name else []),
    )

    manual_rows = _manual_review_rows(result)
    review_sheet = report_table(
        book,
        "Ручная проверка",
        manual_rows,
        [
            ("kind", "Тип проверки"),
            ("source_name", "Исходное название"),
            ("inn", "ИНН"),
            ("region", "Регион"),
            ("city", "Город"),
            ("status", "Статус"),
            ("reason", "Причина / что уточнить"),
            ("candidates", "Кандидаты"),
            ("official_name", "Название в именительном падеже"),
            ("genitive_name", "Название в родительном падеже"),
            ("address", "Адрес"),
            ("postal_code", "Индекс"),
            ("dadata_query", "Запрос DaData"),
            ("dadata_status", "Статус DaData"),
            ("dadata_candidates", "Кандидатов DaData"),
            ("group_id", "Группа"),
            ("record_ids", "Исходные записи"),
        ],
    )
    if by_name:
        source_rows = {record['record_id']: index for index, record in enumerate(result['records'], 2)}
        links = [dict(link, recipient_name=letter['official_name'], action='На проверке', basis='')
                 for letter in all_letters for link in letter.get('pending_rows', [])]
        links.extend(result.get('letter_link_decisions', []))
        link_sheet = add_table(book, 'Связи писем', links, [
            ('record_id', 'Исходная запись'), ('recipient_code', 'Код получателя'),
            ('recipient_name', 'Получатель'), ('source_file', 'Исходный файл'),
            ('source_sheet', 'Исходный лист'), ('source_row', 'Строка в книге'),
            ('options', 'Варианты площадки'),
            ('reason', 'Причина связи'), ('action', 'Решение'), ('basis', 'Основание решения'),
            ('reviewed_at', 'Дата решения UTC'),
        ])
        link_rows = {}
        for index, link in enumerate(links, 2):
            if link.get('action') == 'На проверке':
                link_rows.setdefault(link['recipient_code'], index)
            source_index = source_rows.get(link['record_id'])
            if source_index:
                cell = link_sheet.cell(index, 1)
                cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'Исходные записи'!A{source_index}")
                cell.style = 'Hyperlink'
        headers = {cell.value: cell.column for cell in letter_sheet[1]}
        for index, row in enumerate(all_letters, 2):
            if row.get('pending_count'):
                cell = letter_sheet.cell(index, headers['Строки с возможными пропусками'])
                cell.hyperlink = Hyperlink(ref=cell.coordinate,
                    location=f"'Связи писем'!A{link_rows[row['school_id']]}")
                cell.style = 'Hyperlink'
        group_rows = {item["group_id"]: index for index, item in enumerate(manual_rows, 2)
                      if item.get("group_id") and item.get("kind") == "Сопоставление"}
        for index, row in enumerate(all_letters, 2):
            pending = [gid for gid in row.get("pending_groups", []) if gid in group_rows]
            if pending:
                cell = letter_sheet.cell(index, letter_sheet.max_column)
                cell.value = "\n".join(pending)
                cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'Ручная проверка'!A{group_rows[pending[0]]}")
                cell.style = "Hyperlink"

    review_sheet.column_dimensions["H"].width = 90
    review_sheet.column_dimensions["G"].width = 55
    review_sheet.column_dimensions["I"].width = 55
    review_sheet.column_dimensions["J"].width = 55
    review_sheet.column_dimensions["K"].width = 45
    review_sheet.column_dimensions["M"].width = 45

    # Старое имя листа оставлено для совместимости с существующими сценариями.
    legacy_review = add_table(
        book,
        "Проверить",
        result["review"],
        [
            ("source_name", "Исходное название"),
            ("region", "Регион"),
            ("city", "Город"),
            ("status", "Статус"),
            ("students", "ФИО"),
            ("files", "Номер дела"),
            ("reason", "Что уточнить"),
            ("top_candidates", "Первые три кандидата"),
            ("candidate_count", "Кандидатов"),
            ("license_used", "Проверен реестр лицензий"),
            ("registry_used", "Проверен реестр"),
            ("registry_truncated", "Выдача ограничена"),
            ("group_id", "Группа"),
            ("record_ids", "Исходные записи"),
        ],
    )
    legacy_review.column_dimensions["H"].width = 110

    summary = [
        {"metric": key, "value": value}
        for key, value in result["full_summary"].items()
    ]

    summary += [
        {
            "metric": "Единица группировки",
            "value": (
                "Название, тип, номер, населённый пункт, регион и адрес."
                if by_name else "Одно юридическое лицо (ИНН), независимо от написания. Корпуса не разделены."
            ),
        },
        {
            "metric": "Адрес",
            "value": (
                "DaData: юридический адрес. "
                "Реестр: адрес организации из реестра "
                "аккредитации, требует сверки."
            ),
        },
        {
            "metric": "ФИО и номера дел",
            "value": (
                "Строки в соседних ячейках совпадают "
                "по порядку. Полные пары удалены "
                "как дубли только внутри одного учреждения."
            ),
        },
        {
            "metric": "Дата обработки UTC",
            "value": result["created_at_utc"],
        },
        {
            "metric": "Дата снимка реестра лицензий",
            "value": result["resolution"].get("license", {}).get("snapshot_date", ""),
        },
        {
            "metric": "Дата снимка реестра",
            "value": result["resolution"]["registry"].get(
                "snapshot_date", ""
            ),
        },
        {
            "metric": "Реестр лицензий (основной источник)",
            "value": "https://islod.obrnadzor.gov.ru/opendata_licenses.html",
        },
        {
            "metric": "DaData",
            "value": "https://dadata.ru/api/suggest/party/",
        },
        {
            "metric": "Резервный реестр",
            "value": (
                "https://isga.obrnadzor.gov.ru/"
                "accredreestr/opendata/"
            ),
        },
    ]

    summary.extend([
        {
            "metric": "Копии исходных файлов",
            "value": "Создаются в папке filled_sources рядом с schools.xlsx. Оригиналы не изменяются.",
        },
        {
            "metric": "Правило заполнения",
            "value": "Записываются только подтверждённые значения; пустые и конфликтные результаты не затирают исходные ячейки.",
        },
        {
            "metric": "Проверки DaData",
            "value": "Ошибки и пропуски вынесены на лист «Ручная проверка»; полный журнал запросов находится на листе «Запросы DaData».",
        },
    ])
    if by_name:
        summary = [row for row in summary if row["metric"] != "Копии исходных файлов"]

    add_table(
        book,
        "Сводка",
        summary,
        [
            ("metric", "Показатель"),
            ("value", "Значение"),
        ],
    )

    report_table(
        book,
        "Исходные записи",
        result["records"],
        [
            ("resolved_inn", "Сопоставленный ИНН"),
            *([
                ("school_id", "Код получателя"),
                ("site_school_id", "Код площадки"),
                ("site_name", "Название площадки"),
                ("site_address", "Адрес площадки"),
                ("found_official_name", "Найденное полное название в именительном падеже"),
                ("found_genitive_name", "Найденное полное название в родительном падеже"),
                ("found_address", "Найденный адрес"),
                ("found_postal_code", "Найденный индекс"),
            ] if by_name else []),
            ("resolution_status", "Результат сопоставления"),
            ("resolution_source", "Источник сопоставления"),
            ('manual_comment', 'Комментарий оператора'),
            ('manual_reviewed_at', 'Дата ручного решения UTC'),
            *([('manual_basis', 'Основание ручного решения'),
               ('manual_source_record_id', 'Идентификатор записи источника')] if by_name else []),
            *RECORD_COLUMNS,
        ],
    )

    add_table(
        book,
        "Запросы DaData",
        result["resolution"]["requests"],
        [
            ("group_id", "Группа"),
            ("query", "Запрос"),
            ("status", "Статус"),
            ("candidate_count", "Кандидатов"),
            ("cached", "Из кэша"),
            ("timestamp_utc", "Время UTC"),
        ],
    )

    if result.get('manual_dadata_checks'):
        add_table(book, 'Ручные проверки DaData', result['manual_dadata_checks'], [
            ('group_id', 'Группа'), ('checked_at', 'Время UTC'), ('inns', 'ИНН DaData'),
            ('discrepancies', 'Расхождения')])

    if 'dadata_checks' in result:
        add_table(book, 'Сверка DaData', result['dadata_checks'], [
            ('group_id', 'Группа'), ('registry_inn', 'ИНН из реестра'),
            ('dadata_inn', 'ИНН DaData'), ('status', 'Результат сверки')])
        add_table(book, 'Кандидаты сверки DaData', result['dadata_candidates'], [
            ('group_id', 'Группа'), ('candidate_inn', 'ИНН'), ('candidate_name', 'Название'),
            ('address', 'Адрес'), ('score', 'Баллы'), ('eligible', 'Прошёл правила'),
            ('reasons', 'Причины проверки'), ('source_url', 'Источник')])

    candidate_groups = defaultdict(list)

    for candidate in result["resolution"]["candidates"]:
        candidate_groups[
            candidate["group_id"]
        ].append(candidate)

    shortlist = []

    for group in candidate_groups.values():
        group.sort(
            key=lambda c: (
                c["eligible"],
                c["score"],
                c["legal_status"] in {
                    "ACTIVE",
                    "Действующее",
                },
            ),
            reverse=True,
        )

        distinct = {}

        for candidate in group:
            distinct.setdefault(
                candidate_key(candidate, by_name),
                candidate,
            )

        shortlist.extend(
            list(distinct.values())[:5]
        )

    report_table(
        book,
        "Кандидаты",
        shortlist,
        [
            ("group_id", "Группа"),
            ("source", "Источник"),
            ("candidate_name", "Название"),
            ("candidate_inn", "ИНН"),
            ("address", "Адрес"),
            ("legal_status", "Статус источника"),
            ("eligible", "Прошёл правила"),
            ("score", "Совпадение слов, %"),
            ("reasons", "Причины отказа"),
            ("source_url", "Источник в интернете"),
            ("certificate_id", "ID записи реестра"),
        ],
    )

    add_table(
        book,
        "Источники",
        result["sources"],
        [
            ("file", "Файл"),
            ("rows", "Строк"),
            ("sha256", "SHA-256"),
            ("source_id", "Код источника"),
        ],
    )

    temporary_book = output / "schools.tmp.xlsx"
    book.save(temporary_book)
    temporary_book.replace(output / "schools.xlsx")

    temporary_json = output / "result.tmp.json"
    temporary_json.write_text(
        json.dumps(
            result,
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )
    write_log(result, output)
    template = output / 'manual_decisions.tmp.xlsx'
    template.write_bytes(template_bytes(result))
    template.replace(output / 'manual_decisions.xlsx')
    temporary_json.replace(output / "result.json")


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("inputs", nargs="*", type=Path)
    parser.add_argument('--result', type=Path, help='result.json предыдущего запуска для импорта решений или повторного сохранения')
    parser.add_argument('--import-decisions', type=Path, help='Заполненный шаблон manual_decisions.xlsx')
    parser.add_argument('--confirm-form', nargs=3, action='append', metavar=('КОД', 'ИМЕНИТЕЛЬНЫЙ', 'РОДИТЕЛЬНЫЙ'),
                        help='Подтвердить обе формы названия по коду учреждения')
    parser.add_argument('--decisions-store', type=Path, default=DEFAULT_STORE, help='Локальный справочник подтверждений')
    parser.add_argument(
        "--output",
        type=Path,
        help='Новая или пустая папка результата',
    )
    parser.add_argument(
        "--cache",
        type=Path,
        default=Path(__file__).resolve().parents[2] / 'ui_cache' / 'dadata.json',
    )
    parser.add_argument(
        "--registry",
        type=Path,
        default=(
            Path(__file__).resolve().parents[2]
            / "registry_cache"
        ),
    )
    parser.add_argument('--licenses', type=Path,
                        default=Path(__file__).resolve().parents[2] / 'license_registry_cache',
                        help='Локальный индекс основного реестра лицензий')
    parser.add_argument('--config', type=Path, default=Path(__file__).resolve().parents[1] / 'config.json')
    parser.add_argument('--sheet', help='Название рабочего листа во всех входных книгах')
    parser.add_argument('--list-sheets', action='store_true', help='Показать листы и завершить без обработки')
    parser.add_argument('--check-dadata', '--online', dest='check_dadata', action='store_true',
                        help='Выбрать поиск только через DaData')
    parser.add_argument('--source', choices=('registry', 'dadata'),
                        help='Источник поиска. Для новых запусков по умолчанию выбран реестр лицензий.')
    parser.add_argument("--ask-token", action="store_true", help="Запросить API-ключ DaData без отображения ввода")

    args = parser.parse_args(argv)
    if args.check_dadata and args.source not in (None, 'dadata'):
        parser.error('--check-dadata несовместим с другим источником')
    source = 'dadata' if args.check_dadata else args.source or ('dadata' if args.ask_token else 'registry')
    if args.ask_token and source != 'dadata':
        parser.error('--ask-token требует --source dadata')

    if args.result or args.import_decisions:
        if not args.result or args.inputs or args.list_sheets or args.check_dadata or args.sheet:
            parser.error('Для повторного сохранения передайте --result и новую папку --output')
        if args.ask_token and not args.source:
            parser.error('Для повторного поиска через DaData укажите --source dadata')
        if args.source and (args.import_decisions or source == 'registry'):
            parser.error('Для результата можно отдельно перепроверить остаток через DaData')
    elif not args.inputs:
        parser.error('Укажите входные книги или --result')
    if args.list_sheets and args.confirm_form:
        parser.error('--confirm-form требует обработки результата')

    form_overrides = {}
    for code, official_name, genitive_name in args.confirm_form or []:
        if not code or not official_name.strip() or not genitive_name.strip() or code in form_overrides:
            parser.error('--confirm-form требует уникальный код и оба непустых названия')
        form_overrides[code] = {"official_name": official_name, "genitive_name": genitive_name, "verified": True}

    if args.list_sheets:
        try:
            for path in args.inputs:
                print(json.dumps({'file': path.name, 'sheets': list_sheets(path)}, ensure_ascii=False))
        except (OSError, ValueError, KeyError, zipfile.BadZipFile, ParseError, InvalidFileException) as error:
            print(f'Не удалось прочитать список листов: {error}', file=sys.stderr)
            return 1
        return 0
    if args.output is None:
        parser.error('Укажите --output для обработки')
    if args.output.exists() and not args.output.is_dir():
        parser.error('--output должен указывать на папку')

    if args.output.exists() and any(args.output.iterdir()):
        parser.error(
            "Папка результата должна быть новой или пустой"
        )

    try:
        decisions = load_store(args.decisions_store)
        config = json.loads(args.config.read_text(encoding='utf-8'))
        if args.result:
            result = load_result(args.result)
            if args.import_decisions:
                result, decisions = apply_import(result, args.import_decisions.read_bytes(), decisions)
            if args.source and result.get('identity') != 'school':
                parser.error('Для перепроверки остатка нужен результат нового сценария')
        else:
            records, sources = read_records(args.inputs, sheet_name=args.sheet, config=config, by_name=True)
            result = process(records, config, by_name=True)
            result.update(sources=sources, created_at_utc=datetime.now(timezone.utc).isoformat())
        if not args.result or args.source:
            client = None
            if source == 'dadata':
                token = getpass.getpass('API-ключ DaData: ') if args.ask_token else os.environ.get('DADATA_API_KEY', '')
                if not token.strip():
                    parser.error('Для DaData нужен DADATA_API_KEY или --ask-token')
                client = DaDataClient(token.strip())

            def progress(done, total):
                print(f'Обработано групп: {done}/{total}', file=sys.stderr, flush=True)

            search(result, args.registry, config, licenses_path=args.licenses,
                   cache=args.cache, client=client, on_progress=progress, manual_decisions=decisions, source=source,
                   pending_only=bool(args.result))
        catalog = remember_cards(result, decisions)
        aggregate(result)
        selected_codes = {candidate_key(postal_candidate(group['selected'], result.get('identity') == 'school'), result.get('identity') == 'school') for group in result['resolution']['groups']
                         if group.get('selected')}
        unknown_codes = form_overrides.keys() - selected_codes
        if unknown_codes:
            parser.error('--confirm-form: код учреждения не найден: ' + ', '.join(sorted(unknown_codes)))
        save(result, args.output, overrides=form_overrides, forms_store=forms_store_path(args.decisions_store))
        if args.import_decisions or catalog != decisions:
            save_store(args.decisions_store, catalog)
    except (OSError, ValueError, KeyError, zipfile.BadZipFile, ParseError, InvalidFileException) as error:
        print(f'Ошибка обработки: {error}', file=sys.stderr)
        return 1

    for warning in result.get('warnings', []):
        print(warning, file=sys.stderr)
    for error in result.get('source_fill', {}).get('errors', []):
        print(f'Не удалось заполнить копию исходной книги: {error}', file=sys.stderr)
    print(f'Excel: {args.output / "schools.xlsx"}')
    print(f'Журнал: {args.output / "processing_log.json"}')
    print(f'Шаблон ручных решений: {args.output / "manual_decisions.xlsx"}')

    print(
        json.dumps(
            result["full_summary"],
            ensure_ascii=False,
            indent=2,
        )
    )

    return (
        2
        if (result["full_summary"]["Ошибка или пропуск запроса"] or result.get('source_fill', {}).get('errors')
            or result.get('license_unavailable'))
        else 0
    )


if __name__ == "__main__":
    raise SystemExit(main())
