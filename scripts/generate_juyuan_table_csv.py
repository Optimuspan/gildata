from __future__ import annotations

import argparse
import csv
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

import pyodbc
from openpyxl import load_workbook


WORKSPACE_ROOT = Path(__file__).resolve().parents[1]
MAIN_WORKBOOK_PATH = WORKSPACE_ROOT / "2026工银科技投标评估.xlsx"
REQUIREMENT_DIR = WORKSPACE_ROOT / "需求文档"
SQL_TEMPLATE_PATH = WORKSPACE_ROOT / "表结构查询.sql"
OUTPUT_DIR = WORKSPACE_ROOT / "output"
SAMPLE_OUTPUT_DIR = OUTPUT_DIR / "samples"

DEFAULT_SERVER = "10.106.22.60"
DEFAULT_DATABASE = "INTERFACEDB"
DEFAULT_DRIVER = "ODBC Driver 17 for SQL Server"

OUTPUT_HEADERS = [
    "序号",
    "字段中文名",
    "参数类型",
    "聚源中文表名",
    "聚源英文表名",
    "聚源中文字段名",
    "聚源英文字段名",
    "常量",
    "备注",
]

MAIN_HEADER_TABLE_NAMES = {"表/接口名"}
MAIN_HEADER_FOLDER_NAMES = {"表结构所在文件夹"}
MAIN_HEADER_CORRESPONDING_TABLE_NAMES = {"对应表名"}

TABLE_NAME_LABELS = {
    "数据表中文名",
    "表中文名称",
    "表中文名",
}
SERIAL_HEADERS = {"序号", "字段序号"}
FIELD_NAME_HEADERS = {"字段中文名", "中文字段名", "字段名称", "字段", "名称"}
PARAM_TYPE_HEADERS = {"参数类型", "类型/长度", "类型长度", "字段类型"}
TABLE_NAME_HEADERS = {"表中文名", "表名", "数据表中文名"}
CONSTANT_HEADERS = {"码值编号", "常量", "默认值"}
REMARK_HEADERS = {"备注", "注释", "描述"}
SYSTEM_DATABASE_NAMES = {"master", "model", "msdb", "tempdb"}
DATE_TYPE_NAMES = {"date", "datetime", "datetime2", "smalldatetime", "datetimeoffset", "time"}
DATE_COLUMN_KEYWORDS = (
    "date",
    "dt",
    "day",
    "time",
    "period",
    "ann",
    "trade",
    "pub",
    "end",
    "begin",
    "report",
)


class ResolutionError(RuntimeError):
    pass


@dataclass(frozen=True)
class MainWorkbookRecord:
    interface_name: str
    structure_folder: str
    corresponding_table_name: str
    source_sheet: str
    source_row: int


@dataclass(frozen=True)
class TableAlias:
    catalog_name: str
    english_name: str
    chinese_name: str


@dataclass(frozen=True)
class MetadataRow:
    column_number: str
    column_name: str
    chi_name: str
    english_table_name: str
    chinese_table_name: str


@dataclass(frozen=True)
class RequirementField:
    sequence: str
    field_name: str
    param_type: str
    constant: str
    remark: str


@dataclass(frozen=True)
class RequirementTable:
    table_name: str
    sheet_name: str
    workbook_path: Path
    fields: tuple[RequirementField, ...]
    aliases: tuple[str, ...]
    source_priority: int


@dataclass(frozen=True)
class DataObjectLocation:
    database_name: str
    schema_name: str
    object_name: str
    object_type: str


@dataclass(frozen=True)
class DataColumn:
    column_name: str
    data_type: str
    ordinal_position: int
    is_primary_key: bool


@dataclass(frozen=True)
class SampleColumn:
    source_column_name: str
    output_header: str


@dataclass(frozen=True)
class RunResult:
    mapping_csv_path: Path
    sample_csv_path: Path
    requirement_table: RequirementTable
    chinese_table_name: str
    english_table_name: str
    matched_count: int
    total_field_count: int
    sample_row_count: int


def cell_text(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def normalize_text(value: object) -> str:
    text = cell_text(value)
    text = text.replace("\n", " ").replace("\r", " ").replace("\u3000", " ")
    text = re.sub(r"\s+", "", text)
    return text.casefold()


def normalize_label(value: object) -> str:
    text = normalize_text(value)
    return text.rstrip(":：")


def normalize_sequence(value: str) -> str:
    text = cell_text(value)
    if re.fullmatch(r"\d+\.0", text):
        return text[:-2]
    return text


def unique_preserve_order(values: Iterable[str]) -> list[str]:
    result: list[str] = []
    seen: set[str] = set()
    for value in values:
        cleaned = cell_text(value)
        if not cleaned:
            continue
        key = normalize_text(cleaned)
        if not key or key in seen:
            continue
        seen.add(key)
        result.append(cleaned)
    return result


def sanitize_filename(value: str) -> str:
    cleaned = re.sub(r"[\\/:*?\"<>|]+", "_", cell_text(value))
    cleaned = cleaned.strip(" .")
    return cleaned or "table_result"


def quote_identifier(value: str) -> str:
    return f"[{value.replace(']', ']]')}]"


def format_sample_value(value: object) -> str:
    if value is None:
        return ""
    return str(value)


def connect_sql_server(server: str, database: str, driver: str) -> pyodbc.Connection:
    connection_string = (
        f"DRIVER={{{driver}}};"
        f"SERVER={server};"
        f"DATABASE={database};"
        "Trusted_Connection=yes;"
        "TrustServerCertificate=yes"
    )
    return pyodbc.connect(connection_string, timeout=15)


def scan_main_workbook(path: Path) -> list[MainWorkbookRecord]:
    workbook = load_workbook(path, read_only=False, data_only=True)
    results: list[MainWorkbookRecord] = []

    for worksheet in workbook.worksheets:
        header_map: dict[str, int] | None = None
        for row_index, row in enumerate(worksheet.iter_rows(min_row=1, max_col=20, values_only=True), start=1):
            values = [cell_text(cell) for cell in row]
            if header_map is None:
                header_map = detect_main_header(values)
                continue

            interface_name = values[header_map["table"]] if header_map["table"] < len(values) else ""
            structure_folder = values[header_map["folder"]] if header_map["folder"] < len(values) else ""
            corresponding_table_name = ""
            if "corresponding" in header_map and header_map["corresponding"] < len(values):
                corresponding_table_name = values[header_map["corresponding"]]

            if not interface_name and not structure_folder and not corresponding_table_name:
                continue

            if not interface_name:
                continue

            results.append(
                MainWorkbookRecord(
                    interface_name=interface_name,
                    structure_folder=structure_folder,
                    corresponding_table_name=corresponding_table_name,
                    source_sheet=worksheet.title,
                    source_row=row_index,
                )
            )

    workbook.close()
    return results


def detect_main_header(values: list[str]) -> dict[str, int] | None:
    table_index = folder_index = corresponding_index = None
    for index, value in enumerate(values):
        normalized = normalize_label(value)
        if normalized in {normalize_label(name) for name in MAIN_HEADER_TABLE_NAMES}:
            table_index = index
        elif normalized in {normalize_label(name) for name in MAIN_HEADER_FOLDER_NAMES}:
            folder_index = index
        elif normalized in {normalize_label(name) for name in MAIN_HEADER_CORRESPONDING_TABLE_NAMES}:
            corresponding_index = index

    if table_index is None or folder_index is None:
        return None

    result = {"table": table_index, "folder": folder_index}
    if corresponding_index is not None:
        result["corresponding"] = corresponding_index
    return result


def resolve_table_aliases(connection: pyodbc.Connection, table_name: str) -> list[TableAlias]:
    sql = """
        SELECT DISTINCT
            a.TableName AS CatalogName,
            COALESCE(b.TableName, '') AS EnglishName,
            COALESCE(b.TableChiName, a.TableName) AS ChineseName
        FROM dbo.Table_Catalog a
        LEFT JOIN dbo.Table_Description b
            ON a.TableName = b.TableChiName
        WHERE a.TableName = ? OR b.TableName = ? OR b.TableChiName = ?
        ORDER BY CatalogName, EnglishName
    """

    rows = connection.cursor().execute(sql, table_name, table_name, table_name).fetchall()
    return [
        TableAlias(
            catalog_name=cell_text(row.CatalogName),
            english_name=cell_text(row.EnglishName),
            chinese_name=cell_text(row.ChineseName),
        )
        for row in rows
    ]


def fetch_metadata_rows(
    connection: pyodbc.Connection,
    sql_template_path: Path,
    catalog_names: list[str],
) -> list[MetadataRow]:
    if not catalog_names:
        return []

    sql_template = sql_template_path.read_text(encoding="utf-8")
    placeholders = ", ".join("?" for _ in catalog_names)
    replacement = f"where a.TableName in ({placeholders})\norder by"
    sql = re.sub(
        r"where\s+a\.TableName\s+in\s*\(.*?\)\s*order\s+by",
        replacement,
        sql_template,
        flags=re.IGNORECASE | re.DOTALL,
    )

    if sql == sql_template:
        sql = """
            select distinct a.TableName, b.TableName, c.*
            from INTERFACEDB.dbo.Table_Catalog a
            left join INTERFACEDB.dbo.Table_Description b on a.TableName = b.TableChiName
            left join INTERFACEDB..Table_NameInfo c on a.TableID = c.TableID
            where a.TableName in ({placeholders})
            order by b.TableName asc, c.ColumnNumber asc
        """.format(placeholders=placeholders)

    cursor = connection.cursor()
    cursor.execute(sql, catalog_names)
    column_names = [column[0] for column in cursor.description]
    rows = cursor.fetchall()
    column_number_index = column_names.index("ColumnNumber")
    column_name_index = column_names.index("ColumnName")
    chi_name_index = column_names.index("ChiName")

    result: list[MetadataRow] = []
    for row in rows:
        result.append(
            MetadataRow(
                column_number=normalize_sequence(cell_text(row[column_number_index])),
                column_name=cell_text(row[column_name_index]),
                chi_name=cell_text(row[chi_name_index]),
                english_table_name=cell_text(row[1]),
                chinese_table_name=cell_text(row[0]),
            )
        )

    return result


def build_requirement_file_index(base_dir: Path) -> list[Path]:
    return sorted(base_dir.rglob("*.xlsx"))


def find_files_for_structure_folder(requirement_files: list[Path], folder_name: str) -> list[Path]:
    target = normalize_text(folder_name)
    if not target:
        return []

    exact_matches = [path for path in requirement_files if normalize_text(path.stem) == target]
    if exact_matches:
        return exact_matches

    return [path for path in requirement_files if target in normalize_text(path.stem)]


def parse_requirement_workbook(path: Path) -> list[RequirementTable]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    tables: list[RequirementTable] = []

    for worksheet in workbook.worksheets:
        rows = [[cell_text(cell) for cell in row] for row in worksheet.iter_rows(values_only=True)]
        current_table_hint = ""
        row_index = 0

        while row_index < len(rows):
            values = rows[row_index]
            table_hint = extract_table_name_label(values)
            if table_hint:
                current_table_hint = table_hint

            header_map = detect_requirement_header(values)
            if header_map is None:
                row_index += 1
                continue

            fields, next_index, table_names_from_rows = collect_requirement_fields(rows, row_index + 1, header_map)
            if fields:
                aliases = unique_preserve_order(
                    [
                        current_table_hint,
                        worksheet.title,
                        *table_names_from_rows,
                    ]
                )
                table_name = aliases[0] if aliases else worksheet.title
                tables.append(
                    RequirementTable(
                        table_name=table_name,
                        sheet_name=worksheet.title,
                        workbook_path=path,
                        fields=tuple(fields),
                        aliases=tuple(aliases),
                        source_priority=0,
                    )
                )
                current_table_hint = ""

            row_index = next_index

    workbook.close()
    return tables


def extract_table_name_label(values: list[str]) -> str:
    non_empty_values = [cell_text(value) for value in values if cell_text(value)]
    if len(non_empty_values) < 2:
        return ""

    if normalize_label(non_empty_values[0]) not in {normalize_label(label) for label in TABLE_NAME_LABELS}:
        return ""

    return non_empty_values[1]


def detect_requirement_header(values: list[str]) -> dict[str, int] | None:
    serial_index = field_index = None
    param_index = table_name_index = constant_index = remark_index = None

    for index, value in enumerate(values):
        normalized = normalize_label(value)
        if normalized in {normalize_label(item) for item in SERIAL_HEADERS}:
            serial_index = index
        elif normalized in {normalize_label(item) for item in FIELD_NAME_HEADERS}:
            field_index = index
        elif normalized in {normalize_label(item) for item in PARAM_TYPE_HEADERS}:
            param_index = index
        elif normalized in {normalize_label(item) for item in TABLE_NAME_HEADERS}:
            table_name_index = index
        elif normalized in {normalize_label(item) for item in CONSTANT_HEADERS}:
            constant_index = index
        elif normalized in {normalize_label(item) for item in REMARK_HEADERS}:
            remark_index = index

    if serial_index is None or field_index is None:
        return None

    result = {"serial": serial_index, "field": field_index}
    if param_index is not None:
        result["param"] = param_index
    if table_name_index is not None:
        result["table_name"] = table_name_index
    if constant_index is not None:
        result["constant"] = constant_index
    if remark_index is not None:
        result["remark"] = remark_index
    return result


def collect_requirement_fields(
    rows: list[list[str]],
    start_index: int,
    header_map: dict[str, int],
) -> tuple[list[RequirementField], int, list[str]]:
    fields: list[RequirementField] = []
    table_names: list[str] = []
    row_index = start_index

    while row_index < len(rows):
        values = rows[row_index]
        if is_blank_row(values):
            break

        serial = get_value_by_index(values, header_map.get("serial"))
        if not serial:
            break

        table_name = get_value_by_index(values, header_map.get("table_name"))
        if table_name:
            table_names.append(table_name)

        fields.append(
            RequirementField(
                sequence=normalize_sequence(serial),
                field_name=get_value_by_index(values, header_map.get("field")),
                param_type=get_value_by_index(values, header_map.get("param")),
                constant=get_value_by_index(values, header_map.get("constant")),
                remark=get_value_by_index(values, header_map.get("remark")),
            )
        )
        row_index += 1

    return fields, row_index + 1, table_names


def get_value_by_index(values: list[str], index: int | None) -> str:
    if index is None or index >= len(values):
        return ""
    return cell_text(values[index])


def is_blank_row(values: list[str]) -> bool:
    return not any(cell_text(value) for value in values)


def match_main_workbook_records(records: list[MainWorkbookRecord], aliases: list[str]) -> list[MainWorkbookRecord]:
    targets = {normalize_text(alias) for alias in aliases if alias}
    matches: list[MainWorkbookRecord] = []

    for record in records:
        candidates = {
            normalize_text(record.interface_name),
            normalize_text(record.corresponding_table_name),
        }
        if targets.intersection(candidates):
            matches.append(record)

    return matches


def select_requirement_table(
    requirement_files: list[Path],
    parsed_cache: dict[Path, list[RequirementTable]],
    main_matches: list[MainWorkbookRecord],
    aliases: list[str],
    metadata_rows: list[MetadataRow],
) -> RequirementTable:
    alias_keys = {normalize_text(alias) for alias in aliases if alias}
    metadata_keys = {normalize_text(row.chi_name) for row in metadata_rows if row.chi_name}

    candidates: list[RequirementTable] = []

    for record in main_matches:
        for workbook_path in find_files_for_structure_folder(requirement_files, record.structure_folder):
            for table in parsed_cache.setdefault(workbook_path, parse_requirement_workbook(workbook_path)):
                source_priority = 80
                if table_matches_aliases(table, [record.interface_name, record.corresponding_table_name, *aliases]):
                    source_priority = 120

                candidates.append(
                    RequirementTable(
                        table_name=table.table_name,
                        sheet_name=table.sheet_name,
                        workbook_path=table.workbook_path,
                        fields=table.fields,
                        aliases=table.aliases,
                        source_priority=source_priority,
                    )
                )

    if not candidates:
        for workbook_path in requirement_files:
            for table in parsed_cache.setdefault(workbook_path, parse_requirement_workbook(workbook_path)):
                if table_matches_aliases(table, aliases):
                    candidates.append(table)

    if not candidates:
        raise ResolutionError("未在需求文档中找到匹配的表结构。")

    scored_candidates = sorted(
        ((score_requirement_table(candidate, alias_keys, metadata_keys), candidate) for candidate in candidates),
        key=lambda item: item[0],
        reverse=True,
    )

    best_score, best_candidate = scored_candidates[0]
    if len(scored_candidates) > 1 and best_score == scored_candidates[1][0]:
        top_candidates = scored_candidates[: min(3, len(scored_candidates))]
        details = "; ".join(
            f"{candidate.workbook_path.name}/{candidate.sheet_name}/{candidate.table_name}"
            for _, candidate in top_candidates
        )
        raise ResolutionError(f"命中了多个同分候选表，请进一步确认输入名称。候选项: {details}")

    return best_candidate


def table_matches_aliases(table: RequirementTable, aliases: list[str]) -> bool:
    alias_keys = {normalize_text(alias) for alias in aliases if alias}
    if not alias_keys:
        return False

    candidate_keys = {normalize_text(table.table_name), normalize_text(table.sheet_name)}
    candidate_keys.update(normalize_text(alias) for alias in table.aliases if alias)
    return bool(alias_keys.intersection(candidate_keys))


def score_requirement_table(
    table: RequirementTable,
    alias_keys: set[str],
    metadata_keys: set[str],
) -> int:
    score = table.source_priority

    if normalize_text(table.table_name) in alias_keys:
        score += 20
    if normalize_text(table.sheet_name) in alias_keys:
        score += 10
    for alias in table.aliases:
        if normalize_text(alias) in alias_keys:
            score += 5

    matched_fields = 0
    for field in table.fields:
        if normalize_text(field.field_name) in metadata_keys:
            matched_fields += 1
    score += matched_fields

    return score


def build_output_rows(requirement_table: RequirementTable, metadata_rows: list[MetadataRow]) -> tuple[list[dict[str, str]], list[str]]:
    metadata_by_field: dict[str, MetadataRow] = {}
    for row in metadata_rows:
        key = normalize_text(row.chi_name)
        if key and key not in metadata_by_field:
            metadata_by_field[key] = row

    output_rows: list[dict[str, str]] = []
    unmatched_fields: list[str] = []

    default_table_cn = metadata_rows[0].chinese_table_name if metadata_rows else ""
    default_table_en = metadata_rows[0].english_table_name if metadata_rows else ""

    for field in requirement_table.fields:
        metadata = match_metadata_row(field.field_name, metadata_by_field)
        if not metadata and field.field_name:
            unmatched_fields.append(field.field_name)

        output_rows.append(
            {
                "序号": field.sequence,
                "字段中文名": field.field_name,
                "参数类型": field.param_type,
                "聚源中文表名": metadata.chinese_table_name if metadata else default_table_cn,
                "聚源英文表名": metadata.english_table_name if metadata else default_table_en,
                "聚源中文字段名": metadata.chi_name if metadata else "",
                "聚源英文字段名": metadata.column_name if metadata else "",
                "常量": field.constant,
                "备注": field.remark,
            }
        )

    return output_rows, unmatched_fields


def match_metadata_row(field_name: str, metadata_by_field: dict[str, MetadataRow]) -> MetadataRow | None:
    normalized_field_name = normalize_text(field_name)
    if not normalized_field_name:
        return None

    exact_match = metadata_by_field.get(normalized_field_name)
    if exact_match is not None:
        return exact_match

    partial_matches = [
        row
        for metadata_key, row in metadata_by_field.items()
        if normalized_field_name in metadata_key or metadata_key in normalized_field_name
    ]
    if len(partial_matches) == 1:
        return partial_matches[0]

    return None


def fetch_user_database_names(server: str, driver: str) -> list[str]:
    with connect_sql_server(server, "master", driver) as connection:
        rows = connection.cursor().execute(
            "SELECT name FROM sys.databases WHERE database_id > 4 AND state = 0 ORDER BY name"
        ).fetchall()

    return [cell_text(row[0]) for row in rows if cell_text(row[0]) and cell_text(row[0]) not in SYSTEM_DATABASE_NAMES]


def locate_data_object(server: str, driver: str, object_names: list[str]) -> DataObjectLocation:
    candidate_names = unique_preserve_order(object_names)
    if not candidate_names:
        raise ResolutionError("未找到可用于提取样例数据的英文表名。")

    placeholders = ", ".join("?" for _ in candidate_names)
    sql = f"""
        SELECT s.name, o.name, o.type_desc
        FROM sys.objects o
        JOIN sys.schemas s ON s.schema_id = o.schema_id
        WHERE o.name IN ({placeholders})
          AND o.type IN ('U', 'V')
        ORDER BY o.name
    """

    matches: list[DataObjectLocation] = []
    for database_name in fetch_user_database_names(server, driver):
        try:
            with connect_sql_server(server, database_name, driver) as connection:
                rows = connection.cursor().execute(sql, *candidate_names).fetchall()
        except pyodbc.Error:
            continue

        for row in rows:
            matches.append(
                DataObjectLocation(
                    database_name=database_name,
                    schema_name=cell_text(row[0]),
                    object_name=cell_text(row[1]),
                    object_type=cell_text(row[2]),
                )
            )

    if not matches:
        raise ResolutionError("已找到字段匹配关系，但未在数据库中定位到真实数据表。")

    preferred_matches = [
        match
        for candidate_name in candidate_names
        for match in matches
        if normalize_text(match.object_name) == normalize_text(candidate_name)
    ]
    if preferred_matches:
        return preferred_matches[0]

    return matches[0]


def fetch_data_columns(
    connection: pyodbc.Connection,
    schema_name: str,
    object_name: str,
) -> list[DataColumn]:
    object_full_name = f"{schema_name}.{object_name}"
    sql = """
        SELECT
            c.name,
            ty.name,
            c.column_id,
            CASE WHEN pk.column_id IS NULL THEN 0 ELSE 1 END AS IsPrimaryKey
        FROM sys.columns c
        JOIN sys.types ty
            ON c.user_type_id = ty.user_type_id
        LEFT JOIN (
            SELECT ic.column_id
            FROM sys.indexes i
            JOIN sys.index_columns ic
                ON i.object_id = ic.object_id
               AND i.index_id = ic.index_id
            WHERE i.object_id = OBJECT_ID(?)
              AND i.is_primary_key = 1
        ) pk
            ON c.column_id = pk.column_id
        WHERE c.object_id = OBJECT_ID(?)
        ORDER BY c.column_id
    """

    rows = connection.cursor().execute(sql, object_full_name, object_full_name).fetchall()
    return [
        DataColumn(
            column_name=cell_text(row[0]),
            data_type=cell_text(row[1]),
            ordinal_position=int(row[2]),
            is_primary_key=bool(row[3]),
        )
        for row in rows
    ]


def is_date_candidate(column: DataColumn) -> bool:
    if normalize_text(column.data_type) in DATE_TYPE_NAMES:
        return True

    normalized_name = normalize_text(column.column_name)
    return any(keyword in normalized_name for keyword in DATE_COLUMN_KEYWORDS)


def choose_order_columns(columns: list[DataColumn]) -> list[str]:
    primary_key_columns = [column for column in columns if column.is_primary_key]

    for candidates in (
        [column for column in primary_key_columns if is_date_candidate(column)],
        [column for column in columns if is_date_candidate(column)],
    ):
        if candidates:
            chosen = [candidates[0].column_name]
            chosen.extend(
                column.column_name
                for column in primary_key_columns
                if normalize_text(column.column_name) != normalize_text(candidates[0].column_name)
            )
            return chosen

    if primary_key_columns:
        return [column.column_name for column in primary_key_columns]

    return []


def build_sample_columns(output_rows: list[dict[str, str]], data_columns: list[DataColumn]) -> list[SampleColumn]:
    available_columns = {normalize_text(column.column_name): column for column in data_columns}
    sample_columns: list[SampleColumn] = []
    seen: set[str] = set()

    for row in output_rows:
        source_column_name = cell_text(row["聚源英文字段名"])
        if not source_column_name:
            continue

        source_key = normalize_text(source_column_name)
        if source_key in seen or source_key not in available_columns:
            continue

        seen.add(source_key)
        sample_columns.append(
            SampleColumn(
                source_column_name=available_columns[source_key].column_name,
                output_header=cell_text(row["字段中文名"]) or cell_text(row["聚源中文字段名"]) or source_column_name,
            )
        )

    return sample_columns


def fetch_sample_rows(
    connection: pyodbc.Connection,
    location: DataObjectLocation,
    sample_columns: list[SampleColumn],
    order_columns: list[str],
    limit: int = 5000,
) -> list[tuple[object, ...]]:
    if not sample_columns:
        raise ResolutionError("字段匹配成功，但没有可用于提取样例的数据库字段。")

    select_clause = ", ".join(quote_identifier(column.source_column_name) for column in sample_columns)
    from_clause = f"{quote_identifier(location.schema_name)}.{quote_identifier(location.object_name)}"
    sql = f"SELECT TOP {limit} {select_clause} FROM {from_clause}"

    if order_columns:
        order_clause = ", ".join(f"{quote_identifier(column_name)} DESC" for column_name in order_columns)
        sql = f"{sql} ORDER BY {order_clause}"

    return connection.cursor().execute(sql).fetchall()


def write_csv(output_path: Path, rows: list[dict[str, str]]) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", encoding="utf-8-sig", newline="") as file:
        writer = csv.DictWriter(file, fieldnames=OUTPUT_HEADERS)
        writer.writeheader()
        writer.writerows(rows)


def write_sample_csv(output_path: Path, sample_columns: list[SampleColumn], rows: list[tuple[object, ...]]) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", encoding="utf-8-sig", newline="") as file:
        writer = csv.writer(file)
        writer.writerow([column.output_header for column in sample_columns])
        for row in rows:
            writer.writerow([format_sample_value(value) for value in row])


def run(table_name: str, server: str, database: str, driver: str, output_path: Path | None) -> RunResult:
    main_records = scan_main_workbook(MAIN_WORKBOOK_PATH)
    direct_main_matches = match_main_workbook_records(main_records, [table_name])

    with connect_sql_server(server, database, driver) as connection:
        aliases_from_db = resolve_table_aliases(connection, table_name)
        alias_names = unique_preserve_order(
            [
                table_name,
                *(record.corresponding_table_name for record in direct_main_matches),
                *(record.interface_name for record in direct_main_matches),
                *(alias.catalog_name for alias in aliases_from_db),
                *(alias.english_name for alias in aliases_from_db),
                *(alias.chinese_name for alias in aliases_from_db),
            ]
        )

        main_matches = match_main_workbook_records(main_records, alias_names)
        catalog_names = unique_preserve_order(
            [
                *(alias.catalog_name for alias in aliases_from_db),
                *(record.interface_name for record in direct_main_matches if record.interface_name),
            ]
        )

        if not aliases_from_db and direct_main_matches:
            derived_aliases = []
            for record in direct_main_matches:
                if record.corresponding_table_name:
                    derived_aliases.extend(resolve_table_aliases(connection, record.corresponding_table_name))

            if derived_aliases:
                aliases_from_db = derived_aliases
                alias_names = unique_preserve_order(
                    [
                        *alias_names,
                        *(alias.catalog_name for alias in aliases_from_db),
                        *(alias.english_name for alias in aliases_from_db),
                        *(alias.chinese_name for alias in aliases_from_db),
                    ]
                )
                main_matches = match_main_workbook_records(main_records, alias_names)
                catalog_names = unique_preserve_order(alias.catalog_name for alias in aliases_from_db)

        if not catalog_names and main_matches:
            catalog_names = unique_preserve_order(record.interface_name for record in main_matches)

        metadata_rows = fetch_metadata_rows(connection, SQL_TEMPLATE_PATH, catalog_names)
        if not metadata_rows and main_matches:
            metadata_rows = fetch_metadata_rows(
                connection,
                SQL_TEMPLATE_PATH,
                unique_preserve_order(record.interface_name for record in main_matches),
            )

    requirement_files = build_requirement_file_index(REQUIREMENT_DIR)
    parsed_cache: dict[Path, list[RequirementTable]] = {}
    requirement_table = select_requirement_table(
        requirement_files=requirement_files,
        parsed_cache=parsed_cache,
        main_matches=main_matches,
        aliases=alias_names,
        metadata_rows=metadata_rows,
    )

    if not metadata_rows:
        raise ResolutionError("已找到需求文档中的表结构，但数据库中未查到对应的聚源表结构。")

    rows, unmatched_fields = build_output_rows(requirement_table, metadata_rows)
    resolved_output_path = output_path or OUTPUT_DIR / f"{sanitize_filename(table_name)}.csv"
    write_csv(resolved_output_path, rows)

    chinese_table_name = metadata_rows[0].chinese_table_name
    english_table_name = metadata_rows[0].english_table_name
    data_location = locate_data_object(server, driver, [english_table_name, *alias_names])
    with connect_sql_server(server, data_location.database_name, driver) as sample_connection:
        data_columns = fetch_data_columns(sample_connection, data_location.schema_name, data_location.object_name)
        sample_columns = build_sample_columns(rows, data_columns)
        order_columns = choose_order_columns(data_columns)
        sample_rows = fetch_sample_rows(sample_connection, data_location, sample_columns, order_columns)

    sample_output_path = SAMPLE_OUTPUT_DIR / f"{sanitize_filename(chinese_table_name)}.csv"
    write_sample_csv(sample_output_path, sample_columns, sample_rows)

    matched_count = len([row for row in rows if row["聚源英文字段名"]])
    print(f"CSV 输出: {resolved_output_path}")
    print(f"样例 CSV 输出: {sample_output_path}")
    print(
        "需求文档来源: "
        f"{requirement_table.workbook_path.relative_to(WORKSPACE_ROOT)} | {requirement_table.sheet_name} | {requirement_table.table_name}"
    )
    print(f"数据库表: {english_table_name} / {chinese_table_name}")
    print(f"样例数据来源: {data_location.database_name}.{data_location.schema_name}.{data_location.object_name}")
    print(f"字段匹配: {matched_count}/{len(rows)}")
    print(f"样例行数: {len(sample_rows)}")
    if unmatched_fields:
        print("未匹配字段: " + ", ".join(unmatched_fields[:20]))

    return RunResult(
        mapping_csv_path=resolved_output_path,
        sample_csv_path=sample_output_path,
        requirement_table=requirement_table,
        chinese_table_name=chinese_table_name,
        english_table_name=english_table_name,
        matched_count=matched_count,
        total_field_count=len(rows),
        sample_row_count=len(sample_rows),
    )


def build_argument_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="根据表名生成聚源字段匹配 CSV 和样例 CSV")
    parser.add_argument("--table-name", required=True, help="输入表名，例如 AShareTypeCode 或 类型编码表")
    parser.add_argument("--server", default=DEFAULT_SERVER, help=f"SQL Server 地址，默认 {DEFAULT_SERVER}")
    parser.add_argument("--database", default=DEFAULT_DATABASE, help=f"数据库名，默认 {DEFAULT_DATABASE}")
    parser.add_argument("--driver", default=DEFAULT_DRIVER, help=f"ODBC 驱动，默认 {DEFAULT_DRIVER}")
    parser.add_argument("--output", type=Path, help="输出字段匹配 CSV 路径，默认 output/<表名>.csv")
    return parser


def main() -> int:
    parser = build_argument_parser()
    args = parser.parse_args()

    try:
        run(
            table_name=args.table_name,
            server=args.server,
            database=args.database,
            driver=args.driver,
            output_path=args.output,
        )
    except ResolutionError as error:
        print(f"错误: {error}", file=sys.stderr)
        return 1
    except pyodbc.Error as error:
        print(f"数据库连接或查询失败: {error}", file=sys.stderr)
        return 2
    except FileNotFoundError as error:
        print(f"文件不存在: {error}", file=sys.stderr)
        return 3

    return 0


if __name__ == "__main__":
    raise SystemExit(main())

