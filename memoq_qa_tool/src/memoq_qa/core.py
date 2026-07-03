from __future__ import annotations

import csv
import difflib
import json
import re
import unicodedata
from collections import Counter, defaultdict
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font
from striprtf.striprtf import rtf_to_text

UNIT_TOKENS = [
    "km/h",
    "kWh",
    "mL",
    "min",
    "km",
    "kg",
    "L",
    "°C",
    "°F",
    "W",
    "V",
    "A",
    "g",
    "s",
    "h",
    "m",
]

UNIT_PATTERN = re.compile(
    r"(?<![A-Za-z0-9/%$])(" + "|".join(re.escape(token) for token in UNIT_TOKENS) + r")(?![A-Za-z])"
)
UNESCAPED_SINGLE_QUOTE_PATTERN = re.compile(r"(?<!\\)'")
NUMBER_PATTERN = re.compile(r"[-+]?\d+(?:[.,]\d+)?")
UUID_PATTERN = re.compile(
    r"^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$"
)
ESCAPE_SEQUENCE_PATTERN = re.compile(r"\\(?:n|r|t|\\|'|\")")
TAG_PATTERN = re.compile(r"</?[^>\n]+?>")
VARIABLE_PATTERN = re.compile(r"\{[^{}\n]+\}")
PERCENT_ESCAPE_PATTERN = re.compile(r"%%")
PRINTF_VARIABLE_PATTERN = re.compile(r"%(?:\d+\$)?[-+#0 ,(]*\d*(?:\.\d+)?[a-zA-Z]")
NORMALIZED_HEADER_PATTERN = re.compile(r"[^a-z0-9]+")
ARABIC_DIACRITIC_PATTERN = re.compile(r"[\u064B-\u065F\u0670\u06D6-\u06ED]")
NON_WORD_PATTERN = re.compile(r"[^\w\s]+", re.UNICODE)
SPACE_PATTERN = re.compile(r"\s+")
PROTECTED_TOKEN_PATTERNS = (
    ESCAPE_SEQUENCE_PATTERN,
    TAG_PATTERN,
    VARIABLE_PATTERN,
    PERCENT_ESCAPE_PATTERN,
    PRINTF_VARIABLE_PATTERN,
)
KNOWN_META_HEADERS = {
    "id",
    "row",
    "rowno",
    "rownum",
    "rownumber",
    "status",
    "comment",
    "comments",
    "note",
    "notes",
    "segmentuid",
    "guid",
    "uuid",
}


@dataclass
class Segment:
    row_no: str
    segment_uid: str
    source: str
    target: str
    source_column: str
    target_column: str
    status: str = ""
    comment: str = ""
    protected_tokens_source: list[str] = field(default_factory=list)
    protected_tokens_target: list[str] = field(default_factory=list)
    units_source: list[str] = field(default_factory=list)
    units_target: list[str] = field(default_factory=list)
    numbers_source: list[str] = field(default_factory=list)
    numbers_target: list[str] = field(default_factory=list)
    risk_flags: list[str] = field(default_factory=list)


@dataclass
class GlossaryEntry:
    source_term: str
    target_term: str
    lang: str = ""
    note: str = ""


@dataclass
class Issue:
    row_no: str
    segment_uid: str
    source: str
    target: str
    issue_type: str
    severity: str
    evidence: str
    suggested_fix: str
    status: str = "Open"
    translator_reply: str = ""
    source_column: str = ""
    target_column: str = ""
    origin: str = "rule"


def normalize_header(value: str) -> str:
    return NORMALIZED_HEADER_PATTERN.sub("", value.lower().strip())


def read_input_text(path: Path) -> str:
    suffix = path.suffix.lower()
    raw = path.read_bytes()
    if suffix == ".rtf":
        return rtf_to_text(raw.decode("utf-8", errors="ignore"))
    for encoding in ("utf-8-sig", "utf-8", "utf-16", "cp1252", "latin1"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="ignore")


def sniff_delimiter(header_line: str) -> str:
    if "\t" in header_line:
        return "\t"
    if "|" in header_line:
        return "|"
    try:
        return csv.Sniffer().sniff(header_line).delimiter
    except csv.Error:
        return ","


def clean_text(value: str) -> str:
    if value is None:
        return ""
    return str(value).replace("\r\n", "\\n").replace("\r", "\\n").replace("\n", "\\n").strip()


def adjust_headers(headers: list[str], rows: list[list[str]]) -> list[str]:
    if not rows:
        return headers
    sample = next((row for row in rows if any(cell.strip() for cell in row)), [])
    if not sample:
        return headers
    if len(sample) == len(headers) + 1 and headers and normalize_header(headers[0]) == "id":
        return [headers[0], "segment_uid", *headers[1:]]
    if len(sample) > len(headers):
        for idx in range(len(headers), len(sample)):
            headers.append(f"extra_{idx - len(headers) + 1}")
    return headers


def parse_table_file(
    path: Path,
    source_column: str | None = None,
    target_column: str | None = None,
    id_column: str | None = None,
    status_column: str | None = None,
    comment_column: str | None = None,
) -> list[Segment]:
    text = read_input_text(path)
    lines = [line for line in text.splitlines() if line.strip()]
    if not lines:
        raise ValueError(f"输入文件为空: {path}")

    delimiter = sniff_delimiter(lines[0])
    reader = csv.reader(lines, delimiter=delimiter)
    rows = [[clean_text(cell) for cell in row] for row in reader if any(cell.strip() for cell in row)]
    if len(rows) < 2:
        raise ValueError("未识别到表头和数据行，请确认文件是 Table RTF 导出的表格文本或 TSV/CSV。")

    headers = adjust_headers(rows[0], rows[1:])
    normalized = [normalize_header(header) for header in headers]

    source_column = source_column or auto_pick_column(headers, {"english", "source", "src"})
    if not source_column:
        raise ValueError("无法自动识别源文列，请使用 --source-column 指定。")

    if target_column is None:
        target_column = auto_pick_target_column(headers, source_column)
    if not target_column:
        raise ValueError("无法自动识别译文列，请使用 --target-column 指定。")

    id_column = id_column or auto_pick_column(headers, {"segmentuid", "guid", "uuid"})
    status_column = status_column or auto_pick_column(headers, {"status"})
    comment_column = comment_column or auto_pick_column(headers, {"comment", "comments", "note", "notes"})

    source_idx = headers.index(source_column)
    target_idx = headers.index(target_column)
    id_idx = headers.index(id_column) if id_column in headers else None
    status_idx = headers.index(status_column) if status_column in headers else None
    comment_idx = headers.index(comment_column) if comment_column in headers else None

    segments: list[Segment] = []
    for line_no, row in enumerate(rows[1:], start=2):
        row = row + [""] * max(0, len(headers) - len(row))
        row_values = {headers[idx]: row[idx] if idx < len(row) else "" for idx in range(len(headers))}

        row_no = pick_row_number(headers, row, line_no)
        segment_uid = ""
        if id_idx is not None and id_idx < len(row):
            segment_uid = row[id_idx].strip()
        if not segment_uid:
            segment_uid = pick_uuid_from_row(row) or f"{path.stem}-{line_no - 1}"

        source = row_values.get(source_column, "")
        target = row_values.get(target_column, "")
        status = row[status_idx] if status_idx is not None and status_idx < len(row) else ""
        comment = row[comment_idx] if comment_idx is not None and comment_idx < len(row) else ""

        segment = Segment(
            row_no=row_no,
            segment_uid=segment_uid,
            source=source,
            target=target,
            source_column=source_column,
            target_column=target_column,
            status=status,
            comment=comment,
        )
        enrich_segment(segment)
        segments.append(segment)

    return segments


def auto_pick_column(headers: list[str], accepted_normalized_names: set[str]) -> str | None:
    for header in headers:
        if normalize_header(header) in accepted_normalized_names:
            return header
    return None


def auto_pick_target_column(headers: list[str], source_column: str) -> str | None:
    for header in headers:
        normalized = normalize_header(header)
        if header == source_column:
            continue
        if normalized in KNOWN_META_HEADERS:
            continue
        return header
    return None


def pick_row_number(headers: list[str], row: list[str], fallback: int) -> str:
    for idx, header in enumerate(headers):
        if normalize_header(header) == "id" and idx < len(row) and row[idx].strip().isdigit():
            return row[idx].strip()
    return str(fallback - 1)


def pick_uuid_from_row(row: list[str]) -> str | None:
    for cell in row:
        if UUID_PATTERN.match(cell.strip()):
            return cell.strip()
    return None


def extract_protected_tokens(text: str) -> list[str]:
    matches: list[str] = []
    for pattern in PROTECTED_TOKEN_PATTERNS:
        matches.extend(match.group(0) for match in pattern.finditer(text))
    return matches


def extract_units(text: str) -> list[str]:
    return [match.group(1) for match in UNIT_PATTERN.finditer(text)]


def extract_numbers(text: str) -> list[str]:
    sanitized = text
    for pattern in PROTECTED_TOKEN_PATTERNS:
        sanitized = pattern.sub(" ", sanitized)
    return NUMBER_PATTERN.findall(sanitized)


def normalize_match_text(text: str) -> str:
    normalized = unicodedata.normalize("NFKC", text).lower()
    normalized = ARABIC_DIACRITIC_PATTERN.sub("", normalized).replace("\u0640", "")
    normalized = NON_WORD_PATTERN.sub(" ", normalized)
    return SPACE_PATTERN.sub(" ", normalized).strip()


def glossary_exact_match(target: str, expected_term: str) -> bool:
    return expected_term.lower() in target.lower()


def glossary_loose_match(target: str, expected_term: str) -> bool:
    normalized_target = normalize_match_text(target)
    normalized_term = normalize_match_text(expected_term)
    return bool(normalized_term) and normalized_term in normalized_target


def find_glossary_variant(target: str, expected_term: str) -> str | None:
    normalized_target = normalize_match_text(target)
    normalized_term = normalize_match_text(expected_term)
    if not normalized_target or not normalized_term:
        return None

    term_tokens = normalized_term.split()
    target_tokens = normalized_target.split()
    if not term_tokens or not target_tokens:
        return None

    expected_len = len(term_tokens)
    candidate_lengths = {max(1, expected_len - 1), expected_len, expected_len + 1}
    best_ratio = 0.0
    best_candidate = ""
    for length in candidate_lengths:
        if length > len(target_tokens):
            continue
        for start in range(0, len(target_tokens) - length + 1):
            candidate = " ".join(target_tokens[start : start + length])
            ratio = difflib.SequenceMatcher(None, normalized_term, candidate).ratio()
            if ratio > best_ratio:
                best_ratio = ratio
                best_candidate = candidate

    if best_ratio >= 0.78 and best_candidate and best_candidate != normalized_term:
        return best_candidate
    return None


def enrich_segment(segment: Segment) -> None:
    segment.protected_tokens_source = extract_protected_tokens(segment.source)
    segment.protected_tokens_target = extract_protected_tokens(segment.target)
    segment.units_source = extract_units(segment.source)
    segment.units_target = extract_units(segment.target)
    segment.numbers_source = extract_numbers(segment.source)
    segment.numbers_target = extract_numbers(segment.target)
    flags: list[str] = []
    if segment.protected_tokens_source:
        flags.append("protected_tokens")
    if segment.units_source:
        flags.append("units")
    if segment.numbers_source:
        flags.append("numbers")
    if "Li Auto" in segment.source or "Li Auto" in segment.target:
        flags.append("brand")
    if "'" in segment.target:
        flags.append("single_quote")
    segment.risk_flags = flags


def load_glossary(path: Path | None, target_lang: str | None = None) -> list[GlossaryEntry]:
    if path is None:
        return []
    suffix = path.suffix.lower()
    records: list[dict[str, str]] = []
    if suffix == ".xlsx":
        wb = load_workbook(path)
        ws = wb.active
        header = [clean_text(cell.value) for cell in next(ws.iter_rows(min_row=1, max_row=1))[0:]]
        normalized = [normalize_header(item) for item in header]
        for row in ws.iter_rows(min_row=2, values_only=True):
            values = [clean_text(value) for value in row]
            record = {normalized[idx]: values[idx] if idx < len(values) else "" for idx in range(len(normalized))}
            records.append(record)
    else:
        text = read_input_text(path)
        lines = [line for line in text.splitlines() if line.strip()]
        if not lines:
            return []
        delimiter = sniff_delimiter(lines[0])
        reader = csv.DictReader(lines, delimiter=delimiter)
        for row in reader:
            records.append({normalize_header(key): clean_text(value) for key, value in row.items() if key})

    normalized_target_lang = normalize_header(target_lang or "")
    entries: list[GlossaryEntry] = []
    for record in records:
        source_term = (
            record.get("sourceterm")
            or record.get("srcterm")
            or record.get("source")
            or record.get("en")
        )
        target_term = record.get("targetterm") or record.get("tgtterm") or record.get("target")
        lang = record.get("lang") or record.get("language") or ""
        if not target_term and normalized_target_lang and normalized_target_lang in record:
            target_term = record.get(normalized_target_lang)
            lang = lang or target_lang or ""
        if not target_term and not lang:
            candidate_columns = [
                key
                for key, value in record.items()
                if key not in {"sourceterm", "srcterm", "source", "en", "note", "notes", "comment", "language", "lang"}
                and value
            ]
            if len(candidate_columns) == 1:
                lang = candidate_columns[0]
                target_term = record.get(candidate_columns[0])
        note = record.get("note") or record.get("notes") or record.get("comment") or ""
        if not source_term or not target_term:
            continue
        if normalized_target_lang and lang and normalize_header(lang) != normalized_target_lang:
            continue
        entries.append(GlossaryEntry(source_term=source_term, target_term=target_term, lang=lang, note=note))
    return entries


def run_rule_checks(
    segments: Iterable[Segment],
    glossary: list[GlossaryEntry],
    glossary_match_mode: str = "strict",
) -> list[Issue]:
    issues: list[Issue] = []
    for segment in segments:
        issues.extend(check_segment(segment, glossary, glossary_match_mode=glossary_match_mode))
    return issues


def check_segment(segment: Segment, glossary: list[GlossaryEntry], glossary_match_mode: str = "strict") -> list[Issue]:
    issues: list[Issue] = []

    if UNESCAPED_SINGLE_QUOTE_PATTERN.search(segment.target):
        issues.append(
            issue_from_segment(
                segment,
                issue_type="EscapeQuote",
                severity="Critical",
                evidence="Target contains an unescaped single quote (').",
                suggested_fix="Escape all unescaped single quotes as \\' (backslash + single quote).",
            )
        )

    if "Li Auto" in segment.source and "Li Auto" not in segment.target:
        issues.append(
            issue_from_segment(
                segment,
                issue_type="Brand",
                severity="Critical",
                evidence="Source contains 'Li Auto' but target does not preserve it exactly.",
                suggested_fix="Keep 'Li Auto' exactly as-is in the target. Do not translate, delete, or replace it.",
            )
        )

    protected_source = Counter(segment.protected_tokens_source)
    protected_target = Counter(segment.protected_tokens_target)
    if protected_source != protected_target:
        missing = list((protected_source - protected_target).elements())
        extra = list((protected_target - protected_source).elements())
        issues.append(
            issue_from_segment(
                segment,
                issue_type="ProtectedToken",
                severity="Critical",
                evidence=f"Protected tokens mismatch; missing={missing or 'none'}; extra={extra or 'none'}.",
                suggested_fix=(
                    "Preserve all escape sequences, tags, and variables exactly as in the source (e.g., \\n, <b></b>, {count}). "
                    "Do not modify, translate, remove, or add protected tokens."
                ),
            )
        )

    unit_source = Counter(segment.units_source)
    unit_target = Counter(segment.units_target)
    if unit_source != unit_target:
        missing = list((unit_source - unit_target).elements())
        extra = list((unit_target - unit_source).elements())
        issues.append(
            issue_from_segment(
                segment,
                issue_type="Unit",
                severity="Critical",
                evidence=f"Unit tokens mismatch; missing={missing or 'none'}; extra={extra or 'none'}.",
                suggested_fix="Keep all units as the required SI/standard tokens and match the source exactly (e.g., s, min, km/h, kWh, °C).",
            )
        )

    number_source = Counter(segment.numbers_source)
    number_target = Counter(segment.numbers_target)
    if number_source != number_target:
        missing = list((number_source - number_target).elements())
        extra = list((number_target - number_source).elements())
        issues.append(
            issue_from_segment(
                segment,
                issue_type="Number",
                severity="Major",
                evidence=f"Numbers mismatch; missing={missing or 'none'}; extra={extra or 'none'}.",
                suggested_fix="Verify that all numbers match the source exactly (including decimals and separators when applicable).",
            )
        )

    source_lower = segment.source.lower()
    for entry in glossary:
        if entry.source_term.lower() not in source_lower:
            continue
        if glossary_exact_match(segment.target, entry.target_term):
            continue
        if glossary_match_mode == "loose":
            if glossary_loose_match(segment.target, entry.target_term):
                continue
            variant = find_glossary_variant(segment.target, entry.target_term)
            if variant:
                issues.append(
                    issue_from_segment(
                        segment,
                        issue_type="TerminologyVariant",
                        severity="Minor",
                        evidence=(
                            f"Source contains term `{entry.source_term}`; target does not exactly match `{entry.target_term}`, "
                            f"but a possible variant `{variant}` was found."
                        ),
                        suggested_fix=f"Confirm whether the target should be standardized to the glossary form `{entry.target_term}`.",
                    )
                )
                continue
        issues.append(
            issue_from_segment(
                segment,
                issue_type="Terminology",
                severity="Major",
                evidence=f"Source contains term `{entry.source_term}` but target does not contain required `{entry.target_term}`.",
                suggested_fix=f"Use the glossary-approved term `{entry.target_term}` in the target.",
            )
        )

    return deduplicate_issues(issues)


def issue_from_segment(
    segment: Segment,
    issue_type: str,
    severity: str,
    evidence: str,
    suggested_fix: str,
    origin: str = "rule",
) -> Issue:
    return Issue(
        row_no=segment.row_no,
        segment_uid=segment.segment_uid,
        source=segment.source,
        target=segment.target,
        issue_type=issue_type,
        severity=severity,
        evidence=evidence,
        suggested_fix=suggested_fix,
        source_column=segment.source_column,
        target_column=segment.target_column,
        origin=origin,
    )


def deduplicate_issues(issues: list[Issue]) -> list[Issue]:
    seen: set[tuple[str, str, str, str]] = set()
    unique: list[Issue] = []
    for issue in issues:
        key = (issue.segment_uid, issue.issue_type, issue.evidence, issue.origin)
        if key not in seen:
            unique.append(issue)
            seen.add(key)
    return unique


def build_prompt_batches(
    segments: list[Segment],
    glossary: list[GlossaryEntry],
    output_dir: Path,
    batch_size: int = 25,
) -> list[Path]:
    prompts_dir = output_dir / "prompts"
    prompts_dir.mkdir(parents=True, exist_ok=True)
    prompt_files: list[Path] = []

    for batch_index in range(0, len(segments), batch_size):
        batch = segments[batch_index : batch_index + batch_size]
        batch_terms = relevant_glossary_for_batch(batch, glossary)
        payload = [
            {
                "segment_uid": segment.segment_uid,
                "row_no": segment.row_no,
                "source": segment.source,
                "target": segment.target,
                "risk_flags": segment.risk_flags,
            }
            for segment in batch
        ]
        prompt = render_prompt(payload, batch_terms)
        file_path = prompts_dir / f"batch_{batch_index // batch_size + 1:03d}.txt"
        file_path.write_text(prompt, encoding="utf-8")
        prompt_files.append(file_path)
    return prompt_files


def relevant_glossary_for_batch(batch: list[Segment], glossary: list[GlossaryEntry]) -> list[dict[str, str]]:
    if not glossary:
        return []
    source_text = "\n".join(segment.source.lower() for segment in batch)
    relevant: list[dict[str, str]] = []
    for entry in glossary:
        if entry.source_term.lower() in source_text:
            relevant.append(
                {
                    "source_term": entry.source_term,
                    "target_term": entry.target_term,
                    "note": entry.note,
                }
            )
    return relevant


def render_prompt(segments_payload: list[dict[str, object]], glossary_payload: list[dict[str, str]]) -> str:
    return (
        "You are a localization QA reviewer for automotive UI/help content. Review each bilingual segment and check:\n"
        "- translation accuracy (meaning preserved, no omissions/additions)\n"
        "- terminology usage\n"
        "- tone/register\n"
        "- any violation of the mandatory rules below\n\n"
        "Mandatory rules:\n"
        "1. Unescaped single quotes in target are NOT allowed; only \\' is valid.\n"
        "2. All unit tokens must remain standardized (no localization): s, min, h, m, km, W, V, A, km/h, kWh, g, kg, °C, °F, etc.\n"
        "3. 'Li Auto' must be preserved exactly as-is (no translation/deletion/replacement).\n"
        "4. All escape sequences, tags, and variables must be preserved exactly (e.g., \\n, \\r, <b></b>, {count}).\n"
        "5. Do NOT modify any protected tokens.\n\n"
        "If there is no issue, set verdict to pass. If there is a clear issue, set verdict to fail. If uncertain, set verdict to needs_review.\n"
        "Return STRICT JSONL. One JSON object per line. Required fields:\n"
        '{"segment_uid":"", "verdict":"pass|fail|needs_review", "severity":"critical|major|minor", "categories":["accuracy"], "evidence":"", "suggested_fix":""}\n\n'
        f"Glossary (only terms relevant to this batch):\n{json.dumps(glossary_payload, ensure_ascii=False, indent=2)}\n\n"
        f"Segments to review:\n{json.dumps(segments_payload, ensure_ascii=False, indent=2)}\n"
    )


def save_jsonl(path: Path, rows: Iterable[dict[str, object]]) -> None:
    with path.open("w", encoding="utf-8") as handle:
        for row in rows:
            handle.write(json.dumps(row, ensure_ascii=False) + "\n")


def load_jsonl(path: Path) -> list[dict[str, object]]:
    rows: list[dict[str, object]] = []
    with path.open("r", encoding="utf-8") as handle:
        for line in handle:
            line = line.strip()
            if not line:
                continue
            rows.append(json.loads(line))
    return rows


def write_segments_workbook(path: Path, segments: list[Segment], issues: list[Issue] | None = None) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "segments"
    issues_by_uid: dict[str, list[Issue]] = defaultdict(list)
    if issues:
        for issue in issues:
            issues_by_uid[issue.segment_uid].append(issue)
    header = [
        "row_no",
        "segment_uid",
        "qa_result",
        "issue_types",
        "needs_term_review",
        "max_severity",
        "source",
        "target",
        "source_column",
        "target_column",
        "status",
        "comment",
        "risk_flags",
        "protected_tokens_source",
        "protected_tokens_target",
        "units_source",
        "units_target",
        "numbers_source",
        "numbers_target",
    ]
    ws.append(header)
    for segment in segments:
        segment_issues = issues_by_uid.get(segment.segment_uid, [])
        qa_result, issue_types, needs_term_review, max_severity = render_qa_result(segment_issues)
        ws.append(
            [
                segment.row_no,
                segment.segment_uid,
                qa_result,
                issue_types,
                needs_term_review,
                max_severity,
                segment.source,
                segment.target,
                segment.source_column,
                segment.target_column,
                segment.status,
                segment.comment,
                ", ".join(segment.risk_flags),
                json.dumps(segment.protected_tokens_source, ensure_ascii=False),
                json.dumps(segment.protected_tokens_target, ensure_ascii=False),
                json.dumps(segment.units_source, ensure_ascii=False),
                json.dumps(segment.units_target, ensure_ascii=False),
                json.dumps(segment.numbers_source, ensure_ascii=False),
                json.dumps(segment.numbers_target, ensure_ascii=False),
            ]
        )
    style_worksheet(ws)
    wb.save(path)


def render_qa_result(segment_issues: list[Issue]) -> tuple[str, str, str, str]:
    if not segment_issues:
        return ("Correct", "", "", "")

    type_order: list[str] = []
    for issue in segment_issues:
        if issue.issue_type not in type_order:
            type_order.append(issue.issue_type)

    severity_rank = {"Critical": 3, "Major": 2, "Minor": 1}
    max_severity = ""
    max_rank = 0
    for issue in segment_issues:
        rank = severity_rank.get(issue.severity, 0)
        if rank > max_rank:
            max_rank = rank
            max_severity = issue.severity

    needs_term_review = "Y" if any(issue.issue_type == "TerminologyVariant" for issue in segment_issues) else ""
    issue_types = ", ".join(type_order)
    details = " | ".join(
        f"{issue.issue_type}: {issue.evidence} Recommendation: {issue.suggested_fix}" for issue in segment_issues
    )
    qa_result = f"Error | {issue_types} | {details}"
    return (qa_result, issue_types, needs_term_review, max_severity)


def write_issues_workbook(path: Path, issues: list[Issue]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "issues"
    header = [
        "row_no",
        "segment_uid",
        "issue_type",
        "needs_term_review",
        "severity",
        "origin",
        "source_column",
        "target_column",
        "source",
        "target",
        "evidence",
        "suggested_fix",
        "status",
        "translator_reply",
    ]
    ws.append(header)
    for issue in issues:
        needs_term_review = "Y" if issue.issue_type == "TerminologyVariant" else ""
        ws.append(
            [
                issue.row_no,
                issue.segment_uid,
                issue.issue_type,
                needs_term_review,
                issue.severity,
                issue.origin,
                issue.source_column,
                issue.target_column,
                issue.source,
                issue.target,
                issue.evidence,
                issue.suggested_fix,
                issue.status,
                issue.translator_reply,
            ]
        )
    style_worksheet(ws)
    wb.save(path)


def write_summary_workbook(path: Path, issues: list[Issue]) -> None:
    wb = Workbook()
    summary = wb.active
    summary.title = "summary"
    summary.append(["issue_type", "severity", "count"])
    grouped: dict[tuple[str, str], int] = defaultdict(int)
    for issue in issues:
        grouped[(issue.issue_type, issue.severity)] += 1
    for (issue_type, severity), count in sorted(grouped.items()):
        summary.append([issue_type, severity, count])
    style_worksheet(summary)
    wb.save(path)


def style_worksheet(ws) -> None:
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for column_cells in ws.columns:
        length = max(len(str(cell.value or "")) for cell in column_cells)
        ws.column_dimensions[column_cells[0].column_letter].width = min(max(length + 2, 12), 60)
        for cell in column_cells[1:]:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def serialize_segments(segments: list[Segment]) -> list[dict[str, object]]:
    return [asdict(segment) for segment in segments]


def deserialize_segments(rows: list[dict[str, object]]) -> list[Segment]:
    return [Segment(**row) for row in rows]


def serialize_issues(issues: list[Issue]) -> list[dict[str, object]]:
    return [asdict(issue) for issue in issues]


def deserialize_issues(rows: list[dict[str, object]]) -> list[Issue]:
    return [Issue(**row) for row in rows]


def collect_llm_issues(segments: list[Segment], llm_results_dir: Path) -> list[Issue]:
    segment_map = {segment.segment_uid: segment for segment in segments}
    issues: list[Issue] = []
    if not llm_results_dir.exists():
        return issues
    for path in sorted(llm_results_dir.glob("*.jsonl")):
        for row in load_jsonl(path):
            segment_uid = str(row.get("segment_uid", "")).strip()
            if not segment_uid or segment_uid not in segment_map:
                continue
            verdict = str(row.get("verdict", "")).lower()
            if verdict == "pass":
                continue
            segment = segment_map[segment_uid]
            categories = row.get("categories") or ["accuracy"]
            if not isinstance(categories, list) or not categories:
                categories = ["accuracy"]
            severity = str(row.get("severity", "major")).capitalize()
            evidence = str(row.get("evidence", "")).strip()
            suggested_fix = str(row.get("suggested_fix", "")).strip()
            for category in categories:
                issues.append(
                    issue_from_segment(
                        segment,
                        issue_type=normalize_issue_type(str(category)),
                        severity=severity if severity in {"Critical", "Major", "Minor"} else "Major",
                        evidence=evidence or "LLM flagged this segment as problematic; human review required.",
                        suggested_fix=suggested_fix or "Review the target against the source and the glossary, then revise if needed.",
                        origin="llm",
                    )
                )
    return deduplicate_issues(issues)


def normalize_issue_type(value: str) -> str:
    compact = normalize_header(value)
    mapping = {
        "accuracy": "Accuracy",
        "term": "Terminology",
        "terminology": "Terminology",
        "terminologyvariant": "TerminologyVariant",
        "unit": "Unit",
        "brand": "Brand",
        "escapequote": "EscapeQuote",
        "protectedtoken": "ProtectedToken",
        "tag": "ProtectedToken",
        "variable": "ProtectedToken",
        "format": "Format",
        "number": "Number",
    }
    return mapping.get(compact, value.title() if value else "Accuracy")


def merge_issues(rule_issues: list[Issue], llm_issues: list[Issue]) -> list[Issue]:
    return deduplicate_issues(rule_issues + llm_issues)


def prepare_project(
    input_path: Path,
    output_dir: Path,
    source_column: str | None,
    target_column: str | None,
    glossary_path: Path | None,
    target_lang: str | None,
    batch_size: int,
    glossary_match_mode: str = "strict",
) -> dict[str, object]:
    output_dir.mkdir(parents=True, exist_ok=True)
    (output_dir / "llm_results").mkdir(parents=True, exist_ok=True)
    segments = parse_table_file(
        input_path,
        source_column=source_column,
        target_column=target_column,
    )
    glossary = load_glossary(glossary_path, target_lang=target_lang)
    rule_issues = run_rule_checks(segments, glossary, glossary_match_mode=glossary_match_mode)

    save_jsonl(output_dir / "segments.jsonl", serialize_segments(segments))
    save_jsonl(output_dir / "rule_issues.jsonl", serialize_issues(rule_issues))
    write_segments_workbook(output_dir / "segments.xlsx", segments, issues=rule_issues)
    write_issues_workbook(output_dir / "rules_issues.xlsx", rule_issues)
    prompt_files = build_prompt_batches(segments, glossary, output_dir, batch_size=batch_size)

    return {
        "segment_count": len(segments),
        "rule_issue_count": len(rule_issues),
        "prompt_count": len(prompt_files),
        "output_dir": str(output_dir),
        "target_column": segments[0].target_column if segments else target_column or "",
        "glossary_match_mode": glossary_match_mode,
    }


def finalize_project(prepared_dir: Path, output_dir: Path | None = None, llm_results_dir: Path | None = None) -> dict[str, object]:
    output_dir = output_dir or prepared_dir
    output_dir.mkdir(parents=True, exist_ok=True)
    llm_results_dir = llm_results_dir or prepared_dir / "llm_results"

    segments = deserialize_segments(load_jsonl(prepared_dir / "segments.jsonl"))
    rule_issues = deserialize_issues(load_jsonl(prepared_dir / "rule_issues.jsonl"))
    llm_issues = collect_llm_issues(segments, llm_results_dir)
    merged = merge_issues(rule_issues, llm_issues)

    write_segments_workbook(output_dir / "segments.xlsx", segments, issues=merged)
    write_issues_workbook(output_dir / "issues.xlsx", merged)
    write_summary_workbook(output_dir / "summary.xlsx", merged)

    return {
        "segment_count": len(segments),
        "rule_issue_count": len(rule_issues),
        "llm_issue_count": len(llm_issues),
        "merged_issue_count": len(merged),
        "output_dir": str(output_dir),
    }
