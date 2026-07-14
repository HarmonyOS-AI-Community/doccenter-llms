from __future__ import annotations

import argparse
import concurrent.futures
import datetime as dt
import hashlib
import json
import re
import shutil
import sys
import time
import urllib.error
import urllib.request
from collections import Counter, OrderedDict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


DEFAULT_ROOT_URL = "https://developer.huawei.com/config/llms.txt?72"
DEFAULT_OUTPUT_DIR = Path("outputs/current")
USER_AGENT = "doccenter-llms/0.1"

LINK_RE = re.compile(r"^- \[(.*)\]\((https?://[^)]+)\):\s*(.*)$")
LEVEL1_RE = re.compile(r"^###\s+(.+?)\s*$")
DOCS_HEADING_RE = re.compile(r"^#\s+Docs\s*$")
UPDATE_TIME_RE = re.compile(r"^update_time:\s*(.+?)\s*$")
UNSAFE_PATH_RE = re.compile(r'[\\/:*?"<>|]+')
SPACE_RE = re.compile(r"\s+")


@dataclass(frozen=True)
class Level2Entry:
    level1: str
    level1_order: int
    level2: str
    level2_order: int
    alias: str
    url: str
    description: str


@dataclass
class DocumentRecord:
    index: int
    level1: str
    level2: str
    alias: str
    level2_url: str
    title_path: str
    md_url: str
    summary: str
    title_parts: list[str]
    document_order_in_level2: int
    source_level1_order: int
    source_level2_order: int
    md_filename: str = ""
    local_relative_path: str = ""
    leaf_title: str = ""
    title_depth: int = 0
    download_status: str = "pending"
    failure_reason: str = ""
    fetched_at: str = ""


@dataclass
class Failure:
    stage: str
    url: str
    message: str
    alias: str = ""
    title_path: str = ""


@dataclass
class BuildResult:
    records: list[DocumentRecord]
    failures: list[Failure] = field(default_factory=list)
    root_update_time: str = ""
    root_level2_count: int = 0
    level1_count: int = 0
    max_title_depth: int = 0
    duplicate_output_path_count: int = 0


def log(message: str) -> None:
    timestamp = dt.datetime.now().strftime("%H:%M:%S")
    print(f"[{timestamp}] {message}", flush=True)


def log_progress(prefix: str, done: int, total: int, every: int = 50, force: bool = False) -> None:
    if total == 0:
        return
    if force or done == total or done == 1 or done % every == 0:
        percent = done / total * 100
        log(f"{prefix}: {done}/{total} ({percent:.1f}%)")


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    try:
        result = run_build(args)
    except KeyboardInterrupt:
        print("Interrupted", file=sys.stderr)
        return 130
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    success_count = sum(1 for record in result.records if record.download_status == "success")
    failed_count = sum(1 for record in result.records if record.download_status == "failed")
    skipped_count = sum(1 for record in result.records if record.download_status == "skipped")
    log("完成")
    log(f"总结：文档 {len(result.records)} 篇；下载成功 {success_count}；下载失败 {failed_count}；跳过 {skipped_count}；失败记录 {len(result.failures)}；最大目录深度 {result.max_title_depth}。")
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="doccenter-llms",
        description="Build a local Markdown snapshot and Excel manifest from Huawei Doc Center llms indexes.",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    build = subparsers.add_parser("build", help="Build the current snapshot.")
    build.add_argument("--root-url", default=DEFAULT_ROOT_URL)
    build.add_argument("--root-file")
    build.add_argument("--output-dir", default=str(DEFAULT_OUTPUT_DIR))
    build.add_argument("--download-md", action=argparse.BooleanOptionalAction, default=True)
    build.add_argument("--xlsx", action=argparse.BooleanOptionalAction, default=True)
    build.add_argument("--jsonl", action=argparse.BooleanOptionalAction, default=True)
    build.add_argument("--concurrency", type=int, default=8)
    build.add_argument("--retry", type=int, default=3)
    build.add_argument("--timeout", type=float, default=30.0)
    build.add_argument(
        "--limit-per-level2",
        type=int,
        default=None,
        help="Limit parsed Markdown documents per second-level llms. Useful for validation runs.",
    )
    build.add_argument(
        "--omit-level2-directory",
        action="store_true",
        default=False,
        help="Omit the second-level directory name from Markdown paths, tree.json, and Excel directory columns. Disabled by default.",
    )
    return parser


def run_build(args: argparse.Namespace) -> BuildResult:
    output_dir = Path(args.output_dir).expanduser().resolve()
    log(f"准备输出目录：{output_dir}")
    prepare_output_dir(output_dir)

    log("开始获取主索引 llms.txt")
    root_text = read_text_source(args.root_file, args.root_url, args.timeout, args.retry)
    (output_dir / "llms").mkdir(parents=True, exist_ok=True)
    (output_dir / "llms" / "root_llms.txt").write_text(root_text, encoding="utf-8")

    level2_entries = parse_root_llms(root_text)
    if not level2_entries:
        raise RuntimeError("No second-level llms entries found in root llms.")

    root_update_time = extract_update_time(root_text)
    log(f"主索引解析完成：一级目录 {len({entry.level1 for entry in level2_entries})} 个，二级 llms {len(level2_entries)} 个")
    log("开始下载二级 llms 原始文本")
    raw_level2, fetch_failures = fetch_level2_texts(
        level2_entries,
        output_dir / "llms",
        timeout=args.timeout,
        retry=args.retry,
        concurrency=args.concurrency,
    )

    failures: list[Failure] = fetch_failures[:]
    records: list[DocumentRecord] = []
    log("开始解析二级 llms 中的 Markdown 链接")
    for entry in level2_entries:
        text = raw_level2.get(entry.alias)
        if text is None:
            continue
        docs, parse_failures = parse_level2_docs(entry, text, args.limit_per_level2)
        failures.extend(parse_failures)
        records.extend(docs)
        log(f"解析 {entry.alias}: {len(docs)} 篇")

    for idx, record in enumerate(records, start=1):
        record.index = idx
        record.title_depth = len(record.title_parts)
        record.leaf_title = record.title_parts[-1] if record.title_parts else record.title_path

    duplicate_output_path_count = 0
    if args.download_md:
        log(f"开始下载 Markdown 正文：{len(records)} 篇，并发 {args.concurrency}")
        duplicate_output_path_count = download_markdown_records(
            records,
            output_dir / "markdown",
            timeout=args.timeout,
            retry=args.retry,
            concurrency=args.concurrency,
            omit_level2_directory=args.omit_level2_directory,
        )
    else:
        log("跳过 Markdown 正文下载，仅生成清单路径")
        assign_paths_without_download(records, output_dir / "markdown", args.omit_level2_directory)

    failures.extend(
        Failure(
            stage="markdown_fetch",
            url=record.md_url,
            alias=record.alias,
            title_path=record.title_path,
            message=record.failure_reason,
        )
        for record in records
        if record.download_status == "failed"
    )

    max_depth = max((record.title_depth for record in records), default=0)
    if args.jsonl:
        log("写入 manifest.jsonl")
        write_jsonl(output_dir / "manifest.jsonl", records)
    log("写入 tree.json")
    write_tree_json(output_dir / "tree.json", records, args.omit_level2_directory)
    log("写入 failures.jsonl")
    write_failures(output_dir / "failures.jsonl", failures)
    log("写入 run_report.json")
    write_run_report(
        output_dir / "run_report.json",
        result=BuildResult(
            records=records,
            failures=failures,
            root_update_time=root_update_time,
            root_level2_count=len(level2_entries),
            level1_count=len({entry.level1 for entry in level2_entries}),
            max_title_depth=max_depth,
            duplicate_output_path_count=duplicate_output_path_count,
        ),
        args=args,
        output_dir=output_dir,
    )
    if args.xlsx:
        log("写入 manifest.xlsx")
        write_workbook(
            output_dir / "manifest.xlsx",
            records,
            level2_entries,
            failures,
            root_update_time,
            args.omit_level2_directory,
        )

    return BuildResult(
        records=records,
        failures=failures,
        root_update_time=root_update_time,
        root_level2_count=len(level2_entries),
        level1_count=len({entry.level1 for entry in level2_entries}),
        max_title_depth=max_depth,
        duplicate_output_path_count=duplicate_output_path_count,
    )


def prepare_output_dir(output_dir: Path) -> None:
    forbidden = {Path("/").resolve(), Path.home().resolve()}
    if output_dir in forbidden or len(output_dir.parts) < 4:
        raise RuntimeError(f"Refusing to clear unsafe output directory: {output_dir}")
    if output_dir.exists():
        shutil.rmtree(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)


def read_text_source(root_file: str | None, root_url: str, timeout: float, retry: int) -> str:
    if root_file:
        return Path(root_file).expanduser().read_text(encoding="utf-8")
    return fetch_text(root_url, timeout=timeout, retry=retry)


def fetch_text(url: str, timeout: float, retry: int) -> str:
    last_error: Exception | None = None
    for attempt in range(1, retry + 1):
        try:
            request = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
            with urllib.request.urlopen(request, timeout=timeout) as response:
                data = response.read()
            return data.decode("utf-8")
        except Exception as exc:
            last_error = exc
            if attempt < retry:
                time.sleep(min(2.0 * attempt, 5.0))
    raise RuntimeError(f"Failed to fetch {url}: {last_error}")


def parse_root_llms(text: str) -> list[Level2Entry]:
    entries: list[Level2Entry] = []
    current_level1 = ""
    level1_order = 0
    level2_order_by_level1: OrderedDict[str, int] = OrderedDict()

    for line in text.splitlines():
        level1_match = LEVEL1_RE.match(line)
        if level1_match:
            current_level1 = level1_match.group(1).strip()
            level1_order += 1
            level2_order_by_level1[current_level1] = 0
            continue

        link_match = LINK_RE.match(line)
        if not link_match or not current_level1:
            continue

        level2, url, description = link_match.groups()
        alias_match = re.search(r"/docs-(.+?)\.txt$", url)
        if not alias_match:
            continue
        level2_order_by_level1[current_level1] += 1
        entries.append(
            Level2Entry(
                level1=current_level1,
                level1_order=level1_order,
                level2=level2.strip(),
                level2_order=level2_order_by_level1[current_level1],
                alias=alias_match.group(1),
                url=url,
                description=description.strip(),
            )
        )
    return entries


def fetch_level2_texts(
    entries: list[Level2Entry],
    llms_dir: Path,
    timeout: float,
    retry: int,
    concurrency: int,
) -> tuple[dict[str, str], list[Failure]]:
    llms_dir.mkdir(parents=True, exist_ok=True)
    raw: dict[str, str] = {}
    failures: list[Failure] = []

    def fetch_one(entry: Level2Entry) -> tuple[Level2Entry, str | None, str | None]:
        try:
            text = fetch_text(entry.url, timeout=timeout, retry=retry)
            return entry, text, None
        except Exception as exc:
            return entry, None, str(exc)

    with concurrent.futures.ThreadPoolExecutor(max_workers=max(1, concurrency)) as executor:
        futures = [executor.submit(fetch_one, entry) for entry in entries]
        total = len(futures)
        done = 0
        for future in concurrent.futures.as_completed(futures):
            entry, text, error = future.result()
            done += 1
            if text is None:
                failures.append(Failure(stage="level2_fetch", url=entry.url, alias=entry.alias, message=error or "unknown"))
                log(f"二级 llms 下载失败：{entry.alias} - {error}")
                log_progress("二级 llms 下载进度", done, total, every=5)
                continue
            raw[entry.alias] = text
            (llms_dir / f"docs-{entry.alias}.txt").write_text(text, encoding="utf-8")
            log_progress("二级 llms 下载进度", done, total, every=5)
    return raw, failures


def parse_level2_docs(
    entry: Level2Entry,
    text: str,
    limit: int | None,
) -> tuple[list[DocumentRecord], list[Failure]]:
    records: list[DocumentRecord] = []
    failures: list[Failure] = []
    in_docs = False
    order = 0

    for line_number, line in enumerate(text.splitlines(), start=1):
        if DOCS_HEADING_RE.match(line):
            in_docs = True
            continue
        if not in_docs:
            continue
        if not line.strip():
            continue

        match = LINK_RE.match(line)
        if not match:
            if line.startswith("- "):
                failures.append(
                    Failure(
                        stage="level2_parse",
                        url=entry.url,
                        alias=entry.alias,
                        message=f"Unparseable docs list item at line {line_number}",
                    )
                )
            continue

        title_path, md_url, summary = match.groups()
        if not md_url.endswith(".md"):
            failures.append(
                Failure(
                    stage="level2_parse",
                    url=md_url,
                    alias=entry.alias,
                    title_path=title_path,
                    message="Document URL does not end with .md",
                )
            )
            continue

        order += 1
        title_parts = [part.strip() for part in title_path.split("-") if part.strip()]
        if not title_parts:
            title_parts = [title_path.strip()]
        records.append(
            DocumentRecord(
                index=0,
                level1=entry.level1,
                level2=entry.level2,
                alias=entry.alias,
                level2_url=entry.url,
                title_path=title_path.strip(),
                md_url=md_url.strip(),
                summary=summary.strip(),
                title_parts=title_parts,
                document_order_in_level2=order,
                source_level1_order=entry.level1_order,
                source_level2_order=entry.level2_order,
            )
        )
        if limit is not None and len(records) >= limit:
            break

    return records, failures


def download_markdown_records(
    records: list[DocumentRecord],
    markdown_root: Path,
    timeout: float,
    retry: int,
    concurrency: int,
    omit_level2_directory: bool,
) -> int:
    markdown_root.mkdir(parents=True, exist_ok=True)
    used_paths: set[Path] = set()
    duplicate_count = 0
    now = dt.datetime.now(dt.timezone.utc).astimezone().isoformat(timespec="seconds")

    def download_one(record: DocumentRecord) -> tuple[DocumentRecord, str | None, str | None]:
        try:
            text = fetch_text(record.md_url, timeout=timeout, retry=retry)
            return record, text, None
        except Exception as exc:
            return record, None, str(exc)

    with concurrent.futures.ThreadPoolExecutor(max_workers=max(1, concurrency)) as executor:
        futures = [executor.submit(download_one, record) for record in records]
        total = len(futures)
        done = 0
        for future in concurrent.futures.as_completed(futures):
            record, text, error = future.result()
            done += 1
            record.fetched_at = now
            if text is None:
                record.download_status = "failed"
                record.failure_reason = error or "unknown"
                record.md_filename = sanitize_path_part(record.leaf_title) + ".md"
                record.local_relative_path = str(build_relative_path(record, record.md_filename, omit_level2_directory))
                log(f"Markdown 下载失败：{record.alias} / {record.title_path} - {error}")
                log_progress("Markdown 下载进度", done, total, every=50)
                continue

            main_title = extract_markdown_main_title(text) or record.leaf_title
            filename = sanitize_path_part(main_title) + ".md"
            relative_path = build_relative_path(record, filename, omit_level2_directory)
            output_path = markdown_root / relative_path
            if output_path in used_paths or output_path.exists():
                duplicate_count += 1
                stem = output_path.stem
                suffix = short_hash(record.md_url)
                filename = f"{stem}-{suffix}.md"
                relative_path = build_relative_path(record, filename, omit_level2_directory)
                output_path = markdown_root / relative_path
                record.failure_reason = "output path conflict; short hash appended"
            used_paths.add(output_path)
            output_path.parent.mkdir(parents=True, exist_ok=True)
            output_path.write_text(text, encoding="utf-8")

            record.md_filename = filename
            record.local_relative_path = str(relative_path)
            record.download_status = "success"
            log_progress("Markdown 下载进度", done, total, every=50)

    return duplicate_count


def assign_paths_without_download(
    records: list[DocumentRecord],
    markdown_root: Path,
    omit_level2_directory: bool,
) -> None:
    markdown_root.mkdir(parents=True, exist_ok=True)
    now = dt.datetime.now(dt.timezone.utc).astimezone().isoformat(timespec="seconds")
    for record in records:
        filename = sanitize_path_part(record.leaf_title) + ".md"
        record.md_filename = filename
        record.local_relative_path = str(build_relative_path(record, filename, omit_level2_directory))
        record.download_status = "skipped"
        record.failure_reason = "Markdown body not downloaded; filename uses leaf title"
        record.fetched_at = now


def extract_markdown_main_title(text: str) -> str:
    for line in text.splitlines():
        if line.startswith("# ") and not line.startswith("## "):
            return line[2:].strip()
    return ""


def extract_update_time(text: str) -> str:
    for line in text.splitlines():
        match = UPDATE_TIME_RE.match(line)
        if match:
            return match.group(1)
    return ""


def build_relative_path(record: DocumentRecord, filename: str, omit_level2_directory: bool) -> Path:
    dirs = [
        sanitize_path_part(record.level1),
    ]
    if not omit_level2_directory:
        dirs.append(sanitize_path_part(record.level2))
    dirs.extend(sanitize_path_part(part) for part in record.title_parts[:-1])
    return Path(*dirs) / filename


def sanitize_path_part(value: str, max_length: int = 120) -> str:
    cleaned = UNSAFE_PATH_RE.sub("_", value.strip())
    cleaned = SPACE_RE.sub(" ", cleaned)
    cleaned = cleaned.strip(" .")
    if not cleaned:
        cleaned = "untitled"
    if len(cleaned) > max_length:
        suffix = short_hash(cleaned)
        cleaned = f"{cleaned[: max_length - 9]}-{suffix}"
    return cleaned


def short_hash(value: str) -> str:
    return hashlib.sha1(value.encode("utf-8")).hexdigest()[:8]


def record_to_json(record: DocumentRecord) -> dict[str, object]:
    return {
        "index": record.index,
        "level1": record.level1,
        "level2": record.level2,
        "alias": record.alias,
        "level2_url": record.level2_url,
        "title_path": record.title_path,
        "md_url": record.md_url,
        "md_filename": record.md_filename,
        "local_relative_path": record.local_relative_path,
        "leaf_title": record.leaf_title,
        "title_depth": record.title_depth,
        "summary": record.summary,
        "download_status": record.download_status,
        "failure_reason": record.failure_reason,
        "source_level1_order": record.source_level1_order,
        "source_level2_order": record.source_level2_order,
        "document_order_in_level2": record.document_order_in_level2,
        "title_parts": record.title_parts,
        "fetched_at": record.fetched_at,
    }


def write_jsonl(path: Path, records: Iterable[DocumentRecord]) -> None:
    with path.open("w", encoding="utf-8") as handle:
        for record in records:
            handle.write(json.dumps(record_to_json(record), ensure_ascii=False) + "\n")


def write_failures(path: Path, failures: Iterable[Failure]) -> None:
    with path.open("w", encoding="utf-8") as handle:
        for failure in failures:
            handle.write(json.dumps(failure.__dict__, ensure_ascii=False) + "\n")


def write_tree_json(path: Path, records: list[DocumentRecord], omit_level2_directory: bool) -> None:
    root = {"name": "HarmonyOS Developer Documentation", "type": "root", "children": []}

    def get_child(parent: dict[str, object], name: str, node_type: str, **extra: object) -> dict[str, object]:
        children = parent.setdefault("children", [])
        assert isinstance(children, list)
        for child in children:
            if child["name"] == name and child["type"] == node_type:
                return child
        child = {"name": name, "type": node_type, "children": []}
        child.update(extra)
        children.append(child)
        return child

    for record in records:
        level1_node = get_child(root, record.level1, "level1")
        if omit_level2_directory:
            parent = level1_node
        else:
            parent = get_child(level1_node, record.level2, "level2", alias=record.alias)
        for part in record.title_parts[:-1]:
            parent = get_child(parent, part, "directory")
        children = parent.setdefault("children", [])
        assert isinstance(children, list)
        children.append(
            {
                "name": record.leaf_title,
                "type": "document",
                "md_url": record.md_url,
                "local_relative_path": record.local_relative_path,
            }
        )

    path.write_text(json.dumps(root, ensure_ascii=False, indent=2), encoding="utf-8")


def write_run_report(path: Path, result: BuildResult, args: argparse.Namespace, output_dir: Path) -> None:
    status_counts = Counter(record.download_status for record in result.records)
    report = {
        "root_llms_url": args.root_url,
        "root_file": args.root_file,
        "root_update_time": result.root_update_time,
        "run_time": dt.datetime.now(dt.timezone.utc).astimezone().isoformat(timespec="seconds"),
        "output_dir": str(output_dir),
        "level1_count": result.level1_count,
        "level2_count": result.root_level2_count,
        "document_count": len(result.records),
        "download_success_count": status_counts.get("success", 0),
        "download_failure_count": status_counts.get("failed", 0),
        "download_skipped_count": status_counts.get("skipped", 0),
        "failure_count": len(result.failures),
        "max_title_depth": result.max_title_depth,
        "duplicate_output_path_count": result.duplicate_output_path_count,
        "limit_per_level2": args.limit_per_level2,
        "omit_level2_directory": args.omit_level2_directory,
    }
    path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")


def write_workbook(
    path: Path,
    records: list[DocumentRecord],
    level2_entries: list[Level2Entry],
    failures: list[Failure],
    root_update_time: str,
    omit_level2_directory: bool,
) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "文档清单"

    max_depth = max((record.title_depth for record in records), default=0)
    dynamic_headers = [format_level_name(i + 3) for i in range(max_depth)]
    headers = [
        "序号",
        "一级目录",
    ]
    if not omit_level2_directory:
        headers.append("二级目录")
    headers.extend(
        [
            "二级别名",
            "二级llms地址",
            "文档标题路径",
            "md地址",
            "md文件名",
            "本地相对路径",
            "文档叶子标题",
            "标题拆分深度",
            *dynamic_headers,
            "摘要",
            "下载状态",
            "失败原因",
        ]
    )
    sheet.append(headers)
    for record in records:
        parts = record.title_parts + [""] * (max_depth - len(record.title_parts))
        row = [
            record.index,
            record.level1,
        ]
        if not omit_level2_directory:
            row.append(record.level2)
        row.extend(
            [
                record.alias,
                record.level2_url,
                record.title_path,
                record.md_url,
                record.md_filename,
                record.local_relative_path,
                record.leaf_title,
                record.title_depth,
                *parts,
                record.summary,
                record.download_status,
                record.failure_reason,
            ]
        )
        sheet.append(row)
    style_table_sheet(sheet, len(headers))

    if omit_level2_directory:
        stats = workbook.create_sheet("目录统计")
        stats.append(["一级目录", "二级别名", "二级llms地址", "文档数量", "成功", "失败", "跳过"])
        grouped: OrderedDict[tuple[str, str, str], Counter[str]] = OrderedDict()
        for entry in level2_entries:
            grouped[(entry.level1, entry.alias, entry.url)] = Counter()
        for record in records:
            grouped[(record.level1, record.alias, record.level2_url)][record.download_status] += 1
        for (level1, alias, url), counts in grouped.items():
            stats.append([level1, alias, url, sum(counts.values()), counts.get("success", 0), counts.get("failed", 0), counts.get("skipped", 0)])
        style_table_sheet(stats, 7)
    else:
        stats = workbook.create_sheet("二级目录统计")
        stats.append(["一级目录", "二级目录", "二级别名", "二级llms地址", "文档数量", "成功", "失败", "跳过"])
        grouped2: OrderedDict[tuple[str, str, str, str], Counter[str]] = OrderedDict()
        for entry in level2_entries:
            grouped2[(entry.level1, entry.level2, entry.alias, entry.url)] = Counter()
        for record in records:
            grouped2[(record.level1, record.level2, record.alias, record.level2_url)][record.download_status] += 1
        for (level1, level2, alias, url), counts in grouped2.items():
            stats.append([level1, level2, alias, url, sum(counts.values()), counts.get("success", 0), counts.get("failed", 0), counts.get("skipped", 0)])
        style_table_sheet(stats, 8)

    info = workbook.create_sheet("运行信息")
    status_counts = Counter(record.download_status for record in records)
    info_rows = [
        ("主索引地址", DEFAULT_ROOT_URL),
        ("主索引更新时间", root_update_time),
        ("一级目录数量", len({entry.level1 for entry in level2_entries})),
        ("二级目录数量", len(level2_entries)),
        ("文档数量", len(records)),
        ("下载成功", status_counts.get("success", 0)),
        ("下载失败", status_counts.get("failed", 0)),
        ("跳过下载", status_counts.get("skipped", 0)),
        ("失败记录数量", len(failures)),
        ("最大标题拆分深度", max_depth),
    ]
    for row in info_rows:
        info.append(row)
    style_info_sheet(info)

    workbook.save(path)


def format_level_name(level_number: int) -> str:
    names = {
        1: "一级目录",
        2: "二级目录",
        3: "三级目录",
        4: "四级目录",
        5: "五级目录",
        6: "六级目录",
        7: "七级目录",
        8: "八级目录",
        9: "九级目录",
        10: "十级目录",
    }
    return names.get(level_number, f"{level_number}级目录")


def style_table_sheet(sheet, column_count: int) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    sheet.freeze_panes = "C2"
    sheet.auto_filter.ref = sheet.dimensions
    widths = {
        "A": 8,
        "B": 24,
        "C": 18,
        "D": 66,
        "E": 52,
        "F": 88,
        "G": 34,
        "H": 80,
        "I": 30,
        "J": 14,
    }
    for col_idx in range(1, column_count + 1):
        letter = get_column_letter(col_idx)
        sheet.column_dimensions[letter].width = widths.get(letter, 24)
    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=False)


def style_info_sheet(sheet) -> None:
    sheet.column_dimensions["A"].width = 24
    sheet.column_dimensions["B"].width = 80
    for cell in sheet["A"]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="D9EAF7")
    for row in sheet.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="top")


if __name__ == "__main__":
    raise SystemExit(main())
