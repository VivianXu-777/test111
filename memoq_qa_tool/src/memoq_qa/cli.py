from __future__ import annotations

import argparse
import json
from pathlib import Path

from memoq_qa import __version__
from memoq_qa.core import finalize_project, prepare_project


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="memoq-qa",
        description="memoQ Table RTF/TSV 半自动翻译质检工具",
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")

    subparsers = parser.add_subparsers(dest="command", required=True)

    prepare = subparsers.add_parser("prepare", help="解析输入、执行硬规则检查并生成 LLM prompts")
    prepare.add_argument("--input", required=True, type=Path, help="Table RTF/TSV/CSV 输入文件")
    prepare.add_argument("--output-dir", required=True, type=Path, help="输出目录")
    prepare.add_argument("--source-column", default=None, help="源文列名，例如 English")
    prepare.add_argument("--target-column", default=None, help="译文列名，例如 Arabic")
    prepare.add_argument("--glossary", default=None, type=Path, help="术语表，支持 CSV/TSV/XLSX")
    prepare.add_argument("--target-lang", default=None, help="术语表中的语言代码过滤值，例如 ar")
    prepare.add_argument("--batch-size", default=25, type=int, help="每个 prompt 的句段数")
    prepare.add_argument(
        "--glossary-match-mode",
        choices=("strict", "loose"),
        default="strict",
        help="术语匹配模式：strict=精确包含；loose=允许归一化匹配并标记疑似术语变体",
    )

    finalize = subparsers.add_parser("finalize", help="合并 LLM 结果并输出 issues.xlsx/summary.xlsx")
    finalize.add_argument("--prepared-dir", required=True, type=Path, help="prepare 阶段输出目录")
    finalize.add_argument("--llm-results-dir", default=None, type=Path, help="LLM JSONL 结果目录")
    finalize.add_argument("--output-dir", default=None, type=Path, help="最终输出目录，默认写回 prepared-dir")

    return parser


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()

    if args.command == "prepare":
        result = prepare_project(
            input_path=args.input,
            output_dir=args.output_dir,
            source_column=args.source_column,
            target_column=args.target_column,
            glossary_path=args.glossary,
            target_lang=args.target_lang,
            batch_size=args.batch_size,
            glossary_match_mode=args.glossary_match_mode,
        )
    else:
        result = finalize_project(
            prepared_dir=args.prepared_dir,
            output_dir=args.output_dir,
            llm_results_dir=args.llm_results_dir,
        )

    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
