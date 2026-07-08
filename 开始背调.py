"""
员工日常入口：把客户表格放进 input/待背调客户.xlsx，然后运行本文件。

默认只做安全步骤：
1. 读取客户表
2. 客户分层、评分、排序
3. 生成可复制给 Claude 的背调提示词
4. 生成基础回复草稿

如需让程序直接调用 AI 自动背调，请先在项目根目录 .env 中设置 ANTHROPIC_API_KEY 后运行：
  .venv/bin/python 开始背调.py --run-ai --top 5
"""
from pathlib import Path
import argparse
import subprocess
import sys


PROJECT_DIR = Path(__file__).resolve().parent
DEFAULT_INPUT = PROJECT_DIR / "input" / "待背调客户.xlsx"
LEGACY_INPUT = PROJECT_DIR / "意向客户表.xlsx"


def main():
    parser = argparse.ArgumentParser(
        description="一键客户背调入口",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument("--input", default=None, help="客户Excel路径；不填则读取 input/待背调客户.xlsx")
    parser.add_argument("--top", type=int, default=20, help="处理前N个客户")
    parser.add_argument("--run-ai", action="store_true", help="直接调用Claude生成背调报告，需要先在 .env 设置 ANTHROPIC_API_KEY")
    parser.add_argument("--sheets", default=None, help="只读取指定Sheet，多个用英文逗号分隔")
    args = parser.parse_args()

    input_path = Path(args.input).expanduser() if args.input else DEFAULT_INPUT
    if not input_path.exists() and not args.input and LEGACY_INPUT.exists():
        input_path = LEGACY_INPUT

    if not input_path.exists():
        print("没有找到客户表。")
        print(f"请把Excel文件改名为：{DEFAULT_INPUT.name}")
        print(f"并放到文件夹：{DEFAULT_INPUT.parent}")
        print("表头至少需要：姓名、电话、意向购买机器。")
        return 1

    cmd = [
        sys.executable,
        str(PROJECT_DIR / "ai_pipeline" / "main.py"),
        "--input",
        str(input_path),
        "--top",
        str(args.top),
    ]
    if args.sheets:
        cmd.extend(["--sheets", args.sheets])
    if args.run_ai:
        cmd.append("--run-ai")

    print(f"读取客户表：{input_path}", flush=True)
    return subprocess.call(cmd, cwd=PROJECT_DIR)


if __name__ == "__main__":
    raise SystemExit(main())
