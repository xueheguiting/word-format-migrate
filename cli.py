"""命令行入口，对应原版工具的 analyze / blank / fill / extract。

用法：
    python cli.py analyze 模板.docx
    python cli.py blank 模板.docx [-o 输出.docx] [--skeleton] [--clear-hf]
    python cli.py fill 模板.docx 内容.md [-o 输出.docx] [--title "标题"]
    python cli.py extract 文档.docx [-o 输出目录] [--table-format xlsx|docx|csv] [--vision]
"""
from __future__ import annotations

import argparse
import json
import os
import sys

import core


def main():
    parser = argparse.ArgumentParser(description="Word 格式迁移工具（命令行版）")
    sub = parser.add_subparsers(dest="cmd", required=True)

    a = sub.add_parser("analyze", help="分析模板样式")
    a.add_argument("docx")

    b = sub.add_parser("blank", help="生成空白格式文档")
    b.add_argument("docx")
    b.add_argument("-o", "--out")
    b.add_argument("--skeleton", action="store_true", help="插入示例段落")
    b.add_argument("--clear-hf", action="store_true", help="清空页眉页脚")

    f = sub.add_parser("fill", help="Markdown 内容套模板")
    f.add_argument("docx")
    f.add_argument("md")
    f.add_argument("-o", "--out")
    f.add_argument("--title", default="")

    e = sub.add_parser("extract", help="提取图片/表格/公式")
    e.add_argument("docx")
    e.add_argument("-o", "--out")
    e.add_argument("--table-format", default="xlsx", choices=["xlsx", "docx", "csv"])
    e.add_argument("--vision", action="store_true", help="用本地视觉模型给无图注图片命名")

    args = parser.parse_args()

    if args.cmd == "analyze":
        report = core.analyze(args.docx)
        path = os.path.splitext(args.docx)[0] + "_格式报告.json"
        with open(path, "w", encoding="utf-8") as fh:
            json.dump(report, fh, ensure_ascii=False, indent=2)
        print(f"已生成格式报告：{path}")
        print(f"样式 {len(report['样式'])} 个，实际用到：{'、'.join(report['实际用到的样式'])}")
        return 0

    if args.cmd == "blank":
        out = core.blank(args.docx, out=args.out, skeleton=args.skeleton, clear_hf=args.clear_hf)
        print(f"已生成：{out}")
        return 0

    if args.cmd == "fill":
        with open(args.md, encoding="utf-8") as fh:
            text = fh.read()
        out, missing = core.fill(args.docx, text, title=args.title, out=args.out)
        print(f"已生成：{out}")
        if missing:
            print(f"模板缺少样式（已近似替代）：{'、'.join(missing)}")
        return 0

    if args.cmd == "extract":
        describe = None
        session = None
        if args.vision:
            try:
                import vision
            except ImportError:
                print("当前分支不含视觉模块（vision 分支才有），改为无模型提取", file=sys.stderr)
            else:
                session = vision.VisionSession()
                session.__enter__()
                describe = session.describe
        try:
            result = core.extract(args.docx, out_dir=args.out, table_format=args.table_format, vision=describe)
        finally:
            if session is not None:
                session.__exit__(None, None, None)
        for row in result["manifest"]:
            print("  " + " | ".join(row))
        print(f"打包：{result['zip']}")
        for warn in result["warnings"]:
            print("  提示：" + warn)
        return 0

    return 1


if __name__ == "__main__":
    sys.exit(main())