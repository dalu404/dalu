"""Command-line PPT font packager."""
import argparse
import json
import os
import sys
from pathlib import Path

import pptx_font_core as core

ROOT = (Path(sys.executable).resolve().parent if getattr(sys, "frozen", False)
        else Path(__file__).resolve().parent)
LOG_PATH = ROOT / "packager.log"


def log(message):
    line = f"[font-packager] {message}"
    print(line, flush=True)
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as stream:
            stream.write(line + "\n")
    except OSError:
        pass


def main():
    parser = argparse.ArgumentParser(
        description="扫描 PPTX 中的字体，匹配本机字体并生成可安装 ZIP。",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument("pptx", help="要扫描的 .pptx 文件")
    parser.add_argument("--fonts-dir", "--fonts-dirs", dest="fonts_dirs", nargs="+",
                        help="额外字体目录，可重复提供多个目录")
    parser.add_argument("--out", help="输出目录，默认是 PPTX 同级的 <名称>_fonts")
    parser.add_argument("--no-network", "--no-gf", action="store_true",
                        help="只匹配本机字体，不访问字体站")
    parser.add_argument("--local-fonts-json", help="本机字体索引缓存 JSON")
    parser.add_argument("--json", action="store_true",
                        help="最后以 JSON 输出汇总结果")
    args = parser.parse_args()

    pptx = Path(args.pptx).expanduser().resolve()
    if pptx.suffix.casefold() != ".pptx":
        parser.error("只支持 .pptx 文件。旧版 .ppt 请先另存为 .pptx。")
    if not pptx.is_file():
        parser.error(f"文件不存在：{pptx}")
    out = Path(args.out).expanduser().resolve() if args.out else pptx.parent / f"{pptx.stem}_fonts"
    system_dirs = [
        Path(os.environ.get("SYSTEMROOT", "C:\\Windows")) / "Fonts",
        Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "Windows" / "Fonts",
    ]
    if args.fonts_dirs:
        system_dirs.extend(Path(item).expanduser() for item in args.fonts_dirs)
    try:
        log(f"读取字体库：{len(system_dirs)} 个目录")
        if args.local_fonts_json and Path(args.local_fonts_json).is_file():
            index = core.load_local_index(args.local_fonts_json)
            log(f"加载字体索引缓存：{args.local_fonts_json}")
        else:
            index = core.find_local_fonts(system_dirs, logger=log)
            if args.local_fonts_json:
                core.save_local_index(index, args.local_fonts_json)
        usage = core.extract_font_usage(pptx)
        log(f"发现 {len(usage)} 种字体")
        for number, (name, detail) in enumerate(usage.items(), 1):
            found = core.match_local_font(name, index)
            state = "本机有" if found else "缺失"
            log(f"  [{number}/{len(usage)}] {name} · {state} · {detail['count']} 次 · {detail['pages']}")
        if not args.no_network:
            download_dir = out / "sites_downloads"
            for number, (name, detail) in enumerate(usage.items(), 1):
                if core.match_local_font(name, index):
                    continue
                log(f"搜索字体站 {number}/{len(usage)}：{name}")
                result = core.search_font_download(name, logger=log)
                if result.get("direct"):
                    files = core.download_font_file(result["direct"], download_dir, logger=log)
                    if files:
                        downloaded = core.find_local_fonts([download_dir], logger=log)
                        for family, entries in downloaded.items():
                            index.setdefault(family, [])
                            for entry in entries:
                                if entry not in index[family]:
                                    index[family].append(entry)
                        if core.match_local_font(name, index):
                            log(f"  ✓ 已下载并验证 {name}")
                        else:
                            log(f"  ! 已下载文件，但族名未匹配 {name}")
                elif result.get("found"):
                    log(f"  ! {name}：{result.get('note', '')} {result.get('page', '')}")
        result = core.build_package(
            pptx, usage, index, out, logger=log,
            progress=lambda number, total, name: log(f"打包 {number}/{total}：{name}"),
        )
        report = result["report"]
        missing = len(report["not_found"])
        log(f"完成：匹配 {len(report['from_local'])} 种，缺失 {missing} 种")
        print(f"\nZIP: {result['zip']}")
        print(f"报告: {result['report_path']}")
        if args.json:
            print(json.dumps({
                "zip": result["zip"], "report": result["report_path"],
                "matched": len(report["from_local"]), "missing": missing,
            }, ensure_ascii=False))
        return 0
    except Exception as error:
        log(f"失败：{error}")
        print(f"错误：{error}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
