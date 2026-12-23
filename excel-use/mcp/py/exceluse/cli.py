# -*- coding: utf-8 -*-
"""命令行接口：每个动词对应未来 DSH 里的一个 tool。

  sheets    盘点工作簿（有哪些表、各多大、哪些隐藏）
  align     多表对齐诊断（列路径 / 同名歧义 / 缺口）
  convert   把 .xls/.xlsb 另存为 .xlsx
  window    看一段（带标尺的图 + 像素/坐标对照 + 分页）
  overview  整表缩略
  read      读值 / 读公式
  formulas  只列公式格
  write     按 ops 改表，输出新文件 + 改动记录
  recalc    真 Excel 全量重算
  check     回读断言 + 错误令牌扫描 + 列宽溢出预警
  sql       扫全表

全部输入输出走 JSON，方便被工具层直接包一层。
"""
from __future__ import annotations

import argparse
import json
import pathlib
import sys
import zipfile


def _emit(obj) -> None:
    sys.stdout.write(json.dumps(obj, ensure_ascii=False, indent=1) + "\n")


def _emit_error(exc: BaseException, args) -> None:
    """错误也走 JSON：模型需要"表里有哪些可选值"这种能直接改的信息，不是 traceback。"""
    name, message, hint = type(exc).__name__, str(exc), None
    if isinstance(exc, KeyError):
        message = f"工作表不存在：{getattr(args, 'sheet', '')}"
        sheets = []
        try:
            from openpyxl import load_workbook
            sheets = load_workbook(args.file, read_only=True).sheetnames
        except Exception:
            pass
        hint = f"文件里可选的工作表：{', '.join(sheets)}" if sheets else "检查 sheet 参数"
    elif isinstance(exc, FileNotFoundError):
        message = f"文件不存在：{getattr(args, 'file', '')}"
        hint = "确认路径；相对路径按 fileRoot 解析"
    elif isinstance(exc, zipfile.BadZipFile) or "not a zip file" in message.lower():
        f = getattr(args, "file", "")
        message = f"这不是 xlsx（读不出 OOXML 包）：{f}"
        hint = (f'如果是 .xls / .xlsb 老格式，先转一次：'
                f'python -m exceluse.cli convert --file "{f}"')
    elif name == "ComError":
        if "SAVEFAIL" in message:
            hint = "另存失败：确认目标目录可写、文件没被 Excel/WPS 占用"
        elif "OPENFAIL" in message:
            hint = "打不开源文件：可能有密码保护、已损坏，或正在被别的程序打开"
        elif "NOENGINE" in message:
            hint = "本机没有可用的表格引擎：需要装 Excel 或 WPS"
        else:
            hint = "Excel COM 后端不可用：需要 Windows + Excel，且 cscript 在 PATH 里"
    sys.stderr.write("\n".join(x for x in (message, hint) if x) + "\n")


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="exceluse")
    sub = ap.add_subparsers(dest="verb", required=True)

    p = sub.add_parser("window")
    p.add_argument("--file", required=True)
    p.add_argument("--sheet", required=True)
    p.add_argument("--region")
    p.add_argument("--page", type=int)
    p.add_argument("--page-col", type=int, help="横向第几页（宽表；默认 1）")
    p.add_argument("--max-px", type=int, default=1400, help="纵向每页像素预算")
    p.add_argument("--max-col-px", type=int, default=1500, help="横向每页像素预算，超出则横向分页")
    p.add_argument("--scale", type=float, default=1.0)
    p.add_argument("--overlay", choices=["formula"])
    p.add_argument("--engine", choices=["fast", "com"], default="fast",
                   help="fast=自绘（默认）；com=真 Excel CopyPicture（慢，用于对拍）")
    p.add_argument("--no-gridlines", action="store_true", help="不画浅灰网格线")
    p.add_argument("--out")

    p = sub.add_parser("overview")
    p.add_argument("--file", required=True)
    p.add_argument("--sheet", required=True)
    p.add_argument("--rows", type=int, default=60, help="画前多少行（默认 60，够看表头）")
    p.add_argument("--region", help="指定范围，绕过默认的 A1:前 N 行")
    p.add_argument("--target-px", type=int, default=1450)
    p.add_argument("--overlay", choices=["formula"])
    p.add_argument("--engine", choices=["fast", "com"], default="fast")
    p.add_argument("--out")

    p = sub.add_parser("read")
    p.add_argument("--file", required=True)
    p.add_argument("--sheet", required=True)
    p.add_argument("--region", required=True)
    p.add_argument("--as", dest="as_", default="value", choices=["value", "formula", "both"])
    p.add_argument("--max-rows", type=int, default=500,
                   help="最多返回多少行，默认 500；超了给 next_region 让你翻页")

    p = sub.add_parser("formulas")
    p.add_argument("--file", required=True)
    p.add_argument("--sheet", required=True)
    p.add_argument("--region", required=True)

    p = sub.add_parser("write")
    p.add_argument("--file", required=True)
    p.add_argument("--ops", help='JSON: {"ops":[{...}], "out":"x.xlsx"}')
    p.add_argument("--ops-file", help="从文件读上面那段 JSON。几百行的搬运载荷走不了命令行参数"
                                      "（Windows 约 32K 字符上限），用这个")
    p.add_argument("--out")

    p = sub.add_parser("recalc")
    p.add_argument("--file", required=True)

    p = sub.add_parser("check")
    p.add_argument("--file", required=True)
    p.add_argument("--expect", help='JSON: [{"sheet":"s","cell":"B3","equals":200}]')
    p.add_argument("--sheet")
    p.add_argument("--region")

    p = sub.add_parser("sql", help="把一段表格读进内存库，用 SELECT 扫全表")
    p.add_argument("--file", required=True)
    p.add_argument("--sheet", required=True)
    p.add_argument("--query", required=True, help="表名固定为 t，例如 SELECT 科目, SUM(金额) FROM t GROUP BY 1")
    p.add_argument("--header-row", type=int, help="表头所在行，默认取区域的起始行")
    p.add_argument("--region")
    p.add_argument("--limit", type=int, default=200)

    p = sub.add_parser("sheets", help="盘点工作簿：有哪些工作表、各多大、哪些隐藏")
    p.add_argument("--file", action="append", required=True,
                   help="可重复给多个文件，一次盘点整批")
    p.add_argument("--top", type=int, default=5, help="按行数列出前几张，默认 5")

    p = sub.add_parser("align", help="对齐诊断：多张表的列路径、同名歧义、缺口")
    p.add_argument("--file", action="append", required=True,
                   help="可重复；与 --sheet 一一对应")
    p.add_argument("--sheet", action="append", required=True)
    p.add_argument("--header-row", action="append", type=int,
                   help="表头的起始行（底稿常是第 4 行）；给一个则应用到全部，默认 1")
    p.add_argument("--header-rows", action="append", type=int,
                   help="表头占几行；给一个则应用到全部，默认 1")
    p.add_argument("--into", type=int,
                   help="以第 N 个容器为目标，算它的每一列在别处能不能对上")
    p.add_argument("--paths", action="store_true", help="附上每个容器的全量列路径")
    p.add_argument("--max-cols", type=int, default=200)

    p = sub.add_parser("convert", help="把 .xls/.xlsb 另存为 .xlsx（读取链路只认 xlsx）")
    p.add_argument("--file", action="append", required=True, help="可重复，一次转一批")
    p.add_argument("--out-dir", help="输出目录；省略则落在源文件旁边")
    p.add_argument("--force", action="store_true", help="已存在 .xlsx 也重新转")

    p = sub.add_parser("daemon", help="常驻后端：查看/关闭/清理")
    p.add_argument("--stop", action="store_true", help="关掉守护进程（连带关 Excel）")
    p.add_argument("--reap", action="store_true",
                   help="结束遗留的自动化表格进程（WPS 的 et.exe 不会随 Quit 退出）")

    args = ap.parse_args(argv)
    try:
        return _dispatch(args)
    except Exception as exc:            # 错误走 stderr + 非零退出：调用方原样展示这段文字
        _emit_error(exc, args)
        return 1


def _dispatch(args) -> int:
    if args.verb in ("window", "overview"):
        from . import viewport                      # 只有看图才需要 Pillow/渲染层
    if args.verb in ("read", "formulas", "write", "recalc", "check"):
        from . import kit                           # 读写才需要 openpyxl
    if args.verb == "sql":
        from . import sqlq                          # 扫全表：sheetfast + sqlite
    if args.verb == "sheets":
        from . import sheets                        # 盘点：只读 workbook.xml + 前 512KB/sheet
    if args.verb == "align":
        from . import align as align_mod            # 对齐诊断：只读表头，不碰正文
    if args.verb == "convert":
        from . import convert                       # 老格式转换：走本机表格引擎

    if args.verb == "convert":
        out_dir = pathlib.Path(args.out_dir).resolve() if args.out_dir else None
        done = []
        for f in args.file:
            dst = (out_dir / (pathlib.Path(f).stem + ".xlsx")) if out_dir else None
            done.append(convert.to_xlsx(f, dst, force=args.force))
        _emit(done[0] if len(done) == 1 else done)
    elif args.verb == "sheets":
        _emit(sheets.survey(args.file, top=args.top))
    elif args.verb == "align":
        if len(args.file) != len(args.sheet):
            raise ValueError("--file 与 --sheet 要成对给（各重复 N 次）")
        n = len(args.file)

        def spread(vals, default, flag):
            v = vals or [default]
            if len(v) == 1:
                return v * n
            if len(v) != n:
                raise ValueError(f"{flag} 要么只给一个，要么与 --file 数量一致")
            return v

        hrow = spread(args.header_row, 1, "--header-row")
        hrows = spread(args.header_rows, 1, "--header-rows")
        cs = [align_mod.read_container(f, s, a, b, args.max_cols)
              for f, s, a, b in zip(args.file, args.sheet, hrow, hrows)]
        _emit(align_mod.align(cs, into=args.into, with_paths=args.paths))
    elif args.verb == "window":
        _emit(viewport.look(args.file, args.sheet, args.region, page=args.page,
                            max_px=args.max_px, scale=args.scale,
                            overlay=args.overlay, outdir=args.out,
                            engine=args.engine, gridlines=not args.no_gridlines,
                            max_col_px=args.max_col_px, page_col=args.page_col))
    elif args.verb == "overview":
        _emit(viewport.overview(args.file, args.sheet, target_px=args.target_px,
                                overlay=args.overlay, outdir=args.out,
                                engine=args.engine, rows=args.rows,
                                region=args.region))
    elif args.verb == "read":
        out = kit.read_region(args.file, args.sheet, args.region, args.as_,
                              max_rows=args.max_rows)
        out.update({"sheet": args.sheet, "region": args.region})
        _emit(out)
    elif args.verb == "formulas":
        book = kit.Book(args.file)
        _emit({"sheet": args.sheet, "region": args.region,
               "cells": book.formula_map(args.sheet, args.region)})
    elif args.verb == "write":
        op_path = None
        if args.ops_file:
            op_path = pathlib.Path(args.ops_file)
            spec = json.loads(op_path.read_text(encoding="utf-8"))
        elif args.ops:
            spec = json.loads(args.ops)
        else:
            raise ValueError("write 需要 --ops 或 --ops-file")
        # --ops-file 里的 values_file 相对路径按载荷文件所在目录解析；
        # 子进程的 cwd 是插件目录，不这么处理就会找不到数据文件。
        if op_path is not None:
            for op in spec.get("ops") or []:
                vf = op.get("values_file")
                if vf and not pathlib.Path(vf).is_absolute():
                    op["values_file"] = str((op_path.parent / vf).resolve())
        book = kit.Book(args.file)
        for op in spec["ops"]:
            if "add_sheet" in op:
                book.add_sheet(op["sheet"])
            elif op.get("delete"):
                d = op["delete"]
                book.delete_rows(op["sheet"], int(d["at"]), int(d.get("count", 1)))
            elif op.get("insert"):
                ins = op["insert"]
                book.insert_rows(op["sheet"], int(ins["at"]), int(ins.get("count", 1)),
                                 template_row=ins.get("template_row"),
                                 extend_totals=bool(ins.get("extend_totals", True)))
            elif op.get("range"):
                vals = op["values"] if "values" in op else (
                    op["value"] if "value" in op else None)
                book.set_range(op["sheet"], op["range"],
                               values=vals,
                               formula=op.get("formula"),
                               number_format=op.get("number_format"),
                               style_from=op.get("style_from"),
                               source=op.get("source"),
                               values_file=op.get("values_file"),
                               encoding=op.get("encoding"),
                               fill=op.get("fill"), wrap=op.get("wrap"),
                               row_height=op.get("row_height"),
                               allow_array_break=bool(op.get("allow_array_break")),
                               bold=op.get("bold"),
                               horizontal=op.get("horizontal"),
                               vertical=op.get("vertical"),
                               font_color=op.get("font_color"),
                               border=op.get("border"))
            else:
                # 与 toolset 同一条规矩：没给 value 是"只改格式"，给了 null 才是清空。
                # 原来这里写 op.get("value")，调个格式顺手把数据抹了。
                book.set(op["sheet"], op["cell"],
                         op["value"] if "value" in op else kit._KEEP,
                         number_format=op.get("number_format"),
                         style_from=op.get("style_from"),
                         bold=op.get("bold"),
                         fill=op.get("fill"), wrap=op.get("wrap"),
                         source=op.get("source"),
                         horizontal=op.get("horizontal"),
                         vertical=op.get("vertical"),
                         font_color=op.get("font_color"),
                         border=op.get("border"),
                         row_height=op.get("row_height"))
        for w in spec.get("widths") or []:
            book.set_width(w["sheet"], w["col"], w["width"])
        if args.out:
            out = args.out
        elif spec.get("out"):
            out = spec["out"]
        else:                       # 默认落在源文件旁边，而不是子进程的 cwd 里
            out = str(pathlib.Path(args.file).with_name(pathlib.Path(args.file).stem + "_edited.xlsx"))
        _emit(book.save(out))
    elif args.verb == "recalc":
        _emit(kit.recalc(args.file))
    elif args.verb == "check":
        expect = json.loads(args.expect) if args.expect else None
        _emit(kit.check(args.file, expect, sheet=args.sheet, region=args.region))
    elif args.verb == "sql":
        _emit(sqlq.query(args.file, args.sheet, args.query, header_row=args.header_row,
                         region=args.region, limit=args.limit))
    elif args.verb == "daemon":
        from . import bridge, reap
        if args.stop:
            out = {"stopped": bridge.stop()}
            out["reaped"] = reap.reap_orphans()["killed"]
            _emit(out)
        elif args.reap:
            _emit(reap.reap_orphans())
        else:
            # 只体检，不拉起：查询状态不该有副作用（拉起后端就要多一个表格进程）。
            # daemon.json 是尸体时不展示它——否则 alive:false 旁边挂一个 pid 会让人
            # 以为后端还在。ensure() 下次调用会自己清掉这个文件。
            alive = bridge.ping()
            _emit({"alive": alive, "state": bridge.state() if alive else None,
                   "leftover_automation": len(reap.find_automation())})
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
