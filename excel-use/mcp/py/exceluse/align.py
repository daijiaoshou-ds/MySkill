# -*- coding: utf-8 -*-
"""align：容器对齐诊断。只回答"这几张表像不像、差在哪"，不做合并。

为什么不是"自动合并"：合并是读完之后的动作，不可能省掉读（循环依赖）；
而合并又是有损的——把两列压成一列，就再也分不回来了。工具能给的最多是
**证据**：哪几列路径完全一致、哪个名字对应多条路径、哪一列在别处根本不存在。
要不要合、怎么合，是调用方（有业务知识的那一方）的事。
"""
from __future__ import annotations

import pathlib
import re
import unicodedata
from collections import defaultdict
from difflib import SequenceMatcher

from .numfmt import display_text_ex
from .sheetfast import FastBook, col_letter

# 真实底稿里 '1-2年' 和 '1－2年' 是两个字符串；全角括号、多余空格同理。
# 归一化规则是有限的、可穷举的，所以这一层可以放心交给工具。
_WS = re.compile(r"\s+")


def norm(s: str | None) -> str:
    return _WS.sub("", unicodedata.normalize("NFKC", s or "")).lower()


def _text(cell, sh) -> str:
    if cell is None:
        return ""
    xf = sh.xf(cell.style)
    t, _ = display_text_ex(cell.raw, cell.kind, xf.numfmt)
    return (t or "").strip()


def _merged(cells: dict, merges, r: int, c: int):
    """合并块内的格子取左上角——表头就是靠这个才有"分组"的概念。"""
    for r1, c1, r2, c2 in merges:
        if r1 <= r <= r2 and c1 <= c <= c2:
            return cells.get((r1, c1))
    return cells.get((r, c))


def read_container(path: str | pathlib.Path, sheet: str, header_row: int = 1,
                   header_rows: int = 1, max_cols: int = 200,
                   samples: int = 2) -> dict:
    """抽出"列路径"，顺带取几个样本值。

    为什么不是列名：`1年以内` 在一张底稿里出现两次（期初块、期末块各一套），
    单看名字它们是同一列，实际是两个口径。列的身份是路径，不是名字——
    这是"同名不同义"能从数据里查出来的唯一办法。

    为什么还要样本值：路径只回答"这列叫什么"，回答不了"这列装的是什么"。
    丙公司的 A 列在表头叫"债权人编码"、甲公司的 A 列叫"债权人名称"，
    但更常遇到的是**表头没名字的空列**——只有值能说明它是编码、名称还是金额。
    带上两个样本，"看结构"和"看值"就不用跑两趟。

    表头位置必须由调用方给：底稿常见"第 1 行大标题、第 4-5 行才是表头"，
    替你猜行号就是猜结构。给错了这里只报告观察，不自动纠正。
    """
    h1 = max(1, int(header_row))
    h2 = h1 + max(1, int(header_rows)) - 1
    n_sample = max(0, int(samples))
    with FastBook(path) as book:
        sh = book.sheet(sheet)
        scan = sh.scan(h1, h2 + max(n_sample * 3, 5))
        cells, merges = scan["cells"], scan["merges"]
        ncol = max(1, min(scan["max_col"] or 1, max_cols))

        paths = []
        bottom_texts: set[str] = set()
        bottom_num = 0
        for c in range(1, ncol + 1):
            parts = []
            for r in range(h1, h2 + 1):
                t = _text(_merged(cells, merges, r, c), sh)
                if t:
                    parts.append(t)
                    if r == h2:
                        bottom_texts.add(t)
            cell = _merged(cells, merges, h2, c)
            if cell is not None and cell.kind == "num":
                bottom_num += 1
            got: list[str] = []
            for r in range(h2 + 1, h2 + 1 + max(n_sample * 3, 5)):
                if len(got) >= n_sample:
                    break
                t = _text(_merged(cells, merges, r, c), sh)
                if t and t not in got:
                    got.append(t[:28])
            raw = " / ".join(parts)
            paths.append({"col": col_letter(c), "path": raw or None,
                          "norm": norm(raw), "samples": got})

        hint = _header_hint(merges, ncol, h1, h2, len(bottom_texts), bottom_num)

    return {
        "file": str(pathlib.Path(path)),
        "sheet": sheet,
        "header_row": h1,
        "header_rows": h2 - h1 + 1,
        "cols": ncol,
        "paths": paths,
        "header_hint": hint,
    }


def _header_hint(merges, ncol: int, h1: int, h2: int,
                 unique_named: int, bottom_num: int) -> str | None:
    """表头给错会怎样：路径退化成标题或数据，同名歧义被抹平。

    只**报告观察**，不替调用方改行号——行号属于结构判断。

    判据是「这一行有多少个**互不相同**的文字」，不是「多少格有文字」：
    合并块会把组名复制到它覆盖的每一列，按格子数永远看不出异常。
    """
    for r1, c1, r2, c2 in merges:
        if r1 <= h2 < r2:
            return (f"第 {h2} 行还有合并块跨到第 {r2} 行，表头可能更深，"
                    f"考虑 --header-rows {r2 - h1 + 1}")
    if ncol >= 4 and unique_named < ncol / 3:
        return (f"第 {h2} 行 {ncol} 列里只有 {unique_named} 个不同文字"
                f"（大量合并块），这可能只是分组层，不是完整的表头")
    if ncol >= 4 and bottom_num > ncol / 3:
        return (f"第 {h2} 行有 {bottom_num}/{ncol} 格是数字，像是数据不是表头，"
                f"用 --header-row 往下找")
    return None


# ---------------------------------------------------------------- 比较

def _pair(a: dict, b: dict) -> dict:
    a_map = {p["norm"]: p for p in a["paths"] if p["norm"]}
    b_map = {p["norm"]: p for p in b["paths"] if p["norm"]}
    a_paths, b_paths = set(a_map), set(b_map)
    same = a_paths & b_paths
    only_a = a_paths - b_paths
    only_b = b_paths - a_paths

    def brief(keys, m):
        return [{"col": m[k]["col"], "path": m[k]["path"],
                 "samples": m[k]["samples"]} for k in sorted(keys)]

    # 只在"对不上的那些列"里看叶子名有没有撞上：撞上说明两边叫法一样但归属不同，
    # 是最容易被误当成"同一列"的一类。已经完整对上（在 same 里）的不算。
    a_leaf, b_leaf = defaultdict(int), defaultdict(int)
    for p in only_a:
        a_leaf[p.split("/")[-1]] += 1
    for p in only_b:
        b_leaf[p.split("/")[-1]] += 1
    collide = {k: (a_leaf[k], b_leaf[k]) for k in a_leaf.keys() & b_leaf.keys()}

    order_a = [p["norm"] for p in a["paths"]]
    order_b = [p["norm"] for p in b["paths"]]

    renamed = []
    ambiguous_renames = []
    # 「疑似改名」只在**叶子名字变了**的时候才成立。原来拿整条路径算相似度，
    # 于是「期初审定金额账龄/1年以内」配上了「期末审定金额账龄/1年以内」
    # ——叶子一模一样、只是块不同，那是同名不同块，不是改名。
    # 判据改成：比叶子，且叶子不许是两边都有重名的那些（那些已经在 leaf_collide 里）。
    for k in sorted(only_a):
        k_leaf = k.split("/")[-1]
        if k_leaf in collide:
            continue
        scored = []
        for m in only_b:
            m_leaf = m.split("/")[-1]
            if m_leaf == k_leaf or m_leaf in collide:
                continue
            s = SequenceMatcher(None, k_leaf, m_leaf).ratio()
            scored.append((s, m))
        if not scored:
            continue
        score = max(s for s, _ in scored)
        if score < 0.6:
            continue
        # 并列最高分不是一个可以随便挑第一名的理由。分类的一级/二级/三级改名后
        # 与旧名常常等距相似；任选一个会把「疑似」说成一条错误的对应关系。
        tied = [m for s, m in scored if abs(s - score) < 1e-9]
        if len(tied) == 1:
            best = tied[0]
            renamed.append({"a": a_map[k]["path"], "b": b_map[best]["path"],
                            "score": round(score, 2),
                            "a_samples": a_map[k]["samples"],
                            "b_samples": b_map[best]["samples"]})
        else:
            ambiguous_renames.append({
                "a": a_map[k]["path"], "score": round(score, 2),
                "candidates": sorted(b_map[m]["path"] for m in tied)[:4],
            })

    return {
        "a": a["id"], "b": b["id"],
        "same_path": len(same),
        "leaf_collide": [{"leaf": k, "in_a": v[0], "in_b": v[1]}
                         for k, v in sorted(collide.items())][:8],
        "only_a": brief(only_a, a_map)[:12],
        "only_a_total": len(only_a),
        "only_b": brief(only_b, b_map)[:12],
        "only_b_total": len(only_b),
        "order_identical": order_a == order_b,
        "renamed": renamed[:8],
        "ambiguous_renames": ambiguous_renames[:8],
    }


def _ambiguity(cs: list[dict]) -> list[dict]:
    """同一个叶子名落在多条不同路径上——按名字匹配就会错的那一类。

    每条路径带上样本值：光说"1年以内 有两处"还不够，得让人看得出
    这两处的数各自是什么量级，才能判断是"期初/期末"还是"贷方/借方"。
    """
    leaf_paths: dict[str, dict[str, list]] = defaultdict(dict)
    leaf_where: dict[str, set[str]] = defaultdict(set)
    leaf_raw: dict[str, str] = {}
    for c in cs:
        for p in c["paths"]:
            if not p["norm"]:
                continue
            leaf = p["norm"].split("/")[-1]
            leaf_paths[leaf][p["norm"]] = p["samples"]
            leaf_where[leaf].add(c["id"])
            leaf_raw.setdefault(leaf, p["path"].split(" / ")[-1])
    out = []
    for leaf, ps in leaf_paths.items():
        if len(ps) > 1:
            out.append({
                "leaf": leaf_raw[leaf],
                "paths": [{"path": k, "samples": v} for k, v in sorted(ps.items())],
                "in": sorted(leaf_where[leaf]),
                "note": "同名但分属不同分组，按列名匹配会混口径",
            })
    return sorted(out, key=lambda x: (-len(x["paths"]), x["leaf"]))


def _into(target: dict, others: list[dict]) -> list[dict]:
    """目标容器的每一列，在别处能找到什么程度的东西（只给档位，不下结论）。"""
    pool = []
    for o in others:
        for p in o["paths"]:
            if p["norm"]:
                pool.append((o["id"], p))
    rows = []
    for p in target["paths"]:
        if not p["norm"]:
            continue
        leaf = p["norm"].split("/")[-1]
        exact = [f"{i}:{q['path']}" for i, q in pool if q["norm"] == p["norm"]]
        same_leaf = [f"{i}:{q['path']}" for i, q in pool
                     if q["norm"] != p["norm"] and q["norm"].split("/")[-1] == leaf]
        scored = []
        if not exact and not same_leaf:
            for i, q in pool:
                s = SequenceMatcher(None, p["norm"], q["norm"]).ratio()
                scored.append((s, f"{i}:{q['path']}"))
        score, best = max(scored, default=(0.0, ""))
        tied = [hit for s, hit in scored
                if score >= 0.6 and abs(s - score) < 1e-9][:4]
        if exact:
            tier = "exact"
        elif same_leaf:
            tier = "leaf"
        elif tied:
            tier = "fuzzy"
        else:
            tier = "none"
        rows.append({
            "col": p["col"], "path": p["path"], "tier": tier,
            "exact": exact[:6], "same_leaf": same_leaf[:6],
            "fuzzy": ([{"hit": hit, "score": round(score, 2)} for hit in tied]
                      if tier == "fuzzy" else []),
            # none 不代表"工具没找到"，而是"源侧真的没有这个口径"。它可能是
            # 需要现场算的新维度（主体/汇率），也可能是被压缩或拆开的档位
            # （源侧一列 3年以上 → 目标 3-4/4-5/5年以上）。这两种怎么处理是
            # 业务判断，工具不下结论。
            **({"note": "源侧没有同路径或同叶子名：要么现场造，要么是压缩/拆分关系"}
               if tier == "none" else {}),
        })
    return rows


def align(containers: list[dict], into: int | None = None,
          with_paths: bool = False) -> dict:
    for i, c in enumerate(containers, 1):
        c["id"] = str(i)

    out = {
        "containers": [
            {"id": c["id"], "file": pathlib.Path(c["file"]).name, "sheet": c["sheet"],
             "header_rows": c["header_rows"], "cols": c["cols"],
             "named_cols": sum(1 for p in c["paths"] if p["norm"]),
             "header_hint": c["header_hint"]}
            for c in containers
        ],
        "pairs": [_pair(a, b) for i, a in enumerate(containers)
                  for b in containers[i + 1:]],
        "ambiguity": _ambiguity(containers),
    }

    if into is not None:
        idx = into - 1
        if not (0 <= idx < len(containers)):
            raise ValueError(f"--into 只能是 1..{len(containers)}")
        target = containers[idx]
        # target 要带上：格式化那边读 into["target"] 说「以第 N 个为目标」，
        # 少这个键会打出「第 None 个」——两个前端共用同一段格式化，所以一起坏。
        out["into"] = {"target": into, "id": target["id"],
                       "file": pathlib.Path(target["file"]).name,
                       "sheet": target["sheet"]}
        out["into"]["cols"] = _into(target, [c for c in containers if c is not target])

    if with_paths:
        out["paths"] = {c["id"]: [{"col": p["col"], "path": p["path"],
                                   "samples": p["samples"]} for p in c["paths"]]
                        for c in containers}
    return out
