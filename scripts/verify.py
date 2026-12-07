#!/usr/bin/env python3
"""曼荼羅の YAML を描画の前に確認する。① 数字が材料の文字にあるか（Claude が言い換え・短縮したあとの確認）、
② 字数・個数が分量の目安に収まるか。

① 照合する数字: 3 桁以上の数（1,913 → 1913 として）と、単位の付いた数（3割・5兆・610件・10万人・252システム…）。
日付（6/24、6月24日、R8 など）と、2 桁以下で単位の無い数は照合しない。
照合先: 項目の from（材料の id の列）があればその材料、無ければすべての材料（<name>.build/sources/<id>.txt）。
全角・半角、桁区切りのカンマ、空白の違いは無視する。材料の漢数字（第百三条・三分の二・昭和二十一年）は、算用数字に直したものとも照合する。

見つからない数字だけを「✗」で 1 行ずつ出力する（何も無ければ「数字はすべて材料にありました」の 1 行）。

② 分量の目安（BUDGET。A4・本文 6pt の描画の寸法から算出したもの。examples/*.yaml の注記と揃える）。
1 か所の字数は全角換算（半角の英数字は字幅表で約 0.5 字）、本文の総字数は半角も 1 字として数える。
どちらも表示される文字だけを数える（** を除き、[内容](URL) は内容だけ。数字の照合も同じで、URL の中の数字は照合しない）。
目安を外れたものを「?」で 1 行ずつ出力する（何も無ければ「分量は目安の範囲です」の 1 行）。
目安に収まれば 1 回目の描画でほぼ収まる。外れても、描画で ✗ が出なければそのままでよい。

Usage:
    verify.py <spec.yaml>
"""

import argparse
import re
import sys
import unicodedata
from pathlib import Path

import yaml

sys.path.insert(0, str(Path(__file__).resolve().parent))
import materials as MAT  # noqa: E402
import render_mandala as M  # noqa: E402（字幅表）

UNITS = "兆億万千百割%％件社台人者校市町村府省庁倍歳年度回本個基機GWMWTB円ドル"
NUM = re.compile(r"(\d[\d,，]*(?:\.\d+)?)\s*([" + UNITS + r"]?)")


def norm(s: str) -> str:
    s = unicodedata.normalize("NFKC", s)
    return re.sub(r"[\s,，]", "", s)


KAN_DIGITS = "〇一二三四五六七八九"
KAN_RUN = re.compile(r"[〇一二三四五六七八九十百千]+")


def kansuji(text: str) -> str:
    """漢数字を算用数字にする（第百三条 → 第103条、二〇二六 → 2026）。万・億・兆は単位として残す（三千万 → 3000万）。
    一般・一部 なども 1般・1部 になるが、照合先に足すだけなので差し支えない。"""
    def conv(m):
        s = m.group(0)
        if not any(c in "十百千" for c in s):
            return "".join(str(KAN_DIGITS.index(c)) for c in s)
        total, cur = 0, 0
        for c in s:
            if c in KAN_DIGITS:
                cur = KAN_DIGITS.index(c)
            else:
                total += (cur or 1) * {"十": 10, "百": 100, "千": 1000}[c]
                cur = 0
        return str(total + cur)
    return KAN_RUN.sub(conv, text)


def numbers(text: str):
    t = unicodedata.normalize("NFKC", M.plain(text))
    t = re.sub(r"https?://\S+", " ", t)                          # そのまま書かれた URL（描画で ? が出る）
    t = re.sub(r"\d{1,2}/\d{1,2}", " ", t)                       # 6/24
    t = re.sub(r"\d{1,2}月\d{1,2}日|\d{1,2}月|\d{1,2}日", " ", t)  # 6月24日
    t = re.sub(r"[RH令和平成]\s*\d{1,2}(?=[年.\s]|$)", " ", t)       # R8・令和8
    for m in NUM.finditer(t):
        num, unit = m.group(1).replace(",", "").replace("，", ""), m.group(2)
        if unit in ("年", "年度") and len(num) == 4:              # 2030年 は年号。数字だけ照合する
            yield num, num
        elif unit:
            yield num + unit, num
        elif len(num.replace(".", "")) >= 3:
            yield num, num


SKIP = {"type", "ops", "group", "from", "to", "status", "future", "color", "periods"}   # 照合しない指定（from・to は材料の id・工程表の列）


def strings(v):
    """dict・list の中の文字列と数を順に返す（type などの指定は除く）。"""
    if isinstance(v, dict):
        for k, x in v.items():
            if k not in SKIP:
                yield from strings(x)
    elif isinstance(v, list):
        for x in v:
            yield from strings(x)
    elif isinstance(v, (str, int, float)) and not isinstance(v, bool):
        yield str(v)


def walk(spec):
    """(場所, 文字列, from) を順に生成する。"""
    def item(where, it, frm):
        frm = it.get("from") or frm
        yield where, it.get("text", ""), frm
        for p in it.get("points") or []:
            yield where, p, frm
    for sec in spec.get("sections") or []:
        for i, it in enumerate(sec.get("items") or [], 1):
            yield from item(f"{sec.get('heading', '')} #{i}", it, sec.get("from"))
    for hub in spec.get("hubs") or []:
        if hub.get("sub"):
            yield f"{hub.get('name', '')} sub", str(hub["sub"]), hub.get("from")
        for i, it in enumerate(hub.get("items") or [], 1):
            yield from item(f"{hub.get('name', '')} #{i}", it, hub.get("from"))
    f = spec.get("formula") or {}
    if f:
        yield "上の帯", " ".join(strings(f)), f.get("from")
    band = spec.get("band") or {}
    for i, it in enumerate(band.get("items") or [], 1):
        yield f"下の帯 #{i}", " ".join(strings(it)), it.get("from") if isinstance(it, dict) else None
    for key in ("total", "lanes", "nodes"):
        if band.get(key):
            yield f"下の帯 {key}", " ".join(strings(band[key])), band.get("from")
    for i, t in enumerate(spec.get("timeline") or [], 1):
        for s in t.get("items") or []:
            yield f"時系列 {t.get('when', i)}", s, t.get("from")
    yield "全体の流れ", spec.get("lead", ""), None
    tg = spec.get("tagline") or {}
    yield "要旨の行", tg.get("text", ""), None
    c = spec.get("center") or {}
    yield "中心", f"{c.get('text', '')} {c.get('sub', '')}", None


# 分量の目安（A4・本文 6pt）。(下限, 上限)。字数の上限だけのものは int
BUDGET = {
    "picture": {
        "center.text": 12, "center.sub": 30,
        "formula.text": 12, "formula.roof": 30, "formula.value": 10,
        "tagline.text": 55,
        "groups": (6, 8), "group.name": 16, "group.sub": 40, "group.items": (4, 6),
        "items": (35, 45), "chars": (2700, 3000),
        "label": 8, "text": 25, "points": (0, 3), "point": 25, "item": 110, "src": 8,
        "band.label": 10, "band.label.schedule": 7, "band.lanes": (2, 3), "band.periods": (3, 6),
        "band.lane": 14, "band.leaves": (2, 5), "band.node": 14,
        "figures": (4, 6), "group.figures": (0, 2),
    },
    "columns": {
        "lead": 200, "timeline": (5, 7), "timeline.items": (0, 2), "timeline.line": 18,
        "notes": (0, 3), "note": 130,
        "groups": (6, 9), "group.name": 16, "group.items": (4, 9),
        "items": (50, 60), "chars": (3500, 4000),
        "text": 25, "head": 32, "points": (0, 3), "point": 28,
    },
}


# 上の帯の項の数・下の帯の箱の数（型ごと）
TOP_TERMS = {"product": (2, 3), "sum": (2, 5), "chain": (3, 5), "cycle": (3, 4), "balance": (2, 2), "shift": (2, 2),
             "pillars": (3, 5), "targets": (3, 5), "phases": (2, 4), "ratio": (2, 2)}
BOTTOM_ITEMS = {"schedule": (5, 6), "budget": (3, 7), "kpi": (3, 5), "actors": (3, 6), "laws": (3, 6),
                "issues": (3, 6), "global": (3, 6), "numbers": (3, 6)}


def sub_limit(cells: int) -> int:
    """上の帯の sub の字数の上限（横に並ぶ箱の数で変わる）。"""
    return 30 if cells <= 3 else 25 if cells == 4 else 18 if cells == 5 else 15 if cells == 6 else 12


def chars(s) -> int:
    """1 か所の字数。全角換算（表示される文字だけ。YAML の font の字幅表で数える。半角の英数字は約 0.5 字）。
    折り返しは字幅で決まるため。"""
    return round(sum(M._w(ch, False) for ch in M.plain(s)))


def raw(s) -> int:
    """総字数に使う字数。半角も 1 字（目安の総字数はこの数え方で決めたもの）。表示される文字だけ。"""
    return len(M.plain(s))


LABEL = {   # 字数の上限の種類 → (1 件のときの名前, まとめて出力するときの名前)。無いものは場所の名前だけで出力する
    "group.name": ("名前", "名前"), "group.sub": ("sub", "ハブの sub"), "text": ("text", "text"), "label": ("label", "label"),
    "point": ("", "points 1 つ"), "item": ("1 項目（label＋text＋points）", "1 項目（label＋text＋points）"),
    "src": ("src", "src"), "head": ("見出しの行（label＋text＋src）", "見出しの行（label＋text＋src）"),
    "timeline.line": ("", "timeline の 1 行"), "note": ("", "notes 1 件"),
    "band.label": ("label", "下の帯の label"), "band.text": ("text", "下の帯の text"),
    "band.bar": ("text", "工程表の帯の text"), "band.lane": ("name", "工程表の行の name"),
    "band.node": ("name", "推進体制の name"),
    "formula.text": ("text", "上の帯の text"), "formula.sub": ("sub", "上の帯の sub"),
    "formula.value": ("value", "上の帯の value"), "formula.roof": ("text", "上の帯の屋根の text"),
}


def budget(spec) -> list[str]:
    """分量の目安を外れたものを、1 件 1 行の文字列で返す。同じ種類の字数の超過は 1 行にまとめる。"""
    layout = "columns" if spec.get("layout") == "columns" else "picture"
    if float(spec.get("font_pt", 6)) != 6:
        return ["? 分量の目安は本文 6pt のものなので、確認していません"]
    B = BUDGET[layout]
    out, over = [], {}             # over: 字数の上限の種類 → [(字数, 場所, 上限)]

    def length(where, s, key, n=None, lim=None):
        n = chars(s) if n is None else n
        lim = B[key] if lim is None else lim
        if n > lim:
            over.setdefault(key, []).append((n, where, lim))

    def count(where, n, key, unit="個", rng=None):
        lo, hi = rng or B[key]
        if not lo <= n <= hi:
            out.append(f"? {where}: {n:,} {unit}（{lo:,}〜{hi:,} {unit}）" if lo else f"? {where}: {n} {unit}（{hi} {unit}まで）")

    groups = spec.get("hubs" if layout == "picture" else "sections") or []
    gname = "ハブ" if layout == "picture" else "節"
    count(gname, len(groups), "groups")
    total_items, total_chars = 0, 0
    for g in groups:
        name = g.get("name") or g.get("heading") or ""
        length(f"{gname}「{name}」", name, "group.name")
        if layout == "picture":
            length(f"{gname}「{name}」", g.get("sub"), "group.sub")
        items = g.get("items") or []
        count(f"{gname}「{name}」の項目", len(items), "group.items")
        for i, it in enumerate(items, 1):
            where = f"{gname}「{name}」#{i}"
            pts = it.get("points") or []
            n = chars(M.item_label(it)) + chars(it.get("text")) + sum(chars(p) for p in pts)
            total_items += 1
            total_chars += raw(M.item_label(it)) + raw(it.get("text")) + sum(raw(p) for p in pts)
            length(where, it.get("text"), "text")
            count(f"{where} points", len(pts), "points")
            for j, p in enumerate(pts, 1):
                length(f"{where} points {j}", p, "point")
            src = it.get("src") or []
            src = src if isinstance(src, list) else [src]
            if layout == "picture":
                length(where, M.item_label(it), "label")
                length(where, None, "item", n)
                if len(src) > 1:
                    out.append(f"? {where} src: {len(src)} 件（1 件まで）")
                for x in src:
                    length(where, x, "src")
            elif spec.get("sources", "inline") == "inline":
                length(where, None, "head", chars(M.item_label(it)) + chars(it.get("text")) + sum(chars(x) for x in src))
    count("項目（全体）", total_items, "items")
    count("本文の総字数（項目の label・text・points）", total_chars, "chars", "字")

    if layout == "picture":
        c = spec.get("center") or {}
        length("center.text", c.get("text"), "center.text")
        length("center.sub", c.get("sub"), "center.sub")
        top_budget(spec.get("formula") or {}, length, count)
        tg = spec.get("tagline") or {}
        length("tagline.text", tg.get("text"), "tagline.text")
        bottom_budget(spec.get("band") or {}, length, count)
        if spec.get("figures"):                   # 図の無い材料（表と文字だけ）なら、枚数は確認しない
            count("図（全体。追加の図を含む）", len(spec["figures"]), "figures", unit="枚")
        for g in groups:
            fs = g.get("figure")
            count(f"ハブ「{g.get('name', '')}」の図", 1 if isinstance(fs, str) else len(fs or []), "group.figures", unit="枚")
    else:
        length("lead", spec.get("lead"), "lead")
        tl = spec.get("timeline") or []
        count("timeline の区切り", len(tl), "timeline")
        for t in tl:
            lines = t.get("items") or ([t["text"]] if t.get("text") else [])
            count(f"timeline「{t.get('when', '')}」の行", len(lines), "timeline.items", unit="行")
            for x in lines:
                length(f"timeline「{t.get('when', '')}」", x, "timeline.line")
        notes = spec.get("notes") or []
        count("notes", len(notes), "notes", unit="件")
        for i, nt in enumerate(notes, 1):
            length(f"notes #{i}", nt.get("text") if isinstance(nt, dict) else nt, "note")

    for key, rows in over.items():
        n, where, lim = max(rows)
        one, many = LABEL.get(key, ("", key))
        many = f"{gname}の名前" if key == "group.name" else many
        if len(rows) == 1:
            out.append(f"? {where}{' の ' + one if one else ''}: {n} 字（{lim} 字まで）")
        elif len({r[2] for r in rows}) == 1:
            out.append(f"? {many}: {len(rows)} 件が {lim} 字を超えています（最長 {n} 字: {where}）")
        else:
            out.append(f"? {many}: {len(rows)} 件が目安を超えています（最長 {n} 字: {where}、{lim} 字まで）")
    return out


def top_budget(f, length, count):
    """上の帯（formula）の項の数と字数。"""
    kind = str(f.get("type", "product"))
    if not f or kind not in TOP_TERMS:
        return
    terms = [t if isinstance(t, dict) else {"text": t} for t in f.get("terms") or []]
    count(f"上の帯（{kind}）の項", len(terms), None, rng=TOP_TERMS[kind])
    if kind == "pillars":
        goal = f.get("goal") or {}
        length("上の帯の屋根（goal）", goal.get("text") if isinstance(goal, dict) else goal, "formula.roof")
        cells = len(terms)
        named = [(f"上の帯の柱{i}", t) for i, t in enumerate(terms, 1)]
    else:
        extra = [(f"上の帯の {k}", f[k]) for k in ("result", "goal") if f.get(k)]
        cells = len(terms) + len(extra) + (1 if f.get("title") else 0) if kind != "ratio" else 1 + 1 + bool(f.get("goal"))
        named = [(f"上の帯の項{i}", t) for i, t in enumerate(terms, 1)] + \
                [(w, t if isinstance(t, dict) else {"text": t}) for w, t in extra]
    for where, t in named:
        length(where, t.get("text"), "formula.text")
        length(where, t.get("sub"), "formula.sub", lim=sub_limit(cells))
        length(where, t.get("value"), "formula.value")


def bottom_budget(band, length, count):
    """下の帯（band）の箱の数と字数。"""
    kind = str(band.get("type", "schedule"))
    if not band:
        return
    if kind == "roadmap":
        periods, lanes = band.get("periods") or [], band.get("lanes") or []
        count("工程表の列（periods）", len(periods), "band.periods")
        count("工程表の行（lanes）", len(lanes), "band.lanes")
        cols = max(len(periods), 1)
        for ln in lanes:
            ln = ln if isinstance(ln, dict) else {"name": ln}
            length(f"工程表「{ln.get('name', '')}」", ln.get("name"), "band.lane")
            for b in ln.get("bars") or []:
                span = 1
                if b.get("from") in periods and b.get("to") in periods:
                    span = abs(periods.index(b["to"]) - periods.index(b["from"])) + 1
                length(f"工程表「{ln.get('name', '')}」の帯", b.get("text"), "band.bar", lim=round(100 * span / cols))
        return
    if kind == "structure":
        leaves = []

        def walk_nodes(nodes):
            for n in nodes or []:
                n = n if isinstance(n, dict) else {"name": n}
                length(f"推進体制「{n.get('name', '')}」", n.get("name"), "band.node")
                if n.get("children"):
                    walk_nodes(n["children"])
                else:
                    leaves.append(n)
        walk_nodes(band.get("nodes"))
        count("推進体制の末端（子の無い会議体）", len(leaves), "band.leaves")
        return
    if kind not in BOTTOM_ITEMS:
        return
    items = [it if isinstance(it, dict) else {"text": it} for it in band.get("items") or []]
    count(f"下の帯（{kind}）の箱", len(items), None, rng=BOTTOM_ITEMS[kind])
    boxes = len(items) + (1 if kind == "budget" and band.get("total") else 0)
    lab = "band.label.schedule" if kind == "schedule" else "band.label"
    for i, it in enumerate(items, 1):
        length(f"下の帯 #{i}", it.get("label"), "band.label", lim=BUDGET["picture"][lab])
        length(f"下の帯 #{i}", it.get("text"), "band.text", lim=round(108 / max(boxes, 1)))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("spec")
    a = ap.parse_args()
    sp = Path(a.spec)
    spec = yaml.safe_load(sp.read_text(encoding="utf-8")) or {}
    M.set_face(spec)
    if not spec.get("materials"):
        sys.exit("spec に materials がありません（照合先が無い）")
    texts = {}
    for k, p in MAT.collect(spec, sp, quiet=True).items():
        t = p.read_text(encoding="utf-8")
        texts[k] = norm(t) + "\n" + norm(kansuji(t))      # 漢数字を算用数字に直したものとも照合する
    alltext = "\n".join(texts.values())
    bad = 0
    for where, s, frm in walk(spec):
        hay = "\n".join(texts.get(str(f), "") for f in frm) if frm else alltext
        for shown, bare in numbers(s):
            if norm(shown) in hay:
                continue
            bad += 1
            hint = "（数字だけは存在する。単位・言い回しを確認する）" if bare != shown and bare in hay else ""
            print(f"✗ {where}: {shown}{hint}")
    if bad:
        print("→ 材料（sources/<id>.txt）で確認して YAML を修正する。表記の揺れ（2030年度 と 2030年 など）なら修正しなくてよい")
    else:
        print("数字はすべて材料にありました")
    rows = budget(spec)
    for r in rows:
        print(r)
    if rows and not rows[0].startswith("? 分量の目安は"):
        print("→ 目安まで簡潔にする（足りなければ材料から項目を追加する）。外れても、描画で ✗ が出なければそのままでよい")
    elif not rows:
        print("分量は目安の範囲です")


if __name__ == "__main__":
    main()
