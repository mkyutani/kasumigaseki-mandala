"""layout: picture（絵になった曼荼羅）の配置。render_mandala.render() から呼び出す。

タイトル帯の下に、上から次の順に配置する（座標はすべてここで決める。LLM は決めない）。
  要旨のくくり         上の帯（formula。bands.py の 10 種類）と要旨の行（tagline。一文）の 2 段を、左端の縦長の
                       「要旨」の札でくくる（draw_summary()）
  絵の面（canvas）     3×3 のマス。中央に中心（center）、周囲のマスにハブ（hubs。時計回りに左上から。arrange（方角 →
                       ハブの name）で指定したハブはそのマスに置き、残りは空いたマスに時計回りで置く（hub_cells()））
    図                 マスの外寄りの角（上下の中央のマスは右端）
    札                 上下左右の中央のハブは中心の箱のすぐ外側。角のハブは、上下左右のハブの吹き出しを置いた
                       あとに、空いた所の範囲で中心の箱の角へ寄せる（その前はマスの中心側の角）
    吹き出し           ハブの領域（必要な面積に比例させた重み付きのボロノイ図）の中で、ほかのハブのマスに入れず、
                       札より中心側に置かず（中心 → 札 → 吹き出しの順に外へ広がる）、ほかのハブの札から
                       APART_X・APART_Y だけ離して置く。上下左右のハブは外枠の側から、角のハブは札の近くから詰める
                       （外枠の側から詰めて収まらなかったハブは、やり直しのときに札の近くから詰める）。項目の
                       pos: outer は外枠の側（角のハブはマスの外寄りの角）から、pos: inner は札の近くから詰め、
                       ハブの中では outer → inner → 印なしの順に置く（外側の空きを先に確保する）。
                       領域に空きが無ければ、最も近い部品が自分のハブのものである位置に置く。
                       最も近い位置で、札からの引き出し線がほかのハブの部品を横切るか、箱がほかのハブの線を横切る
                       なら、その距離の CLEAR_FAR 倍までの横切らない位置に置く（横切るかは cut_frac() の面積の割合で
                       判定する）。箱の幅は、幅の候補（widths）ごとに、行数を変えずに縮めた幅（fit_width()）。
                       置いたあと、ハブごとのまとまり（札と吹き出し）を形を保ったまま、交差が増えない範囲で外枠の側へ
                       平行移動し（push_out()）、frame では縦に積んだ同じハブの箱の端を、差が小さければそろえる
                       （align_stacks()）
    サブタイトル       hubs[].sub（ハブの要点の一文）を、淡い色の箱で札に添える。吹き出しを置いたあとに、角のハブは中心と
                       札を結ぶ線の上の空き（札に近い所から）に置き（中心の近くの、角の札へ向かう斜めの空きを埋める。
                       線の上に置くのは、その線のハブのものだけ）、上下左右のハブと、線の上に空きの無い角のハブは、
                       札に最も近い空きに置く（place_subs()）。線の上に置かないものは、札との間が SUB_FAR 以下で、
                       ほかのハブの札より自分の札に近い所だけに置く（離れると、どのハブのものかわからない）
    追加の図           どのハブの figure からも参照しない figures[] を、吹き出しを置いたあとの隙間に入れる（place_extras()）
    色                 ハブの色は、テーマの色（タイトルから決める。accent で指定）から YAML の順にサイクル
                       （render_mandala.CYCLE）を回す（arrange で既定と異なる配置にしたら、左上から時計回りの順）
    吹き出しの形       callout: frame（既定。白地に色の枠）| oval（枠なし・淡い色の楕円。配置は同じで、文字の箱の後ろに
                       楕円を敷く。楕円どうしは重なってよい。背景の淡い楕円は描画しない）。em: true の項目は、
                       文字をすべて太字にして見出し（text。label には引かない）に下線を引き、frame では枠を EM_LINE に太く、
                       oval では楕円を濃くする
    描画の順           線（中心と札、札と吹き出し）・淡い色の領域 → 図 → 吹き出し → サブタイトル → 札 → 中心
  下の帯（band）       今後と補足情報。bands.py の 10 種類（既定は schedule「これから」）
配置できなかった吹き出し・サブタイトルは除外して「✗」で報告する（文字は縮小しない）。引き出し線がほかのハブの部品を
横切るとき、図のファイルが無いときも「✗」で報告する。

placed（ハブごとの部品）は [hub, 色, 札の矩形, 図の列, 吹き出しの列, サブタイトル（(矩形, 段落) か None）]。
"""

import bisect
import heapq
import math
from pathlib import Path

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

import bands as B
import render_mandala as M
from parts import line, rounded, set_alpha, text_w, tint

# 外周のマスの並び（左上から時計回り）と、ハブの数ごとに使うマス
RING = [(0, 0), (0, 1), (0, 2), (1, 2), (2, 2), (2, 1), (2, 0), (1, 0)]
USE = {
    1: [(0, 1)], 2: [(1, 0), (1, 2)], 3: [(0, 0), (0, 2), (2, 1)], 4: [(0, 0), (0, 2), (2, 2), (2, 0)],
    5: [(0, 0), (0, 2), (1, 2), (2, 1), (1, 0)], 6: [(0, 0), (0, 1), (0, 2), (2, 2), (2, 1), (2, 0)],
    7: [(0, 0), (0, 1), (0, 2), (1, 2), (2, 2), (2, 0), (1, 0)], 8: RING,
}
# arrange（ハブの位置）の方角と、そのマス
COMPASS = {"nw": (0, 0), "n": (0, 1), "ne": (0, 2), "e": (1, 2), "se": (2, 2), "s": (2, 1), "sw": (2, 0), "w": (1, 0)}
# ハブの中で吹き出しを置く順序（項目の pos）。外側の空きを先に確保し、次に札の近く、印の無い項目は最後
POS_ORDER = {"outer": 0, "inner": 1, None: 2}
# ほかのハブの札と吹き出しの間（横・縦）。近いと、その札の吹き出しに見えてしまう。札の上下に積み重なると
# とくに紛らわしいので、縦は広めに空ける
APART_X, APART_Y = 3 * M.MM, 6 * M.MM
OVAL_K = math.sqrt(2)              # 楕円の大きさ（文字の箱の幅・高さの倍率。√2 で箱の四隅が楕円に接する）
OVAL_TINT = 0.88                   # 楕円の塗り（ハブの色を白と混合する割合。淡くして文字を読みやすく）
EM_LINE, EM_OVAL_TINT = 2.0, 0.75  # 強調する項目（em: true）の枠の太さ（pt。ほかは 0.75）と楕円の塗り
# 引き出し線がほかのハブの部品を「横切る」とみなす、小さいほうの面積の割合（cut_frac()）。以前の完成例
# （政府資料から作成したもの。現在の日本国憲法の例とは別）を 40 通りに並べ替えて描画した 13 本の交差で、
# 目視で問題の無いものは 0.013 以下、紛らわしいものは 0.043 以上だった
CROSS_MIN = 0.03
FIT_STEP = 0.5 * M.MM              # 中身に合わせて縮めた箱の幅を切り上げる単位
CLEAR_FAR = 1.5                    # 引き出し線を横切らない位置を探す範囲（最も近い位置の距離の倍率）
SUB_TINT = 0.82                    # サブタイトルの箱の塗り（ハブの色を白と混合する割合）
# 線の上に置かないサブタイトルと札の間の上限。以前の完成例のハブの並びを 12 通りに変えて描画した 48 枚で、札に添えて
# 見えるものは 6.1mm 以下、ほかのハブのものに見える・札から離れて見えるものは 9.1mm 以上だった
SUB_FAR = 7 * M.MM
ALIGN_MAX, ALIGN_RATE = 3 * M.MM, 0.15   # 縦に積んだ箱の端をそろえるとき、広げる幅の上限（どちらか大きいほう）


def symmetries(cells) -> list:
    """マスの組 cells を、正方形の回転・裏返しで写した組（重複を除く。cells 自身が先頭）。各組の並びは cells の順。"""
    out = []
    for k in range(8):
        cand = []
        for r, c in cells:
            for _ in range(k % 4):
                r, c = c, 2 - r                  # 時計回りに 90°
            cand.append((r, 2 - c) if k >= 4 else (r, c))
        if all(set(cand) != set(o) for o in out):
            out.append(cand)
    return out


def hub_cells(hubs, arrange, report) -> list:
    """ハブごとのマス（行, 列）。arrange（方角 → ハブの name）で指定されたハブはそのマスに、ほかのハブは残りの
    マスに、YAML の順に左上から時計回りで配置する。マスの組は、既定の組（USE）とその回転・裏返し、既定の組を
    外周で 1 つずらした組とその回転・裏返しのうち、指定されたマスを最も多く含むもの（候補の順で先のもの）。
    含まれないマスがあれば、組の中の指定されていないマスのうち、外周でそのマスに最も近いものと入れ替える。"""
    n = len(hubs)
    if not arrange:
        return list(USE[n])
    fixed = {}                                   # ハブの番号 → マス
    if not isinstance(arrange, dict):
        report.append("✗ arrange は「方角: ハブの name」の対応で書く（例 {nw: 〇〇の活用, e: 〇〇の基盤}）。"
                      "指定せずに配置した")
        arrange = {}
    names = [str(h.get("name", "")).strip() for h in hubs]
    where = {}                                   # ハブの番号 → 方角（報告用）
    for d, name in arrange.items():
        d, name = str(d).strip().lower(), str(name or "").strip()
        if d not in COMPASS:
            report.append(f"✗ arrange の「{d}」は方角ではありません（n・ne・e・se・s・sw・w・nw のどれか）")
        elif name not in names:
            report.append(f"✗ arrange の {d}:「{name}」というハブがありません（hubs の name をそのまま書く）")
        elif names.index(name) in fixed:
            report.append(f"✗ arrange で「{name}」が 2 か所にあります（{where[names.index(name)]} に配置した）")
        else:
            fixed[names.index(name)], where[names.index(name)] = COMPASS[d], d
    if not fixed:
        return list(USE[n])
    want = set(fixed.values())
    ring = lambda a, b: min(abs(RING.index(a) - RING.index(b)), 8 - abs(RING.index(a) - RING.index(b)))
    cands = symmetries(USE[n]) + symmetries([RING[(RING.index(c) + 1) % 8] for c in USE[n]])
    cells = list(max(cands, key=lambda c: len(want & set(c))))
    for m in sorted(want - set(cells), key=RING.index):
        spare = min((c for c in cells if c not in want), key=lambda c: ring(c, m))
        cells[cells.index(spare)] = m
    free = iter(sorted((c for c in cells if c not in want), key=RING.index))
    return [fixed[i] if i in fixed else next(free) for i in range(n)]


def rect_gap(a, b) -> float:
    """矩形 a・b の間の最短距離（重なれば 0）。"""
    return math.hypot(max(0.0, b[0] - a[0] - a[2], a[0] - b[0] - b[2]), max(0.0, b[1] - a[1] - a[3], a[1] - b[1] - b[3]))


def overlap(a, b, gap=0.0, gap_y=None):
    """矩形 a・b が重なるか（横に gap、縦に gap_y（省略で gap）の間を空けないと重なりとみなす）。"""
    gy = gap if gap_y is None else gap_y
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    return ax < bx + bw + gap and bx < ax + aw + gap and ay < by + bh + gy and by < ay + ah + gy


def nearest_free(xs, ys, bw, bh, mid, obstacles, gap, limit=None, ok=None):
    """左上の座標の候補 xs × ys のうち、どの障害物とも重ならない（overlap(…, gap) が偽）もので、
    ok(bx, by) が真のもの（ok を省略したらすべて）のうち、
    箱の中心からハブ（mid）までの距離 d が最小のものを (d, (bx, by, bw, bh)) で返す。
    d が同じなら bx、by の小さいもの。limit 以上しか無ければ None。

    bx ごとに by の列を 2 本（ハブより下へ向かう列と上へ向かう列。
    どちらも先に出るものほど |dy| が小さく、同じ bx なら d も小さい）生成し、ヒープで (d, bx, by) の
    小さい順に 1 つずつ取り出す。障害物と重なる候補の先で、同じ障害物と重なり続けるものは二分探索でスキップする
    （選択されない候補なので、取り出す順序は変化しない）。重なりの判定は overlap() と同じ式・同じ加算の順序。"""
    if not xs or not ys:
        return None
    hx, hy = mid
    zones = [(o[0] + o[2] + gap, o[0], o[1] + o[3] + gap, o[1]) for o in obstacles]
    key = lambda by: (abs(by + bh / 2 - hy), by)
    down = sorted((by for by in ys if by + bh / 2 - hy >= 0), key=key)     # by が増加する向き
    up = sorted((by for by in ys if by + bh / 2 - hy < 0), key=key)        # by が減少する向き
    up_bottom = [-(by + bh + gap) for by in up]                             # 昇順（二分探索用）
    streams = (down, up)
    heap = [(math.hypot(bx + bw / 2 - hx, ss[0] + bh / 2 - hy), bx, ss[0], side, 0)
            for bx in xs for side, ss in enumerate(streams) if ss]
    heapq.heapify(heap)
    cols = {}                                   # bx → その列の箱と左右が重なる障害物
    while heap:
        d, bx, by, side, k = heap[0]
        if limit is not None and d >= limit:
            return None
        col = cols.get(bx)
        if col is None:
            right = bx + bw + gap
            col = cols[bx] = [z for z in zones if bx < z[0] and z[1] < right]
        bottom = by + bh + gap
        hits = [z for z in col if by < z[2] and z[3] < bottom]
        ss = streams[side]
        if not hits:
            if ok is None or ok(bx, by):
                return d, (bx, by, bw, bh)
            k += 1                                  # 領域の外。同じ列の次の候補へ
        elif side == 0:  # 下へ: by が一番下まで届く障害物の下端（z[2]）より上の by は、どれもその障害物と重なる
            k = bisect.bisect_left(ss, max(z[2] for z in hits), k + 1)
        else:           # 上へ: 箱の下端（by + bh + gap）が障害物の上端（z[3]）より下の by は、どれも重なる
            k = bisect.bisect_left(up_bottom, -min(z[3] for z in hits), k + 1)
        if k < len(ss):
            ny = ss[k]
            heapq.heapreplace(heap, (math.hypot(bx + bw / 2 - hx, ny + bh / 2 - hy), bx, ny, side, k))
        else:
            heapq.heappop(heap)
    return None


def seg_hits(x1, y1, x2, y2, rx, ry, rw, rh) -> bool:
    """線分 (x1, y1)〜(x2, y2) が矩形に触れるか（Liang–Barsky の切り取り）。"""
    t0, t1, dx, dy = 0.0, 1.0, x2 - x1, y2 - y1
    for p, q in ((-dx, x1 - rx), (dx, rx + rw - x1), (-dy, y1 - ry), (dy, ry + rh - y1)):
        if p == 0:
            if q < 0:
                return False
        else:
            t = q / p
            if p < 0:
                t0 = max(t0, t)
            else:
                t1 = min(t1, t)
            if t0 > t1:
                return False
    return True


def has_alpha(path) -> bool:
    """透過のある画像か（白地図など。枠線を付けない）。"""
    from PIL import Image
    with Image.open(path) as im:
        return im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info)


def cut_frac(a, b, r, ellipse=False) -> float:
    """線分 a→b が部品 r（矩形。ellipse なら r の OVAL_K 倍の楕円）を通るとき、その直線で r を 2 つに分けた
    小さいほうの面積の割合（通らなければ 0）。角をかすめるだけなら小さく、突き抜けると大きい。割合なので、
    横長の箱を上下に横切る線は箱の幅に対する位置で、左右に横切る線は高さに対する位置で決まる（左右に横切ると
    箱の全幅にわたって線が隠れるので、上下の辺の近くを通っても大きくなる）。矩形の角の丸みは考えない
    （丸みの外側は、吹き出しで箱の 0.7% 以下、札でも多くは 2% 以下なので、CROSS_MIN の判定は変わらない）。"""
    if ellipse:
        cx, cy = r[0] + r[2] / 2, r[1] + r[3] / 2
        ra, rb = r[2] * OVAL_K / 2, r[3] * OVAL_K / 2
        px, py = (a[0] - cx) / ra, (a[1] - cy) / rb             # 楕円を単位円に写す（面積の比は変わらない）
        dx, dy = (b[0] - cx) / ra - px, (b[1] - cy) / rb - py
        l2 = dx * dx + dy * dy
        if l2 == 0:
            return 0.0
        t = max(0.0, min(1.0, -(px * dx + py * dy) / l2))
        if math.hypot(px + dx * t, py + dy * t) >= 1:          # 線分が円の中を通らない
            return 0.0
        th = 2 * math.acos(min(abs(px * dy - py * dx) / math.sqrt(l2), 1.0))   # 弦に対する中心角
        return (th - math.sin(th)) / (2 * math.pi)
    if not seg_hits(a[0], a[1], b[0], b[1], *r):
        return 0.0
    nx, ny = b[1] - a[1], a[0] - b[0]
    poly = clip(r, [(nx, ny, nx * a[0] + ny * a[1])])
    f = area(poly) / (r[2] * r[3]) if poly else 0.0
    return min(f, 1.0 - f)


def fig_rect(f):
    """図（キャプションを含む）の矩形。"""
    return f[1][:2] + (f[1][2], f[1][3] + f[3][3])


def fixed_parts(p):
    """ハブ p の、吹き出し以外の部品 [(矩形, 名前)]（札・図・サブタイトル）。"""
    return [(p[2], "札")] + [(fig_rect(f), "図") for f in p[3]] + ([(p[5][0], "サブタイトル")] if p[5] else [])


def crossings(placed, c_rect, oval):
    """引き出し線（中心と札、札と吹き出し）が、ほかのハブの部品（札・吹き出し・図）か中心の箱を CROSS_MIN 以上で
    横切るものを、[(ハブ i, 吹き出しの段落（中心と札の線なら None）, 横切った部品のハブ j（中心の箱は -1）, 部品の名前)]
    で返す（1 本の線につき 1 件）。線は部品の下に描画するので、横切ると線が途切れ、その部品につながって見える。"""
    mid = lambda r: (r[0] + r[2] / 2, r[1] + r[3] / 2)
    parts = [(c_rect, -1, "中心の箱", False)]
    for j, p in enumerate(placed):
        parts += [(r, j, kind, False) for r, kind in fixed_parts(p)]
        parts += [(sp, j, "吹き出し", oval) for sp, _ in p[4]]
    c_mid = mid(c_rect)
    out = []
    for i, p in enumerate(placed):
        lm = mid(p[2])
        for a, b, ps in [(c_mid, lm, None)] + [(lm, mid(sp), ps) for sp, ps in p[4]]:
            for r, j, kind, ell in parts:
                if j == i or (ps is None and j == -1):
                    continue
                if cut_frac(a, b, r, ell) >= CROSS_MIN:
                    out.append((i, ps, j, kind))
                    break
    return out


def cross_pairs(placed, c_rect, oval, i) -> int:
    """ハブ i が関わる交差の数（i の線がほかのハブの部品か中心の箱を横切る組と、ほかのハブの線が i の部品を
    横切る組）。push_out()・align_stacks() が、交差を増やさない範囲で部品を動かすのに使う。"""
    mid = lambda r: (r[0] + r[2] / 2, r[1] + r[3] / 2)
    c_mid = mid(c_rect)
    parts, lines = [], []                  # (矩形, ハブ, 楕円か)・(始点, 終点, ハブ, 中心と札の線か)
    for j, p in enumerate(placed):
        lm = mid(p[2])
        parts += [(r, j, False) for r, _ in fixed_parts(p)]
        parts += [(sp, j, oval) for sp, _ in p[4]]
        lines.append((c_mid, lm, j, True))
        lines += [(lm, mid(sp), j, False) for sp, _ in p[4]]
    n = sum(1 for a, b, j, center in lines             # 札と吹き出しの線が中心の箱を横切る
            if j == i and not center and cut_frac(a, b, c_rect) >= CROSS_MIN)
    for a, b, j, _ in lines:
        for r, k, ell in parts:
            if j != k and i in (j, k) and cut_frac(a, b, r, ell) >= CROSS_MIN:
                n += 1
    return n


def fit_width(ps, ww) -> float:
    """段落の束 ps を幅 ww の箱で折り返したときの行数を、どの段落でも変えずに縮められる最も狭い箱の幅
    （FIT_STEP 単位で切り上げる。ww は超えない）。行数は字幅表の見積もり（安全率 SAFETY を含む）で判定し、
    PowerPoint の計測値は使わない（計測値で決めると、計測のたびに幅が変わり、計測と再配置の繰り返しが
    収束しない）。見積もりは PowerPoint より行数が多めに出る（以前の完成例の 2,367 段落で、PowerPoint のほうが
    多かった例は無い）ので、縮めた幅でも行数は増えない。計測できるときは、縮めた幅の行数を計測して高さを決める。"""
    inner = ww - 2 * M.PAD
    need = 0.0
    for q in ps:
        runs = [(t, pt, b) for t, pt, b, *_ in q["runs"]]
        hang = q.get("hang", 0.0)
        n = M.wrap_lines(runs, inner - hang)
        lo, hi = hang + 1.0, inner                 # 内側の幅 hi で n 行に収まる（wrap_lines() は幅 0 で停止しない）
        if hi <= need:
            continue
        lo = max(lo, need)
        if M.wrap_lines(runs, lo - hang) <= n:     # 既に決めた幅で収まる
            continue
        while hi - lo > 0.05:
            m = (lo + hi) / 2
            if M.wrap_lines(runs, m - hang) <= n:
                hi = m
            else:
                lo = m
        need = hi
    return min(ww, math.ceil((need + 2 * M.PAD) / FIT_STEP) * FIT_STEP)


def align_stacks(placed, c_rect, canvas):
    """同じハブで縦に積んだ吹き出し（左右が箱の幅の半分以上重なり、上下の間が GAP×2 以内）の左右の端を、
    積んだ列の中で最も外側の端にそろえる（幅を中身に合わせて縮めたので、わずかにずれた端が不ぞろいに見える）。
    広げるのは ALIGN_MAX（または幅の ALIGN_RATE）までで、それより差が大きい箱は、形の違う箱として広げない
    （広げると、右に空白の残る箱に戻る）。ほかの部品と重なるとき・交差が増えるときは、片側だけそろえるか、
    そろえない。広げても折り返す幅が広がるだけで行数は増えないので、高さは変えない。frame のときだけ使う
    （oval は枠が無く、楕円が大きくなるだけ）。"""
    x, y, w, h = canvas
    gap = M.GAP * 0.6
    labels = [p[2] for p in placed]
    for i, p in enumerate(placed):
        boxes = [sp for sp, _ in p[4]]
        root = list(range(len(boxes)))

        def find(a):
            while root[a] != a:
                a = root[a]
            return a

        for a in range(len(boxes)):
            for b in range(a + 1, len(boxes)):
                A, B = boxes[a], boxes[b]
                ov = min(A[0] + A[2], B[0] + B[2]) - max(A[0], B[0])
                vgap = max(A[1], B[1]) - min(A[1] + A[3], B[1] + B[3])
                if ov >= 0.5 * min(A[2], B[2]) and -0.1 <= vgap <= M.GAP * 2:
                    root[find(a)] = find(b)
        groups = {}
        for a in range(len(boxes)):
            groups.setdefault(find(a), []).append(a)
        for g in groups.values():
            if len(g) < 2:
                continue
            left = min(boxes[a][0] for a in g)
            right = max(boxes[a][0] + boxes[a][2] for a in g)
            for a in g:
                bx, by, bw, bh = boxes[a]
                others = [c_rect] + [r for q in placed for r, kind in fixed_parts(q) if kind != "札"] + \
                         [sp for j, q in enumerate(placed) if j != i for sp, _ in q[4]] + \
                         [o for k, o in enumerate(boxes) if k != a] + [labels[i]]
                before = None
                for x0, x1 in ((left, right), (bx, right), (left, bx + bw)):
                    cand = (x0, by, x1 - x0, bh)
                    if cand[2] <= bw + 0.01 or cand[2] - bw > max(ALIGN_MAX, bw * ALIGN_RATE) or \
                            x0 < x - 0.1 or x1 > x + w + 0.1:
                        continue
                    if any(overlap(cand, o, gap) for o in others) or \
                            any(overlap(cand, lb, APART_X, APART_Y) for j, lb in enumerate(labels) if j != i):
                        continue
                    if before is None:
                        before = cross_pairs(placed, c_rect, False, i)
                    p[4][a] = (cand, p[4][a][1])
                    if cross_pairs(placed, c_rect, False, i) <= before:
                        boxes[a] = cand
                        break
                    p[4][a] = ((bx, by, bw, bh), p[4][a][1])
        p[4] = [(boxes[k], ps) for k, (_, ps) in enumerate(p[4])]


def place_extras(extras, fig_dir, placed, cells_of, c_rect, canvas, cap_pt, report):
    """追加の図（どのハブの figure からも参照されていない figures[]）を、吹き出しを置いたあとの隙間に入れる。
    hub を書いた図はそのハブのマスの中に、書かなければ絵の面のどこかに入れる。入る大きさまで段階的に縮め、
    ほかの部品とも、中心と札・札と吹き出しを結ぶ線とも重ねない。[(path, 図の矩形, キャプション, その矩形)] を返す。"""
    from PIL import Image
    x, y, w, h = canvas
    mid = lambda r: (r[0] + r[2] / 2, r[1] + r[3] / 2)
    obs = [c_rect] + [r for p in placed for r, _ in fixed_parts(p)] + [sp for p in placed for sp, _ in p[4]]
    c_mid = mid(c_rect)
    segs = [(c_mid, mid(p[2])) for p in placed] + [(mid(p[2]), mid(sp)) for p in placed for sp, _ in p[4]]
    names = [str(p[0].get("name", "")) for p in placed]
    cw, ch = cells_of[0][2], cells_of[0][3]
    step = 1.5 * M.MM
    out = []
    for f in extras:
        fid = str(f.get("id"))
        path = fig_dir / f"{fid}.png"
        if not path.exists():
            report.append(f"✗ 追加の図 {path.name} がありません（figures.py crop で切り出す）")
            continue
        with Image.open(path) as im:
            iw, ih = im.size
        cap = f.get("caption")
        cap_ps = [{"runs": M.emph_runs(cap, cap_pt, False, "595959"), "pt": cap_pt}] if cap else None
        hub = str(f.get("hub") or "")
        k = names.index(hub) if hub in names else None
        if hub and k is None:
            report.append(f"? 追加の図 {fid} の hub「{hub}」がありません（絵の面のどこかに入れる）")
        cell = cells_of[k] if k is not None else None
        target = mid(cell) if cell else (x + w / 2, y + h / 2)
        spot = None
        for sz in (1.0, 0.85, 0.7, 0.55, 0.45, 0.35):     # 大きい順に、入る大きさを探す
            sc = min(cw * 0.6 * sz / iw, ch * 0.95 * sz / ih)
            fw, fh = iw * sc, ih * sc
            if min(fw, fh) < 12 * M.MM:
                break
            chh = M.paras_height(cap_ps, fw) if cap_ps else 0.0
            bw, bh = fw, fh + chh
            xs = {x + j * step for j in range(int((w - bw) / step) + 1)}
            ys = {y + j * step for j in range(int((h - bh) / step) + 1)}
            for o in obs:
                xs |= {o[0] + o[2] + M.GAP, o[0] - M.GAP - bw}
                ys |= {o[1] + o[3] + M.GAP, o[1] - M.GAP - bh}
            xs = [v for v in xs if x - 0.1 <= v <= x + w - bw + 0.1]
            ys = [v for v in ys if y - 0.1 <= v <= y + h - bh + 0.1]

            def ok(bx, by, bw=bw, bh=bh):
                if cell is not None and not (cell[0] <= bx + bw / 2 <= cell[0] + cell[2]
                                             and cell[1] <= by + bh / 2 <= cell[1] + cell[3]):
                    return False
                return not any(seg_hits(a[0], a[1], b[0], b[1], bx - 1, by - 1, bw + 2, bh + 2) for a, b in segs)

            got = nearest_free(xs, ys, bw, bh, target, obs, M.GAP, ok=ok)
            if got is not None:
                bx, by = got[1][0], got[1][1]
                spot = (path, (bx, by, fw, fh), cap_ps, (bx, by + fh, fw, chh))
                break
        if spot is None:
            report.append(f"- 追加の図 {fid} を入れる隙間がありません")
            continue
        out.append(spot)
        obs.append((spot[1][0], spot[1][1], spot[1][2], spot[1][3] + spot[3][3]))
    return out


def regions(anchors, weights):
    """ハブの領域。点 p は |p − anchors[i]|² − weights[i] が最小のハブ i に属する（重み付きのボロノイ図。
    各領域は凸）。ハブごとに半平面 a·p ≤ r の列 [(ax, ay, r)] を返す。"""
    out = []
    for i, (xi, yi) in enumerate(anchors):
        hs = []
        for j, (xj, yj) in enumerate(anchors):
            if j != i:
                hs.append((2 * (xj - xi), 2 * (yj - yi),
                           (xj * xj + yj * yj) - (xi * xi + yi * yi) - weights[j] + weights[i]))
        out.append(hs)
    return out


def box_inside(hs, bx, by, bw, bh) -> bool:
    """箱の 4 隅がすべて半平面 hs の内側にあるか（領域は凸なので、箱がすべて領域に含まれるか）。"""
    for ax, ay, r in hs:
        if ax * (bx + bw if ax > 0 else bx) + ay * (by + bh if ay > 0 else by) > r + 1e-6:
            return False
    return True


def clip(rect, hs):
    """矩形 rect を半平面 hs で切り取った多角形の頂点（空なら []）。"""
    x, y, w, h = rect
    poly = [(x, y), (x + w, y), (x + w, y + h), (x, y + h)]
    for ax, ay, r in hs:
        out = []
        for k, cur in enumerate(poly):
            prev = poly[k - 1]
            fc, fp = ax * cur[0] + ay * cur[1] - r, ax * prev[0] + ay * prev[1] - r
            if (fc <= 0) != (fp <= 0):
                t = fp / (fp - fc)
                out.append((prev[0] + (cur[0] - prev[0]) * t, prev[1] + (cur[1] - prev[1]) * t))
            if fc <= 0:
                out.append(cur)
        poly = out
        if not poly:
            break
    return poly


def area(poly) -> float:
    return abs(sum(poly[k - 1][0] * p[1] - p[0] * poly[k - 1][1] for k, p in enumerate(poly))) / 2


def perimeter(poly) -> float:
    return sum(math.dist(poly[k - 1], q) for k, q in enumerate(poly))


def balance(anchors, rect, demand, hole, iters=60):
    """領域の面積（hole＝中心の箱を除く）が demand に比例するように、regions() の重みを決める。
    重みを Δ 増やすと、隣との境界は Δ/(2×母点の間隔) だけ遠ざかり、面積は 周長×その距離 だけ増える。"""
    n = len(anchors)
    wts = [0.0] * n
    if n < 2:
        return wts
    spacing = min(math.dist(a, b) for k, a in enumerate(anchors) for b in anchors[k + 1:])
    usable = rect[2] * rect[3] - hole[2] * hole[3]
    total = sum(demand) or 1.0
    for _ in range(iters):
        hs = regions(anchors, wts)
        for k in range(n):
            poly = clip(rect, hs[k])
            have = area(poly) - (area(clip(hole, hs[k])) if poly else 0.0)
            want = usable * demand[k] / total
            wts[k] += 0.7 * (want - have) * 2 * spacing / max(perimeter(poly), 1.0)
        mean = sum(wts) / n
        wts = [v - mean for v in wts]
    return wts


def push_out(i, placed, dirs, c_rect, canvas, oval=False):
    """ハブ i のまとまり（札と吹き出し）を、形を保ったまま外枠の側へ平行移動する（中心の近くに固まらず、広がる）。
    左右の中央のハブは左右へ、上下の中央は上下へ、角は横・縦の順に。絵の面の端か、ほかの部品（中心・図・
    ほかのハブの札と吹き出し）の手前まで動かす。札とほかのハブの吹き出しの間は、広めに空ける（配置と同じ）。
    動かすと引き出し線（中心と札、札と吹き出し）が交差するなら、交差が増えない距離まで縮める。"""
    x, y, w, h = canvas
    gap = M.GAP * 0.6
    dr, dc = dirs[i]
    # ほかの部品: (矩形, 札か)
    others = [(c_rect, False)] + [(fig_rect(f), False) for p in placed for f in p[3]] + \
             [(p[5][0], False) for j, p in enumerate(placed) if j != i and p[5]] + \
             [(r, k == 0) for j, p in enumerate(placed) if j != i for k, r in enumerate([p[2]] + [sp for sp, _ in p[4]])]

    def room(group, axis, sign):
        """axis（0 は横、1 は縦）の向き sign に動かせる距離。group の先頭は札。"""
        a, b = axis, 1 - axis                      # 動かす軸と、重なりを見る軸
        lo, size = (x, w) if axis == 0 else (y, h)
        r = min((e[a] - lo) if sign < 0 else (lo + size - e[a] - e[a + 2]) for e in group)
        for n, e in enumerate(group):
            for o, is_label in others:
                g = (APART_X, APART_Y) if (n == 0) != is_label else (gap, gap)   # 札とほかのハブの吹き出しの間は広めに
                if not (o[b] < e[b] + e[b + 2] + g[b] and e[b] < o[b] + o[b + 2] + g[b]):
                    continue                       # 動かす向きに並んでいない
                if sign < 0 and o[a] + o[a + 2] <= e[a] + 0.01:
                    r = min(r, e[a] - o[a] - o[a + 2] - g[a])
                elif sign > 0 and o[a] >= e[a] + e[a + 2] - 0.01:
                    r = min(r, o[a] - e[a] - e[a + 2] - g[a])
        return max(r, 0.0)

    hr, calls, cap = placed[i][2], placed[i][4], placed[i][5]
    for axis, d in ((0, dc), (1, dr)):
        if not d:
            continue
        group = [hr] + [sp for sp, _ in calls] + ([cap[0]] if cap else [])
        full = -d * room(group, axis, -d)          # 中心と反対の向き
        if abs(full) < 0.01:
            continue
        before = cross_pairs(placed, c_rect, oval, i)
        for f in (1.0, 0.75, 0.5, 0.25, 0.0):      # 交差が増えない最も長い距離
            t = full * f
            mv = (lambda r: (r[0] + t, r[1], r[2], r[3])) if axis == 0 else (lambda r: (r[0], r[1] + t, r[2], r[3]))
            placed[i][2], placed[i][4] = mv(hr), [(mv(sp), ps) for sp, ps in calls]
            placed[i][5] = (mv(cap[0]), cap[1]) if cap else None
            if f == 0.0 or cross_pairs(placed, c_rect, oval, i) <= before:
                break
        hr, calls, cap = placed[i][2], placed[i][4], placed[i][5]


def sub_paras(text, pt, color):
    """サブタイトルの段落（ハブの色の太字）。"""
    return [{"runs": M.emph_runs(str(text), pt, True, color), "pt": pt}]


def place_subs(subs, placed, c_rect, canvas, max_w, report):
    """サブタイトル subs [(ハブ k, 段落, 線の上を探すか)] を、吹き出しを置いたあとの空きに置く（placed[k][5] に入れる）。
    角のハブは、中心と札 k を結ぶ線の上を、札に近い所から中心へ向けて探す（線の上に中心がある箱）。線の上に
    無いとき・上下左右のハブ（線が短い）は、札に最も近い空きに置く（札との間が SUB_FAR 以下で、ほかのハブの札より
    札 k に近い所だけ。attached()）。幅は max_w から行数を変えずに縮めたものと、
    それより狭いもの。ほかの部品と重ならず、ほかのハブの札から APART だけ離れ、ほかのハブの線を横切らない所
    （線の上に置くのは、その線のハブのものだけ）。無ければ ✗ で報告する。吹き出しより後に置くので、吹き出しの
    置き場所は減らさない（先に置くと、配置できない吹き出しが増える）。"""
    x, y, w, h = canvas
    mid = lambda r: (r[0] + r[2] / 2, r[1] + r[3] / 2)
    c_mid = mid(c_rect)
    for k, ps, on_line in subs:
        p = placed[k]
        lm = mid(p[2])
        shapes = []
        for ww in (max_w, max_w * 0.8, max_w * 0.65, max_w * 0.5):
            sw = fit_width(ps, ww)
            if all(abs(sw - s_[0]) > 0.01 for s_ in shapes):
                shapes.append((sw, M.paras_height(ps, sw - 2 * M.PAD) + M.PAD * 1.2))
        obs = [c_rect] + [r for q in placed for r, _ in fixed_parts(q)] + [sp for q in placed for sp, _ in q[4]]
        labels = [q[2] for j, q in enumerate(placed) if j != k]
        segs = [(c_mid, mid(q[2])) for j, q in enumerate(placed) if j != k] + \
               [(mid(q[2]), mid(sp)) for j, q in enumerate(placed) if j != k for sp, _ in q[4]]

        def ok(r):
            return x - 0.1 <= r[0] and r[0] + r[2] <= x + w + 0.1 and y - 0.1 <= r[1] and r[1] + r[3] <= y + h + 0.1 \
                and not any(overlap(r, o, M.GAP) for o in obs) \
                and not any(overlap(r, lb, APART_X, APART_Y) for lb in labels) \
                and not any(cut_frac(a, b, r) >= CROSS_MIN for a, b in segs)

        def attached(r):
            """札 k に添えて見える位置か: 札との間が SUB_FAR 以下で、ほかのハブの札はそれより遠い（近いと、そのハブの
            サブタイトルに見える）。線の上に置かないときに使う。"""
            d = rect_gap(r, p[2])
            return d <= SUB_FAR and all(rect_gap(r, lb) > d for lb in labels)

        spot = None
        for t in [i / 40 for i in range(38, 3, -1)] if on_line else []:   # 札の近く（t=0.95）から中心の近く（t=0.1）へ
            px, py = c_mid[0] + (lm[0] - c_mid[0]) * t, c_mid[1] + (lm[1] - c_mid[1]) * t
            spot = next((r for r in ((px - sw / 2, py - sh / 2, sw, sh) for sw, sh in shapes) if ok(r)), None)
            if spot:
                break
        if spot is None:                                       # 線の上に無ければ、札の近くの空き
            step = 1.0 * M.MM
            for sw, sh in shapes:
                xs = {x + j * step for j in range(int((w - sw) / step) + 1)}
                ys = {y + j * step for j in range(int((h - sh) / step) + 1)}
                for o in obs:
                    xs |= {o[0] + o[2] + M.GAP, o[0] - M.GAP - sw}
                    ys |= {o[1] + o[3] + M.GAP, o[1] - M.GAP - sh}
                xs = [v for v in xs if x - 0.1 <= v <= x + w - sw + 0.1]
                ys = [v for v in ys if y - 0.1 <= v <= y + h - sh + 0.1]
                # 札の中心からの距離の上限（札との間が SUB_FAR を超える位置は探さない）
                far = SUB_FAR + math.hypot((p[2][2] + sw) / 2, (p[2][3] + sh) / 2) + 1e-6
                got = nearest_free(xs, ys, sw, sh, lm, obs, M.GAP, limit=far if spot is None else min(far, spot[0]),
                                   ok=lambda bx, by, sw=sw, sh=sh: ok((bx, by, sw, sh)) and attached((bx, by, sw, sh)))
                if got is not None:
                    spot = got
            spot = spot[1] if spot else None
        if spot is None:
            report.append(f"✗ ハブ「{p[0].get('name')}」の sub を札の近くに置く隙間がありません（sub を短くする。"
                          "解消しなければ、そのハブの points を簡潔にする）")
            continue
        p[5] = (spot, ps)


def callout_paras(it, pt, color, sources):
    """吹き出しの段落。見出しの行（label・text・出典）と、points の箇条書き（・で字下げ）。em: true なら太字。"""
    head = {"runs": M.item_runs(it, pt, color, sources), "pt": pt}
    head["u"] = M.head_underline(it, 0, head["runs"], sources)
    pts = it.get("points") or []
    if pts:
        head["after"] = pt * 0.2
    hang = M._w("・", False) * pt
    em = bool(it.get("em"))
    return [head] + [{"runs": [("・", pt, False, color)] + M.emph_runs(x, pt, em), "pt": pt, "hang": hang}
                     for x in pts]


# ---------- 要旨の行 ----------

def draw_tagline(slide, t, x, y, w, pt):
    """要旨の行: 資料全体の要旨の一文（左端の「要旨」の札は draw_summary() が描く）。"""
    big = pt + 4
    tp = [{"runs": M.emph_runs(t.get("text", ""), big, True, M.NAVY), "pt": big}]
    h = M.paras_height(tp, w - 2 * M.PAD) + M.PAD * 1.2
    M.write_paras(M.box(slide, x, y, w, h), tp, anchor=MSO_ANCHOR.MIDDLE)
    return h


def draw_summary(slide, spec, x, y, w, pt, report) -> float:
    """要旨のくくり: 上の帯（式）と要旨の行（一文）を上下に並べ、左端の縦長の「要旨」の札（tagline の label で
    変えられる）で 2 段をくくる。どちらか一方だけでもくくる。描画した高さ（下の隙間を含む）を返す。"""
    tg = spec.get("tagline") or {}
    if tg.get("note"):
        report.append("? 要旨の行の note は描画しません（要旨は上の帯と一文で示す）")
    has_top = bool(spec.get("formula")) and str(spec["formula"].get("type", "product")) != "none"
    if not (has_top or tg.get("text")):
        if spec.get("formula"):
            B.top(spec["formula"], w, pt, report)            # type の誤りの報告だけ
        return 0.0
    head = str(tg.get("label") or "要旨")
    head_w = B.title_width(head, pt)                          # 下の帯の見出しと同じ幅・同じ左端
    hx = x + M.GAP
    ix = hx + head_w + M.GAP
    iw = x + w - ix                                           # 札の右の幅
    y0 = y
    if has_top:
        fh, fdraw = B.top(spec["formula"], iw, pt, report)
        if fdraw:
            fdraw(slide, ix, y)
            y += fh + M.GAP
    if tg.get("text"):
        y += draw_tagline(slide, tg, ix, y, iw, pt) + M.GAP
    hd = rounded(M.box(slide, hx, y0, head_w, y - M.GAP - y0, fill=M.NAVY), 0.15)
    hd.text_frame.margin_left = hd.text_frame.margin_right = Pt(0)
    M.write_paras(hd, [{"runs": [(head, pt + 2, True, "FFFFFF")], "pt": pt + 2}], anchor=MSO_ANCHOR.MIDDLE,
                  align=PP_ALIGN.CENTER)
    return y - y0


# ---------- 絵の面 ----------

def draw_canvas(slide, spec, x, y, w, h, pt, report, fig_dir: Path):
    hubs = spec.get("hubs") or []
    if not hubs:
        report.append("✗ hubs がありません（picture は手順 3P で center・formula・hubs を書く。"
                      "一覧のまま描画するなら layout: columns）")
        return
    if len(hubs) > 8:
        report.append(f"✗ ハブが {len(hubs)} 個あります（8 個まで。統合してください）")
        hubs = hubs[:8]
    cells = hub_cells(hubs, spec.get("arrange"), report)
    # 色はテーマの色からサイクルを回す。arrange で既定と異なる配置にしたら、YAML の順ではなく左上から時計回りの
    # 順に回す（隣り合うハブの色相が離れるように）
    order = list(range(len(hubs))) if cells == list(USE[len(hubs)]) else \
        sorted(range(len(hubs)), key=lambda i: RING.index(cells[i]))
    hub_colors = [None] * len(hubs)
    for i, color in zip(order, M.cycle_colors(spec, [hubs[i] for i in order])):
        hub_colors[i] = color
    oval = spec.get("callout", "frame") == "oval"     # 吹き出しの形。frame（既定。白地に色の枠）| oval（枠なし・淡い色の楕円）
    fig_specs = {str(f.get("id")): f for f in spec.get("figures") or []}
    cap_pt = float(spec.get("caption_pt", 4))    # 図のキャプションの文字の大きさ
    g = M.GAP * 1.5
    cw, ch = (w - 2 * g) / 3, (h - 2 * g) / 3
    rect = lambda r, c: (x + c * (cw + g), y + r * (ch + g), cw, ch)

    # 中心
    cx0, cy0, _, _ = rect(1, 1)
    center = spec.get("center") or {}
    c_big = pt + 10
    cps = [{"runs": M.emph_runs(center.get("text", ""), c_big, True, M.NAVY), "pt": c_big}]
    if center.get("sub"):
        cps.append({"runs": M.emph_runs(center["sub"], pt + 1, color="404040"), "pt": pt + 1})
    c_w = min(cw * 0.78, max(text_w(p["runs"]) for p in cps) + 6 * M.PAD)   # 文字に合わせる
    c_h = M.paras_height(cps, c_w - 2 * M.PAD) + M.PAD * 2
    c_rect = (cx0 + (cw - c_w) / 2, cy0 + (ch - c_h) / 2, c_w, c_h)
    c_mid = (c_rect[0] + c_w / 2, c_rect[1] + c_h / 2)

    # 1) 淡い領域（背景）
    if not oval:     # oval では楕円の色で分類がわかるので、背景の楕円（全体・マスごと）は描画しない
        glow = M.box(slide, x + w * 0.12, y + h * 0.10, w * 0.76, h * 0.80, fill=tint(M.accent(spec), 0.85),
                     shape=MSO_SHAPE.OVAL)
        set_alpha(glow, 0.55)
    plan = []
    for i, hub in enumerate(hubs):
        r, c = cells[i]
        cx, cy, _, _ = rect(r, c)
        color = hub_colors[i]
        if not oval:
            blob = M.box(slide, cx - g * 0.3, cy - g * 0.3, cw + g * 0.6, ch + g * 0.6, fill=tint(color, 0.80),
                         shape=MSO_SHAPE.OVAL)
            set_alpha(blob, 0.45)
        plan.append((hub, color, r, c, (cx, cy, cw, ch)))

    # 2) ハブの札と図の位置を決める（図はマスの外寄りの角。札は中心寄りで、上下左右の中央のハブの札は中心の箱の
    #    すぐ外側、角のハブの札は中心の箱の角の近く。吹き出しは札より外側に広げる）
    hub_pt = pt + 2
    placed = []          # [hub, color, hub_rect, figs, callouts]
    dirs = []            # ハブから中心への向き (dr, dc)
    obstacles = [c_rect]
    for hub, color, r, c, cell in plan:
        cx, cy, cw_, ch_ = cell
        dr, dc = 1 - r, 1 - c                     # 中心への向き
        # 図は 1 枚（figure: id）か、縦に配置する複数枚（figure: [id, id]）。figures[] の caption を図の下に付記する
        ids = hub.get("figure")
        ids = [str(ids)] if isinstance(ids, str) else [str(i) for i in (ids or [])]
        k = float(spec.get("figure_size", 1.0))   # 図の大きさの倍率（項目が少なく余白が多いときに引き上げる）
        fw_max = min(cw_, cw_ * 0.42 * k)
        # 1 枚ならマスの高さの 62%。2 枚以上は、その 1.5 倍（マスの高さまで）を分割する
        fh_all = min(ch_, ch_ * 0.62 * k * (1.0 if len(ids) <= 1 else 1.5))
        fgap = M.GAP * 0.6
        fh_max = (fh_all - fgap * (len(ids) - 1)) / max(len(ids), 1)
        blocks = []
        for fid in ids:
            path = fig_dir / f"{fid}.png"
            if not path.exists():
                report.append(f"✗ ハブ「{hub.get('name')}」の図 {path.name} がありません（figures.py crop で切り出す。"
                              "図の無い配置で描画した）")
                continue
            from PIL import Image
            iw, ih = Image.open(path).size
            cap = (fig_specs.get(fid) or {}).get("caption")
            cap_ps = [{"runs": M.emph_runs(cap, cap_pt, False, "595959"), "pt": cap_pt}] if cap else None
            s_ = min(fw_max / iw, (fh_max - (M.pitch(cap_pt) if cap else 0.0)) / ih)
            fw, fh = iw * s_, ih * s_
            blocks.append((path, fw, fh, cap_ps, M.paras_height(cap_ps, fw) if cap_ps else 0.0))
        figs = []            # [(path, 図の矩形, キャプションの段落, キャプションの矩形)]
        if blocks:
            # 外側の角に配置する。辺のマス（上下・左右の中央）は、中央に配置すると吹き出しの
            # 配置場所が左右（上下）に分断されるので、外側の辺の端へ寄せる
            kx = (0.5 - 0.5 * dc) if dc else 1.0     # 上下の中央のマスは右端へ
            from_top = dr == 1                       # 上の段は上から下へ、ほかの段は下から上へ配置する
            total = sum(fh + chh for _, _, fh, _, chh in blocks) + fgap * (len(blocks) - 1)
            fy = cy if from_top else cy + ch_ - total
            for path, fw, fh, cap_ps, chh in blocks:
                fx = cx + (cw_ - fw) * kx
                figs.append((path, (fx, fy, fw, fh), cap_ps, (fx, fy + fh, fw, chh)))
                obstacles.append((fx, fy, fw, fh + chh))
                fy += fh + chh + fgap
        hp = [{"runs": M.emph_runs(hub.get("name", ""), hub_pt, True, "FFFFFF"), "pt": hub_pt}]
        hw = min(cw_ * 0.62, text_w(hp[0]["runs"]) + 4 * M.PAD)
        hh = M.paras_height(hp, hw - 2 * M.PAD) + M.PAD * 1.6
        hub_rect = (cx + (cw_ - hw) * (0.5 + 0.5 * dc), cy + (ch_ - hh) * (0.5 + 0.5 * dr), hw, hh)   # 中心寄り
        lg = M.GAP * 3                             # 中心の箱との間（中心と札を結ぶ線が見える長さ）
        if dc == 0 and dr:                         # 上下の中央: 中心の箱のすぐ上・下（札より外側の中心のマスも使える）
            hub_rect = (hub_rect[0], c_rect[1] - lg - hh if dr == 1 else c_rect[1] + c_rect[3] + lg, hw, hh)
        elif dr == 0 and dc:                       # 左右の中央: 中心の箱のすぐ左・右
            hub_rect = (c_rect[0] - lg - hw if dc == 1 else c_rect[0] + c_rect[2] + lg, c_mid[1] - hh / 2, hw, hh)
        obstacles.append(hub_rect)
        placed.append([hub, color, hub_rect, figs, [], None])   # サブタイトルは吹き出しを置いたあと（place_subs()）
        dirs.append((dr, dc))


    # 3) 吹き出しを配置する。各ハブの吹き出しは、そのハブの領域（マスの中心を母点とする重み付きのボロノイ図。
    #    中心のマスや空いたマスは隣のハブで分け合う）の中だけに、ハブに近い空き領域から順に配置する。
    #    領域を越えないので、同じ色の吹き出しはまとまり、ほかのハブの中に 1 つだけ紛れ込むことはない
    bw = (cw - M.GAP * 3) / 2
    widths = [bw, bw * 1.35, bw * 0.75, bw * 1.7, bw * 0.6, bw * 1.15, bw * 1.5, bw * 2.0]   # 箱の幅
    step_x, step_y = 1.5 * M.MM, 1.0 * M.MM
    queues = []
    item_of = {}                                     # id(段落の束) → 項目（報告で項目を示す）
    for p in placed:
        hub, color = p[0], p[1]
        q = []
        for it in hub.get("items") or []:
            ps = callout_paras(it, pt, color, spec.get("sources", "inline"))
            item_of[id(ps)] = it
            # 幅の異なる形を用意し、配置できるもののうちハブに最も近いものを選ぶ（すき間を埋めやすい）。
            # 各幅は、行数を変えずに中身に合わせて縮める（右に空白の残る箱を作らない）
            shapes = []
            for ww in widths:
                fw = fit_width(ps, ww)
                if all(abs(fw - s_[0]) > 0.01 for s_ in shapes):
                    shapes.append((fw, M.paras_height(ps, fw - 2 * M.PAD) + M.PAD * 1.2))
            q.append((ps, shapes))
        q.sort(key=lambda e: POS_ORDER[M.item_pos(item_of[id(e[0])])])   # 項目の pos の順（同じなら YAML の順）
        queues.append(q)
    cells_of = [cell for _, _, _, _, cell in plan]
    anchors = [(cell[0] + cell[2] / 2, cell[1] + cell[3] / 2) for cell in cells_of]
    rect = (x, y, w, h)
    fixed = list(obstacles)                          # 中心・札・図（吹き出しを配置する前の障害物）
    gap = M.GAP * 0.6

    lg = M.GAP * 3                                   # 中心の箱と札の間

    def place(weights, big_first=False, inner=frozenset()):
        """重み weights の領域で全ハブの吹き出しを配置し、(ハブごとの吹き出し, 配置できなかった数, 障害物, 札) を返す。
        吹き出しは、まず中心が自分の領域に入る位置に配置する。領域に空きが無ければ、最も近い部品
        （吹き出し・札・図）が自分のハブのものである位置に配置する（自分のまとまりに接する）。
        先に上下左右のハブの吹き出しを外枠の側から詰め、空いた所へ角のハブの札を中心の箱の角に向けて寄せてから、
        角のハブの吹き出しを置く。"""
        hs = regions(anchors, weights)
        bounds = []                                  # 領域の外接矩形（候補の座標を絞り込む）
        for k in range(len(anchors)):
            poly = clip(rect, hs[k]) or [(x, y), (x + w, y + h)]
            bounds.append((min(q[0] for q in poly), min(q[1] for q in poly),
                           max(q[0] for q in poly), max(q[1] for q in poly)))
        obs = list(fixed)
        labels = [p[2] for p in placed]
        owned = [(p[2], k) for k, p in enumerate(placed)] + \
                [(r, k) for k, p in enumerate(placed) for r, kind in fixed_parts(p) if kind != "札"]
        calls = [[] for _ in placed]
        miss = [0] * len(placed)
        todo = [sorted(q, key=lambda e: (POS_ORDER[M.item_pos(item_of[id(e[0])])], -e[1][0][0] * e[1][0][1]))
                if big_first else list(q) for q in queues]

        def foreign(i, bx, by, bw_, bh):
            """箱の中心が、ほかのハブのマス（隙間の半分まで含む）にあるか。"""
            mx, my = bx + bw_ / 2, by + bh / 2
            return any(cx - g / 2 <= mx <= cx + cw_ + g / 2 and cy - g / 2 <= my <= cy + ch_ + g / 2
                       for k, (cx, cy, cw_, ch_) in enumerate(cells_of) if k != i)

        def outward(i, bx, by, bw_, bh):
            """吹き出しの中心を、札より中心側に置かない（中心 → 札 → 吹き出しの順に、外枠へ向けて広げる）。"""
            dr, dc = dirs[i]
            hx, hy, hw, hh = labels[i]
            mx, my = bx + bw_ / 2, by + bh / 2
            return not ((dr == 1 and my > hy + hh) or (dr == -1 and my < hy)
                        or (dc == 1 and mx > hx + hw) or (dc == -1 and mx < hx))

        def apart(i, bx, by, bw_, bh):
            """ほかのハブの札のすぐ近くに置かない（その札の吹き出しに見えてしまう）。"""
            return not any(overlap((bx, by, bw_, bh), lb, APART_X, APART_Y) for k, lb in enumerate(labels) if k != i)

        def in_region(i, bx, by, bw_, bh):
            return (box_inside(hs[i], bx + bw_ / 2, by + bh / 2, 0, 0) and not foreign(i, bx, by, bw_, bh)
                    and outward(i, bx, by, bw_, bh) and apart(i, bx, by, bw_, bh))

        def beside_own(i, bx, by, bw_, bh):
            if foreign(i, bx, by, bw_, bh) or not outward(i, bx, by, bw_, bh) or not apart(i, bx, by, bw_, bh):
                return False
            near, who = None, set()
            for (ox, oy, ow, oh), k in owned:
                d = math.hypot(max(0.0, ox - bx - bw_, bx - ox - ow), max(0.0, oy - by - bh, by - oy - oh))
                if near is None or d < near - 0.01:
                    near, who = d, {k}
                elif d < near + 0.01:
                    who.add(k)
            return i in who

        def foreign_of(i):
            """ハブ i から見た、ほかのハブの部品 [(矩形, 楕円か)]（中心の箱を含む）と線 [(始点, 終点)]（中心と札、
            札と吹き出し）。clear() が使う。"""
            mid = lambda r: (r[0] + r[2] / 2, r[1] + r[3] / 2)
            parts, segs = [(c_rect, False)], []
            for k, p in enumerate(placed):
                if k == i:
                    continue
                ak = mid(labels[k])
                parts.append((labels[k], False))
                parts += [(r, False) for r, kind in fixed_parts(p) if kind != "札"]
                parts += [(sp, oval) for sp, _ in calls[k]]
                segs.append((c_mid, ak))
                segs += [(ak, mid(sp)) for sp, _ in calls[k]]
            return parts, segs

        def clear(i, bx, by, bw_, bh, foreign):
            """引き出し線を横切らない位置か: 自分の札からの線がほかのハブの部品（中心の箱を含む）を横切らず、
            箱がほかのハブの線を横切らない（cut_frac() が CROSS_MIN 未満）。foreign は foreign_of(i)。"""
            lb = labels[i]
            a = (lb[0] + lb[2] / 2, lb[1] + lb[3] / 2)
            m = (bx + bw_ / 2, by + bh / 2)
            box = (bx, by, bw_, bh)
            parts, segs = foreign
            return not (any(cut_frac(a, m, r, ell) >= CROSS_MIN for r, ell in parts)
                        or any(cut_frac(s0, s1, box, oval) >= CROSS_MIN for s0, s1 in segs))

        def corner_label(k):
            """角のハブ k の札を、中心の箱の角に向けて、空いている所まで斜めに寄せる（ほかの部品と重ならず、
            ほかのハブの吹き出しから APART だけ離れる所）。中心と札を結ぶ線がほかのハブの部品を横切らない所を
            優先し、無ければ横切る所にも寄せる（寄せないと、札が中心から離れたままになる）。"""
            dr, dc = dirs[k]
            hx0, hy0, hw, hh = labels[k]
            near = (c_rect[0] - lg - hw if dc == 1 else c_rect[0] + c_rect[2] + lg,
                    c_rect[1] - lg - hh if dr == 1 else c_rect[1] + c_rect[3] + lg)
            others = [o for o in obs if o != labels[k]]
            foreign_calls = [sp for j, cs in enumerate(calls) if j != k for sp, _ in cs]
            foreign_rects = [labels[j] for j in range(len(placed)) if j != k] + \
                            [r for j, p in enumerate(placed) if j != k for r, kind in fixed_parts(p) if kind != "札"]
            cands = []
            for j in range(11):                    # 中心の箱の角の近く（j=0）から元の位置（j=10）へ
                t = j / 10
                cand = (near[0] + (hx0 - near[0]) * t, near[1] + (hy0 - near[1]) * t, hw, hh)
                if not any(overlap(cand, o, M.GAP) for o in others) and \
                        not any(overlap(cand, sp, APART_X, APART_Y) for sp in foreign_calls):
                    cands.append(cand)
            crosses = lambda c: any(cut_frac(c_mid, (c[0] + hw / 2, c[1] + hh / 2), r, ell) >= CROSS_MIN
                                    for r, ell in [(sp, oval) for sp in foreign_calls] + [(r, False) for r in foreign_rects])
            cand = next((c for c in cands if not crosses(c)), cands[0] if cands else None)
            if cand is not None:
                obs[obs.index(labels[k])] = cand
                owned[k] = (cand, k)
                labels[k] = cand

        def place_one(i):
            ps, shapes = todo[i].pop(0)
            hr = labels[i]
            hub_mid = (hr[0] + hr[2] / 2, hr[1] + hr[3] / 2)
            dr, dc = dirs[i]
            pos = M.item_pos(item_of[id(ps)])
            # 外枠の側（マスの外側の辺。角のハブはマスの外寄りの角）から詰める: pos: outer の項目と、上下左右の
            # ハブの印の無い項目。札の近くから詰める: pos: inner の項目と、角のハブの印の無い項目（上下左右のハブでも、
            # 外枠の側から詰めて収まらなかったら）
            if pos == "outer" or (pos is None and not (dr and dc) and i not in inner):
                cx_, cy_, cw_, ch_ = cells_of[i]
                hub_mid = (hub_mid[0] if not dc else (cx_ if dc == 1 else cx_ + cw_),
                           hub_mid[1] if not dr else (cy_ if dr == 1 else cy_ + ch_))
            whole = (x, y, x + w, y + h)

            def search(rule, limit=None):
                """rule を満たす位置のうち、ハブに最も近いもの（全部の形の中で）。limit 以上の距離なら None。"""
                spot = None
                for test, (x0, y0, x1, y1) in ((in_region, bounds[i]), (beside_own, whole)):
                    for bw_, bh in shapes:
                        xs = {x + j * step_x for j in range(int((w - bw_) / step_x) + 1)} | {x + w - bw_}
                        ys = {y + j * step_y for j in range(int((h - bh) / step_y) + 1)} | {y + h - bh}
                        for o in obs:
                            xs |= {o[0] + o[2] + M.GAP, o[0] - M.GAP - bw_}
                            ys |= {o[1] + o[3] + M.GAP, o[1] - M.GAP - bh}
                        xs = [bx for bx in xs if x - 0.1 <= bx and bx + bw_ <= x + w + 0.1 and x0 <= bx + bw_ / 2 <= x1]
                        ys = [by for by in ys if y - 0.1 <= by and by + bh <= y + h + 0.1 and y0 <= by + bh / 2 <= y1]
                        # ハブに最も近い空き領域（それまでの形より近いときだけ採用する）
                        got = nearest_free(xs, ys, bw_, bh, hub_mid, obs, gap, spot[0] if spot is not None else limit,
                                           ok=lambda bx, by, bw_=bw_, bh=bh: test(i, bx, by, bw_, bh) and rule(bx, by, bw_, bh))
                        if got is not None:
                            spot = got
                    if spot is not None:
                        return spot
                return None

            spot = search(lambda *a: True)
            if spot is not None:
                foreign = foreign_of(i)
                if not clear(i, *spot[1], foreign):
                    # 引き出し線を横切るなら、横切らない位置を、最も近い位置の距離の CLEAR_FAR 倍まで探す（それより
                    # 遠くへは移さない。ハブから離れると、ほかのハブの吹き出しに見えてしまう）。無ければ横切る位置に
                    # 置く（配置できない吹き出しを増やさない。残った交差は描画の後に報告する）
                    spot = search(lambda *a: clear(i, *a, foreign), spot[0] * CLEAR_FAR + 1e-6) or spot
            if spot is None:
                miss[i] += 1
                return
            obs.append(spot[1])
            owned.append((spot[1], i))
            calls[i].append((spot[1], ps))

        # 配置する順序: 先に上下左右のハブ、次に角のハブ（札を寄せてから）。その中では、残りの吹き出しの面積が
        # 最も大きいハブから（項目の多いハブが、細分化される前の空き領域を確保できるように）。同じなら並び順
        remain = lambda q: sum(e[1][0][0] * e[1][0][1] for e in q)
        edge = [j for j, (dr, dc) in enumerate(dirs) if not (dr and dc)]
        corner = [j for j, (dr, dc) in enumerate(dirs) if dr and dc]
        for phase in (edge, corner):
            if phase is corner:
                for k in corner:
                    corner_label(k)
            while any(todo[j] for j in phase):
                i = max((j for j in phase if todo[j]), key=lambda j: (remain(todo[j]), -j))
                place_one(i)
        return calls, miss, obs, labels


    # 領域の面積は、ハブが必要とする面積（吹き出し・札・図）に比例させる。収まらないハブがあれば、
    # そのハブの必要量を引き上げて配置し直す（最大 6 回）。最も多く配置できた結果を採用する
    demand = []
    for k, p in enumerate(placed):
        need = sum((sh[0][0] + gap) * (sh[0][1] + gap) for _, sh in queues[k])
        need += sum((r[2] + gap) * (r[3] + gap) for r, _ in fixed_parts(p))
        demand.append(max(need, 1.0))
    best = None
    inner = set()                                # 外枠の側から詰めると収まらなかったハブ（札の近くから詰め直す）
    for attempt in range(8):
        wts = balance(anchors, rect, demand, c_rect)
        for big_first in (False, True):          # 項目の順（ハブに近い順）で、次に大きい吹き出しから
            got = place(wts, big_first, frozenset(inner))
            if best is None or sum(got[1]) < sum(best[1]):
                best = got
            if not any(got[1]):
                break
        if not any(best[1]) or (sum(best[1]) > 3 and attempt >= 2):   # 多く余るときは、配置し直しても収まらない
            break
        inner |= {i for i, m in enumerate(got[1]) if m}
        demand = [d * 1.2 if m else d for d, m in zip(demand, got[1])]
    calls, missing, obstacles, labels = best
    for p, c, lb in zip(placed, calls, labels):
        p[2], p[4] = lb, c
    for i in range(len(placed)):
        push_out(i, placed, dirs, c_rect, (x, y, w, h), oval)
    if not oval:
        align_stacks(placed, c_rect, (x, y, w, h))
    # サブタイトル: 角のハブ（線の上）から、次に上下左右のハブ（札の近く）
    subs = [(k, sub_paras(p[0]["sub"], pt, p[1]), all(dirs[k])) for k, p in enumerate(placed) if p[0].get("sub")]
    place_subs(sorted(subs, key=lambda e: not e[2]), placed, c_rect, (x, y, w, h), cw * 0.62, report)
    # 追加の図（どのハブの figure からも参照されていない図）を、吹き出しを置いたあとの隙間に入れる
    used = {str(v) for hb in hubs for v in ([hb["figure"]] if isinstance(hb.get("figure"), str) else hb.get("figure") or [])}
    extras = place_extras([f for f in spec.get("figures") or [] if str(f.get("id")) not in used], fig_dir, placed,
                          cells_of, c_rect, (x, y, w, h), cap_pt, report)
    obstacles = [c_rect] + [r for p in placed for r, _ in fixed_parts(p)] + \
                [sp for p in placed for sp, _ in p[4]] + [fig_rect(e) for e in extras]
    for p, m in zip(placed, missing):
        if m:
            report.append(f"✗ ハブ「{p[0].get('name')}」の吹き出しを {m} 個配置できません")
    cross = crossings(placed, c_rect, oval)
    for i, ps, j, kind in cross[:5]:
        a = str(placed[i][0].get("name"))
        b = str(placed[j][0].get("name")) if j >= 0 else ""
        # 直し方は、横切られた部品で変わる（札はハブの名前の長さで幅が決まり、吹き出しは項目の順序で位置が変わる）
        fix = {"札": f"「{b}」の name を短くして札を狭くする",
               "吹き出し": f"「{b}」の items の順序を変える。解消しなければ、その項目を簡潔にする",
               "図": "figure_size を下げて図を小さくする"}.get(kind, f"「{a}」の items の順序を変える")
        if ps is None:
            what = f"中心からハブ「{a}」の札への線"
        else:
            t = M.plain(item_of.get(id(ps), {}).get("text", ""))
            what = f"ハブ「{a}」の吹き出し「{t if len(t) <= 14 else t[:14] + '…'}」への線"
            if kind == "吹き出し":
                fix = f"「{a}」か「{b}」の items の順序を変える。解消しなければ、その項目を簡潔にする"
        report.append(f"✗ {what}が、{'中心の箱' if j < 0 else f'ハブ「{b}」の{kind}'}を横切ります（{fix}）")
    if len(cross) > 5:
        report.append(f"✗ ほかに {len(cross) - 5} 本の線が、ほかのハブの部品を横切ります")
    if any(missing):
        report.append("  → 次の順に簡潔にする（項目の削除・文字の縮小はしない）: "
                      "① 上の帯の sub・要旨の行・下の帯が 2 行なら目安まで（絵の面積が増える）"
                      " ② そのハブの points（重複する語を削る、2 行を 1 行に）・src"
                      " ③ 図を小さくする（余白を削って切り出し直す、figure_size を 0.85 程度まで下げる）")
    free = w * h - sum(o[2] * o[3] for o in obstacles)
    ratio = f"- 絵の面の {free / (w * h) * 100:.0f}% が余白です"
    if any(missing):                     # 配置できない吹き出しがあるのに余白がある（原因の手掛かり）
        if free > w * h * 0.25:
            report.append(ratio)
    elif free > w * h * 0.35:            # 対処が要るときだけ出力する（35% 以下は出力しない）
        report.append(ratio + "（まず材料から項目を追加する。それでも余れば figure_size: 1.25〜1.5 で図を拡大する）")

    # 3) 線（中心とハブ、ハブと吹き出し）
    for hub, color, hr, figs, callouts, _ in placed:
        mid = (hr[0] + hr[2] / 2, hr[1] + hr[3] / 2)
        line(slide, c_mid[0], c_mid[1], mid[0], mid[1], tint(color, 0.35), width=3.0)
        for (bx, by, bw, bh), _ in callouts:
            line(slide, mid[0], mid[1], bx + bw / 2, by + bh / 2, tint(color, 0.25), width=0.75)

    # 4) 図・吹き出し・札・中心
    if oval:     # 楕円を先にすべて描画し、文字はすべてその上に置く（楕円どうしは重なってよい。文字の箱は重ならない）
        for hub, color, hr, figs, callouts, _ in placed:
            for (bx, by, bw, bh), ps in callouts:
                mx, my = bx + bw / 2, by + bh / 2
                em = bool(item_of.get(id(ps), {}).get("em"))
                ex0, ex1 = max(x, mx - bw * OVAL_K / 2), min(x + w, mx + bw * OVAL_K / 2)   # 絵の面からはみ出さない
                ey0, ey1 = max(y, my - bh * OVAL_K / 2), min(y + h, my + bh * OVAL_K / 2)
                M.box(slide, ex0, ey0, ex1 - ex0, ey1 - ey0, fill=tint(color, EM_OVAL_TINT if em else OVAL_TINT),
                      shape=MSO_SHAPE.OVAL)
    for path, (fx, fy, fw, fh), cap_ps, crect in [f for p in placed for f in p[3]] + extras:
        pic = slide.shapes.add_picture(str(path), Pt(fx), Pt(fy), Pt(fw), Pt(fh))
        if not has_alpha(path):                      # 透過のある画像（白地図など）には枠線を付けない
            pic.line.color.rgb = M._rgb("BFBFBF")
            pic.line.width = Pt(0.5)
        if cap_ps:
            capb = M.box(slide, *crect)
            tf = capb.text_frame
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Pt(0)
            M.write_paras(capb, cap_ps, align=PP_ALIGN.CENTER)
    for hub, color, hr, figs, callouts, cap in placed:
        for (bx, by, bw, bh), ps in callouts:
            if oval:     # 枠も塗りもない文字の箱（楕円の上）
                M.write_paras(M.box(slide, bx, by, bw, bh), ps)
            else:        # 白地にハブの色の枠（強調する項目は太い枠）
                lw = EM_LINE if item_of.get(id(ps), {}).get("em") else 0.75
                b = rounded(M.box(slide, bx, by, bw, bh, fill="FFFFFF", line=color, line_w=lw), 0.18)
                M.write_paras(b, ps)
        if cap:      # サブタイトル: 淡いハブの色の箱（吹き出しの枠とも札の塗りとも見分ける）
            M.write_paras(rounded(M.box(slide, *cap[0], fill=tint(color, SUB_TINT)), 0.3), cap[1])
        hb = rounded(M.box(slide, *hr, fill=color, line="FFFFFF", line_w=1.25), 0.5)
        M.write_paras(hb, [{"runs": M.emph_runs(hub.get("name", ""), hub_pt, True, "FFFFFF"), "pt": hub_pt}],
                      anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
    cb = rounded(M.box(slide, *c_rect, fill="FFFFFF", line=M.NAVY, line_w=2.5), 0.3)
    M.write_paras(cb, cps, anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)


def draw(slide, spec, x, y, w, bottom, pt, report, fig_dir: Path):
    """タイトル帯より下・footer より上（y〜bottom）を描画する。"""
    B.set_theme(spec)                                # 上下の帯の色（テーマの色）
    y += draw_summary(slide, spec, x, y, w, pt, report)
    if spec.get("band"):
        bh, bdraw = B.bottom(spec["band"], w, pt, report)
        if bdraw:
            bdraw(slide, x, bottom - bh)
            bottom -= bh + M.GAP
    if bottom - y < 60 * M.MM:
        report.append(f"✗ 絵の面が {(bottom - y) / M.MM:.0f}mm しかありません（上の帯・要旨の行・下の帯を目安まで短縮する）")
    draw_canvas(slide, spec, x, y, w, bottom - y, pt, report, fig_dir)
