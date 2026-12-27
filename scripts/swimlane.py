#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["python-pptx>=1.0.2", "pyyaml>=6.0"]
# ///
"""業務フロー（スイムレーン）を YAML 定義から PowerPoint に描画する。

使い方:
    uv run swimlane.py <spec.yaml> -o <out.pptx> [--template <base.pptx>] [--strict]
    python swimlane.py <spec.yaml> -o <out.pptx>   # uv がない環境（python-pptx と PyYAML を入れておく）

記法（BPMN の考え方を、スイムレーン図向けに簡略化したもの）:
- 作業: manual（手作業）/ sysop（人がシステムを操作）/ auto（システムの自動処理）
- システム: db（データベース）/ app（業務アプリ・画面）/ file（ファイル保管）
- 線: 業務の流れ（黒）/ データの参照・更新（灰、CRUD を明記）/ システム間連携（青）
- 凡例は使った記号だけを自動で描く。crud_matrix: true で CRUD マトリクスのスライドも出す

人が後で直しやすいように、PowerPoint の標準部品だけで描く:
- ヘッダとレーン枠は「表」。行の追加・列幅の変更が通常の表操作でできる
- 矢印はコネクタを図形の接続点に結合する。図形を動かすと線が付いてくる
- すべての図形に名前を付ける（[ホーム]→[選択]→[オブジェクトの選択と表示] で探せる）
- 画像化しない。フォントは全テキストに明示する

生成後に配置と記法を検査し、問題を警告として出す。
"""
from __future__ import annotations

import argparse
import math
import os
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path

import yaml
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

EMU_PER_IN = 914400
TABLE_STYLE_NONE = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # 「スタイルなし、表のグリッドなし」


def emu(v: float) -> Emu:
    return Emu(int(round(v * EMU_PER_IN)))


# ---------------------------------------------------------------- スタイル既定値
DEFAULT_STYLE = {
    "font": "Meiryo UI",
    "slide_w": 13.333,
    "slide_h": 7.5,
    "margin_x": 0.25,
    "margin_top": 0.3,
    "margin_bottom": 0.25,
    "legend_h": 0.24,        # 凡例の帯の高さ（legend: false なら使わない）
    "header_row_h": 0.28,
    "lane_label_w": 0.85,
    "label_fill": "E7E6E6",
    "header_label_fill": "FFFFFF",  # ヘッダ表の項目名セルの塗り
    "body_fill": "F7F7F7",
    "grid_line": "595959",
    "line": "000000",        # 業務の流れ
    "data_line": "7F7F7F",   # データの参照・更新
    "integration_line": "2E75B6",  # システム間連携
    "system_color": "2E75B6",
    "accent": "E00000",
    "note_fill": "FDE9E7",
    "fill_manual": "FFFFFF",
    "fill_sysop": "DDEBF7",
    "fill_auto": "E2F0D9",
    "fill_terminal": "F2F2F2",
    "node_font_pt": 8,
    "decision_font_pt": 6,
    "small_font_pt": 7,      # 帳票・結合子・開始/終了・システム
    "tag_font_pt": 6,
    "badge_font_pt": 6,
    "header_font_pt": 9,
    "lane_font_pt": 10,
    "edge_label_pt": 7,
    "legend_font_pt": 7,
    "node_bold": True,
    "auto_col_step": 2.8,    # col 省略時の間隔
    "auto_col_first": 1.4,   # col 省略時の最初の位置
}

# 旧い type 名の読み替え（以前の YAML をそのまま使えるように）
ALIASES = {"process": "manual", "system": "db"}
TASKS = {"manual", "sysop", "auto"}
STORES = {"db", "app", "file"}
SYSTEM_SIDE = STORES | {"auto"}

# 図形ごとの既定サイズ（インチ）
NODE_SIZES = {
    "start": (0.64, 0.30),
    "end": (0.64, 0.30),
    "manual": (0.66, 0.38),
    "sysop": (0.66, 0.38),
    "auto": (0.8, 0.38),
    "decision": (0.9, 0.54),
    "document": (0.52, 0.32),
    "db": (0.66, 0.36),
    "app": (0.64, 0.32),
    "file": (0.9, 0.32),
    "connector": (0.22, 0.22),
    "offpage": (0.5, 0.36),
    "timer": (0.62, 0.34),
    "tag": (0.42, 0.15),
}
SHAPE_TYPES = {
    "start": MSO_SHAPE.FLOWCHART_TERMINATOR,
    "end": MSO_SHAPE.FLOWCHART_TERMINATOR,
    "manual": MSO_SHAPE.RECTANGLE,
    "sysop": MSO_SHAPE.RECTANGLE,
    "auto": MSO_SHAPE.FLOWCHART_PREDEFINED_PROCESS,
    "decision": MSO_SHAPE.FLOWCHART_DECISION,
    "document": MSO_SHAPE.FLOWCHART_DOCUMENT,
    "db": MSO_SHAPE.FLOWCHART_MAGNETIC_DISK,
    "app": MSO_SHAPE.ROUNDED_RECTANGLE,
    "file": MSO_SHAPE.FLOWCHART_STORED_DATA,
    "connector": MSO_SHAPE.FLOWCHART_CONNECTOR,
    "offpage": MSO_SHAPE.FLOWCHART_OFFPAGE_CONNECTOR,
    "timer": MSO_SHAPE.FLOWCHART_CONNECTOR,  # 二重線の楕円（BPMN のタイマー開始に相当）
    "tag": MSO_SHAPE.RECTANGLE,
}
KIND_JA = {"start": "開始", "end": "終了", "manual": "手作業", "sysop": "端末操作",
           "auto": "自動処理", "decision": "判断", "document": "帳票", "db": "DB",
           "app": "アプリ", "file": "ファイル", "connector": "結合子", "tag": "タグ",
           "offpage": "別ページ", "timer": "定期起動"}
# 接続点の番号（プリセット図形の cxnLst の並び）
SITES_RECT4 = {"top": 0, "left": 1, "bottom": 2, "right": 3}
SITES_CIRCLE8 = {"top": 0, "left": 2, "bottom": 4, "right": 6}
SITE_TABLE = {k: SITES_RECT4 for k in NODE_SIZES}
SITE_TABLE.update({"connector": SITES_CIRCLE8, "timer": SITES_CIRCLE8, "note": SITES_RECT4})
DIRS = {"top": (0, -1), "bottom": (0, 1), "left": (-1, 0), "right": (1, 0)}

# 文字を置ける範囲（図形の幅・高さに対する比）。はみ出し検査に使う
# 業務の流れの矢印: 矢じりの手前に最低限ほしい線の長さ（インチ）と、分岐ラベルを置く線の長さ
MIN_ARROW_LEG = 0.18
MIN_LABEL_LEG = 0.28

TEXT_AREA = {"decision": (0.5, 0.5), "db": (0.95, 0.65), "document": (0.95, 0.8),
             "start": (0.85, 0.95), "end": (0.85, 0.95), "connector": (0.8, 0.8),
             "offpage": (0.9, 0.7), "timer": (0.75, 0.8),
             "auto": (0.75, 0.95), "file": (0.66, 0.95), "app": (0.9, 0.9)}
# システムの図形にしてはいけない「メール」の名前（受け渡しの手段で、データの置き場ではない）
MAIL_WORDS = re.compile(r"^(?:メール|電子メール|e-?mail|mail|Outlook|Gmail|メーラー)$", re.I)
CRUD_ORDER = "CRUD"
CRUD_JA = {"C": "登録", "R": "参照", "U": "更新", "D": "削除"}


class SpecError(Exception):
    pass


class SpecLoader(yaml.SafeLoader):
    """YAML 1.1 の yes/no/on/off を真偽値にしない読み込み。
    id に off（別ページ）や no を使うと false になり、落ちたり線がつながらなかったりするため。
    真偽値は true / false だけ。"""


SpecLoader.yaml_implicit_resolvers = {
    k: [(tag, rx) for tag, rx in v if tag != "tag:yaml.org,2002:bool"]
    for k, v in yaml.SafeLoader.yaml_implicit_resolvers.items()
}
SpecLoader.add_implicit_resolver(
    "tag:yaml.org,2002:bool", re.compile(r"^(?:true|True|TRUE|false|False|FALSE)$"), list("tTfF"))


def norm_type(n) -> str:
    t = n.get("type", "manual")
    return ALIASES.get(t, t)


def norm_crud(v) -> str:
    s = str(v or "").upper()
    bad = [c for c in s if c not in CRUD_ORDER]
    if bad:
        raise SpecError(f"crud に使えるのは C/R/U/D だけ: '{v}'")
    return "".join(c for c in CRUD_ORDER if c in s)


def edge_kind(e) -> str:
    if e.get("crud") is not None or e.get("data"):
        return "data"
    return e.get("kind", "flow")


# ---------------------------------------------------------------- 配置計算
@dataclass
class Box:
    id: str
    cx: float
    cy: float
    w: float
    h: float
    kind: str
    shape_id: int = 0
    attach: str | None = None
    lane: str | None = None

    @property
    def left(self):
        return self.cx - self.w / 2

    @property
    def right(self):
        return self.cx + self.w / 2

    @property
    def top(self):
        return self.cy - self.h / 2

    @property
    def bottom(self):
        return self.cy + self.h / 2

    def port(self, side: str, offset: float = 0.0):
        dx, dy = DIRS[side]
        x = self.cx + dx * self.w / 2
        y = self.cy + dy * self.h / 2
        if dx != 0:
            y += offset
        else:
            x += offset
        return (x, y)


@dataclass
class Layout:
    st: dict
    lanes: list
    phases: list
    legend: bool = True
    header_rows: int = 2
    lane_top: dict = field(default_factory=dict)
    lane_h: dict = field(default_factory=dict)
    phase_x: list = field(default_factory=list)
    unit: float = 0.0

    def build(self):
        st = self.st
        self.header_top = st["margin_top"]
        # ヘッダ表の行数は可変（0 ならヘッダ表なしで、その分レーンが広がる）
        self.phase_row_top = self.header_top + self.header_rows * st["header_row_h"]
        self.body_top = self.phase_row_top + st["header_row_h"]
        self.body_bottom = st["slide_h"] - st["margin_bottom"] - \
            (st["legend_h"] if self.legend else 0)
        self.left = st["margin_x"]
        self.right = st["slide_w"] - st["margin_x"]
        self.body_left = self.left + st["lane_label_w"]

        total_w = sum(float(l.get("weight", 1)) for l in self.lanes)
        lane_unit = (self.body_bottom - self.body_top) / total_w
        y = self.body_top
        for lane in self.lanes:
            h = lane_unit * float(lane.get("weight", 1))
            self.lane_top[lane["id"]] = y
            self.lane_h[lane["id"]] = h
            y += h

        total_cols = sum(float(p["cols"]) for p in self.phases)
        self.unit = (self.right - self.body_left) / total_cols
        x = self.body_left
        for p in self.phases:
            self.phase_x.append(x)
            x += float(p["cols"]) * self.unit
        self.phase_x.append(x)
        return self

    def phase_index(self, ref) -> int:
        if isinstance(ref, int):
            if not 1 <= ref <= len(self.phases):
                raise SpecError(f"phase {ref} は存在しない（1〜{len(self.phases)}）")
            return ref - 1
        for i, p in enumerate(self.phases):
            if p.get("id") == ref or p["name"] == ref:
                return i
        raise SpecError(f"phase '{ref}' が見つからない")

    def x_of(self, phase, col) -> float:
        return self.phase_x[self.phase_index(phase)] + float(col) * self.unit

    def y_of(self, lane_id, dy=0.0) -> float:
        if lane_id not in self.lane_top:
            raise SpecError(f"lane '{lane_id}' が見つからない")
        h = self.lane_h[lane_id]
        return self.lane_top[lane_id] + h / 2 + float(dy) * h


def resolve_auto_layout(page, st):
    """col を省略したノードに位置を振り、cols を省略したフェーズの幅を決める。

    - `with: <id>` は、その図形と同じフェーズ・同じ列に置く（システムを作業の真下に置くなど）
    - col も with もないノードは、同じフェーズで直前に置いたノードの col + auto_col_step
    """
    nodes = page.get("nodes", [])
    by_id = {}
    last_col: dict = {}
    for n in nodes:
        if "attach" in n:
            continue
        if "with" in n:
            ref = by_id.get(n["with"])
            if ref is None:
                raise SpecError(f"with 先 '{n['with']}' は先に定義する（{n['id']}）")
            n.setdefault("phase", ref["phase"])
            n.setdefault("col", ref["col"])
        if "phase" not in n:
            raise SpecError(f"phase がない: {n.get('id')}")
        key = n["phase"]
        if "col" not in n:
            n["col"] = (last_col[key] + st["auto_col_step"]) if key in last_col \
                else st["auto_col_first"]
        if "with" not in n:
            last_col[key] = float(n["col"])
        by_id[n["id"]] = n
    for i, p in enumerate(page["phases"]):
        if "cols" not in p:
            cols = [float(n["col"]) for n in nodes if "col" in n and
                    (n["phase"] == i + 1 or n["phase"] == p["name"] or n["phase"] == p.get("id"))]
            p["cols"] = (max(cols) + 1.6) if cols else 4


# ---------------------------------------------------------------- 間隔の自動調整
# 自動調整の間隔は、検査のしきい値（MIN_ARROW_LEG など）に余白を足して _auto_space_try の中で決める
_DEBUG_SPACE = bool(os.environ.get("SWIMLANE_DEBUG"))


AUTO_SIZE_MAX_W = 1.4  # 文字に合わせて広げる幅の上限（インチ）


def attach_offset(host_w, w, h):
    """添付の帳票を親図形の右下の角に付けるときの、親の右下の角から帳票の中心までのずれ (dx, dy)。
    親の文字は図形の下端近くまで来ることがあるので、上下の重なりは角の線がつながる程度にとどめ、
    左右も親の幅の 1/4 までしか食い込ませない（帳票が親の文字を隠さないように）。"""
    ov = min(0.4 * w, 0.25 * host_w)
    return w / 2 - ov, h / 2 - 0.02


def node_size(n, st):
    """図形の大きさ。w / h を書いていなければ、既定の大きさを基本に、文字が収まるまで広げる。"""
    kind = norm_type(n)
    w0, h0 = NODE_SIZES[kind]
    w, h = float(n.get("w", w0)), float(n.get("h", h0))
    text = n.get("text", "")
    if text and kind not in ("tag", "connector"):
        pt = n.get("font_pt", node_font(kind, st))
        tw, th = _text_size(text, pt)
        fx, fy = TEXT_AREA.get(kind, (0.95, 0.95))
        if "w" not in n:
            w = min(max(w, (tw + 0.04) / fx), max(w, AUTO_SIZE_MAX_W))
        if "h" not in n:
            h = max(h, (th + 0.02) / fy)
    return round(w, 3), round(h, 3)


def _auto_dy(page, st, lanes, legend_on, n_header_rows):
    """同じレーンの中で上下につながる2つの図形が近すぎるとき、レーンの中で上下に離す。"""
    L = Layout(st, lanes, page["phases"], legend=legend_on, header_rows=n_header_rows).build()
    lane_by_id = {l["id"]: l for l in lanes}
    by_id = {n["id"]: n for n in page["nodes"] if "attach" not in n}

    def dy_of(n):
        return float(n.get("dy", lane_by_id[n["lane"]].get("node_dy", 0)))

    for e in page.get("edges", []):
        if edge_kind(e) != "flow" or "ports" not in e or e.get("via"):
            continue
        a, b = by_id.get(e["from"]), by_id.get(e["to"])
        if a is None or b is None:
            continue
        fp, tp = e["ports"].split("-")
        if {fp, tp} != {"top", "bottom"}:
            continue
        gap = (MIN_LABEL_LEG if e.get("label") else MIN_ARROW_LEG) + 0.03
        upper, lower = (a, b) if fp == "bottom" else (b, a)
        hu, hl = node_size(upper, st)[1], node_size(lower, st)[1]
        yu = L.y_of(upper["lane"], dy_of(upper))
        yl = L.y_of(lower["lane"], dy_of(lower))
        cur = (yl - yu) - (hu + hl) / 2
        if abs(L.x_of(a["phase"], a["col"]) - L.x_of(b["phase"], b["col"])) > 0.02:
            gap = 2 * gap  # 中央で折れるので、前後の両方に長さが要る
        if cur >= gap:
            continue
        lack = gap - cur

        def row_of(n):
            # 同じレーン・同じ高さに並ぶ図形（横の線でつながる行）は一緒に動かす
            return [m for m in by_id.values() if m["lane"] == n["lane"]
                    and abs(dy_of(m) - dy_of(n)) < 1e-6]

        # まず下側を下げ、足りなければ上側の行を上げる（レーンの外には出さない）
        for n, h, sign in ((lower, hl, 1), (upper, hu, -1)):
            if lack <= 0:
                break
            lh = L.lane_h[n["lane"]]
            if sign > 0:
                room = (0.5 - (h / 2 + 0.03) / lh - dy_of(n)) * lh
            else:
                room = (dy_of(n) + 0.5 - (h / 2 + 0.03) / lh) * lh
            move = min(lack, max(0.0, room))
            if move <= 0:
                continue
            for m in row_of(n):
                m["dy"] = round(dy_of(m) + sign * move / lh, 4)
            lack -= move


def auto_space(page, st, lanes, legend_on, n_header_rows):
    """図形の間隔を自動で確保する。まず検査の下限より少し広い間隔で解き、
    横幅に収まらなければ下限ぎりぎりの間隔で解き直す。戻り値は _auto_space_try と同じ。"""
    if page.get("auto_space") is False:
        return 0
    _auto_dy(page, st, lanes, legend_on, n_header_rows)
    # deco: 2=バッジと線の文字の幅も込み、1=バッジだけ込み、0=図形だけ。
    # 余白多め・全部込み → 余白ぎりぎり・全部込み → 線の文字を外す → バッジも外す、の順に試す
    for slack, deco in ((0.04, 2), (0.01, 2), (0.01, 1), (0.01, 0)):
        if _auto_space_try(page, st, lanes, legend_on, n_header_rows, slack, False, deco) is not None:
            return _auto_space_try(page, st, lanes, legend_on, n_header_rows, slack, True, deco)
    return None


def _auto_space_try(page, st, lanes, legend_on, n_header_rows, slack, apply, deco=2):
    """図形の間が狭すぎる箇所を広げ、詰められるところは詰めて、横幅に収める。

    YAML の phase / col は「並び順と大まかな位置」として扱う。図形の大きさ（インチ）から
    必要な間隔を求め、左から順に「前の図形から必要なだけ右へ」置き直す（最長路）。
    同じ phase・col の図形（with で縦にそろえたもの）は同じ列のまま動く。
    全体が横幅を超えるときは、元の位置を左へ一様に縮めてから置き直す（二分探索）。
    最後に、求めた位置をフェーズの cols と各図形の col に書き戻す。
    戻り値: 位置を変えた列の数。横に収まらないときは None。
    """
    AUTO_GAP = MIN_ARROW_LEG + slack
    AUTO_LABEL_GAP = MIN_LABEL_LEG + slack
    AUTO_DATA_GAP = MIN_ARROW_LEG + 0.12 + slack
    AUTO_PLAIN_GAP = 0.06 + slack
    AUTO_EDGE_MARGIN = 0.03 + slack / 2
    CLEAR = 0.05 + slack
    phases = page["phases"]
    L = Layout(st, lanes, phases, legend=legend_on, header_rows=n_header_rows).build()
    lane_by_id = {l["id"]: l for l in lanes}
    nodes = [n for n in page["nodes"] if "attach" not in n]
    by_id = {n["id"]: n for n in nodes}
    docs = [n for n in page["nodes"] if "attach" in n and n["attach"] in by_id]
    edges = [e for e in page.get("edges", []) if e.get("from") in by_id and e.get("to") in by_id]
    P = len(phases)

    # --- 列（グループ）: 同じ phase・col の図形は一緒に動く。via も列として扱う
    groups = {}   # key → {"x": 元の x, "phase": i}

    def gkey(pi, col):
        return (pi, round(float(col), 4))

    for n in nodes:
        pi = L.phase_index(n["phase"])
        groups.setdefault(gkey(pi, n["col"]), {"x": L.x_of(n["phase"], n["col"]), "phase": pi})
    via_edges = []
    for e in page.get("edges", []):
        v = e.get("via")
        if isinstance(v, dict) and "col" in v:
            pi = L.phase_index(v["phase"])
            groups.setdefault(gkey(pi, v["col"]), {"x": L.x_of(v["phase"], v["col"]), "phase": pi})
            via_edges.append(e)
    for i in range(P + 1):  # フェーズの境界（0 が左端、P が右端）
        groups[("B", i)] = {"x": L.phase_x[i], "phase": None}

    # --- 各図形の形（列からのずれ・幅・上下の範囲）
    item = {}
    for n in nodes:
        w, h = node_size(n, st)
        lane = lane_by_id.get(n.get("lane"))
        if lane is None:
            raise SpecError(f"lane '{n.get('lane')}' が見つからない（{n['id']}）")
        cy = L.y_of(n["lane"], n.get("dy", lane.get("node_dy", 0)))
        item[n["id"]] = {"g": gkey(L.phase_index(n["phase"]), n["col"]), "off": 0.0, "w": w,
                         "top": cy - h / 2, "bottom": cy + h / 2, "host": None}
    for d in docs:  # 帳票は親図形の右下に付く（描画と同じ位置）
        host = item[d["attach"]]
        w, h = node_size(dict(d, type=d.get("type", "document")), st)
        hw = host["w"]
        dx, dy = attach_offset(hw, w, h)
        cy = host["bottom"] + dy
        item[d["id"]] = {"g": host["g"], "off": host["off"] + hw / 2 + dx, "w": w,
                         "top": cy - h / 2, "bottom": cy + h / 2, "host": d["attach"]}

    # 図形の下に出る赤タグと、システム利用のバッジも、隣の図形とぶつからないよう幅に入れる
    # （描画の draw_node / draw_use_badges と同じ置き方）
    text_of = {n["id"]: n.get("short", n.get("text", n["id"])) for n in page["nodes"]}
    for n in (nodes if deco else []):
        it = item[n["id"]]
        y = it["bottom"] + 0.02
        tags = [str(t) for t in (n.get("tags") or [])]
        if tags:
            cols = int(n.get("tag_cols", 2 if len(tags) > 2 else 1))
            need = max(_text_size(t, st["tag_font_pt"])[0] for t in tags) + 0.08
            tw = float(n.get("tag_w", max(it["w"] + 0.12, need) if cols == 1 else max(0.56, need)))
            rows = math.ceil(len(tags) / cols)
            th = rows * (st["tag_font_pt"] / 72 * 1.25 + 0.04)
            item[f"{n['id']}:tags"] = {"g": it["g"], "off": 0.0, "w": tw * cols,
                                       "top": it["bottom"] + 0.03, "bottom": it["bottom"] + 0.03 + th,
                                       "host": n["id"]}
            y = it["bottom"] + 0.05 + th
        for i, u in enumerate(n.get("uses") or []):
            s = by_id.get(u["store"])
            if s is not None and u.get("line", True) and \
                    item[s["id"]]["g"] == it["g"] and item[s["id"]]["top"] > it["bottom"]:
                continue  # 真下のシステムへは線で結ぶ（バッジは出ない）
            label = text_of.get(u["store"], u["store"]).replace("\n", "")
            bw, bh = _text_size(f"{label}:{norm_crud(u.get('crud'))}", st["badge_font_pt"])
            bw += 0.1
            off = (0.05 + bw / 2) if n.get("badge_side") == "right" else -(0.05 + bw / 2)
            item[f"{n['id']}:use{i}"] = {"g": it["g"], "off": off, "w": bw, "top": y,
                                         "bottom": y + bh + 0.02, "host": n["id"]}
            y += bh + 0.03

    # --- 制約: x[v] - x[u] >= d
    cons = []

    def need_lr(a, b, gap):
        """図形 a の右端と b の左端の間を gap 以上あける。"""
        A, B = item[a], item[b]
        if A["g"] == B["g"]:
            return
        cons.append((A["g"], B["g"], gap + A["off"] + A["w"] / 2 - B["off"] + B["w"] / 2))

    def need_pt(u, ux, v, vx, gap):
        """点 u（列 u からのずれ ux）と点 v の間を gap 以上あける。"""
        if u != v:
            cons.append((u, v, gap + ux - vx))

    pair_gap = {}
    for e in edges:
        g = AUTO_LABEL_GAP if e.get("label") else (
            AUTO_DATA_GAP if edge_kind(e) == "data" and e.get("crud") else AUTO_GAP)
        if deco >= 2 and e.get("text") and edge_kind(e) in ("flow", "integration") \
                and "via" not in e:
            # 横並びの2つを結ぶ線に文字を添えるときは、文字が図形にかからない間隔をとる
            g = max(g, _text_size(e["text"], st["edge_label_pt"])[0] + 0.12)
        key = frozenset((e["from"], e["to"]))
        pair_gap[key] = max(pair_gap.get(key, 0), g)

    def cx0(i):  # 元の中心 x
        return groups[item[i]["g"]]["x"] + item[i]["off"]

    ids = sorted(item, key=cx0)
    for i, a in enumerate(ids):
        for b in ids[i + 1:]:
            A, B = item[a], item[b]
            if A["host"] == b or B["host"] == a or A["g"] == B["g"]:
                continue
            if A["bottom"] + 0.04 <= B["top"] or B["bottom"] + 0.04 <= A["top"]:
                continue  # 上下に離れている
            need_lr(a, b, pair_gap.get(frozenset((a, b)), AUTO_PLAIN_GAP))

    for e in edges:
        a, b = e["from"], e["to"]
        A, B = item[a], item[b]
        if "ports" in e:
            fp, tp = e["ports"].split("-")
        else:
            ba = Box(a, cx0(a), (A["top"] + A["bottom"]) / 2, A["w"], 0, "", 0, None, None)
            bb = Box(b, cx0(b), (B["top"] + B["bottom"]) / 2, B["w"], 0, "", 0, None, None)
            fp, tp = infer_ports(ba, bb)
        gap = pair_gap[frozenset((a, b))]
        v = e.get("via")
        if isinstance(v, dict) and "col" in v:
            vg = gkey(L.phase_index(v["phase"]), v["col"])
            if fp == "right":
                need_pt(A["g"], A["off"] + A["w"] / 2, vg, 0, gap if e.get("label") else AUTO_PLAIN_GAP)
            if tp == "left":
                need_pt(vg, 0, B["g"], B["off"] - B["w"] / 2, AUTO_GAP)
            continue
        if fp in ("top", "bottom") and tp == "left":
            need_pt(A["g"], A["off"], B["g"], B["off"] - B["w"] / 2, AUTO_GAP)
        elif fp in ("top", "bottom") and tp == "right":
            need_pt(B["g"], B["off"] + B["w"] / 2, A["g"], A["off"], AUTO_GAP)
        elif fp == "right" and tp in ("top", "bottom"):
            need_pt(A["g"], A["off"] + A["w"] / 2, B["g"], B["off"], gap)
        elif fp == "left" and tp in ("top", "bottom"):
            need_pt(B["g"], B["off"], A["g"], A["off"] - A["w"] / 2, gap)
        elif fp == "right" and tp == "left" and abs((A["top"] + A["bottom"]) - (B["top"] + B["bottom"])) / 2 > 0.05:
            # 中央で折れる線。折れの前後とも線が見える長さにする
            need_pt(A["g"], A["off"] + A["w"] / 2, B["g"], B["off"] - B["w"] / 2, gap + AUTO_GAP)

    # 縦に走る線が、途中の図形を突き抜けないようにする（線の左右どちらかへよける）
    vsegs = []  # (列, 列からのずれ, 上端, 下端, 両端の図形)
    for e in edges:
        a, b = e["from"], e["to"]
        A, B = item[a], item[b]
        fp, tp = (e["ports"].split("-") if "ports" in e else (None, None))
        ya, yb = (A["top"] + A["bottom"]) / 2, (B["top"] + B["bottom"]) / 2
        v = e.get("via")
        if isinstance(v, dict) and "col" in v:
            vsegs.append((gkey(L.phase_index(v["phase"]), v["col"]), 0.0,
                          min(ya, yb), max(ya, yb), {a, b}))
        elif isinstance(v, dict) and "lane" in v:
            # 縦→横→縦。縦の部分は折れる高さ（via）まで
            vy = L.y_of(v["lane"], v.get("dy", 0))
            vsegs.append((A["g"], A["off"], min(ya, vy), max(ya, vy), {a, b}))
            vsegs.append((B["g"], B["off"], min(yb, vy), max(yb, vy), {a, b}))
        elif fp in ("top", "bottom"):
            vsegs.append((A["g"], A["off"], min(ya, yb), max(ya, yb), {a, b}))
        elif tp in ("top", "bottom"):
            vsegs.append((B["g"], B["off"], min(ya, yb), max(ya, yb), {a, b}))
    for g, off, y0, y1, ends in vsegs:
        lx = groups[g]["x"] + off
        for i, it in item.items():
            if i in ends or it["host"] in ends or it["g"] == g:
                continue
            if it["bottom"] <= y0 + 0.01 or it["top"] >= y1 - 0.01:
                continue
            if cx0(i) < lx:
                need_pt(it["g"], it["off"] + it["w"] / 2, g, off, CLEAR)
            else:
                need_pt(g, off, it["g"], it["off"] - it["w"] / 2, CLEAR)

    # フェーズの境界の内側に収める
    for i, it in item.items():
        pi = groups[it["g"]]["phase"]
        need_pt(("B", pi), 0, it["g"], it["off"] - it["w"] / 2, AUTO_EDGE_MARGIN)
        need_pt(it["g"], it["off"] + it["w"] / 2, ("B", pi + 1), 0, AUTO_EDGE_MARGIN)
    for key, g in groups.items():
        if key[0] != "B" and not any(it["g"] == key for it in item.values()):  # via だけの列
            need_pt(("B", g["phase"]), 0, key, 0, AUTO_EDGE_MARGIN)
            need_pt(key, 0, ("B", g["phase"] + 1), 0, AUTO_EDGE_MARGIN)
    for i in range(P):
        need_pt(("B", i), 0, ("B", i + 1), 0, 0.3)

    # --- 位相順（制約の向き）で並べる。循環していれば自動調整をあきらめる
    succ, indeg = {}, {k: 0 for k in groups}
    for u, v, d in cons:
        succ.setdefault(u, []).append((v, d))
        indeg[v] += 1
    order, queue = [], sorted([k for k in groups if indeg[k] == 0], key=lambda k: groups[k]["x"])
    while queue:
        u = queue.pop(0)
        order.append(u)
        for v, _ in succ.get(u, []):
            indeg[v] -= 1
            if indeg[v] == 0:
                queue.append(v)
        queue.sort(key=lambda k: groups[k]["x"])
    if len(order) < len(groups):
        return 0

    left, right = L.phase_x[0], L.phase_x[-1]

    why = {}

    def solve(f):
        why.clear()
        x = {k: left + (g["x"] - left) * f for k, g in groups.items()}
        x[("B", 0)] = left
        x[("B", P)] = left  # 右端は、中身に押されて決まる
        for u in order:
            for v, d in succ.get(u, []):
                if v == ("B", 0):
                    continue
                if x[u] + d > x[v]:
                    x[v] = x[u] + d
                    why[v] = (u, round(d, 3))
        return x

    x = solve(1.0)
    if x[("B", P)] > right + 1e-6:
        lo, hi = 0.0, 1.0
        if _DEBUG_SPACE:
            x0 = solve(0.0)
            for k in sorted(x0, key=lambda k: x0[k]):
                print("  ", k, round(x0[k], 2), why.get(k), file=sys.stderr)
        if solve(0.0)[("B", P)] > right + 1e-6:
            return None
        if not apply:
            return 0
        for _ in range(30):
            mid = (lo + hi) / 2
            if solve(mid)[("B", P)] <= right + 1e-6:
                lo = mid
            else:
                hi = mid
        x = solve(lo)
    else:
        # 右側が大きく余るときは、全体を右へ広げて幅を使い切る（間隔が均等に広がる）
        target = right - 0.03 * (right - left)
        if x[("B", P)] < target - 0.05:
            lo, hi = 1.0, 2.5
            for _ in range(30):
                mid = (lo + hi) / 2
                if solve(mid)[("B", P)] <= target:
                    lo = mid
                else:
                    hi = mid
            x = solve(lo)
    if not apply:
        return 0
    x[("B", P)] = right  # 最後のフェーズは右端まで

    # --- 書き戻し（1 col の幅は元のまま）
    u0 = L.unit
    changed = sum(1 for k, g in groups.items() if k[0] != "B" and abs(x[k] - g["x"]) > 0.005)
    if _DEBUG_SPACE:
        print(f"auto_space: {changed} 列を移動", file=sys.stderr)
    new_cols = [(x[("B", i + 1)] - x[("B", i)]) / u0 for i in range(P)]

    def col_of(pi, xx):
        return round((xx - x[("B", pi)]) / u0, 4)

    for n in nodes:
        k = gkey(L.phase_index(n["phase"]), n["col"])
        n["col"] = col_of(k[0], x[k])
    for e in via_edges:
        v = e["via"]
        k = gkey(L.phase_index(v["phase"]), v["col"])
        e["via"] = dict(v, col=col_of(k[0], x[k]))
    for note in page.get("notes", []):
        pi = L.phase_index(note["phase"])
        xx = L.x_of(note["phase"], note["col"])
        note["col"] = col_of(pi, xx - L.phase_x[pi] + x[("B", pi)])  # フェーズ内の位置は保つ
    for i, p in enumerate(phases):
        p["cols"] = new_cols[i]
    return changed


# ---------------------------------------------------------------- 文字・図形の部品
def strip_style(shape):
    """テーマ由来の影・色（p:style）を外し、明示した書式だけにする。"""
    el = shape._element
    st = el.find(qn("p:style"))
    if st is not None:
        el.remove(st)


def fill_text(tf, text, st, size, bold=False, color="000000", align="center"):
    tf.clear()
    lines = str(text).split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"center": PP_ALIGN.CENTER, "left": PP_ALIGN.LEFT,
                       "right": PP_ALIGN.RIGHT}[align]
        r = p.add_run()
        r.text = line
        f = r.font
        f.size = Pt(size)
        f.bold = bold
        f.color.rgb = RGBColor.from_string(color)
        f.name = st["font"]
        rpr = r._r.get_or_add_rPr()
        ea = rpr.find(qn("a:ea"))
        if ea is None:
            ea = etree.SubElement(rpr, qn("a:ea"))
        ea.set("typeface", st["font"])


def set_text(shape, text, st, size, bold=False, color="000000", align="center",
             anchor="middle", margins=(0.02, 0.01)):
    tf = shape.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = emu(margins[0])
    tf.margin_top = tf.margin_bottom = emu(margins[1])
    tf.vertical_anchor = {"middle": MSO_ANCHOR.MIDDLE, "top": MSO_ANCHOR.TOP,
                          "bottom": MSO_ANCHOR.BOTTOM}[anchor]
    fill_text(tf, text, st, size, bold, color, align)


def style_shape(shape, fill="FFFFFF", line="000000", width=0.75, dash=None):
    strip_style(shape)
    if fill is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(fill)
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = RGBColor.from_string(line)
        shape.line.width = Pt(width)
        if dash:
            shape.line.dash_style = dash


def add_rect(slide, x, y, w, h, st, text="", fill="FFFFFF", line=None, size=None,
             bold=False, color="000000", align="center", shape=MSO_SHAPE.RECTANGLE,
             width=0.75, anchor="middle", name=None):
    shp = slide.shapes.add_shape(shape, emu(x), emu(y), emu(w), emu(h))
    style_shape(shp, fill=fill, line=line or st["grid_line"], width=width)
    if text != "" or size:
        set_text(shp, text, st, size or st["node_font_pt"], bold=bold, color=color,
                 align=align, anchor=anchor, margins=(0.03, 0.0))
    if name:
        shp.name = name
    return shp


def add_label(slide, x, y, w, h, text, st, size, name, color="000000", align="center"):
    tb = slide.shapes.add_textbox(emu(x), emu(y), emu(w), emu(h))
    set_text(tb, text, st, size, color=color, align=align, margins=(0, 0))
    tb.text_frame.word_wrap = False  # 小さいラベルは折り返さない
    tb.name = name
    return tb


def node_style(kind, st):
    """図形の種類ごとの塗り・線色・線幅。"""
    fill = {"manual": st["fill_manual"], "sysop": st["fill_sysop"], "auto": st["fill_auto"],
            "start": st["fill_terminal"], "end": st["fill_terminal"],
            "timer": st["fill_terminal"]}.get(kind, "FFFFFF")
    if kind == "app":
        return fill, st["system_color"], 1.25
    return fill, st["line"], 0.75


def _text_size(text, pt):
    """文字列のおおよその幅・高さ（インチ）。全角1文字 ≒ pt/72、半角はその 0.55 倍
    （英大文字は幅が広いので 0.65 倍、M・W は 0.85 倍。「HRMOS」などを狭く見積もると、はみ出しを見逃す）。"""
    def cw(ch):
        if ord(ch) > 0xFF:
            return 1.0
        if ch in "MW":
            return 0.85
        return 0.65 if ch.isupper() else 0.55
    lines = str(text).split("\n")
    w = max(sum(cw(ch) for ch in line) for line in lines) * pt / 72
    return w, len(lines) * pt * 1.25 / 72


NO_HEAD = set(")）]】」』、。，．・ー〜ァィゥェォャュョッ%")  # 行頭に来てはいけない文字
NO_TAIL = set("(（[【「『")                             # 行末に来てはいけない文字


def wrap_line(line, pt, width, bold=True):
    """1行を幅に収まるように折り返す。閉じ括弧や句読点が行頭に来ない（禁則）、
    開き括弧は行末に残さず、英単語の途中では切らない。"""
    k = 1.05 if bold else 1.0

    def w_of(s):
        return _text_size(s, pt)[0] * k if s else 0.0
    out = []
    rest = line
    while rest and w_of(rest) > width:
        i = 1
        while i < len(rest) and w_of(rest[:i + 1]) <= width:
            i += 1
        j = i
        # 近くに開き括弧があれば、その直前で切る（「営業」/「(担当)」）
        for m in range(i - 1, max(0, i - 5), -1):
            if rest[m] in NO_TAIL:
                j = m
                break
        else:
            # 区切りの記号（/・）があれば、その直後で切る（「担当／」/「上長」）
            for m in range(i, max(1, i - 4), -1):
                if rest[m - 1] in "/／・、":
                    j = m
                    break
        while 0 < j < len(rest) and (rest[j] in NO_HEAD or rest[j - 1] in NO_TAIL):
            j -= 1
        while 0 < j < len(rest) and rest[j].isascii() and rest[j].isalnum() \
                and rest[j - 1].isascii() and rest[j - 1].isalnum():
            j -= 1
        if j <= 0:
            j = i
        out.append(rest[:j])
        rest = rest[j:]
    out.append(rest)
    return out


def fit_label(text, pt, width, height, min_pt=8.0):
    """表のセル（レーン名など）に収まるよう、まず文字を小さくし、それでも入らなければ
    禁則を守って折り返す。PowerPoint 任せの折り返しで「)」だけが次の行に落ちるのを防ぐ。"""
    lines = str(text).split("\n")
    p = float(pt)
    while p > min_pt and max(_text_size(l, p)[0] * 1.05 for l in lines) > width:
        p -= 0.5
    out = []
    for l in lines:
        out += wrap_line(l, p, width)
    while p > min_pt and len(out) * p * 1.25 / 72 > height:
        p -= 0.5
    return "\n".join(out), p


# ---------------------------------------------------------------- 表（ヘッダ・レーン枠）
def _cell_border(cell, color, width_pt):
    tcPr = cell._tc.get_or_add_tcPr()
    tags = ("a:lnL", "a:lnR", "a:lnT", "a:lnB")
    for tag in tags:
        old = tcPr.find(qn(tag))
        if old is not None:
            tcPr.remove(old)
    for i, tag in enumerate(tags):
        ln = etree.Element(qn(tag), w=str(int(width_pt * 12700)), cap="flat", cmpd="sng",
                           algn="ctr")
        sf = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:srgbClr"), val=color)
        etree.SubElement(ln, qn("a:prstDash"), val="solid")
        tcPr.insert(i, ln)


def _cell(cell, text, st, size, fill, bold=False, color="000000", align="left"):
    _cell_border(cell, st["grid_line"], 0.75)
    cell.fill.solid()
    cell.fill.fore_color.rgb = RGBColor.from_string(fill)
    cell.margin_left = cell.margin_right = emu(0.05)
    cell.margin_top = cell.margin_bottom = emu(0.0)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf = cell.text_frame
    tf.word_wrap = True
    fill_text(tf, text, st, size, bold, color, align)


def add_table(slide, x, y, col_w, row_h, name):
    gf = slide.shapes.add_table(len(row_h), len(col_w), emu(x), emu(y), emu(sum(col_w)),
                                emu(sum(row_h)))
    gf.name = name
    tbl = gf.table
    tbl.first_row = False
    tbl.horz_banding = False
    sid = tbl._tbl.tblPr.find(qn("a:tableStyleId"))
    if sid is not None:
        sid.text = TABLE_STYLE_NONE
    for i, w in enumerate(col_w):
        tbl.columns[i].width = emu(w)
    for i, h in enumerate(row_h):
        tbl.rows[i].height = emu(h)
    return gf, tbl


def header_rows(page):
    """YAML の header を「行 × 項目（label / value）」の形にそろえる。

    - header がない・false・空 → ヘッダ表なし
    - header: {rows: [[{label, value, accent, label_w, w}, ...], ...]} → そのまま使う
    - 旧形式（business_function / process_sub_group / process / page / version）→ 従来の2行
    """
    hd = page.get("header")
    if not hd:
        return []
    if isinstance(hd, list):
        hd = {"rows": hd}
    if "rows" in hd:
        rows = []
        for row in hd["rows"] or []:
            items = row if isinstance(row, list) else [row]
            out = []
            for it in items:
                if isinstance(it, dict) and len(it) == 1 and "label" not in it:
                    k, v = next(iter(it.items()))  # {案件名: xxx} の短縮形
                    it = {"label": k, "value": v}
                out.append(dict(it))
            if out:
                rows.append(out)
        # 値の中の {title} {page} {pages} を、ページごとの値に置き換える
        subs = {"{title}": str(page.get("title", "")), "{page}": str(page.get("_page_no", "")),
                "{pages}": str(page.get("_pages", ""))}
        for row in rows:
            for it in row:
                v = it.get("value")
                if isinstance(v, str):
                    for k, val in subs.items():
                        v = v.replace(k, val)
                    it["value"] = v
        return rows
    return [
        [{"label": "Business Function", "value": hd.get("business_function", ""), "label_w": 1.5},
         {"label": "Page", "value": hd.get("page", ""), "label_w": 0.65, "w": 0.65}],
        [{"label": "Process Sub-Group", "value": hd.get("process_sub_group", ""),
          "label_w": 1.5, "w": 3.6, "accent": True},
         {"label": "Process", "value": hd.get("process", ""), "label_w": 1.0, "accent": True},
         {"label": "Version", "value": hd.get("version", ""), "label_w": 0.65, "w": 0.65}],
    ]


def _header_cells(rows, W, st):
    """各行の (左端, 幅, 文字, 種類, 色) を求める。

    ラベルの幅は指定（label_w）がなければ、同じ並び順の項目のうち最長の文字に合わせる
    （行をまたいで縦の線がそろいやすい）。値の幅は w（インチ）、なければ残りを等分する。
    """
    hf = st["header_font_pt"]
    auto_lab = {}
    for row in rows:
        for i, it in enumerate(row):
            if it.get("label") in (None, ""):
                continue
            tw = _text_size(str(it["label"]), hf)[0] + 0.14
            auto_lab[i] = max(auto_lab.get(i, 0.5), tw)
    out = []
    for row in rows:
        labs = [0.0 if it.get("label") in (None, "") else float(it.get("label_w", auto_lab[i]))
                for i, it in enumerate(row)]
        fixed = sum(labs) + sum(float(it["w"]) for it in row if "w" in it)
        flex = [it for it in row if "w" not in it]
        share = max(W - fixed, 0.3 * len(flex)) / len(flex) if flex else 0.0
        cells, x = [], 0.0
        for i, (it, lw) in enumerate(zip(row, labs)):
            if lw:
                cells.append((x, lw, str(it["label"]), "label", None))
                x += lw
            vw = float(it["w"]) if "w" in it else share
            if i == len(row) - 1:
                vw = W - x  # 端数は最後の値で吸収して右端をそろえる
            val = it.get("value", "")
            color = st["accent"] if it.get("accent") else None
            cells.append((x, vw, "" if val is None else str(val), "value", color))
            x += vw
        out.append(cells)
    return out


def draw_header(slide, page, L: Layout, st):
    rows = header_rows(page)
    if not rows:
        return
    rh, hf = st["header_row_h"], st["header_font_pt"]
    W = L.right - L.left
    cells = _header_cells(rows, W, st)
    # 全行の区切り位置を合わせた列で1つの表を作り、行ごとにセルを結合する
    xs = sorted({round(c[0], 4) for row in cells for c in row} | {round(W, 4)})
    xs = [x for i, x in enumerate(xs) if i == 0 or x - xs[i - 1] > 0.005]
    col_w = [b - a for a, b in zip(xs, xs[1:])]
    gf, t = add_table(slide, L.left, L.header_top, col_w, [rh] * len(rows), "ヘッダ表")

    def col_at(x):
        return min(range(len(xs)), key=lambda i: abs(xs[i] - x))

    for r, row in enumerate(cells):
        for x, w, text, kind, color in row:
            c0, c1 = col_at(x), col_at(x + w) - 1
            if c1 > c0:
                t.cell(r, c0).merge(t.cell(r, c1))
            fill = st["header_label_fill"] if kind == "label" else "FFFFFF"
            _cell(t.cell(r, c0), text, st, hf, fill, color=color or "000000")


def draw_frame(slide, page, L: Layout, st, lanes, phases):
    rh = st["header_row_h"]
    hf = st["header_font_pt"]
    draw_header(slide, page, L, st)

    # レーン枠表: 1行目がフェーズ見出し、1列目がレーン名
    col_w = [st["lane_label_w"]] + [L.phase_x[i + 1] - L.phase_x[i] for i in range(len(phases))]
    row_h = [rh] + [L.lane_h[l["id"]] for l in lanes]
    gf, t = add_table(slide, L.left, L.phase_row_top, col_w, row_h, "レーン枠（表）")
    _cell(t.cell(0, 0), page.get("lane_header", "In Charge"), st, hf, st["label_fill"],
          bold=True, align="center")
    for i, p in enumerate(phases):
        _cell(t.cell(0, i + 1), p["name"], st, hf, st["label_fill"], align="center")
    # レーン名は、いちばん収まりにくい名前に合わせて全レーン同じ文字の大きさにする
    lw = st["lane_label_w"] - 0.12
    pt = min(fit_label(l["label"], st["lane_font_pt"], lw, L.lane_h[l["id"]] - 0.04)[1]
             for l in lanes)
    for r, lane in enumerate(lanes, start=1):
        text, _ = fit_label(lane["label"], pt, lw, L.lane_h[lane["id"]] - 0.04, min_pt=pt)
        _cell(t.cell(r, 0), text, st, pt, st["label_fill"], bold=True, align="center")
        for c in range(len(phases)):
            _cell(t.cell(r, c + 1), "", st, hf, st["body_fill"])


# ---------------------------------------------------------------- コネクタの経路計算
def _sgn(v, eps=1e-6):
    return 0 if abs(v) < eps else (1 if v > 0 else -1)


def _seg_dir(p, q):
    return (_sgn(q[0] - p[0]), _sgn(q[1] - p[1]))


def _first_dir(pts):
    for p, q in zip(pts, pts[1:]):
        d = _seg_dir(p, q)
        if d != (0, 0):
            return d
    return (0, 0)


def _last_dir(pts):
    for p, q in reversed(list(zip(pts, pts[1:]))):
        d = _seg_dir(p, q)
        if d != (0, 0):
            return d
    return (0, 0)


def solve_connector(S, ds, E, arrive, via=None):
    """始点 S から方向 ds に出て、終点 E に方向 arrive で入るコネクタを求める。

    戻り値: dict(prst, adj, rot, flipH, flipV, off, ext, points)
    points は画面上の折れ線（検査・記号の配置に使う）。
    """
    horiz = ds[0] != 0
    ax = 0 if horiz else 1  # 始点の進行方向の軸
    S = list(S)
    E = list(E)
    perp = E[1 - ax] - S[1 - ax]

    if ds == arrive and abs(perp) < 0.01:
        prst, local = "straightConnector1", [(0, 0), (1, 1)]
        E[1 - ax] = S[1 - ax]  # 微小なずれは吸収して真っ直ぐにする
    elif ds == arrive or ds == (-arrive[0], -arrive[1]):
        prst = "bentConnector3"
        if abs(E[ax] - S[ax]) < 0.02:
            # 幅ゼロだと調整値が発散するので、終点をわずかに引く
            E[ax] = S[ax] - 0.02 * (ds[ax])
        if via is not None:
            m = via
        elif ds == arrive:
            m = (S[ax] + E[ax]) / 2
        else:
            m = (max(S[ax], E[ax]) + 0.2) if ds[ax] > 0 else (min(S[ax], E[ax]) - 0.2)
        a = (m - S[ax]) / (E[ax] - S[ax])
        local = [(0, 0), (a, 0), (a, 1), (1, 1)]
    else:
        prst, local = "bentConnector2", [(0, 0), (1, 0), (1, 1)]

    W, H = abs(E[0] - S[0]), abs(E[1] - S[1])
    cx, cy = (S[0] + E[0]) / 2, (S[1] + E[1]) / 2
    rots = (0,) if prst == "straightConnector1" else (0, 90, 180, 270)
    for rot in rots:
        for fh in (False, True):
            for fv in (False, True):
                lw, lh = (W, H) if rot in (0, 180) else (H, W)
                c, s = round(math.cos(math.radians(rot))), round(math.sin(math.radians(rot)))
                pts = []
                for u, v in local:
                    x = ((1 - u) if fh else u) * lw - lw / 2
                    y = ((1 - v) if fv else v) * lh - lh / 2
                    pts.append((x * c - y * s + cx, x * s + y * c + cy))
                if (abs(pts[0][0] - S[0]) > 1e-4 or abs(pts[0][1] - S[1]) > 1e-4
                        or abs(pts[-1][0] - E[0]) > 1e-4 or abs(pts[-1][1] - E[1]) > 1e-4):
                    continue
                if prst != "straightConnector1":
                    if _first_dir(pts) != tuple(ds) or _last_dir(pts) != tuple(arrive):
                        continue
                adj = int(round(local[1][0] * 100000)) if prst == "bentConnector3" else None
                return {
                    "prst": prst, "adj": adj, "rot": rot, "flipH": fh, "flipV": fv,
                    "off": (cx - lw / 2, cy - lh / 2), "ext": (lw, lh), "points": pts,
                }
    raise SpecError(f"コネクタの経路が解けない: S={S} ds={ds} E={E} arrive={arrive}")


def straight_solution(S, E):
    return {"prst": "straightConnector1", "adj": None, "rot": 0,
            "flipH": E[0] < S[0], "flipV": E[1] < S[1],
            "off": (min(S[0], E[0]), min(S[1], E[1])),
            "ext": (abs(E[0] - S[0]), abs(E[1] - S[1])), "points": [S, E]}


def bendable(sol):
    """水平・垂直のまっすぐな線を、同じ見た目の折れ線の部品に替える。

    直線の部品のままだと、人が図形を動かしたときに矢印が斜めになる。折れ線なら直角に曲がって付いてくる。
    """
    (x1, y1), (x2, y2) = sol["points"][0], sol["points"][-1]
    dx, dy = x2 - x1, y2 - y1
    if sol["prst"] != "straightConnector1" or min(abs(dx), abs(dy)) > 1e-4:
        return sol
    length = max(abs(dx), abs(dy))
    rot = (0 if dx > 0 else 180) if abs(dx) > abs(dy) else (90 if dy > 0 else 270)
    return {**sol, "prst": "bentConnector3", "adj": 50000, "rot": rot, "flipH": False, "flipV": False,
            "off": ((x1 + x2 - length) / 2, (y1 + y2) / 2), "ext": (length, 0)}


def add_connector(slide, sol, st, start=None, end=None, head=False, tail=True, color=None,
                  dash=None, width=0.75, name=None):
    if start is not None and end is not None:
        sol = bendable(sol)
    cxn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, 0, 0, emu(0.1), emu(0.1))
    strip_style(cxn)
    if name:
        cxn.name = name
    el = cxn._element
    spPr = el.spPr
    xfrm = spPr.find(qn("a:xfrm"))
    for k in ("rot", "flipH", "flipV"):
        if k in xfrm.attrib:
            del xfrm.attrib[k]
    if sol["rot"]:
        xfrm.set("rot", str(sol["rot"] * 60000))
    if sol["flipH"]:
        xfrm.set("flipH", "1")
    if sol["flipV"]:
        xfrm.set("flipV", "1")
    off, ext = xfrm.find(qn("a:off")), xfrm.find(qn("a:ext"))
    off.set("x", str(int(emu(sol["off"][0]))))
    off.set("y", str(int(emu(sol["off"][1]))))
    ext.set("cx", str(int(emu(sol["ext"][0]))))
    ext.set("cy", str(int(emu(sol["ext"][1]))))

    geom = spPr.find(qn("a:prstGeom"))
    geom.set("prst", sol["prst"])
    av = geom.find(qn("a:avLst"))
    if av is None:
        av = etree.SubElement(geom, qn("a:avLst"))
    for child in list(av):
        av.remove(child)
    if sol["adj"] is not None:
        gd = etree.SubElement(av, qn("a:gd"))
        gd.set("name", "adj1")
        gd.set("fmla", f"val {sol['adj']}")

    # 図形の接続点へ結合（移動に追従させる）
    c_nv = el.find(qn("p:nvCxnSpPr")).find(qn("p:cNvCxnSpPr"))
    for tag, ref in (("a:stCxn", start), ("a:endCxn", end)):
        if ref is not None:
            node = etree.SubElement(c_nv, qn(tag))
            node.set("id", str(ref[0]))
            node.set("idx", str(ref[1]))

    cxn.line.color.rgb = RGBColor.from_string(color or st["line"])
    cxn.line.width = Pt(width)
    if dash:
        cxn.line.dash_style = dash
    ln = spPr.find(qn("a:ln"))
    for tag, on in (("a:headEnd", head), ("a:tailEnd", tail)):
        if on:
            e = etree.SubElement(ln, qn(tag))
            e.set("type", "triangle")
            e.set("w", "med")
            e.set("len", "med")
    return cxn


def infer_ports(a: Box, b: Box):
    dx, dy = b.cx - a.cx, b.cy - a.cy
    if abs(dy) < 0.05:
        return ("right", "left") if dx > 0 else ("left", "right")
    if abs(dx) < 0.05:
        return ("bottom", "top") if dy > 0 else ("top", "bottom")
    return ("right" if dx > 0 else "left", "top" if dy > 0 else "bottom")


def point_along(pts, dist, from_end=False):
    """折れ線上で、端から dist インチ進んだ点。"""
    seq = list(reversed(pts)) if from_end else list(pts)
    for p, q in zip(seq, seq[1:]):
        seg = math.hypot(q[0] - p[0], q[1] - p[1])
        if seg >= dist and seg > 0:
            t = dist / seg
            return (p[0] + (q[0] - p[0]) * t, p[1] + (q[1] - p[1]) * t), _seg_dir(p, q)
        dist -= seg
    p, q = seq[-2], seq[-1]
    return q, _seg_dir(p, q)


def longest_mid(pts):
    best = max(zip(pts, pts[1:]), key=lambda pq: math.hypot(pq[1][0] - pq[0][0],
                                                             pq[1][1] - pq[0][1]))
    p, q = best
    return ((p[0] + q[0]) / 2, (p[1] + q[1]) / 2), _seg_dir(p, q)


# ---------------------------------------------------------------- 小さな記号
def add_mail(slide, x, y, st, name, w=0.24, h=0.16):
    body = add_rect(slide, x - w / 2, y - h / 2, w, h, st, fill="FFFFFF", line=st["line"])
    fb = slide.shapes.build_freeform(emu(x - w / 2), emu(y - h / 2), scale=1.0)
    fb.add_line_segments([(emu(x), emu(y + h * 0.1)), (emu(x + w / 2), emu(y - h / 2))],
                         close=False)
    v = fb.convert_to_shape()
    style_shape(v, fill=None, line=st["line"], width=0.75)
    g = slide.shapes.add_group_shape([body, v])
    g.name = name
    return g


def add_badge(slide, x, y, text, st, name, color=None):
    """CRUD などの小さな枠付き文字。(x, y) は中心。"""
    color = color or st["data_line"]
    tw, th = _text_size(text, st["badge_font_pt"])
    w, h = tw + 0.1, th + 0.02
    shp = add_rect(slide, x - w / 2, y - h / 2, w, h, st, text, fill="FFFFFF", line=color,
                   size=st["badge_font_pt"], color="404040", name=name)
    shp.text_frame.word_wrap = False
    return shp, (x - w / 2, y - h / 2, x + w / 2, y + h / 2)


# ---------------------------------------------------------------- 検査
def _rects_overlap(a, b, pad=0.0):
    return not (a[2] + pad <= b[0] or b[2] + pad <= a[0] or a[3] + pad <= b[1] or b[3] + pad <= a[1])


def _seg_hits_rect(p, q, r, shrink=0.02):
    x0, y0, x1, y1 = r[0] + shrink, r[1] + shrink, r[2] - shrink, r[3] - shrink
    if abs(p[0] - q[0]) < 1e-6:  # 縦線
        x = p[0]
        lo, hi = sorted((p[1], q[1]))
        return x0 < x < x1 and lo < y1 and hi > y0
    y = p[1]
    lo, hi = sorted((p[0], q[0]))
    return y0 < y < y1 and lo < x1 and hi > x0


def _grid_segs(L, lanes):
    """レーンの境界線（横）とフェーズの境界線（縦）。文字が乗ると読みにくい。"""
    segs = [((L.body_left, L.lane_top[l["id"]]), (L.right, L.lane_top[l["id"]]))
            for l in lanes[1:]]
    segs += [((x, L.body_top), (x, L.body_bottom)) for x in L.phase_x[1:-1]]
    return segs


def _label_clash(r, line_segs, grid_segs, rects, L):
    """文字の枠 r が、線・境界線・図形・枠外にどれだけかかるか（小さいほど良い）。"""
    s = sum(1.0 for p, q in line_segs if _seg_hits_rect(p, q, r, 0.01))
    s += sum(1.0 for p, q in grid_segs if _seg_hits_rect(p, q, r, 0.01))
    s += sum(2.0 for o in rects if _rects_overlap(r, o, 0.02))
    if r[0] < L.body_left or r[2] > L.right or r[1] < L.body_top or r[3] > L.body_bottom:
        s += 5.0
    return s


class Checker:
    def __init__(self, page_no):
        self.page_no = page_no
        self.items = []
        self.notes = []

    def warn(self, msg):
        self.items.append(f"[p{self.page_no}] {msg}")

    def info(self, msg):
        self.notes.append(f"[p{self.page_no}] {msg}")


def check_page(chk: Checker, page, boxes, edge_paths, L: Layout, st, extra_rects, lanes):
    nodes = {n["id"]: n for n in page.get("nodes", [])}
    kinds = {nid: norm_type(n) for nid, n in nodes.items()}
    sys_lanes = {l["id"] for l in lanes if l.get("system")}

    # 0. メールをシステム（DB・アプリ・ファイル）として描いていないか。メールは受け渡しの
    #    手段なので、担当をまたぐ線にメール記号（mail）を付けて表す
    for nid, k in kinds.items():
        if k in STORES:
            label = str(nodes[nid].get("text", nid)).replace("\n", "")
            if MAIL_WORDS.search(label):
                chk.warn(f"メールをシステムの図形として描いている: {nid}「{label}」。メールは"
                         f"担当をまたぐ線の mail（メール記号）で表し、システムの図形と uses から外す")

    # 1. 文字のはみ出し
    for b in boxes.values():
        n = nodes[b.id]
        text = n.get("text", "")
        if not text or b.kind == "tag":
            continue
        pt = n.get("font_pt", node_font(b.kind, st))
        tw, th = _text_size(text, pt)
        fx, fy = TEXT_AREA.get(b.kind, (0.95, 0.95))
        if tw > b.w * fx - 0.02 or th > b.h * fy:
            chk.warn(f"文字がはみ出しそう: {b.id}「{text.replace(chr(10), '/')}」"
                     f"（改行を入れる・w/h を広げる・文言を短くする）")
    # 2. 図形どうしの重なり
    rects = {b.id: (b.left, b.top, b.right, b.bottom) for b in boxes.values()}
    rects.update(extra_rects)
    ids = list(rects)

    def _owner(rid):
        # 線に添えた文字・メール記号・CRUD は「どの線のものか」を持ち主にする
        # （種類名を持ち主にすると、別々の線の文字どうしの重なりを見逃す）
        bx = boxes.get(rid)
        if bx:
            return bx.attach or rid
        pre, _, rest = rid.partition(":")
        if pre in ("text", "handoff", "mail", "crud", "label"):
            return "線:" + rest
        return pre
    for i, a in enumerate(ids):
        for b in ids[i + 1:]:
            owner_a, owner_b = _owner(a), _owner(b)
            if owner_a in (b, owner_b) or owner_b == a:
                continue  # 添付帳票・タグ・バッジは親と重なってよい
            if any(x.startswith(f"label:{y}→") for x, y in ((a, b), (b, a))):
                continue  # 分岐ラベルは、自分の判断のすぐ外に置く
            if _rects_overlap(rects[a], rects[b], pad=0.03):
                chk.warn(f"図形が重なっている/近すぎる: {a} と {b}")
    # 3. 線が他の図形を突き抜けていないか
    for e, pts in edge_paths:
        skip = {e["from"], e["to"]}
        for bid, b in boxes.items():
            if b.attach in skip:
                skip.add(bid)
        own = f"{e['from']}→{e['to']}"
        for rid, r in rects.items():
            if rid in skip or rid.split(":")[0] in skip or rid.endswith(":" + own):
                continue
            if any(_seg_hits_rect(p, q, r) for p, q in zip(pts, pts[1:])):
                chk.warn(f"線が図形を突き抜けている: {own} が {rid} を通過"
                         f"（via で折れ位置を変える・col をずらす）")
    # 3b. 矢印の直前の線が短すぎないか（短いと線が見えず、三角だけに見える）
    def _seg_len(p, q):
        return abs(q[0] - p[0]) + abs(q[1] - p[1])
    for e, pts in edge_paths:
        if len(pts) < 2:
            continue
        own = f"{e['from']}→{e['to']}"
        last = _seg_len(pts[-2], pts[-1])
        # データ線・連携線も矢じりは同じ。業務の流れ以外は線全体の長さで見る
        # （データ線は線上に CRUD の文字を置くので、その分も長さが要る）
        need = MIN_ARROW_LEG
        if edge_kind(e) != "flow":
            last = sum(_seg_len(p, q) for p, q in zip(pts, pts[1:]))
            if e.get("crud"):
                need += 0.12
        if last < need:
            chk.warn(f"矢印の手前の線が短く、三角だけに見える: {own}（{last:.2f}in。"
                     f"図形の間を {need:.2f}in 以上あける・col をずらす）")
        if e.get("label") and _seg_len(pts[0], pts[1]) < MIN_LABEL_LEG:
            chk.warn(f"分岐ラベルを置く線が短く、矢印と重なる: {own}「{e['label']}」"
                     f"（判断と次の図形の間を広げる）")
    # 3c. 同じ入口に合流する線の折れ位置がわずかにずれていないか（段差に見える）
    by_end = {}
    for e, pts in edge_paths:
        if edge_kind(e) == "flow" and len(pts) >= 4:
            by_end.setdefault((round(pts[-1][0], 3), round(pts[-1][1], 3)), []).append((e, pts))
    for group in by_end.values():
        for i, (e1, p1) in enumerate(group):
            for e2, p2 in group[i + 1:]:
                # 最後の折れ（終点の1つ手前の縦線/横線）の位置を比べる
                ax = 0 if abs(p1[-2][0] - p1[-3][0]) < 1e-4 else 1
                if abs(p2[-2][ax] - p2[-3][ax]) > 1e-4:
                    continue
                d = abs(p1[-2][ax] - p2[-2][ax])
                if 0.005 < d < 0.2:
                    chk.warn(f"合流する線の折れ位置がずれて段差に見える: "
                             f"{e1['from']}→{e1['to']} と {e2['from']}→{e2['to']}（via をそろえる）")
    # 3d. 判断の出口が同じ辺から2本以上出ていないか（有/無のラベルが重なって読めない）
    exits = {}
    for e in page.get("edges", []):
        if edge_kind(e) == "flow" and norm_type(nodes.get(e["from"], {})) == "decision" \
                and e.get("_fp"):
            exits.setdefault((e["from"], e["_fp"]), []).append(e)
    for (nid, side), es in exits.items():
        if len(es) > 1:
            labels = "・".join(str(x.get("label", "?")) for x in es)
            chk.warn(f"判断 {nid} の出口（{labels}）が同じ辺（{side}）から出ていて、ラベルが重なる"
                     f"（ports で出口の辺を分ける）")
    # 3e. 別の線と、わずかにずれて平行に走っていないか（二重線に見える）
    segs = []
    for e, pts in edge_paths:
        for p, q in zip(pts, pts[1:]):
            if abs(p[0] - q[0]) < 1e-6 and abs(p[1] - q[1]) > 0.05:
                segs.append((e, "v", p[0], min(p[1], q[1]), max(p[1], q[1])))
            elif abs(p[1] - q[1]) < 1e-6 and abs(p[0] - q[0]) > 0.05:
                segs.append((e, "h", p[1], min(p[0], q[0]), max(p[0], q[0])))
    warned = set()
    for i, (e1, o1, c1, a1, b1) in enumerate(segs):
        for e2, o2, c2, a2, b2 in segs[i + 1:]:
            if e1 is e2 or o1 != o2:
                continue
            if 0.004 < abs(c1 - c2) < 0.07 and min(b1, b2) - max(a1, a2) > 0.08:
                key = frozenset((id(e1), id(e2)))
                if key not in warned:
                    warned.add(key)
                    chk.warn(f"線 {e1['from']}→{e1['to']} と {e2['from']}→{e2['to']} が、わずかにずれて"
                             f"平行に走り二重線に見える（同じ位置に重ねるか、0.1in 以上離す）")
    # 3f. 線に添えた文字・受け渡しの文字が、線や境界線の上に乗っていないか
    line_segs = [(e, p, q) for e, pts in edge_paths for p, q in zip(pts, pts[1:])]
    grid_segs = _grid_segs(L, lanes)
    for rid, r in extra_rects.items():
        kind_, _, own = rid.partition(":")
        if kind_ not in ("text", "handoff"):
            continue
        hit = [f"{e['from']}→{e['to']}" for e, p, q in line_segs if _seg_hits_rect(p, q, r, 0.01)]
        if hit:
            chk.warn(f"線 {own} の文字が、線（{'・'.join(dict.fromkeys(hit))}）に重なっている"
                     f"（text_side・text_at を変えるか、図形の位置をずらす）")
        elif any(_seg_hits_rect(p, q, r, 0.01) for p, q in grid_segs):
            chk.warn(f"線 {own} の文字が、レーンかフェーズの境界線に乗っている"
                     f"（text_side・text_at・mail の dy を変える）")
    # 4. 枠からのはみ出し
    for b in boxes.values():
        if b.left < L.body_left - 0.01 or b.right > L.right + 0.01:
            chk.warn(f"図形が枠の外にはみ出している: {b.id}")
    for rid, r in extra_rects.items():
        if r[0] < L.body_left - 0.01 or r[2] > L.right + 0.01 or r[3] > L.body_bottom + 0.01:
            chk.warn(f"タグ・注記などが枠の外にはみ出している: {rid}")

    # 5. 流れの途切れ・判断の出口・結合子
    flow_out, flow_in, data_of = {}, {}, {}
    for e in page.get("edges", []):
        k = edge_kind(e)
        if k == "flow":
            flow_out.setdefault(e["from"], []).append(e)
            flow_in.setdefault(e["to"], []).append(e)
        elif k == "data":
            data_of.setdefault(e["from"], []).append(e)
            data_of.setdefault(e["to"], []).append(e)
    starts = {"start", "timer"}
    if not any(k in starts or (k == "offpage" and nid in flow_out) for nid, k in kinds.items()):
        chk.warn("開始（type: start / timer、別ページから来る offpage）がない。業務の始まりを明示する")
    if not any(k == "end" or (k == "offpage" and nid in flow_in) for nid, k in kinds.items()):
        chk.warn("終了（type: end、別ページへ続く offpage）がない。業務の終わりを明示する")
    for nid, k in kinds.items():
        n = nodes[nid]
        if k in ("document", "tag") or "attach" in n:
            continue
        if (k in TASKS or k in ("decision", "start", "timer")) and nid not in flow_out \
                and not n.get("end_ok"):
            chk.warn(f"流れが途切れている: {nid} から次へ進む矢印がない（意図的なら end_ok: true）")
        if (k in TASKS or k in ("decision", "end")) and nid not in flow_in \
                and not n.get("start_ok"):
            chk.warn(f"どこからも来ない: {nid} に入る矢印がない（意図的なら start_ok: true）")
        if k == "decision":
            outs = flow_out.get(nid, [])
            if len(outs) < 2:
                chk.warn(f"判断 {nid} の出口が {len(outs)} 本しかない（有/無の両方を描く）")
            if any(not o.get("label") for o in outs):
                chk.warn(f"判断 {nid} の出口に label（有/無）がない矢印がある")
        if k == "connector":
            same = [m for m in kinds if kinds[m] == "connector"
                    and nodes[m].get("text") == n.get("text")]
            if len(same) < 2:
                chk.warn(f"結合子 {nid}（{n.get('text')}）の対になる結合子がない")
            elif nid == same[0]:
                if not any(m in flow_in for m in same) or not any(m in flow_out for m in same):
                    chk.warn(f"結合子「{n.get('text')}」に入る側と出る側の両方がない（行き先が不明）")

        # 6. 記法: 作業の種類とシステムの使い方が合っているか
        uses = (n.get("uses") or []) + data_of.get(nid, [])
        if k == "sysop" and not uses:
            chk.warn(f"端末操作 {nid} が、どのシステムを参照・更新するか書かれていない"
                     f"（uses か crud 付きの線を足す。システムを使わないなら manual）")
        if k == "manual" and uses:
            chk.warn(f"手作業 {nid} がシステムを参照・更新している（人が画面で操作するなら sysop）")
        if sys_lanes:
            lane = n.get("lane")
            if k == "auto" and lane not in sys_lanes:
                chk.warn(f"自動処理 {nid} が System レーンの外にある")
            # 判断は System レーンに置いてよい（システムが自動で振り分ける判断）
            if k == "end" and lane in sys_lanes:
                chk.warn(f"終了 {nid} が System レーンにある。終了は、業務の結果を受け取る人の"
                         f"レーンに置く（例: 精算完了→申請者）")
            if k in ("manual", "sysop") and lane in sys_lanes:
                chk.warn(f"人の作業 {nid} が System レーンにある（システムが実行するなら auto）")
        if k in STORES and (nid in flow_in or nid in flow_out):
            chk.warn(f"システム {nid}（{KIND_JA[k]}）に業務の流れの矢印がつながっている。"
                     f"システムが処理するなら auto の作業を置き、参照・更新なら crud を付ける")

    for e in page.get("edges", []):
        k = edge_kind(e)
        a, b = kinds.get(e["from"]), kinds.get(e["to"])
        tag = f"{e['from']}→{e['to']}"
        if k == "data":
            if not e.get("crud"):
                chk.warn(f"データの線 {tag} に crud（R=参照, C=登録, U=更新, D=削除）がない")
            if (a in STORES) == (b in STORES):
                chk.warn(f"データの線 {tag} は、作業とシステム（db/app/file）の間に引く")
        elif k == "integration":
            if a not in SYSTEM_SIDE or b not in SYSTEM_SIDE:
                chk.warn(f"システム連携の線 {tag} は、システム（db/app/file/auto）どうしの間に引く")
        if k == "flow" and sys_lanes:
            la = nodes.get(e["from"], {}).get("lane")
            lb = nodes.get(e["to"], {}).get("lane")
            # 人のレーンの開始から自動処理へ直結: 人が何を操作して始まるかが図にない
            if a == "start" and b == "auto" and la not in sys_lanes:
                chk.warn(f"開始 {e['from']} から自動処理 {e['to']} へ直接つながっている。"
                         f"開始は「きっかけ」だけにし、{la} が何を操作するか"
                         f"（フォームに入力して送信する等）を作業として間に描く")
            # 自動処理の結果を人がどう知るか（通知メール・画面の一覧など）
            if a == "auto" and b in (TASKS | {"decision"}) - {"auto"} and lb not in sys_lanes \
                    and not e.get("mail") and not e.get("text"):
                chk.warn(f"自動処理 {e['from']} から人の作業 {e['to']} への線に、人がどう気づくかが"
                         f"ない。通知メールなら mail、画面で見るなら text（「一覧で確認」）を付ける")


# ---------------------------------------------------------------- ノード描画
def node_font(kind, st):
    if kind == "decision":
        return st["decision_font_pt"]
    if kind in ("document", "connector", "start", "end", "db", "app", "file", "offpage",
                "timer"):
        return st["small_font_pt"]
    return st["node_font_pt"]


def draw_node(slide, n, L: Layout, st, lane_by_id, extra_rects) -> Box:
    kind = norm_type(n)
    if kind not in SHAPE_TYPES:
        raise SpecError(f"未知の type '{n.get('type')}'（{n.get('id')}）")
    w, h = node_size(n, st)
    if "_cx" in n:
        cx, cy = n["_cx"], n["_cy"]
    else:
        lane = lane_by_id.get(n.get("lane"))
        if lane is None:
            raise SpecError(f"lane '{n.get('lane')}' が見つからない（{n['id']}）")
        dy = n.get("dy", lane.get("node_dy", 0))
        cx, cy = L.x_of(n["phase"], n["col"]), L.y_of(n["lane"], dy)

    text = n.get("text", "")
    name = f"{KIND_JA[kind]}:{n['id']}"
    if kind == "tag":
        shp = add_rect(slide, cx - w / 2, cy - h / 2, w, h, st, text, fill="FFFFFF",
                       line=st["accent"], size=st["tag_font_pt"], color=st["accent"], name=name)
    else:
        shp = slide.shapes.add_shape(SHAPE_TYPES[kind], emu(cx - w / 2), emu(cy - h / 2),
                                     emu(w), emu(h))
        shp.name = name
        fill, line, lw = node_style(kind, st)
        lane_def = lane_by_id.get(n.get("lane")) or {}
        if kind == "decision" and lane_def.get("system"):
            fill = st["fill_auto"]  # システムが自動で振り分ける判断は自動処理と同じ色
        if kind == "timer":
            lw = 2.25
        style_shape(shp, fill=fill, line=line, width=lw)
        if kind == "timer":
            ln = shp._element.spPr.find(qn("a:ln"))
            if ln is not None:
                ln.set("cmpd", "dbl")  # 二重線
        if kind == "app":
            shp.adjustments[0] = 0.25
        set_text(shp, text, st, n.get("font_pt", node_font(kind, st)),
                 bold=st["node_bold"] and kind in TASKS, margins=(0.01, 0.0))
    box = Box(n["id"], cx, cy, w, h, kind, shp.shape_id, n.get("attach"), n.get("lane"))

    # 実行するシステム名（自動処理・端末操作の左上に小さく）
    if n.get("sys"):
        tw, th = _text_size(n["sys"], st["badge_font_pt"])
        sx = cx - w / 2
        if kind == "decision":  # ひし形の上の頂点から出る線と、その右の分岐ラベルを避けて左に寄せる
            sx = min(sx, cx - 0.05 - tw - 0.04)
        add_label(slide, sx, cy - h / 2 - th - 0.005, tw + 0.04, th, n["sys"], st,
                  st["badge_font_pt"], f"システム名:{n['id']}", color=st["system_color"],
                  align="left")
        extra_rects[f"{n['id']}:sys"] = (sx, cy - h / 2 - th - 0.005,
                                         sx + tw + 0.04, cy - h / 2 - 0.005)

    # 要確認マーク（仮置き・推測した箇所）
    if n.get("check"):
        mw, mh = 0.4, 0.15
        add_rect(slide, cx + w / 2 - mw + 0.08, cy - h / 2 - mh + 0.03, mw, mh, st, "要確認",
                 fill="FFFFFF", line=st["accent"], size=st["tag_font_pt"], color=st["accent"],
                 name=f"要確認:{n['id']}")

    # システム機能などの赤タグを図形の下に並べる
    tags = [str(t) for t in (n.get("tags") or [])]
    if tags:
        cols = int(n.get("tag_cols", 2 if len(tags) > 2 else 1))
        rows = math.ceil(len(tags) / cols)
        grid = [[None] * cols for _ in range(rows)]
        for i, t in enumerate(tags):
            grid[i % rows][i // rows] = t  # 列優先（左列→右列）
        if "tag_w" in n:
            tw = float(n["tag_w"])
        else:
            need = max(_text_size(t, st["tag_font_pt"])[0] for t in tags) + 0.08
            tw = max(w + 0.12, need) if cols == 1 else max(0.56, need)
        line_h = st["tag_font_pt"] / 72 * 1.25
        y = cy + h / 2 + 0.03
        x_start = cx - tw * cols / 2
        y0 = y
        for r, row in enumerate(grid):
            nlines = max(t.count("\n") + 1 for t in row if t is not None)
            th = nlines * line_h + 0.04
            for c, t in enumerate(row):
                if t is None:
                    continue
                add_rect(slide, x_start + c * tw, y, tw, th, st, t, fill="FFFFFF",
                         line=st["accent"], size=st["tag_font_pt"], color=st["accent"],
                         name=f"タグ:{n['id']}:{r}-{c}")
            y += th
        extra_rects[f"{n['id']}:tags"] = (x_start, y0, x_start + tw * cols, y)
    return box


def draw_use_badges(slide, n, box: Box, st, node_text, extra_rects, lined):
    """線で結ばない「システムの利用」を、作業の下にバッジで示す（例: 顧客DB:RU）。"""
    items = []
    for u in n.get("uses") or []:
        if (n["id"], u["store"]) in lined:
            continue
        # システム名は改行を除いた全文（略称を使うなら、システムの図形に short を書く）
        label = node_text.get(u["store"], u["store"]).replace("\n", "")
        items.append(f"{label}:{norm_crud(u.get('crud'))}")
    # 下辺中央から出る線と重ならないよう、中心より左に寄せて置く。赤タグがあればその下
    y = box.bottom + 0.02
    tags_r = extra_rects.get(f"{n['id']}:tags")
    if tags_r:
        y = tags_r[3] + 0.02
    for i, t in enumerate(items):
        tw, th = _text_size(t, st["badge_font_pt"])
        bw = tw + 0.1
        x = box.cx + 0.05 + bw / 2 if n.get("badge_side") == "right" else box.cx - 0.05 - bw / 2
        _, r = add_badge(slide, x, y + (th + 0.02) / 2, t, st, f"利用:{n['id']}:{i + 1}")
        extra_rects[f"{n['id']}:use{i + 1}"] = r
        y = r[3] + 0.01


# ---------------------------------------------------------------- 凡例
def draw_legend(slide, used, L: Layout, st):
    y = L.body_bottom + 0.05
    h = st["legend_h"] - 0.06
    x = L.left
    fs = st["legend_font_pt"]
    shapes = []
    title = add_label(slide, x, y, 0.4, h, "凡例", st, fs, "凡例:見出し", align="left")
    shapes.append(title)
    x += 0.4
    sw, sh = 0.3, min(0.17, h)
    order = ["start", "timer", "manual", "sysop", "auto", "decision", "sysdecision", "document",
             "db", "app", "file", "connector", "offpage", "flow", "R", "CUD", "integration",
             "mail", "check"]
    labels = {"start": "開始/終了", "timer": "定期起動", "manual": "手作業", "sysop": "端末操作",
              "auto": "自動処理", "decision": "判断", "sysdecision": "自動判断",
              "offpage": "別ページへ", "document": "帳票",
              "db": "DB", "app": "アプリ", "file": "ファイル", "connector": "結合子",
              "flow": "業務の流れ", "R": "R:参照", "CUD": "C:登録 U:更新 D:削除",
              "integration": "システム連携", "mail": "メール", "check": "要確認"}
    keys = [k for k in order if k in used]
    avail = L.right - x
    for _ in range(6):
        need = sum(sw + 0.04 + _text_size(labels[k], fs)[0] + 0.14 + (0.1 if k == "check" else 0)
                   for k in keys)
        if need <= avail:
            break
        fs -= 0.5
        sw = max(0.2, sw - 0.03)
    for key in keys:
        cy = y + h / 2
        if (key in SHAPE_TYPES and key not in ("connector",)) or key == "sysdecision":
            kk = "decision" if key == "sysdecision" else key
            fill, line, lw = node_style(kk, st)
            if key == "sysdecision":
                fill = st["fill_auto"]
            s = slide.shapes.add_shape(SHAPE_TYPES[kk], emu(x), emu(cy - sh / 2), emu(sw),
                                       emu(sh))
            style_shape(s, fill=fill, line=line, width=1.75 if key == "timer" else lw)
            if key == "timer":
                ln = s._element.spPr.find(qn("a:ln"))
                if ln is not None:
                    ln.set("cmpd", "dbl")
            shapes.append(s)
        elif key == "connector":
            d = 0.14
            s = slide.shapes.add_shape(MSO_SHAPE.FLOWCHART_CONNECTOR, emu(x + sw / 2 - d / 2),
                                       emu(cy - d / 2), emu(d), emu(d))
            style_shape(s, fill="FFFFFF", line=st["line"])
            shapes.append(s)
        elif key in ("flow", "R", "CUD", "integration"):
            color = {"flow": st["line"], "R": st["data_line"], "CUD": st["data_line"],
                     "integration": st["integration_line"]}[key]
            c = add_connector(slide, straight_solution((x, cy), (x + sw, cy)), st,
                              color=color, width=1.0 if key in ("flow", "integration") else 0.75,
                              dash=MSO_LINE_DASH_STYLE.DASH if key == "R" else None)
            shapes.append(c)
        elif key == "mail":
            shapes.append(add_mail(slide, x + sw / 2, cy, st, "凡例:メール", w=0.2, h=0.13))
        elif key == "check":
            shapes.append(add_rect(slide, x, cy - 0.075, sw + 0.1, 0.15, st, "要確認",
                                   fill="FFFFFF", line=st["accent"], size=st["tag_font_pt"],
                                   color=st["accent"]))
            x += 0.1
        tw, _ = _text_size(labels[key], fs)
        shapes.append(add_label(slide, x + sw + 0.04, y, tw + 0.05, h, labels[key], st, fs,
                                f"凡例:{labels[key]}", align="left"))
        x += sw + 0.04 + tw + 0.14
    if len(shapes) > 1:
        g = slide.shapes.add_group_shape(shapes)
        g.name = "凡例"


# ---------------------------------------------------------------- CRUD マトリクス
def render_crud_slide(prs, page, st, rows, stores):
    layout_idx = 6 if len(prs.slide_layouts) > 6 else len(prs.slide_layouts) - 1
    slide = prs.slides.add_slide(prs.slide_layouts[layout_idx])
    for ph in list(slide.placeholders):
        ph._element.getparent().remove(ph._element)
    hd = page.get("header") or {}
    if not isinstance(hd, dict) or "rows" in hd:
        hd = {"process": page.get("title", "")}
    left, top = st["margin_x"], st["margin_top"]
    W = st["slide_w"] - 2 * left
    add_label(slide, left, top, W, 0.35,
              f"CRUDマトリクス：{hd.get('process', '') or hd.get('process_sub_group', '')}",
              st, 14, "CRUD:タイトル", align="left")
    add_label(slide, left, top + 0.38, W, 0.22,
              "C=登録　R=参照　U=更新　D=削除　（業務フローの線と uses から自動作成）",
              st, 9, "CRUD:説明", align="left", color="595959")
    fixed = [0.4, 1.0, 2.8, 1.3]
    store_w = min(1.3, (W - sum(fixed)) / max(1, len(stores)))
    col_w = fixed + [store_w] * len(stores)
    rh = 0.28
    gf, t = add_table(slide, left, top + 0.7, col_w, [rh] * (len(rows) + 1), "CRUDマトリクス")
    head = ["No", "担当", "作業", "種別"] + stores
    for c, v in enumerate(head):
        _cell(t.cell(0, c), v, st, 9, st["label_fill"], bold=True, align="center")
    for r, row in enumerate(rows, start=1):
        vals = [str(r), row["lane"], row["text"], row["kind"]] + \
            [row["crud"].get(s, "") for s in stores]
        for c, v in enumerate(vals):
            fill = st["fill_sysop"] if c >= 4 and v else "FFFFFF"
            _cell(t.cell(r, c), v, st, 9, fill, align="left" if c in (1, 2, 3) else "center")


def collect_crud(page, lanes):
    nodes = {n["id"]: n for n in page.get("nodes", [])}
    lane_label = {l["id"]: l["label"].replace("\n", "") for l in lanes}
    rows, stores = {}, []

    def store_name(ref):
        n = nodes.get(ref)
        return (n.get("short", n.get("text", ref)) if n else ref).replace("\n", "")

    def add(task_id, store_ref, crud):
        name = store_name(store_ref)
        if name not in stores:
            stores.append(name)
        t = nodes[task_id]
        row = rows.setdefault(task_id, {
            "lane": lane_label.get(t.get("lane"), t.get("lane", "")),
            "text": t.get("text", task_id).replace("\n", ""),
            "kind": KIND_JA[norm_type(t)], "crud": {}})
        merged = row["crud"].get(name, "") + norm_crud(crud)
        row["crud"][name] = "".join(c for c in CRUD_ORDER if c in merged)

    for e in page.get("edges", []):
        if edge_kind(e) != "data" or not e.get("crud"):
            continue
        a, b = e["from"], e["to"]
        if norm_type(nodes.get(b, {})) in STORES:
            add(a, b, e["crud"])
        elif norm_type(nodes.get(a, {})) in STORES:
            add(b, a, e["crud"])
    for n in page.get("nodes", []):
        for u in n.get("uses") or []:
            add(n["id"], u["store"], u.get("crud"))
    order = [n["id"] for n in page.get("nodes", [])]
    store_order = [store_name(k) for k in order if norm_type(nodes[k]) in STORES]
    stores.sort(key=lambda s: store_order.index(s) if s in store_order else len(store_order))
    return [rows[k] for k in order if k in rows], stores


# ---------------------------------------------------------------- 1ページ描画
def render_page(prs, page, st, chk: Checker):
    layout_idx = 6 if len(prs.slide_layouts) > 6 else len(prs.slide_layouts) - 1
    slide = prs.slides.add_slide(prs.slide_layouts[layout_idx])
    for ph in list(slide.placeholders):
        ph._element.getparent().remove(ph._element)

    lanes = [dict(l) if isinstance(l, dict) else {"id": l, "label": l} for l in page["lanes"]]
    for l in lanes:
        l.setdefault("label", l["id"])
    phases = [dict(p) for p in page["phases"]]
    page = dict(page, phases=phases, nodes=[dict(n) for n in page.get("nodes", [])],
                edges=[dict(e) for e in page.get("edges", [])])
    resolve_auto_layout(page, st)
    legend_on = page.get("legend", True)
    n_hdr = len(header_rows(page))
    moved = auto_space(page, st, lanes, legend_on, n_hdr)
    if moved is None:
        chk.warn("横に図形が多すぎて、間隔を確保できない。フェーズでページを分ける（slides:）")
    elif moved:
        chk.info(f"間隔の自動調整: {moved} 列の位置を調整した（auto_space: false で止められる）")
    L = Layout(st, lanes, phases, legend=legend_on, header_rows=n_hdr).build()

    draw_frame(slide, page, L, st, lanes, phases)
    tree = slide.shapes._spTree
    frame_end = len(tree)

    # --- ノード
    boxes: dict[str, Box] = {}
    extra_rects: dict = {}
    lane_by_id = {l["id"]: l for l in lanes}
    seen = set()
    for n in page["nodes"]:
        if n.get("id") in seen:
            raise SpecError(f"id が重複している: {n.get('id')}")
        seen.add(n.get("id"))
    for n in [n for n in page["nodes"] if "attach" not in n]:
        boxes[n["id"]] = draw_node(slide, n, L, st, lane_by_id, extra_rects)
    for n in [n for n in page["nodes"] if "attach" in n]:
        host = boxes.get(n["attach"])
        if host is None:
            raise SpecError(f"attach 先 '{n['attach']}' が見つからない（{n['id']}）")
        kind = norm_type(dict(n, type=n.get("type", "document")))
        w, h = node_size(dict(n, type=kind), st)
        # 親図形の右下の角に、親の文字を隠さない程度に重ねて置く
        dx, dy = attach_offset(host.right - host.left, w, h)
        n.update(type=kind, _cx=host.right + dx, _cy=host.bottom + dy, w=w, h=h)
        boxes[n["id"]] = draw_node(slide, n, L, st, lane_by_id, extra_rects)

    # --- uses のうち、真下（同じ列）にあるシステムは線で結ぶ。それ以外はバッジ
    node_by_id = {n["id"]: n for n in page["nodes"]}
    lined = set()
    for n in page["nodes"]:
        for u in n.get("uses") or []:
            s = boxes.get(u["store"])
            b = boxes[n["id"]]
            auto_line = s is not None and abs(s.cx - b.cx) < 0.02 and s.cy > b.cy
            if auto_line:
                # 間に別の図形があると線が突き抜けるので、そのときはバッジで示す
                for o in boxes.values():
                    if o.id in (s.id, b.id) or o.attach in (s.id, b.id):
                        continue
                    if _seg_hits_rect((b.cx, b.bottom), (b.cx, s.top),
                                      (o.left, o.top, o.right, o.bottom)):
                        auto_line = False
                        break
            if s is not None and u.get("line", auto_line):
                page["edges"].append({"from": n["id"], "to": u["store"], "ports": "bottom-top",
                                      "crud": u.get("crud"), "_from_uses": True})
                lined.add((n["id"], u["store"]))
    node_text = {n["id"]: n.get("short", n.get("text", n["id"])) for n in page["nodes"]}
    for n in page["nodes"]:
        if n.get("uses"):
            draw_use_badges(slide, n, boxes[n["id"]], st, node_text, extra_rects, lined)

    # --- 注記（赤枠）
    for k, note in enumerate(page.get("notes", [])):
        w = float(note["w"]) * L.unit
        h = float(note.get("h", 1)) * L.lane_h[note["lane"]]
        cx, cy = L.x_of(note["phase"], note["col"]), L.y_of(note["lane"], note.get("dy", 0))
        shp = add_rect(slide, cx - w / 2, cy - h / 2, w, h, st, note["text"],
                       fill=st["note_fill"], line=st["accent"], size=st["node_font_pt"],
                       align="left", width=1.25, anchor="top", name=f"注記:{k + 1}")
        extra_rects[f"注記{k + 1}"] = (cx - w / 2, cy - h / 2, cx + w / 2, cy + h / 2)
        if note.get("link"):
            tgt = boxes[note["link"]]
            add_connector(slide, straight_solution((cx, cy + h / 2), (tgt.right, tgt.top)), st,
                          start=(shp.shape_id, 2), tail=False, color=st["accent"],
                          dash=MSO_LINE_DASH_STYLE.DASH, name=f"注記線:{k + 1}")

    # --- 同じ辺に複数のデータ線・連携線が付くときは、辺に沿ってずらす（業務の流れは中央で合流）
    ends: dict = {}
    resolved = []
    for e in page["edges"]:
        a, b = boxes.get(e["from"]), boxes.get(e["to"])
        if a is None or b is None:
            raise SpecError(f"edge の端点が見つからない: {e}")
        fp, tp = (e["ports"].split("-") if "ports" in e else infer_ports(a, b))
        fp, tp = e.get("from_port", fp), e.get("to_port", tp)
        resolved.append((e, a, b, fp, tp))
        ends.setdefault((a.id, fp), []).append((len(resolved) - 1, "from"))
        ends.setdefault((b.id, tp), []).append((len(resolved) - 1, "to"))
    offsets: dict = {}
    for key, lst in ends.items():
        others = [x for x in lst if edge_kind(resolved[x[0]][0]) != "flow"]
        has_flow = len(others) < len(lst)
        n = len(others) + (1 if has_flow else 0)
        if n <= 1:
            continue
        slots = [(i - (n - 1) / 2) * 0.12 for i in range(n)]
        if has_flow:
            slots.sort(key=abs)
            slots = slots[1:]  # 中央は業務の流れに譲る
        for x, off in zip(others, slots):
            offsets[x] = off

    # --- エッジ
    conn_elems, overlays, edge_paths = [], [], []
    for idx, (e, a, b, fp, tp) in enumerate(resolved):
        kind = edge_kind(e)
        fo = float(e.get("from_offset", offsets.get((idx, "from"), 0)))
        to = float(e.get("to_offset", offsets.get((idx, "to"), 0)))
        S, E = a.port(fp, fo), b.port(tp, to)
        ds = DIRS[fp]
        arrive = (-DIRS[tp][0], -DIRS[tp][1])
        via = None
        if "via" in e:
            v = e["via"]
            if isinstance(v, dict) and "col" in v:
                via = L.x_of(v["phase"], v["col"])
            elif isinstance(v, dict) and "lane" in v:
                via = L.y_of(v["lane"], v.get("dy", 0))
            else:
                raise SpecError(f"via は {{phase, col}} か {{lane, dy}} で指定する: {e}")
        try:
            sol = solve_connector(S, ds, E, arrive, via)
        except SpecError:
            # 指定の辺どうしでは線を引けない位置関係。止まらずに、引ける辺の組を探して描く
            sol = None
            cand = [infer_ports(a, b)] + [(f, t) for f in DIRS for t in DIRS]
            for f2, t2 in cand:
                S2, E2 = a.port(f2, fo), b.port(t2, to)
                try:
                    sol = solve_connector(S2, DIRS[f2], E2, (-DIRS[t2][0], -DIRS[t2][1]), None)
                except SpecError:
                    continue
                chk.warn(f"線 {e['from']}→{e['to']} は ports {fp}-{tp} では引けないため、"
                         f"{f2}-{t2} で描いた（図形の位置か ports を見直す）")
                fp, tp, S, E, ds = f2, t2, S2, E2, DIRS[f2]
                break
            if sol is None:
                raise SpecError(f"線 {e['from']}→{e['to']} の経路が解けない（ports・位置を見直す）")
        e["_fp"], e["_tp"] = fp, tp
        start = (a.shape_id, SITE_TABLE[a.kind][fp]) if fo == 0 else None
        end = (b.shape_id, SITE_TABLE[b.kind][tp]) if to == 0 else None
        head, tail = False, True
        color, width, dash = st["line"], 1.0, None
        if kind == "data":
            crud = norm_crud(e.get("crud"))
            store_is_to = b.kind in STORES
            reads, writes = "R" in crud, bool(set(crud) & set("CUD"))
            # 参照は読む側（作業）へ、登録・更新はシステム側へ矢印を向ける
            to_store = writes or not crud
            to_task = reads
            tail = to_store if store_is_to else to_task
            head = to_task if store_is_to else to_store
            color, width = st["data_line"], 0.75
            dash = MSO_LINE_DASH_STYLE.DASH if crud == "R" else None
        elif kind == "integration":
            color = st["integration_line"]
        if e.get("dashed"):
            dash = MSO_LINE_DASH_STYLE.DASH
        prefix = {"flow": "流れ", "data": "データ", "integration": "連携"}.get(kind, kind)
        cxn = add_connector(slide, sol, st, start=start, end=end, head=head, tail=tail,
                            color=color, width=width, dash=dash,
                            name=f"{prefix}:{e['from']}→{e['to']}")
        conn_elems.append(cxn._element)
        overlays.append((e, sol, S, ds, kind, a, b))
        edge_paths.append((e, sol["points"]))

    # コネクタは図形の背面（表の直後）へ送る
    for i, el in enumerate(conn_elems):
        tree.remove(el)
        tree.insert(frame_end + i, el)

    # --- 記号・ラベル（最前面）
    used = {norm_type(n) for n in page["nodes"]}
    if used & {"start", "end"}:
        used.add("start")
    sys_lane_ids = {l["id"] for l in lanes if l.get("system")}
    sys_dec = [n for n in page["nodes"] if norm_type(n) == "decision"
               and n.get("lane") in sys_lane_ids]
    if sys_dec:
        used.add("sysdecision")
        if len(sys_dec) == sum(1 for n in page["nodes"] if norm_type(n) == "decision"):
            used.discard("decision")
    line_segs = [(p, q) for _, pts in edge_paths for p, q in zip(pts, pts[1:])]
    grid_segs = _grid_segs(L, lanes)
    for e, sol, S, ds, kind, a, b in overlays:
        tag = f"{e['from']}→{e['to']}"
        pts = sol["points"]
        if kind == "flow":
            used.add("flow")
        if kind == "integration":
            used.add("integration")
        if kind == "data" and e.get("crud"):
            crud = norm_crud(e["crud"])
            used.add("R" if crud == "R" else "CUD")
            if "R" in crud and crud != "R":
                used.add("R")
            # CRUD の文字をシステム寄りに置く
            store_end = b if b.kind in STORES else a
            total = sum(math.hypot(q[0] - p[0], q[1] - p[1]) for p, q in zip(pts, pts[1:]))
            (px, py), _ = point_along(pts, min(0.16, total / 2), from_end=(store_end is b))
            _, r = add_badge(slide, px, py, crud, st, f"CRUD:{tag}")
            extra_rects[f"crud:{tag}"] = r
        if kind in ("flow", "integration") and e.get("text"):
            (mx, my), d = longest_mid(pts)
            if e.get("text_at"):
                ta = e["text_at"]
                my = L.y_of(ta["lane"], ta.get("dy", 0))
                for p, q in zip(pts, pts[1:]):
                    if abs(p[0] - q[0]) < 1e-6 and min(p[1], q[1]) <= my <= max(p[1], q[1]):
                        mx, d = p[0], (0, 1)
                        break
            tw, th = _text_size(e["text"], st["edge_label_pt"])
            side = e.get("text_side", "auto" if not e.get("text_at") else
                         ("above" if d[0] != 0 else "right"))
            best = None
            if not e.get("text_at"):
                # 線の各区間の上下・左右を候補にし、線・境界線・図形にかからない所を選ぶ。
                # text_side の指定があれば、その側だけで線に沿って位置を探す
                occupied = [(b.left, b.top, b.right, b.bottom) for b in boxes.values()] + \
                    list(extra_rects.values())
                order = sorted(zip(pts, pts[1:]), key=lambda pq: -(abs(pq[1][0] - pq[0][0]) +
                                                                  abs(pq[1][1] - pq[0][1])))
                for p, q in order:
                    seg = abs(q[0] - p[0]) + abs(q[1] - p[1])
                    if seg < 1e-6:
                        continue
                    horiz = abs(q[1] - p[1]) < 1e-6
                    short = seg < (tw + 0.1 if horiz else th + 0.1)
                    for t in (0.5, 0.35, 0.65, 0.2, 0.8):
                        mx2, my2 = p[0] + (q[0] - p[0]) * t, p[1] + (q[1] - p[1]) * t
                        # 線のすぐ脇と、図形をよけて少し離した位置（far）の両方を候補にする
                        if horiz:
                            cands = [("above", mx2 - tw / 2, my2 - th - 0.02, 0),
                                     ("below", mx2 - tw / 2, my2 + 0.03, 0),
                                     ("above", mx2 - tw / 2, my2 - th - 0.24, 1),
                                     ("below", mx2 - tw / 2, my2 + 0.24, 1)]
                        else:
                            cands = [("right", mx2 + 0.04, my2 - th / 2, 0),
                                     ("left", mx2 - tw - 0.09, my2 - th / 2, 0)]
                        for sd, cx_, cy_, far in cands:
                            # 指定の側を優先する。ただし指定の側が線にかかり、反対側が空いて
                            # いれば反対側に置く（罰点は重なり1つ分より小さい）
                            r = (cx_, cy_, cx_ + tw + 0.05, cy_ + th)
                            score = (0.6 if side != "auto" and sd != side else 0) + \
                                _label_clash(r, line_segs, grid_segs, occupied, L) + \
                                (0.5 if short else 0) + (0.1 if t != 0.5 else 0) + 0.3 * far
                            if best is None or score < best[0] - 1e-9:
                                best = (score, cx_, cy_)
            if best is not None:
                lx, ly = best[1], best[2]
            elif side == "above":
                lx, ly = mx - tw / 2, my - th - 0.02
            elif side == "below":
                lx, ly = mx - tw / 2, my + 0.24
            elif side == "left":
                lx, ly = mx - tw - 0.09, my - th / 2
            else:
                lx, ly = mx + 0.04, my - th / 2
            color = st["integration_line"] if kind == "integration" else "000000"
            add_label(slide, lx, ly, tw + 0.05, th, e["text"], st, st["edge_label_pt"],
                      f"線ラベル:{tag}", color=color, align="left")
            extra_rects[f"text:{tag}"] = (lx, ly, lx + tw + 0.05, ly + th)
        if "mail" in e:
            used.add("mail")
            # mail: true や mail: {text: …} のように lane を省いたら、線のいちばん長い
            # 縦の部分の中ほどに置く
            m = e["mail"] if isinstance(e["mail"], dict) else {}
            vsegs = [(abs(q[1] - p[1]), p, q) for p, q in zip(pts, pts[1:])
                     if abs(p[0] - q[0]) < 1e-6 and abs(q[1] - p[1]) > 1e-6]
            if m.get("lane") is not None:
                lane_ids = {l["id"] for l in lanes}
                if m["lane"] not in lane_ids:
                    raise SpecError(f"線 {tag} の mail の lane「{m['lane']}」がレーンにない"
                                    f"（使えるのは {', '.join(map(str, lane_ids))}）")
                my = L.y_of(m["lane"], m.get("dy", 0))
            elif vsegs:
                # 候補: 縦の部分（長い順）が通るレーンの中央（境界線に乗らない）と、縦の部分の中ほど。
                # 図形・文字に重ならない最初の候補を使う。どれも重なるなら最初の候補
                occupied = [(b2.left, b2.top, b2.right, b2.bottom) for b2 in boxes.values()] + \
                    list(extra_rects.values())
                cands = []
                for _, p, q in sorted(vsegs, key=lambda s: -s[0]):
                    lo, hi = min(p[1], q[1]) + 0.15, max(p[1], q[1]) - 0.15
                    mid = (p[1] + q[1]) / 2
                    cs = [c for c in (L.y_of(l["id"], 0) for l in lanes) if lo <= c <= hi]
                    cands += [(p[0], c) for c in sorted(cs, key=lambda c: abs(c - mid))]
                    cands.append((p[0], mid))
                my = cands[0][1]
                for cx_, cy_ in cands:
                    r = (cx_ - 0.12, cy_ - 0.08, cx_ + 0.12, cy_ + 0.08)
                    if not any(_rects_overlap(r, o, pad=0.03) for o in occupied):
                        my = cy_
                        break
            else:
                my = S[1]
            mx = None
            for p, q in zip(pts, pts[1:]):
                if abs(p[0] - q[0]) < 1e-6 and min(p[1], q[1]) - 1e-6 <= my <= max(p[1], q[1]) + 1e-6:
                    mx = p[0]
                    break
            if mx is None:
                chk.warn(f"mail の位置が線の縦の部分にない: {tag}（mail の lane/dy を見直す。"
                         f"縦の部分がない線なら ports を変えて縦に通す）")
                mx = S[0]
            add_mail(slide, mx, my, st, name=f"メール:{tag}")
            extra_rects[f"mail:{tag}"] = (mx - 0.12, my - 0.08, mx + 0.12, my + 0.08)
            if m.get("text"):
                tw, th = _text_size(m["text"], st["edge_label_pt"])
                # text_side の指定がなければ、記号の右と左のうち、線・境界線・図形に
                # かからないほうに置く（同じなら右）
                if m.get("text_side") in ("left", "right"):
                    left_side = m["text_side"] == "left"
                else:
                    occupied = [(b2.left, b2.top, b2.right, b2.bottom)
                                for b2 in boxes.values()] + list(extra_rects.values())
                    rr = (mx + 0.15, my - th / 2, mx + 0.2 + tw, my + th / 2)
                    rl = (mx - 0.2 - tw, my - th / 2, mx - 0.15, my + th / 2)
                    left_side = _label_clash(rl, line_segs, grid_segs, occupied, L) < \
                        _label_clash(rr, line_segs, grid_segs, occupied, L)
                lx = mx - 0.15 - tw - 0.05 if left_side else mx + 0.15
                add_label(slide, lx, my - th / 2, tw + 0.05, th, m["text"], st,
                          st["edge_label_pt"], f"受け渡し:{tag}",
                          align="right" if left_side else "left")
                extra_rects[f"handoff:{tag}"] = (lx, my - th / 2, lx + tw + 0.05, my + th / 2)
        if e.get("label"):
            # 判断の出口ラベル。始点のすぐ外側（横向きなら線の上、縦向きなら線の左）に置く。
            # ほかの文字や図形にかかるときだけ、線の反対側に置く
            tw, th = _text_size(e["label"], st["edge_label_pt"])
            lw, lh = tw + 0.04, th
            if ds[0] != 0:
                lx = S[0] + ds[0] * (0.04 + lw / 2) - lw / 2
                ly = S[1] - lh - 0.01
            else:
                lx = S[0] - lw - 0.02
                ly = S[1] + ds[1] * (0.03 + lh / 2) - lh / 2
            occupied = [(b2.left, b2.top, b2.right, b2.bottom)
                        for b2 in boxes.values()] + list(extra_rects.values())
            other = (lx, S[1] + 0.01) if ds[0] != 0 else (S[0] + 0.02, ly)
            here, there = (sum(_rects_overlap((x, y, x + lw, y + lh), o, 0.0) for o in occupied)
                           for x, y in ((lx, ly), other))
            if there < here:
                lx, ly = other
            add_label(slide, lx, ly, lw, lh, e["label"], st, st["edge_label_pt"],
                      f"分岐ラベル:{tag}")
            extra_rects[f"label:{tag}"] = (lx, ly, lx + lw, ly + lh)
    for n in page["nodes"]:
        if n.get("uses"):
            for u in n["uses"]:
                crud = norm_crud(u.get("crud"))
                if crud:
                    used.add("R" if crud == "R" else "CUD")
        if n.get("check"):
            used.add("check")
    used.discard("tag")

    if legend_on:
        draw_legend(slide, used, L, st)
    check_page(chk, page, boxes, edge_paths, L, st, extra_rects, lanes)
    return page, lanes


# ---------------------------------------------------------------- エントリポイント
def build(spec: dict, template: str | None = None):
    st = dict(DEFAULT_STYLE)
    st.update(spec.get("style") or {})
    prs = Presentation(template) if template else Presentation()
    if template:
        st["slide_w"] = prs.slide_width / EMU_PER_IN
        st["slide_h"] = prs.slide_height / EMU_PER_IN
    else:
        prs.slide_width, prs.slide_height = emu(st["slide_w"]), emu(st["slide_h"])
    pages = spec.get("slides") or [spec]
    warnings, notes = [], []
    offpage = {}  # 別ページへの結合子: ref → {"exit": [続き先へ出ていくページ], "entry": [続き元から入ってくるページ]}
    lane_order = []  # これまでのページに出たレーンの並び（ページをまたいで上下を入れ替えない）
    for i, page in enumerate(pages, start=1):
        # 複数ページのとき、共通の lanes/phases/header はページで上書きできる
        merged = {k: v for k, v in spec.items() if k != "slides"}
        merged.update(page)
        merged["_page_no"], merged["_pages"] = i, len(pages)
        chk = Checker(i)
        done, lanes = render_page(prs, merged, st, chk)
        ids_here = [l["id"] for l in lanes]
        seen = [x for x in ids_here if x in lane_order]
        if seen != sorted(seen, key=lane_order.index):
            chk.warn(f"レーンの上下の並びが前のページと違う（{' / '.join(map(str, seen))}）。"
                     f"ページをまたいで同じ担当は同じ順に並べる（そのページに出ない担当は省いてよい）")
        for x in ids_here:
            if x not in lane_order:
                # 新しいレーンは、このページで直前にあるレーンの後ろに入れる
                prev = [y for y in ids_here[:ids_here.index(x)] if y in lane_order]
                lane_order.insert(lane_order.index(prev[-1]) + 1 if prev else 0, x)
        flow_in ={e["to"] for e in done["edges"] if edge_kind(e) == "flow"}
        for n in done["nodes"]:
            if norm_type(n) == "offpage":
                ref = str(n.get("ref", n.get("text", n["id"])))
                side = "exit" if n["id"] in flow_in else "entry"  # 線が入る結合子＝このページから出ていく
                offpage.setdefault(ref, {"exit": [], "entry": []})[side].append(i)
        notes += chk.notes
        if merged.get("crud_matrix"):
            rows, stores = collect_crud(done, lanes)
            if rows:
                render_crud_slide(prs, done, st, rows, stores)
            else:
                chk.warn("crud_matrix: true だが、CRUD を書いた線・uses がない")
        warnings += chk.items
    for ref, d in offpage.items():
        if not d["exit"] or not d["entry"]:
            have = "出ていく側" if d["exit"] else "入ってくる側"
            warnings.append(f"別ページへの結合子「{ref}」が{have}しかない（p{(d['exit'] or d['entry'])[0]}）。"
                            f"続き先のページにも同じ ref の offpage を置く")
    return prs, warnings, notes


def main(argv=None):
    ap = argparse.ArgumentParser(description="YAML 定義からスイムレーン業務フローの pptx を作る")
    ap.add_argument("spec")
    ap.add_argument("-o", "--out", required=True)
    ap.add_argument("--template", help="スライドサイズ・マスターを流用する pptx")
    ap.add_argument("--strict", action="store_true", help="警告があれば終了コード 1")
    args = ap.parse_args(argv)
    spec = yaml.load(Path(args.spec).read_text(encoding="utf-8"), Loader=SpecLoader)
    try:
        prs, warnings, notes = build(spec, args.template)
    except SpecError as ex:
        print(f"定義エラー: {ex}", file=sys.stderr)
        return 2
    if not args.template:  # python-pptx のひな形に入っている作者名などを残さない
        import datetime
        cp = prs.core_properties
        cp.author = cp.last_modified_by = cp.comments = ""
        cp.title = Path(args.out).stem
        cp.created = cp.modified = datetime.datetime.now(datetime.timezone.utc).replace(tzinfo=None)
    prs.save(args.out)
    print(f"出力: {args.out}")
    for m in notes:
        print(f"情報: {m}")
    for w in warnings:
        print(f"警告: {w}")
    print(f"検査: 警告 {len(warnings)} 件")
    return 1 if (args.strict and warnings) else 0


if __name__ == "__main__":
    sys.exit(main())
