#!/usr/bin/env python3
"""报价单截图/照片 -> CSV -> (可选)直接体检报告

本地 OCR: RapidOCR (PP-OCR ONNX 版, 中英默认, 模型随包, 不上传图片)
安装: python3 -m venv ~/workspace/.venv-ocr && ~/workspace/.venv-ocr/bin/pip install rapidocr onnxruntime pillow
用法:
  ~/workspace/.venv-ocr/bin/python ocr_quote.py 商家A截图.png [-o a.csv]
  ~/workspace/.venv-ocr/bin/python ocr_quote.py A1.png A2.png --compare 商家B.xlsx --names 商家A 商家B -o report.md
多张图视为同一商家多页, 行合并输出。
"""
import argparse, csv, pathlib, re, sys

COLS = ["项目", "规格", "单位", "数量", "单价", "金额"]
HEADER_KEYS = {
    0: ("项目", "名称", "品名"),
    1: ("规格", "材质", "备注", "说明"),
    2: ("单位",),
    3: ("数量",),
    4: ("单价",),
    5: ("金额", "小计", "总价"),
}
# OCR 常见误读纠正(只在对应列/语境下用, 不全局替换)
UNIT_FIX = {"本": "平", "坪": "平", "㎡": "平", "m2": "平", "M2": "平", "平米": "平",
            "延米": "米", "个个": "个", "套套": "套", "项项": "项"}
ITEM_FIX = [("柜内板", "柜门板"), ("内板", "门板"), ("衣柜内", "衣柜门"), ("鞋柜内", "鞋柜门"),
            ("橱柜内", "橱柜门"), ("柜内", "柜门"), ("见光版", "见光板"), ("踢脚线线", "踢脚线"),
            ("铰链链", "铰链"), ("拉手手", "拉手"), ("台面面", "台面"), ("投影面枳", "投影面积"),
            ("展开面枳", "展开面积"), ("颗粒版", "颗粒板"), ("多层版", "多层板")]
NUM_FIX = str.maketrans({"O": "0", "o": "0", "l": "1", "I": "1", "|": "1", "，": ",", "。": ".",
                         "¥": "", "￥": "", "元": "", " ": ""})


def ocr_cells(engine, path):
    result = engine(str(path))
    cells = []
    if result.txts:
        for box, text, score in zip(result.boxes, result.txts, result.scores):
            xs = [p[0] for p in box]; ys = [p[1] for p in box]
            cells.append(dict(text=text.strip(), score=float(score),
                              cx=sum(xs) / 4, cy=sum(ys) / 4,
                              h=max(ys) - min(ys), x0=min(xs)))
    return [c for c in cells if c["text"]]


def cluster_rows(cells):
    if not cells:
        return []
    heights = sorted(c["h"] for c in cells)
    tol = max(10.0, heights[len(heights) // 2] * 0.6)
    rows = []
    for c in sorted(cells, key=lambda c: c["cy"]):
        if rows and abs(c["cy"] - rows[-1][0]) <= tol:
            rows[-1][1].append(c)
            n = len(rows[-1][1])
            rows[-1][0] += (c["cy"] - rows[-1][0]) / n
        else:
            rows.append([c["cy"], [c]])
    return [sorted(r[1], key=lambda c: c["cx"]) for r in rows]


def find_header(rows):
    """返回 (行下标, {列号: 表头中心x}) ; 找不到返回 (None, {})"""
    for i, row in enumerate(rows[:12]):
        hits = {}
        for c in row:
            for col, words in HEADER_KEYS.items():
                if col not in hits and any(w in c["text"] for w in words):
                    hits[col] = c["cx"]
        if 0 in hits and (4 in hits or 5 in hits) and len(hits) >= 3:
            xs = [hits[c] for c in sorted(hits)]
            if xs == sorted(xs):
                return i, hits
    return None, {}


def column_bounds(hits, width_hint):
    """按表头中心生成列分界; 缺失列按已知列位置插值/外推"""
    known = sorted(hits.items())  # [(col, cx)]
    centers = {}
    for col in range(6):
        if col in hits:
            centers[col] = hits[col]
        else:
            before = [kv for kv in known if kv[0] < col]
            after = [kv for kv in known if kv[0] > col]
            if before and after:
                (c1, x1), (c2, x2) = before[-1], after[0]
                centers[col] = x1 + (x2 - x1) * (col - c1) / (c2 - c1)
            elif before:
                centers[col] = before[-1][1] + 90 * (col - before[-1][0])
            elif after:
                centers[col] = after[0][1] - 90 * (after[0][0] - col)
    bounds = []
    for col in range(6):
        lo = 0 if col == 0 else (centers[col - 1] + centers[col]) / 2
        hi = width_hint if col == 5 else (centers[col] + centers[col + 1]) / 2
        bounds.append((lo, hi))
    return bounds


def fix_number(s, warnings=None, where=""):
    raw = s
    s = s.translate(NUM_FIX).replace(",", "")
    nums = re.findall(r"-?\d+(?:\.\d+)?", s)
    if not nums:
        return ""
    val = float(nums[0])
    if "万" in raw:
        val *= 10000
        if warnings is not None:
            warnings.append(f"{where}「{raw}」含万字,已按 {val:,.0f} 换算,请核对")
    if len(nums) > 1 and warnings is not None:
        warnings.append(f"{where}「{raw}」有多个数字,只取了第一个 {nums[0]},请人工核对")
    return str(int(val)) if val == int(val) else str(val)


def fix_item(s):
    for bad, good in ITEM_FIX:
        s = s.replace(bad, good)
    return s


def rows_to_table(rows, header_idx, hits):
    width = max((c["cx"] for r in rows for c in r), default=1000) + 200
    if header_idx is not None:
        bounds = column_bounds(hits, width)
        data_rows = rows[header_idx + 1:]
    else:
        # 无表头: 按 x 位置粗分 6 列(项目占左半, 数字列在右)
        bounds = [(width * a, width * b) for a, b in
                  [(0, .30), (.30, .55), (.55, .63), (.63, .72), (.72, .85), (.85, 1.01)]]
        data_rows = rows
    table, warnings = [], []
    for row in data_rows:
        cols = [""] * 6
        for c in row:
            col = next((i for i, (lo, hi) in enumerate(bounds) if lo <= c["cx"] < hi), 5)
            cols[col] = (cols[col] + " " + c["text"]).strip() if cols[col] else c["text"]
            if c["score"] < 0.85:
                warnings.append(f"低置信度识别「{c['text']}」({c['score']:.2f}),请人工核对")
        if not cols[0]:
            # 项目列空但有数字: 多半是上一行规格/金额错位, 拼到上一行规格
            if table and any(cols[1:]):
                table[-1][1] = (table[-1][1] + " " + " ".join(x for x in cols[1:] if x)).strip()
            continue
        cols[0] = fix_item(cols[0])
        cols[1] = fix_item(cols[1])
        cols[2] = UNIT_FIX.get(cols[2].strip(), cols[2].strip())
        for i in (3, 4, 5):
            cols[i] = fix_number(cols[i], warnings, f"「{cols[0]}」{COLS[i]}列")
        # 算术拦截: 数量x单价与金额对不上大概率是OCR误读数字
        try:
            q, pr, amt = float(cols[3] or 0), float(cols[4] or 0), float(cols[5] or 0)
            if q and pr and amt and abs(q * pr - amt) > max(1.0, abs(amt) * 0.01):
                warnings.append(f"「{cols[0]}」数量x单价={q*pr:,.0f} 与金额 {amt:,.0f} 对不上,疑似OCR误读,请对原图核对")
        except ValueError:
            pass
        table.append(cols)
    return table, warnings


def image_to_table(engine, path):
    cells = ocr_cells(engine, path)
    if not cells:
        raise ValueError(f"{path} 没识别到文字,请发清晰、完整的报价单截图(一页一张)")
    rows = cluster_rows(cells)
    header_idx, hits = find_header(rows)
    table, warnings = rows_to_table(rows, header_idx, hits)
    if header_idx is None:
        warnings.append("没找到表头行,已按位置粗分列,请人工核对列是否对齐")
    if not table:
        raise ValueError(f"{path} 识别到了文字但没拼出报价行,请确认截图里有报价表")
    return table, warnings


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("images", nargs="+", help="同一商家的报价截图/照片(可多页)")
    ap.add_argument("-o", "--out", default=None, help="输出 CSV 或报告 .md 路径")
    ap.add_argument("--compare", nargs="*", default=None,
                    help="其他商家报价文件(.xlsx/.csv/截图),给了就直接出体检报告")
    ap.add_argument("--names", nargs="*", default=None, help="商家名: 第一个是截图商家,其余对应 --compare")
    a = ap.parse_args()
    try:
        from rapidocr import RapidOCR
    except ImportError:
        sys.exit("缺 RapidOCR: python3 -m venv ~/workspace/.venv-ocr && "
                 "~/workspace/.venv-ocr/bin/pip install rapidocr onnxruntime pillow")
    engine = RapidOCR()
    table, warnings = [], []
    for img in a.images:
        t, w = image_to_table(engine, img)
        t = [r for r in t if r[0] not in ("项目", "名称", "品名")
             and not (any(k in r[0] for k in ("小计", "本页合计")))]
        table += t
        warnings += [f"{pathlib.Path(img).name}: {x}" for x in w]
    for w in warnings:
        print(f"⚠️ {w}", file=sys.stderr)

    if a.compare is not None:
        sys.path.insert(0, str(pathlib.Path(__file__).parent))
        import quote_check as qc
        names = a.names or ["截图商家"] + [pathlib.Path(p).stem for p in a.compare]
        if len(names) != 1 + len(a.compare):
            ap.error("--names 数量须等于 1 + --compare 文件数")
        merchants = [(names[0], qc._rows_to_items([COLS] + table))]
        for name, path in zip(names[1:], a.compare):
            if pathlib.Path(path).suffix.lower() in (".png", ".jpg", ".jpeg", ".webp", ".bmp"):
                t2, w2 = image_to_table(engine, path)
                for w in w2:
                    print(f"⚠️ {pathlib.Path(path).name}: {w}", file=sys.stderr)
                merchants.append((name, qc._rows_to_items([COLS] + t2)))
            else:
                merchants.append((name, qc.load(path)))
        report = qc.render(merchants, qc.analyze(merchants))
        report = "> ⚠️ 本报告含截图OCR转表数据,未经人工核对原图前不要当正式报价交付。\n\n" + report
        if warnings:
            report += "\n## OCR 识别提醒(截图转表,交付前人工核一遍)\n" + \
                      "\n".join(f"- {w}" for w in warnings) + "\n"
        if a.out:
            pathlib.Path(a.out).write_text(report, encoding="utf-8")
            print(f"written {a.out}")
        else:
            print(report)
    else:
        out = a.out or "ocr_quote.csv"
        with open(out, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(COLS)
            for r in table:
                w.writerow(["'" + c if c[:1] in "=+@\t" or (c[:1] == "-" and not c[1:2].isdigit()) else c
                            for c in r])
        print(f"written {out} ({len(table)} rows)")


if __name__ == "__main__":
    main()
