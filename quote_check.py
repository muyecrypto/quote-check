#!/usr/bin/env python3
"""全屋定制报价体检 MVP
输入: 2-3 份商家报价 CSV/XLSX(列: 项目,规格,单位,数量,单价,金额;表头可不在首行)
输出: Markdown 体检报告 —— 口径提示 / 缺项(潜在增项) / 同项价差红旗 / 谈判话术
用法: python3 quote_check.py 商家A.csv 商家B.csv [-o report.md] [--names A B]
"""
import csv, sys, argparse, pathlib, re, zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict

SYNONYMS = {
    "柜体": ["柜身", "箱体", "柜体板"],
    "柜门": ["门板", "柜门板", "掩门"],
    "见光板": ["见光面", "侧封板", "外露侧板"],
    "收口条": ["收口板", "收边条"],
    "踢脚线": ["踢脚板", "地脚线"],
    "顶线": ["顶封板", "上封板"],
    "铰链": ["合页", "门铰"],
    "滑轨": ["抽屉轨道", "导轨", "三节轨"],
    "拉手": ["把手"],
    "挂衣杆": ["挂衣通", "衣通"],
    "层板": ["隔板", "活动层板"],
    "抽屉": ["抽屉盒", "抽盒"],
    "拉直器": ["调直器", "防变形器"],
    "灯带": ["感应灯", "柜内灯"],
    "台面": ["石英石台面", "岩板台面"],
    "水槽": ["洗菜盆", "台下盆"],
    "龙头": ["水龙头", "抽拉龙头"],
    "玻璃门": ["玻璃柜门", "长虹玻璃门"],
    "背板": ["后背板", "柜背板"],
    "五金": ["五金件", "基础五金"],
    "碗篮": ["碗碟篮", "橱柜拉篮"],
    "调味篮": ["调味拉篮", "侧拉篮"],
    "挡水条": ["后挡水", "前挡水"],
    "护墙板": ["木饰面板", "墙板"],
}
ALIAS = {a: std for std, alts in SYNONYMS.items() for a in alts}

CHECKLIST = {
    "衣柜": ["柜体", "柜门", "铰链", "拉手", "挂衣杆", "层板", "见光板", "收口条", "踢脚线", "拉直器"],
    "橱柜": ["柜体", "柜门", "台面", "水槽", "龙头", "铰链", "拉手", "踢脚线", "抽屉"],
    "鞋柜": ["柜体", "柜门", "层板", "铰链", "拉手", "见光板"],
    "书柜": ["柜体", "柜门", "层板", "铰链", "拉手"],
    "榻榻米": ["柜体", "柜门", "抽屉", "铰链"],
    "阳台柜": ["柜体", "柜门", "铰链", "拉手", "台面"],
    "餐边柜": ["柜体", "柜门", "抽屉", "层板", "灯带", "见光板"],
    "电视柜": ["柜体", "柜门", "抽屉", "铰链"],
}
CALIBER = {
    "投影面积": "按柜子正面投影算,内部层板/抽屉常另收费,问清含几个抽屉、几块层板",
    "展开面积": "按板材展开算,总价通常比投影口径高,两家口径不同不能直接比总价",
    "延米": "橱柜按延米算,问清地柜/吊柜是否分开、台面是否包含",
    "套餐": "套餐含多少平、超出单价多少、套餐内板材/五金品牌,三问必问",
    "另计": "出现'另计'的项目下单前必须问清金额,否则结算时被动",
    "赠送": "赠送项问清品牌型号和是否写进合同,口头赠送不算数",
}

def norm(name):
    n = re.sub(r"[\s\-_/()\[\]]", "", name or "")
    # 先查长别名,避免'石英石台面'被'台面'以外的短词误吞;标准名按长度降序
    for alias in sorted(ALIAS, key=len, reverse=True):
        if alias in n:
            return ALIAS[alias]
    for std in sorted(SYNONYMS, key=len, reverse=True):
        if std in n:
            return std
    return n

def num(x):
    try:
        return float(re.sub(r"[^\d.\-]", "", str(x or "")) or 0)
    except ValueError:
        return 0.0

def _rows_to_items(raw):
    raw = [r for r in raw if any(str(c).strip() for c in r)]
    col = {"item": 0, "spec": 1, "unit": 2, "qty": 3, "price": 4, "amount": 5}
    keys = {"item": ("项目", "名称", "品名"), "spec": ("规格", "材质", "备注"),
            "unit": ("单位",), "qty": ("数量",), "price": ("单价",), "amount": ("金额", "小计", "总价")}
    # 表头可能在标题/商家信息行下方:扫描前15行,取命中最多且含项目+单价/金额的一行
    best = None
    for idx, r in enumerate(raw[:15]):
        hits = {}
        for k, words in keys.items():
            for i, h in enumerate(r):
                if any(w in str(h) for w in words):
                    hits[k] = i
                    break
        if "item" in hits and ("price" in hits or "amount" in hits):
            if best is None or len(hits) > len(best[1]):
                best = (idx, hits)
    if best:
        col.update(best[1])
        raw = raw[best[0] + 1:]
    rows = []
    for r in raw:
        def cell(k):
            i = col[k]
            return str(r[i]).strip() if i < len(r) and r[i] is not None else ""
        item = cell("item")
        if not item or item in ("项目", "名称", "品名"):
            continue
        if any(w in item for w in ("合计", "总计", "总金额", "应付金额")):
            continue  # 合计行不是明细,计入会把总价翻倍
        q, pr, a = num(cell("qty")), num(cell("price")), num(cell("amount"))
        warn = ""
        if any("\x00FORMULA_NOCACHE" in str(c) for c in r):
            warn = "有公式单元格无缓存值,金额已按数量x单价估算,请与原表核对"
        if q and pr and a and abs(q * pr - a) > max(1.0, a * 0.01):
            warn = (warn + ";" if warn else "") + f"数量x单价={q*pr:,.0f} 与金额 {a:,.0f} 对不上"
        if cell("amount") in ("", "\x00FORMULA_NOCACHE") and q and pr:
            a = q * pr  # 金额格真写0=免费项,不改写
        rows.append(dict(item=item, key=norm(item), spec=cell("spec"), unit=cell("unit"),
                         qty=q, price=pr, amount=a, warn=warn))
    return rows

_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
       "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
       "pr": "http://schemas.openxmlformats.org/package/2006/relationships"}

def _col_idx(ref):
    n = 0
    for ch in ref:
        if ch.isalpha():
            n = n * 26 + ord(ch.upper()) - 64
        else:
            break
    return n - 1

def _xlsx_sheets(path):
    """标准库读 xlsx,返回 [(sheet名, 二维行, 合并区列表)]。公式只读缓存值,无缓存报错不猜。"""
    try:
        z = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        raise ValueError(f"{path} 不是有效的 .xlsx(老 .xls 请在 Excel/WPS 里另存为 .xlsx)")
    shared = []
    if "xl/sharedStrings.xml" in z.namelist():
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
        for si in root.findall("m:si", _NS):
            shared.append("".join(t.text or "" for t in si.iter(f"{{{_NS['m']}}}t")))
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = {}
    if "xl/_rels/workbook.xml.rels" in z.namelist():
        rr = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        for rel in rr.findall("pr:Relationship", _NS):
            rels[rel.get("Id")] = rel.get("Target")
    sheets = []
    for sh in wb.iter(f"{{{_NS['m']}}}sheet"):
        name = sh.get("name") or "sheet"
        target = rels.get(sh.get(f"{{{_NS['r']}}}id"), "")
        target = target.lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target
        if target not in z.namelist():
            continue
        root = ET.fromstring(z.read(target))
        merges = [mc.get("ref") for mc in root.iter(f"{{{_NS['m']}}}mergeCell")]
        raw_by_idx = {}
        for row in root.iter(f"{{{_NS['m']}}}row"):
            r_idx = int(row.get("r")) - 1 if (row.get("r") or "").isdigit() else len(raw_by_idx)
            cells = {}
            for c in row.findall("m:c", _NS):
                ref = c.get("r") or ""
                t = c.get("t")
                f = c.find("m:f", _NS)
                v = c.find("m:v", _NS)
                if t == "inlineStr":
                    is_el = c.find("m:is", _NS)
                    val = "".join(x.text or "" for x in is_el.iter(f"{{{_NS['m']}}}t")) if is_el is not None else ""
                elif v is None or v.text is None:
                    # 公式无缓存值(openpyxl等生成的文件常见):不整表报错,
                    # 标记后由上层按数量x单价估算并在报告里提示核对
                    val = "\x00FORMULA_NOCACHE" if f is not None else ""
                elif t == "s":
                    i = int(v.text)
                    if i >= len(shared):
                        raise ValueError(f"{path} 的 {name}!{ref} 共享字符串索引越界,文件可能损坏")
                    val = shared[i]
                elif t == "e":
                    raise ValueError(f"{path} 的 {name}!{ref} 是错误值 {v.text},请商家修正后重发")
                else:
                    val = v.text
                cells[_col_idx(ref)] = val
            if cells:
                raw_by_idx[r_idx] = [cells.get(i, "") for i in range(max(cells) + 1)]
        raw = [raw_by_idx.get(i, []) for i in range(max(raw_by_idx) + 1)] if raw_by_idx else []
        sheets.append((name, raw, merges))
    if not sheets:
        raise ValueError(f"{path} 里没找到可读的工作表")
    return sheets

def _header_score(raw):
    keys = ("项目", "名称", "品名", "规格", "单位", "数量", "单价", "金额")
    return max((sum(1 for h in r if any(k in str(h) for k in keys)) for r in raw[:15]), default=0)

def _apply_merges(raw, merges):
    head_idx = next((i for i, r in enumerate(raw[:15])
                     if any("项目" in str(h) or "名称" in str(h) for h in r)), None)
    if head_idx is None:
        return raw
    text_cols = {i for i, h in enumerate(raw[head_idx])
                 if any(w in str(h) for w in ("项目", "名称", "品名", "规格", "材质", "备注", "单位"))}
    for ref in merges or []:
        m = re.match(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", ref or "")
        if not m:
            continue
        c1, r1, c2, r2 = _col_idx(m.group(1)), int(m.group(2)) - 1, _col_idx(m.group(3)), int(m.group(4)) - 1
        if r1 >= len(raw) or c1 not in text_cols:
            continue
        val = raw[r1][c1] if c1 < len(raw[r1]) else ""
        if not val:
            continue
        for r in range(r1 + 1, min(r2, len(raw) - 1) + 1):
            while len(raw[r]) <= c1:
                raw[r].append("")
            if not str(raw[r][c1]).strip():
                raw[r][c1] = val
    return raw

def load(path):
    suffix = pathlib.Path(path).suffix.lower()
    if suffix == ".xlsx":
        sheets = _xlsx_sheets(path)
        scored = sorted(sheets, key=lambda s: _header_score(s[1]), reverse=True)
        if len(scored) > 1 and _header_score(scored[0][1]) >= 3 and _header_score(scored[0][1]) == _header_score(scored[1][1]):
            raise ValueError(f"{path} 有多个像报价表的工作表({scored[0][0]}/{scored[1][0]}),请只保留报价表或拆成单表文件")
        if _header_score(scored[0][1]) < 3:
            raise ValueError(f"{path} 没找到报价表头(项目/数量/单价/金额),请确认发的是报价表而不是说明页")
        rows = _rows_to_items(_apply_merges(scored[0][1], scored[0][2]))
        if not rows or not any(r["amount"] > 0 for r in rows):
            raise ValueError(f"{path} 的「{scored[0][0]}」表没读到有效报价明细,请检查表头与金额列")
        return rows
    if suffix in (".csv", ".tsv", ".txt"):
        raw = None
        for enc in ("utf-8-sig", "gbk"):
            try:
                with open(path, encoding=enc, newline="") as f:
                    raw = list(csv.reader(f, delimiter="\t" if suffix == ".tsv" else ","))
                break
            except UnicodeDecodeError:
                continue
        if raw is None:
            raise ValueError(f"{path} 编码无法识别,请另存为 UTF-8 CSV 或 .xlsx")
        return _rows_to_items(raw)
    raise ValueError(f"不支持 {suffix or '无扩展名'} 文件:{path}(支持 .xlsx/.csv;.xls 请另存为 .xlsx)")

def analyze(merchants):
    f = {"totals": {}, "missing": defaultdict(list), "price_flags": [],
         "only_in": defaultdict(list), "caliber": defaultdict(set)}
    by_key = {}
    for name, rows in merchants:
        f["totals"][name] = sum(r["amount"] for r in rows)
        keys = {r["key"] for r in rows}
        text = " ".join(r["item"] + r["spec"] for r in rows)
        for kw in CALIBER:
            if kw in text:
                f["caliber"][name].add(kw)
        for cat, subs in CHECKLIST.items():
            if cat in text:
                for sub in subs:
                    aliases = [sub] + SYNONYMS.get(sub, [])
                    if sub not in keys and not any(a in text for a in aliases):
                        f["missing"][name].append((cat, sub))
        for r in rows:
            # 同商家同标准名多行: 保留金额最大一行做单价对比,避免衣柜/鞋柜柜门互相覆盖时取到小行
            cur = by_key.setdefault(r["key"], {}).get(name)
            if cur is None or r["amount"] > cur["amount"]:
                by_key[r["key"]][name] = r
    names = [n for n, _ in merchants]
    texts = {n: " ".join(r["item"] + r["spec"] for r in rows) for n, rows in merchants}
    for key, per in sorted(by_key.items()):
        units = {r["unit"] for r in per.values()}
        prices = {n: r["price"] for n, r in per.items() if r["price"] > 0} if len(units) == 1 else {}
        if len(prices) >= 2:
            lo, hi = min(prices.values()), max(prices.values())
            if lo > 0 and (hi - lo) / lo >= 0.20:
                f["price_flags"].append((key, prices, (hi - lo) / lo))
        if len(per) == 1 and len(names) >= 2:
            only = next(iter(per))
            # 只报标准子项;整柜打包行(玄关鞋柜等)不是漏报信号,报了只会刷屏
            if key in SYNONYMS and per[only]["amount"] >= 200 and not any(a in texts[n] for n in names if n != only for a in [key] + SYNONYMS.get(key, [])):
                f["only_in"][only].append((key, per[only]["amount"]))
    return f

def render(merchants, f):
    names = [n for n, _ in merchants]
    out = ["# 全屋定制报价体检报告", "",
           "> 本报告只做口径统一与缺项提示,不判定商家是否欺诈、不替代合同审核。所有金额以商家书面确认为准。", "",
           "## 一、总价先别急着比"]
    for n in names:
        cal = "、".join(sorted(f["caliber"].get(n, []))) or "未检出口径关键词,请人工确认计价方式"
        out.append(f"- **{n}**:报价合计 ¥{f['totals'][n]:,.0f};检出口径词:{cal}")
        for kw in sorted(f["caliber"].get(n, [])):
            out.append(f"  - 「{kw}」:{CALIBER[kw]}")
    warns = [(n, r) for n, rows in merchants for r in rows if r.get("warn")]
    if warns:
        out += ["", "## 算术核验(先确认数据读对了)"]
        for n, r in warns:
            out.append(f"- {n}「{r['item']}」:{r['warn']},请核对原报价单。")
    out += ["", "## 二、缺项预警(最容易变成增项的地方)"]
    any_missing = False
    for n in names:
        miss = f["missing"].get(n, [])
        if miss:
            any_missing = True
            out.append(f"### {n}")
            seen = set()
            for cat, sub in miss:
                if sub in seen:
                    continue
                seen.add(sub)
                out.append(f"- {cat}未见「{sub}」:问商家是包含在总价里、还是下单后另收费;包含的话请写进合同附件。")
    if not any_missing:
        out.append("- 必查清单子项均有出现(仍需核对品牌/型号是否写明)。")
    out += ["", "## 三、只有一家报了的项目(另一家可能漏报)"]
    any_only = False
    for n in names:
        for key, amt in sorted(f["only_in"].get(n, []), key=lambda x: -x[1]):
            any_only = True
            others = "、".join(x for x in names if x != n)
            out.append(f"- 「{key}」{n} 报了 ¥{amt:,.0f},{others} 未见此项:确认是免费包含还是漏报,漏报的按此量级预留预算。")
    if not any_only:
        out.append("- 无大额独有项。")
    out += ["", "## 四、同项单价红旗(差价≥20%)"]
    if f["price_flags"]:
        for key, prices, ratio in sorted(f["price_flags"], key=lambda x: -x[2]):
            detail = " vs ".join(f"{n} ¥{p:,.0f}" for n, p in prices.items())
            out.append(f"- 「{key}」{detail},差 {ratio:.0%}:先对规格/品牌/单位,口径一致还差这么多就拿低价去谈。")
    else:
        out.append("- 同项单价未见≥20%差价。")
    out += ["", "## 五、拿着这份报告跟商家谈(照着念)",
            "1. 「缺项清单里的每一项,请逐项告诉我是包含还是另收费,另收费的把单价写进合同。」",
            "2. 「套餐含多少平、超出每平多少钱、板材和五金是什么品牌型号,写进合同附件。」",
            "3. 「最终结算总价封顶多少?增项怎么审批、超过多少需要我书面同意才施工?」",
            "4. 「工期、质保年限、延期赔付,写进合同,不要口头承诺。」", ""]
    return "\n".join(out)

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("inputs", nargs="+", help="报价文件 .xlsx/.csv")
    ap.add_argument("--names", nargs="*", default=None)
    ap.add_argument("-o", "--out", default=None)
    a = ap.parse_args()
    names = a.names or [pathlib.Path(p).stem for p in a.inputs]
    if len(names) != len(a.inputs):
        ap.error(f"--names 给了 {len(names)} 个名字,但有 {len(a.inputs)} 份报价,必须一一对应")
    if len(set(names)) != len(names):
        ap.error("商家名字不能重复")
    try:
        merchants = [(n, load(p)) for n, p in zip(names, a.inputs)]
    except ValueError as e:
        ap.error(str(e))
    report = render(merchants, analyze(merchants))
    if a.out:
        pathlib.Path(a.out).write_text(report, encoding="utf-8")
        print(f"written {a.out}")
    else:
        print(report)

if __name__ == "__main__":
    main()
