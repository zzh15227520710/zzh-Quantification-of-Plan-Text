import argparse
import re
from pathlib import Path

import pandas as pd

VERSION = "修正后自动编码脚本_精简版"

ENCODINGS = [
    ("utf-8", "utf-8"),
    ("utf-8-sig", "utf-8-sig"),
    ("ansi(cp936)", "cp936"),
    ("gbk", "gbk"),
    ("gb18030", "gb18030"),
    ("utf-16", "utf-16"),
    ("latin1", "latin1"),
]

ITEMS = {
    "DC1": {"name": "定量数据使用程度", "level1": "数据的明确性和清晰度", "mode": "自动筛选+人工复核"},
    "ER2": {"name": "演练频次规定", "level1": "应急预案的演练与修订", "mode": "全自动编码"},
    "DT2": {"name": "数字化支撑环节覆盖度", "level1": "数字化技术的支撑能力", "mode": "自动筛选+人工复核"},
    "CI1": {"name": "部门职责分工明确性", "level1": "跨部门联动与信息流通", "mode": "自动筛选+人工复核"},
    "CI2": {"name": "信息共享机制", "level1": "跨部门联动与信息流通", "mode": "自动筛选+人工复核"},
    "CI4": {"name": "联合指挥机构设置", "level1": "跨部门联动与信息流通", "mode": "自动筛选+人工复核"},
    "DC2": {"name": "参数指标清晰度", "level1": "数据的明确性和清晰度", "mode": "自动筛选+人工复核"},
    "ER3": {"name": "修订触发条件", "level1": "应急预案的演练与修订", "mode": "自动筛选+人工复核"},
    "BP1": {"name": "流程完整性与可视化", "level1": "应急指挥的业务流程", "mode": "自动筛选+人工复核"},
    "BP3": {"name": "处置步骤规范性", "level1": "应急指挥的业务流程", "mode": "自动筛选+人工复核"},
    "ST1": {"name": "标准规范遵循", "level1": "上位制度和标准模板", "mode": "自动筛选+人工复核"},
}

SUMMARY_ORDER = ["DC1", "ER2", "DT2", "CI1", "CI2", "CI4", "DC2", "ER3", "BP1", "BP3", "ST1"]
SCREEN_CODES = [c for c, m in ITEMS.items() if m["mode"] == "自动筛选+人工复核"]

SCREEN_COLUMNS = ["文档编号", "文件名", "预案名称", "一级指标", "二级指标（测量项）", "指标代码", "编码类型", "建议得分", "证据", "人工复核"]
EVIDENCE_COLUMNS = ["文档编号", "文件名", "预案名称", "一级指标", "二级指标（测量项）", "指标代码", "证据"]


def parse_args():
    parser = argparse.ArgumentParser(description="修正后自动编码脚本（精简版）")
    parser.add_argument("--预案目录", type=str, default=None)
    parser.add_argument("--信息路径", type=str, default=None)
    parser.add_argument("--输出目录", type=str, default=None)
    return parser.parse_args()


def existing_path(*candidates):
    for value in candidates:
        if value and Path(value).exists():
            return Path(value)
    return None


def candidate_bases():
    here = Path(__file__).resolve().parent
    for path in (here.parent, here, Path.cwd(), Path("/mnt/data")):
        if path.exists():
            yield path.resolve()


def resolve_base():
    for base in candidate_bases():
        if any((base / name).exists() for name in ("03数据", "02脚本与词典", "01编码手册")):
            return base
    return Path(__file__).resolve().parent


def decode_pseudo_unicode(text):
    if text is None:
        return ""
    return re.sub(
        r"#U([0-9A-Fa-f]{4})",
        lambda m: chr(int(m.group(1), 16)) if m else m.group(0),
        str(text),
    )


def normalize_title(text):
    if text is None:
        return ""
    text = str(text).strip().replace("（", "(").replace("）", ")")
    text = re.sub(r"\s+", "", text)
    text = re.sub(r"[\-—_·,，。；;：:、]", "", text)
    replacements = {
        "突发公共事件总体应急预案": "突发事件总体应急预案",
        "突发事件总体预案": "突发事件总体应急预案",
        "总体预案": "总体应急预案",
        "人民政府办公室": "人民政府",
    }
    for old, new in replacements.items():
        text = text.replace(old, new)
    text = re.sub(r"关于印发", "", text)
    return re.sub(r"的通知$", "", text)


def load_info(path):
    if path is None or not path.exists():
        return {}
    xls = pd.ExcelFile(path)
    sheet = "应急预案汇总" if "应急预案汇总" in xls.sheet_names else xls.sheet_names[0]
    df = pd.read_excel(path, sheet_name=sheet)
    if not {"编号", "预案名称"}.issubset(df.columns):
        return {}
    df = df.copy()
    df["__norm_title"] = df["预案名称"].map(normalize_title)
    return {row["__norm_title"]: row.to_dict() for _, row in df.iterrows() if row["__norm_title"]}


def match_info(file_path, meta, info_index):
    raw_candidates = [normalize_title(decode_pseudo_unicode(file_path.stem))]
    if meta.get("预案名称"):
        raw_candidates.append(normalize_title(meta["预案名称"]))
    variants = []
    for c in raw_candidates:
        if not c:
            continue
        variants.extend([
            c,
            c.replace("突发事件总体应急预案", "突发公共事件总体应急预案"),
            c.replace("突发公共事件总体应急预案", "突发事件总体应急预案"),
            c.replace("总体应急预案", "总体预案"),
            c.replace("总体预案", "总体应急预案"),
        ])
    seen = set()
    for title in variants:
        if title and title not in seen:
            seen.add(title)
            if title in info_index:
                return info_index[title]
    return None


def read_best_text(path):
    best_text, best_enc, best_score = None, None, -10**9
    for display, enc in ENCODINGS:
        try:
            text = path.read_text(encoding=enc, errors="strict")
        except Exception:
            continue
        chinese = sum("\u4e00" <= ch <= "\u9fff" for ch in text)
        replacement = text.count("�")
        bad_chars = sum(text.count(c) for c in ["Ԥ", "ָ", "Ӧ", "ʱ", "ͨ", "ڴ", "Ϣ", "ر", "ķ", "쵼", "ƺ", "ͻ", "¼", "ֹ"])
        latin = len(re.findall(r"[A-Za-z]{3,}", text)) if chinese < 100 else 0
        score = chinese - replacement * 100 - bad_chars * 20 - latin * 2
        if score > best_score:
            best_text, best_enc, best_score = text, display, score
    if best_text is None:
        return path.read_text(encoding="utf-8", errors="ignore"), "utf-8(ignore)"
    return best_text, best_enc


def extract_meta(text):
    meta, body_start = {}, 0
    lines = text.splitlines()
    for i, line in enumerate(lines[:80]):
        if "-----" in line:
            body_start = i + 1
            break
        sep = ":" if ":" in line else "：" if "：" in line else None
        if sep:
            key, value = line.split(sep, 1)
            meta[key.strip()] = value.strip()
    return meta, "\n".join(lines[body_start:]) if body_start else text


def normalize(text):
    text = text.replace("\u3000", " ").replace("\xa0", " ")
    text = re.sub(r"[ \t]+", " ", text)
    return re.sub(r"\n{3,}", "\n\n", text).strip()


def heading_info(line):
    s = line.strip()
    if not s or len(s) > 100:
        return None
    if s.startswith("附件"):
        return {"level": 1, "text": s}
    patterns = [
        (r"^(\d+(?:\.\d+)*)\.?\s*(.+)$", lambda m: {"level": len(m.group(1).split(".")), "text": m.group(2).strip()}),
        (r"^([一二三四五六七八九十]+)[、.]\s*(.+)$", lambda m: {"level": 1, "text": m.group(2).strip()}),
        (r"^[（(]([一二三四五六七八九十]+)[）)]\s*(.+)$", lambda m: {"level": 2, "text": m.group(2).strip()}),
    ]
    for pattern, builder in patterns:
        m = re.match(pattern, s)
        if not m:
            continue
        result = builder(m)
        if result["text"] and not ("." not in m.group(1) and m.group(1).isdigit() and int(m.group(1)) > 30):
            return result
    return None


def looks_like_heading(text):
    return bool(heading_info(text)) and not re.search(r"[\.．…]{3,}\s*\d+\s*$", text)


def is_para(text):
    text = text.strip()
    return bool(text) and len(text) >= 8 and not looks_like_heading(text) and not re.fullmatch(r"[-— ]*\d+[-— ]*", text)


def is_toc_line(text):
    s = text.strip()
    return (
        not s
        or bool(re.fullmatch(r"(目\s*录|目录)", s))
        or bool(re.search(r"[\.．…]{3,}\s*\d+\s*$", s))
        or bool(re.search(r"\t\d+\s*$", s))
        or bool(re.match(r"^\d+(\.\d+)*\s*\S+", s) and re.search(r"\d+\s*$", s) and len(s) <= 60)
        or bool(re.match(r"^[一二三四五六七八九十]+[、.]\s*\S+", s) and len(s) <= 40)
    )


def strip_toc(text):
    lines, out, i, in_toc = text.splitlines(), [], 0, False
    while i < len(lines):
        s = lines[i].strip()
        if i < 80 and re.fullmatch(r"(目\s*录|目录)", s):
            in_toc = True
            i += 1
            continue
        if in_toc:
            if looks_like_heading(s) and any(is_para(x) for x in lines[i + 1:i + 6]):
                in_toc = False
                out.append(lines[i])
            elif not is_toc_line(s) and s:
                in_toc = False
                out.append(lines[i])
            i += 1
            continue
        if not re.fullmatch(r"[-— ]*\d+[-— ]*", s):
            out.append(lines[i])
        i += 1
    return "\n".join(out)


def split_inline_headings(text):
    patterns = [
        r"(?<!\n)(?<=\s)(?=(附件\d+[^\s]{0,20}))",
        r"(?<!\n)(?<=\s)(?=(\d+\.\d+\s*[^\s]{1,20}))",
        r"(?<!\n)(?<=\s)(?=(\d+\.\d+[^\s]{1,20}))",
        r"(?<!\n)(?<=\s)(?=([一二三四五六七八九十]+[、.](总则|编制依据|适用范围|工作原则|组织|监测|预警|信息|响应|处置|保障|附则)))",
        r"(?<!\n)(?<=\s)(?=(\d+\s*(总则|编制依据|适用范围|工作原则|组织|监测|预警|信息|响应|处置|保障|附则)))",
    ]
    for pattern in patterns:
        text = re.sub(pattern, "\n", text)
    return text


def trim_to_main(text):
    lines = text.splitlines()
    top_indices = [(i, info["text"]) for i, line in enumerate(lines) if (info := heading_info(line)) and info["level"] == 1]
    total_rules = [i for i, title in top_indices if re.match(r"^总则", title)]
    if len(total_rules) >= 2:
        return "\n".join(lines[total_rules[1]:])
    if total_rules:
        return "\n".join(lines[total_rules[0]:])
    if top_indices:
        return "\n".join(lines[top_indices[0][0]:])
    return text


def preprocess(body):
    return normalize(trim_to_main(split_inline_headings(strip_toc(body))))


def collect_headings_info(text):
    return [(idx, info["level"], info["text"]) for idx, line in enumerate(text.splitlines()) if (info := heading_info(line)) and 1 <= len(info["text"]) <= 60]


def collect_titles(text):
    return [title for _, _, title in collect_headings_info(text)]


def section(text, hints):
    headings = collect_headings_info(text)
    if not hints or not headings:
        return text
    target = next(((idx, level) for idx, level, clean in headings if any(re.search(h, clean) for h in hints)), None)
    if target is None:
        return text
    start, start_level = target
    lines, end = text.splitlines(), len(text.splitlines())
    for idx, level, _ in headings:
        if idx > start and level <= start_level:
            end = idx
            break
    return "\n".join(lines[start:end])


def matches(patterns, text):
    found = []
    for pattern in patterns:
        found.extend((pattern, m.group(0), m.start(), m.end()) for m in re.finditer(pattern, text, flags=re.I))
    return found


def unique_legal_refs(text):
    refs = re.findall(r'《[^》]{2,40}》', text)
    return list(dict.fromkeys(refs))


def level_counts(refs):
    national = sum(bool(re.search(r'中华人民共和国|国家|国务院', r)) for r in refs)
    local = sum(bool(re.search(r'省|市|县|区|自治区|地方', r)) for r in refs)
    return national, local


# ------- 评分逻辑（保持不变） -------
def score_DC1(body):
    txt = preprocess(body)
    pats = matches([
        r"\d+(\.\d+)?\s*(人|名|辆|台|套|件|艘|米|毫米|厘米|公里|千米|小时|分钟|天|次|级|%|％)",
        r"(Ⅰ|Ⅱ|Ⅲ|Ⅳ|一|二|三|四)级响应",
        r"\d+(\.\d+)?\s*(毫米|米|立方米|m3|m³|小时|分钟|℃)",
    ], txt)
    density = len(pats) * 10000 / max(1, len(txt))
    if density >= 8.0:
        return 3, f"密度{density:.2f}:{pats[0][1]}"
    if density >= 3.0:
        return 2, f"密度{density:.2f}:{pats[0][1]}"
    return 1, ""


def score_ER2(body):
    txt = preprocess(body)
    sc = section(txt, ["演练", "培训与演练"])
    strong_patterns = [
        r'每年[^。；]{0,15}(至少)?[^。；]{0,10}(一次|1次|二次|2次)',
        r'每季度[^。；]{0,15}(至少)?[^。；]{0,10}(一次|1次|二次|2次)',
        r'每月[^。；]{0,15}(至少)?[^。；]{0,10}(一次|1次|二次|2次)',
        r'每汛期[^。；]{0,15}(至少)?[^。；]{0,10}(一次|1次|二次|2次)',
        r'至少每[^。；]{0,8}年[^。；]{0,12}(开展)?[^。；]{0,10}(演练|演习|推演)',
        r'每年组织一次',
    ]
    for p in strong_patterns:
        if m := re.search(p, sc):
            return 3, f"频次:{m.group(0)}"
    vague_patterns = [
        r'定期演练', r'适时演练', r'经常开展应急演练',
        r'有计划[、，]有重点地组织预案演练', r'定期组织演练', r'经常开展演练',
    ]
    for p in vague_patterns:
        if m := re.search(p, sc):
            return 2, f"模糊频次:{m.group(0)}"
    return 1, ""


def score_DT2(body):
    txt = preprocess(body)
    sc = section(txt, ['监测预警', '预警发布', '风险监测', '信息报告', '应急响应', '处置'])
    stage_patterns = [r'监测', r'预警', r'报送|信息报告', r'会商|研判', r'调度', r'处置', r'响应']
    covered = sum(bool(re.search(p, sc)) for p in stage_patterns)
    tech_hits = sum(t in sc for t in ['平台', '系统', '数字化', '在线', '自动', '预警发布平台', '监测预警系统'])
    if covered >= 4 and tech_hits >= 2:
        return 3, f"环节覆盖{covered}项+技术词{tech_hits}个"
    if covered >= 2 and tech_hits >= 1:
        return 2, f"环节覆盖{covered}项"
    return 1, ""


def score_CI1(body):
    txt = preprocess(body)
    sc = section(txt, ['组织机构', '组织体系', '职责分工', '职责', '工作职责'])
    unit_patterns = ['人民政府', '应急管理', '公安', '消防', '卫生', '气象', '水利', '交通', '住建', '自然资源', '宣传']
    role_hits = sum(u in sc for u in unit_patterns)
    resp_hits = sum(k in sc for k in ['负责', '牵头', '配合', '协同', '职责', '分工'])
    if role_hits >= 4 and resp_hits >= 3:
        return 3, f"多部门职责:{role_hits}部门"
    if role_hits >= 2 and resp_hits >= 2:
        return 2, f"部门分工:{role_hits}部门"
    return 1, ""


def score_CI2(body):
    txt = preprocess(body)
    sc = section(txt, ['信息报告', '信息报送', '信息共享', '报告程序'])
    flags = [
        re.search(r'向.+?(报告|报送)|报送至|上报', sc),
        re.search(r'内|及时|立即|小时|分钟|时限', sc),
        re.search(r'内容|信息|情况|数据|灾情', sc),
        re.search(r'电话|传真|平台|网络|系统|书面', sc),
    ]
    bits = sum(bool(x) for x in flags)
    if bits >= 3:
        return 3, f"规则要素{bits}项"
    if bits >= 1:
        return 2, f"规则要素{bits}项"
    return 1, ""


def score_CI4(body):
    txt = preprocess(body)
    sc = section(txt, ['指挥机构', '联合指挥', '现场指挥', '指挥部'])
    flags = [
        re.search(r'指挥部|现场指挥部|联合指挥', sc),
        re.search(r'由.+组成|成员单位|成员由', sc),
        re.search(r'启动|成立|根据需要设立|设立', sc),
        re.search(r'协调|统一指挥|会商|调度|运行', sc),
    ]
    bits = sum(bool(x) for x in flags)
    if bits >= 3:
        return 3, f"机构运行要素{bits}项"
    if bits >= 1:
        return 2, f"机构运行要素{bits}项"
    return 1, ""


def score_DC2(body):
    txt = preprocess(body)
    sc = section(txt, ['预警', '响应', '分级响应', '启动条件', '终止'])
    threshold_hits = matches([
        r'\d+(\.\d+)?\s*(毫米|米|人|小时|分钟|级|次|%)',
        r'达到.{0,12}(启动|响应|预警)',
        r'超过?.{0,12}(启动|响应|预警)',
        r'低于.{0,12}(解除|终止)',
    ], sc)
    has_mapping = re.search(r'启动|升级|解除|终止|分级响应', sc)
    if len(threshold_hits) >= 3 and has_mapping:
        return 3, f"参数阈值{len(threshold_hits)}处"
    if len(threshold_hits) >= 1:
        return 2, f"参数阈值{len(threshold_hits)}处"
    return 1, ""


def score_ER3(body):
    txt = preprocess(body)
    sc = section(txt, ['预案管理', '附则', '修订', '更新'])
    trigger_hits = matches([
        r'法律法规.*变化', r'机构.*调整', r'职责.*变化', r'演练评估', r'定期修订',
        r'根据需要修订', r'发生重大变化', r'必要时修订', r'适时修订'
    ], sc)
    if len(trigger_hits) >= 3:
        return 3, f"触发条件{len(trigger_hits)}项"
    if len(trigger_hits) >= 1 or re.search(r'修订|更新|修编', sc):
        return 2, f"触发条件{len(trigger_hits)}项"
    return 1, ""


def score_BP1(body):
    txt = preprocess(body)
    titles = "\n".join(collect_titles(txt))
    key_nodes = ['预警', '报告', '响应', '处置', '保障', '恢复', '终止']
    total = max(sum(n in titles for n in key_nodes), sum(n in txt for n in key_nodes))
    if total >= 5:
        return 3, f"流程节点{total}项"
    if total >= 3:
        return 2, f"流程节点{total}项"
    return 1, ""


def score_BP3(body):
    txt = preprocess(body)
    sc = section(txt, ['应急响应', '应急处置', '响应程序', '处置措施'])
    step_like = len(re.findall(r'(一|二|三|四|五|六|七|八|九|十)[、.]|（[一二三四五六七八九十]）|\d+\.', sc))
    action_hits = sum(k in sc for k in ['启动', '报告', '处置', '调度', '疏散', '抢险', '保障'])
    if step_like >= 4 and action_hits >= 4:
        return 3, f"步骤{step_like}处+动作{action_hits}个"
    if step_like >= 2 or action_hits >= 3:
        return 2, f"步骤{step_like}处+动作{action_hits}个"
    return 1, ""


def score_ST1(body):
    txt = preprocess(body)
    sc = section(txt, ['编制依据', '依据', '引用文件', '总则'])[:2500]
    refs = unique_legal_refs(sc)
    n = len(refs)
    national, local = level_counts(refs)
    if n >= 7 and national >= 1 and local >= 1 and re.search(r'根据|依据|按照|编制依据', sc):
        return 3, f"多层级依据:{'、'.join(refs[:4])}"
    if n >= 4 and re.search(r'根据|依据|按照|编制依据', sc):
        return 2, f"依据清单:{'、'.join(refs[:3])}"
    return 1, ""


SCORE_FUNCS = {
    "DC1": score_DC1,
    "ER2": score_ER2,
    "DT2": score_DT2,
    "CI1": score_CI1,
    "CI2": score_CI2,
    "CI4": score_CI4,
    "DC2": score_DC2,
    "ER3": score_ER3,
    "BP1": score_BP1,
    "BP3": score_BP3,
    "ST1": score_ST1,
}


def sort_key(value):
    text = str(value)
    if m := re.match(r"^(.+?)-(\d+)$", text):
        return 0, m.group(1), int(m.group(2))
    if m := re.match(r"^D(\d+)$", text):
        return 1, "D", int(m.group(1))
    return 2, text, 0


def build_record(file_path, seq, info_index):
    raw, enc = read_best_text(file_path)
    meta, body = extract_meta(raw)
    body = normalize(body)
    if len(body) < 200:
        return None, [], []

    sample = match_info(file_path, meta, info_index) if info_index else None
    stem = decode_pseudo_unicode(file_path.stem)
    record = {
        "文档编号": sample.get("编号", f"D{seq:03d}") if sample else f"D{seq:03d}",
        "文件名": decode_pseudo_unicode(file_path.name),
        "预案名称": sample.get("预案名称", meta.get("预案名称", stem)) if sample else meta.get("预案名称", stem),
    }

    evidence_rows, screen_rows = [], []
    for code in SUMMARY_ORDER:
        score, evidence = SCORE_FUNCS[code](body)
        record[ITEMS[code]["name"]] = score
        if evidence:
            common = {
                "文档编号": record["文档编号"],
                "文件名": record["文件名"],
                "预案名称": record["预案名称"],
                "一级指标": ITEMS[code]["level1"],
                "二级指标（测量项）": ITEMS[code]["name"],
                "指标代码": code,
                "证据": evidence,
            }
            evidence_rows.append(common.copy())
            if code in SCREEN_CODES:
                screen_rows.append({
                    **common,
                    "编码类型": ITEMS[code]["mode"],
                    "建议得分": score,
                    "人工复核": "待复核",
                })
    return record, evidence_rows, screen_rows


def build_qc_table(summary_df):
    rows = []
    for code in SUMMARY_ORDER:
        name = ITEMS[code]["name"]
        vc = summary_df[name].value_counts(dropna=False).to_dict()
        rows.append({
            "指标代码": code,
            "指标名称": name,
            "一级指标": ITEMS[code]["level1"],
            "编码类型": ITEMS[code]["mode"],
            "1分数量": int(vc.get(1, 0)),
            "2分数量": int(vc.get(2, 0)),
            "3分数量": int(vc.get(3, 0)),
            "均值": round(float(summary_df[name].mean()), 4),
            "标准差": round(float(summary_df[name].std(ddof=0)), 4),
        })
    return pd.DataFrame(rows)


def main():
    args = parse_args()
    base = resolve_base()
    text_dir = existing_path(args.预案目录, base / "03数据" / "预案文本", base / "预案文本", Path("/mnt/data/预案文本"))
    info_path = existing_path(args.信息路径, base / "03数据" / "应急预案信息.xlsx", Path("/mnt/data/应急预案信息.xlsx"))
    out_dir = Path(args.输出目录) if args.输出目录 else (base / "04输出结果")

    if text_dir is None or not text_dir.exists():
        raise SystemExit("未找到预案文本目录。")

    out_dir.mkdir(parents=True, exist_ok=True)
    info_index = load_info(info_path)

    records, evidence_rows, screen_rows = [], [], []
    for seq, file_path in enumerate(sorted(text_dir.rglob("*.txt")), 1):
        record, evidences, screens = build_record(file_path, seq, info_index)
        if record is None:
            continue
        records.append(record)
        evidence_rows.extend(evidences)
        screen_rows.extend(screens)

    summary_df = pd.DataFrame(records)
    if summary_df.empty:
        raise SystemExit("未生成任何结果，请检查预案文本目录。")

    summary_cols = ["文档编号", "文件名", "预案名称"] + [ITEMS[code]["name"] for code in SUMMARY_ORDER]
    summary_df = summary_df[summary_cols].sort_values(by="文档编号", key=lambda s: s.map(sort_key)).reset_index(drop=True)

    qc_df = build_qc_table(summary_df)
    evidence_df = pd.DataFrame(evidence_rows, columns=EVIDENCE_COLUMNS)
    screen_df = pd.DataFrame(screen_rows, columns=SCREEN_COLUMNS)
    if not screen_df.empty:
        screen_df = screen_df.sort_values(by=["文档编号", "指标代码"]).reset_index(drop=True)

    summary_df.to_excel(out_dir / "编码汇总表.xlsx", index=False)
    qc_df.to_excel(out_dir / "编码质检表.xlsx", index=False)
    evidence_df.to_excel(out_dir / "编码证据表.xlsx", index=False)
    screen_df.to_excel(out_dir / "自动筛选表.xlsx", index=False)

    print("运行完成：", VERSION)
    print("预案目录：", text_dir)
    print("样本信息表：", info_path if info_path else "未提供")
    print("输出位置：", out_dir)
    print("已生成：编码汇总表.xlsx / 编码质检表.xlsx / 编码证据表.xlsx / 自动筛选表.xlsx")


if __name__ == "__main__":
    main()
