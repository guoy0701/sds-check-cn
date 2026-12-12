#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""sds-check-cn：中文化学品安全技术说明书（SDS）文本初筛。

纯 Python 标准库实现（3.8+）。读 .txt（utf-8/gbk 自动尝试）和 .docx。
依据《危险化学品安全法》第三十一条、第一百零一条第（二）项，
以及 GB 30000.1-2024、GB/T 16483-2008、GB/T 17519-2013 的文本做初筛，
不替代专业审核。

用法：
    python sds_check_cn.py check <文件或目录>... [--csv 结果.csv] [--md 结果.md] [--strict]
    python sds_check_cn.py rules
退出码：有 error 返回 1，否则 0；--strict 时 warn 也返回 1。
"""

import argparse
import csv
import html
import os
import re
import sys
import zipfile

from rules import (
    CATALOG_2015_WORDS,
    EMERGENCY_PHONE_WORDS,
    H_CODES,
    NO_DATA_EXPLAIN,
    NO_DATA_WORDS,
    OLD_STD_RULES,
    PICTOGRAM_NAMES,
    PUNCT_H_CORROSIVE,
    PUNCT_H_OTHER,
    PUNCT_H_SKULL,
    RULE_TEXTS,
    SECTION_TITLES,
    canonical_title,
)

DISCLAIMER = ("依据《危险化学品安全法》第三十一条、第一百零一条第（二）项及 "
              "GB 30000.1-2024、GB/T 16483-2008、GB/T 17519-2013 的文本初筛，"
              "不替代专业审核。")

CSV_COLUMNS = ["file", "rule", "level", "section", "line", "message"]


# ---------------------------------------------------------------------------
# 文件读取
# ---------------------------------------------------------------------------

def read_text_file(path):
    """读文本文件：先按 utf-8，失败再按 gbk。"""
    with open(path, "rb") as f:
        raw = f.read()
    try:
        return raw.decode("utf-8")
    except UnicodeDecodeError:
        return raw.decode("gbk", errors="replace")


def read_docx(path):
    """读 .docx：zipfile 取 word/document.xml，抽 w:t 文本，段落换行。"""
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8", errors="replace")
    lines = []
    for para in re.split(r"</w:p>", xml):
        texts = re.findall(r"<w:t[^>]*>(.*?)</w:t>", para, flags=re.S)
        if texts:
            lines.append(html.unescape("".join(texts)))
    return "\n".join(lines)


def read_any(path):
    if path.lower().endswith(".docx"):
        return read_docx(path)
    return read_text_file(path)


# ---------------------------------------------------------------------------
# 部分标题识别
# ---------------------------------------------------------------------------

_FULLWIDTH_DIGITS = str.maketrans("０１２３４５６７８９", "0123456789")
_CN_DIGITS = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5,
              "六": 6, "七": 7, "八": 8, "九": 9}

_RE_PART_PREFIX = re.compile(
    r"^\s*第([0-9０-９]+|[一二三四五六七八九十]+)部分\s*[：:，,、.\-—]?\s*(.*)$")
_RE_NUM_DOT = re.compile(r"^\s*([0-9０-９]+)\s*[\.、．]\s*(\S.*)$")
_RE_NUM_SPACE = re.compile(r"^\s*([0-9０-９]+)\s+(\S.*)$")


def _cn_to_int(s):
    """中文数字转整数（覆盖一到十六即可，写法容忍到二十三）。"""
    if not s:
        return None
    if "十" in s:
        left, _, right = s.partition("十")
        tens = _CN_DIGITS.get(left, 1) if left else 1
        ones = _CN_DIGITS.get(right, 0) if right else 0
        return tens * 10 + ones
    total = 0
    for ch in s:
        if ch not in _CN_DIGITS:
            return None
        total = total * 10 + _CN_DIGITS[ch]
    return total


def _to_section_num(s):
    s = s.translate(_FULLWIDTH_DIGITS)
    if s.isdigit():
        return int(s)
    return _cn_to_int(s)


def _title_matches(num, title):
    """去空格后与第 num 部分的标题或别名比较（前缀匹配即可）。"""
    t = re.sub(r"\s+", "", title)
    if not t:
        return False
    for alias in SECTION_TITLES[num]:
        a = re.sub(r"\s+", "", alias)
        if t == a or t.startswith(a):
            return True
    return False


def parse_sections(lines):
    """扫描行，返回 [{num, heading_idx, body_start, body_end}]（body 为 [start,end) 行号）。"""
    found = []
    seen = set()
    for i, line in enumerate(lines):
        num = None
        m = _RE_PART_PREFIX.match(line)
        if m:
            num = _to_section_num(m.group(1))
        if num is None:
            m = _RE_NUM_DOT.match(line) or _RE_NUM_SPACE.match(line)
            if m:
                cand = _to_section_num(m.group(1))
                if cand is not None and _title_matches(cand, m.group(2)):
                    num = cand
        if num is None or not (1 <= num <= 16) or num in seen:
            continue
        seen.add(num)
        found.append({"num": num, "heading_idx": i})
    for pos, sec in enumerate(found):
        sec["body_start"] = sec["heading_idx"] + 1
        sec["body_end"] = found[pos + 1]["heading_idx"] if pos + 1 < len(found) else len(lines)
    return found


def section_of_line(sections, idx):
    for sec in sections:
        if sec["heading_idx"] <= idx < sec["body_end"]:
            return sec["num"]
    return ""


def get_body(sections, num, lines):
    for sec in sections:
        if sec["num"] == num:
            return lines[sec["body_start"]:sec["body_end"]]
    return None


# ---------------------------------------------------------------------------
# 检查
# ---------------------------------------------------------------------------

def make_finding(file_name, rule, level, section, line, message):
    return {"file": file_name, "rule": rule, "level": level,
            "section": section, "line": line, "message": message}


def _build_old_std_patterns():
    patterns = []
    for code, year, level, message in OLD_STD_RULES:
        pat = re.compile(r"GB(?:\s*/\s*T)?\s*" + code + r"\s*[-—–－/]?\s*" + year)
        patterns.append((pat, level, message))
    return patterns


_OLD_STD_PATTERNS = _build_old_std_patterns()

_RE_H_CODE = re.compile(r"\bH(\d{3})(?!\d)")
_RE_GHS_CODE = re.compile(r"\bGHS0[1-9]\b")
# 认 UN1170、UN 1170、UN No. 1170、“联合国危险货物编号（UN号）：1170”、“UN编号：1170”等常见写法
_RE_UN = re.compile(r"(?<![A-Za-z])UN\s*(?:No\.?|编号|号)?\s*[）)]?\s*[：:]?\s*\d{4}(?!\d)"
                    r"|联合国.{0,12}?编号.{0,8}?(?<!\d)\d{4}(?!\d)", re.IGNORECASE)
_RE_SIGNAL = re.compile(r"危险|警告")

NOT_REGULATED_WORDS = ["非危险货物", "不受限制", "不属于危险货物", "not regulated"]


def check_text(file_name, text):
    """对一份 SDS 文本做全部规则检查，返回 finding 字典列表。"""
    lines = text.splitlines()
    sections = parse_sections(lines)
    findings = []

    def add(rule, level, section, line, message):
        findings.append(make_finding(file_name, rule, level, section, line, message))

    # ---- R1 十六部分齐全且顺序正确 -----------------------------------------
    found_nums = [s["num"] for s in sections]
    for n in range(1, 17):
        if n not in found_nums:
            add("R1", "error", n, "", "缺第%d部分：%s" % (n, canonical_title(n)))
    ordered = sorted(found_nums)
    if found_nums != ordered:
        add("R1", "error", "", "",
            "部分顺序与编号不一致：出现顺序 %s" % "、".join(str(x) for x in found_nums))

    # ---- R2 空白 ------------------------------------------------------------
    for sec in sections:
        n = sec["num"]
        body = lines[sec["body_start"]:sec["body_end"]]
        if not "".join(b.strip() for b in body).strip():
            add("R2", "error", n, sec["heading_idx"] + 1,
                "第%d部分为空（GB 30000.1-2024 6.3.1 不能留有任何空白）" % n)
            continue
        for offset, line in enumerate(body):
            stripped = re.sub(r"\s+", "", line)
            if stripped in NO_DATA_WORDS or stripped.lower() in NO_DATA_WORDS:
                if not any(w in line for w in NO_DATA_EXPLAIN):
                    add("R2", "warn", n, sec["body_start"] + offset + 1,
                        "写了无资料但没说明原因")

    # ---- R3 旧标准引用（全文逐行） -----------------------------------------
    for idx, line in enumerate(lines):
        for pat, level, message in _OLD_STD_PATTERNS:
            if pat.search(line):
                add("R3", level, section_of_line(sections, idx), idx + 1, message)

    # ---- R4 法规信息 ---------------------------------------------------------
    body15 = get_body(sections, 15, lines)
    if body15 is not None:
        text15 = "\n".join(body15)
        if "危险化学品安全法" not in text15:
            add("R4", "warn", 15, "",
                "未提及《危险化学品安全法》：2026-05-01 施行，第三十一条要求 SDS 符合国家标准，建议列入")
        catalog_hit = any(w.replace(" ", "") in text15.replace(" ", "") for w in CATALOG_2015_WORDS)
        if catalog_hit and "调整" not in text15:
            add("R4", "info", 15, "", "目录 2015 版之后有调整，请核对最新调整公告")

    # ---- R5 应急电话 ---------------------------------------------------------
    body1 = get_body(sections, 1, lines)
    if body1 is not None:
        text1 = "\n".join(body1)
        if not any(w in text1 for w in EMERGENCY_PHONE_WORDS):
            add("R5", "error", 1, "", "第 1 部分缺少应急咨询电话（GB/T 16483 要求）")

    # ---- R6 H 语句与信号词、象形图一致性（只在第 2 部分里找） ----------------
    body2 = get_body(sections, 2, lines)
    if body2 is not None:
        _check_r6(add, body2, sections, lines)

    # ---- R7 运输信息 ---------------------------------------------------------
    body14 = get_body(sections, 14, lines)
    if body14 is not None:
        text14 = "\n".join(body14)
        has_un = bool(_RE_UN.search(text14))
        has_exemption = any(w in text14 for w in NOT_REGULATED_WORDS) \
            or "not regulated" in text14.lower()
        if not has_un and not has_exemption:
            add("R7", "warn", 14, "",
                "第 14 部分未见 UN 编号，也未声明非危险货物/不受限制")

    return findings


def _extract_signal_word(body2):
    for i, line in enumerate(body2):
        if "信号词" in line:
            candidates = [line]
            if i + 1 < len(body2):
                candidates.append(body2[i + 1])
            for cand in candidates:
                m = _RE_SIGNAL.search(cand)
                if m:
                    return m.group(0)
    return None


def _extract_pictograms(body2):
    text = "\n".join(body2)
    found = set(_RE_GHS_CODE.findall(text.upper()))
    for name, code in PICTOGRAM_NAMES:
        if name in text:
            found.add(code)
    return found


def _check_r6(add, body2, sections, lines):
    text2 = "\n".join(body2)
    h_codes = []
    for m in _RE_H_CODE.finditer(text2):
        code = "H" + m.group(1)
        if code not in h_codes:
            h_codes.append(code)

    danger_req = warn_sw_req = False
    required_pictos = set()
    for code in h_codes:
        entry = H_CODES.get(code)
        if entry is None:
            add("R6", "info", 2, "", "%s 规则表未收录，不判" % code)
            continue
        sw, pictos = entry
        if sw == "危险":
            danger_req = True
        elif sw == "警告":
            warn_sw_req = True
        for p in pictos:
            if p not in ("-", "?"):
                required_pictos.add(p)

    signal = _extract_signal_word(body2)
    if (danger_req or warn_sw_req) and signal is None:
        add("R6", "error", 2, "", "有 H 语句要求信号词，但文本里找不到信号词")
    elif danger_req and signal == "警告":
        add("R6", "error", 2, "", "信号词应为“危险”（有 H 语句要求“危险”，现写“警告”）")
    elif warn_sw_req and signal == "危险" and not danger_req:
        add("R6", "warn", 2, "", "信号词写“危险”，但有 H 语句只要求“警告”，请核对类别")

    found_pictos = _extract_pictograms(body2)
    for p in sorted(required_pictos - found_pictos):
        add("R6", "warn", 2, "", "文本里没找到 %s（图片形式请人工核对）" % p)

    # GHS 优先规则（info）
    def punct_sources():
        src = set()
        for c in h_codes:
            entry = H_CODES.get(c)
            if entry and "GHS07" in entry[1]:
                src.add(c)
        return src

    src = punct_sources()
    if "GHS06" in found_pictos and "GHS07" in found_pictos:
        if src and src.issubset(set(PUNCT_H_SKULL)):
            add("R6", "info", 2, "", "GHS 优先规则：有骷髅时急性毒性不再用感叹号")
        elif "GHS05" in found_pictos and src & set(PUNCT_H_CORROSIVE) \
                and not (src - set(PUNCT_H_CORROSIVE)):
            add("R6", "info", 2, "", "GHS 优先规则：有腐蚀象形图时刺激性不再用感叹号")


# ---------------------------------------------------------------------------
# 文件枚举与汇总
# ---------------------------------------------------------------------------

def collect_files(paths):
    files = []
    for p in paths:
        if os.path.isdir(p):
            for root, _dirs, names in os.walk(p):
                for name in sorted(names):
                    if name.lower().endswith((".txt", ".docx")):
                        files.append(os.path.join(root, name))
        elif os.path.isfile(p):
            files.append(p)
        else:
            print("跳过不存在的路径：%s" % p, file=sys.stderr)
    return files


def check_file(path):
    return check_text(os.path.basename(path), read_any(path))


def count_levels(findings):
    err = sum(1 for f in findings if f["level"] == "error")
    warn = sum(1 for f in findings if f["level"] == "warn")
    info = sum(1 for f in findings if f["level"] == "info")
    return err, warn, info


def write_csv(path, findings):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_COLUMNS)
        writer.writeheader()
        for row in findings:
            writer.writerow(row)


def write_md(path, results):
    """results: [(file, findings)]"""
    out = ["# SDS 文本初筛报告", "", DISCLAIMER, ""]
    for fname, findings in results:
        err, warn, info = count_levels(findings)
        out.append("## 文件：%s" % fname)
        out.append("")
        out.append("error %d 条，warn %d 条，info %d 条。" % (err, warn, info))
        out.append("")
        if findings:
            out.append("| 规则 | 级别 | 部分 | 行号 | 说明 |")
            out.append("| --- | --- | --- | --- | --- |")
            for f in findings:
                out.append("| %s | %s | %s | %s | %s |" % (
                    f["rule"], f["level"], f["section"], f["line"], f["message"]))
            out.append("")
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(out))


def print_rules():
    print("规则总览")
    print("========")
    for rule_id, text in RULE_TEXTS:
        print("%s %s" % (rule_id, text))
    print("")
    print("H 语句码表（信号词 / 象形图；- 表示无要求，? 表示随类别不同不判）")
    print("--------------------------------------------------------------------")
    for code in sorted(H_CODES):
        sw, pictos = H_CODES[code]
        print("%s  信号词:%-4s  象形图:%s" % (code, sw, ",".join(pictos)))
    print("")
    print("说明：GB 30000.2～.29-2013 仍现行，不作过期判定；")
    print("      GB/T 16483-2008、GB/T 17519-2013 仍现行；")
    print("      GB 15258-2009 现行，新版已公示报批稿、未发布。")


# ---------------------------------------------------------------------------
# 命令行
# ---------------------------------------------------------------------------

def main(argv=None):
    parser = argparse.ArgumentParser(
        prog="sds_check_cn.py",
        description="中文化学品安全技术说明书（SDS）文本初筛，不替代专业审核。")
    sub = parser.add_subparsers(dest="cmd")

    p_check = sub.add_parser("check", help="检查文件或目录（目录下递归取 .txt/.docx）")
    p_check.add_argument("paths", nargs="+", help="文件或目录")
    p_check.add_argument("--csv", metavar="结果.csv", help="输出 CSV 报告")
    p_check.add_argument("--md", metavar="结果.md", help="输出 Markdown 报告")
    p_check.add_argument("--strict", action="store_true", help="warn 也视为不通过")

    sub.add_parser("rules", help="打印规则表")

    args = parser.parse_args(argv)
    if args.cmd is None or args.cmd == "rules":
        print_rules()
        return 0

    files = collect_files(args.paths)
    all_findings = []
    results = []
    for path in files:
        try:
            findings = check_file(path)
        except Exception as exc:  # 单个文件坏了不影响其它文件
            findings = [make_finding(os.path.basename(path), "-", "error", "", "",
                                     "读取失败：%s" % exc)]
        results.append((path, findings))
        all_findings.extend(findings)
        err, warn, info = count_levels(findings)
        print("%s：error %d，warn %d，info %d" % (path, err, warn, info))
        for f in findings:
            loc = "第%s部分" % f["section"] if f["section"] != "" else ""
            ln = "行%s" % f["line"] if f["line"] != "" else ""
            print("  [%s][%s]%s%s %s" % (f["rule"].upper(), f["level"], loc, ln, f["message"]))

    if args.csv:
        write_csv(args.csv, all_findings)
        print("CSV 已写入 %s" % args.csv)
    if args.md:
        write_md(args.md, results)
        print("Markdown 报告已写入 %s" % args.md)

    err, warn, _info = count_levels(all_findings)
    if err > 0 or (args.strict and warn > 0):
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())