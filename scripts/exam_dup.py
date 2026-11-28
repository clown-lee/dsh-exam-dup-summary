#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Merge duplicate multiple-choice questions from exam .docx files into an
existing summary .docx that follows the standard "重复题目汇总" layout.

The summary document is expected to have three sections:
  一、单项选择   numbered items "N. stem" + one "A. ... B. ..." option line +
                record lines "第X套 第M题：B（option text）"
  二、完形填空   numbered title + "出现套次：第 5、11 套。" body lines
  三、翻译题     numbered title + "出现套次：..." body lines

Usage:
  python exam_dup.py --summary S.docx --exam 11=A.docx --exam 12=B.docx \
      --out OUT.docx [--title "..."] [--dry-run]

Prints one JSON object on stdout; human progress goes to stderr.
"""
from __future__ import annotations

import argparse
import copy
import difflib
import json
import os
import re
import sys
import traceback

try:
    import docx
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except Exception as exc:  # pragma: no cover
    print(json.dumps({"ok": False, "error": "python-docx is required: %s" % exc},
                     ensure_ascii=False))
    sys.exit(2)

Q_RE = re.compile(r"^(\d{1,2})\.\s+(.*)$")
OPT_RE = re.compile(r"^([A-D])[.、]\s*(.*)$")
ANS_RE = re.compile(r"^答案[：:]\s*([A-D])")
REC_RE = re.compile(r"^第(\d+)套 第([\d.]+)题")
SEP = r"[\u3000 ]{2,}"

DIGITS = "零一二三四五六七八九"


def cn_num(n: int) -> str:
    if n < 10:
        return DIGITS[n]
    if n < 20:
        return "十" + (DIGITS[n % 10] if n % 10 else "")
    if n < 100:
        return DIGITS[n // 10] + "十" + (DIGITS[n % 10] if n % 10 else "")
    return str(n)


# ---------------------------------------------------------------- parsing ----

def parse_exam(path):
    """Return {'choice':[{no,stem,options,answer}], 'cloze_title', 'cloze_head', 'text'}."""
    d = docx.Document(path)
    ps = [p.text.strip() for p in d.paragraphs]
    out = {"choice": [], "cloze_title": "", "cloze_head": "", "text": "",
           "has_cloze": False, "has_text": False}
    mode = None
    cur = None
    after_cloze_head = False
    for t in ps:
        if not t:
            continue
        if re.match(r"^一、", t):
            mode, cur, after_cloze_head = "choice", None, False
            continue
        if re.match(r"^二、", t):
            mode, after_cloze_head = "cloze", True
            out["has_cloze"] = True
            continue
        if re.match(r"^三、", t):
            mode = "text"
            out["has_text"] = True
            continue
        if mode == "choice":
            m = Q_RE.match(t)
            if m and not OPT_RE.match(t):
                cur = {"no": m.group(1), "stem": m.group(2), "options": [], "answer": ""}
                out["choice"].append(cur)
                continue
            m = OPT_RE.match(t)
            if m and cur is not None:
                cur["options"].append((m.group(1), m.group(2).strip()))
                continue
            m = ANS_RE.match(t)
            if m and cur is not None:
                cur["answer"] = m.group(1)
                continue
        elif mode == "cloze":
            if after_cloze_head:
                if t.startswith("阅读下面") or t.startswith("从每题"):
                    continue
                if len(t) < 70 and not re.search(r"[.。!?]", t) and not out["cloze_title"]:
                    out["cloze_title"] = t
                    out["cloze_head"] = t
                    after_cloze_head = False
                elif not out["cloze_title"] and len(t) >= 70:
                    out["cloze_head"] = t[:200]
                    after_cloze_head = False
        elif mode == "text":
            if len(t) > 80 and not out["text"]:
                out["text"] = t
    return out


def parse_summary(path):
    """Return the 一、单项选择 items: [{idx, stem, opts, recs}]."""
    d = docx.Document(path)
    ps = [p.text.strip() for p in d.paragraphs]
    items, sec = [], None
    cur = None
    for t in ps:
        if not t:
            continue
        if t.startswith("一、"):
            sec = "choice"
            continue
        if t.startswith("二、"):
            sec = "cloze"
            continue
        if t.startswith("三、"):
            sec = "text"
            continue
        if sec != "choice":
            continue
        m = Q_RE.match(t)
        if m and not OPT_RE.match(t):
            cur = {"idx": m.group(1), "stem": m.group(2), "opts": "", "recs": []}
            items.append(cur)
            continue
        m = re.match(r"^([A-D])\.\s", t)
        if m and cur is not None and not cur["opts"]:
            cur["opts"] = t
            continue
        if t.startswith("第") and cur is not None:
            cur["recs"].append(t)
    return items


# -------------------------------------------------------------- matching ----

def norm(s: str) -> str:
    s = re.sub(r"_{2,}", " _ ", s).lower()
    s = re.sub(r"[^a-z0-9_ ]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def split_optline(line):
    out = []
    for seg in re.split(SEP + r"(?=[A-D]\.)", line):
        m = re.match(r"^([A-D])\.\s*(.*)$", seg.strip())
        if m:
            out.append((m.group(1), m.group(2).strip()))
    return out


def optset_pairs(pairs):
    return {norm(t) for _, t in pairs if norm(t)}


def jac(a, b):
    if not a or not b:
        return 0.0
    return len(a & b) / len(a | b)


def opt_text(q, letter):
    for L, t in q.get("options", []):
        if L == letter:
            return t
    return ""


def rec_line(setno, q):
    ans = q.get("answer") or ""
    return "第%d套 第%s题：%s（%s）" % (setno, q["no"], ans, opt_text(q, ans))


# ------------------------------------------------------------ plan/match ----

def build_plan(summary_items, new_qs):
    """new_qs: [(setno, question)]. Returns (pools, new_items)."""
    S = summary_items
    assign, unmatched = {}, []
    for setno, q in new_qs:
        sc = sorted(((difflib.SequenceMatcher(None, norm(q["stem"]), norm(it["stem"])).ratio(),
                      it["idx"]) for it in S), reverse=True)
        if sc and sc[0][0] >= 0.9:
            assign.setdefault(sc[0][1], []).append((setno, q))
        else:
            unmatched.append((setno, q))

    rest = []
    for setno, q in unmatched:
        st = norm(q["stem"])
        hit = None
        if len(st) >= 18:
            for it in S:
                sc = norm(it["stem"])
                if ((sc.startswith(st) or st.startswith(sc))
                        and abs(len(sc) - len(st)) > 8
                        and jac(optset_pairs(q["options"]), optset_pairs(split_optline(it["opts"]))) >= 0.5):
                    hit = it["idx"]
                    break
        if hit:
            assign.setdefault(hit, []).append((setno, q))
        else:
            rest.append((setno, q))
    unmatched = rest

    changed = True
    pools = {i: list(v) for i, v in assign.items()}
    while changed:
        changed = False
        rest = []
        for setno, q in unmatched:
            hit = None
            for idx, lst in pools.items():
                for _, q2 in lst:
                    if difflib.SequenceMatcher(None, norm(q["stem"]), norm(q2["stem"])).ratio() >= 0.9:
                        hit = idx
                        break
                if hit:
                    break
            if hit:
                pools[hit].append((setno, q))
                changed = True
            else:
                rest.append((setno, q))
        unmatched = rest

    n = len(unmatched)
    parent = list(range(n))

    def find(a):
        while parent[a] != a:
            parent[a] = parent[parent[a]]
            a = parent[a]
        return a

    for i in range(n):
        for j in range(i + 1, n):
            if difflib.SequenceMatcher(None, norm(unmatched[i][1]["stem"]),
                                       norm(unmatched[j][1]["stem"])).ratio() >= 0.9:
                parent[find(i)] = find(j)

    clusters = {}
    for i in range(n):
        clusters.setdefault(find(i), []).append(unmatched[i])
    new_items = [v for v in clusters.values() if len(v) > 1]
    new_items.sort(key=lambda v: (min(s for s, _ in v), v[0][1]["no"]))
    return pools, new_items


# ------------------------------------------------------------- docx edit ----

def set_para_text(p, text):
    runs = p.runs
    if not runs:
        p.add_run(text)
        return
    runs[0].text = text
    for r in runs[1:]:
        r.text = ""


def clone_para(src_p, text):
    new = copy.deepcopy(src_p)
    src_r = None
    for child in list(new):
        if child.tag == qn("w:r") and src_r is None:
            src_r = child
        if child.tag != qn("w:pPr"):
            new.remove(child)
    r = OxmlElement("w:r")
    if src_r is not None:
        rpr = src_r.find(qn("w:rPr"))
        if rpr is not None:
            r.append(copy.deepcopy(rpr))
    t = OxmlElement("w:t")
    t.text = text
    t.set(qn("xml:space"), "preserve")
    r.append(t)
    new.append(r)
    return new


def add_sets(text, adds):
    m = re.match(r"(出现套次：第\s*)(.*?)(\s*套)", text, re.S)
    if not m:
        return text
    nums = sorted(set(int(x) for x in re.findall(r"\d+", m.group(2))) | set(adds))
    return m.group(1) + "、".join(str(x) for x in nums) + m.group(3)


def find_para(paras, prefix):
    for i, p in enumerate(paras):
        if p.text.strip().startswith(prefix):
            return i
    return None


# ------------------------------------------------------------------ main ----

def run(args):
    warnings = []
    summary_path = os.path.abspath(args.summary)
    if not os.path.exists(summary_path):
        raise SystemExit("summary not found: %s" % summary_path)

    exams = []
    for spec in args.exam:
        if "=" in spec and re.match(r"^\d+=", spec):
            no, path = spec.split("=", 1)
            setno = int(no)
        else:
            path = spec
            m = re.search(r"(\d{1,2})(?!.*\d)", os.path.splitext(os.path.basename(path))[0])
            setno = int(m.group(1)) if m else None
        path = os.path.abspath(path)
        if not os.path.exists(path):
            raise SystemExit("exam not found: %s" % path)
        exams.append((setno, path))

    known = [s for s, _ in exams if s]
    next_no = (max(known) + 1) if known else 1
    resolved = []
    for setno, path in exams:
        if setno is None:
            setno = next_no
            next_no += 1
            warnings.append("推断套号 %d <- %s" % (setno, os.path.basename(path)))
        resolved.append((setno, path))

    S = parse_summary(summary_path)
    if not S:
        raise SystemExit("no choice items found in summary; check the 一、单项选择 section")

    new_qs, cloze_titles = [], []
    for setno, path in resolved:
        ex = parse_exam(path)
        for q in ex["choice"]:
            new_qs.append((setno, q))
        if ex["cloze_title"] or ex["cloze_head"]:
            cloze_titles.append((setno, ex["cloze_title"], ex["cloze_head"]))
        if not ex["choice"]:
            warnings.append("no multiple-choice questions parsed: %s" % os.path.basename(path))

    pools, new_items = build_plan(S, new_qs)
    max_set = max([setno for setno, _ in new_qs] or [0])

    matched_q = sum(len(v) for v in pools.values())
    new_q = sum(len(v) for v in new_items)
    stats = {
        "summaryItems": len(S),
        "examQuestions": len(new_qs),
        "matchedItems": len(pools),
        "matchedQuestions": matched_q,
        "newItems": len(new_items),
        "newItemQuestions": new_q,
        "singles": len(new_qs) - matched_q - new_q,
    }

    if args.dry_run:
        return {
            "ok": True,
            "dryRun": True,
            "summaryPath": summary_path,
            "sets": [{"setNo": s, "file": p} for s, p in resolved],
            "stats": stats,
            "newItemsPreview": [
                "%s | %s" % ("/".join("第%d套第%s题" % (s, q["no"]) for s, q in v),
                             max(v, key=lambda x: len(x[1]["stem"]))[1]["stem"][:60])
                for v in new_items[:10]],
            "clozeTitles": ["%d:%s" % (s, (t or h[:40])) for s, t, h in cloze_titles],
            "warnings": warnings,
        }

    d = docx.Document(summary_path)
    paras = d.paragraphs

    # --- title + intro ---
    if paras:
        t0 = paras[0].text.strip()
        new_title = args.title or re.sub(r"（[^）]*套）", "（%s套）" % cn_num(max_set), t0)
        if new_title != t0:
            set_para_text(paras[0], new_title)
    if len(paras) > 1:
        intro = paras[1].text
        intro2 = re.sub(r"第一至第[^套]*套", "第一至第%s套" % cn_num(max_set), intro)
        intro2 = re.sub(r"（[^）]*套）", "（%s套）" % cn_num(max_set), intro2)
        if intro2 != intro:
            set_para_text(paras[1], intro2)

    # --- templates ---
    rec_template = next((p for p in paras if REC_RE.match(p.text.strip())), None)
    if rec_template is None:
        raise SystemExit("record template line not found (第N套 第M题：...)")

    sec1 = find_para(paras, "一、")
    sec2 = find_para(paras, "二、")
    if sec1 is None or sec2 is None:
        raise SystemExit("sections 一、/二、 not found")

    stem_tpl = opt_tpl = None
    for i in range(sec1 + 1, sec2):
        t = paras[i].text.strip()
        if stem_tpl is None and Q_RE.match(t) and not OPT_RE.match(t):
            stem_tpl = paras[i]._p
        elif stem_tpl is not None and opt_tpl is None and re.match(r"^[A-D]\.\s", t):
            opt_tpl = paras[i]._p
            break
    if stem_tpl is None or opt_tpl is None:
        raise SystemExit("item templates not found between 一、 and 二、")

    # --- item blocks ---
    order = {p._p: i for i, p in enumerate(paras)}
    item_blocks, cur = [], None
    for p in paras:
        t = p.text.strip()
        m = Q_RE.match(t)
        if m and not OPT_RE.match(t):
            cur = {"idx": m.group(1), "recs": [], "opts": None, "p": p}
            item_blocks.append(cur)
            continue
        if cur is not None:
            if REC_RE.match(t):
                cur["recs"].append(p)
            elif re.match(r"^[A-D]\.\s", t) and cur["opts"] is None:
                cur["opts"] = p
    item_blocks = [b for b in item_blocks
                   if order[paras[sec1]._p] < order[b["p"]._p] < order[paras[sec2]._p]]

    added = 0
    for block in item_blocks:
        idx = block["idx"]
        if idx not in pools:
            continue
        existing = set()
        for p in block["recs"]:
            m = REC_RE.match(p.text.strip())
            if m:
                existing.add((m.group(1), m.group(2)))
        anchor = block["recs"][-1]._p if block["recs"] else (
            block["opts"]._p if block["opts"] else block["p"]._p)
        last = anchor
        for setno, q in sorted(pools[idx], key=lambda x: (x[0], int(float(x[1]["no"])))):
            if (str(setno), q["no"]) in existing:
                continue
            el = clone_para(rec_template._p, rec_line(setno, q))
            last.addnext(el)
            last = el
            added += 1

    next_no = max(int(b["idx"]) for b in item_blocks) + 1
    start_no = next_no
    for v in new_items:
        v = sorted(v, key=lambda x: (x[0], int(float(x[1]["no"]))))
        best = max(v, key=lambda x: len(x[1]["stem"]))
        opt_line = "　　".join("%s. %s" % (L, t) for L, t in best[1]["options"])
        paras[sec2]._p.addprevious(clone_para(stem_tpl, "%d. %s" % (next_no, best[1]["stem"])))
        paras[sec2]._p.addprevious(clone_para(opt_tpl, opt_line))
        last = None
        for setno, q in v:
            el = clone_para(rec_template._p, rec_line(setno, q))
            if last is None:
                paras[sec2]._p.addprevious(el)
            else:
                last.addnext(el)
            last = el
        next_no += 1

    # --- cloze / text set lists ---
    def update_section_titles(section_prefix, mapping):
        for kw, adds in mapping.items():
            hit = next((i for i, p in enumerate(paras) if kw in p.text), None)
            if hit is None:
                warnings.append("未找到段落：%s" % kw)
                continue
            body = paras[hit + 1]
            if not body.text.strip().startswith("出现套次"):
                warnings.append("套次行异常：%s" % kw)
                continue
            set_para_text(body, add_sets(body.text.strip(), adds))

    cloze_items = []
    for i in range(sec2 + 1, len(paras) - 1):
        t = paras[i].text.strip()
        if Q_RE.match(t) and not OPT_RE.match(t) and paras[i + 1].text.strip().startswith("出现套次"):
            cloze_items.append((t, i + 1))

    def cloze_key(text):
        t = re.sub(r"^\d+\.\s*", "", text)
        t = re.sub(r"[（(].*?[）)]", "", t)
        return norm(t)

    unmatched_cloze = []
    for setno, title, head in cloze_titles:
        hit, hit_score = None, 0.0
        for ctitle, body_i in cloze_items:
            if title:
                sc = difflib.SequenceMatcher(None, norm(title), cloze_key(ctitle)).ratio()
            else:
                nt, nh = cloze_key(ctitle), norm(head)
                sc = 1.0 if nh.startswith(nt) else 0.0
            if sc > hit_score:
                hit, hit_score = (ctitle, body_i), sc
        if hit is not None and hit_score >= 0.85:
            body = paras[hit[1]]
            set_para_text(body, add_sets(body.text.strip(), [setno]))
        else:
            unmatched_cloze.append((setno, title, head))

    # append missing cloze entries before 三、
    if unmatched_cloze and cloze_items:
        groups = {}
        for setno, title, head in unmatched_cloze:
            key = norm(title or head[:40])
            groups.setdefault(key, {"title": title or head[:40], "sets": []})["sets"].append(setno)
        sec3_i = find_para(paras, "三、")
        if sec3_i is not None:
            title_tpl = paras[cloze_items[0][1] - 1]._p
            body_tpl = paras[cloze_items[0][1]]._p
            next_cloze_no = max(int(re.match(r"^(\d+)\.", ct).group(1)) for ct, _ in cloze_items) + 1
            for g in groups.values():
                names = "、".join("第 %d 套" % s for s in sorted(g["sets"]))
                body_text = "出现套次：%s。短文主题见对应试卷，同一组 20 个空，答案以该套原卷标准答案为准。" % names
                paras[sec3_i]._p.addprevious(clone_para(title_tpl, "%d. %s" % (next_cloze_no, g["title"])))
                paras[sec3_i]._p.addprevious(clone_para(body_tpl, body_text))
                next_cloze_no += 1

    for setno, title, head in unmatched_cloze:
        warnings.append("已新增完形条目（第%d套）：%s（请人工补充短文说明）" % (setno, title or head[:40]))

    for spec in (args.set_cloze or []):
        kw, _, no = spec.partition("=")
        update_section_titles("二、", {kw.strip(): [int(no)]})
    for spec in (args.set_text or []):
        kw, _, no = spec.partition("=")
        update_section_titles("三、", {kw.strip(): [int(no)]})

    out = os.path.abspath(args.out)
    os.makedirs(os.path.dirname(out) or ".", exist_ok=True)
    d.save(out)

    stats["addedRecords"] = added
    stats["newItemRange"] = [start_no, next_no - 1] if new_items else None
    return {
        "ok": True,
        "summaryPath": summary_path,
        "outputPath": out,
        "title": paras[0].text.strip() if paras else "",
        "sets": [{"setNo": s, "file": p} for s, p in resolved],
        "stats": stats,
        "warnings": warnings,
    }


def main():
    ap = argparse.ArgumentParser(description="Merge duplicate exam questions into a summary docx")
    ap.add_argument("--summary", required=True, help="existing summary .docx")
    ap.add_argument("--exam", action="append", default=[], help="exam .docx, optionally SET=path")
    ap.add_argument("--out", required=True, help="output .docx")
    ap.add_argument("--title", default=None, help="override document title")
    ap.add_argument("--set-cloze", action="append", default=[], help="KEY=SET to add a cloze set")
    ap.add_argument("--set-text", action="append", default=[], help="KEY=SET to add a translation set")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--json", action="store_true", help="compatibility flag; JSON is always printed")
    args = ap.parse_args()
    if not args.exam:
        print(json.dumps({"ok": False, "error": "at least one --exam is required"}, ensure_ascii=False))
        return 2
    try:
        result = run(args)
    except SystemExit as exc:
        print(json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False))
        return 2
    except Exception as exc:  # noqa: BLE001
        traceback.print_exc(file=sys.stderr)
        print(json.dumps({"ok": False, "error": "%s: %s" % (type(exc).__name__, exc)}, ensure_ascii=False))
        return 1
    print(json.dumps(result, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
