# -*- coding: utf-8 -*-
"""中文 Word 改稿自检：原件 vs 改后，十项对照。

用法：python check_docx.py 原件.docx 改后.docx [--tracked 作者名]
"""
import argparse, json, os, re, sys, zipfile

from docx import Document


def snap(path):
    d = Document(path)
    z = zipfile.ZipFile(path)
    x = z.read("word/document.xml").decode("utf-8", "ignore")
    styles = {}
    for p in d.paragraphs:
        styles[p.style.name] = styles.get(p.style.name, 0) + 1
    sizes = set()
    for p in d.paragraphs:
        for r in p.runs:
            if r.font.size:
                sizes.add(round(r.font.size.pt, 1))
    return {
        "styles": styles,
        "header": d.sections[0].header.paragraphs[0].text.strip(),
        "footer": d.sections[0].footer.paragraphs[0].text.strip(),
        "tables": [len(t.rows) * len(t.columns) for t in d.tables],
        "bold": x.count("<w:b/>"),
        "east": x.count('w:eastAsia='),
        "sizes": sizes,
        "ins": len(re.findall(r"<w:ins ", x)),
        "dele": len(re.findall(r"<w:del ", x)),
        "authors": set(re.findall(r'w:author="([^"]*)"', x)),
        "chars": len(re.sub(r"<[^>]+>", "", x)),
        "parts": len(z.namelist()),
        "paras": len(d.paragraphs),
    }


def check(src, dst, author=None):
    a, b = snap(src), snap(dst)
    items = {
        "样式没被压平": set(b["styles"]) >= set(a["styles"]),
        "页眉还在": b["header"] == a["header"],
        "表格没少": len(b["tables"]) >= len(a["tables"]) and all(
            y >= x for x, y in zip(a["tables"], b["tables"])),
        "加粗没丢": b["bold"] >= a["bold"],
        "中文字体设置还在": b["east"] >= a["east"],
        "字号层次还在": len(b["sizes"]) >= len(a["sizes"]),
        "段落数没乱": abs(b["paras"] - a["paras"]) <= 2,
        "包内部件没少": b["parts"] >= a["parts"],
        "字数变化合理": abs(b["chars"] - a["chars"]) / max(1, a["chars"]) < 0.15,
    }
    if author is not None:
        items["改动都留了痕"] = b["ins"] + b["dele"] > 0 and b["authors"] <= {author, ""}
    return {"原件": os.path.basename(src), "改后": os.path.basename(dst),
            "得分": f"{sum(items.values())}/{len(items)}",
            "没做到": [k for k, v in items.items() if not v],
            "修订": f"{b['ins']} 处插入 / {b['dele']} 处删除",
            "作者": sorted(b["authors"])}


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("dst")
    ap.add_argument("--tracked", default=None)
    a = ap.parse_args()
    r = check(a.src, a.dst, a.tracked)
    print(json.dumps(r, ensure_ascii=False, indent=1))
