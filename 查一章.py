#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
查一章.py —— 诊断某一章为什么抓不到正文

只报告页面**结构**（长度、容器、标签数量、是否在 script 里），
不打印正文一个字，所以可以直接把输出贴给人看。

用法：
    双击跑，然后粘网址
    或者：python 查一章.py "https://..../chapter/xxx.html"
"""

import os
import re
import sys

import lxml.html

import novel2docx as N

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

HERE = os.path.dirname(os.path.abspath(__file__))
CJK = re.compile(r"[\u4e00-\u9fff]")


def count_cjk(s):
    return len(CJK.findall(s or ""))


def describe(el):
    tag = el.tag if isinstance(el.tag, str) else "?"
    ident = el.get("id") or ""
    cls = (el.get("class") or "").split()
    path = tag
    if ident:
        path += "#" + ident
    if cls:
        path += "." + ".".join(cls[:2])
    return path


def main():
    url = sys.argv[1] if len(sys.argv) > 1 else ""
    if not url:
        print("粘贴要检查的那一章的网址，回车：")
        url = input().strip()
    if not url.lower().startswith(("http://", "https://", "file://")):
        print("这不是网址。")
        return 1

    cfg = dict(N.DEFAULT_CONFIG)
    cfg["cache_dir"] = os.path.join(HERE, "_diag_cache")
    cfg["delay"] = 0
    f = N.Fetcher(cfg)

    print("\n请求中……")
    html = None
    try:
        html = f.get_html(url, use_cache=False)
    except Exception as e:                      # noqa: BLE001
        print(f"[失败] 原地址请求没成功：{e}")
        print("现在自动试替代地址（换页名 / 换域名）……")
        for cand in N._alt_page1_urls(url):
            try:
                html = f.get_html(cand, use_cache=False)
                print(f"[成功] 这个地址能打开：{cand}")
                print("→ 说明原链接是死的，换域名或换页名就能抓到。")
                url = cand
                break
            except Exception as e2:             # noqa: BLE001
                print(f"   也失败：{cand}  ({e2})")
        if html is None:
            print("\n结论：原地址和所有替代地址都打不开。")
            print("      网站这一章确实没有（404 = 页面不存在），不是抽取的问题。")
            print("      只能换书源。")
            return 1

    root = lxml.html.fromstring(html)
    body = root.find("body")
    scope = body if body is not None else root
    text_all = body.text_content() if body is not None else root.text_content()
    cjk_all = count_cjk(text_all)

    print("=" * 60)
    print("1) 基本")
    print(f"   HTML 大小：{len(html)} 字节")
    t = root.xpath("//title/text()")
    print(f"   标题：{(t[0].strip()[:40] if t else '(无)')}")
    print(f"   整页中文字数：{cjk_all}")
    print(f"   <p> 个数：{len(root.xpath('//p'))}   <br> 个数：{len(root.xpath('//br'))}")

    print("\n2) 反爬 / 空页特征词（只报有没有）")
    for kw in ("登录", "验证", "请稍后", "正在加载", "人机", "滑动", "captcha",
               "访问过于频繁", "该章节不存在", "已下架", "审核"):
        print(f"   {kw}: {'有' if kw in text_all else '无'}")

    print("\n3) 候选正文容器（按中文字数排序，前 5 个）")
    cands = []
    for el in scope.iter():
        if not isinstance(el.tag, str):
            continue
        if el.tag.lower() in ("script", "style"):
            continue
        n = count_cjk(el.text_content() or "")
        if n >= 100:
            cands.append((n, el))
    cands.sort(key=lambda x: -x[0])
    if not cands:
        print("   （没有超过 100 字的容器）")
    for n, el in cands[:5]:
        ps = len(el.xpath(".//p"))
        brs = len(el.xpath(".//br"))
        print(f"   {n:>6} 字  {describe(el):<28} p={ps} br={brs}")

    print("\n4) 正文是不是藏在 <script> 里")
    js_lines = N.fallback_from_scripts(html)
    js_cjk = sum(count_cjk(x) for x in js_lines)
    plain_lines = N.extract_lines(html, "")
    plain_cjk = sum(count_cjk(x) for x in plain_lines)
    best_lines, from_js = N.extract_best_lines(html, "")
    print(f"   从 JS 字符串能捞出的中文字数：{js_cjk}")
    print(f"   常规抽取能拿到的中文字数：{plain_cjk}")
    print(f"   工具最终会走：{'JS 兜底' if from_js else '常规抽取'}"
          f"（{len(best_lines)} 行，{sum(count_cjk(x) for x in best_lines)} 字）")

    print("\n5) 结论")
    is_spa, why = N.looks_like_spa(html)
    if is_spa:
        print("   → 这是单页应用（SPA）的空壳页，正文靠 JS 渲染。")
        print(f"     证据：{why}")
        print("     本工具只读 HTML 源码，抓这种站永远是空的。")
        return 0
    if cjk_all < 50:
        print("   → 这个页面本身几乎没有文字。")
        print("     多半是：章节不存在 / 被下架 / 要登录 / 反爬验证页。")
        print("     结论：不是抽取的问题，这章换不出来。")
    elif from_js and js_cjk >= 100:
        print("   → 正文在 <script> 里，工具的 JS 兜底能处理（重跑即可）。")
    elif cands:
        print("   → 页面有正文容器，工具应该能抽到。")
        print("     如果工具仍报 0 段，把第 3 节这一坨发我，我照着写规则。")
    else:
        print("   → 有文字但没有明显容器，可能被拆成很多小片段。把输出发我。")

    dump_dir = os.path.join(HERE, "诊断")
    os.makedirs(dump_dir, exist_ok=True)
    fn = os.path.join(dump_dir, re.sub(r"\W+", "_", url)[-50:] + ".html")
    with open(fn, "w", encoding="utf-8") as fp:
        fp.write(f"<!-- URL: {url} -->\n")
        fp.write(html)
    print(f"\n原始页面已存：{fn}")
    print("（不想给人看内容的话，只发上面 1~5 节的输出就行）")
    return 0


if __name__ == "__main__":
    sys.exit(main() or 0)
