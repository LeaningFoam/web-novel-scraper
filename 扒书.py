#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
扒书.py —— 小白用交互入口

直接双击 一键扒书.bat，按提示粘贴网址就行，不需要改任何代码。
"""

import json
import os
import sys

import lxml.html

import novel2docx as N

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

HERE = os.path.dirname(os.path.abspath(__file__))
SETTINGS_FILE = os.path.join(HERE, "设置.json")
URL_FILE = os.path.join(HERE, "网址.txt")

DEFAULT_SETTINGS = {
    "正文字体": "宋体",
    "标题字体": "微软雅黑",
    "正文字号": 12,
    "标题字号": 18,
    "行距": 1.5,
    "每章另起一页": True,
    "抓取间隔秒": 1.2,
    "同时抓几章": 3,
    "保存到文件夹": "",
}


def load_settings():
    s = dict(DEFAULT_SETTINGS)
    if os.path.exists(SETTINGS_FILE):
        try:
            with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
                s.update(json.load(f))
        except Exception as e:      # noqa: BLE001
            print(f"（设置.json 读不了，用默认值：{e}）")
    return s


def ask(prompt, default=""):
    tip = f"{prompt}"
    if default:
        tip += f" （直接回车 = {default}）"
    tip += "："
    try:
        v = input(tip).strip()
    except (EOFError, KeyboardInterrupt):
        print("\n已取消。")
        raise SystemExit(0)
    return v or default


def read_url_file():
    """读「网址.txt」：支持 `URL=` 和裸网址，`书名=` 可选。全部注释掉则视为没配。"""
    if not os.path.exists(URL_FILE):
        return None, None
    url = name = None
    try:
        with open(URL_FILE, "r", encoding="utf-8-sig", errors="ignore") as f:
            for line in f:
                line = line.strip().strip('"').strip("'")
                if not line or line.startswith("#"):
                    continue
                low = line.lower()
                if low.startswith("url=") or low.startswith("网址="):
                    url = line.split("=", 1)[1].strip()
                elif line.startswith("书名="):
                    name = line.split("=", 1)[1].strip() or None
                elif line.lower().startswith(("http://", "https://", "file://")) and url is None:
                    url = line
    except Exception:       # noqa: BLE001
        return None, None
    return (url or None), name


def build_cfg(settings, url, book_name, out_dir):
    cfg = dict(N.DEFAULT_CONFIG)
    cfg["index_url"] = url
    cfg["book_name"] = book_name
    cfg["body_font"] = settings["正文字体"]
    cfg["title_font"] = settings["标题字体"]
    cfg["body_size"] = settings["正文字号"]
    cfg["title_size"] = settings["标题字号"]
    cfg["line_spacing"] = settings["行距"]
    cfg["page_break_each_chapter"] = settings["每章另起一页"]
    cfg["delay"] = settings["抓取间隔秒"]
    cfg["workers"] = settings["同时抓几章"]
    cfg["cache_dir"] = os.path.join(HERE, "cache")
    cfg["failed_dir"] = os.path.join(HERE, "failed")
    cfg["_out_dir"] = out_dir
    return cfg


def preview(url, cfg):
    """抓目录页，报告书名和章节数，让用户有个心理预期。"""
    f = N.Fetcher(cfg)
    root = lxml.html.fromstring(f.get_html(url))
    title = N.detect_book_title(root)
    chapters = N.find_chapters(f, cfg)
    return title, chapters


def main():
    argv = sys.argv[1:]
    auto_url = auto_out = None
    auto_yes = False
    max_ch = None
    i = 0
    while i < len(argv):
        a = argv[i]
        if a in ("--url", "-u"):
            auto_url = argv[i + 1]; i += 2
        elif a in ("--out", "-o"):
            auto_out = argv[i + 1]; i += 2
        elif a in ("--max-chapters", "-n"):
            max_ch = int(argv[i + 1]); i += 2
        elif a in ("--yes", "-y"):
            auto_yes = True; i += 1
        else:
            i += 1

    print("=" * 56)
    print("           扒 书 工 具　——　网页小说转 Word")
    print("=" * 56)
    print()

    settings = load_settings()

    file_url = file_name = None
    if not auto_url:
        file_url, file_name = read_url_file()

    if auto_url:
        url = auto_url
    elif file_url:
        url = file_url
        print("检测到「网址.txt」，直接用它：")
        print("   " + url)
        if file_name:
            print("   书名：" + file_name)
        print()
    else:
        url = ""
        print("提示：这个窗口里粘贴网址用 Ctrl+V。")
        print("      如果粘贴不进去，把网址写进本文件夹的「网址.txt」再双击一次。")
        print()
        while not url:
            url = ask("第 1 步：这本书的【目录页】网址")
            if not url:
                print("   还是空的。再按一次 Ctrl+V；或者关掉窗口，改用 网址.txt。")

    url = url.strip().strip('"').strip("'").strip()
    if not url.lower().startswith(("http://", "https://", "file://")):
        print(f"\n这看着不像网址：{url}")
        print("网址要以 http:// 或 https:// 开头，重新双击跑一次吧。")
        return 1
    if "把这里换成" in url or "example.com" in url:
        print(f"\n网址还是模板里的占位符：{url}")
        print("把「把这里换成目录页网址」整段替换成真正的网址，再跑一次。")
        return 1

    out_dir = settings.get("保存到文件夹") or HERE
    out_dir = out_dir.strip() or HERE
    os.makedirs(out_dir, exist_ok=True)
    cfg = build_cfg(settings, url, "临时", out_dir)

    print("\n正在读目录，稍等……")
    try:
        title, chapters = preview(url, cfg)
    except Exception as e:      # noqa: BLE001
        print(f"\n[失败] 读不到目录：{e}")
        print("检查：网址对不对、网页在浏览器里能不能打开、有没有被网站拦截。")
        return 1

    if not chapters:
        print("\n[失败] 这个页面上没找到章节列表。")
        print("可能你给的是某一章的内页，或者章节列表是 JS 动态加载的。")
        return 1

    print(f"\n识别到书名：{title}")
    print(f"识别到章节：{len(chapters)} 章")
    print(f"第一章：{chapters[0][0]}")
    print(f"最后一章：{chapters[-1][0]}")
    print()

    default_name = file_name or title
    book_name = default_name
    if not auto_yes:
        book_name = ask("第 2 步：书名（就是 Word 封面上的标题）", default_name)

    safe = N.re.sub(r'[\\/:*?"<>|]', "_", book_name)[:60] or "book"
    default_out = auto_out or os.path.join(out_dir, f"{safe}.docx")
    if auto_yes or auto_out:
        out_path = default_out
    else:
        out_path = ask("第 3 步：保存成什么文件（回车用默认）", default_out)

    if not auto_yes:
        print()
        print(f"文件会保存到：{out_path}")
        ans = ask("第 4 步：先试抓前 3 章看看效果？(Y=试抓，N=全抓)",
                  "Y" if max_ch is None else "N")
        if ans.upper().startswith("Y"):
            max_ch = 3

    cfg["book_name"] = book_name
    print("\n开始抓取……（窗口别关，可以最小化）\n")
    try:
        out_path, total, empty = N.run(cfg, out_path, max_ch, 1)
    except Exception as e:      # noqa: BLE001
        print(f"\n[失败] {e}")
        return 1

    print()
    print("=" * 56)
    print(f"搞定！共 {total} 章")
    if empty:
        print(f"注意：其中 {empty} 章正文是空的，可能那几章结构特殊")
    print(f"文件位置：{out_path}")
    print("=" * 56)
    print()
    print("打开后记得：视图 → 导航窗格，就能看到章节树；")
    print("目录页的标题按住 Ctrl 再点，可以跳章。")

    if not auto_yes:
        ans = ask("\n现在帮你打开这个 Word 文件？(Y/n)", "Y")
        if ans.upper().startswith("Y"):
            try:
                os.startfile(out_path)      # noqa: S606
            except Exception as e:          # noqa: BLE001
                print(f"打不开（{e}），你自己去文件夹里双击吧。")
    return 0


if __name__ == "__main__":
    sys.exit(main() or 0)
