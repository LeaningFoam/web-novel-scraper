#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
novel2docx.py —— 「多页章节 → Word」抓取引擎（被 扒书.py 调用）

小白不用直接运行这个文件，双击 一键扒书.bat 就行。

核心能力
--------
1. 自动识别目录页里的章节列表（不用写 XPath）
2. 自动识别正文容器（不用写 XPath）
3. 章节内「下一页」自动翻页，翻到下一章自动停
4. 断点续抓：抓过的存 cache/，断了重跑只补缺的
5. 输出 docx：每章 Heading 1 → Word 导航窗格有章节树；
   开头目录页是内部超链接 → Ctrl+点击跳章
"""

import concurrent.futures as futures
import hashlib
import html as html_lib
import json
import os
import random
import re
import sys
import time
from urllib.parse import urljoin, urlparse, urlunparse

import lxml.html
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


DEFAULT_CONFIG = {
    "book_name": "未命名",
    "author": "",
    "index_url": "",
    "index_page_pattern": "",
    "index_page_range": [1, 1],
    "max_toc_pages": 100,

    "user_agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                   "AppleWebKit/537.36 (KHTML, like Gecko) "
                   "Chrome/120.0.0.0 Safari/537.36"),
    "referer": "",
    "cookie": "",
    "timeout": 30,
    "retries": 3,
    "retry_backoff": 2.0,
    "delay": 1.2,
    "workers": 3,
    "encoding": "auto",

    # 留空 = 自动识别
    "chapter_xpath": "",
    "chapter_href_regex": r"(/chapter/[\w/]+\.html|/\d+_\d+\.html|/\d+\.html)",
    "title_strip_regex": r"^\s*(正文\s*)?",

    "content_xpath": "",
    "next_page_xpath": "",
    "next_page_keywords": ["下一页", "下一頁", "下页", "下頁", "下一节", "下一節",
                           "继续阅读", "繼續閱讀", "下一頁繼續"],
    "max_pages_per_chapter": 15,

    "noise_patterns": [
        r"本章未完", r"点击下一页", r"請點擊下一頁", r"请点击下一",
        r"请记住本站", r"請記住本站", r"最新网址", r"最新地址",
        r"手机用户请", r"手机阅读请", r"章节错误", r"内容举报",
        r"加入书签", r"投推荐票", r"天才一秒记住", r"一秒记住",
        r"为了您更好的阅读", r"本章由.*提供",
        r"^上一章", r"^下一章", r"^返回目录", r"^目\s*录$",
    ],

    "body_font": "宋体",
    "title_font": "微软雅黑",
    "body_size": 12,
    "title_size": 18,
    "line_spacing": 1.5,
    "first_line_chars": 200,
    "page_break_each_chapter": True,
    "failed_dir": "failed",
    "empty_retries": 2,
}

_WS = re.compile(r"[ \t\u3000\xa0]+")

NAV_WORDS = {
    "首页", "目录", "章节目录", "分类", "排行", "书架", "登录", "注册",
    "上一页", "下一页", "末页", "首页 ", "全本", "排行榜", "我的书架",
    "返回目录", "加入书签", "全文阅读", "阅读记录", "完本", "玄幻", "都市",
    "更多", "查看更多", "全部", "展开", "收起", "换源", "听书", "投推荐票",
}


# --------------------------------------------------------------------------
# HTTP
# --------------------------------------------------------------------------
class Fetcher:
    def __init__(self, cfg):
        self.cfg = cfg
        self.cache_dir = cfg.get("cache_dir") or "cache"
        os.makedirs(self.cache_dir, exist_ok=True)

    def _headers(self, url):
        p = urlparse(url)
        h = {
            "User-Agent": self.cfg["user_agent"],
            "Accept": ("text/html,application/xhtml+xml,application/xml;q=0.9,"
                       "image/avif,image/webp,*/*;q=0.8"),
            "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
            "Connection": "keep-alive",
        }
        h["Referer"] = self.cfg.get("referer") or (
            f"{p.scheme}://{p.netloc}/" if p.netloc else "")
        if self.cfg.get("cookie"):
            h["Cookie"] = self.cfg["cookie"]
        return h

    def _cache_path(self, url):
        return os.path.join(self.cache_dir,
                            hashlib.sha1(url.encode()).hexdigest() + ".html")

    def get_html(self, url, use_cache=True):
        cp = self._cache_path(url)
        if use_cache and os.path.exists(cp) and os.path.getsize(cp) > 256:
            with open(cp, "rb") as f:
                return self._decode(f.read(), "utf-8")

        import urllib.error
        import urllib.request

        last = None
        for attempt in range(1, self.cfg["retries"] + 1):
            try:
                req = urllib.request.Request(url, headers=self._headers(url))
                with urllib.request.urlopen(req, timeout=self.cfg["timeout"]) as r:
                    raw = r.read()
                    charset = self.cfg.get("encoding")
                    if charset in (None, "auto"):
                        charset = r.headers.get_content_charset() or "auto"
                text = self._decode(raw, charset)
                with open(cp, "wb") as f:
                    f.write(text.encode("utf-8"))
                time.sleep(self.cfg["delay"] * random.uniform(0.7, 1.3))
                return text
            except Exception as e:      # noqa: BLE001
                last = e
                if attempt < self.cfg["retries"]:
                    wait = self.cfg["retry_backoff"] ** attempt
                    print(f"    [重试 {attempt}] {e}, {wait:.1f} 秒后再来")
                    time.sleep(wait)
        raise RuntimeError(f"抓取失败: {last}")

    def invalidate(self, url):
        """删掉某个 URL 的缓存，下次重新下载（页面抓空了要用）。"""
        cp = self._cache_path(url)
        try:
            if os.path.exists(cp):
                os.remove(cp)
        except OSError:
            pass

    @staticmethod
    def _decode(raw, charset="auto"):
        if charset and charset != "auto":
            for enc in (charset, "utf-8", "gb18030"):
                try:
                    return raw.decode(enc)
                except (UnicodeDecodeError, LookupError):
                    pass
        head = raw[:4096].decode("ascii", "ignore").lower()
        m = re.search(r'charset=["\']?([\w-]+)', head)
        encs = ([m.group(1)] if m else []) + ["utf-8", "gb18030", "big5"]
        for enc in encs:
            try:
                return raw.decode(enc)
            except (UnicodeDecodeError, LookupError):
                continue
        return raw.decode("utf-8", "replace")


# --------------------------------------------------------------------------
# 自动识别
# --------------------------------------------------------------------------
def clean_title(s, cfg=None):
    s = re.sub(r"<[^>]+>", "", s or "")
    s = html_lib.unescape(s).strip()
    if cfg and cfg.get("title_strip_regex"):
        s = re.sub(cfg["title_strip_regex"], "", s).strip()
    return _WS.sub(" ", s)


def detect_book_title(root):
    """从目录页猜书名。"""
    for xp in ("//h1", "//*[@id='info']/h1", "//*[contains(@class,'bookname')]/h1"):
        hit = root.xpath(xp)
        if hit:
            t = clean_title(hit[0].text_content())
            if 1 < len(t) < 40:
                return t
    meta = root.xpath("//meta[@property='og:title']/@content")
    if meta:
        return clean_title(meta[0]).split("_")[0].split("-")[0].strip()
    t = root.xpath("//title/text()")
    if t:
        raw = clean_title(t[0])
        for sep in ("_", "-", "—", "|", "《"):
            if sep in raw:
                raw = raw.split(sep)[0]
                break
        return raw.strip()
    return "未命名"


def auto_detect_content(root):
    """找出最像正文字块的元素：字多、链接少、换行多。"""
    best, best_score = None, 0.0
    body = root.find("body")
    scope = body if body is not None else root

    for el in scope.iter():
        if not isinstance(el.tag, str):
            continue
        if el.tag.lower() not in ("div", "article", "section", "td", "main", "pre"):
            continue
        txt = el.text_content() or ""
        n = len(txt.strip())
        if n < 200:
            continue
        links = el.xpath(".//a")
        ltxt = sum(len((a.text_content() or "").strip()) for a in links)
        density = min(ltxt / float(n), 1.0)
        breaks = len(el.xpath(".//br")) + len(el.xpath(".//p"))
        score = n * (1.0 - density) * (1.0 + min(breaks, 80) / 80.0)
        if score > best_score:
            best, best_score = el, score
    return best


def _href_shape(href):
    """把 href 里的数字换成 #，得到「链接形态」指纹。
    /chapter/123/4567.html -> /chapter/#/#.html
    同一批章节链接形态必然一致，导航/广告链接形态则不同。"""
    s = re.sub(r"[?#].*$", "", href)
    s = re.sub(r"\d+", "#", s)
    return s


def _anchor_buckets(root):
    """把页面上「像章节标题」的链接收进桶里，保持文档顺序。"""
    buckets = []          # [(txt, href, shape)]
    for a in root.xpath("//a[@href]"):
        href = (a.get("href") or "").strip()
        if not href or href.startswith(("#", "javascript:", "mailto:", "tel:")):
            continue
        txt = _WS.sub(" ", a.text_content() or "").strip()
        if not (2 <= len(txt) <= 60):
            continue
        if txt in NAV_WORDS:
            continue
        # 纯数字多半是页码（"10" "23"），不是章节标题
        if txt.isdigit() and len(txt) <= 3:
            continue
        shape = _href_shape(href)
        if len(shape) < 4:
            continue
        buckets.append((txt, href, shape))
    return buckets


def _dominant_shape(buckets, min_count=3):
    from collections import Counter
    if not buckets:
        return None, 0
    counter = Counter(s for _, _, s in buckets)
    shape, count = counter.most_common(1)[0]
    if count < min_count:
        return None, count
    return shape, count


def pick_chapters_by_shape(buckets, shape, page_url, prefix=None):
    """按形态挑章节链接；给了 prefix 就再多收一条：
    URL 落在同一本书章节目录下的，即使形态略有出入也算（防漏掉个别奇怪的章节链接）。"""
    out, seen = [], set()
    for txt, href, s in buckets:
        absu = urljoin(page_url, href)
        ok = (s == shape) or (prefix is not None and absu.startswith(prefix))
        if not ok:
            continue
        if absu in seen:
            continue
        seen.add(absu)
        out.append((txt, absu))
    return out


def auto_find_chapters(root, page_url):
    """按 URL 形态聚类找章节列表。

    为什么不用「同一个父节点」分组：章节列表常常是 <ul><li><a>，
    每个 a 的父节点是各自的 li，一组只有 1 个链接，根本聚不起来。
    形态聚类不受 DOM 嵌套影响，也不怕分卷分成好几个 <ul>。
    """
    buckets = _anchor_buckets(root)
    shape, _ = _dominant_shape(buckets)
    if not shape:
        return []
    return pick_chapters_by_shape(buckets, shape, page_url)


PAGE_WORDS = {
    "下一页", "下一頁", "下页", "下頁", "末页", "末頁", "尾页", "尾頁",
    "最后页", "最後頁", "最后", "最後", "next", "NEXT",
    # 游标式分页常见的按钮文字
    "继续阅读", "繼續閱讀", "继续看", "继续", "更多章节", "更多章節",
    "查看更多", "加载更多", "加載更多", "下一批", "后一页", "後一頁",
}

# 「下一页 »」这种带装饰符的写法，先把非文字字符剥掉再比对
_NON_WORD = re.compile(r"[^\w\u4e00-\u9fff]+")


def _core_text(txt):
    return _NON_WORD.sub("", txt or "")


def is_page_word(txt):
    core = _core_text(txt)
    if not core:
        return False
    if core in PAGE_WORDS:
        return True
    # 「下一页»」「下一頁>>>」「下页→」这类：去掉符号后以页词开头也算
    return any(core.startswith(w) for w in PAGE_WORDS if len(w) >= 2)


def page_num_from_text(txt):
    """从链接文字里抠页码：'3' -> 3, '第3页' -> 3, '[3]' -> 3, '3/8' -> 3。"""
    raw = _WS.sub("", txt or "")
    # 「3/8」这种必须先去认，不能先剥符号，否则 "/" 一删就变成 38 了
    m = re.fullmatch(r"(\d{1,3})\s*/\s*(\d{1,3})", raw)
    if m:
        return int(m.group(1))
    core = _core_text(txt)
    if not core:
        return None
    if core.isdigit() and 1 <= len(core) <= 3:
        return int(core)
    m = re.search(r"第(\d{1,3})[页頁]", core)
    if m:
        return int(m.group(1))
    return None


def detect_total_pages(root, chapter_shape):
    """猜目录一共几页：先看页面上写的「共 N 页」，再看页码链接的最大值。"""
    total = 0
    try:
        flat = re.sub(r"\s+", "", root.text_content() or "")
    except Exception:       # noqa: BLE001
        flat = ""
    for pat in (r"共(\d{1,3})页", r"/(\d{1,3})页", r"第\d{1,3}页/共(\d{1,3})页",
                r"(\d{1,3})/\d{1,3}页"):
        for m in re.finditer(pat, flat):
            try:
                total = max(total, int(m.group(1)))
            except (ValueError, IndexError):
                pass
    for a in root.xpath("//a[@href]"):
        href = (a.get("href") or "").strip()
        if not href or href.startswith(("#", "javascript:")):
            continue
        if chapter_shape and _href_shape(href) == chapter_shape:
            continue
        core = _core_text(a.text_content())
        if core.isdigit() and 1 <= len(core) <= 3:
            total = max(total, int(core))
    return total or 0


def _scope_segs(url):
    """取 URL 的第一段路径：/book/27738/List2.html -> ('book',)。"""
    p = urlparse(url)
    return p.netloc.lower(), tuple(s for s in p.path.split("/") if s)[:1]


def _same_scope(a, b):
    """两个 URL 是否在同一本书的区域里。

    只比最外层目录，不比两层，因为目录分页有时和入口页不同级：
      /book/1/       + /book/1/list_2.html    ✓
      /book/1.html   + /book/1_2.html         ✓（第二段不同也算同书）
      /book/27738/   + /txt/83857.html        ✗ 别的书
    """
    na, sa = _scope_segs(a)
    nb, sb = _scope_segs(b)
    if na != nb:
        return False
    if not sa or not sb:
        return True
    return sa == sb


def collect_toc_page_links(root, page_url, chapter_shape, exclude=None):
    """找「目录页自己的分页」链接，返回 [(绝对URL, 页码或None)]。

    章节链接的 URL 形态和目录分页链接通常不一样：
      章节  /book/12345/5667483.html   -> /book/#/#.html
      分页  /book/12345/list_1_2.html  -> /book/#/list_#_#.html
    所以形态不同 + 文字是数字或「下一页」的，就当分页。

    页码要从链接文字里读出来（"3" -> 3），因为队列要按页码排序，
    不然第 8 页可能在第 3 页之前被处理，章节顺序就乱了。
    """
    exclude = exclude or set()
    out, seen = [], set()

    def _same_path_diff_query(absu):
        """同一路径、只有查询参数不同 —— 游标式翻页就长这样：
             /reader/1526/index.html?after=96170
           这种按钮文字是「继续阅读」之类，光看文字认不出来，所以看结构。"""
        a, b = urlparse(absu), urlparse(page_url)
        return (a.netloc == b.netloc and a.path == b.path
                and bool(a.query) and a.query != b.query)

    def _add(absu, num):
        if not absu or absu == page_url or absu in exclude or absu in seen:
            return
        seen.add(absu)
        out.append((absu, num))

    for a in root.xpath("//a[@href]"):
        href = (a.get("href") or "").strip()
        if not href or href.startswith(("#", "javascript:", "mailto:", "tel:")):
            continue
        txt = _WS.sub("", a.text_content() or "")
        core = _core_text(txt)
        rel = (a.get("rel") or "").lower()
        absu = urljoin(page_url, href)
        num = page_num_from_text(txt)          # "3" / "第3页" / "[3]" / "3/8"
        is_word = is_page_word(txt)
        is_next = "next" in rel
        if not (num is not None or is_word or is_next or _same_path_diff_query(absu)):
            continue
        if _href_shape(href) == chapter_shape and not is_word:
            continue        # 和章节同一形态又不是翻页词 → 是章节
        _add(absu, num)

    # 有些站用 <select><option value="...">跳页
    for opt in root.xpath("//select//option[@value]"):
        v = (opt.get("value") or "").strip()
        if not v or v.startswith(("#", "javascript:")):
            continue
        low = v.lower()
        if not (low.endswith((".html", ".htm")) or "/" in v):
            continue
        core = _core_text(opt.text_content())
        num = int(core) if core.isdigit() and len(core) <= 3 else None
        _add(urljoin(page_url, v), num)

    return out


def _url_page_number(url):
    """从 URL 里猜页码。很多站的页码链接文字是「末页」「第3页」而不是数字，
    但 URL 里一定带着页码：
        /book/27738/List8.html      -> 8
        /book/1/list_1_2.html       -> 2
        ?page=3                     -> 3
    """
    p = urlparse(url)
    from urllib.parse import parse_qs
    q = parse_qs(p.query)
    for k in ("page", "p", "pn", "pageno", "pageindex"):
        v = q.get(k)
        if v and v[0].isdigit() and len(v[0]) <= 3:
            return int(v[0])
    seg = (p.path.rstrip("/").split("/")[-1] or "")
    seg = seg.rsplit(".", 1)[0]
    nums = re.findall(r"\d+", seg)
    if nums:
        last = nums[-1]
        if len(last) <= 3:
            return int(last)
    return None


def looks_like_spa(html_text):
    """判断是不是「服务器只返回空壳、内容靠 JS 渲染」的单页应用。

    返回 (是不是, 人话说明)。用来把「没找到章节列表」这种含糊报错
    换成能看懂的原因。
    """
    try:
        root = lxml.html.fromstring(html_text)
    except Exception:       # noqa: BLE001
        return False, ""
    shell_ids = {"app", "root", "__nuxt", "__next", "main-app"}
    shell = None
    for el in root.xpath("//*[@id]"):
        if (el.get("id") or "").lower() in shell_ids and not (el.text_content() or "").strip():
            shell = el.get("id")
            break
    anchors = len(root.xpath("//a[@href]"))
    scripts = len(root.xpath("//script[@src]"))
    text_len = len((root.text_content() or "").strip())

    if shell and text_len < 500 and anchors < 10:
        return True, (f"页面里只有一个空的 <div id=\"{shell}\"> 容器，"
                      f"可见文字仅 {text_len} 字、链接 {anchors} 个，"
                      f"内容全靠 {scripts} 个外部脚本渲染")
    if text_len < 200 and anchors < 5 and scripts >= 2:
        return True, (f"整个页面只有 {text_len} 字、{anchors} 个链接、"
                      f"{scripts} 个外部脚本，是前端框架的空壳")
    return False, ""


def find_chapters(fetcher, cfg):
    """从目录页（可能有很多页）把全部章节挖出来。

    目录页本身分页时，会自动沿着「下一页」和页码链接一页页爬下去，
    并且按页码从小到大处理（不是按发现顺序），否则章节顺序会乱。
    """
    start = []
    if cfg.get("index_url"):
        start.append(cfg["index_url"])
    if cfg.get("index_page_pattern"):
        lo, hi = cfg["index_page_range"]
        start += [cfg["index_page_pattern"].format(n=n) for n in range(lo, hi + 1)]

    scope_url = cfg.get("index_url") or (start[0] if start else "")
    max_pages = int(cfg.get("max_toc_pages") or 100)
    seen_href, chapters, visited = set(), [], set()
    href_re = re.compile(cfg["chapter_href_regex"])
    shape_global = None
    chapter_prefix = None
    declared_total = 0
    pages = 0
    skipped_scope = 0

    # 待爬队列：url -> (页码 或 None, 发现顺序)
    # 页码优先从链接文字读，读不到就从 URL 里猜（List8.html -> 8）
    pending, seq = {}, 0
    for i, u in enumerate(dict.fromkeys(start)):
        num = 0 if i == 0 else _url_page_number(u)   # 入口页永远排第一
        pending[u] = (num, seq)
        seq += 1

    def pop_next():
        if not pending:
            return None
        best, best_key = None, None
        for u, (num, s) in pending.items():
            key = (0, num) if num is not None else (1, s)
            if best_key is None or key < best_key:
                best_key, best = key, u
        pending.pop(best)
        return best

    def set_prefix(items):
        nonlocal chapter_prefix
        if chapter_prefix or len(items) < 4:
            return
        us = sorted({u for _, u in items})
        pre = os.path.commonprefix(us)
        cut = pre.rfind("/")
        if cut > 0:
            cand = pre[:cut + 1]
            # 至少要落到 /xxx/yyy/ 这种目录层级，太短的不要
            if cand.count("/") >= 4:
                chapter_prefix = cand

    first_html = ""
    while pending and pages < max_pages:
        page_url = pop_next()
        if page_url in visited:
            continue
        visited.add(page_url)
        pages += 1
        print(f"[目录] 第 {pages} 个目录页：{page_url}")
        try:
            html_text = fetcher.get_html(page_url)
            if not first_html:
                first_html = html_text
            root = lxml.html.fromstring(html_text)
        except Exception as e:      # noqa: BLE001
            print(f"       这一页读不到，跳过（{e}）")
            continue

        buckets = _anchor_buckets(root)
        picked, mode, shape = [], "", None

        if cfg.get("chapter_xpath"):
            picked = [(clean_title(a.text_content(), cfg), urljoin(page_url, a.get("href")))
                      for a in root.xpath(cfg["chapter_xpath"])
                      if isinstance(a.tag, str) and a.tag.lower() == "a" and a.get("href")]
            mode = "XPath"

        if not picked:
            shape, _ = _dominant_shape(buckets)
            if shape is None and shape_global:
                shape = shape_global          # 末页可能只剩零星章节，沿用前面认出来的形态
            if shape:
                picked = pick_chapters_by_shape(buckets, shape, page_url, chapter_prefix)
                mode = "自动识别"
                shape_global = shape_global or shape

        if not picked:
            picked = [(clean_title(a.text_content(), cfg), urljoin(page_url, a.get("href")))
                      for a in root.xpath("//a[@href]") if href_re.search(a.get("href", ""))]
            mode = mode or "正则兜底"

        if chapter_prefix is None:
            set_prefix(picked)

        declared_total = max(declared_total, detect_total_pages(root, shape_global))

        # 先把「目录翻页链接」认出来，再从章节里剔掉。
        # 顺序不能反：像「继续阅读」这种分页按钮，URL 就落在章节目录下面，
        # 先当章节收进去的话，后面它就被当成「已知章节」从分页候选里排除了，
        # 结果爬到第 2 页就断。
        pag = []
        if shape_global or shape:
            pag = collect_toc_page_links(root, page_url, shape_global or shape, seen_href)
        pag_urls = {u for u, _ in pag}

        added = 0
        for title, absu in picked:
            if not title or absu in seen_href or absu in pag_urls:
                continue
            if chapter_prefix and not absu.startswith(chapter_prefix):
                continue      # 别的书的章节，扔掉
            seen_href.add(absu)
            chapters.append((title, absu))
            added += 1

        for u, num in pag:
            if u in visited or u in pending:
                continue
            if not _same_scope(u, scope_url):
                skipped_scope += 1
                if skipped_scope <= 3:
                    print(f"       跳过不是本书的链接：{u}")
                continue
            pending[u] = (num if num is not None else _url_page_number(u), seq)
            seq += 1

        print(f"       新收 {added} 章（方式：{mode}），还剩 {len(pending)} 个目录页待处理")

    if pending and pages >= max_pages:
        print(f"[提醒] 目录页超过 {max_pages} 个就停了，可能没收全。"
              f"要放开就改 设置 里的 max_toc_pages。")

    if declared_total and pages < declared_total:
        print(f"[提醒] 页面上写着目录共 {declared_total} 页，但只扫到 {pages} 页，"
              f"后面 {declared_total - pages} 页没进去 —— 多半是那几页的翻页链接格式特殊。")

    print(f"[目录] 共扫了 {pages} 个目录页，合计 {len(chapters)} 章")

    if not chapters and first_html:
        is_spa, why = looks_like_spa(first_html)
        if is_spa:
            raise RuntimeError(
                "这是单页应用（SPA），本工具抓不了。\n"
                f"      证据：{why}。\n"
                "      网址里带 '#'（比如 /#/book/12345/）就是这种站的标志 ——\n"
                "      内容由浏览器里的 JS 现画出来，本工具只读服务器返回的 HTML 源码，"
                "拿到的永远是那个空壳。")
    return chapters


# --------------------------------------------------------------------------
# 正文抽取
# --------------------------------------------------------------------------
def _node_to_lines(node):
    frag = lxml.html.tostring(node, encoding="unicode")
    frag = re.sub(r"(?is)<(script|style|ins|iframe|noscript|svg|form)[^>]*>.*?</\1>", "", frag)
    frag = re.sub(r"(?i)<br\s*/?>", "\n", frag)
    frag = re.sub(r"(?i)</(p|div|h[1-6]|li|tr|section|article|blockquote)>", "\n", frag)
    frag = re.sub(r"(?s)<[^>]+>", "", frag)
    text = html_lib.unescape(frag)
    out = []
    for ln in text.split("\n"):
        ln = ln.replace("\u3000", " ").replace("\xa0", " ").replace("\u200b", "")
        ln = _WS.sub(" ", ln).strip()
        if ln:
            out.append(ln)
    return out


def extract_lines(html_text, content_xpath):
    root = lxml.html.fromstring(html_text)
    nodes = []
    if content_xpath:
        nodes = [n for n in root.xpath(content_xpath) if isinstance(n.tag, str)]
    if not nodes:
        el = auto_detect_content(root)
        if el is not None:
            nodes = [el]
    if not nodes:
        body = root.find("body")
        nodes = [body if body is not None else root]

    lines = []
    for n in nodes:
        lines.extend(_node_to_lines(n))
    return lines


def find_next_page(root, cfg, current_url):
    xp = cfg.get("next_page_xpath")
    if xp:
        hit = root.xpath(xp)
        if hit and isinstance(hit[0].tag, str):
            href = hit[0].get("href")
            if href:
                return urljoin(current_url, href)

    kws = cfg["next_page_keywords"]
    for a in root.xpath("//a[@href]"):
        txt = _WS.sub("", a.text_content() or "")
        if not txt or len(txt) > 12:
            continue
        if any(k == txt or (k in txt and len(txt) <= len(k) + 3) for k in kws):
            href = (a.get("href") or "").strip()
            if not href or href.startswith(("#", "javascript:")):
                continue
            return urljoin(current_url, href)
    return None


def clean_lines(lines, cfg):
    pats = [re.compile(p) for p in cfg["noise_patterns"]]
    return [s for s in lines if not any(p.search(s) for p in pats)]


def merge_pages(pages):
    merged = []
    for i, page in enumerate(pages):
        if i == 0:
            merged.extend(page)
            continue
        for k in range(min(4, len(page)), 0, -1):
            if page[:k] and merged[-k:] == page[:k]:
                merged.extend(page[k:])
                break
        else:
            merged.extend(page)
    return merged


_CJK_RE = re.compile(r"[\u4e00-\u9fff]")


def _decode_js_escapes(s):
    s = (s.replace("\\r\\n", "\n").replace("\\n", "\n").replace("\\r", "\n")
          .replace("\\t", " ").replace('\\"', '"').replace("\\'", "'")
          .replace("\\/", "/"))
    s = re.sub(r"\\u([0-9a-fA-F]{4})", lambda m: chr(int(m.group(1), 16)), s)
    s = re.sub(r"\\x([0-9a-fA-F]{2})", lambda m: chr(int(m.group(1), 16)), s)
    return s


def fallback_from_scripts(html_text):
    """正文被塞在 <script> 里的站：从长字符串字面量里把正文捞出来。

    有些聚合站为了防采集，把正文写成
        var txt = "第一段\\n第二段\\n..."
    或者 Unicode 转义。正常抽取会拿到 0 行，这里兜底。
    """
    try:
        root = lxml.html.fromstring(html_text)
    except Exception:       # noqa: BLE001
        return []

    best, best_cjk = "", 0
    for sc in root.xpath("//script[not(@src)]"):
        raw = sc.text_content() or ""
        if not raw:
            continue
        for m in re.finditer(r"""(['"])(.{150,}?)\1""", raw, re.S):
            s = _decode_js_escapes(m.group(2))
            n = len(_CJK_RE.findall(s))
            if n >= 150 and n > best_cjk:
                best, best_cjk = s, n

    if not best:
        return []

    best = re.sub(r"(?i)<br\s*/?>", "\n", best)
    best = re.sub(r"(?s)<[^>]+>", "", best)
    lines = []
    for ln in best.split("\n"):
        ln = ln.replace("\u3000", " ").replace("\xa0", " ").replace("\u200b", "")
        ln = _WS.sub(" ", ln).strip()
        if ln:
            lines.append(ln)
    return lines


def extract_best_lines(html_text, content_xpath):
    """正常抽取 vs JS 字符串兜底，取中文字多的那一路。

    为什么要比字数而不是「有没有」：正常抽取的最后一档兜底是整页 body，
    在正文靠 JS 渲染的页面上，它只会拿到一个标题（"第2章"），
    看着"有内容"，其实没抽到正文。
    """
    lines = extract_lines(html_text, content_xpath)
    cjk_html = sum(len(_CJK_RE.findall(x)) for x in lines)
    if cjk_html < 100:
        js_lines = fallback_from_scripts(html_text)
        cjk_js = sum(len(_CJK_RE.findall(x)) for x in js_lines)
        if cjk_js > cjk_html:
            return js_lines, True
    return lines, False


def _dump_failed(cfg, title, url, html_text):
    """把抓空的原始页面存下来，方便回看是反爬页、审核页还是结构变了。"""
    d = cfg.get("failed_dir") or "failed"
    try:
        os.makedirs(d, exist_ok=True)
        safe = re.sub(r'[\\/:*?"<>|\s]+', "_", title)[:40] or "chapter"
        fn = os.path.join(d, f"{safe}_{hashlib.sha1(url.encode()).hexdigest()[:8]}.html")
        with open(fn, "w", encoding="utf-8") as f:
            f.write(f"<!-- URL: {url} -->\n")
            f.write(html_text)
        return fn
    except OSError:
        return None


def _alt_page1_urls(url):
    """第 1 页 404 时的候选替代地址。

    搬运站的常见毛病：目录里的链接本身是死的，但内容换个地址还活着。
      页名变体： xxx.html  <->  xxx_1.html
      域名变体： m.xxx.com  <->  xxx.com  <->  www.xxx.com
    """
    out = []
    p = urlparse(url)
    if p.path.endswith("_1.html"):
        out.append(urlunparse(p._replace(path=p.path[:-len("_1.html")] + ".html")))
    elif p.path.endswith(".html"):
        out.append(urlunparse(p._replace(path=p.path[:-len(".html")] + "_1.html")))

    host = p.netloc
    hostname = host.split(":")[0]
    is_ip = bool(re.fullmatch(r"[\d.]+", hostname)) or hostname == "localhost"
    if not is_ip:
        if host.startswith("m."):
            bare = host[2:]
            out.append(urlunparse(p._replace(netloc=bare)))
            out.append(urlunparse(p._replace(netloc="www." + bare)))
        else:
            bare = host[4:] if host.startswith("www.") else host
            out.append(urlunparse(p._replace(netloc="m." + bare)))
            if bare != host:
                out.append(urlunparse(p._replace(netloc=bare)))

    seen, uniq = set(), []
    for u in out:
        if u and u != url and u not in seen:
            seen.add(u)
            uniq.append(u)
    return uniq


def _write_fail_log(cfg, rows):
    d = cfg.get("failed_dir") or "failed"
    try:
        os.makedirs(d, exist_ok=True)
        p = os.path.join(d, "抓取失败清单.txt")
        with open(p, "w", encoding="utf-8") as f:
            f.write(f"生成时间：{time.strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"失败章节数：{len(rows)}\n\n")
            for t, u, reason, _dump in rows:
                f.write(f"{t}\t{reason}\t{u}\n")
        return p
    except OSError:
        return None


def _one_pass(fetcher, cfg, url, chapter_url_set, quiet=False):
    """抓一章（可能多页），返回 (pages, last_html, last_url, from_js_any)。

    关键：某一页读不到时，不要整章作废。
    先保住已经抓到的前几页——很多站的第 2 页 `_2.html` 是 404/空转，
    而第 1 页正文是完整的，扔掉太亏。
    """
    pages, visited, cur = [], set(), url
    last_html, last_url, any_js = "", url, False
    alts, first_err = [], None
    for _ in range(cfg["max_pages_per_chapter"] + 4):
        if cur in visited:
            break
        visited.add(cur)
        try:
            html_text = fetcher.get_html(cur)
        except Exception as e:      # noqa: BLE001
            if first_err is None:
                first_err = e
            got = sum(len(x) for x in pages)
            if pages and got:
                print(f"       第 {len(pages) + 1} 页读不到（{e}），保留前 {len(pages)} 页")
                break
            if not pages:
                if not alts:
                    alts = [u for u in _alt_page1_urls(url) if u not in visited]
                if alts:
                    cand = alts.pop(0)
                    print(f"       第 1 页读不到（{e}），改试：{cand}")
                    cur = cand
                    continue
            raise first_err          # 第一页彻底废，报原始的那个错
        last_html, last_url = html_text, cur
        root = lxml.html.fromstring(html_text)
        lines, from_js = extract_best_lines(html_text, cfg.get("content_xpath"))
        any_js = any_js or from_js
        pages.append(lines)

        nxt = find_next_page(root, cfg, cur)
        if not nxt or nxt == cur or nxt in chapter_url_set:
            break
        cur = nxt
    return pages, last_html, last_url, any_js


def scrape_chapter(fetcher, cfg, title, url, chapter_url_set):
    """抓一章正文。

    抓空不一定是真没内容 —— 高并发时站点常返回「200 但空壳」的限流页。
    这种不算网络错误，原来的重试管不到，所以这里单独加一层：
    空页 → 删缓存 → 等一会儿 → 重抓，连续几次都空才算真没内容。
    """
    tries = int(cfg.get("empty_retries", 2))
    last = ([], [], "", url, False)
    for attempt in range(0, tries + 1):
        try:
            pages, last_html, last_url, any_js = _one_pass(
                fetcher, cfg, url, chapter_url_set)
            body = clean_lines(merge_pages(pages), cfg)
            last = (body, pages, last_html, last_url, any_js)
        except Exception as e:      # noqa: BLE001
            if attempt >= tries:
                raise
            wait = cfg["delay"] * (2 ** attempt) + 1.5
            print(f"       第 1 页就读不到（{e}），{wait:.1f} 秒后重抓"
                  f"（{attempt + 1}/{tries}）…")
            time.sleep(wait)
            continue

        if body:
            if attempt > 0:
                print(f"       第 {attempt + 1} 次才抓到（前面拿到的是空页）")
            if any_js:
                print("       （本章正文在 <script> 里，已从 JS 字符串中提取）")
            return {"title": title, "url": url, "pages": len(pages),
                    "paragraphs": body}

        if attempt < tries:
            wait = cfg["delay"] * (2 ** attempt) + 1.5
            print(f"       抓到空页，{wait:.1f} 秒后重抓（{attempt + 1}/{tries}）…")
            fetcher.invalidate(last_url)
            time.sleep(wait)

    body, pages, last_html, last_url, _ = last
    fetcher.invalidate(last_url)
    dump = _dump_failed(cfg, title, last_url, last_html)
    return {"title": title, "url": last_url, "pages": len(pages),
            "paragraphs": body, "dump": dump}


# --------------------------------------------------------------------------
# Word 输出
# --------------------------------------------------------------------------
def _set_style_font(style, font_name, size=None, bold=None, color=None):
    style.font.name = font_name
    if size is not None:
        style.font.size = Pt(size)
    if bold is not None:
        style.font.bold = bold
    if color is not None:
        style.font.color.rgb = color
    rpr = style.element.get_or_add_rPr()
    rf = rpr.get_or_add_rFonts()
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rf.set(qn(attr), font_name)
    rf.set(qn("w:hint"), "eastAsia")


def add_bookmark(paragraph, name, bid):
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), str(bid))
    start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), str(bid))
    paragraph._p.insert(0, start)
    paragraph._p.append(end)


def add_internal_link(paragraph, text, anchor):
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("w:anchor"), anchor)
    hl.set(qn("w:history"), "1")

    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    c = OxmlElement("w:color")
    c.set(qn("w:val"), "1155CC")
    rpr.append(c)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rpr.append(u)
    r.append(rpr)

    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    r.append(t)
    hl.append(r)
    paragraph._p.append(hl)


def add_page_number_footer(section, font_name):
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = p.add_run("第 ")
    r2 = p.add_run()
    b = OxmlElement("w:fldChar")
    b.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    e = OxmlElement("w:fldChar")
    e.set(qn("w:fldCharType"), "end")
    r2._r.append(b)
    r2._r.append(instr)
    r2._r.append(e)
    r3 = p.add_run(" 页")
    for r in (r1, r2, r3):
        r.font.size = Pt(9)
        r.font.name = font_name
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font_name)


def build_docx(chapters, out_path, cfg, meta=None):
    doc = Document()
    meta = meta or {}

    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.6)
    sec.top_margin = sec.bottom_margin = Cm(2.4)

    normal = doc.styles["Normal"]
    _set_style_font(normal, cfg["body_font"], cfg["body_size"], color=RGBColor(0, 0, 0))
    pf = normal.paragraph_format
    pf.line_spacing = cfg["line_spacing"]
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    ppr = normal.element.get_or_add_pPr()
    ind = ppr.get_or_add_ind()
    ind.set(qn("w:firstLineChars"), str(cfg["first_line_chars"]))
    ind.set(qn("w:firstLine"),
            str(int(cfg["body_size"] * 20 * cfg["first_line_chars"] / 100)))

    h1 = doc.styles["Heading 1"]
    _set_style_font(h1, cfg["title_font"], cfg["title_size"], bold=True,
                    color=RGBColor(0, 0, 0))
    h1.paragraph_format.page_break_before = bool(cfg.get("page_break_each_chapter", True))
    h1.paragraph_format.space_before = Pt(0)
    h1.paragraph_format.space_after = Pt(14)
    h1.paragraph_format.line_spacing = 1.3
    h1.paragraph_format.keep_with_next = True
    h1.paragraph_format.first_line_indent = Pt(0)

    for _ in range(6):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(cfg["book_name"])
    r.font.size = Pt(30)
    r.font.bold = True
    r.font.name = cfg["title_font"]
    r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), cfg["title_font"])

    if cfg.get("author"):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(cfg["author"])
        r.font.size = Pt(14)
        r.font.name = cfg["body_font"]
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), cfg["body_font"])

    for line in meta.get("extra", []):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(line)
        r.font.size = Pt(10)
        r.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    head = doc.add_heading("目 录", level=1)
    head.paragraph_format.page_break_before = True

    for i, ch in enumerate(chapters, 1):
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.left_indent = Pt(0)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.2
        add_internal_link(p, f"{i:03d}　{ch['title']}", f"ch_{i}")

    for i, ch in enumerate(chapters, 1):
        h = doc.add_heading(ch["title"], level=1)
        add_bookmark(h, f"ch_{i}", 1000 + i)
        for line in ch["paragraphs"]:
            doc.add_paragraph(line)

    add_page_number_footer(sec, cfg["body_font"])

    cp = doc.core_properties
    cp.title = cfg["book_name"]
    cp.author = cfg.get("author") or ""
    cp.comments = "由 novel2docx 生成"
    return _save_with_fallback(doc, out_path)


def _save_with_fallback(doc, out_path):
    """保存 docx。文件被 Word 锁住时自动换个名字，别让整轮白跑。"""
    base, ext = os.path.splitext(out_path)
    for i in range(0, 20):
        cand = out_path if i == 0 else f"{base}({i}){ext}"
        try:
            doc.save(cand)
            if i > 0:
                print(f"[提醒] 原文件被占用（多半是正开在 Word 里），已改存为：{cand}")
            return cand
        except PermissionError:
            if i == 0:
                print("[提醒] 目标文件被占用（可能正开在 Word 里），换个名字保存…")
            continue
    raise RuntimeError(
        f"保存失败：{out_path} 一直被占用。关掉 Word / WPS 里打开的那个文件再跑。")


# --------------------------------------------------------------------------
# 主流程
# --------------------------------------------------------------------------
def load_config(path):
    cfg = dict(DEFAULT_CONFIG)
    with open(path, "r", encoding="utf-8") as f:
        cfg.update(json.load(f))
    return cfg


def run(cfg, out_path, max_chapters=None, start=1, quiet=False):
    fetcher = Fetcher(cfg)
    chapters = find_chapters(fetcher, cfg)
    if not chapters:
        raise RuntimeError("没发现章节。可能是目录页地址不对，或者这个站的章节列表是 JS 动态加载的。")

    if start > 1:
        chapters = chapters[start - 1:]
    if max_chapters:
        chapters = chapters[:max_chapters]

    chapter_url_set = {u for _, u in chapters}
    results = [None] * len(chapters)

    def work(idx):
        title, url = chapters[idx]
        try:
            data = scrape_chapter(fetcher, cfg, title, url, chapter_url_set)
            print(f"  [{idx + 1}/{len(chapters)}] {title[:28]}  "
                  f"({data['pages']} 页 / {len(data['paragraphs'])} 段)")
            return idx, data
        except Exception as e:      # noqa: BLE001
            print(f"  [{idx + 1}/{len(chapters)}] 失败 {title[:28]}: {e}")
            return idx, {"title": title, "url": url, "pages": 0,
                         "paragraphs": [], "error": f"{type(e).__name__}: {e}"}

    if cfg["workers"] > 1:
        with futures.ThreadPoolExecutor(max_workers=cfg["workers"]) as ex:
            for idx, data in ex.map(work, range(len(chapters))):
                results[idx] = data
    else:
        for idx in range(len(chapters)):
            i, data = work(idx)
            results[idx] = data

    empty_rows = []
    for r in results:
        if not r or r["paragraphs"]:
            continue
        reason = r.get("error") or ("页面是空的" if r.get("pages") else "没抓到任何页面")
        empty_rows.append((r["title"], r.get("url", ""), reason, r.get("dump")))

    if empty_rows:
        print(f"[提醒] 有 {len(empty_rows)} 章没抓到正文，原因：")
        for t, u, reason, _ in empty_rows:
            print(f"         {t}  ←  {reason}")
        print(f"         对应网址：")
        for t, u, _, _ in empty_rows[:15]:
            print(f"           {u}")
        dumped = [x for x in empty_rows if x[3]]
        if dumped:
            print(f"         其中 {len(dumped)} 章的原始页面已存到 failed/ 文件夹。")
        else:
            print(f"         这次没有任何页面被存下来 —— 说明是**请求本身就失败了**"
                  f"（多半 404 或被拒），不是「抓到了但没内容」。")
        log = _write_fail_log(cfg, empty_rows)
        if log:
            print(f"         失败清单已写入：{log}")

    meta = {"extra": [f"共 {len(results)} 章　生成于 {time.strftime('%Y-%m-%d %H:%M')}",
                      f"来源：{cfg.get('index_url', '')}"]}
    if empty_rows:
        meta["extra"].append(f"其中 {len(empty_rows)} 章未抓到正文")

    saved = build_docx(results, out_path, cfg, meta)
    print(f"[完成] {saved}  ({os.path.getsize(saved) / 1024:.1f} KB)")
    return saved, len(results), len(empty_rows)


def demo():
    cfg = dict(DEFAULT_CONFIG)
    cfg["book_name"] = "示例文档（验证导航窗格）"
    cfg["author"] = "自检"
    sample = [
        "这是一段示例正文，用来确认首行缩进两字符、1.5 倍行距、宋体小四是否生效。",
        "打开 Word 后点击「视图 → 导航窗格」，左侧应当出现每章标题组成的树状目录。",
        "开头的目录页里每个标题都是内部超链接，按住 Ctrl 点击即可跳到对应章节。",
    ]
    chapters = [{"title": f"第{i}章　示例章节标题", "url": "", "pages": 1,
                 "paragraphs": sample + [f"这里是第 {i} 章独有的内容段落。"]}
                for i in range(1, 6)]
    out = "demo_output.docx"
    build_docx(chapters, out, cfg, {"extra": ["这是自检文件，不含任何抓取内容"]})
    print(f"[完成] {out}  ({os.path.getsize(out) / 1024:.1f} KB)")
    return out


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("--demo", action="store_true")
    ap.add_argument("--config")
    ap.add_argument("--out", default="output.docx")
    ap.add_argument("--max-chapters", type=int)
    a = ap.parse_args()
    if a.demo or not a.config:
        demo()
    else:
        run(load_config(a.config), a.out, a.max_chapters)
