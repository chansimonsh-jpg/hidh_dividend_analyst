"""
build_seo_pages.py — 部署前生成 SEO 頁面（喺 Pages staging folder 入面）

articles.html 係「原稿」：13 篇文章 × 3 種語言全部寫喺一個檔，改文章照舊改佢。
部署時呢個 script 會：
  1. 將每篇文章拆成獨立頁面  /articles/{zh-hk,zh-cn,en}/<slug>.html
     （各自有 <title>、description、canonical、hreflang、JSON-LD、AdSense）
  2. 將 articles.html 變成純目錄頁（卡片連去獨立頁面，唔再重複全文）
  3. 重新生成 sitemap.xml（主頁/市場頁用今日日期，其他頁用 git 最後修改日期）

用法:
  python build_seo_pages.py --src articles.html --out _pages_site
"""

import argparse
import html
import os
import re
import subprocess
from datetime import datetime, timezone

BASE_URL = "https://prosynchk.com"
SITE_NAME = "HiDH Dividend Analyst"

# 文章次序要同 articles.html 一致（文章一 … 文章十三）
SLUGS = [
    "dividend-yield-trap",
    "hk-high-dividend-stocks-guide",
    "us-reits-guide",
    "payout-ratio-over-100",
    "build-dividend-portfolio",
    "dividend-vs-growth-stocks",
    "low-volatility-investing",
    "dividend-reinvestment-compounding",
    "dividend-tax-guide",
    "when-to-sell-dividend-stocks",
    "20-year-dividend-compounding-us-stocks",
    "20-year-dividend-compounding-hk-stocks",
    "start-investing-early-compounding",
]

LANGS = ["zh-hk", "zh-cn", "en"]
HREFLANG = {"zh-hk": "zh-HK", "zh-cn": "zh-CN", "en": "en"}
SECTION_ID = {"zh-hk": "sec-zh-hk", "zh-cn": "sec-zh-cn", "en": "sec-en"}
LANG_LABEL = {"zh-hk": "繁體", "zh-cn": "简体", "en": "English"}
NAV = {
    "zh-hk": ["主頁", "關於我們", "投資學堂"],
    "zh-cn": ["主页", "关于我们", "投资学堂"],
    "en": ["Home", "About", "Learn"],
}
TEXT = {
    "zh-hk": {"back": "← 返回投資學堂", "more": "更多股息投資文章", "hub": "股息投資學堂"},
    "zh-cn": {"back": "← 返回投资学堂", "more": "更多股息投资文章", "hub": "股息投资学堂"},
    "en": {"back": "← Back to Dividend Investing Guide", "more": "More dividend investing articles",
           "hub": "Dividend Investing Guide"},
}

HEAD_TAGS = """<script async src="https://pagead2.googlesyndication.com/pagead/js/adsbygoogle.js?client=ca-pub-9533474113956980" crossorigin="anonymous"></script>
<script async src="https://www.googletagmanager.com/gtag/js?id=G-P1VNXYE3FB"></script>
<script>window.dataLayer=window.dataLayer||[];function gtag(){dataLayer.push(arguments);}gtag('js',new Date());gtag('config','G-P1VNXYE3FB');</script>"""


def article_id(lang, n):
    return {"zh-hk": f"hk-art{n}-zh-hk", "zh-cn": f"cn-art{n}", "en": f"en-art{n}"}[lang]


def article_path(lang, n):
    return f"/articles/{lang}/{SLUGS[n - 1]}.html"


def plain(fragment):
    """HTML 片段 → 純文字（已 unescape）。"""
    text = re.sub(r"<[^>]+>", "", fragment)
    return re.sub(r"\s+", " ", html.unescape(text)).strip()


def truncate(text, lang):
    limit = 155 if lang == "en" else 80
    if len(text) <= limit:
        return text
    cut = text[:limit]
    if lang == "en" and " " in cut:
        cut = cut[: cut.rfind(" ")]
    return cut.rstrip("，,。. ") + "…"


def git_date(path, fallback):
    try:
        out = subprocess.run(["git", "log", "-1", "--format=%cs", "--", path],
                             capture_output=True, text=True, check=True).stdout.strip()
        return out or fallback
    except Exception:
        return fallback


# ── 解析原稿 ────────────────────────────────────────────────────────────────

def parse_source(src):
    style = re.search(r"<style>(.*?)</style>", src, re.S).group(1)
    footer = re.search(r'<div class="footer">.*?\n</div>\n', src, re.S).group(0)

    sections = {}
    for lang in LANGS:
        m = re.search(rf'<div class="lang-section[^"]*" id="{SECTION_ID[lang]}">(.*?)'
                      r'(?=<!-- ═+\s*\n\s*\S+\s*\n═+ -->|</div><!-- \.content -->)', src, re.S)
        if not m:
            raise SystemExit(f"搵唔到語言 section: {SECTION_ID[lang]}")
        sections[lang] = m.group(1)

    articles = {}
    brokers = {}
    for lang in LANGS:
        sec = sections[lang]
        b = re.search(r'<div class="broker-section">.*?<p class="broker-disc">.*?</p>\s*</div>', sec, re.S)
        brokers[lang] = b.group(0) if b else ""
        for n in range(1, len(SLUGS) + 1):
            aid = article_id(lang, n)
            m = re.search(rf'<div class="article" id="{aid}">(.*?)<a href="#" class="back-top">[^<]*</a>\s*</div>',
                          sec, re.S)
            if not m:
                raise SystemExit(f"搵唔到文章: {aid}")
            body = m.group(1)
            title_html = re.search(r"<h2>(.*?)</h2>", body, re.S).group(1)
            first_p = re.search(r'<p>(.*?)</p>', body, re.S)
            body = re.sub(r'\s*<div class="ac-num">.*?</div>', "", body, count=1, flags=re.S)
            body = body.replace("<h2>", '<h1 class="art-title">', 1).replace("</h2>", "</h1>", 1)
            articles[(lang, n)] = {
                "title": plain(title_html),
                "desc": truncate(plain(first_p.group(1)) if first_p else plain(title_html), lang),
                "body": body.strip(),
            }
    return style, footer, sections, articles, brokers


# ── 生成頁面 ────────────────────────────────────────────────────────────────

PAGE_CSS = """
.art-title{font-size:24px;font-weight:700;color:#222;margin-bottom:.5rem;line-height:1.4}
.crumb{font-size:13px;margin-bottom:1rem;display:inline-block}
.more{background:#fff;border:1px solid #e5e5e5;border-radius:12px;padding:1.5rem 2rem;margin-bottom:2rem}
.more h2{font-size:16px;font-weight:700;color:#222;margin-bottom:.75rem}
.more ul{list-style:none;font-size:14px}.more li{padding:.35rem 0;border-bottom:1px dashed #eee}
.langbar{display:flex;justify-content:flex-end;gap:6px;padding:.4rem 1.5rem;background:#fff;border-bottom:0.5px solid #e5e5e5}
.langbar a{font-size:12px;padding:4px 12px;border-radius:20px;border:0.5px solid #e5e5e5;color:#666;text-decoration:none}
.langbar a.on{background:#1D9E75;border-color:#1D9E75;color:#fff}
@media(max-width:600px){.nav{gap:.9rem;font-size:13px}.logo{font-size:16px}.article{padding:1.25rem}}
"""


def build_article_page(lang, n, style, footer, articles, brokers, modified):
    art = articles[(lang, n)]
    url = BASE_URL + article_path(lang, n)
    title = f"{art['title']} | {SITE_NAME}"
    esc = html.escape

    alternates = "\n".join(
        f'<link rel="alternate" hreflang="{HREFLANG[l]}" href="{BASE_URL}{article_path(l, n)}">' for l in LANGS)
    alternates += f'\n<link rel="alternate" hreflang="x-default" href="{BASE_URL}{article_path("zh-hk", n)}">'

    jsonld = (
        '{"@context":"https://schema.org","@type":"Article",'
        f'"headline":{_json(art["title"])},"description":{_json(art["desc"])},'
        f'"inLanguage":"{HREFLANG[lang]}","dateModified":"{modified}",'
        f'"mainEntityOfPage":"{url}",'
        f'"author":{{"@type":"Organization","name":"{SITE_NAME}","url":"{BASE_URL}/"}},'
        f'"publisher":{{"@type":"Organization","name":"{SITE_NAME}","logo":{{"@type":"ImageObject","url":"{BASE_URL}/icon.png"}}}}}}'
    )

    nav = NAV[lang]
    langbar = "".join(
        f'<a href="{article_path(l, n)}" hreflang="{HREFLANG[l]}" class="{"on" if l == lang else ""}" '
        f'onclick="try{{localStorage.setItem(\'hidh_lang\',\'{l}\')}}catch(e){{}}">{LANG_LABEL[l]}</a>'
        for l in LANGS)
    more = "\n".join(
        f'      <li><a href="{article_path(lang, m)}">{esc(articles[(lang, m)]["title"])}</a></li>'
        for m in range(1, len(SLUGS) + 1) if m != n)

    return f"""<!DOCTYPE html>
<html lang="{HREFLANG[lang]}">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{esc(title)}</title>
<meta name="description" content="{esc(art['desc'])}">
<link rel="canonical" href="{url}">
{alternates}
<meta property="og:type" content="article">
<meta property="og:title" content="{esc(art['title'])}">
<meta property="og:description" content="{esc(art['desc'])}">
<meta property="og:url" content="{url}">
<meta property="og:site_name" content="{SITE_NAME}">
<link rel="icon" type="image/png" href="/icon.png">
<script type="application/ld+json">{jsonld}</script>
{HEAD_TAGS}
<style>{style}{PAGE_CSS}</style>
</head>
<body>

<div class="header">
  <div class="header-inner">
    <a href="/" class="logo">HiDH <span>Dividend Analyst</span></a>
    <nav class="nav">
      <a href="/">{nav[0]}</a>
      <a href="/about.html">{nav[1]}</a>
      <a href="/articles.html">{nav[2]}</a>
    </nav>
  </div>
</div>
<div class="langbar">{langbar}</div>

<div class="content">
  <a href="/articles.html" class="crumb">{TEXT[lang]['back']}</a>
  <article class="article">
    {art['body']}
  </article>

  <nav class="more">
    <h2>{TEXT[lang]['more']}</h2>
    <ul>
{more}
    </ul>
  </nav>

  {brokers[lang]}
</div>

{footer}
<script>try{{localStorage.setItem('hidh_lang','{lang}')}}catch(e){{}}</script>
</body>
</html>
"""


def _json(s):
    import json
    return json.dumps(s, ensure_ascii=False)


def build_index(src):
    """articles.html → 目錄頁：卡片連去獨立頁面，刪走重複全文。"""
    out = src
    for lang in LANGS:
        for n in range(1, len(SLUGS) + 1):
            out = out.replace(f'href="#{article_id(lang, n)}"', f'href="{article_path(lang, n)}"')
    # 刪走每個語言 section 入面由 divider 到 broker-section 之間嘅全文
    out = re.sub(r'\s*<hr class="divider">.*?(?=\s*<div class="broker-section">)', "", out, flags=re.S)
    canonical = f'<link rel="canonical" href="{BASE_URL}/articles.html">\n{HEAD_TAGS}\n'
    out = out.replace('<link rel="icon"', canonical + '<link rel="icon"', 1)
    return out


def build_sitemap(out_dir, today, src_path):
    entries = []

    def add(path, lastmod, freq, prio):
        entries.append((path, lastmod, freq, prio))

    add("/", today, "daily", "1.0")
    for mkt in ["us", "hk", "uk", "cn"]:
        if os.path.exists(os.path.join(out_dir, f"{mkt}_market_info.html")):
            add(f"/{mkt}_market_info.html", today, "daily", "0.9")
    art_date = git_date(src_path, today)
    add("/articles.html", art_date, "weekly", "0.8")
    for lang in LANGS:
        for n in range(1, len(SLUGS) + 1):
            add(article_path(lang, n), art_date, "monthly", "0.7")
    for page in ["about.html", "privacy.html"]:
        if os.path.exists(os.path.join(out_dir, page)):
            add(f"/{page}", git_date(page, today), "monthly", "0.4")

    lines = ['<?xml version="1.0" encoding="UTF-8"?>',
             '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">']
    for path, lastmod, freq, prio in entries:
        lines += ["  <url>", f"    <loc>{BASE_URL}{path}</loc>", f"    <lastmod>{lastmod}</lastmod>",
                  f"    <changefreq>{freq}</changefreq>", f"    <priority>{prio}</priority>", "  </url>"]
    lines.append("</urlset>")
    with open(os.path.join(out_dir, "sitemap.xml"), "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    return len(entries)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", default="articles.html")
    ap.add_argument("--out", default="_pages_site")
    args = ap.parse_args()

    with open(args.src, encoding="utf-8") as f:
        src = f.read()
    style, footer, _sections, articles, brokers = parse_source(src)
    today = datetime.now(timezone.utc).strftime("%Y-%m-%d")
    modified = git_date(args.src, today)

    count = 0
    for lang in LANGS:
        d = os.path.join(args.out, "articles", lang)
        os.makedirs(d, exist_ok=True)
        for n in range(1, len(SLUGS) + 1):
            page = build_article_page(lang, n, style, footer, articles, brokers, modified)
            with open(os.path.join(d, f"{SLUGS[n - 1]}.html"), "w", encoding="utf-8") as f:
                f.write(page)
            count += 1

    with open(os.path.join(args.out, "articles.html"), "w", encoding="utf-8") as f:
        f.write(build_index(src))

    urls = build_sitemap(args.out, today, args.src)
    print(f"生成 {count} 篇文章頁、articles.html 目錄頁、sitemap.xml（{urls} 個網址）")


if __name__ == "__main__":
    main()
