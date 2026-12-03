#!/usr/bin/env python3
"""보고서 Markdown(1개 이상) → 차트를 내장한 단일 HTML 파일.

외부 라이브러리·CDN 없이 동작한다(오프라인·사내 배포용). 지원 문법:
제목(#~####), 문단, 글머리 목록(들여쓰기 중첩)·번호 목록, 표, 인용(>), 이미지 ![](파일),
**굵게**, `코드`, [링크](url), 수평선(---).

사용 예:
  python build_html_report.py --md outputs/2026Q4/report_2026Q4.md outputs/2026Q4/insight_gdp_default_20261231.md \
      --out outputs/2026Q4/report_2026Q4.html --title "한국 GDP 전망·부도율 보고서 2026Q4"
이미지 경로는 각 md 파일 위치 기준으로 찾고 base64로 넣는다. 못 찾으면 경고 후 대체 문구를 넣는다.
"""
import argparse
import base64
import html
import re
import sys
from datetime import datetime
from pathlib import Path

CSS = """
:root{--bg:#fff;--fg:#1d2330;--muted:#5b6475;--line:#dde2ea;--accent:#2b5797;--soft:#f3f6fb;--warn:#fff7e6;--warnline:#f0c36d}
@media (prefers-color-scheme:dark){:root{--bg:#14171c;--fg:#e6e9ef;--muted:#9aa3b2;--line:#2c323c;--accent:#7fa7e0;--soft:#1c2129;--warn:#2a2416;--warnline:#8a6d2a}
 img{background:#fff;border-radius:6px}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font:15px/1.65 "Malgun Gothic","Apple SD Gothic Neo","Noto Sans KR",sans-serif}
.wrap{display:flex;max-width:1280px;margin:0 auto}
nav{position:sticky;top:0;align-self:flex-start;width:250px;max-height:100vh;overflow:auto;padding:24px 16px;border-right:1px solid var(--line);font-size:13px}
nav a{display:block;color:var(--muted);text-decoration:none;padding:3px 0}nav a:hover{color:var(--accent)}nav .h1{font-weight:700;color:var(--fg);margin-top:10px}nav .h3{padding-left:12px}
main{flex:1;min-width:0;padding:24px 32px 64px}
header.meta{color:var(--muted);font-size:12px;border-bottom:1px solid var(--line);margin-bottom:16px;padding-bottom:8px}
h1{font-size:24px;margin:28px 0 8px;border-bottom:2px solid var(--accent);padding-bottom:6px}h2{font-size:19px;margin:28px 0 8px;color:var(--accent)}
h3{font-size:16px;margin:20px 0 6px}h4{font-size:15px;margin:16px 0 4px}
table{border-collapse:collapse;width:100%;margin:10px 0 16px;font-size:13.5px;display:block;overflow-x:auto}
th,td{border:1px solid var(--line);padding:6px 9px;text-align:left;vertical-align:top}th{background:var(--soft);white-space:nowrap}
td.num{text-align:right;font-variant-numeric:tabular-nums}
blockquote{margin:12px 0;padding:10px 14px;background:var(--warn);border-left:4px solid var(--warnline);border-radius:4px}
blockquote p,blockquote ul{margin:4px 0}
code{background:var(--soft);padding:1px 5px;border-radius:4px;font-size:12.5px}
img{max-width:100%;height:auto;border:1px solid var(--line);margin:8px 0}
hr{border:0;border-top:1px solid var(--line);margin:24px 0}
section.doc{margin-bottom:48px}
@media (max-width:860px){nav{display:none}main{padding:16px}}
@media print{nav{display:none}main{padding:0}a{color:inherit}}
"""

NUM_RE = re.compile(r"^[\s+\-−]?[\d.,]+%?(p)?$|^[+\-−]\d")


def inline(s, base):
    out, i = [], 0
    # 코드 조각은 먼저 떼어 둔다
    parts = re.split(r"(`[^`]+`)", s)
    for p in parts:
        if p.startswith("`") and p.endswith("`") and len(p) > 1:
            out.append("<code>%s</code>" % html.escape(p[1:-1]))
            continue
        t = html.escape(p, quote=False)
        t = re.sub(r"!\[([^\]]*)\]\(([^)]+)\)", lambda m: img_tag(m.group(1), m.group(2), base), t)
        t = re.sub(r"\[([^\]]+)\]\(([^)\s]+)\)", lambda m: '<a href="%s">%s</a>' % (html.escape(m.group(2)), m.group(1)), t)
        t = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", t)
        out.append(t)
    return "".join(out)


def img_tag(alt, src, base):
    src = html.unescape(src)
    if re.match(r"^(https?:|data:)", src):
        return '<img alt="%s" src="%s">' % (html.escape(alt), html.escape(src))
    p = (base / src)
    if not p.exists():
        print("[경고] 이미지 없음: %s" % p, file=sys.stderr)
        return "<em>(이미지 없음: %s)</em>" % html.escape(src)
    mime = {"png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg", "svg": "image/svg+xml"}.get(p.suffix[1:].lower(), "image/png")
    return '<img alt="%s" src="data:%s;base64,%s">' % (html.escape(alt), mime, base64.b64encode(p.read_bytes()).decode())


def slug(text, used):
    s = re.sub(r"[^\w가-힣]+", "-", text).strip("-").lower() or "sec"
    k, n = s, 2
    while k in used:
        k, n = "%s-%d" % (s, n), n + 1
    used.add(k)
    return k


def convert(md, base, toc, used):
    lines = md.splitlines()
    out, i = [], 0
    para = []

    def flush():
        if para:
            out.append("<p>%s</p>" % inline(" ".join(x.strip() for x in para), base))
            para.clear()

    while i < len(lines):
        ln = lines[i]
        s = ln.strip()
        if not s:
            flush(); i += 1; continue
        m = re.match(r"^(#{1,4})\s+(.*)$", s)
        if m:
            flush()
            lv, txt = len(m.group(1)), m.group(2)
            hid = slug(re.sub(r"[*`]", "", txt), used)
            toc.append((lv, hid, re.sub(r"[*`]", "", txt)))
            out.append('<h%d id="%s">%s</h%d>' % (lv, hid, inline(txt, base), lv))
            i += 1; continue
        if re.match(r"^-{3,}$", s):
            flush(); out.append("<hr>"); i += 1; continue
        if s.startswith("|") and i + 1 < len(lines) and re.match(r"^\|?\s*:?-{2,}", lines[i + 1].strip()):
            flush()
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            head, body = rows[0], rows[2:]
            t = ["<table><thead><tr>%s</tr></thead><tbody>" % "".join("<th>%s</th>" % inline(c, base) for c in head)]
            for r in body:
                t.append("<tr>%s</tr>" % "".join(
                    '<td%s>%s</td>' % (' class="num"' if NUM_RE.match(re.sub(r"[*()]", "", c)) else "", inline(c, base)) for c in r))
            t.append("</tbody></table>")
            out.append("".join(t)); continue
        if s.startswith(">"):
            flush()
            block = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                block.append(re.sub(r"^\s*>\s?", "", lines[i])); i += 1
            out.append("<blockquote>%s</blockquote>" % convert("\n".join(block), base, [], used))
            continue
        if re.match(r"^\s*([-*]|\d+\.)\s+", ln):
            flush()
            items = []
            while i < len(lines) and (re.match(r"^\s*([-*]|\d+\.)\s+", lines[i]) or (lines[i].startswith("   ") and lines[i].strip() and items)):
                if re.match(r"^\s*([-*]|\d+\.)\s+", lines[i]):
                    ind = len(lines[i]) - len(lines[i].lstrip())
                    ordered = bool(re.match(r"^\s*\d+\.", lines[i]))
                    items.append([ind, ordered, re.sub(r"^\s*([-*]|\d+\.)\s+", "", lines[i])])
                else:  # 목록 항목의 이어지는 줄 (코드 블록 등은 문자 그대로)
                    items[-1][2] += " " + lines[i].strip()
                i += 1
            out.append(render_list(items, base)); continue
        if s.startswith("```"):
            flush(); i += 1; code = []
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code.append(lines[i]); i += 1
            i += 1
            out.append("<pre><code>%s</code></pre>" % html.escape("\n".join(code))); continue
        para.append(ln); i += 1
    flush()
    return "\n".join(out)


def render_list(items, base):
    html_out, stack = [], []
    for ind, ordered, text in items:
        while stack and ind < stack[-1][0]:
            html_out.append("</li></%s>" % stack.pop()[1])
        if not stack or ind > stack[-1][0]:
            tag = "ol" if ordered else "ul"
            stack.append((ind, tag)); html_out.append("<%s><li>" % tag)
        else:
            html_out.append("</li><li>")
        html_out.append(inline(text, base))
    while stack:
        html_out.append("</li></%s>" % stack.pop()[1])
    return "".join(html_out)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--md", nargs="+", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--title", required=True)
    a = ap.parse_args()
    toc, used, sections = [], set(), []
    for f in a.md:
        p = Path(f)
        if not p.exists():
            sys.exit("[오류] 파일 없음: %s" % p)
        sections.append('<section class="doc">%s</section>' % convert(p.read_text(encoding="utf-8"), p.parent, toc, used))
    nav = "".join('<a class="h%d" href="#%s">%s</a>' % (lv, hid, html.escape(t)) for lv, hid, t in toc if lv <= 3)
    doc = """<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>%s</title><style>%s</style></head><body><div class="wrap"><nav>%s</nav><main>
<header class="meta">%s · 생성 %s · 원본: %s</header>%s</main></div></body></html>""" % (
        html.escape(a.title), CSS, nav, html.escape(a.title), datetime.now().strftime("%Y-%m-%d %H:%M"),
        html.escape(", ".join(Path(f).name for f in a.md)), "\n".join(sections))
    Path(a.out).write_text(doc, encoding="utf-8")
    print("[HTML] %s (%.0f KB)" % (a.out, Path(a.out).stat().st_size / 1024))


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    main()
