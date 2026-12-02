#!/usr/bin/env python3
# 출처: kbyun/agent_kit 의 guides/build.py 를 가져와 이 저장소에 맞게 고쳤다.
"""guides/*.md → 같은 이름의 .html (표준 라이브러리만).

지원하는 Markdown: 제목(#, ##, ###), 문단, 인용(>), 글머리표(-), 번호 목록(1.), 표(|), 코드 블록(```).
```prompt 블록은 「요청문 복사」 버튼이 달린 상자가 되고, 나온 순서대로 「프롬프트 상자 N번」이 붙는다. 인라인은 **굵게**, `코드`, [링크](주소).
"""
import html
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))

CSS = """
:root{--bg:#f7f7f4;--card:#fff;--text:#1d1d1b;--muted:#5d5d58;--line:#deded8;--brand:#0b5d55;--code:#f0efe9}
@media (prefers-color-scheme:dark){:root{--bg:#161615;--card:#1f1f1d;--text:#ecece6;--muted:#a9a9a1;--line:#34342f;--brand:#5cc4b6;--code:#2a2a27}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--text);font:17px/1.75 -apple-system,BlinkMacSystemFont,"Apple SD Gothic Neo","Malgun Gothic","Noto Sans KR",sans-serif;word-break:keep-all}
main{max-width:820px;margin:0 auto;padding:28px 16px 80px}article{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:28px 24px}
h1{font-size:30px;line-height:1.35;margin:0 0 6px}h2{font-size:22px;margin:40px 0 12px;padding-top:8px;border-top:1px solid var(--line)}h3{font-size:18px;margin:28px 0 8px}li{margin:4px 0}ul,ol{padding-left:24px}
a{color:var(--brand)}code{background:var(--code);padding:1px 6px;border-radius:5px;font-size:.9em}blockquote{margin:18px 0;padding:12px 18px;border-left:4px solid var(--brand);background:var(--code);border-radius:0 10px 10px 0}
blockquote p{margin:6px 0}.tablewrap{overflow-x:auto}table{border-collapse:collapse;width:100%;font-size:15px;margin:12px 0}th,td{border:1px solid var(--line);padding:8px 10px;text-align:left;vertical-align:top}th{background:var(--code)}
pre{margin:0;padding:16px;white-space:pre-wrap;overflow-wrap:anywhere;font-size:15px;line-height:1.7;background:var(--code);border-radius:10px}pre code{background:none;padding:0;font-family:inherit}.prompt pre{font-family:inherit}
.prompt{border:2px solid var(--brand);border-radius:12px;margin:16px 0;overflow:hidden}.prompt pre{border-radius:0}.prompt-tools{display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:12px;padding:8px 12px;font-size:14px;color:var(--muted)}
.prompt-tools strong{color:var(--text);font-size:15px}
button.copy{border:0;border-radius:7px;background:var(--brand);color:#fff;padding:8px 14px;font:inherit;font-weight:700;cursor:pointer;min-height:40px}
.copy-status{margin:0;padding:0 12px 8px;color:var(--brand);font-size:14px;min-height:0}
@media (max-width:520px){main{padding:12px 8px 60px}article{padding:20px 14px}table{font-size:14px;min-width:420px}}
@media print{body{background:#fff}article{border:0}.copy,.copy-status{display:none}}
"""

JS = """
document.querySelectorAll('.prompt').forEach(function(box){
  var btn=box.querySelector('button.copy'),status=box.querySelector('.copy-status'),text=box.querySelector('code').textContent;
  btn.addEventListener('click',function(){
    function done(){status.textContent='복사했습니다. Claude 앱 입력창에 붙여 넣으세요.';}
    function failed(){status.textContent='복사하지 못했습니다. 상자 안의 글을 마우스로 끌어 선택한 뒤 Ctrl + C 를 누르세요.';}
    if(navigator.clipboard&&navigator.clipboard.writeText){navigator.clipboard.writeText(text).then(done,function(){fallback();});}else{fallback();}
    function fallback(){var t=document.createElement('textarea');t.value=text;document.body.appendChild(t);t.select();try{if(document.execCommand('copy')){done();}else{failed();}}catch(e){failed();}document.body.removeChild(t);}
  });
});
"""


def local_link(url):
    """같은 폴더 안내서끼리의 .md 링크만 .html 로 바꾼다. 바깥 주소는 그대로 둔다."""
    if "://" in url:
        return url
    return re.sub(r"\.md(?=$|#)", ".html", url)


def inline(text):
    parts = re.split(r"(`[^`]+`)", text)
    out = []
    for part in parts:
        if part.startswith("`") and part.endswith("`") and len(part) > 1:
            out.append("<code>%s</code>" % html.escape(part[1:-1]))
            continue
        s = html.escape(part)
        s = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", s)
        s = re.sub(r"\[([^\]]+)\]\(([^)\s]+)\)", lambda m: '<a href="%s">%s</a>' % (local_link(m.group(2)), m.group(1)), s)
        out.append(s)
    return "".join(out)


def convert(md):
    lines = md.splitlines()
    out, i, title, box = [], 0, "안내서", 0
    while i < len(lines):
        line = lines[i]
        if line.startswith("```"):
            kind = line[3:].strip()
            body = []
            i += 1
            while i < len(lines) and not lines[i].startswith("```"):
                body.append(lines[i])
                i += 1
            i += 1
            code = html.escape("\n".join(body))
            if kind == "prompt":
                box += 1
                out.append('<div class="prompt"><div class="prompt-tools"><span><strong>프롬프트 상자 %d번</strong> · '
                           'Claude 앱 「Code」 화면에 보내세요</span>'
                           '<button type="button" class="copy">요청문 복사</button></div><pre><code>%s</code></pre>'
                           '<p class="copy-status" role="status" aria-live="polite"></p></div>' % (box, code))
            else:
                out.append("<pre><code>%s</code></pre>" % code)
            continue
        if line.startswith("# "):
            title = line[2:].strip()
            out.append("<h1>%s</h1>" % inline(title))
        elif line.startswith("## "):
            out.append("<h2>%s</h2>" % inline(line[3:].strip()))
        elif line.startswith("### "):
            out.append("<h3>%s</h3>" % inline(line[4:].strip()))
        elif line.startswith(">"):
            quote = []
            while i < len(lines) and lines[i].startswith(">"):
                quote.append(lines[i][1:].strip())
                i += 1
            paras = [p for p in "\n".join(quote).split("\n\n") if p.strip()]
            out.append("<blockquote>%s</blockquote>" % "".join("<p>%s</p>" % inline(p.replace("\n", " ")) for p in paras))
            continue
        elif line.startswith("|"):
            rows = []
            while i < len(lines) and lines[i].startswith("|"):
                cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if not all(re.fullmatch(r":?-{3,}:?", c) for c in cells):
                    rows.append(cells)
                i += 1
            head, *body = rows
            t = "<tr>%s</tr>" % "".join("<th>%s</th>" % inline(c) for c in head)
            t += "".join("<tr>%s</tr>" % "".join("<td>%s</td>" % inline(c) for c in r) for r in body)
            out.append('<div class="tablewrap"><table>%s</table></div>' % t)
            continue
        elif line.startswith("- "):
            items = []
            while i < len(lines) and lines[i].startswith("- "):
                items.append(lines[i][2:].strip())
                i += 1
            out.append("<ul>%s</ul>" % "".join("<li>%s</li>" % inline(x) for x in items))
            continue
        elif re.match(r"\d+\. ", line):
            start = int(line.split(".", 1)[0])
            items = []
            while i < len(lines) and re.match(r"\d+\. ", lines[i]):
                items.append(lines[i].split(". ", 1)[1].strip())
                i += 1
            out.append('<ol start="%d">%s</ol>' % (start, "".join("<li>%s</li>" % inline(x) for x in items)))
            continue
        elif line.strip():
            para = [line.strip()]
            i += 1
            while i < len(lines) and lines[i].strip() and not re.match(r"(#|>|\||- |\d+\. |```)", lines[i]):
                para.append(lines[i].strip())
                i += 1
            out.append("<p>%s</p>" % inline(" ".join(para)))
            continue
        i += 1
    return title, "\n".join(out)


def build(path):
    title, body = convert(open(path, encoding="utf-8").read())
    page = ('<!doctype html>\n<html lang="ko"><head><meta charset="utf-8">'
            '<meta name="viewport" content="width=device-width,initial-scale=1">'
            "<title>%s</title><style>%s</style></head><body><main><article>\n%s\n</article></main>"
            "<script>%s</script></body></html>\n" % (html.escape(title), CSS.strip(), body, JS.strip()))
    dest = os.path.splitext(path)[0] + ".html"
    with open(dest, "w", encoding="utf-8") as fh:
        fh.write(page)
    return dest


if __name__ == "__main__":
    targets = sys.argv[1:] or [os.path.join(HERE, f) for f in sorted(os.listdir(HERE)) if f.endswith(".md")]
    for t in targets:
        print("→", os.path.relpath(build(t), os.path.dirname(HERE)))
