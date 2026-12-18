"""Offline queue. User-supplied values appear only in escaped text and checked links."""

from __future__ import annotations

import json
from collections import Counter, defaultdict
from html import escape

from scholar_routes import (
    NO_LOGIN_BROWSER_PUBLISHERS,
    SCIENCEDIRECT_PUBLISHER,
    target_url,
)
from scholar_workbook import (
    AUTHORS,
    FAIL,
    JOURNAL,
    STATUS,
    SUCCESS,
    TITLE,
    UNMARKED,
    atomic_output,
    load_records,
)


def state(record):
    value = record[STATUS]
    if value.startswith((SUCCESS, "Success:", "Downloaded:")):
        return SUCCESS
    return FAIL if value.startswith((FAIL, "Failed:")) else UNMARKED


def summary(records):
    return {
        "records": len(records),
        "statuses": Counter(map(state, records)),
        "remaining_by_publisher": Counter(r["_publisher"] for r in records if state(r) != SUCCESS),
    }


def category(record):
    if not record["_target_url"] or record["_publisher"] == "ResearchGate":
        return "核对来源"
    if "manual" in record[STATUS].lower() or "verification" in record[STATUS].lower():
        return "人工处理"
    if state(record) == UNMARKED:
        return "待下载"
    return "下载失败"


def hint(pub):
    if pub == "unknown":
        return "请检查原表中的链接，仅支持公开的 HTTP 或 HTTPS 地址。"
    if pub == "ResearchGate":
        return "请查找期刊官网或作者公开存档。"
    if pub in NO_LOGIN_BROWSER_PUBLISHERS:
        return "先尝试公开下载，再用专用浏览器重试。"
    if pub == SCIENCEDIRECT_PUBLISHER:
        return "如遇验证或下载按钮，请在保留的标签页中手动操作。"
    return "先用一篇论文检查现有会话，确认需要登录后再操作。"


def queue_html(groups, total, left):
    sections = []
    for pub, items in groups.items():
        rows = []
        for r in items:
            title = escape(r[TITLE] or "未命名论文")
            url = target_url(r["_target_url"])
            if url:
                title = f'<a target="_blank" rel="noopener noreferrer" href="{escape(url)}">{title}</a>'
            meta = " · ".join(escape(r[key]) for key in (AUTHORS, JOURNAL) if r[key])
            tag = category(r)
            rows.append(
                f'<tr data-state="{tag}"><td>{int(r["excel_row"])}</td><td>{title}<small>{meta}</small></td>'
                f"<td><b>{tag}</b><small>{escape(r[STATUS])}</small></td></tr>"
            )
        sections.append(
            f"<section><h2>{escape(pub)} <span>{len(items)}</span></h2>"
            f"<p>{hint(pub)}</p><table><thead><tr><th>行号</th><th>论文</th><th>状态</th></tr></thead>"
            f"<tbody>{''.join(rows)}</tbody></table></section>"
        )
    return (
        """<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Scholar · 论文下载队列</title>
<style>
*{box-sizing:border-box}body{margin:0;background:#f5f7fa;color:#172e40;font:15px/1.55 system-ui,"Microsoft YaHei",sans-serif}
main{max-width:1080px;margin:auto;padding:32px 4%}h1{font-size:26px;margin:4px 0}h2{font-size:18px;margin:0}
header{border-top:4px solid #0a766b;padding:16px 0}p,small{color:#53677a;margin:4px 0 12px}small{display:block;font-size:13px;margin:4px 0}
section{background:white;border:1px solid #dce3e9;border-radius:10px;margin:18px 0;padding:20px}
span,b{display:inline-block;color:#0c625a;background:#e6f4f1;border-radius:5px;padding:2px 8px;font-size:13px}
table{width:100%;border-collapse:collapse;table-layout:fixed}th,td{border-top:1px solid #e3e9ee;padding:12px 6px;text-align:left;vertical-align:top;overflow-wrap:anywhere}
th{font-size:13px;color:#486070}th:first-child{width:54px}th:last-child{width:29%}a{color:#1457a0;text-decoration:none;font-weight:600}a:hover{text-decoration:underline}
nav{display:flex;align-items:center;gap:10px;flex-wrap:wrap}input,select{font:inherit;color:inherit;border:1px solid #b5c5d1;border-radius:6px;background:white;padding:9px}
input{flex:1;min-width:140px}@media(max-width:600px){section{padding:10px}th:first-child{width:38px}th:last-child{width:33%}td{font-size:14px}}
</style></head><body><main><header><strong>GOOGLE SCHOLAR</strong><h1>论文下载队列</h1>"""
        + (
            f"<p>共 {total} 篇 · 已标记成功 {total - left} 篇 · 剩余 {left} 篇</p></header>"
            + (
                """<nav><input id="search" type="search" placeholder="搜索标题、作者、期刊或出版商" aria-label="搜索论文">
<select id="filter" aria-label="筛选状态"><option value="">全部状态</option><option>待下载</option><option>下载失败</option>
<option>人工处理</option><option>核对来源</option></select><output></output></nav>"""
                if left
                else "<h2>全部完成</h2>"
            )
            + "".join(sections)
        )
        + """</main><script>
const box=document.querySelector('#search'), filter=document.querySelector('#filter');
function update(){
 let count=0;
 for(const group of document.querySelectorAll('section')){
   const pub=group.querySelector('h2').firstChild.textContent;
   let n=0;
   for(const tr of group.querySelectorAll('tbody tr')){
     tr.hidden=Boolean((filter.value && tr.dataset.state!==filter.value) ||
       !(pub+tr.textContent).toLowerCase().includes(box.value.trim().toLowerCase()));
     if(!tr.hidden)n++;
   }
   group.hidden=!n;group.querySelector('span').textContent=n;count+=n;
 }
 document.querySelector('output').textContent='显示 '+count+' 篇';
}
if(box){box.oninput=filter.onchange=update;update()}
</script></body></html>"""
    )


def build_queue(xlsx, out=None, json_out=None):
    if not out and not json_out:
        return
    _, records = load_records(xlsx)
    items = [r for r in records if state(r) != SUCCESS]
    items.sort(
        key=lambda r: (
            r["_publisher"] not in NO_LOGIN_BROWSER_PUBLISHERS,
            r["_publisher"] in ("ResearchGate", "unknown"),
            r["_publisher"],
        )
    )
    if json_out:
        with atomic_output(json_out) as tmp:
            tmp.write_text(json.dumps(items, ensure_ascii=False, indent=2), encoding="utf-8")
    if out:
        groups = defaultdict(list)
        for r in items:
            groups[r["_publisher"]].append(r)
        with atomic_output(out) as tmp:
            tmp.write_text(queue_html(groups, len(records), len(items)), encoding="utf-8")
