import streamlit as st
import time
from collections import deque
from urllib.parse import urljoin, urlparse, urldefrag, quote
import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import io

USER_AGENT      = "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
REQUEST_TIMEOUT = 10
FONT            = "Noto Sans JP"

def is_same_domain(url, base_netloc):
    return urlparse(url).netloc == base_netloc

def is_html_url(url):
    skip_exts = {".jpg",".jpeg",".png",".gif",".svg",".webp",".ico",".pdf",".zip",".tar",".gz",".mp4",".mp3",".mov",".csv",".xlsx",".docx",".pptx",".xml",".json"}
    return not any(urlparse(url).path.lower().endswith(ext) for ext in skip_exts)

def normalize_url(url):
    try:
        url, _ = urldefrag(url)
        parsed = urlparse(url)
        url = parsed._replace(path=quote(parsed.path, safe='/:@!$&\'()*+,;=')).geturl()
        return url.rstrip("/") or url
    except:
        return None

def get_depth(url, base_path):
    path = urlparse(url).path
    if base_path and path.startswith(base_path):
        path = path[len(base_path):]
    return [p for p in path.strip("/").split("/") if p]

def crawl(start_url, target_dir, exclude_dirs, delay, max_pages, progress_bar, status_text):
    parsed      = urlparse(start_url)
    base_netloc = parsed.netloc
    target_dir  = ("/" + target_dir.strip("/")) if target_dir else ""
    exclude_list= [("/" + d.strip("/")) for d in exclude_dirs] if exclude_dirs else []

    session = requests.Session()
    session.headers.update({"User-Agent": USER_AGENT, "Accept": "text/html", "Accept-Language": "ja,en-US;q=0.7"})

    queue, visited, pages = deque([normalize_url(start_url)]), set(), []

    while queue and len(pages) < max_pages:
        url = queue.popleft()
        if url is None or url in visited: continue
        visited.add(url)

        url_path = urlparse(url).path
        if any(url_path.startswith(ex) for ex in exclude_list): continue

        in_target = (not target_dir) or url == normalize_url(start_url) or (url_path + "/").startswith(target_dir + "/")

        try:
            resp = session.get(url, timeout=REQUEST_TIMEOUT, allow_redirects=True)
            if "text/html" not in resp.headers.get("content-type", ""): continue
            soup      = BeautifulSoup(resp.text, "html.parser")
            title_tag = soup.find("title")
            title     = title_tag.get_text(strip=True) if title_tag else "(タイトルなし)"

            if in_target and resp.status_code == 200:
                pages.append({"url": url, "title": title, "depth": get_depth(url, target_dir)})
                status_text.text(f"取得中... {len(pages)}ページ目: {url}")
                progress_bar.progress(min(len(pages) / max_pages, 1.0))

            for a in soup.find_all("a", href=True):
                try:
                    abs_url = normalize_url(urljoin(url, a["href"].strip()))
                    if abs_url and abs_url not in visited and is_same_domain(abs_url, base_netloc) and is_html_url(abs_url):
                        queue.append(abs_url)
                except: continue
        except: pass
        time.sleep(delay)

    return pages

def build_excel(pages):
    max_depth   = min(max((len(p["depth"]) for p in pages), default=1), 10)
    hfill       = PatternFill("solid", start_color="1F4E79")
    hfont       = Font(bold=True, color="FFFFFF", name=FONT, size=10)
    alt_fill    = PatternFill("solid", start_color="EBF3FB")
    bfont       = Font(name=FONT, size=10)
    ufont       = Font(name=FONT, size=10, color="1155CC", underline="single")

    wb = Workbook()

    def make_header(ws, headers):
        for col, h in enumerate(headers, 1):
            c = ws.cell(row=1, column=col, value=h)
            c.font = hfont; c.fill = hfill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[1].height = 30
        ws.freeze_panes = "A2"

    ws1 = wb.active; ws1.title = "一覧"
    make_header(ws1, ["No", "ページタイトル", "URL"])
    for i, p in enumerate(pages, 1):
        row = i + 1; fill = alt_fill if i % 2 == 0 else None
        c = ws1.cell(row=row, column=1, value=i); c.font = bfont; c.alignment = Alignment(horizontal="center", vertical="center")
        if fill: c.fill = fill
        c = ws1.cell(row=row, column=2, value=p["title"]); c.font = bfont; c.alignment = Alignment(wrap_text=True, vertical="center")
        if fill: c.fill = fill
        c = ws1.cell(row=row, column=3, value=p["url"]); c.hyperlink = p["url"]; c.font = ufont; c.alignment = Alignment(shrink_to_fit=True, vertical="center")
        if fill: c.fill = fill
    ws1.column_dimensions["A"].width = 6
    ws1.column_dimensions["B"].width = 55
    ws1.column_dimensions["C"].width = 60

    ws2 = wb.create_sheet("階層構造")
    make_header(ws2, ["No"] + [f"階層{i+1}" for i in range(max_depth)] + ["URL"])
    for i, p in enumerate(pages, 1):
        row = i + 1; fill = alt_fill if i % 2 == 0 else None; depth = p["depth"]
        c = ws2.cell(row=row, column=1, value=i); c.font = bfont; c.alignment = Alignment(horizontal="center", vertical="center")
        if fill: c.fill = fill
        for d in range(max_depth):
            val = p["title"] if d == len(depth) - 1 else ""
            c = ws2.cell(row=row, column=d+2, value=val); c.font = bfont; c.alignment = Alignment(wrap_text=True, vertical="center")
            if fill: c.fill = fill
        c = ws2.cell(row=row, column=max_depth+2, value=p["url"]); c.hyperlink = p["url"]; c.font = ufont; c.alignment = Alignment(shrink_to_fit=True, vertical="center")
        if fill: c.fill = fill
    ws2.column_dimensions[get_column_letter(1)].width = 6
    for d in range(max_depth):
        ws2.column_dimensions[get_column_letter(d+2)].width = 40
    ws2.column_dimensions[get_column_letter(max_depth+2)].width = 60

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

st.set_page_config(page_title="サイトマップ作成ツール", page_icon="🗺️")
st.title("🗺️ サイトマップ作成ツール")
st.caption("URLを入力してクロール開始ボタンを押すと、サイトマップをExcelで出力します。")

with st.form("crawl_form"):
    url      = st.text_input("クロールするURL", placeholder="https://example.com")
    dir_     = st.text_input("対象ディレクトリ（任意）", placeholder="例: /service　（サイト全体の場合は空白）")
    exclude  = st.text_input("除外ディレクトリ（任意）", placeholder="例: /article /news　（スペース区切りで複数指定可）")
    col1, col2 = st.columns(2)
    with col1:
        delay = st.slider("リクエスト間隔（秒）", 0.5, 3.0, 1.0, 0.5)
    with col2:
        max_p = st.slider("最大ページ数", 100, 2000, 500, 100)
    submitted = st.form_submit_button("クロール開始", type="primary", use_container_width=True)

if submitted:
    if not url:
        st.error("URLを入力してください")
    else:
        exclude_list = exclude.strip().split() if exclude.strip() else []
        st.info(f"クロール開始: {url}")
        progress_bar = st.progress(0)
        status_text  = st.empty()
        with st.spinner("クロール中..."):
            pages = crawl(url, dir_, exclude_list, delay, max_p, progress_bar, status_text)
        status_text.text(f"✅ 完了: {len(pages)}ページ取得")
        progress_bar.progress(1.0)
        if pages:
            buf = build_excel(pages)
            st.success(f"✅ {len(pages)}ページのサイトマップが完成しました！")
            st.download_button(label="📥 Excelをダウンロード", data=buf, file_name="sitemap.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
        else:
            st.error("ページを取得できませんでした。URLを確認してください。")
