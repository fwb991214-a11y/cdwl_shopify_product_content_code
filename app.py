import io
import os
import re
import ast
from urllib.parse import parse_qs, urlparse
from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
import requests
from dotenv import load_dotenv
from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.staticfiles import StaticFiles
from fastapi.responses import HTMLResponse, PlainTextResponse
from fastapi.templating import Jinja2Templates


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
load_dotenv(os.path.join(BASE_DIR, ".env"))

app = FastAPI(title="Shopify 描述 HTML 生成器")
templates = Jinja2Templates(directory=os.path.join(BASE_DIR, "templates"))
STATIC_DIR = os.path.join(BASE_DIR, "static")
os.makedirs(STATIC_DIR, exist_ok=True)
app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")


def _norm(s: Any) -> str:
    if s is None:
        return ""
    if isinstance(s, float) and pd.isna(s):
        return ""
    return str(s).strip()


def _is_blank(s: Any) -> bool:
    return _norm(s) == ""


def _maybe_parse_rich_value(v: Any) -> Any:
    """
    飞书 values 返回的单元格值可能是 list/dict（富文本），也可能被中间层转成了字符串形态：
    - "[{'type': 'url', 'link': 'https://...'}]"
    这里做一个安全兜底解析。
    """
    if isinstance(v, (list, dict)):
        return v
    if not isinstance(v, str):
        return v
    s = v.strip()
    if not s:
        return v
    if (s.startswith("[") and s.endswith("]")) or (s.startswith("{") and s.endswith("}")):
        # 只在看起来像结构体时尝试解析
        try:
            return ast.literal_eval(s)
        except Exception:
            return v
    return v


def feishu_cell_to_text(v: Any) -> str:
    """
    将飞书 values 单元格（可能是富文本 list/dict）还原成可渲染的纯文本/HTML片段。
    - list: 按片段拼接；url片段优先用 link（否则用 text）
    - dict: 优先 link/text
    """
    # pandas 在列名重复时，r.get(col) 可能返回 Series（包含多列的值）
    if isinstance(v, pd.Series):
        for x in v.tolist():
            s = feishu_cell_to_text(x)
            if s:
                return s
        return ""
    v = _maybe_parse_rich_value(v)
    if v is None:
        return ""
    if isinstance(v, float) and pd.isna(v):
        return ""
    if isinstance(v, dict):
        return _norm(v.get("link") or v.get("text") or "")
    if isinstance(v, list):
        parts: List[str] = []
        for seg in v:
            if isinstance(seg, dict):
                t = seg.get("type")
                if t == "url":
                    parts.append(_norm(seg.get("link") or seg.get("text") or ""))
                else:
                    parts.append(_norm(seg.get("text") or seg.get("link") or ""))
            else:
                parts.append(_norm(seg))
        return "".join(parts).strip()
    return _norm(v)


def feishu_cell_to_link(v: Any) -> str:
    """
    为图片/GIF/链接类单元格提取 URL。
    """
    # pandas 在列名重复时，r.get(col) 可能返回 Series（包含多列的值）
    if isinstance(v, pd.Series):
        for x in v.tolist():
            s = feishu_cell_to_link(x)
            if s:
                return s
        return ""
    v = _maybe_parse_rich_value(v)
    if v is None:
        return ""
    if isinstance(v, float) and pd.isna(v):
        return ""
    if isinstance(v, dict):
        return _norm(v.get("link") or v.get("text") or "")
    if isinstance(v, list):
        # 优先找第一个 url 片段的 link
        for seg in v:
            if isinstance(seg, dict) and seg.get("type") == "url":
                u = _norm(seg.get("link") or seg.get("text") or "")
                if u:
                    return u
        # 兜底：拼接后看是否就是一个 url
        return feishu_cell_to_text(v)
    return _norm(v)


def _clean_header(h: Any) -> str:
    s = _norm(h)
    # Excel 里常见：全角空格、换行、重复空白
    s = re.sub(r"\s+", " ", s)
    return s


@dataclass
class RowData:
    section_type: str
    title: str
    text: str
    faq: str
    faq_q: str
    faq_a: str
    images: List[str]
    gifs: List[str]
    iframes: List[str]


# 以用户给定清单为准的 section type（输出顺序也以此为准）
CANON_SECTION_ORDER: List[str] = [
    "Overview",
    "Compatibility",
    "Notes",
    "Features",
    "Installation Guide",
    "Specification",
    "Influencer Videos",
    "Product Demo Videos",
    "Installation Videos",
    "Package Includes",
    "Special Offer",
    "Related products",
    "Warranty",
]


def normalize_section_type(v: Any) -> str:
    """
    将表格中的 Section Type 做最小归一化：
    - 仅合并 feature/features -> Features
    其余值保持表格原样（用于“按表格顺序与命名输出”）。
    """
    raw = feishu_cell_to_text(v)
    s = _norm(raw)
    if not s:
        return ""
    key = re.sub(r"\s+", " ", s).strip().lower()

    if key in {"faq", "faqs"}:
        return "FAQ"

    if key in {"feature", "features"}:
        return "Features"

    # 兜底：保留原始值（用于“未知 section”，输出会放到最后）
    return s


def _extract_columns(df: pd.DataFrame) -> Dict[str, List[str]]:
    """
    把各种可能的表头映射为：
    - section_type
    - title
    - text
    - images[]
    - gifs[]
    - iframes[]
    - media_1/media_2/media_3: 用于把「内容 Image 1..3」+「内容 GIF Url 1..3」折叠为 3 个槽位
    """
    headers = [_clean_header(c) for c in df.columns]
    mapped: Dict[str, List[str]] = {
        "section_type": [],
        "title": [],
        "text": [],
        "faq": [],
        "faq_q": [],
        "faq_a": [],
        "images": [],
        "gifs": [],
        "iframes": [],
        "video_urls": [],
        "media_1": [],
        "media_2": [],
        "media_3": [],
    }

    for c in headers:
        lc = c.lower()

        if lc in {"section type", "section_type", "sectiontype", "section"} or "section type" in lc:
            mapped["section_type"].append(c)
            continue

        if lc in {"title", "标题"} or "title" in lc:
            mapped["title"].append(c)
            continue

        # 中文列名在某些环境会乱码，但通常会保留关键英文片段
        if "text" in lc or "描述" in c or "文案" in c:
            mapped["text"].append(c)
            continue

        # FAQ：支持单列 faq，也支持分列 faq内容Q / faq内容A（以及 faq问 / faq答 等）
        if "faq" in lc:
            # 用 lc（小写）做匹配，避免大小写、全角空格等问题
            is_q = (
                bool(re.search(r"(?:^|[^a-z0-9])q(?:$|[^a-z0-9])", lc))
                or lc.endswith("q")
                or "question" in lc
                or "问题" in c
                or "提问" in c
                or "faq问" in c
                or "问" in c
            )
            is_a = (
                bool(re.search(r"(?:^|[^a-z0-9])a(?:$|[^a-z0-9])", lc))
                or lc.endswith("a")
                or "answer" in lc
                or "回答" in c
                or "解答" in c
                or "faq答" in c
                or "答" in c
            )
            if is_q and not is_a:
                mapped["faq_q"].append(c)
                continue
            if is_a and not is_q:
                mapped["faq_a"].append(c)
                continue

            # 既不是明显 Q/A，按单列 faq 处理
            mapped["faq"].append(c)
            continue

        # 兼容：把「内容 Image 1/2/3」「内容 GIF Url 1/2/3」以及「img or gif 1/2/3」折叠成 3 个媒体槽位
        m_img = re.search(r"(?:^|\s)image\s*(\d+)\s*$", lc)
        m_gif = re.search(r"(?:^|\s)gif\s*url\s*(\d+)\s*$", lc)
        m_slot = re.search(r"(?:^|\s)img\s*or\s*gif\s*(\d+)\s*$", lc)
        m_any = m_img or m_gif or m_slot
        if m_any:
            n = int(m_any.group(1))
            if n in (1, 2, 3):
                mapped[f"media_{n}"].append(c)
                continue

        if "image" in lc or "图片" in c:
            mapped["images"].append(c)
            continue

        if "gif" in lc:
            mapped["gifs"].append(c)
            continue

        # 兼容：iframe 字段、video 字段、以及用户新增的 视频url1/视频url2
        if "videourl" in lc or "video url" in lc or ("视频" in c and "url" in lc):
            mapped["video_urls"].append(c)
            continue

        if "iframe" in lc or "video" in lc or "视频" in c:
            mapped["iframes"].append(c)
            continue

    return mapped


def _df_with_clean_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [_clean_header(c) for c in df.columns]
    return df


def parse_table(df: pd.DataFrame) -> List[RowData]:
    df = _df_with_clean_columns(df)
    colmap = _extract_columns(df)

    def pick_first(key: str) -> Optional[str]:
        cols = colmap.get(key, [])
        return cols[0] if cols else None

    c_section = pick_first("section_type")
    c_title = pick_first("title")
    c_text = pick_first("text")
    c_faq = pick_first("faq")
    c_faq_q = pick_first("faq_q")
    c_faq_a = pick_first("faq_a")

    if not c_section:
        raise ValueError("未找到 `Section Type` 列（或等价列）。")

    rows: List[RowData] = []
    for _, r in df.iterrows():
        section_type = normalize_section_type(r.get(c_section))
        if section_type == "":
            continue

        title = feishu_cell_to_text(r.get(c_title)) if c_title else ""
        text = feishu_cell_to_text(r.get(c_text)) if c_text else ""
        faq = feishu_cell_to_text(r.get(c_faq)) if c_faq else ""
        faq_q = feishu_cell_to_text(r.get(c_faq_q)) if c_faq_q else ""
        faq_a = feishu_cell_to_text(r.get(c_faq_a)) if c_faq_a else ""

        # 先处理折叠媒体槽位（1..3）：每个槽位优先取 Image，其次取 GIF Url
        folded_media: List[str] = []
        for i in (1, 2, 3):
            cols = list(colmap.get(f"media_{i}", []))
            if not cols:
                continue
            cols.sort(key=lambda x: (0 if "image" in x.lower() else 1))
            picked = ""
            for c in cols:
                u = feishu_cell_to_link(r.get(c))
                if u:
                    picked = u
                    break
            if picked:
                folded_media.append(picked)

        images = []
        # 折叠后的媒体槽位统一按 <img> 输出
        if folded_media:
            images.extend(folded_media)
        for c in colmap["images"]:
            v = feishu_cell_to_link(r.get(c))
            if v:
                images.append(v)

        gifs = []
        for c in colmap["gifs"]:
            v = feishu_cell_to_link(r.get(c))
            if v:
                gifs.append(v)

        iframes = []
        for c in colmap["iframes"]:
            # iframe 单元格可能是富文本片段（<iframe ... src=" + url + "...）
            v = feishu_cell_to_text(r.get(c))
            if v:
                iframes.append(v)

        # 新增：视频 URL 字段（如 视频url1/视频url2），优先按“链接”提取
        for c in colmap.get("video_urls", []):
            v = feishu_cell_to_link(r.get(c))
            if v:
                iframes.append(v)

        # FAQ 特殊处理：
        # - 如果 Section Type 本身就是 FAQ，则不按普通 section 输出
        # - 把该行的 title/text/faq 合并为 faq 内容，统一汇总到末尾 FAQ 区块
        if section_type.strip().lower() == "faq":
            # 若该行是 FAQ section：把 title/text/faq 合并到 faq_q 兜底（便于不分列时也能显示）
            merged_q = [x for x in (_norm(title), _norm(text), _norm(faq), _norm(faq_q)) if x]
            faq_q = "\n".join(merged_q).strip()
            faq = ""  # 避免重复
            title = ""
            text = ""
            images = []
            gifs = []
            iframes = []

        # 规则：当一行只有 section type 值（其它列全空）时，不输出 HTML
        if title == "" and text == "" and faq == "" and faq_q == "" and faq_a == "" and not images and not gifs and not iframes:
            continue

        rows.append(
            RowData(
                section_type=section_type,
                title=title,
                text=text,
                faq=faq,
                faq_q=faq_q,
                faq_a=faq_a,
                images=images,
                gifs=gifs,
                iframes=iframes,
            )
        )
    return rows


def _escape_html(s: str) -> str:
    return (
        s.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&#39;")
    )


def _render_text(text: str) -> str:
    t = _norm(text)
    if not t:
        return ""
    # 按换行拆成段落
    parts = [p.strip() for p in re.split(r"\r?\n+", t) if p.strip()]
    return "\n".join(f"<p>{_escape_html(p)}</p>" for p in parts)


def _split_text_parts(text: str) -> List[str]:
    t = _norm(text)
    if not t:
        return []
    return [p.strip() for p in re.split(r"\r?\n+", t) if p.strip()]


def _guess_alt_from_url(url: str) -> str:
    u = _norm(url)
    if not u:
        return ""
    # 尝试用文件名做兜底 alt（去掉 query、扩展名、下划线）
    base = u.split("?")[0].rstrip("/").split("/")[-1]
    base = re.sub(r"\.[a-zA-Z0-9]{2,5}$", "", base)
    base = base.replace("_", " ").replace("-", " ").strip()
    base = re.sub(r"\s+", " ", base)
    return base


def _render_img(url: str, alt: str = "") -> str:
    u = _norm(url)
    if not u:
        return ""
    a = _norm(alt) or _guess_alt_from_url(u)
    return f'<img class="pd-img" src="{_escape_html(u)}" loading="lazy" alt="{_escape_html(a)}"/>'


def _render_iframe(val: str) -> str:
    v = _norm(val)
    if not v:
        return ""
    # 支持两种：直接给 iframe HTML，或给一个链接
    if "<iframe" in v.lower():
        # 尝试确保 lazy（Chrome 支持 iframe lazy）
        if 'loading="' not in v.lower():
            v = re.sub(r"<iframe\b", '<iframe loading="lazy"', v, flags=re.IGNORECASE)
        # 尝试补 class（避免重复）
        if 'class="' not in v.lower():
            v = re.sub(r"<iframe\b", '<iframe class="pd-iframe"', v, flags=re.IGNORECASE)
        return v
    # 认为是 src 链接
    return (
        f'<iframe class="pd-iframe" src="{_escape_html(v)}" loading="lazy" '
        f'frameborder="0" allowfullscreen></iframe>'
    )


def _slugify_for_class(s: str) -> str:
    t = _norm(s).lower()
    t = re.sub(r"[^a-z0-9]+", "-", t)
    t = t.strip("-")
    return t or "section"


def rows_to_html(rows: List[RowData]) -> str:
    # 规则：
    # 1) 相同 section type 合并在同一 section，只 1 个 h2
    # 2) 每个 section type -> 独立 section
    # 3) img 加 loading="lazy"
    # 4) 只有当 section type 为 feature 且条目较多时才使用 article；其他 section 不使用 article
    sections: Dict[str, List[RowData]] = {}
    order: List[str] = []
    faq_anchor_added = False
    for r in rows:
        st = r.section_type
        if st.strip().lower() == "faq":
            # 按表格位置：记录 FAQ 首次出现位置
            if not faq_anchor_added:
                order.append("FAQ")
                faq_anchor_added = True
            continue
        if st not in sections:
            sections[st] = []
            order.append(st)
        sections[st].append(r)

    out: List[str] = []
    out.append('<div class="product-desc">')
    rendered_sections = 0

    # 汇总 FAQ（可能来自：Section Type=FAQ 行、以及其它行的 faq/faq内容Q/A 列）
    faq_items: List[Tuple[str, str]] = []
    for r in rows:
        q = _norm(r.faq_q) or _norm(r.faq)
        a = _norm(r.faq_a)
        if not q and not a:
            continue
        faq_items.append((q, a))

    def _render_faq_here() -> bool:
        nonlocal rendered_sections
        if not faq_items:
            return False
        rendered_sections += 1
        out.append('<section class="pd-faq">')
        out.append("<h2>FAQ</h2>")
        out.append("<br/>")
        out.append('<div class="pd-body">')
        out.append('<div class="pd-item">')
        out.append("<ul>")
        for q, a in faq_items:
            # 纯 HTML：li 自带圆点；问题用 h3 + br；答用 &nbsp; 做两个字符缩进
            out.append("<li>")
            if q:
                out.append(f"<h3>{_escape_html(q)}</h3>")
                out.append("<br/>")
            if a:
                out.append(f"<p>&nbsp;&nbsp;{_escape_html(a)}</p>")
            out.append("</li>")
        out.append("</ul>")
        out.append("</div>")
        out.append("</div>")
        out.append("</section>")
        return True

    # 输出顺序以解析的表格为准（section 首次出现的顺序）
    for st in order:
        if st.strip().lower() == "faq":
            _render_faq_here()
            continue
        items = sections[st]
        if not items:
            continue

        rendered_sections += 1

        st_slug = _slugify_for_class(st)
        st_key = st.strip().lower()
        is_feature = st_key == "features"
        section_class = "pd-features" if is_feature else f"pd-{_escape_html(st_slug)}"
        out.append(f'<section class="{section_class}">')
        out.append(f"<h2>{_escape_html(st)}</h2>")
        out.append("<br/>")

        # “条目比较多”：这里定义为 >=2 条有内容的记录
        use_article = is_feature and sum(
            1
            for r in items
            if (r.title or r.text or r.images or r.gifs or r.iframes)
        ) >= 2

        # 统一的内容容器（便于 CSS 控制间距）
        out.append('<div class="pd-body">')

        for r in items:
            if r.title == "" and r.text == "" and r.faq == "" and not r.images and not r.gifs and not r.iframes:
                continue

            if use_article:
                out.append('<article class="feature-item">')
                # Features：按「圆点 + 粗体标题 + 普通文本同一行」输出
                title = _norm(r.title)
                parts = _split_text_parts(r.text)
                first = parts[0] if parts else ""

                if title or first:
                    t = f"{_escape_html(title)}:" if title else ""
                    out.append(
                        '<p class="feature-line">'
                        f'<span class="feature-bullet">•</span> '
                        f'<strong class="feature-title">{t}</strong> '
                        f'<span class="feature-text">{_escape_html(first) if first else ""}</span>'
                        "</p>"
                    )
                # 剩余段落（如果有）
                for extra in parts[1:]:
                    out.append(f'<p class="feature-sub">{_escape_html(extra)}</p>')
            else:
                out.append('<div class="pd-item">')
                if r.title:
                    out.append(f"<h3>{_escape_html(r.title)}</h3>")
                    out.append("<br/>")
                if r.text:
                    out.append(_render_text(r.text))

            media_bits: List[str] = []
            img_i = 0
            for u in r.images:
                img_i += 1
                alt = r.title or st
                if len(r.images) > 1:
                    alt = f"{alt} - image {img_i}"
                media_bits.append(_render_img(u, alt=alt))

            gif_i = 0
            for u in r.gifs:
                gif_i += 1
                alt = r.title or st
                if len(r.gifs) > 1:
                    alt = f"{alt} - gif {gif_i}"
                media_bits.append(_render_img(u, alt=alt))
            for v in r.iframes:
                media_bits.append(_render_iframe(v))

            if media_bits:
                is_video_section = "video" in st_key
                if is_video_section:
                    out.append('<div class="video-wrap">')
                else:
                    out.append('<div class="pd-media">')
                for b in media_bits:
                    out.append(b)
                out.append("</div>")

            out.append("</article>" if use_article else "</div>")

        out.append("</div>")
        out.append("</section>")

    # 如果表格里没有放置 `Section Type=faq` 作为锚点，但填写了 FAQ 列，则默认追加到末尾
    if faq_items and not faq_anchor_added:
        _render_faq_here()

    out.append("</div>")
    return "\n".join(out).strip() + "\n"


def read_upload_to_df(file: UploadFile) -> pd.DataFrame:
    name = (file.filename or "").lower()
    data = file.file.read()
    if name.endswith(".csv"):
        return pd.read_csv(io.BytesIO(data))
    if name.endswith(".xlsx") or name.endswith(".xls"):
        return pd.read_excel(io.BytesIO(data), sheet_name=0)
    raise ValueError("仅支持 .xlsx / .xls / .csv")


def feishu_tenant_access_token(app_id: str, app_secret: str) -> str:
    resp = requests.post(
        "https://open.feishu.cn/open-apis/auth/v3/tenant_access_token/internal",
        json={"app_id": app_id, "app_secret": app_secret},
        timeout=30,
    )
    resp.raise_for_status()
    j = resp.json()
    token = j.get("tenant_access_token")
    if not token:
        raise RuntimeError(f"获取 tenant_access_token 失败：{j}")
    return token


def feishu_read_sheet_values(
    tenant_token: str,
    spreadsheet_token: str,
    sheet_id: str,
    value_range: str,
) -> Tuple[List[str], List[List[Any]]]:
    """
    读取飞书电子表格 values。
    value_range 示例：A1:Z200
    """
    url = f"https://open.feishu.cn/open-apis/sheets/v2/spreadsheets/{spreadsheet_token}/values/{sheet_id}!{value_range}"
    resp = requests.get(
        url,
        headers={"Authorization": f"Bearer {tenant_token}"},
        timeout=30,
    )
    resp.raise_for_status()
    j = resp.json()
    data = (j.get("data") or {})
    vr = (data.get("valueRange") or {})
    values = vr.get("values") or []
    if not values:
        return [], []
    headers = [str(x).strip() for x in values[0]]
    rows = values[1:]
    return headers, rows


def feishu_query_sheets_v3(tenant_token: str, spreadsheet_token: str) -> List[Dict[str, Any]]:
    url = f"https://open.feishu.cn/open-apis/sheets/v3/spreadsheets/{spreadsheet_token}/sheets/query"
    resp = requests.get(url, headers={"Authorization": f"Bearer {tenant_token}"}, timeout=30)
    resp.raise_for_status()
    j = resp.json()
    data = j.get("data") or {}
    return data.get("sheets") or []


def values_to_df(headers: List[str], rows: List[List[Any]]) -> pd.DataFrame:
    if not headers:
        return pd.DataFrame()
    norm_rows = []
    for r in rows:
        rr = list(r) + [""] * (len(headers) - len(r))
        norm_rows.append(rr[: len(headers)])
    return pd.DataFrame(norm_rows, columns=headers)


def parse_feishu_sheet_url(url: str) -> Tuple[str, Optional[str]]:
    """
    从飞书表格链接解析出 spreadsheet_token 和可选 sheet_id。
    兼容常见形式：
    - https://xxx.feishu.cn/sheets/<spreadsheet_token>?sheet=<sheet_id>
    - https://xxx.feishu.cn/sheets/<spreadsheet_token>?sheetId=<sheet_id>
    - https://xxx.feishu.cn/sheets/<spreadsheet_token>#sheet=<sheet_id>
    """
    u = _norm(url)
    if not u:
        raise ValueError("请填写飞书表格链接。")

    p = urlparse(u)
    qs = parse_qs(p.query or "")
    frag_qs = parse_qs((p.fragment or "").replace("?", "&"))

    def pick(keys: List[str]) -> Optional[str]:
        for k in keys:
            v = (qs.get(k) or frag_qs.get(k) or [None])[0]
            if v:
                return str(v).strip()
        return None

    sheet_id = pick(["sheet", "sheetId", "sheet_id"])

    # spreadsheet_token：通常在 /sheets/<token> 或 /sheets/u/<...>/<token>
    path = p.path or ""
    m = re.search(r"/sheets/(?:u/[^/]+/)?([A-Za-z0-9]+)", path)
    if not m:
        # 兜底：直接从整串里抓一段类似 token（飞书常见 sht* 前缀）
        m2 = re.search(r"(sht[a-zA-Z0-9]{6,})", u)
        if m2:
            return m2.group(1), sheet_id
        raise ValueError("无法从链接中解析 spreadsheet_token，请确认是飞书「电子表格」链接。")

    spreadsheet_token = m.group(1)
    return spreadsheet_token, sheet_id


def parse_feishu_wiki_node_token(url: str) -> Optional[str]:
    """
    从 wiki 链接中解析 node_token（形如 wikcnxxxx）。
    例：https://xxx.feishu.cn/wiki/wikcnKQ1k3p...
    """
    u = _norm(url)
    if not u:
        return None
    p = urlparse(u)
    m = re.search(r"/wiki/([A-Za-z0-9]+)", p.path or "", flags=re.IGNORECASE)
    if not m:
        return None
    return m.group(1)


def parse_feishu_sheet_id_from_url(url: str) -> Optional[str]:
    """
    从飞书链接的 query / fragment 中解析 sheet_id（兼容 sheet/sheetId/sheet_id）。
    用于 wiki 链接（/wiki/xxx?sheet=yyy）或 sheets 链接（/sheets/xxx?sheet=yyy）。
    """
    u = _norm(url)
    if not u:
        return None
    p = urlparse(u)
    qs = parse_qs(p.query or "")
    frag_qs = parse_qs((p.fragment or "").replace("?", "&"))

    for k in ("sheet", "sheetId", "sheet_id"):
        v = (qs.get(k) or frag_qs.get(k) or [None])[0]
        if v:
            return str(v).strip()
    return None


def feishu_wiki_get_node_v2(tenant_token: str, node_token: str) -> Dict[str, Any]:
    """
    获取知识空间节点信息，取出 obj_type / obj_token。
    文档：https://open.feishu.cn/document/server-docs/docs/wiki-v2/space-node/get_node
    """
    url = "https://open.feishu.cn/open-apis/wiki/v2/spaces/get_node"
    resp = requests.get(
        url,
        params={"token": node_token, "obj_type": "wiki"},
        headers={"Authorization": f"Bearer {tenant_token}"},
        timeout=30,
    )
    resp.raise_for_status()
    j = resp.json()
    data = j.get("data") or {}
    node = data.get("node") or {}
    return node


@app.get("/", response_class=HTMLResponse)
def home(request: Request):
    try:
        ctx = {"request": request, "default_range": "A1:Z200"}
        html = templates.env.get_template("index.html").render(ctx)
        return HTMLResponse(html)
    except Exception as e:
        debug = [
            "主页渲染失败（调试信息）",
            f"error={type(e).__name__}: {e}",
            f"cwd={os.getcwd()}",
            f"BASE_DIR={BASE_DIR}",
            f"templates_dir={os.path.join(BASE_DIR, 'templates')}",
        ]
        try:
            debug.append(f"templates_ls={os.listdir(os.path.join(BASE_DIR, 'templates'))}")
        except Exception as e2:
            debug.append(f"templates_ls_error={type(e2).__name__}: {e2}")
        return PlainTextResponse("\n".join(debug), status_code=500)


@app.post("/api/html/from-upload", response_class=PlainTextResponse)
async def api_from_upload(file: UploadFile = File(...)):
    df = read_upload_to_df(file)
    rows = parse_table(df)
    html = rows_to_html(rows)
    return html


@app.post("/api/html/from-feishu", response_class=PlainTextResponse)
async def api_from_feishu(
    spreadsheet_token: str = Form(...),
    sheet_id: str = Form(...),
    value_range: str = Form("A1:Z200"),
):
    app_id = os.getenv("FEISHU_APP_ID", "").strip()
    app_secret = os.getenv("FEISHU_APP_SECRET", "").strip()
    if not app_id or not app_secret:
        raise ValueError("缺少飞书 app_id / app_secret，请放到 .env（参考 .env.example）。")

    tenant_token = feishu_tenant_access_token(app_id, app_secret)
    headers, rows = feishu_read_sheet_values(tenant_token, spreadsheet_token, sheet_id, value_range)
    df = values_to_df(headers, rows)
    rows2 = parse_table(df)
    html = rows_to_html(rows2)
    return html


@app.post("/api/html/from-feishu-link", response_class=PlainTextResponse)
async def api_from_feishu_link(
    feishu_url: str = Form(...),
    value_range: str = Form("A1:Z200"),
):
    try:
        app_id = os.getenv("FEISHU_APP_ID", "").strip()
        app_secret = os.getenv("FEISHU_APP_SECRET", "").strip()
        if not app_id or not app_secret:
            raise ValueError("缺少飞书 app_id / app_secret，请放到 .env（参考 .env.example）。")

        tenant_token = feishu_tenant_access_token(app_id, app_secret)
        sheet_id_from_url = parse_feishu_sheet_id_from_url(feishu_url)
        wiki_node_token = parse_feishu_wiki_node_token(feishu_url)
        if wiki_node_token:
            node = feishu_wiki_get_node_v2(tenant_token, wiki_node_token)
            obj_type = _norm(node.get("obj_type")).lower()
            obj_token = _norm(node.get("obj_token"))
            if not obj_token:
                raise ValueError("无法从 wiki 节点解析到 obj_token，请确认应用对该知识库节点有读取权限。")
            if obj_type != "sheet":
                raise ValueError(f"该 wiki 节点不是电子表格（obj_type={obj_type}）。请粘贴指向电子表格的 wiki 页面，或直接粘贴 sheets 链接。")
            spreadsheet_token, sheet_id = obj_token, sheet_id_from_url
        else:
            spreadsheet_token, sheet_id = parse_feishu_sheet_url(feishu_url)
            # 如果 URL 里显式带了 sheet 参数，则优先使用它
            if sheet_id_from_url:
                sheet_id = sheet_id_from_url

        if not sheet_id:
            sheets = feishu_query_sheets_v3(tenant_token, spreadsheet_token)
            # 优先选第一个 resource_type=sheet 且未隐藏的工作表；否则退化到第一个
            picked = None
            for s in sheets:
                if s.get("resource_type") == "sheet" and s.get("hidden") is False:
                    picked = s
                    break
            if not picked and sheets:
                picked = sheets[0]
            sheet_id = (picked or {}).get("sheet_id")
            if not sheet_id:
                raise ValueError(
                    "链接未包含 sheet_id，且无法从接口获取工作表列表。"
                    "请确认：应用已开通 sheets 权限，并且对该表格具备读取权限（至少链接/组织内可访问）。"
                )

        headers, rows = feishu_read_sheet_values(tenant_token, spreadsheet_token, sheet_id, value_range)
        df = values_to_df(headers, rows)
        rows2 = parse_table(df)
        return rows_to_html(rows2)
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    except requests.HTTPError as e:
        # 把飞书的返回体尽量透出，便于排错
        detail = f"飞书接口调用失败：{e}"
        try:
            detail += f"\n{e.response.text}"
        except Exception:
            pass
        raise HTTPException(status_code=400, detail=detail)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"服务器内部错误：{type(e).__name__}: {e}")

