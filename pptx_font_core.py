"""Shared font inspection, retrieval and packaging logic."""
from __future__ import annotations
import hashlib
import html
import ipaddress
import json
import os
import re
import shutil
import tempfile
import time
import unicodedata
import zipfile
from collections import OrderedDict
from pathlib import Path, PurePosixPath
from urllib.parse import quote_plus, unquote, urljoin, urlsplit

import requests
from pptx import Presentation
from pptx.oxml.ns import qn

FONT_EXTS = {".ttf", ".otf", ".ttc", ".otc"}
MAX_DOWNLOAD_BYTES = 200 * 1024 * 1024
MAX_ARCHIVE_FILES = 500
MAX_ARCHIVE_EXPANDED_BYTES = 300 * 1024 * 1024
PSEUDO_FONTS = {"body", "body font", "default paragraph font", "default", "theme font", "minor font", "major font", "+body", "+headings"}
CN_FONT_ALIASES = {
    "dengxian": "等线", "等线": "dengxian",
    "dengxian light": "等线 Light", "等线 light": "dengxian Light",
    "dengxian bold": "等线 Bold", "等线 bold": "dengxian Bold",
    "alibaba puhuiti": "阿里巴巴普惠体", "阿里巴巴普惠体": "Alibaba PuHuiTi",
    "alibaba puhuiti 2": "阿里巴巴普惠体 2.0", "alibaba puhuiti 2.0": "阿里巴巴普惠体 2.0",
    "阿里巴巴普惠体 2": "Alibaba PuHuiTi 2.0", "阿里巴巴普惠体 2.0": "Alibaba PuHuiTi 2.0",
    "alibaba puhuiti 3": "阿里巴巴普惠体 3.0", "alibaba puhuiti 3.0": "阿里巴巴普惠体 3.0",
    "阿里巴巴普惠体 3": "Alibaba PuHuiTi 3.0", "阿里巴巴普惠体 3.0": "Alibaba PuHuiTi 3.0",
    "微软雅黑": "Microsoft YaHei", "microsoft yahei": "微软雅黑",
    "微软雅黑 ui": "Microsoft YaHei UI", "宋体": "SimSun", "simsun": "宋体",
    "新宋体": "NSimSun", "nsimsun": "新宋体", "黑体": "SimHei", "simhei": "黑体",
    "楷体": "KaiTi", "kaiti": "楷体", "仿宋": "FangSong", "fangsong": "仿宋",
    "思源黑体": "Noto Sans SC", "noto sans sc": "思源黑体",
    "思源宋体": "Noto Serif SC", "noto serif sc": "思源宋体",
    "苹方": "PingFang SC", "pingfang sc": "苹方", "华文楷体": "STKaiti",
    "stkaiti": "华文楷体", "华文细黑": "STXihei", "stxihei": "华文细黑",
    "华文仿宋": "STFangsong", "stfangsong": "华文仿宋", "华文黑体": "STHeiti",
    "stheiti": "华文黑体", "幼圆": "YouYuan", "youyuan": "幼圆", "隶书": "LiSu",
    "lisu": "隶书", "行书": "STXingkai", "stxingkai": "行书", "琥珀": "STHupo",
    "sthupo": "琥珀", "彩云": "STCAIYUN", "stcaiyun": "彩云",
    "微软雅黑 light": "Microsoft YaHei Light", "microsoft yahei light": "微软雅黑 Light",
    "斗鱼追光体": "DOUYU Font", "douyu font": "斗鱼追光体",
    "douyu": "斗鱼追光体", "douyufont": "斗鱼追光体",
}
WEIGHT_WORDS = ("Thin", "ExtraLight", "Light", "Regular", "Reglar", "Normal", "Medium", "SemiBold", "Bold", "ExtraBold", "Black", "Heavy", "Italic")
ZTJ_SEARCH = "https://www.zitijia.com/SearchIndex?name={name}"
ZTJ_DETAIL = "https://www.zitijia.com/i/{id}.html"
ZTJ_CHECK = "https://www.zitijia.com/downloadCheck"
FNS_SEARCH = "https://www.fonts.net.cn/font-search-result.html?q={name}"
FNS_BASE = "https://www.fonts.net.cn"
TTFONT_SEARCH = "https://www.ttfont.com/search-font?keyword={name}"
TTFONT_BASE = "https://www.ttfont.com"
FONT_UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"

def normalize_name(name):
    if not name:
        return ""
    value = re.sub(r"\s+", " ", str(name).strip())
    if value.startswith("+"):
        value = value[1:]
    return re.sub(r"\s*\([^()]*\)\s*$", "", value).strip()

def _family_from_name_table(name_table):
    rows = []
    for rec in getattr(name_table, "names", []):
        try:
            value = str(rec).strip()
        except Exception:
            continue
        if value:
            rows.append((getattr(rec, "nameID", -1), getattr(rec, "platformID", 0), getattr(rec, "langID", 0), value))
    for nid in (16, 1, 4):
        for lang in (2052, 1033, 3076, 0):
            for name_id, platform, language, value in rows:
                if name_id == nid and platform == 3 and language == lang:
                    return value
        for name_id, _, _, value in rows:
            if name_id == nid:
                return value
    return None

def _family_names_from_name_table(name_table):
    """Keep legacy and typographic family names so localized aliases both match."""
    rows = []
    for record in getattr(name_table, "names", []):
        try:
            value = str(record).strip()
        except Exception:
            continue
        if value:
            rows.append((getattr(record, "nameID", -1), getattr(record, "platformID", 0),
                         getattr(record, "langID", 0), value))
    result = []
    for wanted_id in (16, 1):
        matches = []
        for language in (2052, 1033, 3076, 0):
            matches.extend(value for name_id, platform, lang, value in rows
                           if name_id == wanted_id and platform == 3 and lang == language)
        if not matches:
            matches.extend(value for name_id, _, _, value in rows if name_id == wanted_id)
        for value in matches:
            if value and value not in result:
                result.append(value)
    return result

def font_families_from_font_file(path):
    try:
        from fontTools.ttLib import TTCollection, TTFont
        font_path = Path(path)
        families = []
        if font_path.suffix.casefold() in (".ttc", ".otc"):
            with TTCollection(str(font_path), lazy=True) as coll:
                for font in coll.fonts:
                    for family in _family_names_from_name_table(font["name"]):
                        if family not in families:
                            families.append(family)
        else:
            with TTFont(str(font_path), lazy=True) as font:
                families.extend(_family_names_from_name_table(font["name"]))
        return families
    except Exception:
        return []

def font_family_from_font_file(path):
    families = font_families_from_font_file(path)
    return families[0] if families else None

def find_local_fonts(font_dirs, logger=None):
    index = {}
    seen = set()
    for directory in font_dirs:
        root = Path(directory)
        if not root.exists():
            if logger:
                logger(f"字体目录不存在，已跳过：{root}")
            continue
        try:
            for path in root.rglob("*"):
                if not path.is_file() or path.suffix.casefold() not in FONT_EXTS:
                    continue
                if any(part.casefold() == "deleted" for part in path.parts):
                    continue
                resolved = str(path.resolve())
                marker = os.path.normcase(resolved)
                if marker in seen:
                    continue
                seen.add(marker)
                for family in font_families_from_font_file(path):
                    key = normalize_name(family)
                    if key:
                        entry = (path.name, resolved)
                        index.setdefault(key, [])
                        if entry not in index[key]:
                            index[key].append(entry)
        except OSError as error:
            if logger:
                logger(f"无法完整读取字体目录 {root}：{error}")
    for entries in index.values():
        entries.sort(key=lambda entry: (entry[0].casefold(), entry[1].casefold()))
    return index

def _strip_weight(name):
    current = normalize_name(name)
    while True:
        updated = current
        for weight in WEIGHT_WORDS:
            if current.casefold().endswith(" " + weight.casefold()):
                updated = current[:-(len(weight) + 1)].strip()
                break
        if current == updated:
            return current
        current = updated

def _candidate_names(family):
    name = normalize_name(family)
    if not name:
        return []
    values = [name]
    suffixes = (" CN", " SC", " TC", " HK", " JP", " KR", " ExtraLight", " SemiBold", " ExtraBold", " Regular", " Italic", " Medium", " Light", " Heavy", " Thin", " Black", " Bold", " Normal", " Display", " Condensed", " UI", " L", " M", " B", " H", " R")
    cursor = 0
    while cursor < len(values) and cursor < 32:
        base = values[cursor]
        cursor += 1
        alias = CN_FONT_ALIASES.get(base.casefold())
        if alias and all(alias.casefold() != item.casefold() for item in values):
            values.append(alias)
        for suffix in suffixes:
            if base.casefold().endswith(suffix.casefold()):
                reduced = base[:-len(suffix)].strip()
                if reduced and all(reduced.casefold() != item.casefold() for item in values):
                    values.append(reduced)
        # Alibaba PuHuiTi names embed a numeric design weight before the style,
        # for example “2.0 65 Medium” and “3.0 45 Light”. The installed font
        # family in nameID 1 is the versioned family without that face suffix.
        match = re.match(r"^(.*?\b(?:2|3)\.0)\s+\d{2,3}(?:\s+(?:Thin|Light|Regular|Medium|SemiBold|Bold|ExtraBold|Heavy|Black))?$", base, re.I)
        if match:
            reduced = match.group(1).strip()
            if reduced and all(reduced.casefold() != item.casefold() for item in values):
                values.append(reduced)
        if re.search(r"\b(?:alibaba\s*)?puhuiti(?:\s+\d\.0)?\s+[lmbhr]$", base, re.I) or re.search(r"阿里巴巴普惠体(?:\s+[23]\.0)?\s+[lmbhr]$", base, re.I):
            reduced = re.sub(r"\s+[LMBHR]$", "", base, flags=re.I).strip()
            if reduced and all(reduced.casefold() != item.casefold() for item in values):
                values.append(reduced)
    return values

def matching_font_entries(family, local_index):
    indexed = {normalize_name(key).casefold(): entries for key, entries in local_index.items()}
    for candidate in _candidate_names(family):
        entries = indexed.get(candidate.casefold())
        if entries:
            return sorted(entries, key=lambda entry: (entry[0].casefold(), entry[1].casefold()))
    root = _strip_weight(family).casefold()
    if root:
        hits = [(key, entries) for key, entries in local_index.items()
                if normalize_name(key).casefold() == root or normalize_name(key).casefold().startswith(root + " ")]
        if hits:
            desired = next((weight for weight in WEIGHT_WORDS if normalize_name(family).casefold().endswith(" " + weight.casefold())), "")
            hits.sort(key=lambda item: (not bool(desired and item[0].casefold().endswith(" " + desired.casefold())), item[0].casefold()))
            return list(hits[0][1])
    return []

def match_local_font(family, local_index):
    entries = matching_font_entries(family, local_index)
    if not entries:
        return None
    direct = [entry for entry in entries if Path(entry[0]).suffix.casefold() in (".ttf", ".otf")]
    return sorted(direct or entries, key=lambda entry: (entry[0].casefold(), entry[1].casefold()))[0]

def _theme_fonts(presentation):
    result = {}
    try:
        from lxml import etree
        for part in presentation.part.package.iter_parts():
            if "theme" not in str(part.partname).casefold():
                continue
            root = etree.fromstring(part.blob)
            for role, tag in (("mj", "majorFont"), ("mn", "minorFont"),
                              ("ma", "majorFont"), ("mi", "minorFont")):
                nodes = root.xpath(".//*[local-name()=$tag]", tag=tag)
                if not nodes:
                    continue
                node = nodes[0]
                for script, child in (("lt", "latin"), ("ea", "ea"), ("cs", "cs")):
                    values = node.xpath("./*[local-name()=$tag]/@typeface", tag=child)
                    value = values[0] if values else ""
                    if script == "ea" and not value:
                        scripts = node.xpath("./*[local-name()='font']/@script")
                        faces = node.xpath("./*[local-name()='font']/@typeface")
                        choices = [face for scr, face in zip(scripts, faces) if face and scr.casefold().startswith(("hans", "hani"))]
                        value = choices[0] if choices else next((face for face in faces if face), "")
                    result["+" + role + "-" + script] = value
            break
    except Exception:
        pass
    return result

def _resolve_theme(name, theme_fonts):
    raw = str(name or "").strip()
    if raw.startswith("+"):
        return normalize_name(theme_fonts.get(raw.casefold(), ""))
    return normalize_name(raw)

def _iter_runs(shape):
    try:
        if shape.has_text_frame:
            for paragraph in shape.text_frame.paragraphs:
                yield from paragraph.runs
    except Exception:
        pass
    try:
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    for paragraph in cell.text_frame.paragraphs:
                        yield from paragraph.runs
    except Exception:
        pass
    try:
        if shape.has_chart:
            chart = shape.chart
            if chart.has_title and chart.chart_title.has_text_frame:
                for paragraph in chart.chart_title.text_frame.paragraphs:
                    yield from paragraph.runs
            for child in chart.shapes:
                try:
                    if child.has_text_frame:
                        for paragraph in child.text_frame.paragraphs:
                            yield from paragraph.runs
                except Exception:
                    pass
    except Exception:
        pass

def _children(shape):
    try:
        if int(shape.shape_type) == 6:
            return shape.group_shapes
    except Exception:
        pass
    return ()

def _text_scripts(text):
    scripts = set()
    for char in text:
        code = ord(char)
        if char.isspace() or unicodedata.category(char).startswith("M"):
            continue
        east_asian = (
            0x2E80 <= code <= 0x2FFF or 0x3000 <= code <= 0x303F or
            0x3040 <= code <= 0x30FF or 0x3100 <= code <= 0x312F or
            0x3130 <= code <= 0x318F or 0x31A0 <= code <= 0x31BF or
            0x31F0 <= code <= 0x31FF or 0x3400 <= code <= 0x4DBF or
            0x4E00 <= code <= 0x9FFF or 0xAC00 <= code <= 0xD7AF or
            0xF900 <= code <= 0xFAFF or 0xFE30 <= code <= 0xFE4F or
            0xFF00 <= code <= 0xFFEF or 0x20000 <= code <= 0x323AF
        )
        if east_asian:
            scripts.add("ea")
            continue
        bidi = unicodedata.bidirectional(char)
        if bidi in ("R", "AL", "AN") or (
            0x0590 <= code <= 0x08FF or 0x0900 <= code <= 0x0DFF or
            0x0E00 <= code <= 0x0E7F or 0x1000 <= code <= 0x109F or
            0x1780 <= code <= 0x17FF or 0xA800 <= code <= 0xA8FF
        ):
            scripts.add("cs")
            continue
        scripts.add("latin")
    return scripts or {"latin"}


def _run_font_names(run, theme_fonts):
    sources = []
    try:
        props = run._r.rPr
        if props is not None:
            sources.append(props)
        paragraph = run._r.getparent()
        paragraph_props = paragraph.find(qn("a:pPr")) if paragraph is not None else None
        paragraph_default = paragraph_props.find(qn("a:defRPr")) if paragraph_props is not None else None
        if paragraph_default is not None:
            sources.append(paragraph_default)
        body = paragraph.getparent() if paragraph is not None else None
        list_style = body.find(qn("a:lstStyle")) if body is not None and body.tag == qn("a:txBody") else None
        if list_style is not None:
            level_value = paragraph_props.get("lvl", "0") if paragraph_props is not None else "0"
            try:
                level = max(1, min(9, int(level_value) + 1))
            except (TypeError, ValueError):
                level = 1
            level_props = list_style.find(qn(f"a:lvl{level}pPr"))
            level_default = level_props.find(qn("a:defRPr")) if level_props is not None else None
            if level_default is not None:
                sources.append(level_default)
            list_default_props = list_style.find(qn("a:defPPr"))
            list_default = list_default_props.find(qn("a:defRPr")) if list_default_props is not None else None
            if list_default is not None:
                sources.append(list_default)
        shape_element = body
        while shape_element is not None and shape_element.tag not in (qn("p:sp"), qn("p:graphicFrame")):
            shape_element = shape_element.getparent()
        if shape_element is not None:
            shape_style = shape_element.find(qn("p:style"))
            font_ref = shape_style.find(qn("a:fontRef")) if shape_style is not None else None
            if font_ref is not None:
                style_index = font_ref.get("idx", "")
                role = "mj" if style_index.casefold() in ("1", "major") else "mn" if style_index.casefold() in ("2", "minor") else ""
                if role:
                    sources.append({"latin": "+" + role + "-lt", "ea": "+" + role + "-ea",
                                    "cs": "+" + role + "-cs"})
    except Exception:
        paragraph = None
    fallback = ""
    try:
        fallback = run.font.name or ""
    except Exception:
        pass
    try:
        text = run.text or ""
    except Exception:
        text = ""
    values = []
    for script in _text_scripts(text):
        name = ""
        for source in sources:
            element = source.get(script) if isinstance(source, dict) else source.find(qn("a:" + script))
            if isinstance(source, dict):
                candidate = element
            else:
                candidate = element.get("typeface") if element is not None else ""
            if candidate:
                name = candidate
                break
        if not name and script == "latin":
            name = fallback
        if name:
            values.append(_resolve_theme(name, theme_fonts))
    unique = []
    for value in values:
        key = value.casefold()
        if value and not key.startswith("+") and key not in PSEUDO_FONTS and all(key != item.casefold() for item in unique):
            unique.append(value)
    return unique

def extract_font_usage(pptx_path):
    presentation = Presentation(str(pptx_path))
    theme_fonts = _theme_fonts(presentation)
    usage = OrderedDict()
    for page, slide in enumerate(presentation.slides, 1):
        def visit(shapes):
            for shape in shapes:
                for run in _iter_runs(shape):
                    for family in _run_font_names(run, theme_fonts):
                        item = usage.setdefault(family, {"count": 0, "pages": []})
                        item["count"] += 1
                        if not item["pages"] or item["pages"][-1] != page:
                            item["pages"].append(page)
                children = _children(shape)
                if children:
                    visit(children)
        visit(slide.shapes)
    return usage

def extract_fonts_from_pptx(pptx_path):
    return OrderedDict((name, item["count"]) for name, item in extract_font_usage(pptx_path).items())

def _validate_url(url):
    parsed = urlsplit(url)
    if parsed.scheme.casefold() != "https" or not parsed.hostname:
        raise ValueError("字体下载链接必须使用 HTTPS")
    host = parsed.hostname.casefold().rstrip(".")
    if host in ("localhost", "localhost.localdomain") or host.endswith(".local"):
        raise ValueError("字体下载链接指向本机或局域网地址")
    try:
        address = ipaddress.ip_address(host)
        if not address.is_global:
            raise ValueError("字体下载链接指向非公网地址")
    except ValueError as error:
        if "非公网" in str(error):
            raise
    return url

def _request(method, url, attempts=3, **kwargs):
    last_error = None
    for attempt in range(attempts):
        try:
            _validate_url(url)
            response = requests.request(method, url, allow_redirects=False, **kwargs)
            for _ in range(6):
                if response.status_code not in (301, 302, 303, 307, 308):
                    break
                location = response.headers.get("Location")
                response.close()
                if not location:
                    break
                url = _validate_url(urljoin(url, location))
                response = requests.request(method, url, allow_redirects=False, **kwargs)
            if response.status_code in (301, 302, 303, 307, 308):
                response.close()
                raise ValueError("字体下载地址重定向次数过多")
            if response.status_code not in (429, 500, 502, 503, 504) or attempt + 1 == attempts:
                return response
            delay = response.headers.get("Retry-After", "")
            try:
                wait = min(8, max(0.5, float(delay))) if delay else 0.6 * 2 ** attempt
            except ValueError:
                wait = 0.6 * 2 ** attempt
            response.close()
            time.sleep(wait)
        except requests.RequestException as error:
            last_error = error
            if attempt + 1 == attempts:
                raise
            time.sleep(0.4 * 2 ** attempt)
    if last_error:
        raise last_error
    raise requests.RequestException("request failed")

def _zjt_find(name, logger=None):
    try:
        response = _request("GET", ZTJ_SEARCH.format(name=quote_plus(name)),
                            headers={"User-Agent": FONT_UA}, timeout=15)
        if response.status_code != 200:
            if logger:
                logger(f"字体家搜索返回 HTTP {response.status_code}")
            return None
        text = response.text
        if re.search(r"共\s*0\s*项", text):
            return None
        region = text.split("项内容", 1)[-1].split("el-pagination", 1)[0]
        query = re.sub(r"[\s\-_.]+", "", normalize_name(name)).casefold()
        candidates = []
        for match in re.finditer(r"<a\b([^>]*?)href\s*=\s*(['\"])(.*?)\2([^>]*)>(.*?)</a\s*>", region, re.I | re.S):
            item_id = re.search(r"/i/(\d+)\.html", html.unescape(match.group(3)), re.I)
            if not item_id:
                continue
            label = html.unescape(re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", match.group(5)))).strip()
            key = re.sub(r"[\s\-_.]+", "", label).casefold()
            if query and (query in key or key in query):
                candidates.append(item_id.group(1))
        if not candidates:
            return None
        page = ZTJ_DETAIL.format(id=candidates[0])
        try:
            result = _request("POST", ZTJ_CHECK, data={"itemId": candidates[0]},
                              headers={"User-Agent": FONT_UA, "Referer": page}, timeout=18)
            info = result.json() if result.status_code == 200 else {}
        except Exception as error:
            if logger:
                logger(f"字体家下载信息读取失败：{error}")
            info = {}
        raw = str(info.get("url", ""))
        if raw.startswith("//"):
            raw = "https:" + raw
        links = re.findall(r"https?://[^\s<>\"']+", raw)
        link_match = links[0].rstrip(".,，。") if links else ""
        code_match = re.search(r"提取码[:：]?\s*([A-Za-z0-9]+)", raw)
        code = code_match.group(1) if code_match else ""
        if link_match:
            suffix = Path(urlsplit(link_match).path).suffix.casefold()
            if suffix in FONT_EXTS or suffix == ".zip":
                return {"found": True, "site": "字体家", "page": page, "direct": link_match, "code": code}
            return {"found": True, "site": "字体家", "page": page, "link": link_match, "code": code}
        return {"found": True, "site": "字体家", "page": page,
                "note": str(info.get("message", "")).strip() or "详情页暂未提供可直接下载的字体文件"}
    except Exception as error:
        if logger:
            logger(f"字体家搜索暂不可用：{error}")
        return None

def _fns_find(name, logger=None):
    try:
        response = _request("GET", FNS_SEARCH.format(name=quote_plus(name)),
                            headers={"User-Agent": FONT_UA}, timeout=15)
        if response.status_code != 200:
            return None
        ids = re.findall(r"/font-(\d+)\.html", response.text, re.I)
        if not ids:
            return None
        return {"found": True, "site": "字体天下",
                "page": FNS_BASE + "/font-" + ids[0] + ".html",
                "note": "请在字体天下详情页查看授权和下载方式"}
    except Exception as error:
        if logger:
            logger(f"字体天下搜索暂不可用：{error}")
        return None

def _ttfont_find(name, logger=None):
    """Search 天天字体 first. It is public and does not require login to search.

    The public detail page may expose a purchase link instead of a file. We only
    return a direct file when the page itself contains a downloadable asset.
    """
    try:
        full_name = normalize_name(name)
        # 天天字体's search endpoint works best with a family query. Face names
        # such as “阿里巴巴普惠体 2.0 65 Medium” can return an empty page even
        # though the exact face appears in a family search result.
        family_name = re.sub(
            r"\s+(?:[23]\.0\s+)?\d{2,3}\s+(?:Thin|Light|Regular|Medium|SemiBold|Bold|ExtraBold|Heavy|Black)(?:\s+简)?$",
            "", full_name, flags=re.I,
        ).strip()
        if re.search(r"\s+[LMBHR]$", family_name, re.I):
            family_name = re.sub(r"\s+[LMBHR]$", "", family_name, flags=re.I).strip()
        queries = list(dict.fromkeys([family_name, full_name]))
        candidates = []
        seen = set()
        normalized_full = re.sub(r"[\s\-_.]+", "", full_name).casefold()
        searched_any = False
        for query_name in queries:
            if not query_name:
                continue
            response = _request(
                "GET", TTFONT_SEARCH.format(name=quote_plus(query_name)),
                headers={"User-Agent": FONT_UA}, timeout=(6, 8), attempts=1,
            )
            if response.status_code != 200:
                continue
            searched_any = True
            region = response.text
            pattern = r'<a\b[^>]*href=["\'](/font-details/\d+/)["\'][^>]*>(.*?)</a>'
            for match in re.finditer(pattern, region, re.I | re.S):
                detail_path = match.group(1)
                block = match.group(0)
                title_match = re.search(r'title=["\']([^"\']+)["\']', block, re.I)
                label = html.unescape(title_match.group(1) if title_match else "")
                if not label:
                    label = html.unescape(re.sub(r"<[^>]+>", " ", match.group(2)))
                label = re.sub(r"\s+", " ", label).strip()
                marker = (detail_path, label.casefold())
                if label and marker not in seen:
                    candidates.append((detail_path, label))
                    seen.add(marker)
            if candidates and any(
                normalized_full in re.sub(r"[\s\-_.]+", "", item[1]).casefold()
                for item in candidates
            ):
                break
        if not searched_any or not candidates:
            return None
        normalized_family = re.sub(r"[\s\-_.]+", "", family_name).casefold()
        matching = [item for item in candidates
                    if normalized_full and normalized_full in re.sub(r"[\s\-_.]+", "", item[1]).casefold()]
        if not matching:
            matching = [item for item in candidates
                        if normalized_family and normalized_family in re.sub(r"[\s\-_.]+", "", item[1]).casefold()]
        pool = matching or candidates
        detail_path, label = min(
            pool,
            key=lambda item: (len(re.sub(r"[\s\-_.]+", "", item[1])) -
                              len(normalized_full if normalized_full in re.sub(r"[\s\-_.]+", "", item[1]).casefold() else normalized_family),
                              item[1].casefold()),
        )
        page = TTFONT_BASE + detail_path
        return {"found": True, "site": "天天字体", "page": page,
                "note": f"已找到「{label}」详情页。搜索不会自动发起登录或点击下载"}
    except Exception as error:
        if logger:
            logger(f"天天字体搜索暂不可用：{error}")
        return None

def search_font_download(name, logger=None):
    result = _ttfont_find(name, logger)
    if result:
        return result
    result = _zjt_find(name, logger)
    if result:
        return result
    return _fns_find(name, logger) or {"found": False}

def _safe_filename(name, fallback="font"):
    value = Path(unquote(str(name or ""))).name
    value = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", value).strip(" .")
    return (value or fallback)[:180]

def _font_is_valid(path):
    return bool(font_families_from_font_file(path))

def _copy_limited(source, target, maximum):
    size = 0
    with open(target, "wb") as output:
        while True:
            chunk = source.read(1024 * 1024)
            if not chunk:
                break
            size += len(chunk)
            if size > maximum:
                raise ValueError("字体文件超过安全大小限制")
            output.write(chunk)

def _unique_path(folder, name, digest):
    base = Path(name)
    candidate = folder / base.name
    if not candidate.exists():
        return candidate
    try:
        if hashlib.sha256(candidate.read_bytes()).hexdigest() == digest:
            return candidate
    except OSError:
        pass
    candidate = folder / (base.stem + "-" + digest[:8] + base.suffix)
    index = 2
    while candidate.exists():
        candidate = folder / (base.stem + "-" + digest[:8] + f"-{index}" + base.suffix)
        index += 1
    return candidate

def _decode_zipname(name):
    try:
        if any(ord(char) > 127 for char in name):
            return name.encode("cp437").decode("gbk")
    except Exception:
        pass
    return name

def _unzip_fonts(zip_path, dest_dir):
    destination = Path(dest_dir)
    destination.mkdir(parents=True, exist_ok=True)
    result = []
    try:
        with zipfile.ZipFile(zip_path) as archive:
            files = [info for info in archive.infolist() if not info.is_dir()]
            if len(files) > MAX_ARCHIVE_FILES or sum(info.file_size for info in files) > MAX_ARCHIVE_EXPANDED_BYTES:
                raise ValueError("字体压缩包超过安全解压限制")
            for info in files:
                name = _decode_zipname(PurePosixPath(info.filename.replace("\\", "/")).name)
                suffix = Path(name).suffix.casefold()
                if suffix not in FONT_EXTS or info.file_size > MAX_DOWNLOAD_BYTES:
                    continue
                fd, temp = tempfile.mkstemp(prefix=".font-", suffix=suffix, dir=str(destination))
                os.close(fd)
                try:
                    with archive.open(info) as stream:
                        _copy_limited(stream, temp, MAX_DOWNLOAD_BYTES)
                    if not _font_is_valid(temp):
                        continue
                    digest = hashlib.sha256(Path(temp).read_bytes()).hexdigest()
                    target = _unique_path(destination, _safe_filename(name, "font" + suffix), digest)
                    os.replace(temp, target)
                    result.append(str(target))
                finally:
                    if os.path.exists(temp):
                        os.unlink(temp)
    except Exception:
        return []
    return list(dict.fromkeys(result))

def download_font_file(url, dest_dir, logger=None):
    folder = Path(dest_dir)
    folder.mkdir(parents=True, exist_ok=True)
    temp = None
    try:
        if url.startswith("//"):
            url = "https:" + url
        response = _request("GET", url, headers={"User-Agent": FONT_UA},
                            stream=True, timeout=(15, 45))
        response.raise_for_status()
        fd, temp = tempfile.mkstemp(prefix=".download-", dir=str(folder))
        os.close(fd)
        size = 0
        digest = hashlib.sha256()
        with open(temp, "wb") as output:
            for chunk in response.iter_content(256 * 1024):
                if not chunk:
                    continue
                size += len(chunk)
                if size > MAX_DOWNLOAD_BYTES:
                    raise ValueError("下载文件超过 200 MB 安全限制")
                digest.update(chunk)
                output.write(chunk)
        if size < 4:
            raise ValueError("下载内容为空或不完整")
        with open(temp, "rb") as stream:
            signature = stream.read(4)
        response_url = getattr(response, "url", "") or url
        filename = _safe_filename(Path(urlsplit(response_url).path).name, "")
        if signature.startswith((b"PK\x03\x04", b"PK\x05\x06")):
            zip_name = filename if filename.casefold().endswith(".zip") else "font-download.zip"
            temp_zip = _unique_path(folder, zip_name, digest.hexdigest())
            os.replace(temp, temp_zip)
            temp = None
            files = _unzip_fonts(temp_zip, folder)
            try:
                temp_zip.unlink()
            except OSError:
                pass
            if not files:
                raise ValueError("压缩包里没有可验证的字体文件")
            return files
        if signature in (b"wOFF", b"wOF2"):
            raise ValueError("站点返回网页字体格式，无法作为 Windows 安装字体")
        if not _font_is_valid(temp):
            raise ValueError("下载内容不是有效的 TrueType/OpenType 字体")
        suffix = Path(filename).suffix.casefold()
        families = font_families_from_font_file(temp)
        if suffix not in FONT_EXTS:
            suffix = ".ttc" if signature == b"ttcf" else ".otf" if signature == b"OTTO" else ".ttf"
            filename = re.sub(r"[^\w\-\u3400-\u9fff]+", "_", families[0]) + suffix
        final = _unique_path(folder, _safe_filename(filename), digest.hexdigest())
        os.replace(temp, final)
        temp = None
        return [str(final)]
    except Exception as error:
        if logger:
            logger(f"下载未完成：{error}")
        return []
    finally:
        if temp and os.path.exists(temp):
            try:
                os.unlink(temp)
            except OSError:
                pass

INSTALLER_BAT = r"""@echo off
chcp 65001 >nul
setlocal
title PPT 字体安装
set "HERE=%~dp0"
set "SRC=%HERE%fonts"
set "DST=%LOCALAPPDATA%\Microsoft\Windows\Fonts"
if not exist "%SRC%" (
  echo 找不到 fonts 文件夹，请完整解压字体包。
  pause
  exit /b 1
)
if not exist "%DST%" mkdir "%DST%"
set "CNT=0"
set "ERR=0"
for %%F in ("%SRC%\*.ttf" "%SRC%\*.ttc" "%SRC%\*.otf" "%SRC%\*.otc") do call :install "%%~fF" "%%~nxF"
echo.
echo 安装成功：%CNT% 个字体文件
if not "%ERR%"=="0" echo 安装失败：%ERR% 个文件，请检查权限或占用。
if "%CNT%"=="0" echo 本包没有可安装字体，请查看 font_report.json。
echo 关闭并重新打开 PowerPoint 或 Word 后再检查字体。
pause
exit /b

:install
if not exist "%~1" exit /b
copy /y "%~1" "%DST%\%~2" >nul
if errorlevel 1 goto copy_failed
reg add "HKCU\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts" /v "%~2" /t REG_SZ /d "%DST%\%~2" /f >nul
if errorlevel 1 goto register_failed
set /a CNT+=1
exit /b

:copy_failed
set /a ERR+=1
exit /b

:register_failed
del /q "%DST%\%~2" >nul 2>nul
set /a ERR+=1
exit /b
"""

README_TXT = """PPT 字体包使用说明
===================

1. 完整解压 ZIP 文件。
2. 双击「安装字体.bat」，按提示安装到当前 Windows 用户。
3. 关闭并重新打开 PowerPoint 或 Word。

无需管理员权限。

字体文件再分发权取决于每种字体的许可证。发送字体包前请检查授权条款。

如有问题，请先查看 font_report.json。
"""

def write_install_bat(out_dir):
    folder = Path(out_dir)
    folder.mkdir(parents=True, exist_ok=True)
    bat = folder / "安装字体.bat"
    bat.write_bytes(INSTALLER_BAT.replace("\n", "\r\n").encode("utf-8"))
    readme = folder / "使用说明.txt"
    readme.write_text(README_TXT, encoding="utf-8")
    return bat, readme

def _write_json_atomic(path, payload):
    target = Path(path)
    temp = target.with_name(target.name + ".tmp")
    temp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(temp, target)

def build_package(pptx_path, usage, local_index, out_dir, logger=None, progress=None):
    pptx_path = Path(pptx_path).resolve()
    out = Path(out_dir).resolve()
    out.mkdir(parents=True, exist_ok=True)
    # A fixed staging directory avoids Windows policy/ACL quirks that can
    # reject child creation below tempfile.mkdtemp() directories.
    stage = out / ".font-stage"
    shutil.rmtree(stage, ignore_errors=True)
    stage.mkdir(parents=True, exist_ok=True)
    staged_fonts = stage / "fonts"
    staged_fonts.mkdir()
    report = {"schema_version": 2, "pptx": str(pptx_path), "used_fonts": [],
              "from_local": [], "not_found": [], "errors": [], "install_bat": "安装字体.bat"}
    names = set()
    copied = {}
    try:
        total = len(usage)
        for number, (family, detail) in enumerate(usage.items(), 1):
            pages = sorted(set(detail.get("pages", [])))
            count = int(detail.get("count", 0))
            report["used_fonts"].append({"name": family, "count": count, "pages": pages})
            matched = []
            errors = []
            for filename, source in matching_font_entries(family, local_index):
                try:
                    data = Path(source).read_bytes()
                    digest = hashlib.sha256(data).hexdigest()
                    if digest in copied:
                        target_name = copied[digest]
                    else:
                        target_name = Path(filename).name
                        if target_name.casefold() in names:
                            base = Path(target_name)
                            target_name = base.stem + "-" + digest[:8] + base.suffix
                        names.add(target_name.casefold())
                        shutil.copy2(source, staged_fonts / target_name)
                        copied[digest] = target_name
                    if target_name not in matched:
                        matched.append(target_name)
                except OSError as error:
                    errors.append(f"{source}: {error}")
            if matched:
                report["from_local"].append({"name": family, "count": count, "pages": pages,
                                             "files": matched, "source": "本机字体库"})
            else:
                report["not_found"].append({"name": family, "count": count, "pages": pages})
            report["errors"].extend(errors)
            if progress:
                progress(number, total, family)
        bat = stage / "安装字体.bat"
        bat.write_bytes(INSTALLER_BAT.replace("\n", "\r\n").encode("utf-8"))
        readme = stage / "使用说明.txt"
        readme.write_text(README_TXT, encoding="utf-8")
        report["font_files"] = sorted((file.name for file in staged_fonts.iterdir() if file.is_file()), key=str.casefold)
        staged_report = stage / "font_report.json"
        staged_report.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        zip_path = out / f"{pptx_path.stem}_font_package.zip"
        temp_zip = stage / zip_path.name
        with zipfile.ZipFile(temp_zip, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as archive:
            for file in sorted(staged_fonts.iterdir(), key=lambda item: item.name.casefold()):
                if file.is_file():
                    archive.write(file, f"fonts/{file.name}")
            for file in (bat, readme, staged_report):
                archive.write(file, "font_report.json" if file == staged_report else file.name)
        with zipfile.ZipFile(temp_zip) as archive:
            if archive.testzip() is not None:
                raise zipfile.BadZipFile("新生成的压缩包校验失败")
        report_path = out / "font_report.json"
        _write_json_atomic(report_path, report)
        fonts = out / "fonts"
        previous = out / ".fonts-previous"
        if previous.exists():
            shutil.rmtree(previous, ignore_errors=True)
        if fonts.exists():
            os.replace(fonts, previous)
        try:
            os.replace(staged_fonts, fonts)
            os.replace(bat, out / bat.name)
            os.replace(readme, out / readme.name)
            os.replace(temp_zip, zip_path)
        except Exception:
            if fonts.exists():
                shutil.rmtree(fonts, ignore_errors=True)
            if previous.exists():
                os.replace(previous, fonts)
            raise
        if previous.exists():
            shutil.rmtree(previous, ignore_errors=True)
        if logger:
            logger(f"打包完成：{zip_path}")
        return {"zip": str(zip_path), "report_path": str(report_path), "report": report}
    finally:
        shutil.rmtree(stage, ignore_errors=True)

def load_local_index(path):
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    if not isinstance(data, dict):
        raise ValueError("字体缓存格式无效")
    result = {}
    for name, entries in data.items():
        if not isinstance(name, str) or not isinstance(entries, list):
            continue
        valid = [(str(item[0]), str(item[1])) for item in entries
                 if isinstance(item, (list, tuple)) and len(item) == 2
                 and Path(str(item[0])).suffix.casefold() in FONT_EXTS]
        if valid:
            result[normalize_name(name)] = valid
    return result

def save_local_index(index, path):
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    _write_json_atomic(target, {key: list(value) for key, value in index.items()})
