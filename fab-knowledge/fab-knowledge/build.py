#!/usr/bin/env python3
"""data/ 폴더의 엑셀·메일(.eml)을 읽어 docs/ 에 HTML 페이지를 만든다.

- 파이썬 3.8 이상이면 되고, 추가 패키지 설치가 필요 없다.
- data/ 아래의 폴더 1개 = 이슈 1건. 같은 폴더에 넣은 파일은 자동으로 연결된다.
- docs/ 는 매번 새로 만들어지므로 직접 수정하지 않는다.
"""
import datetime as dt
import email
import email.header
import email.utils
import html
import posixpath
import re
import shutil
import sys
import zipfile
import xml.etree.ElementTree as ET
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import quote

# ── 설정 ────────────────────────────────────────────────
SITE_TITLE = "Fab 지식 노트"
PROCESS_ORDER = ["Photo", "Etch", "Diffusion", "Implant", "Deposition", "CMP", "Metal", "Clean", "Test"]
PUBLISH_ORIGINAL_EXCEL = True   # 페이지에서 원본 엑셀 내려받기 허용
PUBLISH_ORIGINAL_MAIL = False   # 원본 메일에는 주소·수신자가 그대로 있어 기본은 끔
# ───────────────────────────────────────────────────────

ROOT = Path(__file__).resolve().parent
DATA, DOCS = ROOT / "data", ROOT / "docs"

META = ["제목", "발생일", "공정", "장비", "불량유형", "상태"]
WEB_IMAGES = {".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp"}
ACTIVE_EXT = {".html", ".htm", ".xhtml", ".shtml", ".svg", ".js", ".mjs", ".xml", ".mht", ".mhtml"}

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def q(ns, tag):
    return "{%s}%s" % (ns, tag)


# ── 엑셀 읽기 ───────────────────────────────────────────
class ReadError(Exception):
    pass


def rels_of(z, part):
    name = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
    if name not in z.namelist():
        return {}
    out = {}
    for r in ET.fromstring(z.read(name)):
        if r.get("TargetMode") == "External":
            continue
        t = r.get("Target")
        t = t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join(posixpath.dirname(part), t))
        out[r.get("Id")] = (r.get("Type", ""), t)
    return out


def rich_text(el):
    parts = [t.text or "" for t in el.findall(q(NS_MAIN, "t"))]
    parts += [t.text or "" for t in el.findall(q(NS_MAIN, "r") + "/" + q(NS_MAIN, "t"))]
    # 엑셀이 줄바꿈 등을 _x000D_ 처럼 저장하는 경우를 되돌린다.
    text = re.sub(r"_x([0-9A-Fa-f]{4})_", lambda m: chr(int(m.group(1), 16)), "".join(parts))
    return text.replace("\r\n", "\n").replace("\r", "")


def style_formats(z):
    """셀 스타일 번호 → 'date' / 'percent' / None"""
    if "xl/styles.xml" not in z.namelist():
        return []
    root = ET.fromstring(z.read("xl/styles.xml"))
    custom = {int(n.get("numFmtId")): n.get("formatCode", "") for n in root.iter(q(NS_MAIN, "numFmt"))}
    kinds = []
    xfs = root.find(q(NS_MAIN, "cellXfs"))
    for xf in (xfs if xfs is not None else []):
        i = int(xf.get("numFmtId", 0))
        code = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.', "", custom.get(i, ""))
        if i in range(14, 23) or i in range(27, 37) or i in range(45, 48) or i in range(50, 59) \
                or re.search(r"[ymdhs]", code, re.I):
            kinds.append("date")
        elif i in (9, 10) or "%" in code:
            kinds.append("percent")
        else:
            kinds.append(None)
    return kinds


def number_text(value, kind, base):
    n = float(value)
    if kind == "date" and 0 <= n < 2958466:
        d = base + dt.timedelta(days=n, microseconds=500)
        if n < 1:
            return d.strftime("%H:%M")
        return d.strftime("%Y-%m-%d %H:%M" if n % 1 else "%Y-%m-%d")
    if kind == "percent":
        return "%.10g%%" % (n * 100)
    return "%.10g" % n


def cell_position(ref):
    m = re.match(r"([A-Z]+)(\d+)$", ref)
    col = 0
    for ch in m.group(1):
        col = col * 26 + ord(ch) - 64
    return int(m.group(2)) - 1, col - 1


def anchor_row(anchor, height_of):
    """그림이 들어갈 행. 윗줄에 살짝 걸친 그림은 아랫줄(최대 20pt 여유)로 본다."""
    start = anchor.find(q(NS_XDR, "from"))
    if start is None:
        return 0, 0
    row = int(start.findtext(q(NS_XDR, "row"), "0"))
    col = int(start.findtext(q(NS_XDR, "col"), "0"))
    offset = int(start.findtext(q(NS_XDR, "rowOff"), "0")) / 12700  # EMU → pt
    end, ext = anchor.find(q(NS_XDR, "to")), anchor.find(q(NS_XDR, "ext"))
    size = 0
    if end is not None:
        last = int(end.findtext(q(NS_XDR, "row"), "0"))
        size = sum(height_of(r) for r in range(row, last)) + int(end.findtext(q(NS_XDR, "rowOff"), "0")) / 12700 - offset
    elif ext is not None:
        size = int(ext.get("cy", 0)) / 12700
    y = offset + min(max(size, 0) / 2, 20)
    while y >= height_of(row):
        y -= height_of(row)
        row += 1
    return row, col


def read_drawing(z, part, sheet, height_of):
    rels = rels_of(z, part)
    root = ET.fromstring(z.read(part))
    seen = set()
    anchors = [e for e in root.iter() if e.tag in (q(NS_XDR, "twoCellAnchor"), q(NS_XDR, "oneCellAnchor"),
                                                    q(NS_XDR, "absoluteAnchor"))]
    for a in anchors:
        row, col = anchor_row(a, height_of)
        for blip in a.iter(q(NS_A, "blip")):
            rid = blip.get(q(NS_REL, "embed"))
            if rid in rels and rels[rid][1] in z.namelist() and (row, col, rid) not in seen:
                seen.add((row, col, rid))
                target = rels[rid][1]
                sheet["images"].append((row, col, z.read(target), posixpath.splitext(target)[1].lower()))
        # 도형·텍스트 상자 안의 글자
        for sp in a.iter(q(NS_XDR, "sp")):
            lines = ["".join(t.text or "" for t in p.iter(q(NS_A, "t"))) for p in sp.iter(q(NS_A, "p"))]
            text = "\n".join(x for x in lines if x.strip())
            if text and (row, col, text) not in seen:
                seen.add((row, col, text))
                sheet["boxes"].append((row, col, text))


def read_xlsx(path):
    try:
        z = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        raise ReadError("엑셀(.xlsx)로 열 수 없음 — 문서보안(DRM)·암호가 걸렸거나 구형식(.xls)일 수 있음")
    with z:
        names = z.namelist()
        shared = []
        if "xl/sharedStrings.xml" in names:
            shared = [rich_text(si) for si in ET.fromstring(z.read("xl/sharedStrings.xml"))]
        kinds = style_formats(z)
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        pr = wb.find(q(NS_MAIN, "workbookPr"))
        is1904 = pr is not None and pr.get("date1904") in ("1", "true")
        base = dt.datetime(1904, 1, 1) if is1904 else dt.datetime(1899, 12, 30)
        wb_rels = rels_of(z, "xl/workbook.xml")
        sheets = []
        for s in wb.iter(q(NS_MAIN, "sheet")):
            part = wb_rels[s.get(q(NS_REL, "id"))][1]
            sheet = {"name": s.get("name"), "cells": {}, "images": [], "boxes": [],
                     "hidden": s.get("state", "visible") != "visible"}
            if sheet["hidden"]:
                continue
            root = ET.fromstring(z.read(part))
            for c in root.iter(q(NS_MAIN, "c")):
                ref, t = c.get("r"), c.get("t", "n")
                if not ref:
                    continue
                v = c.findtext(q(NS_MAIN, "v"))
                if t == "inlineStr":
                    inline = c.find(q(NS_MAIN, "is"))
                    text = rich_text(inline) if inline is not None else ""
                elif v is None:
                    continue
                elif t == "s":
                    text = shared[int(v)]
                elif t == "b":
                    text = "TRUE" if v == "1" else "FALSE"
                elif t == "n":
                    style = int(c.get("s", 0))
                    text = number_text(v, kinds[style] if style < len(kinds) else None, base)
                else:
                    text = v
                if text.strip():
                    sheet["cells"][cell_position(ref)] = text.strip()
            heights = {int(r.get("r")) - 1: float(r.get("ht")) for r in root.iter(q(NS_MAIN, "row"))
                       if r.get("r") and r.get("ht")}
            fmt = root.find(q(NS_MAIN, "sheetFormatPr"))
            default = float(fmt.get("defaultRowHeight", 15)) if fmt is not None else 15.0
            default = default or 15.0

            def height_of(row, heights=heights, default=default):
                return heights.get(row, default)

            for rtype, target in rels_of(z, part).values():
                if rtype.endswith("/drawing") and target in names:
                    read_drawing(z, target, sheet, height_of)
            sheets.append(sheet)
        # '셀에 배치'한 그림은 구조가 달라 읽지 못한다.
        in_cell = any(n.startswith("xl/richData/") or n == "xl/cellimages.xml" for n in names)
        return sheets, in_cell


def is_template(sheet):
    labels = {v for (r, c), v in sheet["cells"].items() if c == 0}
    return "제목" in labels and "공정" in labels


def parse_template(sheet):
    cells = sheet["cells"]
    meta, sections = {}, []
    current = None
    for row in sorted({r for r, c in cells}):
        label = cells.get((row, 0))
        rest = [cells[k] for k in sorted(k for k in cells if k[0] == row and k[1] > 0)]
        if label in META:
            meta[label] = cells.get((row, 1), "")
            current = None
            continue
        if label:
            current = {"title": label, "row": row, "text": [], "images": []}
            sections.append(current)
        if current and rest:
            current["text"].append("  ".join(rest))

    others = {"title": "기타", "row": -1, "text": [], "images": []}

    def section_at(row):
        found = others
        for s in sections:
            if s["row"] <= row:
                found = s
        return found

    for row, col, data, ext in sorted(sheet["images"], key=lambda x: x[:2]):
        section_at(row)["images"].append((data, ext))
    for row, col, text in sorted(sheet["boxes"]):
        section_at(row)["text"].append("[텍스트 상자] " + text)
    if others["images"] or others["text"]:
        sections.append(others)
    return meta, [s for s in sections if s["text"] or s["images"]]


# ── 메일 읽기 ───────────────────────────────────────────
def decode_bytes(data, charset):
    cs = (charset or "").lower()
    if cs in ("ks_c_5601-1987", "ks_c_5601_1987", "ksc5601", "euc-kr", "euckr"):
        cs = "cp949"
    for candidate in (cs, "utf-8", "cp949"):
        if candidate and candidate != "unknown-8bit":
            try:
                return data.decode(candidate)
            except (LookupError, UnicodeDecodeError):
                pass
    return data.decode("utf-8", "replace")


def header_text(value):
    if value is None:
        return ""
    out = []
    for part, cs in email.header.decode_header(value):
        out.append(decode_bytes(part, cs) if isinstance(part, bytes) else part)
    return "".join(out).replace("\r", "").replace("\n", " ").strip()


def people(msg, field):
    """메일 주소는 빼고 이름만 남긴다."""
    text = ", ".join(header_text(v) for v in msg.get_all(field, []))
    names = []
    for name, addr in email.utils.getaddresses([text]):
        label = name or addr.split("@")[0]
        if label:
            names.append(label)
    return ", ".join(names)


def hide_addresses(text):
    return re.sub(r"[\w.+-]+@[\w-]+(\.[\w-]+)+", "(메일주소)", text)


class HtmlToText(HTMLParser):
    def __init__(self):
        super().__init__()
        self.out, self.skip = [], 0

    def handle_starttag(self, tag, attrs):
        if tag in ("script", "style", "title"):
            self.skip += 1
        elif tag in ("br", "p", "div", "tr", "li", "table"):
            self.out.append("\n")
        elif tag in ("td", "th"):
            self.out.append("\t")

    def handle_endtag(self, tag):
        if tag in ("script", "style", "title"):
            self.skip = max(0, self.skip - 1)

    def handle_data(self, data):
        if not self.skip:
            self.out.append(data)


def read_eml(path):
    msg = email.message_from_bytes(path.read_bytes())
    if not (msg["Subject"] or msg["From"] or msg["Date"]):
        raise ReadError("메일(.eml)로 열 수 없음 — 문서보안(DRM)이 걸렸거나 메일 파일이 아닐 수 있음")
    plain, rich, files = [], [], []
    for part in msg.walk():
        if part.is_multipart():
            continue
        name = header_text(part.get_filename())
        ctype = part.get_content_type()
        data = part.get_payload(decode=True) or b""
        if not name and ctype in ("text/plain", "text/html"):
            (plain if ctype == "text/plain" else rich).append(decode_bytes(data, part.get_content_charset()))
        elif data:
            ext = "." + ctype.split("/")[-1] if ctype.startswith("image/") else ".dat"
            files.append((name or "inline%d%s" % (len(files) + 1, ext), data))
    body = "\n".join(plain)
    if not body.strip() and rich:
        parser = HtmlToText()
        parser.feed("\n".join(rich))
        body = "".join(parser.out)
    body = re.sub(r"\n\s*\n\s*(\n\s*)+", "\n\n", body.replace("\r", "")).strip()
    date = header_text(msg["Date"])
    try:
        date = email.utils.parsedate_to_datetime(date).strftime("%Y-%m-%d %H:%M")
    except (TypeError, ValueError, IndexError):
        pass
    return {"subject": header_text(msg["Subject"]) or "(제목 없음)", "date": date,
            "from": people(msg, "From"), "to": people(msg, "To"),
            "body": hide_addresses(body), "files": files}


# ── HTML 만들기 ─────────────────────────────────────────
def esc(text):
    return html.escape(str(text), quote=True)


def safe_name(name, used):
    name = posixpath.basename(name.replace("\\", "/"))
    name = re.sub(r'[<>:"|?*#%\x00-\x1f]', "_", name).strip(" .") or "file"
    stem, ext = posixpath.splitext(name)
    ext = ext[:10]
    if ext.lower() in ACTIVE_EXT:
        ext += ".download"
    stem = stem[:60]
    candidate, n = stem + ext, 2
    while candidate.lower() in used:
        candidate, n = "%s_%d%s" % (stem, n, ext), n + 1
    used.add(candidate.lower())
    return candidate


class Issue:
    def __init__(self, folder):
        self.folder, self.slug = folder, folder.name
        self.meta, self.sections, self.tables, self.mails = {}, [], [], []
        self.photos, self.downloads, self.warnings = [], [], []
        self.used = set()
        self.out = DOCS / "files" / self.slug

    def save(self, name, data):
        self.out.mkdir(parents=True, exist_ok=True)
        name = safe_name(name, self.used)
        (self.out / name).write_bytes(data)
        return "../files/%s/%s" % (quote(self.slug), quote(name)), name

    def image(self, data, ext):
        url, name = self.save("img%s" % ext, data)
        if ext in WEB_IMAGES:
            return '<a href="%s" target="_blank"><img src="%s" alt="첨부 사진"></a>' % (url, url)
        self.warnings.append("브라우저에서 볼 수 없는 그림 형식(%s) — 내려받기로만 제공" % ext)
        return '<a class="file" href="%s" download>%s</a>' % (url, esc(name))

    def load(self):
        files = sorted(p for p in self.folder.rglob("*") if p.is_file() and not p.name.startswith(("~$", ".")))
        for path in files:
            ext = path.suffix.lower()
            try:
                if ext in (".xlsx", ".xlsm"):
                    self.load_excel(path)
                elif ext == ".eml":
                    self.load_mail(path)
                elif ext in WEB_IMAGES:
                    self.photos.append(self.image(path.read_bytes(), ext))
                else:
                    if ext in (".xls", ".msg"):
                        self.warnings.append("%s: %s 형식은 내용 표시 불가 (.xlsx / .eml 로 저장해 주세요)" % (path.name, ext))
                    if ext != ".msg" or PUBLISH_ORIGINAL_MAIL:
                        self.downloads.append(self.save(path.name, path.read_bytes()))
            except Exception as e:  # 파일 하나가 잘못돼도 나머지는 계속 만든다
                self.warnings.append("%s: %s" % (path.name, e if isinstance(e, ReadError) else repr(e)))

    def load_excel(self, path):
        sheets, in_cell = read_xlsx(path)
        if in_cell:
            self.warnings.append("%s: '셀에 배치'한 그림은 표시되지 않음 → 그림을 '셀 위에 배치'로 바꿔 주세요" % path.name)
        for sheet in sheets:
            if sheet["name"] == "작성법":
                continue
            if is_template(sheet) and not self.meta:
                self.meta, self.sections = parse_template(sheet)
            elif sheet["cells"] or sheet["images"] or sheet["boxes"]:
                self.tables.append(self.table(path, sheet))
        if PUBLISH_ORIGINAL_EXCEL:
            self.downloads.append(self.save(path.name, path.read_bytes()))

    def table(self, path, sheet):
        """양식이 아닌 엑셀(기존 파일 등)은 표와 사진 그대로 보여준다."""
        cells = sheet["cells"]
        out = ["<section><h2>%s · %s</h2>" % (esc(path.name), esc(sheet["name"]))]
        if cells:
            rows = sorted({r for r, c in cells})
            cols = sorted({c for r, c in cells})
            if len(rows) > 300 or len(cols) > 30:
                self.warnings.append("%s: 표가 커서 앞부분(300행·30열)만 표시" % path.name)
            out.append('<div class="scroll"><table>')
            for r in rows[:300]:
                out.append("<tr>%s</tr>" % "".join("<td>%s</td>" % esc(cells.get((r, c), "")) for c in cols[:30]))
            out.append("</table></div>")
        out += ["<p>%s</p>" % esc(t) for _, _, t in sorted(sheet["boxes"])]
        imgs = "".join(self.image(d, e) for _, _, d, e in sorted(sheet["images"], key=lambda x: x[:2]))
        if imgs:
            out.append('<div class="photos">%s</div>' % imgs)
        out.append("</section>")
        return "".join(out)

    def load_mail(self, path):
        m = read_eml(path)
        links = []
        for name, data in m["files"]:
            url, saved = self.save(name, data)
            if Path(saved).suffix.lower() in WEB_IMAGES:
                links.append('<a href="%s" target="_blank"><img src="%s" alt="%s"></a>' % (url, url, esc(saved)))
            else:
                links.append('<a class="file" href="%s" download>%s</a>' % (url, esc(saved)))
        if PUBLISH_ORIGINAL_MAIL:
            url, saved = self.save(path.name, path.read_bytes())
            links.append('<a class="file" href="%s" download>원본 메일</a>' % url)
        m["links"] = "".join(links)
        self.mails.append(m)

    @property
    def title(self):
        return self.meta.get("제목") or self.slug.replace("_", " ")

    @property
    def process(self):
        value = self.meta.get("공정", "").strip()
        return next((p for p in PROCESS_ORDER if p.lower() == value.lower()), value or "미분류")

    def search_text(self):
        parts = [self.slug] + list(self.meta.values())
        for s in self.sections:
            parts += [s["title"]] + s["text"]
        for m in self.mails:
            parts += [m["subject"], m["from"], m["body"]]
        parts += [re.sub(r"<[^>]+>", " ", t) for t in self.tables]
        return " ".join(parts).lower()

    def page(self):
        body = ['<p><a href="../index.html">← 목록</a></p><h1>%s</h1><dl>' % esc(self.title)]
        for key in META[1:]:
            body.append("<div><dt>%s</dt><dd>%s</dd></div>" % (key, esc(self.meta.get(key) or "-")))
        body.append("</dl>")
        if self.warnings:
            body.append('<div class="warn">%s</div>' % "<br>".join(esc(w) for w in self.warnings))
        for s in self.sections:
            body.append("<section><h2>%s</h2>" % esc(s["title"]))
            if s["text"]:
                body.append('<p class="text">%s</p>' % esc("\n".join(s["text"])))
            if s["images"]:
                body.append('<div class="photos">%s</div>' % "".join(self.image(d, e) for d, e in s["images"]))
            body.append("</section>")
        if self.photos:
            body.append('<section><h2>사진</h2><div class="photos">%s</div></section>' % "".join(self.photos))
        body += self.tables
        if self.mails:
            body.append("<section><h2>관련 메일</h2>")
            for m in sorted(self.mails, key=lambda m: m["date"]):
                body.append('<details><summary>%s <small>%s · %s</small></summary><p><small>받는 사람: %s</small></p>'
                            '<p class="text">%s</p><div class="photos">%s</div></details>'
                            % (esc(m["subject"]), esc(m["date"]), esc(m["from"]), esc(m["to"]),
                               esc(m["body"]), m["links"]))
            body.append("</section>")
        if self.downloads:
            body.append("<section><h2>파일</h2>%s</section>" % "".join(
                '<a class="file" href="%s" download>%s</a>' % (url, esc(name)) for url, name in self.downloads))
        return layout(self.title, "".join(body))


CSS = """
body{margin:0;background:#f5f6f8;color:#1c2330;font:15px/1.6 "Malgun Gothic","Noto Sans CJK KR",sans-serif}
main{max-width:980px;margin:0 auto;padding:24px 16px 60px}
a{color:#1f5fbf} h1{margin:8px 0 16px} h2{font-size:17px;margin:0 0 8px}
section,details{background:#fff;border:1px solid #dde1e8;border-radius:8px;padding:14px 18px;margin:12px 0}
details{padding:10px 14px} summary{cursor:pointer;font-weight:bold} small{color:#667085;font-weight:normal}
dl{display:flex;flex-wrap:wrap;gap:8px;margin:0}
dl div{background:#fff;border:1px solid #dde1e8;border-radius:8px;padding:6px 14px}
dt{font-size:12px;color:#667085} dd{margin:0;font-weight:bold}
.text{white-space:pre-wrap;overflow-wrap:anywhere;margin:0 0 8px}
.photos{display:flex;flex-wrap:wrap;gap:10px;align-items:flex-start}
.photos img{max-width:100%;max-height:320px;border:1px solid #dde1e8;border-radius:6px}
.file{display:inline-block;margin:0 8px 8px 0;padding:5px 12px;border:1px solid #b9c2d0;border-radius:6px;text-decoration:none}
.warn{background:#fff4d6;border:1px solid #e8c46a;border-radius:8px;padding:10px 14px;margin:12px 0}
.scroll{overflow-x:auto} table{border-collapse:collapse;width:100%;background:#fff}
th,td{border:1px solid #dde1e8;padding:7px 10px;text-align:left;vertical-align:top}
th{background:#eef1f6}
.chips{display:flex;flex-wrap:wrap;gap:8px;margin:12px 0}
button,input,select{font:inherit;padding:6px 12px;border:1px solid #b9c2d0;border-radius:6px;background:#fff;color:inherit}
button[aria-pressed=true]{background:#1f5fbf;border-color:#1f5fbf;color:#fff}
.filters{display:flex;flex-wrap:wrap;gap:8px;margin-bottom:12px} .filters input{flex:1;min-width:200px}
"""

SCRIPT = """
var proc="",rows=document.querySelectorAll("tbody tr"),
    box=document.getElementById("q"),state=document.getElementById("state");
function apply(){
  var words=box.value.toLowerCase().split(/\\s+/),n=0;
  rows.forEach(function(r){
    var ok=(!proc||r.dataset.process===proc)&&(!state.value||r.dataset.state===state.value)
      &&words.every(function(w){return r.dataset.text.indexOf(w)>=0;});
    r.hidden=!ok; if(ok)n++;
  });
  document.getElementById("count").textContent=n+"건";
}
document.querySelectorAll(".chips button").forEach(function(b){
  b.onclick=function(){
    proc=b.dataset.process;
    document.querySelectorAll(".chips button").forEach(function(x){x.setAttribute("aria-pressed",x===b);});
    apply();
  };
});
box.oninput=apply; state.onchange=apply; apply();
"""


def layout(title, body):
    return ('<!doctype html><html lang="ko"><head><meta charset="utf-8">'
            '<meta name="viewport" content="width=device-width,initial-scale=1"><title>%s</title>'
            "<style>%s</style></head><body><main>%s</main></body></html>" % (esc(title), CSS, body))


def index_page(issues):
    found = [i.process for i in issues]
    processes = PROCESS_ORDER + sorted(set(found) - set(PROCESS_ORDER))
    chips = '<button data-process="" aria-pressed="true">전체 %d</button>' % len(issues)
    chips += "".join('<button data-process="%s" aria-pressed="false">%s %d</button>' % (esc(p), esc(p), found.count(p))
                     for p in processes)
    states = sorted({i.meta.get("상태", "") for i in issues} - {""})
    options = '<option value="">상태 전체</option>' + "".join("<option>%s</option>" % esc(s) for s in states)
    rows = []
    for i in sorted(issues, key=lambda i: (i.meta.get("발생일", ""), i.slug), reverse=True):
        rows.append('<tr data-process="%s" data-state="%s" data-text="%s"><td>%s</td><td><a href="issue/%s.html">%s</a></td>'
                    "<td>%s</td><td>%s</td><td>%s</td><td>%s</td></tr>"
                    % (esc(i.process), esc(i.meta.get("상태", "")), esc(i.search_text()),
                       esc(i.meta.get("발생일", "")), quote(i.slug), esc(i.title), esc(i.process),
                       esc(i.meta.get("장비", "")), esc(i.meta.get("불량유형", "")), esc(i.meta.get("상태", ""))))
    body = ('<h1>%s</h1><div class="chips">%s</div><div class="filters">'
            '<input id="q" placeholder="검색 (장비, 불량유형, 본문, 메일 내용)"><select id="state">%s</select></div>'
            '<p><small id="count"></small></p><div class="scroll"><table><thead><tr><th>발생일</th><th>제목</th><th>공정</th>'
            "<th>장비</th><th>불량유형</th><th>상태</th></tr></thead><tbody>%s</tbody></table></div>"
            "<script>%s</script>" % (esc(SITE_TITLE), chips, options, "".join(rows), SCRIPT))
    return layout(SITE_TITLE, body)


def main():
    if not DATA.is_dir():
        sys.exit("data 폴더가 없습니다.")
    if DOCS.exists():
        if any(DOCS.iterdir()) and not (DOCS / ".generated").exists():
            sys.exit("docs 폴더에 직접 만든 파일이 있는 것 같아 중단합니다. 다른 곳으로 옮긴 뒤 다시 실행하세요.")
        shutil.rmtree(DOCS)
    (DOCS / "issue").mkdir(parents=True)
    (DOCS / ".generated").write_text("build.py 가 만든 폴더. 직접 수정하지 마세요.\n", encoding="utf-8")
    (DOCS / ".nojekyll").write_text("", encoding="utf-8")

    issues = []
    for folder in sorted(p for p in DATA.iterdir() if p.is_dir() and not p.name.startswith(".")):
        issue = Issue(folder)
        issue.load()
        (DOCS / "issue" / (issue.slug + ".html")).write_text(issue.page(), encoding="utf-8")
        issues.append(issue)
    (DOCS / "index.html").write_text(index_page(issues), encoding="utf-8")

    print("완료: 이슈 %d건 → docs/index.html" % len(issues))
    problems = [(i.slug, w) for i in issues for w in i.warnings]
    if problems:
        print("\n확인이 필요한 항목 %d개" % len(problems))
        for slug, w in problems:
            print(" - [%s] %s" % (slug, w))


if __name__ == "__main__":
    main()
