# -*- coding: utf-8 -*-
"""'AUDIT Report & Checklist' Word 양식에 입력 위치({{...}})를 심어 index.html 에 넣는다.
사용: python3 excel/tools/build_templates.py TEM=a.docx LCP=b.docx LIP=c.docx SIP=d.docx GS=e.docx SVC=f.docx
양식을 개정하면 다시 실행하면 된다."""
import base64, io, json, os, re, sys, time, zipfile
from lxml import etree

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", ".."))
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
W14 = "{http://schemas.microsoft.com/office/word/2010/wordml}"
CODES = ("DA", "DI", "UD", "UAS", "AE", "IC")


def text(e):
    return "".join(t.text or "" for t in e.iter(W + "t"))


def key(s):
    return re.sub(r"\s+", "", s).upper()


def cells(tr):
    out = []
    for c in tr:
        if c.tag == W + "tc":
            out.append(c)
        elif c.tag == W + "sdt":
            out.extend(c.iter(W + "tc"))
    return out


def rows(tbl):
    return list(tbl.iter(W + "tr"))


def put(tc, token):
    """셀의 글을 token 으로 바꾼다 (문단·글꼴 서식은 유지)."""
    paras = list(tc.iter(W + "p"))
    p = paras[0]
    rpr = None
    for r in p.iter(W + "r"):
        rpr = r.find(W + "rPr")
        if rpr is not None:
            break
    if rpr is None:
        ppr = p.find(W + "pPr")
        rpr = ppr.find(W + "rPr") if ppr is not None else None
    for child in list(p):
        if child.tag != W + "pPr":
            p.remove(child)
    run = etree.SubElement(p, W + "r")
    if rpr is not None:
        run.append(etree.fromstring(etree.tostring(rpr)))
    t = etree.SubElement(run, W + "t")
    t.text = token
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


LABELS = {"DATE": "DATE", "AUDITOR": "AUDITOR", "FLTNO.": "FLTNO", "ROUTE": "ROUTE", "PLACE": "PLACE",
          "SUBJECT": "SUBJECT", "ORGANIZATION": "ORG", "AUDITDIVISION": "AUDITDIVISION",
          "AUDITNO.": "AUDITNO", "AUDITAREA": "AUDITAREA"}


def label_key(s):
    k = key(s)
    return "AUDITEES" if k.startswith("AUDITEE") else LABELS.get(k)


def fix_header_colors(root):
    """MS Word 는 themeFill(베이지)로 칠하므로 그 위의 흰 글씨가 안 보인다 → 색을 고정하고 글씨를 남색으로."""
    n = 0
    for tc in root.iter(W + "tc"):
        shd = tc.find(W + "tcPr/" + W + "shd")
        if shd is None or shd.get(W + "themeFill") != "background2":
            continue
        for a in ("themeFill", "themeFillShade", "themeFillTint"):
            shd.attrib.pop(W + a, None)
        shd.set(W + "fill", "EEECE1")
        for color in tc.iter(W + "color"):
            if (color.get(W + "val") or "").upper() == "FFFFFF":
                color.set(W + "val", "1F3A5F")
                color.attrib.pop(W + "themeColor", None)
                n += 1
    return n


def inject(name, root):
    body = root.find(W + "body")
    tables = [t for t in body.iter(W + "tbl")]
    cur, spi, sec, blanks, item_no = None, 0, 0, [], None
    found = dict(boxes=0, counts=0, spi=0, x=set(), g=set())
    for tbl in tables:
        rs = rows(tbl)
        first = [key(text(c)) for c in cells(rs[0])]
        head = "|".join(first)
        if first[:1] in (["DATE"], ["AUDITDIVISION"]):
            for tr in rs:
                cs = cells(tr)
                for i in range(0, len(cs) - 1, 2):
                    k = label_key(text(cs[i]))
                    if k:
                        put(cs[i + 1], "{{G:%s}}" % k)
                        found["g"].add(k)
        elif head.startswith("NO.|지표명"):
            for tr in rs[1:]:
                cs = cells(tr)
                if len(cs) == 4 and text(cs[2]).strip():
                    put(cs[3], "{{R:%d}}" % spi)
                    spi += 1
        elif head.startswith("ANYCOMMENTS"):
            put(cells(rs[1])[0], "{{SC:%d}}" % sec)
            sec += 1
        elif head.startswith("FINDING(S)"):
            put(cells(rs[1])[0], "{{X:FINDING}}")
            put(cells(rs[3])[0], "{{X:OBS}}")
            found["x"] |= {"FINDING", "OBS"}
        elif head.startswith("CARNO"):
            for tr, k in zip(rs, ("CARNO", "FDESC", "CA", "EVAL")):
                put(cells(tr)[-1], "{{X:%s}}" % k)
                found["x"].add(k)
        elif len(rs) == 1 and len(first) == 1 and not first[0]:
            blanks.append(cells(rs[0])[0])
        elif name == "TEM":
            for tr in rs:
                cs = cells(tr)
                if not cs:
                    continue
                m = re.match(r"^\s*(\d\.\d(\.\d+)?)\s*$", text(cs[0]))
                if m and len(cs) > 3:
                    cur = m.group(1)
                for i, c in enumerate(cs[:-1]):
                    t = text(c).strip()
                    if cur and t in CODES:
                        put(cs[i + 1], "{{N:%s:%s}}" % (cur, t))
                        found["counts"] += 1
                    elif cur and t == "Comments":
                        put(cs[i + 1], "{{C:%s}}" % cur)
        else:
            for tr in rs:
                cs = cells(tr)
                boxes = [s for s in tr.iter(W + "sdt") if s.find(W + "sdtPr/" + W14 + "checkbox") is not None]
                if len(boxes) == 3 and cs:
                    item_no = re.match(r"\s*(\d+\.\d+)", text(cs[0])).group(1)
                    for sdt, v in zip(boxes, ("S", "U", "NA")):
                        sdt.find(W + "sdtPr/" + W14 + "checkbox/" + W14 + "checked").set(W14 + "val", "{{V:%s:%s}}" % (item_no, v))
                        ts = list(sdt.find(W + "sdtContent").iter(W + "t"))
                        ts[0].text = "{{B:%s:%s}}" % (item_no, v)
                        for extra in ts[1:]:
                            extra.text = ""
                        found["boxes"] += 1
                elif not boxes and len(cs) > 3 and sum(text(c).strip() == "☐" for c in cs) == 3:  # 상자가 일반 글자인 행
                    item_no = re.match(r"\s*(\d+\.\d+)", text(cs[0])).group(1)
                    for c, v in zip([c for c in cs if text(c).strip() == "☐"], ("S", "U", "NA")):
                        [t for t in c.iter(W + "t") if "☐" in t.text][0].text = "{{B:%s:%s}}" % (item_no, v)
                        found["boxes"] += 1
                elif name == "SVC" and item_no and cs and not text(tr).strip():
                    put(cs[0], "{{C:%s}}" % item_no)  # 항목 아래 메모 줄
                    item_no = None
    assert len(blanks) == 2, (name, "summary/conclusion", len(blanks))
    put(blanks[0], "{{X:SUMMARY}}")
    put(blanks[1], "{{X:CONCL}}")
    found["spi"] = spi
    return found


def inject_code(xml):
    """표지 왼쪽 위 문서번호(OQ-YY-0N-XX) 자리를 {{CODE}} 로."""
    root = etree.fromstring(xml)
    default = None
    for p in root.iter(W + "p"):
        ts = list(p.iter(W + "t"))
        joined = "".join(t.text or "" for t in ts)
        m = re.search(r"OQ-YY-\d\d-XX", joined)
        if m:
            default = m.group(0)
            ts[0].text = joined.replace(default, "{{CODE}}")
            for t in ts[1:]:
                t.text = ""
    return (ser(root) if default else xml), default


def ser(root):
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def build(name, path):
    zin = zipfile.ZipFile(path)
    out = io.BytesIO()
    code = None
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "word/document.xml":
                root = etree.fromstring(data)
                found = inject(name, root)
                print(name, 'white header runs fixed', fix_header_colors(root))
                data = ser(root)
            elif info.filename.startswith("word/header"):
                if info.filename.endswith(".xml"):
                    data, d = inject_code(data)
                    code = code or d
            elif info.filename == "docProps/core.xml":  # 작성자 이름 제거
                data = re.sub(rb"(<(dc:creator|cp:lastModifiedBy)>)[^<]*(</\2>)", rb"\1\3", data)
            z.writestr(info.filename, data)
    print(name, "boxes", found["boxes"], "counts", found["counts"], "spi", found["spi"],
          "report", len(found["x"]), "general", sorted(found["g"]), "code", code)
    return dict(code=code or "", spi=found["spi"], data=base64.b64encode(out.getvalue()).decode())


def main():
    tpls = {a.split("=", 1)[0]: build(*a.split("=", 1)) for a in sys.argv[1:]}
    js = "/*__TPLX_BEGIN__*/\nconst TPLX = %s;\n/*__TPLX_END__*/\n" % json.dumps(tpls)
    idx = os.path.join(ROOT, "index.html")
    s = open(idx, encoding="utf-8").read()
    if "/*__TPLX_BEGIN__*/" in s:
        s = re.sub(r"/\*__TPLX_BEGIN__\*/.*?/\*__TPLX_END__\*/\n", lambda m: js, s, flags=re.S)
    else:
        mark = "\n/* ---------- audit list / backup ---------- */"
        assert s.count(mark) == 1
        s = s.replace(mark, "\n" + js + mark)
    open(idx, "w", encoding="utf-8").write(s)
    sw = os.path.join(ROOT, "sw.js")
    w = open(sw, encoding="utf-8").read()
    open(sw, "w", encoding="utf-8").write(re.sub(r"audit-checklist-\d+", "audit-checklist-" + time.strftime("%Y%m%d%H%M%S"), w))


if __name__ == "__main__":
    main()
