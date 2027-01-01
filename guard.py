"""Conservative local Office formats only."""
from pathlib import Path
from zipfile import ZipFile
import json, os, re, stat
from defusedxml import ElementTree as XML

EXT = {"ppt":".pptx","word":".docx","excel":".xlsx"}

def check(ok, msg="参数无效"):
    if not ok:
        raise ValueError(msg)

def research_root():
    settings = Path(__file__).with_name("office.local.json")
    check(settings.is_file() and not settings.is_symlink(), "请先运行 setup.ps1 配置科研根目录")
    raw = json.loads(settings.read_text(encoding="utf-8-sig"))["research_root"]
    root = Path(raw)
    check(root.is_absolute() and re.fullmatch(r"[A-Za-z]:", root.drive)
          and root.name and ".." not in root.parts, "请指定本机盘符下的独立目录")
    for folder in [*reversed(root.parents), root]:
        check(not folder.lstat().st_file_attributes & stat.FILE_ATTRIBUTE_REPARSE_POINT,
              "科研根目录不能经过链接或联接")
    check(root.is_dir() and root.resolve(strict=True) == root, "科研根目录不可用")
    return root

ROOT = research_root()

def path(raw, suffix, new=False):
    p = Path(raw)
    check(p.is_absolute() and p.is_relative_to(ROOT), f"仅允许 {ROOT} 内的绝对路径")
    check(p.suffix.lower() in ([suffix] if isinstance(suffix,str) else suffix), "文件类型不支持")
    for part in p.parts[1:]:
        check(not os.path.isreserved(part) and part not in (".","..") and not part.endswith((" ",".")), "路径名无效")
    for q in [p,*p.parents]:
        if os.path.lexists(q):
            check(not q.lstat().st_file_attributes & stat.FILE_ATTRIBUTE_REPARSE_POINT,"拒绝链接或联接目录")
    check(p.resolve().is_relative_to(ROOT) and p.parent.is_dir(), "路径越界或目录不存在")
    if new:
        check(not os.path.lexists(p),"文件已存在，请用新文件名")
    else:
        check(p.is_file() and p.stat().st_nlink==1, "文件不存在或是硬链接")
    return str(p)

def picture(raw):
    f=path(raw,(".jpg",".jpeg",".png",".svg"))
    if f.lower().endswith(".svg"):
        data=Path(f).read_bytes()
        check(len(data)<8_000_000,"SVG 过大")
        root=XML.fromstring(data)
        for node in root.iter():
            check(node.tag.split("}")[-1].lower() in {"svg","g","title","desc","path","rect","line","text","tspan","circle","ellipse","polygon","polyline","defs","lineargradient","radialgradient","stop","clippath","mask"}, "仅支持静态 SVG")
            for k,v in node.attrib.items():
                check(not k.lower().split("}")[-1].startswith(("on","href","src","base")) and not re.search(r"(?i)url\s*\(\s*[^#]|@import|javascript:|\\",v), "SVG 外部引用或脚本被拒绝")
    return f

def package(f):
    with ZipFile(f) as z:
        check(sum(i.file_size for i in z.infolist())<256*1024**2,"文档解压后过大")
        check("[Content_Types].xml" in z.namelist(),"不是 Office Open XML")
        for i in z.infolist():
            name=i.filename.lower()
            check(not any(s in name for s in ("vbaproject","activex/","embeddings/","externallinks/","connections.xml","querytables/","macrosheets/","webextensions/","customui/")), "拒绝宏、嵌入对象或外部数据源")
            if not name.endswith((".xml",".rels")): continue
            b=z.read(i)
            if name.endswith(".rels"):
                for r in XML.fromstring(b):
                    target=r.get("Target","")
                    check(r.get("TargetMode","").lower()!="external" and not re.match(r"^[a-zA-Z]+:|^[/\\]{2}",target),"文档有外部关系")
            if name=="[content_types].xml":
                check(not re.search(r"macroenabled|vbaproject|macrosheet|activex",XML.tostring(XML.fromstring(b),encoding="unicode"),re.I),"拒绝宏文档")
            if name.startswith(("word/","xl/")):
                tree=XML.fromstring(b)
                codes="".join((n.text or "")+"".join(n.attrib.values()) for n in tree.iter() if n.tag.split("}")[-1] in ("instrText","fldSimple","f","definedName","formula","formula1","formula2"))
                check(not re.search(r"\b(DDE(?:AUTO)?|INCLUDETEXT|INCLUDEPICTURE|LINK|DATABASE|WEBSERVICE|RTD|CALL|REGISTER|EXEC|EVALUATE|IMAGE|HYPERLINK|STOCKHISTORY|PY|SQL.REQUEST|CUBEVALUE)\b|[|]",codes,re.I),"拒绝动态外部字段和公式")
    return f

def rgb(s):
    check(re.fullmatch("#?[A-Fa-f0-9]{6}",s),"颜色须为 #RRGGBB")
    return int.from_bytes(bytes.fromhex(s.lstrip("#")),"little")

def grid(rows):
    check(rows and rows[0] and len(rows)*len(rows[0])<=50000 and all(len(r)==len(rows[0]) for r in rows),"请输入非空矩形数组，最多五万格")
    return len(rows),len(rows[0])
