from typing import Literal
from core import app,get,remember,tool,setting
from guard import check,grid,path,picture,rgb

def document(doc): return get(doc,"word")
def end(d):
    i=d.Content.End-1
    return d.Range(i,i)
def paragraph(d,i):
    check(1<=i<=d.Paragraphs.Count,"段落编号越界")
    return d.Paragraphs.Item(i)
def basic(d,p,level):
    check(-1<=level<=9,"-1 标题，0 正文，1 至 9 级标题")
    p.Style=d.Styles.Item(-63 if level==-1 else -1-level)
    p.Range.Font.Color=0
    p.Range.Font.NameAscii="Times New Roman"
    p.Range.Font.NameFarEast="黑体" if level else "宋体"
    p.Range.Font.Size=18 if level==-1 else (15 if level==1 else 13 if level else 12)
    p.Range.Font.Bold=-1 if level else 0
    fmt=p.Format
    fmt.Alignment=1 if level==-1 else 0
    fmt.DisableLineHeightGrid=True
    fmt.FirstLineIndent=0 if level else 24
    fmt.SpaceBefore=8 if level>0 else 0
    fmt.SpaceAfter=6
    fmt.LineSpacingRule=5
    fmt.LineSpacing=16.8
    p.Borders.Enable=False

@tool
def word_create():
    """新建 Word 文档。"""
    a=app("word")
    d=a.Documents.Add()
    a.Visible=True
    return remember("word",d,True)

@tool
def word_read(doc:str,start:int=1,count:int=50):
    """读取页数、表格数、目录数及正文段落（含表格单元格段落）。"""
    d=document(doc)
    check(start>=1 and 0<count<=500)
    n=d.Paragraphs.Count
    return dict(pages=d.ComputeStatistics(2),tables=d.Tables.Count,paragraphs=n,toc=d.TablesOfContents.Count,
                data=[dict(index=i,text=d.Paragraphs.Item(i).Range.Text.rstrip("\r\x07")[:8000],style=d.Paragraphs.Item(i).Style.NameLocal) for i in range(start,min(start+count,n+1))])

@tool
def word_page(doc:str,top_mm:float=25,bottom_mm:float=25,left_mm:float=28,right_mm:float=25):
    """设置纵向 A4 和四边页边距，单位毫米。"""
    s=document(doc).PageSetup
    check(min(top_mm,bottom_mm,left_mm,right_mm)>=0 and top_mm+bottom_mm<270 and left_mm+right_mm<190)
    s.PaperSize=7
    s.Orientation=0
    s.TopMargin,s.BottomMargin,s.LeftMargin,s.RightMargin=[v*72/25.4 for v in (top_mm,bottom_mm,left_mm,right_mm)]
    return {"width_mm":round(s.PageWidth*25.4/72),"height_mm":round(s.PageHeight*25.4/72)}

@tool
def word_insert(doc:str,text:str,level:int=0,before:int|None=None):
    """插入一个段落。默认追加。level=-1 文档标题，0 正文，1~9 内置标题级别。"""
    d=document(doc)
    check(not any(c in text for c in "\n\r\x07"),"每次传一个段落")
    if before is None:
        r=end(d)
        i=d.Paragraphs.Count
        if d.Paragraphs.Last.Range.Text!="\r":
            r.InsertAfter("\r")
            i+=1
            r=end(d)
        r.InsertAfter(text+"\r")
    else:
        i=before
        p=paragraph(d,i)
        check(not p.Range.Information(12),"请在表格外插入")
        d.Range(p.Range.Start,p.Range.Start).InsertBefore(text+"\r")
    p=paragraph(d,i)
    basic(d,p,level)
    return {"index":i,"text":p.Range.Text.rstrip("\r")}

@tool
def word_edit(doc:str,index:int,text:str|None=None,level:int|None=None,cn:str|None=None,latin:str|None=None,
              size:float|None=None,bold:bool|None=None,color:str|None=None,spacing:float|None=None,
              before_pt:float|None=None,after_pt:float|None=None,first_indent_pt:float|None=None,
              left_indent_pt:float|None=None,align:Literal["left","center","right","justify"]|None=None):
    """修改指定段落及标题层级、中英文字体、字号、倍数行距、段前后距离及缩进（磅）。"""
    d=document(doc)
    p=paragraph(d,index)
    if text is not None:
        check(not any(c in text for c in "\r\n\x07") and not p.Range.Information(12) and not p.Range.Fields.Count)
        d.Range(p.Range.Start,p.Range.End-1).Text=text
        p=paragraph(d,index)
    if level is not None: basic(d,p,level)
    f=p.Range.Font
    if cn: f.NameFarEast=cn
    if latin:
        f.NameAscii=latin
        f.NameOther=latin
    if size: f.Size=size
    if bold is not None: f.Bold=-1 if bold else 0
    if color: f.Color=rgb(color)
    fmt=p.Format
    if spacing:
        fmt.DisableLineHeightGrid=True
        fmt.LineSpacingRule=5
        fmt.LineSpacing=12*spacing
    if before_pt is not None: fmt.SpaceBefore=before_pt
    if after_pt is not None: fmt.SpaceAfter=after_pt
    if first_indent_pt is not None: fmt.FirstLineIndent=first_indent_pt
    if left_indent_pt is not None: fmt.LeftIndent=left_indent_pt
    if align: fmt.Alignment=["left","center","right","justify"].index(align)
    return {"index":index,"text":p.Range.Text.rstrip("\r")}

@tool
def word_table(doc:str,rows:list[list[str]]):
    """追加可编辑表格，首行为重复表头。"""
    d=document(doc)
    n,m=grid(rows)
    t=d.Tables.Add(end(d),n,m)
    t.AutoFitBehavior(2)
    t.Range.Style=d.Styles.Item(-1)
    t.Range.Font.NameFarEast="宋体"
    t.Range.Font.NameAscii="Times New Roman"
    t.Range.Font.Size=11
    t.Range.Font.Bold=0
    fmt=t.Range.ParagraphFormat
    fmt.FirstLineIndent=0
    fmt.SpaceAfter=4
    fmt.SpaceBefore=4
    fmt.Alignment=1
    t.Borders.Enable=True
    t.Borders.InsideColor=t.Borders.OutsideColor=rgb("#CDD8DF")
    for i,row in enumerate(rows,1):
        for j,v in enumerate(row,1): t.Cell(i,j).Range.Text=v
    t.Rows.Item(1).HeadingFormat=-1
    t.Rows.Item(1).Range.Font.Bold=-1
    t.Rows.Item(1).Shading.BackgroundPatternColor=rgb("#E4EEF5")
    return {"tables":d.Tables.Count}

@tool
def word_image(doc:str,filename:str,width_mm:float=120):
    """在末尾嵌入图片，保持纵横比。"""
    d=document(doc)
    s=d.InlineShapes.AddPicture(picture(filename),False,True,end(d))
    s.LockAspectRatio=-1
    s.Width=width_mm*72/25.4
    end(d).InsertAfter("\r")
    return {"images":d.InlineShapes.Count}

@tool
def word_break(doc:str):
    """追加分页符。"""
    end(document(doc)).InsertBreak(7)

@tool
def word_header_footer(doc:str,header:str|None=None,footer:str|None=None,page_number:bool=False,section:int=1):
    """设置指定节主页眉、页脚，按需在页脚插入居中页码。"""
    s=document(doc).Sections.Item(section)
    for obj,text in ((s.Headers.Item(1),header),(s.Footers.Item(1),footer)):
        if text is not None:
            if section>1: obj.LinkToPrevious=False
            obj.Range.Text=text
            obj.Range.Font.Size=10
            obj.Range.Font.NameFarEast="宋体"
            obj.Range.ParagraphFormat.Alignment=1
    if page_number:
        obj=s.Footers.Item(1)
        if section>1: obj.LinkToPrevious=False
        if not any(x.Type==33 for x in obj.Range.Fields):
            r=obj.Range.Duplicate
            r.End-=1
            if r.Text: r.InsertAfter("  ")
            r.Collapse(0)
            obj.Range.Fields.Add(r,33)
        obj.Range.ParagraphFormat.Alignment=1
    return {"footer":s.Footers.Item(1).Range.Text}

@tool
def word_replace(doc:str,find:str,replacement:str):
    """正文区区分大小写的字面查找替换，跳过域。"""
    d=document(doc)
    check(find and len(find)<=200 and not any(c in find+replacement for c in "^\r\n\x07"))
    start=0
    changes=0
    while start<d.Content.End-1 and changes<10000:
        r=d.Range(start,d.Content.End-1)
        if not r.Find.Execute(FindText=find,MatchCase=True,MatchWholeWord=False,MatchWildcards=False,Forward=True,Wrap=0,Format=False): break
        if r.Fields.Count or r.Information(44):
            start=r.End
            continue
        r.Text=replacement
        start=r.End
        changes+=1
    return {"changes":changes}

@tool
def word_caption(doc:str,text:str,label:Literal["图","表"]="图"):
    """在末尾插入带 Word SEQ 自动编号域的图注或表题。"""
    d=document(doc)
    i=word_insert(doc,label+" ")["index"]
    p=paragraph(d,i)
    r=d.Range(p.Range.End-1,p.Range.End-1)
    field=d.Fields.Add(r,12,label+r" \* ARABIC")
    field.Update()
    p=paragraph(d,i)
    d.Range(p.Range.End-1,p.Range.End-1).InsertAfter("  "+text)
    p.Style=d.Styles.Item(-35)
    word_edit(doc,i,align="center",color="#18334B",first_indent_pt=0,cn="宋体",size=11,bold=False)
    return {"index":i,"caption":p.Range.Text.strip()}

@tool
def word_toc(doc:str,levels:int=3):
    """在开头生成或更新第一个目录，只更新目录域。"""
    d=document(doc)
    check(1<=levels<=9)
    if not d.TablesOfContents.Count:
        d.Range(0,0).InsertBefore("\r")
        d.TablesOfContents.Add(d.Range(0,0),True,1,levels,False)
    t=d.TablesOfContents.Item(1)
    t.Update()
    return {"count":d.TablesOfContents.Count,"preview":t.Range.Text[:500]}

@tool
def word_pdf(doc:str,filename:str):
    """导出 PDF，不更新外部链接。"""
    d=document(doc)
    f=path(filename,".pdf",True)
    with setting(d.Application.Options,"UpdateLinksAtPrint",False):
        d.ExportAsFixedFormat(f,17)
    return {"file":path(f,".pdf")}
