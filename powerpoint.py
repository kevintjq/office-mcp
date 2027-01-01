from typing import Literal
from core import tool,app,get,remember
from guard import path,picture,check,rgb,grid

def deck(doc): return get(doc,"ppt")
def slide_at(doc,n):
    slides=deck(doc).Slides
    check(1<=n<=slides.Count,"幻灯片编号越界")
    return slides.Item(n)
def shape(doc,slide,name):
    return slide_at(doc,slide).Shapes.Item(name)
def info(s):
    return dict(name=s.Name,x=s.Left,y=s.Top,width=s.Width,height=s.Height,type=s.Type)
def textstyle(s,text,font,size,color,bold,align):
    t=s.TextFrame
    t.AutoSize=0
    t.WordWrap=-1
    t.VerticalAnchor=3
    r=t.TextRange
    if text is not None: r.Text=text
    if font: r.Font.Name=font
    if size: r.Font.Size=size
    if color: r.Font.Color.RGB=rgb(color)
    if bold is not None: r.Font.Bold=-1 if bold else 0
    if align: r.ParagraphFormat.Alignment={"left":1,"center":2,"right":3}[align]
    return info(s)

@tool
def ppt_create(width:float=960,height:float=540):
    """新建演示文稿，默认 16:9，坐标和尺寸用磅。"""
    a=app("ppt")
    d=a.Presentations.Add(-1)
    d.PageSetup.SlideWidth=width
    d.PageSetup.SlideHeight=height
    return remember("ppt",d,True)

@tool
def ppt_inspect(doc:str,slide:int=1):
    """读取幻灯片数量、页面尺寸及指定页的对象名称、类型、位置和文本。"""
    d=deck(doc)
    shapes=[]
    if d.Slides.Count:
        for s in slide_at(doc,slide).Shapes:
            v=info(s)
            if s.HasTextFrame: v["text"]=s.TextFrame.TextRange.Text
            if s.Connector: v["arrow"]=s.Line.EndArrowheadStyle
            shapes.append(v)
    return dict(count=d.Slides.Count,width=d.PageSetup.SlideWidth,height=d.PageSetup.SlideHeight,shapes=shapes)

@tool
def ppt_slide(doc:str,action:Literal["add","duplicate","delete"]="add",slide:int|None=None,confirm:bool=False):
    """增加空白页，或复制、删除指定页。删除需要 confirm。"""
    ss=deck(doc).Slides
    if action=="add":
        ss.Add(slide if slide else ss.Count+1,12)
    else:
        s=slide_at(doc,slide or 1)
        if action=="duplicate": s.Duplicate()
        else:
            check(confirm and slide,"指定页码并确认删除")
            s.Delete()
    return {"count":ss.Count}

@tool
def ppt_add(doc:str,slide:int,name:str,x:float,y:float,width:float,height:float,
            kind:Literal["text","rectangle","round","ellipse","diamond","triangle","arrow"]="text",
            text:str="",fill:str="#E6F2F5",line:str|None=None,font:str="Arial",size:float=20,
            color:str="#153650",bold:bool=False,align:Literal["left","center","right"]="center"):
    """添加独立可编辑文本框或带文字的原生形状。name 应唯一。"""
    ss=slide_at(doc,slide).Shapes
    check(name and all(s.Name!=name for s in ss),"名称重复")
    if kind=="text": s=ss.AddTextbox(1,x,y,width,height)
    else:
        s=ss.AddShape({"rectangle":1,"round":5,"ellipse":9,"diamond":4,"triangle":7,"arrow":33}[kind],x,y,width,height)
        s.Fill.Solid()
        s.Fill.ForeColor.RGB=rgb(fill)
    s.Name=name
    s.Line.Visible=-1 if line else 0
    if line: s.Line.ForeColor.RGB=rgb(line)
    return textstyle(s,text,font,size,color,bold,align)

@tool
def ppt_edit(doc:str,slide:int,name:str,text:str|None=None,font:str|None=None,size:float|None=None,
             color:str|None=None,bold:bool|None=None,align:Literal["left","center","right"]|None=None,
             x:float|None=None,y:float|None=None,width:float|None=None,height:float|None=None):
    """按名称修改形状位置、尺寸、文字和字体。只设置传入的属性。"""
    s=shape(doc,slide,name)
    if width is not None: s.Width=width
    if height is not None: s.Height=height
    if x is not None: s.Left=x
    if y is not None: s.Top=y
    if any(v is not None for v in (text,font,size,color,bold,align)):
        return textstyle(s,text,font,size,color,bold,align)
    return info(s)

@tool
def ppt_connect(doc:str,slide:int,source:str,target:str,arrow:bool=True,color:str="#176E7B",weight:float=2.5,vertical:bool=False):
    """连接两个形状并吸附两端，默认从左到右带箭头，vertical 表示从上到下。"""
    a,b=[shape(doc,slide,n) for n in (source,target)]
    s=slide_at(doc,slide).Shapes.AddConnector(1,0,0,10,10)
    s.ConnectorFormat.BeginConnect(a,3 if vertical else 4)
    s.ConnectorFormat.EndConnect(b,1 if vertical else 2)
    s.Line.ForeColor.RGB=rgb(color)
    s.Line.Weight=weight
    s.Line.EndArrowheadStyle=2 if arrow else 1
    return info(s)

@tool
def ppt_layout(doc:str,slide:int,names:list[str],action:Literal["left","center","right","top","middle","bottom","equal_x","equal_y","group","ungroup"]):
    """对齐、等距分布、组合或取消组合。ungroup 传一个组名。"""
    ss=slide_at(doc,slide).Shapes
    check(len(set(names))==len(names) and names,"对象名不能重复")
    if action=="ungroup":
        check(len(names)==1)
        r=ss.Item(names[0]).Ungroup()
    else:
        check(len(names)>=2)
        r=ss.Range(tuple(names))
        if action=="group": return info(r.Group())
        if action.startswith("equal"):
            check(len(names)>=3)
            r.Distribute(0 if action=="equal_x" else 1,0)
        else: r.Align(["left","center","right","top","middle","bottom"].index(action),0)
    return {"shapes":[info(r.Item(i)) for i in range(1,r.Count+1)]}

@tool
def ppt_image(doc:str,slide:int,filename:str,x:float,y:float,width:float,height:float=-1):
    """嵌入 PNG、JPEG 或静态 SVG。"""
    s=slide_at(doc,slide).Shapes.AddPicture(picture(filename),0,-1,x,y,width,height)
    return info(s)

@tool
def ppt_table(doc:str,slide:int,rows:list[list[str]],x:float,y:float,width:float,height:float):
    """从二维数组创建可编辑的 PowerPoint 表格。"""
    n,m=grid(rows)
    s=slide_at(doc,slide).Shapes.AddTable(n,m,x,y,width,height)
    for i,row in enumerate(rows,1):
        for j,v in enumerate(row,1): s.Table.Cell(i,j).Shape.TextFrame.TextRange.Text=v
    return info(s)

@tool
def ppt_export(doc:str,filename:str,slide:int=1,width:int=1600):
    """导出全部为 PDF，或指定单页为 PNG/JPG。"""
    d=deck(doc)
    f=path(filename,(".pdf",".png",".jpg"),True)
    if f.lower().endswith(".pdf"): d.SaveCopyAs(f,32)
    else: slide_at(doc,slide).Export(f,f[-3:].upper(),width,round(width*d.PageSetup.SlideHeight/d.PageSetup.SlideWidth))
    return {"file":path(f,(".pdf",".png",".jpg"))}
