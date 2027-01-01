import csv,re,math
from typing import Literal
from core import app,get,remember,tool,setting
from guard import check,path,rgb,grid

def book(doc): return get(doc,"excel")
def ws(doc,sheet):
    w=book(doc)
    return w.Worksheets.Item(sheet) if sheet else w.ActiveSheet
def block(s,address):
    check(re.fullmatch(r"[A-Za-z]{1,3}[1-9]\d{0,6}(:[A-Za-z]{1,3}[1-9]\d{0,6})?",address),"使用单一 A1 区域")
    r=s.Range(address)
    check(r.CountLarge<=50000,"单次最多五万格")
    return r
def matrix(value):
    return [list(row) for row in value] if isinstance(value,tuple) else [[value]]
def safe_value(v):
    if isinstance(v,str):
        check(len(v)<=32766,"文本过长")
        if v.lstrip().startswith(("=","+","-","@","'","\t","\r")): return "'"+v
    if isinstance(v,float): check(math.isfinite(v))
    return v

@tool
def excel_create():
    """新建只有一张工作表的本地工作簿。"""
    a=app("excel")
    d=a.Workbooks.Add(-4167)
    a.Visible=True
    return remember("excel",d,True)

@tool
def excel_sheets(doc:str,action:Literal["list","add","rename","activate","delete"]="list",
                 sheet:str|None=None,new_name:str|None=None,confirm:bool=False):
    """查询或管理工作表。add、rename 用 new_name，删除需指定名称并确认。"""
    w=book(doc)
    if action in ("add","rename"):
        check(new_name and len(new_name)<=31 and not re.search(r"[:\\/?*\[\]]",new_name))
        check(all(t.Name.casefold()!=new_name.casefold() for t in w.Worksheets),"工作表重名")
        t=w.Worksheets.Add(After=w.Worksheets.Item(w.Worksheets.Count)) if action=="add" else ws(doc,sheet)
        t.Name=new_name
    if action=="activate": ws(doc,sheet).Activate()
    if action=="delete":
        check(sheet and confirm and w.Worksheets.Count>1,"请确认删除并保留至少一个工作表")
        with setting(w.Application,"DisplayAlerts",False): ws(doc,sheet).Delete()
    return {"active":w.ActiveSheet.Name,"sheets":[{"name":t.Name,"used":t.UsedRange.Address,"charts":t.ChartObjects().Count} for t in w.Worksheets]}

@tool
def excel_read(doc:str,address:str,sheet:str|None=None):
    """返回 A1 区域的二维值与公式。省略工作表名时使用该工作簿活动表。"""
    r=block(ws(doc,sheet),address)
    return {"values":matrix(r.Value2),"formulas":matrix(r.Formula),"format":r.NumberFormat}

@tool
def excel_write(doc:str,start:str,rows:list[list[str|int|float|bool|None]],sheet:str|None=None):
    """批量写入字面值，start 为左上角单元格。公式另用 excel_formula。"""
    n,m=grid(rows)
    check(":" not in start)
    s=ws(doc,sheet)
    origin=block(s,start)
    r=s.Range(origin,s.Cells.Item(origin.Row+n-1,origin.Column+m-1))
    r.Value2=tuple(tuple(safe_value(v) for v in row) for row in rows)
    return {"address":r.Address,"rows":n}

@tool
def excel_csv(doc:str,filename:str,start:str="A1",sheet:str|None=None,encoding:Literal["utf-8-sig","gb18030"]="utf-8-sig"):
    """导入 UTF-8/GB18030 CSV，数字转数值，公式类输入按文本写入。"""
    def parse(v):
        if re.fullmatch(r"[+-]?(?:0|[1-9]\d*)(?:\.\d+)?(?:[Ee][+-]?\d+)?",v) and len(v)<=15: return float(v)
        return v
    rows=[]
    with open(path(filename,".csv"),encoding=encoding,newline="") as f:
        cells=0
        for row in csv.reader(f):
            if not row: continue
            cells+=len(row)
            check(cells<=50000)
            rows.append([parse(v) for v in row])
    return excel_write(doc,start,rows,sheet)

FUNCTIONS=set("SUM AVERAGE COUNT COUNTA MIN MAX MEDIAN ABS SQRT ROUND ROUNDUP ROUNDDOWN IF IFERROR AND OR NOT POWER EXP LN LOG LOG10 SIN COS TAN ASIN ACOS ATAN ATAN2 PI RADIANS DEGREES SUMSQ SUMPRODUCT STDEV STDEV.S STDEV.P VAR.S VAR.P CORREL SLOPE INTERCEPT ROW COLUMN SIGN MOD INT LARGE SMALL".split())

def formula_ok(expr):
    check(expr.startswith("=") and len(expr)<8192 and re.fullmatch(r"[=0-9A-Z$()+*/^:, .<>%-]+",expr),"仅允许本表数值公式")
    for fn in re.findall(r"([A-Z][A-Z0-9.]*)\s*\(",expr):
        check(fn in FUNCTIONS,"函数不在本地白名单中: "+fn)
    rest=re.sub(r"[A-Z][A-Z0-9.]*\s*\(","(",expr)
    rest=re.sub(r"\$?[A-Z]{1,3}\$?[1-9]\d{0,6}","0",rest)
    check(not re.search("[A-Z$]",rest),"仅支持 A1 引用，不允许名称、外链或代码")
    return expr

@tool
def excel_formula(doc:str,address:str,formula:str,sheet:str|None=None):
    """写入本表 A1 数值公式，如 =SQRT(B2^2+C2^2)；区域自动向下或向右填充。"""
    r=block(ws(doc,sheet),address)
    r.Cells.Item(1,1).Formula=formula_ok(formula.upper())
    if r.Columns.Count>1: r.Rows.Item(1).FillRight()
    if r.Rows.Count>1: r.FillDown()
    r.Calculate()
    return {"first":r.Cells.Item(1,1).Value2,"last":r.Cells.Item(r.Rows.Count,r.Columns.Count).Value2}

@tool
def excel_style(doc:str,address:str,sheet:str|None=None,font:str|None=None,size:float|None=None,bold:bool|None=None,
                fill:str|None=None,color:str|None=None,number_format:str|None=None,significant:int|None=None,
                align:Literal["left","center","right"]|None=None,autofit:bool=False,
                column_width:float|None=None,row_height:float|None=None):
    """设置格式、自动行高列宽；significant 用科学计数法显示有效位，不截断数据。"""
    r=block(ws(doc,sheet),address)
    if font: r.Font.Name=font
    if size: r.Font.Size=size
    if bold is not None: r.Font.Bold=bold
    if fill: r.Interior.Color=rgb(fill)
    if color: r.Font.Color=rgb(color)
    if align: r.HorizontalAlignment={"left":-4131,"center":-4108,"right":-4152}[align]
    if number_format: r.NumberFormat=number_format
    if significant is not None:
        check(1<=significant<=15)
        r.NumberFormat="0"+("."+"0"*(significant-1) if significant>1 else "")+"E+00"
    if autofit:
        r.Columns.AutoFit()
        r.Rows.AutoFit()
    if column_width: r.ColumnWidth=column_width
    if row_height: r.RowHeight=row_height
    return {"address":r.Address,"format":r.NumberFormat}

@tool
def excel_chart(doc:str,address:str,title:str,kind:Literal["line","scatter","column"]="line",sheet:str|None=None,
                x:float=300,y:float=60,width:float=480,height:float=280,x_label:str="",y_label:str=""):
    """创建原生图表。数据首行为列名，首列为横轴，其余列各为一个系列。位置单位磅。"""
    s=ws(doc,sheet)
    r=block(s,address)
    n,m=r.Rows.Count,r.Columns.Count
    check(n>=3 and 2<=m<=50 and not title.lstrip().startswith("="))
    co=s.ChartObjects().Add(x,y,width,height)
    c=co.Chart
    c.ChartType={"line":4,"scatter":-4169,"column":51}[kind]
    while c.SeriesCollection().Count: c.SeriesCollection(1).Delete()
    for i in range(2,m+1):
        series=c.SeriesCollection().NewSeries()
        label=str(r.Cells.Item(1,i).Value2)
        check(not label.lstrip().startswith(("=","+","-","@")))
        series.Name=label
        series.XValues=s.Range(r.Cells.Item(2,1),r.Cells.Item(n,1))
        series.Values=s.Range(r.Cells.Item(2,i),r.Cells.Item(n,i))
        col=rgb(["#245AA3","#098470","#CD7025","#8E4B87"][(i-2)%4])
        if kind=="line":
            series.Format.Line.ForeColor.RGB=col
            series.Format.Line.Weight=2.2
        elif kind=="column": series.Format.Fill.ForeColor.RGB=col
    c.HasTitle=True
    c.ChartTitle.Text=title
    c.ChartTitle.Font.Size=14
    c.HasLegend=True
    c.Legend.Position=-4107
    for axis,label in [(1,x_label),(2,y_label)]:
        if label:
            check(not label.lstrip().startswith("="))
            a=c.Axes(axis)
            a.HasTitle=True
            a.AxisTitle.Text=label
    return {"chart":co.Name,"series":c.SeriesCollection().Count,"kind":c.ChartType}

@tool
def excel_filter_sort(doc:str,address:str,field:int=1,sheet:str|None=None,sort:Literal["asc","desc"]|None=None,
                      criteria:str|None=None,clear:bool=False):
    """对含表头区域排序、筛选或清除筛选。field 从区域首列 1 起算，criteria 如 >5。"""
    s=ws(doc,sheet)
    r=block(s,address)
    check(1<=field<=r.Columns.Count and r.Rows.Count>1)
    if clear and s.AutoFilterMode: s.AutoFilterMode=False
    if sort:
        data=s.Range(r.Cells.Item(2,1),r.Cells.Item(r.Rows.Count,r.Columns.Count))
        data.Sort(data.Cells.Item(1,field),1 if sort=="asc" else 2,Header=2)
    if criteria is not None: r.AutoFilter(field,criteria)
    return {"filtered":bool(s.FilterMode),"first":r.Cells.Item(2,field).Value2}

@tool
def excel_pdf(doc:str,address:str,filename:str,sheet:str|None=None):
    """将指定区域导出 PDF。"""
    r=block(ws(doc,sheet),address)
    f=path(filename,".pdf",True)
    r.ExportAsFixedFormat(0,f)
    return {"file":path(f,".pdf")}
