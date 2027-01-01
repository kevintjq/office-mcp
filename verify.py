"""Non-overwriting live acceptance tests, only on fresh documents."""
import asyncio,json,sys,uuid,math,zipfile,traceback
from pathlib import Path
from datetime import datetime
from mcp import ClientSession,StdioServerParameters
from mcp.client.stdio import stdio_client
base=Path(__file__).resolve().parent
sys.path.insert(0,str(base))
from guard import ROOT, EXT

tag=datetime.now().strftime("%Y%m%d_%H%M%S")+"_"+uuid.uuid4().hex[:5]
# Validate each parent before creating anything under the workspace.
temp=ROOT/"99_Temp"/"Office"
if not ROOT.is_dir() or ROOT.is_junction() or ROOT.is_symlink():
    raise ValueError(f"科研根目录不可用: {ROOT}")
for folder in (temp.parent,temp):
    if folder.is_junction() or folder.is_symlink():
        raise ValueError(f"拒绝链接目录: {folder}")
    folder.mkdir(exist_ok=True)
out=temp/("Office_Check_"+tag)
out.mkdir()
paths={k:out/("Office_MCP_Test"+ext) for k,ext in EXT.items()}
passed=set()
calls=[]
owned=[]
def log(*a): print(*a,flush=True)

async def call(name,/,doc=None,reject=False,**args):
    if doc: args["doc"]=doc
    r=await session.call_tool(name,args)
    msg=r.content[0].text
    if reject:
        assert r.isError,(name,msg)
        log("blocked",name,msg[:100])
        return
    if r.isError: raise RuntimeError(name+" "+msg)
    passed.add(name)
    v=json.loads(msg)
    if name.endswith("_create") or name=="office_open": owned.append(v["doc"])
    if name=="office_close": owned.remove(doc)
    calls.append(name)
    return v

async def status(k):
    info=await call("office_status",application=k)
    log(k,info['version'],info['count'])
    return info

async def check_open(k,file):
    d=(await call("office_open",application=k,filename=str(file)))["doc"]
    st=await status(k)
    assert st["active"]==file.name,st["active"]
    attach=await call("office_attach",application=k,expected_name=file.name)
    assert attach["doc"]==d
    if k=="ppt":
        p=await call("ppt_inspect",d)
        assert p["count"]==1 and len([s for s in p["shapes"] if s.get("arrow")==2])==2
        assert p["width"]*9==p["height"]*16
        await call("ppt_edit",d,slide=1,name="Title",text="Reopen test")
        assert any(s.get("text")=="Reopen test" for s in (await call("ppt_inspect",d))["shapes"])
    elif k=="word":
        v=await call("word_read",d)
        assert v["pages"]==1 and v["tables"]==1 and any(t["style"] in ["标题 2","Heading 2"] for t in v["data"]),v
        await call("word_edit",d,index=1,text="重新打开测试")
        assert (await call("word_read",d,count=1))["data"][0]["text"]=="重新打开测试"
    else:
        v=await call("excel_sheets",d)
        assert v["sheets"][0]["charts"]==1
        cells=(await call("excel_read",d,address="A3:D24"))["values"]
        assert cells[0]==["Time","X","Y","Z"] and cells[-1][0]==20
        await call("excel_write",d,start="B4",rows=[[99.1]])
        assert (await call("excel_read",d,address="B4"))["values"]==[[99.1]]
    await call("office_save_as",d,filename=str(file),reject=True)
    await call("office_close",d,discard=True)
    log("reopen/edit/discard PASS",file)

async def smoke():
    for k in paths: await status(k)
    await call("office_open",application="excel",filename=str(ROOT.parent/"outside.xlsx"),reject=True)
    ppt=(await call("ppt_create"))["doc"]
    await call("ppt_slide",ppt)
    for i in range(3):
        await call("ppt_add",ppt,slide=1,name="T"+str(i),text=str(i),kind="rectangle",x=10+i*120,y=10+i*3,width=90,height=40)
    names=["T0","T1","T2"]
    for action in ("middle","equal_x","group"):
        v=await call("ppt_layout",ppt,slide=1,names=names,action=action)
    await call("ppt_layout",ppt,slide=1,names=[v["name"]],action="ungroup")
    await call("ppt_edit",ppt,slide=1,name="T0",text="Edit",size=17,x=15,y=15,width=95,height=45,font="Arial",color="#163957",bold=True)
    await call("ppt_connect",ppt,slide=1,source="T0",target="T1")
    await call("ppt_table",ppt,slide=1,rows=[["X","Y"],["1","3"]],x=20,y=100,width=260,height=80)
    await call("ppt_slide",ppt,action="duplicate",slide=1)
    await call("ppt_slide",ppt,action="delete",slide=2,confirm=True)
    for ext in ("png","jpg","pdf"):
        await call("ppt_export",ppt,filename=str(out/("check."+ext)))
    (out/"check.svg").write_text('<svg xmlns="http://www.w3.org/2000/svg" width="50" height="50"><circle cx="25" cy="25" r="20" fill="#245AA3"/></svg>',encoding="ascii")
    for i,ext in enumerate(("png","jpg","svg")):
        await call("ppt_image",ppt,slide=1,filename=str(out/("check."+ext)),x=10+i*180,y=220,width=150,height=80)
    await call("office_save_as",ppt,filename=str(out/"sandbox.pptx"))
    await call("office_close",ppt,discard=True)
    log("PowerPoint smoke PASS")

    w=(await call("word_create"))["doc"]
    await call("word_page",w)
    await call("word_insert",w,text="飞行试验",level=1)
    await call("word_insert",w,text="结果",level=2)
    await call("word_insert",w,text="试验",before=2)
    await call("word_edit",w,index=2,text="本次试验",level=0,cn="宋体",latin="Arial",spacing=1.5,first_indent_pt=24,before_pt=3,after_pt=4)
    assert (await call("word_replace",w,find="试验",replacement="模拟"))["changes"]==2
    await call("word_table",w,rows=[["a","b"],["3","4"]])
    await call("word_image",w,filename=str(out/"check.png"))
    await call("word_caption",w,text="测试")
    await call("word_header_footer",w,header="报告",footer="测试",page_number=True)
    await call("word_break",w)
    await call("word_insert",w,text="下一页",level=2)
    for _ in range(2): assert "下一页" in (await call("word_toc",w))["preview"]
    assert (await call("word_read",w))["pages"]>=2
    await call("word_pdf",w,filename=str(out/"word.pdf"))
    await call("office_save_as",w,filename=str(out/"sandbox.docx"))
    await call("office_close",w,discard=True)
    log("Word smoke PASS")
    await smoke_excel()

async def smoke_excel():
    x=(await call("excel_create"))["doc"]
    for action in ("rename","add"):
        await call("excel_sheets",x,action=action,new_name=action)
    await call("excel_sheets",x,action="activate",sheet="rename")
    await call("excel_sheets",x,action="delete",sheet="add",confirm=True)
    csv=out/"input.csv"
    csv.write_text("Time,X\n0,5\n1,3\n2,4\n",encoding="utf-8-sig")
    await call("excel_csv",x,filename=str(csv))
    await call("excel_write",x,start="D1",rows=[["=1+1"],["-2+2"]])
    assert (await call("excel_read",x,address="D1"))["values"]==[["=1+1"]]
    await call("excel_formula",x,address="C1",formula='=WEBSERVICE("test")',reject=True)
    assert (await call("excel_formula",x,address="C2:C4",formula="=B2^2"))["last"]==16
    await call("excel_style",x,address="C2:C4",significant=3,autofit=True)
    await call("excel_filter_sort",x,address="A1:C4",field=2,sort="asc")
    values=(await call("excel_read",x,address="B2:B4"))["values"]
    log("sort",values)
    assert values==[[3],[4],[5]]
    assert (await call("excel_filter_sort",x,address="A1:C4",field=2,criteria=">3"))["filtered"]
    await call("excel_filter_sort",x,address="A1:C4",clear=True)
    for kind in ["line","scatter","column"]:
        v=await call("excel_chart",x,address="A1:B4",title=kind,kind=kind)
        assert v["series"]==1 and v["kind"]=={"line":4,"scatter":-4169,"column":51}[kind]
    await call("excel_pdf",x,address="A1:C4",filename=str(out/"excel.pdf"))
    await call("office_save_as",x,filename=str(out/"sandbox.xlsx"))
    await call("office_close",x,discard=True)
    log("Excel smoke PASS")


async def samples(reopen=True):
    for k,file in list(paths.items()):
        if file.exists(): paths[k]=file.with_stem(file.stem+"_"+tag)
    for k,fn in [("ppt",make_ppt),("word",make_word),("excel",make_excel)]:
        if "only" in sys.argv and k not in sys.argv: continue
        await status(k)
        d=(await call(k+"_create"))["doc"]
        await fn(d)
        file=paths[k]
        await call("office_save_as",d,filename=str(file))
        log("created",file)
        await call("office_close",d)
        if reopen: await check_open(k,file)

async def make_ppt(d):
    await call("ppt_slide",d)
    async def add(name,text,x,y,w,h,size,**kw):
        return await call("ppt_add",d,slide=1,name=name,text=text,x=x,y=y,width=w,height=h,size=size,**kw)
    await add("Title","UAV Autonomous Navigation System",44,48,875,58,36,bold=True,align="left",color="#112E49")
    await add("Subtitle","The planner uses a local map and the UAV’s position to compute a flight path",46,111,880,43,19,align="left",color="#415C73")
    names=["Perception","Planning","Control"]
    for i,(name,fill,desc) in enumerate(zip(names,["#20486E","#116F70","#235B83"],
        ["Estimate position and map obstacles with LiDAR and IMU data.",
         "Find a collision-free path that respects the UAV’s speed limits.",
         "Adjust thrust and attitude to track the planned trajectory."])):
        x=52+300*i
        await add(name,name,x,219,256,76,24,kind="rectangle",fill=fill,color="#FFFFFF",bold=True)
        await add(name+" detail",desc,x-4,308,264,105,17,color="#294459")
    for op in ("middle","equal_x"):
        await call("ppt_layout",d,slide=1,names=names,action=op)
    for a,b in zip(names,names[1:]):
        await call("ppt_connect",d,slide=1,source=a,target=b,color="#365574",weight=2.5)
    await call("ppt_export",d,filename=str(out/"navigation.png"))
    await call("ppt_export",d,filename=str(out/"navigation.pdf"))

async def make_word(d):
    assert (await call("word_page",d))=={"width_mm":210,"height_mm":297}
    async def para(text,level=0):
        return await call("word_insert",d,text=text,level=level)
    await call("word_header_footer",d,header="无人机自主导航研究",page_number=True)
    await para("无人机三维飞行轨迹模拟分析",-1)
    await para("1  研究目的与方法",1)
    await para("本报告用一段模拟航迹说明如何从位置记录中区分水平运动与高度变化。所有数据均为数学模型生成的示例，不代表实机飞行结果。")
    await para("1.1  坐标定义与采样方法",2)
    await para("以起飞点为原点，X、Y 轴分别指向东、北，Z 轴竖直向上。每隔 1 秒记录一次位置，从第 0 秒到第 20 秒共采集 21 个样本。距离单位为米。")
    await para("无人机沿东向以 0.8 米每秒匀速前进，北向位置按正弦曲线变化，振幅为 3 米，周期为 20 秒。前 5 秒匀速爬升至 5 米，此后保持高度。")
    await para("2  轨迹特征",1)
    await para("2.1  关键时刻的位置",2)
    await call("word_caption",d,label="表",text="模拟航迹的五个采样点")
    await call("word_table",d,rows=[["时间（s）","X（m）","Y（m）","Z（m）"]]+[[str(t),f"{x:.1f}",f"{y:.1f}",f"{z:.1f}"] for t,x,y,z in data()[::5]])
    body=await para("第 5 秒和第 15 秒的北向位置分别为 3 米和 −3 米，横向跨度为 6 米。第 20 秒，无人机回到东西向坐标轴上，东向位移为 16 米。")
    await call("word_edit",d,index=body["index"],before_pt=8)
    await para("模拟轨迹没有引入风扰动或定位误差。若要评估控制器的跟踪精度，还需在同一时间基准下比较参考轨迹与实测轨迹。")
    v=await call("word_read",d)
    log("word pages",v["pages"],"tables",v["tables"])
    await call("word_pdf",d,filename=str(out/"report.pdf"))

def data():
    return [[t,round(.8*t,3),round(3*math.sin(math.pi*t/10),3) or 0,min(t,5)] for t in range(21)]

async def make_excel(d):
    await call("excel_sheets",d,action="rename",new_name="模拟数据")
    await call("excel_write",d,start="A1",rows=[["模拟数据：无人机三维轨迹"]])
    await call("excel_write",d,start="A2",rows=[["时间单位：秒    坐标单位：米    采样间隔：1 秒"]])
    await call("excel_write",d,start="A3",rows=[["Time","X","Y","Z"]]+data())
    async def style(address,**kw): await call("excel_style",d,address=address,**kw)
    await style("A1:D24",column_width=12,row_height=19,font="微软雅黑",size=10)
    await style("A1:D1",bold=True,color="#153D63",size=15,row_height=30)
    await style("A2:D2",color="#40637C",row_height=23)
    await style("A3:D3",fill="#164969",color="#FFFFFF",bold=True,align="center",row_height=23)
    await style("A4:D24",align="center")
    await style("B4:D24",number_format="0.000")
    for row in range(4,25,2): await style(f"A{row}:D{row}",fill="#EDF5F9")
    chart=await call("excel_chart",d,address="A3:D24",title="无人机三轴位置随时间的变化（模拟数据）",x=345,y=53,width=500,height=330,x_label="时间（秒）",y_label="位置（米）")
    assert chart["series"]==3 and chart["kind"]==4
    assert (await call("excel_read",d,address="A4:D24"))["values"]==data()
    await call("excel_pdf",d,address="A1:D24",filename=str(out/"trajectory-data.pdf"))

async def main():
    global session
    cfg=StdioServerParameters(command=sys.executable,args=["-I","-B","-X","utf8",str(base/"server.py")])
    async with stdio_client(cfg) as streams,ClientSession(*streams) as c:
        session=c
        init=await c.initialize()
        tools=(await c.list_tools()).tools
        log("handshake",init.protocolVersion,init.serverInfo.name,len(tools),out)
        assert init.serverInfo.name=="office"
        allnames={t.name for t in tools}
        try:
            if "excel-smoke" in sys.argv: await smoke_excel()
            if "smoke" in sys.argv: await smoke()
            if "samples" in sys.argv or "reopen" in sys.argv:
                await samples(reopen="reopen" not in sys.argv)
            if "reopen" in sys.argv:
                import shutil
                for k,file in paths.items():
                    copy=out/("check_"+k+file.suffix)
                    shutil.copyfile(file,copy)
                    await check_open(k,copy)
            if "smoke" in sys.argv and "reopen" in sys.argv: assert passed==allnames
            log("PASS",len(passed),"not called in this run:",sorted(allnames-passed))
        finally:
            for d in owned.copy():
                try: await call("office_close",d,discard=True)
                except Exception as e: log("cleanup",e)
            (out/"results.json").write_text(json.dumps(dict(protocol=init.protocolVersion,tools=sorted(allnames),passed=sorted(passed),calls=calls),indent=2))
if __name__=="__main__": asyncio.run(main())
