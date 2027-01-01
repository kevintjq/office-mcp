import gc, uuid, functools, threading, queue, traceback, time
from concurrent.futures import Future
from contextlib import contextmanager
import pythoncom
import win32com.client as com
from mcp.server.fastmcp import FastMCP
from guard import ROOT, check, path, EXT, package
from typing import Literal

App=Literal["ppt","word","excel"]
spec={"ppt":("PowerPoint","Presentations","ActivePresentation","POWERPNT.EXE"),
      "word":("Word","Documents","ActiveDocument","WINWORD.EXE"),
      "excel":("Excel","Workbooks","ActiveWorkbook","EXCEL.EXE")}
mcp=FastMCP("office",log_level="WARNING",instructions=f"Local Office. Call office_status then office_attach for an open file or *_create/office_open. Use the returned doc ID explicitly. All paths absolute under {ROOT}. Use {ROOT/'99_Temp'/'Office'} for temporary research tests. Units: points unless indicated; slide, paragraph and worksheet indexes start at 1. Never discard edits without permission.")
apps={}
retired={}
docs={}
jobs=queue.Queue()

def worker():
    pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
    try:
        while True:
            pythoncom.PumpWaitingMessages()
            try: job=jobs.get(timeout=.15)
            except queue.Empty: continue
            if job is None: break
            fn,args,kw,f=job
            try:
                result=fn(*args,**kw)
                f.set_result(result if result is not None else {"ok":True})
            except Exception as ex:
                if not isinstance(ex,ValueError): traceback.print_exc()
                f.set_exception(ValueError(str(ex)))
    finally:
        docs.clear()
        for k,(a,owned) in list(apps.items()):
            try:
                if owned and not getattr(a,spec[k][1]).Count:
                    release_empty(k)
                elif owned and not a.Visible:
                    a.Visible=True
            except Exception: pass
        apps.clear()
        a=None
        gc.collect()
        pythoncom.CoUninitialize()

def tool(fn):
    @functools.wraps(fn)
    def call(*a,**kw):
        f=Future()
        jobs.put((fn,a,kw,f))
        return f.result()
    mcp.tool()(call)
    return fn

def run():
    t=threading.Thread(target=worker,daemon=True)
    t.start()
    try: mcp.run(transport="stdio")
    finally:
        jobs.put(None)
        t.join(20)

def app(k):
    if k in apps:
        try:
            a=apps[k][0]
            _=a.Version
            return a
        except pythoncom.com_error as e:
            if e.hresult not in (-2147417848,-2147023174,-2147220995): raise
            del apps[k]
    name,_,_,exe=spec[k]
    prog=name+".Application"
    if k in retired:
        wmi=com.GetObject("winmgmts:")
        for _ in range(35):
            if not list(wmi.ExecQuery("SELECT ProcessId FROM Win32_Process WHERE Name='"+exe+"'")): break
            time.sleep(.15)
        retired.pop(k,None)
    try:
        a=com.GetActiveObject(prog)
        owned=False
    except pythoncom.com_error:
        wmi=com.GetObject("winmgmts:")
        for _ in range(12):
            existing=list(wmi.ExecQuery("SELECT ProcessId FROM Win32_Process WHERE Name='"+exe+"'"))
            if not existing: break
            time.sleep(.2)
            try:
                a=com.GetActiveObject(prog)
                apps[k]=(a,False)
                return a
            except pythoncom.com_error: pass
        check(not existing, "检测到未就绪的 Office 进程。请先切换到其他窗口，让 Office 注册 COM，然后重试。")
        a=com.DispatchEx(prog)
        owned=True
    apps[k]=(a,owned)
    return a

def remember(k,d,owned):
    for key,(kind,obj,_) in docs.items():
        if kind==k and obj._oleobj_==d._oleobj_: return {"doc":key,"name":d.Name}
    key=k+"-"+uuid.uuid4().hex[:12]
    docs[key]=(k,d,owned)
    return {"doc":key,"name":d.Name}

def get(doc,k=None):
    check(doc in docs,"文档 ID 无效，请先创建或连接文档")
    kind,d,_=docs[doc]
    check(k is None or kind==k,"文档类型不匹配")
    if d.Path: path(d.FullName,EXT[kind])
    return d

@contextmanager
def setting(obj,key,value):
    old=getattr(obj,key)
    try:
        setattr(obj,key,value)
        yield
    finally: setattr(obj,key,old)

def release_empty(k):
    a,owned=apps[k]
    if not owned: return
    try:
        if getattr(a,spec[k][1]).Count: return
        if k=="excel" and a.Windows.Count: return
        if a.ProtectedViewWindows.Count: return
        a.Quit()
        retired[k]=True
        del apps[k]
    except pythoncom.com_error:
        # Closing the last presentation can already have disconnected PowerPoint.
        try: _=a.Version
        except pythoncom.com_error: apps.pop(k,None)

@tool
def office_status(application:App):
    """查询应用版本、打开的文档和当前活动文档。必要时启动空实例。"""
    a=app(application)
    coll=getattr(a,spec[application][1])
    try: active=getattr(a,spec[application][2]).Name
    except Exception: active=None
    result={"version":a.Version,"active":active,"open":[d.Name for d in coll],"count":coll.Count}
    if not result["count"] and not a.Visible and application=="excel": release_empty(application)
    return result

@tool
def office_attach(application:App, expected_name:str):
    """核对活动文档文件名后，连接已在桌面打开的科研目录内普通文档。不会关闭它。"""
    a=app(application)
    d=getattr(a,spec[application][2])
    check(d and d.Name==expected_name and d.Path,"切换到目标文档，确认已保存且名称匹配")
    package(path(d.FullName,EXT[application]))
    return remember(application,d,False)

@tool
def office_open(application:App, filename:str):
    """打开本地普通 pptx/docx/xlsx，禁止宏及外部关系。返回 doc。"""
    f=package(path(filename,EXT[application]))
    a=app(application)
    check(all(d.Name.casefold()!=f.split("\\")[-1].casefold() for d in getattr(a,spec[application][1])),"同名文件已打开，请使用 office_attach")
    with setting(a,"AutomationSecurity",3):
        if application=="excel":
            with setting(a,"EnableEvents",False):
                d=a.Workbooks.Open(f,0,False,AddToMru=False)
        elif application=="word":
            with setting(a.Options,"UpdateLinksAtOpen",False):
                d=a.Documents.Open(f,ConfirmConversions=False,ReadOnly=False,AddToRecentFiles=False)
        else:
            d=a.Presentations.Open(f,0,0,-1)
    a.Visible=True
    return remember(application,d,True)

@tool
def office_save_as(doc:str,filename:str):
    """另存为全新 .pptx/.docx/.xlsx 文件，不覆盖现有文件。"""
    d=get(doc)
    k=docs[doc][0]
    f=path(filename,EXT[k],True)
    if k=="ppt": d.SaveAs(f,24)
    elif k=="word": d.SaveAs2(f,12,AddToRecentFiles=False)
    else: d.SaveAs(f,51)
    return {"file":path(f,EXT[k]),"name":d.Name}

@tool
def office_close(doc:str,discard:bool=False):
    """仅关闭本服务新建或打开的文档。丢弃未保存内容必须明确指定 discard。"""
    d=get(doc)
    k,_,owned=docs[doc]
    check(owned,"不能关闭原本打开的文档")
    check(d.Saved or discard,"存在未保存修改")
    if k=="ppt":
        if discard: d.Saved=-1
        d.Close()
    else: d.Close(0)
    del docs[doc]
    d=None
    release_empty(k)
    return {"closed":doc}
