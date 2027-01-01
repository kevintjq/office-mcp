# Office MCP for Windows

Office MCP 通过 Windows COM 操作桌面版 PowerPoint、Word 和 Excel。MCP 客户端通过本地标准输入输出（STDIO）调用 38 个工具，可编辑原生对象、读取表格、排版和导出文件。服务只允许在指定目录内读写受支持的文档，不监听网络端口。

## 安装与启动

需要已登录的交互式 Windows 桌面、可正常启动的 Microsoft Office 桌面应用、PowerShell 7、Git 和 CPython 3.13 x64。请将 `$ResearchRoot` 设为已存在且允许服务访问的专用目录。

```powershell
$McpRoot = Join-Path $HOME 'MCP'
$ResearchRoot = Join-Path $HOME 'Research'
$PythonPath = (Get-Command python.exe -CommandType Application | Select-Object -First 1).Source
$Repo = Join-Path $McpRoot 'Office-MCP'
if (Test-Path -LiteralPath $Repo) { throw '请先核对已有目录' }
git clone --branch main https://github.com/kevintjq/office-mcp.git $Repo
if ($LASTEXITCODE) { throw '克隆失败' }
Set-Location -LiteralPath $Repo
.\setup.ps1 -ResearchRoot $ResearchRoot -PythonPath $PythonPath
```

初始化脚本在仓库内新建 `.venv`，按 [requirements.lock](requirements.lock) 安装二进制包。离线安装可加 `-Wheelhouse` 指向包含全部匹配 wheel 的目录。已有虚拟环境仅做依赖和导入检查。`office.local.json` 只保存本机允许访问的根目录。配置缺失、路径无效或根目录经过联接时，服务拒绝启动。

在支持 STDIO 的 MCP 客户端设置服务名 `office`。用下列 PowerShell 命令生成客户端需要的可执行文件和参数。每个参数作为独立字符串传入。

```powershell
@{
    command = Join-Path $Repo '.venv\Scripts\python.exe'
    args = @('-I', '-B', '-X', 'utf8', (Join-Path $Repo 'server.py'))
} | ConvertTo-Json
```

重启客户端，检查服务工具列表，并分别调用 `office_status`，参数 `application` 取 `ppt`、`word`、`excel`。状态查询可能启动空实例，返回值包括当前文档名称。只连接可信客户端，共享日志之前先去掉私人信息。

## 使用

- “连接我指定的 PowerPoint，先另存到指定项目的新文件，再将第一页的三个模块水平等距分布。”
- “创建 A4 Word 报告，宋体正文、Times New Roman 英文、1.5 倍行距。先列提纲再排版。”
- “把指定目录中的轨迹 CSV 导入新工作簿，用 Time 作为横轴绘制 X、Y、Z 折线图。”

office_status(application="ppt"、"word" 或 "excel") 返回应用版本和当前文件名。对已打开并保存的文件，使用 office_attach 并传 expected_name；新建用各应用 create，打开用 office_open。后续始终使用返回的 doc 编号，重连后重新获取。文档改动直接在桌面可见。先另存新文件再编辑可保护原稿。只用本地绝对路径，父目录须存在，所有保存和导出均拒绝同名覆盖。当前实例由 Windows COM 注册表中的活动对象决定，多开时先切换到目标窗口再移开焦点；不保证枚举所有进程。若有对话框请先处理。

## 工具清单（38 项）

### 通用

- `office_status` 查询应用版本、打开的文档和当前活动文档。必要时启动空实例。
- `office_attach` 核对活动文档文件名后，连接已在桌面打开的科研目录内普通文档。不会关闭它。
- `office_open` 打开本地普通 pptx/docx/xlsx，禁止宏及外部关系。返回 doc。
- `office_save_as` 另存为全新 .pptx/.docx/.xlsx 文件，不覆盖现有文件。
- `office_close` 仅关闭本服务新建或打开的文档。丢弃未保存内容必须明确指定 discard。

### PowerPoint

- `ppt_create` 新建演示文稿，默认 16:9，坐标和尺寸用磅。
- `ppt_inspect` 读取幻灯片数量、页面尺寸及指定页的对象名称、类型、位置和文本。
- `ppt_slide` 增加空白页，或复制、删除指定页。删除需要 confirm。
- `ppt_add` 添加独立可编辑文本框或带文字的原生形状。name 应唯一。
- `ppt_edit` 按名称修改形状位置、尺寸、文字和字体。只设置传入的属性。
- `ppt_connect` 连接两个形状并吸附两端，默认从左到右带箭头，vertical 表示从上到下。
- `ppt_layout` 对齐、等距分布、组合或取消组合。ungroup 传一个组名。
- `ppt_image` 嵌入 PNG、JPEG 或静态 SVG。
- `ppt_table` 从二维数组创建可编辑的 PowerPoint 表格。
- `ppt_export` 导出全部为 PDF，或指定单页为 PNG/JPG。

### Word

- `word_create` 新建 Word 文档。
- `word_read` 读取页数、表格数、目录数及正文段落（含表格单元格段落）。
- `word_page` 设置纵向 A4 和四边页边距，单位毫米。
- `word_insert` 插入一个段落。默认追加。level=-1 文档标题，0 正文，1~9 内置标题级别。
- `word_edit` 修改指定段落及标题层级、中英文字体、字号、倍数行距、段前后距离及缩进（磅）。
- `word_table` 追加可编辑表格，首行为重复表头。
- `word_image` 在末尾嵌入图片，保持纵横比。
- `word_break` 追加分页符。
- `word_header_footer` 设置指定节主页眉、页脚，按需在页脚插入居中页码。
- `word_replace` 正文区区分大小写的字面查找替换，跳过域。
- `word_caption` 在末尾插入带 Word SEQ 自动编号域的图注或表题。
- `word_toc` 在开头生成或更新第一个目录，只更新目录域。
- `word_pdf` 导出 PDF，不更新外部链接。

### Excel

- `excel_create` 新建只有一张工作表的本地工作簿。
- `excel_sheets` 查询或管理工作表。add、rename 用 new_name，删除需指定名称并确认。
- `excel_read` 返回 A1 区域的二维值与公式。省略工作表名时使用该工作簿活动表。
- `excel_write` 批量写入字面值，start 为左上角单元格。公式另用 excel_formula。
- `excel_csv` 导入 UTF-8/GB18030 CSV，数字转数值，公式类输入按文本写入。
- `excel_formula` 写入本表 A1 数值公式，如 =SQRT(B2^2+C2^2)；区域自动向下或向右填充。
- `excel_style` 设置格式、自动行高列宽；significant 用科学计数法显示有效位，不截断数据。
- `excel_chart` 创建原生图表。数据首行为列名，首列为横轴，其余列各为一个系列。位置单位磅。
- `excel_filter_sort` 对含表头区域排序、筛选或清除筛选。field 从区域首列 1 起算，criteria 如 >5。
- `excel_pdf` 将指定区域导出 PDF。

## 验收与边界

- Windows 上的轻量验证覆盖 CPython 3.13.7 x64、独立环境重建、38 项工具发现及三个 Office 16.0 应用的状态查询。没有逐项重跑编辑和导出场景。
- 仅接受配置根目录内普通无宏 pptx、docx、xlsx，拒绝重解析路径、外部关系、宏、部分嵌入对象和数据连接。检查文档包后打开，临时禁用自动化宏，Word 禁止打开更新链接，Excel 使用 UpdateLinks=0。请只处理可信文档。对原本已打开的文档无法追溯打开时的事件，外部插件和用户手工操作不由本服务控制。
- 只在专用 STA 线程访问 COM。关闭工具不接收外部文档；有未保存改动需明确 discard。断开不代用户丢弃有内容的窗口。异常终止、加载项或 Office 弹窗可能延迟释放。服务不强杀进程。
- PPT 几何单位为磅，连接点按矩形设计；SVG 限静态子集。Word 基于正文段落序号，表格、目录也会影响编号；查找替换仅针对正文的普通文字。Excel 单次 5 万格，仅本表 A1 数值公式和 excel.py 的 FUNCTIONS 白名单，不支持宏、跨工作簿公式；significant 仅改变显示。未覆盖所有参数组合、各版本 Office、多人协作或多个同类实例。

## 维护与换机

- `.\start.ps1` 启动 STDIO 服务，手动启动时会等待客户端输入。服务使用仓库同级的 `Temp` 存放运行临时文件，需有写权限。
- `.\start.ps1 -Samples` 生成模拟文档，`-Verify` 执行完整桌面验收。两者直接使用本仓库的服务，输出位于科研根的 `99_Temp\Office` 独立批次。日常检查只需查询状态。
- 换机请在新路径重新克隆、运行初始化脚本并更新客户端入口。不要复制虚拟环境。变更已配置的根目录前，停止服务并另存现有 `office.local.json`，移走旧配置后重新初始化。工作文档需单独备份。
- [requirements.txt](requirements.txt) 列出直接依赖。升级时用独立环境验证，再通过 `python -m pip freeze` 更新锁文件并核对差异。锁文件记录版本，不保证包源可用性。

## Git 管理

只维护 `main`。日常直接在 `main` 开发、提交和推送，用 commit 记录变更。同步前运行 `git fetch origin`，核对差异后用 `git merge --ff-only origin/main` 快进。历史分叉时先检查双方提交，禁止强推或改写已提交的历史。

正式版本用 Git Tag 标识。保留已有标签，不为日常修改打标签。只有维护者明确要求时才创建分支、标签或 Release。发现其他分支时，先用 `git branch -a --no-merged main` 检查未合并工作，不自动删除分支。

公开提交前核对 `git diff --cached`、作者邮箱和许可。仓库只跟踪白名单内的源码、脚本、依赖清单、文档及许可证。本机路径、认证信息、虚拟环境、日志和生成的文档不得提交。

## 许可

项目自有源码采用 [MIT License](LICENSE)。直接依赖 MCP Python SDK（MIT）、pywin32（PSF，部分组件另有许可）和 defusedxml（PSF License 2.0）由使用者安装，各自的许可随发行包提供。本仓库不分发这些依赖或 Microsoft Office。
