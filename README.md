<h1 align="center">Office MCP for Windows</h1>

<p align="center">
  <strong>在桌面版 PowerPoint、Word 和 Excel 里，直接编辑原生对象。</strong><br>
  <sub>Windows COM &nbsp;·&nbsp; Python 3.13 &nbsp;·&nbsp; MCP over stdio &nbsp;·&nbsp; MIT</sub>
</p>

<p align="center">
  <a href="#快速开始">快速开始</a> &nbsp; / &nbsp;
  <a href="#运行示例">运行示例</a> &nbsp; / &nbsp;
  <a href="#工具索引">工具索引</a> &nbsp; / &nbsp;
  <a href="#使用边界">使用边界</a>
</p>

Office MCP 是一个本地 [Model Context Protocol](https://modelcontextprotocol.io/) 服务。它通过 Windows COM 调用你已安装的 Office。你可以让 MCP 客户端接手正在编辑的文档，随后在 Office 中继续拖动形状、修改公式或更新目录。

| 应用 | 可以直接交给客户端的任务 | 可编辑的结果 |
| --- | --- | --- |
| **PowerPoint** | 将感知、规划、控制画成三个等距模块，用箭头连接 | 独立形状、文本框、连接线 |
| **Word** | 把实验记录排成 A4 报告，给表格加题注，生成目录 | 标题样式、编号域、目录域 |
| **Excel** | 导入轨迹 CSV，以时间为横轴绘制 X、Y、Z 三条曲线 | 工作表、数值公式、原生图表 |

> **运行条件**　需要已登录的 Windows 桌面和可正常启动的 Office 桌面应用。服务通过标准输入输出通信，无需开放网络端口。请只连接可信客户端，并为它指定独立的文档目录。

## 快速开始

### 1. 安装服务

准备 Git、PowerShell 7 和 **CPython 3.13 x64**。在 PowerShell 中运行以下命令。示例将代码和可读写的文档分开放置。

```powershell
$Repo = Join-Path $HOME 'MCP\Office-MCP'
$ResearchRoot = Join-Path $HOME 'OfficeDocuments'
$PythonPath = (Get-Command python.exe -CommandType Application | Select-Object -First 1).Source

if (Test-Path -LiteralPath $Repo) { throw '请先检查已有仓库目录' }
git clone https://github.com/kevintjq/office-mcp.git $Repo
if ($LASTEXITCODE) { throw '克隆失败' }

New-Item -ItemType Directory -Path $ResearchRoot -Force | Out-Null
Set-Location -LiteralPath $Repo
.\setup.ps1 -ResearchRoot $ResearchRoot -PythonPath $PythonPath
```

如果默认 Python 版本不匹配，请把 `$PythonPath` 改为 3.13 x64 解释器的完整路径。[安装脚本](setup.ps1) 在仓库内创建 `.venv`，按 [锁定版本](requirements.lock) 安装依赖，并将文档根目录写入本机的 `office.local.json`。文档目录不能是盘符根目录，也不能经过符号链接或目录联接。

### 2. 连接 MCP 客户端

在同一 PowerShell 窗口运行以下命令，生成包含本机绝对路径的 JSON 配置。将 `office` 条目合并到客户端已有的 `mcpServers` 中。如果客户端使用表单，请选择 **stdio** 并分别填写 `command` 和各项 `args`。

```powershell
@{
    mcpServers = @{
        office = @{
            command = Join-Path $Repo '.venv\Scripts\python.exe'
            args = @('-I', '-B', '-X', 'utf8', (Join-Path $Repo 'server.py'))
        }
    }
} | ConvertTo-Json -Depth 5
```

### 3. 验证连接

重新加载客户端后，发送这条指令：

> 调用 office_status，分别查询 ppt、word 和 excel 的版本及打开的文档数量。不要新建、保存或关闭文档。

状态查询可能启动应用，并返回已打开的文档名。分享日志前请检查其中的文件名和路径。

## 运行示例

在仓库目录中运行以下命令，无需先配置 MCP 客户端。脚本会启动真实的桌面应用，使用模拟飞行数据生成示例文件。

```powershell
.\start.ps1 -Samples
```

打开文档根目录下的 `99_Temp\Office\`，查看本次运行的独立子目录。[示例脚本](verify.py) 展示了三种操作：

- **PowerPoint**　移动导航流程图中的模块，检查连接线是否跟随。对照 `navigation.png` 和 `navigation.pdf` 查看导出效果。
- **Word**　查看模拟航迹采样表及自动编号的表题，对照 `report.pdf` 检查分页。
- **Excel**　修改一个坐标值，观察三轴位置图表的变化。`trajectory-data.pdf` 仅导出数据区域。

### 编辑已打开的文件

例如，在 PowerPoint 中打开上一节生成的 `Office_MCP_Test.pptx`，然后告诉客户端：

> 核对当前演示文稿名为 Office_MCP_Test.pptx，先另存为 navigation-review.pptx。读取第一页对象名称，列出三个主要模块的位置，等我确认后再调整间距。

客户端先调用 `office_status`，再用 `office_attach` 的 `expected_name` 核对目标。后续调用都要传入返回的 `doc`，重连后需要重新获取。若同时运行多个 Office 实例，请先核对当前文档。COM 不保证能枚举所有实例。

**编辑会直接反映在桌面窗口中。** 保护原件时请先另存副本。文件路径须为授权目录内的本机绝对路径，父目录必须已存在。保存和导出需要使用新文件名。

## 工具索引

共 **38** 个工具。展开任一组查看具体调用名称。幻灯片、段落和工作表序号从 1 开始。

<details>
<summary><strong>文档管理</strong> · 5 个工具</summary>

- `office_status` 查询应用版本、打开的文档和当前活动文档。必要时启动空实例。
- `office_attach` 核对活动文档文件名后，连接已在桌面打开的授权目录内普通文档。不会关闭它。
- `office_open` 打开本地普通 pptx/docx/xlsx，禁止宏及外部关系。返回 doc。
- `office_save_as` 另存为全新 .pptx/.docx/.xlsx 文件，不覆盖现有文件。
- `office_close` 仅关闭本服务新建或打开的文档。丢弃未保存内容必须明确指定 discard。

</details>

<details>
<summary><strong>PowerPoint</strong> · 10 个工具</summary>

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

</details>

<details>
<summary><strong>Word</strong> · 13 个工具</summary>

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

</details>

<details>
<summary><strong>Excel</strong> · 10 个工具</summary>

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

</details>

## 使用边界

- Windows 上的轻量验证覆盖 CPython 3.13.7 x64、独立环境重建、38 项工具发现及三个 Office 16.0 应用的状态查询。没有逐项重跑编辑和导出场景。
- 仅接受配置根目录内普通无宏 pptx、docx、xlsx，拒绝重解析路径、外部关系、宏、部分嵌入对象和数据连接。检查文档包后打开，临时禁用自动化宏，Word 禁止打开更新链接，Excel 使用 UpdateLinks=0。请只处理可信文档。对原本已打开的文档无法追溯打开时的事件，外部插件和用户手工操作不由本服务控制。
- 只在专用 STA 线程访问 COM。关闭工具不接收外部文档；有未保存改动需明确 discard。断开不代用户丢弃有内容的窗口。异常终止、加载项或 Office 弹窗可能延迟释放。服务不强杀进程。
- PPT 几何单位为磅，连接点按矩形设计；SVG 限静态子集。Word 基于正文段落序号，表格、目录也会影响编号；查找替换仅针对正文的普通文字。Excel 单次 5 万格，仅本表 A1 数值公式和 excel.py 的 FUNCTIONS 白名单，不支持宏、跨工作簿公式；significant 仅改变显示。未覆盖所有参数组合、各版本 Office、多人协作或多个同类实例。

<details>
<summary><strong>离线安装、诊断与换机</strong></summary>

- 离线安装时给 `setup.ps1` 传入 `-Wheelhouse` 和包含匹配 wheel 文件的目录。已有虚拟环境仅做依赖及导入检查。

- `.\start.ps1` 启动 STDIO 服务，手动启动时会等待客户端输入。服务使用与仓库同级的 `Temp` 存放运行临时文件，需有写权限。
- `.\start.ps1 -Samples` 生成模拟文档，`-Verify` 执行完整桌面验收。两者直接使用本仓库的服务，输出位于科研根的 `99_Temp\Office` 独立批次。日常检查只需查询状态。
- 换机请在新路径重新克隆、运行初始化脚本并更新客户端入口。不要复制虚拟环境。变更已配置的根目录前，停止服务并另存现有 `office.local.json`，移走旧配置后重新初始化。工作文档需单独备份。
- [requirements.txt](requirements.txt) 列出直接依赖。升级时用独立环境验证，再通过 `python -m pip freeze` 更新锁文件并核对差异。锁文件记录版本，不保证包源可用性。

</details>

<details>
<summary><strong>贡献与版本管理</strong></summary>

只维护 `main`。日常直接在 `main` 开发、提交和推送，使用英文 Conventional Commits 标题记录变更。同步前运行 `git fetch origin`，核对差异后用 `git merge --ff-only origin/main` 快进。历史分叉时先检查双方提交，禁止强推或改写已提交的历史。

正式版本用 Git Tag 标识。保留已有标签，不为日常修改打标签。只有维护者明确要求时才创建分支、标签或 Release。发现其他分支时，先用 `git branch -a --no-merged main` 检查未合并工作，不自动删除分支。

公开提交前核对 `git diff --cached`、作者邮箱和许可。仓库只跟踪白名单内的源码、脚本、依赖清单、文档及许可证。本机路径、认证信息、虚拟环境、日志和生成的文档不得提交。

</details>

## 许可

项目自有源码采用 [MIT License](LICENSE)。直接依赖 MCP Python SDK（MIT）、pywin32（PSF，部分组件另有许可）和 defusedxml（PSF License 2.0）由使用者安装，各自的许可随发行包提供。本仓库不分发这些依赖或 Microsoft Office。
