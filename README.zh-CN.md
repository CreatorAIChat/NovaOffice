# NOVA OFFICE

一个用 **C# / .NET Framework 4.8 / Windows Forms** 手写的桌面办公套件：文字文档、电子表格、幻灯片、邮件、笔记、数据库、出版物七类应用，并内置 **AI 创作**、**模板资源库**、**多语言界面**、**界面缩放** 与 **Ctrl+K 快捷命令面板**。
界面主体由 **GDI+ 自绘**，文本输入使用原生 TextBox 作为输入法 / 剪贴板桥接；**不依赖任何第三方 UI 库**（无 DevExpress、无 SunnyUI、无 ImGui）。
**不依赖 Microsoft Office、WPS 或任何 COM 组件**：doc/docx、xls/xlsx、ppt/pptx 全部由程序内置解析与生成（旧版二进制格式为只读导入）。
配色为简约科技风：纯黑 `#0A0A0C` + 灰白纸面 `#F4F5F7` + 薄荷绿 `#00D09C`。

代码以 **MIT License** 开源；模板与第三方资源保留各自许可，详见 `LICENSE` 与 `NOTICE.md`。

![安装程序 · 自动识别地区语言](docs/m8-setup-zh.png)
![开始页 · 七类应用](docs/m12-probe/m12-start.png)
![邮件 · EML 与附件](docs/m12-probe/m12-mail.png)
![笔记 · 多页富文本](docs/m12-probe/m12-notes.png)
![数据库 · 多表与记录](docs/m12-probe/m12-database.png)
![出版物 · 页面对象](docs/m12-probe/m12-publisher.png)
![文字文档 · 页眉页脚与页码](docs/m9-doc-chrome.png)
![文字文档 · 批注锚定](docs/m9-doc-comments.png)
![文字文档 · 内嵌图片](docs/m13-probe/m13-image-ui.png)
![电子表格 · 单元格批注](docs/m13-probe/m13-comment-ui.png)
![电子表格 · 原生图表](docs/m17-probe/m17-sheet-chart.png)
![电子表格 · 图表拖动缩放](docs/m19-probe/m19-chart-drag.png)
![演示文稿 · 图表与动画](docs/m17-probe/m17-ppt-chart.png)
![文字文档 · 修订与样式](docs/m23-probe/m23-doc-review.png)
![文字文档 · 分节符与分节设置](docs/m23-probe/m23-doc-sections.png)
![电子表格 · 透视表](docs/m23-probe/m23-pivot.png)
![演示文稿 · SmartArt 与母版占位符](docs/m23-probe/m23-smartart-master.png)
![电子表格 · 数据验证与条件格式](docs/m9-sheet-data.png)
![演示文稿 · 切换与演讲者备注](docs/m9-slide-design.png)
![对话框 · 条件格式](docs/m9-conditional-dialog.png)
![对话框 · 批注](docs/m9-comments-dialog.png)
![对话框 · 演讲者备注](docs/m9-notes-dialog.png)
![对话框 · NOVA 消息确认框](docs/m29-probe/m29-confirm.png)
![对话框 · 150% 界面缩放](docs/m30-probe/m30-effects-150.png)
![文字文档 · Office 式页签](docs/m8-doc-start.png)
![电子表格 · 数据与公式](docs/m8-sheet-start.png)
![演示文稿 · 版式与放映](docs/m8-slide-start.png)
![安装器 · English](docs/m8-setup-en.png)
![文字文档 · M3 表格](docs/screenshot-doc-m3-shell.png)

> 当前为 **v1.18.0（M31：全部对话框适配 90%–150% 界面缩放）**。三件套主窗口继续保留「文件 / 开始 / 插入 / 页面 / 审阅 / 视图」等页签，所有可见按钮均接入真实行为。七类应用（文字文档 / 电子表格 / 演示文稿 / 邮件 / 笔记 / 数据库 / 出版物）全部可新建、编辑、保存并重新打开。M20 新增 **Word 修订（插入/删除、接受/拒绝）**、**六种内置样式与样式模板**、**多节文档与逐节页眉页脚/横向纸张**；M21 新增 **Excel 透视表**（源区域、行/列字段、求和/计数/平均/最大/最小、拖动缩放、随 XLSX 保存重开）；M22 新增 **PPT SmartArt**（列表/流程/循环/层级，可编辑条目与主题色，PPTX 写出分组形状）与 **母版占位符继承**（标题/正文/页脚/页码写入 `p:sldMaster` + `p:sldLayout`，幻灯片 `p:ph` 引用）。M24 新增 **Word 分页符**（`w:pageBreakBefore` 强制换页）与 **文字高亮**（`w:shd` 底色，选区或待输入字符）；**Excel 自动筛选**（按列多选唯一值，隐藏行折叠渲染，`autoFilter` 与 `hidden` 随 XLSX 保存重开）；**PPT 可编辑表格**（行列/单元格/列宽行高/表头底色，`p:graphicFrame` + `a:tbl` 双向读写，NVPPT 同样保留）。M31 为全部 24 个 NOVA 对话框补齐 **90%–150% 界面缩放**：构造期保持 100% 逻辑坐标，显示前统一缩放控件树、标题栏、窗口与最小尺寸；图表、SMTP、批注、备注、动画、图片大小/裁剪/效果、PPT 表格、条件格式及消息框在 125%/150% 下不再裁切标签、说明或主按钮，缩小到窗口下限时锚定布局仍保持完整。M30 将全部系统 `MessageBox` 替换为 **NOVA 同款消息框**：提示、警告、错误与是/否确认共用纯黑标题栏、薄荷主按钮和白色内容区，长错误文本可滚动选择复制，窗口随文本自适应高度。M29 把 **统一 NOVA 对话框外壳** 推广到全部设置窗口：Word 分节/样式/页眉页脚/批注、Excel 图表/条件格式/数据验证/筛选/透视表、PPT 图表/表格/动画/SmartArt/母版/备注、通用查找替换与输入框、邮件 SMTP 等共 20 个窗口，全部改为深色标题栏、薄荷强调、白色内容区、扁平主次按钮；动画/批注/备注/表格等可缩放窗口增加边角拖拽与统一尺寸下限。M28 的图片大小/裁剪/效果三窗口、薄荷自绘滑块、阴影与实时预览继续保留。M27 新增 **PPT 图片效果与压缩**：亮度、对比度、透明度、灰度、外阴影与可调边框，实时预览并写入 PPTX `a:lum`/`a:grayscl`/`a:alphaModFix`/`a:ln`/`a:effectLst`；「压缩图片」按 1920 长边与 JPEG 85 质量重编码，保留位置、尺寸与裁剪。M26 新增 **PPT 图片专业工具**：图片解码缓存让拖动和缩放不再逐帧解码，选中对象四边/四角均可拖拽缩放（角柄默认锁定宽高比），拖动时自动吸附幻灯片与其它对象的边/中线并显示参考线，Alt 可临时关闭吸附，Esc 可取消本次拖动；新增独立「图片」页，提供图片大小、适应页面、重置裁剪、替换图片、水平/垂直翻转。M25 新增 **Word 自动目录**（扫描标题 1/2/3，在文档开头生成/更新目录，页码取自当前排版，`目录 1/2/3` 样式随 DOCX 保存重开）与 **跨应用表格粘贴**（识别 Excel/PPT 的 Tab 分隔文本，粘成原生 Word 表格）；**PPT 图片裁剪**（四边百分比裁剪、`a:srcRect` 双向读写、NVPPT 保留）与 **表格剪贴板互通**（表格复制为 TSV，Word/Excel 表格可直接粘成 PPT 表格）。M15/M16 的 Excel / PPT 原生图表、PPT 动画时间轴与全屏放映全部保留，新增文件均通过 Open XML SDK 校验（0 错误）。安装器按 **Windows 地区设置** 自动选择默认语言，右上角可切换十种语言。
>
> M7 已有的十种界面语言、关于详情页、MIT 许可、模板库、界面缩放、Ctrl+K 命令面板、x86 / x64 双架构和单文件自适应安装器全部保留。

## 安装（x86 / x64）

发布目录里的 **`NOVA_OFFICE_Setup.exe`** 是单文件安装器：

- 安装器启动时读取 Windows **地区**（`RegionInfo.CurrentRegion`），默认显示该地区语言；地区未命中时回退系统 UI 语言，最后回退英文；
- 安装界面右上角有语言胶囊，可手动切换 **简体中文 / English / 繁體中文 / Русский / 日本語 / 한국어 / Deutsch / Français / العربية / Português**；
- 安装器本身编译为 **x86**，所以同一个安装包可以在 **32 位与 64 位 Windows** 上直接运行；
- 运行时自动识别系统：64 位 Windows 安装 **x64 原生版**，32 位 Windows 安装 **x86 版**；
- 两个架构的程序包都已内嵌在安装器中，不依赖网络下载；
- 默认目录：64 位系统为 `C:\Program Files\NOVA Office`，32 位系统同为 `C:\Program Files\NOVA Office`；
- 安装时写入程序文件、开始菜单 / 桌面快捷方式、卸载入口与 `HKLM` 卸载信息，并调用 `NovaOffice.exe --register-silent` 注册右键新建与“打开方式”；
- 安装器**不会覆盖**安装目录中已有的 `Templates\*.nvdoc`、`*.nvxls`、`*.nvppt` 用户模板；
- 卸载入口：开始菜单「卸载 NOVA OFFICE」，或 `Uninstall.exe /uninstall`；文档与用户数据不会被删除。

安装器参数（便于部署与自动化测试）：

```text
NOVA_OFFICE_Setup.exe                 图形安装界面
NOVA_OFFICE_Setup.exe /silent         静默安装（自动架构 + 默认目录）
NOVA_OFFICE_Setup.exe /silent /dir=D:\Apps\NOVA /no-desktop /no-startmenu /no-shell
NOVA_OFFICE_Setup.exe /verify /out=verify.txt   校验内嵌 x86/x64 载荷
Uninstall.exe /uninstall /silent      静默卸载
```

> 安装器要求管理员权限（写 `Program Files`、`HKLM`、公共桌面与开始菜单）。安装包与程序本体均为 **MIT**，模板与第三方资源不适用 MIT。

## 双架构构建

`NovaOffice.sln` 与 `src\NovaOffice\NovaOffice.csproj` 已提供 `x86` / `x64` / `AnyCPU` 三套平台配置：

| 平台 | 输出 | PE 机器 | 说明 |
| --- | --- | --- | --- |
| `AnyCPU` | `bin\NovaOffice.exe` | x86（IL-only） | 通用入口，`Prefer32Bit=false`，由 CLR 决定运行时位数 |
| `x86` | `bin\x86\NovaOffice.exe` | `0x014C` | 32 位原生进程，可在 32/64 位 Windows 运行 |
| `x64` | `bin\x64\NovaOffice.exe` | `0x8664` | 64 位原生进程，仅 64 位 Windows |

关于页“运行时”一行会显示当前进程的真实架构（`x86` / `x64`），不再固定写 `AnyCPU`。

## 直接运行

从发布包解压后，双击根目录的 **`NovaOffice.exe`**；如果在源码工程里，则运行 `bin\NovaOffice.exe`。

首次启动会自动把「NOVA 文字文档 / 电子表格 / 演示文稿」注册到桌面右键的 **新建** 菜单。
如果移动了程序目录，重新执行一次注册：

```
NovaOffice.exe --register
```

取消右键菜单与文件关联（不会删除任何文档）：

```
NovaOffice.exe --unregister
```

## 多语言与关于页（M6 新增，M7 扩展到 10 语）

### 十语界面

| 语言 | 代码 | 原生名称 | UI 字体 |
| --- | --- | --- | --- |
| 简体中文 | `zh-CN` | 简体中文 | Microsoft YaHei UI |
| English | `en-US` | English | Segoe UI |
| 繁體中文 | `zh-TW` | 繁體中文 | Microsoft YaHei UI |
| Русский | `ru-RU` | Русский | Segoe UI |
| 日本語 | `ja-JP` | 日本語 | Yu Gothic UI |
| 한국어 | `ko-KR` | 한국어 | Malgun Gothic |
| Deutsch | `de-DE` | Deutsch | Segoe UI |
| Français | `fr-FR` | Français | Segoe UI |
| العربية | `ar-SA` | العربية | Segoe UI |
| Português | `pt-BR` | Português | Segoe UI |

切换方式：

- 关于页右上角 **界面语言** 胶囊 → 选择语言；
- 切换会立即重建 Ribbon、启动页、状态栏和命令面板，**不需要重启**；已打开文档的状态栏也会重算；
- 语言选择持久化到 `%APPDATA%\NovaOffice\language.txt`；
- 首次启动按系统 UI 语言自动匹配 `zh / en / ru / ja / ko / de / fr / ar / pt`，其他语言回退简体中文。

语言切换只作用于**界面文案**，不会翻译用户文档正文、文件名、单元格内容或幻灯片文字。

### 关于详情页

- 入口：右上角齿轮 →「关于 / 语言 / MIT」；或命令面板搜索「关于」；或 `Ctrl + Shift + H`。
- 四个分页：
  - **关于**：产品、版本、运行时、UI、文档格式、代码许可证、仓库、维护者、构建；
  - **开源许可**：MIT 摘要、许可证全文（可滚动、可复制）；
  - **技术细节**：运行时、GDI+ 自绘、OOXML、构建方式；
  - **第三方组件**：ppttemplate.ai / Vertex42 / PresentationGO / 国内站点 / .NET 的许可边界。
- 底部提供「复制 MIT 许可」「打开 LICENSE」「打开 GitHub」与「关闭」。

### 扩展语言包

除内置十语外，可在程序目录或 `%APPDATA%\NovaOffice` 下建立 `lang\*.lng` 文本文件，使用 `中文界面原句=译文` 的格式扩展语言；文件头写 `code`、`name`、`native`。示例：

```ini
code=es-ES
name=Spanish
native=Español
开始=Empezar
保存=Guardar
关于=Acerca de
```

语言包只覆盖界面文案，未翻译的句子先回退英文，英文也没有时回退中文，不会出现空白。

## 模板资源库（M5 新增）

入口：

- 启动页第三张按钮 **「模板库」**
- 任意文档打开后：Ribbon 最左侧 **「模板库」**
- 快捷键 **Ctrl + Shift + T**；或右键右上角齿轮 →「模板资源库」

![模板库](docs/screenshot-m5-template-library.png)

能力：

- **在线 PPTX 索引**：运行时从 `ppttemplate.ai` 的公开索引拉取 **595** 套模板（演示 536 / 文档版式 38 / 表格版式 21），显示封面、标题、页数、分类与标签；索引 24 小时本地缓存，之后秒开
- **真实封面与页预览**：封面和详情中的页面缩略图均为远程图片，不把第三方模板文件预打包进安装包
- **内置 DOCX / XLSX 直链**：6 套 Vertex42 Excel 模板 + 4 套 Word 模板，覆盖发票、周计划、排班、工时、收支、商业计划书、车辆买卖契约
- **预览并打开**：下载后直接作为新文档打开，可继续编辑；「保存」时走「另存为」，不会覆盖模板缓存
- **下载文件**：另存到用户选择的位置，并在同目录生成 `*.来源与许可.txt`
- **国内站点** 标签页：第一PPT / 51PPT / OfficePLUS / 优品PPT / PresentationGO，一键用浏览器打开源站
- **国内站点布局**：该页不显示模板搜索框，标题「国内与海外源站」、说明文字与来源卡片分层排列，不再出现搜索框压住标题或卡片的情况

![模板库 · 国内站点](docs/screenshot-template-domestic.png)

许可与边界（界面内同样展示）：

| 来源 | 许可 | 说明 |
| --- | --- | --- |
| ppttemplate.ai | CC BY 4.0 | 可商用与再分发，需署名 `Templates by ppttemplate.ai (CC BY 4.0)` |
| Vertex42 | Private Use | 可个人使用，不可再分发或转售模板文件本身 |
| PresentationGO | 免费可商用 | 默认需署名，不可转售模板本身 |
| 国内站点 | 以详情页为准 | 部分需登录、附件为 RAR 或走网页内下载；NOVA 不绕过站点限制 |

**国内站点为什么不做应用内直下**：第一PPT 的下载入口会落入阿里云 WAF 的 JavaScript 挑战；51PPT 带 Referer 返回 403；OfficePLUS 下载 API 需要登录 token（401）；优品PPT 无稳定直链。强行抓取会变成不稳定、也可能违反站点规则，所以产品明确做成「源站直达」而不是伪装成应用内下载。

## 界面缩放与快捷命令（M5 新增）

### 界面缩放（只放大界面，不改文档字号）

- 右上角齿轮 →「界面放大 +10% / 界面缩小 -10% / 恢复 100%」
- 快捷键：`Ctrl + Alt + +` / `Ctrl + Alt + -` / `Ctrl + Alt + 0`
- 范围 **90%–150%**，按 1% 持久化到 `%APPDATA%\NovaOffice\ui-scale.txt`
- 缩放覆盖标题栏、Ribbon、文档标签、状态栏、浮层、启动页、模板库与命令面板；文档内容缩放仍由各编辑器的 `Ctrl + +/-/0` 控制

![140% 界面缩放](docs/screenshot-m5-scale-140-doc.png)

### Ctrl+K 快捷命令面板

- 任意界面按 **Ctrl + K**（或 Ribbon「命令」按钮）
- 即时过滤全部命令：新建 / 打开 / 保存 / 撤销 / 重做 / 表格 / 求和 / 插入文本框 / 放映 / 界面缩放……
- `↑↓` 选择、`Enter` 执行、`Esc` 关闭；结果过多时滚轮或方向键继续浏览
- 命令结果带分组、快捷键与关键词，支持按中文名、英文 id、快捷键一起搜索

![Ctrl+K 命令面板](docs/screenshot-m5-command-palette.png)

常用快捷键：

| 快捷键 | 功能 |
| --- | --- |
| `Ctrl + K` | 快捷命令面板 |
| `Ctrl + Shift + T` | 模板资源库 |
| `Ctrl + Shift + A` | AI 创作工作台 |
| `Ctrl + Alt + +/-/0` | 界面放大 / 缩小 / 恢复 |
| `Ctrl + +/-/0` | 文档内容放大 / 缩小 / 适配 |
| `Ctrl + B / I / U` | 加粗 / 斜体 / 下划线（文字文档） |

## AI 创作（M4 新增）

### 三种产物

| 类型 | 输入 | 输出 |
| --- | --- | --- |
| 文字文档 | 主题、受众、章节要求、语气 | 标题 / 副标题 / 3–6 章正文与要点，直接打开为可编辑 DOCX 文档 |
| 电子表格 | 业务场景、字段、行数、计算需求 | 标题行 + 表头 + 数据区 + 备注，冻结前两行，数值列右对齐，可继续写公式 |
| 演示文稿 | 主题、页数、每页要点、风格 | 封面 + 6–10 个内容页 + 结束页，16:9 画布，可继续改文字与配色 |

生成结果会作为 **未保存的新文档** 打开（标签带未保存标记），可直接编辑、撤销、另存为 `.docx` / `.xlsx` / `.pptx`；不会覆盖任何已有文件。

![AI 创作工作台](docs/screenshot-ai-studio.png)
![AI 生成结果](docs/screenshot-ai-generated.png)

### 入口

- 启动页：三张新建卡片下方的 **「AI 创作」** 按钮
- 任意文档打开后：Ribbon 最左侧 **「智能 / AI 创作」**
- 工作台内：选择「文字文档 / 电子表格 / 演示文稿」，填写需求，点 **「生成并打开」**；`Ctrl + Enter` 也可直接生成

### 云端 API 与本地模型

所有服务共用 **OpenAI Chat Completions** 协议（`POST /v1/chat/completions`），所以云端和本地只是端点、模型、Key 不同。

| 预设 | 端点 | 默认模型 | 是否需要 Key |
| --- | --- | --- | --- |
| OpenAI | `https://api.openai.com/v1/chat/completions` | `gpt-4o-mini` | 是 |
| DeepSeek | `https://api.deepseek.com/v1/chat/completions` | `deepseek-chat` | 是 |
| 智谱 GLM | `https://open.bigmodel.cn/api/paas/v4/chat/completions` | `glm-4-flash` | 是 |
| Ollama 本地 | `http://127.0.0.1:11434/v1/chat/completions` | `qwen2.5:7b` | 否 |
| LM Studio | `http://127.0.0.1:1234/v1/chat/completions` | `local-model` | 否 |
| 自定义 | 任意 OpenAI 兼容端点 | 任意 | 看端点 |

- 端点以 `/v1` 结尾时，程序会自动补成 `/v1/chat/completions`
- 本地端点（`127.0.0.1` / `localhost` / `0.0.0.0`）不强制要求 Key
- 云端 Key 只会随请求发送到所填端点，不写入日志
- 工作台提供 **「测试连接」**：先验证端点、模型、Key，再生成，避免长需求白等

### 本地模型怎么开

Ollama：

```powershell
ollama serve
ollama pull qwen2.5:7b
```

然后选择「Ollama 本地」预设，模型名填 `qwen2.5:7b`，Key 留空，点「测试连接」。

LM Studio：在 LM Studio 中加载模型，开启 Local Server（默认 `1234` 端口），选择「LM Studio」预设，把模型名改成 LM Studio 里显示的实际模型标识。

自定义：填写完整的 `http://host:port/v1/chat/completions` 或兼容网关地址；如果是局域网机器，把 `127.0.0.1` 换成对应 IP。

### 配置与隐私

- 配置保存在 `%APPDATA%\NovaOffice\ai-config.txt`
- `provider / endpoint / model / temperature / maxtokens` 为普通文本
- `key` 使用 Windows **DPAPI（CurrentUser）** 加密后以 Base64 保存，不落明文；换 Windows 用户后无法解密，需要重新填 Key
- 「显示 / 隐藏」只影响输入框的遮罩，不改变存储方式

### 容错

- 文档：模型返回非法 JSON 时，按纯文本 / Markdown 标题降级，仍然生成可编辑文档
- 表格 / 演示：必须返回约定 JSON，否则给出中文错误提示，不生成半成品
- 网络错误、401、模型名错误、端点 404 等会显示端点返回的 `error.message`
- 单次请求最长 180 秒；生成过程中界面不阻塞，可关闭工作台放弃本次结果

![AI 入口 · 启动页](docs/screenshot-ai-start.png)
![AI 入口 · Ribbon](docs/screenshot-ai-ribbon.png)

## 功能一览

### 文字文档（DOCX / DOC / NVDOC）
- 富文本：加粗、斜体、下划线、删除线、字号、颜色、对齐、项目符号
- A4 分页排版、自动换行、中英文混排、选区与光标、撤销/重做
- Ctrl + 滚轮缩放、自绘滚动条、输入法组字窗跟随光标
- 手写 WordprocessingML：段落 / runs / 字符样式 / 编号 / 表格 / 页面设置
- **M3 表格**：插入 3×3 表格；单击单元格即可就地输入，Tab / 方向键 / Enter 切换单元格，Esc 退出
- **M3 表格结构**：插入行、插入列、删除行、删除列；标题行自动加粗与浅灰底
- **M3 DOCX 表格**：真实 `<w:tbl>` / `<w:tr>` / `<w:tc>` / `<w:tblGrid>` 双向读写，保留表格前后的段落
- **M9 页眉页脚**：页面页签「页眉页脚」；支持多行页眉/页脚、`{page}` / `{pages}` / `{页码}` / `{总页数}` 占位符与页码复选框；编辑区、打印、PDF 同步绘制；DOCX 写入 `/word/header1.xml`、`/word/footer1.xml` 与 `PAGE` / `NUMPAGES` 域
- **M10 批注**：插入页「批注」打开批注面板，按当前选区锚定到起止段落；支持添加、删除、双击查看；编辑区以浅黄色标记锚定段落；DOCX 写入 `/word/comments.xml`、`commentRangeStart/End` 与 `commentReference`，重新打开完整还原
- `.docx` 双向读写；`.nvdoc` 为同一格式的轻量别名
- `.doc` 由内置 CFB/OLE2 + Word 97 解析器直接读取，**不需要 Office / WPS**
- `.rtf` 由内置 RTF 解析器读取，支持段落、粗斜下划线、字号、对齐与 `\uN` 中文
- 旧格式为内容级导入（文字与段落），打开后另存为 `.docx` 即可继续完整编辑

### 电子表格（XLSX / XLS / NVXLS）
- 稀疏单元格模型、行列头、选区、活动单元格、工作表标签
- 单元格编辑框覆盖输入、TSV 复制粘贴、撤销/重做
- 公式引擎：引用、区域、四则、比较、字符串连接
- 函数：SUM / AVERAGE / COUNT / COUNTA / MIN / MAX / PRODUCT / IF / ROUND / ABS / INT / SQRT / LEN / LEFT / RIGHT / MID / CONCATENATE / UPPER / LOWER / TRIM / TODAY / NOW
- **M2 扩展函数**：VLOOKUP / HLOOKUP / INDEX / MATCH / COUNTIF / SUMIF / IFERROR / ISERROR / ISBLANK / ISNUMBER / ISTEXT / AND / OR / NOT / ROUNDUP / ROUNDDOWN / MROUND / CEILING / FLOOR / MOD / POWER / EXP / LN / LOG / LOG10 / PI / RADIANS / DEGREES / DATE / YEAR / MONTH / DAY / HOUR / MINUTE / SECOND / FIND / SEARCH / SUBSTITUTE / REPLACE / EXACT / MEDIAN / LARGE / SMALL / RANK
- **合并单元格**：模型 / 渲染 / 点击命中 / 行列增删坐标平移；XLSX 读写 `<mergeCells>`
- **冻结窗格**：按当前单元格冻结上方行与左侧列；自绘表格在滚动时固定冻结区；XLSX 读写 `<pane state="frozen">`
- 循环引用检测 `#CIRC!` 与常见错误码
- **M3 状态栏统计**：多选区域时实时显示数值个数、求和与平均值
- **M9 数据验证**：数据页「数据验证 / 清除验证」；支持列表、整数、数值、日期、文本长度、自定义公式六类，区间/大于/小于/等于/不等于等操作符，编辑时真实拦截；XLSX 读写 `<dataValidations>`
- **M10 条件格式**：数据页「条件格式 / 清除规则」；支持大于、小于、区间、等于、包含文本、重复值、色阶、数据条 8 种规则；编辑区实时绘制背景、渐变与数据条，XLSX 写入 `<dxfs>` 与 `<conditionalFormatting>`，重新打开还原规则与填充色
- **M13 单元格批注**：单元格右上角红色角标，`comments.xml` + `vmlDrawing` 双向读写
- **M15 原生图表**：数据页「插入图表 / 编辑图表 / 删除图表」；按当前选区提取分类与数值，支持柱形 / 条形 / 折线 / 饼图 / 面积图、标题与图例；图表可拖动、右下角缩放手柄可改尺寸；锚定在网格上并随滚动/冻结正确绘制；XLSX 写入 `xl/charts/chartN.xml` 与 `xl/drawings/drawingN.xml`，PowerPoint / Excel 可直接显示
- 数字格式：千分位、百分比、日期、货币
- 手写 SpreadsheetML：共享字符串、样式、公式缓存、多工作表
- `.xls` 由内置 BIFF8 解析器直接读取（BOUNDSHEET / SST / LABELSST / NUMBER / RK / MULRK / FORMULA 缓存值），**不需要 Office / WPS**
- `.csv` / `.tsv` 原生读写：自动识别分隔符、引号转义、UTF-8 BOM 与 GBK

### 幻灯片（PPTX / PPT / NVPPT）
- 16:9 画布（1280×720 逻辑坐标）、缩略图栏、页面增删与排序
- 文本框、矩形、椭圆、直线、图片；拖拽移动、8 控制点缩放、双击编辑文字；**M2 新增插入本地 PNG/JPG/GIF/BMP/TIF，等比缩放并随 PPTX 往返**
- **M16 原生图表**：插入页「插入图表 / 编辑图表」；类型、标题、图例、分类与数值可编辑；写入标准 `p:graphicFrame` + `ppt/charts/chartN.xml`，并内嵌 `ppt/embeddings/Microsoft_Excel_SheetN.xlsx`，PowerPoint 可显示并编辑数据，NOVA 内可反复修改并保存
- **M16 动画时间轴**：设计页「动画时间轴」；按对象选择淡入 / 左侧飞入 / 底部飞入 / 缩放，设置延迟与时长、排序或删除；同时写入标准 `p:timing`（PowerPoint 识别为淡入）与 NOVA 扩展（保留精确效果）；放映时按时间轴自动播放，按 → 可提前触发下一个动画
- 全屏放映：黑底、键盘 / 点击翻页、页码；**M9 支持淡入 / 推入 / 擦除切换动画**，放映时按页面切换效果实时播放
- **M9 页面切换**：设计页签「切换」按钮循环切换 无 → 淡入 → 推入 → 擦除；写入 PPTX `<p:transition>`，加载时还原
- **M10 演讲者备注**：设计页签「演讲者备注」编辑当前页备注；写入标准 `ppt/notesSlides/notesSlideN.xml` 与 `ppt/notesMasters/notesMaster1.xml`，重新打开还原
- 手写 PPTX 打包：presentation / slideMaster / slideLayout / theme / slides
- **PPTX 图片部件**：为每个图片生成 `ppt/media/imageN.ext`，在 slide rels 建 image relationship，写出 `<p:pic><p:blipFill><a:blip r:embed=...>`；加载时按 rId 还原图片字节、位置、尺寸与名称
- `.ppt` 由内置 PowerPoint 97 记录解析器直接读取（标题 / 副标题 / 正文文本框），**不需要 Office / WPS**
- `.nvppt` 为原生 XML 工作格式，同时用于撤销快照；图片以 Base64 内嵌，撤销/重做不丢图

### 外壳
- 自绘标题栏（拖拽、双击最大化、边缘命中缩放）
- Ribbon 标签与分组按钮、文档标签栏、状态栏
- 文字文档新增「插入」标签：插入表格、插入/删除行列、另存为
- 状态栏显示页码、字数与表格数量；表格编辑时显示当前行列坐标
- 启动页：新建卡片、打开文件、AI 创作、最近文件
- 设置浮层：右键菜单开关
- 拖拽文件打开；单实例命令行参数打开
- **M6/M7 多语言**：简体中文 / English / 繁體中文 / Русский / 日本語 / 한국어 / Deutsch / Français / العربية / Português，切换即时重建 Ribbon 与启动页，无需重启
- **M6 关于页**：产品信息、MIT 全文、技术栈、第三方资源、语言切换、仓库入口

## 快捷键

| 快捷键 | 功能 |
| --- | --- |
| Ctrl + N | 新建 |
| Ctrl + O | 打开 |
| Ctrl + S | 保存 |
| Ctrl + Shift + S | 另存为 |
| Ctrl + W | 关闭当前文档 |
| Ctrl + Z / Ctrl + Y | 撤销 / 重做 |
| Ctrl + 滚轮 | 文档缩放 |
| F5 | 幻灯片全屏放映 |
| Ctrl + Enter | AI 工作台生成 |

## 开源与 GitHub 发布

### 许可证边界

- **源代码**：MIT，见根目录 `LICENSE`。
- **模板与第三方资源**：不适用 MIT，见 `NOTICE.md`。
- **不依赖** Office / WPS / COM / 第三方 UI 库；仓库中不含第三方模板文件。

### 发布前只需改两处

1. `src\NovaOffice\Core\AppInfo.cs` 的 `DefaultRepositoryUrl` 改成真实仓库地址。
2. `LICENSE`、`AssemblyInfo.cs`、`AppInfo.cs` 的版权署名改成你的名字或组织名。

也可以在 `%APPDATA%\NovaOffice\repo-url.txt` 写入仓库地址做本地覆盖，不改代码即可验证「打开 GitHub」按钮。

### 初始化并推送

```powershell
cd <repo>
git init
git add .
git commit -m "NOVA OFFICE v1.7.0 - Comments - Conditional formatting - Speaker notes"
git branch -M main
git remote add origin https://github.com/<your-name>/NovaOffice.git
git push -u origin main
```

`.gitignore` 已排除 `bin/`、`obj/`、`dist/`、`*.zip`、本地 AI Key、`language.txt`、`ui-scale.txt`、`repo-url.txt` 等本机状态。

## 编译

要求：Windows + Visual Studio（含 MSBuild）或 .NET Framework 4.8 开发工具包。**不需要 NuGet 包**（DPAPI 使用系统自带 `System.Security`）。

```powershell
# 在仓库根目录执行
.\build.ps1
# 或
.\build.bat

# 编译并刷新桌面右键注册
.\build.ps1 -Register
```

输出：

- `bin\NovaOffice.exe`（AnyCPU）
- `bin\x86\NovaOffice.exe`（32 位）
- `bin\x64\NovaOffice.exe`（64 位）
- `dist\NOVA_OFFICE_Setup.exe`（内嵌双架构载荷的安装器）

只编译程序、不生成安装器：

```powershell
.\build.ps1 -SkipInstaller
```

手动编译命令：

```powershell
& "C:\Program Files\Microsoft Visual Studio\18\Professional\MSBuild\Current\Bin\MSBuild.exe" `
  "<repo>\src\NovaOffice\NovaOffice.csproj" /p:Configuration=Release /p:Platform=AnyCPU
```

单独重建安装器：

```powershell
.\installer\build-installer.ps1
```

## 目录结构

```
NovaOffice
├─ NovaOffice.sln
├─ build.ps1 / build.bat
├─ installer\                  x86/x64 自适应安装器
│  ├─ Program.cs                /silent /verify /uninstall 入口
│  ├─ SetupForm.cs              NOVA 风格 GDI+ 自绘安装界面
│  ├─ Installer.cs              载荷解压、文件复制、快捷方式、注册表、卸载
│  ├─ app.manifest              x86 + requireAdministrator + DPI aware
│  └─ build-installer.ps1       打包 x86/x64 载荷并编译 NOVA_OFFICE_Setup.exe
├─ LICENSE                    MIT 许可证
├─ NOTICE.md                  第三方资源与许可边界
├─ .gitignore                 GitHub 忽略规则
├─ lang\                      外部 .lng 语言包目录
├─ bin\                       编译产物
│  ├─ NovaOffice.exe          AnyCPU
│  ├─ x86\NovaOffice.exe      32 位
│  ├─ x64\NovaOffice.exe      64 位
│  └─ Templates\             右键“新建”使用的空白模板
├─ docs\                     界面截图
├─ src\NovaOffice\
│  ├─ Program.cs             入口、DPI、异常兜底、--register
│  ├─ MainForm.cs            主窗体：标题栏 / Ribbon / 标签 / 状态栏 / AI / 模板库 / 命令面板
│  ├─ ShellIntegration.cs    右键新建、文件关联、模板生成
│  ├─ Ai\                    AI 创作：JSON、配置、客户端、生成器、工作台
│  ├─ Core\                  Theme、Icons、IEditor、UiScale、CueTextBox、RecentFiles、Lang、AppInfo
│  ├─ UI\                    Ribbon、DocTabStrip、StartScreen、Flyout、StatusBarView、CommandPalette、AboutForm、LicenseView
│  ├─ Resources\             TemplateCatalog（在线索引 + 内置直链）、TemplateLibraryForm
│  ├─ Doc\                   DocModel、DocTable、DocLayout、DocxIO、DocEditor
│  ├─ Sheet\                 SheetModel、Formula、XlsxIO、SheetEditor
│  ├─ Slide\                 SlideModel、DeckIO、PptxIO、SlideRender、SlideEditor、SlideShowForm
│  └─ IO\                    CFB、DOC/XLS/PPT/RTF/CSV 原生解析与 LegacyConvert
└─ tools\                     离屏渲染 / IO / AI / M6-M7 回归验证探针（开发用，可删）
```

## 右键“新建”的实现

写入 `HKCU\Software\Classes`（仅当前用户，无需管理员）：

- `.nvdoc` / `.nvxls` / `.nvppt`：默认 ProgID、`Content Type`、`PerceivedType`
- `ShellNew\FileName` 指向 `bin\Templates\` 下的空白模板，`ShellNew\ItemName` 为菜单显示名
- ProgID 下写 `DefaultIcon` 与 `shell\open\command`
- 对 `.docx` / `.xlsx` / `.pptx` 以及 `.doc` / `.xls` / `.ppt` / `.rtf` / `.csv` / `.tsv` 写入 `OpenWithProgids`，在“打开方式”中可见
- 为以上扩展名增加右键菜单“用 NOVA OFFICE 打开”，即使系统默认仍是 Office/WPS 也能一键用本程序打开
- 若该扩展名**没有可用的打开程序**（或只剩失效的 WPS/Office 残留），同时把 HKCU 默认指向 NovaOffice，让双击直接可用
- 若系统已有有效的 Office / WPS 等处理器，则**不抢默认**；Windows 的 `UserChoice` 不会被强制改写
- 如果双击仍被残留的 WPS `UserChoice` 拦截，右键文件选择“用 NOVA OFFICE 打开”，或在“打开方式”里选 NOVA OFFICE 并勾选“始终使用”
- 调用 `SHChangeNotify` 刷新资源管理器

桌面右键 → 新建，即可看到：

- NOVA 文字文档
- NOVA 电子表格
- NOVA 演示文稿

M5 追加验证：

- `tools\M5Probe.cs`：内置 10 套 DOCX/XLSX 类型分布；在线索引 595 套、全部为 PPTX、下载/封面均为 https 绝对地址；Vertex42 XLSX 与 DOCX 实际下载校验 `PK` 头；在线 PPTX 实际下载并打开主窗体；140% 界面缩放 + Ribbon 截图；表格 `ZoomIn` 命令；模板库与命令面板实际渲染。结果 `FAILCOUNT=0`。
- `docs\screenshot-m5-template-library.png`：595 套在线模板、封面、详情与页预览。
- `docs\screenshot-m5-command-palette.png`：Ctrl+K 命令面板的搜索、分组与快捷键。
- `docs\screenshot-m5-scale-140.png`、`screenshot-m5-scale-140-doc.png`：140% 启动页与 Word Ribbon。
- `docs\screenshot-m5-sheet-zoom.png`：1.3 倍表格缩放后的真实网格。

M6 追加验证：

- `tools\M6Probe.cs`：内置语言 10 种；英文 `开始/关于/模板库` 与 Ribbon label 翻译；主窗体标题自动刷新；关于页英文 / 繁体标题；`Document formats` 不再截断；`AppInfo.Version=1.7.0`；`LICENSE` 查找与 MIT 全文校验。结果 `FAILCOUNT=0`。
- `tools\M6LangPackProbe.cs`：临时放入 `lang\es-ES.lng` 后语言数变为 11，`开始 → Empezar`、`关于 → Acerca de`，未翻译键先回退英文再回退中文。结果 `FAILCOUNT=0`；测试后已删除临时语言包。
- `docs\screenshot-m6-en-start.png`：英文启动页（1280×800）。
- `docs\screenshot-m6-en-doc.png`：已打开文档后切换英文，Ribbon、状态栏 `Page / words / tables` 即时刷新。
- `docs\screenshot-m6-about-en.png`：英文关于页，四个标签、语言胶囊与 MIT 摘要。
- `docs\screenshot-m6-about-license.png`：英文「Open-source license」标签与完整 MIT 正文，可滚动。
- `docs\screenshot-m6-about-tw.png`：繁体关于页，`關於 / 開源授權 / 技術細節 / 第三方元件`。

M7 追加验证：

- `tools\M7Probe.cs`：`LANG_COUNT=10`；俄 / 日 / 韩 / 德 / 法 / 阿 / 葡 的 `开始`、`关于`、原生名称与 UI 字体断言；缺词回退英文；已打开文档切到俄语后状态栏即时变为 `Стр. 1 / 1 · 15 слов · таблиц: 1`；版本 `1.7.0`；`LICENSE` 与 MIT 全文校验。结果 `FAILCOUNT=0`。
- `docs\screenshot-m7-*-start.png`：七种语言启动页（1280×800）。
- `docs\screenshot-m7-*-doc.png`：七种语言已打开文档的 Ribbon 与状态栏，验证长词不被截断、相邻按钮不重叠。
- `docs\screenshot-m7-*-about.png`：七种语言关于页，四个标签、语言胶囊与底部按钮。
- 阿拉伯语当前按 LTR 布局排版，但阿拉伯文字已正常连写与从右到左阅读；不做整窗镜像，以避免破坏 NOVA 品牌区与桌面窗口习惯。

M9 追加验证：

- `tools\M9Probe.cs`：Word 页眉页脚写入 `/word/header1.xml`、`/word/footer1.xml`，DOCX 往返保留文本与 `{page}/{pages}` 占位符，页码域读回 `PageNumbers=true`，打印分页渲染 1 页通过；Excel 列表验证写入 `dataValidations` 并在加载后保留 3 个选项与 `A1` 范围；PPT 切换循环到「淡入」并随 PPTX 往返还原。结果 `FAILCOUNT=0`。
- `tools\M8UiProbe.cs`：文档 18 项、表格 22 项、幻灯片 23 项安全命令逐项调用 `Execute`，新增「清除验证」「切换」均 PASS，`FAILCOUNT=0`。

M10 追加验证：
- `tools\M9Probe.cs`：Word 批注写入 `/word/comments.xml`，DOCX 往返后批注数量、正文与锚定段落一致；Excel 条件格式（大于 10）写入 `dxfs` / `conditionalFormatting`，加载后规则类型、阈值、范围与 `A1` 还原；PPT 备注写入 notesSlide / notesMaster，加载后正文一致。结果 `FAILCOUNT=0`。
- `tools\M9DialogsShot.cs`：条件格式、批注、演讲者备注三个对话框离屏渲染，确认按钮、输入区与布局完整。
- `docs\m9-doc-comments.png`：批注锚定段落的浅黄色标记实际渲染截图。
- **Open XML SDK 2.19 结构校验**：`m9-comments.docx`、`m9-header.docx`、`m9-conditional.xlsx`、`m9-validation.xlsx`、`m9-notes.pptx`、`m9-transition.pptx` 全部 `errors=0`，修正了母版 `r:id` 硬编码、`p:clrMapOvr` 顺序与页眉页脚 `w:color` 顺序。

M15 / M16 追加验证：

- `tools\M15Probe.cs`：Excel 柱形 + 饼图保存后重开，图表数量、类型/标题/锚点/尺寸与取数分类/数值全部一致；五类图表各生成一份并读回 5 个。结果 `M15 RESULT ALL PASS`。
- `tools\M16Probe.cs`：PPT 图表 + 两条动画保存后重开，图表类型/标题/图例/4 组分类与数值、EMU 位置、动画效果/延迟/时长一致；五类图表、二次保存重开均通过；同时校验幻灯片 `p:timing` 与内嵌 `Microsoft_Excel_SheetN.xlsx`。结果 `M16 RESULT ALL PASS`。
- `tools\M17UiProbe.cs`：主窗口载入含图表 XLSX、插入 PPT 图表与动画、保存并重开，截图见 `docs\m17-probe`。
- `tools\M19ChartDragProbe.cs`：点击图表选中、拖动改变锚点行列、右下角手柄改变尺寸，保存 XLSX 后重新读取锚点与宽高一致；截图见 `docs\m19-probe\m19-chart-drag.png`。
- **Open XML SDK 结构校验**：`m15-chart.xlsx`、`m15-chart-kinds.xlsx`、`m16-ppt.pptx`、`m16-ppt-kinds.pptx`、`m16-ppt-resave.pptx` 全部 `errors=0`。

## 已知边界

- **完全不需要 Microsoft Office / WPS / 任何 COM 组件**：旧格式全部由内置解析器读取。
- 旧版 `.doc` / `.xls` / `.ppt` 是**只读导入**（内容级）：DOC 取文字与段落，XLS 取单元格与公式计算结果，PPT 取标题/副标题/正文。打开后状态栏会提示，保存时请另存为 `.docx` / `.xlsx` / `.pptx`；不写回旧二进制格式。
- 旧格式导入会丢失图片、图表、宏、动画、精确版式与字符级样式，这是为保证“零外部依赖”的取舍。
- PPTX 支持文本、矩形、椭圆、直线、图片、原生图表、切换、演讲者备注与对象动画时间轴；图表内嵌可编辑工作簿；动画同时写入标准 `p:timing`（PowerPoint 按淡入识别）与 NOVA 扩展（保留淡入/飞入/缩放精确效果）；尚不包含 SmartArt、母版占位符继承。
- DOCX 已支持表格编辑、页眉页脚、页码域、段落批注与内嵌图片（`word/media` + DrawingML `wp:inline`）；仍不包含修订、样式模板、多节与首页 / 奇偶页不同。
- 表格单元格当前为单行文本，超出列宽以省略号显示；合并单元格与冻结窗格已支持，仍不支持列宽拖拽与跨页续表。
- XLSX 已支持合并单元格、冻结窗格、列表 / 整数 / 数值 / 日期 / 文本长度 / 自定义公式数据验证、条件格式、单元格批注（`comments.xml` + VML）与原生图表（五类，`chartN.xml` + `drawingN.xml`，可拖动、右下角缩放）；尚不包含透视表与图表数据点钻取。
- 字体按系统字体名回退，缺少字体时使用微软雅黑。
- **AI 创作是内容级生成**：输出文字、表格数据与基础版式，不生成图表 / SmartArt / 动画 / 母版继承；表格行数上限 200、列数上限 24，演示内容页上限 10 页。
- AI 生成质量取决于所接模型与提示词；不保证事实性，正式材料需人工复核。网络请求为一次性非流式，最长等待 180 秒；Key 错误、余额不足、模型名错误会直接显示端点错误信息。
- 生成文档时若模型不遵守 JSON，会自动降级为纯文本；表格 / 演示必须遵循 JSON，否则提示重试。
- **模板资源库不预打包第三方模板**：安装包只含目录元数据与来源信息，模板在点击时实时下载；无网络时只能浏览内置封面 / 已缓存文件。
- ppttemplate.ai 的 `document` / `spreadsheet` 条目实际附件仍是 `.pptx`（版式用途），界面统一标为 PPTX，不伪装成 DOCX/XLSX。
- 在线索引或 CDN 不可用时，内置 10 套 DOCX/XLSX 仍可用；远程封面缺失时显示占位图标与「暂无封面」。
- **国内站点只做源站直达**：第一PPT / 51PPT / OfficePLUS / 优品PPT 的下载受 WAF、登录或页面 JS 限制，不在应用内强行抓取。
- 界面缩放只改 UI 尺寸，不改文档字号；缩放到 150% 时小屏幕可能出现内容变紧，建议使用 100% 或最大化窗口。
- Ctrl+K 命令面板是操作入口，不替代完整 Office 功能；SmartArt、修订、宏、图表钻取等仍未实现。
- **多语言只覆盖界面文案**：文档正文、文件名、单元格内容、幻灯片文字、模板数据标题不翻译；英文模式下极少数由模板数据或系统组件返回的长文本可能仍显示中文。
- 内置十语为 `zh-CN / en-US / zh-TW / ru-RU / ja-JP / ko-KR / de-DE / fr-FR / ar-SA / pt-BR`；外部 `.lng` 只扩展界面文案，未翻译键先回退英文，再回退中文。
- 阿拉伯语采用 LTR 窗口布局 + 阿拉伯文自然 RTL 连写；没有做整窗镜像，极少数混排标点可能按 LTR 顺序显示。
- 关于页的 GitHub 按钮在仓库地址仍为占位串时会提示「仓库尚未发布」，不会打开无效链接。

## 开发验证

`tools\UiProbe.cs` 在 STA 线程构造三个编辑器并离屏渲染；`tools\IoProbe.cs` 做 DOCX / XLSX / PPTX / NVPPT 的保存→重开闭环与 XML 部件校验。

M2 追加验证：

- `tools\M2Probe.cs`：VLOOKUP / HLOOKUP / INDEX / MATCH / COUNTIF / SUMIF / ROUNDUP / IFERROR / FIND / DATE / MEDIAN / LARGE 等函数；合并单元格引用、覆盖、行列平移；XLSX 合并与冻结往返。结果 `FAILCOUNT=0`。
- `tools\PptImageProbe.cs`：PNG → PPTX → 重新加载，校验页数、图片数量、扩展名、位置、尺寸与图片字节。结果 `FAILCOUNT=0`，并确认压缩包内存在 `ppt/media/image1.png` 与 `ppt/slides/_rels/slide1.xml.rels`。
- `docs\screenshot-sheet-m2.png`、`docs\screenshot-slide-m2.png`：滚动状态下的冻结窗格、合并标题、PPT 图片对象实际渲染。

M3 追加验证：

- `tools\M3Probe.cs`：3×4 表格 → DOCX → 重新加载，校验表格数量、行列尺寸、单元格文本、前后段落、包内 `<w:tbl>` 与单元格文本；并验证插入/删除行列与深拷贝。结果 `FAILCOUNT=0`。
- `tools\M3UiProbe.cs`：载入含表格 DOCX 并渲染单元格选中态；另走一遍新建 → 插入表格 → 就地输入 → 插入行列，校验模型结果。
- `docs\screenshot-doc-m3.png`、`docs\screenshot-doc-m3-shell.png`：表格单元格选中态与「插入」Ribbon 实际渲染。

M4 追加验证：

- `tools\M4Probe.cs`：本地 mock OpenAI 兼容端点；测试连接、DPAPI 配置回读、Key 不明文落盘、端点补全；文档 / 表格 / 演示三类生成物分别经 DOCX / XLSX / PPTX 回读校验。结果 `FAILCOUNT=0`。
- `tools\M4UiGenerateProbe.cs`：在 `AiStudioForm` 内填需求并触发「生成」按钮，异步完成后回读 DOCX。结果 `FAILCOUNT=0`。
- `tools\M4IntegrationProbe.cs`：生成字节 → 主窗体 `OpenGenerated` → 断言已打开、路径为空、标签标题写入、脏标记生效。结果 `FAILCOUNT=0`。
- `docs\screenshot-ai-studio.png`、`screenshot-ai-generated.png`、`screenshot-ai-start.png`、`screenshot-ai-ribbon.png`：实际界面渲染。






## 社区与联系方式

> 下面的链接都是占位符，发布前请把 `<…>` 换成真实地址；每一行已经预留了位置与用途，只缺 URL。

| 渠道 | 用途 | 链接 |
| --- | --- | --- |
| Discord 社区 | 国际交流、问题反馈、版本公告 | `https://discord.gg/<your-discord-invite>` |
| QQ 群 | 中文用户互助、构建分享 | `https://qm.qq.com/q/<your-qq-group-number>`（群号 `<QQ-group-number>`） |
| Telegram 频道 | 版本动态与跨平台交流 | `https://t.me/<your-telegram-channel>` |
| Instagram（个人） | 开发日志、截图、幕后 | `https://www.instagram.com/<your-instagram-handle>` |
| QQ（个人） | 直接联系、一对一支持 | QQ `<your-QQ-number>` |
| GitHub | 源码、Issue、Release | `https://github.com/<your-name>/NovaOffice` |
| 官方网站 | 下载、文档、更新日志 | `https://<your-domain>/`（预留） |
| 邮箱 | 长文反馈与合作 | `<your-email@example.com>` |

填好这些地址后，请同时修改 `src\NovaOffice\Core\AppInfo.cs` 的 `DefaultRepositoryUrl`，让应用内「打开 GitHub」按钮指向同一仓库，并在发布版里去掉占位文案。

## 鸣谢

NOVA OFFICE 由 **Creator-V7.7-Flash**、**DeepSeek-V4.1-Flash** 与 **DouBao 2.1** 共同开发：架构、GDI+ 自绘外壳、OOXML 读写、AI 创作接入、多语言与回归探针都在这一联合开发流程中完成，并由项目维护者做人工审阅与方向把控。

- **Creator-V7.7-Flash** —— 整体架构、自绘外壳、文字文档与电子表格引擎
- **DeepSeek-V4.1-Flash** —— OOXML 双向读写、AI 创作协议与容错处理
- **DouBao 2.1** —— 演示引擎、本地化、模板库与验证工具

项目使用的工具与第三方资源保留各自许可，详见 `NOTICE.md`；`docs\` 下的截图均由项目自带的离屏探针从真实构建中截取。

如果基于 NOVA OFFICE 二次开发，注明本项目与上述三位共同开发者是受欢迎的，但 MIT 许可证并不强制要求。
