<div align="center">
  <img src="./docs/logo.png" alt="智伴办公 Logo" width="112" height="112" />
  <h1>智伴办公 · OfficeMate AI</h1>
  <p>
    接入 <strong>Microsoft Excel / Word / PowerPoint</strong> 的贴边桌面 AI 工作台<br />
    文件主体全面操控与一键智能排版 · 纯净按需接入 · 内置国内常用网页 AI 反代（免 API Key）
  </p>
</div>

---

## 核心特性

1. **纯净主界面 · 按需接入与严格门控**
   - 首次启动零第三方预置干扰：未在设置中登录网页 AI 账号或配置可用 API Key 时，主界面不展示任何第三方供应商选项，仅引导前往「账号与设置」添加。
   - 只有已登录绑定的网页反代账号，或已填写有效 API Key（含本地 Ollama）的模型，才会在主界面顶部和切换列表中出现。
2. **内置 7 大国内常用网页 AI 反代（免 API Key，登录即用）**
   - 设置页内置 **DeepSeek 网页版、豆包、Kimi、通义千问、腾讯元宝、智谱清言、文心一言** 以及自定义网页反代入口。
   - 点击 **「登录并添加」** 弹出独立登录窗口（独立 `persist:` 会话分区，自动模拟标准 Chrome UA），完成扫码/账号登录后关闭窗口即自动启用；支持随时一键重登或移除账号并清空会话。
3. **文件主体全面操控 + 专业一键排版（不再局限于选定单元格）**
   - 支持 **「整个文档主体」** 与 **「仅当前选区」** 双范围一键切换，默认覆盖整表/整文/全套 PPT。
   - **Excel**：除选区读写、动态公式、清洗去重、排序、条件高亮与原生图表外，新增 **整表一键商务排版 (`excel.format_sheet`)**、**打印页面设置 (`excel.page_setup`)**、冻结窗格、合并单元格、行列宽高调整、自动筛选、工作表管理（重命名/复制/删除/切换）及全表查找替换。
   - **Word**：自动读取文档大纲与全文预览，支持 **整篇文档主体重写 (`word.replace_document`)**、按段精准修改、**一键智能排版 (`word.auto_typeset`，内置商务/学术/公文/极简 4 套预设)**、页面与页眉页脚页码设置、全文查找替换、分页符与 **全文表格统一美化 (`word.format_tables`)**。
   - **PowerPoint**：自动读取全套幻灯片大纲与版式信息，支持 **全套 PPT 一键统一主题排版 (`ppt.auto_typeset`，内置商务蓝/极简浅色/深色高管/暖色杂志 4 套主题)**、单页/全套字体背景美化、删除/复制/重排幻灯片、新增文本框、插入美化表格及全套查找替换。
4. **默认「预览确认」+ 一键撤销 + 高容错指令解析**
   - 默认弹出变更预览清单供逐项勾选，也可一键切换「全自动写入」；支持工作台内精准撤销。
   - 内置高容错指令解析器，支持围栏代码块、尾逗号容错 JSON、无围栏嵌入 JSON、公式行以及 Excel / Word / PPT 全三端 Markdown 表格自动识别。
5. **自定义多模型流式直连**
   - 支持 OpenAI 兼容协议、Anthropic Claude 原生协议（含 Thinking 思考流）、DeepSeek / 豆包 / Kimi / 通义千问 / 智谱 / 硅基流动 / 本地 Ollama 等预设，一键拉取模型列表与连通性测试，API Key 通过 Windows DPAPI 加密存储。

---

## 安装与使用

### 方式一：下载安装版（普通用户推荐）

1. 前往本仓库 [Releases 页面](https://github.com/dissableq/officemate-ai/releases) 下载最新的 `OfficeMate-AI-Setup-x.x.x.exe`。
2. 双击安装向导完成安装（自动创建「智伴办公」桌面快捷方式与开始菜单入口，免装 Python 与 Node.js）。
3. 打开「智伴办公」→ 进入 **「账号与设置」** 登录任意内置国内网页反代账号（或填写你的 API Key）→ 打开任意 Excel / Word / PowerPoint 文件即可开始全文操控与智能排版。

### 方式二：从源码开发与打包

环境要求：Windows 10/11、Node.js >= 20、Python >= 3.11（含 `uv`）、Microsoft Office（支持 COM 自动化）。

```powershell
# 1. 安装前端与 Electron 依赖
npm install

# 2. 初始化 Python Office COM 桥接虚拟环境
uv venv python-bridge\.venv --python 3.11
uv pip install --python python-bridge\.venv\Scripts\python.exe pywin32 pillow pyinstaller pytest

# 3. 编译并直接启动开发版（或双击 start.bat）
npm run dev

# 4. 封装独立 Office 桥接程序并生成 Windows 安装包 (release/OfficeMate-AI-Setup-*.exe)
npm run dist:win
```

---

## 项目结构

```text
officemate-ai/
├── electron/               # Electron 主进程、本地加密配置、多模型客户端、网页反代会话与桥接管理
├── python-bridge/          # 基于 pywin32 的本地 Office COM 全文操控与排版引擎
├── src/                    # React 19 + TypeScript 桌面工作台前端界面
├── scripts/                # 图标生成、解析器校验与 PyInstaller 桥接封装脚本
├── build/                  # 应用主图标资产 (icon.ico / icon.png)
├── docs/                   # 文档配图
└── .github/workflows/      # GitHub Actions Windows 安装包自动构建与发布流水线
```

---

## License

本项目基于 [MIT License](./LICENSE) 开源。
