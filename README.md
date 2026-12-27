<div align="center">
  <img src="./docs/logo.png" alt="智伴办公 Logo" width="112" height="112" />
  <h1>智伴办公 · OfficeMate AI</h1>
  <p>
    接入 <strong>Microsoft Excel / Word / PowerPoint</strong> 的贴边桌面 AI 工作台<br />
    文件主体全面操控与一键智能排版 · 纯净按需接入 · 内置国内常用网页 AI 反代（免 API Key）
  </p>
</div>

---

## 核心特性（v0.3.0）

1. **纯净主界面 · 按需接入与严格门控**
   - 首次启动零第三方预置干扰：未在设置中登录网页 AI 账号或配置可用 API Key 时，主界面不展示任何第三方供应商选项，仅引导前往「账号与设置」添加。
   - 只有已登录绑定的网页反代账号，或已填写有效 API Key（含本地 Ollama）的模型，才会在主界面顶部和切换列表中出现。
2. **内置 7 大国内常用网页 AI 反代（免 API Key，登录即用）**
   - 设置页内置 **DeepSeek 网页版、豆包、Kimi、通义千问、腾讯元宝、智谱清言、文心一言** 以及自定义网页反代入口。
   - `<webview>` **按需懒加载**、内置加载进度条与失败重试页、顶部联动工具栏可一键折叠；站点输入框/发送/回复 DOM 选择器支持通过仓库 `config/registry.json` **远程热更新**，网站改版无需重装客户端。
3. **文件主体全面操控 + 专业一键排版 + 更可靠的原子撤销**
   - 支持 **「整个文档主体」** 与 **「仅当前选区」** 双范围一键切换，默认覆盖整表/整文/全套 PPT。
   - **Excel**：支持多套整表排版预设（`business` / `minimal` / `financial` / `dark_exec`）、打印页面设置、冻结窗格、合并单元格、工作表管理、全表查找替换、公式报错诊断、数据透视表与跨表批量公式匹配（`XLOOKUP` 不可用时自动回退 `INDEX/MATCH`）；精确快照覆盖字体、字号、对齐、边框与样式。
   - **Word**：自动读取文档大纲、全文预览、页面版式与表格结构（实时识别光标所在表格/单元格与 `│` 断点位置，内置变更签名缓存降低高频轮询卡顿）；支持 **表格结构重构**（`word.edit_table_structure`：增删行列、调整行列尺寸、合并/拆分单元格含按光标拆分、拆分/删除表格）、**单元格批量更新**（`word.update_table_cells`）、**精确断行与分隔符**（`word.insert_break`：格内/段内软换行 `Shift+Enter`、硬回车、按锚点断行、分页/分栏/分节符）、**表格高级排版**（三线表、列宽比例、行高、垂直居中、单元格边距、跨页断行、表头跨页重复）与 **纸张/分栏设置**（`word.page_setup`：A4/A3/B5/Letter 与 1–4 栏）；支持 `UndoRecord` 单步原子撤销，修复选区替换范围控制（`wdFindStop`）与表格单元格尾标保护。
   - **PowerPoint**：支持全套主题排版（`StartNewUndoEntry` 单步原生撤销）、大纲缓存、单页/全套美化、页面增删改序、文本框/表格插入及全套查找替换。
4. **更清爽的工作台界面与多会话体验**
   - 窄栏顶部标题栏精简为常驻高频按钮 + **「窗口布局与主题」弹出菜单**；支持一键折叠「免 AI 直出」条释放更多操作空间。
   - **多会话聊天管理**（自动兼容迁移旧版历史）、支持重新生成与编辑重发；诊断类长结果支持弹窗完整展示并一键复制。
   - 设置页拆分为 **「网页 AI」/「API 模型」/「工作台偏好」/「更新与诊断」** 四个子页，支持配置脱敏导入导出、桥接/快捷键状态监控与本地滚动日志。
   - 全面统一语义化 CSS 变量，彻底清除深色模式残留浅色硬编码。
5. **应用内一键下载、SHA256 校验与安装升级**
   - 智能检测系统代理与直连速度，国内网络自动切换公益加速节点；基于 `latest.json` 与 `SHA256SUMS.txt` 在应用内流式下载、实时显示进度与网速、失败自动切换备用镜像、校验 SHA256 通过后一键安装并重启。

---

## 安装与使用

### 方式一：下载安装版（普通用户推荐）

1. 前往本仓库 [Releases 页面](https://github.com/dissableq/officemate-ai/releases) 下载最新的 `OfficeMate-AI-Setup-x.x.x.exe`。
2. 双击安装向导完成安装（自动创建「智伴办公」桌面快捷方式与开始菜单入口，免装 Python 与 Node.js）。
3. 打开「智伴办公」→ 进入 **「账号与设置」** 登录任意内置国内网页反代账号（或填写你的 API Key）→ 打开任意 Excel / Word / PowerPoint 文件即可开始全文操控与智能排版。

### 方式二：从源码开发、测试与打包

环境要求：Windows 10/11（离线测试与前端构建亦可在 Linux/macOS 运行）、Node.js >= 20、Python >= 3.11（含 `uv`）、Microsoft Office（支持 COM 自动化）。

```powershell
# 1. 安装前端与 Electron 依赖
npm install

# 2. 运行类型检查、前端/主进程单元测试与 Python 离线单测
npm run typecheck
npm test
python -m unittest discover -s python-bridge/tests -p "test_offline_*.py" -v

# 3. 初始化 Python Office COM 桥接虚拟环境（Windows）
uv venv python-bridge\.venv --python 3.11
uv pip install --python python-bridge\.venv\Scripts\python.exe pywin32 pillow pyinstaller pytest

# 4. 编译并启动开发版（或双击 start.bat）
npm run dev

# 5. 封装独立 Office 桥接程序并生成 Windows 安装包 (release/OfficeMate-AI-Setup-*.exe)
npm run dist:win
```

---

## 项目结构

```text
officemate-ai/
├── config/                 # 远程热更新配置清单 (registry.json) 与最新版本清单 (latest.json)
├── electron/               # 模块化 Electron 主进程（窗口/托盘/轮询/IPC/日志/热配置/更新下载器）
├── python-bridge/          # 基于 Action Registry 的 Office COM 桥接引擎（含 actions/ 子模块与离线单测）
├── src/                    # React 19 + TypeScript 工作台界面（拆分 styles/ 与 settings/ 子页）
├── scripts/                # 图标生成、解析器校验、发布清单生成与 PyInstaller 打包脚本
├── tests/                  # Node.js 内置测试运行器的前端/工具/更新模块单元测试
├── build/                  # 应用主图标资产 (icon.ico / icon.png)
├── docs/                   # 文档配图
└── .github/workflows/      # CI 快速校验流水线与 Windows 自动构建发布流水线
```

---

## License

本项目基于 [MIT License](./LICENSE) 开源。
