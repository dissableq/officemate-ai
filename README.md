<div align="center">
  <img src="./docs/logo.png" alt="智伴办公 Logo" width="112" height="112" />
  <h1>智伴办公 · OfficeMate AI</h1>
  <p>
    接入 <strong>Microsoft Excel / Word / PowerPoint</strong> 的贴边桌面 AI 工作台<br />
    选定单元格直接操作 · 自定义多模型接入 · 内置免费国内网页 AI（DeepSeek 等）
  </p>
</div>

---

## 核心特性

1. **三件套实时联动 & 贴边伴随 & 系统托盘**
   - 自动检测当前正在编辑的 Excel / Word / PowerPoint 窗口并贴靠其右侧伴随工作，同时支持**多文档并开精准下拉切换**、置顶、自动吸附、窄栏 / 宽屏一键切换。
   - 支持**系统托盘常驻与全局快捷键 `Alt+Shift+O` 一键唤起/隐藏**，暂未打开表格时点击顶部 **「打开示例 Excel」** 即可体验。
2. **深度打磨 Excel 选定单元格操控**
   - 自动读取选定单元格的值、公式、坐标与首行表头（含整列/整行大选区安全裁剪保护）。
   - 支持直接写入二维数据矩阵、标准动态公式（`SUM` / `AVERAGE` / `IF` 等）、单元格样式与边框、按条件高亮标色（高于/低于平均值、重复值、阈值）、数据清洗（去空格/换行/去重/统一日期）、排序、新建工作表与生成原生图表。
   - **Word & PowerPoint**：支持润色/替换选区、插入表格、添加审阅批注、改写当前幻灯片文本、新建幻灯片和写入演讲者备注。
3. **默认「预览确认」+ 一键撤销**
   - 默认先弹出清晰变更预览清单供勾选确认，也可随时一键切换为 **「全自动写入」**。
   - 写入前自动保存受影响区域或对象快照，支持工作台内 **「一键撤销」** 精准回滚。
4. **自定义模型接入**
   - 支持一键导入厂商预设（DeepSeek API、通义千问、智谱 GLM、豆包/火山方舟、Kimi、硅基流动、OpenAI、Gemini、Anthropic Claude、本地 Ollama 及任意 OpenAI 兼容接口）。
   - 支持填入地址与 Key 后 **一键自动拉取模型列表** 与 **测试连接**，API Key 通过系统加密保护（Windows DPAPI）存储于本地。
5. **免费国内网页 AI 联动**
   - 默认内置 **DeepSeek 网页版**（本地独立持久化登录态）。
   - 在设置中可按需一键勾选启用 **豆包、Kimi、通义千问、腾讯元宝** 或添加任意其他网页 AI 地址。
   - 提供三步联动工具条：**「1. 填入选区指令」** → 发送 → **「2. 解析网页回复」**（含 **「从剪贴板解析」** 兜底）→ 预览确认后一键写回 Office。

---

## 安装与使用

### 方式一：下载安装版（普通用户推荐）

1. 前往本仓库 [Releases 页面](https://github.com/dissableq/officemate-ai/releases) 下载最新的 `OfficeMate-AI-Setup-x.x.x.exe`。
2. 双击安装向导，选择安装目录并按提示完成安装（自动创建「智伴办公」桌面快捷方式与开始菜单入口，免装 Python 与 Node.js）。
3. 打开任意 Excel / Word / PowerPoint 文件并选中区域，再打开「智伴办公」即可开始操作。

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
├── electron/               # Electron 主进程、本地加密配置、多模型客户端与桥接管理
├── python-bridge/          # 基于 pywin32 的本地 Office COM 引擎与窗口追踪服务
├── src/                    # React + TypeScript 桌面工作台前端界面
├── scripts/                # 图标生成、解析器校验与 PyInstaller 桥接封装脚本
├── build/                  # 应用主图标资产 (icon.ico / icon.png)
├── docs/                   # 文档配图
└── .github/workflows/      # GitHub Actions Windows 安装包自动构建与发布流水线
```

---

## 常见问题

- **提示“Excel 当前处于单元格编辑或弹窗阻塞状态”怎么办？**
  当鼠标光标正停留在某个单元格内输入字符时，Windows Office 会暂停外部写入接口。只需在 Excel 中按 `Enter` 或 `Esc` 退出单元格编辑态再重新应用即可。
- **网页 AI 点击「解析网页回复」没提取到内容怎么办？**
  网页端前端改版时偶尔会影响自动 DOM 提取，只需点击网页回答下方的“复制”按钮，再点工作台上的 **「从剪贴板解析」** 即可识别表格、公式或指令代码块并应用。

---

## License

本项目基于 [MIT License](./LICENSE) 开源。
