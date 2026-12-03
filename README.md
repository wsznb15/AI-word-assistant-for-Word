# 论文实时写作助手

一个面向 Microsoft Word / WPS 工作流的本地论文写作辅助工具。程序可以直接在后台读取你正在编辑的 Word 文档，或只读监视 WPS/Word 打开的 docx 文件，实时镜像到本地并保存版本；也支持复制文本后通过剪贴板采集。还可以调用大模型完成续写、润色、改写、降重、扩写、精简等任务。

界面使用 Python 自带的 **tkinter**，不依赖 Electron、PyQt 等重型框架；论文默认只保存在本机。

---

## v1.2.2 更新

- 工具栏改为两行：第一行放文件/文档操作（WPS 监视、保存、导入、读取 Word、导出），第二行放剪贴板、Word 后台同步开关与状态；最小窗口宽度下所有按钮都可见。自动保存间隔仍在右侧面板顶部。

---

## v1.2.1 更新

- 工具栏不再显示“自动保存”下拉框；改到右侧面板顶部、“设置”标签页上方，与设置入口同侧。

---

## v1.2 更新

- **WPS 入口重做**：工具栏最左侧新增“监视 WPS/Word 文件…”和“监视当前 WPS 文档”；旧的 Word 按钮明确标注“仅 Microsoft Word”，Word COM 失败时会提示改用文件监视。
- **一键监视 WPS 当前文档**：扫描 `~$` 锁文件，自动找到 WPS/Word 正在编辑的 `.docx` 并开始监视，不需要手动找路径。
- **实验性 `.wps` 原生文件支持**：设置页勾选“允许监视 .wps 原生文件（实验）”后，可尝试监视 `.wps`；若为 WPS 二进制/加密格式会明确提示另存为 `.docx`。
- **诊断日志**：记录文件选择、路径拒绝原因、启动/停止、目标路径和自动检测结果，便于定位“为什么没生效”。
- 文件监视启动时明确提示：在 WPS 中修改后需按 **Ctrl+S**；未保存内容不会同步。

---

## v1.1 更新

- 新增 **docx 文件监视**：选择任意 `.docx`（WPS/Word 均可），只读轮询磁盘保存变化并镜像到编辑区；不调用 COM，不启动/修改 Office。
- 新增 **实验性 WPS 备份快照读取**：默认关闭；开启后可在文件监视基础上读取 WPS 本地草稿，状态栏以“草稿：hh:mm”区分。依赖 WPS 定时备份，间隔不固定，可能不可用。
- 文件监视在覆盖前自动留版本，恢复快照独立存放在 `data/file_watch/latest.json`；Word 后台同步锁定时文件监视让位，解除后补镜像。

---

## 1. 功能一览

| 功能 | 说明 |
|---|---|
| 实时保存 | 检测编辑区变化，按配置间隔自动保存；右侧面板顶部的下拉框可直接选择 5/10/20/30/60 秒，设置页另有 5 秒、10 秒快捷选项；剪贴板导入、AI 应用后会立即保存 |
| Word 后台同步 | 通过 Word COM 定时读取当前文档并实时镜像；最小化后继续，关闭程序停止；首次锁定文档，可手动重新锁定 |
| 文件监视（WPS/任意 docx） | 工具栏最左侧“监视 WPS/Word 文件…”：选择任意 `.docx`，只读轮询磁盘保存变化并镜像；不调用 COM，可与 Word 同步共存；覆盖前自动留版本，恢复快照在 `data/file_watch/latest.json` |
| WPS 一键监视 | “监视当前 WPS 文档”：扫描 `~$` 锁文件，自动找到正在编辑的 docx 并开始监视 |
| .wps 原生文件（实验） | 设置页可开启；仅对可解析的 `.wps` 生效，二进制/加密格式会提示另存为 `.docx` |
| WPS 草稿（实验） | 可选读取 WPS 本地备份快照，状态栏显示“草稿：hh:mm”；默认关闭，依赖 WPS 定时备份，间隔不固定，可能不可用 |
| 快速恢复快照 | Word 每次变化都写入 `data/word_sync/latest.json`（可加密），异常退出后可载入 |
| 多格式输出 | `current.txt`、`current.docx`、`current.json`，JSON 记录时间戳、章节、哈希和版本号 |
| 增量记录 | 每次变化额外写入带上下文的 unified diff（`data/increments/`），用于审计与追溯 |
| 自动备份 | 每次保存生成带时间戳的 TXT 备份，超过上限自动清理最旧文件 |
| 版本管理 | 每次保存发生变化时生成完整快照，并标注来源文档名；可以查看、预览、并排对比当前编辑区与历史版本、回退，也可多选删除或清空全部历史版本 |
| 章节识别 | 自动识别摘要、引言、研究区、研究方法、结果、讨论、结论、参考文献 |
| AI 辅助 | 续写段落、学术润色、改写、降重、扩写、精简、生成文献句子、调整句式 |
| 双协议接口 | 默认 Claude 官方 SDK；也可切换任意 OpenAI 兼容接口（DeepSeek 等） |
| Word 协同 | 后台 COM 自动同步（推荐）；也保留剪贴板监听和手动“读取 Word”功能 |
| 例外处理 | 网络、API、保存、DOCX 占用、剪贴板、Word COM 等异常均有提示，不直接闪退 |
| 本地加密 | 可选口令加密论文文件；加密后通过“导出副本”获得明文 |
| 日志 | 保存时间、变化摘要、版本、剪贴板导入、Word 读取和 AI 调用均有本地日志 |

> AI 生成内容仅作为写作辅助。请人工核对事实、数据、引用和结论，避免学术不端。
> “生成文献句子”会要求模型使用 `[作者, 年份]` 占位符，不虚构具体文献。

---

## 2. 项目结构

```text
AAAB/
├─ main.py                    # 启动入口：配置、日志、加密、主窗口
├─ start_paper_assistant.bat  # Windows 一键启动（命令行备用）
├─ create_shortcut.py         # 重新创建源码版桌面快捷方式
├─ build_exe.py               # PyInstaller 构建脚本
├─ build_exe.bat              # 双击构建 exe
├─ paper_assistant.spec       # PyInstaller 单文件打包配置
├─ requirements-build.txt     # 打包工具依赖（PyInstaller）
├─ config.ini                 # 本地配置（含密钥，已加入 .gitignore）
├─ config.example.ini         # 可公开的配置模板
├─ requirements.txt           # 运行时依赖清单
├─ README.md
├─ .gitignore
├─ assets/
│  └─ paper_assistant.ico     # 桌面快捷方式、窗口和 exe 图标
├─ packaging/
│  └─ version_info.txt        # exe 文件版本信息
├─ dist/                      # 构建输出：便携版 exe、配置模板、说明
├─ paper_assistant/           # 主程序包
│  ├─ __init__.py
│  ├─ config.py               # INI 配置读取/校验/写回
│  ├─ paths.py                # 源码 / PyInstaller exe 路径适配
│  ├─ crypto.py               # 可选本地加密（Fernet + PBKDF2）
│  ├─ logging_setup.py        # 日志轮转 + AI 调用审计 JSONL
│  ├─ utils.py                # 原子写入、哈希、变化摘要等
│  ├─ sections.py             # 中英文论文章节识别
│  ├─ storage.py              # TXT/DOCX/JSON 保存、备份、增量、导入导出
│  ├─ versions.py             # 版本索引、快照、回退、索引损坏恢复
│  ├─ clipboard.py            # 剪贴板轮询与去重
│  ├─ word.py                 # pywin32/COM 手动读取当前 Word 文档
│  ├─ word_sync.py            # Word 后台锁定、轮询、状态与快照
│  ├─ docx_text.py            # DOCX 字节/文件纯文本提取（python-docx + XML 回退）
│  ├─ docx_watch.py           # docx 文件监视：stat 门控、哈希去重、暂停/恢复
│  ├─ wps_backup.py           # 实验：WPS 本地备份快照读取（只读、失败静默）
│  ├─ ai.py                   # Anthropic / OpenAI 兼容接口与 8 种提示词
│  └─ gui.py                  # tkinter 主界面和业务编排
├─ tests/                     # 离线单元/集成测试
│  ├─ test_sections.py
│  ├─ test_config.py
│  ├─ test_storage_versions.py
│  ├─ test_word_sync.py
│  ├─ test_docx_watch.py
│  ├─ test_wps_backup.py
│  └─ test_ai.py
└─ data/                      # 首次运行后自动创建，不提交到 Git
```

默认运行后数据目录：

```text
data/
├─ current.txt               # 当前稿纯文本
├─ current.docx              # 程序生成的 Word 副本
├─ current.json              # 当前稿 + 时间戳 + 章节 + 哈希 + 版本号
├─ versions.json             # 版本索引（加密开启时整体加密）
├─ versions/                 # 每版完整 JSON 快照
├─ increments/               # 每次变化的 diff 记录
├─ word_sync/
│  └─ latest.json            # Word 后台实时恢复快照（可加密）
├─ file_watch/
│  └─ latest.json            # docx 文件监视恢复快照（可加密）
├─ backups/                  # 按时间戳滚动的 TXT 备份
└─ logs/
   ├─ app.log                # 运行、保存、版本、剪贴板、Word、AI 调用日志
   └─ ai_calls.jsonl         # AI 调用审计：模型、字符数、耗时、哈希、状态
```

---

## 3. 安装

### 3.1 环境要求

- Windows 10/11（主力支持；Linux/macOS 可用，但 Word COM 不可用）
- Python **3.10 或更高版本**
- 建议在虚拟环境中安装

### 3.2 安装依赖

```bash
cd <项目所在目录>
python -m venv .venv
.venv\Scripts\activate
python -m pip install -U pip
python -m pip install -r requirements.txt
```

如果 PowerShell 不允许激活虚拟环境，可以直接使用：

```powershell
.venv\Scripts\python.exe -m pip install -r requirements.txt
.venv\Scripts\python.exe main.py
```

依赖说明：

| 包 | 用途 | 是否必需 |
|---|---|---|
| `anthropic` | 默认 Claude 官方接口 | 使用 Claude 时必需 |
| `requests` | OpenAI 兼容接口 | 使用 DeepSeek 等时必需 |
| `python-docx` | DOCX 自动保存和导入 | 使用 DOCX 时必需 |
| `cryptography` | 可选本地加密 | 只有开启加密时需要 |
| `pywin32` | COM 读取 Word | Word 后台同步或手动读取 Word 时需要 |

即使暂时缺少 `python-docx`、`anthropic` 或 `pywin32`，程序仍能启动，并会在启动时
提示缺失项；TXT/JSON 保存、剪贴板和 AI（对应依赖已安装时）不受影响。缺少
`pywin32` 时，Word 后台同步不可用，但剪贴板协同仍可使用。

---

## 4. 启动与第一次使用

### 4.1 双击桌面快捷方式（推荐）

桌面已创建快捷方式：

```text
<桌面>\论文实时写作助手.lnk
```

双击即可启动，不显示命令行窗口。快捷方式使用项目内的 `.venv` 虚拟环境，
工作目录固定为项目根目录。首次使用请先按 3.2 节创建虚拟环境并安装依赖。

如果移动了项目文件夹、重建了虚拟环境，或误删快捷方式，可重新生成：

```powershell
cd <项目所在目录>
.venv\Scripts\python.exe create_shortcut.py
```

如果快捷方式失效，也可以双击项目中的
`start_paper_assistant.bat`，或在命令行运行：

```bash
cd <项目所在目录>
.venv\Scripts\python.exe main.py
```

### 4.2 命令行启动

```bash
python main.py
```

或使用项目虚拟环境：

```bash
.venv\Scripts\python.exe main.py
```

第一次启动会自动生成 `config.ini` 和 `data/` 目录。

### 4.3 使用打包好的 exe（便携版）

自行构建后生成的 Windows 单文件程序（构建方法见第 13 节）：

```text
dist\论文实时写作助手.exe
```

- 双击 exe 即可运行，不需要安装；目标电脑也无需安装 Python 或依赖。
- 首次运行会在 **exe 同级目录**生成 `config.ini` 和 `data/`。
- 请把 exe 放在你有写权限的目录（例如桌面、文档、U 盘）；
  不要放在 `C:\Program Files` 下，否则普通用户可能无法写入配置和论文数据。
- 分发 exe 时只发送 exe（以及可选的 `config.example.ini`），
  **不要**带上自己的 `config.ini`、`data/` 或 `README` 里填过的密钥。
- 由于没有代码签名证书，Windows SmartScreen 可能提示“未知发布者”；
  确认文件来自本项目后再选择继续运行。

打包版自带以下自检功能：

```powershell
cd dist
.\论文实时写作助手.exe --self-test
```

结果写入 exe 同级的 `self_test_result.json`，用于检查 tkinter、DOCX、加密、
pywin32、Anthropic SDK、requests、Word 后台同步模块、保存/版本读写和图标资源是否完整。
正常使用不需要执行该命令。

推荐流程：

1. 打开程序，再打开 Word 论文。
2. 默认开启的“后台同步 Word”会自动锁定当前 Word 文档，把正文实时镜像到左侧编辑区。
3. 可以最小化助手，继续在 Word 中写作；内容、恢复快照和版本会继续保存。
4. 使用 AI 后，按需要把结果复制回 Word；完整使用说明见第 5 节。
5. 程序会按“自动保存间隔”生成版本；可在右侧面板顶部的“自动保存”下拉框中直接调整间隔，
   底部状态栏显示保存状态。
6. 需要找回旧内容时，打开右侧“版本历史”页，选中版本并回退。

常用快捷键：

| 快捷键 | 操作 |
|---|---|
| `Ctrl+S` | 立即保存 |
| `Ctrl+Enter` | 对当前选中文本（未选中则全文）执行 AI |
| `F5` | 后台同步开启时：重新锁定当前 Word 文档；关闭时：手动读取 Word |

---

## 5. Word 端怎么配合使用

### 5.0 WPS 用户（推荐）

WPS 不支持本程序的 Word COM 后台同步，请使用文件监视：

1. 用 WPS 打开目标 **.docx**（WPS 原生 `.wps` 需在设置页开启实验支持）。
2. 在程序工具栏**最左侧**点“**监视当前 WPS 文档**”，程序会自动从 `~$` 锁文件找到当前打开的 docx；也可以点“监视 WPS/Word 文件…”手动选择。
3. 在 WPS 中正常修改，然后按 **Ctrl+S**。约 2 秒内左侧编辑区会镜像新内容并保存版本。
4. 不保存时磁盘文件不变，程序看不到未保存的输入；这是磁盘文件监视的固有限制。
5. 若在设置页开启“读取 WPS 备份快照（实验）”，状态栏可能出现“草稿：hh:mm”，用于补充未保存草稿；间隔由 WPS 决定，不保证可用。
6. 不要点“读取 Word（仅 Microsoft Word）”；它只支持 Microsoft Word 的 COM。

> 常见误区：关闭“后台同步 Word”后，工具栏只剩“读取 Word（仅 Microsoft Word）”，它对 WPS 无效。WPS 请始终用左侧的文件监视入口。

### 5.1 首选：Word 后台实时保存（无需插件）

默认配置下，程序启动后会通过 Windows COM 连接处于运行状态的 Word，
锁定**首次识别到的文档**，每隔约 2 秒读取一次正文并镜像到编辑区。
无需复制粘贴，也不需要编写 Word 插件。

1. 保持助手运行，确认工具栏“后台同步 Word”已勾选。
2. 打开 Word 论文。首次连接后，工具栏会显示 `Word：文档名`。
3. 在 Word 中正常书写。内容变化会在约 2 秒内出现在左侧编辑区。
4. 每次检测到 Word 变化，程序会立即更新
   `data/word_sync/latest.json` 快速恢复快照。
5. 正式 `current.txt/json/docx`、历史版本和备份仍按“自动保存间隔”生成；
   Word 文档关闭、同步关闭、应用退出时会立即保存一次，防止版本滞后。
   历史版本会自动标注该 Word 文档名；镜像覆盖前的快照保留原文档名。
6. 窗口最小化后同步继续；关闭主窗口后同步停止（当前版本不使用系统托盘）。

**锁定与重新锁定：**

- 程序锁定的是同步启动后首次看到的 Word 文档。之后在 Word 中切换到别的文档，
  不会自动跟随，避免把两篇论文混在一起。
- 如需切换到当前 Word 活动文档，点击工具栏的“重新锁定 Word”
  （或按 `F5`），也可以在设置页点击“重新锁定当前 Word 文档”。
- 锁定文档被关闭、重命名或另存为后，状态会变为暂停；重新打开/重新锁定即可恢复。
- Word 未运行或没有打开文档时，状态栏会显示等待提示，不影响本地编辑和保存。

**重要行为：**

- 当前设计为“始终镜像 Word”：新的 Word 正文会覆盖左侧编辑区。
  如果编辑区里有尚未保存的本地/AI 修改，覆盖前会先生成一个
  `Word 覆盖前` 版本；可在“版本历史”中找回。
- 由于 Word 始终是镜像来源，AI 结果如果只留在本工具而没复制回 Word，
  下一次 Word 内容变化时会被覆盖。请把 AI 结果复制/粘贴回 Word 后再继续。
- 只读取 Word 正文。页眉、页脚、脚注、批注、图片、公式、文本框等不会出现在镜像中。
- Word 出现模态框、正在保存、受保护视图或宏阻塞时，读取可能暂时失败；
  程序会显示暂停/异常状态并继续重试，不弹窗打断 Word。

**快速恢复：**

- 后台快照位于 `data/word_sync/latest.json`；开启加密时该文件也会加密。
- 设置页有“载入最近 Word 快照”按钮，可显示时间、文档名、字数并载入。
- 如果应用异常退出，而 current 和版本都不可用，启动时会尝试用最近 Word 快照兜底。
- 后台快照每次变化都更新；正式版本按自动保存间隔产生，避免每 2 秒制造一个版本。

**配置项：**

```ini
[word_sync]
enabled = true
poll_interval_ms = 2000
```

### 5.2 备选一：剪贴板监听

适合不想开启 COM 后台同步，或需要从其他程序采集文字的情况。

1. 保持助手窗口运行，工具栏“监听剪贴板”勾选。
2. 在 Word 中复制论文文本（`Ctrl+C`）。
3. 助手检测到新的剪贴板文本后，根据 `config.ini` 的 `clipboard.mode` 处理：
   - `auto`（默认）：智能判断。新内容包含当前稿，或篇幅明显大于当前稿时，视为整篇替换；否则追加到文末。完全重复的内容会跳过。
   - `append`：总是追加到文末。
   - `replace`：总是替换当前全文。
   - `ask`：每次弹窗询问“替换 / 追加 / 取消”。
4. 导入时会立即保存，并在保存前为当前稿生成版本快照，因此可以回退。

**使用注意：**

- 剪贴板监听是系统级的。复制网址、聊天内容、API Key 等非论文文本也会被识别。
  复制其他资料前，请暂时取消勾选“监听剪贴板”，或把模式改成 `ask`。
- 启动时已经存在于剪贴板的内容不会自动导入，避免把启动前的无关内容混入论文；
  需要时再按一次 `Ctrl+C`。
- 在 AI 输出区用 `Ctrl+C` 复制内容时，程序会主动忽略该剪贴板变化；
  使用“复制结果”按钮也会自动去重。
- 后台 Word 同步开启时，复制整篇文档通常会被镜像去重，不会重复导入。

### 5.3 备选二：手动 COM 读取当前 Word 文档

在后台同步关闭时，工具栏按钮为“读取 Word（COM）”，用于一次性抓取当前活动文档。

1. 安装 `pywin32`：

   ```bash
   pip install pywin32
   ```

2. 打开 Word 和目标论文文档，保持 Word 运行。
3. 在助手中点击“读取 Word（COM）”。
4. 读取成功后选择“替换当前全文”或“追加到文末”。
   选择“替换”后，后续版本会标注该 Word 文档名；选择“追加”则保持原文档名。
5. 本功能只读取 `ActiveDocument.Content.Text`，不会保存、修改或关闭 Word 文档。

如果提示“未检测到正在运行的 Word”，请确认 Word 已打开文档，而不是只停在开始界面；
受保护视图中的文档也可能无法读取。

### 5.4 关于 `data/current.docx`

程序每次保存会生成 `current.docx`，方便直接查看/复制。但如果你在 Word 中打开这个文件，
Windows 可能锁定它，导致后续 DOCX 自动保存失败。此时 TXT/JSON 仍会保存，程序会提示错误。

需要交给导师或在 Word 中继续排版时，建议使用工具栏“导出副本”，把当前内容导出到另一个文件。

---

## 6. AI 配置与接口替换

### 6.1 默认：Claude 官方 SDK

编辑 `config.ini`：

```ini
[ai]
provider = anthropic
api_key = 你的 Anthropic API Key
base_url =
model = claude-opus-5-5
fallback_model = claude-opus-4-8
anthropic_fallbacks = true
temperature = 0.7
max_tokens = 8192
timeout = 120
max_input_chars = 30000
```

然后安装依赖：

```bash
pip install anthropic
```

说明：

- `temperature` 对 Claude 新模型不生效，源码不会向 Anthropic 发送该采样参数。
- 默认开启了服务端拒绝回退（fallback）。如果你的 Anthropic 兼容网关不支持该 beta 参数，
  把 `anthropic_fallbacks` 改为 `false` 后重启。
- API Key 也可以不放配置文件，而设置环境变量：

  ```powershell
  $env:ANTHROPIC_API_KEY = "你的 Anthropic API Key"
  python main.py
  ```

### 6.2 切换为 DeepSeek（OpenAI 兼容接口）

```ini
[ai]
provider = openai_compatible
api_key = sk-你的DeepSeek密钥
base_url = https://api.deepseek.com/v1
model = deepseek-chat
temperature = 0.7
max_tokens = 8192
timeout = 120
```

安装：

```bash
pip install requests
```

程序会向 `base_url + /chat/completions` 发送标准 Chat Completions 请求。

### 6.3 切换为其他 OpenAI 兼容服务

常见配置思路：

| 服务 | base_url 示例 | model 示例 |
|---|---|---|
| OpenAI | `https://api.openai.com/v1` | 以服务商当前可用模型为准 |
| DeepSeek | `https://api.deepseek.com/v1` | `deepseek-chat` |
| Kimi / Moonshot | 以官方文档为准，通常以 `/v1` 结尾 | 以官方文档为准 |
| 通义千问兼容模式 | 以阿里云文档为准 | 以官方文档为准 |
| 本地 Ollama / vLLM / LM Studio | 例如 `http://127.0.0.1:11434/v1` | 本地模型名 |

本地 Ollama / LM Studio（`localhost`、`127.0.0.1`、`::1`）可以不填 API Key；
程序只有在远程接口时才强制要求密钥。若本地服务要求任意 Key，也可以随便填一个占位值。

只要服务支持 `POST /chat/completions`，并且返回：

```json
{
  "choices": [
    {"message": {"content": "正文"}, "finish_reason": "stop"}
  ]
}
```

通常就可以直接使用，无需改代码。

环境变量优先级：

```text
config.ini 的 api_key > PAPER_ASSISTANT_API_KEY > OPENAI_API_KEY
```

### 6.4 接入全新协议（需要少量代码）

如果目标服务不是 OpenAI 兼容协议，可在 `paper_assistant/ai.py` 中扩展：

1. 在 `config.py` 的 `VALID_PROVIDERS` 增加标识（例如 `"my_vendor"`）。
2. 在 `AIClient.process()` 的分支中调用新的 `_call_my_vendor(prompt)`。
3. 新方法必须返回三元组：

   ```python
   def _call_my_vendor(self, prompt: str):
       # 1. 发送 HTTP 请求，使用 self.config.effective_api_key
       # 2. 提取模型返回的纯文本
       # 3. 返回 (文本, usage字典, 是否被截断)
       return output_text, {"input_tokens": 10, "output_tokens": 20}, False
   ```

4. 在 GUI 设置页的接口类型选项中增加该值（可选），或直接改 `config.ini`。
5. 不要忘记处理超时、401、429 和连接失败，并转换为 `AIConfigurationError` / `AIError`。

---

## 7. AI 操作说明

| 操作 | 作用 |
|---|---|
| 续写段落 | 紧接原文续写一段，尽量匹配术语、时态与引用编号 |
| 学术润色 | 提升学术表达、语法和逻辑，不改变事实与数据 |
| 改写 | 改变表达和句子组织，保留原意 |
| 降重 | 深度重述以降低字面相似度，同时保留原意、数据和引用 |
| 扩写 | 仅基于已有信息扩充解释与衔接，约 1.5~2 倍 |
| 精简 | 去除冗余，压缩到约 60%~75%，保留关键信息 |
| 生成文献句子 | 生成可插入的文献引述句，具体引用使用占位符，不虚构文献 |
| 调整句式 | 主动/被动、长短句、语序与连接方式调整 |

操作流程：

1. 在左侧编辑区选中一段文字（不选则使用全文）。
2. 在“AI 辅助”页选择操作，可填写补充要求，例如“保持第一人称”“不要出现‘显著’”。
3. 点击“执行 AI”或按 `Ctrl+Enter`。
4. 在输出区检查并可直接修改结果。
5. 点击“替换选中内容”或“插入光标处”；应用后会立即保存并生成版本。

输入长度默认上限 30000 字符。超过时会提示选中较小片段，程序**不会静默截断**。

---

## 8. 版本、备份与恢复

### 8.1 三种保护层

1. **当前稿**：`current.txt` / `current.docx` / `current.json`，始终保存最新完整内容。
2. **历史版本**：每次内容变化保存时生成 `versions/v_*.json` 完整快照，索引在 `versions.json`。
3. **时间戳备份**：每次保存生成 `backups/backup_*.txt`，数量超过 `max_backups` 后清理最旧备份。

另外 `increments/` 保存每次修改的带上下文 diff，用于快速查看“这次改了什么”。

### 8.2 查看、回退与删除

1. 打开“版本历史”页，列表按时间倒序排列，★ 表示当前版本。
   “来源文档”列显示版本来自哪个 Word 文档或导入文件：Word 同步/Word 读取/文件导入替换会记录
   对应文档名；自动保存、手动保存、剪贴板、AI 和退出保存继承当前文档名；导入追加不改变文档名；
   回退采用目标版本的文档名；没有文档来源或早期版本显示 `—`。
2. 点击某条记录，下方显示该版本预览（超过 30000 字符只预览前部，回退仍是完整版本）。
3. 点击“回退到选中版本”：
   - 先保存当前编辑区内容；
   - 再恢复目标版本；
   - 回退动作本身也会生成一个新版本，因此可以再次回退。
4. “回退到上一版”按当前版本在历史列表中的位置自动选择上一版。
5. 删除历史版本：
   - 单击一条记录可删除单个版本；按住 `Ctrl` 或 `Shift` 可多选；
   - 点击“删除选中版本”，确认后永久删除选中的快照和索引项；
   - 点击“全选”选中全部记录，再点击“删除选中版本”，可一次删除全部；
   - 也可以直接点击“清空全部版本”。
6. 删除只清除历史版本，不会删除当前编辑区、`current.*` 或 `backups/`。
   如果选中范围包含当前版本，当前稿仍保留，只是版本标记会被清除或重新匹配。
7. 清空历史后，后续编辑、自动保存或 Word 后台同步仍可能生成新的历史版本。
   删除操作不可撤销，请确认后再继续。

### 8.3 与当前编辑区对比

1. 在列表中选择**一个**历史版本，点击“对比当前编辑区”；
   也可以右键记录 → “对比” → “与当前编辑区对比”。
2. 对比窗口左侧为所选历史版本，右侧为当前编辑区（**包含尚未保存的修改**）。
   对比本身不会保存内容，也不会生成版本。
3. 颜色含义：
   - 红底并带删除线：历史版本中存在、当前稿已删除或替换的文字；
   - 绿底：当前稿新增或修改的文字；
   - 变更行中未改动的文字铺淡红/淡绿色底，便于定位整行。
4. 两侧纵向滚动同步；长行可各自横向滚动，不影响上下对齐。
5. 点击“刷新对比”读取最新的编辑区内容；若版本已被删除，窗口内会显示错误提示。
6. 两侧内容一致时显示“两侧内容一致”；仅行尾换行不同时会单独提示。

### 8.4 版本索引损坏

程序启动时会尝试从 `versions/` 快照重建 `versions.json`。
如果文件中能检测到加密内容但当前口令不一致，程序会给出提示而不是覆盖数据。

> 自动保存间隔内可以多次输入，但不会每敲一个键就生成一个版本，
> 而是在每次检测到变化的保存点生成快照。右侧面板顶部的“自动保存”下拉框可直接选择
> **5 秒 / 10 秒 / 20 秒 / 30 秒 / 60 秒**；设置页另有 **5 秒** 和 **10 秒**
> 快捷按钮，也可以自行输入 5~3600 秒；间隔越短，版本和备份增长越快。

---

## 9. 配置文件说明

完整模板见 `config.example.ini`。常用项：

| 段 | 键 | 说明 |
|---|---|---|
| `[app]` | `data_dir` | 数据目录；相对路径相对于 `config.ini` |
| | `autosave_interval` | 自动保存间隔，秒，范围 5~3600；右侧面板顶部下拉框可选 5/10/20/30/60 秒，设置页另有 5 秒、10 秒快捷按钮 |
| | `max_versions` | 最多保留版本数 |
| `[clipboard]` | `enabled` | 启动时是否监听剪贴板 |
| | `mode` | `auto` / `append` / `replace` / `ask` |
| | `poll_interval_ms` | 剪贴板轮询间隔，修改后重启生效 |
| | `min_chars` | 小于该长度的文本忽略 |
| `[word_sync]` | `enabled` | 是否启用 Word 后台实时同步 |
| | `poll_interval_ms` | Word COM 轮询间隔，500~10000ms，建议 1000~5000 |
| `[storage]` | `save_txt/docx/json` | 启用的保存格式，至少一种 |
| | `backup_every_save` | 每次保存是否备份 |
| | `max_backups` | 备份数量上限 |
| | `max_increments` | 增量 diff 记录数量上限 |
| `[ai]` | `provider` | `anthropic` 或 `openai_compatible` |
| | `api_key` | 密钥（明文保存在本机） |
| | `base_url` | OpenAI 兼容接口地址，Claude 通常留空 |
| | `model` | 模型名 |
| | `fallback_model` | Claude 服务端回退模型 |
| | `anthropic_fallbacks` | 是否启用 Claude fallback beta |
| | `temperature` | 仅 OpenAI 兼容接口使用 |
| | `max_tokens` | 单次输出上限 |
| | `timeout` | 请求超时秒数 |
| | `max_input_chars` | 单次发送文本上限 |
| | `system_prompt` | 全局系统提示词，可自定义学术风格 |
| `[security]` | `encryption_enabled` | 是否本地加密 |
| | `encryption_passphrase` | 加密口令 |

GUI 的“设置”页可修改常用 AI、保存、剪贴板、Word 后台同步参数并写回 `config.ini`。
数据目录可以在设置页直接切换；如果选择“复制旧数据”，程序会复制后立即切换存储，
否则重启后使用新目录。Word 同步的开关和轮询间隔保存后立即生效。

---

## 10. 本地加密（可选）

### 10.1 开启方式

1. 安装依赖：

   ```bash
   pip install cryptography
   ```

2. 修改 `config.ini`：

   ```ini
   [security]
   encryption_enabled = true
   encryption_passphrase = 请设置并牢记的口令
   ```

3. 重启程序。

也可以不写口令，改用环境变量：

```powershell
$env:PAPER_ASSISTANT_PASSPHRASE = "你的口令"
```

### 10.2 加密范围与限制

- 开启后，`current.*`、版本快照、版本索引、备份、增量 diff 和
  `word_sync/latest.json` 均为加密格式（扩展名保持不变，但内容不可直接阅读）。
- 数据目录内部文件由程序读取；外部查看或交给他人前，使用“导出副本”生成明文。
- **日志文件本身不加密**：开启加密后，保存/版本日志不会写入正文预览，
  `ai_calls.jsonl` 只记录元数据和哈希；但日志中仍会有路径、错误信息等元数据。
- **配置文件不加密**：API Key 和加密口令默认以明文保存在 `config.ini`。
  如果在意，请使用环境变量、Windows 磁盘加密（BitLocker）或系统权限保护。
- 关闭加密或修改口令前，务必先用“导出副本”保存明文；
  否则旧密文可能因口令不一致而无法读取。
- 这是面向个人电脑的轻量加密，不是企业级密钥管理方案。

---

## 11. 安全与隐私

- 论文正文、版本、备份默认只保存在 `data/` 本地目录。
- 执行 AI 功能时，只有你选中（或未选中时的全文）的文本会发送到你配置的模型 API；
  请求还包含系统提示词、任务说明和当前章节名。程序不会上传备份、日志或其他文件。
- API Key 只用于向所配置服务商发请求，不写入日志。
- `ai_calls.jsonl` 记录输入/输出字符数、耗时、文本哈希和状态，不记录完整正文。
- 剪贴板监听会读取系统剪贴板的文本内容。请避免在监听期间复制敏感信息。
- Word 后台同步通过本机 COM 读取已打开的 Word 正文，不联网、不修改 Word 文件；
  读取到的内容写入本机恢复快照和本地稿。
- AI 生成内容可能包含错误或虚构内容，使用前必须人工核实。

---

## 12. 异常处理与常见问题

### 12.1 启动时提示缺少依赖

按提示安装对应包，然后重启：

```bash
pip install python-docx            # DOCX
pip install anthropic              # Claude
pip install requests               # OpenAI 兼容接口
pip install cryptography           # 加密
pip install pywin32                # Word COM
```

缺少某些可选依赖不会导致主程序崩溃，但相应功能不可用。

### 12.2 `current.docx` 保存失败

通常是因为你在 Word 中打开了该文件。关闭 Word 中的 `current.docx` 后等待下次自动保存，
或直接使用“导出副本”。TXT/JSON 已正常保存，不会因 DOCX 失败而丢失内容。

### 12.3 API 返回 401 / 403

- 检查 API Key 是否复制完整；
- 检查 `provider` 与 `base_url` 是否匹配；
- 如果使用环境变量，确认当前终端/启动方式能读到；
- 修改设置后不行时重启程序。

### 12.4 断网或超时

程序会提示“无法连接”“请求超时”等错误，不会退出；编辑和本地保存继续可用。
网络恢复后重新执行 AI 即可。

### 12.5 剪贴板没有反应

- 确认“监听剪贴板”已勾选；
- 确认复制的是文本而不是图片/文件；
- 启动时已存在的内容会被跳过，请重新复制一次；
- 内容少于 `clipboard_min_chars` 会被忽略；
- 完全重复的内容会主动跳过；
- 若轮询间隔被改得过长，重启后生效。

### 12.6 误把无关内容导入论文

打开该次导入产生的版本回退，或按 `Ctrl+Z` 撤销。之后复制无关资料前暂停剪贴板监听，
或把 `clipboard.mode` 改为 `ask`。

### 12.7 Word COM 读取失败

- 只支持 Windows，需要 `pywin32`；
- 必须先启动 Word 并打开文档；
- 受保护视图、正在保存、宏对话框阻塞时可能失败；
- 优先使用剪贴板方式。

### 12.8 加密后文件打不开 / 启动提示文稿读取失败

自动保存文件是密文，直接双击打不开是预期行为。请在程序中打开，或使用“导出副本”。

如果程序启动时检测到本地有 `current.*` 但无法解密，会停止启动并提示，
**不会用空白稿覆盖旧文件**。请恢复 `config.ini` 中相同的加密开关和口令，
或从自己的系统备份/网盘寻找明文副本。如果忘记口令，程序无法恢复。

### 12.9 数据目录切换后看起来是空的

检查是否选择了“否（不复制旧数据）”。旧数据仍在原目录，复制到新目录后重启即可。
使用设置页切换并选择“复制”时，程序会复制并立即切换，无需重启。

### 12.10 Word 后台同步没有反应

- 确认安装 `pywin32`，且 Word 已启动并打开了文档（不是停在开始页）。
- 确认工具栏“后台同步 Word”已勾选，状态显示为 `Word：文档名`。
- 如果显示“等待启动/等待文档”，先打开 Word 文档；必要时关闭再开启一次同步。
- 如果状态是“已暂停”，可能是锁定文档被关闭、重命名或另存为；点击“重新锁定 Word”。
- 受保护视图、Word 模态框、宏/保存对话框可能暂时阻塞 COM；处理完后会自动重试。
- 如果 Word 以管理员身份运行而助手不是，COM 可能无法连接，请保持权限级别一致。
- 后台同步只在程序运行期间生效：可以最小化，但关闭窗口会停止。

### 12.11 Word 同步覆盖了应用里的 AI 结果

这是“始终镜像 Word”的预期行为。覆盖前的未保存内容已写入版本历史，打开
“版本历史”可找到 `Word 覆盖前` 快照。需要保留 AI 结果时，请先复制粘贴回 Word。

---

## 13. 开发与测试

运行离线测试（不访问网络、不调用 Word）：

```bash
python -m unittest discover -s tests -v
```

测试覆盖：

- 中英文章节识别与正文误判防护；
- 配置默认值、非法值修正、环境变量密钥；
- TXT/JSON 保存、备份、增量 diff、解密失败处理；
- 版本创建、去重、裁剪、删除、清空、索引损坏恢复；
- Word 后台轮询、锁定/重锁、去重、暂停状态与 Word 快照加解密；
- DOCX 生成/读取（安装 python-docx 时）；
- AI 提示词、输出清理、缺少密钥、OpenAI 兼容响应解析。

主程序也可以做纯导入检查：

```bash
python -m compileall -q main.py paper_assistant
```

### 13.2 打包 Windows exe

打包工具依赖与运行依赖分开管理：

```bash
# 1. 安装 PyInstaller（仅构建机需要）
.venv\Scripts\python.exe -m pip install -r requirements-build.txt

# 2. 构建
.venv\Scripts\python.exe build_exe.py
```

也可以双击 `build_exe.bat`。构建完成后输出：

```text
dist/
├─ 论文实时写作助手.exe       # PyInstaller onefile，无控制台窗口
├─ config.ini                 # 首次构建时生成的默认配置
├─ config.example.ini
├─ README.md
├─ 版本信息.txt               # 构建时间、文件大小、SHA-256
└─ 自检可选：运行 exe --self-test 生成 self_test_result.json
```

构建说明：

- `paper_assistant.spec` 使用单文件 GUI 模式，包含 tkinter、python-docx/lxml、
  cryptography、requests、Anthropic SDK、pywin32 COM 模块、图标和版本资源。
- `paper_assistant/paths.py` 保证 exe 的 `config.ini` 与 `data/` 写在 exe
  同级目录，而不是 PyInstaller 的临时解压目录。
- 重复构建时不会覆盖已存在的 `dist/config.ini`，避免丢失本机 API Key。
- 每次启动 exe 会先解压到系统临时目录，因此首次启动比源码版稍慢；
  程序退出后临时目录会自动清理。
- 打包版仍受模型 API Key、网络、Word COM 环境和加密口令影响，与源码版一致。
- 对外分发时只分发 exe；不要分发含 API Key 的 `config.ini` 和含论文的 `data/`。

自检示例：

```powershell
cd .\dist
.\论文实时写作助手.exe --self-test
Get-Content .\self_test_result.json
```

---

## 14. 已知限制

1. 版本按“保存点”生成，不是逐按键记录；Word 后台同步的快速快照每次变化更新，
   正式版本按自动保存间隔生成，可通过缩短自动保存间隔提高粒度。
2. DOCX 为程序生成的基础排版（标题样式 + 宋体），复杂公式、图片、批注、脚注不会从纯文本恢复。
3. 剪贴板是全局监听，不区分来源应用；需要时手动暂停。
4. Word COM 读取全文不包含页眉、页脚、批注、脚注、图片、公式、文本框等对象。
5. Word 后台同步只在程序运行时生效：窗口最小化后继续，关闭程序后停止；
   未保存文档另存为或重命名后需要重新锁定。
6. “始终镜像 Word”会覆盖左侧编辑区；未保存的本地/AI 改动会先生成版本，
   但仍建议把需要的 AI 结果及时复制回 Word。
7. 手动删除历史版本不可撤销；只删除版本快照，`current.*` 和 `backups/` 仍会保留。
   清空历史后，后续编辑、自动保存或 Word 后台同步仍可能产生新版本。
8. 本地加密使用固定应用盐和口令派生密钥；忘记口令无法找回，也不替代全盘加密。
9. AI 输出质量取决于所配置的模型；程序通过提示词约束“不虚构”，但不能替代人工核查。
10. 同一数据目录不建议同时运行多个程序实例，否则版本索引可能发生竞争。

---

## 15. 快速命令清单

```bash
# 安装（当前项目已经完成）
python -m pip install -r requirements.txt

# 启动
python main.py
# 或
.venv\Scripts\python.exe main.py
# 或双击 start_paper_assistant.bat / 桌面快捷方式

# 重新创建源码版桌面快捷方式
.venv\Scripts\python.exe create_shortcut.py

# 构建 Windows exe
.venv\Scripts\python.exe -m pip install -r requirements-build.txt
.venv\Scripts\python.exe build_exe.py

# 测试
python -m unittest discover -s tests -v

# 检查语法
python -m compileall -q main.py paper_assistant
```

如需从零开始配置：把 `config.example.ini` 复制为 `config.ini` 后填写 API Key，
或在没有 `config.ini` 时直接启动，让程序生成默认配置。
