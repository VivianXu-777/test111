# memoQ QA Tool

用于 `memoQ Table RTF / TSV / CSV` 的半自动翻译质检工具，现已同时提供：

- `Python CLI`：适合技术用户批量运行
- `Desktop GUI`：适合后续打包为 `Windows EXE`，面向非技术用户点击操作

核心流程如下：

1. 解析双语表格，抽取 `source/target/segment_uid`
2. 执行硬规则检查
3. 生成可批量粘贴到 DeepSeek 网页版的 prompts
4. 回收 LLM JSONL 结果
5. 输出 `issues.xlsx` 和 `summary.xlsx`

## 已实现规则

- 未转义单引号报错：`'` 必须写成 `\'`
- 单位必须保留国际制 token：`s, min, h, m, km, L, mL, W, V, A, km/h, kWh, g, kg, °C, °F`
- `Li Auto` 必须原样保留
- 转义符、tag、变量必须原样保留：
  - 转义符：`\\n`, `\\r`, `\\t`, `\\'`, `\\"`, `\\\\`
  - tag：`<b></b>`、`<ph id="1"/>`
  - 变量：`{count}`, `{0}`, `%s`, `%1$s`, `%d`, `%f`, `%1$d`, `%%`
- 数字一致性检查
- 术语表检查（CSV/TSV/XLSX）
- 术语宽松匹配模式：可识别归一化命中，并把疑似术语变体单独标记为 `TerminologyVariant`

## 使用方式

### A. 图形界面版（推荐给非技术用户）

安装依赖后，可直接启动桌面界面：

```bash
cd /path/to/memoq_qa_tool
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
pip install -e .
memoq-qa-gui
```

图形界面包含两步：

1. `Prepare`
2. `Finalize`

在界面中选择文件和文件夹后，直接点击按钮即可运行，无需手写命令。

### B. 命令行版

如果你仍希望用命令行，可按下面方式安装：

```bash
cd /path/to/memoq_qa_tool
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
pip install -e .
```

## 输入格式

推荐直接使用 memoQ 导出的 Table RTF，或先另存为 TSV。

示例表头：

```tsv
ID	segment_uid	English	Arabic	Comment	Status
1	77da4992-73f7-4549-b80d-63b92f8aad6b	Park the vehicle and start pairing	أوقف المركبة وابدأ الاقتران		Confirmed
```

如果你的实际表头中没有 `segment_uid` 这一列，但数据里确实有一列 GUID，工具会尝试自动识别。

## 术语表示例

```csv
en,ar
Phone Key,مفتاح الهاتف
customer service,خدمة العملاء
```

也兼容旧格式 `source_term,target_term,lang,note`。
如果你使用双列表头，请把 `--target-lang` 传成目标语言列名，例如 `ar`、`ru`、`es`。

## 命令行用法

### 1. prepare

执行解析、硬规则检查，并生成 `segments.xlsx`、`rules_issues.xlsx` 和 DeepSeek prompts。

```bash
PYTHONPATH=src python3 -m memoq_qa prepare \
  --input examples/sample_table.tsv \
  --glossary examples/sample_glossary.csv \
  --target-lang ar \
  --output-dir out/sample_run \
  --source-column English \
  --target-column Arabic \
  --glossary-match-mode loose \
  --batch-size 10
```

输出内容：

- `segments.jsonl`
- `rule_issues.jsonl`
- `segments.xlsx`
- `rules_issues.xlsx`
- `prompts/batch_001.txt`
- `llm_results/` 空目录

### 2. 将 prompts 发给网页版 LLM

- 打开 `prompts/batch_001.txt`
- 复制全部内容到 DeepSeek 网页版
- 将模型返回的 JSONL 保存到 `out/sample_run/llm_results/batch_001.jsonl`

返回格式必须是 JSONL，每行一个对象，例如：

```json
{"segment_uid":"77da4992-73f7-4549-b80d-63b92f8aad6b","verdict":"pass","severity":"minor","categories":["accuracy"],"evidence":"","suggested_fix":""}
{"segment_uid":"8f9b6615-5aea-4a9d-9bda-43dc3bc711bf","verdict":"fail","severity":"major","categories":["accuracy"],"evidence":"第二句遗漏 still fails 的条件关系。","suggested_fix":"改为在保留原意的前提下表达“如果配对仍失败，则联系客户服务”。"}
```

### 3. finalize

合并规则问题和 LLM 结果，输出最终 issue 表。

```bash
PYTHONPATH=src python3 -m memoq_qa finalize \
  --prepared-dir out/sample_run
```

输出内容：

- `issues.xlsx`
- `summary.xlsx`

## Excel 文件说明

- `segments.xlsx`
  - 全量句段，便于筛选和抽检
  - `qa_result=Correct` 表示该行无问题；以 `Error | ...` 开头表示有问题（可直接筛选错误行）
- `rules_issues.xlsx`
  - 仅硬规则命中的问题
- `issues.xlsx`
  - 最终问题表，可直接发给译员确认
  - `needs_term_review=Y` 表示该行是 `TerminologyVariant`（疑似术语变体），建议术语统一复核
- `summary.xlsx`
  - 问题类型和严重度统计

## 可配置列

- `--source-column`: 源文列名，例如 `English`
- `--target-column`: 译文列名，例如 `Arabic`
- `--target-lang`: 术语表语言过滤，例如 `ar`, `th`, `tr`
- `--glossary-match-mode`: `strict` 或 `loose`

## 术语匹配模式

- `strict`
  - 仅接受译文中精确包含术语表目标词
- `loose`
  - 先做归一化匹配：忽略大小写、常见标点差异、重复空格、阿拉伯语变音符号
  - 如果仍未命中，但检测到相似短语，则输出 `TerminologyVariant`，严重度为 `Minor`
  - 如果既不是精确命中，也不是疑似变体，仍输出 `Terminology`

## 当前限制

- RTF 解析依赖 `striprtf` 提取纯文本；如果某些 Table RTF 导出结构特殊，建议先在本地另存为 TSV 再跑工具
- 术语匹配当前使用简单包含逻辑，适合第一版半自动 QA
- LLM 结果需要按指定 JSONL 格式回填

## Windows EXE 打包

当前仓库已经包含桌面 GUI 和 Windows 打包脚本，适合后续交付给非技术用户。

### 在 Windows 上生成 EXE

```bat
scripts\build_windows_exe.bat
```

打包完成后，输出位置为：

```text
dist\memoq-qa-tool\memoq-qa-tool.exe
```

### 打包说明

- `launch_gui.py` 是 PyInstaller 的 GUI 启动入口
- `requirements-build.txt` 包含 EXE 打包所需依赖
- `scripts/build_windows_exe.bat` 会自动创建 `.venv`、安装依赖并执行打包

### 给最终用户的使用方式

- 双击 `memoq-qa-tool.exe`
- 选择 `Table RTF / TSV / CSV`
- 选择术语表
- 点击 `Run Prepare`
- 把 `prompts` 目录中的文本发送给网页版 LLM
- 将返回的 JSONL 保存到 `llm_results`
- 点击 `Run Finalize`
- 直接查看导出的 `issues.xlsx`、`summary.xlsx`、`segments.xlsx`

## GitHub 自动生成 EXE

如果你的电脑上不能安装任何东西，推荐使用 GitHub 的 Windows 云端环境自动打包。

本项目已经包含工作流文件：

- `.github/workflows/build-windows-exe.yml`

它会在 GitHub 的 `windows-latest` 环境中自动：

1. 安装 Python 和依赖
2. 运行 `PyInstaller`
3. 生成 `memoq-qa-tool-windows.zip`
4. 把 zip 作为 GitHub Actions artifact 上传

### 你怎么用

1. 把整个项目上传到 GitHub 仓库
2. 打开仓库的 `Actions`
3. 找到 `Build Windows EXE`
4. 点击 `Run workflow`，或直接向 `main/master` 推送代码
5. 等待执行完成
6. 在该次运行页面下载产物 `memoq-qa-tool-windows`

### 下载后会得到什么

下载的 artifact 中包含：

- `app/`
- `README.md`
- `START_HERE.txt`

其中真正运行的程序位于：

```text
app/memoq-qa-tool.exe
```

### 最终用户是否需要 Python

不需要。

只要你从 GitHub 下载的是已经打包好的 `memoq-qa-tool-windows.zip`，最终使用者只需要：

1. 解压 zip
2. 打开 `app`
3. 双击 `memoq-qa-tool.exe`

### 上传仓库前建议

仓库根目录已经补充了 `.gitignore`，默认会忽略：

- `.venv`
- `out`
- `dist`
- `build`
- `__pycache__`

这样上传到 GitHub 时不会把本地产物一起传上去。
