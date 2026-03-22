# Patent Analyzer

这个项目把原来的专利分析脚本整理成了一个可视化桌面工具。你以后只需要选择 `source.xlsx` 或同结构的 Excel 文件，选好模型供应商、填好 API Key，点击“开始分析”，程序就会按原脚本流程执行，并输出结果文件。

## 已实现的输出

- Excel 报告：包含专利号、标题、申请人、靶点与机制、适应症、分类、置信度、链接
- PDF 报告：和 Excel 同步生成，便于直接发送或打印
- 运行日志：记录 AI 初筛、全文抓取、人工确认和最终输出路径

每次运行都会在你选择的输出目录下生成一个新的时间戳子目录，避免覆盖旧结果。

## App 界面能力

- 选择输入 Excel
- 选择输出目录
- 选择“预设 Python”并从现有脚本一键读取默认配置
- 选择“继续状态”并从上次暂停的结果继续分析
- 选择模型供应商：DeepSeek / OpenAI / MiniMax / 自定义兼容接口
- 输入模型名称、API Key、Chat 接口 URL
- 可选启用 `JSON response_format`
- 配置重点申请人 / VIP 公司
- 配置靶点别名映射
- 查看实时日志和进度
- 运行中点击“暂停”，在安全节点导出当前已分析结果，并保存一个可继续分析的状态文件
- 暂停后可直接点击“继续分析”，沿着上次已完成的 AI 初筛 / 全文深挖结果继续工作
- 对低置信度条目进行人工确认、删除或修正

## 模型接入说明

- DeepSeek：默认使用 `https://api.deepseek.com/chat/completions`
- OpenAI：默认使用 `https://api.openai.com/v1/chat/completions`
- MiniMax：默认使用 `https://api.minimaxi.com/v1/chat/completions`
- 自定义兼容接口：适合其他 OpenAI 兼容模型服务，你可以自己填模型名和 URL

如果某个供应商不支持 `response_format`，把界面里的 `启用 JSON response_format` 取消勾选即可。

## 从旧脚本读取预设

你可以把原来的分析脚本作为“预设 Python”导入。程序会直接读取脚本里的这些常量，自动填入界面：

- `KEY_APPLICANTS`
- `VIP_COMPANIES`
- `TARGET_ALIAS_MAP`
- `MAX_CONCURRENT_SCRAPES`
- `MAX_API_CONCURRENCY`
- `BATCH_SIZE`
- `API_URL`

这个读取过程是基于语法解析，不会执行外部 Python 脚本本身。

## 暂停后继续分析

当你在运行中点击“暂停”并选择导出时，程序会在本次输出目录里额外生成一个 `*_resume_state.json`。

- 继续时可以在界面里选择这个状态文件
- 也可以直接把整个暂停输出目录填到“继续状态”里，程序会自动找到里面的状态文件
- 点击“继续分析”后，会沿着上次已经完成的结果继续跑，不会把已完成的条目从头重做
- 继续分析会继续写回原来的时间戳输出目录，Excel / PDF / 日志会在原位置更新

## 首次安装

先在项目目录执行：

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python -m playwright install chromium
```

## 启动方式

安装好依赖后，双击：

`run_patent_analyzer.command`

或者手动执行：

```bash
.venv/bin/python main.py
```

## 打包成 macOS App

如果你想生成 `.app`，执行：

```bash
./build_mac_app.sh
```

默认会在 `dist/Patent Analyzer.app` 生成打包结果。
