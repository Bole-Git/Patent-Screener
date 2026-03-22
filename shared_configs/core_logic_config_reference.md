# Core Logic Config Reference

## 当前实际配置文件

- 运行中的 app 实际读取这里：
  `/Users/klvaber/Library/Application Support/PatentAnalyzer/settings.json`

## 源码里的默认配置定义

- 默认模型、分类、界面配置结构：
  `/Users/klvaber/Desktop/Project/Patent APP/patent_app/config.py`

## 不是单独配置文件、而是写在流程代码里的核心规则

- 硬过滤词、泛化词、范围过滤词：
  `/Users/klvaber/Desktop/Project/Patent APP/patent_app/pipeline.py`

## 关键位置

- 默认一级/二级分类、模型预设：
  `/Users/klvaber/Desktop/Project/Patent APP/patent_app/config.py:11`

- `AppConfig` 主配置结构：
  `/Users/klvaber/Desktop/Project/Patent APP/patent_app/config.py:179`

- 实际配置文件路径 `settings.json`：
  `/Users/klvaber/Desktop/Project/Patent APP/patent_app/config.py:170`

- 输出目录、Excel/PDF/日志/继续状态文件命名：
  `/Users/klvaber/Desktop/Project/Patent APP/patent_app/config.py:215`

- 全局硬过滤和范围过滤关键词：
  `/Users/klvaber/Desktop/Project/Patent APP/patent_app/pipeline.py:45`

- 分类启用/禁用逻辑：
  `/Users/klvaber/Desktop/Project/Patent APP/patent_app/pipeline.py:2351`

- 人工确认触发条件：
  `/Users/klvaber/Desktop/Project/Patent APP/patent_app/pipeline.py:2389`

## 我帮你导出的单独文件

- 当前配置脱敏版：
  `/Users/klvaber/Desktop/Project/Patent APP/shared_configs/current_app_settings.redacted.json`

## 说明

- `settings.json` 是“当前实际生效配置”，改它会影响 app 下次启动后的默认值。
- `config.py` 是“默认配置结构和保存/读取逻辑”。
- 很多入排标准、黑名单、分类规则，目前还不在独立配置文件里，而是在 `pipeline.py` 里直接写死。
- 如果你希望后面真正做到“核心逻辑配置单独维护”，下一步最合适的是把 `pipeline.py` 里的规则继续拆到一个单独的 `rules_config.py` 或 `rules.json`。
