# 新电脑使用

先检查现有 Python 与渲染器。缺少依赖时在独立目录用 python -m venv .venv 建立环境，使用该环境的 Python 执行 -m pip install -r "<Skill>/requirements.txt"。离线环境用匹配系统与 Python 版本的可信 wheel 加 --no-index --find-links 路径。用 run.py doctor --mode portable 确认实际解释器与缺失依赖。无配套原件也可用 portable=True 生成完整通用稿。通用母版与渲染器分别选择。WPS 需要 Windows、已安装并能运行的 WPS 演示和 pywin32。渲染与退路见[实页与回读](native_workflow.md#实页与回读)。
