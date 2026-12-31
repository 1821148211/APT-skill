# 新电脑使用

用 Python 3.10 及以上，在项目目录运行 `python -B -X utf8 "<S>/run.py" doctor --mode portable`，S 为本技能 scripts 的绝对路径，Skill 为其上级目录。先看解释器、缺失依赖和渲染器。缺少依赖时在独立目录用 python -m venv .venv 建立环境，使用该环境的 Python 执行 -m pip install -r "<Skill>/requirements.txt"。离线环境用匹配系统与 Python 版本的可信 wheel 加 --no-index --find-links 路径。安装后用同一解释器重查。模板检查见[模板流程](templates.md#模板流程)。无配套原件也可用 portable=True 生成完整通用稿。通用母版与渲染器分别选择。WPS 需要 Windows、已安装并能运行的 WPS 演示和 pywin32。渲染与退路见[实页与回读](native_workflow.md#实页与回读)。
