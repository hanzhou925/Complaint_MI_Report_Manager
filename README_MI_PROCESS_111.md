# Complaint MI Manager v1.1.1 · Windows 启动修复

## 安装到现有 Manager

1. 如有活动任务，点击「停止并保存」。等任务停止后，再关闭原 Manager 服务的终端窗口。仅关闭网页不会停止服务。
2. 将 ZIP 的内容解压到原有 app.py 所在文件夹。两个新 BAT 文件及 mi_process_v111 应与 app.py 同级。请保留原来的 suite.py、mi_process_v11、workflows、configs、venv 和 runs。若解压时提示覆盖任何旧版程序，请核对包名和目录层级。
3. 先双击 CHECK_MI_PROCESS_111.bat，看到 PASS 后按任意键。这个默认检查只打开本地测试页，约 3 秒后自动关闭 Chrome。若只有按键提示，没有 Python 路径、版本、启动阶段和 PASS，请检查是否打开了旧版的 CHECK_SUITE_START.bat。
4. 可选的网站检查见下文。正式使用请双击 START_MI_PROCESS_111.bat，保持终端窗口开启，核对页面底部为 v1.1.1，并在「高级设置」中选 Google Chrome。离线模式和启动 Manager 网页时不会自动打开 Productivity Suite。正式任务进入 AI 处理时才会按需打开。

~~~text
已有 Manager 目录
├── app.py                         原有
├── workflows/                     原有
├── CHECK_MI_PROCESS_111.bat        新增
├── START_MI_PROCESS_111.bat        新增
├── README_MI_PROCESS_111.md        本说明
└── mi_process_v111/                整个文件夹新增
    ├── start.py
    ├── suite.py
    └── suite_worker.py
~~~

## 可选检查及 Python 选择

与原检查工具一致，优先使用 MI_PYTHON，然后是本目录的 .venv、venv，最后是系统 python。若本机同时有多个环境，请比较控制台的 Python 路径与原来检查成功的路径。若已验证的是当前目录下的 venv，可从 app.py 所在目录打开 PowerShell，并在同一窗口分步执行。第一行仅在需要指定这个环境时使用。

~~~powershell
$env:MI_PYTHON = (Resolve-Path -LiteralPath '.\venv\Scripts\python.exe').Path
.\CHECK_MI_PROCESS_111.bat
~~~

本地检查通过后，若要单独确认公司网站，请在有权访问公司网站的电脑及网络环境下执行以下命令。

~~~powershell
.\CHECK_MI_PROCESS_111.bat --site
~~~

此命令访问 https://ai.global.hsbc/ ，使用独立临时 Chrome 会话。请在该浏览器中按公司正常流程完成登录，程序最多等待 10 分钟识别空白对话框。检查不会上传文件、输入提示词或发送消息。成功后自动关闭，正式运行可能需要重新登录。它使用默认站点和临时会话，不会套用历史任务中的自定义浏览器资料目录或选择器。检查通过只代表能识别空白对话框，不能保证后续上传或生成回复成功。

正式启动时，若刚才设置过 MI_PYTHON，请继续使用同一个 PowerShell 窗口。

~~~powershell
.\START_MI_PROCESS_111.bat
~~~

## 日志判断和恢复

- v1.1 曾要求 Windows 启动器与实际 Python 子进程的 PID 完全相同。v1.1.1 会核对版本和本次启动标识。只要出现「浏览器子进程已就绪」，两个 PID 不同也正常。
- 在「启动 Playwright 驱动」前报错，先核对包文件、启动入口和 Python 路径。若启动器显示缺少文件，请把 ZIP 中的整个文件夹与两个 BAT 放到 app.py 同一层。
- 在「启动可见浏览器」报错，先让其他测试结束，再用相同解释器单独重试本地检查。此时尚未访问公司网站。Chrome 启动上限仍为 180 秒。
- 在「正在访问 Productivity Suite」报错，按公司的正常网络要求检查访问，网页加载上限为 60 秒。若已到「网站已打开」，请核对 SSO 和空白对话框状态。可以反馈最后成功阶段和首行错误，先去掉个人路径、账号、内部地址参数和业务内容。
- 正式任务继续沿用原有配置、计算和运行记录。如果旧任务的输入、业务代码、提示词和配置未变，原来已选 Chrome，且没有发送状态不明的提示，可在「历史记录」打开未完成的任务，选择「断点续跑」。若提示可能已提交，请先核对原对话，避免重复提交。修改了任务设置请新建运行。
- 恢复原版时停止并保存任务，关闭新版服务窗口，再打开原 START_REPORT_MANAGER.bat。不要同时运行多个 Manager。
