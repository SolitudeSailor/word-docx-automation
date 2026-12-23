# 第三方依赖与可选光标

Python 运行环境使用 [python-docx](https://github.com/python-openxml/python-docx)、[Pillow](https://github.com/python-pillow/Pillow) 和 [pywin32](https://github.com/mhammond/pywin32)。具体版本见 requirements.txt。Microsoft Word 由用户自行安装。

## Automatic-Word

彩色指针适配 [myzhao0114-del/automatic-word 的 cursors.py](https://github.com/myzhao0114-del/automatic-word/blob/52fc0f78ab9307f022459f9d93a6b643a3b5ffca/autoword/cursors.py)。该版本未确认再分发授权，本仓库不包含该文件，也不会自动下载。请仅在有权使用且信任该代码时启用。模块会作为 Python 程序在本地执行。

在仓库根目录运行，将路径替换为已有的本地文件：

~~~powershell
pwsh -File ./setup.ps1 -CursorSource 'D:\Projects\automatic-word\autoword\cursors.py'
~~~

安装脚本校验 SHA-256 后将文件放入忽略提交的 `.local/cursors.py`。版本不匹配时会停止安装该模块。移走这个文件即可关闭光标。

- 上游提交 `52fc0f78ab9307f022459f9d93a6b643a3b5ffca`
- SHA-256 `48a6668b263abd9a45b57d1826061b0c3cd94ef85cab26357c2761ea99cfef66`

光标模块通过独立进程读取最新编辑位置。短任务、窗口被遮挡或 Word 未能返回坐标时，部分或全部动画可能跳过。
