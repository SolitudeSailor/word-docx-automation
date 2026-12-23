# Word COM 自动化：正确姿势与卡死排查

COM 是能力最全的方案，也是故障率最高的。这份文档的目的是让它**只在必要时刻出场，并且出场时不把任务拖死**。

## 什么时候才用它

只在这三件事上：

1. 把 `.doc` 转成 `.docx`（python-docx 打不开老格式）
2. 导出 PDF 做视觉校验
3. 刷新目录域页码（`TablesOfContents(1).Update()`）

**不要用它做批量编辑。** 逐段落设格式、逐单元格填内容，是最常见的错误用法。

## 可靠骨架

```python
import pythoncom
import win32com.client as win32

pythoncom.CoInitialize()
word = None
try:
    word = win32.Dispatch('Word.Application')
    word.Visible = False          # 不设会弹窗抢焦点
    word.DisplayAlerts = 0        # 不设，任何对话框都会导致永久等待

    doc = word.Documents.Open(str(path), ReadOnly=False, AddToRecentFiles=False)
    # ... 单次批量操作 ...
    doc.Close(SaveChanges=False)
finally:
    if word is not None:
        try:
            word.Quit()
        except Exception:
            pass
    pythoncom.CoUninitialize()
```

三个要素缺一不可：`DisplayAlerts = 0`、`Visible = False`、`finally` 里 `Quit()`。

## 卡死的四个真实原因

### 1. DisplayAlerts 未关

遇到"文件已被占用""字体缺失""兼容性检查"任何弹窗，`Dispatch` 调用会阻塞等待用户点击。脚本没有 UI，就是永久挂起。

### 2. 进程残留

上一次崩溃留下的 WINWORD.EXE 实例会占据 COM 服务，新的 `Dispatch` 可能连到僵尸实例上，拿到一个不再响应的代理对象。

**开工前先清进程**：

```powershell
Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Milliseconds 800
```

少了那个 800ms，新启动的 Word 会和正在退出的旧进程抢文件锁。

### 3. 循环里跨进程调用

这是性能杀手。每次 `p.Range.Font.Size = 12` 都是一次 IPC 往返，1000 个段落 = 1000 次往返，可能几分钟。

**正确做法**：用 `Find.Execute` 批量替换，用 `doc.Content.Find` 一次命中所有目标，用 `Range` 一次性读全文：

```python
text = doc.Content.Text        # 一次拿全文，不要逐段读
```

需要逐段处理时，先把 `Paragraphs` 转成 Python 列表一次性取文本，处理完再考虑要不要写回。**能用一次调用解决的，绝不留到循环里。**

### 4. 版本位数不匹配

64 位 Python + 32 位 Office 会报 `Class not registered`（`-2147221005`）。两者位数必须一致。

查看：

```powershell
python -c "import sys; print(sys.maxsize > 2**32)"   # True = 64位
Get-ItemProperty "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\*\Word\InstallRoot" -EA SilentlyContinue
```

## 错误码速查

| 错误 | 含义 | 处理 |
|---|---|---|
| `-2147221005` Class not registered | 位数不匹配或未装 Office | 换方案，不要试 |
| `-2147418111` Call was rejected by callee | 上一操作未完成，Word 忙 | 加 100-500ms 等待重试一次，不要连试 |
| `-2147023174` RPC server unavailable | Word 进程已死 | 清进程重启 |
| `-2147352567` 需要用户干预 | 弹窗了，DisplayAlerts 没关 | 加 `DisplayAlerts=0` |

## 超时策略

COM 调用没有原生超时。在 PowerShell 里可以用 `Wait-Job` 包一层，在 Python 里只能靠外部监控。

**实用规则**：单次调用超过 60 秒未返回，判定为卡死，立即中止并改用纯 Python 写 XML。不要重启进程反复尝试——大概率同样的地方再卡一次。

第一次失败就该准备 Plan B，第二次失败必须执行 Plan B。

## 替代方案对照

| 需求 | 不用 COM 的做法 |
|---|---|
| `.doc` → `.docx` | `soffice --headless --convert-to docx` |
| `.docx` → PDF | `soffice --headless --convert-to pdf`；或 docx2pdf（内部仍调 COM） |
| 刷新目录 | 交付时告知用户 Ctrl+A → F9 |
| 批量格式化 | python-docx + OOXML，见 ooxml-cookbook.md |

LibreOffice 的转换质量略低于 Word（复杂表格、特殊字体可能走样），但**它不会卡死**。校验排版的场景够用了。
