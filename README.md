# mathtype-wps-formula-converter
Batch-convert LaTeX markers in Word/WPS .docx files into editable MathType equations on Windows. Includes popup handling and batch restarts.
# MathType 公式批量转换工具 v1.0

将 `.docx` 正文中按约定写好的 LaTeX 公式标记，批量替换为真正可编辑的嵌入型 **MathType 公式对象**（`Equation.DSMT4`）。

这个工具是本地 Windows 自动化脚本，不依赖 DSH、不依赖 Python、不依赖网络，也不包含或修改 MathType 本体。

## 它解决什么问题

普通 Word/WPS 里手写成文字或图片的公式不能算 MathType 公式；逐个打开 MathType 复制粘贴又很慢。本工具把：

```text
行内：$E=mc^2$      或  \(E=mc^2\)
显示：\[F=ma\]      或  $$F=ma$$
```

自动换成 MathType 对象，并保留原段落样式。

> 它不是公式识别 AI。公式必须先按上面的方式写出来。

## 运行环境

- Windows 10 / 11，桌面已登录
- WPS 文字 或 Microsoft Word（自动选择系统默认 `.docx` 程序，可用 `-App` 强制）
- MathType 7（测试版本 7.8.0.0），需要本地安装并激活
- Windows 自带的 Windows PowerShell 5.1
- 不需要 Python、Node、DSH，也不需要联网

运行前请保存并关闭 WPS/Word 中已打开的文档，关闭 MathType。工具会自己启动和关闭需要的程序。

## 使用

1. 把 `.docx` 拖到 `MathType公式批量转换.bat`；
2. 或双击 bat，在文件选择框中选文档；
3. 输出到同目录的 `<原文件名>_MathType.docx`，不覆盖原文件。

完整图文说明见 [使用说明.txt](使用说明.txt)。

## 性能与稳定性处理

早期流程在公式较多时会遇到两类问题：

- MathType 的提示框/错误框抢焦点，导致后续剪贴板内容不是公式；
- WPS/Word 的 COM 接口连续插入较多对象后报内存/操作错误。

当前版本做了以下处理：

- 只使用一个独立 MathType 窗口，并在每个公式前清空其工作区；
- 通过 `GetLastActivePopup` 检测并关闭 MathType 模态提示框，最多重试 5 次；
- 每转换 1 个公式就保存一次；
- 每 4 个公式关闭并重启一次 WPS/Word，释放 COM 状态；
- 同段多公式按“从文档末尾向前”的处理顺序，避免已有 OLE 对象造成字符偏移；
- 独占一行的显示公式自动居中、首行缩进清零（可用 `-NoCenterDisplay` 关闭）；
- 转换结束自动清理自己启动的进程。

## 回归测试

| 测试 | 结果 |
|---|---|
| 7 个公式（行内/显示/矩阵/积分/同段多公式），WPS 后端 | 通过，7 个 MathType 对象，0 个遗留标记 |
| 同一份示例，Microsoft Word 后端 | 通过，7 个 MathType 对象 |
| 24 个公式压力测试，分批大小 4 | 通过，24 个对象，分 6 批，0 个遗留标记 |
| 单段 6 个行内公式 + 1 个显示公式，分批大小 2 | 通过，7 个对象 |
| 无公式标记文档 | 自动退出，不生成多余文件 |

## 命令行参数

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "MathTypeAuto.ps1" "输入.docx"
```

| 参数 | 说明 |
|---|---|
| `-App auto\|wps\|word` | 默认 `auto`：按 `.docx` 的默认关联选择，WPS/Word 都可 |
| `-BatchSize 4` | 每几个公式重启一次编辑器 |
| `-OutputFile "输出.docx"` | 指定输出路径 |
| `-NoCenterDisplay` | 关闭独立显示公式自动居中 |
| `-OpenOutput` | 转换完成后自动打开结果 |
| `-KeepMathTypeOpen` | 调试用，转换完成后不关闭 MathType |

自定义安装位置：

```bat
setx MATHTYPE_EXE "D:\你的路径\MathType.exe"
```

## 已知限制

- 仅支持 `.docx`；`.doc` / `.wps` 请先另存为 `.docx`。
- 只处理正文（含正文表格）中的纯文本标记；不处理图片、文本框、页眉页脚。
- 不识别现有 Word 原生公式，也不做 AI 公式识别。
- MathType 的 TeX 支持是 LaTeX 子集，个别复杂命令/环境可能失败；失败时保留中间结果并停止。
- 需要交互式桌面和剪贴板；锁屏、远程断开、同时操作鼠标键盘可能影响焦点。
- 不是在所有 WPS/Word/MathType 版本上都能保证完全一致；本机测试环境见上。

## 文件结构

```text
MathType公式批量转换工具_v1.0/
  MathType公式批量转换.bat
  MathTypeAuto.ps1
  使用说明.txt
  README.md
  示例/
    示例输入.docx
    示例输出.docx
    示例输出.pdf
```

## 使用边界

- MathType 是商业软件。本工具不附带、不破解、不绕过 MathType 授权，使用前需要本机已有合法安装与授权。
- 脚本可自由学习和修改；WPS、Word、MathType 的使用遵循各自许可。
- 工具不联网、不上传文档；所有处理都在本机完成。
