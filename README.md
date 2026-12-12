# Word 格式迁移工具（本地版）

一比一复刻 [Word格式迁移工具_便携版]，并加了一个可选能力：**用本地千问视觉模型给没有图注的图片自动命名**。

纯本地运行，文档不上传。

## 启动

双击 `启动.bat`，浏览器打开 <http://127.0.0.1:8765>。

命令行同样可用：

```powershell
python cli.py analyze 模板.docx
python cli.py blank   模板.docx -o 新文档.docx --skeleton
python cli.py fill    模板.docx 内容.md -o 新文章.docx --title "文章标题"
python cli.py extract 文档.docx --table-format xlsx --vision
```

## 四个功能

| 功能 | 说明 |
|---|---|
| 分析模板 | 输出样式清单（字体/字号/加粗/对齐/缩进）+ 页面与页边距，可下载 `*_格式报告.json` |
| 生成空白文档 | 按模板样式生成空文档，可选示例段落、可选清空页眉页脚 |
| 套内容成稿 | Markdown（`#`→标题 1/2/3，`-`→列表段落）套模板样式生成文章 |
| 提取图表公式 | 图片、表格（xlsx / docx / csv）、公式（OMML→可编辑 docx），打包 zip + 清单 CSV |

命名规则与原件一致：图片按「图 1 …」、表格按「表 1 …」、子图按「主图注-子图注」；
没有图注时退回「图1」「表1」。

## 视觉模型：按需加载，用完释放

勾选「用本地视觉模型给无图注的图片自动命名」时才会：

1. 启动 `llama-server`（Qwen3.5-4B + mmproj，端口 18099）
2. 逐张判断图片内容，生成不超过 20 字的描述用于文件名
3. **立刻终止进程**，确认端口释放、显存归还

实测：加载 8 秒，单张判断 4 秒，显存 1783 → 6496 → 1783 MiB。

没有无图注图片、或没有勾选时，模型完全不加载。
如果 18080 上已有在运行的服务，则直接复用、不重复加载。

### 模型路径要按机器改

`vision.py` 顶部三行是**本机路径**，换台电脑必须先改成自己的：

```python
DEFAULT_EXE    = r"D:\千问\runtime\llama\llama-server.exe"
DEFAULT_MODEL  = r"D:\千问\models\Qwen3.5-4B-Q8_0.gguf"
DEFAULT_MMPROJ = r"D:\千问\models\mmproj-4B-F16.gguf"   # 必须和主模型配套
```

三个注意点：

1. **`mmproj` 必须和主模型配套**。用 9B 的 `mmproj-F16.gguf` 配 4B 会直接报
   `mismatch between text model (n_embd = 2560) and mmproj (n_embd = 4096)`，服务起不来。
2. 只用**支持图片输入**的模型（Qwen3.5 系列带视觉塔）。纯文本模型（如 Qwen3-4B-2507）不行。
3. 也可以在代码里改成 `os.environ.get("DSH_VISION_EXE", ...)` 之类，按需覆盖。

启动参数固定为 `-ngl 99 -c 8192 -np 1 --no-mmproj-offload --reasoning-budget 0`：
视觉塔留在 CPU、单槽、关闭思考，这是 8 GB 显卡上验证过的组合。
显存不足 5.2 GB 时 `VisionSession` 会打印警告但仍尝试启动。

## 与原件的关系

- 原件是 PyInstaller 打包的同一套 python-docx/lxml 逻辑，本项目是它的可读源码版；
- 表格导出 docx 采用「打开原文档 → 只留目标表格 → 另存」，因此表内图片和公式不会丢；
- 未实现原件里的「图注在文本框内也能识别」，文本框中的图注仍可能取不到。

## 目录

```
docmigrate/
├─ app.py            网页服务
├─ core.py           四个功能的核心实现
├─ vision.py         按需加载的视觉会话
├─ cli.py            命令行
├─ index.html        前端
├─ inbox/            上传的临时文档
└─ out/              产物
```