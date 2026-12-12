# Word 格式迁移工具（本地版）

把 Word 模板的格式迁移到新文档：生成空白格式文档、Markdown 套模板成稿、提取图表公式。

纯本地运行，文档不上传，无外部服务依赖。

## 启动

双击 `启动.bat`，浏览器打开 <http://127.0.0.1:8765>。

命令行：

```powershell
python cli.py analyze 模板.docx
python cli.py blank   模板.docx -o 新文档.docx --skeleton
python cli.py fill    模板.docx 内容.md -o 新文章.docx --title "文章标题"
python cli.py extract 文档.docx --table-format xlsx
```

## 四个功能

| 功能 | 说明 |
|---|---|
| 分析模板 | 输出样式清单（字体/字号/加粗/对齐/缩进）+ 页面与页边距，可下载 `*_格式报告.json` |
| 生成空白文档 | 按模板样式生成空文档，可选示例段落、可选清空页眉页脚 |
| 套内容成稿 | Markdown（`#`→标题 1/2/3，`-`→列表段落）套模板样式生成文章 |
| 提取图表公式 | 图片、表格（xlsx / docx / csv）、公式（OMML→可编辑 docx），打包 zip + 清单 CSV |

命名规则：图片按「图 1 …」、表格按「表 1 …」、子图按「主图注-子图注」；没有图注时退回「图1」「表1」。

## 依赖

- Python 3.10+
- `python-docx`（必需）
- `openpyxl`（只有导出 xlsx 时需要）

```powershell
pip install python-docx openpyxl
```

## 分支

- **main**（当前）：纯文档处理，不依赖任何模型。
- **vision**：额外支持用本地视觉模型给「没有图注的图片」自动生成文件名，模型按需加载、用完立刻释放显存。

视觉版见 `git checkout vision`。

## 实现要点

- 样式复制靠「打开模板再清空正文」，`styles.xml`、页眉页脚、节设置原样保留；
- 表格和公式导出用「打开原文档 → 只留目标元素 → 另存」，关系（表内图片、OMML）不会断链；
- 图注/表注按段落就近匹配，支持子图合并。

## 目录

```
├─ app.py        网页服务
├─ core.py       四个功能的核心实现
├─ cli.py        命令行
├─ index.html    前端
├─ inbox/        上传的临时文档
└─ out/          产物
```

## License

MIT