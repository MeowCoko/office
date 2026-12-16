# office

Word、Excel 与 PowerPoint 文档的生成、编辑、保真替换、格式转换及交付校验工具集，支持 `docx`、`pptx`、`xlsx` 与 `xlsm`。

## 功能

- 统一命令行入口，动词自动补全，内置参数说明与任务清单。
- Word：从 JSON 大纲或 Markdown 生成文档，支持封面、目录、页眉页脚、水印、公式、图片与表格；支持语义差异比较。
- Excel：单元格与样式编辑、公式重算、XML 层读写；通过 `preserve` 保留宏、透视表、图表与切片器等未建模部件。
- PowerPoint：通过 `deck-kit.js` 结构化生成演示文稿，支持幻灯片、文本框、表格、图片与备注编辑。
- 安全约束：输出不覆盖输入，写入前生成 `.bak` 备份，修改前校验 `snapshot`，写入后自动执行 `verify` 并据退出码判定结果。
- 交付校验：检查文件可打开性、渲染结果、空白页、文本完整性、占位符、文本越界、CJK 字体、公式错误与视觉回归。

## 环境要求

- Python 3.8 及以上
- Python 依赖：`python-docx`、`python-pptx`、`openpyxl`、`pandas`、`lxml`
- 可选依赖：`matplotlib`（公式渲染）、`pillow`
- 系统工具：LibreOffice（`soffice`）、poppler-utils（`pdftoppm`、`pdftotext`）
- Node.js：仅创建 PPT 时需要；`vendor/node_modules` 已内置 `pptxgenjs` 及其依赖

可通过以下命令检查环境：

```bash
python3 scripts/office.py doctor
python3 scripts/office.py doctor --full
```

## 快速开始

```bash
# 查看全部动词与参数
python3 scripts/office.py api
python3 scripts/office.py api edit

# 查看任务清单
python3 scripts/office.py guide word
python3 scripts/office.py guide sheet
python3 scripts/office.py guide slides

# 新建文档
python3 scripts/office.py create 报告.docx --from plan.json --theme business

# 读取与差异比较
python3 scripts/office.py read 报告.docx --json
python3 scripts/office.py diff old.docx new.docx

# 保真替换（先 dry-run 获取 snapshot，再携带 snapshot 执行 apply）
python3 scripts/office.py replace 合同.docx -f 旧文本 -t 新文本 --dry-run
python3 scripts/office.py replace 合同.docx -f 旧文本 -t 新文本 --snapshot <SHA> --apply

# 编辑表格并重算公式
python3 scripts/office.py edit 表.xlsx --cell A1=值 --cell "B2==SUM(A1:A9)"
python3 scripts/office.py edit 表.xlsx --recalc --strict

# 校验与渲染
python3 scripts/office.py verify 报告.docx --json
python3 scripts/office.py render 报告.docx --verify --brief --manifest preview.json
```

使用约束与常用命令见 [SKILL.md](SKILL.md)；各模块职责见仓库目录结构。

## 目录结构

```
office/
├── SKILL.md               使用约束与常用命令
├── officekit/             共享内核：备份、OOXML、LibreOffice、CJK、保留层等
├── scripts/               CLI 入口与各格式生成、编辑、校验脚本
├── references/            风格预设
├── templates/             minimal_xlsx 模板
├── vendor/                内置 Node 依赖（pptxgenjs）
└── tests/                 离线回归测试
```

## 测试

```bash
python3 -B -m unittest discover -s tests
```

## 许可

MIT License，详见 [LICENSE](LICENSE)。
