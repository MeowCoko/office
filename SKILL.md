---
name: office
description: Word/Excel/PPT 文件生成、编辑、保真替换、Markdown 与 Word 互转及交付校验，支持 docx/pptx/xlsx/xlsm。适用于报告、演示文稿、幻灯片、表格、合同替换与 Markdown 转 Word 等任务。
license: MIT
---

# office

统一入口：`python3 scripts/office.py`。参数查询：`office.py api [verb]`；任务清单：`guide <topic>`；环境自检：`doctor`；旧脚本调用：`tool <script>`。

## 约束

1. 输出不得覆盖输入；写入前以原子方式生成 `.bak` 备份，备份失败则中止。
2. 修改前通过 dry-run 获取 `snapshot`，再携带 `--snapshot SHA` 执行；文件发生变化时拒绝旧快照。
3. 写入完成后自动执行 verify；verify 失败或不可用时命令返回非零退出码，不得视为成功交付。
4. xlsx 操作统一使用本工具（preserve 保留宏、透视表与图表）；禁止通过 openpyxl `save()` 回写。
5. 版式变化后执行 `office.py render FILE --verify --brief [--manifest F]` 并人工检查；`--changedPages` 标记变化页。

## 常用命令

- 新建报告：`create 报告.docx --from plan.json --theme business`（大纲定义见 `office.py schema`）。
- 读取与定位：`read FILE --json [--sheet S] [--limit N --offset N --max-chars N]`，返回 snapshot、稳定 id、总数与分页信息。
- 比较：`diff OLD NEW [--limit N] [--sheet S]`。
- 合同替换：`replace 合同.docx -f 旧 -t 新 --dry-run`，记录 snapshot 后执行 `replace ... --apply --snapshot SNAP`。
- 表格编辑：`edit 表.xlsx --cell A1=值 --cell "B2==SUM(A1:A9)"`；或 `edit FILE --from plan.json --dry-run`，获取 snapshot 后重跑。
- PPT：`compile.js` 引用 `scripts/deck-kit.js`（Deck/slide/save），再执行 `create out.pptx --from compile.js`。
