# -*- coding: utf-8 -*-
"""office skill 任务清单（按需输出，不在上下文中常驻）。"""

TOPICS = {
    "word": """
# Word 任务清单
- 新建：create 报告.docx --from plan.json --theme business [--toc --cover --header 文字]
  大纲为扁平块列表，每个块必须包含 type 字段；字段定义可通过 `office.py schema` 查询，未知字段会报错。
- 定位与核对：read 文件 --json [--limit N --offset N --max-chars N] 返回 snapshot 与稳定 item id；diff 旧 新 [--limit N] 比较语义变化。
- 也可从 Markdown 创建：create 报告.docx --from draft.md --theme academic --toc
- 合同保真替换：replace 合同.docx -f 原文 -t 新文 --dry-run，记录 snapshot，再添加 --snapshot SNAP --apply
  批量替换使用 --map pairs.json；正则匹配添加 --regex；自动处理跨 run、页眉页脚与表格。
- 组合编辑：edit in.docx --add-para "结论" --style "Heading 1" \
    --margin "top=2.5cm,left=1in" --add-image 图.png --width 5 --add-table "a,b;1,2"
- 目录与水印：edit in.docx --toc --levels 1-3 --watermark "草稿"
- 公式：--add-formula "E=mc^2"（图片）或 --add-formula X --omml-file f.omml（可编辑）
- 交付：写入后自动执行 verify，失败或不可用时返回非零退出码；目录域需在 Word 中按 F9 更新（预览可能显示缓存条目）。
""",
    "slides": """
# PPT 任务清单
- 新建通过 Node 完成：compile.js 中 `require("./scripts/deck-kit.js")`，使用 Deck/slide/save；
  option 对象使用工厂函数，createSlide 必须为同步函数。随后执行 create out.pptx --from compile.js
- 定位与核对：read deck.pptx --json；diff 旧.pptx 新.pptx。
- 编辑：edit deck.pptx --add-slide --title 结论 --content "要点一;要点二"
        edit deck.pptx --add-textbox "谢谢" --slide 5 --left 3.5 --top 3 --size 44 --bold
        edit deck.pptx --add-image 图.png --slide 2 --left 1 --top 1 --width 5
        edit deck.pptx --delete-slide 7
- 替换：replace deck.pptx -f 旧 -t 新 --dry-run，记录 snapshot，再添加 --snapshot SNAP --apply
- 交付：写入后自动执行 verify（渲染、空白页、越界、缺字、占位符）；失败项需逐条修正。
- 注意事项（deck-kit 已自动拦截）：颜色须为 6 位且不带 #；透明度使用 opacity；option 对象不可复用；
  bullet 使用 bullet:true；deck-kit 产物仅提供 layout 0（越界时自动回退并告警）。
- 风格预设：guide style（18 套色板及字号、间距标尺），仅当用户明确要求保守或正式风格时使用。
""",
    "sheet": """
# Excel 任务清单
- 读取：read 表.xlsx（文本）｜ read 表.xlsx --json --sheet S --limit N（snapshot、稳定 id、分页）｜ --structure（工作表、富特性、VBA、透视表探测）
- 修改值：edit 表.xlsx --cell A1=新值 --cell "B2==SUM(A1:A9)"（含括号的公式需加引号）
- 样式：edit 表.xlsx --style A1:D1 --bold --numfmt 0.0% --color FF0000 --bg FFFF00
- 结构：--add-sheet 名称 ｜ --delete-sheet 名称 ｜ --freeze B2 ｜ --merge A1:D1
- 重算：edit 表.xlsx --recalc [--strict]（.xlsm 禁用，会丢失宏）
- 替换：replace 表.xlsx -f 旧 -t 新 [--sheet S] --dry-run，记录 snapshot，再添加 --snapshot SNAP --apply；diff 旧.xlsx 新.xlsx [--sheet S]。
- 富文件：宏、透视表、图表、切片器统一使用本工具（preserve 字节级保留并保存自验），
  禁止通过 openpyxl load_workbook().save() 回写；preserve 失败时会中止并提示 XML 路径。
- 交付：写入后自动执行 verify（失败或不可用时返回非零退出码）；相同内容会命中 verify 缓存，需要重算时添加 --no-cache。公式无缓存值时先执行 recalc。
""",
    "fix": """
# 故障排查
- Excel 打开时提示修复：删除 xl/calcChain.xml 及 Content_Types 中对应 Override，再通过 xlsx_pack 重新打包
- 公式显示旧值或 0：执行 edit f.xlsx --recalc
- 图表、透视表或宏丢失：从原始文件重做；使用 office.py diff 原始.xlsx 新.xlsx 或 office.py tool xlsx_reader.py 新.xlsx --diff-against 原始.xlsx 确认
- 中文乱码：XML 统一使用 UTF-8；CSV 读取时探测 gb18030/gbk，写入时使用 utf-8-sig
- 预览出现方框乱码：安装 Noto Sans CJK（doctor 会提示）
- 替换遗漏：使用 replace（跨 run 引擎），请勿手写 python-docx 循环
- 目录打开为空：在 Word 中按 F9 更新；标题必须使用 Heading 样式
- 中文伪粗体：styles.xml 缺少 w:eastAsia；编辑器与主题已自动声明
- --json 出现 charmap 错误：新入口已自动设置 PYTHONUTF8；直接调用旧脚本时需自行设置
- xpath 命中 0 条：前缀必须为 d:（xlsx_xml 已自动补全）；Git Bash 需设置 MSYS_NO_PATHCONV=1
- 渲染缓存或耗时过长：使用 office.py render FILE --brief --manifest preview.json；强制重新渲染添加 --no-cache
- 需要使用旧版单条命令：office.py tool <script.py> <args>
""",
    "style": """
# 风格预设（可选）
- 仅当用户明确要求“保守”“正式”或“按规范”时使用；默认按 slides 清单自由设计。
- 色板及字号、间距标尺位于 references/style-classic.json：
  palettes[18] 每套包含 5 种颜色（primary/secondary/accent/light/bg 约定），附 style/use 标签。
- 基本要求：正文不小于 14pt，页标题 28-36pt，安全边距 0.4-0.6 英寸，正文左对齐，保持足够对比度。
""",
}
