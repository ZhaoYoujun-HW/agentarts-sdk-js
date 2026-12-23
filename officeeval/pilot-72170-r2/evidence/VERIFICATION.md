# OfficeEval pilot-72170-r2 — 验证记录

This is by an automated agent, not a human.

## 输入与产出

- 任务说明：`officeeval/pilot-72170-r2/task.md`
- 修改文件：仅 `officeeval/pilot-72170-r2/input/Word.docx`（文件名保持不变）
- 构建脚本：`evidence/build.py`（直接编辑 OOXML 包，python-docx/lxml）
- 原始素材副本：`evidence/source_Word.docx`（175 段的原始素材，供复现）
- 域结果上下文：`evidence/ctx.json`（目录/图表目录/索引的缓存结果与页码）
- 自检脚本：`evidence/verify_task.py`

复现命令（在仓库根目录）：

```bash
python3 officeeval/pilot-72170-r2/evidence/build.py \
  officeeval/pilot-72170-r2/evidence/source_Word.docx \
  officeeval/pilot-72170-r2/input/Word.docx \
  officeeval/pilot-72170-r2/input/图片1.jpg \
  officeeval/pilot-72170-r2/evidence/ctx.json
python3 officeeval/pilot-72170-r2/evidence/verify_task.py \
  officeeval/pilot-72170-r2/input/Word.docx
```

## 九项要求实现与自检

| # | 要求 | 实现 | 自检 |
|---|------|------|------|
| 2 | 封面：题目/作者/专业置于 1 个文本框并居中；四周型环绕、页面左右居中；页面下侧插入图片1.jpg，紧密型环绕并加映像 | `wps` 文本框（3 段居中文字）+ 图片 `image_cover.jpg`（`wrapTight` + `a:reflection`），`positionH align=center relativeFrom=page` | wrapSquare / wrapTight / reflection 均存在；封面文本存在 |
| 3 | 封面、目录、图表目录、摘要、1–5 章、参考书目、专业词汇索引各自独立分节且新页开始 | 重建 11 个 `sectPr`，全部 `w:type=nextPage` | 11 sections，all nextPage |
| 4 | “正文文字”首行缩进 2 字符、段前段后 0.5 行；“标题1”自动编号改为“第1章…”；2.1.2 编号列表用“1)、2)、3)…”；复制“项目符号列表”样式并用于 2.2.1 列表 | 修改样式 `ac` 的 `ind/spacing`；`abstractNum 0` lvl0 `lvlText=第%1章`；新增 `abstractNum 20`（`%1)`）用于 p25–30；新增样式 `项目符号列表`（`a100`）用于 p47–49 | 6 项全部 PASS |
| 5 | 脚注转尾注且位于每节末尾；“目录”节插入目录替换占位，含各级标题及摘要/参考书目/专业词汇索引且与标题1同级 | 15 个脚注引用改为 `endnoteReference` 并迁移 `endnotes.xml`；各节 `endnotePr/pos=sectEnd`；`TOC \o "1-3"` 字段（结果已缓存），三段级标题加 `outlineLvl=0` | footnoteReference=0，endnoteReference=15，endnotes≥15，pos=sectEnd，TOC \o 字段 PASS |
| 6 | 图片题注用 SEQ 自动编号；“图表目录”节插入官方格式图表目录；正文黄色底纹图表编号引用改交叉引用 | 7 个题注 `SEQ 图 \* ARABIC`（带书签 `_RefFigN`）；`TOC \c "图"` 字段；7 处高亮“图N”替换为 `REF _RefFigN \h` | 7 SEQ、7 REF、TOC \c PASS |
| 7 | 所有“ABC分类法”标记索引项；删除“供应链”索引项；更新索引 | 在 p58/59/61/62/138 追加 `XE "ABC分类法"`；删除全部 `XE "供应链"`；重建索引结果 | XE ABC=5，XE 供应链=0，INDEX 字段 PASS |
| 8 | 页脚居中页码：封面无；目录/图表目录连续 Ⅰ、Ⅱ、Ⅲ；摘要/正文/参考书目/索引连续 1、2、3 | 新建 2 个页脚部件（PAGE 字段）；`pgNumType`：目录 `upperRoman start=1`、图表目录 `upperRoman`、摘要 `decimal start=1`，其后 `decimal`；封面无 footerReference | pgNumType 组合与 footer PAGE 字段 PASS |
| 9 | 删除所有空行；最后更新目录、图表目录和索引 | 删除正文所有空段落；TOC/图表目录/索引结果已按最终版式缓存；`settings/updateFields=true` | 无空段落 PASS |

## 结构与版式校验

- `verify_task.py`：**32/32 项通过**。
- LibreOffice headless 导出 PDF：**19 页**正常渲染；封面含题目/作者/专业及图片1.jpg；目录页页码 `I`、图表目录页页码 `II`、摘要页页码 `1`。
- 目录条目页码与实际渲染页逐条比对一致；图表目录 7 条页码一致。
- “1)、2)、3)…”自动编号、“项目符号列表”项目符号、正文首行缩进均正常显示。

```
PASS 11 sections
PASS all nextPage
PASS no footnoteReference
PASS 15 endnoteReference
PASS 15 endnotes
PASS endnote pos sectEnd
PASS 正文文字 firstLineChars200
PASS 正文文字 beforeLines50/afterLines50
PASS 项目符号列表 style exists
PASS heading1 lvlText 第%1章
PASS decimal %1) numbering exists
PASS 3 paragraphs use 项目符号列表
PASS 6 paragraphs numId20 (1) list
PASS TOC \o field
PASS TOC \c 图 field
PASS 7 SEQ 图 fields
PASS 7 REF fields
PASS XE ABC >=5
PASS XE 供应链 ==0
PASS INDEX field
PASS upperRoman start1 present
PASS decimal start1 present
PASS upperRoman continue present
PASS footer PAGE fields >=2 parts
PASS wrapSquare present
PASS wrapTight present
PASS reflection present
PASS cover title text
PASS cover author
PASS cover major
PASS updateFields true
PASS no empty paragraphs
SUMMARY 32/32
```

## Before / After 证据

- `evidence/before_montage.jpg`：基线（仓库未修改的 `input/Word.docx`，12 页）实际渲染。
- `evidence/after_montage.jpg`：本 PR 成品（19 页）实际渲染。
- `evidence/before_after.jpg`：基线首页 vs 成品（封面、目录、图表目录）对照。
- 证据由 LibreOffice headless 将实际 `Word.docx` 转 PDF 后逐页导出，非手工拼图。

## 说明 / 限制

- 目录/图表目录/索引采用标准 `TOC`/`INDEX` 域实现，条目与页码已按最终版式缓存；Word 打开时 `settings/updateFields=true` 会再次刷新域。
- 尾注“位于每节末尾”由 `endnotePr/pos=sectEnd` 表达，Word 按节末显示；LibreOffice 预览统一在文末列出（渲染器限制，非文档缺陷）。
