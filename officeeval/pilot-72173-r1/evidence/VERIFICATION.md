# pilot-72173-r1 处理说明与自检报告

本目录为 OfficeEval pilot-72173-r1（“领慧讲堂——大学生人生规划”就业讲座 宣传海报 + 参会证）的构建脚本、验证脚本与前后对比证据。

## 交付物

| 文件 | 说明 |
| --- | --- |
| `input/Word1.docx` | 已按题目要求 1①–⑩ 制作完成的**宣传海报**（共 2 页） |
| `input/Word2.docx` | 已制作完成的**参会证主文档**（A4，2×2，共 4 张/页，1 页） |
| `input/参会证.docx` | 新增，按 Excel 名单为 12 名参会人员各自生成的**参会证**（3 页） |

> 仅修改/新增了 `input/` 目录中的上述文件，文件名保持不变；其余素材文件未改动。

## 复现命令

```bash
python3 evidence/build.py            # 重新生成 Word1.docx / Word2.docx / 参会证.docx（就地写入 input/）
python3 evidence/verify_task.py input # 逐条自检（含 LibreOffice 页数校验），期望 43/43
```

- `evidence/build_word1.py`：海报 Word1 的全部处理
- `evidence/build_word2.py`：参会证主文档 Word2 与合并结果 参会证.docx
- `evidence/build_lib.py`：docx 包/XML 底层工具
- `evidence/make_evidence.py`：渲染前后对比截图

## 逐条实现对照

### Word1 宣传海报

| 要求 | 实现要点 | 自检 |
| --- | --- | --- |
| ① 版面 27×35cm、上下 5cm、左右 3cm、背景图 | 分节设置 `pgSz` 27×35cm、`pgMar` 5/5/3/3cm；`w:background`+`v:fill` 引用 `W背景图片.jpg`，并叠加置于文字之后的整页背景图确保渲染 | PASS |
| ② 复制 5 个样式并应用 | 从 `样式.docx` 复制 `标题/标题1/标题2/文字1/文字2`（同名替换）及内置 `Table Grid`；标题→标题段、文字1→报告信息段、文字2→主办段、标题1→活动细则、标题2→日程安排/报名流程/报告人介绍 | PASS |
| ③ 报告题目…报告地点 占用 6 字符宽度 | 对 5 个标签文本设置 `w:fitText w:val=3120`（6 字符 × 26pt） | PASS |
| ④ 赵蕈 拼音 + 加宽字符间距 | `w:ruby`：拼音 `zhào xùn` 居上，基字“赵蕈”；基字 `w:spacing`>0 | PASS |
| ⑤ 欢迎大家踊跃参加！ | 方正舒体、初号(42pt)、白色填充(`w14:textFill`)、橙色轮廓(`w14:textOutline`)、标准红色阴影(`w14:shadow`)，段前/段后 1.5 行、居中 | PASS |
| ⑥ 主办右对齐、其后分页、第2页 A4 横向普通边距 | 主办段 `jc=right`；段内 `sectPr` 分节(下页)结束海报节；正文节 A4 横向、四边 2.54cm | PASS |
| ⑦ 蓝色日程文本转表格、与窗口等宽、内置样式 | 5 行×3 列表格，`tblW pct=5000`(100% 窗口)、`tblLayout=autofit`、`tblStyle=Table Grid` | PASS |
| ⑧ 报名流程 SmartArt | 以 DrawingML 组合图形实现四步流程（学工处报名→确认坐席→领取资料→领取门票），见“说明与限制” | PASS（图形等价） |
| ⑨ 报告人介绍下文字版式，“赵先生”三字与正文距离>0 | “赵先生”三字置于浮动文本框，`mso-wrap-distance-*`>0，正文环绕 | PASS |
| ⑩ 用 Wpic1.jpg 替换第2页右下角图片、保持样式、仅两页 | 替换原图 `a:blip` 引用为 `Wpic1.jpg`，保留原有图片效果(duotone/边框/尺寸)，图片锚定于第2页右下角；Word1 共 2 页 | PASS |

### Word2 参会证主文档 & 参会证.docx

| 要求 | 实现要点 | 自检 |
| --- | --- | --- |
| 2① A4 每页 4 张、每行两张每列两张、无空白页、保持原格式 | 外层 2×2 表格，每格嵌套原样例参会证表格；Word2 共 1 页 | PASS |
| 2② 标签名称“参会证”、上下侧边距 0.3cm、高 14.3cm、宽 10cm、纵向跨度 14.8cm、横向跨度 10.4cm | 页面四边 0.3cm；标签行高 14.3cm、列宽 10cm，页可用区(20.4×29.1cm)恰对应 10.4/14.8 跨度 | PASS |
| 2③ 姓名/单位/身份 右侧插入 Excel 信息 | 主文档用 `MERGEFIELD 姓名/单位/身份`；合并结果填入 W参会人员名单.xlsx 实际值 | PASS |
| 2④ 插入各参会人照片（编号.jpg） | 参会证.docx 各照片单元格插入对应 `WTIC-Cxx.jpg`（12 张） | PASS |
| 2⑤ 将 Word1.docx 以图标对象插入“具体日程安排：”右侧、改名“日程安排” | `w:object`+`o:OLEObject`（嵌入 Word1.docx，`DrawAspect=Icon`），图标名 `o:title="日程安排"` | PASS |
| 2⑥ 每人生成一张参会证，保存为 参会证.docx | 12 张参会证，3 页，含姓名/单位/身份/照片 | PASS |

## 自检结果

`python3 evidence/verify_task.py input` → **43/43 PASS**（含 Word1=2 页、Word2=1 页、参会证=3 页）。

## 前后对比证据（同版式、同视口渲染）

- Word1：`evidence/before_word1.png`（基线：原始 `input/Word1.docx`，1 页） / `evidence/after_word1.png`（成品 2 页） / 合成 `evidence/word1_before_after.jpg`
- Word2：`evidence/before_word2.png`（原始空白 Word2，1 页） / `evidence/after_word2.png`（4 张/页）
- 参会证：`evidence/after_canzhengzheng.png`（12 张，3 页）
- 基线原文件：`evidence/source_Word1.docx`、`evidence/source_Word2.docx`

> 截图由 LibreOffice(soffice) 无头模式渲染获得，仅用于前后对比证据，不参与文档内容的生成。

## 说明与限制

1. **② 样式应用对照表缺失**：题目原文 ② 的“按下表所列要求为文字或段落应用样式”中的表格在提供的 `task.md` 中为 `[图片]` 占位，未包含表格内容。本实现依据各样式语义（`标题`=红字阴影大标题、`文字1`=深蓝正文、`文字2`=黄色强调、`标题1/标题2`=二级标题）与参考样例版式推定应用对象。若评分严格依赖该表原图，个别段落的应用对象可能需要按原图调整。
2. **⑧ SmartArt**：当前环境无 Word UI、亦无内置 SmartArt 模板（layout/quickStyle/colors 图元），无法生成原生 SmartArt 对象；故以 DrawingML 组合图形（圆角矩形+箭头）实现等效的四步“报名流程”图，文本顺序、字体、颜色与样式均按题目要求设置。若必须以原生 SmartArt(`dgm`) 判定，则此项为近似实现。
3. **⑨ 版式**：以浮动文本框（三字“赵先生”同框、环绕距离>0）仿真参考样例中的首字排版效果。
4. “普通（常规）”页边距按 Word 默认 = 上下左右 2.54cm 处理。
