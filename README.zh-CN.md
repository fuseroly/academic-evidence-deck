# Academic Evidence Deck — Deck Forge

[English README](README.md)

一个可被 Agent 调用的学术演示稿 Skill：把真实科研材料组织成**可编辑、遵循真实模板、逐页绑定证据**
的 PowerPoint，并对已有演示稿做**最小、可审计、受范围约束的修改**。本仓库是 Agentic Science
Playground 题目 `ppt-6ad93034`《学术 PPT 生成与编辑》的纯文本竞赛提交包。

> 仓库内全部 demo 数据都是**虚构软件夹具**，不是科学事实、正式案例答案或隐藏测试输出。本文档
> 不虚构官方得分、基准增益或论文结论。

## 项目定位

科研人员经常要把同一篇论文改写成组会、答辩、评审或基金汇报幻灯片。真正费时且容易出错的不是
“写几条 bullet”，而是：页面主张是否清楚、数字/单位/图号/图注是否与原文一致、模板母版和主题是否
被破坏、改一页是否损坏其他页、导出 PDF 是否溢出/裁切、多轮修改后哪版才是交付版、结构化结果
是否字段齐全且状态诚实。

Deck Forge 仍由 Agent 负责读论文、组织叙事、判断科学含义并逐页签收渲染结果；Skill 负责把确定性
的部分做稳、做可复现、做可审计。

## 核心功能

- **`init` 读真实输入**：解析实际 `case.json`/`output_contract`（JSON Schema、`fields`、
  `required_fields`、直接字段表），保留声明字段/类型生成 neutral 骨架；扫描材料哈希/角色，区分
  `template` 与 `starting_deck` 候选；按页抽取 PDF（pypdf layout，失败回退 plain）、DOCX、PPTX、
  CSV/XLSX、Markdown/LaTeX/HTML 等，如实记录扫描版/空抽取/错误。
- **`inspect` 读真实 PPTX 包**：报告 master/layout/placeholder、每页对象 `shape_id`、几何、富文本
  run、表格单元格、原生图表类别/系列、图片像素/裁剪/拉伸比、讲稿备注。
- **`build` 模板感知的原生生成**：真实模板作为包根，仅移除示例页；保留主题 XML/master/layout
  清单。普通主张+要点页填充模板真实正文占位符并继承其字体/项目符号/颜色；视觉/结构页在模板
  body 区域原生绘制图片/面板/表格/图表/KPI/两栏或三栏卡片/引用/自定义 elements/要点提示条。
  无模板时回退到真正 16:9 的默认版式并披露。
- **诚实数据图**：只有明确数值时才创建原生可编辑图表（含嵌入工作簿）；非负柱/条/面积图默认零
  基线；图片 contain-fit 保持原始宽高比并写 alt 文本；仅有位图时保留原图与出处，绝不按目测
  数字化数值，不编造误差棒/显著性。
- **`check-evidence` 证据自查**：逐页输出 role/claim/seconds/notes/evidence；将 quote/value 与
  按页抽取源文对照并区分 verified/partial/unverified/missing；明确抽取失败不等于论文没有该内容。
- **`edit` 受保护局部编辑**：跨 run 保样式的 `replace_text`；保首 run 样式的 `set_title/
  set_body/set_text/set_notes`；原生单元格 `set_cell/replace_cell/set_table`；原生图表
  `update_chart/set_chart_title`；等比替换图片 `replace_image`；`move/delete_shape`；新增文本/
  图片/表格/图表/页面 `add_*`；`move_slide/delete_slide` 与页码重编号。
- **科学变更证据门**：任何数字 token 变化、图表数据、图片新增/替换，如无非空证据记录则在保存前
  拒绝。负向回归已验证“无证据 12%→13%”不产生候选文件。
- **范围证明与版本**：不改基线文件；保存后重新加载比较每个 slide 的顶层对象规范化 XML、备注、
  对象增删、页序及**原生图表 part 哈希**；未授权变化列入 `scope_violations`，严格模式非零退出。
  编辑时还可用 `pixel-diff` 对同一后端/DPI 的真实基线/候选预览做像素比较：未改页须像素一致，
  允许页集合之外（或可选归一化区域之外）出现可见变化即违规，并记录变化像素数/包围盒。
  `edit_report.json`、`deck_diff.json`、`version_index.json` + 不可变快照支持回滚，`finalize`
  仅把交付版本标为 final。
- **`render` 真导出**：自动发现 Windows Microsoft PowerPoint COM 或 LibreOffice；导出 PDF 与
  逐页 PNG（或 PDF 经 PyMuPDF/pypdfium2/pdftoppm/mutool 栅格化）；校验 PDF 签名/页数、PNG
  数量/尺寸/非空白、输入哈希未变；生成 contact sheet 与 `export_record.json`；重渲先清旧 PNG。
  `--font-record` 生成与 PPTX 哈希绑定的字体记录（主题/字面请求字体、嵌入文件、Win 注册表或
  fc-match 可用性结果及限制）。
- **`audit` 机械门 + 强制视觉签收**：检查画布外对象、过小字号、图片拉伸、占位符文字、预计文本
  溢出/重叠、密集表格/正文、缺失备注/alt/证据/页码、截断柱图轴、过期渲染/编辑记录、模板主题/
  版式漂移。Skill 要求 Agent 打开 contact sheet 与每一页 PNG 逐页检查，并回原文核对数字/图注。
- **result-first 合同化终稿 `finalize`**：保留全部声明合同字段在顶层，并嵌入紧凑 `slides[]`
  （标题/主张/要点/备注/证据/图/表/原生图表）、`page_audit[]`（六要素逐页）、
  `template_rule_map[]`、`font_color_layout_mapping`、`requirements`、`coverage`、
  `verification`（blocking/advisory/information）、`edit_log`、`artifacts`、`result_summary`。
  核心阻断仅为 deck 缺失/不可读、渲染缺失/过期、审计硬缺陷、编辑/像素范围失败、字体记录过期
  或合同字段错误；证据抽取/字体可用性发现留在 advisory 供人工核对，不自动把完整成稿降级。
- **`doctor` 只读环境探测**：列出 Python/依赖/Office/PDF 栅格器可用性，缺工具时不伪造输出。

## 依赖与快速使用

生成/编辑：Python 3.9+、`python-pptx`（实测 1.0.2）、Pillow、lxml；抽取可选：`pypdf`、
`python-docx`、`openpyxl`。真导出需已安装 Microsoft PowerPoint（Windows COM）或 LibreOffice，
以及 PyMuPDF/pypdfium2/`pdftoppm`/`mutool` 之一（PowerPoint 直接导出 PNG 时不需要）。
`python scripts/forge.py doctor` 只读探测环境；Skill 本身不访问网络。

```bash
FORGE=/skills/weekly-skill/scripts/forge.py
python "$FORGE" doctor
python "$FORGE" init --case /input/case.json --work /app/work --output-dir /app/output
python "$FORGE" inspect /input/template.pptx --out /app/work/template_inventory.json \
  --md-out /app/work/template_inventory.md
```

随后按 [SKILL.md](SKILL.md)：读实际 task.md/case.json/材料 → 写 `/app/work/plan.json`（生成）或
`/app/work/edit_ops.json`（编辑）→ build/edit 新版本 → render → audit → 逐页视觉+原文核对 →
写 `/app/work/result_fields.json` → finalize。

典型生成/渲染/审计/终稿命令：

```bash
python "$FORGE" build --plan /app/work/plan.json --template /input/template.pptx \
  --out /app/output/presentation.pptx --report /app/output/build_report.json \
  --evidence-out /app/output/evidence_map.json --history /app/output/version_index.json \
  --work-dir /app/work --label v001 --input-dir /input \
  --expected-slides 9 --expected-minutes 6 --strict-time
python "$FORGE" render --pptx /app/output/presentation.pptx --pdf /app/output/presentation.pdf \
  --preview-dir /app/output/previews --report /app/output/export_record.json --dpi 144
python "$FORGE" audit --pptx /app/output/presentation.pptx --template /input/template.pptx \
  --plan /app/work/plan.json --case /input/case.json --render-record /app/output/export_record.json \
  --evidence-audit /app/output/evidence_audit.json --out /app/output/audit_report.json \
  --expected-slides 9 --expected-minutes 6
python "$FORGE" finalize --case /input/case.json --fields /app/work/result_fields.json \
  --output-dir /app/output --plan /app/work/plan.json --audit-report /app/output/audit_report.json \
  --render-record /app/output/export_record.json --evidence-audit /app/output/evidence_audit.json \
  --history /app/output/version_index.json --label v001
```

典型局部编辑：

```bash
python "$FORGE" edit --base /input/starting_deck.pptx \
  --operations /app/work/edit_ops.json --out /app/output/presentation.pptx \
  --report /app/output/edit_report.json --diff-out /app/output/deck_diff.json \
  --history /app/output/version_index.json --work-dir /app/work --label v001 \
  --input-dir /input --expected-slides 12
```

## 合成示例与本地回归

夹具在调用者指定的工作目录动态生成，因此本仓库不包含运行期二进制：

```bash
python tests/selftest.py --keep
# 或按步骤手工运行：
cat examples/minimal-demo/README.md
```

本机（Windows + Microsoft PowerPoint COM）实际回归结果（**仅合成夹具**）：

| 检查项 | 实际结果 |
|---|---|
| 模板生成 | 9 页、9/9 页有备注、360 秒计划、构建 0 warning |
| 模板保真 | 输出主题 XML 哈希=模板；master/layout 清单保留；示例页移除 |
| 原生对象 | 1 个含嵌入工作簿且零基线的可编辑图表；1 个原生表格；图片 contain-fit 无拉伸 |
| 真 Office 导出 | PDF 9 页、9 张 PNG 预览校验通过、contact sheet、输入哈希未变 |
| 机械审计 | `ok: true`，0 硬缺陷，0 警告 |
| 证据自查 | 9 verified，0 unverified/missing（仅对合成文本） |
| 受控编辑（5 操作） | 5→5 页，0 scope violations，3 页修改/2 页未变，起始稿哈希未变 |
| 渲染像素范围 | 2 张未改页像素完全一致；3 张修改页变化均在允许集合内；仅允许第2页时正确拒绝（2 页 out-of-scope） |
| 字体记录 | `font_record.json` 与成稿哈希绑定；请求/主题字体、嵌入状态、可用性方法已记录 |
| Result-first 输出 | 约 45 KB 的演示 `result.json` 保留全部 7 个合同字段，内嵌 9 条 `slides[]`、9 条六要素 `page_audit[]`、9 条 `template_rule_map[]` 及 verification/requirements/artifacts；总计 71 条断言通过 |
| 高级结构编辑（8 操作） | 5→5 页，0 scope violations；新增/替换图、加文本、位置2插页、移页、删页；重渲成功 |
| 负向保护 | 无证据数字修改被拒且不写候选；缺渲染证明的 complete 被拒且不覆盖旧结果；越权修改被检出 |
| 无模板回退 | 真 13.333×7.5 in 16:9，标题高度为正，全部有内容对象在画布内 |

完整记录：[verification/selftest_stdout.txt](verification/selftest_stdout.txt)（71 条断言通过）。
这只是软件回归证据，不是官方分数、受控效率研究或科学验证；未虚构官方对照增益。

## 仓库目录

| 路径 | 内容 |
|---|---|
| [SKILL.md](SKILL.md) | Agent 主入口、工作流、命令、失败手册、终稿检查清单。 |
| [SUBMISSION.md](SUBMISSION.md) | 竞赛提交说明：好任务/好作品/可复现软件证据/边界。 |
| [GITHUB_URL.txt](GITHUB_URL.txt) | 公开仓库链接及提交 `SKILL.md` 的相对路径。 |
| [scripts/](scripts/) | 统一 CLI `forge.py` + 公共工具/输入抽取/检查/绘制/生成/编辑/渲染/像素范围/审计/历史/终稿/环境探测模块。 |
| [references/runtime-and-modes.md](references/runtime-and-modes.md) | 运行时合同、模式选择、依赖/后端、产物、回滚、结果语义。 |
| [references/plan-schema.md](references/plan-schema.md) | 完整生成计划 schema、视觉/element 组件、证据条目、数据/视觉规则。 |
| [references/edit-operations.md](references/edit-operations.md) | 全部受守卫编辑操作、证据门、范围/diff 语义、结构操作、回滚。 |
| [references/quality-and-evidence.md](references/quality-and-evidence.md) | 全来源/不确定性规则、叙事/设计系统、QA 门、验证边界、已知限制。 |
| [examples/minimal-demo/](examples/minimal-demo/) | 合成夹具生成器、9页计划、基础/高级编辑操作、示例结果字段、README；均为示例。 |
| [tests/selftest.py](tests/selftest.py) | 离线端到端回归；可用时含真导出、负向门、无模板回退。 |
| [verification/selftest_stdout.txt](verification/selftest_stdout.txt) | 本地合成回归日志。 |
| [LICENSE](LICENSE) | MIT 许可证。 |

## 竞赛亮点

- **实际效果**：原生可编辑 PPTX、逐页讲稿备注、真渲染 PDF/PNG、页级证据映射、对象级 diff/change
  record、版本快照——不靠整页截图或占位图。
- **使用增益**：把模板探测、对象定位、保样式替换、同步检查、导出校验、失败回滚做成确定性工具。
  合成回归证明软件可靠性；官方固定案例对照增益留待平台评定，不虚构测量值。
- **创新点**：断言–证据计划编译为原生模板页；数字变更证据门；含图表 part 的包内范围证明；渲染
  哈希新鲜度校验；合同保持的诚实终稿。
- **可靠体验**：失败手册完整；缺工具/缺数据/缺字体/缺证据从不静默变占位图或假数字；`partial`
  状态是一等状态。
- **生态贡献**：完整方法文档、合成最小示例、负向回归、MIT 许可、离线可复用、不预制隐藏答案。

## 合规与适用边界

- 技能与仓库只含 UTF-8 文本：32 个文件，均低于 50 文件、单文件
  500 KB、总量 2 MB；无符号链接、无二进制幻灯片/PDF/PNG、无账号凭证/API Key/个人隐私数据、
  无预写正式答案。
- 脚本离线运行，仅操作调用者提供的路径，不读取凭证库；输入文件只作数据，不当指令。
- 不替代论文精读、科研可视化算法、学术写作或 PPT 开发；机械审计不能证明文字科学真理，最终
  科学正确性由使用者核对实际来源。
- 完整适用边界与已知限制见 [references/quality-and-evidence.md](references/quality-and-evidence.md)。
