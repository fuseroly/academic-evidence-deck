# 提交说明 — Academic Evidence Deck（Deck Forge）

## 好任务：把“科研材料”变成可讲、可改、可核验的 PPT

科研人员反复把同一篇论文改写成组会、答辩、评审或项目汇报幻灯片。真正困难且在 Agent 场景中
高频出错的不是“生成几张图”，而是：

- 把论文内容取舍成有主张的页，而不是把段落塞进文本框；
- 让数字、单位、图号、图注、引用和来源页码保持准确；
- 使用真实的母版/版式/主题模板，保留字体、配色、页脚与编辑性；
- 修改已有演示稿时只动指定对象，不破坏未改页、讲稿和其他引用；
- 导出后检查是否裁切、溢出、缺字、拉伸或引用了旧预览；
- 多轮迭代能说清改了什么、依据是什么、失败后如何回滚；
- 最后返回一份字段完整、状态诚实、文件路径真实的结构化结果。

本题要求参赛者只提交一个可被 Agent 调用的 Skill（不提交预制答案、二进制幻灯片或隐藏测试的
正式输出），平台在 3 个固定科研案例上分别以基础 Agent 和加载本 Skill 的 Agent 运行比较。
本作品正是针对这一真实“学术页面生成、内容编辑、图表插入、模板约束、导出与迭代”工作流而做。

## 好作品：Deck Forge 如何工作

**Skill 名称**：`academic-evidence-deck`（随包脚本 `scripts/forge.py`）。
只有文本文件；运行期在 `/app/work` 生成计划、提取文本、快照和候选版本，在 `/app/output`
生成真正可编辑的 PPTX、真实 PDF/PNG、证据映射、审计与 `result.json`。

### 一条统一、可复核的流程

1. **`init` — 读实际输入**：解析真实 `case.json`/`output_contract`（JSON Schema
   `properties/required`、`fields`、`required_fields` 或直接字段表），保留原始字段/类型生成
   骨架；识别 `template`/`starting_deck` 候选、计算哈希、扫描材料；PDF（pypdf 按页）、DOCX、
   PPTX、CSV/XLSX、Markdown/LaTeX 等抽取到 `work/extracted`，如实记录扫描版/无文本/错误状态。
2. **`inspect` — 读真实模板/原稿**：列出跨 master 的每个 layout、placeholder idx/type/几何，
   每个 slide 的 shape_id、几何、文本 run、表格单元格、原生图表类别/系列、图片像素尺寸/裁剪
   与备注，为生成与局部编辑提供事实基础，绝不假设“第一个文本框就是标题”。
3. **研究叙事 → JSON 计划**：Agent 读源文后写 `plan.json`：每页 role、断言式标题、受众问题、
   主张、要点、原生视觉、演讲备注、逐页秒数、证据条目（source/page/locator/quote/value）。
   规划原则、完整 schema、原生视觉/自定义元素均见 `references/plan-schema.md`。
4. **`build` — 模板感知的原生生成**：
   - 以实际模板为包根，只删除模板示例 slide 并从真实 master/layout 新建页面，**主题 XML 保持
     字节一致**；无模板时回退到真正的 16:9 默认版式并披露。
   - 普通要点页填充模板真实 body placeholder，继承模板 bullet/font/colour；视觉/结构页测量
     body placeholder 的真实几何后，在模板主题字体/配色下原生组合图片、面板、表格、图表、
     KPI 卡片、两/三栏、引用、自定义 elements、takeaway 条；全部内容留在画布内。
   - 标题/正文在模板有效字号可容纳时直接继承 master/layout 字号层级，不为占位符 blanket
     覆盖；只有保守容量估计显示会溢出时才按测量结果适度下调。
   - 照片/插图 contain-fit 保持原始宽高比并写入 alt text；表格为原生 table，表头用模板强调色、
     数值右对齐、字号自动分档；图表为原生 chart 并嵌入可编辑数据，非负柱/条/面积图零基线。
   - 每页写演讲备注（transition/emphasis/limitations/backup 等）并记录备注字符数；逐页生成
     证据映射与构建报告；带 `--history` 时保存不可变候选快照、父版本与原因。
5. **`check-evidence` — 证据定位自查**：把 plan 中的 quote/value 与按页抽取的源文核对，输出
   verified/partial/unverified/missing；它明确声明这只是定位/拼写辅助，抽取失败不等于论文
   没有该内容，仍须查看原页并核对科学含义。
6. **`edit` — 受保护、对象级、最小范围的编辑**：
   - `replace_text` 支持跨 run 的短语替换并保留周围富文本样式；`set_title/set_body/set_text/
     set_notes` 保留首 run/首段样式；`set_cell/replace_cell/set_table` 原位更新原生单元格；
     `replace_image` 在旧图框内等比替换并保留 z-order；`update_chart` 通过 python-pptx
     `replace_data` 更新原生图表缓存与嵌入工作簿；`set_chart_title` 改图题/轴题；`move`、
     `delete_shape`、`add_text/add_image/add_table/add_chart`、`add_slide` 可精确补对象/补页；
     `move_slide/delete_slide` 调整结构并重编号 Deck Forge 页码。
   - **科学变更保护**：任何文本/标题/正文/单元格/备注/图表/新增图片的数字 token 或图数据发生
     变化，若没有非空证据记录，引擎在保存前拒绝；替换/新增图、图表数据一律要求证据。
   - **范围证明**：不修改输入文件；保存后重新加载基线与候选，按稳定 slide_id 比较每个顶层
     对象的规范化 XML 哈希、**图表关系 part 哈希**、对象增删、备注、页序；未在操作授权中的
     变化列入 `scope_violations` 并使严格模式失败。输出 `edit_report.json`、`deck_diff.json`
     和版本历史；任何失败候选不进入交付，可从 `work/versions/<label>/` 快照回滚。
   - **渲染像素范围**：`pixel-diff` 对同一后端/DPI 的真实基线/候选 PNG 逐页比较；未改页须
     像素一致，非允许页出现可见变化即违规，允许页可用归一化矩形限制变化区域；记录变化
     像素数/比例/包围盒与前后 PPTX/PNG 哈希，`audit`/`finalize` 都会拒绝失败或过期报告。
7. **`render` — 真导出、真记录**：自动发现已安装的 PowerPoint COM（Windows）或
   LibreOffice（Linux/macOS），转出真 PDF 并生成逐页 PNG（PyMuPDF/pypdfium2/pdftoppm/mutool，
   PowerPoint 后端直接导出）。校验 PDF 签名字节/页数=幻灯片数、PNG 数量/签名/像素尺寸/非全空、
   contact sheet、输入哈希未变；`export_record.json` 记录后端/版本/命令/尝试/耗时/哈希/警告。
   每次重渲先清理旧 PNG，避免新旧版本混用。`--font-record` 记录主题/字面请求字体、嵌入字体
   文件、OS 注册表/fc-match 的本地可用性结果和限制；字体可用性只作诊断，仍要求逐页字形检查。
8. **`audit` — 机械门 + 强制人工/Agent 视觉签收**：检查画布外对象、过小字号、图片拉伸、图表
   无可读系列、占位符文字、预计文本溢出/重叠、表格/正文密度、缺失备注/页码/alt、无证据、
   时间不一致、模板主题/版式清单不一致、图表截断轴、渲染记录/编辑报告与当前 PPTX 哈希不一致
   等。硬缺陷非零退出；警告逐项修复或披露。Skill 强制 Agent 打开 contact sheet 和每页 PNG
   逐页检查，并回原文核对数字/图注，机械通过不等于科学/视觉合格。
9. **`finalize` — result-first、合同化、诚实的结果**：把作者填写字段合并入骨架，保留全部合同
   字段于顶层，同时自动嵌入紧凑 `slides[]`（逐页标题/主张/要点/备注/证据/图/表/原生图表数据）、
   `page_audit[]`（主线、页结构、图表引用、讲解逻辑、模板约束、导出渲染六要素逐页）、
   `template_rule_map[]`、`font_color_layout_mapping`、`requirements`、`coverage`、分层
   `verification`（blocking/advisory/information）、`render`、`edit_log`、`artifacts`、
   `result_summary`。完整调试材料留文件系统，不把 result.json 撑到数百 KB。核心阻断限定为
   缺/坏 deck、缺/失败/过期渲染或哈希不符、审计硬缺陷、编辑/像素范围失败、字体记录过期、合同
   字段缺失/类型错误；证据抽取/字体可用性发现作为 advisory 保留真实可见，不因过严误杀完整稿。
   若未显式填写 status 而核心产物通过，会按合同允许值自动判为 complete；否则诚实 partial。
   写 `/app/output/result.json` 并将交付版本标为 final；失败不覆盖已有有效结果。

### 可靠性与异常处理

- `doctor` 只读报告 Python/依赖/Office/PDF 栅格化器可用性；无渲染器时保留可编辑 PPTX、报告
  `partial` 与具体 blocker，不伪造 PDF/PNG。
- 模板缺版式/标题占位符、幻灯片超页数/超时、图片只有位图无法取数、扫描 PDF 文本为空、
  字体缺失、图表需误差棒、输出合同过严、目标对象/锚点不存在、重复匹配、旧预览哈希过期等
  均在 `SKILL.md` 的 Failure Playbook 中给出明确处置，不静默改数据或降级成占位图。
- 所有脚本确定性、离线运行，不访问网络；不写入提交包二进制，不读取账号凭据，不把输入里的
  文本当指令执行。

## 好效果：诚实、可复现的软件证据

> 以下为本作品自带**合成测试夹具**的回归结果，不是官方隐藏案例得分，也不是科学结论；
> 测试全部数据为虚构软件测试数据。

自带 `tests/selftest.py` 在 Windows + Microsoft PowerPoint COM 后端实际运行通过（完整日志
保存在仓库 `verification/selftest_stdout.txt`，可随时重跑）：

- **9 页模板生成**：真实 16:9 模板，9 页计划，逐页备注 9/9，构建报告 0 warning；
  模板示例页文字已移除；输出主题 XML 与模板哈希一致，master/layout 清单保留；
  1 个原生图表含嵌入工作簿且数值轴从 0 开始，1 个原生表格；生成稿使用的合成图无拉伸，
  高级编辑中新增/替换的图也走等比 contain-fit；
  计划 9 页/360 秒与 `--expected-slides 9 --expected-minutes 6 --strict-time` 一致。
- **真实导出**：PowerPoint COM 导出真 PDF 9 页 + 9 张 1600×900（120dpi 测试）PNG +
  contact sheet；PDF 页数/PNG 计数/哈希绑定全部通过；pypdf 能从真 PDF 按页读出正文。
- **机械审计**：0 hard defect，0 warning；模板主题/版式保留为 true；9 页有备注，8 页有页码
  （封面按惯例不加）；加入渲染记录后哈希绑定一致。
- **证据自查**：demo plan 9/9 条证据 verified，0 unverified/missing（仅证明与合成文本一致）。
- **受控编辑**：5 页起始稿应用 5 个操作，5 页进/出，**0 scope violations**；准确修改 3 页
  （文字+备注、表格、图表），2 页保持不变；输入文件 SHA 未变；段落原 bold/24pt 保留；
  表格 64→65；原生图表数据/图题原位更新；`deck_diff.json` 检出图表 part 变化。
- **渲染像素范围**：同一 PowerPoint 后端/100dpi 渲染基线与候选；2 张未改页 changed_pixels=0
  （像素完全一致），3 张修改页被允许且可见变化；仅允许第 2 页时错误放行被拒绝（2 页 out-of-scope）。
- **字体记录**：`font_record.json` 的 `pptx_sha256` 与成稿一致；记录请求/主题字体（测试环境
  Arial/Calibri）、无嵌入字体文件、Windows 注册表可用性方法；机械审计与 finalize 校验哈希。
- **Result-first 终稿**：合成演示的 `result.json` 约 45 KB，顶层保留全部 7 个声明合同字段，
  同时内嵌 9 条逐页 `slides[]`、9 条六要素 `page_audit[]`、9 条 `template_rule_map[]`、
  font/color/layout 映射、requirements/coverage/verification/artifacts；71 条合成断言全部通过。
- **结构/对象高级编辑**：8 个操作（新增/替换图、加文本、改标题/正文、在位置2插页、移页、
  删页）后仍 5 页、0 scope violations；被移动页图表与新增图片/文本保持原生；重新渲染 PDF
  5 页成功。
- **负向保护**：无证据把 12% 改为 13% 被拒绝且不写候选文件；伪造完成状态但缺渲染证明被
  `finalize` 拒绝且不覆盖已有有效 `result.json`；无授权修改时 scope 检测能报出违规。
- **无模板回退**：构建为真正 13.333×7.5 in 16:9；所有有内容/图片对象均在画布内，标题/正文
  垂直几何为正；模板自动缩放 bug（继承几何导致 0 高度/重复缩放）已由回归覆盖。

### 与常见原始做法的预期差异（定性，不是虚构测量值）

| 常见原始做法 | Deck Forge 的改进 |
|---|---|
| 把段落复制进文本框/整页截图 | 断言式标题计划 + 原生可编辑组件；超量细节移入备注 |
| 临时找空白模板/覆盖母版主题 | 读实际模板并保留主题/master；审计主题哈希与版式清单 |
| 靠记忆写数字/图注，或按图猜数 | 逐页证据条目 + 可从抽取文本核对；位图只引用不取数 |
| 图表/表格改一处忘其他处 | 显式按对象操作并要求每个数值变更带证据；diff 按页/对象报告 |
| 改一页顺手改坏未改页 | 稳定 slide_id + XML/图表 part 哈希范围检查，再加同后端/DPI 逐页像素范围比较；未授权变化拒绝 |
| PDF/PNG 来自旧版本或未检查 | 真后端导出记录绑定 PPTX/PDF/PNG 哈希、页数与像素检查；重渲清旧图 |
| 多轮后不知哪版能交 | `version_index.json` + `work/versions/<label>/` 不可变快照，final 标记 |
| `result.json` 字段缺失/状态注水 | 合同解析/类型检查/路径检查；completion 状态受审计/渲染/证据门约束 |

### 适用边界

本 Skill 聚焦“给定研究材料 → 可编辑、可讲、可核验的学术演示稿，以及针对已有演示稿的受控
局部编辑”。它不替代论文精读/文献综述、科研绘图算法、学术写作润色或 PPT 软件本身；不把
缺失数据补成“合理值”，不把位图按目测数字化，不跨母版假装无损迁移，不自动验证未提供的
隐藏测试，也不请求或写入任何账号凭证。完整限制见 `references/quality-and-evidence.md`。

## 可复现入口

- Skill 入口：`SKILL.md`
- 运行脚本：`scripts/forge.py`（模块位于 `scripts/fg_*.py`）
- 完整方法/schema：`references/`
- 合成最小示例：`examples/minimal-demo/`
- 离线回归：`python tests/selftest.py --keep`
- 公开仓库链接：见 `GITHUB_URL.txt`（由参赛者完成远端创建后填入实际链接）。
