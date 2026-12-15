# 按听众与时长组织学术汇报 · weekly-skill v2.4

本版仍按下方最小示例执行。构建时一次列出所有讲稿超时页及需压缩秒数。证据文件的 `qa_index` 按问题提供演示页码、页标题、回答、适用边界和来源；`source.page` 是原件物理页，不是演示页。无效引用的来源为 null，必须修正。检查会比对计划哈希，计划改动后重新构建。相关性与因果、否定冲突只作中英文常见措辞筛查，不代替原文核对。

v2.0 加入听众决策卡、讲稿累计时标、问答预留与逐条证据定位；v2.1 增加论证标题、来源编号可见性、过短讲稿提醒与旧表叠加拦截；v2.2 要求每条问答将回答主张绑定到引用原句；v2.3 修正合同校验、问答按句绑定、复合单位、来源漂移与图片分辨率检查。rehearsal 中 end 是计划累计秒数，estimated 是含停顿的估算，slack 为该页剩余秒数，不能代替实际试讲。下文"好效果"中的 v1.0/v1.1 记录是历史测试，不代表 v2.3 已验证；v2.3 的本地回归见文末。

## 好任务

组会报告中，把两组数据交换位置，即使每一个数字都来自论文，结论也会反过来。旧稿的证据口径、模板、时长还可能与新场合不一致。本作品把主张、证据、对象和讲解绑定到页，面向论文汇报、按意见改稿和跨模板重组。它不是无人审核的论文判读工具，不生成新实验或伪造图表。

## 好作品

将目录作为一个技能加载，入口 `SKILL.md`。示例调用：“请根据给定全文、模板和原始演示，为系统组做两分钟四页组会报告，保留原始表号、讲者备注及证据映射，导出并检查。” 执行者是能读文件和运行 Python 的 Agent；脚本不替代阅读、论证、图像判断和最终合同填报。无需模型密钥或远程服务。

环境：Python 3.10+，使用 PyPI 的 python-pptx、Pillow、PyMuPDF。实测 Python 3.12.10、python-pptx 1.0.2、Pillow 13.0.0、PyMuPDF 2.1。预装即用；自备环境可用 `python -m pip install python-pptx==1.0.2 Pillow PyMuPDF`，离线用预备轮包加 `--no-index --find-links 轮包目录`。渲染用 PATH 中的 LibreOffice（soffice），或 Windows 已安装桌面 PowerPoint 和 pywin32。优先用已有工具，缺失按入口的离线替代路径。扫描件可选系统 Poppler 和 Tesseract；须自行具备材料、软件与字体使用权。合同校验在装有 jsonschema 时做完整校验，缺失时退回结构检查（必需字段、类型、枚举、多余字段），不会因此阻断交付。脚本均为本项目编写，无外部代码下载步骤。

### 最小可复现实例（虚构，非正式案例）

在空工作目录运行，S 指向本技能根目录；平台默认如下。样例用 python-pptx 自带演示母版，正式运行必须改用实际提供的母版和材料。

```sh
S=/skills/weekly-skill
python -c "from pptx import Presentation; p=Presentation(); p.slides.add_slide(p.slide_layouts[0]); p.slides.add_slide(p.slide_layouts[1]); p.save('template.pptx')"
python -c "from pathlib import Path; Path('paper.txt').write_text('同机、预热后的配对回放。\n表 A：基线 18.0 ms，缓存 12.0 ms，均为中位延迟。\n冷启动未测量。', encoding='utf-8')"
python "$S/deck.py" inspect . inventory
python "$S/deck.py" build "$S/example.json" out
python "$S/check.py" "$S/example.json" out
```

示意输出：`out/talk.pptx`（问题→表 A 的条件比较→外推限制，再给出补测建议，20+55+25+20 秒），`evidence.json`（页、主张、原文、版式、可编辑对象、备注、改动），`checks.json`（异常、实际软件、字体和哈希），成功导出后有 `talk.pdf` 和 `page-01.png` 等逐页图。**样例核对标准**：第 2 页必须是原生表格，基线 18.0 ms、缓存 12.0 ms，不能交换组别、改精度、改成秒或写成表 B；第 3 页不能断言冷启动有改善。把两行数值互换但不改引文与 bindings，再生成、核验，应在第 2 页看到两条配对告警。示例不能当真实结果提交。

### 正式使用：从材料到页稿

按 `SKILL.md` 的顺序，在 `/app/work` 解析 `/input`。inspect 生成 `index.json`、按物理页分开的 PDF 文本、演示结构及关系清单。直接阅读其他材料。`example.json` 同时是可改写的大纲模板；路径相对执行目录或用绝对路径。以下约定仅供脚本使用，不覆盖实际合同。

- 顶层 `case_id, audience, base, name, count, seconds, slides` 分别是标识、听众、模板或起始稿、输出基名（不含后缀）、本次计划页数、总秒数上限与有序页稿。上限题先在允许区间内选实际页数。每页有 `seconds, refs, change`，填 `notes` 写入备注，否则旧页保留原备注；必填 `question, claim, strength, uncertainty`。每条 `qa` 另需 `claim`，取原文完整句或分句，回答复述该短句再给边界。每条引用都填 `supports` 说明对应关系，仅有此字段不能证明主张。
- `mode=new`：按 `master`（默认 0）、`layout` 的零基序号创建，并按 `slots` 中真实占位符 idx 填充，不拷贝母版示例页。需保留现成样式页时可用 `old`。`mode=edit`：按 1 起算的 `old` 复用原页，`replace` 按形状 id 改文本；可插新版式页。未列旧页须在顶层 `drop` 逐页说明，例如 `{"4":"重复背景，已并入第二页"}`。`mode=adapt`：以目标模板为 base，`from` 写 `旧稿.pptx#2`，核查原稿和页码；由 Agent 选择重组的内容，不会自动复制跨文件的复杂对象。
- `slots`、`replace` 值可为字符串或含 `text` 及可选 `pt, rect` 的对象。`boxes` 中每项提供 `rect` 和 `text`、矩形数组 `table` 或 `image` 路径之一；`rect` 是归一化左、上、宽、高。独立图片等比放置；检查字号、表头和留白；不要把母版装饰重画到页上。替换保留段落及首文字片段样式，不保证混排、链接和域。特殊对象需另行按任务处理。
- `refs` 为可复用证据表，每条含 `file, page, loc, quote`，即原文件、1 起算物理页、章节/图表面板、短原句。可加 `supports, kind, condition` 明确支持哪句话、证据性质和条件。自动回查支持 PDF 和 UTF-8 文本（换页符分页）；其他格式须保留原件定位并人工核对。`bindings` 为可选数组，`ref` 是从 1 开始的引用序号，`pair` 是引文和可见段落或表格同行中连续的组名及量值。翻译或跨列另行复核。
- 在新目录构建，避免混入上次导出。构建拒绝超页、超时和未说明的局改删页。核验非零时读 `issues` 并回看原件；图表编号、常见单位、文字回读和矩形相交只是筛查，不覆盖全部复合单位、旋转、图片内文字和语义。加密无授权、字体替换、误报、缺页、无法渲染等均按实际标注。不要用 PDF 成功导出代替投影及跨机测试。
- 最终按案例 `output_contract` **逐键、逐类型** 写 `/app/output/result.json`（含真实 case_id、结果、可回查路径、状态、未知项、改动），并在提交前用 `python "$S/check.py" contract case.json result.json` 核对缺失字段、嵌套字段、枚举和类型；该命令在缺 jsonschema 时退回结构检查。内部报告不是合同，严格文件清单下先在工作目录核验再只交允许项；不确定合同字段时不猜。

## 好效果

### 历史记录（v1.1 时代，未随 v2.3 重跑）

本地离线、虚构材料，PowerPoint 12.0 实际导出。新建、局改、宽屏迁移各 3 页；原生对象、备注、导出文字和缩略图均检查。局改只缩短第 3 页标题，前两页的渲染 PNG 哈希保持一致。独立布局检查器不能直接解析继承坐标，分析副本展开位置后复核，原文件未改动。

|同一组故意植入的异常|v1.0|v1.1|
|---|---|---|
|原句不符、单位改写、备注照抄|均报警|均报警|
|表 A 错引为表 B、文本框压表|漏报|均报警|

另测 v1.1：绑定的两组数值对调后定位两行；超页、超时、无理由漏页、迁移页不存在被拒绝。只证明上述样例的脚本行为，没有运行官方案例、基础 Agent 对照或 Linux 渲染，不主张平台得分或效率增益。

### v2.3 本地回归（虚构合成材料，非平台案例）

- 三个不同学科的合成案例（组会 mm、答辩 °C、评审 %）分别跑通新建、只改文字的局改、宽屏迁移；错配组值、越界问答引用、超时计划、路径穿越文件名、迁移源页不存在均被拒绝。
- 边界与异常：schema 形式合同（枚举、必需字段、嵌套类型）、并列比较问答、保守回答不误报、来源文件事后被改动、渲染器故障、导出超时、损坏包、缺图、低分辨率图、正常分辨率图不误报、图片与文字重叠、PDF 抽取与合同命令行入口。
- 随附 example.json 端到端生成 4 页、PowerPoint 12.0 实际导出 PDF 与逐页 PNG，检查 issues 为空。
- 未运行官方 3 案例、DeepSeek Harness 对照、Linux/LibreOffice 渲染与真实字体/公式迁移；不主张平台得分或效率增益。

### 版本与维护

v1.0：来源回查、模板填充、真实导出。v1.1：分离图表标签与物理量，增加组值配对、对象重叠提示、页保留与迁移来源检查、母版路径和预览哈希。思想对照：GitHub dschloe/paper2ppt 的模板与内容分离、tfriedel/claude-office-skills 的对象清单，Gitee xiaozilin/ppt-master 的原生对象保留。未引入这些项目的代码或运行依赖。更新 python-pptx 时需回归原页排序、段落样式、备注和模板关系；修改提取规则时先复跑上面的正常与错配示例。

### 社区方法复核（2026-12-14）
[标题连读](https://agskills.dev/gabberflast/academic-pptx-skill/academic-pptx) · [视觉表达](https://raw.githubusercontent.com/jimmc414/Kosmos/master/kosmos-reference/kosmos-claude-scientific-writer/.claude/skills/scientific-slides/SKILL.md) · [Gitee 项目列表](https://gitee.com/explore/topic/PPT?label=PPT&lang=Python)。只参考公开介绍，使用时无需联网。

参考公开 academic-pptx-skill（完整句结论标题、标题串联成论证、引用约束）与 scientific-slides Skill（图像优先，视觉说明/出处），以及 Gitee 智能PPT助手项目（交互入口思路）。本作品取其论证标题和页级图表结论、来源标注，不照搬规则或代码；保留本题区别能力：听众目标、限时计时、页级证据、问答边界。Gitee 示例依赖讯飞 API，因此不采用其在线依赖。
