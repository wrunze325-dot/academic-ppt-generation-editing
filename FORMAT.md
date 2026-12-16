# 操作手册与数据约定（V6）

脚本放同一目录。CPython 3.9+ 标准库可读写普通未加密 Transitional PPTX/POTX。运行时使用系统已提供的 LibreOffice 7+（soffice 或 libreoffice）、Poppler 22+（pdftotext, pdfinfo, pdftoppm，pdffonts 可选）；文本或栅格工具缺失时尝试 PyMuPDF 1.22+。以上为建议环境，不宣称已知评测机的具体版本。离线环境不要尝试下载依赖。自行部署可用系统包管理器安装 `python3 libreoffice-impress poppler-utils fontconfig`，扫描件另用 Tesseract 5 及对应语言包。记录本机实际 `--version`。无需 cloud 服务或密钥。所有路径相对于执行命令时的工作目录，不相对于脚本。使用 `python3 -B`，不要向 Skill 目录写缓存。

## 最小输入与调用（合成示例，不是正式答案）

在空目录准备一份有标准标题槽的本地模板，运行 `python3 -B /skills/weekly-skill/example.py /path/to/template.pptx`。脚本写入测试用 `case.json`、`demo.csv` 和两版计划。示例输入是批次 A 用时 12.0 ms、B 用时 15.0 ms，没有方差。示意输出：v1/presentation.pptx 含两页、六个可编辑表格单元；v2 只缩短第二页标题；drift 的 999 触发告警；stale 修改被拒绝。它假设标题在页顶，不能拿示例槽号套其他模板。可独立重跑：

```sh
D=/skills/weekly-skill/deck.py
python3 -B "$D" build case.json draft.json run1
python3 -B "$D" render run1
python3 -B "$D" render v2
python3 -B "$D" compare run1 v2 comparison.json
# 仅示例合同：实际运行须换成原案例合同并据实写内容
printf '%s\n' '{"case_id":"synthetic","status":"partial","pages":[1,2]}' > sample.json
python3 -B "$D" finish case.json run1 sample.json
```

## 快速排版、取数与改版

`brief` 返回 layouts 的 `[版式号, [[槽号,类型,矩形],…]]` 和 pages 的 `[页号,版式号,[[对象号,类型,文字开头],…]]`。它不是正文提取器，也不呈现母版背景。`inspect` 可深入检查；必要时直接看 XML、图表原始数据及渲染。

标准新页用 `panels`，一栏或左右两栏，单栏可直接写字符串。每栏在 text、image（需 alt）、csv、rows 中选一种，按需设 pt、refs、caption 和 caption_pt。标题默认继承字号，也可设 title、title_pt。脚本优先选有合适安全区的原生双槽；宽单槽的图/表加说明可以分配为相邻两区，保留真实原生版式和文字占位符。双文字或竖排异形版式需要适配原生槽或显式 ops。紧凑表按内容收紧，短图注跟随图表；显式字号不做自动改变。字号估算和空白检测不代替目视；只生成当前页需要的原生对象。可显式给 layout。找不到合适版式、背景复杂、长图注、封面或多于两栏时按下一节改用明确的 ops，不能与 panels 混用。提交的 plan.json 是已展开的低层计划，可直接复跑。

一个普通结果页片段（合成）：

```json
{"role":"结果","claim":"A 此次耗时较短","seconds":35,
 "refs":[{"file":"demo.csv","locator":"批次 A/B 与 Time (ms) 两列","quote":"Batch,Time (ms)\nA,12.0\nB,15.0"}],
 "panels":[{"csv":"demo.csv","caption":"计时原表（ms）","refs":[0]},
           {"text":"每组仅有一次读数，不足以判断差异能否重复。","pt":18,"refs":[0]}],
 "notes":"请看原生表的时间列。这里只是描述性对照；下一步应在相同条件下复测。"}
```

若表头是 `Time (ms)`，给对应 cell 增加 `"unit":"ms"`，用 `{{measure:0:0}}` 将本页第一个来源第一个核验单元格的原读数和单位一起写入。只处理末尾圆括号单位和单个数，不自动换算。复杂区间、无单位、缺失值或其他表头请使用原文、`{{cell:0:0}}` 和明确的单位解释。局部替换省略 id 时，仅在原页唯一普通文字形状中搜索，重名、组内和表格不猜测。

`talk.md` 由实际备注、时间和证据生成，供排练与快速定位，不另写第二套研究结论。`object_sources` 记录本轮编辑的对象→本页 refs 下标，并非未改对象的逐项背书。`compare` 的 changed_fields 列出主张、备注、依据、时间、版式等变化，nonvisual_changes 仅指预览哈希没变但记录变化的页；并非这些变更一定合理。

## 计划格式

下例仅说明字段。`inspect` 的 layouts、slides 按 **1 起始** 选择，`slot` 是 ph 的 idx，不是数组序号，`id` 是该页 cNvPr 的数字。`box` 是相对于整页宽高的 `[左,上,宽,高]`，左上原点。`size_emu/12700` 换算成 pt。`null` 坐标表示继承未解析，查母版与实际渲染，不把缺失坐标当零。按模板层级优先继承，必要时显式 `pt`、`font`、`color`（六位 RGB，无井号）、`bold`。

```json
{
  "case_id":"synthetic", "base":"template.pptx", "count":1, "seconds":35, "audience":"同行",
  "pages":[{
    "layout":2, "role":"结果", "claim":"批次 A 用时 12.0 ms", "seconds":30,
    "notes":"先看时间列，单位是毫秒。每批只有一个读数，不能据此判断差异是否稳定。",
    "refs":[{"file":"demo.csv","locator":"Time (ms) 列，A/B 两行","quote":"Batch,Time (ms)\nA,12.0\nB,15.0"}],
    "ops":[{"slot":0,"text":"批次 A 用时 12.0 ms","refs":[0]},
           {"box":[0.1,0.29,0.8,0.39],"csv":"demo.csv","pt":18,"refs":[0]},
           {"box":[0.1,0.72,0.8,0.12],"text":"来源：示例计时表，A、B 两行","pt":14}],
    "reason":"用原始单元格展示读数", "uncertainty":["无重复测量"]
  }]
}
```

* `pages` 是最终全序，少列就会删页。每页二选一：`layout` 新建，或 `from` 沿用原第几页（不可重复）。`count`、`seconds` 从实际合同填写，脚本查页数和秒数总和。用原页时省略 `notes` 保留原备注；传入会改写正文并自动追加来源，`cite_notes:false` 可关闭附引。原稿备注含必须保留的内容时先读取再合并。不要将原稿本身视作论文证据。
* `refs` 必须定位真实文件。PDF/PPTX 再给 `page`（物理页，1 起始），`locator` 标印刷页/节/图号/面板/行列，`quote` 用短原句。其他文本以 UTF-8 读取。仅图像证据可在实际看图后用 `visual_check` 写核查细节；注明印刷页、矩形和对应轴/图例。不要用该字段掩盖引句不匹配。每项操作的 `refs` 是本页证据数组的零起始下标，缺省指向本页所有来源。页级数字筛查只用已命中原句和已核对的单元格，不拿定位描述当证据。数字筛查只比对出现形式，图号、推导值和 OCR 差异会报警，不能替代科学判断。
* 局部修改：`{"from":2,"ops":[{"id":7,"old":"40 ms","text":"42 ms","refs":[0]}]}` 仅展示操作，其余页字段照填。查找范围为一个段落内的连续文字，允许跨多个 run，只接受唯一匹配，替换字串继承首个匹配位置的样式，其余文字保留原样式。不能跨换行、字段或段落。整段重写可用 `{"id":7,"expect":"原全文","text":"新段一\n新段二"}`，整段继承对应首 run 样式，不适合混排公式。表格用 `{"id":4,"cell":[1,2],"old":"18","text":"19"}`，单元格行列从 0 开始。删除需 `id,expect,remove:true`。有动画/链接先查引用，不盲删。空白文本框用 `box,text,pt`。既有形状不会因传 box 而移动；需重排时仅在允许范围内删后新建。脚本不支持组内定点编辑、SmartArt 或原生图表工作簿联动，不改缓存假装已更新源数据。
* 表格：`csv` 可带 `take:[0,2,3]`、`cols:[0,1]`，含表头的零基行列，TSV 设 `delimiter:"\t"`。也可传矩形 `rows` 字符串二维数组，需附原表依据。保留尾零、单位、缺失标记与脚注。需要曲线时只有源数据与规则齐备才按要求重绘，留可复算脚本和数据；没有读数则只引原图。特别要求可编辑图表且环境不足时保留原生表和来源，说明未满足项。
* 原图：`python3 -B "$D" crop source.pdf 5 0.08 0.16 0.82 0.49 fig.png` 以整页比例裁取第 5 页指定矩形，先看原页再定框。`{"image":"fig.png","alt":"原文 Fig. 3b，指标与对照","box":[0.08,0.23,0.55,0.58]}` 等比内接不拉伸。用独立文本框注明图号、单位、面板及来源，保留刻度、比例尺、误差棒和必要图注。记录原 PDF 摘要、页、裁剪矩形和图文件哈希。表和图可用 `slot` 取槽位边界（独立对象，不是假称原生图槽），覆盖已占用对象须 `replace:true`。未获原图时不用占位图，明确缺失。

## 可执行约束和精确取数

以下字段为示意，不是正式工单的预设键。`constraints` 每项的 `file` 为真实原件，`pointer` 是 JSON Pointer，数组下标从 0 开始。比较填写值和原始值，分钟字段用 `unit:minutes` 转秒；工单仅有文字范围时按文字判断并记录，不强作标量。`locked_pages` 是从 1 开始的原页号数组，锁定页不得移动、删除或改备注；`preserve_order:true` 要求原页数与顺序全保留。给 `materials` 填入其他决定事实的文件路径。运行于 /input 时自动登记实际输入文件摘要，终检检查是否被替换；从 /app/work 中引用的自制图、表和初稿也会按路径核对。

```json
{
  "count": 2, "seconds": 40, "preserve_order": true, "locked_pages": [1],
  "constraints": {
    "count": {"file":"control-order.json","pointer":"/talk/slides"},
    "seconds": {"file":"control-order.json","pointer":"/talk/seconds"}
  }
}
```

下面是页内字段片段。`cells` 的 key 是行标识列名，row 是该列具体值，column 包括原单位，value 必须按原精度写成字符串。表头重名、非唯一行、分组值不符均会停止。`{{cell:R:C}}` 中 R 是本页 refs 下标，C 是该证据已验证 cells 的下标，均从 0 开始。可用于 claim、notes、ops[].text 或 ops[].rows；不会在原始引句、定位或编辑目标 old 上展开。若词义合适，用 `{{row:R:C}}` 和 `{{column:R:C}}` 引入同一已验读数的组别与指标，不要手抄混搭。明确的同组同指标方向、单位和图面板冲突会给待核提示；复杂组句、复合单位、换算、误差类型 SD/SE/CI 仍须回到原件。没有告警不代表语义正确。

```json
{
  "refs":[{"file":"demo.csv","locator":"批次 B，用时列",
           "cells":[{"key":"Batch","row":"B","column":"Time (ms)","value":"15.0"}]}],
  "claim_refs":[0], "claim":"批次 B 用时 {{cell:0:0}} ms",
  "ops":[{"slot":0,"text":"批次 B 用时 {{cell:0:0}} ms","refs":[0]}]
}
```

在新空目录先运行 `example.py`，再执行 `python3 -B /skills/weekly-skill/regression.py`。后者基于前者的合成输入，额外生成跨样式测试初稿和 checked 目录，验证错组值、锁定页、时间与页序、错误导出路径和源文件变更。调试时每次从新目录运行，切勿在正式输入目录跑示例。完成真实渲染后再运行 `finish`；终检能检查常见文件路径、页图顺序与内容摘要，不能证明每个科学判断正确。

## 验收、回滚和故障隔离

初稿预览：`mkdir -p before; soffice -env:UserInstallation=file:///app/work/lo-before --headless --convert-to pdf --outdir before /input/原稿.pptx`，再 `pdftoppm -scale-to 1200 -png before/原稿.pdf before/p`。`fc-match` 对比请求字体与实际族名，`pdffonts` 查嵌入与替代；按模板许可选有字形的替代并记录。没有字形时不要假称正常。

每版使用全新空目录。计划必须写入实际 case_id，不能复用示例 ID。构建记录案例、计划与证据的规范化摘要，终检拒绝错案或串版。修改计划或证据时须从源材料重新编译。`build` 先校验原页、证据和布局，写 presentation.pptx、plan.json、evidence.json、changes.json 与临时 partial result.json；`render` 真正调用 Office，再生成 presentation.pdf、page-NN.png、render.json。若由其他真实引擎导出同版 presentation.pdf，可 `render 目录 实际引擎名`，不得复用旧 PDF。此输入会标明外部导出，并要求交付时独立确认同版。导出先在候选工作目录内暂存；页数不符或有原生内容的页面渲染成整页纯色，不写成功记录。`finish` 检查常见嵌套字段及文件哈希，不替代完整 schema 验证。`compare` 只有新版以旧版文件为基底时按来源对齐，否则逐位置比较；字节不同需看图辨别页码、引擎或渲染变化。回滚用先前版本目录和计划重新生成，勿修改 /input。留存构建命令、版本、失败信息、修复理由、复核结果、未改页哈希及最终版标识。除非合同要求，不复制原论文。

原文件加密、严格 OOXML、跨稿复杂母版合并和 OLE 不在保证范围。输入不存在则先重新枚举实际路径，缺失项在结果单列，能做的页写明边界。版式索引错误先 inspect，内容超限优先减文、换可用槽或经允许改表；图像不清先查原始分辨率。导出报错先用独立 profile、查 stderr 和字体，再隔离本轮改动；超时保留上一可用版本与失败清单。没有模板或起稿时不谎称套版，交付证据表、页稿、讲稿和缺件说明。非合同字段用旁文件，未通过部分始终明确标记。

## 复核与交付（在原工作目录执行）

实际导出并审阅最后一版后，二选一。`C` 为真实 case 路径，`V` 为最终构建目录，`D` 为 deck.py 路径。

```sh
# 合同与生成的草稿一致时，只提供复核结论
python3 -B "$D" finalize "$C" "$V" review.json
# 若合同完全不同，改用一份按正式合同形成的完整结果
# python3 -B "$D" finish "$C" "$V" final.json
```

`review.json` 必含 `case_id`、`status`、`exceptions`。看过原文、页面及导出后才可按合同标记完成。未解决的问题及对应页号不能因合并而丢失。`compliance_checks` 可补入审查方法和观察，不能把失败改报为通过。不得传入三个自动绑定字段：`content_map`、`editable_source`、`export_artifact`。两条命令都在校验后写 result.json 和 verification.json，后者记录文件摘要、页数、总秒数和警告。改稿需重建并重新导出，不能只改映射。若真实外部同版导出，或导出时有文本匹配告警，完成态须逐页复核实际 PDF，可用 `compliance_checks.render_review`（合同不允许扩展时用 `render-review.json` 单独保存）。其中 `pages` 格式为 `[{"page":2,"ids":[4],"reason":"与本页实际导出对照后的原因"}]`，只列真实未匹配对象；外部导出在同一记录中加 `external` 说明如何确认同版。标缺失/错误而非假称确认。

缺省逐页记录含 page、claim、seconds、sources、notes，默认使用完整 evidence.json。支持页数组、含 pages 的对象、以 1 开始的页号键对象或指向 evidence.json 的路径。显式精简页结构按合同核对，识别 slide_number、duration_seconds、speaker_notes 等别名，未识别的自定义语义逐项人工复核。若正式合同另有非逐页结构，不强改合同：保留完整证据旁文件，独立验证规定结果并写明未自动检查的部分。仅实现常用类型、required、枚举、范围与嵌套属性等检查，不解析外部引用和组合 Schema。回归脚本还覆盖错误主张、时长、备注、来源，以及自定义精简页记录的正反例。


## 安全交付

- 初轮构建后，可执行 `python3 -B "$D" publish "$C" "$V" /app/output draft`，使真实可编辑稿和部分 JSON 尽早留在输出目录。合同不同，先在本轮目录写符合合同的部分结果。不要先写一个孤立 result.json 到最终目录。
- 已有可用交付时，不用未渲染的新稿覆盖。新版本在自己的目录 build → render → 看图 → finalize/finish；最后执行 `python3 -B "$D" publish "$C" "$V" /app/output`。工具以工作清单复读原件，逐文件暂存并把 result.json 放在最后提交，保留无关文件，替换前验旧版身份；不依赖跨挂载的目录重命名。已有真实渲染时默认不接受无渲染的新稿。若上版科学结论已确认错误，且必须撤回，才可用 `publish CASE V OUT replace-partial` 明确替换成已经复核、写明例外的部分结果；不能为导出慢而使用。普通重复复制会把旧 PDF/多余页图留在新结果中，请勿使用。
- 用 `python3 -B "$D" check "$C" /app/output` 复查文件清单和关联摘要。任何内容变化都须重新运行对应的构建或导出与复核。结构和渲染一致不证明叙事或科学结论正确。
