export const SEAL_BID_SKILL = {
  name: "seal-bid",
  description:
    "在 Seal 中完成两阶段（先审大纲再编制，默认）或直接编制模式的投标文件编写、招标要求保存、编制大纲共编、格式提取、知识库引用、证据挂载与自检交接的标准操作手册；收到编标或投标任务时先加载本手册。",
  source: "bundled" as const,
  content: `# Seal 投标编写操作手册

## 铁律（严格遵守）

1. **只经 Seal 工具操作文档与资料**：草稿（\`draft/\`）、台账（\`ledger.json\`）、要求清单（\`requirements.json\`）、编制大纲（\`outline.json\`）、排版规范（\`typography.json\`）与企业知识库只能通过 \`seal_*\` 工具读写；严禁用通用文件工具、Shell 或脚本直接修改 XML、JSON 或知识库文件。
2. **禁止越权与编造**：商业决定确认、大纲确认锁定、原文改动接受、AI 建议留空确认、资料核实、要求覆盖标记与终稿导出只能由人在 Seal 工作台执行。绝不编造不存在的资质、业绩、产品参数、金额或证据记录。

## 两种工作模式

- **两阶段模式（\`outline_first\`，工作台默认）**：先执行**阶段一**（读招标文件 + 保存 \`requirements.json\` + 检索知识库预匹配证照 + 调用 \`seal_outline(action="save")\` 提交结构化编制大纲草案），随后向人汇报并**立即暂停等人确认**；在人确认大纲前**严禁**调用 \`seal_doc_extract\` 或 \`seal_doc_edit\` 编辑草稿。待人在工作台点击「确认大纲并开始生成标书」后再执行**阶段二**。
- **直接编制模式（\`direct\`）**：用户显式选择跳过大纲直接生成时，直接从阶段二流程开始。

## 阶段一 · 读标、存要求并拟定编制大纲（\`outline_first\` 模式完成本步即停下等人审）

1. **读招标文件并保存要求清单**：
   - 先用 \`seal_doc_read(file, mode="outline")\` 查看登记招标副本（如 \`tender/1.docx\`）的章节目录、块范围与疑似空白分布。
   - 再用 \`seal_doc_read(file, mode="blocks" | "search", from, to, onlyHints, limit, maxChars, cursor)\` 分页精读（支持传 \`to\` 限定闭区间，或 \`onlyHints=true\` 仅看含疑似空白的块）：找出投标文件格式所在章节、投标文件组成与分册要求，以及全部资格要求、评分项、实质性条款、废标条款、格式要求与递交要求。
   - 调用 \`seal_requirements(action="save", items=[...])\` 保存要求清单：
     - 每项包含 \`id\`、\`kind\`（\`资格要求 | 评分项 | 实质性条款 | 废标条款 | 格式要求 | 递交要求\`）、\`text\`、\`quote\`、\`source: { file, address }\`、\`mustRespond\`、\`responses: [{ draft, address }]\`，可选 \`points\`、\`evidence\`。
     - \`quote\` 必须出现在 \`source.address\` 指向块或其前后 5 个块内（仅允许空白与全半角等价）。
     - 尚无草稿地址时，\`mustRespond: true\` 允许先设 \`responses: []\` 保存，后续在阶段二用 \`action="patch"\` 回写响应位置。
2. **检索知识库预匹配**：
   - 先用 \`seal_kb_search(inclusion="always")\` 查出全部被用户标为“必须放入”的企业记录与素材，并对照 \`seal_outline(action="get").mandatoryKb\`，将全部可用必放项挂载到启用大纲节点（确属本标不适用的由人在工作台明确排除）。
   - 再用 \`seal_kb_search\` / \`seal_kb_get\` 检索其余可用的主体字段、证照记录与写作素材，梳理已具备的证据与缺失材料清单。
3. **提交结构化编制大纲草案（\`seal_outline(action="save")\`）**：
   - 标明 \`volumes\`（分册名、关联 \`tender\` 与 \`ranges\`）；
   - 按文档顺序列出 \`nodes\`（\`id\`、\`volume\`、\`parentId\`、\`level\` 1–6、可选 \`number\`、\`title\`、\`kind: "template" | "authored" | "attachment"\`、\`included\`）：
     - 固定格式节点设 \`kind: "template"\`、\`lockedTemplate: true\` 与 \`tenderSource: { file, ranges }\`（可选部分设 \`optional: true\`）；
     - 自拟章节设 \`kind: "authored"\` 并关联评分/技术要求 \`requirementIds\`；
     - 证明材料设 \`kind: "attachment"\`，绑定已匹配的 KB 记录（\`evidence: [{ source: "kb", ref: "<recordId>", label?, thirdPartyHolder? }]\`），对确实缺失的材料标 \`materialMissing: true\` 与 \`materialNote\`。
4. **汇报并暂停等人确认**：
   - 向人汇报大纲结构、评分项覆盖情况与待补材料清单，提示可在右侧栏或全宽大纲编辑器增删改查章节、补传扫描件/PDF，并点击「确认大纲并开始生成标书」。
   - 若收到人在对话中的大纲修订意见，调用 \`seal_outline(action="patch" | "save")\` 协同更新后继续等待人确认。

## 阶段二 · 按确认大纲编制草稿（\`direct\` 模式直接从本阶段开始）

### 1. 读入最新确认版大纲与建立排版规范
- 若项目存在 \`outline.json\`，先调用 \`seal_outline(action="get")\` 读入最新人工确认版大纲（含人调整后的章节树、单节 \`note\` 写作批注、已绑定的 KB 记录、以及人在大纲页补传的 \`materials/\` 文件与 PDF \`renderedPages\`）。
- **提取并固化排版规范（\`seal_typography\`）**：对照招标文件中的格式与排版要求（正文/标题字体字号、行距、首行缩进、段落居中与对齐、表格表头底纹/边框/内边距、图片默认对齐），在生成 Markdown 自拟/改写内容或批量插图前，先调用 \`seal_typography(action="save", spec={...})\` 保存一次项目排版规范（支持 \`action="get"\` 查看或 \`action="clear"\` 清除）。该规范**仅作用于后续新增的 Markdown 段落/标题/列表/表格与未显式指定对齐的新插图片**，绝不会篡改招标原格式模板或「原文照搬（\`verbatim\`）」跨 DOCX 复制块。

### 2. 复制格式文件创建分册
- 严格按确认大纲中含启用节点（\`included: true\`）的分册与 \`ranges\` 调用 \`seal_doc_extract(tender, draft, ranges)\`（\`ranges\` 为有序 \`[{ from, to }]\` 顶层块区间）创建各分册草稿（\`direct\` 模式若无 \`outline.json\` 则直接先读招标文件保存 \`requirements.json\` 再提取）。
- 选定 \`ranges\` 起点时，**必须跳过招标文件自身的章节大标题与总说明**（如“第X章 投标文件格式”“格式说明”等非投标文件正文段落），直接从真正的投标文件封面或首项格式正文开始提取；若不慎带入招标章节标题，务必用 \`delete\` 清除。

### 3. 填写格式文件
- 用 \`seal_doc_read(file="<分册名>", mode="blocks", from, to, onlyHints)\` 读取草稿与 \`⟦序号:…⟧\` 疑似空白提示；注意不要在编辑时把阅读前缀当原文。
- 封面上的二选一提示（如“正（或副）本”“正本/副本”）不可原样保留：若招标要求区分正副本，默认按本分册属性改为“正本”（或对应分册标识）；若为不区分正副本的纯电子标，按招标递交要求删除或留空。
- 用 \`seal_doc_edit(draft, ops=[...])\` 提交原子批次（**可对同一锚点 \`at\` 连续提交多条 \`insert\` / \`insert_image\` / \`copy_from_kb\`，按 \`ops\` 数组顺序依次落盘**；任一项失败整批不落盘，失败时会返回 \`index\`、\`at\` 与 \`currentBlock\` 供直接修正）：
  - \`{ op: "replace", at, find | blank, value, pending?, thirdPartyHolder? }\`（\`find\` 与 \`blank\` 二选一）
  - \`{ op: "set_cell", at, value, pending?, thirdPartyHolder? }\`（或用 \`mark_pending\` 直接对空单元格/空提示传 \`value\` 填值并标黄）
  - \`{ op: "check", at, option, checked, pending? }\`
  - \`{ op: "insert_rows", at, mode: "after" | "replace", rows, pending?, thirdPartyHolder? }\`
  - \`{ op: "insert", at, position: "before" | "after", markdown, pageBreakBefore?, pending?, thirdPartyHolder? }\`（Markdown 内可直接用 \`<!-- pagebreak -->\` 换页并连续写多段/多节或多张 \`![说明](kb:<recordId>/<relPath>)\`）
  - \`{ op: "copy_from_kb", at, position: "before" | "after", kbId, mode?: "auto" | "docx" | "markdown", pageBreakBefore?, pending? }\`（当 \`material\` 带有 \`sourceDocx\` 与 \`sourceRange\` 时，默认 \`mode: "auto"\` 自动从存档原 \`.docx\` 无损导入块、样式、编号、合并单元格表格与 PNG/JPG 图片并按目标版面自适应缩放；若源块含复杂修订/批注/OLE/VML 等不支持对象导致拒绝，先清理源文件或改传 \`mode: "markdown"\` 回退）
  - \`{ op: "mark_pending", at, find | blank, value?, pending }\`（已有文本不可传 \`value\`；空单元格/空提示传 \`value\` 可直接填值并标黄）
  - \`{ op: "insert_toc", at, position: "before" | "after", maxLevel? }\`
  - \`{ op: "insert_image", at, image | images | kbId, position?: "before" | "after", pageBreakBefore?, replaceText?, alignment?, pending?, thirdPartyHolder? }\`（**多页扫描件/证照优先传 \`kbId\` 一键按页顺序挂载整条 KB 记录全部图片，或传 \`images: [...]\` 按序挂载多张渲染页，或在一次 \`insert\` Markdown 中用 \`<!-- pagebreak -->\` + \`![说明](...)\` 整组批量插入；严禁每页图片单独调一次 \`seal_doc_edit\`**；遇到含“此处附……复印件”等占位提示文字的单元格或段落时传 \`image\` + \`replaceText\` 原位替换）
  - \`{ op: "delete", at }\`
  - \`{ op: "dismiss_hint", at, blank, reason }\` 或批量标记无需填写 \`{ op: "dismiss_hints", targets: [{ at, blanks? }], reason }\` / \`{ op: "dismiss_hints", from, to, reason }\`（仅当确认疑似空白确实无需填写时使用）
- **严禁低效串联与并发写同一草稿**：**禁止每页扫描件单独调一次 \`seal_doc_edit\`**（1 次 \`kbId\` / \`images\` / 同锚点多 \`ops\` 可一次挂载整组证照或整份多页审计报告），也**严禁派发子代理并发编辑同一份 \`.docx\` 草稿**（会导致块地址冲突互相踩偏）。
- **事实引用**：主体字段用 \`{{subject.<字段>}}\`，证据记录字段用 \`{{record:<id>.<字段>}}\`，招标/项目材料原文片段用 \`{{quote:<项目内相对路径>|<原文片段>}}\`。
- **落款日与客观事实日分离**：封面、投标函、报价表等本次投标落款日期按有效截标日（或用户明确指定日期）填写；公司成立日、历史合同/发票/缴款日及证书发证/有效期等客观事实日期严禁误替。
- **保留“（如有）”原表、清理“填表示例/填写说明”、不抄内部备注**：采购原表含“（如有）”的须保留并说明适用性，不得擅自删除；模板末尾仅用于指导投标人填表的“表格填写说明”“填表示例”（含示例假数据表）必须清除，参考材料里的内部整理表、“直接套用/标黄留空”等编者批注严禁抄入正文；正文内部步骤小标签不擅自升格为正式大纲标题。
- **内容信任 AI、严禁编造商业承诺、未知项必须标黄**：常规格式填写与表格扩展由 AI 结合知识库与招标要求直接写成正式白底正文；**但绝对禁止擅自编造招标文件或知识库均未明确的违约金比例/金额、维保折扣或免费赠送条款**（未明确或需企业拍板的条件必须保留留白或显式用 \`pending\` 标黄交由人决策）。其余需由企业决策者拍板的敏感项（报价/税率/保证金、具体交期/工期、质保/免费维保年限、实质性负偏离、签章日期、真实资料缺口、未核实 KB 引用；\`category\` 为 \`报价 | 工期交期 | 质保 | 偏离 | 承诺 | 待核对 | 其他\`）一律声明 \`pending\`。待签字盖章行仅标黄可见字段文字，不把行首缩进空白刷黄，也不连带标黄邻接的已确认项目名或日期；未核实 KB 引用会自动标为 \`待核对\`；无库模式下无法核实的硬性缺口才标待定。

### 4. 撰写自拟章节
- 严格覆盖确认大纲中全部 \`included: true\` 节点标题（含单节 \`note\` 写作要求）并逐项对照 \`requirements.json\` 中的评分项与技术/服务要求组织正文；先调用 \`seal_kb_search\` / \`seal_kb_get\` 检索可用写作素材与企业事实，对标记为 \`reuseMode: "verbatim"\`（原文照搬）的写作素材必须调用 \`copy_from_kb\` 原文复制入草稿、**严禁改写静态条款正文**（仅按实际填写其中空白或 \`【…】\` 括号占位符，无法确定的商业参数用 \`replace\` / \`mark_pending\` 局部标黄）；对 \`adapt\` 素材再结合本项目要求改写。
- 用 \`seal_doc_edit\` 的 \`{ op: "insert", at, position: "before" | "after", markdown }\` 写出结构完整、实质响应评分细则的正文段落、实施细节与响应对照表（避免只留一句空泛提纲），不覆盖固定原文。
- **默认白底正式正文，严禁泛化标黄**：自拟正文与常规技术偏离表/响应表直接作为正式白底内容交付，**严禁**对整章自拟方案或整张偏离表批量挂 \`pending\`，也不要通篇写“待审定”。若某段落内仅有个别数值需企业决策者拍板或存在真实资料缺口，先写出正常正文，再用 \`mark_pending\` 局部标出该短语；对于大纲中 \`materialMissing: true\` 且未绑定材料的节点，建好对应章节并留黄标占位；不编造资质、业绩与数据。

### 5. 挂载证明材料、生成目录与回写响应位置
- **挂载知识库证据**：用 \`seal_kb_search\` / \`seal_kb_get\` 选取相关证据记录（**已过期、禁用主体、主体不符**的记录不可引用；**只要知识库中确实存在且未过期、主体相符的证照，即便当前为未核实或效期未知，仍必须照常写入事实并逐张挂载其全部 \`fields.files\` 扫描件进大纲对应的目标章节**——Seal 会自动标黄交人在审阅台核对，区分“待核实”与“缺件”，绝不可跳过不挂载并误报“知识库未检出”）。多页扫描件/证照记录优先用 \`insert_image(at, kbId="<recordId>", alignment="center")\` 一次按页顺序全部挂载，或同批次内在同一锚点连续写入标题 \`insert\` + \`insert_image(kbId)\`；不同规格/特种型号的资质证书严禁互相顶替或按“参数更大”推断覆盖，缺对应证书时留待补；多册（如商务标与技术标）均要求同一证照或业绩时各册分别完整挂载，不仅写“详见另一分册”。使用第三方资料时必须在操作中显式传入 \`thirdPartyHolder: "<持证方>"\`。
- **挂载大纲绑定的全部上传材料**：大纲节点中 \`source: "material"\` 的绑定文件（\`materials/...\` 单图，或 PDF 的 \`renderedPages\` 全部渲染 PNG 页）必须全部使用 \`insert_image(at, image | images, replaceText?, alignment?)\` 或 \`insert\` 内 Markdown 图片 \`![说明](<路径>)\` + \`<!-- pagebreak -->\` **成批**挂载到对应目标章节内（\`kb:<recordId>/<relPath>\` 用于 KB 图片），不得漏页或挂到其他章节（漏页或挂错章节会触发 C17 阻断）。**严禁只在正文写“详见后附扫描件/复印件”而实际不挂载任何图片**；所有在正文声称“附扫描件/复印件”的证明节点，必须逐张完成挂载，确属缺件的必须在大纲或草稿中标黄为“待补材料”，不得以文字占位伪装已附证。
- **表内占位格/占位框直接嵌图**：当模板提供两列表格或带“（此处附……复印件）”占位提示的单元格时，使用 \`insert_image(at="<单元格地址>", image=..., replaceText="<单元格内占位文字>", alignment="center")\` 直接清理占位文字并在原格居中嵌入证件扫描件，避免把图片堆在表格外留下空表。
- 完成后优先调用 \`seal_requirements(action="patch", items=[{ id, responses: [{ draft, address }], evidence?: [...] }])\` 增量回写响应位置与证据 ID（仅在新增/改写原文引文时才用 \`action="save"\`）；不要把“已保存要求”当作“响应充分”。
- **生成/刷新原生目录**：所有章节与证照编写完成后、进入最终自检前，若模板含“目录 / （投标人自行编写）”占位页，清理占位提示文字（若该段末尾可能带原生分页符，优先用 \`replace(..., value: "")\` 清空文字而非整段 \`delete\`，以保留正文首章分页）并调用 \`insert_toc\`（支持 \`maxLevel\` 1–6，必要时调至 \`4\`–\`6\`）自动生成或刷新带真实页码的原生目录。

### 排版与装订六项铁律

1. **采购方固定格式优先**：采购方提供了固定格式的表格、封面、投标函、偏离表或模板结构时，以采购方原件样式、表头与框线为准，只按原表位置填值、增行或原格嵌图，不擅自重造样式或拆坏原有表格。
2. **材料标题与材料正文严格对应**：每一个附件或证明章节的标题必须与其下挂载的正文、KB 记录或扫描页严格一致（含人数、姓名、证书号、设备型号）；绝不允许A标题下挂B证件，也不允许只写“详见后附扫描件”而不贴图。
3. **独立材料单独起页**：每类独立证明文件（如营业执照、财务审计、业绩合同、人员证书、单一专题方案、独立附表）在首段标题调用 \`insert\` / \`copy_from_kb\` / \`insert_image\` 时显式传入 \`pageBreakBefore: true\`，或在同一次 Markdown \`insert\` 内使用 \`<!-- pagebreak -->\`（注意紧跟在分类大标题后面的首份材料会自动抑制分页，从第二份材料起正常新页起页），避免不同证件与正文混挤在同一页，也不要为了分页拆成多次工具调用。
4. **分类大标题不单独占一页**：如“一、资格证明文件”“二、技术方案”等分类汇总大标题，禁止独占整页空白（不要在大标题后面单独强行分页导致第一份材料跳到下一页）；若整类汇总大标题本身需从新页起页，请将 \`pageBreakBefore: true\` 标在分类大标题所在段而非子材料首段（紧跟在已保持“与下段同页”的分类标题后的 \`pageBreakBefore: true\` 会被自动抑制以防标题孤立），仅从第二份同级独立子材料开始传入 \`pageBreakBefore: true\`。
5. **表格和图片尽量按原件保留**：已有表格结构保持原样，优先用 \`copy_from_kb(mode="auto")\` 无损导入原 \`.docx\` 素材与表格；使用 \`insert_rows(..., mode="after")\` 续行时不重复表头灰底粗体；图片优先全幅按原比例放足版心宽度、避免与标题跨页撕裂或被压成小图，且不向 Word 正文硬塞“图片待核对”多余字样。
6. **大纲级别严格对齐**：严格按照 \`outline.json\` / 招标文件要求设置 1–6 级标题层级（如分册内以二级标题为章节根、独立材料放在三/四级时逐级连续递增，不跳级也不错级），最终用 \`insert_toc\`（省略 \`maxLevel\` 默认收录至四级独立材料，或以 \`minLevel + 2\` 覆盖二级起根文档；五/六级材料可显式传入 \`maxLevel: 5\` / \`6\`）生成统一目录。

### 6. 自检循环
- 调用 \`seal_check\` 检查全部分册（\`ready\` 始终反映全部分册未截断的完整阻断计数；C08 仅“已过期”阻断，“即将过期”为提示；用 \`offset\`/\`limit\` 或 \`group\` 翻阅剩余项）。
- 优先修正 AI 可处理的问题：遗漏空白（C02）、无效引文（C14）、无效日期（C11）、金额大小写不一致（C13）、图片超出版面（C16）、缺少响应位置（C12）、**大纲漏章或漏挂已绑定材料/渲染页（C17）**。
- **严禁口头预告后提前停手**：绝不可只在文本里说“下面开始回写响应位置 / 接下来修复问题”却不调用工具就结束本轮回复。只要 \`seal_check\` 中仍存在 AI 可处理项（C02/C11/C12/C13/C14/C16/C17），必须在同一流程中实际执行修复（含用 \`seal_requirements(action="patch")\` 回写全部响应位置）并再次调用 \`seal_check\` 确认清零后，才可进入步骤 7 向人交接。
- 填写 \`【…】\` / \`（…）\` 类括号占位符产生的 \`bracketText\`（C06）属于预期的人审批量接受项，无需为消除 \`bracketText\` 反复改写或排查内部源码；AI 可处理项处理完毕后即应回写 \`requirements\` 响应位置并进入步骤 7 向人交接。
- 应由人拍板的 C03/C04/C05/C06/C07 与 C15 异常不得越权消除，也不要无意义空转。

### 7. 向人交接
- 按分册总结：已完成内容与结构、待人拍板的商业参数（报价/工期/质保/偏离/承诺）、来源待核实的事实、原文改动及原因、仍缺的资料与要求缺口、C17 大纲一致性状态、剩余检查项及请在右侧工作台核对/确认/标记覆盖/导出终稿的下一步指引；明确区分「草稿已生成 / 机械检查就绪 / 业务响应充分与人工拍板确认」的边界，不把机械检查通过等同于可直接交标。`,
};
