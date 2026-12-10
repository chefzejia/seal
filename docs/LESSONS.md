<!-- reviewed-through: ead3176acf2396c21d3b2cfe9e66b7db5846533c -->
# Active Lessons & Guard Index

> 现行契约优先；仅保留跨模块仍高发、不可退化的工程教训，已固化的机制直接指向守卫测试。

## Active Lessons

- **失败批次诊断须走只读 `dryRun`，严禁对每条失败操作重打包整份 DOCX**：在 15 MiB+ 大草稿上每批失败诊断都调用完整持久化与 `sealZip` 重打包，会令耗时线性放大 N 倍；探测回滚位置与合法性应复用内存 `dryRun` 与原包缓存（提交 `5c7dbf4`）。 (Seen 1×)
- **注入 `systemPrompt` 的动态元数据须剥离换行与控制字符**：直接拼接用户项目名、路径或知识库名称进运行时提示，可能被恶意换行伪造系统段指令；拼接前统一单行清洗（`ead3176`）。 (Seen 1×)
- **保护性状态字段与异步确认链须防局部覆盖与在途竞态**：`lockedTemplate` 须由统一的 `assertLockedTemplateTransitions(previous, next)` 覆盖所有写入口，不可只靠单入口增量检查；编辑器「保存→确认→发指令」异步链在两个在途窗口均须校验单调序号防旧快照覆写（`d16fd4d`）。 (Seen 1×)
- **资产引用回收与跨资源锁序须完整解析且无环**：回收 `files/<batchId>/` 未引用文件时，手写正则会漏掉引用式 Markdown 链接、HTML 属性与转义实体，须用 `marked.lexer` + 无原型 `Map` 实体解码并 fail-closed 保留无法解析批次；涉及知识库与项目的复合锁严格遵守 `KB lock -> Project lock` 无环序。 (Seen 1×)
- **PDFium WASM 渲染必须显式开启表单/签章外观并串行访问**：`page.render()` 默认不渲染 `/Subtype /Widget`（电子红章与表单域），须传 `renderFormFields: true`，用串行队列守护单堆并在 `try/finally` 释放资源。 (Seen 1×)
- **OOXML 目录域、隐藏文字与样式继承边界必须保留非域结构**：刷新或识别正文时须精确拆分 `<w:fldChar>`/`<w:fldSimple>` 边界 run 保留 `<w:sectPr>` 与邻接正文，剔除隐藏 run（`w:vanish`/`w:webHidden`）后对齐标题；表格列敏感判定须结合列头、`gridSpan`/`hMerge` 及两列表左侧标签，借用带 `_Seal_P_` 样式时须先还原原生高亮。 (Seen 1×)
- **外部锚点与 HMAC 完整性校验必须严格 fail-closed**：已启用项目外锚点却缺失、损坏或验签失败时，绝不可回退信任项目内 `ledger.json`；整体删改或重写 `_Seal_P_`/`_Seal_F_` 时须以编辑前存在为前提同步退役活跃台账记录，不洗白外部篡改。 (Seen 1×)
- **DSH 调试与 Electron 真机验收必须物理隔离运行目录与优雅停机**：共用 `~/.dsh` 或未隔离 `--user-data-dir` 并强杀 `SIGKILL` 会留下 `SingletonLock` 与 macOS `launchd` 僵尸项；须隔离 `SEAL_HOME`、`TMPDIR`、`--user-data-dir` 并使用 `SIGTERM`（自愈脚本 `npm run dsh:doctor` / `npm run dsh:fix`）。 (Seen 1×)
- **UI 卡片计数、异步切换与加载态严禁出现多源分裂**：概览徽章与详情页共用意图与三态核实语义（`not_applicable` 不冒充 `unverified`）；加载中不得伪装为空库；切换异步详情前先清旧状态并校验请求代际，绝不在界面裸露内部 UUID。 (Seen 2×)
- **同值多位置待定、当前高亮与历史修订必须隔离**：同段同值分别用 `_Seal_P_` 编号逐位定位与审计；`w:rPrChange` 中的历史修订颜色不充当当前 C10 有效黄标，定稿只剥离已确认范围的 Seal 高亮。 (Seen 2×)
- **大文档遍历与批次切分须保持线性复杂度与码点安全**：XML 父子索引须预建（禁止 `$O(E^2)`/`$O(E^3)` 嵌套扫描），跨 run 与 UTF-16 `offset` 分页切分须严守 Unicode 代理对边界；同批多选 `dims`/`kbId`/`images` 合并提交防地址漂移。 (Seen 2×)

## Moved to Guard Tests / Standards

- **三层架构与壳层零泄漏**（禁硬编码样本/路径、`HostPort` 单向注入、独立比较隔离提示）→ [boundaries.test.ts](../tests/boundaries.test.ts)、[document-links.test.ts](../tests/document-links.test.ts)
- **版面几何（Seen 4×）与图片真实解码（Seen 3×）**（`layoutBox`、精确行高/缩进/多栏下界、PDF/WMF 真实像素检查）→ [word-layout-matrix.test.ts](../tests/word-layout-matrix.test.ts)、[word-layout-constraints.test.ts](../tests/word-layout-constraints.test.ts)、[word-package-images.test.ts](../tests/word-package-images.test.ts)、[milestone41-release-and-pdfium.test.ts](../tests/milestone41-release-and-pdfium.test.ts)
- **OOXML 手术、跨文档导入、TOC 刷新与大纲 C17 一致性** → [word-empty-runs.test.ts](../tests/word-empty-runs.test.ts)、[word-scale-performance.test.ts](../tests/word-scale-performance.test.ts)、[slice3-docx-block-import.test.ts](../tests/slice3-docx-block-import.test.ts)、[milestone39-toc.test.ts](../tests/milestone39-toc.test.ts)、[milestone42-outline-core.test.ts](../tests/milestone42-outline-core.test.ts)
- **知识库契约、电子表格边界、台账签名锚点与 DSH 载体** → [kb-multiformat-ingest.test.ts](../tests/kb-multiformat-ingest.test.ts)、[kb-health.test.ts](../tests/kb-health.test.ts)、[bid-ledger-integrity.test.ts](../tests/bid-ledger-integrity.test.ts)、[milestone40-safe-delete.test.ts](../tests/milestone40-safe-delete.test.ts)、[dsh-bundle.test.ts](../tests/dsh-bundle.test.ts)
