# Seal · 当前执行状态（滑动窗口）

> 本文件仅保留当前进行中工作、待办事项与最近两个验收锚点；历史记录以 `git log` 为准。

## 当前基线

| 观察面 | 状态 | 说明 |
| :--- | :--- | :--- |
| 代码主干 | `main`（Clean） | 最新代码已包含两阶段编制大纲、`ctx.systemPrompt`、RW 读写锁与快照 LRU 缓存、`dryRun` 编辑诊断及文案澄清（`07a9240`–`ead3176`） |
| 本地插件包 | `dist/seal-dsh-0.1.804.tgz` | `npm run verify`（617/617）与真实 Electron / DSH SDK 载体测试（`tests/dsh-bundle.test.ts` 16/16）已通过 |
| 真实端到端 | `0.1.796` / `0.1.799` | 官方 DSF 全流程 E2E（`0.1.796`，`C01/C02/C07–C17 = 0`）与真实 DSH Desktop 冒烟（`0.1.799`）通过 |
| 公网发布 | npm `0.1.716` / 市场 `0.1.666` | 待本机完成 `npm login` 后执行 `npm publish`、`npm run build:market` 并推送 `origin/main` |

## 进行中与近期锚点

### [In Progress] 仓库治理逆熵与壳层模块化
- **目标**：清除硬编码的协作仪式、僵尸空目录与过载历史文档；补齐核心原语与 Truth/Derived/Cache 契约；拆解 `project-service.ts` 与 `workbench-host.ts`，消除源码正则测试水泥，优化知识库待整理批次的 `systemPrompt` 同步扫描。
- **门禁**：`npm run verify` 与重建后的 `tests/dsh-bundle.test.ts` 全部通过。

### [Done] DSH 运行时重构、文案澄清与异常批诊断提速（`07a9240`..`ead3176`）
- 接入 `ctx.systemPrompt`（`seal:workspace` + `seal:project-state`）并清洗外部元数据控制字符；引入 `projectRwMutex` 与 `readProjectSnapshot` LRU 缓存；失败批次诊断改用 `dryRun` 零重打包探测；澄清审阅/大纲/知识库中英文界面文案（`AI 建议留空` / `同意留空`）。

### [Done] 两阶段编制大纲、安全删除与 PDFium 内置化（#40–#42）
- 引入 `outline.json`、`C17` 核验与大纲页材料补传/PDF 渲染、工作台安全删除回收（`marked.lexer` 完整引用扫描 + `KB -> Project` 无环锁序）与内置 MIT `@hyzyla/pdfium`（含红章/表单外观渲染 `renderFormFields: true`）。
