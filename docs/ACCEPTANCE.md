# ITEIAnnual 2026 年应急版验收标准与审查闭环（ACCEPTANCE）

## 1. 独立验收基准

### 基准 1：真实 10 个月样本（`tests/fixtures/monthly_01.xlsx` .. `monthly_10.xlsx`）
- 缺月：`[11, 12]`（允许不传满 12 份直接导出）。
- 逐月天数：`[28.5, 18, 27.5, 24, 25, 25, 7, 18, 22, 30]`，合计 **`225` 天**（`22500 CentiDays`）。
- 逐月记录数：`[8, 5, 14, 8, 7, 9, 6, 6, 6, 7]`，合计 **`76` 条**。
- 八大原始栏目应计天数：`[54, 0, 18, 0, 7.5, 109, 22, 14.5]`；跨栏合并与撤销后，`政府支撑 = 7.5`、`实验室和平台运维 = 109` 严格不变。
- 逐格核验：`M06 C8 = 7`、`M07 C8 = 5`、`M10 C9 = 1`、`M09 B3 = 2` 条 / `B8 = 4` 条 / `C10 = 2`（仅计一次、不虚构第 7 条）、`M07 B7` 原文 `原子级` 保留；另测 `1.25` 天无损精度。

### 基准 2：内存构造 12 个月 2026 全年样本（`tests/e2e_chenshi_real.test.ts`）
- 每月 8 栏各 1 条唯一标识（`REC-M01-C1`..`REC-M12-C8`），共 **`96` 个唯一标识**。
- 每月 `C3:C10 = [6, 1, 3, 1, 2, 2, 3, 1]`、`C11 = 19`，全年合计 **`228` 天**（`22800 CentiDays`）。
- 导出的 DOCX 与 PPTX 解包后均逐一包含全部 96 个唯一标识与 `228` 天，且使用首屏手填姓名（忽略表内姓名）。

## 2. T01–T14 验收矩阵

| 编号 | 验收要点 | 绑定测试 |
| --- | --- | --- |
| **T01** | 纯内存空白启动（旧库损坏不影响）、单账户单标签独占锁、关闭释放、原生离开提醒 | `tests/b1_session_2026.test.tsx`, `tests/batch2_legacy_migration_ui.test.tsx` |
| **T02** | 来源年结束年优先拦截跨年、未知月份手动指派、跨队列 SHA-256 去重、同月替换失败保留原文件 | `tests/b1_session_2026.test.tsx`, `tests/ingest.test.ts` |
| **T03** | 上传/替换/删除/生成/导出串行互斥，延迟删除防并发覆写，过期结果丢弃 | `tests/b1_session_2026.test.tsx` |
| **T04** | 仅用首屏手填姓名与可选部门，无默认部门/职称，重置/退出/换账户清空 | `tests/b1_session_2026.test.tsx`, `tests/e2e_chenshi_real.test.ts` |
| **T05** | 返回修改月报时，仅清单实际变更成功才清空合并与撤销历史；取消/重复上传保留原结果 | `tests/b1_session_2026.test.tsx`, `tests/b3_manual_merge_2026.test.tsx` |
| **T06** | 仅按 `C3:C10` 累加百分之一天整数，`B` 列数字不计工时，空文有工时照计，支持 `1.25` 天精度 | `tests/b2_ingest_workdays_2026.test.ts`, `tests/workdays.test.ts`, `tests/reconcile.test.ts` |
| **T07** | 仅按明确编号拆分 `B3:B10`，2 月 `B5` 保留为单条且保留内部 `\n`，小数/分号/冒号不拆项 | `tests/b2_ingest_workdays_2026.test.ts` |
| **T08** | 仅去明确末尾工时标记，保留 `A-1`/`A-2`/培训时长/否定词/句末逗号/重复记录，零去重与术语替换 | `tests/b2_ingest_workdays_2026.test.ts`, `tests/e2e_chenshi_real.test.ts` |
| **T09** | 预览与 DOCX 共用段落与标点，无额外编号/月份；点击/键盘弹只读模态溯源并精准高亮，重复文本各自溯源 | `tests/b4_preview_docx_2026.test.tsx`, `tests/e2e_chenshi_real.test.ts` |
| **T10** | 禁止补写目标/概述/标志性成果前缀/导语/自评/建议/默认职称/作者兜底；`尚未验收` 与 `卡脖子` 原样保留 | `tests/b4_preview_docx_2026.test.tsx`, `tests/synthesize.test.ts` |
| **T11** | 移除简报与筛句；完整保留「起草会议方案」「会议取消，已通知各单位」「整理归档」；2 列表格自动续页、重复表头、省略空页与「末」目录项 | `tests/b5_ppt_zip_2026.test.tsx`, `tests/slideDeckModel.test.ts`, `tests/pptxExporter.test.ts` |
| **T12** | 32×10 / `8666 dxa` 模板、27 段封面、仿宋四号、`<w:br/>`、无模板个人信息/图片；Word 独立下载不依赖 PPT；ZIP 恰好 2 文件原子打包 | `tests/b4_preview_docx_2026.test.tsx`, `tests/b5_ppt_zip_2026.test.tsx`, `tests/e2e_chenshi_real.test.ts` |
| **T13** | 同名同栏默认独立；标题选填且增减勾选不重填；仅剥离精确开头的 `${title}：`/`${title}:`；空标题无空括号 | `tests/b3_manual_merge_2026.test.tsx`, `tests/entityPartition.test.ts` |
| **T14** | 倒序勾选按②④⑤排序并置于②位置；跨栏只显示涉及栏目按钮；原栏工时不挪，0 天目标栏仍显示合并正文；撤销恢复原状 | `tests/b3_manual_merge_2026.test.tsx`, `tests/b4_preview_docx_2026.test.tsx` |

## 3. 原 PR #4 的 13 条审查意见处置汇总

- **直接修复（4 项）**：
  - `#02`（连删旧清单复活）→ 串行互斥与最新清单提交（B1 `9559957`）
  - `#03`（跨页重复文件重复计工时）→ 单页独占锁 + 跨队列 SHA-256 去重（B1 `9559957`）
  - `#04`（旧署名复用）→ 仅手填署名，重置/退出/换账户清空（B1 `9559957`）
  - `#12`（预览遗漏标点）→ `WordFinalizeSplitView` 按 `[bodyStart, bodyEnd)` 切片重建，`textContent === renderedFullText`（B4 `7c89cc8`）
- **随旧入口退出并验证不可达（8 项）**：
  - `#01`（快照与原文件迁移丢月）、`#05`（切年丢草稿）、`#06`（写入失败假保存）、`#07`（冲突覆盖定稿）、`#08`（步骤变更清冲突稿）、`#09`（坏旧库阻断登录）、`#11`（全部采纳计数不符）、`#13`（旧手改稿无法归属）→ 业务持久化、迁移、切年、双模式、在线编辑与自动推荐已全部退出主流程（B1–B4）。
- **整页省略（1 项）**：
  - `#10`（PPT 总结页方向编号拆错）→ 本期空总结页及 `末` 目录项整页省略，不宣称已修复未来有内容时的解析；未来若恢复总结页内容，需单独补充编号解析与前三项截断测试（B5 `7ee00b5`）。

## 4. 源码卫生与构建门禁
- `tests/sourceHygiene.test.ts`：零个人样本硬编码、零 Emoji、零全角叹号、零内联样式、CSS 零 `cqh` 与外链。
- 必跑 4 条命令（均须退出码 `0`）：`npm.cmd run typecheck`、`npm.cmd test`、`npm.cmd run build`、`npm.cmd run build:iteinav`。
