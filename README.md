# table-sdk-compare

以 Excel 为基准，对比 SpreadJS、Univer 等表格 SDK 的 API、文件兼容性、界面操作、性能与迁移成本。按当前约定的产品和版本实测，生成有证据、易读且可离线分享的中文报告。

仓库是技能本体，不包含完整测试工程、授权、凭据或测试报告。附带的历史功能清单和模板是覆盖与实现参考，不代表当前产品结论。

## 安装与更新

Codex：克隆到用户技能目录，文件夹名称为 `table-sdk-compare`；已有同名安装时先备份，不能覆盖未提交的修改。

```bash
git clone https://github.com/lilacmemo/table-compare-skill.git ~/.codex/skills/table-sdk-compare
```

Windows 默认路径为 `%USERPROFILE%\.codex\skills\table-sdk-compare`；使用自定义 `CODEX_HOME` 时改用该目录下的 `skills`。

WorkBuddy 使用其技能目录，例如 `~/.workbuddy/skills/table-sdk-compare`。更新 Git 安装时在技能目录执行 `git pull --ff-only`。也可下载仓库 ZIP，把含 `SKILL.md` 的目录安装为 `table-sdk-compare`。

## 使用

可以明确指定 `$table-sdk-compare`，并提供工程、目标版本和测试范围，例如：

> 使用 table-sdk-compare，将当前工程升级到指定版本，核对历史报告遗漏，复测 API、导入导出和界面差异，生成可离线分享的报告。

先读 [SKILL.md](SKILL.md)。流程包括范围与环境核查、Excel 基准、分路径实测、失败复核、统一裁定以及交付验收。已有样本和报告先检查再复用，不重复造数或套用旧结论。

## 工具准备

按本轮任务配置，不要求无关组件：

- 实际 Excel 打开、交互及打印验证需要可用的桌面 Excel 和相应自动化环境。
- 跑批与工程脚本按各自依赖准备 Node.js、Python、浏览器及库；先读 [脚本索引](scripts/MAP.md)。
- SpreadJS API 优先用可用的 spreadjs-mcp 查官方文档；其他产品同样使用对应官方资料。仅安装技能不等于配置了 MCP 或产品授权。
- 使用自有合法授权和凭据。不要把 token、license、浏览器会话或 node_modules 提交到仓库或分享包。

## 主要资源

| 文件 | 用途 |
|---|---|
| [执行质量门槛](references/execution-quality-gates.md) | 15 类返工问题对应的预防与验收规则 |
| [模块核查清单](references/module-checklist.md) | 全模块覆盖、操作和截图检查 |
| [判定框架](references/verdict-framework.md) | 完整达到、部分达到、条件与分母 |
| [API 探针方法](references/api-probe-method.md) | 同目标测试与失败复核 |
| [报告与分享交付](references/report-delivery.md) | 中文差异描述、三栏图片与异地离线验收 |
| [结果审计格式](references/result-audit-schema.md) | 审计脚本输入及边界 |
| [工程架构](references/workbench-architecture.md) | 双引擎装配与历史契约参考 |
| [公式模块](references/formula-module.md) / [打印模块](references/print-pdf-module.md) | 专项方法，历史数字须重测 |
| [技术陷阱](references/pitfalls.md) | 按问题检索，不能照搬旧版本结论 |
| [脚本索引](scripts/MAP.md) | 运行位置、依赖、现行与历史脚本区别 |
| `templates/dual-pane-harness/` | 需要按当前版本适配的双端模板 |

## 校验

```bash
python scripts/test_audit_results.py
python scripts/audit_results.py <结果.json> --root <证据目录> --final
```

审计检查状态、目标、证据路径和共同分母；不能证明截图内容正确或替代真实操作验证。旧 `api_gen_report.py` 已禁止直接运行，因为其统计只依据调用是否成功。

## 维护

修改判定或交付规则时同步更新 `VERSION` 和 [CHANGELOG.md](CHANGELOG.md)。发布过的报告不会随技能更新而自动重写；复测报告需记录使用的版本。保留原始证据，最终摘要和图表从同一份裁定生成。
