# 更新日志 / Changelog

## [1.1.0] - 2026-11-29

**用户提供的最后版本 / Last user-provided version: `v1.0.5`**

基线提交 / Baseline commit: [`4e429d8`](https://github.com/SoulRui/folder-tidy-tool/commit/4e429d82d7b8610be381582d883fb0e80a3eccb2)

- 分类、重命名和归组统一为「选择来源 → 预览结果 → 执行」，可以筛查冲突和未匹配项，查看进度，并直接打开结果报告和输出目录。
- 目录清单与分类整理共用匹配规则。导出清单时可用「另存为」指定新文件。
- 运行前检测重复映射和目标冲突。原位重命名支持链式改名、名称互换及仅修改大小写。操作报告和逐项记录帮助核对中途失败的批次。
- 命令行新增 `--dry-run` 和 `--json`。Windows 发布包含图形版、命令行版和 SHA-256 校验文件。

- Classification, renaming, and grouping now show a filterable preview before execution. The app shows progress and opens reports and output folders directly.
- Directory listings use the same matching rules as classification and provide a Save As dialog.
- Preflight checks flag duplicate mappings and destination conflicts. In-place renames support chains, swaps, and case-only changes. Per-item records help reconcile interrupted batches.
- The command line adds `--dry-run` and `--json`. Windows releases include GUI and CLI executables with SHA-256 checksums.

## [1.0.5] - 2026-11-07

- MC File 图标按 75% 边界规则重新排版，并替换程序和 EXE 图标；文件整理功能不变。
- 更新图标 SVG / PNG / ICO 与 Windows EXE；未修改应用业务流程。

## [1.0.4] - 2026-11-07

- 更新为 MC File 标准图标及 Windows EXE，应用功能保持不变。
- 按《MC Software Visual Identity System V1.0》更新 SVG、PNG、ICO 以及程序窗口和 EXE 图标。
- 更新 README 下载示例、版本信息与构建说明。

