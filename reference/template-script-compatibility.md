# 模板、脚本与 JSON 兼容性

填充前必须执行：

```powershell
python scripts/fill_bank_config_data.py --check --json output/华夏银行/HXB_NC-config.json
```

检查内容：

- 11 个 Sheet 是否存在，`渠道信息` 标签及各数据 Sheet 表头是否与脚本契约一致。
- `channelInfo` 六项基础信息是否完整。
- 所有对象和数组是否符合已定义字段；未知字段按错误处理，不会静默忽略。
- 指令代码是否唯一；场景、指令组、路由、响应码和字段映射引用的指令是否存在。
- 字段映射引用的配置参数是否存在。
- 每个 `(业务类型, 指令代码)` 路由是否同时包含 `request` 和 `response`；真实缺失方向是否由 `metadata.fieldMappingCoverageExceptions` 提供说明和证据。
- `fieldCode` 与 `platformFieldCode` 是否为实体字段路径；来源列是否互斥且与取值方式一致。
- `parameterExpression`、`functionCode`、`expression`、`sequenceRule` 和普通映射的 `contextParameter` 是否为空；`函数` 取值方式会被拒绝。
- 允许请求/响应同名字段及同一响应字段映射多个平台位置；仅当 15 个 Excel 可写字段和 `direction` 全部相同时判定为完全重复。
- `metadata.nonFieldMappingLogic` 的结构、实体方向、非空来源/证据和路由引用是否有效。
- 下拉选项是否符合 `代码:名称` 格式。
- `rateLimits` 非空时仅报告警告，永不写入 `限流配置`。

模板变更后，以 Excel 为准同步修改 `scripts/fill_bank_config_data.py` 的 `TABLE_SPECS`、`EXPECTED_HEADERS` 和 [template-structure.md](template-structure.md)，直到 `--check` 通过。
