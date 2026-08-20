---
name: bank-config-data-fill
description: >-
  Fills 银行渠道配置数据模板.xlsx from bank API documents, channel SQL, and source code.
  Use when generating 银行渠道配置数据, 银行配置 Excel, 渠道配置数据, or when a bank channel project
  contains bank-api-doc, sql, and src directories.
---

# 银行渠道配置数据填充 Skill

通过分析银行接口文档、渠道 SQL 和完整源码，产出标准 JSON，校验后填充 `templates/银行渠道配置数据模板.xlsx`。

## 前置输入

| 输入 | 说明 |
|---|---|
| 主模板 | `templates/银行渠道配置数据模板.xlsx` |
| 通用脚本 | `scripts/fill_bank_config_data.py` |
| 银行项目 | 通常包含 `bank-api-doc`、`sql`、`src` |
| 目标银行 | 银行名称、银行代码、渠道代码 |
| 输出目录 | JSON 与 Excel 交付目录 |

项目路径示例：

```text
D:/project/worktree-feature-hxb/dcp-finbridge-channel/dcp-finbridge-hxb-nc/
├── docs/bank-api-doc/
├── sql/
└── src/
```

## 七步工作流

```text
- [ ] Step 1: 确认银行、渠道代码与模板范围
- [ ] Step 2: 分析银行接口文档
- [ ] Step 3: 分析渠道源码
- [ ] Step 4: 分析 SQL 并与代码、文档交叉核验
- [ ] Step 5: 生成标准 JSON
- [ ] Step 6: 模板 × 脚本 × JSON 兼容性检查
- [ ] Step 7: 填充并验证 Excel
```

### Step 1：确认范围

确认银行代码、银行名称、渠道代码、渠道名称、对接方式、通讯模式。默认填充模板中除 `限流配置` 外的所有 Sheet；**限流配置默认不填**。

### Step 2：分析银行文档

提取协议、通信方式、指令定义、字段、响应码、证书要求和业务约束。地址、客户号、用户号、证书材料、密码等环境或敏感数据没有可靠来源时不得编造，记入 `metadata.openQuestions`。

### Step 3：分析渠道源码

优先级：渠道枚举/常量 → 指令服务 → 请求分支 → 执行器/配置 → DTO/转换器 → 响应解析。

从代码确定：

- 银行和渠道身份。
- 银行指令、标准业务指令、指令组、路由条件与优先级。
- 运行时真正读取的配置参数、字段映射和证书字段。
- 每个指令的完整自定义请求/响应 DTO 字段，以及对应的平台标准请求/响应 DTO 字段。
- 派生值、上下文回填、条件兜底、服务状态和后处理逻辑；这些逻辑写入 `metadata.nonFieldMappingLogic`，不写入 Excel 表达式列。
- 通讯/网关/批次/明细响应码到平台响应码的映射。

### Step 4：分析 SQL

基础配置 SQL 是落库配置的主要依据。补丁、更新和修复 SQL 仅用于纠正基线，合并为一份干净的最终配置，不能把补丁操作原样抄入模板。

冲突规则：字段、路由、结果处理和运行时参数以代码为准；协议含义和业务说明以文档为准；SQL 作为已配置行为的交叉证据。冲突写入 `metadata.sourceConflicts`。

### Step 5：生成标准 JSON

按 [reference/json-schema.md](reference/json-schema.md) 写入：

```text
output/{银行名称}/
├── {渠道代码}-config.json
└── {银行名称}渠道配置数据.xlsx
```

列和字段对应关系见 [reference/template-structure.md](reference/template-structure.md)。`rateLimits` 保持为空或省略。

### Step 6：兼容性检查

填充前必须通过：

```powershell
pip install -r scripts/requirements.txt

python scripts/fill_bank_config_data.py `
  --check `
  --json output/{银行名称}/{渠道代码}-config.json `
  --template templates/银行渠道配置数据模板.xlsx
```

检查不通过时，以模板为准修改脚本的 `TABLE_SPECS`、`EXPECTED_HEADERS` 和参考文档，禁止跳过检查直接填充。

### Step 7：填充 Excel

```powershell
python scripts/fill_bank_config_data.py `
  --json output/{银行名称}/{渠道代码}-config.json `
  --output output/{银行名称}/{银行名称}渠道配置数据.xlsx `
  --validate
```

脚本保留模板的工作簿结构、表头、合并单元格、筛选、冻结窗格与数据有效性；仅写入值。不会写入 `限流配置` Sheet。

## 关键约束

1. 填充前必须执行并通过 `--check`。
2. `bankInstructions.instructionCode` 必须唯一；所有指令和参数引用必须可解析。
3. `fieldCode` 必须是银行渠道自定义请求/响应实体的真实字段路径；`platformFieldCode` 必须是平台标准请求/响应实体的真实字段路径。请求方向为标准请求 -> 自定义请求，响应方向为自定义响应 -> 标准响应。
4. 每个路由对应的字段映射必须同时覆盖 `request` 和 `response`；确实不存在某方向时，必须用 `metadata.fieldMappingCoverageExceptions` 说明并提供证据。方向只保存在 JSON。
5. 自定义 DTO 中由派生值、上下文、兜底或服务状态赋值的真实字段仍保留 `fieldMappings` 行，使用 `无平台字段` 且 `platformFieldCode` 留空；详细逻辑写入 `metadata.nonFieldMappingLogic`，不写 Excel。
6. Java 局部变量、表达式、拼接、循环标签、上下文对象和代码构造名称都不是 `fieldCode`。
7. `parameterExpression`、`functionCode`、`expression`、`sequenceRule` 当前均为受保护列，必须留空；普通映射的 `contextParameter` 也必须留空，不用于承载 Java 上下文。不得从 Java 推断这些列。
8. 取值方式仅支持 `平台字段`、`固定值`、`配置参数`、`无平台字段`，不支持 `函数`。`platformFieldCode`、`fixedValue`、`parameterCode` 三个来源列互斥。
9. 不伪造未在可信来源中出现的部署或敏感信息。
10. `银行指令` 的状态和布尔字段必须使用模板下拉选项值。
11. `银行配置参数.dropdownOptions` 使用 `代码:名称`，例如 `Y:是`。
12. `限流配置` 默认不填，即使 JSON 中出现 `rateLimits` 也仅告警。

## 触发后首条回复模板

```markdown
## 银行渠道配置数据填充任务

- 银行：{名称}（{银行代码}）
- 渠道：{渠道名称}（{渠道代码}）
- 主模板：`templates/银行渠道配置数据模板.xlsx`
- 文档：{bank-api-doc 路径}
- SQL：{sql 路径}
- 源码：{src 路径}
- 限流配置：默认不填

开始 Step 1：确认渠道基础信息与指令范围…
```
