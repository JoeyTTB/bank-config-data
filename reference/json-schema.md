# 银行渠道配置数据 JSON

填充脚本只读取本文定义的 JSON。所有数组可为空；`限流配置` 默认不填，`rateLimits` 应省略或为空数组。

```json
{
  "channelInfo": {
    "bankCode": "HXB",
    "bankName": "华夏银行",
    "bankChannelCode": "HXB_NC",
    "bankChannelName": "华夏银行银企直联",
    "integrationMethod": "NC",
    "communicationMode": "Socket"
  },
  "directScenes": [],
  "bankInstructions": [],
  "instructionGroups": [],
  "instructionRoutes": [],
  "configurationParameters": [],
  "enumDictionaries": [],
  "responseCodes": [],
  "fieldMappings": [],
  "certificateConfigurations": [],
  "rateLimits": [],
  "metadata": {
    "sources": {"documents": [], "sql": [], "codePaths": []},
    "openQuestions": [],
    "sourceConflicts": [],
    "nonFieldMappingLogic": [],
    "fieldMappingCoverageExceptions": []
  }
}
```

`channelInfo` 六项均必填。其余数组记录采用 lower camel case：例如 `银行指令.指令代码` 对应 `bankInstructions[].instructionCode`，`字段映射.配置参数代码` 对应 `fieldMappings[].parameterCode`。

## 字段映射

`fieldMappings[]` 包含模板的 15 个字段，另加一个仅保存在 JSON、不会写入 Excel 的必填字段：

```json
{
  "businessType": "balance_query",
  "instructionCode": "xhj0003",
  "fieldCode": "transDate",
  "defaultValue": "",
  "format": "yyyyMMdd",
  "dataType": "String",
  "valueMethod": "平台字段",
  "platformFieldCode": "startDate",
  "fixedValue": "",
  "parameterCode": "",
  "parameterExpression": "",
  "functionCode": "",
  "expression": "",
  "sequenceRule": "",
  "contextParameter": "",
  "direction": "request"
}
```

- `direction=request`：平台标准请求 -> 银行渠道自定义请求；`fieldCode` 属于 `customRequest`，`platformFieldCode` 属于 `standardRequest`。
- `direction=response`：银行渠道自定义响应 -> 平台标准响应；`fieldCode` 属于 `customResponse`，`platformFieldCode` 属于 `standardResponse`。
- 两个字段代码都必须是对应实体上真实存在的字段路径，例如 `accountNo` 或 `details[].amount`。Java 局部变量、表达式、拼接、循环标签、上下文对象和代码构造名称都不是字段路径。
- 请求和响应字段都必须生成记录。确实不存在某方向时使用 `metadata.fieldMappingCoverageExceptions`，不能直接省略。
- `valueMethod` 仅可为 `平台字段`、`固定值`、`配置参数`、`无平台字段`；`函数` 不受支持。
- `platformFieldCode`、`fixedValue`、`parameterCode` 三个来源列互斥。`平台字段`、`固定值`、`配置参数` 分别只填写对应来源列；`无平台字段` 的三个来源列均为空。
- 自定义 DTO 中由派生值、上下文回填、条件兜底或服务状态赋值的真实字段保留为 `无平台字段` 行，详情写入 `metadata.nonFieldMappingLogic`，不写入 Excel 保留列。
- 同一银行字段可在请求和响应中映射到不同平台字段，也可在同一响应中写入多个平台位置，因此不得仅按字段代码去重。
- 完全重复按 15 个 Excel 可写字段加 `direction` 比较。
- `parameterExpression`、`functionCode`、`expression`、`sequenceRule` 当前为受保护列，必须为空。普通映射的 `contextParameter` 也必须为空，不能用于承载 Java 上下文。
- 可选 `source` 仅用于记录源码类/方法等追溯信息，不写入 Excel。

## 非字段映射逻辑

`metadata.nonFieldMappingLogic` 只记录不能表达在 Excel 字段映射列中的真实业务逻辑。每项字段固定如下，不允许未知字段：

```json
{
  "kind": "contextBackfill",
  "businessType": "balance_query",
  "instructionCode": "xhj0003",
  "direction": "request",
  "target": {"entity": "customRequest", "fieldCode": "requestSerialNo"},
  "sources": [
    {"entity": "requestContext", "fieldCode": "requestId"}
  ],
  "note": "请求流水号由调用上下文回填。",
  "evidence": ["BalanceQueryService#getRequest"]
}
```

- `kind`：仅允许 `derivedValue`、`contextBackfill`、`conditionalFallback`、`serviceState`、`postProcessing`。
- `businessType`、`instructionCode`：必须引用已有的指令路由。
- `direction`：仅允许 `request`、`response`。
- `target`：包含 `entity`、`fieldCode`。请求方向的目标实体必须是 `customRequest`；响应方向必须是 `standardResponse`。
- `sources`：非空数组；每项包含 `entity`、`fieldCode`。实体允许 `standardRequest`、`customRequest`、`customResponse`、`standardResponse`、`requestContext`、`serviceState`。
- `note`：非空业务说明。
- `evidence`：非空字符串数组；每项是简洁、可定位的文档、SQL 或代码证据，例如 `BalanceQueryService#getRequest`。不接受任意结构对象。

## 字段映射覆盖例外

只有某路由真实不存在请求或响应方向时，才可增加 `metadata.fieldMappingCoverageExceptions`。已有字段映射的方向不能声明例外。每项不允许未知字段：

```json
{
  "businessType": "notification_receive",
  "instructionCode": "notify001",
  "direction": "request",
  "note": "银行主动通知，不存在平台发起请求。",
  "evidence": ["NotifyController#receive"]
}
```

`businessType`、`instructionCode` 必须引用已有路由，`direction` 仅允许 `request`、`response`，`note` 必须非空，`evidence` 必须是非空字符串数组。

## 未知字段

脚本对根对象、各 Excel 记录、`channelInfo`、`metadata` 及上述结构中的未知字段统一报错，避免拼写错误或未落盘数据被静默忽略。`fieldMappings[].source` 是唯一可选的非 Excel 追溯字段。

完整字段清单见 [template-structure.md](template-structure.md)。部署专属主机、客户号、用户号、证书材料或密码无可靠来源时，不得伪造；将问题写入 `metadata.openQuestions`，对应配置记录可不生成。
