# 模板结构

主模板：`templates/银行渠道配置数据模板.xlsx`。

| Sheet | 写入位置 | JSON 数组 | 列字段（按顺序） |
|---|---:|---|---|
| 渠道信息 | B1:B6 | `channelInfo` | `bankCode`, `bankName`, `bankChannelCode`, `bankChannelName`, `integrationMethod`, `communicationMode` |
| 直联场景 | R2 | `directScenes` | `directSceneCode`, `directSceneName`, `bankInstructionCode`, `bankInstructionName` |
| 银行指令 | R3 | `bankInstructions` | `instructionCode`, `instructionName`, `instructionVersion`, `instructionPath`, `status`, `batchSize`, `timeSpanDays`, `encrypted`, `delayedPayment`, `scheduledPayment` |
| 银行指令组 | R2 | `instructionGroups` | `instructionCode`, `nextInstructionCode`, `precondition`, `interval`, `maxRetryInterval`, `status` |
| 银行指令路由 | R2 | `instructionRoutes` | `businessType`, `routeCondition`, `priority`, `instructionCode` |
| 银行配置参数 | R3 | `configurationParameters` | `parameterGroup`, `parameterType`, `parameterCode`, `parameterName`, `description`, `defaultValue`, `dropdownOptions` |
| 银行枚举字典 | R2 | `enumDictionaries` | `dictionaryGroup`, `bankDictionaryCode`, `bankDictionaryName`, `platformDictionaryCode`, `platformDictionaryName` |
| 银行响应码 | R2 | `responseCodes` | `instructionCode`, `communicationResponseCode`, `gatewayResponseCode`, `batchResponseCode`, `detailResponseCode`, `bankDescription`, `platformResponseCode`, `platformDescription` |
| 字段映射 | R2 | `fieldMappings` | `businessType`, `instructionCode`, `fieldCode`, `defaultValue`, `format`, `dataType`, `valueMethod`, `platformFieldCode`, `fixedValue`, `parameterCode`, `parameterExpression`, `functionCode`, `expression`, `sequenceRule`, `contextParameter` |
| 银行证书配置 | R2 | `certificateConfigurations` | `fieldCode`, `fieldName`, `description`, `certificateUsage`, `materialType`, `supportedFormats`, `required`, `passwordRequired`, `passwordField`, `validateKeyCertificate`, `certificateField`, `validityRequired` |
| 限流配置 | 不写入 | `rateLimits` | 默认不填；模板未提供列定义 |

`银行指令` 的模板仅可写 A:J；K 列属于合并标题区域，不能写入。

## 字段映射列语义

| 列 | 语义 | 示例 |
|---|---|---|
| 业务类型 | 平台标准业务/指令代码 | `balance_query`, `domestic_pay` |
| 指令代码 | 银行渠道指令代码 | `xhj0010`, `xhj3006` |
| 字段代码 | 银行渠道自定义请求或响应实体的真实字段路径 | `acctNo`, `detailList[].amount` |
| 字段默认值 | 没有其他来源时的明确兜底值 | 空、`0` |
| 字段格式 | 有源码证据的值格式 | `yyyyMMdd`, `yyyyMMdd HHmmss` |
| 字段数据类型 | 银行字段的逻辑类型 | `String`, `Integer`, `BigDecimal`, `List` |
| 取值方式 | 映射来源分类，仅支持四种值 | `平台字段`, `固定值`, `配置参数`, `无平台字段` |
| 平台字段代码 | 平台标准请求来源或标准响应目标的真实字段路径 | `startDate`, `details[].amount` |
| 固定值 | `取值方式=固定值` 时的字面值 | `1`, `100` |
| 配置参数代码 | 渠道配置参数 Key | `cust_no`, `user_id` |
| 配置参数表达式 | 受保护列，当前必须为空 | 空 |
| 函数代码 | 受保护列，当前必须为空 | 空 |
| 表达式 | 受保护列，当前必须为空 | 空 |
| 序号规则 | 受保护列，当前必须为空；不表示报文 `@Order` | 空 |
| 上下文参数 | 普通映射必须为空；Java 上下文写入 JSON 元数据 | 空 |

请求和响应都写入同一 Sheet。`request` 是平台标准请求 -> 银行渠道自定义请求，`response` 是银行渠道自定义响应 -> 平台标准响应。方向保存在 JSON 的 `fieldMappings[].direction`，当前模板没有方向列，因此 Excel 中允许同一字段代码出现多行。派生值、上下文、兜底或服务状态字段使用 `无平台字段`，详细逻辑只写 `metadata.nonFieldMappingLogic`。

`platformFieldCode`、`fixedValue`、`parameterCode` 是互斥来源列。取值方式必须与唯一的来源列一致；`无平台字段` 的三个来源列均为空。不支持 `函数` 取值方式。

模板内建数据有效性：`银行指令.status` 使用 `未对接/已对接/已验证/已下线`；`encrypted`、`delayedPayment`、`scheduledPayment` 使用 `否/是`；`银行指令组.status` 使用 `无效/有效`。`dropdownOptions` 使用 `代码:名称`，例如 `Y:是`。
