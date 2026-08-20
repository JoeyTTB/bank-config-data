# 银行渠道项目分析指南

给定渠道项目根目录时，优先定位：

```text
{project}/.../bank-api-doc/  银行协议、接口定义、响应码说明
{project}/.../sql/           基础配置 SQL、补丁 SQL、配置指引
{project}/.../src/           运行时代码、命令、路由、转换、配置参数
```

例如华夏银行项目：

```text
D:/project/worktree-feature-hxb/dcp-finbridge-channel/dcp-finbridge-hxb-nc/docs/bank-api-doc
D:/project/worktree-feature-hxb/dcp-finbridge-channel/dcp-finbridge-hxb-nc/sql
D:/project/worktree-feature-hxb/dcp-finbridge-channel/dcp-finbridge-hxb-nc/src
```

提取顺序：

1. 从公共 `BankChannelEnum`、模块常量与服务 `channel()` 确认银行代码、名称和渠道代码。
2. 从命令枚举、各 `Service` 的 `bankCommandCode()` 与 `standardCommandCode()` 生成指令、场景和路由清单。
3. 从请求分支提取路由条件；条件必须保留原有 AND/OR 语义和优先级。
4. 逐服务分析 `getRequest()` 和请求 DTO，按“平台标准请求 -> 银行渠道自定义请求”提取真实实体字段路径；不得只摘录关键字段。
5. 分析响应 DTO、解析器、`buildResponse()` / `buildDetail()`，按“银行渠道自定义响应 -> 平台标准响应”提取真实实体字段路径。
6. 自定义 DTO 中由派生值、上下文、条件兜底或服务状态赋值的真实字段也生成 `无平台字段` 记录，平台字段代码留空；逻辑另写入 `metadata.nonFieldMappingLogic`。
7. 从执行器、配置类和资源文件提取通信参数；仅写入运行时代码真正消费的参数。
8. 从响应解析和结果码映射提取银行响应码，区分“受理成功”和“最终支付成功”。
9. 从基础 SQL 交叉核对已配置的指令、路由、参数、结果码与枚举。更新/修复 SQL 只用于修正基础配置，不能原样当作新基线。
10. 用银行文档补充协议、业务含义、约束与示例；字段和运行时行为与代码冲突时以代码为准。

`fieldCode` 和 `platformFieldCode` 只接受实体字段路径，例如 `accountNo`、`details[].amount`。Java 局部变量、方法调用、表达式、字符串拼接、列表循环标签、上下文对象和代码构造名称不是字段路径。

`字段映射` 的 `parameterExpression`、`functionCode`、`expression`、`sequenceRule` 当前必须留空。普通映射的 `contextParameter` 也必须留空，Java 上下文应记录在 `metadata.nonFieldMappingLogic.sources`，不能写入该列。报文 `@Order` 不是序号规则。

接口卡或其他既有产物只能作为人工交叉核对材料，不是本 skill 的必需输入，也不能成为填充脚本的运行时依赖。

证书、客户号、用户号、地址、端口等环境敏感或部署专属信息，只有存在明确安全来源时才写入；否则记录 `metadata.openQuestions`。不读取或输出真实密钥、密码和证书文件内容。
