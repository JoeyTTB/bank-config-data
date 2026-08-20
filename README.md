# bank-config-data-fill

银行接口文档 + 渠道 SQL + 源码 -> 标准 JSON -> 兼容性检查 -> `银行渠道配置数据模板.xlsx`。

## 安装

```powershell
pip install -r scripts/requirements.txt
```

## 检查与填充

```powershell
python scripts/fill_bank_config_data.py --check --json examples/output-sample.json

python scripts/fill_bank_config_data.py `
  --json examples/output-sample.json `
  --output output/示例银行-EXAMPLE-配置数据.xlsx `
  --validate
```

`--check` 必须先通过。脚本保留模板样式和结构，且默认不写入 `限流配置`。

详细流程参见 [SKILL.md](SKILL.md)，JSON 契约参见 [reference/json-schema.md](reference/json-schema.md)。
