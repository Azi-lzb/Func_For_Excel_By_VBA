# 企业规模配置驱动 UDF 设计

## 目标

把企业规模检查工具中可复用的能力抽象为 Excel 2010 VBA UDF。行业映射和阈值规则放在工作表配置区域中，所有行业共用相同公式。

## 公开函数

```text
PyPrefixLookup(value, prefixRange, returnRange, [defaultValue], [ignoreCase])
PyThresholdMatch(value, thresholdText)
PyThresholdLower(thresholdText)
PyThresholdUpper(thresholdText)
PyNormalizeByMap(value, lookupRange, returnRange, [defaultValue], [ignoreCase])
PyClassifyEnterprise(category, employees, revenue, assets, standardRange)
```

## 标准表结构

`PyClassifyEnterprise` 接受 6 列区域：

```text
划型类别 | 指标 | 大型 | 中型 | 小型 | 微型
```

函数自动忽略表头。每个行业只需要填写实际使用的指标行。支持的指标名称为：

```text
从业人员
营业收入
资产总额
```

阈值文本支持：

```text
Y≥20000
500≤Y＜20000
Y＜50
Y≤50
纯数字
```

## 判定规则

- `PyPrefixLookup` 使用最长前缀优先，支持 `DEFAULT` 行和显式默认参数。
- 大型、中型、小型：当前行业涉及的全部指标均满足对应阈值才通过。
- 微型：当前行业任一有效指标满足微型阈值即可通过。
- 标准区域少于 6 列返回 `#PY_RANGE_SIZE!`。
- 非法阈值返回 `#PY_THRESHOLD!`。
- 找不到行业标准返回 `#PY_STANDARD!`。
- 缺少必要指标数据返回 `无法判定`。

## 边界

VBA 不写死行业、指标组合和数值阈值。差异说明生成、汇总报表和整表扫描继续留在 Python 或工作表公式中。
