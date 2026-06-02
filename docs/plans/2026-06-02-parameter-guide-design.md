# 参数说明增强设计

## 目标

让使用者无需阅读 VBA 源码即可理解每个 UDF 参数，尤其是布尔开关和可选参数。

## 交付结构

新增 `参数说明` Sheet，按以下列展示：

```text
分类 | 函数 | 参数 | 必填 | 默认值 | 中文说明 | 示例值
```

说明覆盖全部公开 UDF。重复参数保持统一解释：

```text
ignoreCase    TRUE 表示忽略英文字母大小写，FALSE 表示区分大小写
uniqueOnly    TRUE 表示去重并保留首次出现顺序
exactlyOnce   TRUE 表示只保留仅出现一次的值
replaceAll    TRUE 表示替换全部命中项，FALSE 表示只替换首个
descending    TRUE 表示降序，FALSE 表示升序
ifNotFound    查无结果或序号超出范围时返回的文本
delimiter     拆分或拼接使用的分隔符
itemIndex     返回第几项，从 1 开始；部分函数支持负数倒序
```

## 示例增强

- 在 `正则示例` Sheet 增加 `ignoreCase=TRUE/FALSE` 对比。
- 在 `文本示例` Sheet 增加 `ignoreCase=TRUE/FALSE` 对比。
- 在 `现代函数示例` Sheet 增加 `exactlyOnce` 和 `uniqueOnly` 显式示例。
- README 增加常见参数速查表。
- Regex 菜单帮助明确解释 `groupIndex` 和 `ignoreCase`。
