# Excel 2010 现代兼容层第二批设计

## 目标

补充正则判断、基础文本判断、Take/Drop 文本拼接和分组汇总能力。

## 公开函数

```text
PyRegexTest(text, pattern, [ignoreCase])
PyTextContains(text, searchText, [ignoreCase])
PyTextStartsWith(text, prefix, [ignoreCase])
PyTextEndsWith(text, suffix, [ignoreCase])
PyTakeJoin(values, count, [delimiter])
PyDropJoin(values, count, [delimiter])
PyGroupSumJoin(groupRange, valueRange, [itemDelimiter], [pairDelimiter])
PyGroupCountJoin(groupRange, [itemDelimiter], [pairDelimiter])
```

## 约定

- `PyTakeJoin`：正数取前 N 项，负数取后 N 项。
- `PyDropJoin`：正数删除前 N 项，负数删除后 N 项。
- Take/Drop 忽略区域中的空项。
- 分组汇总忽略空分组，保留分组首次出现顺序。
- 分组求和遇到非数值金额时返回 `#PY_NUMBER!`。
- 正则表达式非法时返回 `#PY_REGEX_PATTERN!`。
- 分组区域与数值区域大小不一致时返回 `#PY_RANGE_SIZE!`。
