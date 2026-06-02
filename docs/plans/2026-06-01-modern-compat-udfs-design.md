# Excel 2010 现代函数兼容层设计

## 目标

为 Excel 2010 补充常用的新版本函数。单值函数尽量贴近新版语义；依赖动态数组溢出的函数改为 `Join`、`Item` 或 `Count` 形式。

## 公开函数

```text
PyTextJoin(delimiter, ignoreEmpty, values)
PyTextBefore(text, delimiter, [instanceNum], [ifNotFound])
PyTextAfter(text, delimiter, [instanceNum], [ifNotFound])
PyTextSplitItem(text, delimiter, itemIndex, [ifNotFound])
PyXLookup(value, lookupRange, returnRange, [ifNotFound], [ignoreCase])
PyMaxIfs(valueRange, criteriaRange1, criteria1, [criteriaRange2], [criteria2])
PyMinIfs(valueRange, criteriaRange1, criteria1, [criteriaRange2], [criteria2])
PyUniqueRangeJoin(values, [delimiter], [exactlyOnce], [ignoreCase])
PyUniqueRangeItem(values, itemIndex, [exactlyOnce], [ignoreCase])
PyFilterJoin(returnRange, criteriaRange, criteria, [delimiter], [uniqueOnly], [ignoreCase])
PySortJoin(values, [delimiter], [descending], [uniqueOnly], [ignoreCase])
PyNthMatch(returnRange, criteriaRange, criteria, itemIndex, [ignoreCase])
PyCountUnique(values, [ignoreCase])
PyCountExactlyOnce(values, [ignoreCase])
```

## 条件规则

条件函数支持：

```text
工业
>=1000
<>微型
C*
?
```

通配符匹配使用 `*` 和 `?`。区域大小不一致返回 `#PY_RANGE_SIZE!`，非法序号返回 `#PY_INDEX!`。

## 边界

- Excel 2010 没有动态数组溢出，因此不仿制原样 `FILTER`、`UNIQUE` 和 `SORT`。
- `Join` 函数返回拼接文本。
- `Item` 函数返回第 N 项，序号从 1 开始。
- `Count` 函数返回数量。
- 函数只返回值，不修改工作表。
