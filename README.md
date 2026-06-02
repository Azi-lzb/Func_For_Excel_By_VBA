# PyExcelUdf

`PyExcelUdf.xlam` 是面向 Excel 2010 及更高版本的通用 VBA 自定义函数库。

它适合在无法安装 Python 的检查现场使用。函数库只提供通用能力，不绑定产业核查规则。关键字、正则表达式、参照表范围和分隔符均由工作表公式传入。

## 安装

1. 打开 Excel。
2. 进入 `文件 -> 选项 -> 加载项`。
3. 在底部选择 `Excel 加载项`，点击 `转到`。
4. 点击 `浏览`，选择 `dist\PyExcelUdf.xlam`。
5. 勾选该加载项，并允许宏运行。

现场使用 `.xlam` 不需要安装 Python，不需要勾选 VBIDE 引用，也不需要开放“信任对 VBA 工程对象模型的访问”。

建议同时打开：

```text
dist\PyExcelUdf使用说明.xlsx
```

该工作簿包含函数目录、安装说明和可编辑的公式示例。

## Excel 菜单

加载项启用后，Excel 旧版菜单栏会出现：

```text
PyExcelUdf Help
├── Regex
├── Text
├── Set
├── Lookup
├── Utility
├── Enterprise
├── Modern
└── About
```

每个分类中都有对应函数入口。点击函数名称，会弹出用途、参数顺序和可直接参考的公式示例。

该菜单用于查看帮助，不会修改当前工作簿。关闭或卸载加载项时，菜单会自动清理。

## Sheet 使用说明

`dist\PyExcelUdf使用说明.xlsx` 包含：

```text
函数目录
正则示例
文本示例
集合示例
查找示例
通用示例
企业规模示例
现代函数示例
参数说明
安装说明
```

示例页中的浅黄色单元格是可修改输入区域，结果列使用真实 UDF 公式。安装 `.xlam` 后，可以直接修改输入值观察结果。

`参数说明` Sheet 包含全部公开函数签名，以及常用可选参数的中文解释。

## 函数

### 正则

```text
PyRegexExtract(text, pattern, [groupIndex], [ignoreCase])
PyRegexExtractAll(text, pattern, [delimiter], [groupIndex], [uniqueOnly], [ignoreCase])
PyRegexReplace(text, pattern, replacement, [replaceAll], [ignoreCase])
```

示例：

```excel
=PyRegexExtract(O3,"([A-Z][0-9]{4})",1)
=PyRegexExtractAll(Q3,"[A-Z]{2,4}[0-9]{2,6}")
=PyRegexReplace(A3,"\s+"," ")
```

### 文本与去重

```text
PyUniqueJoin(text, [inputDelimiter], [outputDelimiter], [ignoreCase])
PyContainsAny(text, terms, [delimiter], [ignoreCase])
PyContainsAll(text, terms, [delimiter], [ignoreCase])
PyDistinctCount(text, [delimiter], [ignoreCase])
```

示例：

```excel
=PyUniqueJoin(A3)
=PyContainsAny(N3,"养老、护理、康复")
=PyContainsAll(N3,"养老、护理")
=PyDistinctCount(A3)
```

### 集合比较

```text
PySetIntersection(leftText, rightText, [delimiter], [outputDelimiter], [ignoreCase])
PySetDifference(leftText, rightText, [delimiter], [outputDelimiter], [ignoreCase])
```

示例：

```excel
' 多报：报送代码中存在，但参照代码中不存在
=PySetDifference(报送代码3,参照代码3)

' 漏报：参照代码中存在，但报送代码中不存在
=PySetDifference(参照代码3,报送代码3)
```

### 一对多查找

```text
PyLookupJoin(lookupValue, lookupRange, returnRange, [outputDelimiter], [uniqueOnly], [ignoreCase])
```

示例：

```excel
=PyLookupJoin(B3,参照表!$A$2:$A$9000,参照表!$B$2:$B$9000)
```

不要使用 `$A:$A` 等整列引用。旧版 Excel 会在每个公式单元格中重复扫描整列，明显拖慢计算。

### 通用辅助

```text
PyNormalizeList(text, [inputSeparators], [outputDelimiter], [uniqueOnly], [ignoreCase])
PyExtractCodes(text, [pattern], [delimiter], [uniqueOnly])
PyMatchTerms(text, terms, [delimiter], [outputDelimiter], [ignoreCase])
PyGroupMatchCount(text, groups, [groupDelimiter], [termDelimiter], [ignoreCase])
PyJoinRange(values, [outputDelimiter], [uniqueOnly], [ignoreCase])
PyConvertAmountUnit(value, sourceUnit, targetUnit)
```

示例：

```excel
=PyNormalizeList(A3)
=PyExtractCodes(Q3)
=PyMatchTerms(N3,"养老、护理、康复")
=PyGroupMatchCount(N3,"养老、护理|康复、医疗|智慧、平台")
=PyJoinRange(R3:AA3)
=PyConvertAmountUnit(H3,"元","万元")
```

`PyConvertAmountUnit` 仅支持 `元`、`万元` 和 `亿元`。

### 企业规模配置驱动函数

```text
PyPrefixLookup(value, prefixRange, returnRange, [defaultValue], [ignoreCase])
PyThresholdMatch(value, thresholdText)
PyThresholdLower(thresholdText)
PyThresholdUpper(thresholdText)
PyNormalizeByMap(value, lookupRange, returnRange, [defaultValue], [ignoreCase])
PyClassifyEnterprise(category, employees, revenue, assets, standardRange)
```

行业映射表采用两列区域，`PyPrefixLookup` 自动使用最长前缀：

```excel
=PyPrefixLookup(A3,行业映射表!$A$2:$A$50,行业映射表!$B$2:$B$50,"其他未列明行业")
```

划型标准表采用六列结构：

```text
划型类别 | 指标 | 大型 | 中型 | 小型 | 微型
```

所有行业使用相同公式：

```excel
=PyClassifyEnterprise(B3,C3,D3,E3,划型标准表!$A$1:$F$40)
```

大型、中型、小型要求当前行业涉及的全部指标满足阈值；微型只需任一指标满足阈值。行业名称、指标组合和阈值均放在工作表中维护，不写死在 VBA 中。

### Excel 2010 现代函数兼容层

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
PyRegexTest(text, pattern, [ignoreCase])
PyTextContains(text, searchText, [ignoreCase])
PyTextStartsWith(text, prefix, [ignoreCase])
PyTextEndsWith(text, suffix, [ignoreCase])
PyTakeJoin(values, count, [delimiter])
PyDropJoin(values, count, [delimiter])
PyGroupSumJoin(groupRange, valueRange, [itemDelimiter], [pairDelimiter])
PyGroupCountJoin(groupRange, [itemDelimiter], [pairDelimiter])
```

Excel 2010 不支持动态数组溢出。新版 `FILTER`、`UNIQUE`、`SORT` 和 `TEXTSPLIT` 的兼容方案采用：

- `Join`：拼接为单个文本。
- `Item`：返回第 N 项。
- `Count`：返回数量。

条件函数支持精确文本、`>=1000`、`<>微型` 以及 `C*`、`?` 通配符。

分组汇总示例：

```excel
=PyGroupSumJoin(A2:A10,B2:B10,"、","=")
=PyGroupCountJoin(A2:A10,"、","=")
```

结果形如：

```text
工业=1200、建筑业=800、零售业=350
```

## 默认行为

- 列表默认分隔符为 `、`。
- 自动去除列表项首尾空格，并忽略空项。
- 默认忽略英文字母大小写。
- 去重结果保留首次出现顺序。
- 查无结果返回空字符串。
- 函数只返回值，不修改其他单元格，不弹窗。

## 常见参数速查

方括号表示可选参数，例如 `[ignoreCase]`。不填写时使用默认值。

| 参数 | 默认值 | 含义 |
|---|---|---|
| `ignoreCase` | `TRUE` | `TRUE` 忽略英文字母大小写；`FALSE` 区分大小写 |
| `uniqueOnly` | 视函数而定 | `TRUE` 去重并保留首次出现顺序；`FALSE` 保留重复项 |
| `exactlyOnce` | `FALSE` | `TRUE` 只保留仅出现一次的值；`FALSE` 普通去重 |
| `replaceAll` | `TRUE` | `TRUE` 替换全部命中项；`FALSE` 只替换第一个 |
| `descending` | `FALSE` | `TRUE` 降序；`FALSE` 升序 |
| `ifNotFound` | 空文本 | 查无结果或分隔符未找到时返回的文本 |
| `delimiter` | `、` | 拆分或拼接使用的分隔符 |
| `itemIndex` | 必填 | 返回第几项，从 `1` 开始；部分函数支持负数倒序 |
| `groupIndex` | `0` | `0` 返回完整正则匹配；`1` 返回第一个括号分组 |
| `instanceNum` | `1` | 指定第几个分隔符；负数表示从末尾倒序计数 |

大小写参数示例：

```excel
=PyRegexExtract("abc-c3951","([A-Z][0-9]{4})",1,TRUE)
```

返回：

```text
c3951
```

如果将最后一个参数改为 `FALSE`，小写 `c` 不匹配正则中的 `[A-Z]`，结果为空文本。

## 错误文本

| 返回值 | 含义 |
|---|---|
| `#PY_REGEX_PATTERN!` | 正则表达式非法 |
| `#PY_RANGE_SIZE!` | `PyLookupJoin` 的查找区域和返回区域单元格数量不一致 |
| `#PY_DELIMITER!` | 分隔符为空 |
| `#PY_UNIT!` | 金额单位不是 `元`、`万元` 或 `亿元` |
| `#PY_NUMBER!` | 待换算金额不是数值 |
| `#PY_THRESHOLD!` | 阈值文本无法解析 |
| `#PY_STANDARD!` | 标准表中找不到行业，或指标名称不受支持 |
| `#PY_INDEX!` | 序号为 0、超出可用项数量，或分隔符为空 |

## 开发与重新构建

业务源码的唯一维护入口是 `VBA_Export\Modules\*_utf8.txt`。对应 `.bas` 文件是 GBK + CRLF 导入产物，不要手工修改。

目录职责：

```text
bootstrap/     vbaSync 首次导入启动包
scripts/       转换、构建和统一回归入口
tests/         编码、源码规则和 Excel COM 验证
VBA_Export/    业务模块 UTF-8 源码与 GBK 导入产物
dist/          现场使用的 PyExcelUdf.xlam
docs/          VBA 开发工作流说明
```

重新构建：

```powershell
python .\scripts\convert.py
powershell -ExecutionPolicy Bypass -File .\tests\Verify-EncodingBridge.ps1
powershell -ExecutionPolicy Bypass -File .\tests\Verify-VbaSourceRules.ps1
powershell -ExecutionPolicy Bypass -File .\scripts\Build-Xlam.ps1
pwsh -ExecutionPolicy Bypass -File .\scripts\Build-GuideWorkbook.ps1
powershell -ExecutionPolicy Bypass -File .\tests\Verify-Xlam.ps1
powershell -ExecutionPolicy Bypass -File .\tests\Verify-GuideWorkbook.ps1
```

统一回归入口：

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\Verify-VbaFix.ps1
```

生成 `.xlam` 时，开发机需要在 Excel 中开放：

```text
文件 -> 选项 -> 信任中心 -> 信任中心设置 -> 宏设置
-> 信任对 VBA 工程对象模型的访问
```
