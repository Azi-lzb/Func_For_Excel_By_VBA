# 最小化通用 UDF 扩展设计

## 目标

在现有 Excel 2010 VBA 加载项中增加 6 个可组合的小函数，覆盖 Python 策略层中仍需重复执行的列表清洗、代码提取、关键词命中、分组计数、区域拼接和金额单位换算。

## 模块边界

新增标准模块 `modPyUtility`。函数只读取参数并返回值，不修改工作表、不弹窗、不绑定产业规则。

公开函数：

```text
PyNormalizeList(text, [inputSeparators], [outputDelimiter], [uniqueOnly], [ignoreCase])
PyExtractCodes(text, [pattern], [delimiter], [uniqueOnly])
PyMatchTerms(text, terms, [delimiter], [outputDelimiter], [ignoreCase])
PyGroupMatchCount(text, groups, [groupDelimiter], [termDelimiter], [ignoreCase])
PyJoinRange(values, [outputDelimiter], [uniqueOnly], [ignoreCase])
PyConvertAmountUnit(value, sourceUnit, targetUnit)
```

## 行为约定

- 默认输出分隔符为 `、`。
- 列表函数去除首尾空格、忽略空项，去重时保留首次出现顺序。
- `PyNormalizeList` 默认统一中文逗号、英文逗号、顿号、竖线、中文分号、英文分号和换行。
- `PyExtractCodes` 默认识别 `[A-Z]{2,4}[0-9]{2,6}`，输出统一为大写；允许传入其他正则。
- `PyGroupMatchCount` 只返回命中组数量，是否达到阈值由普通 Excel 公式判断。
- `PyConvertAmountUnit` 只支持 `元`、`万元`、`亿元`。
- 非法分隔符返回 `#PY_DELIMITER!`，非法正则返回 `#PY_REGEX_PATTERN!`，非法单位返回 `#PY_UNIT!`，非数值金额返回 `#PY_NUMBER!`。

## 交付

- 更新 UTF-8 源码与 GBK 桥接文件。
- 将新模块导入 `PyExcelUdf.xlam`。
- 菜单增加 `Utility` 帮助分类。
- 使用说明工作簿增加“通用示例”Sheet。
- 扩展 Excel COM 回归，覆盖新增函数和错误文本。
