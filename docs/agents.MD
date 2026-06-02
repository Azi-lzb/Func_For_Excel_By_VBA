## 1. VBA 源码文件修改与编码控制 (核心规则)

- **重写机制**：在修改或更新 `.bas`、`.cls` 或 `.frm` 文件时，**必须**使用 `write_file` 重新写入完整的源代码，严禁使用局部替换。
- **强制 GBK 转换流程**：必须执行“桥接转换”流程（UTF-8 -> GBK），确保 VBA 编辑器不出现乱码。

## 2. VBA 语法红线 (绝对禁止)

- **禁用单行 If 冒号语法**：**严禁**使用 `If ... Then: ... :Else: ... :End If` 这种形式。即便在一行内写完，VBA 编译器在处理复杂的嵌套或属性赋值时也会报错（如 "End If 没有 If"）。
- **强制标准块结构**：**所有** `If` 语句必须换行缩进，且每个 `If` 必须对应一个明确的 `End If`。示例：
  ```vba
  ' 正确写法
  If Condition Then
      Statement
  Else
      Statement
  End If
  ```
- **禁止单行多语句**：严禁在单行代码中使用冒号 `:` 来执行多个语句（如 `Set a = b: a.DoSomething`），这会破坏调试和错误定位。

## 3. 菜单与按钮绑定规范

- **集中管理**：所有自定义菜单、工具栏按钮逻辑必须集中在 `**ThisWorkbook`** 类模块中。
- **状态清理**：在创建菜单前及销毁时，必须执行 `**Application.CommandBars("Worksheet menu bar").Reset`**。

## 4. 环境兼容性与逻辑安全

- **后期绑定 (Late Binding)**：使用 `Object` 类型。
- **解保护逻辑**：遵循“成功解除才恢复”的原则。

## 5. Git 操作限制

- **默认政策**：除非用户发出明确的指令，否则**严禁**执行任何 Git 操作。

```markdown
## VBA 过程命名与换行规则

- 过程名过长时允许使用下划线 `_` 分隔。
- 不要连续换两次行（避免出现空白双换行），否则可能导致错误。

```

# VBA 编程严正警告与红线规范

## 🚨 绝对禁止的错误 (反面教材)

严禁写出如下代码，否则会导致 "End If without If" 编译错误：

`If i <= 3 Then: diff1 = val: Else: diff2 = val: End If` (❌ 错误：冒号会将语句判定为单行，导致 End If 孤立)

## ✅ 唯一允许的块状结构

必须严格换行，严禁在一行内使用冒号执行逻辑：

```vba

' 正确写法

If i <= 3 Then

    diff1 = val

Else

    diff2 = val

End If

```

## 🛠️ 核心修改标准

1.**重写机制**：严禁局部替换，必须 `write_file` 全量重写。

2.**编码流程**：UTF-8 写入临时文件 -> PowerShell 转换为 GBK -> 覆盖正式文件。

3.**按钮绑定**：必须在 `ThisWorkbook` 中集中管理，且操作前后必须执行 `.Reset`。

# Excel VBA UTF-8 -> GBK 开发工作流

## 目标

本项目使用两层 VBA 源码：

- `*_utf8.txt`：可读、可编辑、用于 Git 审查的 UTF-8 维护源码。
- `.bas`：通过脚本生成的 GBK + CRLF 文件，用于导入 Excel VBA 编辑器。

禁止手工局部修改生成后的 `.bas` 文件。必须修改对应的 `*_utf8.txt`，然后重新生成 `.bas`。

## 新项目最小启动包

未来新建 Excel VBA 工具时，最少复制：

```text
AGENTS.md
VBA_Export/Modules/vbaSync.bas
```

在 Excel 工作簿中首次手工导入 `vbaSync.bas`，即可使用一键导入和导出功能。

完整桥接工作流建议保留：

```text
AGENTS.md
convert.py
tests/Verify-EncodingBridge.ps1
VBA_Export/Modules/vbaSync_utf8.txt
VBA_Export/Modules/vbaSync.bas
```

## 从最小启动包重建桥接流程

如果新项目初始只有 `AGENTS.md` 和 `vbaSync.bas`：

1. 按 GBK 读取 `vbaSync.bas`，创建：

```text
VBA_Export/Modules/vbaSync_utf8.txt
```

2. 创建 `convert.py`。脚本必须：

```text
按 UTF-8 读取 *_utf8.txt
统一换行为 CRLF
按 GBK 写入生成的 .bas
```

3. 创建只读校验脚本 `tests/Verify-EncodingBridge.ps1`。
4. 每增加一个标准模块，必须同时更新 `convert.py` 和 `Verify-EncodingBridge.ps1` 中的文件映射。
5. 导入 Excel 前，必须执行生成和一致性校验。

## Excel 首次配置

1. 为工作簿启用宏。
2. 打开 `文件 -> 选项 -> 信任中心 -> 信任中心设置 -> 宏设置`。
3. 启用“信任对 VBA 工程对象模型的访问”。
4. 在 VBA 编辑器打开 `工具 -> 引用`。
5. 勾选 `Microsoft Visual Basic for Applications Extensibility 5.3`。

`vbaSync` 基础设施模块有意使用 `VBIDE` 引用。普通业务模块仍应优先使用 `Object` 后期绑定。

## 目录约定

```text
VBA_Export/
  Modules/
    modExample_utf8.txt
    modExample.bas
    vbaSync_utf8.txt
    vbaSync.bas
  Classes/
  Documents/
  Forms/
  backup/
```

标准模块必须维护成对文件：

```text
modExample_utf8.txt -> modExample.bas
```

包含中文的 `.cls` 和 `.frm` 文件也应建立同样的 UTF-8 桥接流程后再修改。

## 新增标准模块

1. 创建 UTF-8 维护源码：

```text
VBA_Export/Modules/modNewFeature_utf8.txt
```

2. 在 `convert.py` 的两个数组中增加输入和输出：

```python
r'VBA_Export\Modules\modNewFeature_utf8.txt'
r'VBA_Export\Modules\modNewFeature.bas'
```

3. 在 `tests/Verify-EncodingBridge.ps1` 中增加文件对。
4. 执行生成和验证：

```powershell
python convert.py
powershell -ExecutionPolicy Bypass -File tests\Verify-EncodingBridge.ps1
```

## 日常开发循环

1. 如果 Excel 内的 VBA 是最新版本，先运行：

```text
vbaSync.Sync_ExportAll
```

2. 将导出的 `.bas` 视为导入快照。把需要保留的变更同步到对应 `*_utf8.txt`。
3. 只编辑 UTF-8 维护源码。
4. 生成可导入的 GBK 模块：

```powershell
python convert.py
```

5. 验证 UTF-8 源码和 GBK 产物一致：

```powershell
powershell -ExecutionPolicy Bypass -File tests\Verify-EncodingBridge.ps1
```

6. 在 Excel 中运行：

```text
vbaSync.Sync_ImportAll
```

7. 在 VBA 编辑器执行 `调试 -> 编译 VBAProject`。
8. 手工测试受影响的工作簿流程。

## 一致性验证说明

`tests/Verify-EncodingBridge.ps1` 是只读脚本：

- 不创建或覆盖 `.bas` 文件。
- 不阻止 `python convert.py` 正常生成文件。
- 将 UTF-8 源码和 GBK 产物解码后，统一换行并逐字比较。
- 如果内容不一致，重新运行 `python convert.py`。

本项目的完整回归命令：

```powershell
python convert.py
powershell -ExecutionPolicy Bypass -File tests\Verify-VbaFix.ps1
```

`Verify-VbaFix.ps1` 会自动调用编码一致性校验。

## vbaSync 模块说明

- `Sync_ExportAll`：导出 VBA 模块到 `VBA_Export`。
- `Sync_ImportAll`：导入前先备份当前工程到 `VBA_Export/backup/<时间戳>`。
- 导入时保留 `vbaSync` 模块本身，并替换其代码。
- 启用日志时，导入导出操作写入 `运行日志` Sheet。
- `vbaSync_utf8.txt` 是同步模块的唯一可编辑维护源码。

## Git 注意事项

- 未经用户明确要求，不执行 Git 操作。
- 提交前确认 UTF-8 维护源码与对应 GBK `.bas` 同时纳入变更。
- 不暂存无关工作簿、备份目录或用户已有修改。
