# Excel 写入模式（天猫数据采集）

已验证的写入规则，防止旧数据残留和格式失效。

## 转化率百分比格式

**两坑必须同时避免：**

### 坑1：`save()` 在格式设置之后 → 格式改了但没保存

```python
# ❌ 错误
wb.save(EXCEL_PATH)
_apply_cvr_format(ws, row)  # 改了格式但文件已保存，白改

# ✅ 正确
_apply_cvr_format(ws, row)  # 先改格式
wb.save(EXCEL_PATH)          # 再保存
```

### 坑2：百分比字符串直接设格式无效 → 数值 vs 文本

```python
# ❌ 错误：'12.97%' 是字符串，format '0.00%' 对其无效
cell.value = '12.97%'
cell.number_format = '0.00%'  # Excel 仍显示为 12.97%（文本）

# ✅ 正确：先转数值，再设格式
cell.value = float('12.97') / 100  # → 0.1297
cell.number_format = '0.00%'       # Excel 显示为 12.97%
```

**两种输入格式的处理：**

| 来源 | 原始值示例 | 处理方式 |
|------|-----------|---------|
| 生意参谋 | `"42.74%"` | `float('42.74') / 100` → `0.4274` |
| 万相台/品销宝 | `"6.68"` | `float('6.68') / 100` → `0.0668` |
| 人群无投放 | `"-"` | 跳过，不动格子 |

**`_apply_cvr_format` 函数实现（已在 collect.py）：**

```python
import re

def _apply_cvr_format(ws, row):
    """调用时机：wb.save() 之前。"""
    cvr_map = [
        (9,  None),   # I  跳失率（生意参谋，含%）
        (14, None),   # N  支付转化率（生意参谋，含%）
        (20, None),   # T  关键词转化率（万相台，纯数字）
        (26, None),   # Z  货品转化率（万相台，纯数字）
        (32, None),   # AF 人群转化率（万相台，纯数字，可能为"-"）
        (39, None),   # AM 品销宝转化率（纯数字）
    ]
    for col, _ in cvr_map:
        cell = ws.cell(row=row, column=col)
        val = cell.value
        if val is None or val == '-':
            continue
        if isinstance(val, str):
            m = re.match(r'^([\d.]+)%$', val)       # 含%字符串
            if m:
                cell.value = float(m.group(1)) / 100
                cell.number_format = '0.00%'
                continue
            m2 = re.match(r'^([\d.]+)$', val)       # 纯数字字符串
            if m2:
                cell.value = float(m2.group(1)) / 100
                cell.number_format = '0.00%'
```

## 写入条件原则

**避免残留旧数据：用 `is not None` 判断，不要用 `!= "0"`**

```python
# ❌ 错误：真实0值被跳过，采集失败时旧值残留
if px_data.get(key) and px_data[key] != "0":
    ws.cell(row=row, column=col).value = px_data[key]

# ✅ 正确：None=采集出错跳过，"0"=真实0或失败均写入
if px_data:
    val = px_data.get(key)
    if val is not None:
        ws.cell(row=row, column=col).value = val
```

**常见错误模式：**

| 条件 | 真实0值 | 采集失败(None) | 旧数据残留？ |
|------|---------|---------------|------------|
| `!= "0"` | ❌ 跳过 | ✅ 跳过 | ❌ 会残留 |
| `is not None` | ✅ 写入 | ❌ 跳过 | ✅ 不残留 |
