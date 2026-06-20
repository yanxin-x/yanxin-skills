# yanxin-easy-3-line-table

三线表 Word 生成器 — 让 Agent 稳定输出符合 GB/T 7713.1 规范的三线表。

## 触发词

三线表、Word表格、学术表格、make_table

## 依赖

```bash
pip install python-docx
```

## 用法

```python
from threelines import make_table

make_table(
    data=[[1, 85.6, "野生型"], [2, 92.3, "突变体"]],
    headers=["编号", "存活率%", "品系"],
    caption="表1 不同品系存活率比较",
    num_format={1: ".1f"},
    footer_note="注：每组 n=30。",
    output_path="三线表.docx",
)
```

## 参数

| 参数 | 类型 | 说明 |
|------|------|------|
| `data` | `list[list]` / `list[dict]` | 表格数据 |
| `headers` | `list[str]` | 列名；dict 数据时自动提取 |
| `caption` | `str` | 表题（居中加粗） |
| `footer_note` | `str` | 表注（左对齐小字） |
| `num_format` | `dict[int,str]` | 数值格式，如 `{1: ".2f"}` |
| `output_path` | `str` | 保存路径，默认 `三线表.docx` |

## 输出效果

- A4 页面，Times New Roman + 宋体 10.5pt
- 粗顶线(2pt) → 细栏目线(0.5pt) → 粗底线(2pt)
- 无竖线，无数据行间横线
- 全部居中，表头不加粗
- 表注小字左对齐