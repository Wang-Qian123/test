# Excel文本筛选工具

这是一个功能强大的Python工具，用于从Excel表格中筛选包含指定文本的行，并将这些行中指定列的数据写入新的Excel文件。

## 功能特点

- ✅ 支持在所有列或指定列中搜索文本
- ✅ 支持区分大小写和不区分大小写搜索
- ✅ 可以提取匹配行中的任意指定列
- ✅ 支持多个工作表
- ✅ 自动创建输出目录
- ✅ 详细的错误信息和进度提示
- ✅ 命令行界面，易于使用和自动化

## 安装依赖

```bash
pip install -r requirements.txt
```

## 基本用法

```bash
python excel_filter.py <输入文件> <输出文件> <搜索文本> --columns <列名1> <列名2> ...
```

### 参数说明

- `输入文件`: 源Excel文件路径
- `输出文件`: 目标Excel文件路径
- `搜索文本`: 要搜索的文本内容
- `--columns`: 要提取的列名（必需参数）
- `--search-column`: 指定搜索的列名（可选，默认在所有列中搜索）
- `--case-sensitive`: 区分大小写搜索（可选）
- `--sheet`: 指定工作表名称（可选）
- `--include-index`: 在输出中包含行索引（可选）

## 使用示例

### 1. 基本搜索
在所有列中搜索"张三"，提取姓名和电话列：
```bash
python excel_filter.py input.xlsx output.xlsx "张三" --columns "姓名" "电话"
```

### 2. 指定列搜索
在"职位"列中搜索"经理"，提取相关信息：
```bash
python excel_filter.py input.xlsx output.xlsx "经理" --columns "姓名" "部门" "薪资" --search-column "职位"
```

### 3. 区分大小写搜索
```bash
python excel_filter.py input.xlsx output.xlsx "Manager" --columns "Name" "Department" --case-sensitive
```

### 4. 指定工作表
```bash
python excel_filter.py input.xlsx output.xlsx "数据" --columns "列1" "列2" --sheet "Sheet2"
```

### 5. 包含行索引
```bash
python excel_filter.py input.xlsx output.xlsx "关键词" --columns "列1" "列2" --include-index
```

## 快速测试

### 1. 创建示例数据
```bash
python create_sample_data.py
```

### 2. 运行示例
```bash
python usage_examples.py
```

这将创建示例数据并运行多个使用示例，帮助您了解工具的各种功能。

## 文件说明

- `excel_filter.py`: 主要的筛选工具脚本
- `create_sample_data.py`: 创建示例Excel数据的脚本
- `usage_examples.py`: 使用示例演示脚本
- `requirements.txt`: Python依赖包列表
- `README.md`: 说明文档

## 错误处理

工具包含完善的错误处理机制：

- 检查输入文件是否存在
- 验证列名是否有效
- 处理编码问题
- 提供详细的错误信息

## 支持的Excel格式

- `.xlsx` (推荐)
- `.xls`
- 支持多个工作表

## 注意事项

1. 确保输入的Excel文件格式正确
2. 列名必须与Excel文件中的列名完全匹配
3. 搜索文本支持正则表达式模式
4. 输出文件会自动创建必要的目录

## 许可证

MIT License