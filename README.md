# PrintNameCard

使用python快捷生成可供打印的双面姓名牌

## 功能特性

- 替换 `.docx` 模板中的 `{{name}}` 占位符
- 支持从以下方式获取姓名列表：
    - Excel 文件（`.xlsx`）
    - 命令行指定单个姓名
    - 命令行指定多个姓名
- 以姓名命名输出文档

## 安装

1. 克隆仓库：

   ```powershell
   git clone https://github.com/xihan123/PrintNameCard
   cd PrintNameCard
   ```

2. （可选）创建并激活虚拟环境：

   ```powershell
   ```powershell
   python -m venv venv
   .\venv\Scripts\Activate.ps1
   ```

3. 安装依赖：

   ```powershell
   ```powershell
   pip install -r requirements.txt
   ```

## 使用方法

将带有 `{{name}}` 占位符的 `template.docx` 放在项目目录下，然后运行脚本。

### 从 Excel 导入

```powershell
python main.py -t template.docx -e names.xlsx -o output
```

### 命令行指定单个姓名

```powershell
python main.py -n 张三 -o output
```

### 命令行指定多个姓名

```powershell
python main.py -n 张三 李四 王五 -o output
```

生成的文档将保存到 `output` 目录（默认：`output`）。

## Excel 文件格式

Excel 文件第一列应包含姓名，可带可不带表头。示例如下：

| name |
|------|
| 张三   |
| 李四   |
| 王五   |

---
