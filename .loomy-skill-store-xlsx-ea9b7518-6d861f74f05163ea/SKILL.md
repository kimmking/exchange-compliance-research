---
name: Excel 表格处理
description: "专业的电子表格处理工具。支持打开、读取、编辑、修复 Excel
  文件（.xlsx、.xlsm、.csv、.tsv），包括添加列、计算公式、格式化、制图、清理数据等。可以从零创建新表格，或在不同表格格式间转换。适用于任何\
  需要处理电子表格文件的场景，包括数据清理、重组、财务建模等。"
license: Proprietary. LICENSE.txt has complete terms
version: "1.0.2"
---

# IMPORTANT: First Steps When This Skill Is Loaded

**Python Command Priority:**
- Always try `python3` first for all Python scripts
- If `python3` fails or is not found, then try `python`
- This applies to ALL Python commands in this skill

**If the user wants to read, analyze, or inspect a spreadsheet file:**
1. Use `python3 scripts/extract_workbook.py <file.xlsx>` to extract workbook structure and data as JSON (fallback: `python`)
2. Then analyze the extracted data

**If the user wants to create a new spreadsheet:**
- Use `openpyxl` library（Loomy 受管 Python 已预装 `openpyxl`，直接 `import` 即可，无需先 `pip install`）

**If the user wants to edit an existing spreadsheet:**
- Use `openpyxl` to load and modify (see Editing existing Excel files section)

# Requirements for Outputs

## All Excel files

### Professional Font
- Use a consistent, professional font (e.g., Arial, Times New Roman) for all deliverables unless otherwise instructed by the user

### Zero Formula Errors
- Every Excel model MUST be delivered with ZERO formula errors (#REF!, #DIV/0!, #VALUE!, #N/A, #NAME?)

### Preserve Existing Templates (when updating templates)
- Study and EXACTLY match existing format, style, and conventions when modifying files
- Never impose standardized formatting on files with established patterns
- Existing template conventions ALWAYS override these guidelines

## Financial models

### Color Coding Standards
Unless otherwise stated by the user or existing template

#### Industry-Standard Color Conventions
- **Blue text (RGB: 0,0,255)**: Hardcoded inputs, and numbers users will change for scenarios
- **Black text (RGB: 0,0,0)**: ALL formulas and calculations
- **Green text (RGB: 0,128,0)**: Links pulling from other worksheets within same workbook
- **Red text (RGB: 255,0,0)**: External links to other files
- **Yellow background (RGB: 255,255,0)**: Key assumptions needing attention or cells that need to be updated

### Number Formatting Standards

#### Required Format Rules
- **Years**: Format as text strings (e.g., "2024" not "2,024")
- **Currency**: Use $#,##0 format; ALWAYS specify units in headers ("Revenue ($mm)")
- **Zeros**: Use number formatting to make all zeros "-", including percentages (e.g., "$#,##0;($#,##0);-")
- **Percentages**: Default to 0.0% format (one decimal)
- **Multiples**: Format as 0.0x for valuation multiples (EV/EBITDA, P/E)
- **Negative numbers**: Use parentheses (123) not minus -123

### Formula Construction Rules

#### Assumptions Placement
- Place ALL assumptions (growth rates, margins, multiples, etc.) in separate assumption cells
- Use cell references instead of hardcoded values in formulas
- Example: Use =B5*(1+$B$6) instead of =B5*1.05

#### Formula Error Prevention
- Verify all cell references are correct
- Check for off-by-one errors in ranges
- Ensure consistent formulas across all projection periods
- Test with edge cases (zero values, negative numbers)
- Verify no unintended circular references

#### Documentation Requirements for Hardcodes
- Comment or in cells beside (if end of table). Format: "Source: [System/Document], [Date], [Specific Reference], [URL if applicable]"
- Examples:
  - "Source: Company 10-K, FY2024, Page 45, Revenue Note, [SEC EDGAR URL]"
  - "Source: Company 10-Q, Q2 2025, Exhibit 99.1, [SEC EDGAR URL]"
  - "Source: Bloomberg Terminal, 8/15/2025, AAPL US Equity"
  - "Source: FactSet, 8/20/2025, Consensus Estimates Screen"

# XLSX creation, editing, and analysis

## Overview

A user may ask you to create, edit, or analyze the contents of an .xlsx file. You have different tools and workflows available for different tasks.

## Important Requirements

**Python workbook inspection**: Use the bundled `scripts/extract_workbook.py` script to inspect workbook structure, sheet data, formulas, and shared strings.

### CRITICAL: Python Script Execution Rules

1. **禁止使用 `python3 -c "..."` 或 `python -c "..."` 内联执行**。所有 Excel 生成/编辑代码必须先写入 `.py` 文件，再用 `python3 <file>.py` 执行。内联长代码极易产生语法错误且难以调试。
2. **执行后必须验证文件存在**。脚本执行完毕后，必须检查目标文件是否实际生成（如 `ls -la <output_path>` 或 `test -f <output_path> && echo OK || echo MISSING`）。只有确认文件存在后才能告知用户"已生成"。
3. **必须检查 stderr 和退出码**。如果脚本执行报错（exit code 非 0 或 stderr 有 Traceback/Error），必须向用户报告错误并修复重试，不得忽略错误直接声称成功。

## Reading and analyzing data

### Workbook inspection with Python
For reading and analyzing workbook contents:

```bash
# Print workbook contents as JSON
python scripts/extract_workbook.py file.xlsx

# Save workbook contents to a JSON file
python scripts/extract_workbook.py file.xlsx workbook.json
```

## Excel File Workflows

## CRITICAL: Use Formulas, Not Hardcoded Values

**Always use Excel formulas instead of calculating values in Python and hardcoding them.** This ensures the spreadsheet remains dynamic and updateable.

### ❌ WRONG - Hardcoding Calculated Values
```python
# Bad: Calculating in Python and hardcoding result
total = df['Sales'].sum()
sheet['B10'] = total  # Hardcodes 5000

# Bad: Computing growth rate in Python
growth = (df.iloc[-1]['Revenue'] - df.iloc[0]['Revenue']) / df.iloc[0]['Revenue']
sheet['C5'] = growth  # Hardcodes 0.15

# Bad: Python calculation for average
avg = sum(values) / len(values)
sheet['D20'] = avg  # Hardcodes 42.5
```

### ✅ CORRECT - Using Excel Formulas
```python
# Good: Let Excel calculate the sum
sheet['B10'] = '=SUM(B2:B9)'

# Good: Growth rate as Excel formula
sheet['C5'] = '=(C4-C2)/C2'

# Good: Average using Excel function
sheet['D20'] = '=AVERAGE(D2:D19)'
```

This applies to ALL calculations - totals, percentages, ratios, differences, etc. The spreadsheet should be able to recalculate when source data changes.

## Common Workflow
1. **已有文件先读取**：编辑现有表时用 `python3 scripts/extract_workbook.py file.xlsx`；新建表直接进入第 2 步。
2. **一次写完整脚本并自检**：将生成/编辑代码写入 `.py` 文件（禁止 `python -c` 内联），在脚本末尾顺带检查输出文件非空、Sheet 完整及公式引用语法，**不要拆成多轮先试探 2–3 个单元格再重来**。
3. **运行脚本**：`python3 <script>.py`（检查退出码和 stderr）。
4. **轻量公式重算与定点修复**：
   - 如本机有 LibreOffice，运行 **1 次** `python3 scripts/recalc.py <excel_file> 30` 扫描公式错误；
   - 仅针对 `error_summary` 中的真实错误单元格（`#REF!` / `#DIV/0!` / `#VALUE!` / `#NAME?` / `#N/A`）定点修复，修复后最多再重算 1 次确认 0 错误即交付；
   - 若本机无 LibreOffice（尤其是 Windows 环境），**不要反复探测或折腾本机 Excel COM / 逐格全表回读**，直接用 Python 核对关键汇总数值和跨表公式引用无误即可交付。

### Creating new Excel files

```python
# Using openpyxl for formulas and formatting
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

wb = Workbook()
sheet = wb.active

# Add data
sheet['A1'] = 'Hello'
sheet['B1'] = 'World'
sheet.append(['Row', 'of', 'data'])

# Add formula
sheet['B2'] = '=SUM(A1:A10)'

# Formatting
sheet['A1'].font = Font(bold=True, color='FF0000')
sheet['A1'].fill = PatternFill('solid', start_color='FFFF00')
sheet['A1'].alignment = Alignment(horizontal='center')

# Column width
sheet.column_dimensions['A'].width = 20

wb.save('output.xlsx')
```

### Editing existing Excel files

```python
# Using openpyxl to preserve formulas and formatting
from openpyxl import load_workbook

# Load existing file
wb = load_workbook('existing.xlsx')
sheet = wb.active  # or wb['SheetName'] for specific sheet

# Working with multiple sheets
for sheet_name in wb.sheetnames:
    sheet = wb[sheet_name]
    print(f"Sheet: {sheet_name}")

# Modify cells
sheet['A1'] = 'New Value'
sheet.insert_rows(2)  # Insert row at position 2
sheet.delete_cols(3)  # Delete column 3

# Add new sheet
new_sheet = wb.create_sheet('NewSheet')
new_sheet['A1'] = 'Data'

wb.save('modified.xlsx')
```

## Recalculating formulas

Excel files created or modified by openpyxl contain formulas as strings but not calculated values. Use the provided `scripts/recalc.py` script to recalculate formulas:

```bash
python scripts/recalc.py <excel_file> [timeout_seconds]
```

Example:
```bash
python scripts/recalc.py output.xlsx 30
```

The script:
- Automatically sets up LibreOffice macro on first run
- Recalculates all formulas in all sheets
- Scans ALL cells for Excel errors (#REF!, #DIV/0!, etc.)
- Returns JSON with detailed error locations and counts
- Works on both Linux and macOS

## Formula Verification Checklist

编写公式时一次性规避常见错误，无需分多轮试探：
- **跨表引用与行列偏移**：跨表用统一助手生成引用（如 `'Sheet 1'!B5`），确认 1-based 行号与列字母一致；
- **除零与空值**：分母可能为 0 时使用 `IFERROR(..., 0)` 或 `IF(denom=0, 0, ...)`；
- **无错误即交付**：`recalc.py` 返回 `total_errors: 0`（或无 LibreOffice 时 Python 校验关键公式和汇总数一致）即直接交付，不为非错误格式细节反复重写整份脚本。

### Interpreting scripts/recalc.py Output
The script returns JSON with error details:
```json
{
  "status": "success",           // or "errors_found"
  "total_errors": 0,              // Total error count
  "total_formulas": 42,           // Number of formulas in file
  "error_summary": {              // Only present if errors found
    "#REF!": {
      "count": 2,
      "locations": ["Sheet1!B5", "Sheet1!C10"]
    }
  }
}
```

## Best Practices

### Library Selection
- **pandas**: Best for data analysis, bulk operations, and simple data export
- **openpyxl**: Best for complex formatting, formulas, and Excel-specific features

### Working with openpyxl
- Cell indices are 1-based (row=1, column=1 refers to cell A1)
- Use `data_only=True` to read calculated values: `load_workbook('file.xlsx', data_only=True)`
- **Warning**: If opened with `data_only=True` and saved, formulas are replaced with values and permanently lost
- For large files: Use `read_only=True` for reading or `write_only=True` for writing
- Formulas are preserved but not evaluated - use scripts/recalc.py to update values

### Working with pandas
- Specify data types to avoid inference issues: `pd.read_excel('file.xlsx', dtype={'id': str})`
- For large files, read specific columns: `pd.read_excel('file.xlsx', usecols=['A', 'C', 'E'])`
- Handle dates properly: `pd.read_excel('file.xlsx', parse_dates=['date_column'])`

## Code Style Guidelines
**IMPORTANT**: When generating Python code for Excel operations:
- Write minimal, concise Python code without unnecessary comments
- Avoid verbose variable names and redundant operations
- Avoid unnecessary print statements

**For Excel files themselves**:
- Add comments to cells with complex formulas or important assumptions
- Document data sources for hardcoded values
- Include notes for key calculations and model sections
