--------------------------------------------------Numbering System Ruleset-----------------------------------------

 -> "number_format": "western", // Western numbering system
 Above defines western numbering system but doesn't defines the decimal position

------------------------------------------------------------------------------------------------------------------
     "format": "#,##0.##", //1234567 → 1,234,567

------------------------------------------------------------------------------------------------------------------
      "format": "#,##0.00%",
        // Original Number	Formatted with #,##0.00%
        // 0.1234	12.34%
        // 0.5	50.00%


============================================== MANUAL FOR CONFIG =================================================

Sales Report Excel Config Documentation

This config defines how your Excel sheet looks, including defaults, columns, rows, and cell-level formatting.

1. Sheet
"sheet_name": "Sales Report"


Description: Name of the Excel sheet.

Example:

"sheet_name": "Monthly Revenue"

2. Defaults

Settings applied to all cells unless overridden.

"defaults": {
  "column_width": 15,
  "row_height": 18,
  "font": { "name": "Calibri", "size": 11, "color": "000000" },
  "alignment": { "horizontal": "center", "vertical": "center" },
  "number_format": "western",
  "number_format_rules": { ... }
}


Editable Properties:

Property	Description	
Example
column_width	Default width of all columns	20
row_height	Default row height	25
font	Default font (name, size, color)	{ "name": "Arial", "size": 12, "color": "0000FF" }
alignment	Default cell alignment	{ "horizontal": "left", "vertical": "center" }
number_format	General number style	"western" (thousands separators)
number_format_rules	Specific formatting for negative/positive numbers and percentages	see below
2a. Number Format Rules
"number_format_rules": {
  "negative_numbers": { "format": "#,##0.##", "color": "red", "brackets": true, "max_decimals": 2 },
  "positive_numbers": { "format": "#,##0.##", "color": "black", "max_decimals": 2 },
  "negative_percentages": { "format": "#,##0.00%", "color": "red", "brackets": true, "max_decimals": 2 },
  "positive_percentages": { "format": "#,##0.00%", "color": "black", "max_decimals": 2 }
}


Examples:

Type	Format	Example Input	Output
Negative number	#,##0.##	-1234.5	(1,234.5)
Positive number	#,##0.##	1234.567	1,234.57
Negative %	#,##0.00%	-0.1234	(12.34%)
Positive %	#,##0.00%	0.5	50.00%
3. Columns
"columns": {
  "A": { "width": 25, "font": { "bold": true, "color": "FFFFFF" }, "fill": { "type": "solid", "color": "4CAF50" }, "alignment": "left" },
  "B": { "width": 25, "alignment": "right" }
}


Editable Properties:

width → column width

font → bold, color

fill → background color (type: "solid")

alignment → left, center, right

Example:

"C": { "width": 30, "alignment": "center", "font": { "bold": false, "color": "000000" } }

4. Rows
"rows": {
  "1": { "height": 30, "font": { "bold": true, "color": "FFFFFF" }, "fill": { "type": "solid", "color": "4CAF50" }, "alignment": "center" }
}


Editable Properties:

height → row height

font → row font style

fill → background color

alignment → left, center, right

Example:

"2": { "height": 25, "alignment": "left", "font": { "bold": false, "color": "000000" } }

5. Cells
"cells": {
  "A1": { "value": "Product Name", "alignment": "left" },
  "B2": { "value": 500000, "number_format": "western", "alignment": "center" }
}


Editable Properties:

value → cell content

alignment → left, center, right

number_format → overrides default or rule-based number format

Example:

"C3": { "value": 12345.67, "number_format": "western", "alignment": "right" }

6. How It Works

- Defaults apply to all cells first.

- Columns override defaults for that column.

- Rows override defaults for that row.

- Cells override both column and row settings.

> Number formatting is applied using number_format_rules for negative/positive numbers or percentages.


