# Code Overview

We'll be deep diving into the functions defined in the code as well as the variables that are defined in each function. 

Each function will have it's own table of variables defined in it along with it's data type and usecase. This will help the users understand all the different modules of the code.

## 1. def _convert_range_to_cells(range_str)_

* Function to convert a range of cells `range_str` to a list of the individual cells contained in the range.

#### Sample Input 1: "A1:C3"
#### Sample Output 1: ['A1','A2','A3','B1','B2','B3','C1','C2','C3']


### <ins>Variables</ins>

<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip.htm">
<link rel=File-List
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip_filelist.xml">
<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:.75in .7in .75in .7in;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;}
tr
	{mso-height-source:auto;}
col
	{mso-width-source:auto;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:12.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:Calibri, sans-serif;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl65
	{color:black;
	font-size:11.0pt;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
.xl66
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
-->
</head>
<body link="#0563C1" vlink="#954F72">


Variable | Type | Remarks | Definition
-- | -- | -- | --
`range_str` | string | | the input string which is to be converted to a range list
`start` | string | | stores the cell from which the range will start
`end` | string | | stores the cell on which the range will end
`start_col` | string | | stores the column name from which the range will start
`start_row` | string | | stores the row number from which the range will start
`end_col` | string | | stores the column name on which the range will end
`end_row` | string | | stores the row number on which the range will end
`cols` | list | | stores all the column names (just the column name) in the specified range 
`current_col` | string | | pointer string to the current column in the iteration 
`rows` | list | | stores all the row numbers in the specified range 
`cells` | list | | stores the the combination of `cols` and `rows` in a list format which will be the resulting cells in our range 

</body>
</html>


## 2. def _increment_column(col)_

* Function to increment the current column to its appropriate following column in the order that Excel uses. 

* Runs recursively.

#### Sample Input 1: "D"
#### Sample Output 1: "E"

#### Sample Input 2: "AB"
#### Sample Output 2: "AC"

#### Sample Input 3: "AAZ"
#### Sample Output 3: "ABA"

### <ins>Variables</ins>

<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip.htm">
<link rel=File-List
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip_filelist.xml">
<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:.75in .7in .75in .7in;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;}
tr
	{mso-height-source:auto;}
col
	{mso-width-source:auto;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:12.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:Calibri, sans-serif;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl65
	{color:black;
	font-size:11.0pt;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
.xl66
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
-->
</head>
<body link="#0563C1" vlink="#954F72">


Variable | Type | Remarks | Definition
-- | -- | -- | --
`col` | string | | the current column name of which the following column is to be found
`last_char` | string | | stores the last character of `col` if it's length is more than 1; checks if that character is 'Z' or not to increment column accordingly

</body>
</html>



## 3. def _is_cell(input_str)_

* Function to check if the input string is of the form of a single cell in Excel. 


#### Sample Input 1: "B2"
#### Sample Output 1: True

#### Sample Input 2: "B2:G4"
#### Sample Output 2: False


### <ins>Variables</ins>

<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip.htm">
<link rel=File-List
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip_filelist.xml">
<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:.75in .7in .75in .7in;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;}
tr
	{mso-height-source:auto;}
col
	{mso-width-source:auto;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:12.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:Calibri, sans-serif;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl65
	{color:black;
	font-size:11.0pt;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
.xl66
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
-->
</head>
<body link="#0563C1" vlink="#954F72">


Variable | Type | Remarks | Definition
-- | -- | -- | --
`input_str` | string | | input string which is to be checked if it is a single cell or a range
`cell_pattern` | string | | stores the regex pattern which will help us identify if `input_str` is a cell or a range

</body>
</html>



## 4. def _is_range(input_str)_

* Function to check if the input string is of the form of a range in Excel. 


#### Sample Input 1: "B2"
#### Sample Output 1: False

#### Sample Input 2: "B2:G4"
#### Sample Output 2: True


### <ins>Variables</ins>

<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip.htm">
<link rel=File-List
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip_filelist.xml">
<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:.75in .7in .75in .7in;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;}
tr
	{mso-height-source:auto;}
col
	{mso-width-source:auto;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:12.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:Calibri, sans-serif;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl65
	{color:black;
	font-size:11.0pt;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
.xl66
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
-->
</head>
<body link="#0563C1" vlink="#954F72">


Variable | Type | Remarks | Definition
-- | -- | -- | --
`input_str` | string | | input string which is to be checked if it is a single cell or a range
`cell_pattern` | string | | stores the regex pattern which will help us identify if `input_str` is a cell or a range

</body>
</html>


## 5. def _excel_backtrack(cell2)_

* Function to trace and backtrack the `cell2` back to the various individual formulas it contains and replaces its current formula with a more convulated one


#### Sample Input 1: NULL
#### Sample Output 1: NULL


### <ins>Variables</ins>

<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip.htm">
<link rel=File-List
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip_filelist.xml">
<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:.75in .7in .75in .7in;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;}
tr
	{mso-height-source:auto;}
col
	{mso-width-source:auto;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:12.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:Calibri, sans-serif;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl65
	{color:black;
	font-size:11.0pt;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
.xl66
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
-->
</head>
<body link="#0563C1" vlink="#954F72">


Variable | Type | Remarks | Definition
-- | -- | -- | --
`cell2` | xlwings range | | stores the range reference of the cell in Excel of which we want to backtrack the formulas
`formula` | string | | reads the formula that `cell2` will have in Excel
`function_pattern` | string | | a regex string which will help identify any Excel functions in `formula`
`range_pattern` | string | | a regex string which will help identify all the Excel ranges in `formula`
`function_name` | string | | reads just the function name in `formula`
`args` | list | | stores ALL the arguments i.e. the cell ranges of `formula` in `cell2`
`func_args` | list | | stores only the arguments i.e the cell ranges of the function which correspond to `function_name`
`norm_args` | list | | stores only the arguments i.e the cell ranges of the function which DO NOT correspond to `function_name`
`temp` | list | | stores ALL the arguments i.e. the cell ranges of `formula` in `cell2` after being converted to individual cells
`t1` | list | | stores only the arguments i.e the cell ranges of the function which correspond to `function_name` after being converted to individual cells
`t2` | list | | stores only the arguments i.e the cell ranges of the function which DO NOT correspond to `function_name` after being converted to individual cells
`args_final` | list | | correctly formatted `args`
`final_func_args` | list | | correctly formatted `func_args`
`final_norm_args` | list | | correctly formatted `norm_args`
`args2` | list | | stores xlwings ranges for all nested cells that exist in `args_final`
`funtion_args` | list | | stores xlwings ranges for all nested cells that exist in `final_func_args`
`normal_args` | list | | stores xlwings ranges for all nested cells that exist in `final_norm_args`
`function_args_formulas` | list | | stores the formula for each individual range found in `funtion_args`
`normal_args_formulas` | list | | stores the formula for each individual range found in `normal_args`
`updated_formula` | string | | stores the new formula with replaced arguments that will be pasted into `cell2`

</body>
</html>



## 6. def _find_parens(s)_

* Function to tell us the opening and closing position of all the brackets in the string `s`, else throws an error; returns a dictionary.


#### Sample Input 1: "((A(CCC)D)BB)"
#### Sample Output 1: {3: 7, 1: 9, 0: 12}


### <ins>Variables</ins>

<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip.htm">
<link rel=File-List
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip_filelist.xml">
<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:.75in .7in .75in .7in;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;}
tr
	{mso-height-source:auto;}
col
	{mso-width-source:auto;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:12.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:Calibri, sans-serif;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl65
	{color:black;
	font-size:11.0pt;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
.xl66
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
-->
</head>
<body link="#0563C1" vlink="#954F72">


Variable | Type | Remarks | Definition
-- | -- | -- | --
`s` | string | | input string
`toret` | dictionary | | tells us the starting and ending postion of each bracket encountered in the string `s`
`pstack` | list | | a stack list which keeps a track if a bracket is left opened or closed

</body>
</html>


## 7. def _bracket_adder(brackets, formulas)_ 

* Function to add brackets "[]" to our string so that the 'eval' function can properly be called in python


#### Sample Input 1: "SUM(A1,B1,C1)"
#### Sample Output 1: "SUM([A1,B1,C1])"


### <ins>Variables</ins>

<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip.htm">
<link rel=File-List
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip_filelist.xml">
<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:.75in .7in .75in .7in;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;}
tr
	{mso-height-source:auto;}
col
	{mso-width-source:auto;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:12.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:Calibri, sans-serif;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl65
	{color:black;
	font-size:11.0pt;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
.xl66
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
-->
</head>
<body link="#0563C1" vlink="#954F72">


Variable | Type | Remarks | Definition
-- | -- | -- | --
`brackets` | dictionary | | the output of function `find_parens` when we pass `formula` to it
`temp` | list | | a list of all character positions in `formula` where a bracket ends

</body>
</html>



## 8. def _find_indices(list_to_check, item_to_find)_ 

* Function to find the indices of the `item_to_find` from `list_to_check`; returns a list with all the occurences


#### Sample Input 1: (["SUM","(A1,B1,C1)"], "SUM")
#### Sample Output 1: [0]


### <ins>Variables</ins>

<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip.htm">
<link rel=File-List
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip_filelist.xml">
<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:.75in .7in .75in .7in;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;}
tr
	{mso-height-source:auto;}
col
	{mso-width-source:auto;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:12.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:Calibri, sans-serif;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl65
	{color:black;
	font-size:11.0pt;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
.xl66
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
-->
</head>
<body link="#0563C1" vlink="#954F72">


Variable | Type | Remarks | Definition
-- | -- | -- | --
`indices` | list | | a list with all the index positions of `item_to_find`

</body>
</html>

## 9. def _subtract_cell_row(cell_address)_ 

* Function to point to the cell in the row just above the `cell_address`


#### Sample Input 1: "B4"
#### Sample Output 1: "B3"


### <ins>Variables</ins>

<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip.htm">
<link rel=File-List
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip_filelist.xml">
<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:.75in .7in .75in .7in;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;}
tr
	{mso-height-source:auto;}
col
	{mso-width-source:auto;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:12.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:Calibri, sans-serif;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl65
	{color:black;
	font-size:11.0pt;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
.xl66
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
-->
</head>
<body link="#0563C1" vlink="#954F72">


Variable | Type | Remarks | Definition
-- | -- | -- | --
`cell_address` | string | | input string
`column` | string | | divides the `cell_address` to store just the column name in it  
`row` | string | | divides the `cell_address` to store just the row number in it  
`new_row` | int | | stores the changed/reduced value of `row`
`new_cell_address` | string | | stores the changed address after reducing the row

</body>
</html>



## 10. def _shift_column(cell_address)_ 

* Function to point to the cell in the column just after the `cell_address`


#### Sample Input 1: "B4"
#### Sample Output 1: "B3"


### <ins>Variables</ins>

<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip.htm">
<link rel=File-List
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip_filelist.xml">
<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:.75in .7in .75in .7in;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;}
tr
	{mso-height-source:auto;}
col
	{mso-width-source:auto;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:12.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:Calibri, sans-serif;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl65
	{color:black;
	font-size:11.0pt;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
.xl66
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
-->
</head>
<body link="#0563C1" vlink="#954F72">


Variable | Type | Remarks | Definition
-- | -- | -- | --
`cell_address` | string | | input string
`column` | string | | divides the `cell_address` to store just the column name in it  
`col_num` | int | | stores the integer equivalent of `column` so that it can be incremented accordingly  
`new_col_num` | int | | stores the incremented value of `col_num` to point to the next column  
`new_column` | string | | stores the incremented value of `col_num` to point to the next column in string format
`new_cell_address` | string | | changed `cell_address` with column adjusted to the next consequent column

</body>
</html>



## 11. def _constraint_func(formula, variable_cells, variables)_ 

* Function to set our constraints in Gurobi compliant format


### <ins>Variables</ins>

<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip.htm">
<link rel=File-List
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip_filelist.xml">
<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:.75in .7in .75in .7in;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;}
tr
	{mso-height-source:auto;}
col
	{mso-width-source:auto;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:12.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:Calibri, sans-serif;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl65
	{color:black;
	font-size:11.0pt;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
.xl66
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
-->
</head>
<body link="#0563C1" vlink="#954F72">


Variable | Type | Remarks | Definition
-- | -- | -- | --
`cell_address` | string | | input string

</body>
</html>
