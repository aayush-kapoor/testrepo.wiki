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