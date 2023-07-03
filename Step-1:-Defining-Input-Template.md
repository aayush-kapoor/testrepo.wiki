
## Sheet maricoSolver

This sheet is the master sheet. It contains 2 buttons, which when clicked will allow you to select the parameters of your choice and solve the problem accordingly.

<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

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
.xl63
	{white-space:normal;}
.xl64
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	text-align:left;
	border:.5pt solid windowtext;
	white-space:normal;}
.xl65
	{color:black;
	font-size:11.0pt;
	text-align:left;
	border:.5pt solid windowtext;
	white-space:normal;}
.xl66
	{font-size:11.0pt;
	text-align:left;
	border:.5pt solid windowtext;
	white-space:normal;}
.xl67
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	mso-number-format:"\#\,\#\#0";
	text-align:left;
	border:.5pt solid windowtext;
	white-space:normal;}
.xl68
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	mso-number-format:"\#\,\#\#0";
	border:.5pt solid windowtext;
	white-space:normal;}
.xl69
	{color:black;
	font-size:11.0pt;
	mso-number-format:"\#\,\#\#0";
	border:.5pt solid windowtext;
	white-space:normal;}
.xl70
	{font-size:11.0pt;
	mso-number-format:"\#\,\#\#0";
	border:.5pt solid windowtext;
	white-space:normal;}
.xl71
	{color:black;
	font-size:11.0pt;
	mso-number-format:"\#\,\#\#0";
	border:.5pt solid windowtext;
	white-space:normal;}
.xl72
	{border:.5pt solid windowtext;
	white-space:normal;}
.xl73
	{color:black;
	font-size:11.0pt;
	mso-number-format:"Short Date";
	text-align:center;
	border:.5pt solid windowtext;
	white-space:normal;}
.xl74
	{color:black;
	font-size:11.0pt;
	mso-number-format:"\#\,\#\#0";
	text-align:center;
	border:.5pt solid windowtext;
	white-space:normal;}
.xl75
	{font-family:Calibri;
	mso-generic-font-family:auto;
	mso-font-charset:0;
	border:.5pt solid windowtext;
	white-space:normal;}
.xl76
	{mso-number-format:"\#\,\#\#0";
	text-align:center;
	border:.5pt solid windowtext;
	white-space:normal;}
-->
</head>

<body link="#0563C1" vlink="#954F72">


Button | Function  
-- | -- 
Select Parameters | Opens a dialogbox which will allow you to choose variables, set constraints along with the objective cell
Solve | Runs the python code; solves the problem with the given constraints and replaces the values in the excel sheet

</body>
</html>

![](https://github.com/aayush-kapoor/python_excel_solver/blob/main/images/solver-sheet.png)




## Dialogbox Solver
This is the dialogbox the user will see on clicking the 'Select Parameters' button. Let's dive into how the input will be taken in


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

<img src="https://github.com/aayush-kapoor/python_excel_solver/blob/main/images/solver-box-unfilled.png" width="700" height="700">


Button / Field | Function
-- | --
Select objective cell | Allows the user to select one particular cell which will be their objective cell
Maximize | This will maximize the objective cell selected subject to constraints defined by the user
Minimize | This will minimize the objective cell selected subject to constraints defined by the user
Select changing variable cells | Allows the user to select one cell or a range of cells that will change subject to constraints
Method of solving | A dropdown that will display the list of algorithms the user can choose. NOTE: 'Non-Linear' method should only be selected when the problem is considered to be a quadratic or non-linear in nature
Constraints | Displays all the constraints defined by the user
Add Constraints | Opens another dialogbox/popup that will prompt the user to set the constraints

![](https://github.com/aayush-kapoor/python_excel_solver/blob/main/images/add-constr-popup.png)

Button / Field | Function
-- | --
Delete Constraints | Deletes the selected constraint from the list of constraints displayed
Reset All | Resets all the fields to go back to NULL so that user can input new constraints
Cancel | Discards all the input and closes the dialogbox
Submit | Stores all the selected input from the user

</body>

</html>