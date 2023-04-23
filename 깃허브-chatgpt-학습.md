
[change.csv](https://github.com/ktw6916/first-graduation-project-class/files/11303372/change.csv)
[change.xlsx](https://github.com/ktw6916/first-graduation-project-class/files/11303373/change.xlsx)


<html xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:///C:/Users/ty771/AppData/Local/Temp/msohtmlclip1/01/clip.htm">
<link rel=File-List
href="file:///C:/Users/ty771/AppData/Local/Temp/msohtmlclip1/01/clip_filelist.xml">
<style>
<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:.75in .7in .75in .7in;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;}
tr
	{mso-height-source:auto;
	mso-ruby-visibility:none;}
col
	{mso-width-source:auto;
	mso-ruby-visibility:none;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:11.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:"맑은 고딕", sans-serif;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:middle;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
ruby
	{ruby-align:left;}
rt
	{color:windowtext;
	font-size:8.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:"맑은 고딕", sans-serif;
	mso-font-charset:0;
	mso-char-type:none;
	display:none;}
-->
</style>
</head>

<body link="#0563C1" vlink="#954F72">



  |  
-- | --
$Excel   = New-Object -ComObject Excel.Application |  
  |  
  |  
$Workbook =   $Excel.Workbooks.Open(""C:\test\test1.xlsx"") |  
  |  
  |  
$Worksheet   = $Workbook.Sheets.Item(1) |  
  |  
  |  
$OutputFile =   ""C:\test\test1.csv"" |  
  |  
  |  
$Worksheet.SaveAs($OutputFile | 6)
  |  
  |  
$Workbook.Close() |  
  |  
  |  
$Excel.Quit()" |  
csv파일로 변환하는 코드 |  



</body>

</html>

