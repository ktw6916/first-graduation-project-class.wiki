
[change.csv](https://github.com/ktw6916/first-graduation-project-class/files/11303372/change.csv)
[change.xlsx](https://github.com/ktw6916/first-graduation-project-class/files/11303373/change.xlsx)


$Excel = New-Object -ComObject Excel.Application
	
$Workbook = $Excel.Workbooks.Open(""C:\test\test1.xlsx"")	


$Worksheet = $Workbook.Sheets.Item(1)	

$OutputFile = ""C:\test\test1.csv""	

$Worksheet.SaveAs($OutputFile	

$Workbook.Close()	



$Excel.Quit()"	

csv파일로 변환하는 코드 	
