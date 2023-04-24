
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
한글이 깨져서 엑셀로 텍스트/csv데이터 가져오기  한글깨진 csv파일 클릭한후 위에 파일원본을  유니코드 urf-8 클릭한후 로드하시면 됩니다.
