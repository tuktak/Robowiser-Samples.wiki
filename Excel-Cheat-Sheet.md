## 시작하기 앞서
아래 코드들을 사용하기전에 cs 파일의 최 상단에 아래 namespace들이 포함되어있는 지 확인하세요.
```cs
using Microsoft.Office.Interop.Excel;
using Robowiser;
using Robowiser.Extensions;
```

## 샘플
### Excel Application 관련
```cs
//Excel 열기는 Excel.으로 시작되는 메소드를 사용하면 바로 열리게됩니다.

//Excel 닫기
Excel.CloseExcel();

//여러 프로세스가 실행중일 때 전체 Excel 닫기
API.Process.Close("excel");

//다른 interop 메소드를 사용하기 위해 엑셀 앱에 접근할 때(보통은 필요하지 않습니다.
Application excel = Excel.App;
```

### Workbook 관련
```cs

//새 워크북 생성
Workbook wb_new = Excel.NewWorkbook();

//엑셀 열기
Workbook wb1 = Excel.OpenWorkbook("[Full File Path -전체 접근 경로(확장자 포함)]");

//기존에 열려있는 엑셀 파일 찾기
Workbook wb2 = Excel.FindOpenedWorkbook("[Full File Path - 전체 접근 경로(확장자 포함)]");


//워크북 저장
wb1.Save();

//다른이름으로 저장
wb_new.SaveAs("[Full File Path]");

//열려있는 엑셀 파일 닫기 
Excel.CloseWorkbook(wb1);
```

### Worksheet 관련
```cs
//문서의 워크시트 선택(workbook은 Workbook instance입니다).
Worksheet worksheet = Excel.GetWorksheet(workbook, 1); //항상 1부터 시작합니다.
worksheet = Excel.GetWorksheet(workbook, "Sheet1"); //시트 이름을 지정할 수도 있습니다.

//새로운 워크시트 만들기
worksheet = Excel.NewWorksheet(workbook, "new-sheet-name(optional)");

//워크시트 삭제
Excel.DeleteWorksheet(worksheet);
```

### 1afw
[[https://s.pstatic.net/static/www/mobile/edit/2020/0806/cropImg_196x196_38648209497461847.png]]
![range](https://s.pstatic.net/static/www/mobile/edit/2020/0806/cropImg_196x196_38648209497461847.png)