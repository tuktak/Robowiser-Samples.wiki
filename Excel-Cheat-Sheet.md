## 시작하기 앞서
아래 코드들을 사용하기전에 cs 파일의 최 상단에 아래 namespace들이 포함되어있는 지 확인하세요.
```cs
using Microsoft.Office.Interop.Excel;
using Robowiser;
using Robowiser.Extensions;
```

## App.config 설정
Excel은 프로젝트 내 App.config에 아래의 항목들로 설정 가능합니다.

App.config에 아래의 항목들이 설정되어 있지 않더라도, 해당 값을 기본 값으로 가집니다.
```xml
    <!-- 최소 너비 -->
    <add key="ExcelWindowMinimumWidth" value="800" />
    <!-- 최소 높이 -->
    <add key="ExcelWindowMinimumHeight" value="600" />
    <!-- 창 최대화 여부 -->
    <add key="ExcelWindowMaximize" value="true" />
```

## 샘플
### Excel Application 관련
```cs
//Excel 열기는 Excel.으로 시작되는 메소드를 사용하면 바로 열리게됩니다.

//Excel 닫기
Excel.CloseExcel();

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
if (wb2 == null)
{ // 열린 것이 없으면 새로 열기
    wb2 = Excel.OpenWorkbook("[Full File Path - 전체 접근 경로(확장자 포함)]");
}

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

### 범위 예제
워크북은 wb변수에 인스턴스를 가지고 있고, 시트명은 Sheet1이라고 가정.

![범위 예제](/tuktak/Robowiser-Samples/blob/master/images/cell%20example1.png?raw=true)

```cs
Worksheet ws = Excel.GetWorksheet(wb, "Sheet1");

//범위 선택 1 - B3:H14
Range range = ws.Range["B3", "H14"];

//범위 선택 2 - B3:H14
range = ws.Range["B3:H14"];

//범위 선택 3 - B3:H14 
//GetCell - 인덱스로 셀을 선택합니다. 항상 1부터 시작합니다.          
range = ws.Range[ws.GetCell(3, 2), ws.GetCell(14, 8)];  

// 사용중인 범위 확인
API.LogDebug(ws.UsedRange.Address); // $B$3:$H$14
API.LogDebug(ws.UsedRange.Address[false, false]); // B3:H14
API.LogDebug(ws.UsedRange.Address[RowAbsolute:false, ColumnAbsolute:false]); // B3:H14
API.LogDebug(ws.UsedRange.Columns.Count.ToString());// 7 <- 8이 아님을 주의. A열이 비워져있으므로 7

//사용중인 가장 마지막셀 접근
API.LogDebug(Excel.GetLastCell(ws).Address); // $H$14
API.LogDebug(Excel.GetLastCell(ws).Row.ToString());// 14
API.LogDebug(Excel.GetLastCell(ws).Column.ToString());// 8
API.LogDebug(Excel.GetLastCell(ws).Value2.ToString());// 1000011


//값 확인
API.LogDebug(ws.Range["B3"].Value2?.ToString()); // 1 

//선택 영역 값 확인
if (range.Value2.GetType() == typeof(Object[,]))
{
    Object[,] values = range.Value2; //Object형의 2차원 배열로 되어있음.
    API.LogDebug(values.GetLength(0).ToString()); //행수 -> 12 출력
    API.LogDebug(values.GetLength(1).ToString()); //열수 -> 7 출력

    // 아래 foreach 구문은....
    // 3행(선택영역 첫번째행) 첫번째 열부터, 3행(첫번째행) 마지막열 출력
    //...
    // 14행(선택영역 마지막행) 첫번째 열부터 , 14행(마지막행) 마지막열 출력
    // 1
    // 10
    // ...
    // 100011
    // 1000011
    foreach (var item in values)
    {
        API.LogDebug(item?.ToString()); 
    }
}
```
### 복사 & 붙여넣기
```cs
//영역 복사 Range[from].Copy(Range[to])
range.Copy(worksheet.Range["a3"]);
//필터된 영역을 복사합니다. 
Excel.GetFilteredRange(/*from*/worksheet).Copy(/* to */worksheet.Range["a1"]);

//또는 아래와 같이 영역 복사만 한 후
range.Copy();

//pasteSpecial로 붙여넣을 수 있습니다.
worksheet.Range["z1"].PasteSpecial();

//값만 붙여넣기.
Excel.PasteAsValue(worksheet.Range["z1"]);
//값만 붙여넣기 2
worksheet.Range["z1"].PasteSpecial(XlPasteType.xlPasteValues);
//서식만 붙여넣기
worksheet.Range["z1"].PasteSpecial(XlPasteType.xlPasteFormats);
//수식만 붙여넣기
worksheet.Range["z1"].PasteSpecial(XlPasteType.xlPasteFormulas);
//행/열 바꿔 붙여넣기
worksheet.Range["z3"].PasteSpecial(Transpose: true);
```

### 셀에 값 입력 및 삭제
```cs
//특정 셀에 값 입력하기
worksheet.Range["A3"].Value2 = "test1";
worksheet.GetCell(2, 1).Value2 = "test1"; //a2에 test1 입력

//10행 전체 삭제 후 당김(아래 11행을 10행으로)
worksheet.Range["a10"].EntireRow.Delete();
//b열 전체 삭제 후 당김(C열을 B열로..)
worksheet.Range["b1"].EntireColumn.Delete();

//주의 아래와 같이 특정 영역 삭제후 당김
//(마찬가지로 당겨져 올라가니 되도록 아래와 같은 형태로는 되도록 사용하지 마세요)
//worksheet.Range["b2:i3"].Delete();
//특정 영역 값 삭제
worksheet.Range["a7:i9"].Value2 = null;
```

### 오토 필터
```cs
//오토 필터를 설정합니다.
Excel.AddAutoFilter(worksheet);

//C 칼럼에 값이 5인 항목만 필터링 합니다.
Excel.SetAutoFilter(worksheet, 3, "5");

//필터를 리셋합니다.
Excel.ResetAutoFilter(worksheet);

//D 칼럼에 2가 아닌 항목만 필터링합니다.
Excel.SetAutoFilter(worksheet, 4, "<>2");
//C 칼럼인 2,3,4,5,6,8중 하나인 항목만 필터링합니다.
//주의: D를 리셋하지 않았으므로, C,D 모두 필터가 걸려있는 상태입니다.
Excel.SetAutoFilter(worksheet, 3, new string[] { "2", "3", "4", "5", "6", "8" });

//새로운 시트를 만들어서, 필터링된 전체 항목을 복사합니다.
Worksheet ws2 = Excel.NewWorksheet(workbook, "sheet2");
//필터된 영역을 복사합니다.
Excel.GetFilteredRange(worksheet).Copy(ws2.Range["a1"]);

//오토필터를 삭제합니다.
Excel.RemoveAutoFilter(worksheet);
```

### 자동 열 높이 맞춤
```cs
//워크 시트 전체
Excel.AutoFit(worksheet);
//특정 영역(영역이 속한 열 모두)
Excel.AutoFit(range);
```

### 기타
```cs
//배경색 가져오기
var color = Excel.GetBackgroundColorARGB(worksheet.Range["b3"]);
API.LogDebug($"color: {color.R} {color.G} {color.B} {color.A}");
```