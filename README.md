# FPSpreadsheet 화면용
> 아띠 스튜디오 패키지로 만든 FPSpreadsheet의 화면용 표와 차트. 엑셀 없이 엑셀 파일을 앱 안에서 보고 고칩니다

xlsx, xls, ods, csv 파일을 열어 셀의 글꼴, 색, 테두리, 병합, 숫자 서식을 그대로 보여 주고 고칠 수 있게 합니다. 시트 탭, 셀 주소와 수식 칸, 서식을 바꾸는 액션도 있어서 작은 스프레드시트 앱을 폼에서 조립할 수 있습니다. 파일에 든 차트도 그립니다.

소스는 [FPSpreadsheet](https://sourceforge.net/projects/lazarus-ccr/files/FPSpreadsheet/) 2.0.0의 화면용 유닛에서 가져와 아띠 스튜디오의 VCL에 맞게 고쳤습니다. 원본 프로젝트가 만든 공식 패키지는 아닙니다. 바꾼 것은 [원본과 다른 점](#원본과-다른-점)에 있습니다.

화면 없이 파일만 읽고 쓰려면 [fpspreadsheet](https://github.com/SaAkSin/fpspreadsheet)만 설치하면 됩니다.

## 설치

아띠 스튜디오의 **Component > Install Packages**에서 **Add from GitHub...**를 누르고 `saaksin/fpspreadsheet-visual`을 더합니다. 팔레트에 **FPSpreadsheet** 쪽이 생깁니다. 필요한 [fpspreadsheet](https://github.com/SaAkSin/fpspreadsheet), [tachart](https://github.com/SaAkSin/tachart), [lcl-compat](https://github.com/SaAkSin/lcl-compat), [lazutils](https://github.com/SaAkSin/lazutils)는 함께 설치됩니다.

폼에 놓지 않고 코드에서만 쓰려면 **Project > Manage Packages...**나 터미널에서 설치합니다.

```sh
arti add saaksin/fpspreadsheet-visual
```

## 사용 예

`TsWorkbookSource`를 폼에 놓고, 다른 컴포넌트의 `WorkbookSource`를 그것으로 정합니다. `FileName`에 파일을 고르면 디자이너에서도 내용이 보입니다.

```pascal
uses
  fpsTypes, fpsAllFormats, fpSpreadsheetCtrls, fpSpreadsheetGrid;

procedure TForm1.OpenClick(Sender: TObject);
begin
  if OpenDialog1.Execute then
    sWorkbookSource1.FileName := OpenDialog1.FileName;
end;

procedure TForm1.SaveClick(Sender: TObject);
begin
  sWorkbookSource1.SaveToSpreadsheetFile('result.xlsx', sfOOXML, True);
end;
```

셀은 시트로 읽고 씁니다. 화면은 알아서 바뀝니다. 값을 고칠 때마다 수식을 다시 계산하려면 `TsWorkbookSource`의 `Options`에서 `boAutoCalc`를 켭니다.

```pascal
with sWorkbookSource1.Worksheet do
begin
  WriteText(0, 0, '합계');
  WriteFormula(0, 1, '=SUM(B2:B10)');
  WriteFontStyle(0, 0, [fssBold]);
end;
```

파일에 든 차트는 `TChart`와 `TsWorkbookChartLink`를 놓아 보여 줍니다. 링크의 `Chart`와 `WorkbookSource`를 정하고, `WorkbookChartIndex`에 몇 번째 차트인지(처음이 0) 적습니다.

| 컴포넌트 | 하는 일 |
| --- | --- |
| `TsWorkbookSource` | 통합 문서. 파일을 읽고 쓰며 다른 컴포넌트를 잇습니다 |
| `TsWorksheetGrid` | 시트를 보여 주고 고치는 표 |
| `TsWorkbookTabControl`, `TsWorksheetIndicator` | 시트를 고르는 탭과 목록 |
| `TsCellEdit`, `TsCellIndicator` | 셀의 내용과 수식을 고치는 칸, 셀의 주소 |
| `TsCellCombobox` | 셀의 글꼴, 크기, 색 등을 고르는 목록 |
| `TsSpreadsheetInspector` | 문서, 시트, 셀의 속성을 보여 주는 표 |
| `TsWorkbookChartLink` | 파일에 든 차트를 `TChart`에 그립니다 |
| `TsWorkbookChartSource` | 셀 범위를 차트의 점으로 씁니다 |

굵게, 맞춤, 테두리, 병합, 복사, 시트 더하기 같은 액션은 21개 있습니다. `TsWorkbookSource`를 두 번 누르고 고르면 폼의 `TActionList`에 들어갑니다. 단추와 메뉴의 `Action`을 그것으로 정합니다.

표에서 셀을 두 번 누르거나 F2를 누르거나 글자를 치면 고치기 시작합니다. 고른 셀의 테두리를 끌면 옮기고, Ctrl이나 Alt를 누른 채 놓으면 복사합니다.

## 원본과 다른 점

LCL 대신 아띠 스튜디오의 VCL을 씁니다. `TsWorksheetGrid`는 VCL의 표를 물려받습니다.

없는 것:

- 오른쪽에서 왼쪽으로 쓰는 화면
- PNG와 JPEG가 아닌 그림. 자리에 X 표가 있는 틀을 그립니다.
- 다른 앱과 서식까지 주고받는 클립보드. 같은 앱 안에서는 서식과 수식까지 붙고, 다른 앱과는 글자만 주고받습니다.
- 차트의 점무늬와 그림 채우기. 평균 색으로 칠합니다.

다른 것:

- 고른 셀을 한 번 누르는 것으로는 고치기가 시작되지 않습니다. 그래야 그 셀에서 끌어 범위를 고를 수 있습니다.
- 여러 셀을 글자로 복사하면 모두 복사합니다. 원본은 셀 하나만 복사합니다.
- `TsWorksheetGrid`에 `WorkbookSource`를 정해도 고정한 행과 열, 머리글, 눈금선 설정이 폼 파일에 남습니다.
- 액션은 포커스가 있는 표에 하고, 포커스가 다른 곳에 있으면 `WorkbookSource`에 합니다.
- 날짜 축의 글자는 날짜 자리에 놓입니다.
- 주가 차트는 TAChart의 `TOpenHighLowCloseSeries`를 씁니다.

원본에서 온 유닛의 차이는 모두 `scripts/arti.patch`에 있습니다. `fpscanvas`, `fpsgridbase`, `fpspost`, `fpsvaluelist`와 `design`은 새로 썼습니다.

## 버전

버전은 원본을 따릅니다. 원본이 새로 나오면 다음처럼 가져옵니다.

```sh
scripts/update.sh 2.0.0
git diff
tests/run.sh
```

## 시험

Free Pascal 3.2.4, 아띠 스튜디오의 소스와 위의 네 패키지가 필요합니다. 옆 폴더에 없으면 `ARTI_STUDIO`, `LCL_COMPAT`, `LAZUTILS`, `FPSPREADSHEET`, `TACHART`에 위치를 적습니다. 화면 없이 리눅스에서도 됩니다.

```sh
tests/run.sh
```

`tests/SheetPicture.dpr`은 시트와 차트를 PNG 파일로 그려, 화면에 어떻게 보이는지 눈으로 볼 때 씁니다.

## 라이선스

원본과 같은 수정된 LGPL 2입니다. 링크 예외가 있어, 이 유닛을 쓰는 프로그램의 라이선스는 자유롭게 정할 수 있고 소스를 공개하지 않아도 됩니다. 이 유닛을 고쳐서 배포하면 고친 소스를 공개해야 합니다.

| 파일 | 내용 |
| --- | --- |
| [COPYING.modifiedLGPL.txt](COPYING.modifiedLGPL.txt) | 링크 예외 |
| [COPYING.LGPL.txt](COPYING.LGPL.txt) | LGPL 전문 |

저작권은 각 유닛의 머리말에 적힌 사람들에게 있습니다. 이 저장소에서 더한 유닛, 스크립트와 시험도 같은 라이선스입니다.
