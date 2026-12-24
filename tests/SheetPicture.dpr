{ Draws a worksheet and its chart into a PNG file, to look at how the system draws them.
  Usage: SheetPicture picture.png }
program SheetPicture;

uses
  SysUtils, Classes, Types, Vcl.Graphics, Vcl.Controls, Vcl.Forms, Vcl.Imaging.pngimage,
  TADrawUtils, TAGraph, fpsTypes, fpsUtils, fpSpreadsheet, fpsChart, fpSpreadsheetCtrls,
  fpSpreadsheetGrid, fpSpreadsheetChart;

type
  TOpenGrid = class(TsWorksheetGrid);

const
  GridWidth = 760;
  AllHeight = 520;
  ChartWidth = 420;

var
  Form: TForm;
  Source: TsWorkbookSource;
  Grid: TsWorksheetGrid;
  Chart: TChart;
  Link: TsWorkbookChartLink;
  Sheet: TsWorksheet;
  Picture: TBitmap;
  Png: TPngImage;

procedure FillSheet;
const
  Months: array[0..4] of string = ('1월', '2월', '3월', '4월', '5월');
var
  SheetChart: TsChart;
  Series: TsChartSeries;
  Row, Col: Integer;
  Fill: TsFillStyle;
begin
  Sheet.WriteText(0, 0, '지점별 매출');
  Sheet.WriteFont(0, 0, 'Arial', 16, [fssBold], $800000);
  Sheet.MergeCells(0, 0, 0, 3);
  Sheet.WriteHorAlignment(0, 0, haCenter);
  Sheet.WriteText(1, 1, '서울');
  Sheet.WriteText(1, 2, '부산');
  Sheet.WriteText(1, 3, '합계');
  for Col := 0 to 3 do
  begin
    Sheet.WriteBackgroundColor(1, Col, $CCFFFF);
    Sheet.WriteBorders(1, Col, [cbNorth, cbSouth]);
    Sheet.WriteBorderLineStyle(1, Col, cbSouth, lsDouble);
  end;
  for Row := 2 to 6 do
  begin
    Sheet.WriteText(Row, 0, Months[Row - 2]);
    Sheet.WriteNumber(Row, 1, 1000.5 * Row, nfFixedTh, 1);
    Sheet.WriteNumber(Row, 2, 3500 - 300 * Row, nfFixedTh, 1);
    Sheet.WriteFormula(Row, 3, Format('=B%0:d+C%0:d', [Row + 1]));
  end;
  Sheet.WriteText(8, 0, '위로');
  Sheet.WriteTextRotation(8, 0, rt90DegreeCounterClockwiseRotation);
  Sheet.WriteText(8, 1, '아래로');
  Sheet.WriteTextRotation(8, 1, rt90DegreeClockwiseRotation);
  Sheet.WriteText(8, 2, '여러 줄로 나뉘는 긴 글입니다');
  Sheet.WriteWordwrap(8, 2, True);
  Sheet.WriteTextAsHtml(8, 3, 'H<sub>2</sub>O <b>굵게</b> <font color="red">빨강</font>');
  Sheet.WriteText(9, 0, 'https://example.com/');
  Sheet.WriteHyperlink(9, 0, 'https://example.com/');
  Sheet.WriteText(9, 3, '메모');
  Sheet.WriteComment(9, 3, '메모입니다');
  Sheet.WriteBorders(10, 1, [cbDiagUp, cbDiagDown]);
  Row := 1;
  for Fill := Low(Fill) to High(Fill) do
  begin
    Sheet.WriteBackground(Row, 5, Fill, $0000C0, $C0FFC0);
    Inc(Row);
  end;
  SheetChart := Sheet.AddChart(100, 80, 12, 0);
  SheetChart.Title.Caption := '매출';
  Series := TsBarSeries.Create(SheetChart);
  Series.SetTitleAddr(1, 1);
  Series.SetLabelRange(2, 0, 6, 0);
  Series.SetYRange(2, 1, 6, 1);
  Series.Fill.SelectSolidFill(ChartColor($C07040));
  Series := TsLineSeries.Create(SheetChart);
  Series.SetTitleAddr(1, 2);
  Series.SetLabelRange(2, 0, 6, 0);
  Series.SetYRange(2, 2, 6, 2);
end;

begin
  Application.Initialize;
  Form := TForm.CreateNew(nil);
  Form.SetBounds(40, 40, GridWidth + ChartWidth, AllHeight);
  Source := TsWorkbookSource.Create(Form);
  Source.Options := Source.Options + [boAutoCalc];
  Sheet := Source.Worksheet;
  Grid := TsWorksheetGrid.Create(Form);
  Grid.Parent := Form;
  Grid.SetBounds(0, 0, GridWidth, AllHeight);
  Grid.WorkbookSource := Source;
  Grid.TextOverflow := True;
  Chart := TChart.Create(Form);
  Chart.Parent := Form;
  Chart.SetBounds(GridWidth, 0, ChartWidth, AllHeight);
  Form.HandleNeeded;
  Grid.HandleNeeded;
  FillSheet;
  Link := TsWorkbookChartLink.Create(Form);
  Link.WorkbookSource := Source;
  Link.Chart := Chart;
  Link.WorkbookChartIndex := 0;
  Grid.UpdateRowHeights;
  Picture := TBitmap.Create;
  Picture.SetSize(GridWidth + ChartWidth, AllHeight);
  Picture.Canvas.Brush.Color := clWhite;
  Picture.Canvas.FillRect(Rect(0, 0, Picture.Width, Picture.Height));
  TOpenGrid(Grid).PaintOn(Picture.Canvas.Context);
  Chart.PaintOnCanvas(Picture.Canvas, Bounds(GridWidth, 0, ChartWidth, AllHeight));
  Png := TPngImage.Create;
  Png.Assign(Picture);
  Png.SaveToFile(ParamStr(1));
  Png.Free;
  Picture.Free;
  Form.Free;
end.
