{ Uses the components of FPSpreadsheet as a person would, with the mouse and the keyboard, without
  a screen. }
program VisualTests;

{$APPTYPE CONSOLE}

uses
  {$IFDEF UNIX}cwstring,{$ENDIF}
  SysUtils, Classes, Types, Math, System.UITypes, Vcl.Graphics, Vcl.Controls, Vcl.StdCtrls, Vcl.ComCtrls,
  Vcl.ActnList, Vcl.Grids, Vcl.Forms, Vcl.Clipbrd, Vcl.Backend, Vcl.Backend.Headless,
  TATypes, TAChartUtils, TAGraph, TACustomSeries, TASeries, TAMultiSeries, TARadialSeries,
  fpsTypes, fpSpreadsheet, fpsUtils, fpsChart, fpsAllFormats, fpsGridBase, fpSpreadsheetCtrls,
  fpSpreadsheetGrid, fpSpreadsheetChart, fpsActions;

type
  TOpenGrid = class(TsWorksheetGrid);

  TEvents = class
    Link, Hint: string;
    Edited, Selections: Integer;
    procedure ClickLink(Sender: TObject; const AHyperlink: TsHyperlink);
    procedure EditingDone(Sender: TObject);
    procedure Selection(Sender: TObject; ACol, ARow: Integer);
    procedure CellHint(Sender: TObject; ACol, ARow: Integer; var HintText: string);
  end;

var
  Checks, Failed: Integer;
  Events: TEvents;
  Form: TForm;
  Source: TsWorkbookSource;
  Grid: TsWorksheetGrid;
  Dir: string;

procedure Check(Good: Boolean; const Name: string);
begin
  Inc(Checks);
  if Good then Exit;
  Inc(Failed);
  WriteLn('FAILED ', Name);
end;

procedure CheckText(const Got, Wanted, Name: string);
begin
  Check(Got = Wanted, Name + ': got "' + Got + '", wanted "' + Wanted + '"');
end;

procedure CheckNumber(Got, Wanted: Integer; const Name: string);
begin
  CheckText(IntToStr(Got), IntToStr(Wanted), Name);
end;

{ TEvents }

procedure TEvents.ClickLink(Sender: TObject; const AHyperlink: TsHyperlink);
begin
  Link := AHyperlink.Target;
end;

procedure TEvents.EditingDone(Sender: TObject);
begin
  Inc(Edited);
end;

procedure TEvents.Selection(Sender: TObject; ACol, ARow: Integer);
begin
  Inc(Selections);
end;

procedure TEvents.CellHint(Sender: TObject; ACol, ARow: Integer; var HintText: string);
begin
  Hint := HintText;
end;

{ The person }

procedure Settle;
var
  I: Integer;
begin
  for I := 1 to 5 do
    Backend.ProcessMessages;
end;

function W(Control: TWinControl): THeadlessWidget;
begin
  Result := Control.Widget as THeadlessWidget;
end;

procedure Press(Key: Word; Shift: TShiftState = []);
begin
  Headless.Focused.UserKey(Key, Shift);
  Settle;
end;

{ Types as on a keyboard. An edit sees each key first and then changes its text, a grid is given
  the text. }
procedure TypeKeys(const S: string);
var
  I: Integer;
  Key: Char;
begin
  for I := 1 to Length(S) do
  begin
    Key := S[I];
    Headless.Focused.Host.KeyPress(Key);
    if Key = #0 then
      Continue;
    if Headless.Focused = W(Grid) then
      Headless.Focused.Host.TextInput(Key)
    else
      Headless.Focused.UserType(Key);
  end;
  Settle;
end;

function Middle(ACol, ARow: Integer): TPoint;
begin
  Result := CenterPoint(Grid.CellRect(ACol, ARow));
end;

procedure MouseDown(P: TPoint; Shift: TShiftState = []);
begin
  Headless.Cursor := Grid.ClientToScreen(P);
  W(Grid).Host.MouseMove(Shift, P.X, P.Y);
  W(Grid).Host.MouseDown(mbLeft, Shift + [ssLeft], P.X, P.Y);
end;

procedure MouseTo(P: TPoint; Shift: TShiftState = [ssLeft]);
begin
  Headless.Cursor := Grid.ClientToScreen(P);
  W(Grid).Host.MouseMove(Shift, P.X, P.Y);
end;

procedure MouseUp(P: TPoint; Shift: TShiftState = []);
begin
  Headless.Cursor := Grid.ClientToScreen(P);
  W(Grid).Host.MouseUp(mbLeft, Shift, P.X, P.Y);
  Settle;
end;

procedure ClickAt(P: TPoint; Shift: TShiftState = []);
begin
  MouseDown(P, Shift);
  MouseUp(P, Shift);
end;

procedure Drag(FromPoint, ToPoint: TPoint; Shift: TShiftState = []);
begin
  MouseDown(FromPoint, Shift);
  MouseTo(Point((FromPoint.X + ToPoint.X) div 2, (FromPoint.Y + ToPoint.Y) div 2),
    Shift + [ssLeft]);
  MouseTo(ToPoint, Shift + [ssLeft]);
  MouseUp(ToPoint, Shift);
end;

procedure DoubleClickAt(P: TPoint);
begin
  ClickAt(P);
  W(Grid).Host.MouseDown(mbLeft, [ssLeft, ssDouble], P.X, P.Y);
  MouseUp(P);
end;

function SelectionText: string;
begin
  with Grid.Selection do
    Result := Format('%d,%d-%d,%d', [Left, Top, Right, Bottom]);
end;

function CellText(Row, Col: Integer): string;
begin
  Result := Grid.Worksheet.ReadAsText(Row, Col);
end;

procedure Fresh;
begin
  Source.CreateNewWorkbook;
  Settle;
  Grid.Col := 1;
  Grid.Row := 1;
  Grid.SetFocus;
  Settle;
  Headless.Messages.Clear;
end;

{ Tests }

procedure TestKeys;
begin
  Fresh;
  CheckNumber(Grid.ColCount, 27, 'columns');
  CheckNumber(Grid.RowCount, 101, 'rows');
  Press(vkRight);
  Press(vkDown);
  CheckText(SelectionText, '2,2-2,2', 'arrows');
  CheckNumber(Grid.Worksheet.ActiveCellRow, 1, 'active row');
  CheckNumber(Grid.Worksheet.ActiveCellCol, 1, 'active column');
  Press(vkRight, [ssShift]);
  Press(vkDown, [ssShift]);
  CheckText(SelectionText, '2,2-3,3', 'shift and arrows');
  CheckText(GetCellRangeString(Grid.Worksheet.GetSelection[0]), 'B2:C3', 'selection of the sheet');
  Press(vkLeft);
  Check(Grid.Selection.Left = Grid.Selection.Right, 'one cell again');
  Grid.Worksheet.SelectCell(9, 4);
  Settle;
  CheckText(SelectionText, '5,10-5,10', 'selected by the program');
end;

procedure TestEditing;
begin
  Fresh;
  Events.Edited := 0;
  TypeKeys('12');
  Check(Headless.Focused <> W(Grid), 'the editor has the focus');
  Check(Grid.EditorMode, 'editor mode');
  Press(vkReturn);
  Check(not Grid.EditorMode, 'the editor is closed');
  CheckNumber(Ord(Grid.Worksheet.ReadAsNumber(0, 0) = 12), 1, 'a number');
  CheckNumber(Events.Edited, 1, 'event after editing');
  CheckText(SelectionText, '1,2-1,2', 'Return goes down');
  TypeKeys('=A1*2');
  Press(vkReturn);
  CheckText(CellText(1, 0), '24', 'a formula');
  Grid.Row := 1;
  Settle;
  TypeKeys('5');
  Press(vkEscape);
  CheckText(CellText(0, 0), '12', 'Escape keeps the cell');
  Check(not Grid.EditorMode, 'Escape closes the editor');
  Press(vkF2);
  Check(Grid.EditorMode, 'F2');
  CheckText(Headless.Focused.Text, '12', 'text of the editor');
  Headless.Focused.SetSelection(2, 0);
  TypeKeys('3');
  Press(vkTab);
  CheckText(CellText(0, 0), '123', 'F2 and Tab');
  CheckText(CellText(1, 0), '246', 'the formula follows');
  CheckText(SelectionText, '2,1-2,1', 'Tab goes right');
  { A wrong formula keeps the editor. }
  TypeKeys('=1+');
  Press(vkReturn);
  CheckNumber(Headless.Messages.Count, 1, 'a message about the formula');
  Check(Grid.EditorMode, 'the editor stays');
  Press(vkEscape);
  Check(Grid.Worksheet.FindCell(0, 1) = nil, 'no wrong formula');
  { A click on another cell takes the text. }
  Headless.Messages.Clear;
  TypeKeys('a');
  Headless.Focused.UserType('한글');
  ClickAt(Middle(4, 4));
  CheckText(CellText(0, 1), 'a한글', 'text after a click elsewhere');
  CheckText(SelectionText, '4,4-4,4', 'the cell that was clicked');
  { The keys that delete }
  Grid.Col := 2;
  Grid.Row := 1;
  Settle;
  Press(vkDelete);
  CheckText(CellText(0, 1), '', 'Delete');
  { Several lines }
  Grid.EditorLineMode := elmMultiLine;
  TypeKeys('x');
  Press(vkReturn, [ssAlt]);
  TypeKeys('y');
  Press(vkReturn);
  CheckText(StringReplace(CellText(0, 1), #13, '', [rfReplaceAll]), 'x'#10'y', 'two lines');
  Grid.EditorLineMode := elmSingleLine;
  Grid.Options := Grid.Options - [goEditing];
  Grid.SetFocus;
  Settle;
  TypeKeys('7');
  Check(not Grid.EditorMode, 'no editing');
  Grid.Options := Grid.Options + [goEditing];
end;

{ The mouse on the current cell }
procedure TestCurrentCell;
begin
  Fresh;
  ClickAt(Middle(1, 1));
  Check(not Grid.EditorMode, 'a click does not edit');
  Drag(Middle(1, 1), Middle(2, 3));
  CheckText(SelectionText, '1,1-2,3', 'selected from the current cell on');
  DoubleClickAt(Middle(4, 4));
  Check(Grid.EditorMode, 'a double click edits');
  Press(vkEscape);
end;

procedure TestSelecting;
var
  Fixed: TRect;
begin
  Fresh;
  Drag(Middle(2, 2), Middle(4, 5));
  CheckText(SelectionText, '2,2-4,5', 'selected with the mouse');
  ClickAt(Middle(6, 6), [ssCtrl]);
  CheckNumber(Grid.Worksheet.GetSelectionCount, 2, 'two ranges');
  ClickAt(Middle(3, 3), [ssShift]);
  ClickAt(Middle(1, 1));
  CheckNumber(Grid.Worksheet.GetSelectionCount, 1, 'one range');
  Fixed := Grid.CellRect(3, 0);
  ClickAt(CenterPoint(Fixed));
  CheckText(SelectionText, '1,1-1,1', 'a click on a header');
  { Merged cells are one. }
  Grid.Worksheet.WriteText(4, 1, 'merged');
  Grid.Worksheet.MergeCells(4, 1, 6, 2);
  Settle;
  ClickAt(Middle(3, 6));
  CheckNumber(Grid.Worksheet.ActiveCellRow, 4, 'first row of the merged cells');
  CheckNumber(Grid.Worksheet.ActiveCellCol, 1, 'first column of the merged cells');
  Press(vkRight);
  CheckNumber(Grid.Col, 4, 'right of the merged cells');
  Press(vkLeft);
  Press(vkDown);
  CheckNumber(Grid.Row, 8, 'below the merged cells');
end;

procedure TestDragging;
var
  Edge: TPoint;
  R: TRect;
begin
  Fresh;
  Grid.AllowDragAndDrop := True;
  Grid.Worksheet.WriteNumber(1, 1, 7);
  Grid.Worksheet.WriteFormula(2, 1, '=B2+1');
  Settle;
  Drag(Middle(2, 2), Middle(2, 3));
  CheckText(SelectionText, '2,2-2,3', 'the cells to drag');
  R := Grid.CellRect(2, 2);
  Edge := Point(R.Left + 20, R.Top);
  Drag(Edge, Point(Middle(4, 5).X, Middle(4, 5).Y));
  CheckText(CellText(1, 1), '', 'moved away');
  CheckText(CellText(4, 3), '7', 'moved to');
  CheckText(CellText(5, 3), '8', 'a moved formula');
  CheckText(SelectionText, '4,5-4,6', 'the moved cells are selected');
  R := Grid.CellRect(4, 5);
  { The key that copies is held when the button is let go. }
  MouseDown(Point(R.Left + 20, R.Top));
  MouseTo(Middle(3, 3));
  MouseTo(Middle(1, 1), [ssLeft, ssCtrl]);
  MouseUp(Middle(1, 1), [ssCtrl]);
  CheckText(CellText(4, 3), '7', 'copied from');
  CheckText(CellText(0, 0), '7', 'copied to');
end;

procedure TestSizes;
var
  R: TRect;
  Old: Integer;
begin
  Fresh;
  Old := Grid.ColWidths[2];
  R := Grid.CellRect(2, 0);
  Drag(Point(R.Right - 1, 5), Point(R.Right + 39, 5));
  CheckNumber(Grid.ColWidths[2], Old + 40, 'width of a column');
  Check(Grid.Worksheet.GetColWidth(1, suMillimeters) >
    Grid.Worksheet.GetColWidth(2, suMillimeters), 'width in the sheet');
  Grid.Worksheet.WriteText(0, 1, 'A text that needs more than the usual width of a column');
  Settle;
  R := Grid.CellRect(2, 0);
  DoubleClickAt(Point(R.Right - 1, 5));
  Check(Grid.ColWidths[2] > 200, 'width of the text: ' + IntToStr(Grid.ColWidths[2]));
  Grid.Worksheet.WriteFontSize(3, 0, 30);
  Grid.Worksheet.WriteText(3, 0, 'big');
  Settle;
  Check(Grid.RowHeights[4] > Grid.RowHeights[3] + 10, 'height of a big font');
  Old := Grid.ColWidths[1];
  Grid.ZoomFactor := 2;
  Settle;
  Check(Abs(Grid.ColWidths[1] - 2 * Old) <= 2, 'zoom');
  Grid.ZoomFactor := 1;
  Grid.HideCol(2);
  Settle;
  CheckNumber(Grid.ColWidths[2], 0, 'hidden column');
  Grid.ShowCol(2);
  Settle;
  Check(Grid.ColWidths[2] > 200, 'shown again');
end;

procedure TestFrozen;
begin
  Fresh;
  Grid.TextOverflow := True;
  Grid.Worksheet.WriteText(0, 0, 'A text that is longer than its column');
  Grid.Worksheet.MergeCells(1, 0, 2, 1);
  Grid.FrozenCols := 1;
  Grid.FrozenRows := 2;
  Settle;
  CheckNumber(Grid.Worksheet.TopPaneHeight, 2, 'frozen rows of the sheet');
  Grid.TopRow := 20;
  Settle;
  CheckNumber(Grid.CellRect(1, 1).Top, Grid.CellRect(0, 0).Bottom, 'a frozen row stays');
  ClickAt(Middle(1, 1));
  CheckText(SelectionText, '2,3-2,3', 'a click on a frozen cell');
  CheckNumber(Grid.TopRow, 20, 'no scrolling');
  Grid.FrozenCols := 0;
  Grid.FrozenRows := 0;
  Settle;
end;

procedure TestClipboard;
begin
  Fresh;
  Grid.Worksheet.WriteNumber(0, 0, 1.5);
  Grid.Worksheet.WriteText(0, 1, 'text');
  Grid.Worksheet.WriteFontStyle(0, 1, [fssBold]);
  Settle;
  Drag(Middle(1, 1), Middle(2, 1));
  Press(Ord('C'), [ssCtrl]);
  Check(Pos('text', Headless.Clipboard) > 0, 'text for other programs: ' + Headless.Clipboard);
  ClickAt(Middle(3, 4));
  Press(Ord('V'), [ssCtrl]);
  CheckText(CellText(3, 2), CellText(0, 0), 'pasted number');
  CheckText(CellText(3, 3), 'text', 'pasted text');
  Check(fssBold in Grid.Worksheet.ReadCellFont(Grid.Worksheet.GetCell(3, 3)).Style,
    'pasted format');
  Drag(Middle(1, 1), Middle(2, 1));
  Press(Ord('X'), [ssCtrl]);
  CheckText(CellText(0, 1), '', 'cut');
  ClickAt(Middle(1, 8));
  Press(Ord('V'), [ssCtrl]);
  CheckText(CellText(7, 1), 'text', 'pasted after cut');
  { From another program }
  Headless.Clipboard := 'a'#9'2'#10'b'#9'3';
  ClickAt(Middle(1, 12));
  Press(Ord('V'), [ssCtrl]);
  CheckText(CellText(11, 0) + CellText(12, 1), 'a3', 'pasted from another program');
end;

procedure TestProtection;
begin
  Fresh;
  Grid.Worksheet.WriteNumber(0, 0, 1);
  Grid.Worksheet.WriteCellProtection(1, 0, []);
  Grid.Worksheet.Protect(True);
  Settle;
  TypeKeys('5');
  Check(not Grid.EditorMode, 'a locked cell');
  Press(vkDelete);
  CheckText(CellText(0, 0), '1', 'Delete in a locked cell');
  Headless.Messages.Clear;
  Grid.Row := 2;
  Settle;
  TypeKeys('5');
  Check(Grid.EditorMode, 'an open cell');
  Press(vkReturn);
  CheckText(CellText(1, 0), '5', 'text of an open cell');
end;

procedure TestLinksAndHints;
begin
  Fresh;
  Grid.OnClickHyperlink := Events.ClickLink;
  Grid.OnGetCellHint := Events.CellHint;
  Grid.ShowHint := True;
  Grid.Worksheet.WriteText(2, 2, 'link');
  Grid.Worksheet.WriteHyperlink(2, 2, 'https://example.com/');
  Grid.Worksheet.WriteText(5, 1, 'x');
  Grid.Worksheet.WriteComment(5, 1, 'A comment');
  Settle;
  Events.Hint := '';
  MouseTo(Middle(2, 6), []);
  Check(Pos('A comment', Events.Hint) > 0, 'hint: ' + Events.Hint);
  Check(Pos('A comment', Grid.Hint) > 0, 'hint of the control: ' + Grid.Hint);
  MouseTo(Middle(5, 9), []);
  CheckText(Grid.Hint, '', 'no hint');
end;

procedure TestStructure;
begin
  Fresh;
  Grid.Worksheet.WriteNumber(0, 0, 1);
  Grid.Worksheet.WriteNumber(1, 0, 2);
  Grid.Worksheet.WriteFormula(2, 0, '=A1+A2');
  Settle;
  Grid.InsertRow(2);
  CheckText(CellText(2, 0), '2', 'an inserted row');
  Grid.Worksheet.CalcFormulas;
  CheckText(CellText(3, 0), '3', 'the formula after an inserted row');
  Grid.DeleteRow(2);
  CheckText(CellText(1, 0), '2', 'a deleted row');
  Grid.InsertCol(1);
  CheckText(CellText(1, 1), '2', 'an inserted column');
  Grid.DeleteCol(1);
  Grid.Worksheet.WriteNumber(0, 0, 9);
  Grid.Worksheet.WriteBlank(2, 0);
  Grid.Sort(True, 1, 1, 2);
  Settle;
  CheckText(CellText(0, 0) + CellText(1, 0), '29', 'sorted');
  Grid.Selection := GridRectOf(1, 1, 2, 2);
  Grid.MergeCells;
  Check(Grid.Worksheet.IsMerged(Grid.Worksheet.FindCell(1, 1)), 'merged by the grid');
  Grid.UnmergeCells;
  Check(not Grid.Worksheet.IsMerged(Grid.Worksheet.FindCell(1, 1)), 'not merged any more');
  Grid.Cells[3, 3] := 4.5;
  Check(Grid.Worksheet.ReadAsNumber(2, 2) = 4.5, 'a cell of the grid');
  Grid.BackgroundColor[3, 3] := scYellow;
  CheckNumber(Grid.BackgroundColor[3, 3], scYellow, 'color of a cell');
end;

procedure ClickTab(Tabs: TTabControl; Index: Integer);
var
  P: TPoint;
begin
  P := CenterPoint(Tabs.TabRect(Index));
  W(Tabs).Host.MouseDown(mbLeft, [ssLeft], P.X, P.Y);
  W(Tabs).Host.MouseUp(mbLeft, [], P.X, P.Y);
end;

procedure TestControls;
var
  Tabs: TsWorkbookTabControl;
  Edit: TsCellEdit;
  Place: TsCellIndicator;
  Fonts, Sizes, Colors: TsCellCombobox;
  Sheets: TsWorksheetIndicator;
  Inspector: TsSpreadsheetInspector;
begin
  Fresh;
  Tabs := TsWorkbookTabControl.Create(Form);
  Tabs.Parent := Form;
  Tabs.SetBounds(0, 500, 400, 40);
  Tabs.WorkbookSource := Source;
  Sheets := TsWorksheetIndicator.Create(Form);
  Sheets.Parent := Form;
  Sheets.WorkbookSource := Source;
  Edit := TsCellEdit.Create(Form);
  Edit.Parent := Form;
  Edit.SetBounds(400, 500, 200, 60);
  Edit.WorkbookSource := Source;
  Place := TsCellIndicator.Create(Form);
  Place.Parent := Form;
  Place.WorkbookSource := Source;
  Fonts := TsCellCombobox.Create(Form);
  Fonts.Parent := Form;
  Fonts.WorkbookSource := Source;
  Sizes := TsCellCombobox.Create(Form);
  Sizes.Parent := Form;
  Sizes.CellFormatItem := cfiFontSize;
  Sizes.WorkbookSource := Source;
  Colors := TsCellCombobox.Create(Form);
  Colors.Parent := Form;
  Colors.CellFormatItem := cfiBackgroundColor;
  Colors.WorkbookSource := Source;
  Inspector := TsSpreadsheetInspector.Create(Form);
  Inspector.Parent := Form;
  Inspector.SetBounds(600, 500, 200, 90);
  Inspector.WorkbookSource := Source;
  Settle;
  Source.Workbook.AddWorksheet('Second');
  Settle;
  CheckNumber(Tabs.Tabs.Count, 2, 'tabs');
  CheckNumber(Sheets.Items.Count, 2, 'sheets of the combo box');
  ClickTab(Tabs, 1);
  Settle;
  CheckText(Source.Worksheet.Name, Tabs.Tabs[Tabs.TabIndex], 'sheet of the tab');
  Source.SelectWorksheet(Source.Workbook.GetWorksheetByIndex(0));
  Settle;
  CheckNumber(Tabs.TabIndex, 0, 'tab of the sheet');
  Source.Worksheet.WriteText(1, 1, 'in B2');
  Source.Worksheet.WriteFontSize(1, 1, 14);
  Grid.Col := 2;
  Grid.Row := 2;
  Settle;
  CheckText(Edit.Text, 'in B2', 'text of the cell edit');
  CheckText(Place.Text, 'B2', 'place of the cell');
  CheckText(Sizes.Text, '14', 'size of the font');
  Edit.SetFocus;
  Settle;
  Headless.Focused.SetSelection(0, MaxInt);
  TypeKeys('new');
  Press(vkReturn);
  CheckText(CellText(1, 1), 'new', 'text from the cell edit');
  Place.SetFocus;
  Settle;
  Headless.Focused.SetSelection(0, MaxInt);
  TypeKeys('D7');
  Press(vkReturn);
  CheckText(SelectionText, '4,7-4,7', 'the grid goes to the place');
  Source.Worksheet.WriteText(6, 3, 'x');
  W(Sizes).UserSelect(Sizes.Items.IndexOf('20'));
  Settle;
  Check(Source.Worksheet.ReadCellFont(Source.Worksheet.FindCell(6, 3)).Size = 20,
    'size from the combo box');
  W(Colors).UserSelect(3);
  Settle;
  Check(Source.Worksheet.ReadBackgroundColor(Source.Worksheet.FindCell(6, 3)) <> scTransparent, 'color from the combo box');
  Check(Inspector.RowCount > 3, 'rows of the inspector');
  { The tabs of the workbook must not hold on to a file that is gone. }
  Source.CreateNewWorkbook;
  Settle;
  CheckNumber(Tabs.Tabs.Count, 1, 'tabs of a new workbook');
end;

procedure TestActions;
var
  List: TActionList;

  procedure Prepare(Action: TsSpreadsheetAction);
  begin
    Action.ActionList := List;
    Action.WorkbookSource := Source;
  end;

  function Cell(Row, Col: Integer): PCell;
  begin
    Result := Source.Worksheet.GetCell(Row, Col);
  end;

var
  Bold: TsFontStyleAction;
  Center: TsHorAlignmentAction;
  Wrap: TsWordwrapAction;
  Merge: TsMergeAction;
  Format: TsNumberFormatAction;
  Decimals: TsDecimalsAction;
  Border: TsCellBorderAction;
  NoBorder: TsNoCellBordersAction;
  Clear: TsClearFormatAction;
  Copy, Paste: TsCopyAction;
  AddSheet: TsWorksheetAddAction;
  DeleteSheet: TsWorksheetDeleteAction;
  Zoom: TsWorksheetZoomAction;
  Comment: TsCellCommentAction;
begin
  Fresh;
  List := TActionList.Create(Form);
  Source.Worksheet.WriteNumber(0, 0, 1234.567);
  Source.Worksheet.WriteText(0, 1, 'b');
  Grid.Selection := GridRectOf(1, 1, 2, 1);
  Settle;
  Bold := TsFontStyleAction.Create(Form);
  Bold.FontStyle := fssBold;
  Prepare(Bold);
  Bold.Execute;
  Check((fssBold in Source.Worksheet.ReadCellFont(Cell(0, 0)).Style) and
    (fssBold in Source.Worksheet.ReadCellFont(Cell(0, 1)).Style), 'bold');
  Bold.Update;
  Check(Bold.Checked, 'the action is checked');
  Bold.Execute;
  Check(not (fssBold in Source.Worksheet.ReadCellFont(Cell(0, 0)).Style), 'not bold');
  Center := TsHorAlignmentAction.Create(Form);
  Center.HorAlignment := haCenter;
  Prepare(Center);
  Center.Execute;
  Check(Source.Worksheet.ReadHorAlignment(Cell(0, 1)) = haCenter, 'centered');
  Wrap := TsWordwrapAction.Create(Form);
  Prepare(Wrap);
  Wrap.Execute;
  Check(Source.Worksheet.ReadWordwrap(Cell(0, 1)), 'wrapped');
  Format := TsNumberFormatAction.Create(Form);
  Format.NumberFormat := nfFixedTh;
  Prepare(Format);
  Format.Execute;
  CheckText(CellText(0, 0), '1,234.57', 'number format');
  Decimals := TsDecimalsAction.Create(Form);
  Decimals.Delta := 1;
  Prepare(Decimals);
  Decimals.Execute;
  CheckText(CellText(0, 0), '1,234.567', 'more decimals');
  Border := TsCellBorderAction.Create(Form);
  Border.Borders.South.Visible := True;
  Border.Borders.South.LineStyle := lsThick;
  Prepare(Border);
  Border.Execute;
  Check(cbSouth in Source.Worksheet.ReadCellBorders(Cell(0, 1)), 'border');
  NoBorder := TsNoCellBordersAction.Create(Form);
  Prepare(NoBorder);
  NoBorder.Execute;
  Check(Source.Worksheet.ReadCellBorders(Cell(0, 1)) = [], 'no border');
  Merge := TsMergeAction.Create(Form);
  Prepare(Merge);
  Merge.Execute;
  Check(Source.Worksheet.IsMerged(Cell(0, 1)), 'merged');
  Merge.Execute;
  Check(not Source.Worksheet.IsMerged(Cell(0, 1)), 'not merged');
  Copy := TsCopyAction.Create(Form);
  Copy.CopyMode := cmCopy;
  Copy.CopyItem := ciAll;
  Prepare(Copy);
  Paste := TsCopyAction.Create(Form);
  Paste.CopyMode := cmPaste;
  Paste.CopyItem := ciAll;
  Prepare(Paste);
  Grid.Selection := GridRectOf(1, 1, 1, 1);
  Settle;
  Grid.SetFocus;
  Settle;
  Copy.Execute;
  Grid.Selection := GridRectOf(1, 9, 1, 9);
  Settle;
  Paste.Execute;
  CheckText(CellText(8, 0), '1,234.567', 'copied by actions');
  Clear := TsClearFormatAction.Create(Form);
  Prepare(Clear);
  Clear.Execute;
  CheckText(CellText(8, 0), '1234.567', 'no format');
  Comment := TsCellCommentAction.Create(Form);
  Prepare(Comment);
  Source.Worksheet.WriteComment(8, 0, 'note');
  Comment.Mode := ccmDelete;
  Comment.Execute;
  CheckText(Source.Worksheet.ReadComment(8, 0), '', 'comment deleted');
  Zoom := TsWorksheetZoomAction.Create(Form);
  Zoom.Zoom := 150;
  Prepare(Zoom);
  Zoom.Execute;
  Settle;
  Check(Abs(Grid.ZoomFactor - 1.5) < 0.001, 'zoomed');
  AddSheet := TsWorksheetAddAction.Create(Form);
  Prepare(AddSheet);
  AddSheet.Execute;
  Settle;
  CheckNumber(Source.Workbook.GetWorksheetCount, 2, 'sheet added');
  DeleteSheet := TsWorksheetDeleteAction.Create(Form);
  Prepare(DeleteSheet);
  Headless.MessageResult := 0;
  DeleteSheet.Execute;
  Settle;
  CheckNumber(Source.Workbook.GetWorksheetCount, 1, 'sheet deleted');
  List.Free;
end;

procedure FillChart(Chart: TsChart; Series: TsChartSeries);
begin
  Chart.Title.Caption := 'Title';
  Series.SetTitleAddr(0, 1);
  Series.SetLabelRange(1, 0, 3, 0);
  Series.SetYRange(1, 1, 3, 1);
end;

procedure TestCharts;
var
  Chart: TChart;
  Link: TsWorkbookChartLink;
  Data: TsWorkbookChartSource;
  Sheet: TsWorksheet;
  SheetChart: TsChart;
  Line: TLineSeries;
  I: Integer;
begin
  Fresh;
  Sheet := Source.Worksheet;
  Sheet.WriteText(0, 1, 'Sales');
  for I := 1 to 3 do
  begin
    Sheet.WriteText(I, 0, 'Q' + IntToStr(I));
    Sheet.WriteNumber(I, 1, I * 10);
  end;
  Chart := TChart.Create(Form);
  Chart.Parent := Form;
  Chart.SetBounds(600, 0, 300, 300);
  { A series of the program over cells }
  Data := TsWorkbookChartSource.Create(Form);
  Data.WorkbookSource := Source;
  Data.YRange := 'B2:B4';
  Data.LabelRange := 'A2:A4';
  Line := TLineSeries.Create(Chart);
  Chart.AddSeries(Line);
  Line.Source := Data;
  Settle;
  CheckNumber(Line.Count, 3, 'points from cells');
  Check(Line.YValue[2] = 30, 'value from a cell');
  Sheet.WriteNumber(3, 1, 33);
  Settle;
  Check(Line.YValue[2] = 33, 'a changed cell changes the chart');
  CheckText(Data.Item[1]^.Text, 'Q2', 'label from a cell');
  Line.Free;
  { A chart of the sheet }
  SheetChart := Sheet.AddChart(100, 80, 5, 0);
  FillChart(SheetChart, TsBarSeries.Create(SheetChart));
  Link := TsWorkbookChartLink.Create(Form);
  Link.WorkbookSource := Source;
  Link.Chart := Chart;
  Link.WorkbookChartIndex := 0;
  Settle;
  CheckNumber(Chart.SeriesCount, 1, 'series of the sheet');
  Check(Chart.Series[0] is TBarSeries, 'bars');
  CheckText(Chart.Title.Text[0], 'Title', 'title of the chart');
  CheckNumber(TBarSeries(Chart.Series[0]).Count, 3, 'bars from cells');
  Sheet.WriteNumber(1, 1, 99);
  Settle;
  Check(TBarSeries(Chart.Series[0]).YValue[0] = 99, 'a changed cell changes the bars');
  { Files keep their charts. }
  Source.SaveToSpreadsheetFile(Dir + 'chart.xlsx', True);
  Source.SaveToSpreadsheetFile(Dir + 'chart.ods', True);
  Source.LoadFromSpreadsheetFile(Dir + 'chart.xlsx', sfidUnknown, 0);
  Settle;
  CheckNumber(Chart.SeriesCount, 1, 'series of an .xlsx file');
  Source.LoadFromSpreadsheetFile(Dir + 'chart.ods', sfidUnknown, 0);
  Settle;
  CheckNumber(Chart.SeriesCount, 1, 'series of an .ods file');
  { In any order }
  Source.CreateNewWorkbook;
  Settle;
  Chart.Free;
  Settle;
  Check(Link.Chart = nil, 'the link forgets the chart');
  Link.Free;
  Data.Free;
end;

procedure TestFiles;
const
  Names: array[0..3] of string = ('test.xlsx', 'test.ods', 'test.xls', 'test.csv');
var
  Name: string;
begin
  for Name in Names do
  begin
    Fresh;
    Grid.Worksheet.WriteText(1, 1, 'in a file');
    Grid.Worksheet.WriteNumber(2, 1, 42);
    Grid.SaveToSpreadsheetFile(Dir + Name, True);
    Source.CreateNewWorkbook;
    Source.FileName := Dir + Name;
    Settle;
    CheckText(CellText(1, 1) + CellText(2, 1), 'in a file42', Name);
  end;
  Source.FileName := '';
  Settle;
  Headless.Messages.Clear;
end;

{ A form file with the components, read back }
procedure TestStreaming;
var
  Stream: TMemoryStream;
  Panel, Copy: TForm;
  S: TsWorkbookSource;
  G: TsWorksheetGrid;
  B: TsCellBorderAction;
  Text: TStringList;
  Binary: TMemoryStream;
begin
  Stream := TMemoryStream.Create;
  Binary := TMemoryStream.Create;
  Text := TStringList.Create;
  Panel := TForm.CreateNew(nil);
  Copy := TForm.CreateNew(nil);
  try
    S := TsWorkbookSource.Create(Panel);
    S.Name := 'Source1';
    G := TsWorksheetGrid.Create(Panel);
    G.Name := 'Grid1';
    G.Parent := Panel;
    G.SetBounds(1, 2, 300, 200);
    G.WorkbookSource := S;
    G.FrozenRows := 1;
    G.ColCount := 12;
    G.RowCount := 34;
    G.ShowGridLines := False;
    B := TsCellBorderAction.Create(Panel);
    B.Name := 'Border1';
    B.WorkbookSource := S;
    B.Borders.East.Visible := True;
    Stream.WriteComponent(Panel);
    Stream.Position := 0;
    ObjectBinaryToText(Stream, Binary);
    Binary.Position := 0;
    Text.LoadFromStream(Binary);
    RegisterClasses([TsWorkbookSource, TsWorksheetGrid, TsCellBorderAction]);
    Check(Pos('ColWidths', Text.Text) = 0, 'no widths in the form file');
    Stream.Position := 0;
    Stream.ReadComponent(Copy);
    G := Copy.FindComponent('Grid1') as TsWorksheetGrid;
    Check(G.WorkbookSource = Copy.FindComponent('Source1'), 'source after reading');
    CheckNumber(G.ColCount, 12, 'columns after reading');
    CheckNumber(G.RowCount, 34, 'rows after reading');
    CheckNumber(G.FrozenRows, 1, 'frozen rows after reading');
    Check(not G.ShowGridLines, 'no lines after reading');
    B := Copy.FindComponent('Border1') as TsCellBorderAction;
    Check(B.Borders.East.Visible and not B.Borders.West.Visible, 'borders after reading');
    Copy.Show;
    Settle;
    CheckNumber(G.RowCount, 34, 'rows after showing');
  finally
    Copy.Free;
    Panel.Free;
    Text.Free;
    Binary.Free;
    Stream.Free;
  end;
end;

procedure TestSpeed;
var
  Sheet: TsWorksheet;
  Start: QWord;
  Row, Col: Integer;
begin
  Fresh;
  Start := GetTickCount64;
  Source.Workbook.DisableNotifications;
  Sheet := Source.Worksheet;
  for Row := 0 to 19999 do
    for Col := 0 to 9 do
      Sheet.WriteNumber(Row, Col, Row * Col);
  Source.Workbook.EnableNotifications;
  Source.SelectWorksheet(Sheet);
  Grid.UpdateRowHeights;
  Settle;
  WriteLn('  200000 cells: ', GetTickCount64 - Start, ' ms');
  Start := GetTickCount64;
  Grid.RowCount := 20001;
  for Row := 1 to 100 do
    Press(vkNext);
  WriteLn('  100 pages: ', GetTickCount64 - Start, ' ms');
  Check(GetTickCount64 - Start < 5000, 'scrolling is fast');
  Check(Grid.Row > 1000, 'pages down');
end;

procedure Run(const Name: string; Test: TProcedure);
begin
  WriteLn(Name);
  try
    Test;
  except
    on E: Exception do
    begin
      Check(False, Name + ': ' + E.ClassName + ' ' + E.Message);
      DumpExceptionBackTrace(Output);
    end;
  end;
end;

begin
  Application.Initialize;
  DefaultFormatSettings.DecimalSeparator := '.';
  DefaultFormatSettings.ThousandSeparator := ',';
  Dir := IncludeTrailingPathDelimiter(ExtractFilePath(ParamStr(0)) + 'files');
  ForceDirectories(Dir);
  Events := TEvents.Create;
  Form := TForm.CreateNew(nil);
  Form.SetBounds(0, 0, 900, 700);
  Source := TsWorkbookSource.Create(Form);
  Source.Options := Source.Options + [boAutoCalc];
  Grid := TsWorksheetGrid.Create(Form);
  Grid.Parent := Form;
  Grid.SetBounds(0, 0, 880, 480);
  Grid.WorkbookSource := Source;
  Grid.Options := Grid.Options + [goEditing, goColSizing, goRowSizing, goRangeSelect, goTabs];
  Grid.OnEditingDone := Events.EditingDone;
  Grid.OnSelection := Events.Selection;
  Form.Show;
  Settle;
  Run('keys', TestKeys);
  Run('editing', TestEditing);
  Run('current cell', TestCurrentCell);
  Run('selecting', TestSelecting);
  Run('dragging', TestDragging);
  Run('sizes', TestSizes);
  Run('frozen panes', TestFrozen);
  Run('clipboard', TestClipboard);
  Run('protection', TestProtection);
  Run('links and hints', TestLinksAndHints);
  Run('structure', TestStructure);
  Run('controls', TestControls);
  Run('actions', TestActions);
  Run('charts', TestCharts);
  Run('files', TestFiles);
  Run('streaming', TestStreaming);
  Run('speed', TestSpeed);
  Form.Free;
  Events.Free;
  WriteLn(Checks, ' checks, ', Failed, ' failed');
  if Failed > 0 then
    Halt(1);
end.
