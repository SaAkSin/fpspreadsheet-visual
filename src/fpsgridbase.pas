{ The grid of the VCL with what the worksheet grid knows from the grid of the LCL.

  TsGridBase is a TCustomDrawGrid. That keeps its scroll bars, its keys, the change of sizes with
  the mouse, and the input methods for text such as Korean. What is added:
  - places of cells that are scrolled away, and of ranges of cells
  - several selected ranges
  - an editor over any range, with one or more lines, that asks before it closes
  - painting that the descendant does row by row
  - one update of the scroll bars after many changes of sizes

  This unit is new, it does not come from FPSpreadsheet or from the LCL.

  LICENSE: See the file COPYING.modifiedLGPL.txt. }
unit fpsGridBase;

{$mode objfpc}{$H+}

interface

uses
  Types, SysUtils, Classes, System.UITypes,
  Vcl.Graphics, Vcl.Controls, Vcl.StdCtrls, Vcl.Grids;

type
  TsGridBase = class;

  { Where Return goes to }
  TAutoAdvance = (aaNone, aaDown, aaRight, aaLeft, aaRightDown, aaLeftDown,
    aaRightUp, aaLeftUp);
  TRangeSelectMode = (rsmSingle, rsmMulti);
  TSortOrder = (soAscending, soDescending);
  TsEditorLineMode = (elmSingleLine, elmMultiLine);

  TGetCellHintEvent = procedure(Sender: TObject; ACol, ARow: Integer;
    var HintText: String) of object;
  TOnPrepareCanvasEvent = procedure(Sender: TObject; ACol, ARow: Integer;
    AState: TGridDrawState) of object;
  TOnSelectEvent = procedure(Sender: TObject; ACol, ARow: Integer) of object;
  THeaderSizedEvent = procedure(Sender: TObject; IsColumn: Boolean;
    Index: Integer) of object;

  { The editor of a cell for a single line }
  TsStringCellEditor = class(TCustomEdit)
  private
    FGrid: TsGridBase;
  protected
    procedure Change; override;
    procedure DoExit; override;
    procedure KeyDown(var Key: Word; Shift: TShiftState); override;
    procedure KeyPress(var Key: Char); override;
    function WantsKey(Key: Word; Shift: TShiftState): Boolean; override;
  public
    constructor Create(AOwner: TComponent); override;
  end;

  { The editor of a cell for several lines. Ctrl+Return and Alt+Return start a new one. }
  TsMultilineStringCellEditor = class(TCustomMemo)
  private
    FGrid: TsGridBase;
  protected
    procedure Change; override;
    procedure DoExit; override;
    procedure KeyDown(var Key: Word; Shift: TShiftState); override;
    procedure KeyPress(var Key: Char); override;
    function WantsKey(Key: Word; Shift: TShiftState): Boolean; override;
  public
    constructor Create(AOwner: TComponent); override;
  end;

  TsGridBase = class(TCustomDrawGrid)
  private
    FAutoAdvance: TAutoAdvance;
    FCellHints: Boolean;
    FClickOptions: TGridOptions;
    FClosingEditor: Boolean;
    FComposition: String;
    FEditCol, FEditRow: Integer;
    FEditor: TCustomEdit;
    FEditorMode: Boolean;
    FExtraRanges: array of TGridRect;
    FHintCell: TPoint;
    FHintSaved: Boolean;
    FOldEditText: String;
    FOldSelection: TGridRect;
    FOldCol, FOldRow, FOldRanges: Integer;
    FLineMode: TsEditorLineMode;
    FOwnHint: String;
    FRangeSelectMode: TRangeSelectMode;
    { The edge of a column or row that the mouse drags }
    FSizedIndex: Integer;
    FSizedIsColumn: Boolean;
    FSizedOldSize: Integer;
    FSkipMouseDown: Boolean;
    FSortOrder: TSortOrder;
    FUpdateCount: Integer;
    FUpdateEnding: Boolean;
    FUpdateLoading: Boolean;
    FOnEditingDone: TNotifyEvent;
    FOnGetCellHint: TGetCellHintEvent;
    FOnHeaderSized: THeaderSizedEvent;
    FOnPrepareCanvas: TOnPrepareCanvasEvent;
    FOnSelection: TOnSelectEvent;
    procedure EditorChanged(const AText: String);
    procedure EditorExit;
    procedure EditorKeyDown(var Key: Word; Shift: TShiftState);
    procedure EditorKeyPress(var Key: Char);
    function EditorWantsKey(Key: Word): Boolean;
    function OpenEditor: Boolean;
    procedure RefuseExit;
    procedure SetEditorLineMode(AValue: TsEditorLineMode);
    procedure SetEditorMode(AValue: Boolean);
    procedure SetSelection(AValue: TGridRect);
    function GetSelection: TGridRect;
    function GetTopLeftPx: TPoint;
    procedure UpdateCellHint(X, Y: Integer);
  protected
    { For the descendant }

    { The text of the editor has to go into the cell. }
    procedure AcceptEdit(ACol, ARow: Integer; const AText: String); virtual;
    { Fits the size of a column or row to its content, after a double click on its edge }
    procedure AutoAdjustHeader(IsColumn: Boolean; AIndex: Integer); virtual;
    procedure DrawAllRows; virtual;
    { The range that the cell stands for }
    function CellRange(ACol, ARow: Integer): TGridRect; virtual;
    function GetCellHintText(ACol, ARow: Integer): String; virtual;
    procedure HeaderSizing(IsColumn: Boolean; AIndex, ASize: Integer); virtual;
    procedure HeaderSized(IsColumn: Boolean; AIndex: Integer); virtual;
    { The current cell or the selected ranges have changed. }
    procedure MoveSelection; virtual;
    { Gives the editor its font, its color and, over ACellRect, its place }
    procedure PrepareEditor(AEditor: TCustomEdit; ACellRect: TRect); virtual;
    { Whether the text can go into the cell. When not, it tells the user why. }
    function ValidateEdit(const AText: String; AShowError: Boolean): Boolean; virtual;

    procedure AdvanceCell(AShift: TShiftState); virtual;
    function CanEditShow: Boolean; override;
    procedure CellHintsChanged;
    procedure CheckSelection;
    { Tells the descendant about the selection, also when it is the same as before }
    procedure SelectionChanged;
    procedure Click; override;
    procedure ColRowToOffset(IsCol, Relative: Boolean; Index: Integer;
      out StartPos, EndPos: Integer);
    procedure DoExit; override;
    { Where the cells are, without the border and the scroll bars }
    function GridRect: TRect;
    function GetFirstVisibleColumn: Integer;
    function GetFirstVisibleRow: Integer;
    function GetLastVisibleColumn: Integer;
    function GetLastVisibleRow: Integer;
    function GetGridDrawState(ACol, ARow: Integer): TGridDrawState;
    function HeaderEdge(X, Y: Integer; out IsColumn: Boolean; out Index: Integer): Boolean;
    procedure InvalidateGrid;
    function IsCellSelected(ACol, ARow: Integer): Boolean;
    procedure ShowInView(ACol, ARow: Integer);
    { Cells run from left to right, always. }
    function IsRightToLeft: Boolean;
    procedure KeyDown(var Key: Word; Shift: TShiftState); override;
    function IsUpdating: Boolean;
    procedure Loaded; override;
    { All properties from the form file are there. }
    procedure LoadedFromForm; virtual;
    procedure MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    procedure MouseMove(Shift: TShiftState; X, Y: Integer); override;
    procedure MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer); override;
    function IsCurrentCell(ACol, ARow: Integer): Boolean;
    procedure MoveExtend(Relative: Boolean; DCol, DRow: Integer);
    procedure Paint; override;
    function SelectCell(ACol, ARow: Integer): Boolean; override;
    procedure TextComposition(const S: String); override;
    procedure TextInput(const S: String); override;
    procedure ViewChanged; override;
    { The cells in view, also those that are only partly }
    function VisibleGrid: TRect;
    property AutoAdvance: TAutoAdvance read FAutoAdvance write FAutoAdvance default aaDown;
    { Shows comments and links of the cell under the mouse as a hint }
    property CellHints: Boolean read FCellHints write FCellHints default True;
    property EditorLineMode: TsEditorLineMode read FLineMode write SetEditorLineMode
      default elmSingleLine;
    property OnEditingDone: TNotifyEvent read FOnEditingDone write FOnEditingDone;
    property OnGetCellHint: TGetCellHintEvent read FOnGetCellHint write FOnGetCellHint;
    property OnHeaderSized: THeaderSizedEvent read FOnHeaderSized write FOnHeaderSized;
    property OnPrepareCanvas: TOnPrepareCanvasEvent read FOnPrepareCanvas write FOnPrepareCanvas;
    property OnSelection: TOnSelectEvent read FOnSelection write FOnSelection;
  public
    constructor Create(AOwner: TComponent); override;
    { Many changes of sizes and counts belong between these calls. }
    procedure BeginUpdate;
    procedure EndUpdate;
    function CellRect(ACol, ARow: Integer): TRect; overload;
    function CellRect(ACol1, ARow1, ACol2, ARow2: Integer): TRect; overload;
    procedure ClearSelections;
    { Closes the editor. Returns False when the text cannot go into the cell. }
    function EndEdit(AAccept: Boolean): Boolean;
    function HasMultiSelection: Boolean;
    function MouseToCell(const P: TPoint): TPoint; overload;
    function SelectedRange(AIndex: Integer): TGridRect;
    function SelectedRangeCount: Integer;
    { The open editor, or nil }
    function Editor: TCustomEdit;
    property EditorMode: Boolean read FEditorMode write SetEditorMode;
    property RangeSelectMode: TRangeSelectMode read FRangeSelectMode write FRangeSelectMode
      default rsmMulti;
    property Selection: TGridRect read GetSelection write SetSelection;
    property SortOrder: TSortOrder read FSortOrder write FSortOrder default soAscending;
    { How far the cells are scrolled, in pixels }
    property TopLeftPx: TPoint read GetTopLeftPx;
  end;

const
  { Between the edge of a cell and its text }
  constCellPadding = 3;

function GridRectOf(ALeft, ATop, ARight, ABottom: Integer): TGridRect;

implementation

uses
  Math, fpsCanvas, fpsPost;

const
  MULTI_KEYS = [ssCtrl, ssCommand];

type
  TWinControlAccess = class(TWinControl);

function GridRectOf(ALeft, ATop, ARight, ABottom: Integer): TGridRect;
begin
  Result.Left := ALeft;
  Result.Top := ATop;
  Result.Right := ARight;
  Result.Bottom := ABottom;
end;

{ TsStringCellEditor }

constructor TsStringCellEditor.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FGrid := AOwner as TsGridBase;
  AutoSize := false;
  AutoSelect := false;
  BorderStyle := bsNone;
  Visible := false;
end;

procedure TsStringCellEditor.Change;
begin
  inherited Change;
  FGrid.EditorChanged(Text);
end;

procedure TsStringCellEditor.DoExit;
begin
  inherited DoExit;
  FGrid.EditorExit;
end;

procedure TsStringCellEditor.KeyDown(var Key: Word; Shift: TShiftState);
begin
  FGrid.EditorKeyDown(Key, Shift);
end;

procedure TsStringCellEditor.KeyPress(var Key: Char);
begin
  FGrid.EditorKeyPress(Key);
end;

function TsStringCellEditor.WantsKey(Key: Word; Shift: TShiftState): Boolean;
begin
  Result := FGrid.EditorWantsKey(Key) or inherited WantsKey(Key, Shift);
end;

{ TsMultilineStringCellEditor }

constructor TsMultilineStringCellEditor.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FGrid := AOwner as TsGridBase;
  AutoSelect := false;
  BorderStyle := bsNone;
  WantReturns := false;
  Visible := false;
end;

procedure TsMultilineStringCellEditor.Change;
begin
  inherited Change;
  FGrid.EditorChanged(Text);
end;

procedure TsMultilineStringCellEditor.DoExit;
begin
  inherited DoExit;
  FGrid.EditorExit;
end;

procedure TsMultilineStringCellEditor.KeyDown(var Key: Word; Shift: TShiftState);
begin
  if (Key = vkReturn) and (ssAlt in Shift) then
  begin
    SelText := LineEnding;
    Key := 0;
  end;
  { These are for the lines of the text. }
  if (Key in [vkUp, vkDown, vkPrior, vkNext]) or ((Key = vkReturn) and (ssCtrl in Shift)) then
    exit;
  FGrid.EditorKeyDown(Key, Shift);
end;

procedure TsMultilineStringCellEditor.KeyPress(var Key: Char);
begin
  FGrid.EditorKeyPress(Key);
end;

function TsMultilineStringCellEditor.WantsKey(Key: Word; Shift: TShiftState): Boolean;
begin
  Result := FGrid.EditorWantsKey(Key) or inherited WantsKey(Key, Shift);
end;

{ TsGridBase }

constructor TsGridBase.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FAutoAdvance := aaDown;
  FCellHints := true;
  FHintCell := Point(-1, -1);
  FRangeSelectMode := rsmMulti;
  FSizedIndex := -1;
  { The sizes belong to the worksheet. }
  FSaveCellExtents := false;
  { Cells lie side by side. Their lines are drawn into them. }
  GridLineWidth := 0;
end;

{ Every change of a size updates the scroll bars, which takes too long for the rows of a large
  worksheet. The grid does not do that while it is being loaded, and it does it once then. }
procedure TsGridBase.BeginUpdate;
begin
  inc(FUpdateCount);
  if (FUpdateCount = 1) and not (csLoading in ComponentState) then
  begin
    FUpdateLoading := true;
    Loading;
  end;
end;

procedure TsGridBase.EndUpdate;
begin
  if FUpdateCount = 0 then
    exit;
  dec(FUpdateCount);
  if (FUpdateCount = 0) and FUpdateLoading then
  begin
    FUpdateLoading := false;
    FUpdateEnding := true;
    try
      Loaded;
    finally
      FUpdateEnding := false;
    end;
  end;
end;

procedure TsGridBase.Loaded;
begin
  inherited Loaded;
  if not FUpdateEnding then
    LoadedFromForm;
end;

procedure TsGridBase.LoadedFromForm;
begin
end;

function TsGridBase.IsUpdating: Boolean;
begin
  Result := FUpdateLoading;
end;

procedure TsGridBase.InvalidateGrid;
begin
  if FUpdateCount = 0 then
    Invalidate;
end;

function TsGridBase.IsRightToLeft: Boolean;
begin
  Result := false;
end;

{ Places }

function TsGridBase.GridRect: TRect;
var
  border: Integer;
begin
  border := ord(BorderStyle <> bsNone);
  Result.Left := border;
  Result.Top := border;
  Result.Right := Max(ViewSize.X, border);
  Result.Bottom := Max(ViewSize.Y, border);
end;

{ Relative places are those in the window. A column or row that is scrolled away has one that is
  above the first one in view. Others are those without any scrolling. }
procedure TsGridBase.ColRowToOffset(IsCol, Relative: Boolean; Index: Integer;
  out StartPos, EndPos: Integer);

  function Size(I: Integer): Integer;
  begin
    if IsCol then
      Result := inherited ColWidths[I]
    else
      Result := inherited RowHeights[I];
  end;

var
  i, fixedCount, first: Integer;
begin
  if IsCol then
  begin
    fixedCount := FixedCols;
    first := LeftCol;
  end else
  begin
    fixedCount := FixedRows;
    first := TopRow;
  end;
  StartPos := ord(BorderStyle <> bsNone);
  if not Relative or (Index < fixedCount) then
    for i := 0 to Index - 1 do
      inc(StartPos, Size(i))
  else
  begin
    for i := 0 to fixedCount - 1 do
      inc(StartPos, Size(i));
    for i := first to Index - 1 do
      inc(StartPos, Size(i));
    for i := Index to first - 1 do
      dec(StartPos, Size(i));
  end;
  EndPos := StartPos + Size(Index);
end;

function TsGridBase.CellRect(ACol, ARow: Integer): TRect;
begin
  Result := CellRect(ACol, ARow, ACol, ARow);
end;

function TsGridBase.CellRect(ACol1, ARow1, ACol2, ARow2: Integer): TRect;
var
  tmp: Integer;
begin
  ColRowToOffset(true, true, Min(ACol1, ACol2), Result.Left, tmp);
  ColRowToOffset(true, true, Max(ACol1, ACol2), tmp, Result.Right);
  ColRowToOffset(false, true, Min(ARow1, ARow2), Result.Top, tmp);
  ColRowToOffset(false, true, Max(ARow1, ARow2), tmp, Result.Bottom);
end;

function TsGridBase.GetTopLeftPx: TPoint;
var
  a, r, tmp: Integer;
begin
  ColRowToOffset(true, false, LeftCol, a, tmp);
  ColRowToOffset(true, true, LeftCol, r, tmp);
  Result.X := a - r;
  ColRowToOffset(false, false, TopRow, a, tmp);
  ColRowToOffset(false, true, TopRow, r, tmp);
  Result.Y := a - r;
end;

function TsGridBase.GetFirstVisibleColumn: Integer;
begin
  Result := LeftCol;
end;

function TsGridBase.GetFirstVisibleRow: Integer;
begin
  Result := TopRow;
end;

function TsGridBase.GetLastVisibleColumn: Integer;
var
  start, stop, edge: Integer;
begin
  edge := GridRect.Right;
  Result := LeftCol;
  ColRowToOffset(true, true, Result, start, stop);
  while (stop < edge) and (Result < ColCount - 1) do
  begin
    inc(Result);
    inc(stop, inherited ColWidths[Result]);
  end;
end;

function TsGridBase.GetLastVisibleRow: Integer;
var
  start, stop, edge: Integer;
begin
  edge := GridRect.Bottom;
  Result := TopRow;
  ColRowToOffset(false, true, Result, start, stop);
  while (stop < edge) and (Result < RowCount - 1) do
  begin
    inc(Result);
    inc(stop, inherited RowHeights[Result]);
  end;
end;

function TsGridBase.VisibleGrid: TRect;
begin
  Result := Rect(GetFirstVisibleColumn, GetFirstVisibleRow, GetLastVisibleColumn, GetLastVisibleRow);
end;

function TsGridBase.MouseToCell(const P: TPoint): TPoint;
var
  c, r: Integer;
begin
  MouseToCell(P.X, P.Y, c, r);
  Result := Point(c, r);
end;

{ Whether the mouse is where it changes the size of a column or row, as the grid sees it }
function TsGridBase.HeaderEdge(X, Y: Integer; out IsColumn: Boolean; out Index: Integer): Boolean;
var
  start, stop: Integer;

  function IndexAt(APos: Integer): Integer;
  var
    i: Integer;
  begin
    if APos < 0 then
      exit(-1);
    for i := 0 to FixedRows + FixedCols + VisibleRowCount + VisibleColCount + 3 do
    begin
      if IsColumn then
      begin
        Result := i;
        if i >= FixedCols then
          Result := LeftCol + i - FixedCols;
        if Result >= ColCount then
          break;
      end else
      begin
        Result := i;
        if i >= FixedRows then
          Result := TopRow + i - FixedRows;
        if Result >= RowCount then
          break;
      end;
      ColRowToOffset(IsColumn, true, Result, start, stop);
      if start > APos then
        break;
      if APos < stop then
        exit;
    end;
    Result := -1;
  end;

  function Edge(APos: Integer): Integer;
  begin
    Result := IndexAt(APos - 3);
    if (Result >= 0) and (Result = IndexAt(APos + 3)) then
      Result := -1;
  end;

begin
  Index := -1;
  IsColumn := true;
  ColRowToOffset(false, true, TopRow, start, stop);
  if (goColSizing in Options) and (Y < start) then
    Index := Edge(X);
  if Index < 0 then
  begin
    IsColumn := false;
    ColRowToOffset(true, true, LeftCol, start, stop);
    if (goRowSizing in Options) and (X < start) then
      Index := Edge(Y);
  end;
  Result := Index >= 0;
end;

{ The selection }

function TsGridBase.GetSelection: TGridRect;
begin
  Result := inherited Selection;
end;

procedure TsGridBase.SetSelection(AValue: TGridRect);
begin
  if not EndEdit(true) then
    exit;
  FExtraRanges := nil;
  inherited Selection := AValue;
  CheckSelection;
end;

procedure TsGridBase.ClearSelections;
begin
  FExtraRanges := nil;
  CheckSelection;
end;

function TsGridBase.HasMultiSelection: Boolean;
begin
  Result := FExtraRanges <> nil;
end;

function TsGridBase.SelectedRangeCount: Integer;
begin
  Result := Length(FExtraRanges) + 1;
end;

{ The last one has the current cell. }
function TsGridBase.SelectedRange(AIndex: Integer): TGridRect;
begin
  if AIndex < Length(FExtraRanges) then
    Result := FExtraRanges[AIndex]
  else
    Result := Selection;
end;

function TsGridBase.IsCellSelected(ACol, ARow: Integer): Boolean;
var
  i: Integer;
begin
  Result := true;
  for i := 0 to SelectedRangeCount - 1 do
    with SelectedRange(i) do
      if (ACol >= Left) and (ACol <= Right) and (ARow >= Top) and (ARow <= Bottom) then
        exit;
  Result := false;
end;

function TsGridBase.GetGridDrawState(ACol, ARow: Integer): TGridDrawState;
begin
  Result := [];
  if (ACol < FixedCols) or (ARow < FixedRows) then
    Include(Result, gdFixed)
  else
  begin
    if IsCellSelected(ACol, ARow) then
      Include(Result, gdSelected);
    if (ACol = Col) and (ARow = Row) then
      Include(Result, gdFocused);
  end;
end;

{ Tells the descendant when something has changed since the last call }
procedure TsGridBase.CheckSelection;
var
  sel: TGridRect;
begin
  sel := Selection;
  if (Col = FOldCol) and (Row = FOldRow) and (Length(FExtraRanges) = FOldRanges) and
    (sel.Left = FOldSelection.Left) and (sel.Top = FOldSelection.Top) and
    (sel.Right = FOldSelection.Right) and (sel.Bottom = FOldSelection.Bottom)
  then
    exit;
  FOldCol := Col;
  FOldRow := Row;
  FOldRanges := Length(FExtraRanges);
  FOldSelection := sel;
  FComposition := '';
  MoveSelection;
  InvalidateGrid;
end;

procedure TsGridBase.SelectionChanged;
begin
  FOldCol := -1;
  CheckSelection;
end;

procedure TsGridBase.MoveSelection;
begin
  if Assigned(FOnSelection) and ([csLoading, csDestroying] * ComponentState = []) then
    FOnSelection(Self, Col, Row);
end;

{ The grid calls this after each move of the user. }
procedure TsGridBase.Click;
begin
  CheckSelection;
  inherited Click;
end;

{ The grid would scroll one by one until a cell is in view. That takes long when it is far away. }
procedure TsGridBase.ShowInView(ACol, ARow: Integer);

  function FirstFor(AIndex, AFixed, ARoom: Integer; ACols: Boolean): Integer;
  var
    i: Integer;

    function Size(I: Integer): Integer;
    begin
      if ACols then
        Result := inherited ColWidths[I]
      else
        Result := inherited RowHeights[I];
    end;

  begin
    for i := 0 to AFixed - 1 do
      dec(ARoom, Size(i));
    Result := AIndex;
    dec(ARoom, Size(AIndex));
    while (Result > AFixed) and (ARoom >= Size(Result - 1)) do
    begin
      dec(Result);
      dec(ARoom, Size(Result));
    end;
  end;

var
  first: Integer;
begin
  if ARow >= FixedRows then
  begin
    first := FirstFor(ARow, FixedRows, GridRect.Bottom - GridRect.Top, false);
    if ARow < TopRow then
      TopRow := ARow
    else if first > TopRow then
      TopRow := first;
  end;
  if ACol >= FixedCols then
  begin
    first := FirstFor(ACol, FixedCols, GridRect.Right - GridRect.Left, true);
    if ACol < LeftCol then
      LeftCol := ACol
    else if first > LeftCol then
      LeftCol := first;
  end;
end;

{ The grid asks this before each move of the user. }
function TsGridBase.SelectCell(ACol, ARow: Integer): Boolean;
begin
  Result := EndEdit(true) and inherited SelectCell(ACol, ARow);
  if Result then
    ShowInView(ACol, ARow);
end;

{ Whether MoveExtend to this cell would end at the current one. That is so for a frozen cell too
  when the first cell beside it is selected. }
function TsGridBase.IsCurrentCell(ACol, ARow: Integer): Boolean;
begin
  Result := (Max(ACol, FixedCols) = Col) and (Max(ARow, FixedRows) = Row);
end;

{ Moves without asking }
procedure TsGridBase.MoveExtend(Relative: Boolean; DCol, DRow: Integer);
begin
  if Relative then
  begin
    inc(DCol, Col);
    inc(DRow, Row);
  end;
  DCol := EnsureRange(DCol, Min(FixedCols, ColCount - 1), ColCount - 1);
  DRow := EnsureRange(DRow, Min(FixedRows, RowCount - 1), RowCount - 1);
  FExtraRanges := nil;
  ShowInView(DCol, DRow);
  MoveColRow(DCol, DRow, true, true);
  CheckSelection;
end;

function TsGridBase.CellRange(ACol, ARow: Integer): TGridRect;
begin
  Result := GridRectOf(ACol, ARow, ACol, ARow);
end;

{ Goes on after Return }
procedure TsGridBase.AdvanceCell(AShift: TShiftState);
var
  dc, dr, c, r: Integer;
  range: TGridRect;
begin
  dc := 0;
  dr := 0;
  case FAutoAdvance of
    aaNone: exit;
    aaDown: dr := 1;
    aaRight, aaRightDown, aaRightUp: dc := 1;
    aaLeft, aaLeftDown, aaLeftUp: dc := -1;
  end;
  if ssShift in AShift then
  begin
    dc := -dc;
    dr := -dr;
  end;
  range := CellRange(Col, Row);
  c := Col;
  r := Row;
  if dc > 0 then c := range.Right + 1;
  if dc < 0 then c := range.Left - 1;
  if dr > 0 then r := range.Bottom + 1;
  if dr < 0 then r := range.Top - 1;
  if (c >= ColCount) or (c < FixedCols) then
  begin
    if c < FixedCols then
      c := ColCount - 1
    else
      c := FixedCols;
    case FAutoAdvance of
      aaRightDown, aaLeftDown: if ssShift in AShift then dec(r) else inc(r);
      aaRightUp, aaLeftUp: if ssShift in AShift then inc(r) else dec(r);
      else exit;
    end;
  end;
  if (r < FixedRows) or (r >= RowCount) then
    exit;
  if SelectCell(c, r) then
    MoveExtend(false, c, r);
end;

{ Keys }

procedure TsGridBase.KeyDown(var Key: Word; Shift: TShiftState);
var
  range: TGridRect;
  c, r: Integer;
begin
  if (Key = vkReturn) and (Shift - [ssShift] = []) and (FAutoAdvance <> aaNone) then
  begin
    if Assigned(OnKeyDown) then
      OnKeyDown(Self, Key, Shift);
    if (Key = vkReturn) and EndEdit(true) then
    begin
      AdvanceCell(Shift);
      Key := 0;
    end;
    exit;
  end;

  if Key in [vkUp, vkDown, vkLeft, vkRight, vkPrior, vkNext, vkHome, vkEnd, vkTab] then
    if not (ssShift in Shift) then
      FExtraRanges := nil;

  { Over the cells that are merged with the current one }
  if (Key in [vkUp, vkDown, vkLeft, vkRight]) and (Shift * [ssShift, ssAlt, ssCtrl, ssCommand] = []) and
    not (goRowSelect in Options) then
  begin
    range := CellRange(Col, Row);
    if (range.Left <> range.Right) or (range.Top <> range.Bottom) then
    begin
      if Assigned(OnKeyDown) then
        OnKeyDown(Self, Key, Shift);
      c := Col;
      r := Row;
      case Key of
        vkUp: r := range.Top - 1;
        vkDown: r := range.Bottom + 1;
        vkLeft: c := range.Left - 1;
        vkRight: c := range.Right + 1;
        else exit;
      end;
      Key := 0;
      if (c >= FixedCols) and (c < ColCount) and (r >= FixedRows) and (r < RowCount) and
        SelectCell(c, r)
      then
        MoveExtend(false, c, r);
      exit;
    end;
  end;

  inherited KeyDown(Key, Shift);
  CheckSelection;
end;

{ The mouse }

procedure TsGridBase.MouseDown(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  cell: TPoint;
  isCol: Boolean;
  idx: Integer;
  noEditing: Boolean;
begin
  FSizedIndex := -1;
  noEditing := false;
  if FSkipMouseDown then
  begin
    FSkipMouseDown := false;
    exit;
  end;
  if (Button = mbLeft) and HeaderEdge(X, Y, isCol, idx) then
  begin
    FSizedIndex := idx;
    FSizedIsColumn := isCol;
    if isCol then
      FSizedOldSize := inherited ColWidths[idx]
    else
      FSizedOldSize := inherited RowHeights[idx];
  end
  else if Button = mbLeft then
  begin
    cell := MouseToCell(Point(X, Y));
    if (cell.X >= FixedCols) and (cell.Y >= FixedRows) and not (ssShift in Shift) then
      if (FRangeSelectMode = rsmMulti) and (goRangeSelect in Options) and
        (Shift * MULTI_KEYS <> []) then
      begin
        SetLength(FExtraRanges, Length(FExtraRanges) + 1);
        FExtraRanges[High(FExtraRanges)] := Selection;
      end else
        FExtraRanges := nil;
    { The grid of the VCL edits the current cell at a click. Here that takes a double click, so
      that the mouse can select from the current cell on. }
    noEditing := (goEditing in Options) and (cell.X = Col) and (cell.Y = Row) and
      not (ssDouble in Shift);
  end;
  if noEditing then
  begin
    FClickOptions := Options;
    Options := Options - [goEditing];
  end;
  try
    inherited MouseDown(Button, Shift, X, Y);
  finally
    if noEditing then
      Options := FClickOptions;
  end;
  CheckSelection;
end;

procedure TsGridBase.MouseMove(Shift: TShiftState; X, Y: Integer);
var
  size, old: Integer;
begin
  if FSizedIndex >= 0 then
  begin
    if FSizedIsColumn then
      old := inherited ColWidths[FSizedIndex]
    else
      old := inherited RowHeights[FSizedIndex];
    inherited MouseMove(Shift, X, Y);
    if FSizedIsColumn then
      size := inherited ColWidths[FSizedIndex]
    else
      size := inherited RowHeights[FSizedIndex];
    if size <> old then
      HeaderSizing(FSizedIsColumn, FSizedIndex, size);
    exit;
  end;
  inherited MouseMove(Shift, X, Y);
  CheckSelection;
  if Shift * [ssLeft, ssRight, ssMiddle] = [] then
    UpdateCellHint(X, Y);
end;

procedure TsGridBase.MouseUp(Button: TMouseButton; Shift: TShiftState; X, Y: Integer);
var
  idx, size: Integer;
begin
  idx := FSizedIndex;
  FSizedIndex := -1;
  inherited MouseUp(Button, Shift, X, Y);
  if idx >= 0 then
  begin
    if FSizedIsColumn then
      size := inherited ColWidths[idx]
    else
      size := inherited RowHeights[idx];
    if size <> FSizedOldSize then
      HeaderSized(FSizedIsColumn, idx);
  end;
  CheckSelection;
end;

{ Called by the descendant for a double click at (X, Y) }
procedure TsGridBase.AutoAdjustHeader(IsColumn: Boolean; AIndex: Integer);
begin
  { The press of the button that comes next is part of the double click. }
  FSkipMouseDown := true;
end;

procedure TsGridBase.HeaderSizing(IsColumn: Boolean; AIndex, ASize: Integer);
begin
end;

procedure TsGridBase.HeaderSized(IsColumn: Boolean; AIndex: Integer);
begin
  if Assigned(FOnHeaderSized) then
    FOnHeaderSized(Self, IsColumn, AIndex);
end;

{ Hints }

function TsGridBase.GetCellHintText(ACol, ARow: Integer): String;
begin
  Result := '';
  if Assigned(FOnGetCellHint) then
    FOnGetCellHint(Self, ACol, ARow, Result);
end;

procedure TsGridBase.CellHintsChanged;
begin
  FHintCell := Point(-1, -1);
end;

{ The hint of the cell takes the place of that of the grid as long as the mouse is there. }
procedure TsGridBase.UpdateCellHint(X, Y: Integer);
var
  cell: TPoint;
  s: String;
begin
  if not FCellHints or not ShowHint or (csDesigning in ComponentState) then
    exit;
  cell := MouseToCell(Point(X, Y));
  if (cell.X = FHintCell.X) and (cell.Y = FHintCell.Y) then
    exit;
  FHintCell := cell;
  s := '';
  if (cell.X >= 0) and (cell.Y >= 0) then
    s := GetCellHintText(cell.X, cell.Y);
  if s <> '' then
  begin
    if not FHintSaved then
      FOwnHint := Hint;
    FHintSaved := true;
    Hint := s;
  end
  else if FHintSaved then
  begin
    FHintSaved := false;
    Hint := FOwnHint;
  end;
end;

{ The editor }

function TsGridBase.Editor: TCustomEdit;
begin
  if FEditorMode then
    Result := FEditor
  else
    Result := nil;
end;

procedure TsGridBase.SetEditorLineMode(AValue: TsEditorLineMode);
begin
  if FLineMode = AValue then
    exit;
  EndEdit(true);
  FLineMode := AValue;
  FreeAndNil(FEditor);
end;

procedure TsGridBase.SetEditorMode(AValue: Boolean);
begin
  if AValue then
    ShowEditor
  else
    EndEdit(true);
end;

{ The grid asks this when it wants to show its own editor. This one is shown instead. }
function TsGridBase.CanEditShow: Boolean;
begin
  if inherited CanEditShow and CanEditModify then
    OpenEditor;
  Result := false;
end;

function TsGridBase.OpenEditor: Boolean;
var
  range: TGridRect;
begin
  if FEditorMode then
    exit(true);
  Result := false;
  if (Col < FixedCols) or (Row < FixedRows) then
    exit;
  if FEditor = nil then
  begin
    if FLineMode = elmMultiLine then
      FEditor := TsMultilineStringCellEditor.Create(Self)
    else
      FEditor := TsStringCellEditor.Create(Self);
    InsertInternal(FEditor);
  end;
  FComposition := '';
  ShowInView(Col, Row);
  FEditCol := Col;
  FEditRow := Row;
  FOldEditText := GetEditText(Col, Row);
  FEditor.Text := FOldEditText;
  FEditorMode := true;
  range := CellRange(Col, Row);
  PrepareEditor(FEditor, CellRect(range.Left, range.Top, range.Right, range.Bottom));
  FEditor.Visible := true;
  if FEditor.CanFocus then
    FEditor.SetFocus;
  FEditor.SelStart := Length(UTF8Decode(FOldEditText));
  Result := true;
end;

procedure TsGridBase.PrepareEditor(AEditor: TCustomEdit; ACellRect: TRect);
begin
  AEditor.BoundsRect := ACellRect;
end;

function TsGridBase.EndEdit(AAccept: Boolean): Boolean;
var
  s: String;
  hadFocus: Boolean;
begin
  Result := true;
  if not FEditorMode then
    exit;
  s := FEditor.Text;
  if AAccept and (s <> FOldEditText) and not ValidateEdit(s, true) then
  begin
    if FEditor.CanFocus and not FEditor.Focused then
      FEditor.SetFocus;
    exit(false);
  end;
  FEditorMode := false;
  FClosingEditor := true;
  try
    hadFocus := FEditor.Focused;
    FEditor.Visible := false;
    if hadFocus and CanFocus then
      SetFocus;
  finally
    FClosingEditor := false;
  end;
  if AAccept and (s <> FOldEditText) then
    AcceptEdit(FEditCol, FEditRow, s);
  InvalidateGrid;
  if Assigned(FOnEditingDone) and not (csDestroying in ComponentState) then
    FOnEditingDone(Self);
end;

procedure TsGridBase.AcceptEdit(ACol, ARow: Integer; const AText: String);
begin
end;

function TsGridBase.ValidateEdit(const AText: String; AShowError: Boolean): Boolean;
begin
  Result := true;
end;

procedure TsGridBase.EditorChanged(const AText: String);
begin
  if FEditorMode then
    SetEditText(FEditCol, FEditRow, AText);
end;

{ Another control has got the keyboard. }
procedure TsGridBase.EditorExit;
begin
  if not FEditorMode or FClosingEditor or (csDestroying in ComponentState) then
    exit;
  if ValidateEdit(FEditor.Text, false) then
    EndEdit(true)
  else
    { The message has to wait until the keyboard is there. }
    PostCall(Self, @RefuseExit);
end;

procedure TsGridBase.RefuseExit;
begin
  if FEditorMode and not FEditor.Focused then
    EndEdit(true);
end;

function TsGridBase.EditorWantsKey(Key: Word): Boolean;
begin
  Result := (Key in [vkReturn, vkEscape]) or ((Key = vkTab) and (goTabs in Options));
end;

procedure TsGridBase.EditorKeyDown(var Key: Word; Shift: TShiftState);
begin
  case Key of
    vkEscape:
      begin
        if Assigned(OnKeyDown) then
          OnKeyDown(Self, Key, Shift);
        if Key = vkEscape then
          EndEdit(false);
        Key := 0;
      end;
    vkReturn:
      begin
        if Assigned(OnKeyDown) then
          OnKeyDown(Self, Key, Shift);
        if (Key = vkReturn) and EndEdit(true) then
          AdvanceCell(Shift);
        Key := 0;
      end;
    vkUp, vkDown, vkPrior, vkNext:
      begin
        if EndEdit(true) then
          KeyDown(Key, Shift);
        Key := 0;
      end;
    vkTab:
      if goTabs in Options then
      begin
        if EndEdit(true) then
          KeyDown(Key, Shift);
        Key := 0;
      end;
    else
      if Assigned(OnKeyDown) then
        OnKeyDown(Self, Key, Shift);
  end;
end;

procedure TsGridBase.EditorKeyPress(var Key: Char);
begin
  if Assigned(OnKeyPress) then
    OnKeyPress(Self, Key);
end;

{ The part of a letter that an input method still works on, before the editor opens. The text of
  the grid itself cannot be asked for it. }
procedure TsGridBase.TextComposition(const S: String);
begin
  inherited TextComposition(S);
  if FEditorMode or not CanEditModify then
    FComposition := ''
  else
    FComposition := S;
end;

procedure TsGridBase.TextInput(const S: String);
begin
  FComposition := '';
  if not CanEditModify or (S = '') then
    exit;
  ShowEditor;
  if FEditorMode then
  begin
    { Text over a cell takes the place of what is in it. }
    FEditor.Text := S;
    FEditor.SelStart := Length(UTF8Decode(S));
  end;
end;

procedure TsGridBase.DoExit;
begin
  FComposition := '';
  inherited DoExit;
end;

{ The grid was scrolled, or sizes have changed. }
procedure TsGridBase.ViewChanged;
var
  range: TGridRect;
begin
  inherited ViewChanged;
  if not FEditorMode then
    exit;
  range := CellRange(FEditCol, FEditRow);
  if (FEditCol < LeftCol) or (FEditRow < TopRow) then
    { Out of view, but it keeps the keyboard }
    FEditor.SetBounds(-200, -200, 100, 20)
  else
    PrepareEditor(FEditor, CellRect(range.Left, range.Top, range.Right, range.Bottom));
end;

{ Painting }

procedure TsGridBase.DrawAllRows;
begin
end;

procedure TsGridBase.Paint;

  procedure DrawComposition;
  var
    R: TRect;
    y: Integer;
  begin
    if (FComposition = '') or (Col < LeftCol) or (Row < TopRow) then
      exit;
    with CellRange(Col, Row) do
      R := CellRect(Left, Top, Right, Bottom);
    Canvas.Font := Font;
    Canvas.Brush.Style := bsSolid;
    Canvas.Brush.Color := Color;
    Canvas.FillRect(R);
    y := R.Top + (R.Bottom - R.Top - Canvas.TextHeight(FComposition)) div 2;
    Canvas.Brush.Style := bsClear;
    Canvas.TextRect(R, R.Left + 4, y, FComposition);
    Canvas.Pen.Style := psSolid;
    Canvas.Pen.Width := 1;
    Canvas.Pen.Color := Font.Color;
    DrawLine(Canvas, R.Left + 4, R.Bottom - 2,
      Min(R.Right, R.Left + 4 + Canvas.TextWidth(FComposition)), R.Bottom - 2);
    Canvas.Brush.Style := bsSolid;
    Canvas.Brush.Color := clHighlight;
    Canvas.FrameRect(R);
  end;

var
  area: TRect;
begin
  Canvas.Brush.Style := bsSolid;
  Canvas.Brush.Color := Color;
  Canvas.FillRect(ClientRect);
  area := GridRect;
  if FUpdateCount = 0 then
  begin
    BeginClip(Canvas, area);
    try
      DrawAllRows;
      DrawComposition;
    finally
      EndClip(Canvas);
    end;
  end;
  { The corner between the scroll bars }
  Canvas.Brush.Style := bsSolid;
  if (ClientWidth - area.Right > 1) and (ClientHeight - area.Bottom > 1) then
  begin
    Canvas.Brush.Color := clBtnFace;
    Canvas.FillRect(Rect(area.Right, area.Bottom, ClientWidth, ClientHeight));
  end;
  if BorderStyle <> bsNone then
  begin
    Canvas.Brush.Color := clActiveBorder;
    Canvas.FrameRect(ClientRect);
  end;
end;

end.
