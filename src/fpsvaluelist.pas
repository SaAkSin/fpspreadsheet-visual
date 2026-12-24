{ A grid with names and values, for the spreadsheet inspector. It has what the inspector needs
  of the TValueListEditor of the LCL.

  This unit is new, it does not come from FPSpreadsheet.

  LICENSE: See the file COPYING.modifiedLGPL.txt. }
unit fpsValueList;

{$mode objfpc}{$H+}

interface

uses
  Classes, Types, Vcl.Graphics, Vcl.Controls, Vcl.Grids;

type
  TsValueList = class(TStringGrid)
  private
    FStrings: TStringList;
    function GetStrings: TStrings;
    procedure SetStrings(AValue: TStrings);
    procedure StringsChanged(Sender: TObject);
    procedure FitColumns;
  protected
    procedure DefineProperties(Filer: TFiler); override;
    procedure Resize; override;
    { The lines, each as Name=Value }
    property Strings: TStrings read GetStrings write SetStrings;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    procedure SetTitles(const AName, AValue: String);
  end;

implementation

uses
  Math;

constructor TsValueList.Create(AOwner: TComponent);
begin
  FStrings := TStringList.Create;
  FStrings.OnChange := @StringsChanged;
  inherited Create(AOwner);
  ColCount := 2;
  RowCount := 2;
  FixedCols := 0;
  FixedRows := 1;
  DefaultRowHeight := 20;
  DefaultColWidth := 150;
  Options := Options - [goEditing, goRangeSelect] + [goColSizing, goThumbTracking];
end;

destructor TsValueList.Destroy;
begin
  inherited Destroy;
  FStrings.Free;
end;

{ What the cells have comes from the workbook. }
procedure TsValueList.DefineProperties(Filer: TFiler);
begin
end;

{ The values take the place that the names leave. }
procedure TsValueList.FitColumns;
begin
  if ColCount = 2 then
    ColWidths[1] := Max(40, ClientWidth - ColWidths[0] - 2 * GridLineWidth);
end;

procedure TsValueList.Resize;
begin
  inherited Resize;
  FitColumns;
end;

function TsValueList.GetStrings: TStrings;
begin
  Result := FStrings;
end;

procedure TsValueList.SetStrings(AValue: TStrings);
begin
  FStrings.Assign(AValue);
end;

procedure TsValueList.SetTitles(const AName, AValue: String);
begin
  Cells[0, 0] := AName;
  Cells[1, 0] := AValue;
end;

procedure TsValueList.StringsChanged(Sender: TObject);
var
  i, p: Integer;
  s: String;
begin
  RowCount := Max(2, FStrings.Count + 1);
  if FStrings.Count = 0 then
  begin
    Cells[0, 1] := '';
    Cells[1, 1] := '';
  end;
  for i := 0 to FStrings.Count - 1 do
  begin
    s := FStrings[i];
    p := Pos('=', s);
    if p = 0 then
      p := Length(s) + 1;
    Cells[0, i + 1] := Copy(s, 1, p - 1);
    Cells[1, i + 1] := Copy(s, p + 1, MaxInt);
  end;
  FitColumns;
end;

end.
