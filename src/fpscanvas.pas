{ Drawing that the canvas of the VCL does not have: turned text, small patterns, and clipping.

  This unit is new, it does not come from FPSpreadsheet.

  LICENSE: See the file COPYING.modifiedLGPL.txt. }
unit fpsCanvas;

{$mode objfpc}{$H+}

interface

uses
  Types, SysUtils, Classes, Vcl.Graphics,
  fpsTypes;

{ Text that goes up, with its left side at the left of (X, Y), or down, with its left side at
  the right of it. This is what the LCL draws with an orientation of 900 and -900. }
procedure DrawTextUp(ACanvas: TCanvas; X, Y: Integer; const AText: String);
procedure DrawTextDown(ACanvas: TCanvas; X, Y: Integer; const AText: String);

{ Fills a rectangle with a pattern of spreadsheets. }
procedure FillWithPattern(ACanvas: TCanvas; const ARect: TRect; AStyle: TsFillStyle;
  AFgColor, ABgColor: TColor);

{ A line without its last point, as TCanvas.Line of the LCL draws it }
procedure DrawLine(ACanvas: TCanvas; X1, Y1, X2, Y2: Integer);

{ Everything drawn between the two calls stays in the rectangle. The calls can be nested. }
procedure BeginClip(ACanvas: TCanvas; const ARect: TRect);
procedure EndClip(ACanvas: TCanvas);

implementation

uses
  Math, Vcl.Backend, LCLType, LCLIntf;

const
  { Text for turning is drawn so many times larger, for screens with fine pixels. }
  TEXT_ZOOM = 3;
  { The size of a tile made of patterns. All patterns fit into it. }
  TILE_SIZE = 64;

function TextAscent(ACanvas: TCanvas): Integer;
var
  metrics: TTextMetric;
  dc: HDC;
begin
  dc := GetDC(0);
  try
    SelectFont(dc, ACanvas.Font);
    GetTextMetrics(dc, metrics);
    Result := metrics.tmAscent;
  finally
    ReleaseDC(0, dc);
  end;
end;

procedure DrawTextUp(ACanvas: TCanvas; X, Y: Integer; const AText: String);
begin
  if AText = '' then
    exit;
  ACanvas.Context.DrawTextUpAt(X + TextAscent(ACanvas), Y, AText, ACanvas.Font.Spec,
    Abs(ACanvas.Font.Height));
end;

{ The system only turns text the other way. So this is a picture of it, whose alpha values are
  how much the text covers. }
procedure DrawTextDown(ACanvas: TCanvas; X, Y: Integer; const AText: String);
var
  source, turned: TBitmap;
  ext: TSize;
  row, col: Integer;
  clr: TColor;
  p, q: PByte;
begin
  if AText = '' then
    exit;
  source := TBitmap.Create;
  turned := TBitmap.Create;
  try
    source.PixelFormat := pf32bit;
    source.Canvas.Font := ACanvas.Font;
    source.Canvas.Font.Height := ACanvas.Font.Height * TEXT_ZOOM;
    source.Canvas.Font.Color := clBlack;
    ext := source.Canvas.TextExtent(AText);
    if (ext.cx <= 0) or (ext.cy <= 0) then
      exit;
    source.SetSize(ext.cx, ext.cy);
    source.Canvas.Context.FillRect(Rect(0, 0, ext.cx, ext.cy), clWhite);
    source.Canvas.Context.DrawText(Rect(0, 0, ext.cx, ext.cy), AText, source.Canvas.Font.Spec,
      taLeftJustify, False);

    turned.PixelFormat := pf32bit;
    turned.AlphaFormat := afDefined;
    turned.SetSize(ext.cy, ext.cx);
    clr := ColorToRGB(ACanvas.Font.Color);
    for row := 0 to ext.cx - 1 do
    begin
      q := turned.ScanLine[row];
      for col := 0 to ext.cy - 1 do
      begin
        p := PByte(source.ScanLine[ext.cy - 1 - col]) + row * 4;
        q[0] := GetBValue(clr);
        q[1] := GetGValue(clr);
        q[2] := GetRValue(clr);
        q[3] := 255 - (p[0] + p[1] + p[2]) div 3;
        inc(q, 4);
      end;
    end;
    ACanvas.StretchDraw(
      Bounds(X - ext.cy div TEXT_ZOOM, Y, ext.cy div TEXT_ZOOM, ext.cx div TEXT_ZOOM), turned);
  finally
    turned.Free;
    source.Free;
  end;
end;

{ Whether the pattern has the foreground color at this place }
function PatternAt(AStyle: TsFillStyle; X, Y: Integer): Boolean;
begin
  if AStyle = fsGray6 then
  begin
    X := X mod 8;
    Y := Y mod 4;
    exit(((X = 0) and (Y = 0)) or ((X = 4) and (Y = 2)));
  end;
  X := X mod 4;
  Y := Y mod 4;
  case AStyle of
    fsSolidFill          : Result := True;
    fsGray75             : Result := X <> (Y mod 2) * 2;
    fsGray50             : Result := not Odd(X + Y);
    fsGray25             : Result := X = (Y mod 2) * 2;
    fsGray12             : Result := (X = Y) and not Odd(X);
    fsStripeHor          : Result := Y < 2;
    fsStripeVert         : Result := X < 2;
    fsStripeDiagUp       : Result := (X + Y) mod 4 in [0, 3];
    fsStripeDiagDown     : Result := (X - Y + 4) mod 4 in [0, 1];
    fsThinStripeHor      : Result := Y = 0;
    fsThinStripeVert     : Result := X = 0;
    fsThinStripeDiagUp   : Result := X + Y = 3;
    fsThinStripeDiagDown : Result := X = Y;
    fsHatchDiag          : Result := (X < 2) = (Y < 2);
    fsThinHatchDiag      : Result := (X = Y) or (X + Y = 2) and not Odd(X);
    fsThickHatchDiag     : Result := Odd(Y) or ((X < 2) = (Y = 0));
    fsThinHatchHor       : Result := (X = 0) or (Y = 0);
    else                   Result := False;
  end;
end;

var
  Tile: TBitmap = nil;
  TileStyle: TsFillStyle;
  TileFgColor, TileBgColor: TColor;

procedure NeedTile(AStyle: TsFillStyle; AFgColor, ABgColor: TColor);
var
  x, y: Integer;
  clr: TColor;
  p: PByte;
begin
  if (Tile <> nil) and (TileStyle = AStyle) and (TileFgColor = AFgColor) and
    (TileBgColor = ABgColor)
  then
    exit;
  if Tile = nil then
    Tile := TBitmap.Create;
  Tile.PixelFormat := pf32bit;
  Tile.SetSize(TILE_SIZE, TILE_SIZE);
  for y := 0 to TILE_SIZE - 1 do
  begin
    p := Tile.ScanLine[y];
    for x := 0 to TILE_SIZE - 1 do
    begin
      if PatternAt(AStyle, x, y) then
        clr := AFgColor
      else
        clr := ABgColor;
      p[0] := GetBValue(clr);
      p[1] := GetGValue(clr);
      p[2] := GetRValue(clr);
      p[3] := 255;
      inc(p, 4);
    end;
  end;
  TileStyle := AStyle;
  TileFgColor := AFgColor;
  TileBgColor := ABgColor;
end;

procedure FillWithPattern(ACanvas: TCanvas; const ARect: TRect; AStyle: TsFillStyle;
  AFgColor, ABgColor: TColor);
var
  x, y: Integer;
begin
  if (ARect.Right <= ARect.Left) or (ARect.Bottom <= ARect.Top) then
    exit;
  NeedTile(AStyle, ColorToRGB(AFgColor), ColorToRGB(ABgColor));
  BeginClip(ACanvas, ARect);
  try
    { The tiles lie on one raster, so that the patterns of neighbors fit together. }
    y := ARect.Top - (ARect.Top mod TILE_SIZE + TILE_SIZE) mod TILE_SIZE;
    while y < ARect.Bottom do
    begin
      x := ARect.Left - (ARect.Left mod TILE_SIZE + TILE_SIZE) mod TILE_SIZE;
      while x < ARect.Right do
      begin
        ACanvas.Draw(x, y, Tile);
        inc(x, TILE_SIZE);
      end;
      inc(y, TILE_SIZE);
    end;
  finally
    EndClip(ACanvas);
  end;
end;

procedure DrawLine(ACanvas: TCanvas; X1, Y1, X2, Y2: Integer);
begin
  ACanvas.MoveTo(X1, Y1);
  ACanvas.LineTo(X2, Y2);
end;

procedure BeginClip(ACanvas: TCanvas; const ARect: TRect);
begin
  ACanvas.Context.SaveState;
  ACanvas.Context.ClipRect(ARect);
end;

procedure EndClip(ACanvas: TCanvas);
begin
  ACanvas.Context.RestoreState;
end;

finalization
  FreeAndNil(Tile);

end.
