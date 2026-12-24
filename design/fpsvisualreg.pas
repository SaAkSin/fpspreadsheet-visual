{ Puts the components of FPSpreadsheet in the palette of Arti Studio, and gives them their editors.
  Programs do not use this unit.

  This file is part of the package of FPSpreadsheet for Arti Studio, and has the same license.
  See COPYING.modifiedLGPL.txt. }
unit fpsVisualReg;

interface

procedure Register;

implementation

{$R FPSpreadsheetVisual.dcr}

uses
  SysUtils, Classes, Vcl.Dialogs, DesignIntf, DesignEditors, fpsActionsEditor,
  { The formats that the FileName of a workbook source can have }
  fpsAllFormats,
  fpsTypes, fpsReaderWriter, fpSpreadsheetCtrls, fpSpreadsheetGrid, fpSpreadsheetChart,
  fpsActions;

type
  { A double click, and the first command of the popup menu }
  TWorkbookSourceEditor = class(TComponentEditor)
  public
    procedure ExecuteVerb(Index: Integer); override;
    function GetVerb(Index: Integer): string; override;
    function GetVerbCount: Integer; override;
  end;

  { A spreadsheet file }
  TSpreadsheetFileProperty = class(TStringProperty)
  public
    procedure Edit; override;
    function GetAttributes: TPropertyAttributes; override;
  end;

{ TWorkbookSourceEditor }

procedure TWorkbookSourceEditor.ExecuteVerb(Index: Integer);
begin
  ShowActions(Component as TsWorkbookSource, Designer);
end;

function TWorkbookSourceEditor.GetVerb(Index: Integer): string;
begin
  Result := 'Add actions...';
end;

function TWorkbookSourceEditor.GetVerbCount: Integer;
begin
  Result := 1;
end;

{ TSpreadsheetFileProperty }

procedure TSpreadsheetFileProperty.Edit;
var
  Dialog: TOpenDialog;
begin
  Dialog := TOpenDialog.Create(nil);
  try
    Dialog.Filter := GetFileFormatFilter('|', ';', faRead, [], True, True);
    Dialog.FileName := GetValue;
    if Dialog.Execute then
      SetValue(Dialog.FileName);
  finally
    Dialog.Free;
  end;
end;

function TSpreadsheetFileProperty.GetAttributes: TPropertyAttributes;
begin
  Result := [paDialog, paMultiSelect, paRevertable];
end;

procedure Register;
var
  I: Integer;
begin
  RegisterComponents('FPSpreadsheet', [TsWorkbookSource, TsWorkbookTabControl,
    TsWorksheetIndicator, TsWorksheetGrid, TsCellEdit, TsCellIndicator, TsCellCombobox,
    TsSpreadsheetInspector, TsWorkbookChartLink, TsWorkbookChartSource]);
  for I := Low(SpreadsheetActions) to High(SpreadsheetActions) do
    RegisterNoIcon([SpreadsheetActions[I]]);
  RegisterComponentEditor(TsWorkbookSource, TWorkbookSourceEditor);
  RegisterPropertyEditor(TypeInfo(TFileName), TsWorkbookSource, 'FileName',
    TSpreadsheetFileProperty);
end;

end.
