{ The window of the designer that adds the actions for spreadsheets to a form. Programs do not use
  this unit.

  This file is part of the package of FPSpreadsheet for Arti Studio, and has the same license.
  See COPYING.modifiedLGPL.txt. }
unit fpsActionsEditor;

interface

uses
  Classes, Vcl.Controls, Vcl.StdCtrls, Vcl.ActnList, Vcl.Forms, DesignIntf, DesignEditors,
  fpSpreadsheetCtrls, fpsActions;

type
  TsActionClass = class of TsSpreadsheetAction;

const
  SpreadsheetActions: array[0..20] of TsActionClass = (
    { Worksheets }
    TsWorksheetAddAction, TsWorksheetDeleteAction, TsWorksheetRenameAction,
    TsWorksheetZoomAction,
    { Cells and their formats }
    TsCopyAction, TsClearFormatAction, TsFontStyleAction, TsFontDialogAction,
    TsBackgroundColorDialogAction, TsHorAlignmentAction, TsVertAlignmentAction,
    TsTextRotationAction, TsWordwrapAction, TsNumberFormatAction, TsDecimalsAction,
    TsCellProtectionAction, TsCellBorderAction, TsNoCellBordersAction, TsCellCommentAction,
    TsCellHyperlinkAction, TsMergeAction);

type
  TActionsForm = class(TForm)
  private
    FDesigner: IDesigner;
    FSource: TsWorkbookSource;
    FList: TListBox;
    FButton: TButton;
    procedure AddClick(Sender: TObject);
    procedure FormClosed(Sender: TObject; var Action: TCloseAction);
  protected
    procedure Notification(AComponent: TComponent; Operation: TOperation); override;
  public
    constructor CreateFor(ASource: TsWorkbookSource; const ADesigner: IDesigner);
    destructor Destroy; override;
    { Puts an action in the first action list of the form, which is made when there is none }
    function AddAction(AClass: TsActionClass): TsSpreadsheetAction;
    property List: TListBox read FList;
  end;

{ The window for the source, which is opened when there is none }
function ShowActions(ASource: TsWorkbookSource; const ADesigner: IDesigner): TActionsForm;

implementation

uses
  SysUtils;

var
  Windows: TFPList;

function ShowActions(ASource: TsWorkbookSource; const ADesigner: IDesigner): TActionsForm;
var
  I: Integer;
begin
  for I := 0 to Windows.Count - 1 do
  begin
    Result := TActionsForm(Windows[I]);
    if Result.FSource = ASource then
    begin
      Result.Show;
      Result.BringToFront;
      Exit;
    end;
  end;
  Result := TActionsForm.CreateFor(ASource, ADesigner);
  Result.Show;
end;

{ TActionsForm }

constructor TActionsForm.CreateFor(ASource: TsWorkbookSource; const ADesigner: IDesigner);
var
  I: Integer;
begin
  inherited CreateNew(Application);
  Windows.Add(Self);
  FDesigner := ADesigner;
  FSource := ASource;
  FSource.FreeNotification(Self);
  Caption := 'Spreadsheet actions - ' + FSource.Name;
  Position := poScreenCenter;
  ClientWidth := 300;
  ClientHeight := 420;
  OnClose := FormClosed;
  FButton := TButton.Create(Self);
  FButton.Parent := Self;
  FButton.Caption := 'Add';
  FButton.SetBounds(10, 8, 82, 25);
  FButton.OnClick := AddClick;
  FList := TListBox.Create(Self);
  FList.Parent := Self;
  FList.SetBounds(10, 42, 280, 368);
  FList.Anchors := [akLeft, akTop, akRight, akBottom];
  FList.OnDblClick := AddClick;
  for I := Low(SpreadsheetActions) to High(SpreadsheetActions) do
    FList.Items.Add(SpreadsheetActions[I].ClassName);
  FList.ItemIndex := 0;
end;

destructor TActionsForm.Destroy;
begin
  Windows.Remove(Self);
  inherited Destroy;
end;

procedure TActionsForm.Notification(AComponent: TComponent; Operation: TOperation);
begin
  inherited Notification(AComponent, Operation);
  if (Operation = opRemove) and (AComponent = FSource) and
    not (csDestroying in ComponentState) then
  begin
    { The form was closed, or was read again. }
    FSource := nil;
    FDesigner := nil;
    FButton.Enabled := False;
    Release;
  end;
end;

function TActionsForm.AddAction(AClass: TsActionClass): TsSpreadsheetAction;
var
  Actions: TCustomActionList;
  I: Integer;
begin
  Result := nil;
  if FSource = nil then Exit;
  Actions := nil;
  for I := 0 to FDesigner.Root.ComponentCount - 1 do
    if (Actions = nil) and (FDesigner.Root.Components[I] is TCustomActionList) then
      Actions := TCustomActionList(FDesigner.Root.Components[I]);
  if Actions = nil then
    Actions := FDesigner.CreateComponent(TActionList, nil, 0, 0, 0, 0) as TActionList;
  Result := AClass.Create(FDesigner.Root);
  try
    Result.Name := FDesigner.UniqueName(AClass.ClassName);
    Result.ActionList := Actions;
    Result.WorkbookSource := FSource;
  except
    Result.Free;
    raise;
  end;
  FDesigner.SelectComponent(Result);
  FDesigner.Modified;
end;

procedure TActionsForm.AddClick(Sender: TObject);
begin
  if FList.ItemIndex >= 0 then
    AddAction(SpreadsheetActions[FList.ItemIndex]);
end;

procedure TActionsForm.FormClosed(Sender: TObject; var Action: TCloseAction);
begin
  Action := caFree;
end;

initialization
  Windows := TFPList.Create;

finalization
  Windows.Free;

end.
