{ What the IDE of Arti Studio makes of the package. It is given the .dpk. }
program DesignTests;

{$APPTYPE CONSOLE}

uses
  SysUtils, Classes, TypInfo, Vcl.Forms, Ide.Components, Ide.Icons, Ide.Packages, Ide.Designer,
  DesignIntf, DesignEditors, fpsActionsEditor, fpSpreadsheetCtrls,
  fpSpreadsheetGrid, fpSpreadsheetChart, fpsActions, fpsVisualReg;

var
  Failed: Integer;

procedure Check(const Name: string; Good: Boolean);
begin
  if Good then
    WriteLn('ok   ', Name)
  else
  begin
    WriteLn('FAIL ', Name);
    Inc(Failed);
  end;
end;

procedure TestPackage(const FileName: string);
var
  List: TPackageList;
  Item: TPackage;
  I: Integer;
begin
  List := TPackageList.Create;
  try
    Item := List.Add(FileName);
    Check('no error: ' + Item.Error, Item.Error = '');
    { The package manager brings these. }
    Check('missing: ' + Item.Missing.CommaText, Item.Missing.CommaText = 'LclCompat,TAChart');
    Check('unit with Register: ' + Item.RegisterUnits.CommaText,
      SameText(Item.RegisterUnits.CommaText, 'fpsVisualReg'));
    Check('pictures', Item.Icons.Count = 1);
    for I := 0 to Item.Icons.Count - 1 do
      LoadIcons(Item.Icons[I]);
  finally
    List.Free;
  end;
end;

procedure TestPalette;
var
  I, Count: Integer;
begin
  RegisterUnit('fpsVisualReg', Register);
  Check('no errors: ' + RegisterErrors, RegisterErrors = '');
  Count := 0;
  for I := 0 to High(PaletteItems) do
    if PaletteItems[I].Page = 'FPSpreadsheet' then
    begin
      Inc(Count);
      if FindIcon(PaletteItems[I].ComponentClass.ClassName) = nil then
        Check('picture of ' + PaletteItems[I].ComponentClass.ClassName, False);
    end;
  Check('components: ' + IntToStr(Count), Count = 10);
  Check('unit of the grid', SameText(UnitOfClass(TsWorksheetGrid), 'fpSpreadsheetGrid'));
  Check('unit of an action', SameText(UnitOfClass(TsMergeAction), 'fpsActions'));
end;

{ The window that adds actions, and the file name in the Object Inspector }
procedure TestActions(Designer: TFormDesigner);
var
  Source: TsWorkbookSource;
  Editor: IComponentEditor;
  Actions: TActionsForm;
  Link: IDesigner;
  Bold, Merge: TsSpreadsheetAction;
  Forms: Integer;
  Text: string;
begin
  Source := TsWorkbookSource(Designer.AddComponent(TsWorkbookSource, Designer.Form,
    Bounds(300, 300, 24, 24)));
  Link := Designer.Link;
  Editor := GetComponentEditor(Source, Link);
  Check('editor of a source', (Editor <> nil) and (Editor.GetVerbCount = 1));
  Check('command of a source: ' + Editor.GetVerb(0), Editor.GetVerb(0) = 'Add actions...');
  Forms := Screen.FormCount;
  Editor.Edit;
  Check('a window opens', Screen.FormCount = Forms + 1);
  Actions := ShowActions(Source, Link);
  Check('all actions are offered', Actions.List.Items.Count = Length(SpreadsheetActions));
  Bold := Actions.AddAction(TsFontStyleAction);
  Merge := Actions.AddAction(TsMergeAction);
  Check('name of an action: ' + Bold.Name, Bold.Name = 'sFontStyleAction1');
  Check('a new action list', Bold.ActionList <> nil);
  Check('one action list for both', Bold.ActionList = Merge.ActionList);
  Check('the source of the action', Bold.WorkbookSource = Source);
  Check('a new action is selected', Designer.IsSelected(Merge));
  Text := Designer.Text;
  Check('the form file has the action',
    Pos('object sFontStyleAction1: TsFontStyleAction', Text) > 0);
  Check('editor of the file name', FindPropertyEditor(Source, GetPropInfo(Source, 'FileName'))
    <> nil);
  Designer.Undo;
  Application.ProcessMessages;
  Check('the window closes with the form', Screen.FormCount = Forms);
end;

{ All components on a form, and the form file read again }
procedure TestDesigner;
var
  Form: TForm;
  Designer: TFormDesigner;
  Problems: TStringList;
  I: Integer;
  Text: string;
begin
  Form := TForm.CreateNew(nil);
  Problems := TStringList.Create;
  try
    Form.SetBounds(0, 0, 900, 700);
    Designer := TFormDesigner.Create(Form);
    Designer.Parent := Form;
    Designer.SetBounds(0, 0, 900, 700);
    Designer.LoadText('object Form1: TForm1' + LineEnding + '  ClientHeight = 600' + LineEnding +
      '  ClientWidth = 800' + LineEnding + 'end' + LineEnding, Problems);
    Form.Show;
    for I := 0 to High(PaletteItems) do
      if PaletteItems[I].Page = 'FPSpreadsheet' then
        Designer.AddComponent(PaletteItems[I].ComponentClass, Designer.Form,
          Bounds(8, 8 + 30 * (I mod 17), 200, 100));
    { Edits have the height of their font only after the first reading. }
    Designer.LoadText(Designer.Text, Problems);
    Text := Designer.Text;
    Check('no source inside the grid', Pos('internal', Text) = 0);
    Designer.LoadText(Text, Problems);
    Check('no problems: ' + Problems.Text, Problems.Count = 0);
    Check('the same form file', Designer.Text = Text);
    TestActions(Designer);
  finally
    Problems.Free;
    Form.Free;
  end;
end;

begin
  Application.Initialize;
  TestPackage(ParamStr(1));
  TestPalette;
  TestDesigner;
  if Failed > 0 then
  begin
    WriteLn(Failed, ' failed');
    Halt(1);
  end;
  WriteLn('All tests of the package for the IDE passed');
end.
