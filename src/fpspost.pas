{ Runs a method after the current event of the user has been handled, as PostMessage does with
  the LCL. The call is dropped when its component is gone by then.

  This unit is new, it does not come from FPSpreadsheet.

  LICENSE: See the file COPYING.modifiedLGPL.txt. }
unit fpsPost;

{$mode objfpc}{$H+}

interface

uses
  Classes;

procedure PostCall(AComponent: TComponent; AMethod: TThreadMethod);

implementation

uses
  Vcl.Backend;

type
  TPostedCall = class(TComponent)
  private
    FTarget: TComponent;
    FMethod: TThreadMethod;
    procedure Run;
  protected
    procedure Notification(AComponent: TComponent; Operation: TOperation); override;
  end;

procedure TPostedCall.Run;
begin
  try
    if FTarget <> nil then
      FMethod();
  finally
    Free;
  end;
end;

procedure TPostedCall.Notification(AComponent: TComponent; Operation: TOperation);
begin
  inherited Notification(AComponent, Operation);
  if (Operation = opRemove) and (AComponent = FTarget) then
    FTarget := nil;
end;

procedure PostCall(AComponent: TComponent; AMethod: TThreadMethod);
var
  call: TPostedCall;
begin
  call := TPostedCall.Create(nil);
  call.FTarget := AComponent;
  call.FMethod := AMethod;
  AComponent.FreeNotification(call);
  Backend.Post(@call.Run);
end;

end.
