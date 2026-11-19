program compattest;

{ Uses VBS.ScriptControl the way code written against MSScriptControl_TLB does.
  To check the drop-in claim: in your own code only the unit name changes. }

{$IFDEF FPC}
  {$MODE DELPHI}
  {$H+}
{$ENDIF}
{$APPTYPE CONSOLE}

uses
  SysUtils, Classes, Variants, ActiveX, ComObj,
  VBS.Core in '..\src\VBS.Core.pas',
  VBS.Lexer in '..\src\VBS.Lexer.pas',
  VBS.Interp in '..\src\VBS.Interp.pas',
  VBS.Parser in '..\src\VBS.Parser.pas',
  VBS.Lib in '..\src\VBS.Lib.pas',
  VBS.Objects in '..\src\VBS.Objects.pas',
  VBS.Engine in '..\src\VBS.Engine.pas',
  VBS.ScriptControl in '..\src\VBS.ScriptControl.pas';   // was: MSScriptControl_TLB

type
  THandlers = class
    Errors: Integer;
    procedure OnError(Sender: TObject);
  end;

  TCalc = class(TVBSNativeObject)
  protected
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant; override;
  end;

var
  Fails: Integer = 0;

procedure THandlers.OnError(Sender: TObject);
begin
  Inc(Errors);
end;

function TCalc.CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant;
begin
  if SameText(Name, 'Twice') then
    Result := Double(Args[0]) * 2
  else
    MemberNotFound(Name);
end;

procedure Check(const What: string; Cond: Boolean);
begin
  if Cond then
    Writeln('PASS  ', What)
  else
  begin
    Writeln('FAIL  ', What);
    Inc(Fails);
  end;
end;

var
  SC: TScriptControl;
  H: THandlers;
  Params: Variant;
  PSA: PSafeArray;
  Empty: PSafeArray;
  V: OleVariant;
  Calc: IDispatch;
  Msg: string;
  Code: Integer;
  Mod1: IScriptModule;
begin
  H := THandlers.Create;
  SC := TScriptControl.Create(nil);
  try
    SC.Language := 'VBScript';
    SC.Timeout := 5000;
    SC.AllowUI := False;
    SC.OnError := H.OnError;
    Check('Language = VBScript', SC.Language = 'VBScript');
    Check('Timeout / AllowUI', (SC.Timeout = 5000) and (not SC.AllowUI));

    Calc := TCalc.Create;
    SC.AddObject('Calc', Calc, False);
    SC.AddCode('Function Add(a, b)' + #13#10 + '  Add = a + b' + #13#10 + 'End Function' + #13#10 +
               'Function Dbl(x)' + #13#10 + '  Dbl = Calc.Twice(x)' + #13#10 + 'End Function' + #13#10 +
               'Dim Greeting' + #13#10 + 'Greeting = "hi"');

    Params := VarArrayOf([40, 2]);
    PSA := PSafeArray(TVarData(Params).VArray);
    V := SC.Run('Add', PSA);
    Check('Run(Add, PSafeArray) = 42', V = 42);

    Params := VarArrayOf([21]);
    PSA := PSafeArray(TVarData(Params).VArray);
    Check('script calls injected object', SC.Run('Dbl', PSA) = 42);

    Empty := nil;
    Check('Eval', SC.Eval('Add(1, 2) * 3') = 9);
    SC.ExecuteStatement('Greeting = Greeting & "!"');
    Check('ExecuteStatement + Eval', SC.Eval('Greeting') = 'hi!');

    Check('Procedures.Count = 2', SC.Procedures.Count = 2);
    Check('Procedures.Item[1].Name', (SC.Procedures.Item[1].Name = 'Add') or (SC.Procedures.Item[1].Name = 'Dbl'));
    Check('Procedures.Item[''Add''].NumArgs = 2', SC.Procedures.Item['Add'].NumArgs = 2);
    Check('Procedures: HasReturnValue', SC.Procedures.Item['Add'].HasReturnValue);

    Check('Modules.Count = 1', SC.Modules.Count = 1);
    Check('Modules.Item[''Global''].Name', SC.Modules.Item['Global'].Name = 'Global');
    Check('Modules.Item[1].Eval', SC.Modules.Item[1].Eval('Add(2, 2)') = 4);
    Mod1 := SC.Modules.Add('Mod1', Unassigned);
    Mod1.AddCode('Function Three()' + #13#10 + '  Three = 3' + #13#10 + 'End Function');
    Check('Modules.Add + module Eval', Mod1.Eval('Three()') = 3);
    Check('Modules.Count = 2', SC.Modules.Count = 2);

    Check('CodeObject.Add(...)', Variant(SC.CodeObject).Add(5, 6) = 11);
    Check('CodeObject global variable', Variant(SC.CodeObject).Greeting = 'hi!');

    // errors are EOleException, like the real control
    Msg := '';
    Code := 0;
    try
      SC.Eval('1 / 0');
    except
      on E: EOleException do
      begin
        Msg := E.Message;
        Code := E.ErrorCode;
      end;
    end;
    Check('runtime error raises EOleException', Msg = 'Division by zero');
    Check('ErrorCode = $800A000B', Cardinal(Code) = $800A000B);
    Check('Error.Number = 11', SC.Error.Number = 11);
    Check('Error.Description', SC.Error.Description = 'Division by zero');
    Check('OnError fired', H.Errors = 1);

    try
      SC.AddCode('x = = 1');
    except
      on E: EOleException do ;
    end;
    Check('syntax error: Error.Line = 1', SC.Error.Line = 1);
    SC.Error.Clear;
    Check('Error.Clear', SC.Error.Number = 0);

    try
      SC.Language := 'JScript';
    except
      on E: EOleException do Msg := 'jscript refused';
    end;
    Check('other languages refused', Msg = 'jscript refused');

    SC.Reset;
    Check('Reset: procedures gone', SC.Procedures.Count = 0);

    Writeln;
    if Fails = 0 then
      Writeln('ALL COMPAT TESTS PASSED')
    else
      Writeln(Fails, ' TEST(S) FAILED');
  finally
    SC.Free;
    H.Free;
  end;
  if Fails > 0 then
    Halt(1);
end.
