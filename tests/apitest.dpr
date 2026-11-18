program apitest;

{ Exercises the TScriptControl-like API of TVBSEngine. }

{$IFDEF FPC}
  {$MODE DELPHI}
  {$H+}
{$ENDIF}
{$APPTYPE CONSOLE}

uses
  SysUtils, Classes, Variants,
  VBS.Core in '..\src\VBS.Core.pas',
  VBS.Lexer in '..\src\VBS.Lexer.pas',
  VBS.Interp in '..\src\VBS.Interp.pas',
  VBS.Parser in '..\src\VBS.Parser.pas',
  VBS.Lib in '..\src\VBS.Lib.pas',
  VBS.Objects in '..\src\VBS.Objects.pas',
  VBS.Engine in '..\src\VBS.Engine.pas';

type
  // An object injected into scripts. Any IDispatch works (TAutoObject, COM objects, ...);
  // here a TVBSNativeObject is used so that the test needs no COM registration.
  TCalc = class(TVBSNativeObject)
  public
    Total: Double;
  protected
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant; override;
  end;

  THandlers = class
    Echoed: string;
    ErrorCount: Integer;
    TimeoutCount: Integer;
    Engine: TVBSEngine;
    procedure Echo(Sender: TObject; const Text: string);
    procedure Error(Sender: TObject);
    procedure Timeout(Sender: TObject; var Continue: Boolean);
    function MakeCalc: IDispatch;
  end;

var
  Fails: Integer = 0;

function TCalc.CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant;
begin
  if SameText(Name, 'Add') then
  begin
    Total := Total + Double(Args[0]);
    Result := Total;
  end
  else if SameText(Name, 'Total') then
  begin
    if Kind = mkGet then Result := Total else Total := Double(Args[0]);
  end
  else
    MemberNotFound(Name);
end;

procedure THandlers.Echo(Sender: TObject; const Text: string);
begin
  Echoed := Echoed + Text;
end;

procedure THandlers.Error(Sender: TObject);
begin
  Inc(ErrorCount);
end;

procedure THandlers.Timeout(Sender: TObject; var Continue: Boolean);
begin
  Inc(TimeoutCount);
  Continue := TimeoutCount < 2;
end;

function THandlers.MakeCalc: IDispatch;
begin
  Result := TCalc.Create;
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
  VBS: TVBSEngine;
  H: THandlers;
  Calc: IDispatch;
  CalcObj: TCalc;
  V: Variant;
  Procs: TArray<TVBSProcedureInfo>;
  M: TVBSModuleRef;
  Raised: Boolean;
begin
  H := THandlers.Create;
  VBS := TVBSEngine.Create;
  H.Engine := VBS;
  try
    VBS.OnEcho := H.Echo;
    VBS.OnError := H.Error;
    VBS.OnTimeout := H.Timeout;

    VBS.AddCode('Function Add(a, b) : Add = a + b : End Function' + #13#10 +
                'Sub Hello(n) : WScript.Echo "Hello " & n : End Sub' + #13#10 +
                'Dim counter : counter = 10');
    V := VBS.Run('Add', [1, 2]);
    Check('Run Add(1,2) = 3', V = 3);
    VBS.Run('Hello', ['world']);
    Check('Echo event', H.Echoed = 'Hello world' + #13#10);
    Check('Eval expression', VBS.Eval('Add(3, 4) * 2 + counter') = 24);
    VBS.ExecuteStatement('counter = counter + 1');
    Check('ExecuteStatement changes global', VBS.Eval('counter') = 11);

    Procs := VBS.Procedures;
    Check('Procedures count = 2', Length(Procs) = 2);

    CalcObj := TCalc.Create;
    Calc := CalcObj;
    VBS.AddObject('Calc', Calc, False);
    VBS.Eval('Calc.Add(5)');
    VBS.ExecuteStatement('Calc.Add 7');
    Check('AddObject: Calc.Total = 12', CalcObj.Total = 12);
    Check('Eval Calc.Total', VBS.Eval('Calc.Total') = 12);
    VBS.ExecuteStatement('Calc.Total = 100');
    Check('property put on injected object', CalcObj.Total = 100);

    VBS.AddObject('Members', Calc, True);
    Check('AddMembers: bare "Total"', VBS.Eval('Total') = 100);

    VBS.AddValue('Answer', 42);
    Check('AddValue', VBS.Eval('Answer + 1') = 43);

    // errors
    Raised := False;
    try
      VBS.Eval('1 / 0');
    except
      on E: EVBSError do Raised := E.Number = 11;
    end;
    Check('runtime error raised (11)', Raised);
    Check('Error.Number / Description', (VBS.Error.Number = 11) and (VBS.Error.Description = 'Division by zero'));
    Check('OnError fired', H.ErrorCount = 1);

    Raised := False;
    try
      VBS.AddCode('x = = 1');
    except
      on E: EVBSError do Raised := (E.Number >= 1000) and (E.Line = 1);
    end;
    Check('syntax error with line number', Raised);

    VBS.RaiseErrors := False;
    V := VBS.Eval('CInt("abc")');
    Check('RaiseErrors=False: Error.Number = 13', VBS.Error.Number = 13);
    VBS.RaiseErrors := True;

    VBS.AddCode('Sub Fail' + #13#10 + '  Dim a' + #13#10 + '  a = 1' + #13#10 + '  a = a / 0' + #13#10 + 'End Sub');
    Raised := False;
    try
      VBS.Run('Fail', []);
    except
      on E: EVBSError do Raised := E.Line = 4;
    end;
    Check('runtime error reports line 4', Raised);

    // timeout
    VBS.Timeout := 200;
    Raised := False;
    try
      VBS.AddCode('Do : Loop');
    except
      on E: EVBSError do Raised := E.Number = VBE_TIMEOUT;
    end;
    Check('timeout stops infinite loop', Raised);
    Check('OnTimeout fired twice (continue once)', H.TimeoutCount = 2);
    VBS.Timeout := 10000;

    // recursion limit
    VBS.AddCode('Function Deep(n) : Deep = Deep(n + 1) : End Function');
    Raised := False;
    try
      VBS.Eval('Deep(1)');
    except
      on E: EVBSError do Raised := E.Number = 28;
    end;
    Check('runaway recursion -> error 28 (no crash)', Raised);

    // deep but legal recursion
    VBS.AddCode('Function Down(n)' + #13#10 + '  If n = 0 Then' + #13#10 + '    Down = 0' + #13#10 + '  Else' + #13#10 + '    Down = 1 + Down(n - 1)' + #13#10 + '  End If' + #13#10 + 'End Function');
    Check('recursion depth 250', VBS.Eval('Down(250)') = 250);

    // modules
    M := VBS.Modules.Add('Mod1');
    M.AddCode('Function Twice(x) : Twice = x * 2 : End Function');
    Check('module Run', M.Run('Twice', [21]) = 42);
    Check('module Eval', M.Eval('Twice(4)') = 8);
    Check('module sees Global procs', M.Eval('Add(1,1)') = 2);
    Check('Modules.Count = 2', VBS.Modules.Count = 2);

    // safe subset
    VBS.UseSafeSubset := True;
    Raised := False;
    try
      VBS.Eval('CreateObject("Scripting.FileSystemObject")');
    except
      on E: EVBSError do Raised := E.Number = 429;
    end;
    Check('UseSafeSubset blocks FileSystemObject', Raised);
    Check('UseSafeSubset allows Dictionary', VBS.Eval('CreateObject("Scripting.Dictionary").Count') = 0);
    VBS.UseSafeSubset := False;

    // custom ProgID implemented in Delphi
    VBS.RegisterProgID('My.Calc', H.MakeCalc);
    Check('RegisterProgID + CreateObject', VBS.Eval('CreateObject("My.Calc").Add(3)') = 3);

    // quit
    VBS.AddCode('WScript.Quit 7' + #13#10 + 'WScript.Echo "not reached"');
    Check('WScript.Quit sets ExitCode', VBS.ExitCode = 7);

    // real COM through CreateObject
    V := VBS.Eval('CreateObject("WScript.Shell").ExpandEnvironmentStrings("%OS%")');
    Check('COM: WScript.Shell ExpandEnvironmentStrings', VarToStr(V) <> '');

    VBS.Reset;
    V := VBS.Eval('counter');
    Check('Reset clears code (counter is Empty again)', VarIsEmpty(V));

    Writeln;
    if Fails = 0 then
      Writeln('ALL TESTS PASSED')
    else
      Writeln(Fails, ' TEST(S) FAILED');
  finally
    VBS.Free;
    H.Free;
  end;
  if Fails > 0 then
    Halt(1);
end.
