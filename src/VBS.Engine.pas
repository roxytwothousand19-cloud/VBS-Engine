unit VBS.Engine;

{ VBS-Engine - drop-in replacement for the Microsoft Script Control (TScriptControl)
  with VBScript as the only language.

      var
        VBS: TVBSEngine;
      begin
        VBS := TVBSEngine.Create;
        try
          VBS.AddObject('App', MyAutoObject, False);
          VBS.AddCode('Function Add(a, b) : Add = a + b : End Function');
          ShowMessage(VarToStr(VBS.Run('Add', [1, 2])));
          ShowMessage(VarToStr(VBS.Eval('Add(3, 4) * 2')));
        finally
          VBS.Free;
        end;
      end;

  API mapping to MSScriptControl.ScriptControl:
    Language, Timeout, AllowUI, UseSafeSubset, State, SitehWnd, Error, Procedures,
    Modules, AddCode, AddObject, Eval, ExecuteStatement, Run, Reset,
    events Error and Timeout. }

{$I VBS.inc}

interface

uses
  {$IFDEF FPC}
  SysUtils, Classes, Variants, Generics.Collections, Windows,
  {$ELSE}
  System.SysUtils, System.Classes, System.Variants, System.Generics.Collections, Winapi.Windows,
  {$ENDIF}
  VBS.Core, VBS.Lexer, VBS.Interp, VBS.Parser, VBS.Lib, VBS.Objects;

type
  TVBSEngine = class;

  TVBSState = (ssInitialized, ssConnected);

  /// Information about the last error (ScriptControl.Error)
  TVBSError = class
  public
    Number: Integer;
    Source: string;
    Description: string;
    HelpFile: string;
    HelpContext: Integer;
    Text: string;       // source line of the error
    Line: Integer;
    Column: Integer;
    procedure Clear;
    procedure Assign(E: EVBSError);
  end;

  TVBSProcedureInfo = record
    Name: string;
    NumArgs: Integer;
    HasReturnValue: Boolean;
  end;

  TVBSNotifyEvent = procedure(Sender: TObject) of object;
  TVBSTimeoutNotify = procedure(Sender: TObject; var Continue: Boolean) of object;
  TVBSEchoNotify = procedure(Sender: TObject; const Text: string) of object;
  TVBSMsgBoxNotify = procedure(Sender: TObject; const Prompt: string; Buttons: Integer;
    const Title: string; var Result: Integer) of object;
  TVBSInputBoxNotify = procedure(Sender: TObject; const Prompt, Title: string;
    var Value: string; var Cancelled: Boolean) of object;

  /// A code module (ScriptControl.Modules.Item). The "Global" module is shared by all.
  TVBSModuleRef = class
  private
    FEngine: TVBSEngine;
    FModule: TVBSModule;
    FOwned: Boolean;
    function GetName: string;
    function GetProcedures: TArray<TVBSProcedureInfo>;
  public
    constructor Create(AEngine: TVBSEngine; AModule: TVBSModule; AOwned: Boolean);
    destructor Destroy; override;
    procedure AddCode(const Code: string);
    function Eval(const Expression: string): Variant;
    procedure ExecuteStatement(const Statement: string);
    function Run(const ProcName: string; const Params: array of Variant): Variant;
    procedure Reset;
    /// The module's procedures and global variables as a late-bound object (ScriptControl.CodeObject)
    function CodeObject: IDispatch;
    property Name: string read GetName;
    property Procedures: TArray<TVBSProcedureInfo> read GetProcedures;
  end;

  TVBSModules = class
  private
    FEngine: TVBSEngine;
    FList: TObjectList<TVBSModuleRef>;
    function GetCount: Integer;
    function GetGlobal: TVBSModuleRef;
  public
    constructor Create(AEngine: TVBSEngine);
    destructor Destroy; override;
    function Add(const Name: string): TVBSModuleRef;
    function Item(const Name: string): TVBSModuleRef; overload;
    function Item(Index: Integer): TVBSModuleRef; overload;
    property Count: Integer read GetCount;
    property Global: TVBSModuleRef read GetGlobal;
  end;

  TVBSEngine = class
  private
    FInterp: TVBSInterp;
    FModules: TVBSModules;
    FError: TVBSError;
    FLanguage: string;
    FState: TVBSState;
    FSitehWnd: THandle;
    FRaiseErrors: Boolean;
    FLastSource: string;
    FExitCode: Integer;
    FQuit: Boolean;
    FOnError: TVBSNotifyEvent;
    FOnTimeout: TVBSTimeoutNotify;
    FOnEcho: TVBSEchoNotify;
    FOnMsgBox: TVBSMsgBoxNotify;
    FOnInputBox: TVBSInputBoxNotify;
    function GetTimeout: Integer;
    procedure SetTimeout(const Value: Integer);
    function GetAllowUI: Boolean;
    procedure SetAllowUI(const Value: Boolean);
    function GetUseSafeSubset: Boolean;
    procedure SetUseSafeSubset(const Value: Boolean);
    function GetMaxCallDepth: Integer;
    procedure SetMaxCallDepth(const Value: Integer);
    function GetScriptName: string;
    procedure SetScriptName(const Value: string);
    function GetArguments: TStringList;
    function GetProcedures: TArray<TVBSProcedureInfo>;
    procedure SetLanguage(const Value: string);
    function IEcho(const Text: string): Boolean;
    procedure InterpEcho(const Text: string);
    function InterpMsgBox(const Prompt: string; Buttons: Integer; const Title: string): Integer;
    function InterpInputBox(const Prompt, Title, Default: string; out Cancelled: Boolean): string;
    function InterpTimeout: Boolean;
    procedure BeginCall(M: TVBSModule; const Source: string);
    procedure HandleException(E: Exception);
    function ErrorLineText(Line: Integer): string;
  public
    constructor Create;
    destructor Destroy; override;

    /// Parse and execute code in the Global module (procedures stay available).
    procedure AddCode(const Code: string);
    /// Make an automation object available to scripts under Name.
    procedure AddObject(const Name: string; const Obj: IDispatch; AddMembers: Boolean = False);
    /// Make a plain value (string, number, array ...) available to scripts under Name.
    procedure AddValue(const Name: string; const Value: Variant);
    /// Evaluate an expression and return its value.
    function Eval(const Expression: string): Variant;
    /// Execute one or more statements.
    procedure ExecuteStatement(const Statement: string);
    /// Call a Sub or Function of the Global module.
    function Run(const ProcName: string; const Params: array of Variant): Variant;
    /// Discard all code and objects.
    procedure Reset;
    /// Register a CreateObject("ProgID") factory implemented in Delphi.
    procedure RegisterProgID(const ProgID: string; Factory: TProgIdMethod);
    /// Run a script file (AddCode + WScript.Arguments).
    procedure ExecuteFile(const FileName: string);

    property Language: string read FLanguage write SetLanguage;
    /// Timeout in milliseconds, -1 = unlimited (default 10000, like TScriptControl)
    property Timeout: Integer read GetTimeout write SetTimeout;
    property AllowUI: Boolean read GetAllowUI write SetAllowUI;
    /// When True, scripts can only create Scripting.Dictionary and VBScript.RegExp
    property UseSafeSubset: Boolean read GetUseSafeSubset write SetUseSafeSubset;
    property State: TVBSState read FState write FState;
    property SitehWnd: THandle read FSitehWnd write FSitehWnd;
    property Error: TVBSError read FError;
    property Procedures: TArray<TVBSProcedureInfo> read GetProcedures;
    property Modules: TVBSModules read FModules;
    /// When False methods do not raise EVBSError; check Error.Number instead.
    property RaiseErrors: Boolean read FRaiseErrors write FRaiseErrors;
    property MaxCallDepth: Integer read GetMaxCallDepth write SetMaxCallDepth;
    property ScriptName: string read GetScriptName write SetScriptName;
    property Arguments: TStringList read GetArguments;
    /// Exit code of WScript.Quit
    property ExitCode: Integer read FExitCode;
    property Interpreter: TVBSInterp read FInterp;

    property OnError: TVBSNotifyEvent read FOnError write FOnError;
    property OnTimeout: TVBSTimeoutNotify read FOnTimeout write FOnTimeout;
    /// WScript.Echo / StdOut output. Default: console output.
    property OnEcho: TVBSEchoNotify read FOnEcho write FOnEcho;
    property OnMsgBox: TVBSMsgBoxNotify read FOnMsgBox write FOnMsgBox;
    property OnInputBox: TVBSInputBoxNotify read FOnInputBox write FOnInputBox;
  end;

implementation

type
  TVBSCodeObject = class(TVBSNativeObject)
  private
    FRef: TVBSModuleRef;
    FModule: TVBSModule;
  protected
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant; override;
    function GetTypeName: string; override;
  public
    constructor Create(ARef: TVBSModuleRef; AModule: TVBSModule);
  end;

constructor TVBSCodeObject.Create(ARef: TVBSModuleRef; AModule: TVBSModule);
begin
  inherited Create;
  FRef := ARef;
  FModule := AModule;
end;

function TVBSCodeObject.GetTypeName: string;
begin
  Result := 'CodeObject';
end;

function TVBSCodeObject.CallMember(const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
var
  Key: string;
  B: TVBSVar;
begin
  Key := UpperCase(Name);
  if FModule.Procs.ContainsKey(Key) and (Kind = mkGet) then
    Exit(FRef.Run(Name, Args));
  if FModule.Globals.Vars.TryGetValue(Key, B) then
  begin
    if Kind = mkGet then
      Exit(B.Value);
    B.Value := Args[High(Args)];
    VarClear(Result);
    Exit;
  end;
  MemberNotFound(Name);
end;

{ ===== TVBSError ===== }

procedure TVBSError.Clear;
begin
  Number := 0;
  Source := '';
  Description := '';
  HelpFile := '';
  HelpContext := 0;
  Text := '';
  Line := 0;
  Column := 0;
end;

procedure TVBSError.Assign(E: EVBSError);
begin
  Number := E.Number;
  Source := E.Source;
  Description := E.Message;
  HelpFile := E.HelpFile;
  HelpContext := E.HelpContext;
  Text := E.SourceText;
  Line := E.Line;
  Column := E.Column;
end;

{ ===== TVBSModuleRef ===== }

constructor TVBSModuleRef.Create(AEngine: TVBSEngine; AModule: TVBSModule; AOwned: Boolean);
begin
  inherited Create;
  FEngine := AEngine;
  FModule := AModule;
  FOwned := AOwned;
end;

destructor TVBSModuleRef.Destroy;
begin
  if FOwned then
    FModule.Free;
  inherited;
end;

function TVBSModuleRef.GetName: string;
begin
  Result := FModule.Name;
end;

function TVBSModuleRef.GetProcedures: TArray<TVBSProcedureInfo>;
var
  P: TVBSProc;
  N: Integer;
begin
  SetLength(Result, 0);
  N := 0;
  for P in FModule.Procs.Values do
  begin
    if not P.IsPublic then
      Continue;
    SetLength(Result, N + 1);
    Result[N].Name := P.Name;
    Result[N].NumArgs := Length(P.Params);
    Result[N].HasReturnValue := P.Kind = pkFunction;
    Inc(N);
  end;
end;

procedure TVBSModuleRef.AddCode(const Code: string);
var
  Prog: TVBSProgram;
begin
  FEngine.BeginCall(FModule, Code);
  try
    Prog := ParseProgram(Code);
    FEngine.FInterp.LoadProgram(Prog, FModule);
    FEngine.FInterp.RunProgram(Prog, FModule);
  except
    on E: Exception do
      FEngine.HandleException(E);
  end;
end;

procedure TVBSModuleRef.ExecuteStatement(const Statement: string);
begin
  AddCode(Statement);
end;

function TVBSModuleRef.Eval(const Expression: string): Variant;
var
  X: TExpr;
begin
  VarClear(Result);
  FEngine.BeginCall(FModule, Expression);
  try
    X := ParseExpression(Expression);
    try
      Result := X.Eval(FEngine.FInterp);
    finally
      X.Free;
    end;
  except
    on E: Exception do
      FEngine.HandleException(E);
  end;
end;

function TVBSModuleRef.Run(const ProcName: string; const Params: array of Variant): Variant;
var
  P: TVBSProc;
  Key: string;
begin
  VarClear(Result);
  FEngine.BeginCall(FModule, '');
  try
    Key := UpperCase(Trim(ProcName));
    if not FModule.Procs.TryGetValue(Key, P) then
      if not FEngine.FInterp.GlobalModule.Procs.TryGetValue(Key, P) then
        raise EVBSError.Create(35, VBSErrorMessage(35) + ': ''' + ProcName + '''');
    Result := FEngine.FInterp.CallProc(P, nil, Params, []);
  except
    on E: Exception do
      FEngine.HandleException(E);
  end;
end;

procedure TVBSModuleRef.Reset;
begin
  FModule.Reset;
end;

function TVBSModuleRef.CodeObject: IDispatch;
begin
  Result := TVBSCodeObject.Create(Self, FModule);
end;

{ ===== TVBSModules ===== }

constructor TVBSModules.Create(AEngine: TVBSEngine);
begin
  inherited Create;
  FEngine := AEngine;
  FList := TObjectList<TVBSModuleRef>.Create(True);
  FList.Add(TVBSModuleRef.Create(AEngine, AEngine.FInterp.GlobalModule, False));
end;

destructor TVBSModules.Destroy;
begin
  FList.Free;
  inherited;
end;

function TVBSModules.GetCount: Integer;
begin
  Result := FList.Count;
end;

function TVBSModules.GetGlobal: TVBSModuleRef;
begin
  Result := FList[0];
end;

function TVBSModules.Add(const Name: string): TVBSModuleRef;
var
  K: Integer;
begin
  for K := 0 to FList.Count - 1 do
    if SameText(FList[K].Name, Name) then
      raise EVBSError.Create(VBE_ILLEGAL_CALL, 'Module already exists: ' + Name);
  Result := TVBSModuleRef.Create(FEngine, TVBSModule.Create(Name), True);
  FList.Add(Result);
end;

function TVBSModules.Item(const Name: string): TVBSModuleRef;
var
  K: Integer;
begin
  for K := 0 to FList.Count - 1 do
    if SameText(FList[K].Name, Name) then
      Exit(FList[K]);
  raise EVBSError.Create(VBE_SUBSCRIPT, 'Module not found: ' + Name);
end;

function TVBSModules.Item(Index: Integer): TVBSModuleRef;
begin
  if (Index < 0) or (Index >= FList.Count) then
    raise EVBSError.Create(VBE_SUBSCRIPT);
  Result := FList[Index];
end;

{ ===== TVBSEngine ===== }

constructor TVBSEngine.Create;
var
  W: IDispatch;
begin
  inherited Create;
  FInterp := TVBSInterp.Create;
  FError := TVBSError.Create;
  FModules := TVBSModules.Create(Self);
  FLanguage := 'VBScript';
  FRaiseErrors := True;
  FInterp.OnEcho := InterpEcho;
  FInterp.OnMsgBox := InterpMsgBox;
  FInterp.OnInputBox := InterpInputBox;
  FInterp.OnTimeout := InterpTimeout;
  W := TVBSWScript.Create(FInterp);
  FInterp.Named.AddOrSetValue('WSCRIPT', W);
end;

destructor TVBSEngine.Destroy;
begin
  FModules.Free;
  FInterp.Free;
  FError.Free;
  inherited;
end;

function TVBSEngine.GetTimeout: Integer;
begin
  Result := FInterp.TimeoutMs;
end;

procedure TVBSEngine.SetTimeout(const Value: Integer);
begin
  FInterp.TimeoutMs := Value;
end;

function TVBSEngine.GetAllowUI: Boolean;
begin
  Result := FInterp.AllowUI;
end;

procedure TVBSEngine.SetAllowUI(const Value: Boolean);
begin
  FInterp.AllowUI := Value;
end;

function TVBSEngine.GetUseSafeSubset: Boolean;
begin
  Result := FInterp.UseSafeSubset;
end;

procedure TVBSEngine.SetUseSafeSubset(const Value: Boolean);
begin
  FInterp.UseSafeSubset := Value;
end;

function TVBSEngine.GetMaxCallDepth: Integer;
begin
  Result := FInterp.MaxDepth;
end;

procedure TVBSEngine.SetMaxCallDepth(const Value: Integer);
begin
  FInterp.MaxDepth := Value;
end;

function TVBSEngine.GetScriptName: string;
begin
  Result := FInterp.ScriptName;
end;

procedure TVBSEngine.SetScriptName(const Value: string);
begin
  FInterp.ScriptName := Value;
end;

function TVBSEngine.GetArguments: TStringList;
begin
  Result := FInterp.Arguments;
end;

function TVBSEngine.GetProcedures: TArray<TVBSProcedureInfo>;
begin
  Result := FModules.Global.Procedures;
end;

procedure TVBSEngine.SetLanguage(const Value: string);
begin
  if not SameText(Value, 'VBScript') then
    raise EVBSError.Create(VBE_ILLEGAL_CALL, 'Only the VBScript language is supported');
  FLanguage := 'VBScript';
end;

function TVBSEngine.IEcho(const Text: string): Boolean;
begin
  Result := Assigned(FOnEcho);
  if Result then
    FOnEcho(Self, Text);
end;

procedure TVBSEngine.InterpEcho(const Text: string);
begin
  if IEcho(Text) then
    Exit;
  if IsConsole then
    Write(Text);
end;

function TVBSEngine.InterpMsgBox(const Prompt: string; Buttons: Integer; const Title: string): Integer;
begin
  Result := 1;
  if Assigned(FOnMsgBox) then
    FOnMsgBox(Self, Prompt, Buttons, Title, Result)
  else if FInterp.AllowUI then
    Result := MessageBoxW(FSitehWnd, PWideChar(WideString(Prompt)), PWideChar(WideString(Title)),
      Buttons or MB_SETFOREGROUND)
  else
    raise EVBSError.Create(VBE_PERMISSION_DENIED);
end;

function TVBSEngine.InterpInputBox(const Prompt, Title, Default: string; out Cancelled: Boolean): string;
begin
  Result := Default;
  Cancelled := False;
  if Assigned(FOnInputBox) then
    FOnInputBox(Self, Prompt, Title, Result, Cancelled)
  else if not FInterp.AllowUI then
    raise EVBSError.Create(VBE_PERMISSION_DENIED);
end;

function TVBSEngine.InterpTimeout: Boolean;
begin
  Result := False;
  if Assigned(FOnTimeout) then
    FOnTimeout(Self, Result);
end;

procedure TVBSEngine.BeginCall(M: TVBSModule; const Source: string);
begin
  FLastSource := Source;
  FQuit := False;
  FError.Clear;
  FInterp.BeginRun;
  FInterp.Module := M;
  FInterp.Scope := M.Globals;
end;

function TVBSEngine.ErrorLineText(Line: Integer): string;
var
  SL: TStringList;
begin
  Result := '';
  if (Line < 1) or (FLastSource = '') then
    Exit;
  SL := TStringList.Create;
  try
    SL.Text := FLastSource;
    if Line <= SL.Count then
      Result := SL[Line - 1];
  finally
    SL.Free;
  end;
end;

procedure TVBSEngine.HandleException(E: Exception);
var
  Conv, Copy: EVBSError;
begin
  if E is EVBSQuit then
  begin
    FQuit := True;
    FExitCode := EVBSQuit(E).ExitCode;
    Exit;
  end;
  Conv := ConvertException(E);
  try
    FError.Assign(Conv);
    if FError.Text = '' then
      FError.Text := ErrorLineText(FError.Line);
    if Assigned(FOnError) then
      FOnError(Self);
    if FRaiseErrors then
    begin
      Copy := EVBSError.Create(Conv.Number, Conv.Message, Conv.Source);
      Copy.Line := Conv.Line;
      Copy.Column := Conv.Column;
      Copy.HelpFile := Conv.HelpFile;
      Copy.HelpContext := Conv.HelpContext;
      Copy.SourceText := FError.Text;
      raise Copy;
    end;
  finally
    if Conv <> E then
      Conv.Free;
  end;
end;

procedure TVBSEngine.AddCode(const Code: string);
begin
  FModules.Global.AddCode(Code);
end;

procedure TVBSEngine.AddObject(const Name: string; const Obj: IDispatch; AddMembers: Boolean);
var
  V: Variant;
begin
  V := Obj;
  FInterp.Named.AddOrSetValue(UpperCase(Trim(Name)), V);
  if AddMembers then
    FInterp.AddMemberObject(V);
end;

procedure TVBSEngine.AddValue(const Name: string; const Value: Variant);
begin
  FInterp.Named.AddOrSetValue(UpperCase(Trim(Name)), Value);
end;

function TVBSEngine.Eval(const Expression: string): Variant;
begin
  Result := FModules.Global.Eval(Expression);
end;

procedure TVBSEngine.ExecuteStatement(const Statement: string);
begin
  FModules.Global.ExecuteStatement(Statement);
end;

function TVBSEngine.Run(const ProcName: string; const Params: array of Variant): Variant;
begin
  Result := FModules.Global.Run(ProcName, Params);
end;

procedure TVBSEngine.Reset;
var
  K: Integer;
  W: Variant;
begin
  W := FInterp.Named['WSCRIPT'];
  for K := FModules.Count - 1 downto 1 do
    FModules.FList.Delete(K);
  FModules.Global.Reset;
  FInterp.ResetNamed;
  FInterp.Named.AddOrSetValue('WSCRIPT', W);
  FError.Clear;
  FInterp.Err.Clear;
end;

procedure TVBSEngine.RegisterProgID(const ProgID: string; Factory: TProgIdMethod);
begin
  FInterp.CustomProgIds.AddOrSetValue(UpperCase(Trim(ProgID)), Factory);
end;

procedure TVBSEngine.ExecuteFile(const FileName: string);
var
  SL: TStringList;
begin
  SL := TStringList.Create;
  try
    SL.LoadFromFile(FileName);
    FInterp.ScriptName := ExtractFileName(FileName);
    AddCode(SL.Text);
  finally
    SL.Free;
  end;
end;

end.
