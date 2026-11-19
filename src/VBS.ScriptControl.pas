unit VBS.ScriptControl;

{ VBS-Engine - drop-in replacement for the unit generated from msscript.ocx
  (MSScriptControl_TLB.pas).

  Replace   MSScriptControl_TLB   by   VBS.ScriptControl   in the uses clause.
  The names, parameter types and behaviour follow the generated unit:

    TScriptControl     Language, State, SitehWnd, Timeout, AllowUI, UseSafeSubset,
                       Modules, Error, CodeObject, Procedures,
                       AddObject, Reset, AddCode, Eval, ExecuteStatement,
                       Run(ProcedureName; var Parameters: PSafeArray),
                       OnError, OnTimeout (TNotifyEvent)
    IScriptError, IScriptModule, IScriptModuleCollection,
    IScriptProcedure, IScriptProcedureCollection, ScriptControlStates, Initialized, Connected

  Script errors are raised as EOleException (like the real control), with
  ErrorCode = $800A0000 + VBScript error number. Error.Number holds the plain VBScript number.

  Differences: TScriptControl is a TComponent (create it in code with Create(nil) or
  Create(Self)), it cannot be dropped on a form; the TOleServer proxies (TProcedure, TModule,
  TError ...) and the Co* classes are not provided. VBS.Engine.TVBSEngine (property Engine)
  gives access to the extras. }

{$I VBS.inc}

interface

uses
  {$IFDEF FPC}
  Windows, SysUtils, Classes, Variants, ActiveX, ComObj,
  {$ELSE}
  Winapi.Windows, System.SysUtils, System.Classes, System.Variants, Winapi.ActiveX,
  System.Win.ComObj,
  {$ENDIF}
  VBS.Core, VBS.Engine;

type
  {$IFDEF FPC}
  ScriptControlStates = LongWord;
  {$ELSE}
  ScriptControlStates = TOleEnum;
  {$ENDIF}

const
  Initialized = $00000000;
  Connected = $00000001;

type
  IScriptProcedure = interface(IDispatch)
    ['{5C2B7A10-8D3E-4F71-9A61-0B6E2D4C1A01}']
    function Get_Name: WideString;
    function Get_NumArgs: Integer;
    function Get_HasReturnValue: WordBool;
    property Name: WideString read Get_Name;
    property NumArgs: Integer read Get_NumArgs;
    property HasReturnValue: WordBool read Get_HasReturnValue;
  end;

  IScriptProcedureCollection = interface(IDispatch)
    ['{5C2B7A10-8D3E-4F71-9A61-0B6E2D4C1A02}']
    function Get__NewEnum: IUnknown;
    function Get_Item(Index: OleVariant): IScriptProcedure;
    function Get_Count: Integer;
    property _NewEnum: IUnknown read Get__NewEnum;
    property Item[Index: OleVariant]: IScriptProcedure read Get_Item; default;
    property Count: Integer read Get_Count;
  end;

  IScriptModule = interface(IDispatch)
    ['{5C2B7A10-8D3E-4F71-9A61-0B6E2D4C1A03}']
    function Get_Name: WideString;
    function Get_CodeObject: IDispatch;
    function Get_Procedures: IScriptProcedureCollection;
    procedure AddCode(const Code: WideString);
    function Eval(const Expression: WideString): OleVariant;
    procedure ExecuteStatement(const Statement: WideString);
    function Run(const ProcedureName: WideString; var Parameters: PSafeArray): OleVariant;
    property Name: WideString read Get_Name;
    property CodeObject: IDispatch read Get_CodeObject;
    property Procedures: IScriptProcedureCollection read Get_Procedures;
  end;

  IScriptModuleCollection = interface(IDispatch)
    ['{5C2B7A10-8D3E-4F71-9A61-0B6E2D4C1A04}']
    function Get__NewEnum: IUnknown;
    function Get_Item(Index: OleVariant): IScriptModule;
    function Get_Count: Integer;
    function Add(const Name: WideString; const Object_: OleVariant): IScriptModule;
    property _NewEnum: IUnknown read Get__NewEnum;
    property Item[Index: OleVariant]: IScriptModule read Get_Item; default;
    property Count: Integer read Get_Count;
  end;

  IScriptError = interface(IDispatch)
    ['{5C2B7A10-8D3E-4F71-9A61-0B6E2D4C1A05}']
    function Get_Number: Integer;
    function Get_Source: WideString;
    function Get_Description: WideString;
    function Get_HelpFile: WideString;
    function Get_HelpContext: Integer;
    function Get_Text: WideString;
    function Get_Line: Integer;
    function Get_Column: Integer;
    procedure Clear;
    property Number: Integer read Get_Number;
    property Source: WideString read Get_Source;
    property Description: WideString read Get_Description;
    property HelpFile: WideString read Get_HelpFile;
    property HelpContext: Integer read Get_HelpContext;
    property Text: WideString read Get_Text;
    property Line: Integer read Get_Line;
    property Column: Integer read Get_Column;
  end;

  TScriptControl = class(TComponent)
  private
    FEngine: TVBSEngine;
    FLanguage: WideString;
    FState: ScriptControlStates;
    FError: IScriptError;
    FModules: IScriptModuleCollection;
    FOnError: TNotifyEvent;
    FOnTimeout: TNotifyEvent;
    function GetTimeout: Integer;
    procedure SetTimeout(Value: Integer);
    function GetAllowUI: WordBool;
    procedure SetAllowUI(Value: WordBool);
    function GetUseSafeSubset: WordBool;
    procedure SetUseSafeSubset(Value: WordBool);
    function GetSitehWnd: Integer;
    procedure SetSitehWnd(Value: Integer);
    procedure SetLanguage(const Value: WideString);
    procedure EngineError(Sender: TObject);
    procedure EngineTimeout(Sender: TObject; var Continue: Boolean);
  protected
    function Get_Modules: IScriptModuleCollection;
    function Get_Error: IScriptError;
    function Get_CodeObject: IDispatch;
    function Get_Procedures: IScriptProcedureCollection;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
    procedure _AboutBox;
    procedure AddObject(const Name: WideString; const Object_: IDispatch; AddMembers: WordBool);
    procedure Reset;
    procedure AddCode(const Code: WideString);
    function Eval(const Expression: WideString): OleVariant;
    procedure ExecuteStatement(const Statement: WideString);
    function Run(const ProcedureName: WideString; var Parameters: PSafeArray): OleVariant;
    property Modules: IScriptModuleCollection read Get_Modules;
    property Error: IScriptError read Get_Error;
    property CodeObject: IDispatch read Get_CodeObject;
    property Procedures: IScriptProcedureCollection read Get_Procedures;
    property Language: WideString read FLanguage write SetLanguage;
    property State: ScriptControlStates read FState write FState;
    property SitehWnd: Integer read GetSitehWnd write SetSitehWnd;
    property Timeout: Integer read GetTimeout write SetTimeout;
    property AllowUI: WordBool read GetAllowUI write SetAllowUI;
    property UseSafeSubset: WordBool read GetUseSafeSubset write SetUseSafeSubset;
    property OnError: TNotifyEvent read FOnError write FOnError;
    property OnTimeout: TNotifyEvent read FOnTimeout write FOnTimeout;
    /// The underlying engine (extras: RegisterProgID, OnEcho, MaxCallDepth, ...)
    property Engine: TVBSEngine read FEngine;
  end;

implementation

{$IFDEF FPC}
function SafeArrayGetVartype(psa: PSafeArray; out pvt: Word): HRESULT; stdcall; external 'oleaut32.dll';
{$ENDIF}

function VBSErrorToHResult(N: Integer): HRESULT;
begin
  // the same mapping the real scripting engines use: 0x800A0000 + error number
  if (N >= 1) and (N <= $FFFF) then
    Result := HRESULT($800A0000 or Cardinal(N))
  else
    Result := HRESULT(N);
end;

procedure RaiseOle(E: EVBSError);
begin
  raise EOleException.Create(E.Message, VBSErrorToHResult(E.Number), E.Source, '', 0);
end;

procedure RaiseOleText(Number: Integer; const Msg: string);
begin
  raise EOleException.Create(Msg, VBSErrorToHResult(Number), 'VBSEngine', '', 0);
end;

function ParamsToArray(Parameters: PSafeArray): TVarArr;
var
  V: Variant;
  VT: Word;
  L: TArray<Variant>;
  K: Integer;
begin
  SetLength(Result, 0);
  if Parameters = nil then
    Exit;
  VT := varVariant;
  SafeArrayGetVartype(Parameters, VT);
  VarClear(V);
  TVarData(V).VType := VT or varArray;
  TVarData(V).VArray := PVarArray(Parameters);
  try
    L := VArrayToList(V);
    SetLength(Result, Length(L));
    for K := 0 to High(L) do
      Result[K] := L[K];
  finally
    // the array belongs to the caller: make sure the Variant does not free it
    TVarData(V).VType := varEmpty;
    TVarData(V).VArray := nil;
  end;
end;

{ ===== IScriptProcedure / IScriptProcedureCollection ===== }

type
  TScriptProcedure = class(TVBSNativeObject, IScriptProcedure)
  private
    FInfo: TVBSProcedureInfo;
  protected
    function Get_Name: WideString;
    function Get_NumArgs: Integer;
    function Get_HasReturnValue: WordBool;
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant; override;
  public
    constructor Create(const AInfo: TVBSProcedureInfo);
  end;

  TScriptProcedures = class(TVBSNativeObject, IScriptProcedureCollection)
  private
    FItems: TArray<TVBSProcedureInfo>;
  protected
    function Get__NewEnum: IUnknown;
    function Get_Item(Index: OleVariant): IScriptProcedure;
    function Get_Count: Integer;
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant; override;
    function Enumerate: TArray<Variant>; override;
  public
    constructor Create(const AItems: TArray<TVBSProcedureInfo>);
  end;

constructor TScriptProcedure.Create(const AInfo: TVBSProcedureInfo);
begin
  inherited Create;
  FInfo := AInfo;
end;

function TScriptProcedure.Get_Name: WideString;
begin
  Result := FInfo.Name;
end;

function TScriptProcedure.Get_NumArgs: Integer;
begin
  Result := FInfo.NumArgs;
end;

function TScriptProcedure.Get_HasReturnValue: WordBool;
begin
  Result := FInfo.HasReturnValue;
end;

function TScriptProcedure.CallMember(const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
begin
  if SameText(Name, 'Name') or (Name = '') then
    Result := FInfo.Name
  else if SameText(Name, 'NumArgs') then
    Result := FInfo.NumArgs
  else if SameText(Name, 'HasReturnValue') then
    Result := FInfo.HasReturnValue
  else
    MemberNotFound(Name);
end;

constructor TScriptProcedures.Create(const AItems: TArray<TVBSProcedureInfo>);
begin
  inherited Create;
  FItems := AItems;
end;

function TScriptProcedures.Get__NewEnum: IUnknown;
begin
  Result := nil;
end;

function TScriptProcedures.Get_Count: Integer;
begin
  Result := Length(FItems);
end;

function TScriptProcedures.Get_Item(Index: OleVariant): IScriptProcedure;
var
  K, N: Integer;
begin
  N := -1;
  if VarIsStr(Index) then
  begin
    for K := 0 to High(FItems) do
      if SameText(FItems[K].Name, VarToStr(Index)) then
        N := K;
  end
  else
    N := Integer(Index) - 1;   // collections of the script control are 1-based
  if (N < 0) or (N > High(FItems)) then
    RaiseOleText(VBE_SUBSCRIPT, VBSErrorMessage(VBE_SUBSCRIPT));
  Result := TScriptProcedure.Create(FItems[N]);
end;

function TScriptProcedures.CallMember(const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
begin
  if SameText(Name, 'Count') then
    Result := Length(FItems)
  else if SameText(Name, 'Item') or (Name = '') then
    Result := Get_Item(Args[0]) as IDispatch
  else
    MemberNotFound(Name);
end;

function TScriptProcedures.Enumerate: TArray<Variant>;
var
  K: Integer;
begin
  SetLength(Result, Length(FItems));
  for K := 0 to High(FItems) do
    Result[K] := Get_Item(K + 1) as IDispatch;
end;

{ ===== IScriptError ===== }

type
  TScriptError = class(TVBSNativeObject, IScriptError)
  private
    FEngine: TVBSEngine;
  protected
    function Get_Number: Integer;
    function Get_Source: WideString;
    function Get_Description: WideString;
    function Get_HelpFile: WideString;
    function Get_HelpContext: Integer;
    function Get_Text: WideString;
    function Get_Line: Integer;
    function Get_Column: Integer;
    procedure Clear;
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant; override;
  public
    constructor Create(AEngine: TVBSEngine);
  end;

constructor TScriptError.Create(AEngine: TVBSEngine);
begin
  inherited Create;
  FEngine := AEngine;
end;

function TScriptError.Get_Number: Integer;
begin
  Result := FEngine.Error.Number;
end;

function TScriptError.Get_Source: WideString;
begin
  Result := FEngine.Error.Source;
end;

function TScriptError.Get_Description: WideString;
begin
  Result := FEngine.Error.Description;
end;

function TScriptError.Get_HelpFile: WideString;
begin
  Result := FEngine.Error.HelpFile;
end;

function TScriptError.Get_HelpContext: Integer;
begin
  Result := FEngine.Error.HelpContext;
end;

function TScriptError.Get_Text: WideString;
begin
  Result := FEngine.Error.Text;
end;

function TScriptError.Get_Line: Integer;
begin
  Result := FEngine.Error.Line;
end;

function TScriptError.Get_Column: Integer;
begin
  Result := FEngine.Error.Column;
end;

procedure TScriptError.Clear;
begin
  FEngine.Error.Clear;
end;

function TScriptError.CallMember(const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
begin
  VarClear(Result);
  if SameText(Name, 'Number') or (Name = '') then Result := Get_Number
  else if SameText(Name, 'Source') then Result := Get_Source
  else if SameText(Name, 'Description') then Result := Get_Description
  else if SameText(Name, 'HelpFile') then Result := Get_HelpFile
  else if SameText(Name, 'HelpContext') then Result := Get_HelpContext
  else if SameText(Name, 'Text') then Result := Get_Text
  else if SameText(Name, 'Line') then Result := Get_Line
  else if SameText(Name, 'Column') then Result := Get_Column
  else if SameText(Name, 'Clear') then Clear
  else MemberNotFound(Name);
end;

{ ===== IScriptModule / IScriptModuleCollection ===== }

type
  TScriptModule = class(TVBSNativeObject, IScriptModule)
  private
    FRef: TVBSModuleRef;
  protected
    function Get_Name: WideString;
    function Get_CodeObject: IDispatch;
    function Get_Procedures: IScriptProcedureCollection;
    procedure AddCode(const Code: WideString);
    function Eval(const Expression: WideString): OleVariant;
    procedure ExecuteStatement(const Statement: WideString);
    function Run(const ProcedureName: WideString; var Parameters: PSafeArray): OleVariant;
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant; override;
  public
    constructor Create(ARef: TVBSModuleRef);
  end;

  TScriptModules = class(TVBSNativeObject, IScriptModuleCollection)
  private
    FEngine: TVBSEngine;
  protected
    function Get__NewEnum: IUnknown;
    function Get_Item(Index: OleVariant): IScriptModule;
    function Get_Count: Integer;
    function Add(const Name: WideString; const Object_: OleVariant): IScriptModule;
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant; override;
  public
    constructor Create(AEngine: TVBSEngine);
  end;

constructor TScriptModule.Create(ARef: TVBSModuleRef);
begin
  inherited Create;
  FRef := ARef;
end;

function TScriptModule.Get_Name: WideString;
begin
  Result := FRef.Name;
end;

function TScriptModule.Get_CodeObject: IDispatch;
begin
  Result := FRef.CodeObject;
end;

function TScriptModule.Get_Procedures: IScriptProcedureCollection;
begin
  Result := TScriptProcedures.Create(FRef.Procedures);
end;

procedure TScriptModule.AddCode(const Code: WideString);
begin
  try
    FRef.AddCode(Code);
  except
    on E: EVBSError do RaiseOle(E);
  end;
end;

function TScriptModule.Eval(const Expression: WideString): OleVariant;
begin
  try
    Result := FRef.Eval(Expression);
  except
    on E: EVBSError do RaiseOle(E);
  end;
end;

procedure TScriptModule.ExecuteStatement(const Statement: WideString);
begin
  try
    FRef.ExecuteStatement(Statement);
  except
    on E: EVBSError do RaiseOle(E);
  end;
end;

function TScriptModule.Run(const ProcedureName: WideString; var Parameters: PSafeArray): OleVariant;
begin
  try
    Result := FRef.Run(ProcedureName, ParamsToArray(Parameters));
  except
    on E: EVBSError do RaiseOle(E);
  end;
end;

function TScriptModule.CallMember(const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
begin
  VarClear(Result);
  if SameText(Name, 'Name') or (Name = '') then Result := Get_Name
  else if SameText(Name, 'CodeObject') then Result := Get_CodeObject
  else if SameText(Name, 'Procedures') then Result := Get_Procedures as IDispatch
  else if SameText(Name, 'AddCode') then AddCode(VToStr(Args[0]))
  else if SameText(Name, 'Eval') then Result := Variant(Eval(VToStr(Args[0])))
  else if SameText(Name, 'ExecuteStatement') then ExecuteStatement(VToStr(Args[0]))
  else MemberNotFound(Name);
end;

constructor TScriptModules.Create(AEngine: TVBSEngine);
begin
  inherited Create;
  FEngine := AEngine;
end;

function TScriptModules.Get__NewEnum: IUnknown;
begin
  Result := nil;
end;

function TScriptModules.Get_Count: Integer;
begin
  Result := FEngine.Modules.Count;
end;

function TScriptModules.Get_Item(Index: OleVariant): IScriptModule;
begin
  try
    if VarIsStr(Index) then
      Result := TScriptModule.Create(FEngine.Modules.Item(VarToStr(Index)))
    else
      Result := TScriptModule.Create(FEngine.Modules.Item(Integer(Index) - 1));   // 1-based
  except
    on E: EVBSError do RaiseOle(E);
  end;
end;

function TScriptModules.Add(const Name: WideString; const Object_: OleVariant): IScriptModule;
var
  M: TVBSModuleRef;
  D: IDispatch;
begin
  try
    M := FEngine.Modules.Add(Name);
    if (VarType(Object_) = varDispatch) and (TVarData(Object_).VDispatch <> nil) then
    begin
      D := IDispatch(Object_);
      FEngine.AddObject(Name, D, False);
    end;
    Result := TScriptModule.Create(M);
  except
    on E: EVBSError do RaiseOle(E);
  end;
end;

function TScriptModules.CallMember(const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
begin
  VarClear(Result);
  if SameText(Name, 'Count') then Result := Get_Count
  else if SameText(Name, 'Item') or (Name = '') then Result := Get_Item(Args[0]) as IDispatch
  else if SameText(Name, 'Add') then
  begin
    if Length(Args) > 1 then
      Result := Add(VToStr(Args[0]), Args[1]) as IDispatch
    else
      Result := Add(VToStr(Args[0]), Unassigned) as IDispatch;
  end
  else MemberNotFound(Name);
end;

{ ===== TScriptControl ===== }

constructor TScriptControl.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);
  FEngine := TVBSEngine.Create;
  FEngine.RaiseErrors := True;
  FEngine.OnError := EngineError;
  FEngine.OnTimeout := EngineTimeout;
  FLanguage := '';
  FState := Initialized;
end;

destructor TScriptControl.Destroy;
begin
  FError := nil;
  FModules := nil;
  FEngine.Free;
  inherited;
end;

procedure TScriptControl.EngineError(Sender: TObject);
begin
  if Assigned(FOnError) then
    FOnError(Self);
end;

procedure TScriptControl.EngineTimeout(Sender: TObject; var Continue: Boolean);
begin
  // like the real control: the script is aborted after the Timeout event
  if Assigned(FOnTimeout) then
    FOnTimeout(Self);
  Continue := False;
end;

procedure TScriptControl.SetLanguage(const Value: WideString);
begin
  if SameText(Value, 'VBScript') or SameText(Value, 'VBS') then
    FLanguage := 'VBScript'
  else if Value = '' then
    FLanguage := ''
  else
    RaiseOleText(VBE_ILLEGAL_CALL, 'Language not supported: ' + Value + ' (only VBScript)');
end;

function TScriptControl.GetTimeout: Integer;
begin
  Result := FEngine.Timeout;
end;

procedure TScriptControl.SetTimeout(Value: Integer);
begin
  FEngine.Timeout := Value;
end;

function TScriptControl.GetAllowUI: WordBool;
begin
  Result := FEngine.AllowUI;
end;

procedure TScriptControl.SetAllowUI(Value: WordBool);
begin
  FEngine.AllowUI := Value;
end;

function TScriptControl.GetUseSafeSubset: WordBool;
begin
  Result := FEngine.UseSafeSubset;
end;

procedure TScriptControl.SetUseSafeSubset(Value: WordBool);
begin
  FEngine.UseSafeSubset := Value;
end;

function TScriptControl.GetSitehWnd: Integer;
begin
  Result := Integer(FEngine.SitehWnd);
end;

procedure TScriptControl.SetSitehWnd(Value: Integer);
begin
  FEngine.SitehWnd := THandle(Value);
end;

function TScriptControl.Get_Modules: IScriptModuleCollection;
begin
  if FModules = nil then
    FModules := TScriptModules.Create(FEngine);
  Result := FModules;
end;

function TScriptControl.Get_Error: IScriptError;
begin
  if FError = nil then
    FError := TScriptError.Create(FEngine);
  Result := FError;
end;

function TScriptControl.Get_CodeObject: IDispatch;
begin
  Result := FEngine.Modules.Global.CodeObject;
end;

function TScriptControl.Get_Procedures: IScriptProcedureCollection;
begin
  Result := TScriptProcedures.Create(FEngine.Procedures);
end;

procedure TScriptControl._AboutBox;
begin
end;

procedure TScriptControl.AddObject(const Name: WideString; const Object_: IDispatch;
  AddMembers: WordBool);
begin
  FEngine.AddObject(Name, Object_, AddMembers);
end;

procedure TScriptControl.Reset;
begin
  FEngine.Reset;
end;

procedure TScriptControl.AddCode(const Code: WideString);
begin
  try
    FEngine.AddCode(Code);
  except
    on E: EVBSError do RaiseOle(E);
  end;
end;

function TScriptControl.Eval(const Expression: WideString): OleVariant;
begin
  try
    Result := FEngine.Eval(Expression);
  except
    on E: EVBSError do RaiseOle(E);
  end;
end;

procedure TScriptControl.ExecuteStatement(const Statement: WideString);
begin
  try
    FEngine.ExecuteStatement(Statement);
  except
    on E: EVBSError do RaiseOle(E);
  end;
end;

function TScriptControl.Run(const ProcedureName: WideString; var Parameters: PSafeArray): OleVariant;
begin
  try
    Result := FEngine.Run(ProcedureName, ParamsToArray(Parameters));
  except
    on E: EVBSError do RaiseOle(E);
  end;
end;

end.
