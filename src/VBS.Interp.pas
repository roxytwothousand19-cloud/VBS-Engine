unit VBS.Interp;

{ VBS-Engine - syntax tree and interpreter.

  The parser (VBS.Parser) builds TVBSProgram objects out of these node classes,
  the interpreter (TVBSInterp) executes them by walking the tree. }

{$I VBS.inc}

interface

uses
  {$IFDEF FPC}
  SysUtils, Classes, Variants, Math, Generics.Collections, StrUtils, Windows, ActiveX, ComObj,
  {$ELSE}
  System.SysUtils, System.Classes, System.Variants, System.Math, System.Generics.Collections,
  System.StrUtils, Winapi.Windows, Winapi.ActiveX, System.Win.ComObj,
  {$ENDIF}
  VBS.Core;

type
  TVBSInterp = class;
  TVBSInstance = class;
  TVBSClassDef = class;
  TVBSProc = class;
  TVBSModule = class;

  EVBSTimeout = class(EVBSError);

  TSignal = (sgNone, sgExitFor, sgExitDo, sgExitFunction, sgExitSub, sgExitProperty);

  { ---- variables and scopes ---- }

  TVBSVar = class
  public
    Value: Variant;
    IsConst: Boolean;
  end;

  TVBSScope = class
  public
    Vars: TDictionary<string, TVBSVar>;   // does not own the variables
    Owned: TObjectList<TVBSVar>;
    Instance: TVBSInstance;
    ProcName: string;
    RetVar: TVBSVar;
    ResumeNext: Boolean;
    constructor Create;
    destructor Destroy; override;
    function NewOwned: TVBSVar;
    function Declare(const Key: string): TVBSVar;
  end;

  { ---- syntax tree ---- }

  TNode = class
  public
    Line: Integer;
    Col: Integer;
  end;

  TExpr = class(TNode)
  public
    function Eval(I: TVBSInterp): Variant; virtual; abstract;
  end;
  TExprList = array of TExpr;

  TStmt = class(TNode)
  public
    function Exec(I: TVBSInterp): TSignal; virtual; abstract;
  end;
  TStmtList = TObjectList<TStmt>;

  TParamDef = record
    Name: string;
    Key: string;
    ByRef: Boolean;
  end;

  TProcKind = (pkSub, pkFunction, pkPropGet, pkPropLet, pkPropSet);

  TVBSProc = class
  public
    Name: string;
    Key: string;
    Kind: TProcKind;
    Params: array of TParamDef;
    Body: TStmtList;
    IsPublic: Boolean;
    IsDefault: Boolean;
    Line: Integer;
    Module: TVBSModule;
    constructor Create;
    destructor Destroy; override;
  end;

  TVBSClassDef = class
  public
    Name: string;
    Key: string;
    Fields: TDictionary<string, Boolean>;   // key -> public
    Methods: TDictionary<string, TVBSProc>;
    PropGet: TDictionary<string, TVBSProc>;
    PropLet: TDictionary<string, TVBSProc>;
    PropSet: TDictionary<string, TVBSProc>;
    DefaultKey: string;
    InitStmts: TStmtList;
    Procs: TObjectList<TVBSProc>;
    Module: TVBSModule;
    constructor Create;
    destructor Destroy; override;
  end;

  TVBSProgram = class
  public
    Stmts: TStmtList;
    Procs: TObjectList<TVBSProc>;
    Classes: TObjectList<TVBSClassDef>;
    OptionExplicit: Boolean;
    constructor Create;
    destructor Destroy; override;
  end;

  TVBSModule = class
  public
    Name: string;
    Globals: TVBSScope;
    Procs: TDictionary<string, TVBSProc>;
    ClassDefs: TDictionary<string, TVBSClassDef>;
    Programs: TObjectList<TVBSProgram>;
    OptionExplicit: Boolean;
    constructor Create(const AName: string);
    destructor Destroy; override;
    procedure Reset;
  end;

  { ---- expressions ---- }

  TLiteralExpr = class(TExpr)
  public
    Value: Variant;
    function Eval(I: TVBSInterp): Variant; override;
  end;

  TIdentExpr = class(TExpr)
  public
    Name: string;
    Key: string;
    Args: TExprList;
    HasParens: Boolean;
    destructor Destroy; override;
    function Eval(I: TVBSInterp): Variant; override;
  end;

  TMemberExpr = class(TExpr)
  public
    Obj: TExpr;          // nil: member of the current With object
    Name: string;
    Args: TExprList;
    HasParens: Boolean;
    destructor Destroy; override;
    function Eval(I: TVBSInterp): Variant; override;
  end;

  TIndexExpr = class(TExpr)
  public
    Target: TExpr;
    Args: TExprList;
    destructor Destroy; override;
    function Eval(I: TVBSInterp): Variant; override;
  end;

  TNewExpr = class(TExpr)
  public
    Name: string;
    Key: string;
    function Eval(I: TVBSInterp): Variant; override;
  end;

  TMeExpr = class(TExpr)
  public
    function Eval(I: TVBSInterp): Variant; override;
  end;

  TParenExpr = class(TExpr)
  public
    Inner: TExpr;
    destructor Destroy; override;
    function Eval(I: TVBSInterp): Variant; override;
  end;

  TUnaryOp = (uoNeg, uoNot, uoPlus);

  TUnaryExpr = class(TExpr)
  public
    Op: TUnaryOp;
    Operand: TExpr;
    destructor Destroy; override;
    function Eval(I: TVBSInterp): Variant; override;
  end;

  TBinaryOp = (boAdd, boSub, boMul, boDiv, boIDiv, boMod, boPow, boConcat,
    boEq, boNe, boLt, boGt, boLe, boGe, boIs, boAnd, boOr, boXor, boEqv, boImp);

  TBinaryExpr = class(TExpr)
  public
    Op: TBinaryOp;
    L, R: TExpr;
    destructor Destroy; override;
    function Eval(I: TVBSInterp): Variant; override;
  end;

  { ---- statements ---- }

  TDimItem = record
    Name: string;
    Key: string;
    IsArray: Boolean;
    Dims: TExprList;
  end;

  TDimStmt = class(TStmt)
  public
    Items: array of TDimItem;
    function Exec(I: TVBSInterp): TSignal; override;
  end;

  TReDimStmt = class(TStmt)
  public
    Preserve: Boolean;
    Items: array of TDimItem;
    function Exec(I: TVBSInterp): TSignal; override;
  end;

  TConstItem = record
    Name: string;
    Key: string;
    Value: TExpr;
  end;

  TConstStmt = class(TStmt)
  public
    Items: array of TConstItem;
    function Exec(I: TVBSInterp): TSignal; override;
  end;

  TAssignStmt = class(TStmt)
  public
    Target: TExpr;
    Value: TExpr;
    IsSet: Boolean;
    destructor Destroy; override;
    function Exec(I: TVBSInterp): TSignal; override;
  end;

  TCallStmt = class(TStmt)
  public
    Expr: TExpr;
    destructor Destroy; override;
    function Exec(I: TVBSInterp): TSignal; override;
  end;

  TIfStmt = class(TStmt)
  public
    Conds: TExprList;
    Blocks: array of TStmtList;
    ElseBlock: TStmtList;
    destructor Destroy; override;
    function Exec(I: TVBSInterp): TSignal; override;
  end;

  TForStmt = class(TStmt)
  public
    VarName, VarKey: string;
    StartE, EndE, StepE: TExpr;
    Body: TStmtList;
    destructor Destroy; override;
    function Exec(I: TVBSInterp): TSignal; override;
  end;

  TForEachStmt = class(TStmt)
  public
    VarName, VarKey: string;
    Coll: TExpr;
    Body: TStmtList;
    destructor Destroy; override;
    function Exec(I: TVBSInterp): TSignal; override;
  end;

  TDoMode = (dmNone, dmPre, dmPost);

  TDoStmt = class(TStmt)
  public
    Mode: TDoMode;
    IsUntil: Boolean;
    Cond: TExpr;
    Body: TStmtList;
    destructor Destroy; override;
    function Exec(I: TVBSInterp): TSignal; override;
  end;

  TCaseItem = record
    Values: TExprList;   // empty = Case Else
    Body: TStmtList;
  end;

  TSelectStmt = class(TStmt)
  public
    Test: TExpr;
    Cases: array of TCaseItem;
    destructor Destroy; override;
    function Exec(I: TVBSInterp): TSignal; override;
  end;

  TExitStmt = class(TStmt)
  public
    Signal: TSignal;
    function Exec(I: TVBSInterp): TSignal; override;
  end;

  TOnErrorStmt = class(TStmt)
  public
    ResumeNext: Boolean;
    function Exec(I: TVBSInterp): TSignal; override;
  end;

  TWithStmt = class(TStmt)
  public
    Obj: TExpr;
    Body: TStmtList;
    destructor Destroy; override;
    function Exec(I: TVBSInterp): TSignal; override;
  end;

  TEraseStmt = class(TStmt)
  public
    Key: string;
    function Exec(I: TVBSInterp): TSignal; override;
  end;

  TNopStmt = class(TStmt)
  public
    function Exec(I: TVBSInterp): TSignal; override;
  end;

  { ---- builtins ---- }

  TBuiltinFn = function(I: TVBSInterp; const A: array of Variant): Variant;
  TBuiltinRec = record
    Fn: TBuiltinFn;
    MinArgs: Integer;
    MaxArgs: Integer;   // -1 = unlimited
    Name: string;
  end;
  TProgIdFunc = function: IDispatch;
  TProgIdMethod = function: IDispatch of object;
  TProgIdRec = record
    Fn: TProgIdFunc;
    Safe: Boolean;
  end;

  TVBSEchoEvent = procedure(const Text: string) of object;
  TVBSMsgBoxEvent = function(const Prompt: string; Buttons: Integer; const Title: string): Integer of object;
  TVBSInputBoxEvent = function(const Prompt, Title, Default: string; out Cancelled: Boolean): string of object;
  TVBSTimeoutEvent = function: Boolean of object;

  TParseProgramFunc = function(const Src: string): TVBSProgram;
  TParseExprFunc = function(const Src: string): TExpr;

  { ---- Err object ---- }

  TVBSErrObject = class(TVBSNativeObject)
  public
    Number: Integer;
    Description: string;
    Source: string;
    HelpFile: string;
    HelpContext: Integer;
    procedure Clear;
    procedure SetFrom(E: EVBSError);
  protected
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant; override;
    function GetTypeName: string; override;
  end;

  { ---- instance of a script class ---- }

  TVBSInstance = class(TVBSNativeObject)
  public
    Interp: TVBSInterp;
    Def: TVBSClassDef;
    Fields: TDictionary<string, TVBSVar>;
    Owned: TObjectList<TVBSVar>;
    constructor Create(AInterp: TVBSInterp; ADef: TVBSClassDef);
    destructor Destroy; override;
    procedure Init;
  protected
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant; override;
    function GetTypeName: string; override;
  end;

  { ---- interpreter ---- }

  TVBSInterp = class
  private
    FWith: TVarArr;
    FWithCount: Integer;
    FTick: Integer;
    FErrVar: Variant;
  public
    Module: TVBSModule;
    GlobalModule: TVBSModule;
    Scope: TVBSScope;
    Err: TVBSErrObject;
    Named: TDictionary<string, Variant>;
    MemberObjs: TVarArr;
    MemberCount: Integer;
    CustomProgIds: TDictionary<string, TProgIdMethod>;
    Depth: Integer;
    MaxDepth: Integer;
    TimeoutMs: Integer;
    StartTick: UInt64;
    TextCompare: Boolean;
    UseSafeSubset: Boolean;
    AllowUI: Boolean;
    ScriptName: string;
    Arguments: TStringList;
    OnEcho: TVBSEchoEvent;
    OnMsgBox: TVBSMsgBoxEvent;
    OnInputBox: TVBSInputBoxEvent;
    OnTimeout: TVBSTimeoutEvent;
    constructor Create;
    destructor Destroy; override;

    procedure BeginRun;
    procedure Tick;
    procedure CheckTimeout;

    function FindVar(const Key: string): TVBSVar;
    function FindProc(const Key: string; out Proc: TVBSProc; out Inst: TVBSInstance): Boolean;
    function LookupNamed(const Key: string; out V: Variant): Boolean;
    function TryMemberItems(const Name: string; const Args: array of Variant; out R: Variant): Boolean;
    function EvalIdent(Node: TIdentExpr): Variant;

    function ExecBlock(L: TStmtList): TSignal;
    procedure SetErrorFrom(E: Exception; S: TNode);
    function CallProc(P: TVBSProc; Inst: TVBSInstance; const Vals: array of Variant;
      const Boxes: array of TVBSVar): Variant;
    function CallProcExprs(P: TVBSProc; Inst: TVBSInstance; const Args: TExprList): Variant;
    function IndexValue(const V: Variant; const Args: array of Variant): Variant;
    procedure AssignIndexed(var Container: Variant; const Idx: array of Variant; const V: Variant);
    procedure AssignVar(const Key, Name: string; const V: Variant; IsSet: Boolean);
    procedure AssignTo(Target: TExpr; const V: Variant; IsSet: Boolean);

    procedure PushWith(const V: Variant);
    procedure PopWith;
    function WithTop: Variant;

    function InstantiateClass(Def: TVBSClassDef): Variant;
    function FindClass(const Key: string): TVBSClassDef;
    function CreateObject(const ProgId: string): Variant;

    procedure LoadProgram(Prog: TVBSProgram; M: TVBSModule);
    procedure RunProgram(Prog: TVBSProgram; M: TVBSModule);
    function EvalSource(const Src: string): Variant;
    procedure ExecSource(const Src: string; InGlobal: Boolean);
    procedure AddMemberObject(const V: Variant);

    procedure Echo(const S: string);
    procedure ResetNamed;
  end;

var
  ParseProgramHook: TParseProgramFunc;
  ParseExprHook: TParseExprFunc;

procedure RegisterBuiltin(const Name: string; MinArgs, MaxArgs: Integer; Fn: TBuiltinFn);
procedure RegisterConst(const Name: string; const V: Variant);
procedure RegisterProgId(const ProgId: string; Fn: TProgIdFunc; Safe: Boolean);
function FindBuiltin(const Key: string; out Rec: TBuiltinRec): Boolean;
function FindConst(const Key: string; out V: Variant): Boolean;
function EvalExprs(I: TVBSInterp; const E: TExprList): TVarArr;
procedure FreeExprs(var E: TExprList);

implementation

var
  Builtins: TDictionary<string, TBuiltinRec>;
  Consts: TDictionary<string, Variant>;
  ProgIds: TDictionary<string, TProgIdRec>;

procedure RegisterBuiltin(const Name: string; MinArgs, MaxArgs: Integer; Fn: TBuiltinFn);
var
  R: TBuiltinRec;
begin
  R.Fn := Fn;
  R.MinArgs := MinArgs;
  R.MaxArgs := MaxArgs;
  R.Name := Name;
  Builtins.AddOrSetValue(UpperCase(Name), R);
end;

procedure RegisterConst(const Name: string; const V: Variant);
begin
  Consts.AddOrSetValue(UpperCase(Name), V);
end;

procedure RegisterProgId(const ProgId: string; Fn: TProgIdFunc; Safe: Boolean);
var
  R: TProgIdRec;
begin
  R.Fn := Fn;
  R.Safe := Safe;
  ProgIds.AddOrSetValue(UpperCase(ProgId), R);
end;

function FindBuiltin(const Key: string; out Rec: TBuiltinRec): Boolean;
begin
  Result := Builtins.TryGetValue(Key, Rec);
end;

function FindConst(const Key: string; out V: Variant): Boolean;
begin
  Result := Consts.TryGetValue(Key, V);
end;

function EvalExprs(I: TVBSInterp; const E: TExprList): TVarArr;
var
  K: Integer;
begin
  SetLength(Result, Length(E));
  for K := 0 to High(E) do
    Result[K] := E[K].Eval(I);
end;

procedure FreeExprs(var E: TExprList);
var
  K: Integer;
begin
  for K := 0 to High(E) do
    E[K].Free;
  E := nil;
end;

function IsIntVal(const V: Variant): Boolean;
begin
  if VIsArray(V) then
    Exit(False);
  case VBase(V) of
    varSmallint, varInteger, varByte, varShortInt, varWord, varLongWord, varInt64,
    varUInt64, varBoolean, varEmpty: Result := True;
  else
    Result := False;
  end;
end;

{ ===== TVBSScope ===== }

constructor TVBSScope.Create;
begin
  inherited Create;
  Vars := TDictionary<string, TVBSVar>.Create;
  Owned := TObjectList<TVBSVar>.Create(True);
end;

destructor TVBSScope.Destroy;
begin
  Vars.Free;
  Owned.Free;
  inherited;
end;

function TVBSScope.NewOwned: TVBSVar;
begin
  Result := TVBSVar.Create;
  Owned.Add(Result);
end;

function TVBSScope.Declare(const Key: string): TVBSVar;
begin
  if not Vars.TryGetValue(Key, Result) then
  begin
    Result := NewOwned;
    Vars.Add(Key, Result);
  end;
end;

{ ===== definitions ===== }

constructor TVBSProc.Create;
begin
  inherited;
  Body := TStmtList.Create(True);
  IsPublic := True;
end;

destructor TVBSProc.Destroy;
begin
  Body.Free;
  inherited;
end;

constructor TVBSClassDef.Create;
begin
  inherited;
  Fields := TDictionary<string, Boolean>.Create;
  Methods := TDictionary<string, TVBSProc>.Create;
  PropGet := TDictionary<string, TVBSProc>.Create;
  PropLet := TDictionary<string, TVBSProc>.Create;
  PropSet := TDictionary<string, TVBSProc>.Create;
  InitStmts := TStmtList.Create(True);
  Procs := TObjectList<TVBSProc>.Create(True);
end;

destructor TVBSClassDef.Destroy;
begin
  Fields.Free;
  Methods.Free;
  PropGet.Free;
  PropLet.Free;
  PropSet.Free;
  InitStmts.Free;
  Procs.Free;
  inherited;
end;

constructor TVBSProgram.Create;
begin
  inherited;
  Stmts := TStmtList.Create(True);
  Procs := TObjectList<TVBSProc>.Create(True);
  Classes := TObjectList<TVBSClassDef>.Create(True);
end;

destructor TVBSProgram.Destroy;
begin
  Stmts.Free;
  Procs.Free;
  Classes.Free;
  inherited;
end;

constructor TVBSModule.Create(const AName: string);
begin
  inherited Create;
  Name := AName;
  Globals := TVBSScope.Create;
  Procs := TDictionary<string, TVBSProc>.Create;
  ClassDefs := TDictionary<string, TVBSClassDef>.Create;
  Programs := TObjectList<TVBSProgram>.Create(True);
end;

destructor TVBSModule.Destroy;
begin
  Globals.Free;   // release script objects before the code that implements them
  Procs.Free;
  ClassDefs.Free;
  Programs.Free;
  inherited;
end;

procedure TVBSModule.Reset;
begin
  Globals.Free;
  Globals := TVBSScope.Create;
  Procs.Clear;
  ClassDefs.Clear;
  Programs.Clear;
  OptionExplicit := False;
end;

{ ===== expressions ===== }

function TLiteralExpr.Eval(I: TVBSInterp): Variant;
begin
  Result := Value;
end;

destructor TIdentExpr.Destroy;
begin
  FreeExprs(Args);
  inherited;
end;

function TIdentExpr.Eval(I: TVBSInterp): Variant;
begin
  Result := I.EvalIdent(Self);
end;

destructor TMemberExpr.Destroy;
begin
  Obj.Free;
  FreeExprs(Args);
  inherited;
end;

function TMemberExpr.Eval(I: TVBSInterp): Variant;
var
  O: Variant;
begin
  if Obj = nil then
    O := I.WithTop
  else
    O := Obj.Eval(I);
  if Length(Args) = 0 then
    Result := ObjCall(O, Name, mkGet, [])
  else
    Result := ObjCall(O, Name, mkGet, EvalExprs(I, Args));
end;

destructor TIndexExpr.Destroy;
begin
  Target.Free;
  FreeExprs(Args);
  inherited;
end;

function TIndexExpr.Eval(I: TVBSInterp): Variant;
begin
  Result := I.IndexValue(Target.Eval(I), EvalExprs(I, Args));
end;

function TNewExpr.Eval(I: TVBSInterp): Variant;
var
  Def: TVBSClassDef;
begin
  Def := I.FindClass(Key);
  if Def <> nil then
    Exit(I.InstantiateClass(Def));
  if Key = 'REGEXP' then
    Exit(I.CreateObject('VBScript.RegExp'));
  raise EVBSError.Create(506, 'Class not defined: ''' + Name + '''');
end;

function TMeExpr.Eval(I: TVBSInterp): Variant;
var
  D: IDispatch;
begin
  if I.Scope.Instance = nil then
    raise EVBSError.Create(VBE_OBJECT_REQUIRED, 'Invalid use of ''Me'' keyword');
  D := I.Scope.Instance;
  Result := D;
end;

destructor TParenExpr.Destroy;
begin
  Inner.Free;
  inherited;
end;

function TParenExpr.Eval(I: TVBSInterp): Variant;
begin
  Result := Inner.Eval(I);
end;

destructor TUnaryExpr.Destroy;
begin
  Operand.Free;
  inherited;
end;

function TUnaryExpr.Eval(I: TVBSInterp): Variant;
begin
  case Op of
    uoNeg: Result := VNeg(Operand.Eval(I));
    uoNot: Result := VNot(Operand.Eval(I));
  else
    Result := VDeref(Operand.Eval(I));
  end;
end;

destructor TBinaryExpr.Destroy;
begin
  L.Free;
  R.Free;
  inherited;
end;

function TBinaryExpr.Eval(I: TVBSInterp): Variant;
var
  A, B: Variant;
  C: Integer;
begin
  A := L.Eval(I);
  B := R.Eval(I);
  case Op of
    boAdd: Result := VAdd(A, B);
    boSub: Result := VSub(A, B);
    boMul: Result := VMul(A, B);
    boDiv: Result := VDiv(A, B);
    boIDiv: Result := VIDiv(A, B);
    boMod: Result := VMod(A, B);
    boPow: Result := VPow(A, B);
    boConcat: Result := VConcat(A, B);
    boAnd: Result := VAnd(A, B);
    boOr: Result := VOr(A, B);
    boXor: Result := VXor(A, B);
    boEqv: Result := VEqv(A, B);
    boImp: Result := VImp(A, B);
    boIs:
      begin
        if not (VIsObject(A) and VIsObject(B)) then
        begin
          if VIsNull(A) or VIsNull(B) then
            Exit(Null);
          raise EVBSError.Create(VBE_OBJECT_REQUIRED);
        end;
        Result := TVarData(A).VDispatch = TVarData(B).VDispatch;
      end;
  else
    begin
      C := VCompare(A, B, I.TextCompare);
      if C = -2 then
        Exit(Null);
      case Op of
        boEq: Result := C = 0;
        boNe: Result := C <> 0;
        boLt: Result := C < 0;
        boGt: Result := C > 0;
        boLe: Result := C <= 0;
      else
        Result := C >= 0;
      end;
    end;
  end;
end;

{ ===== statements ===== }

function MakeArrayFromDims(I: TVBSInterp; const Dims: TExprList): Variant;
var
  Bounds: array of Integer;
  K, H: Integer;
begin
  SetLength(Bounds, Length(Dims) * 2);
  for K := 0 to High(Dims) do
  begin
    H := VToLong(Dims[K].Eval(I));
    if H < -1 then
      raise EVBSError.Create(VBE_SUBSCRIPT);
    Bounds[K * 2] := 0;
    Bounds[K * 2 + 1] := H;
  end;
  Result := VArrayCreate(Bounds);
end;

function TDimStmt.Exec(I: TVBSInterp): TSignal;
var
  K: Integer;
  B: TVBSVar;
begin
  for K := 0 to High(Items) do
  begin
    B := I.Scope.Declare(Items[K].Key);
    if Items[K].IsArray then
    begin
      if Length(Items[K].Dims) > 0 then
        B.Value := MakeArrayFromDims(I, Items[K].Dims)
      else
        B.Value := VArrayFromList([]);
    end;
  end;
  Result := sgNone;
end;

procedure CopyArrayOverlap(const Src: Variant; var Dst: Variant);
var
  Dims, K, D: Integer;
  Lo, Hi, Idx: array of Integer;
  Done: Boolean;
begin
  Dims := VArrayDims(Src);
  if Dims <> VArrayDims(Dst) then
    raise EVBSError.Create(VBE_SUBSCRIPT);
  SetLength(Lo, Dims);
  SetLength(Hi, Dims);
  SetLength(Idx, Dims);
  for K := 0 to Dims - 1 do
  begin
    Lo[K] := Max(VArrayLow(Src, K + 1), VArrayLow(Dst, K + 1));
    Hi[K] := Min(VArrayHigh(Src, K + 1), VArrayHigh(Dst, K + 1));
    if Hi[K] < Lo[K] then
      Exit;
    Idx[K] := Lo[K];
  end;
  Done := False;
  while not Done do
  begin
    VArrayPut(Dst, Idx, VArrayGet(Src, Idx));
    D := 0;
    while True do
    begin
      if D >= Dims then
      begin
        Done := True;
        Break;
      end;
      Inc(Idx[D]);
      if Idx[D] <= Hi[D] then
        Break;
      Idx[D] := Lo[D];
      Inc(D);
    end;
  end;
end;

function TReDimStmt.Exec(I: TVBSInterp): TSignal;
var
  K: Integer;
  B: TVBSVar;
  NewArr: Variant;
begin
  for K := 0 to High(Items) do
  begin
    B := I.FindVar(Items[K].Key);
    if B = nil then
      B := I.Scope.Declare(Items[K].Key);
    NewArr := MakeArrayFromDims(I, Items[K].Dims);
    if Preserve and VIsArray(B.Value) then
      CopyArrayOverlap(B.Value, NewArr);
    B.Value := NewArr;
  end;
  Result := sgNone;
end;

function TConstStmt.Exec(I: TVBSInterp): TSignal;
var
  K: Integer;
  B: TVBSVar;
begin
  for K := 0 to High(Items) do
  begin
    B := I.Scope.Declare(Items[K].Key);
    B.Value := Items[K].Value.Eval(I);
    B.IsConst := True;
  end;
  Result := sgNone;
end;

destructor TAssignStmt.Destroy;
begin
  Target.Free;
  Value.Free;
  inherited;
end;

function TAssignStmt.Exec(I: TVBSInterp): TSignal;
var
  V: Variant;
begin
  V := Value.Eval(I);
  if IsSet then
  begin
    if not VIsObject(V) then
      raise EVBSError.Create(VBE_OBJECT_REQUIRED);
  end
  else if VIsObject(V) then
    V := VDeref(V);
  I.AssignTo(Target, V, IsSet);
  Result := sgNone;
end;

destructor TCallStmt.Destroy;
begin
  Expr.Free;
  inherited;
end;

function TCallStmt.Exec(I: TVBSInterp): TSignal;
begin
  Expr.Eval(I);
  Result := sgNone;
end;

destructor TIfStmt.Destroy;
var
  K: Integer;
begin
  FreeExprs(Conds);
  for K := 0 to High(Blocks) do
    Blocks[K].Free;
  ElseBlock.Free;
  inherited;
end;

function TIfStmt.Exec(I: TVBSInterp): TSignal;
var
  K: Integer;
begin
  for K := 0 to High(Conds) do
    if VCondition(Conds[K].Eval(I)) then
      Exit(I.ExecBlock(Blocks[K]));
  if ElseBlock <> nil then
    Exit(I.ExecBlock(ElseBlock));
  Result := sgNone;
end;

destructor TForStmt.Destroy;
begin
  StartE.Free;
  EndE.Free;
  StepE.Free;
  Body.Free;
  inherited;
end;

function TForStmt.Exec(I: TVBSInterp): TSignal;
var
  VS, VE, VT: Variant;
  CI, EI, SI: Int64;
  CD, ED, SD: Double;
  Box: TVBSVar;
  Sig: TSignal;
begin
  Result := sgNone;
  VS := StartE.Eval(I);
  VE := EndE.Eval(I);
  if StepE <> nil then
    VT := StepE.Eval(I)
  else
    VT := 1;
  if IsIntVal(VS) and IsIntVal(VE) and IsIntVal(VT) then
  begin
    CI := VToInt64(VS);
    EI := VToInt64(VE);
    SI := VToInt64(VT);
    while ((SI >= 0) and (CI <= EI)) or ((SI < 0) and (CI >= EI)) do
    begin
      I.AssignVar(VarKey, VarName, VMakeInt(CI, True), False);
      Sig := I.ExecBlock(Body);
      if Sig = sgExitFor then
        Break;
      if Sig <> sgNone then
        Exit(Sig);
      I.Tick;
      Box := I.FindVar(VarKey);
      if Box <> nil then
        CI := VToInt64(Box.Value);
      CI := CI + SI;
    end;
  end
  else
  begin
    CD := VToDouble(VS);
    ED := VToDouble(VE);
    SD := VToDouble(VT);
    while ((SD >= 0) and (CD <= ED)) or ((SD < 0) and (CD >= ED)) do
    begin
      I.AssignVar(VarKey, VarName, CD, False);
      Sig := I.ExecBlock(Body);
      if Sig = sgExitFor then
        Break;
      if Sig <> sgNone then
        Exit(Sig);
      I.Tick;
      Box := I.FindVar(VarKey);
      if Box <> nil then
        CD := VToDouble(Box.Value);
      CD := CD + SD;
    end;
  end;
end;

destructor TForEachStmt.Destroy;
begin
  Coll.Free;
  Body.Free;
  inherited;
end;

function TForEachStmt.Exec(I: TVBSInterp): TSignal;
var
  Items: TArray<Variant>;
  K: Integer;
  Sig: TSignal;
begin
  Result := sgNone;
  Items := VEnumerate(Coll.Eval(I));
  for K := 0 to High(Items) do
  begin
    I.AssignVar(VarKey, VarName, Items[K], True);
    Sig := I.ExecBlock(Body);
    if Sig = sgExitFor then
      Break;
    if Sig <> sgNone then
      Exit(Sig);
    I.Tick;
  end;
end;

destructor TDoStmt.Destroy;
begin
  Cond.Free;
  Body.Free;
  inherited;
end;

function TDoStmt.Exec(I: TVBSInterp): TSignal;
var
  C: Boolean;
  Sig: TSignal;
begin
  Result := sgNone;
  while True do
  begin
    if Mode = dmPre then
    begin
      C := VCondition(Cond.Eval(I));
      if IsUntil then C := not C;
      if not C then Break;
    end;
    Sig := I.ExecBlock(Body);
    if Sig = sgExitDo then
      Break;
    if Sig <> sgNone then
      Exit(Sig);
    I.Tick;
    if Mode = dmPost then
    begin
      C := VCondition(Cond.Eval(I));
      if IsUntil then C := not C;
      if not C then Break;
    end;
  end;
end;

destructor TSelectStmt.Destroy;
var
  K: Integer;
begin
  Test.Free;
  for K := 0 to High(Cases) do
  begin
    FreeExprs(Cases[K].Values);
    Cases[K].Body.Free;
  end;
  inherited;
end;

function TSelectStmt.Exec(I: TVBSInterp): TSignal;
var
  T, V: Variant;
  K, J: Integer;
begin
  T := Test.Eval(I);
  for K := 0 to High(Cases) do
  begin
    if Length(Cases[K].Values) = 0 then
      Exit(I.ExecBlock(Cases[K].Body));
    for J := 0 to High(Cases[K].Values) do
    begin
      V := Cases[K].Values[J].Eval(I);
      if VCompare(T, V, I.TextCompare) = 0 then
        Exit(I.ExecBlock(Cases[K].Body));
    end;
  end;
  Result := sgNone;
end;

function TExitStmt.Exec(I: TVBSInterp): TSignal;
begin
  Result := Signal;
end;

function TOnErrorStmt.Exec(I: TVBSInterp): TSignal;
begin
  I.Scope.ResumeNext := ResumeNext;
  I.Err.Clear;
  Result := sgNone;
end;

destructor TWithStmt.Destroy;
begin
  Obj.Free;
  Body.Free;
  inherited;
end;

function TWithStmt.Exec(I: TVBSInterp): TSignal;
begin
  I.PushWith(Obj.Eval(I));
  try
    Result := I.ExecBlock(Body);
  finally
    I.PopWith;
  end;
end;

function TEraseStmt.Exec(I: TVBSInterp): TSignal;
var
  B: TVBSVar;
begin
  B := I.FindVar(Key);
  if (B <> nil) and VIsArray(B.Value) then
    B.Value := VArrayFromList([]);
  Result := sgNone;
end;

function TNopStmt.Exec(I: TVBSInterp): TSignal;
begin
  Result := sgNone;
end;

{ ===== TVBSErrObject ===== }

procedure TVBSErrObject.Clear;
begin
  Number := 0;
  Description := '';
  Source := '';
  HelpFile := '';
  HelpContext := 0;
end;

procedure TVBSErrObject.SetFrom(E: EVBSError);
begin
  Number := E.Number;
  Description := E.Message;
  Source := E.Source;
  HelpFile := E.HelpFile;
  HelpContext := E.HelpContext;
end;

function TVBSErrObject.GetTypeName: string;
begin
  Result := 'ErrObject';
end;

function TVBSErrObject.CallMember(const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
var
  E: EVBSError;
  Num: Integer;
  Desc, Src: string;
begin
  VarClear(Result);
  case IndexText(Name, ['', 'NUMBER', 'DESCRIPTION', 'SOURCE', 'HELPFILE', 'HELPCONTEXT', 'CLEAR', 'RAISE']) of
    0, 1:
      if Kind = mkGet then Result := Number else Number := VToLong(Args[High(Args)]);
    2:
      if Kind = mkGet then Result := Description else Description := VToStr(Args[High(Args)]);
    3:
      if Kind = mkGet then Result := Source else Source := VToStr(Args[High(Args)]);
    4:
      if Kind = mkGet then Result := HelpFile else HelpFile := VToStr(Args[High(Args)]);
    5:
      if Kind = mkGet then Result := HelpContext else HelpContext := VToLong(Args[High(Args)]);
    6: Clear;
    7:
      begin
        if Length(Args) < 1 then
          raise EVBSError.Create(VBE_WRONG_ARGS);
        Num := VToLong(Args[0]);
        if Num = 0 then
          raise EVBSError.Create(VBE_ILLEGAL_CALL);
        Src := '';
        Desc := '';
        if (Length(Args) > 1) and not VIsEmpty(Args[1]) then Src := VToStr(Args[1]);
        if (Length(Args) > 2) and not VIsEmpty(Args[2]) then Desc := VToStr(Args[2]);
        if Desc = '' then
        begin
          if Num = Number then Desc := Description;
          if Desc = '' then Desc := VBSErrorMessage(Num);
        end;
        if Src = '' then Src := VBS_SOURCE_RUNTIME;
        E := EVBSError.Create(Num, Desc, Src);
        if Length(Args) > 3 then E.HelpFile := VToStr(Args[3]);
        if Length(Args) > 4 then E.HelpContext := VToLong(Args[4]);
        raise E;
      end;
  else
    MemberNotFound(Name);
  end;
end;

{ ===== TVBSInstance ===== }

constructor TVBSInstance.Create(AInterp: TVBSInterp; ADef: TVBSClassDef);
begin
  inherited Create;
  Interp := AInterp;
  Def := ADef;
  Fields := TDictionary<string, TVBSVar>.Create;
  Owned := TObjectList<TVBSVar>.Create(True);
end;

destructor TVBSInstance.Destroy;
begin
  Fields.Free;
  Owned.Free;
  inherited;
end;

function TVBSInstance.GetTypeName: string;
begin
  Result := Def.Name;
end;

procedure TVBSInstance.Init;
var
  Pair: TPair<string, Boolean>;
  VPair: TPair<string, TVBSVar>;
  B: TVBSVar;
  P: TVBSProc;
  NS, Saved: TVBSScope;
  SavedMod: TVBSModule;
begin
  for Pair in Def.Fields do
  begin
    B := TVBSVar.Create;
    Owned.Add(B);
    Fields.Add(Pair.Key, B);
  end;
  if Def.InitStmts.Count > 0 then
  begin
    NS := TVBSScope.Create;
    Saved := Interp.Scope;
    SavedMod := Interp.Module;
    try
      NS.Instance := Self;
      Interp.Scope := NS;
      if Def.Module <> nil then
        Interp.Module := Def.Module;
      Interp.ExecBlock(Def.InitStmts);
    finally
      Interp.Scope := Saved;
      Interp.Module := SavedMod;
    end;
    // keep constants alive: move them to the instance
    for VPair in NS.Vars do
    begin
      B := VPair.Value;
      NS.Owned.Extract(B);
      Owned.Add(B);
      Fields.AddOrSetValue(VPair.Key, B);
    end;
    NS.Free;
  end;
  if Def.Methods.TryGetValue('CLASS_INITIALIZE', P) then
    Interp.CallProc(P, Self, [], []);
end;

function TVBSInstance.CallMember(const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
var
  Key: string;
  P: TVBSProc;
  B: TVBSVar;
  Inside, Pub: Boolean;
  Idx: TVarArr;
  K: Integer;
begin
  VarClear(Result);
  Key := UpperCase(Name);
  if Key = '' then
    Key := Def.DefaultKey;
  if Key = '' then
    MemberNotFound(Name);
  Inside := Interp.Scope.Instance = Self;
  case Kind of
    mkGet:
      begin
        if Def.PropGet.TryGetValue(Key, P) and (Inside or P.IsPublic) then
          Exit(Interp.CallProc(P, Self, Args, []));
        if Def.Methods.TryGetValue(Key, P) and (Inside or P.IsPublic) then
          Exit(Interp.CallProc(P, Self, Args, []));
        if Fields.TryGetValue(Key, B) and Def.Fields.TryGetValue(Key, Pub) and (Inside or Pub) then
        begin
          if Length(Args) = 0 then
            Exit(B.Value);
          Exit(Interp.IndexValue(B.Value, Args));
        end;
        MemberNotFound(Name);
      end;
  else
    begin
      if Kind = mkSet then
      begin
        if Def.PropSet.TryGetValue(Key, P) and (Inside or P.IsPublic) then
          Exit(Interp.CallProc(P, Self, Args, []));
        if Def.PropLet.TryGetValue(Key, P) and (Inside or P.IsPublic) then
          Exit(Interp.CallProc(P, Self, Args, []));
      end
      else
      begin
        if Def.PropLet.TryGetValue(Key, P) and (Inside or P.IsPublic) then
          Exit(Interp.CallProc(P, Self, Args, []));
        if Def.PropSet.TryGetValue(Key, P) and (Inside or P.IsPublic) and VIsObject(Args[High(Args)]) then
          Exit(Interp.CallProc(P, Self, Args, []));
      end;
      if Fields.TryGetValue(Key, B) and Def.Fields.TryGetValue(Key, Pub) and (Inside or Pub) then
      begin
        if B.IsConst then
          raise EVBSError.Create(VBE_ILLEGAL_ASSIGN);
        if Length(Args) = 1 then
          B.Value := Args[0]
        else
        begin
          SetLength(Idx, Length(Args) - 1);
          for K := 0 to High(Idx) do
            Idx[K] := Args[K];
          Interp.AssignIndexed(B.Value, Idx, Args[High(Args)]);
        end;
        Exit;
      end;
      MemberNotFound(Name);
    end;
  end;
end;

{ ===== TVBSInterp ===== }

constructor TVBSInterp.Create;
var
  D: IDispatch;
begin
  inherited;
  GlobalModule := TVBSModule.Create('Global');
  Module := GlobalModule;
  Scope := GlobalModule.Globals;
  Named := TDictionary<string, Variant>.Create;
  CustomProgIds := TDictionary<string, TProgIdMethod>.Create;
  Err := TVBSErrObject.Create;
  D := Err;
  FErrVar := D;
  Named.Add('ERR', FErrVar);
  MaxDepth := 300;
  TimeoutMs := 10000;
  AllowUI := True;
  ScriptName := 'script.vbs';
  Arguments := TStringList.Create;
  SetLength(FWith, 8);
end;

destructor TVBSInterp.Destroy;
begin
  // free script state first (objects it holds may reference the interpreter)
  Module := nil;
  Scope := nil;
  GlobalModule.Free;
  VarClear(FErrVar);
  Arguments.Free;
  Named.Free;
  CustomProgIds.Free;
  inherited;
end;

procedure TVBSInterp.BeginRun;
begin
  StartTick := GetTickCount64;
  Depth := 0;
  FWithCount := 0;
end;

procedure TVBSInterp.CheckTimeout;
var
  Cont: Boolean;
begin
  if TimeoutMs < 0 then
    Exit;
  if GetTickCount64 - StartTick > UInt64(TimeoutMs) then
  begin
    Cont := False;
    if Assigned(OnTimeout) then
      Cont := OnTimeout();
    if Cont then
      StartTick := GetTickCount64
    else
      raise EVBSTimeout.Create(VBE_TIMEOUT);
  end;
end;

procedure TVBSInterp.Tick;
begin
  Inc(FTick);
  if (FTick and 255) = 0 then
    CheckTimeout;
end;

procedure TVBSInterp.ResetNamed;
begin
  Named.Clear;
  Named.Add('ERR', FErrVar);
  MemberCount := 0;
  SetLength(MemberObjs, 0);
end;

procedure TVBSInterp.Echo(const S: string);
begin
  if Assigned(OnEcho) then
    OnEcho(S);
end;

function TVBSInterp.FindVar(const Key: string): TVBSVar;
begin
  if Scope.Vars.TryGetValue(Key, Result) then
    Exit;
  if Scope.Instance <> nil then
    if Scope.Instance.Fields.TryGetValue(Key, Result) then
      Exit;
  if Module.Globals.Vars.TryGetValue(Key, Result) then
    Exit;
  if GlobalModule <> Module then
    if GlobalModule.Globals.Vars.TryGetValue(Key, Result) then
      Exit;
  Result := nil;
end;

function TVBSInterp.FindProc(const Key: string; out Proc: TVBSProc; out Inst: TVBSInstance): Boolean;
begin
  Inst := nil;
  if Scope.Instance <> nil then
  begin
    if Scope.Instance.Def.Methods.TryGetValue(Key, Proc) or
       Scope.Instance.Def.PropGet.TryGetValue(Key, Proc) then
    begin
      Inst := Scope.Instance;
      Exit(True);
    end;
  end;
  if Module.Procs.TryGetValue(Key, Proc) then
    Exit(True);
  if GlobalModule <> Module then
    if GlobalModule.Procs.TryGetValue(Key, Proc) then
      Exit(True);
  Result := False;
end;

function TVBSInterp.FindClass(const Key: string): TVBSClassDef;
begin
  if Module.ClassDefs.TryGetValue(Key, Result) then
    Exit;
  if GlobalModule.ClassDefs.TryGetValue(Key, Result) then
    Exit;
  Result := nil;
end;

function TVBSInterp.LookupNamed(const Key: string; out V: Variant): Boolean;
begin
  Result := Named.TryGetValue(Key, V);
end;

procedure TVBSInterp.AddMemberObject(const V: Variant);
begin
  if MemberCount >= Length(MemberObjs) then
    SetLength(MemberObjs, MemberCount * 2 + 4);
  MemberObjs[MemberCount] := V;
  Inc(MemberCount);
end;

function TVBSInterp.TryMemberItems(const Name: string; const Args: array of Variant;
  out R: Variant): Boolean;
var
  K: Integer;
begin
  for K := 0 to MemberCount - 1 do
  begin
    try
      R := ObjCall(MemberObjs[K], Name, mkGet, Args);
      Exit(True);
    except
      on E: EVBSError do
        if E.Number <> VBE_NOT_SUPPORTED then
          raise;
    end;
  end;
  Result := False;
end;

function TVBSInterp.EvalIdent(Node: TIdentExpr): Variant;
var
  Box: TVBSVar;
  Proc: TVBSProc;
  Inst: TVBSInstance;
  V: Variant;
  Vals: TVarArr;
  B: TBuiltinRec;
  HasArgs: Boolean;
begin
  HasArgs := (Length(Node.Args) > 0) or Node.HasParens;
  Box := FindVar(Node.Key);
  if Box <> nil then
  begin
    if not HasArgs then
      Exit(Box.Value);
    Exit(IndexValue(Box.Value, EvalExprs(Self, Node.Args)));
  end;
  if FindProc(Node.Key, Proc, Inst) then
    Exit(CallProcExprs(Proc, Inst, Node.Args));
  if LookupNamed(Node.Key, V) then
  begin
    if not HasArgs then
      Exit(V);
    Exit(IndexValue(V, EvalExprs(Self, Node.Args)));
  end;
  if FindBuiltin(Node.Key, B) then
  begin
    Vals := EvalExprs(Self, Node.Args);
    if (Length(Vals) < B.MinArgs) or ((B.MaxArgs >= 0) and (Length(Vals) > B.MaxArgs)) then
      raise EVBSError.Create(VBE_WRONG_ARGS,
        VBSErrorMessage(VBE_WRONG_ARGS) + ': ''' + Node.Name + '''');
    Exit(B.Fn(Self, Vals));
  end;
  if FindConst(Node.Key, V) then
    Exit(V);
  if MemberCount > 0 then
  begin
    Vals := EvalExprs(Self, Node.Args);
    if TryMemberItems(Node.Name, Vals, V) then
      Exit(V);
  end;
  if HasArgs or Module.OptionExplicit then
    raise EVBSError.Create(VBE_UNDEFINED, VBSErrorMessage(VBE_UNDEFINED) + ': ''' + Node.Name + '''');
  VarClear(Result);
end;

procedure TVBSInterp.SetErrorFrom(E: Exception; S: TNode);
var
  Conv: EVBSError;
begin
  Conv := ConvertException(E);
  try
    if Conv.Line = 0 then
    begin
      Conv.Line := S.Line;
      Conv.Column := S.Col;
    end;
    Err.SetFrom(Conv);
  finally
    if Conv <> E then
      Conv.Free;
  end;
end;

function TVBSInterp.ExecBlock(L: TStmtList): TSignal;
var
  K: Integer;
  S: TStmt;
  Conv: EVBSError;
begin
  Result := sgNone;
  for K := 0 to L.Count - 1 do
  begin
    S := L[K];
    Tick;
    if Scope.ResumeNext then
    begin
      try
        Result := S.Exec(Self);
      except
        on E: EVBSQuit do raise;
        on E: EVBSTimeout do raise;
        on E: Exception do
          begin
            SetErrorFrom(E, S);
            Result := sgNone;
          end;
      end;
    end
    else
    begin
      try
        Result := S.Exec(Self);
      except
        on E: EVBSQuit do raise;
        on E: EVBSError do
          begin
            if E.Line = 0 then
            begin
              E.Line := S.Line;
              E.Column := S.Col;
            end;
            raise;
          end;
        on E: Exception do
          begin
            Conv := ConvertException(E);
            Conv.Line := S.Line;
            Conv.Column := S.Col;
            raise Conv;
          end;
      end;
    end;
    if Result <> sgNone then
      Exit;
  end;
end;

function TVBSInterp.CallProc(P: TVBSProc; Inst: TVBSInstance; const Vals: array of Variant;
  const Boxes: array of TVBSVar): Variant;
var
  NS, SavedScope: TVBSScope;
  SavedModule: TVBSModule;
  SavedWith, J, NP: Integer;
  B: TVBSVar;
begin
  VarClear(Result);
  NP := Length(P.Params);
  if Length(Vals) <> NP then
    raise EVBSError.Create(VBE_WRONG_ARGS,
      VBSErrorMessage(VBE_WRONG_ARGS) + ': ''' + P.Name + '''');
  if Depth >= MaxDepth then
    raise EVBSError.Create(VBE_OUT_OF_STACK);
  Inc(Depth);
  NS := TVBSScope.Create;
  SavedScope := Scope;
  SavedModule := Module;
  SavedWith := FWithCount;
  try
    NS.Instance := Inst;
    NS.ProcName := P.Key;
    if P.Kind in [pkFunction, pkPropGet] then
      NS.RetVar := NS.NewOwned;
    for J := 0 to NP - 1 do
    begin
      if P.Params[J].ByRef and (J <= High(Boxes)) and (Boxes[J] <> nil) then
        NS.Vars.AddOrSetValue(P.Params[J].Key, Boxes[J])
      else
      begin
        B := NS.Declare(P.Params[J].Key);
        B.Value := Vals[J];
      end;
    end;
    Scope := NS;
    if P.Module <> nil then
      Module := P.Module;
    ExecBlock(P.Body);
    if NS.RetVar <> nil then
      Result := NS.RetVar.Value;
  finally
    Scope := SavedScope;
    Module := SavedModule;
    FWithCount := SavedWith;
    Dec(Depth);
    NS.Free;
  end;
end;

function TVBSInterp.CallProcExprs(P: TVBSProc; Inst: TVBSInstance; const Args: TExprList): Variant;
var
  Vals: TVarArr;
  Boxes: array of TVBSVar;
  K: Integer;
  IE: TIdentExpr;
  Box: TVBSVar;
begin
  SetLength(Vals, Length(Args));
  SetLength(Boxes, Length(Args));
  for K := 0 to High(Args) do
  begin
    Box := nil;
    if Args[K] is TIdentExpr then
    begin
      IE := TIdentExpr(Args[K]);
      if (Length(IE.Args) = 0) and not IE.HasParens then
      begin
        Box := FindVar(IE.Key);
        if (Box <> nil) and Box.IsConst then
          Box := nil;
      end;
    end;
    Boxes[K] := Box;
    if Box <> nil then
      Vals[K] := Box.Value
    else
      Vals[K] := Args[K].Eval(Self);
  end;
  Result := CallProc(P, Inst, Vals, Boxes);
end;

function TVBSInterp.IndexValue(const V: Variant; const Args: array of Variant): Variant;
var
  Idx: array of Integer;
  K: Integer;
begin
  if VIsArray(V) then
  begin
    SetLength(Idx, Length(Args));
    for K := 0 to High(Args) do
      Idx[K] := VToLong(Args[K]);
    Exit(VArrayGet(V, Idx));
  end;
  if VIsObject(V) then
    Exit(ObjCall(V, '', mkGet, Args));
  raise EVBSError.Create(VBE_TYPE_MISMATCH);
end;

procedure TVBSInterp.AssignIndexed(var Container: Variant; const Idx: array of Variant;
  const V: Variant);
var
  Ints: array of Integer;
  Tmp: TVarArr;
  K: Integer;
begin
  if VIsArray(Container) then
  begin
    SetLength(Ints, Length(Idx));
    for K := 0 to High(Idx) do
      Ints[K] := VToLong(Idx[K]);
    VArrayPut(Container, Ints, V);
    Exit;
  end;
  if VIsObject(Container) then
  begin
    SetLength(Tmp, Length(Idx) + 1);
    for K := 0 to High(Idx) do
      Tmp[K] := Idx[K];
    Tmp[Length(Idx)] := V;
    ObjCall(Container, '', mkLet, Tmp);
    Exit;
  end;
  raise EVBSError.Create(VBE_TYPE_MISMATCH);
end;

procedure TVBSInterp.AssignVar(const Key, Name: string; const V: Variant; IsSet: Boolean);
var
  B: TVBSVar;
  Kind: TMemberKind;
begin
  if (Scope.RetVar <> nil) and (Key = Scope.ProcName) then
  begin
    Scope.RetVar.Value := V;
    Exit;
  end;
  B := FindVar(Key);
  if B = nil then
  begin
    if IsSet then Kind := mkSet else Kind := mkLet;
    if Scope.Instance <> nil then
    begin
      // Property Let/Set called from inside the class
      if ((Kind = mkSet) and Scope.Instance.Def.PropSet.ContainsKey(Key)) or
         ((Kind = mkLet) and Scope.Instance.Def.PropLet.ContainsKey(Key)) then
      begin
        Scope.Instance.CallMember(Name, Kind, [V]);
        Exit;
      end;
    end;
    if MemberCount > 0 then
    begin
      try
        ObjCall(MemberObjs[0], Name, Kind, [V]);
        Exit;
      except
        on E: EVBSError do
          if E.Number <> VBE_NOT_SUPPORTED then
            raise;
      end;
    end;
    if Module.OptionExplicit then
      raise EVBSError.Create(VBE_UNDEFINED, VBSErrorMessage(VBE_UNDEFINED) + ': ''' + Name + '''');
    B := Scope.Declare(Key);
  end;
  if B.IsConst then
    raise EVBSError.Create(VBE_ILLEGAL_ASSIGN, VBSErrorMessage(VBE_ILLEGAL_ASSIGN) + ': ''' + Name + '''');
  B.Value := V;
end;

procedure TVBSInterp.AssignTo(Target: TExpr; const V: Variant; IsSet: Boolean);
var
  IE: TIdentExpr;
  ME: TMemberExpr;
  O: Variant;
  B: TVBSVar;
  Idx, Tmp: TVarArr;
  K: Integer;
  Kind: TMemberKind;
begin
  if Target is TIdentExpr then
  begin
    IE := TIdentExpr(Target);
    if (Length(IE.Args) = 0) and not IE.HasParens then
    begin
      AssignVar(IE.Key, IE.Name, V, IsSet);
      Exit;
    end;
    B := FindVar(IE.Key);
    if B = nil then
      raise EVBSError.Create(VBE_UNDEFINED, VBSErrorMessage(VBE_UNDEFINED) + ': ''' + IE.Name + '''');
    Idx := EvalExprs(Self, IE.Args);
    AssignIndexed(B.Value, Idx, V);
    Exit;
  end;
  if Target is TMemberExpr then
  begin
    ME := TMemberExpr(Target);
    if ME.Obj = nil then
      O := WithTop
    else
      O := ME.Obj.Eval(Self);
    if IsSet then Kind := mkSet else Kind := mkLet;
    Idx := EvalExprs(Self, ME.Args);
    SetLength(Tmp, Length(Idx) + 1);
    for K := 0 to High(Idx) do
      Tmp[K] := Idx[K];
    Tmp[Length(Idx)] := V;
    ObjCall(O, ME.Name, Kind, Tmp);
    Exit;
  end;
  raise EVBSError.Create(VBE_ILLEGAL_ASSIGN);
end;

procedure TVBSInterp.PushWith(const V: Variant);
begin
  if FWithCount >= Length(FWith) then
    SetLength(FWith, FWithCount * 2);
  FWith[FWithCount] := V;
  Inc(FWithCount);
end;

procedure TVBSInterp.PopWith;
begin
  if FWithCount > 0 then
  begin
    Dec(FWithCount);
    VarClear(FWith[FWithCount]);
  end;
end;

function TVBSInterp.WithTop: Variant;
begin
  if FWithCount = 0 then
    raise EVBSError.Create(VBE_OBJECT_REQUIRED);
  Result := FWith[FWithCount - 1];
end;

function TVBSInterp.InstantiateClass(Def: TVBSClassDef): Variant;
var
  Inst: TVBSInstance;
  D: IDispatch;
begin
  Inst := TVBSInstance.Create(Self, Def);
  D := Inst;
  Result := D;
  Inst.Init;
end;

function TVBSInterp.CreateObject(const ProgId: string): Variant;
var
  U: string;
  M: TProgIdMethod;
  R: TProgIdRec;
  D: IDispatch;
begin
  U := UpperCase(Trim(ProgId));
  if CustomProgIds.TryGetValue(U, M) then
  begin
    D := M();
    Exit(D);
  end;
  if ProgIds.TryGetValue(U, R) then
  begin
    if UseSafeSubset and not R.Safe then
      raise EVBSError.Create(VBE_CANT_CREATE_OBJ,
        VBSErrorMessage(VBE_CANT_CREATE_OBJ) + ': ''' + ProgId + '''');
    D := R.Fn();
    Exit(D);
  end;
  if UseSafeSubset then
    raise EVBSError.Create(VBE_CANT_CREATE_OBJ,
      VBSErrorMessage(VBE_CANT_CREATE_OBJ) + ': ''' + ProgId + '''');
  try
    Result := CreateOleObject(ProgId);
  except
    on E: EOleSysError do
      raise EVBSError.Create(VBE_CANT_CREATE_OBJ,
        VBSErrorMessage(VBE_CANT_CREATE_OBJ) + ': ''' + ProgId + '''');
  end;
end;

procedure TVBSInterp.LoadProgram(Prog: TVBSProgram; M: TVBSModule);
var
  P: TVBSProc;
  C: TVBSClassDef;
begin
  M.Programs.Add(Prog);
  if Prog.OptionExplicit then
    M.OptionExplicit := True;
  for P in Prog.Procs do
  begin
    P.Module := M;
    M.Procs.AddOrSetValue(P.Key, P);
  end;
  for C in Prog.Classes do
  begin
    C.Module := M;
    for P in C.Procs do
      P.Module := M;
    M.ClassDefs.AddOrSetValue(C.Key, C);
  end;
end;

procedure TVBSInterp.RunProgram(Prog: TVBSProgram; M: TVBSModule);
var
  SavedScope: TVBSScope;
  SavedModule: TVBSModule;
begin
  SavedScope := Scope;
  SavedModule := Module;
  try
    Module := M;
    Scope := M.Globals;
    ExecBlock(Prog.Stmts);
  finally
    Scope := SavedScope;
    Module := SavedModule;
  end;
end;

function TVBSInterp.EvalSource(const Src: string): Variant;
var
  E: TExpr;
begin
  if not Assigned(ParseExprHook) then
    raise EVBSError.Create(51, 'Parser not linked');
  E := ParseExprHook(Src);
  try
    Result := E.Eval(Self);
  finally
    E.Free;
  end;
end;

procedure TVBSInterp.ExecSource(const Src: string; InGlobal: Boolean);
var
  Prog: TVBSProgram;
  SavedScope: TVBSScope;
begin
  if not Assigned(ParseProgramHook) then
    raise EVBSError.Create(51, 'Parser not linked');
  Prog := ParseProgramHook(Src);
  LoadProgram(Prog, Module);
  if InGlobal then
  begin
    SavedScope := Scope;
    try
      Scope := Module.Globals;
      ExecBlock(Prog.Stmts);
    finally
      Scope := SavedScope;
    end;
  end
  else
    ExecBlock(Prog.Stmts);
end;

initialization
  Builtins := TDictionary<string, TBuiltinRec>.Create;
  Consts := TDictionary<string, Variant>.Create;
  ProgIds := TDictionary<string, TProgIdRec>.Create;

finalization
  Builtins.Free;
  Consts.Free;
  ProgIds.Free;

end.
