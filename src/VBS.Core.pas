unit VBS.Core;

{$I VBS.inc}

{ VBS-Engine - core types and VBScript value semantics.

  - EVBSError            : script error with VBScript error number
  - IVBSObject           : interface for native (Delphi) objects that scripts can call
  - TVBSNativeObject     : base class for native objects (also implements IDispatch)
  - DispCall / VEnumerate: late bound access to any IDispatch (COM, TAutoObject, ...)
  - V* functions         : VBScript conversion, arithmetic, comparison rules }

interface

uses
  {$IFDEF FPC}
  SysUtils, Classes, Variants, Math, DateUtils, Generics.Collections, StrUtils,
  Windows, ActiveX, ComObj;
  {$ELSE}
  System.SysUtils, System.Classes, System.Variants, System.Math, System.DateUtils,
  System.Generics.Collections, System.StrUtils, Winapi.Windows, Winapi.ActiveX,
  System.Win.ComObj;
  {$ENDIF}

const
  // Runtime error numbers (same as VBScript)
  VBE_ILLEGAL_CALL      = 5;
  VBE_OVERFLOW          = 6;
  VBE_SUBSCRIPT         = 9;
  VBE_DIV_ZERO          = 11;
  VBE_TYPE_MISMATCH     = 13;
  VBE_OUT_OF_STACK      = 28;
  VBE_FILE_NOT_FOUND    = 53;
  VBE_FILE_ALREADY_OPEN = 55;
  VBE_FILE_EXISTS       = 58;
  VBE_INPUT_PAST_END    = 62;
  VBE_PERMISSION_DENIED = 70;
  VBE_PATH_NOT_FOUND    = 76;
  VBE_NULL_USE          = 94;
  VBE_OBJECT_NOT_SET    = 91;
  VBE_OBJECT_REQUIRED   = 424;
  VBE_CANT_CREATE_OBJ   = 429;
  VBE_NOT_SUPPORTED     = 438;
  VBE_WRONG_ARGS        = 450;
  VBE_UNDEFINED         = 500;
  VBE_ILLEGAL_ASSIGN    = 501;
  VBE_SYNTAX            = 1002;
  VBE_TIMEOUT           = 5100;

  VBS_SOURCE_RUNTIME = 'VBSEngine runtime error';
  VBS_SOURCE_COMPILE = 'VBSEngine compilation error';

type
  TMemberKind = (mkGet, mkLet, mkSet);
  TVarArr = array of Variant;

  EVBSError = class(Exception)
  public
    Number: Integer;
    Source: string;
    Line: Integer;
    Column: Integer;
    HelpFile: string;
    HelpContext: Integer;
    SourceText: string;
    constructor Create(ANumber: Integer; const ADescription: string = '';
      const ASource: string = '');
  end;

  /// Raised by WScript.Quit
  EVBSQuit = class(Exception)
  public
    ExitCode: Integer;
    constructor Create(AExitCode: Integer);
  end;

  IVBSObject = interface
    ['{7F3C2B10-5A1E-4C6B-9D52-3A0F8E7B1C44}']
    /// Name is the member name in original case ('' = default member).
    /// For mkLet / mkSet the new value is the LAST element of Args.
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant;
    function GetTypeName: string;
    function Enumerate: TArray<Variant>;
  end;

  TVBSNativeObject = class(TInterfacedObject, IDispatch, IVBSObject)
  private
    FDispNames: TStringList;
  protected
    { IVBSObject }
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant; virtual;
    function GetTypeName: string; virtual;
    function Enumerate: TArray<Variant>; virtual;
    procedure MemberNotFound(const Name: string);
    { IDispatch }
    function GetTypeInfoCount(out Count: Integer): HResult; stdcall;
    function GetTypeInfo(Index, LocaleID: Integer; out TypeInfo): HResult; stdcall;
    function GetIDsOfNames(const IID: TGUID; Names: Pointer; NameCount, LocaleID: Integer;
      DispIDs: Pointer): HResult; stdcall;
    function Invoke(DispID: Integer; const IID: TGUID; LocaleID: Integer; Flags: Word;
      var Params; VarResult, ExcepInfo, ArgErr: Pointer): HResult; stdcall;
  public
    destructor Destroy; override;
  end;

var
  /// Locale used for number/date <-> string conversions (default: system locale)
  VFS: TFormatSettings;

function VBSErrorMessage(ANumber: Integer): string;
function ConvertException(E: Exception): EVBSError;

{ ---- COM / late binding ---- }
function VToDisp(const V: Variant): IDispatch;
function DispCall(const Disp: IDispatch; const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
function ObjCall(const Obj: Variant; const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
function VEnumerate(const V: Variant): TArray<Variant>;

{ ---- Variant classification ---- }
function VBase(const V: Variant): Integer; inline;
function VIsObject(const V: Variant): Boolean;
function VIsNothing(const V: Variant): Boolean;
function VIsNull(const V: Variant): Boolean; inline;
function VIsEmpty(const V: Variant): Boolean; inline;
function VIsString(const V: Variant): Boolean;
function VIsArray(const V: Variant): Boolean; inline;
function VIsNumericType(const V: Variant): Boolean;
function VTypeName(const V: Variant): string;
function VVarType(const V: Variant): Integer;
function VNothing: Variant;
function I2D(I: Int64): Double;

{ ---- Conversions ---- }
function VDeref(const V: Variant): Variant;
function VDblToStr(D: Double): string;
function VToStr(const V0: Variant): string;
function VToDouble(const V: Variant): Double;
function VToLong(const V: Variant): Integer;
function VToInt64(const V: Variant): Int64;
function VToBool(const V0: Variant): Boolean;
function VCondition(const V: Variant): Boolean;
function VToDate(const V0: Variant): TDateTime;
function VParseNumber(const S: string; out D: Double): Boolean;
function VParseDate(const S: string; out D: TDateTime): Boolean;
function VIsNumericValue(const V0: Variant): Boolean;
function VDateToStr(D: TDateTime): string;
function VRoundEven(D: Double): Int64;

{ ---- Operators ---- }
function VAdd(const A0, B0: Variant): Variant;
function VSub(const A0, B0: Variant): Variant;
function VMul(const A0, B0: Variant): Variant;
function VDiv(const A0, B0: Variant): Variant;
function VIDiv(const A0, B0: Variant): Variant;
function VMod(const A0, B0: Variant): Variant;
function VPow(const A0, B0: Variant): Variant;
function VNeg(const A0: Variant): Variant;
function VConcat(const A0, B0: Variant): Variant;
function VCompare(const A0, B0: Variant; TextMode: Boolean = False): Integer; // -2 = Null
function VAnd(const A, B: Variant): Variant;
function VOr(const A, B: Variant): Variant;
function VXor(const A, B: Variant): Variant;
function VEqv(const A, B: Variant): Variant;
function VImp(const A, B: Variant): Variant;
function VNot(const A0: Variant): Variant;
function VMakeInt(I: Int64; Small: Boolean): Variant;

{ ---- Arrays ---- }
function VArrayCreate(const Bounds: array of Integer): Variant;   // pairs low,high
function VArrayDims(const A: Variant): Integer;
function VArrayLow(const A: Variant; Dim: Integer): Integer;
function VArrayHigh(const A: Variant; Dim: Integer): Integer;
function VArrayGet(const A: Variant; const Idx: array of Integer): Variant;
procedure VArrayPut(var A: Variant; const Idx: array of Integer; const Value: Variant);
function VArrayFromList(const Items: array of Variant): Variant;
function VArrayToList(const A: Variant): TArray<Variant>;

function IntArgs(const A: array of Variant): TArray<Integer>;

implementation

const
  DISPID_PROPERTYPUT_ = -3;
  DISPID_NEWENUM_ = -4;

{ ===== error text ===== }

function VBSErrorMessage(ANumber: Integer): string;
begin
  case ANumber of
    5: Result := 'Invalid procedure call or argument';
    6: Result := 'Overflow';
    7: Result := 'Out of memory';
    9: Result := 'Subscript out of range';
    10: Result := 'This array is fixed or temporarily locked';
    11: Result := 'Division by zero';
    13: Result := 'Type mismatch';
    14: Result := 'Out of string space';
    28: Result := 'Out of stack space';
    35: Result := 'Sub or function not defined';
    51: Result := 'Internal error';
    53: Result := 'File not found';
    55: Result := 'File already open';
    57: Result := 'Device I/O error';
    58: Result := 'File already exists';
    61: Result := 'Disk full';
    62: Result := 'Input past end of file';
    67: Result := 'Too many files';
    68: Result := 'Device unavailable';
    70: Result := 'Permission denied';
    71: Result := 'Disk not ready';
    75: Result := 'Path/File access error';
    76: Result := 'Path not found';
    91: Result := 'Object variable not set';
    92: Result := 'For loop not initialized';
    94: Result := 'Invalid use of Null';
    424: Result := 'Object required';
    429: Result := 'ActiveX component can''t create object';
    430: Result := 'Class doesn''t support Automation';
    432: Result := 'File name or class name not found during Automation operation';
    438: Result := 'Object doesn''t support this property or method';
    440: Result := 'Automation error';
    445: Result := 'Object doesn''t support this action';
    446: Result := 'Object doesn''t support named arguments';
    448: Result := 'Named argument not found';
    449: Result := 'Argument not optional';
    450: Result := 'Wrong number of arguments or invalid property assignment';
    451: Result := 'Object not a collection';
    500: Result := 'Variable is undefined';
    501: Result := 'Illegal assignment';
    502: Result := 'Object not safe for scripting';
    506: Result := 'Class not defined';
    507: Result := 'An exception occurred';
    1002: Result := 'Syntax error';
    1005: Result := 'Expected ''(''';
    1006: Result := 'Expected '')''';
    1010: Result := 'Expected identifier';
    1011: Result := 'Expected ''=''';
    1013: Result := 'Expected ''To''';
    1014: Result := 'Expected ''End''';
    1015: Result := 'Expected ''Function''';
    1016: Result := 'Expected ''Sub''';
    1017: Result := 'Expected ''Then''';
    1018: Result := 'Expected ''Wend''';
    1019: Result := 'Expected ''Loop''';
    1020: Result := 'Expected ''Next''';
    1021: Result := 'Expected ''Case''';
    1022: Result := 'Expected ''Select''';
    1023: Result := 'Expected expression';
    1024: Result := 'Expected statement';
    1025: Result := 'Expected end of statement';
    1026: Result := 'Expected integer constant';
    1027: Result := 'Expected ''While'' or ''Until''';
    1029: Result := 'Expected ''With''';
    1031: Result := 'Invalid number';
    1032: Result := 'Invalid character';
    1033: Result := 'Unterminated string constant';
    1039: Result := 'Invalid ''exit'' statement';
    1041: Result := 'Name redefined';
    1046: Result := 'Expected ''In''';
    1047: Result := 'Expected ''Class''';
    1048: Result := 'Must be defined inside a Class';
    1050: Result := 'Expected ''Property''';
    VBE_TIMEOUT: Result := 'Script execution timeout';
  else
    Result := 'Application-defined or object-defined error';
  end;
end;

constructor EVBSError.Create(ANumber: Integer; const ADescription: string;
  const ASource: string);
var
  Desc: string;
begin
  Desc := ADescription;
  if Desc = '' then
    Desc := VBSErrorMessage(ANumber);
  inherited Create(Desc);
  Number := ANumber;
  if ASource <> '' then
    Source := ASource
  else if (ANumber >= 1001) and (ANumber <= 1099) then
    Source := VBS_SOURCE_COMPILE
  else
    Source := VBS_SOURCE_RUNTIME;
end;

constructor EVBSQuit.Create(AExitCode: Integer);
begin
  inherited Create('Quit');
  ExitCode := AExitCode;
end;

function ConvertException(E: Exception): EVBSError;
begin
  if E is EVBSError then
  begin
    Result := EVBSError(E);
    Exit;
  end;
  if E is EOleException then
    Result := EVBSError.Create(EOleException(E).ErrorCode, E.Message, EOleException(E).Source)
  else if E is EZeroDivide then
    Result := EVBSError.Create(VBE_DIV_ZERO)
  else if E is EDivByZero then
    Result := EVBSError.Create(VBE_DIV_ZERO)
  else if (E is EOverflow) or (E is ERangeError) or (E is EIntOverflow) then
    Result := EVBSError.Create(VBE_OVERFLOW)
  else if (E is EVariantError) or (E is EConvertError) then
    Result := EVBSError.Create(VBE_TYPE_MISMATCH)
  else if E is EOutOfMemory then
    Result := EVBSError.Create(7)
  else if E is EStackOverflow then
    Result := EVBSError.Create(VBE_OUT_OF_STACK)
  else if E is EFOpenError then
    Result := EVBSError.Create(VBE_FILE_NOT_FOUND)
  else if E is EInOutError then
    Result := EVBSError.Create(VBE_PATH_NOT_FOUND)
  else
    Result := EVBSError.Create(51, E.Message);
end;

{ ===== TVBSNativeObject ===== }

destructor TVBSNativeObject.Destroy;
begin
  FDispNames.Free;
  inherited;
end;

procedure TVBSNativeObject.MemberNotFound(const Name: string);
begin
  raise EVBSError.Create(VBE_NOT_SUPPORTED,
    VBSErrorMessage(VBE_NOT_SUPPORTED) + ': ''' + Name + '''');
end;

function TVBSNativeObject.CallMember(const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
begin
  MemberNotFound(Name);
  Result := Null;
end;

function TVBSNativeObject.GetTypeName: string;
begin
  Result := 'Object';
end;

function TVBSNativeObject.Enumerate: TArray<Variant>;
begin
  raise EVBSError.Create(451);
end;

function TVBSNativeObject.GetTypeInfoCount(out Count: Integer): HResult;
begin
  Count := 0;
  Result := S_OK;
end;

function TVBSNativeObject.GetTypeInfo(Index, LocaleID: Integer; out TypeInfo): HResult;
begin
  Result := E_NOTIMPL;
end;

function TVBSNativeObject.GetIDsOfNames(const IID: TGUID; Names: Pointer;
  NameCount, LocaleID: Integer; DispIDs: Pointer): HResult;
var
  PNames: PPWideChar;
  I, Idx: Integer;
  S: string;
begin
  if FDispNames = nil then
  begin
    FDispNames := TStringList.Create;
    FDispNames.CaseSensitive := False;
  end;
  PNames := PPWideChar(Names);
  Result := S_OK;
  for I := 0 to NameCount - 1 do
  begin
    S := string(PNames^);
    Inc(PNames);
    if I > 0 then
    begin
      PInteger(NativeUInt(DispIDs) + NativeUInt(I) * 4)^ := -1;
      Result := DISP_E_UNKNOWNNAME;
      Continue;
    end;
    Idx := FDispNames.IndexOf(S);
    if Idx < 0 then
      Idx := FDispNames.Add(S);
    PInteger(NativeUInt(DispIDs) + NativeUInt(I) * 4)^ := Idx + 1;
  end;
end;

function TVBSNativeObject.Invoke(DispID: Integer; const IID: TGUID; LocaleID: Integer;
  Flags: Word; var Params; VarResult, ExcepInfo, ArgErr: Pointer): HResult;
var
  DP: PDispParams;
  Name: string;
  Args: TVarArr;
  I, N: Integer;
  Kind: TMemberKind;
  Res: Variant;
  Err: EVBSError;
begin
  Result := S_OK;
  DP := PDispParams(@Params);
  if DispID = 0 then
    Name := ''
  else if (FDispNames <> nil) and (DispID >= 1) and (DispID <= FDispNames.Count) then
    Name := FDispNames[DispID - 1]
  else
  begin
    Result := DISP_E_MEMBERNOTFOUND;
    Exit;
  end;
  if (Flags and DISPATCH_PROPERTYPUTREF) <> 0 then
    Kind := mkSet
  else if (Flags and DISPATCH_PROPERTYPUT) <> 0 then
    Kind := mkLet
  else
    Kind := mkGet;
  N := DP^.cArgs;
  SetLength(Args, N);
  for I := 0 to N - 1 do
    Args[I] := POleVariant(@DP^.rgvarg^[N - 1 - I])^;
  try
    Res := CallMember(Name, Kind, Args);
    if VarResult <> nil then
      POleVariant(VarResult)^ := Res;
  except
    on E: Exception do
    begin
      Err := ConvertException(E);
      Result := DISP_E_EXCEPTION;
      if ExcepInfo <> nil then
      begin
        FillChar(ExcepInfo^, SizeOf(TExcepInfo), 0);
        PExcepInfo(ExcepInfo)^.scode := Err.Number;
        {$IFDEF FPC}
        PExcepInfo(ExcepInfo)^.Description := WideString(Err.Message);
        PExcepInfo(ExcepInfo)^.Source := WideString(Err.Source);
        {$ELSE}
        PExcepInfo(ExcepInfo)^.bstrDescription := WideString(Err.Message);
        PExcepInfo(ExcepInfo)^.bstrSource := WideString(Err.Source);
        {$ENDIF}
      end;
      if Err <> E then
        Err.Free;
    end;
  end;
end;

{ ===== variant classification ===== }

function VBase(const V: Variant): Integer;
begin
  Result := TVarData(V).VType and varTypeMask;
end;

function VIsObject(const V: Variant): Boolean;
var
  T: Integer;
begin
  T := TVarData(V).VType and (varTypeMask or varArray);
  Result := (T = varDispatch) or (T = varUnknown);
end;

function VIsNothing(const V: Variant): Boolean;
begin
  Result := VIsObject(V) and (TVarData(V).VDispatch = nil);
end;

function VIsNull(const V: Variant): Boolean;
begin
  Result := (TVarData(V).VType and varTypeMask) = varNull;
end;

function VIsEmpty(const V: Variant): Boolean;
begin
  Result := (TVarData(V).VType and varTypeMask) = varEmpty;
end;

function VIsString(const V: Variant): Boolean;
var
  T: Integer;
begin
  T := TVarData(V).VType;
  if (T and varArray) <> 0 then
    Exit(False);
  T := T and varTypeMask;
  Result := (T = varString) or (T = varOleStr) or (T = varUString);
end;

function VIsArray(const V: Variant): Boolean;
begin
  Result := (TVarData(V).VType and varArray) <> 0;
end;

function VIsNumericType(const V: Variant): Boolean;
begin
  if VIsArray(V) then
    Exit(False);
  case VBase(V) of
    varSmallint, varInteger, varSingle, varDouble, varCurrency, varShortInt, varByte,
    varWord, varLongWord, varInt64, varUInt64: Result := True;
  else
    Result := False;
  end;
end;

function VNothing: Variant;
begin
  VarClear(Result);
  TVarData(Result).VType := varDispatch;
  TVarData(Result).VDispatch := nil;
end;

function I2D(I: Int64): Double;
begin
  Result := I;
end;

function VVarType(const V: Variant): Integer;
begin
  if VIsArray(V) then
    Exit(8192 + 12);
  case VBase(V) of
    varEmpty: Result := 0;
    varNull: Result := 1;
    varSmallint, varShortInt, varWord: Result := 2;
    varInteger, varLongWord, varInt64, varUInt64: Result := 3;
    varSingle: Result := 4;
    varDouble: Result := 5;
    varCurrency: Result := 6;
    varDate: Result := 7;
    varString, varOleStr, varUString: Result := 8;
    varDispatch, varUnknown: Result := 9;
    varError: Result := 10;
    varBoolean: Result := 11;
    varVariant: Result := 12;
    varByte: Result := 17;
  else
    Result := 12;
  end;
end;

function VTypeName(const V: Variant): string;
var
  O: IDispatch;
  N: IVBSObject;
begin
  if VIsArray(V) then
    Exit('Variant()');
  case VBase(V) of
    varEmpty: Result := 'Empty';
    varNull: Result := 'Null';
    varSmallint, varShortInt, varWord: Result := 'Integer';
    varInteger, varLongWord, varInt64, varUInt64: Result := 'Long';
    varSingle: Result := 'Single';
    varDouble: Result := 'Double';
    varCurrency: Result := 'Currency';
    varDate: Result := 'Date';
    varString, varOleStr, varUString: Result := 'String';
    varBoolean: Result := 'Boolean';
    varByte: Result := 'Byte';
    varError: Result := 'Error';
    varDispatch, varUnknown:
      begin
        if VIsNothing(V) then
          Exit('Nothing');
        O := VToDisp(V);
        if (O <> nil) and Supports(O, IVBSObject, N) then
          Result := N.GetTypeName
        else
          Result := 'Object';
      end;
  else
    Result := 'Unknown';
  end;
end;

{ ===== COM late binding ===== }

function VToDisp(const V: Variant): IDispatch;
var
  U: IUnknown;
begin
  Result := nil;
  case VBase(V) of
    varDispatch:
      begin
        if TVarData(V).VDispatch = nil then
          Exit;
        Result := IDispatch(TVarData(V).VDispatch);
      end;
    varUnknown:
      begin
        if TVarData(V).VUnknown = nil then
          Exit;
        U := IUnknown(TVarData(V).VUnknown);
        if U.QueryInterface(IDispatch, Result) <> S_OK then
          Result := nil;
      end;
  end;
end;

procedure RaiseDispError(HR: HRESULT; const Name: string; const Excep: TExcepInfo);
var
  Num: Integer;
  Desc, Src: string;
begin
  case HR of
    DISP_E_EXCEPTION:
      begin
        if Excep.scode <> 0 then
          Num := Excep.scode
        else
          Num := Excep.wCode;
        {$IFDEF FPC}
        Desc := string(Excep.Description);
        Src := string(Excep.Source);
        {$ELSE}
        Desc := string(Excep.bstrDescription);
        Src := string(Excep.bstrSource);
        {$ENDIF}
        raise EVBSError.Create(Num, Desc, Src);
      end;
    DISP_E_MEMBERNOTFOUND, DISP_E_UNKNOWNNAME:
      raise EVBSError.Create(VBE_NOT_SUPPORTED,
        VBSErrorMessage(VBE_NOT_SUPPORTED) + ': ''' + Name + '''');
    DISP_E_TYPEMISMATCH, DISP_E_BADVARTYPE:
      raise EVBSError.Create(VBE_TYPE_MISMATCH);
    DISP_E_PARAMNOTOPTIONAL:
      raise EVBSError.Create(449);
    DISP_E_BADPARAMCOUNT:
      raise EVBSError.Create(VBE_WRONG_ARGS);
    DISP_E_OVERFLOW:
      raise EVBSError.Create(VBE_OVERFLOW);
  else
    raise EVBSError.Create(Integer(HR), SysErrorMessage(Cardinal(HR)));
  end;
end;

function DispCall(const Disp: IDispatch; const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
var
  DispID, N, I: Integer;
  PName: PWideChar;
  HR: HRESULT;
  Params: TDispParams;
  OleArgs: array of OleVariant;
  NamedID: Integer;
  Flags: Word;
  Res: OleVariant;
  Excep: TExcepInfo;
  ArgErr: Cardinal;
  WName: WideString;
begin
  Result := Null;
  if Disp = nil then
    raise EVBSError.Create(VBE_OBJECT_NOT_SET);
  if Name = '' then
    DispID := 0
  else
  begin
    WName := WideString(Name);
    PName := PWideChar(WName);
    HR := Disp.GetIDsOfNames(GUID_NULL, @PName, 1, LOCALE_USER_DEFAULT, @DispID);
    if HR <> S_OK then
      RaiseDispError(DISP_E_UNKNOWNNAME, Name, Excep);
  end;
  N := Length(Args);
  SetLength(OleArgs, N);
  for I := 0 to N - 1 do
    OleArgs[I] := OleVariant(Args[N - 1 - I]);
  FillChar(Params, SizeOf(Params), 0);
  if N > 0 then
    Params.rgvarg := PVariantArgList(@OleArgs[0]);
  Params.cArgs := N;
  case Kind of
    mkLet:
      Flags := DISPATCH_PROPERTYPUT;
    mkSet:
      Flags := DISPATCH_PROPERTYPUTREF;
  else
    Flags := DISPATCH_METHOD or DISPATCH_PROPERTYGET;
  end;
  if Kind <> mkGet then
  begin
    NamedID := DISPID_PROPERTYPUT_;
    Params.rgdispidNamedArgs := PDispIDList(@NamedID);
    Params.cNamedArgs := 1;
  end;
  FillChar(Excep, SizeOf(Excep), 0);
  VarClear(Res);
  ArgErr := 0;
  HR := Disp.Invoke(DispID, GUID_NULL, LOCALE_USER_DEFAULT, Flags, Params, @Res, @Excep, @ArgErr);
  if (HR = DISP_E_MEMBERNOTFOUND) and (Kind = mkGet) then
  begin
    // some servers only accept one of the two flags
    VarClear(Res);
    FillChar(Excep, SizeOf(Excep), 0);
    HR := Disp.Invoke(DispID, GUID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET, Params, @Res, @Excep, @ArgErr);
  end;
  if (HR = DISP_E_MEMBERNOTFOUND) and (Kind = mkLet) then
  begin
    // value may be an object: retry as PropertyPutRef
    VarClear(Res);
    FillChar(Excep, SizeOf(Excep), 0);
    HR := Disp.Invoke(DispID, GUID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUTREF, Params, @Res, @Excep, @ArgErr);
  end;
  if Failed(HR) then
    RaiseDispError(HR, Name, Excep);
  Result := Variant(Res);
end;

function ObjCall(const Obj: Variant; const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
var
  D: IDispatch;
  N: IVBSObject;
begin
  if not VIsObject(Obj) then
    raise EVBSError.Create(VBE_OBJECT_REQUIRED);
  if VIsNothing(Obj) then
    raise EVBSError.Create(VBE_OBJECT_NOT_SET);
  D := VToDisp(Obj);
  if D = nil then
    raise EVBSError.Create(VBE_NOT_SUPPORTED);
  if Supports(D, IVBSObject, N) then
    Result := N.CallMember(Name, Kind, Args)
  else
    Result := DispCall(D, Name, Kind, Args);
end;

function VEnumerate(const V: Variant): TArray<Variant>;
var
  D: IDispatch;
  N: IVBSObject;
  Params: TDispParams;
  Res: OleVariant;
  Excep: TExcepInfo;
  HR: HRESULT;
  Enum: IEnumVARIANT;
  U: IUnknown;
  Item: OleVariant;
  Fetched: LongWord;
  L: TList<Variant>;
begin
  if VIsArray(V) then
  begin
    Result := VArrayToList(V);
    Exit;
  end;
  if not VIsObject(V) then
    raise EVBSError.Create(VBE_OBJECT_REQUIRED);
  if VIsNothing(V) then
    raise EVBSError.Create(VBE_OBJECT_NOT_SET);
  D := VToDisp(V);
  if D = nil then
    raise EVBSError.Create(451);
  if Supports(D, IVBSObject, N) then
  begin
    Result := N.Enumerate;
    Exit;
  end;
  FillChar(Params, SizeOf(Params), 0);
  FillChar(Excep, SizeOf(Excep), 0);
  VarClear(Res);
  HR := D.Invoke(DISPID_NEWENUM_, GUID_NULL, LOCALE_USER_DEFAULT,
    DISPATCH_METHOD or DISPATCH_PROPERTYGET, Params, @Res, @Excep, nil);
  if Failed(HR) then
    raise EVBSError.Create(451);
  if (TVarData(Res).VType = varUnknown) or (TVarData(Res).VType = varDispatch) then
    U := IUnknown(TVarData(Res).VUnknown)
  else
    raise EVBSError.Create(451);
  if (U = nil) or (U.QueryInterface(IEnumVARIANT, Enum) <> S_OK) then
    raise EVBSError.Create(451);
  L := TList<Variant>.Create;
  try
    while True do
    begin
      VarClear(Item);
      Fetched := 0;
      if Enum.Next(1, Item, Fetched) <> S_OK then
        Break;
      if Fetched = 0 then
        Break;
      L.Add(Variant(Item));
    end;
    Result := L.ToArray;
  finally
    L.Free;
  end;
end;

{ ===== arrays ===== }

function VArrayCreate(const Bounds: array of Integer): Variant;
begin
  Result := VarArrayCreate(Bounds, varVariant);
end;

function VArrayDims(const A: Variant): Integer;
begin
  if not VIsArray(A) then
    Result := 0
  else
    Result := VarArrayDimCount(A);
end;

function VArrayLow(const A: Variant; Dim: Integer): Integer;
begin
  Result := VarArrayLowBound(A, Dim);
end;

function VArrayHigh(const A: Variant; Dim: Integer): Integer;
begin
  Result := VarArrayHighBound(A, Dim);
end;

procedure CheckIdx(const A: Variant; const Idx: array of Integer);
var
  I: Integer;
begin
  if not VIsArray(A) then
    raise EVBSError.Create(VBE_TYPE_MISMATCH);
  if Length(Idx) <> VarArrayDimCount(A) then
    raise EVBSError.Create(VBE_SUBSCRIPT);
  for I := 0 to High(Idx) do
    if (Idx[I] < VarArrayLowBound(A, I + 1)) or (Idx[I] > VarArrayHighBound(A, I + 1)) then
      raise EVBSError.Create(VBE_SUBSCRIPT);
end;

function VArrayGet(const A: Variant; const Idx: array of Integer): Variant;
begin
  CheckIdx(A, Idx);
  Result := VarArrayGet(A, Idx);
end;

procedure VArrayPut(var A: Variant; const Idx: array of Integer; const Value: Variant);
begin
  CheckIdx(A, Idx);
  VarArrayPut(A, Value, Idx);
end;

function VArrayFromList(const Items: array of Variant): Variant;
var
  I: Integer;
begin
  if Length(Items) = 0 then
  begin
    Result := VarArrayCreate([0, -1], varVariant);
    Exit;
  end;
  Result := VarArrayCreate([0, High(Items)], varVariant);
  for I := 0 to High(Items) do
    VarArrayPut(Result, Items[I], [I]);
end;

function VArrayToList(const A: Variant): TArray<Variant>;
var
  Dims, I, Total, N, D: Integer;
  Lo, Hi, Idx: array of Integer;
begin
  Dims := VarArrayDimCount(A);
  SetLength(Lo, Dims);
  SetLength(Hi, Dims);
  SetLength(Idx, Dims);
  Total := 1;
  for I := 0 to Dims - 1 do
  begin
    Lo[I] := VarArrayLowBound(A, I + 1);
    Hi[I] := VarArrayHighBound(A, I + 1);
    Idx[I] := Lo[I];
    Total := Total * Max(0, Hi[I] - Lo[I] + 1);
  end;
  SetLength(Result, Total);
  for N := 0 to Total - 1 do
  begin
    Result[N] := VarArrayGet(A, Idx);
    // first index varies fastest (SafeArray order)
    D := 0;
    while D < Dims do
    begin
      Inc(Idx[D]);
      if Idx[D] <= Hi[D] then
        Break;
      Idx[D] := Lo[D];
      Inc(D);
    end;
  end;
end;

function IntArgs(const A: array of Variant): TArray<Integer>;
var
  I: Integer;
begin
  SetLength(Result, Length(A));
  for I := 0 to High(A) do
    Result[I] := VToLong(A[I]);
end;

{ ===== number formatting / parsing ===== }

function VRoundEven(D: Double): Int64;
begin
  // System.Round uses banker's rounding like VBScript's CInt/CLng
  if (D > 9.2E18) or (D < -9.2E18) then
    raise EVBSError.Create(VBE_OVERFLOW);
  Result := Round(D);
end;

function FixExponent(const S: string): string;
var
  P: Integer;
  Mant, Exp, Sign: string;
begin
  P := Pos('E', S);
  if P = 0 then
    Exit(S);
  Mant := Copy(S, 1, P - 1);
  Exp := Copy(S, P + 1, MaxInt);
  Sign := '+';
  if (Exp <> '') and ((Exp[1] = '+') or (Exp[1] = '-')) then
  begin
    Sign := Exp[1];
    Delete(Exp, 1, 1);
  end;
  while (Length(Exp) > 2) and (Exp[1] = '0') do
    Delete(Exp, 1, 1);
  while Length(Exp) < 2 do
    Exp := '0' + Exp;
  Result := Mant + 'E' + Sign + Exp;
end;

function VDblToStr(D: Double): string;
var
  P: Integer;
  Mant, Ex: string;
begin
  if IsNan(D) then
    Exit('NaN');
  if IsInfinite(D) then
  begin
    if D > 0 then
      Exit('Infinity')
    else
      Exit('-Infinity');
  end;
  if (D = Int(D)) and (Abs(D) < 1E15) then
    Exit(IntToStr(Trunc(D)));
  if (Abs(D) < 1E-4) or (Abs(D) >= 1E15) then
  begin
    Result := Format('%.14e', [D], VFS);
    P := Pos('e', Result);
    if P = 0 then P := Pos('E', Result);
    Mant := Copy(Result, 1, P - 1);
    Ex := Copy(Result, P, MaxInt);
    if Pos(VFS.DecimalSeparator, Mant) > 0 then
    begin
      while (Mant <> '') and (Mant[Length(Mant)] = '0') do Delete(Mant, Length(Mant), 1);
      if (Mant <> '') and (Mant[Length(Mant)] = VFS.DecimalSeparator) then Delete(Mant, Length(Mant), 1);
    end;
    Exit(FixExponent(Mant + UpperCase(Ex)));
  end;
  Result := FixExponent(FloatToStrF(D, ffGeneral, 15, 0, VFS));
end;

function VParseNumber(const S: string; out D: Double): Boolean;
var
  T: string;
  H: Int64;
  I: Integer;
begin
  Result := False;
  T := Trim(S);
  if T = '' then
    Exit;
  if (Length(T) > 2) and (T[1] = '&') and (UpCase(T[2]) = 'H') then
  begin
    if TryStrToInt64('$' + Copy(T, 3, MaxInt), H) then
    begin
      D := H;
      Result := True;
    end;
    Exit;
  end;
  if (Length(T) > 2) and (T[1] = '&') and (UpCase(T[2]) = 'O') then
  begin
    H := 0;
    for I := 3 to Length(T) do
    begin
      if not CharInSet(T[I], ['0'..'7']) then
        Exit;
      H := H * 8 + Ord(T[I]) - 48;
    end;
    D := H;
    Result := True;
    Exit;
  end;
  // reject things Delphi would accept but VBScript does not
  for I := 1 to Length(T) do
    if not CharInSet(T[I], ['0'..'9', '+', '-', 'e', 'E', 'd', 'D']) and
       (T[I] <> VFS.DecimalSeparator) and (T[I] <> VFS.ThousandSeparator) then
      Exit;
  T := StringReplace(T, VFS.ThousandSeparator, '', [rfReplaceAll]);
  T := StringReplace(T, 'D', 'E', [rfReplaceAll, rfIgnoreCase]);
  Result := TryStrToFloat(T, D, VFS);
end;

function TryParseIso(const S: string; out D: TDateTime): Boolean;
var
  P: Integer;
  Y, M, DD, H, N, SS: Integer;
  Rest: string;

  function Num(var Str: string; Len: Integer; out V: Integer): Boolean;
  var
    K: Integer;
  begin
    K := 1;
    while (K <= Length(Str)) and (K <= Len) and CharInSet(Str[K], ['0'..'9']) do Inc(K);
    Result := K > 1;
    if Result then
    begin
      V := StrToInt(Copy(Str, 1, K - 1));
      Delete(Str, 1, K - 1);
    end;
  end;

begin
  Result := False;
  Rest := S;
  H := 0; N := 0; SS := 0;
  if not Num(Rest, 4, Y) then Exit;
  if (Rest = '') or (Rest[1] <> '-') then Exit;
  Delete(Rest, 1, 1);
  if not Num(Rest, 2, M) then Exit;
  if (Rest = '') or (Rest[1] <> '-') then Exit;
  Delete(Rest, 1, 1);
  if not Num(Rest, 2, DD) then Exit;
  if (Rest <> '') and ((Rest[1] = ' ') or (Rest[1] = 'T')) then
  begin
    Delete(Rest, 1, 1);
    if not Num(Rest, 2, H) then Exit;
    if (Rest <> '') and (Rest[1] = ':') then
    begin
      Delete(Rest, 1, 1);
      if not Num(Rest, 2, N) then Exit;
      if (Rest <> '') and (Rest[1] = ':') then
      begin
        Delete(Rest, 1, 1);
        if not Num(Rest, 2, SS) then Exit;
      end;
    end;
  end;
  if Rest <> '' then Exit;
  P := 0;
  if (M < 1) or (M > 12) or (DD < 1) or (DD > 31) or (H > 23) or (N > 59) or (SS > 59) then Exit;
  try
    D := EncodeDate(Y, M, DD) + EncodeTime(H, N, SS, 0);
    Result := True;
  except
    P := 1;
  end;
  if P = 1 then Result := False;
end;

function VParseDate(const S: string; out D: TDateTime): Boolean;
var
  US: TFormatSettings;
  T: string;
begin
  Result := False;
  T := Trim(S);
  if T = '' then
    Exit;
  if TryStrToDateTime(T, D, VFS) then
    Exit(True);
  US := VFS;
  US.ShortDateFormat := 'm/d/yyyy';
  US.LongDateFormat := 'dddd, mmmm d, yyyy';
  US.ShortTimeFormat := 'h:nn AMPM';
  US.LongTimeFormat := 'h:nn:ss AMPM';
  US.DateSeparator := '/';
  US.TimeSeparator := ':';
  US.DecimalSeparator := '.';
  if TryStrToDateTime(T, D, US) then
    Exit(True);
  if TryStrToDate(T, D, US) then
    Exit(True);
  if TryStrToTime(T, D, VFS) then
    Exit(True);
  if TryParseIso(T, D) then
    Exit(True);
end;

function VDateToStr(D: TDateTime): string;
begin
  if Frac(D) = 0 then
    Result := FormatDateTime(VFS.ShortDateFormat, D, VFS)
  else if Trunc(D) = 0 then
    Result := FormatDateTime(VFS.LongTimeFormat, D, VFS)
  else
    Result := FormatDateTime(VFS.ShortDateFormat + ' ' + VFS.LongTimeFormat, D, VFS);
end;

{ ===== conversions ===== }

function VDefaultOf(const V: Variant): Variant;
var
  Cur: Variant;
  Guard: Integer;
begin
  Cur := V;
  Guard := 0;
  while VIsObject(Cur) do
  begin
    if VIsNothing(Cur) then
      raise EVBSError.Create(VBE_OBJECT_NOT_SET);
    Cur := ObjCall(Cur, '', mkGet, []);
    Inc(Guard);
    if Guard > 8 then
      raise EVBSError.Create(VBE_TYPE_MISMATCH);
  end;
  Result := Cur;
end;

function VDeref(const V: Variant): Variant;
begin
  if VIsObject(V) then
    Result := VDefaultOf(V)
  else
    Result := V;
end;

function VToStr(const V0: Variant): string;
var
  V: Variant;
begin
  if VIsArray(V0) then
    raise EVBSError.Create(VBE_TYPE_MISMATCH);
  V := VDeref(V0);
  case VBase(V) of
    varEmpty: Result := '';
    varNull: raise EVBSError.Create(VBE_NULL_USE);
    varBoolean: if TVarData(V).VBoolean then Result := 'True' else Result := 'False';
    varDate: Result := VDateToStr(TVarData(V).VDate);
    varSingle: Result := FixExponent(FloatToStrF(Single(V), ffGeneral, 7, 0, VFS));
    varDouble: Result := VDblToStr(VarAsType(V, varDouble));
    varCurrency: Result := VDblToStr(Double(Currency(V)));
    varString, varOleStr, varUString: Result := string(V);
    varSmallint, varInteger, varShortInt, varByte, varWord, varLongWord, varInt64, varUInt64:
      Result := IntToStr(Int64(V));
    varError: Result := 'Error ' + IntToStr(TVarData(V).VError);
  else
    raise EVBSError.Create(VBE_TYPE_MISMATCH);
  end;
end;

type
  TNum = record
    IsInt: Boolean;
    Small: Boolean;
    IsDate: Boolean;
    I: Int64;
    D: Double;
  end;

function VNum(const V0: Variant): TNum;
var
  V: Variant;
  Dbl: Double;
begin
  Result.IsInt := False;
  Result.Small := False;
  Result.IsDate := False;
  Result.I := 0;
  Result.D := 0;
  if VIsArray(V0) then
    raise EVBSError.Create(VBE_TYPE_MISMATCH);
  V := VDeref(V0);
  case VBase(V) of
    varEmpty:
      begin
        Result.IsInt := True;
        Result.Small := True;
      end;
    varNull:
      raise EVBSError.Create(VBE_NULL_USE);
    varBoolean:
      begin
        Result.IsInt := True;
        Result.Small := True;
        if TVarData(V).VBoolean then Result.I := -1;
      end;
    varByte, varSmallint, varShortInt, varWord:
      begin
        Result.IsInt := True;
        Result.Small := True;
        Result.I := Int64(V);
      end;
    varInteger, varLongWord, varInt64, varUInt64:
      begin
        Result.IsInt := True;
        Result.I := Int64(V);
      end;
    varSingle, varDouble:
      Result.D := VarAsType(V, varDouble);
    varCurrency:
      Result.D := Double(Currency(V));
    varDate:
      begin
        Result.D := TVarData(V).VDate;
        Result.IsDate := True;
      end;
    varString, varOleStr, varUString:
      begin
        if not VParseNumber(string(V), Dbl) then
          raise EVBSError.Create(VBE_TYPE_MISMATCH);
        Result.D := Dbl;
      end;
  else
    raise EVBSError.Create(VBE_TYPE_MISMATCH);
  end;
end;

function NumAsDouble(const N: TNum): Double; inline;
begin
  if N.IsInt then Result := N.I else Result := N.D;
end;

function VToDouble(const V: Variant): Double;
begin
  Result := NumAsDouble(VNum(V));
end;

function VToInt64(const V: Variant): Int64;
var
  N: TNum;
begin
  N := VNum(V);
  if N.IsInt then
    Result := N.I
  else
    Result := VRoundEven(N.D);
end;

function VToLong(const V: Variant): Integer;
var
  I: Int64;
begin
  I := VToInt64(V);
  if (I < Low(Integer)) or (I > High(Integer)) then
    raise EVBSError.Create(VBE_OVERFLOW);
  Result := Integer(I);
end;

function VToBool(const V0: Variant): Boolean;
var
  V: Variant;
  D: Double;
  S: string;
begin
  V := VDeref(V0);
  if VIsArray(V) then
    raise EVBSError.Create(VBE_TYPE_MISMATCH);
  case VBase(V) of
    varEmpty: Result := False;
    varNull: raise EVBSError.Create(VBE_NULL_USE);
    varBoolean: Result := TVarData(V).VBoolean;
    varString, varOleStr, varUString:
      begin
        S := Trim(string(V));
        if SameText(S, 'True') then Exit(True);
        if SameText(S, 'False') then Exit(False);
        if not VParseNumber(S, D) then
          raise EVBSError.Create(VBE_TYPE_MISMATCH);
        Result := D <> 0;
      end;
  else
    Result := VToDouble(V) <> 0;
  end;
end;

function VCondition(const V: Variant): Boolean;
begin
  if (VBase(V) = varBoolean) and not VIsArray(V) then
    Exit(TVarData(V).VBoolean);
  if VIsNull(V) then
    Result := False
  else
    Result := VToBool(V);
end;

function VToDate(const V0: Variant): TDateTime;
var
  V: Variant;
  D: TDateTime;
begin
  V := VDeref(V0);
  if VIsArray(V) then
    raise EVBSError.Create(VBE_TYPE_MISMATCH);
  case VBase(V) of
    varEmpty: Result := 0;
    varNull: raise EVBSError.Create(VBE_NULL_USE);
    varDate: Result := TVarData(V).VDate;
    varString, varOleStr, varUString:
      begin
        if VParseDate(string(V), D) then
          Result := D
        else
          raise EVBSError.Create(VBE_TYPE_MISMATCH);
      end;
  else
    Result := VToDouble(V);
  end;
end;

function VIsNumericValue(const V0: Variant): Boolean;
var
  V: Variant;
  D: Double;
begin
  if VIsArray(V0) then
    Exit(False);
  if VIsObject(V0) then
  begin
    try
      V := VDeref(V0);
    except
      Exit(False);
    end;
  end
  else
    V := V0;
  case VBase(V) of
    varEmpty, varBoolean: Result := True;
    varString, varOleStr, varUString: Result := VParseNumber(string(V), D);
    varNull, varDate: Result := False;
  else
    Result := VIsNumericType(V);
  end;
end;

{ ===== operators ===== }

function VMakeInt(I: Int64; Small: Boolean): Variant;
begin
  if Small and (I >= Low(SmallInt)) and (I <= High(SmallInt)) then
    Result := SmallInt(I)
  else if (I >= Low(Integer)) and (I <= High(Integer)) then
    Result := Integer(I)
  else
    Result := I2D(I);
end;

function IsStrOrEmptyPair(const A, B: Variant): Boolean;
begin
  Result := (VIsString(A) and (VIsString(B) or VIsEmpty(B))) or
            (VIsString(B) and VIsEmpty(A));
end;

function VAdd(const A0, B0: Variant): Variant;
var
  A, B: Variant;
  X, Y: TNum;
  S: Int64;
begin
  A := VDeref(A0);
  B := VDeref(B0);
  if VIsNull(A) or VIsNull(B) then
    Exit(Null);
  if IsStrOrEmptyPair(A, B) then
    Exit(VToStr(A) + VToStr(B));
  X := VNum(A);
  Y := VNum(B);
  if X.IsInt and Y.IsInt then
  begin
    S := X.I + Y.I;
    Exit(VMakeInt(S, X.Small and Y.Small));
  end;
  Result := NumAsDouble(X) + NumAsDouble(Y);
  if X.IsDate or Y.IsDate then
    Result := VarFromDateTime(NumAsDouble(X) + NumAsDouble(Y));
end;

function VSub(const A0, B0: Variant): Variant;
var
  A, B: Variant;
  X, Y: TNum;
begin
  A := VDeref(A0);
  B := VDeref(B0);
  if VIsNull(A) or VIsNull(B) then
    Exit(Null);
  X := VNum(A);
  Y := VNum(B);
  if X.IsInt and Y.IsInt then
    Exit(VMakeInt(X.I - Y.I, X.Small and Y.Small));
  Result := NumAsDouble(X) - NumAsDouble(Y);
  if X.IsDate and not Y.IsDate then
    Result := VarFromDateTime(NumAsDouble(X) - NumAsDouble(Y));
end;

function VMul(const A0, B0: Variant): Variant;
var
  A, B: Variant;
  X, Y: TNum;
  D: Double;
begin
  A := VDeref(A0);
  B := VDeref(B0);
  if VIsNull(A) or VIsNull(B) then
    Exit(Null);
  X := VNum(A);
  Y := VNum(B);
  if X.IsInt and Y.IsInt then
  begin
    D := I2D(X.I) * I2D(Y.I);
    if Abs(D) < 9E18 then
      Exit(VMakeInt(X.I * Y.I, X.Small and Y.Small));
    Exit(D);
  end;
  Result := NumAsDouble(X) * NumAsDouble(Y);
end;

function VDiv(const A0, B0: Variant): Variant;
var
  A, B: Variant;
  Y: Double;
begin
  A := VDeref(A0);
  B := VDeref(B0);
  if VIsNull(A) or VIsNull(B) then
    Exit(Null);
  Y := NumAsDouble(VNum(B));
  if Y = 0 then
    raise EVBSError.Create(VBE_DIV_ZERO);
  Result := NumAsDouble(VNum(A)) / Y;
end;

function VIDiv(const A0, B0: Variant): Variant;
var
  A, B: Variant;
  X, Y: Int64;
begin
  A := VDeref(A0);
  B := VDeref(B0);
  if VIsNull(A) or VIsNull(B) then
    Exit(Null);
  X := VToInt64(A);
  Y := VToInt64(B);
  if Y = 0 then
    raise EVBSError.Create(VBE_DIV_ZERO);
  Result := VMakeInt(X div Y, False);
end;

function VMod(const A0, B0: Variant): Variant;
var
  A, B: Variant;
  X, Y: Int64;
begin
  A := VDeref(A0);
  B := VDeref(B0);
  if VIsNull(A) or VIsNull(B) then
    Exit(Null);
  X := VToInt64(A);
  Y := VToInt64(B);
  if Y = 0 then
    raise EVBSError.Create(VBE_DIV_ZERO);
  Result := VMakeInt(X mod Y, False);
end;

function VPow(const A0, B0: Variant): Variant;
var
  A, B: Variant;
begin
  A := VDeref(A0);
  B := VDeref(B0);
  if VIsNull(A) or VIsNull(B) then
    Exit(Null);
  try
    Result := Power(NumAsDouble(VNum(A)), NumAsDouble(VNum(B)));
  except
    on EInvalidOp do
      raise EVBSError.Create(VBE_ILLEGAL_CALL);
  end;
end;

function VNeg(const A0: Variant): Variant;
var
  A: Variant;
  X: TNum;
begin
  A := VDeref(A0);
  if VIsNull(A) then
    Exit(Null);
  X := VNum(A);
  if X.IsInt then
    Result := VMakeInt(-X.I, X.Small)
  else
    Result := -X.D;
end;

function VConcat(const A0, B0: Variant): Variant;
var
  A, B: Variant;
  SA, SB: string;
begin
  A := VDeref(A0);
  B := VDeref(B0);
  if VIsNull(A) and VIsNull(B) then
    Exit(Null);
  if VIsNull(A) then SA := '' else SA := VToStr(A);
  if VIsNull(B) then SB := '' else SB := VToStr(B);
  Result := SA + SB;
end;

function CmpInt(A, B: Int64): Integer; inline;
begin
  if A < B then Result := -1 else if A > B then Result := 1 else Result := 0;
end;

function CmpDbl(A, B: Double): Integer; inline;
begin
  if A < B then Result := -1 else if A > B then Result := 1 else Result := 0;
end;

function CmpStr(const A, B: string; TextMode: Boolean): Integer;
var
  R: Integer;
begin
  if TextMode then
    R := CompareText(A, B)
  else
    R := CompareStr(A, B);
  if R < 0 then Result := -1 else if R > 0 then Result := 1 else Result := 0;
end;

function VCompare(const A0, B0: Variant; TextMode: Boolean): Integer;
var
  A, B: Variant;
  X, Y: TNum;
  D: Double;
begin
  A := VDeref(A0);
  B := VDeref(B0);
  if VIsArray(A) or VIsArray(B) then
    raise EVBSError.Create(VBE_TYPE_MISMATCH);
  if VIsNull(A) or VIsNull(B) then
    Exit(-2);
  if VIsString(A) and VIsString(B) then
    Exit(CmpStr(string(A), string(B), TextMode));
  if VIsEmpty(A) and VIsEmpty(B) then
    Exit(0);
  if VIsString(A) and VIsEmpty(B) then
    Exit(CmpStr(string(A), '', TextMode));
  if VIsEmpty(A) and VIsString(B) then
    Exit(CmpStr('', string(B), TextMode));
  if VIsString(A) then
  begin
    if not VParseNumber(string(A), D) then
      raise EVBSError.Create(VBE_TYPE_MISMATCH);
    Y := VNum(B);
    Exit(CmpDbl(D, NumAsDouble(Y)));
  end;
  if VIsString(B) then
  begin
    if not VParseNumber(string(B), D) then
      raise EVBSError.Create(VBE_TYPE_MISMATCH);
    X := VNum(A);
    Exit(CmpDbl(NumAsDouble(X), D));
  end;
  X := VNum(A);
  Y := VNum(B);
  if X.IsInt and Y.IsInt then
    Result := CmpInt(X.I, Y.I)
  else
    Result := CmpDbl(NumAsDouble(X), NumAsDouble(Y));
end;

type
  TLogicKind = (lkAnd, lkOr, lkXor, lkEqv, lkImp);

function Logic(const A0, B0: Variant; K: TLogicKind): Variant;
var
  A, B: Variant;
  BothBool: Boolean;
  X, Y, R: Integer;
  AN, BN: Boolean;
begin
  A := VDeref(A0);
  B := VDeref(B0);
  AN := VIsNull(A);
  BN := VIsNull(B);
  if AN or BN then
  begin
    // three-valued logic for And / Or, otherwise Null
    case K of
      lkAnd:
        begin
          if (not AN and not VToBool(A)) or (not BN and not VToBool(B)) then
            Exit(False);
          Exit(Null);
        end;
      lkOr:
        begin
          if (not AN and VToBool(A)) or (not BN and VToBool(B)) then
            Exit(True);
          Exit(Null);
        end;
    else
      Exit(Null);
    end;
  end;
  BothBool := (VBase(A) = varBoolean) and (VBase(B) = varBoolean);
  if BothBool then
  begin
    X := Ord(TVarData(A).VBoolean);
    Y := Ord(TVarData(B).VBoolean);
    case K of
      lkAnd: Result := (X <> 0) and (Y <> 0);
      lkOr: Result := (X <> 0) or (Y <> 0);
      lkXor: Result := (X <> 0) xor (Y <> 0);
      lkEqv: Result := (X <> 0) = (Y <> 0);
    else
      Result := (X = 0) or (Y <> 0);
    end;
    Exit;
  end;
  X := VToLong(A);
  Y := VToLong(B);
  case K of
    lkAnd: R := X and Y;
    lkOr: R := X or Y;
    lkXor: R := X xor Y;
    lkEqv: R := not (X xor Y);
  else
    R := (not X) or Y;
  end;
  Result := R;
end;

function VAnd(const A, B: Variant): Variant; begin Result := Logic(A, B, lkAnd); end;
function VOr(const A, B: Variant): Variant; begin Result := Logic(A, B, lkOr); end;
function VXor(const A, B: Variant): Variant; begin Result := Logic(A, B, lkXor); end;
function VEqv(const A, B: Variant): Variant; begin Result := Logic(A, B, lkEqv); end;
function VImp(const A, B: Variant): Variant; begin Result := Logic(A, B, lkImp); end;

function VNot(const A0: Variant): Variant;
var
  A: Variant;
begin
  A := VDeref(A0);
  if VIsNull(A) then
    Exit(Null);
  if VBase(A) = varBoolean then
    Exit(not TVarData(A).VBoolean);
  Result := not VToLong(A);
end;

initialization
  {$IFDEF FPC}
  VFS := DefaultFormatSettings;
  {$ELSE}
  VFS := TFormatSettings.Create;
  {$ENDIF}

end.
