unit VBS.Objects;

{ VBS-Engine - native replacements for the COM objects scripts normally use:

    Scripting.Dictionary
    Scripting.FileSystemObject (+ File, Folder, Drive, TextStream)
    VBScript.RegExp (+ Match, MatchCollection, SubMatches)
    WScript (Echo, Sleep, Quit, Arguments, StdIn/StdOut/StdErr, ...)

  They are registered with CreateObject by RegisterObjects. }

{$I VBS.inc}

interface

uses
  {$IFDEF FPC}
  SysUtils, Classes, Variants, Math, DateUtils, StrUtils, Generics.Collections, Windows,
  {$IFDEF FPC} RegExpr, {$ENDIF}
  {$ELSE}
  System.SysUtils, System.Classes, System.Variants, System.Math, System.DateUtils,
  System.StrUtils, System.Generics.Collections, Winapi.Windows, System.RegularExpressions,
  System.RegularExpressionsCore,
  {$ENDIF}
  VBS.Core, VBS.Interp;

type
  /// Simple read-only collection (Files, SubFolders, Matches, SubMatches, Arguments ...)
  TVBSCollection = class(TVBSNativeObject)
  private
    FItems: TVarArr;
    FNames: TStringList;
    FTypeName: string;
  protected
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant; override;
    function GetTypeName: string; override;
    function Enumerate: TArray<Variant>; override;
  public
    constructor Create(const ATypeName: string);
    destructor Destroy; override;
    procedure Add(const Item: Variant; const AName: string = '');
  end;

  TVBSDictionary = class(TVBSNativeObject)
  private
    FKeys: TVarArr;
    FValues: TVarArr;
    FCount: Integer;
    FMap: TDictionary<string, Integer>;
    FCompareMode: Integer;
    function NormKey(const K: Variant): string;
    function IndexOfKey(const K: Variant): Integer;
    procedure Rebuild;
    procedure AddPair(const K, V: Variant);
    procedure RemoveAt(Idx: Integer);
  protected
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant; override;
    function GetTypeName: string; override;
    function Enumerate: TArray<Variant>; override;
  public
    constructor Create;
    destructor Destroy; override;
  end;

  TVBSRegExp = class(TVBSNativeObject)
  private
    FPattern: string;
    FGlobal: Boolean;
    FIgnoreCase: Boolean;
    FMultiLine: Boolean;
    function ExpandReplacement(const Repl, Src: string; Idx, Len: Integer; const Groups: TArray<string>): string;
  protected
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant; override;
    function GetTypeName: string; override;
  end;

  TVBSTextStream = class(TVBSNativeObject)
  private
    FText: WideString;      // read mode: whole content
    FPos: Integer;          // read mode: 1-based position
    FStream: TFileStream;   // write mode
    FFormat: Integer;
    FWritable: Boolean;
    FReadable: Boolean;
    FLine: Integer;
    FCol: Integer;
    FConsole: Integer;      // 0 = file, 1 = stdin, 2 = stdout, 3 = stderr
    FInterp: TVBSInterp;
    procedure WriteText(const S: string);
    procedure CheckRead;
    procedure CheckWrite;
    function ReadLineText: string;
  protected
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant; override;
    function GetTypeName: string; override;
  public
    constructor CreateRead(const Path: string; Format: Integer);
    constructor CreateWrite(const Path: string; Append: Boolean; Format: Integer);
    constructor CreateConsole(AInterp: TVBSInterp; Kind: Integer);
    destructor Destroy; override;
    procedure Close;
  end;

  TVBSFileSystemObject = class(TVBSNativeObject)
  protected
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant; override;
    function GetTypeName: string; override;
  end;

  TVBSFileSystemItem = class(TVBSNativeObject)
  private
    FPath: string;
    FIsFolder: Boolean;
  protected
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant; override;
    function GetTypeName: string; override;
  public
    constructor Create(const APath: string; AIsFolder: Boolean);
  end;

  TVBSDrive = class(TVBSNativeObject)
  private
    FLetter: Char;
  protected
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant; override;
    function GetTypeName: string; override;
  public
    constructor Create(ALetter: Char);
  end;

  TVBSWScript = class(TVBSNativeObject)
  private
    FInterp: TVBSInterp;
    FStdIn, FStdOut, FStdErr: IDispatch;
  protected
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant; override;
    function GetTypeName: string; override;
  public
    constructor Create(AInterp: TVBSInterp);
  end;

procedure RegisterObjects;

implementation

procedure CloseFind(var SR: TSearchRec);
begin
  {$IFDEF FPC}
  SysUtils.FindClose(SR);
  {$ELSE}
  System.SysUtils.FindClose(SR);
  {$ENDIF}
end;

function Upper(const S: string): string;
begin
  Result := UpperCase(S);
end;

function ArgOr(const A: array of Variant; N: Integer; const Def: Variant): Variant;
begin
  if (N <= High(A)) and not VIsEmpty(A[N]) then
    Result := A[N]
  else
    Result := Def;
end;

function ToDisp(Obj: TVBSNativeObject): Variant;
var
  D: IDispatch;
begin
  D := Obj;
  Result := D;
end;

{ ===== TVBSCollection ===== }

constructor TVBSCollection.Create(const ATypeName: string);
begin
  inherited Create;
  FTypeName := ATypeName;
  FNames := TStringList.Create;
end;

destructor TVBSCollection.Destroy;
begin
  FNames.Free;
  inherited;
end;

procedure TVBSCollection.Add(const Item: Variant; const AName: string);
begin
  SetLength(FItems, Length(FItems) + 1);
  FItems[High(FItems)] := Item;
  FNames.Add(AName);
end;

function TVBSCollection.GetTypeName: string;
begin
  Result := FTypeName;
end;

function TVBSCollection.Enumerate: TArray<Variant>;
var
  K: Integer;
begin
  SetLength(Result, Length(FItems));
  for K := 0 to High(FItems) do
    Result[K] := FItems[K];
end;

function TVBSCollection.CallMember(const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
var
  U: string;
  K, Idx: Integer;
begin
  U := Upper(Name);
  if (U = 'COUNT') or (U = 'LENGTH') then
    Exit(Length(FItems));
  if (U = 'ITEM') or (U = '') then
  begin
    if Length(Args) <> 1 then
      raise EVBSError.Create(VBE_WRONG_ARGS);
    if VIsString(Args[0]) then
    begin
      Idx := -1;
      for K := 0 to FNames.Count - 1 do
        if SameText(FNames[K], VToStr(Args[0])) then
        begin
          Idx := K;
          Break;
        end;
      if Idx < 0 then
        raise EVBSError.Create(32811);
      Exit(FItems[Idx]);
    end;
    Idx := VToLong(Args[0]);
    if (Idx < 0) or (Idx > High(FItems)) then
      raise EVBSError.Create(VBE_SUBSCRIPT);
    Exit(FItems[Idx]);
  end;
  MemberNotFound(Name);
end;

{ ===== TVBSDictionary ===== }

constructor TVBSDictionary.Create;
begin
  inherited;
  FMap := TDictionary<string, Integer>.Create;
end;

destructor TVBSDictionary.Destroy;
begin
  FMap.Free;
  inherited;
end;

function TVBSDictionary.GetTypeName: string;
begin
  Result := 'Dictionary';
end;

function TVBSDictionary.NormKey(const K: Variant): string;
var
  V: Variant;
begin
  V := VDeref(K);
  if VIsArray(V) then
    raise EVBSError.Create(VBE_TYPE_MISMATCH);
  if VIsString(V) then
  begin
    if FCompareMode = 1 then
      Result := 'S' + LowerCase(VToStr(V))
    else
      Result := 'S' + VToStr(V);
  end
  else if VIsEmpty(V) then
    Result := 'E'
  else if VIsNull(V) then
    raise EVBSError.Create(VBE_NULL_USE)
  else if VIsObject(V) then
    raise EVBSError.Create(VBE_TYPE_MISMATCH)
  else
    Result := 'N' + VDblToStr(VToDouble(V));
end;

function TVBSDictionary.IndexOfKey(const K: Variant): Integer;
begin
  if not FMap.TryGetValue(NormKey(K), Result) then
    Result := -1;
end;

procedure TVBSDictionary.Rebuild;
var
  K: Integer;
begin
  FMap.Clear;
  for K := 0 to FCount - 1 do
    FMap.AddOrSetValue(NormKey(FKeys[K]), K);
end;

procedure TVBSDictionary.AddPair(const K, V: Variant);
begin
  if FCount >= Length(FKeys) then
  begin
    SetLength(FKeys, FCount * 2 + 8);
    SetLength(FValues, FCount * 2 + 8);
  end;
  FKeys[FCount] := VDeref(K);
  FValues[FCount] := V;
  FMap.Add(NormKey(K), FCount);
  Inc(FCount);
end;

procedure TVBSDictionary.RemoveAt(Idx: Integer);
var
  K: Integer;
begin
  for K := Idx to FCount - 2 do
  begin
    FKeys[K] := FKeys[K + 1];
    FValues[K] := FValues[K + 1];
  end;
  Dec(FCount);
  VarClear(FKeys[FCount]);
  VarClear(FValues[FCount]);
  Rebuild;
end;

function TVBSDictionary.Enumerate: TArray<Variant>;
var
  K: Integer;
begin
  SetLength(Result, FCount);
  for K := 0 to FCount - 1 do
    Result[K] := FKeys[K];
end;

function TVBSDictionary.CallMember(const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
var
  Idx, K: Integer;
  L: TVarArr;
begin
  VarClear(Result);
  case IndexText(Name, ['ADD', 'EXISTS', 'ITEM', '', 'KEY', 'REMOVE', 'REMOVEALL', 'COUNT',
    'KEYS', 'ITEMS', 'COMPAREMODE']) of
    0:
      begin
        if Length(Args) <> 2 then raise EVBSError.Create(VBE_WRONG_ARGS);
        if IndexOfKey(Args[0]) >= 0 then
          raise EVBSError.Create(457, 'This key is already associated with an element of this collection');
        AddPair(Args[0], VDeref(Args[1]));
      end;
    1:
      Result := IndexOfKey(Args[0]) >= 0;
    2, 3:
      begin
        if Kind = mkGet then
        begin
          if Length(Args) <> 1 then raise EVBSError.Create(VBE_WRONG_ARGS);
          Idx := IndexOfKey(Args[0]);
          if Idx < 0 then
          begin
            // reading a missing key creates it (like the real object)
            AddPair(Args[0], Null);
            VarClear(Result);
            Exit;
          end;
          Result := FValues[Idx];
        end
        else
        begin
          if Length(Args) <> 2 then raise EVBSError.Create(VBE_WRONG_ARGS);
          Idx := IndexOfKey(Args[0]);
          if Idx < 0 then
            AddPair(Args[0], Args[1])
          else
            FValues[Idx] := Args[1];
        end;
      end;
    4:
      begin
        if Kind = mkGet then MemberNotFound(Name);
        Idx := IndexOfKey(Args[0]);
        if Idx < 0 then raise EVBSError.Create(32811);
        if IndexOfKey(Args[1]) >= 0 then
          raise EVBSError.Create(457, 'This key is already associated with an element of this collection');
        FKeys[Idx] := VDeref(Args[1]);
        Rebuild;
      end;
    5:
      begin
        Idx := IndexOfKey(Args[0]);
        if Idx < 0 then raise EVBSError.Create(32811);
        RemoveAt(Idx);
      end;
    6:
      begin
        FCount := 0;
        FKeys := nil;
        FValues := nil;
        FMap.Clear;
      end;
    7:
      Result := FCount;
    8:
      begin
        SetLength(L, FCount);
        for K := 0 to FCount - 1 do L[K] := FKeys[K];
        Result := VArrayFromList(L);
      end;
    9:
      begin
        SetLength(L, FCount);
        for K := 0 to FCount - 1 do L[K] := FValues[K];
        Result := VArrayFromList(L);
      end;
    10:
      begin
        if Kind = mkGet then
          Result := FCompareMode
        else
        begin
          if FCount > 0 then raise EVBSError.Create(VBE_ILLEGAL_CALL);
          FCompareMode := VToLong(Args[High(Args)]);
        end;
      end;
  else
    MemberNotFound(Name);
  end;
end;

{ ===== regular expressions ===== }

type
  TRxMatch = record
    Index: Integer;       // 0-based
    Len: Integer;
    Value: string;
    Groups: TArray<string>;
  end;
  TRxMatchList = array of TRxMatch;

function RxRun(const Pattern, Subject: string; IgnoreCase, MultiLine, GlobalFlag: Boolean): TRxMatchList;
var
  N: Integer;
  {$IFDEF FPC}
  RE: TRegExpr;
  K: Integer;
  {$ELSE}
  Opts: TRegExOptions;
  M: TMatch;
  K: Integer;
  {$ENDIF}
begin
  Result := nil;
  N := 0;
  {$IFDEF FPC}
  RE := TRegExpr.Create;
  try
    RE.Expression := Pattern;
    RE.ModifierI := IgnoreCase;
    RE.ModifierM := MultiLine;
    RE.InputString := Subject;
    try
      if RE.Exec(Subject) then
      begin
        repeat
          SetLength(Result, N + 1);
          Result[N].Index := RE.MatchPos[0] - 1;
          Result[N].Len := RE.MatchLen[0];
          Result[N].Value := RE.Match[0];
          SetLength(Result[N].Groups, RE.SubExprMatchCount);
          for K := 1 to RE.SubExprMatchCount do
            Result[N].Groups[K - 1] := RE.Match[K];
          Inc(N);
        until (not GlobalFlag) or (not RE.ExecNext);
      end;
    except
      on E: ERegExpr do
        raise EVBSError.Create(5017, 'Syntax error in regular expression');
    end;
  finally
    RE.Free;
  end;
  {$ELSE}
  Opts := [];
  if IgnoreCase then Include(Opts, roIgnoreCase);
  if MultiLine then Include(Opts, roMultiLine);
  try
    M := TRegEx.Match(Subject, Pattern, Opts);
    while M.Success do
    begin
      SetLength(Result, N + 1);
      Result[N].Index := M.Index - 1;
      Result[N].Len := M.Length;
      Result[N].Value := M.Value;
      SetLength(Result[N].Groups, M.Groups.Count - 1);
      for K := 1 to M.Groups.Count - 1 do
        Result[N].Groups[K - 1] := M.Groups[K].Value;
      Inc(N);
      if not GlobalFlag then
        Break;
      M := M.NextMatch;
    end;
  except
    on E: ERegularExpressionError do
      raise EVBSError.Create(5017, 'Syntax error in regular expression');
  end;
  {$ENDIF}
end;

type
  TVBSMatch = class(TVBSNativeObject)
  private
    FValue: string;
    FIndex, FLen: Integer;
    FSubs: IDispatch;
  protected
    function CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant; override;
    function GetTypeName: string; override;
  public
    constructor Create(const AValue: string; AIndex, ALen: Integer; const ASubs: IDispatch);
  end;

constructor TVBSMatch.Create(const AValue: string; AIndex, ALen: Integer; const ASubs: IDispatch);
begin
  inherited Create;
  FValue := AValue;
  FIndex := AIndex;
  FLen := ALen;
  FSubs := ASubs;
end;

function TVBSMatch.GetTypeName: string;
begin
  Result := 'IMatch2';
end;

function TVBSMatch.CallMember(const Name: string; Kind: TMemberKind; const Args: array of Variant): Variant;
begin
  case IndexText(Name, ['VALUE', '', 'FIRSTINDEX', 'LENGTH', 'SUBMATCHES']) of
    0, 1: Result := FValue;
    2: Result := FIndex;
    3: Result := FLen;
    4:
      if Length(Args) > 0 then
        Result := ObjCall(FSubs, '', mkGet, Args)
      else
        Result := FSubs;
  else
    MemberNotFound(Name);
  end;
end;

function TVBSRegExp.GetTypeName: string;
begin
  Result := 'IRegExp2';
end;

function TVBSRegExp.ExpandReplacement(const Repl, Src: string; Idx, Len: Integer;
  const Groups: TArray<string>): string;
var
  K, N: Integer;
  C: Char;
begin
  Result := '';
  K := 1;
  while K <= Length(Repl) do
  begin
    C := Repl[K];
    if (C = '$') and (K < Length(Repl)) then
    begin
      C := Repl[K + 1];
      if C = '$' then begin Result := Result + '$'; Inc(K, 2); Continue; end;
      if C = '&' then begin Result := Result + Copy(Src, Idx + 1, Len); Inc(K, 2); Continue; end;
      if C = '`' then begin Result := Result + Copy(Src, 1, Idx); Inc(K, 2); Continue; end;
      if C = '''' then begin Result := Result + Copy(Src, Idx + Len + 1, MaxInt); Inc(K, 2); Continue; end;
      if (C >= '0') and (C <= '9') then
      begin
        N := Ord(C) - 48;
        Inc(K, 2);
        if (K <= Length(Repl)) and (Repl[K] >= '0') and (Repl[K] <= '9') and
           (N * 10 + Ord(Repl[K]) - 48 <= Length(Groups)) then
        begin
          N := N * 10 + Ord(Repl[K]) - 48;
          Inc(K);
        end;
        if (N >= 1) and (N <= Length(Groups)) then
          Result := Result + Groups[N - 1]
        else
          Result := Result + '$' + IntToStr(N);
        Continue;
      end;
    end;
    Result := Result + C;
    Inc(K);
  end;
end;

function TVBSRegExp.CallMember(const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
var
  Ms: TRxMatchList;
  Coll, Subs: TVBSCollection;
  K, J, Prev: Integer;
  S, Repl, R: string;
begin
  VarClear(Result);
  case IndexText(Name, ['PATTERN', 'GLOBAL', 'IGNORECASE', 'MULTILINE', 'TEST', 'EXECUTE', 'REPLACE']) of
    0:
      if Kind = mkGet then Result := FPattern else FPattern := VToStr(Args[High(Args)]);
    1:
      if Kind = mkGet then Result := FGlobal else FGlobal := VToBool(Args[High(Args)]);
    2:
      if Kind = mkGet then Result := FIgnoreCase else FIgnoreCase := VToBool(Args[High(Args)]);
    3:
      if Kind = mkGet then Result := FMultiLine else FMultiLine := VToBool(Args[High(Args)]);
    4:
      begin
        Ms := RxRun(FPattern, VToStr(Args[0]), FIgnoreCase, FMultiLine, False);
        Result := Length(Ms) > 0;
      end;
    5:
      begin
        S := VToStr(Args[0]);
        Ms := RxRun(FPattern, S, FIgnoreCase, FMultiLine, FGlobal);
        Coll := TVBSCollection.Create('IMatchCollection2');
        Result := ToDisp(Coll);
        for K := 0 to High(Ms) do
        begin
          Subs := TVBSCollection.Create('ISubMatches');
          for J := 0 to High(Ms[K].Groups) do
            Subs.Add(Ms[K].Groups[J]);
          Coll.Add(ToDisp(TVBSMatch.Create(Ms[K].Value, Ms[K].Index, Ms[K].Len, Subs)));
        end;
      end;
    6:
      begin
        S := VToStr(Args[0]);
        Repl := VToStr(Args[1]);
        Ms := RxRun(FPattern, S, FIgnoreCase, FMultiLine, FGlobal);
        R := '';
        Prev := 0;
        for K := 0 to High(Ms) do
        begin
          R := R + Copy(S, Prev + 1, Ms[K].Index - Prev) +
            ExpandReplacement(Repl, S, Ms[K].Index, Ms[K].Len, Ms[K].Groups);
          Prev := Ms[K].Index + Ms[K].Len;
        end;
        Result := R + Copy(S, Prev + 1, MaxInt);
      end;
  else
    MemberNotFound(Name);
  end;
end;

{ ===== helpers for files ===== }

function ToWide(const S: string): WideString;
begin
  Result := S;
end;

function FromWide(const W: WideString): string;
begin
  Result := W;
end;

function AnsiEncode(const S: string): TBytes;
var
  W: WideString;
  N: Integer;
begin
  W := S;
  SetLength(Result, 0);
  if W = '' then
    Exit;
  N := WideCharToMultiByte(CP_ACP, 0, PWideChar(W), Length(W), nil, 0, nil, nil);
  SetLength(Result, N);
  if N > 0 then
    WideCharToMultiByte(CP_ACP, 0, PWideChar(W), Length(W), PAnsiChar(@Result[0]), N, nil, nil);
end;

function AnsiDecode(const B: TBytes; Start: Integer): WideString;
var
  N, Len: Integer;
begin
  Result := '';
  Len := Length(B) - Start;
  if Len <= 0 then
    Exit;
  N := MultiByteToWideChar(CP_ACP, 0, PAnsiChar(@B[Start]), Len, nil, 0);
  SetLength(Result, N);
  if N > 0 then
    MultiByteToWideChar(CP_ACP, 0, PAnsiChar(@B[Start]), Len, PWideChar(Result), N);
end;

function Utf16Encode(const S: string): TBytes;
var
  W: WideString;
begin
  W := S;
  SetLength(Result, Length(W) * 2);
  if Length(W) > 0 then
    Move(PWideChar(W)^, Result[0], Length(W) * 2);
end;

function Utf16Decode(const B: TBytes; Start: Integer; BigEndian: Boolean): WideString;
var
  N, K: Integer;
  T: Word;
begin
  N := (Length(B) - Start) div 2;
  SetLength(Result, N);
  for K := 0 to N - 1 do
  begin
    if BigEndian then
      T := (B[Start + K * 2] shl 8) or B[Start + K * 2 + 1]
    else
      T := B[Start + K * 2] or (B[Start + K * 2 + 1] shl 8);
    Result[K + 1] := WideChar(T);
  end;
end;

function Utf8Decode_(const B: TBytes; Start: Integer): WideString;
var
  N, Len: Integer;
begin
  Result := '';
  Len := Length(B) - Start;
  if Len <= 0 then
    Exit;
  N := MultiByteToWideChar(CP_UTF8, 0, PAnsiChar(@B[Start]), Len, nil, 0);
  SetLength(Result, N);
  if N > 0 then
    MultiByteToWideChar(CP_UTF8, 0, PAnsiChar(@B[Start]), Len, PWideChar(Result), N);
end;

function ReadWholeFile(const Path: string): TBytes;
var
  F: TFileStream;
begin
  F := TFileStream.Create(Path, fmOpenRead or fmShareDenyNone);
  try
    SetLength(Result, F.Size);
    if F.Size > 0 then
      F.ReadBuffer(Result[0], F.Size);
  finally
    F.Free;
  end;
end;

procedure RaiseFileError(const Path: string; Default: Integer);
begin
  if (Default = VBE_FILE_NOT_FOUND) and not DirectoryExists(ExtractFilePath(ExpandFileName(Path))) then
    raise EVBSError.Create(VBE_PATH_NOT_FOUND);
  raise EVBSError.Create(Default);
end;

function StripSlash(const P: string): string;
begin
  Result := P;
  while (Length(Result) > 3) and ((Result[Length(Result)] = '\') or (Result[Length(Result)] = '/')) do
    Delete(Result, Length(Result), 1);
end;

function AbsPath(const P: string): string;
begin
  Result := StripSlash(ExpandFileName(StringReplace(P, '/', '\', [rfReplaceAll])));
end;

function FileTimeToDT(const FT: TFileTime): TDateTime;
var
  L: TFileTime;
  ST: TSystemTime;
begin
  Result := 0;
  if (FT.dwLowDateTime = 0) and (FT.dwHighDateTime = 0) then
    Exit;
  FileTimeToLocalFileTime(FT, L);
  if FileTimeToSystemTime(L, ST) then
    Result := SystemTimeToDateTime(ST);
end;

function GetAttrData(const Path: string; out D: WIN32_FILE_ATTRIBUTE_DATA): Boolean;
begin
  FillChar(D, SizeOf(D), 0);
  Result := GetFileAttributesEx(PChar(Path), GetFileExInfoStandard, @D);
end;

{ ===== TVBSTextStream ===== }

constructor TVBSTextStream.CreateRead(const Path: string; Format: Integer);
var
  B: TBytes;
begin
  inherited Create;
  FReadable := True;
  FFormat := Format;
  FPos := 1;
  FLine := 1;
  FCol := 1;
  try
    B := ReadWholeFile(Path);
  except
    on E: Exception do
      RaiseFileError(Path, VBE_FILE_NOT_FOUND);
  end;
  if (Length(B) >= 2) and (B[0] = $FF) and (B[1] = $FE) then
    FText := Utf16Decode(B, 2, False)
  else if (Length(B) >= 2) and (B[0] = $FE) and (B[1] = $FF) then
    FText := Utf16Decode(B, 2, True)
  else if (Length(B) >= 3) and (B[0] = $EF) and (B[1] = $BB) and (B[2] = $BF) then
    FText := Utf8Decode_(B, 3)
  else if Format = -1 then
    FText := Utf16Decode(B, 0, False)
  else
    FText := AnsiDecode(B, 0);
end;

constructor TVBSTextStream.CreateWrite(const Path: string; Append: Boolean; Format: Integer);
var
  Mode: Word;
  Bom: array[0..1] of Byte;
begin
  inherited Create;
  FWritable := True;
  FFormat := Format;
  FLine := 1;
  FCol := 1;
  try
    if Append and FileExists(Path) then
    begin
      FStream := TFileStream.Create(Path, fmOpenReadWrite or fmShareDenyWrite);
      FStream.Seek(0, soEnd);
    end
    else
    begin
      Mode := fmCreate;
      FStream := TFileStream.Create(Path, Mode);
      if Format = -1 then
      begin
        Bom[0] := $FF;
        Bom[1] := $FE;
        FStream.WriteBuffer(Bom, 2);
      end;
    end;
  except
    on E: Exception do
    begin
      if not DirectoryExists(ExtractFilePath(ExpandFileName(Path))) then
        raise EVBSError.Create(VBE_PATH_NOT_FOUND);
      raise EVBSError.Create(VBE_PERMISSION_DENIED);
    end;
  end;
end;

constructor TVBSTextStream.CreateConsole(AInterp: TVBSInterp; Kind: Integer);
begin
  inherited Create;
  FInterp := AInterp;
  FConsole := Kind + 1;
  FWritable := Kind <> 0;
  FReadable := Kind = 0;
  FLine := 1;
  FCol := 1;
end;

destructor TVBSTextStream.Destroy;
begin
  FStream.Free;
  inherited;
end;

procedure TVBSTextStream.Close;
begin
  FreeAndNil(FStream);
  FWritable := False;
  FReadable := False;
end;

function TVBSTextStream.GetTypeName: string;
begin
  Result := 'TextStream';
end;

procedure TVBSTextStream.CheckRead;
begin
  if not FReadable then
    raise EVBSError.Create(54, 'Bad file mode');
end;

procedure TVBSTextStream.CheckWrite;
begin
  if not FWritable then
    raise EVBSError.Create(54, 'Bad file mode');
end;

procedure TVBSTextStream.WriteText(const S: string);
var
  B: TBytes;
  K: Integer;
begin
  CheckWrite;
  if S = '' then
    Exit;
  for K := 1 to Length(S) do
    if S[K] = #10 then
    begin
      Inc(FLine);
      FCol := 1;
    end
    else
      Inc(FCol);
  if FConsole > 0 then
  begin
    if Assigned(FInterp) then
      FInterp.Echo(S);
    Exit;
  end;
  if FFormat = -1 then
    B := Utf16Encode(S)
  else
    B := AnsiEncode(S);
  if Length(B) > 0 then
    FStream.WriteBuffer(B[0], Length(B));
end;

function TVBSTextStream.ReadLineText: string;
var
  P: Integer;
begin
  if FConsole = 1 then
  begin
    if EOF(Input) then
      raise EVBSError.Create(VBE_INPUT_PAST_END);
    Readln(Result);
    Exit;
  end;
  if FPos > Length(FText) then
    raise EVBSError.Create(VBE_INPUT_PAST_END);
  P := FPos;
  while (P <= Length(FText)) and (FText[P] <> #13) and (FText[P] <> #10) do
    Inc(P);
  Result := FromWide(Copy(FText, FPos, P - FPos));
  if P <= Length(FText) then
  begin
    if (FText[P] = #13) and (P < Length(FText)) and (FText[P + 1] = #10) then
      Inc(P);
    Inc(P);
  end;
  FPos := P;
  Inc(FLine);
  FCol := 1;
end;

function TVBSTextStream.CallMember(const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
var
  N, K: Integer;
  S: string;
  P2: string;
begin
  VarClear(Result);
  case IndexText(Name, ['READALL', 'READLINE', 'READ', 'WRITE', 'WRITELINE', 'WRITEBLANKLINES',
    'SKIP', 'SKIPLINE', 'CLOSE', 'ATENDOFSTREAM', 'ATENDOFLINE', 'LINE', 'COLUMN']) of
    0:
      begin
        CheckRead;
        if FConsole = 1 then
        begin
          S := '';
          while not EOF(Input) do
          begin
            Readln(P2);
            S := S + P2 + #13#10;
          end;
          Result := S;
        end
        else
        begin
          if (FPos > Length(FText)) and (Length(FText) = 0) then
            raise EVBSError.Create(VBE_INPUT_PAST_END);
          Result := FromWide(Copy(FText, FPos, MaxInt));
          FPos := Length(FText) + 1;
        end;
      end;
    1:
      begin
        CheckRead;
        Result := ReadLineText;
      end;
    2:
      begin
        CheckRead;
        N := VToLong(Args[0]);
        if N < 0 then raise EVBSError.Create(VBE_ILLEGAL_CALL);
        if FPos > Length(FText) then raise EVBSError.Create(VBE_INPUT_PAST_END);
        Result := FromWide(Copy(FText, FPos, N));
        for K := FPos to Min(Length(FText), FPos + N - 1) do
          if FText[K] = #10 then begin Inc(FLine); FCol := 1; end else Inc(FCol);
        Inc(FPos, N);
        if FPos > Length(FText) + 1 then FPos := Length(FText) + 1;
      end;
    3: WriteText(VToStr(Args[0]));
    4:
      begin
        if Length(Args) > 0 then S := VToStr(Args[0]) else S := '';
        WriteText(S + #13#10);
      end;
    5:
      begin
        N := VToLong(Args[0]);
        for K := 1 to N do WriteText(#13#10);
      end;
    6:
      begin
        CheckRead;
        N := VToLong(Args[0]);
        Inc(FPos, N);
        if FPos > Length(FText) + 1 then FPos := Length(FText) + 1;
      end;
    7:
      begin
        CheckRead;
        ReadLineText;
      end;
    8: Close;
    9:
      begin
        if FConsole = 1 then Result := EOF(Input)
        else begin CheckRead; Result := FPos > Length(FText); end;
      end;
    10:
      begin
        CheckRead;
        Result := (FPos > Length(FText)) or (FText[FPos] = #13) or (FText[FPos] = #10);
      end;
    11: Result := FLine;
    12: Result := FCol;
  else
    MemberNotFound(Name);
  end;
end;

{ ===== TVBSFileSystemItem (File / Folder) ===== }

constructor TVBSFileSystemItem.Create(const APath: string; AIsFolder: Boolean);
begin
  inherited Create;
  FPath := APath;
  FIsFolder := AIsFolder;
end;

function TVBSFileSystemItem.GetTypeName: string;
begin
  if FIsFolder then Result := 'Folder' else Result := 'File';
end;

function FolderSize(const Path: string): Int64;
var
  SR: TSearchRec;
begin
  Result := 0;
  if FindFirst(IncludeTrailingPathDelimiter(Path) + '*', faAnyFile, SR) = 0 then
  begin
    repeat
      if (SR.Name = '.') or (SR.Name = '..') then Continue;
      if (SR.Attr and faDirectory) <> 0 then
        Result := Result + FolderSize(IncludeTrailingPathDelimiter(Path) + SR.Name)
      else
        Result := Result + SR.Size;
    until FindNext(SR) <> 0;
    CloseFind(SR);
  end;
end;

procedure DeleteFolderTree(const Path: string);
var
  SR: TSearchRec;
  Full: string;
begin
  if FindFirst(IncludeTrailingPathDelimiter(Path) + '*', faAnyFile, SR) = 0 then
  begin
    repeat
      if (SR.Name = '.') or (SR.Name = '..') then Continue;
      Full := IncludeTrailingPathDelimiter(Path) + SR.Name;
      if (SR.Attr and faDirectory) <> 0 then
        DeleteFolderTree(Full)
      else
      begin
        FileSetAttr(Full, 0);
        DeleteFile(PChar(Full));
      end;
    until FindNext(SR) <> 0;
    CloseFind(SR);
  end;
  RemoveDirectory(PChar(Path));
end;

procedure CopyFolderTree(const Src, Dst: string; Overwrite: Boolean);
var
  SR: TSearchRec;
begin
  ForceDirectories(Dst);
  if FindFirst(IncludeTrailingPathDelimiter(Src) + '*', faAnyFile, SR) = 0 then
  begin
    repeat
      if (SR.Name = '.') or (SR.Name = '..') then Continue;
      if (SR.Attr and faDirectory) <> 0 then
        CopyFolderTree(IncludeTrailingPathDelimiter(Src) + SR.Name,
          IncludeTrailingPathDelimiter(Dst) + SR.Name, Overwrite)
      else if not CopyFile(PChar(IncludeTrailingPathDelimiter(Src) + SR.Name),
        PChar(IncludeTrailingPathDelimiter(Dst) + SR.Name), not Overwrite) then
        raise EVBSError.Create(VBE_PERMISSION_DENIED);
    until FindNext(SR) <> 0;
    CloseFind(SR);
  end;
end;

function TVBSFileSystemItem.CallMember(const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
var
  D: WIN32_FILE_ATTRIBUTE_DATA;
  U, NewPath, Dest: string;
  SR: TSearchRec;
  Coll: TVBSCollection;
  Overwrite: Boolean;
  Parent: string;
begin
  VarClear(Result);
  U := Upper(Name);
  if (U = 'NAME') then
  begin
    if Kind = mkGet then
      Exit(ExtractFileName(FPath));
    NewPath := IncludeTrailingPathDelimiter(ExtractFilePath(FPath)) + VToStr(Args[High(Args)]);
    if not MoveFile(PChar(FPath), PChar(NewPath)) then
      raise EVBSError.Create(VBE_PERMISSION_DENIED);
    FPath := NewPath;
    Exit;
  end;
  if (U = 'PATH') or (U = 'SHORTPATH') then Exit(FPath);
  if U = 'SHORTNAME' then Exit(ExtractFileName(FPath));
  if (U = '') then Exit(FPath);
  if U = 'SIZE' then
  begin
    if FIsFolder then Exit(I2D(FolderSize(FPath)));
    if not GetAttrData(FPath, D) then raise EVBSError.Create(VBE_FILE_NOT_FOUND);
    Exit(I2D((Int64(D.nFileSizeHigh) shl 32) or D.nFileSizeLow));
  end;
  if U = 'TYPE' then
  begin
    if FIsFolder then Exit('File folder');
    Exit(UpperCase(Copy(ExtractFileExt(FPath), 2, MaxInt)) + ' File');
  end;
  if (U = 'DATECREATED') or (U = 'DATELASTMODIFIED') or (U = 'DATELASTACCESSED') then
  begin
    if not GetAttrData(FPath, D) then raise EVBSError.Create(VBE_FILE_NOT_FOUND);
    if U = 'DATECREATED' then Exit(VarFromDateTime(FileTimeToDT(D.ftCreationTime)));
    if U = 'DATELASTMODIFIED' then Exit(VarFromDateTime(FileTimeToDT(D.ftLastWriteTime)));
    Exit(VarFromDateTime(FileTimeToDT(D.ftLastAccessTime)));
  end;
  if U = 'ATTRIBUTES' then
  begin
    if Kind = mkGet then
    begin
      if not GetAttrData(FPath, D) then raise EVBSError.Create(VBE_FILE_NOT_FOUND);
      Exit(Integer(D.dwFileAttributes and $27F));
    end;
    SetFileAttributes(PChar(FPath), VToLong(Args[High(Args)]));
    Exit;
  end;
  if U = 'PARENTFOLDER' then
  begin
    Parent := StripSlash(ExtractFilePath(FPath));
    if (Parent = '') or SameText(Parent, FPath) then Exit(VNothing);
    Exit(ToDisp(TVBSFileSystemItem.Create(Parent, True)));
  end;
  if U = 'ISROOTFOLDER' then
    Exit(FIsFolder and (Length(FPath) <= 3));
  if U = 'DRIVE' then
    Exit(ToDisp(TVBSDrive.Create(UpCase(FPath[1]))));
  if (U = 'FILES') or (U = 'SUBFOLDERS') then
  begin
    if not FIsFolder then MemberNotFound(Name);
    Coll := TVBSCollection.Create(Name);
    Result := ToDisp(Coll);
    if FindFirst(IncludeTrailingPathDelimiter(FPath) + '*', faAnyFile, SR) = 0 then
    begin
      repeat
        if (SR.Name = '.') or (SR.Name = '..') then Continue;
        if ((SR.Attr and faDirectory) <> 0) = (U = 'SUBFOLDERS') then
          Coll.Add(ToDisp(TVBSFileSystemItem.Create(IncludeTrailingPathDelimiter(FPath) + SR.Name,
            U = 'SUBFOLDERS')), SR.Name);
      until FindNext(SR) <> 0;
      CloseFind(SR);
    end;
    Exit;
  end;
  if (U = 'DELETE') then
  begin
    if FIsFolder then DeleteFolderTree(FPath)
    else
    begin
      FileSetAttr(FPath, 0);
      if not DeleteFile(PChar(FPath)) then raise EVBSError.Create(VBE_PERMISSION_DENIED);
    end;
    Exit;
  end;
  if (U = 'COPY') or (U = 'MOVE') then
  begin
    Dest := StringReplace(VToStr(Args[0]), '/', '\', [rfReplaceAll]);
    Overwrite := VToBool(ArgOr(Args, 1, True));
    if (Dest <> '') and (Dest[Length(Dest)] = '\') then
      Dest := Dest + ExtractFileName(FPath);
    if FIsFolder then
    begin
      CopyFolderTree(FPath, Dest, Overwrite);
      if U = 'MOVE' then DeleteFolderTree(FPath);
    end
    else if U = 'COPY' then
    begin
      if not CopyFile(PChar(FPath), PChar(Dest), not Overwrite) then
        raise EVBSError.Create(VBE_PERMISSION_DENIED);
    end
    else if not MoveFile(PChar(FPath), PChar(Dest)) then
      raise EVBSError.Create(VBE_PERMISSION_DENIED);
    if U = 'MOVE' then FPath := AbsPath(Dest);
    Exit;
  end;
  if (U = 'OPENASTEXTSTREAM') and not FIsFolder then
  begin
    case VToLong(ArgOr(Args, 0, 1)) of
      1: Exit(ToDisp(TVBSTextStream.CreateRead(FPath, VToLong(ArgOr(Args, 1, 0)))));
      2: Exit(ToDisp(TVBSTextStream.CreateWrite(FPath, False, VToLong(ArgOr(Args, 1, 0)))));
      8: Exit(ToDisp(TVBSTextStream.CreateWrite(FPath, True, VToLong(ArgOr(Args, 1, 0)))));
    else
      raise EVBSError.Create(VBE_ILLEGAL_CALL);
    end;
  end;
  if (U = 'CREATETEXTFILE') and FIsFolder then
  begin
    Exit(ToDisp(TVBSTextStream.CreateWrite(IncludeTrailingPathDelimiter(FPath) + VToStr(Args[0]),
      False, Ord(VToBool(ArgOr(Args, 2, False))) * -1)));
  end;
  MemberNotFound(Name);
end;

{ ===== TVBSDrive ===== }

constructor TVBSDrive.Create(ALetter: Char);
begin
  inherited Create;
  FLetter := ALetter;
end;

function TVBSDrive.GetTypeName: string;
begin
  Result := 'Drive';
end;

function TVBSDrive.CallMember(const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
var
  Root: string;
  Total: Int64;
  T: UINT;
  U: string;
begin
  VarClear(Result);
  Root := FLetter + ':\';
  U := Upper(Name);
  if (U = 'DRIVELETTER') then Exit(string(FLetter));
  if (U = 'PATH') then Exit(FLetter + ':');
  if (U = '') then Exit(FLetter + ':');
  if U = 'ISREADY' then Exit(GetDriveType(PChar(Root)) <> DRIVE_NO_ROOT_DIR);
  if U = 'ROOTFOLDER' then Exit(ToDisp(TVBSFileSystemItem.Create(Root, True)));
  if U = 'DRIVETYPE' then
  begin
    T := GetDriveType(PChar(Root));
    case T of
      DRIVE_REMOVABLE: Exit(1);
      DRIVE_FIXED: Exit(2);
      DRIVE_REMOTE: Exit(3);
      DRIVE_CDROM: Exit(4);
      DRIVE_RAMDISK: Exit(5);
    else
      Exit(0);
    end;
  end;
  if (U = 'TOTALSIZE') or (U = 'FREESPACE') or (U = 'AVAILABLESPACE') then
  begin
    if U = 'TOTALSIZE' then Total := DiskSize(Ord(FLetter) - 64) else Total := DiskFree(Ord(FLetter) - 64);
    if Total < 0 then
      raise EVBSError.Create(71);
    Exit(I2D(Total));
  end;
  MemberNotFound(Name);
end;

{ ===== TVBSFileSystemObject ===== }

function TVBSFileSystemObject.GetTypeName: string;
begin
  Result := 'FileSystemObject';
end;

function WildMatch(const Pattern, Name: string): Boolean;
var
  P, N: Integer;
  Star: Integer;
  Mark: Integer;
begin
  P := 1; N := 1; Star := 0; Mark := 0;
  while N <= Length(Name) do
  begin
    if (P <= Length(Pattern)) and ((Pattern[P] = '?') or (UpCase(Pattern[P]) = UpCase(Name[N]))) then
    begin
      Inc(P); Inc(N);
    end
    else if (P <= Length(Pattern)) and (Pattern[P] = '*') then
    begin
      Star := P; Mark := N; Inc(P);
    end
    else if Star > 0 then
    begin
      P := Star + 1; Inc(Mark); N := Mark;
    end
    else
      Exit(False);
  end;
  while (P <= Length(Pattern)) and (Pattern[P] = '*') do Inc(P);
  Result := P > Length(Pattern);
end;

function CollectFiles(const Spec: string): TStringList;
var
  Dir, Mask: string;
  SR: TSearchRec;
begin
  Result := TStringList.Create;
  Dir := ExtractFilePath(AbsPath(Spec));
  Mask := ExtractFileName(Spec);
  if FindFirst(Dir + '*', faAnyFile and not faDirectory, SR) = 0 then
  begin
    repeat
      if WildMatch(Mask, SR.Name) then
        Result.Add(Dir + SR.Name);
    until FindNext(SR) <> 0;
    CloseFind(SR);
  end;
end;

function TVBSFileSystemObject.CallMember(const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
var
  P, P2, Dest: string;
  L: TStringList;
  K: Integer;
  Coll: TVBSCollection;
  Buf: array[0..MAX_PATH] of Char;
  Overwrite: Boolean;
  Dr: Integer;
  Bits: DWORD;
  G: TGUID;
begin
  VarClear(Result);
  case IndexText(Name, ['BUILDPATH', 'GETABSOLUTEPATHNAME', 'GETBASENAME', 'GETEXTENSIONNAME',
    'GETFILENAME', 'GETPARENTFOLDERNAME', 'GETDRIVENAME', 'FILEEXISTS', 'FOLDEREXISTS',
    'DRIVEEXISTS', 'CREATEFOLDER', 'DELETEFILE', 'DELETEFOLDER', 'COPYFILE', 'MOVEFILE',
    'COPYFOLDER', 'MOVEFOLDER', 'GETFILE', 'GETFOLDER', 'GETDRIVE', 'GETSPECIALFOLDER',
    'GETTEMPNAME', 'CREATETEXTFILE', 'OPENTEXTFILE', 'DRIVES', 'GETSTANDARDSTREAM',
    'GETFILEVERSION']) of
    0:
      begin
        P := VToStr(Args[0]);
        P2 := VToStr(Args[1]);
        if (P <> '') and (P[Length(P)] <> '\') and (P[Length(P)] <> '/') and (P2 <> '') and
           (P2[1] <> '\') and (P2[1] <> '/') then
          Result := P + '\' + P2
        else
          Result := P + P2;
      end;
    1: Result := AbsPath(VToStr(Args[0]));
    2:
      begin
        P := ExtractFileName(StringReplace(VToStr(Args[0]), '/', '\', [rfReplaceAll]));
        Result := ChangeFileExt(P, '');
      end;
    3:
      begin
        P := ExtractFileExt(VToStr(Args[0]));
        Result := Copy(P, 2, MaxInt);
      end;
    4: Result := ExtractFileName(StringReplace(VToStr(Args[0]), '/', '\', [rfReplaceAll]));
    5:
      begin
        P := StringReplace(VToStr(Args[0]), '/', '\', [rfReplaceAll]);
        P := ExtractFilePath(StripSlash(P));
        if (Length(P) > 3) and (P[Length(P)] = '\') then Delete(P, Length(P), 1);
        Result := P;
      end;
    6:
      begin
        P := ExpandFileName(VToStr(Args[0]));
        Result := Copy(P, 1, 2);
      end;
    7: Result := FileExists(AbsPath(VToStr(Args[0])));
    8: Result := DirectoryExists(AbsPath(VToStr(Args[0])));
    9:
      begin
        P := VToStr(Args[0]);
        Result := False;
        if P <> '' then
        begin
          Dr := Ord(UpCase(P[1])) - Ord('A');
          Bits := GetLogicalDrives;
          Result := (Dr >= 0) and (Dr < 26) and (((Bits shr Dr) and 1) = 1);
        end;
      end;
    10:
      begin
        P := AbsPath(VToStr(Args[0]));
        if DirectoryExists(P) then raise EVBSError.Create(VBE_FILE_EXISTS);
        if not DirectoryExists(ExtractFilePath(P)) then raise EVBSError.Create(VBE_PATH_NOT_FOUND);
        if not CreateDirectory(PChar(P), nil) then raise EVBSError.Create(VBE_PERMISSION_DENIED);
        Result := ToDisp(TVBSFileSystemItem.Create(P, True));
      end;
    11:
      begin
        L := CollectFiles(VToStr(Args[0]));
        try
          if L.Count = 0 then raise EVBSError.Create(VBE_FILE_NOT_FOUND);
          for K := 0 to L.Count - 1 do
          begin
            FileSetAttr(L[K], 0);
            if not DeleteFile(PChar(L[K])) then raise EVBSError.Create(VBE_PERMISSION_DENIED);
          end;
        finally
          L.Free;
        end;
      end;
    12:
      begin
        P := AbsPath(VToStr(Args[0]));
        if not DirectoryExists(P) then raise EVBSError.Create(VBE_PATH_NOT_FOUND);
        DeleteFolderTree(P);
      end;
    13, 14:
      begin
        L := CollectFiles(VToStr(Args[0]));
        try
          if L.Count = 0 then raise EVBSError.Create(VBE_FILE_NOT_FOUND);
          Dest := StringReplace(VToStr(Args[1]), '/', '\', [rfReplaceAll]);
          Overwrite := VToBool(ArgOr(Args, 2, True));
          for K := 0 to L.Count - 1 do
          begin
            P2 := Dest;
            if (Dest <> '') and ((Dest[Length(Dest)] = '\') or DirectoryExists(Dest)) then
              P2 := IncludeTrailingPathDelimiter(Dest) + ExtractFileName(L[K]);
            if IndexText(Name, ['COPYFILE']) = 0 then
            begin
              if not CopyFile(PChar(L[K]), PChar(P2), not Overwrite) then
                raise EVBSError.Create(VBE_PERMISSION_DENIED);
            end
            else if not MoveFile(PChar(L[K]), PChar(P2)) then
              raise EVBSError.Create(VBE_PERMISSION_DENIED);
          end;
        finally
          L.Free;
        end;
      end;
    15, 16:
      begin
        P := AbsPath(VToStr(Args[0]));
        if not DirectoryExists(P) then raise EVBSError.Create(VBE_PATH_NOT_FOUND);
        Dest := AbsPath(VToStr(Args[1]));
        if IndexText(Name, ['COPYFOLDER']) = 0 then
          CopyFolderTree(P, Dest, VToBool(ArgOr(Args, 2, True)))
        else
        begin
          CopyFolderTree(P, Dest, True);
          DeleteFolderTree(P);
        end;
      end;
    17:
      begin
        P := AbsPath(VToStr(Args[0]));
        if not FileExists(P) then RaiseFileError(P, VBE_FILE_NOT_FOUND);
        Result := ToDisp(TVBSFileSystemItem.Create(P, False));
      end;
    18:
      begin
        P := AbsPath(VToStr(Args[0]));
        if not DirectoryExists(P) then raise EVBSError.Create(VBE_PATH_NOT_FOUND);
        Result := ToDisp(TVBSFileSystemItem.Create(P, True));
      end;
    19:
      begin
        P := VToStr(Args[0]);
        if P = '' then raise EVBSError.Create(VBE_ILLEGAL_CALL);
        Result := ToDisp(TVBSDrive.Create(UpCase(P[1])));
      end;
    20:
      begin
        FillChar(Buf, SizeOf(Buf), 0);
        case VToLong(Args[0]) of
          0: GetWindowsDirectory(Buf, MAX_PATH);
          1: GetSystemDirectory(Buf, MAX_PATH);
          2: GetTempPath(MAX_PATH, Buf);
        else
          raise EVBSError.Create(VBE_ILLEGAL_CALL);
        end;
        P := StripSlash(string(Buf));
        Result := ToDisp(TVBSFileSystemItem.Create(P, True));
      end;
    21:
      begin
        CreateGUID(G);
        Result := 'rad' + Copy(IntToHex(G.D1, 8), 3, 5) + '.tmp';
      end;
    22:
      begin
        P := AbsPath(VToStr(Args[0]));
        if (not VToBool(ArgOr(Args, 1, True))) and FileExists(P) then
          raise EVBSError.Create(VBE_FILE_EXISTS);
        if VToBool(ArgOr(Args, 2, False)) then K := -1 else K := 0;
        Result := ToDisp(TVBSTextStream.CreateWrite(P, False, K));
      end;
    23:
      begin
        P := AbsPath(VToStr(Args[0]));
        K := VToLong(ArgOr(Args, 3, 0));
        case VToLong(ArgOr(Args, 1, 1)) of
          1: Result := ToDisp(TVBSTextStream.CreateRead(P, K));
          2, 8:
            begin
              if (not FileExists(P)) and (not VToBool(ArgOr(Args, 2, False))) then
                RaiseFileError(P, VBE_FILE_NOT_FOUND);
              Result := ToDisp(TVBSTextStream.CreateWrite(P, VToLong(ArgOr(Args, 1, 1)) = 8, K));
            end;
        else
          raise EVBSError.Create(VBE_ILLEGAL_CALL);
        end;
      end;
    24:
      begin
        Coll := TVBSCollection.Create('IDriveCollection');
        Result := ToDisp(Coll);
        Bits := GetLogicalDrives;
        for K := 0 to 25 do
          if ((Bits shr K) and 1) = 1 then
            Coll.Add(ToDisp(TVBSDrive.Create(Char(Ord('A') + K))), Char(Ord('A') + K) + ':');
      end;
    25:
      begin
        // handled by WScript.StdOut etc.; FSO.GetStandardStream needs the interpreter
        raise EVBSError.Create(VBE_NOT_SUPPORTED);
      end;
    26: Result := '';
  else
    MemberNotFound(Name);
  end;
end;

{ ===== TVBSWScript ===== }

constructor TVBSWScript.Create(AInterp: TVBSInterp);
begin
  inherited Create;
  FInterp := AInterp;
  FStdIn := TVBSTextStream.CreateConsole(AInterp, 0);
  FStdOut := TVBSTextStream.CreateConsole(AInterp, 1);
  FStdErr := TVBSTextStream.CreateConsole(AInterp, 2);
end;

function TVBSWScript.GetTypeName: string;
begin
  Result := 'IWSHScriptHost';
end;

function TVBSWScript.CallMember(const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
var
  S: string;
  K, Left, Chunk: Integer;
  Coll: TVBSCollection;
begin
  VarClear(Result);
  case IndexText(Name, ['ECHO', 'SLEEP', 'QUIT', 'SCRIPTNAME', 'SCRIPTFULLNAME', 'ARGUMENTS',
    'CREATEOBJECT', 'GETOBJECT', 'STDOUT', 'STDERR', 'STDIN', 'VERSION', 'NAME', 'FULLNAME',
    'PATH', 'INTERACTIVE', 'BUILDVERSION']) of
    0:
      begin
        S := '';
        for K := 0 to High(Args) do
        begin
          if K > 0 then S := S + ' ';
          S := S + VToStr(Args[K]);
        end;
        FInterp.Echo(S + #13#10);
      end;
    1:
      begin
        Left := VToLong(Args[0]);
        while Left > 0 do
        begin
          Chunk := Min(Left, 25);
          Sleep(Chunk);
          Dec(Left, Chunk);
          FInterp.CheckTimeout;
        end;
      end;
    2:
      begin
        if Length(Args) > 0 then K := VToLong(Args[0]) else K := 0;
        raise EVBSQuit.Create(K);
      end;
    3, 4: Result := FInterp.ScriptName;
    5:
      begin
        Coll := TVBSCollection.Create('IWshArguments');
        Result := ToDisp(Coll);
        if FInterp.Arguments <> nil then
          for K := 0 to FInterp.Arguments.Count - 1 do
            Coll.Add(FInterp.Arguments[K]);
      end;
    6: Result := FInterp.CreateObject(VToStr(Args[0]));
    7: Result := FInterp.CreateObject(VToStr(ArgOr(Args, 1, '')));
    8: Result := FStdOut;
    9: Result := FStdErr;
    10: Result := FStdIn;
    11: Result := '5.8';
    12: Result := 'VBS Engine';
    13, 14: Result := ParamStr(0);
    15: Result := True;
    16: Result := 16384;
  else
    MemberNotFound(Name);
  end;
end;

{ ===== registration ===== }

function MakeDictionary: IDispatch;
begin
  Result := TVBSDictionary.Create;
end;

function MakeRegExp: IDispatch;
begin
  Result := TVBSRegExp.Create;
end;

function MakeFSO: IDispatch;
begin
  Result := TVBSFileSystemObject.Create;
end;

procedure RegisterObjects;
begin
  RegisterProgId('Scripting.Dictionary', MakeDictionary, True);
  RegisterProgId('Scripting.FileSystemObject', MakeFSO, False);
  RegisterProgId('VBScript.RegExp', MakeRegExp, True);
end;

initialization
  RegisterObjects;

end.
