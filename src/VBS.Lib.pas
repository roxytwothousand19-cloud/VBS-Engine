unit VBS.Lib;

{ VBS-Engine - built-in VBScript functions and constants. }

{$I VBS.inc}

interface

uses
  {$IFDEF FPC}
  SysUtils, Classes, Variants, Math, DateUtils, StrUtils, Windows, ComObj, ActiveX,
  {$ELSE}
  System.SysUtils, System.Classes, System.Variants, System.Math, System.DateUtils,
  System.StrUtils, Winapi.Windows, System.Win.ComObj, Winapi.ActiveX,
  {$ENDIF}
  VBS.Core, VBS.Interp;

procedure RegisterLibrary;

implementation

var
  LastRnd: Double = 0.5;

function ArgOr(const A: array of Variant; N: Integer; const Def: Variant): Variant;
begin
  if (N <= High(A)) and not VIsEmpty(A[N]) then
    Result := A[N]
  else
    Result := Def;
end;

function FloorD(D: Double): Double;
begin
  Result := Int(D);
  if (D < 0) and (Result <> D) then
    Result := Result - 1;
end;

function MkSingle(D: Double): Variant;
var
  S: Single;
begin
  S := D;
  Result := S;
end;

function IsInt(const V: Variant): Boolean;
begin
  case VBase(V) of
    varSmallint, varInteger, varByte, varShortInt, varWord, varLongWord, varInt64, varUInt64:
      Result := not VIsArray(V);
  else
    Result := False;
  end;
end;

procedure BadCall;
begin
  raise EVBSError.Create(VBE_ILLEGAL_CALL);
end;

{ ===== conversion ===== }

function biCStr(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := VToStr(A[0]);
end;

function biCInt(I: TVBSInterp; const A: array of Variant): Variant;
var
  N: Int64;
begin
  N := VToInt64(A[0]);
  if (N < -32768) or (N > 32767) then
    raise EVBSError.Create(VBE_OVERFLOW);
  Result := SmallInt(N);
end;

function biCLng(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := VToLong(A[0]);
end;

function biCByte(I: TVBSInterp; const A: array of Variant): Variant;
var
  N: Int64;
begin
  N := VToInt64(A[0]);
  if (N < 0) or (N > 255) then
    raise EVBSError.Create(VBE_OVERFLOW);
  Result := Byte(N);
end;

function biCDbl(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := VToDouble(A[0]);
end;

function biCSng(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := MkSingle(VToDouble(A[0]));
end;

function biCCur(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := Currency(VToDouble(A[0]));
end;

function biCBool(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := VToBool(A[0]);
end;

function biCDate(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := VarFromDateTime(VToDate(A[0]));
end;

function biInt(I: TVBSInterp; const A: array of Variant): Variant;
var
  V: Variant;
begin
  V := VDeref(A[0]);
  if VIsNull(V) then Exit(Null);
  if IsInt(V) then Exit(V);
  Result := FloorD(VToDouble(V));
end;

function biFix(I: TVBSInterp; const A: array of Variant): Variant;
var
  V: Variant;
begin
  V := VDeref(A[0]);
  if VIsNull(V) then Exit(Null);
  if IsInt(V) then Exit(V);
  Result := Int(VToDouble(V));
end;

function biAbs(I: TVBSInterp; const A: array of Variant): Variant;
var
  V: Variant;
begin
  V := VDeref(A[0]);
  if VIsNull(V) then Exit(Null);
  if IsInt(V) then
    Result := VMakeInt(Abs(Int64(V)), VBase(V) in [varSmallint, varByte])
  else
    Result := Abs(VToDouble(V));
end;

function biSgn(I: TVBSInterp; const A: array of Variant): Variant;
var
  D: Double;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  D := VToDouble(A[0]);
  if D > 0 then Result := SmallInt(1)
  else if D < 0 then Result := SmallInt(-1)
  else Result := SmallInt(0);
end;

function biSqr(I: TVBSInterp; const A: array of Variant): Variant;
var
  D: Double;
begin
  D := VToDouble(A[0]);
  if D < 0 then BadCall;
  Result := Sqrt(D);
end;

function biLog(I: TVBSInterp; const A: array of Variant): Variant;
var
  D: Double;
begin
  D := VToDouble(A[0]);
  if D <= 0 then BadCall;
  Result := Ln(D);
end;

function biExp(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := Exp(VToDouble(A[0]));
end;

function biSin(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := Sin(VToDouble(A[0]));
end;

function biCos(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := Cos(VToDouble(A[0]));
end;

function biTan(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := Tan(VToDouble(A[0]));
end;

function biAtn(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := ArcTan(VToDouble(A[0]));
end;

function biRnd(I: TVBSInterp; const A: array of Variant): Variant;
var
  D: Double;
begin
  if Length(A) > 0 then
  begin
    D := VToDouble(A[0]);
    if D < 0 then
    begin
      RandSeed := Trunc(Abs(D) * 1000003) and $7FFFFFFF;
      LastRnd := Random;
    end
    else if D = 0 then
      Exit(MkSingle(LastRnd))
    else
      LastRnd := Random;
  end
  else
    LastRnd := Random;
  Result := MkSingle(LastRnd);
end;

function biRandomize(I: TVBSInterp; const A: array of Variant): Variant;
begin
  if Length(A) > 0 then
    RandSeed := VToLong(A[0])
  else
    Randomize;
  VarClear(Result);
end;

function biRound(I: TVBSInterp; const A: array of Variant): Variant;
var
  D, P: Double;
  N: Integer;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  D := VToDouble(A[0]);
  N := 0;
  if Length(A) > 1 then
    N := VToLong(A[1]);
  if (N < 0) or (N > 14) then BadCall;
  if N = 0 then
    Exit(I2D(VRoundEven(D)));
  P := Power(10, N);
  Result := VRoundEven(D * P) / P;
end;

function biHex(I: TVBSInterp; const A: array of Variant): Variant;
var
  N: Int64;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  N := VToInt64(A[0]);
  if N < 0 then N := N and $FFFFFFFF;
  Result := IntToHex(N, 1);
end;

function biOct(I: TVBSInterp; const A: array of Variant): Variant;
var
  N: Int64;
  S: string;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  N := VToInt64(A[0]);
  if N < 0 then N := N and $FFFFFFFF;
  S := '';
  if N = 0 then S := '0';
  while N > 0 do
  begin
    S := Char(Ord('0') + (N and 7)) + S;
    N := N shr 3;
  end;
  Result := S;
end;

{ ===== strings ===== }

function biLen(I: TVBSInterp; const A: array of Variant): Variant;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  Result := Length(VToStr(A[0]));
end;

function biLenB(I: TVBSInterp; const A: array of Variant): Variant;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  Result := Length(VToStr(A[0])) * 2;
end;

function biLeft(I: TVBSInterp; const A: array of Variant): Variant;
var
  N: Integer;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  N := VToLong(A[1]);
  if N < 0 then BadCall;
  Result := Copy(VToStr(A[0]), 1, N);
end;

function biRight(I: TVBSInterp; const A: array of Variant): Variant;
var
  N: Integer;
  S: string;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  N := VToLong(A[1]);
  if N < 0 then BadCall;
  S := VToStr(A[0]);
  if N >= Length(S) then
    Result := S
  else
    Result := Copy(S, Length(S) - N + 1, N);
end;

function biMid(I: TVBSInterp; const A: array of Variant): Variant;
var
  S: string;
  Start, Len: Integer;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  S := VToStr(A[0]);
  Start := VToLong(A[1]);
  if Start < 1 then BadCall;
  if (Length(A) > 2) and not VIsEmpty(A[2]) then
  begin
    Len := VToLong(A[2]);
    if Len < 0 then BadCall;
  end
  else
    Len := MaxInt;
  Result := Copy(S, Start, Len);
end;

function biLTrim(I: TVBSInterp; const A: array of Variant): Variant;
var
  S: string;
  P: Integer;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  S := VToStr(A[0]);
  P := 1;
  while (P <= Length(S)) and (S[P] = ' ') do Inc(P);
  Result := Copy(S, P, MaxInt);
end;

function biRTrim(I: TVBSInterp; const A: array of Variant): Variant;
var
  S: string;
  P: Integer;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  S := VToStr(A[0]);
  P := Length(S);
  while (P >= 1) and (S[P] = ' ') do Dec(P);
  Result := Copy(S, 1, P);
end;

function biTrim(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := biRTrim(I, [biLTrim(I, A)]);
end;

function biUCase(I: TVBSInterp; const A: array of Variant): Variant;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  Result := UpperCase(VToStr(A[0]));
end;

function biLCase(I: TVBSInterp; const A: array of Variant): Variant;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  Result := LowerCase(VToStr(A[0]));
end;

function biSpace(I: TVBSInterp; const A: array of Variant): Variant;
var
  N: Integer;
begin
  N := VToLong(A[0]);
  if N < 0 then BadCall;
  Result := StringOfChar(' ', N);
end;

function biString(I: TVBSInterp; const A: array of Variant): Variant;
var
  N: Integer;
  S: string;
  C: Char;
begin
  N := VToLong(A[0]);
  if N < 0 then BadCall;
  if VIsString(A[1]) then
  begin
    S := VToStr(A[1]);
    if S = '' then BadCall;
    C := S[1];
  end
  else
    C := Char(VToLong(A[1]) and $FFFF);
  Result := StringOfChar(C, N);
end;

function biStrReverse(I: TVBSInterp; const A: array of Variant): Variant;
var
  S, R: string;
  K: Integer;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  S := VToStr(A[0]);
  SetLength(R, Length(S));
  for K := 1 to Length(S) do
    R[K] := S[Length(S) - K + 1];
  Result := R;
end;

function biStrComp(I: TVBSInterp; const A: array of Variant): Variant;
var
  Mode, C: Integer;
begin
  if VIsNull(VDeref(A[0])) or VIsNull(VDeref(A[1])) then Exit(Null);
  Mode := VToLong(ArgOr(A, 2, 0));
  if Mode = 1 then
    C := CompareText(VToStr(A[0]), VToStr(A[1]))
  else
    C := CompareStr(VToStr(A[0]), VToStr(A[1]));
  if C < 0 then Result := SmallInt(-1)
  else if C > 0 then Result := SmallInt(1)
  else Result := SmallInt(0);
end;

function FindText(const Hay, Needle: string; Start: Integer; TextMode: Boolean): Integer;
begin
  if TextMode then
    Result := PosEx(UpperCase(Needle), UpperCase(Hay), Start)
  else
    Result := PosEx(Needle, Hay, Start);
end;

function biInStr(I: TVBSInterp; const A: array of Variant): Variant;
var
  Start, Base, Mode: Integer;
  S1, S2: string;
begin
  Base := 0;
  Start := 1;
  if (Length(A) = 4) or ((Length(A) = 3) and VIsNumericType(A[0])) then
  begin
    Start := VToLong(A[0]);
    Base := 1;
  end;
  if (Length(A) - Base) < 2 then
    raise EVBSError.Create(VBE_WRONG_ARGS);
  if Start < 1 then BadCall;
  if VIsNull(VDeref(A[Base])) or VIsNull(VDeref(A[Base + 1])) then Exit(Null);
  S1 := VToStr(A[Base]);
  S2 := VToStr(A[Base + 1]);
  Mode := 0;
  if Length(A) - Base > 2 then
    Mode := VToLong(A[Base + 2]);
  if Start > Length(S1) then Exit(SmallInt(0));
  if S2 = '' then Exit(Start);
  Result := FindText(S1, S2, Start, Mode = 1);
end;

function biInStrRev(I: TVBSInterp; const A: array of Variant): Variant;
var
  S1, S2: string;
  Start, Mode, P, Last: Integer;
begin
  if VIsNull(VDeref(A[0])) or VIsNull(VDeref(A[1])) then Exit(Null);
  S1 := VToStr(A[0]);
  S2 := VToStr(A[1]);
  Start := VToLong(ArgOr(A, 2, -1));
  Mode := VToLong(ArgOr(A, 3, 0));
  if Start = -1 then Start := Length(S1);
  if (Start < 1) then BadCall;
  if S2 = '' then Exit(Start);
  Last := 0;
  P := FindText(S1, S2, 1, Mode = 1);
  while (P > 0) and (P + Length(S2) - 1 <= Start) do
  begin
    Last := P;
    P := FindText(S1, S2, P + 1, Mode = 1);
  end;
  Result := Last;
end;

function biReplace(I: TVBSInterp; const A: array of Variant): Variant;
var
  S, Find, Repl, Res: string;
  Start, Count, Mode, P, N, Prev: Integer;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  S := VToStr(A[0]);
  Find := VToStr(A[1]);
  Repl := VToStr(A[2]);
  Start := VToLong(ArgOr(A, 3, 1));
  Count := VToLong(ArgOr(A, 4, -1));
  Mode := VToLong(ArgOr(A, 5, 0));
  if Start < 1 then BadCall;
  if Start > Length(S) then Exit('');
  S := Copy(S, Start, MaxInt);
  if (Find = '') or (Count = 0) then Exit(S);
  Res := '';
  Prev := 1;
  N := 0;
  P := FindText(S, Find, 1, Mode = 1);
  while P > 0 do
  begin
    Res := Res + Copy(S, Prev, P - Prev) + Repl;
    Prev := P + Length(Find);
    Inc(N);
    if (Count > 0) and (N >= Count) then Break;
    P := FindText(S, Find, Prev, Mode = 1);
  end;
  Result := Res + Copy(S, Prev, MaxInt);
end;

function biAsc(I: TVBSInterp; const A: array of Variant): Variant;
var
  S: string;
begin
  S := VToStr(A[0]);
  if S = '' then BadCall;
  Result := Integer(Ord(S[1]));
end;

function biChr(I: TVBSInterp; const A: array of Variant): Variant;
var
  N: Integer;
begin
  N := VToLong(A[0]);
  if (N < 0) or (N > 255) then BadCall;
  Result := string(Char(N));
end;

function biChrW(I: TVBSInterp; const A: array of Variant): Variant;
var
  N: Integer;
begin
  N := VToLong(A[0]);
  if N < 0 then N := N + 65536;
  if (N < 0) or (N > 65535) then BadCall;
  Result := string(WideChar(N));
end;

function biSplit(I: TVBSInterp; const A: array of Variant): Variant;
var
  S, D: string;
  Limit, Mode, P, Prev, N: Integer;
  L: TVarArr;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  S := VToStr(A[0]);
  D := ' ';
  if (Length(A) > 1) then D := VToStr(A[1]);
  Limit := VToLong(ArgOr(A, 2, -1));
  Mode := VToLong(ArgOr(A, 3, 0));
  SetLength(L, 0);
  if S = '' then
    Exit(VArrayFromList(L));
  N := 0;
  if D = '' then
  begin
    SetLength(L, 1);
    L[0] := S;
    Exit(VArrayFromList(L));
  end;
  Prev := 1;
  P := FindText(S, D, 1, Mode = 1);
  while (P > 0) and ((Limit < 0) or (N < Limit - 1)) do
  begin
    SetLength(L, N + 1);
    L[N] := Copy(S, Prev, P - Prev);
    Inc(N);
    Prev := P + Length(D);
    P := FindText(S, D, Prev, Mode = 1);
  end;
  SetLength(L, N + 1);
  L[N] := Copy(S, Prev, MaxInt);
  Result := VArrayFromList(L);
end;

function biJoin(I: TVBSInterp; const A: array of Variant): Variant;
var
  Items: TArray<Variant>;
  D, R: string;
  K: Integer;
begin
  if not VIsArray(A[0]) then
    raise EVBSError.Create(VBE_TYPE_MISMATCH);
  D := ' ';
  if Length(A) > 1 then D := VToStr(A[1]);
  Items := VArrayToList(A[0]);
  R := '';
  for K := 0 to High(Items) do
  begin
    if K > 0 then R := R + D;
    R := R + VToStr(Items[K]);
  end;
  Result := R;
end;

function biFilter(I: TVBSInterp; const A: array of Variant): Variant;
var
  Items: TArray<Variant>;
  L: TVarArr;
  K, N, Mode: Integer;
  Match: string;
  Inc_, Hit: Boolean;
begin
  if not VIsArray(A[0]) then
    raise EVBSError.Create(VBE_TYPE_MISMATCH);
  Match := VToStr(A[1]);
  Inc_ := VToBool(ArgOr(A, 2, True));
  Mode := VToLong(ArgOr(A, 3, 0));
  Items := VArrayToList(A[0]);
  N := 0;
  for K := 0 to High(Items) do
  begin
    Hit := FindText(VToStr(Items[K]), Match, 1, Mode = 1) > 0;
    if Hit = Inc_ then
    begin
      SetLength(L, N + 1);
      L[N] := Items[K];
      Inc(N);
    end;
  end;
  Result := VArrayFromList(L);
end;

{ ===== formatting ===== }

function FormatNum(D: Double; Digits: Integer; LeadZero, Parens, Group: Integer): string;
var
  Fmt: string;
  Neg: Boolean;
begin
  if Digits < 0 then Digits := 2;
  if Group <> 0 then Fmt := '#,##0' else Fmt := '0';
  if Digits > 0 then Fmt := Fmt + '.' + StringOfChar('0', Digits);
  Neg := D < 0;
  if Neg and (Parens = -1) then D := -D;
  Result := FormatFloat(Fmt, D, VFS);
  if (LeadZero = 0) and (Abs(D) < 1) and (Digits > 0) then
  begin
    if Copy(Result, 1, 1) = '0' then Delete(Result, 1, 1);
    if Copy(Result, 1, 2) = '-0' then Delete(Result, 2, 1);
  end;
  if Neg and (Parens = -1) then Result := '(' + Result + ')';
end;

function biFormatNumber(I: TVBSInterp; const A: array of Variant): Variant;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  Result := FormatNum(VToDouble(A[0]), VToLong(ArgOr(A, 1, -1)), VToLong(ArgOr(A, 2, -2)) + 0,
    VToLong(ArgOr(A, 3, 0)), VToLong(ArgOr(A, 4, -1)));
end;

function biFormatPercent(I: TVBSInterp; const A: array of Variant): Variant;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  Result := FormatNum(VToDouble(A[0]) * 100, VToLong(ArgOr(A, 1, -1)), VToLong(ArgOr(A, 2, -2)) + 0,
    VToLong(ArgOr(A, 3, 0)), VToLong(ArgOr(A, 4, -1))) + '%';
end;

function biFormatCurrency(I: TVBSInterp; const A: array of Variant): Variant;
var
  Dg: Integer;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  Dg := VToLong(ArgOr(A, 1, -1));
  if Dg < 0 then Dg := VFS.CurrencyDecimals;
  Result := CurrToStrF(Currency(VToDouble(A[0])), ffCurrency, Dg, VFS);
end;

function biFormatDateTime(I: TVBSInterp; const A: array of Variant): Variant;
var
  D: TDateTime;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  D := VToDate(A[0]);
  case VToLong(ArgOr(A, 1, 0)) of
    0: Result := VDateToStr(D);
    1: Result := FormatDateTime(VFS.LongDateFormat, D, VFS);
    2: Result := FormatDateTime(VFS.ShortDateFormat, D, VFS);
    3: Result := FormatDateTime(VFS.LongTimeFormat, D, VFS);
    4: Result := FormatDateTime('hh:nn', D, VFS);
  else
    BadCall;
  end;
end;

{ ===== dates ===== }

function biNow(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := VarFromDateTime(Now);
end;

function biDate(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := VarFromDateTime(Trunc(Now));
end;

function biTime(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := VarFromDateTime(Frac(Now));
end;

function biTimer(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := MkSingle(Frac(Now) * 86400);
end;

function biYear(I: TVBSInterp; const A: array of Variant): Variant;
var
  Y, M, D: Word;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  DecodeDate(VToDate(A[0]), Y, M, D);
  Result := SmallInt(Y);
end;

function biMonth(I: TVBSInterp; const A: array of Variant): Variant;
var
  Y, M, D: Word;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  DecodeDate(VToDate(A[0]), Y, M, D);
  Result := SmallInt(M);
end;

function biDay(I: TVBSInterp; const A: array of Variant): Variant;
var
  Y, M, D: Word;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  DecodeDate(VToDate(A[0]), Y, M, D);
  Result := SmallInt(D);
end;

function biHour(I: TVBSInterp; const A: array of Variant): Variant;
var
  H, N, S, MS: Word;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  DecodeTime(VToDate(A[0]), H, N, S, MS);
  Result := SmallInt(H);
end;

function biMinute(I: TVBSInterp; const A: array of Variant): Variant;
var
  H, N, S, MS: Word;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  DecodeTime(VToDate(A[0]), H, N, S, MS);
  Result := SmallInt(N);
end;

function biSecond(I: TVBSInterp; const A: array of Variant): Variant;
var
  H, N, S, MS: Word;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  DecodeTime(VToDate(A[0]), H, N, S, MS);
  Result := SmallInt(S);
end;

function biWeekday(I: TVBSInterp; const A: array of Variant): Variant;
var
  First, W: Integer;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  First := VToLong(ArgOr(A, 1, 1));
  if First = 0 then First := 1;
  W := DayOfWeek(VToDate(A[0]));
  Result := SmallInt(((W - First + 7) mod 7) + 1);
end;

function biWeekdayName(I: TVBSInterp; const A: array of Variant): Variant;
var
  N, First, Idx: Integer;
begin
  N := VToLong(A[0]);
  if (N < 1) or (N > 7) then BadCall;
  First := VToLong(ArgOr(A, 2, 1));
  if First = 0 then First := 1;
  Idx := ((N - 1 + First - 1) mod 7) + 1;
  if VToBool(ArgOr(A, 1, False)) then
    Result := VFS.ShortDayNames[Idx]
  else
    Result := VFS.LongDayNames[Idx];
end;

function biMonthName(I: TVBSInterp; const A: array of Variant): Variant;
var
  N: Integer;
begin
  N := VToLong(A[0]);
  if (N < 1) or (N > 12) then BadCall;
  if VToBool(ArgOr(A, 1, False)) then
    Result := VFS.ShortMonthNames[N]
  else
    Result := VFS.LongMonthNames[N];
end;

function biDateSerial(I: TVBSInterp; const A: array of Variant): Variant;
var
  Y, M, D, Tot: Integer;
begin
  Y := VToLong(A[0]);
  M := VToLong(A[1]);
  D := VToLong(A[2]);
  if (Y >= 0) and (Y < 30) then Y := Y + 2000
  else if (Y >= 30) and (Y < 100) then Y := Y + 1900;
  Tot := Y * 12 + (M - 1);
  Y := Tot div 12;
  M := Tot mod 12 + 1;
  if (Y < 100) or (Y > 9999) then BadCall;
  Result := VarFromDateTime(EncodeDate(Y, M, 1) + (D - 1));
end;

function biTimeSerial(I: TVBSInterp; const A: array of Variant): Variant;
var
  Secs: Int64;
begin
  Secs := Int64(VToLong(A[0])) * 3600 + Int64(VToLong(A[1])) * 60 + VToLong(A[2]);
  Result := VarFromDateTime(Secs / 86400);
end;

function biDateValue(I: TVBSInterp; const A: array of Variant): Variant;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  Result := VarFromDateTime(Trunc(VToDate(A[0])));
end;

function biTimeValue(I: TVBSInterp; const A: array of Variant): Variant;
begin
  if VIsNull(VDeref(A[0])) then Exit(Null);
  Result := VarFromDateTime(Frac(VToDate(A[0])));
end;

function biIsDate(I: TVBSInterp; const A: array of Variant): Variant;
var
  D: TDateTime;
  V: Variant;
begin
  V := VDeref(A[0]);
  if VIsArray(V) then Exit(False);
  if VBase(V) = varDate then Exit(True);
  if VIsString(V) then Exit(VParseDate(VToStr(V), D));
  Result := False;
end;

function biDateAdd(I: TVBSInterp; const A: array of Variant): Variant;
var
  Iv: string;
  N: Integer;
  D: TDateTime;
begin
  if VIsNull(VDeref(A[2])) then Exit(Null);
  Iv := LowerCase(VToStr(A[0]));
  N := VToLong(A[1]);
  D := VToDate(A[2]);
  if Iv = 'yyyy' then D := IncMonth(D, N * 12)
  else if Iv = 'q' then D := IncMonth(D, N * 3)
  else if Iv = 'm' then D := IncMonth(D, N)
  else if (Iv = 'y') or (Iv = 'd') or (Iv = 'w') then D := D + N
  else if Iv = 'ww' then D := D + N * 7
  else if Iv = 'h' then D := D + N / 24
  else if Iv = 'n' then D := D + N / 1440
  else if Iv = 's' then D := D + N / 86400
  else BadCall;
  Result := VarFromDateTime(D);
end;

function WeekStart(D: TDateTime): Int64;
begin
  Result := Trunc(D) - (DayOfWeek(D) - 1);
end;

function biDateDiff(I: TVBSInterp; const A: array of Variant): Variant;
var
  Iv: string;
  D1, D2: TDateTime;
  Y1, M1, DD1, Y2, M2, DD2: Word;
begin
  if VIsNull(VDeref(A[1])) or VIsNull(VDeref(A[2])) then Exit(Null);
  Iv := LowerCase(VToStr(A[0]));
  D1 := VToDate(A[1]);
  D2 := VToDate(A[2]);
  DecodeDate(D1, Y1, M1, DD1);
  DecodeDate(D2, Y2, M2, DD2);
  if Iv = 'yyyy' then Result := Integer(Y2) - Integer(Y1)
  else if Iv = 'q' then Result := (Integer(Y2) * 4 + (M2 - 1) div 3) - (Integer(Y1) * 4 + (M1 - 1) div 3)
  else if Iv = 'm' then Result := (Integer(Y2) * 12 + M2) - (Integer(Y1) * 12 + M1)
  else if (Iv = 'y') or (Iv = 'd') then Result := Integer(Trunc(D2) - Trunc(D1))
  else if Iv = 'w' then Result := Integer((Trunc(D2) - Trunc(D1)) div 7)
  else if Iv = 'ww' then Result := Integer((WeekStart(D2) - WeekStart(D1)) div 7)
  else if Iv = 'h' then Result := Integer(Trunc(FloorD(D2 * 24 + 1E-9)) - Trunc(FloorD(D1 * 24 + 1E-9)))
  else if Iv = 'n' then Result := Integer(Trunc(FloorD(D2 * 1440 + 1E-9)) - Trunc(FloorD(D1 * 1440 + 1E-9)))
  else if Iv = 's' then Result := Integer(Round(D2 * 86400) - Round(D1 * 86400))
  else BadCall;
end;

function biDatePart(I: TVBSInterp; const A: array of Variant): Variant;
var
  Iv: string;
  D: TDateTime;
  Y, M, DD, H, N, S, MS: Word;
  Jan1: TDateTime;
begin
  if VIsNull(VDeref(A[1])) then Exit(Null);
  Iv := LowerCase(VToStr(A[0]));
  D := VToDate(A[1]);
  DecodeDate(D, Y, M, DD);
  DecodeTime(D, H, N, S, MS);
  Jan1 := EncodeDate(Y, 1, 1);
  if Iv = 'yyyy' then Result := Integer(Y)
  else if Iv = 'q' then Result := Integer((M - 1) div 3 + 1)
  else if Iv = 'm' then Result := Integer(M)
  else if Iv = 'y' then Result := Integer(Trunc(D) - Trunc(Jan1) + 1)
  else if Iv = 'd' then Result := Integer(DD)
  else if Iv = 'w' then Result := Integer(DayOfWeek(D))
  else if Iv = 'ww' then Result := Integer((Trunc(D) - Trunc(Jan1) + DayOfWeek(Jan1) - 1) div 7 + 1)
  else if Iv = 'h' then Result := Integer(H)
  else if Iv = 'n' then Result := Integer(N)
  else if Iv = 's' then Result := Integer(S)
  else BadCall;
end;

{ ===== arrays and types ===== }

function biArray(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := VArrayFromList(A);
end;

function biUBound(I: TVBSInterp; const A: array of Variant): Variant;
var
  Dim: Integer;
begin
  if not VIsArray(A[0]) then
    raise EVBSError.Create(VBE_TYPE_MISMATCH);
  Dim := VToLong(ArgOr(A, 1, 1));
  if (Dim < 1) or (Dim > VArrayDims(A[0])) then
    raise EVBSError.Create(VBE_SUBSCRIPT);
  Result := VArrayHigh(A[0], Dim);
end;

function biLBound(I: TVBSInterp; const A: array of Variant): Variant;
var
  Dim: Integer;
begin
  if not VIsArray(A[0]) then
    raise EVBSError.Create(VBE_TYPE_MISMATCH);
  Dim := VToLong(ArgOr(A, 1, 1));
  if (Dim < 1) or (Dim > VArrayDims(A[0])) then
    raise EVBSError.Create(VBE_SUBSCRIPT);
  Result := VArrayLow(A[0], Dim);
end;

function biIsArray(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := VIsArray(A[0]);
end;

function biIsEmpty(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := VIsEmpty(A[0]) and not VIsArray(A[0]);
end;

function biIsNull(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := VIsNull(A[0]) and not VIsArray(A[0]);
end;

function biIsNumeric(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := VIsNumericValue(A[0]);
end;

function biIsObject(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := VIsObject(A[0]);
end;

function biTypeName(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := VTypeName(A[0]);
end;

function biVarType(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := VVarType(A[0]);
end;

{ ===== environment ===== }

function biCreateObject(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := I.CreateObject(VToStr(A[0]));
end;

function biGetObject(I: TVBSInterp; const A: array of Variant): Variant;
var
  Path, Cls: string;
  {$IFNDEF FPC}
  Obj: IDispatch;
  {$ENDIF}
begin
  if I.UseSafeSubset then
    raise EVBSError.Create(VBE_CANT_CREATE_OBJ);
  Path := '';
  Cls := '';
  if Length(A) > 0 then Path := VToStr(A[0]);
  if Length(A) > 1 then Cls := VToStr(A[1]);
  try
    if Path = '' then
      Result := GetActiveOleObject(Cls)
    else
    begin
      {$IFNDEF FPC}
      if CoGetObject(PWideChar(WideString(Path)), nil, IDispatch, Obj) <> S_OK then
        raise EVBSError.Create(432);
      Result := Obj;
      {$ELSE}
      raise EVBSError.Create(432);
      {$ENDIF}
    end;
  except
    on E: EOleSysError do
      raise EVBSError.Create(432);
  end;
end;

function biEval(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := I.EvalSource(VToStr(A[0]));
end;

function biExecute(I: TVBSInterp; const A: array of Variant): Variant;
begin
  I.ExecSource(VToStr(A[0]), False);
  VarClear(Result);
end;

function biExecuteGlobal(I: TVBSInterp; const A: array of Variant): Variant;
begin
  I.ExecSource(VToStr(A[0]), True);
  VarClear(Result);
end;

function biMsgBox(I: TVBSInterp; const A: array of Variant): Variant;
var
  Prompt, Title: string;
  Buttons: Integer;
begin
  Prompt := VToStr(A[0]);
  Buttons := VToLong(ArgOr(A, 1, 0));
  Title := I.ScriptName;
  if (Length(A) > 2) then Title := VToStr(A[2]);
  if Assigned(I.OnMsgBox) then
    Exit(I.OnMsgBox(Prompt, Buttons, Title));
  if I.AllowUI then
    Exit(MessageBoxW(0, PWideChar(WideString(Prompt)), PWideChar(WideString(Title)), Buttons or MB_SETFOREGROUND));
  raise EVBSError.Create(VBE_PERMISSION_DENIED);
end;

function biInputBox(I: TVBSInterp; const A: array of Variant): Variant;
var
  Prompt, Title, Def: string;
  Cancelled: Boolean;
begin
  Prompt := VToStr(A[0]);
  Title := I.ScriptName;
  Def := '';
  if Length(A) > 1 then Title := VToStr(A[1]);
  if Length(A) > 2 then Def := VToStr(A[2]);
  if Assigned(I.OnInputBox) then
  begin
    Cancelled := False;
    Result := I.OnInputBox(Prompt, Title, Def, Cancelled);
    if Cancelled then Result := '';
    Exit;
  end;
  if not I.AllowUI then
    raise EVBSError.Create(VBE_PERMISSION_DENIED);
  Result := Def;
end;

function biRGB(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := (VToLong(A[0]) and 255) or ((VToLong(A[1]) and 255) shl 8) or ((VToLong(A[2]) and 255) shl 16);
end;

function biScriptEngine(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := 'VBScript';
end;

function biScriptMajor(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := 5;
end;

function biScriptMinor(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := 8;
end;

function biScriptBuild(I: TVBSInterp; const A: array of Variant): Variant;
begin
  Result := 16384;
end;

procedure RegisterLibrary;
begin
  RegisterBuiltin('CStr', 1, 1, biCStr);
  RegisterBuiltin('CInt', 1, 1, biCInt);
  RegisterBuiltin('CLng', 1, 1, biCLng);
  RegisterBuiltin('CByte', 1, 1, biCByte);
  RegisterBuiltin('CDbl', 1, 1, biCDbl);
  RegisterBuiltin('CSng', 1, 1, biCSng);
  RegisterBuiltin('CCur', 1, 1, biCCur);
  RegisterBuiltin('CBool', 1, 1, biCBool);
  RegisterBuiltin('CDate', 1, 1, biCDate);
  RegisterBuiltin('Int', 1, 1, biInt);
  RegisterBuiltin('Fix', 1, 1, biFix);
  RegisterBuiltin('Abs', 1, 1, biAbs);
  RegisterBuiltin('Sgn', 1, 1, biSgn);
  RegisterBuiltin('Sqr', 1, 1, biSqr);
  RegisterBuiltin('Log', 1, 1, biLog);
  RegisterBuiltin('Exp', 1, 1, biExp);
  RegisterBuiltin('Sin', 1, 1, biSin);
  RegisterBuiltin('Cos', 1, 1, biCos);
  RegisterBuiltin('Tan', 1, 1, biTan);
  RegisterBuiltin('Atn', 1, 1, biAtn);
  RegisterBuiltin('Rnd', 0, 1, biRnd);
  RegisterBuiltin('Randomize', 0, 1, biRandomize);
  RegisterBuiltin('Round', 1, 2, biRound);
  RegisterBuiltin('Hex', 1, 1, biHex);
  RegisterBuiltin('Oct', 1, 1, biOct);

  RegisterBuiltin('Len', 1, 1, biLen);
  RegisterBuiltin('LenB', 1, 1, biLenB);
  RegisterBuiltin('Left', 2, 2, biLeft);
  RegisterBuiltin('Right', 2, 2, biRight);
  RegisterBuiltin('Mid', 2, 3, biMid);
  RegisterBuiltin('LTrim', 1, 1, biLTrim);
  RegisterBuiltin('RTrim', 1, 1, biRTrim);
  RegisterBuiltin('Trim', 1, 1, biTrim);
  RegisterBuiltin('UCase', 1, 1, biUCase);
  RegisterBuiltin('LCase', 1, 1, biLCase);
  RegisterBuiltin('Space', 1, 1, biSpace);
  RegisterBuiltin('String', 2, 2, biString);
  RegisterBuiltin('StrReverse', 1, 1, biStrReverse);
  RegisterBuiltin('StrComp', 2, 3, biStrComp);
  RegisterBuiltin('InStr', 2, 4, biInStr);
  RegisterBuiltin('InStrRev', 2, 4, biInStrRev);
  RegisterBuiltin('Replace', 3, 6, biReplace);
  RegisterBuiltin('Asc', 1, 1, biAsc);
  RegisterBuiltin('AscW', 1, 1, biAsc);
  RegisterBuiltin('Chr', 1, 1, biChr);
  RegisterBuiltin('ChrW', 1, 1, biChrW);
  RegisterBuiltin('Split', 1, 4, biSplit);
  RegisterBuiltin('Join', 1, 2, biJoin);
  RegisterBuiltin('Filter', 2, 4, biFilter);
  RegisterBuiltin('FormatNumber', 1, 5, biFormatNumber);
  RegisterBuiltin('FormatPercent', 1, 5, biFormatPercent);
  RegisterBuiltin('FormatCurrency', 1, 5, biFormatCurrency);
  RegisterBuiltin('FormatDateTime', 1, 2, biFormatDateTime);

  RegisterBuiltin('Now', 0, 0, biNow);
  RegisterBuiltin('Date', 0, 0, biDate);
  RegisterBuiltin('Time', 0, 0, biTime);
  RegisterBuiltin('Timer', 0, 0, biTimer);
  RegisterBuiltin('Year', 1, 1, biYear);
  RegisterBuiltin('Month', 1, 1, biMonth);
  RegisterBuiltin('Day', 1, 1, biDay);
  RegisterBuiltin('Hour', 1, 1, biHour);
  RegisterBuiltin('Minute', 1, 1, biMinute);
  RegisterBuiltin('Second', 1, 1, biSecond);
  RegisterBuiltin('Weekday', 1, 2, biWeekday);
  RegisterBuiltin('WeekdayName', 1, 3, biWeekdayName);
  RegisterBuiltin('MonthName', 1, 2, biMonthName);
  RegisterBuiltin('DateSerial', 3, 3, biDateSerial);
  RegisterBuiltin('TimeSerial', 3, 3, biTimeSerial);
  RegisterBuiltin('DateValue', 1, 1, biDateValue);
  RegisterBuiltin('TimeValue', 1, 1, biTimeValue);
  RegisterBuiltin('IsDate', 1, 1, biIsDate);
  RegisterBuiltin('DateAdd', 3, 3, biDateAdd);
  RegisterBuiltin('DateDiff', 3, 5, biDateDiff);
  RegisterBuiltin('DatePart', 2, 4, biDatePart);

  RegisterBuiltin('Array', 0, -1, biArray);
  RegisterBuiltin('UBound', 1, 2, biUBound);
  RegisterBuiltin('LBound', 1, 2, biLBound);
  RegisterBuiltin('IsArray', 1, 1, biIsArray);
  RegisterBuiltin('IsEmpty', 1, 1, biIsEmpty);
  RegisterBuiltin('IsNull', 1, 1, biIsNull);
  RegisterBuiltin('IsNumeric', 1, 1, biIsNumeric);
  RegisterBuiltin('IsObject', 1, 1, biIsObject);
  RegisterBuiltin('TypeName', 1, 1, biTypeName);
  RegisterBuiltin('VarType', 1, 1, biVarType);

  RegisterBuiltin('CreateObject', 1, 2, biCreateObject);
  RegisterBuiltin('GetObject', 0, 2, biGetObject);
  RegisterBuiltin('Eval', 1, 1, biEval);
  RegisterBuiltin('Execute', 1, 1, biExecute);
  RegisterBuiltin('ExecuteGlobal', 1, 1, biExecuteGlobal);
  RegisterBuiltin('MsgBox', 1, 5, biMsgBox);
  RegisterBuiltin('InputBox', 1, 7, biInputBox);
  RegisterBuiltin('RGB', 3, 3, biRGB);
  RegisterBuiltin('ScriptEngine', 0, 0, biScriptEngine);
  RegisterBuiltin('ScriptEngineMajorVersion', 0, 0, biScriptMajor);
  RegisterBuiltin('ScriptEngineMinorVersion', 0, 0, biScriptMinor);
  RegisterBuiltin('ScriptEngineBuildVersion', 0, 0, biScriptBuild);

  RegisterConst('vbCrLf', #13#10);
  RegisterConst('vbCr', #13);
  RegisterConst('vbLf', #10);
  RegisterConst('vbNewLine', #13#10);
  RegisterConst('vbTab', #9);
  RegisterConst('vbBack', #8);
  RegisterConst('vbFormFeed', #12);
  RegisterConst('vbVerticalTab', #11);
  RegisterConst('vbNullChar', #0);
  RegisterConst('vbNullString', '');
  RegisterConst('vbObjectError', Integer(-2147221504));
  RegisterConst('vbTrue', Integer(-1));
  RegisterConst('vbFalse', Integer(0));
  RegisterConst('vbUseDefault', Integer(-2));
  RegisterConst('vbBinaryCompare', Integer(0));
  RegisterConst('vbTextCompare', Integer(1));
  RegisterConst('vbDatabaseCompare', Integer(2));
  RegisterConst('vbSunday', Integer(1));
  RegisterConst('vbMonday', Integer(2));
  RegisterConst('vbTuesday', Integer(3));
  RegisterConst('vbWednesday', Integer(4));
  RegisterConst('vbThursday', Integer(5));
  RegisterConst('vbFriday', Integer(6));
  RegisterConst('vbSaturday', Integer(7));
  RegisterConst('vbUseSystemDayOfWeek', Integer(0));
  RegisterConst('vbFirstJan1', Integer(1));
  RegisterConst('vbFirstFourDays', Integer(2));
  RegisterConst('vbFirstFullWeek', Integer(3));
  RegisterConst('vbGeneralDate', Integer(0));
  RegisterConst('vbLongDate', Integer(1));
  RegisterConst('vbShortDate', Integer(2));
  RegisterConst('vbLongTime', Integer(3));
  RegisterConst('vbShortTime', Integer(4));
  RegisterConst('vbEmpty', Integer(0));
  RegisterConst('vbNull', Integer(1));
  RegisterConst('vbInteger', Integer(2));
  RegisterConst('vbLong', Integer(3));
  RegisterConst('vbSingle', Integer(4));
  RegisterConst('vbDouble', Integer(5));
  RegisterConst('vbCurrency', Integer(6));
  RegisterConst('vbDate', Integer(7));
  RegisterConst('vbString', Integer(8));
  RegisterConst('vbObject', Integer(9));
  RegisterConst('vbError', Integer(10));
  RegisterConst('vbBoolean', Integer(11));
  RegisterConst('vbVariant', Integer(12));
  RegisterConst('vbDataObject', Integer(13));
  RegisterConst('vbDecimal', Integer(14));
  RegisterConst('vbByte', Integer(17));
  RegisterConst('vbArray', Integer(8192));
  RegisterConst('vbOKOnly', Integer(0));
  RegisterConst('vbOKCancel', Integer(1));
  RegisterConst('vbAbortRetryIgnore', Integer(2));
  RegisterConst('vbYesNoCancel', Integer(3));
  RegisterConst('vbYesNo', Integer(4));
  RegisterConst('vbRetryCancel', Integer(5));
  RegisterConst('vbCritical', Integer(16));
  RegisterConst('vbQuestion', Integer(32));
  RegisterConst('vbExclamation', Integer(48));
  RegisterConst('vbInformation', Integer(64));
  RegisterConst('vbDefaultButton1', Integer(0));
  RegisterConst('vbDefaultButton2', Integer(256));
  RegisterConst('vbDefaultButton3', Integer(512));
  RegisterConst('vbApplicationModal', Integer(0));
  RegisterConst('vbSystemModal', Integer(4096));
  RegisterConst('vbOK', Integer(1));
  RegisterConst('vbCancel', Integer(2));
  RegisterConst('vbAbort', Integer(3));
  RegisterConst('vbRetry', Integer(4));
  RegisterConst('vbIgnore', Integer(5));
  RegisterConst('vbYes', Integer(6));
  RegisterConst('vbNo', Integer(7));
end;

initialization
  RegisterLibrary;

end.
