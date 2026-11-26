unit VBS.Lexer;

{$I VBS.inc}

interface

uses
  {$IFDEF FPC}
  SysUtils, Variants,
  {$ELSE}
  System.SysUtils, System.Variants,
  {$ENDIF}
  VBS.Core;

type
  TTokKind = (tkEOF, tkEOL, tkColon, tkIdent, tkNumber, tkString, tkDate, tkOp);

  TToken = record
    Kind: TTokKind;
    Text: string;   // original text; string contents for tkString
    Upper: string;  // upper case text for tkIdent / tkOp
    Value: Variant; // value of tkNumber / tkDate
    Line: Integer;
    Col: Integer;
    SpaceBefore: Boolean;
  end;

  TTokens = array of TToken;

function Tokenize(const Src: string): TTokens;

implementation

function IsIdentStart(C: Char): Boolean;
begin
  Result := ((C >= 'a') and (C <= 'z')) or ((C >= 'A') and (C <= 'Z')) or (C = '_') or (Ord(C) > 127);
end;

function IsIdentChar(C: Char): Boolean;
begin
  Result := IsIdentStart(C) or ((C >= '0') and (C <= '9'));
end;

function IsDigit(C: Char): Boolean;
begin
  Result := (C >= '0') and (C <= '9');
end;

function IsHexDigit(C: Char): Boolean;
begin
  Result := IsDigit(C) or ((C >= 'a') and (C <= 'f')) or ((C >= 'A') and (C <= 'F'));
end;

// True when Src[P] = '&' starts a complete &H../&O.. literal: the digits
// (optionally followed by a trailing '&') are not followed by more identifier
// characters. Used after an operand, where '&' could also be concatenation
// with an identifier such as "s &Hello" or "s &HDCount".
function IsWholeRadixLiteral(const Src: string; P, N: Integer): Boolean;
var
  Q: Integer;
  Hex: Boolean;
begin
  Result := False;
  if (P + 2 > N) or (Src[P] <> '&') then Exit;
  Hex := UpCase(Src[P + 1]) = 'H';
  if not Hex and (UpCase(Src[P + 1]) <> 'O') then Exit;
  Q := P + 2;
  while (Q <= N) and (Hex and IsHexDigit(Src[Q]) or not Hex and (Src[Q] >= '0') and (Src[Q] <= '7')) do
    Inc(Q);
  if Q = P + 2 then Exit;
  if (Q <= N) and (Src[Q] = '&') then Inc(Q);
  Result := (Q > N) or not IsIdentChar(Src[Q]);
end;

function Tokenize(const Src: string): TTokens;
var
  Toks: TTokens;
  Count: Integer;
  P, N, Line, LineStart: Integer;
  C: Char;
  PrevOperand: Boolean;
  AfterCont: Boolean;
  FSInv: TFormatSettings;

  procedure Fail(Num: Integer; const Msg: string = '');
  var
    E: EVBSError;
  begin
    E := EVBSError.Create(Num, Msg);
    E.Line := Line;
    E.Column := P - LineStart + 1;
    raise E;
  end;

  procedure Add(AKind: TTokKind; const AText: string; StartP: Integer);
  begin
    if Count >= Length(Toks) then
      SetLength(Toks, Length(Toks) * 2 + 64);
    Toks[Count].Kind := AKind;
    Toks[Count].Text := AText;
    Toks[Count].Upper := '';
    Toks[Count].Line := Line;
    Toks[Count].Col := StartP - LineStart + 1;
    Toks[Count].SpaceBefore := (not AfterCont) and (StartP > 1) and ((Src[StartP - 1] = ' ') or (Src[StartP - 1] = #9));
    AfterCont := False;
    VarClear(Toks[Count].Value);
    if (AKind = tkIdent) or (AKind = tkOp) then
      Toks[Count].Upper := UpperCase(AText);
    Inc(Count);
    PrevOperand := (AKind in [tkIdent, tkNumber, tkString, tkDate]) or
      ((AKind = tkOp) and (AText = ')'));
  end;

  function PrevIsStmtStart: Boolean;
  begin
    Result := (Count = 0) or (Toks[Count - 1].Kind in [tkEOL, tkColon]);
  end;

  procedure SkipToEol;
  begin
    while (P <= N) and (Src[P] <> #13) and (Src[P] <> #10) do
      Inc(P);
  end;

  procedure ReadNumber;
  var
    S, Start: Integer;
    Txt: string;
    IsFloat: Boolean;
    D: Double;
    I64: Int64;
    HexVal: Int64;
    Radix: Integer;
    V: Variant;
  begin
    Start := P;
    if (Src[P] = '&') then
    begin
      // &H.. or &O..
      if UpCase(Src[P + 1]) = 'H' then Radix := 16 else Radix := 8;
      S := P + 2;
      P := S;
      HexVal := 0;
      while (P <= N) and IsHexDigit(Src[P]) do
      begin
        if Radix = 16 then
          HexVal := HexVal * 16 + StrToInt('$' + Src[P])
        else
        begin
          if not (Src[P] in ['0'..'7']) then
            Break;
          HexVal := HexVal * 8 + Ord(Src[P]) - 48;
        end;
        Inc(P);
      end;
      if P = S then
        Fail(1031);
      if (P <= N) and (Src[P] = '&') then
        Inc(P)
      else if (HexVal >= $8000) and (HexVal <= $FFFF) then
        HexVal := HexVal - $10000
      else if (HexVal >= $80000000) and (HexVal <= $FFFFFFFF) then
        HexVal := HexVal - $100000000;
      V := VMakeInt(HexVal, True);
      Add(tkNumber, Copy(Src, Start, P - Start), Start);
      Toks[Count - 1].Value := V;
      Exit;
    end;
    IsFloat := False;
    while (P <= N) and IsDigit(Src[P]) do Inc(P);
    if (P <= N) and (Src[P] = '.') then
    begin
      IsFloat := True;
      Inc(P);
      while (P <= N) and IsDigit(Src[P]) do Inc(P);
    end;
    if (P <= N) and ((Src[P] = 'e') or (Src[P] = 'E')) then
    begin
      S := P;
      Inc(P);
      if (P <= N) and ((Src[P] = '+') or (Src[P] = '-')) then Inc(P);
      if (P <= N) and IsDigit(Src[P]) then
      begin
        IsFloat := True;
        while (P <= N) and IsDigit(Src[P]) do Inc(P);
      end
      else
        P := S;
    end;
    Txt := Copy(Src, Start, P - Start);
    if IsFloat then
    begin
      if not TryStrToFloat(Txt, D, FSInv) then
        Fail(1031);
      V := D;
    end
    else
    begin
      if TryStrToInt64(Txt, I64) then
        V := VMakeInt(I64, True)
      else if TryStrToFloat(Txt, D, FSInv) then
        V := D
      else
        Fail(1031);
    end;
    Add(tkNumber, Txt, Start);
    Toks[Count - 1].Value := V;
  end;

var
  Start, Q: Integer;
  S: string;
  Id: string;
  DT: TDateTime;
  Two: string;
begin
  FSInv := VFS;
  FSInv.DecimalSeparator := '.';
  FSInv.ThousandSeparator := ',';
  SetLength(Toks, 256);
  Count := 0;
  N := Length(Src);
  P := 1;
  Line := 1;
  LineStart := 1;
  PrevOperand := False;
  AfterCont := False;
  while P <= N do
  begin
    C := Src[P];
    if (C = ' ') or (C = #9) or (C = #160) or (C = #$FEFF) then
    begin
      Inc(P);
      Continue;
    end;
    if (C = #13) or (C = #10) then
    begin
      Start := P;
      if (C = #13) and (P < N) and (Src[P + 1] = #10) then
        Inc(P);
      Inc(P);
      Add(tkEOL, #10, Start);
      Inc(Line);
      LineStart := P;
      Continue;
    end;
    if C = '''' then
    begin
      SkipToEol;
      Continue;
    end;
    if C = ':' then
    begin
      Add(tkColon, ':', P);
      Inc(P);
      Continue;
    end;
    if C = '"' then
    begin
      Start := P;
      Inc(P);
      S := '';
      while True do
      begin
        if P > N then
          Fail(1033);
        if Src[P] = '"' then
        begin
          if (P < N) and (Src[P + 1] = '"') then
          begin
            S := S + '"';
            Inc(P, 2);
            Continue;
          end;
          Inc(P);
          Break;
        end;
        if (Src[P] = #13) or (Src[P] = #10) then
          Fail(1033);
        S := S + Src[P];
        Inc(P);
      end;
      Add(tkString, S, Start);
      Continue;
    end;
    if C = '#' then
    begin
      Start := P;
      Q := P + 1;
      while (Q <= N) and (Src[Q] <> '#') and (Src[Q] <> #13) and (Src[Q] <> #10) do
        Inc(Q);
      if (Q > N) or (Src[Q] <> '#') then
        Fail(1032);
      S := Trim(Copy(Src, P + 1, Q - P - 1));
      if not VParseDate(S, DT) then
        Fail(1032);
      P := Q + 1;
      Add(tkDate, S, Start);
      Toks[Count - 1].Value := VarFromDateTime(DT);
      Continue;
    end;
    if IsDigit(C) or ((C = '.') and (P < N) and IsDigit(Src[P + 1]) and not PrevOperand) then
    begin
      if C = '.' then
      begin
        // number starting with a dot
        Start := P;
        Inc(P);
        while (P <= N) and IsDigit(Src[P]) do Inc(P);
        S := '0' + Copy(Src, Start, P - Start);
        Add(tkNumber, S, Start);
        Toks[Count - 1].Value := StrToFloat(S, FSInv);
      end
      else
        ReadNumber;
      Continue;
    end;
    if (C = '&') and (P < N) and (UpCase(Src[P + 1]) in ['H', 'O']) and
       (P + 2 <= N) and IsHexDigit(Src[P + 2]) and
       (not PrevOperand or IsWholeRadixLiteral(Src, P, N)) then
    begin
      ReadNumber;
      Continue;
    end;
    if IsIdentStart(C) then
    begin
      Start := P;
      while (P <= N) and IsIdentChar(Src[P]) do Inc(P);
      Id := Copy(Src, Start, P - Start);
      if Id = '_' then
      begin
        // line continuation: rest of line must be blank or comment
        Q := P;
        while (Q <= N) and ((Src[Q] = ' ') or (Src[Q] = #9)) do Inc(Q);
        if (Q <= N) and (Src[Q] = '''') then
        begin
          P := Q;
          SkipToEol;
          Q := P;
        end;
        if (Q > N) or (Src[Q] = #13) or (Src[Q] = #10) then
        begin
          P := Q;
          if (P <= N) and (Src[P] = #13) then Inc(P);
          if (P <= N) and (Src[P] = #10) then Inc(P);
          Inc(Line);
          LineStart := P;
          AfterCont := True;
          Continue;
        end;
        Fail(1032);
      end;
      if SameText(Id, 'REM') and PrevIsStmtStart and
         ((P > N) or (Src[P] in [' ', #9, #13, #10])) then
      begin
        SkipToEol;
        Continue;
      end;
      Add(tkIdent, Id, Start);
      Continue;
    end;
    if C = '[' then
    begin
      Start := P;
      Q := P + 1;
      while (Q <= N) and (Src[Q] <> ']') and (Src[Q] <> #13) and (Src[Q] <> #10) do Inc(Q);
      if (Q > N) or (Src[Q] <> ']') then
        Fail(1032);
      Id := Copy(Src, P + 1, Q - P - 1);
      P := Q + 1;
      Add(tkIdent, Id, Start);
      Continue;
    end;
    // operators
    Start := P;
    if P < N then
      Two := Copy(Src, P, 2)
    else
      Two := C;
    if (Two = '<>') or (Two = '<=') or (Two = '>=') or (Two = '=<') or (Two = '=>') then
    begin
      if Two = '=<' then Two := '<=';
      if Two = '=>' then Two := '>=';
      Inc(P, 2);
      Add(tkOp, Two, Start);
      Continue;
    end;
    if (C = '+') or (C = '-') or (C = '*') or (C = '/') or (C = '\') or (C = '^') or
       (C = '&') or (C = '=') or (C = '<') or (C = '>') or (C = '(') or (C = ')') or
       (C = ',') or (C = '.') then
    begin
      Inc(P);
      Add(tkOp, C, Start);
      Continue;
    end;
    Fail(1032);
  end;
  Add(tkEOL, #10, P);
  Add(tkEOF, '', P);
  SetLength(Toks, Count);
  Result := Toks;
end;

end.
