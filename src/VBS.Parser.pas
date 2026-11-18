unit VBS.Parser;

{ VBS-Engine - recursive descent parser: source text -> TVBSProgram / TExpr }

{$I VBS.inc}

interface

uses
  {$IFDEF FPC}
  SysUtils, Classes, Variants, Generics.Collections,
  {$ELSE}
  System.SysUtils, System.Classes, System.Variants, System.Generics.Collections,
  {$ENDIF}
  VBS.Core, VBS.Lexer, VBS.Interp;

function ParseProgram(const Src: string): TVBSProgram;
function ParseExpression(const Src: string): TExpr;

implementation

type
  TParser = class
  private
    FSrc: string;
    FToks: TTokens;
    FP: Integer;
    FProg: TVBSProgram;
    FClass: TVBSClassDef;
    function Cur: TToken;
    function PeekTok(N: Integer): TToken;
    procedure Next;
    function IsOp(const S: string): Boolean;
    function IsKw(const S: string): Boolean;
    function PeekKw(N: Integer; const S: string): Boolean;
    function AcceptKw(const S: string): Boolean;
    function AcceptOp(const S: string): Boolean;
    procedure ExpectKw(const S: string; Err: Integer);
    procedure ExpectOp(const S: string; Err: Integer);
    function ExpectIdent: TToken;
    procedure Fail(Num: Integer; const Msg: string = '');
    procedure SkipBlank;
    function AtTerm(const Terms: array of string): Boolean;
    procedure EndStmt;
    function IsStopWord(const U: string): Boolean;
    function StartsExpr: Boolean;

    function ParseBlock(const Terms: array of string): TStmtList;
    function ParseInlineList: TStmtList;
    function ParseStatement: TStmt;
    function ParseIf: TStmt;
    function ParseFor: TStmt;
    function ParseDo: TStmt;
    function ParseWhile: TStmt;
    function ParseSelect: TStmt;
    function ParseWith: TStmt;
    function ParseDim: TStmt;
    function ParseReDim: TStmt;
    function ParseConst: TStmt;
    function ParseSimple: TStmt;
    procedure ParseProc(IsPublic, IsDefault: Boolean);
    procedure ParseClass;
    procedure ParseClassMember;
    function ParseDimList(RequireDims: Boolean): TDimStmt;

    function ParseExpr: TExpr;
    function ParseImp: TExpr;
    function ParseEqv: TExpr;
    function ParseXor: TExpr;
    function ParseOr: TExpr;
    function ParseAnd: TExpr;
    function ParseNot: TExpr;
    function ParseCompare: TExpr;
    function ParseConcat: TExpr;
    function ParseAdd: TExpr;
    function ParseModOp: TExpr;
    function ParseIDiv: TExpr;
    function ParseMul: TExpr;
    function ParseUnary: TExpr;
    function ParsePow: TExpr;
    function ParsePowOperand: TExpr;
    function ParsePostfix(StmtMode: Boolean): TExpr;
    function ParsePrimary: TExpr;
    function ParseArgs: TExprList;
    function ParseBareArgs: TExprList;
    function Bin(Op: TBinaryOp; L, R: TExpr): TExpr;
    function Lit(const V: Variant): TExpr;
  public
    constructor Create(const ASrc: string);
    destructor Destroy; override;
    function Run: TVBSProgram;
    function RunExpr: TExpr;
  end;

constructor TParser.Create(const ASrc: string);
begin
  inherited Create;
  FSrc := ASrc;
  FToks := Tokenize(ASrc);
  FP := 0;
end;

destructor TParser.Destroy;
begin
  inherited;
end;

function TParser.Cur: TToken;
begin
  Result := FToks[FP];
end;

function TParser.PeekTok(N: Integer): TToken;
begin
  if FP + N < Length(FToks) then
    Result := FToks[FP + N]
  else
    Result := FToks[High(FToks)];
end;

procedure TParser.Next;
begin
  if FP < High(FToks) then
    Inc(FP);
end;

function TParser.IsOp(const S: string): Boolean;
begin
  Result := (FToks[FP].Kind = tkOp) and (FToks[FP].Upper = S);
end;

function TParser.IsKw(const S: string): Boolean;
begin
  Result := (FToks[FP].Kind = tkIdent) and (FToks[FP].Upper = S);
end;

function TParser.PeekKw(N: Integer; const S: string): Boolean;
var
  T: TToken;
begin
  T := PeekTok(N);
  Result := (T.Kind = tkIdent) and (T.Upper = S);
end;

function TParser.AcceptKw(const S: string): Boolean;
begin
  Result := IsKw(S);
  if Result then
    Next;
end;

function TParser.AcceptOp(const S: string): Boolean;
begin
  Result := IsOp(S);
  if Result then
    Next;
end;

procedure TParser.Fail(Num: Integer; const Msg: string);
var
  E: EVBSError;
  T: TToken;
  SL: TStringList;
begin
  T := Cur;
  E := EVBSError.Create(Num, Msg);
  E.Line := T.Line;
  E.Column := T.Col;
  SL := TStringList.Create;
  try
    SL.Text := FSrc;
    if (T.Line >= 1) and (T.Line <= SL.Count) then
      E.SourceText := SL[T.Line - 1];
  finally
    SL.Free;
  end;
  raise E;
end;

procedure TParser.ExpectKw(const S: string; Err: Integer);
begin
  if not AcceptKw(S) then
    Fail(Err);
end;

procedure TParser.ExpectOp(const S: string; Err: Integer);
begin
  if not AcceptOp(S) then
    Fail(Err);
end;

function TParser.ExpectIdent: TToken;
begin
  if Cur.Kind <> tkIdent then
    Fail(1010);
  Result := Cur;
  Next;
end;

procedure TParser.SkipBlank;
begin
  while Cur.Kind in [tkEOL, tkColon] do
    Next;
end;

function TParser.AtTerm(const Terms: array of string): Boolean;
var
  K, SP: Integer;
  W1, W2: string;
begin
  Result := False;
  if Cur.Kind <> tkIdent then
    Exit;
  for K := 0 to High(Terms) do
  begin
    SP := Pos(' ', Terms[K]);
    if SP = 0 then
    begin
      if Cur.Upper = Terms[K] then
        Exit(True);
    end
    else
    begin
      W1 := Copy(Terms[K], 1, SP - 1);
      W2 := Copy(Terms[K], SP + 1, MaxInt);
      if (Cur.Upper = W1) and PeekKw(1, W2) then
        Exit(True);
    end;
  end;
end;

procedure TParser.EndStmt;
begin
  case Cur.Kind of
    tkEOL, tkColon: Next;
    tkEOF: ;
  else
    Fail(1025);
  end;
end;

function TParser.IsStopWord(const U: string): Boolean;
begin
  Result := (U = 'THEN') or (U = 'ELSE') or (U = 'ELSEIF') or (U = 'TO') or (U = 'STEP') or
    (U = 'IN') or (U = 'END') or (U = 'NEXT') or (U = 'LOOP') or (U = 'WEND') or
    (U = 'CASE') or (U = 'AND') or (U = 'OR') or (U = 'XOR') or (U = 'EQV') or (U = 'IMP') or
    (U = 'MOD') or (U = 'IS') or (U = 'UNTIL') or (U = 'WHILE');
end;

function TParser.StartsExpr: Boolean;
begin
  case Cur.Kind of
    tkNumber, tkString, tkDate: Result := True;
    tkIdent: Result := not IsStopWord(Cur.Upper);
    tkOp: Result := (Cur.Text = '-') or (Cur.Text = '+') or (Cur.Text = '.');
  else
    Result := False;
  end;
end;

function TParser.Lit(const V: Variant): TExpr;
var
  L: TLiteralExpr;
begin
  L := TLiteralExpr.Create;
  L.Value := V;
  Result := L;
end;

function TParser.Bin(Op: TBinaryOp; L, R: TExpr): TExpr;
var
  B: TBinaryExpr;
begin
  B := TBinaryExpr.Create;
  B.Op := Op;
  B.L := L;
  B.R := R;
  Result := B;
end;

{ ===== expressions ===== }

function TParser.ParseExpr: TExpr;
begin
  Result := ParseImp;
end;

function TParser.ParseImp: TExpr;
begin
  Result := ParseEqv;
  while IsKw('IMP') do
  begin
    Next;
    Result := Bin(boImp, Result, ParseEqv);
  end;
end;

function TParser.ParseEqv: TExpr;
begin
  Result := ParseXor;
  while IsKw('EQV') do
  begin
    Next;
    Result := Bin(boEqv, Result, ParseXor);
  end;
end;

function TParser.ParseXor: TExpr;
begin
  Result := ParseOr;
  while IsKw('XOR') do
  begin
    Next;
    Result := Bin(boXor, Result, ParseOr);
  end;
end;

function TParser.ParseOr: TExpr;
begin
  Result := ParseAnd;
  while IsKw('OR') do
  begin
    Next;
    Result := Bin(boOr, Result, ParseAnd);
  end;
end;

function TParser.ParseAnd: TExpr;
begin
  Result := ParseNot;
  while IsKw('AND') do
  begin
    Next;
    Result := Bin(boAnd, Result, ParseNot);
  end;
end;

function TParser.ParseNot: TExpr;
var
  U: TUnaryExpr;
begin
  if IsKw('NOT') then
  begin
    Next;
    U := TUnaryExpr.Create;
    U.Op := uoNot;
    U.Operand := ParseNot;
    Exit(U);
  end;
  Result := ParseCompare;
end;

function TParser.ParseCompare: TExpr;
var
  Op: TBinaryOp;
  T: string;
begin
  Result := ParseConcat;
  while True do
  begin
    if IsKw('IS') then
      Op := boIs
    else if Cur.Kind = tkOp then
    begin
      T := Cur.Text;
      if T = '=' then Op := boEq
      else if T = '<>' then Op := boNe
      else if T = '<' then Op := boLt
      else if T = '>' then Op := boGt
      else if T = '<=' then Op := boLe
      else if T = '>=' then Op := boGe
      else Break;
    end
    else
      Break;
    Next;
    Result := Bin(Op, Result, ParseConcat);
  end;
end;

function TParser.ParseConcat: TExpr;
begin
  Result := ParseAdd;
  while IsOp('&') do
  begin
    Next;
    Result := Bin(boConcat, Result, ParseAdd);
  end;
end;

function TParser.ParseAdd: TExpr;
begin
  Result := ParseModOp;
  while IsOp('+') or IsOp('-') do
  begin
    if IsOp('+') then
    begin
      Next;
      Result := Bin(boAdd, Result, ParseModOp);
    end
    else
    begin
      Next;
      Result := Bin(boSub, Result, ParseModOp);
    end;
  end;
end;

function TParser.ParseModOp: TExpr;
begin
  Result := ParseIDiv;
  while IsKw('MOD') do
  begin
    Next;
    Result := Bin(boMod, Result, ParseIDiv);
  end;
end;

function TParser.ParseIDiv: TExpr;
begin
  Result := ParseMul;
  while IsOp('\') do
  begin
    Next;
    Result := Bin(boIDiv, Result, ParseMul);
  end;
end;

function TParser.ParseMul: TExpr;
begin
  Result := ParseUnary;
  while IsOp('*') or IsOp('/') do
  begin
    if IsOp('*') then
    begin
      Next;
      Result := Bin(boMul, Result, ParseUnary);
    end
    else
    begin
      Next;
      Result := Bin(boDiv, Result, ParseUnary);
    end;
  end;
end;

function TParser.ParseUnary: TExpr;
var
  U: TUnaryExpr;
begin
  if IsOp('-') then
  begin
    Next;
    U := TUnaryExpr.Create;
    U.Op := uoNeg;
    U.Operand := ParseUnary;
    Exit(U);
  end;
  if IsOp('+') then
  begin
    Next;
    Exit(ParseUnary);
  end;
  Result := ParsePow;
end;

function TParser.ParsePowOperand: TExpr;
var
  U: TUnaryExpr;
begin
  if IsOp('-') then
  begin
    Next;
    U := TUnaryExpr.Create;
    U.Op := uoNeg;
    U.Operand := ParsePowOperand;
    Exit(U);
  end;
  if IsOp('+') then
  begin
    Next;
    Exit(ParsePowOperand);
  end;
  Result := ParsePostfix(False);
end;

function TParser.ParsePow: TExpr;
begin
  Result := ParsePostfix(False);
  while IsOp('^') do
  begin
    Next;
    Result := Bin(boPow, Result, ParsePowOperand);
  end;
end;

function TParser.ParseArgs: TExprList;
var
  L: TExprList;
  N: Integer;
begin
  // current token is just after '('
  L := nil;
  N := 0;
  if not IsOp(')') then
  begin
    while True do
    begin
      SetLength(L, N + 1);
      L[N] := ParseExpr;
      Inc(N);
      if IsOp(',') then
        Next
      else
        Break;
    end;
  end;
  ExpectOp(')', 1006);
  Result := L;
end;

function TParser.ParseBareArgs: TExprList;
var
  L: TExprList;
  N: Integer;
begin
  L := nil;
  N := 0;
  while True do
  begin
    SetLength(L, N + 1);
    L[N] := ParseExpr;
    Inc(N);
    if IsOp(',') then
      Next
    else
      Break;
  end;
  Result := L;
end;

function TParser.ParsePrimary: TExpr;
var
  T: TToken;
  Ident: TIdentExpr;
  Member: TMemberExpr;
  NewE: TNewExpr;
  Par: TParenExpr;
begin
  T := Cur;
  case T.Kind of
    tkNumber, tkDate:
      begin
        Next;
        Exit(Lit(T.Value));
      end;
    tkString:
      begin
        Next;
        Exit(Lit(T.Text));
      end;
    tkOp:
      begin
        if T.Text = '(' then
        begin
          Next;
          Par := TParenExpr.Create;
          Par.Inner := ParseExpr;
          ExpectOp(')', 1006);
          Exit(Par);
        end;
        if T.Text = '.' then
        begin
          Next;
          T := ExpectIdent;
          Member := TMemberExpr.Create;
          Member.Name := T.Text;
          if IsOp('(') then
          begin
            Next;
            Member.HasParens := True;
            Member.Args := ParseArgs;
          end;
          Member.Line := T.Line;
          Member.Col := T.Col;
          Exit(Member);
        end;
        Fail(1023);
      end;
    tkIdent:
      begin
        if T.Upper = 'TRUE' then begin Next; Exit(Lit(True)); end;
        if T.Upper = 'FALSE' then begin Next; Exit(Lit(False)); end;
        if T.Upper = 'EMPTY' then begin Next; Exit(Lit(Unassigned)); end;
        if T.Upper = 'NULL' then begin Next; Exit(Lit(Null)); end;
        if T.Upper = 'NOTHING' then begin Next; Exit(Lit(VNothing)); end;
        if T.Upper = 'ME' then
        begin
          Next;
          Result := TMeExpr.Create;
          Result.Line := T.Line;
          Result.Col := T.Col;
          Exit;
        end;
        if T.Upper = 'NEW' then
        begin
          Next;
          T := ExpectIdent;
          NewE := TNewExpr.Create;
          NewE.Name := T.Text;
          NewE.Key := T.Upper;
          NewE.Line := T.Line;
          NewE.Col := T.Col;
          Exit(NewE);
        end;
        if IsStopWord(T.Upper) then
          Fail(1023);
        Next;
        Ident := TIdentExpr.Create;
        Ident.Name := T.Text;
        Ident.Key := T.Upper;
        Ident.Line := T.Line;
        Ident.Col := T.Col;
        if IsOp('(') then
        begin
          Next;
          Ident.HasParens := True;
          Ident.Args := ParseArgs;
        end;
        Exit(Ident);
      end;
  end;
  Fail(1023);
  Result := nil;
end;

function TParser.ParsePostfix(StmtMode: Boolean): TExpr;
var
  E: TExpr;
  Member: TMemberExpr;
  Idx: TIndexExpr;
  T: TToken;
  HadParens: Boolean;
begin
  E := ParsePrimary;
  while True do
  begin
    if IsOp('.') and not (StmtMode and Cur.SpaceBefore) then
    begin
      Next;
      T := ExpectIdent;
      Member := TMemberExpr.Create;
      Member.Obj := E;
      Member.Name := T.Text;
      Member.Line := T.Line;
      Member.Col := T.Col;
      if IsOp('(') then
      begin
        Next;
        Member.HasParens := True;
        Member.Args := ParseArgs;
      end;
      E := Member;
      Continue;
    end;
    if IsOp('(') then
    begin
      HadParens := ((E is TIdentExpr) and TIdentExpr(E).HasParens) or
                   ((E is TMemberExpr) and TMemberExpr(E).HasParens) or
                   (E is TIndexExpr);
      if HadParens then
      begin
        Next;
        Idx := TIndexExpr.Create;
        Idx.Target := E;
        Idx.Args := ParseArgs;
        E := Idx;
        Continue;
      end;
    end;
    Break;
  end;
  if StmtMode and not IsOp('=') and StartsExpr then
  begin
    // call without parentheses: Foo a, b   /   obj.Method a, b
    if E is TIdentExpr then
    begin
      if not TIdentExpr(E).HasParens then
        TIdentExpr(E).Args := ParseBareArgs;
    end
    else if E is TMemberExpr then
    begin
      if not TMemberExpr(E).HasParens then
        TMemberExpr(E).Args := ParseBareArgs;
    end;
  end;
  Result := E;
end;

{ ===== statements ===== }

function TParser.ParseBlock(const Terms: array of string): TStmtList;
var
  S: TStmt;
begin
  Result := TStmtList.Create(True);
  try
    while True do
    begin
      SkipBlank;
      if Cur.Kind = tkEOF then
        Fail(1014);
      if AtTerm(Terms) then
        Break;
      S := ParseStatement;
      if S <> nil then
        Result.Add(S);
      EndStmt;
    end;
  except
    Result.Free;
    raise;
  end;
end;

function TParser.ParseInlineList: TStmtList;
var
  S: TStmt;
begin
  Result := TStmtList.Create(True);
  try
    while True do
    begin
      while Cur.Kind = tkColon do
        Next;
      if (Cur.Kind in [tkEOL, tkEOF]) or IsKw('ELSE') then
        Break;
      S := ParseStatement;
      if S <> nil then
        Result.Add(S);
      if Cur.Kind = tkColon then
        Continue;
      Break;
    end;
  except
    Result.Free;
    raise;
  end;
end;

function TParser.ParseIf: TStmt;
var
  St: TIfStmt;
  N: Integer;
  C: TExpr;
begin
  Next; // IF
  St := TIfStmt.Create;
  Result := St;
  C := ParseExpr;
  N := 0;
  SetLength(St.Conds, 1);
  St.Conds[0] := C;
  ExpectKw('THEN', 1017);
  if Cur.Kind = tkEOL then
  begin
    SetLength(St.Blocks, 1);
    St.Blocks[0] := ParseBlock(['ELSEIF', 'ELSE', 'END IF']);
    while True do
    begin
      if IsKw('ELSEIF') then
      begin
        Next;
        Inc(N);
        SetLength(St.Conds, N + 1);
        St.Conds[N] := ParseExpr;
        ExpectKw('THEN', 1017);
        SetLength(St.Blocks, N + 1);
        St.Blocks[N] := ParseBlock(['ELSEIF', 'ELSE', 'END IF']);
      end
      else if IsKw('ELSE') then
      begin
        Next;
        St.ElseBlock := ParseBlock(['END IF']);
      end
      else
      begin
        // END IF
        Next;
        ExpectKw('IF', 1012);
        Break;
      end;
    end;
  end
  else
  begin
    SetLength(St.Blocks, 1);
    St.Blocks[0] := ParseInlineList;
    if IsKw('ELSE') then
    begin
      Next;
      St.ElseBlock := ParseInlineList;
    end;
    // optional "End If" on the same line
    if IsKw('END') and PeekKw(1, 'IF') then
    begin
      Next;
      Next;
    end;
  end;
end;

function TParser.ParseFor: TStmt;
var
  T: TToken;
  F: TForStmt;
  FE: TForEachStmt;
begin
  Next; // FOR
  if IsKw('EACH') then
  begin
    Next;
    T := ExpectIdent;
    FE := TForEachStmt.Create;
    Result := FE;
    FE.VarName := T.Text;
    FE.VarKey := T.Upper;
    ExpectKw('IN', 1046);
    FE.Coll := ParseExpr;
    FE.Body := ParseBlock(['NEXT']);
    Next; // NEXT
    if (Cur.Kind = tkIdent) then
      Next;
    Exit;
  end;
  T := ExpectIdent;
  F := TForStmt.Create;
  Result := F;
  F.VarName := T.Text;
  F.VarKey := T.Upper;
  ExpectOp('=', 1011);
  F.StartE := ParseExpr;
  ExpectKw('TO', 1013);
  F.EndE := ParseExpr;
  if AcceptKw('STEP') then
    F.StepE := ParseExpr;
  F.Body := ParseBlock(['NEXT']);
  Next; // NEXT
  if (Cur.Kind = tkIdent) and not IsStopWord(Cur.Upper) then
    Next;
end;

function TParser.ParseDo: TStmt;
var
  D: TDoStmt;
begin
  Next; // DO
  D := TDoStmt.Create;
  Result := D;
  if IsKw('WHILE') or IsKw('UNTIL') then
  begin
    D.IsUntil := IsKw('UNTIL');
    Next;
    D.Mode := dmPre;
    D.Cond := ParseExpr;
  end;
  D.Body := ParseBlock(['LOOP']);
  Next; // LOOP
  if IsKw('WHILE') or IsKw('UNTIL') then
  begin
    if D.Mode = dmPre then
      Fail(1025);
    D.IsUntil := IsKw('UNTIL');
    Next;
    D.Mode := dmPost;
    D.Cond := ParseExpr;
  end;
end;

function TParser.ParseWhile: TStmt;
var
  D: TDoStmt;
begin
  Next; // WHILE
  D := TDoStmt.Create;
  Result := D;
  D.Mode := dmPre;
  D.Cond := ParseExpr;
  D.Body := ParseBlock(['WEND']);
  Next; // WEND
end;

function TParser.ParseSelect: TStmt;
var
  S: TSelectStmt;
  N, M: Integer;
begin
  Next; // SELECT
  ExpectKw('CASE', 1021);
  S := TSelectStmt.Create;
  Result := S;
  S.Test := ParseExpr;
  EndStmt;
  N := 0;
  while True do
  begin
    SkipBlank;
    if IsKw('CASE') then
    begin
      Next;
      SetLength(S.Cases, N + 1);
      S.Cases[N].Values := nil;
      if IsKw('ELSE') then
        Next
      else
      begin
        M := 0;
        while True do
        begin
          SetLength(S.Cases[N].Values, M + 1);
          S.Cases[N].Values[M] := ParseExpr;
          Inc(M);
          if IsOp(',') then
            Next
          else
            Break;
        end;
      end;
      S.Cases[N].Body := ParseBlock(['CASE', 'END SELECT']);
      Inc(N);
    end
    else if IsKw('END') and PeekKw(1, 'SELECT') then
    begin
      Next;
      Next;
      Break;
    end
    else
      Fail(1021);
  end;
end;

function TParser.ParseWith: TStmt;
var
  W: TWithStmt;
begin
  Next; // WITH
  W := TWithStmt.Create;
  Result := W;
  W.Obj := ParseExpr;
  W.Body := ParseBlock(['END WITH']);
  Next;
  Next;
end;

function TParser.ParseDimList(RequireDims: Boolean): TDimStmt;
var
  D: TDimStmt;
  N, M: Integer;
  T: TToken;
begin
  D := TDimStmt.Create;
  Result := D;
  N := 0;
  while True do
  begin
    T := ExpectIdent;
    SetLength(D.Items, N + 1);
    D.Items[N].Name := T.Text;
    D.Items[N].Key := T.Upper;
    D.Items[N].IsArray := False;
    D.Items[N].Dims := nil;
    if IsOp('(') then
    begin
      Next;
      D.Items[N].IsArray := True;
      if not IsOp(')') then
      begin
        M := 0;
        while True do
        begin
          SetLength(D.Items[N].Dims, M + 1);
          D.Items[N].Dims[M] := ParseExpr;
          Inc(M);
          if IsOp(',') then
            Next
          else
            Break;
        end;
      end;
      ExpectOp(')', 1006);
    end
    else if RequireDims then
      Fail(1005);
    Inc(N);
    if IsOp(',') then
      Next
    else
      Break;
  end;
end;

function TParser.ParseDim: TStmt;
begin
  Next; // DIM
  Result := ParseDimList(False);
end;

function TParser.ParseReDim: TStmt;
var
  D: TDimStmt;
  R: TReDimStmt;
  K: Integer;
  Pres: Boolean;
begin
  Next; // REDIM
  Pres := AcceptKw('PRESERVE');
  D := ParseDimList(True);
  R := TReDimStmt.Create;
  R.Preserve := Pres;
  SetLength(R.Items, Length(D.Items));
  for K := 0 to High(D.Items) do
    R.Items[K] := D.Items[K];
  D.Free;
  Result := R;
end;

function TParser.ParseConst: TStmt;
var
  C: TConstStmt;
  N: Integer;
  T: TToken;
begin
  Next; // CONST
  C := TConstStmt.Create;
  Result := C;
  N := 0;
  while True do
  begin
    T := ExpectIdent;
    ExpectOp('=', 1011);
    SetLength(C.Items, N + 1);
    C.Items[N].Name := T.Text;
    C.Items[N].Key := T.Upper;
    C.Items[N].Value := ParseExpr;
    Inc(N);
    if IsOp(',') then
      Next
    else
      Break;
  end;
end;

procedure TParser.ParseProc(IsPublic, IsDefault: Boolean);
var
  P: TVBSProc;
  T: TToken;
  EndWord: string;
  N: Integer;
begin
  P := TVBSProc.Create;
  P.IsPublic := IsPublic;
  P.IsDefault := IsDefault;
  P.Line := Cur.Line;
  try
    if IsKw('SUB') then
    begin
      P.Kind := pkSub;
      EndWord := 'SUB';
      Next;
    end
    else if IsKw('FUNCTION') then
    begin
      P.Kind := pkFunction;
      EndWord := 'FUNCTION';
      Next;
    end
    else if IsKw('PROPERTY') then
    begin
      EndWord := 'PROPERTY';
      Next;
      if IsKw('GET') then P.Kind := pkPropGet
      else if IsKw('LET') then P.Kind := pkPropLet
      else if IsKw('SET') then P.Kind := pkPropSet
      else Fail(1049);
      Next;
    end
    else
    begin
      Fail(1024);
      EndWord := '';
    end;
    T := ExpectIdent;
    P.Name := T.Text;
    P.Key := T.Upper;
    N := 0;
    if IsOp('(') then
    begin
      Next;
      if not IsOp(')') then
      begin
        while True do
        begin
          SetLength(P.Params, N + 1);
          P.Params[N].ByRef := True;
          if IsKw('BYVAL') then
          begin
            P.Params[N].ByRef := False;
            Next;
          end
          else if IsKw('BYREF') then
            Next;
          T := ExpectIdent;
          P.Params[N].Name := T.Text;
          P.Params[N].Key := T.Upper;
          if IsOp('(') then
          begin
            Next;
            ExpectOp(')', 1006);
          end;
          Inc(N);
          if IsOp(',') then
            Next
          else
            Break;
        end;
      end;
      ExpectOp(')', 1006);
    end;
    EndStmt;
    FreeAndNil(P.Body);
    P.Body := ParseBlock(['END ' + EndWord]);
    Next; // END
    Next; // SUB / FUNCTION / PROPERTY
  except
    P.Free;
    raise;
  end;
  if FClass <> nil then
  begin
    FClass.Procs.Add(P);
    case P.Kind of
      pkSub, pkFunction: FClass.Methods.AddOrSetValue(P.Key, P);
      pkPropGet: FClass.PropGet.AddOrSetValue(P.Key, P);
      pkPropLet: FClass.PropLet.AddOrSetValue(P.Key, P);
      pkPropSet: FClass.PropSet.AddOrSetValue(P.Key, P);
    end;
    if IsDefault then
      FClass.DefaultKey := P.Key;
  end
  else
    FProg.Procs.Add(P);
end;

procedure TParser.ParseClassMember;
var
  Pub, Def: Boolean;
  D: TDimStmt;
  K: Integer;
  St: TStmt;
begin
  Pub := True;
  Def := False;
  if IsKw('PUBLIC') or IsKw('PRIVATE') then
  begin
    Pub := IsKw('PUBLIC');
    Next;
  end
  else if IsKw('DIM') then
  begin
    Pub := False;
    Next;
    D := ParseDimList(False);
    for K := 0 to High(D.Items) do
      FClass.Fields.AddOrSetValue(D.Items[K].Key, False);
    D.Free;
    Exit;
  end;
  if IsKw('DEFAULT') then
  begin
    Def := True;
    Next;
  end;
  if IsKw('SUB') or IsKw('FUNCTION') or IsKw('PROPERTY') then
  begin
    ParseProc(Pub, Def);
    Exit;
  end;
  if IsKw('CONST') then
  begin
    St := ParseConst;
    FClass.InitStmts.Add(St);
    Exit;
  end;
  if Cur.Kind = tkIdent then
  begin
    D := ParseDimList(False);
    for K := 0 to High(D.Items) do
      FClass.Fields.AddOrSetValue(D.Items[K].Key, Pub);
    D.Free;
    Exit;
  end;
  Fail(1024);
end;

procedure TParser.ParseClass;
var
  C: TVBSClassDef;
  T: TToken;
  Saved: TVBSClassDef;
begin
  Next; // CLASS
  T := ExpectIdent;
  C := TVBSClassDef.Create;
  C.Name := T.Text;
  C.Key := T.Upper;
  FProg.Classes.Add(C);
  EndStmt;
  Saved := FClass;
  FClass := C;
  try
    while True do
    begin
      SkipBlank;
      if Cur.Kind = tkEOF then
        Fail(1014);
      if IsKw('END') and PeekKw(1, 'CLASS') then
      begin
        Next;
        Next;
        Break;
      end;
      ParseClassMember;
      EndStmt;
    end;
  finally
    FClass := Saved;
  end;
end;

function TParser.ParseSimple: TStmt;
var
  E, V: TExpr;
  A: TAssignStmt;
  C: TCallStmt;
begin
  E := ParsePostfix(True);
  if IsOp('=') then
  begin
    if not ((E is TIdentExpr) or (E is TMemberExpr)) then
    begin
      E.Free;
      Fail(1024);
    end;
    Next;
    V := ParseExpr;
    A := TAssignStmt.Create;
    A.Target := E;
    A.Value := V;
    Exit(A);
  end;
  C := TCallStmt.Create;
  C.Expr := E;
  Result := C;
end;

function TParser.ParseStatement: TStmt;
var
  T: TToken;
  U: string;
  A: TAssignStmt;
  C: TCallStmt;
  O: TOnErrorStmt;
  X: TExitStmt;
  Er: TEraseStmt;
  Tgt, V: TExpr;
  Pub: Boolean;
begin
  T := Cur;
  Result := nil;
  if T.Kind <> tkIdent then
  begin
    if (T.Kind = tkOp) and (T.Text = '.') then
      Result := ParseSimple
    else
      Fail(1024);
  end
  else
  begin
    U := T.Upper;
    if U = 'DIM' then Result := ParseDim
    else if U = 'REDIM' then Result := ParseReDim
    else if U = 'CONST' then Result := ParseConst
    else if U = 'IF' then Result := ParseIf
    else if U = 'FOR' then Result := ParseFor
    else if U = 'DO' then Result := ParseDo
    else if U = 'WHILE' then Result := ParseWhile
    else if U = 'SELECT' then Result := ParseSelect
    else if U = 'WITH' then Result := ParseWith
    else if (U = 'SUB') or (U = 'FUNCTION') then
    begin
      if FClass <> nil then Fail(1024);
      ParseProc(True, False);
    end
    else if U = 'CLASS' then
      ParseClass
    else if (U = 'PUBLIC') or (U = 'PRIVATE') then
    begin
      Pub := U = 'PUBLIC';
      if PeekKw(1, 'SUB') or PeekKw(1, 'FUNCTION') or PeekKw(1, 'PROPERTY') then
      begin
        Next;
        ParseProc(Pub, False);
      end
      else if PeekKw(1, 'CONST') then
      begin
        Next;
        Result := ParseConst;
      end
      else
      begin
        Next;
        Result := ParseDimList(False);
      end;
    end
    else if (U = 'DEFAULT') then
    begin
      Next;
      ParseProc(True, True);
    end
    else if U = 'SET' then
    begin
      Next;
      Tgt := ParsePostfix(False);
      if not ((Tgt is TIdentExpr) or (Tgt is TMemberExpr)) then
      begin
        Tgt.Free;
        Fail(1024);
      end;
      if not IsOp('=') then
      begin
        Tgt.Free;
        Fail(1011);
      end;
      Next;
      V := ParseExpr;
      A := TAssignStmt.Create;
      A.Target := Tgt;
      A.Value := V;
      A.IsSet := True;
      Result := A;
    end
    else if U = 'CALL' then
    begin
      Next;
      C := TCallStmt.Create;
      C.Expr := ParsePostfix(False);
      Result := C;
    end
    else if U = 'EXIT' then
    begin
      Next;
      X := TExitStmt.Create;
      Result := X;
      if IsKw('FOR') then X.Signal := sgExitFor
      else if IsKw('DO') then X.Signal := sgExitDo
      else if IsKw('FUNCTION') then X.Signal := sgExitFunction
      else if IsKw('SUB') then X.Signal := sgExitSub
      else if IsKw('PROPERTY') then X.Signal := sgExitProperty
      else Fail(1039);
      Next;
    end
    else if U = 'ON' then
    begin
      Next;
      ExpectKw('ERROR', 1024);
      O := TOnErrorStmt.Create;
      Result := O;
      if IsKw('RESUME') then
      begin
        Next;
        ExpectKw('NEXT', 1020);
        O.ResumeNext := True;
      end
      else if IsKw('GOTO') then
      begin
        Next;
        if (Cur.Kind <> tkNumber) then
          Fail(1026);
        Next;
        O.ResumeNext := False;
      end
      else
        Fail(1024);
    end
    else if U = 'OPTION' then
    begin
      Next;
      if IsKw('EXPLICIT') then
        FProg.OptionExplicit := True
      else if not IsKw('COMPARE') then
        Fail(1024)
      else
      begin
        // Option Compare Binary/Text: only skipped
      end;
      Next;
      if (Cur.Kind = tkIdent) then
        Next;
      Result := TNopStmt.Create;
    end
    else if U = 'ERASE' then
    begin
      Next;
      T := ExpectIdent;
      Er := TEraseStmt.Create;
      Er.Key := T.Upper;
      Result := Er;
    end
    else if U = 'STOP' then
    begin
      Next;
      Result := TNopStmt.Create;
    end
    else if U = 'PROPERTY' then
      Fail(1048)
    else
      Result := ParseSimple;
  end;
  if Result <> nil then
  begin
    Result.Line := T.Line;
    Result.Col := T.Col;
  end;
end;

function TParser.Run: TVBSProgram;
var
  S: TStmt;
begin
  FProg := TVBSProgram.Create;
  Result := FProg;
  try
    while True do
    begin
      SkipBlank;
      if Cur.Kind = tkEOF then
        Break;
      S := ParseStatement;
      if S <> nil then
        FProg.Stmts.Add(S);
      EndStmt;
    end;
  except
    FProg.Free;
    raise;
  end;
end;

function TParser.RunExpr: TExpr;
begin
  SkipBlank;
  Result := ParseExpr;
  try
    SkipBlank;
    if Cur.Kind <> tkEOF then
      Fail(1025);
  except
    Result.Free;
    raise;
  end;
end;

function ParseProgram(const Src: string): TVBSProgram;
var
  P: TParser;
begin
  P := TParser.Create(Src);
  try
    Result := P.Run;
  finally
    P.Free;
  end;
end;

function ParseExpression(const Src: string): TExpr;
var
  P: TParser;
begin
  P := TParser.Create(Src);
  try
    Result := P.RunExpr;
  finally
    P.Free;
  end;
end;

initialization
  ParseProgramHook := ParseProgram;
  ParseExprHook := ParseExpression;

end.
