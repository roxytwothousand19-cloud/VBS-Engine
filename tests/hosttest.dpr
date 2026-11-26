program hosttest;

{ Calls the event handlers in a host script (default: tests\scripts.txt) the way
  the host application would, with mock objects for what the host supplies
  (Database, Fields, StudyFields, Attributes, ...).

  Every member call on a mock is written to a log, so each test case shows
  which host calls the script made. Return values are configured per case.

  usage: hosttest [script-file] }

{$IFDEF FPC}
  {$MODE DELPHI}
  {$H+}
{$ENDIF}
{$APPTYPE CONSOLE}

uses
  SysUtils, Classes, Variants, Generics.Collections,
  VBS.Core in '..\src\VBS.Core.pas',
  VBS.Lexer in '..\src\VBS.Lexer.pas',
  VBS.Interp in '..\src\VBS.Interp.pas',
  VBS.Parser in '..\src\VBS.Parser.pas',
  VBS.Lib in '..\src\VBS.Lib.pas',
  VBS.Objects in '..\src\VBS.Objects.pas',
  VBS.Engine in '..\src\VBS.Engine.pas';

type
  { A mock host object. Plain objects log every call and return what was set
    with Returns(). A collection (Fields) creates its items on first access;
    an item's default member is its Value. }
  TMock = class(TVBSNativeObject)
  private
    FName: string;
    FValues: TDictionary<string, Variant>;
    FItems: TDictionary<string, TMock>;   // kept alive by Keep
    FItemNames: TStringList;
    FCollection: Boolean;
    FQuietGets: Boolean;
  protected
    function CallMember(const Name: string; Kind: TMemberKind;
      const Args: array of Variant): Variant; override;
    function GetTypeName: string; override;
  public
    constructor Create(const AName: string; ACollection: Boolean = False);
    destructor Destroy; override;
    function Returns(const Member: string; const Value: Variant): TMock;
    function Item(const AName: string): TMock;
    function Value(const Member: string): Variant;
    function Disp: IDispatch;
  end;

  THooks = class
    procedure MsgBox(Sender: TObject; const Prompt: string; Buttons: Integer;
      const Title: string; var Result: Integer);
  end;

var
  Log: TStringList;
  Keep: TList<IInterface>;   // keeps the mocks of the current case alive
  Hooks: THooks;
  ScriptText: string;
  LastError: Integer;
  Fails: Integer = 0;
  Passes: Integer = 0;

function Show(const V: Variant): string;
begin
  case VarType(V) and varTypeMask of
    varEmpty: Result := 'Empty';
    varNull: Result := 'Null';
    varDispatch, varUnknown: Result := '[object]';
    varBoolean: if V then Result := 'True' else Result := 'False';
    varDate: Result := '#' + DateTimeToStr(VarToDateTime(V)) + '#';
  else
    if VarIsArray(V) then
      Result := '[array]'
    else if VarIsStr(V) then
      Result := '"' + VarToStr(V) + '"'
    else
      Result := VarToStr(V);
  end;
end;

function ShowArgs(const Args: array of Variant; Count: Integer): string;
var
  I: Integer;
begin
  Result := '';
  for I := 0 to Count - 1 do
  begin
    if I > 0 then Result := Result + ', ';
    Result := Result + Show(Args[I]);
  end;
  Result := '(' + Result + ')';
end;

{ TMock }

constructor TMock.Create(const AName: string; ACollection: Boolean);
begin
  inherited Create;
  FName := AName;
  FCollection := ACollection;
  FValues := TDictionary<string, Variant>.Create;
  FItems := TDictionary<string, TMock>.Create;
  FItemNames := TStringList.Create;
  Keep.Add(Self as IInterface);
end;

destructor TMock.Destroy;
begin
  FItemNames.Free;
  FItems.Free;
  FValues.Free;
  inherited;
end;

function TMock.Disp: IDispatch;
begin
  Result := Self;
end;

function TMock.Returns(const Member: string; const Value: Variant): TMock;
begin
  FValues.AddOrSetValue(LowerCase(Member), Value);
  Result := Self;
end;

function TMock.Value(const Member: string): Variant;
begin
  if not FValues.TryGetValue(LowerCase(Member), Result) then
    Result := Unassigned;
end;

function TMock.Item(const AName: string): TMock;
begin
  if not FItems.TryGetValue(LowerCase(AName), Result) then
  begin
    Result := TMock.Create(FName + '("' + AName + '")');
    Result.FQuietGets := True;
    Result.Returns('Value', Null);
    FItems.Add(LowerCase(AName), Result);
    FItemNames.Add(AName);
  end;
end;

function TMock.GetTypeName: string;
begin
  Result := FName;
end;

function TMock.CallMember(const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
var
  Key: string;
  N: Integer;
begin
  Result := Unassigned;
  Key := LowerCase(Name);
  N := Length(Args);

  if FCollection then
  begin
    if ((Key = '') or (Key = 'item')) and (N >= 1) then
    begin
      if Kind = mkGet then
      begin
        if VarIsNumeric(Args[0]) then
          Result := Item(FItemNames[Integer(Args[0])]).Disp
        else
          Result := Item(VarToStr(Args[0])).Disp;
      end
      else
      begin
        // Fields("X") = v  (default member of the item)
        Item(VarToStr(Args[0])).Returns('Value', Args[N - 1]);
        Log.Add(Format('  %s("%s") = %s', [FName, VarToStr(Args[0]), Show(Args[N - 1])]));
      end;
      Exit;
    end;
    if Key = 'exists' then
      Exit(FItems.ContainsKey(LowerCase(VarToStr(Args[0]))));
    if Key = 'count' then
      Exit(FItemNames.Count);
    MemberNotFound(Name);
  end;

  if Kind in [mkLet, mkSet] then
  begin
    if Key = '' then Key := 'value';
    FValues.AddOrSetValue(Key, Args[N - 1]);
    if N > 1 then
      Log.Add(Format('  %s.%s%s = %s', [FName, Name, ShowArgs(Args, N - 1), Show(Args[N - 1])]))
    else
      Log.Add(Format('  %s.%s = %s', [FName, Name, Show(Args[N - 1])]));
    Exit;
  end;

  if (Key = '') and (N = 0) then
    Key := 'value';
  if not FQuietGets then
    Log.Add(Format('  %s.%s%s', [FName, Name, ShowArgs(Args, N)]));
  if not FValues.TryGetValue(Key, Result) then
    Result := Unassigned;
end;

{ THooks }

procedure THooks.MsgBox(Sender: TObject; const Prompt: string; Buttons: Integer;
  const Title: string; var Result: Integer);
begin
  Log.Add('  MsgBox ' + Show(StringReplace(Prompt, #13, ' | ', [rfReplaceAll])));
  if (Buttons and 7) in [3, 4] then
    Result := 6   // vbYes
  else
    Result := 1;  // vbOK
end;

{ test helpers }

procedure Check(const What: string; Cond: Boolean);
begin
  if Cond then
  begin
    Writeln('  PASS  ', What);
    Inc(Passes);
  end
  else
  begin
    Writeln('  FAIL  ', What);
    Inc(Fails);
  end;
end;

function Logged(const Part: string): Boolean;
var
  S: string;
begin
  Result := False;
  for S in Log do
    if Pos(LowerCase(Part), LowerCase(S)) > 0 then
      Exit(True);
end;

type
  { The host objects every case gets as globals. }
  THost = record
    Engine: TVBSEngine;
    Database, Properties, StudyFields, PatientFields, ObjectFields: TMock;
  end;

function BeginCase(const Title: string): THost;
begin
  Writeln;
  Writeln('=== ', Title);
  Log.Clear;
  Keep.Clear;
  LastError := 0;

  Result.Engine := TVBSEngine.Create;
  Result.Engine.RaiseErrors := True;
  Result.Engine.OnMsgBox := Hooks.MsgBox;
  Result.Engine.AddCode(ScriptText);

  Result.Properties := TMock.Create('Database.Properties').Returns('Configured', False);
  Result.Database := TMock.Create('Database').Returns('Properties', Result.Properties.Disp);
  Result.StudyFields := TMock.Create('StudyFields', True);
  Result.PatientFields := TMock.Create('PatientFields', True);
  Result.ObjectFields := TMock.Create('ObjectFields', True);
  Result.Engine.AddObject('Database', Result.Database.Disp);
  Result.Engine.AddObject('StudyFields', Result.StudyFields.Disp);
  Result.Engine.AddObject('PatientFields', Result.PatientFields.Disp);
  Result.Engine.AddObject('ObjectFields', Result.ObjectFields.Disp);
  Result.Engine.AddValue('CurrentUserName', 'tester');
end;

procedure Exec(const H: THost; const Statement: string);
begin
  Log.Add('> ' + Statement);
  try
    H.Engine.ExecuteStatement(Statement);
  except
    on E: EVBSError do
    begin
      LastError := E.Number;
      Log.Add(Format('  ! fout %d: %s', [E.Number, E.Message]));
    end;
  end;
end;

procedure EndCase(var H: THost);
var
  S: string;
begin
  Writeln('  -- log:');
  for S in Log do
    Writeln('  ', S);
  FreeAndNil(H.Engine);
  Keep.Clear;
end;

{ Creates TestDOM in the script: a real MSHTML document, like the host passes. }
procedure MakeDOM(const H: THost; const BodyAttrs, Body: string);
var
  Html: string;
begin
  Html := '<html><body ' + BodyAttrs + '>' + Body + '</body></html>';
  H.Engine.ExecuteStatement('Set TestDOM = CreateObject("htmlfile")');
  H.Engine.ExecuteStatement('TestDOM.write "' + StringReplace(Html, '"', '""', [rfReplaceAll]) + '"');
  H.Engine.ExecuteStatement('TestDOM.close');
end;

{ ===== test cases ===== }

procedure TestStudyScroll;
var
  H: THost;
  F: TMock;
begin
  H := BeginCase('OnStudyScroll: _Properties tonen, Supervisor verbergen');
  F := TMock.Create('Fields', True);
  F.Item('_Properties');
  F.Item('Supervisor');
  H.Engine.AddObject('TestFields', F.Disp);
  Exec(H, 'OnStudyScroll TestFields');
  Check('geen fout', LastError = 0);
  Check('_Properties.Visible = True', F.Item('_Properties').Value('Visible') = True);
  Check('Supervisor.Visible = False', F.Item('Supervisor').Value('Visible') = False);
  EndCase(H);

  H := BeginCase('OnStudyScroll: velden ontbreken');
  F := TMock.Create('Fields', True);
  H.Engine.AddObject('TestFields', F.Disp);
  Exec(H, 'OnStudyScroll TestFields');
  Check('geen fout', LastError = 0);
  Check('niets aangepast', not Logged('Visible'));
  EndCase(H);
end;

procedure TestDicomMove;
var
  H: THost;
  F, A: TMock;
begin
  H := BeginCase('DicomQRMoveItem: Attributes.Add met &H-getallen');
  F := TMock.Create('Fields', True);
  A := TMock.Create('Attributes');
  H.Engine.AddObject('TestFields', F.Disp);
  H.Engine.AddObject('TestAttributes', A.Disp);
  Exec(H, 'TestResult = DicomQRMoveItem("AE_TEST", TestAttributes, TestFields)');
  Check('geen fout', LastError = 0);
  Check('resultaat = True', H.Engine.Eval('TestResult') = True);
  Check('Attributes.Add(8, 35, ...) aangeroepen', Logged('Attributes.Add(8, 35, "'));
  Check('WriteToLog aangeroepen', Logged('Database.WriteToLog("Entered DicomQRMoveItem")'));
  EndCase(H);
end;

procedure TestRelocate;
var
  H: THost;
  F: TMock;
begin
  H := BeginCase('OnBeforeRelocateStudy: verplaatsen wordt geweigerd');
  F := TMock.Create('Fields', True);
  F.Item('Study_ID').Returns('Value', '1001');
  H.Engine.AddObject('TestFields', F.Disp);
  Exec(H, 'OnBeforeRelocateStudy "P123", TestFields');
  Check('fout 2 "U mag niet verplaatsen."', (LastError = 2) and Logged('U mag niet verplaatsen.'));
  EndCase(H);
end;

procedure TestMessages;
var
  H: THost;
  F: TMock;
begin
  H := BeginCase('OnMessageSent SCREENC19: status HL7CDASEND');
  F := TMock.Create('AStudyFields', True);
  F.Item('Study_ID').Returns('Value', '1001');
  H.Engine.AddObject('TestFields', F.Disp);
  Exec(H, 'OnMessageSent "SCREENC19", TestFields, "<Response/>"');
  Check('geen fout', LastError = 0);
  Check('State = "HL7CDASEND"', F.Item('State').Value('Value') = 'HL7CDASEND');
  Check('Properties.Configured("RM_ScreenIT_DKS") gevraagd',
    Logged('Database.Properties.Configured("RM_ScreenIT_DKS")'));
  EndCase(H);

  H := BeginCase('OnMessageFailed SCREENC20: status HC_MSGFAIL');
  F := TMock.Create('AStudyFields', True);
  F.Item('Study_ID').Returns('Value', '1001');
  H.Engine.AddObject('TestFields', F.Disp);
  Exec(H, 'OnMessageFailed "SCREENC20", TestFields, "<Error>timeout</Error>"');
  Check('geen fout', LastError = 0);
  Check('State = "HC_MSGFAIL"', F.Item('State').Value('Value') = 'HC_MSGFAIL');
  Check('RM_Error gestart (Configured gevraagd)',
    Logged('Database.Properties.Configured("RM_ScreenIT_DKS")'));
  EndCase(H);
end;

procedure TestAuthorize;
var
  H: THost;
  F: TMock;
begin
  H := BeginCase('OnAuthorizeStudy: DICA zonder arts wordt geweigerd');
  F := TMock.Create('Fields', True);
  F.Item('Study_ID').Returns('Value', '1001');
  H.Engine.AddObject('TestFields', F.Disp);
  MakeDOM(H, '', '<span rvc-code="ASA">ASA 2</span>');
  Exec(H, 'OnAuthorizeStudy TestDOM, TestFields');
  Check('fout 3', LastError = 3);
  Check('MsgBox "Arts is verplicht..."', Logged('MsgBox "Arts is verplicht..."'));
  Check('niets verstuurd', not Logged('StoreMessage'));
  EndCase(H);

  H := BeginCase('OnAuthorizeStudy: DICA met arts wordt klaargezet');
  F := TMock.Create('Fields', True);
  F.Item('Study_ID').Returns('Value', '1001');
  F.Item('Physician').Returns('Value', 'Dr. Test');
  H.Engine.AddObject('TestFields', F.Disp);
  H.Properties.Returns('Configured', True);
  H.Database.Returns('Property', '7');
  H.Database.Returns('ApplyTransformation', '');
  MakeDOM(H, '', '<span rvc-code="ASA">ASA 2</span>');
  Exec(H, 'OnAuthorizeStudy TestDOM, TestFields');
  Check('geen fout', LastError = 0);
  Check('MsgBox "klaargezet"', Logged('is klaargezet voor verzending naar DICA/DGEA'));
  Check('Database.StoreMessage("1001", "DICA1", ...)', Logged('Database.StoreMessage("1001", "DICA1"'));
  EndCase(H);

  H := BeginCase('OnAuthorizeStudy: geen DICA-element, niets te doen');
  F := TMock.Create('Fields', True);
  F.Item('Study_ID').Returns('Value', '1001');
  H.Engine.AddObject('TestFields', F.Disp);
  MakeDOM(H, '', '<p>gewoon verslag</p>');
  Exec(H, 'OnAuthorizeStudy TestDOM, TestFields');
  Check('geen fout', LastError = 0);
  Check('niets verstuurd', not Logged('StoreMessage'));
  EndCase(H);
end;

procedure TestSaveReport;
var
  H: THost;
  F: TMock;
begin
  H := BeginCase('OnSaveReport: Study_Date wordt gevuld');
  F := TMock.Create('Fields', True);
  F.Item('Study_ID').Returns('Value', '1001');
  F.Item('Study_Date');
  H.Engine.AddObject('TestFields', F.Disp);
  MakeDOM(H, 'study-id="1001"', '<p>verslag</p>');
  Exec(H, 'OnSaveReport TestDOM, TestFields');
  Check('geen fout', LastError = 0);
  Check('Study_Date is een datum', VarType(F.Item('Study_Date').Value('Value')) = varDate);
  EndCase(H);
end;

var
  FileName: string;
  SL: TStringList;
begin
  Log := TStringList.Create;
  Keep := TList<IInterface>.Create;
  Hooks := THooks.Create;
  try
    if ParamCount >= 1 then
      FileName := ParamStr(1)
    else
      FileName := 'tests\scripts.txt';
    SL := TStringList.Create;
    try
      SL.LoadFromFile(FileName);
      ScriptText := SL.Text;
    finally
      SL.Free;
    end;
    Writeln('Script: ', FileName);

    try
      TestStudyScroll;
      TestDicomMove;
      TestRelocate;
      TestMessages;
      TestAuthorize;
      TestSaveReport;
    except
      on E: Exception do
      begin
        Writeln('ONVERWACHTE FOUT: ', E.ClassName, ': ', E.Message);
        Inc(Fails);
      end;
    end;

    Writeln;
    Writeln(Format('%d geslaagd, %d mislukt', [Passes, Fails]));
  finally
    Keep.Free;
    Hooks.Free;
    Log.Free;
  end;
  if Fails > 0 then
    Halt(1);
end.
