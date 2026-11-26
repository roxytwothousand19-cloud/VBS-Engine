program wrappertest;

{ Tests VBS.Wrapper: ordinary classes exposed to scripts via RTTI. }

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
  VBS.Engine in '..\src\VBS.Engine.pas',
  VBS.Wrapper in '..\src\VBS.Wrapper.pas';

type
  TKleur = (kRood, kGroen, kBlauw);

  TAdres = class(TPersistent)
  private
    FPlaats: string;
  published
    property Plaats: string read FPlaats write FPlaats;
  end;

  TRegel = class(TCollectionItem)
  private
    FOmschrijving: string;
  published
    property Omschrijving: string read FOmschrijving write FOmschrijving;
  end;

  TPersoon = class(TPersistent)
  private
    FNaam: string;
    FLeeftijd: Integer;
    FActief: Boolean;
    FKleur: TKleur;
    FSalaris: Double;
    FAdres: TAdres;
    FTags: TStringList;
    FRegels: TCollection;
    FPartner: TPersoon;
  public
    constructor Create(const ANaam: string);
    destructor Destroy; override;
    function Optellen(A, B: Integer): Integer;       // public: Delphi only (System.Rtti)
    property Geheim: string read FNaam;               // public: Delphi only
  published
    property Naam: string read FNaam write FNaam;
    property Leeftijd: Integer read FLeeftijd write FLeeftijd;
    property Actief: Boolean read FActief write FActief;
    property Kleur: TKleur read FKleur write FKleur;
    property Salaris: Double read FSalaris write FSalaris;
    property Adres: TAdres read FAdres;
    property Tags: TStringList read FTags;
    property Regels: TCollection read FRegels;
    property Partner: TPersoon read FPartner write FPartner;
    // script method: works with both compilers
    function Groet(const Args: array of Variant): Variant;
  end;

var
  Vrijgegeven: Integer = 0;
  Fails: Integer = 0;
  Passes: Integer = 0;

constructor TPersoon.Create(const ANaam: string);
begin
  inherited Create;
  FNaam := ANaam;
  FAdres := TAdres.Create;
  FTags := TStringList.Create;
  FRegels := TCollection.Create(TRegel);
end;

destructor TPersoon.Destroy;
begin
  FRegels.Free;
  FTags.Free;
  FAdres.Free;
  Inc(Vrijgegeven);
  inherited;
end;

function TPersoon.Optellen(A, B: Integer): Integer;
begin
  Result := A + B;
end;

function TPersoon.Groet(const Args: array of Variant): Variant;
begin
  if Length(Args) = 0 then
    Result := 'Hallo, ik ben ' + FNaam
  else
    Result := 'Hallo ' + VarToStr(Args[0]) + ', ik ben ' + FNaam;
end;

procedure Check(const What: string; Cond: Boolean);
begin
  if Cond then
  begin
    Writeln('PASS  ', What);
    Inc(Passes);
  end
  else
  begin
    Writeln('FAIL  ', What);
    Inc(Fails);
  end;
end;

function ErrorOf(VBS: TVBSEngine; const Statement: string): Integer;
begin
  Result := 0;
  try
    VBS.ExecuteStatement(Statement);
  except
    on E: EVBSError do Result := E.Number;
  end;
end;

procedure WrapOwned;
var
  D: IDispatch;
begin
  D := VBSWrap(TPersoon.Create('Tijdelijk'), True);
  D := nil;
end;

var
  VBS: TVBSEngine;
  Ann, Bob: TPersoon;
begin
  Ann := TPersoon.Create('Ann');
  Bob := TPersoon.Create('Bob');
  VBS := TVBSEngine.Create;
  try
    VBS.RaiseErrors := True;
    VBS.AddObject('Ann', VBSWrap(Ann));
    VBS.AddObject('Bob', VBSWrap(Bob));

    // string / integer / float
    Check('lezen string', VBS.Eval('Ann.Naam') = 'Ann');
    VBS.ExecuteStatement('Ann.Naam = "Anna"');
    Check('schrijven string', Ann.Naam = 'Anna');
    VBS.ExecuteStatement('Ann.Leeftijd = "41" + 1');
    Check('schrijven integer (met conversie)', Ann.Leeftijd = 42);
    Check('lezen integer', VBS.Eval('Ann.Leeftijd * 2') = 84);
    VBS.ExecuteStatement('Ann.Salaris = 1234.5');
    Check('float', (Ann.Salaris = 1234.5) and (VBS.Eval('Ann.Salaris') = 1234.5));

    // Boolean / enumeration
    VBS.ExecuteStatement('Ann.Actief = True');
    Check('Boolean schrijven', Ann.Actief);
    Check('Boolean lezen', VBS.Eval('TypeName(Ann.Actief)') = 'Boolean');
    Check('Boolean in If', VBS.Eval('Not Ann.Actief') = False);
    VBS.ExecuteStatement('Ann.Kleur = 2');
    Check('enum schrijven als getal', Ann.Kleur = kBlauw);
    VBS.ExecuteStatement('Ann.Kleur = "kGroen"');
    Check('enum schrijven als naam', Ann.Kleur = kGroen);
    Check('enum lezen (ordinaal)', VBS.Eval('Ann.Kleur') = 1);

    // object properties
    VBS.ExecuteStatement('Ann.Adres.Plaats = "Utrecht"');
    Check('sub-object schrijven', Ann.Adres.Plaats = 'Utrecht');
    Check('sub-object lezen', VBS.Eval('Ann.Adres.Plaats') = 'Utrecht');
    Check('zelfde sub-object => Is', VBS.Eval('Ann.Adres Is Ann.Adres') = True);
    Check('nil-object is Nothing', VBS.Eval('Ann.Partner Is Nothing') = True);
    VBS.ExecuteStatement('Set Ann.Partner = Bob');
    Check('Set object-property', Ann.Partner = Bob);
    Check('via object-property lezen', VBS.Eval('Ann.Partner.Naam') = 'Bob');
    VBS.ExecuteStatement('Set Ann.Partner = Nothing');
    Check('Set op Nothing', Ann.Partner = nil);
    Check('verkeerd type => fout 13', ErrorOf(VBS, 'Set Ann.Partner = Ann.Adres') = 13);
    Check('TypeName = klassenaam', VBS.Eval('TypeName(Ann)') = 'TPersoon');

    // script method
    Check('scriptmethode zonder argument', VBS.Eval('Ann.Groet') = 'Hallo, ik ben Anna');
    Check('scriptmethode met argument', VBS.Eval('Ann.Groet("Bob")') = 'Hallo Bob, ik ben Anna');

    // TStrings
    VBS.ExecuteStatement('Ann.Tags.Add "rood" : Ann.Tags.Add "groen"');
    Check('TStrings.Add / Count', (Ann.Tags.Count = 2) and (VBS.Eval('Ann.Tags.Count') = 2));
    Check('TStrings(i) standaardlid', VBS.Eval('Ann.Tags(1)') = 'groen');
    VBS.ExecuteStatement('Ann.Tags(0) = "blauw"');
    Check('TStrings(i) schrijven', Ann.Tags[0] = 'blauw');
    VBS.ExecuteStatement('s = "" : For Each t In Ann.Tags : s = s & t & ";" : Next');
    Check('For Each over TStrings', VBS.Eval('s') = 'blauw;groen;');
    Check('index buiten bereik => fout 9', ErrorOf(VBS, 'x = Ann.Tags(5)') = 9);

    // TCollection
    VBS.ExecuteStatement('Ann.Regels.Add.Omschrijving = "eerste" : Ann.Regels.Add.Omschrijving = "tweede"');
    Check('TCollection.Add', (Ann.Regels.Count = 2) and (TRegel(Ann.Regels.Items[1]).Omschrijving = 'tweede'));
    Check('TCollection(i)', VBS.Eval('Ann.Regels(0).Omschrijving') = 'eerste');
    VBS.ExecuteStatement('s = "" : For Each r In Ann.Regels : s = s & r.Omschrijving & ";" : Next');
    Check('For Each over TCollection', VBS.Eval('s') = 'eerste;tweede;');

    // errors
    Check('onbekend lid => fout 438', ErrorOf(VBS, 'x = Ann.Bestaatniet') = 438);
    Check('read-only property => fout', ErrorOf(VBS, 'Set Ann.Adres = Nothing') <> 0);

    {$IFNDEF FPC}
    // Delphi only: public members via System.Rtti
    Check('public methode (Rtti)', VBS.Eval('Ann.Optellen(2, 3)') = 5);
    Check('public property (Rtti)', VBS.Eval('Ann.Geheim') = 'Anna');
    {$ENDIF}

    // unwrap + ownership
    Check('VBSUnwrap geeft het object terug', VBSUnwrap(VBS.Eval('Ann')) = Ann);
    WrapOwned;   // separate routine: compiler temporaries are released on its exit
    Check('AOwns=True geeft object vrij', Vrijgegeven = 1);
  finally
    VBS.Free;
    Bob.Free;
    Ann.Free;
  end;
  Writeln;
  Writeln(Format('%d geslaagd, %d mislukt', [Passes, Fails]));
  if Fails > 0 then
    Halt(1);
end.
