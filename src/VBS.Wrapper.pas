unit VBS.Wrapper;

{$I VBS.inc}

{ VBS-Engine - expose an ordinary Delphi/FPC object to scripts via RTTI.

    Engine.AddObject('Person', VBSWrap(Person));          // host keeps ownership
    Engine.AddObject('Report', VBSWrap(TReport.Create, True)); // wrapper frees it

  What a script can reach:

  - published properties (read and write), both compilers. Object properties
    are wrapped in turn; a nil object reads as Nothing. Enumerations read as
    their ordinal, Boolean as True/False, sets as their text ('[a,b]').
  - script methods, both compilers: a published method with the signature
        function Name(const Args: array of Variant): Variant;
    receives the script's arguments as they are.
  - Delphi only (System.Rtti): every public or published method with ordinary
    parameters (integer, float, string, Boolean, enumeration, Variant, object,
    IDispatch), and public properties, including indexed ones (Items(i)).
    Free Pascal 3.2 has no RTTI for method parameters, so there only script
    methods are callable.
  - TStrings: Count, Item/Strings(i) (default member), Add, Clear, Text, For Each.
    TCollection: Count, Items/Item(i) (default member), Add, Clear, For Each.

  The wrapper does not keep the object alive: if the host frees an object a
  script still holds, the next call from the script uses freed memory. Wrap
  with AOwns = True or keep the object alive while scripts run.

  Free Pascal: script methods are found by name in the published method table,
  which carries no signature. A published method with a different signature
  (an event handler such as Button1Click) must not be called from a script;
  set AllowPublishedMethods := False when wrapping such classes (forms). }

interface

uses
  {$IFDEF FPC}
  SysUtils, Classes, Variants, TypInfo, Generics.Collections,
  {$ELSE}
  System.SysUtils, System.Classes, System.Variants, System.TypInfo,
  System.Generics.Collections, System.Rtti,
  {$ENDIF}
  VBS.Core;

type
  /// Signature of a script method (published, callable from both compilers).
  TVBSScriptMethod = function(const Args: array of Variant): Variant of object;

  /// Lets the wrapper (and the host) get the object back from a script value.
  IVBSWrappedObject = interface
    ['{3E1B9C52-8D47-4F0A-B6E3-6C2A41D97F18}']
    function WrappedObject: TObject;
  end;

  TVBSObjectWrapper = class(TVBSNativeObject, IVBSWrappedObject)
  private
    FObject: TObject;
    FOwns: Boolean;
    FAllowPublishedMethods: Boolean;
    FChildren: TDictionary<TObject, IDispatch>;
    function Wrap(Obj: TObject): Variant;
    function TryBuiltin(const Name: string; Kind: TMemberKind;
      const Args: array of Variant; out Res: Variant): Boolean;
    function TryPublishedProp(const Name: string; Kind: TMemberKind;
      const Args: array of Variant; out Res: Variant): Boolean;
    function TryScriptMethod(const Name: string; const Args: array of Variant;
      out Res: Variant): Boolean;
    {$IFNDEF FPC}
    function TryRttiProp(const Name: string; Kind: TMemberKind;
      const Args: array of Variant; out Res: Variant): Boolean;
    function TryRttiMethod(const Name: string; const Args: array of Variant;
      out Res: Variant): Boolean;
    {$ENDIF}
  protected
    function CallMember(const Name: string; Kind: TMemberKind;
      const Args: array of Variant): Variant; override;
    function GetTypeName: string; override;
    function Enumerate: TArray<Variant>; override;
  public
    constructor Create(AObject: TObject; AOwns: Boolean = False);
    destructor Destroy; override;
    function WrappedObject: TObject;
    property AllowPublishedMethods: Boolean read FAllowPublishedMethods write FAllowPublishedMethods;
  end;

/// Wrap an object for Engine.AddObject / as a value passed to Run.
/// nil gives nil (Nothing).
function VBSWrap(Obj: TObject; AOwns: Boolean = False): IDispatch;

/// The object behind a script value made by VBSWrap, or nil.
function VBSUnwrap(const V: Variant): TObject;

implementation

function VBSWrap(Obj: TObject; AOwns: Boolean): IDispatch;
begin
  if Obj = nil then
    Result := nil
  else
    Result := TVBSObjectWrapper.Create(Obj, AOwns);
end;

function VBSUnwrap(const V: Variant): TObject;
var
  W: IVBSWrappedObject;
  U: IUnknown;
begin
  Result := nil;
  if not VIsObject(V) or VIsNothing(V) then
    Exit;
  U := IUnknown(TVarData(V).VUnknown);
  if (U <> nil) and Supports(U, IVBSWrappedObject, W) then
    Result := W.WrappedObject;
end;

{ ---- helpers ---- }

function ArgIndex(const Args: array of Variant; Count: Integer): Integer;
begin
  if Length(Args) < 1 then
    raise EVBSError.Create(450);   // wrong number of arguments
  Result := VToLong(Args[0]);
  if (Result < 0) or (Result >= Count) then
    raise EVBSError.Create(9);     // subscript out of range
end;

function IsBoolType(TI: PTypeInfo): Boolean;
begin
  {$IFDEF FPC}
  Result := TI^.Kind = tkBool;
  {$ELSE}
  Result := (TI = TypeInfo(Boolean)) or (TI = TypeInfo(ByteBool)) or
            (TI = TypeInfo(WordBool)) or (TI = TypeInfo(LongBool));
  {$ENDIF}
end;

function PropTypeInfo(P: PPropInfo): PTypeInfo;
begin
  {$IFDEF FPC}
  Result := P^.PropType;
  {$ELSE}
  Result := P^.PropType^;
  {$ENDIF}
end;

{ TVBSObjectWrapper }

constructor TVBSObjectWrapper.Create(AObject: TObject; AOwns: Boolean);
begin
  inherited Create;
  FObject := AObject;
  FOwns := AOwns;
  FAllowPublishedMethods := True;
  FChildren := TDictionary<TObject, IDispatch>.Create;
end;

destructor TVBSObjectWrapper.Destroy;
begin
  FChildren.Free;
  if FOwns then
    FObject.Free;
  inherited;
end;

function TVBSObjectWrapper.WrappedObject: TObject;
begin
  Result := FObject;
end;

function TVBSObjectWrapper.GetTypeName: string;
begin
  Result := FObject.ClassName;
end;

function TVBSObjectWrapper.Wrap(Obj: TObject): Variant;
var
  D: IDispatch;
begin
  if Obj = nil then
    Exit(VNothing);
  // the same child object gives the same wrapper, so "a Is b" works
  if not FChildren.TryGetValue(Obj, D) then
  begin
    D := TVBSObjectWrapper.Create(Obj, False);
    FChildren.Add(Obj, D);
  end;
  Result := D;
end;

function TVBSObjectWrapper.Enumerate: TArray<Variant>;
var
  I: Integer;
begin
  if FObject is TStrings then
  begin
    SetLength(Result, TStrings(FObject).Count);
    for I := 0 to High(Result) do
      Result[I] := TStrings(FObject)[I];
  end
  else if FObject is TCollection then
  begin
    SetLength(Result, TCollection(FObject).Count);
    for I := 0 to High(Result) do
      Result[I] := Wrap(TCollection(FObject).Items[I]);
  end
  else
    Result := inherited Enumerate;
end;

function TVBSObjectWrapper.TryBuiltin(const Name: string; Kind: TMemberKind;
  const Args: array of Variant; out Res: Variant): Boolean;
var
  S: TStrings;
  C: TCollection;
  N: string;
begin
  Result := True;
  Res := Unassigned;
  N := LowerCase(Name);
  if FObject is TStrings then
  begin
    S := TStrings(FObject);
    if N = 'count' then Res := S.Count
    else if (N = '') or (N = 'item') or (N = 'strings') then
    begin
      if Kind = mkGet then
        Res := S[ArgIndex(Args, S.Count)]
      else
        S[ArgIndex(Args, S.Count)] := VToStr(Args[High(Args)]);
    end
    else if N = 'add' then Res := S.Add(VToStr(Args[0]))
    else if N = 'clear' then S.Clear
    else if N = 'text' then
    begin
      if Kind = mkGet then Res := S.Text else S.Text := VToStr(Args[High(Args)]);
    end
    else
      Result := False;
  end
  else if FObject is TCollection then
  begin
    C := TCollection(FObject);
    if N = 'count' then Res := C.Count
    else if ((N = '') or (N = 'item') or (N = 'items')) and (Kind = mkGet) then
      Res := Wrap(C.Items[ArgIndex(Args, C.Count)])
    else if N = 'add' then Res := Wrap(C.Add)
    else if N = 'clear' then C.Clear
    else
      Result := False;
  end
  else
    Result := False;
end;

function TVBSObjectWrapper.TryPublishedProp(const Name: string; Kind: TMemberKind;
  const Args: array of Variant; out Res: Variant): Boolean;
var
  P: PPropInfo;
  TI: PTypeInfo;
  V: Variant;
  Obj: TObject;
begin
  Result := False;
  Res := Unassigned;
  if Name = '' then Exit;
  P := GetPropInfo(FObject, Name);
  if P = nil then
    Exit;
  TI := PropTypeInfo(P);
  Result := True;
  if Length(Args) > Ord(Kind <> mkGet) then
  begin
    // Obj.Prop(i) / Obj.Prop(i) = v : default member of the property's object
    if (TI^.Kind <> tkClass) or (P^.GetProc = nil) then
      raise EVBSError.Create(450);
    Res := ObjCall(Wrap(GetObjectProp(FObject, P)), '', Kind, Args);
    Exit;
  end;
  if Kind = mkGet then
  begin
    if P^.GetProc = nil then
      raise EVBSError.Create(451, 'Property ' + Name + ' is write-only');
    case TI^.Kind of
      tkClass:
        Res := Wrap(GetObjectProp(FObject, P));
      tkMethod:
        raise EVBSError.Create(438, 'Event property ' + Name + ' is not supported');
      tkEnumeration{$IFDEF FPC}, tkBool{$ENDIF}:
        if IsBoolType(TI) then
          Res := GetOrdProp(FObject, P) <> 0
        else
          Res := VMakeInt(GetOrdProp(FObject, P), False);
    else
      V := GetPropValue(FObject, P, True);
      Res := V;
    end;
  end
  else
  begin
    if P^.SetProc = nil then
      raise EVBSError.Create(450, 'Property ' + Name + ' is read-only');
    V := Args[High(Args)];
    case TI^.Kind of
      tkClass:
        begin
          if VIsNothing(V) then
            Obj := nil
          else
          begin
            Obj := VBSUnwrap(V);
            if (Obj = nil) or not Obj.InheritsFrom(GetTypeData(TI)^.ClassType) then
              raise EVBSError.Create(13);   // type mismatch
          end;
          SetObjectProp(FObject, P, Obj);
        end;
      tkMethod:
        raise EVBSError.Create(438, 'Event property ' + Name + ' is not supported');
      tkEnumeration{$IFDEF FPC}, tkBool{$ENDIF}:
        if VIsString(V) and not VIsNumericValue(V) then
          SetEnumProp(FObject, P, VToStr(V))
        else if IsBoolType(TI) then
          SetOrdProp(FObject, P, Ord(VToBool(V)))
        else
          SetOrdProp(FObject, P, VToLong(V));
      tkInteger, tkChar, tkWChar:
        SetOrdProp(FObject, P, VToLong(V));
      tkInt64:
        SetInt64Prop(FObject, P, VToInt64(V));
      tkFloat:
        SetFloatProp(FObject, P, VToDouble(V));
    else
      if VIsObject(V) then
        raise EVBSError.Create(13);
      if TI^.Kind in [tkString, tkLString, tkWString, tkUString{$IFDEF FPC}, tkAString{$ENDIF}] then
        SetStrProp(FObject, P, VToStr(V))
      else
        SetPropValue(FObject, P, V);
    end;
  end;
end;

function TVBSObjectWrapper.TryScriptMethod(const Name: string;
  const Args: array of Variant; out Res: Variant): Boolean;
var
  M: TMethod;
begin
  Result := False;
  if not FAllowPublishedMethods or (Name = '') then Exit;
  M.Code := FObject.MethodAddress(Name);
  if M.Code = nil then Exit;
  M.Data := FObject;
  Res := TVBSScriptMethod(M)(Args);
  Result := True;
end;

{$IFNDEF FPC}

function VariantToTValue(const V: Variant; PT: TRttiType): TValue;
var
  Obj: TObject;
  D: IDispatch;
begin
  if PT = nil then
    raise EVBSError.Create(13);
  case PT.TypeKind of
    tkInteger, tkInt64, tkChar, tkWChar:
      Result := TValue.FromOrdinal(PT.Handle, VToInt64(V));
    tkEnumeration:
      if PT.Handle = TypeInfo(Boolean) then
        Result := TValue.From<Boolean>(VToBool(V))
      else if VIsString(V) and not VIsNumericValue(V) then
        Result := TValue.FromOrdinal(PT.Handle, GetEnumValue(PT.Handle, VToStr(V)))
      else
        Result := TValue.FromOrdinal(PT.Handle, VToInt64(V));
    tkFloat:
      Result := TValue.From<Extended>(VToDouble(V)).Cast(PT.Handle);
    tkString, tkLString, tkWString, tkUString:
      Result := TValue.From<string>(VToStr(V)).Cast(PT.Handle);
    tkVariant:
      Result := TValue.From<Variant>(V);
    tkClass:
      begin
        if VIsNothing(V) then
          Obj := nil
        else
        begin
          Obj := VBSUnwrap(V);
          if (Obj = nil) or not Obj.InheritsFrom(TRttiInstanceType(PT).MetaclassType) then
            raise EVBSError.Create(13);
        end;
        TValue.Make(@Obj, PT.Handle, Result);
      end;
    tkInterface:
      begin
        if (PT.Handle <> TypeInfo(IDispatch)) and (PT.Handle <> TypeInfo(IInterface)) then
          raise EVBSError.Create(13);
        if VIsNothing(V) then
          D := nil
        else
          D := VToDisp(V);
        TValue.Make(@D, PT.Handle, Result);
      end;
  else
    raise EVBSError.Create(13);
  end;
end;

function TValueToVariant(Owner: TVBSObjectWrapper; const R: TValue): Variant;
var
  D: IDispatch;
begin
  if R.TypeInfo = nil then
    Exit(Unassigned);
  case R.Kind of
    tkClass:
      Result := Owner.Wrap(R.AsObject);
    tkEnumeration:
      if R.TypeInfo = TypeInfo(Boolean) then
        Result := R.AsBoolean
      else
        Result := VMakeInt(R.AsOrdinal, False);
    tkInterface:
      if Supports(R.AsInterface, IDispatch, D) then
        Result := D
      else
        Result := VNothing;
    tkInteger, tkInt64:
      Result := VMakeInt(R.AsOrdinal, False);
    tkMethod, tkPointer, tkProcedure, tkRecord, tkArray, tkDynArray:
      raise EVBSError.Create(13);
  else
    Result := R.AsVariant;
  end;
end;

function TVBSObjectWrapper.TryRttiProp(const Name: string; Kind: TMemberKind;
  const Args: array of Variant; out Res: Variant): Boolean;
var
  Ctx: TRttiContext;
  T: TRttiType;
  P: TRttiProperty;
  IP: TRttiIndexedProperty;
  Ps: TArray<TRttiParameter>;
  Idx: TArray<TValue>;
  NIdx, I: Integer;
begin
  Result := False;
  Res := Unassigned;
  if Name = '' then Exit;
  Ctx := TRttiContext.Create;
  T := Ctx.GetType(FObject.ClassType);

  P := T.GetProperty(Name);
  if (P <> nil) and (P.Visibility in [mvPublic, mvPublished]) and
     (Length(Args) = Ord(Kind <> mkGet)) then
  begin
    Result := True;
    if Kind = mkGet then
    begin
      if not P.IsReadable then raise EVBSError.Create(451);
      Res := TValueToVariant(Self, P.GetValue(FObject));
    end
    else
    begin
      if not P.IsWritable then raise EVBSError.Create(450);
      P.SetValue(FObject, VariantToTValue(Args[High(Args)], P.PropertyType));
    end;
    Exit;
  end;

  IP := T.GetIndexedProperty(Name);
  if (IP = nil) or not (IP.Visibility in [mvPublic, mvPublished]) then
    Exit;
  NIdx := Length(Args) - Ord(Kind <> mkGet);
  if IP.IsReadable then
    Ps := IP.ReadMethod.GetParameters
  else
    Ps := IP.WriteMethod.GetParameters;
  if NIdx <> Length(Ps) - Ord(not IP.IsReadable) then
    Exit;
  SetLength(Idx, NIdx);
  for I := 0 to NIdx - 1 do
    Idx[I] := VariantToTValue(Args[I], Ps[I].ParamType);
  Result := True;
  if Kind = mkGet then
  begin
    if not IP.IsReadable then raise EVBSError.Create(451);
    Res := TValueToVariant(Self, IP.GetValue(FObject, Idx));
  end
  else
  begin
    if not IP.IsWritable then raise EVBSError.Create(450);
    IP.SetValue(FObject, Idx, VariantToTValue(Args[High(Args)], IP.PropertyType));
  end;
end;

function TVBSObjectWrapper.TryRttiMethod(const Name: string;
  const Args: array of Variant; out Res: Variant): Boolean;
var
  Ctx: TRttiContext;
  T: TRttiType;
  M: TRttiMethod;
  Ps: TArray<TRttiParameter>;
  Vals: TArray<TValue>;
  I: Integer;
  R: TValue;
begin
  Result := False;
  Res := Unassigned;
  if Name = '' then Exit;
  Ctx := TRttiContext.Create;
  T := Ctx.GetType(FObject.ClassType);
  for M in T.GetMethods(Name) do
  begin
    if not (M.Visibility in [mvPublic, mvPublished]) or
       (M.MethodKind in [mkConstructor, mkDestructor, mkClassConstructor, mkClassDestructor,
         mkOperatorOverload]) then
      Continue;
    Ps := M.GetParameters;
    if Length(Ps) <> Length(Args) then
      Continue;
    SetLength(Vals, Length(Ps));
    for I := 0 to High(Ps) do
      Vals[I] := VariantToTValue(Args[I], Ps[I].ParamType);
    if M.IsClassMethod then
      R := M.Invoke(FObject.ClassType, Vals)
    else
      R := M.Invoke(FObject, Vals);
    Res := TValueToVariant(Self, R);
    Exit(True);
  end;
end;

{$ENDIF}

function TVBSObjectWrapper.CallMember(const Name: string; Kind: TMemberKind;
  const Args: array of Variant): Variant;
begin
  if TryBuiltin(Name, Kind, Args, Result) then Exit;
  if TryPublishedProp(Name, Kind, Args, Result) then Exit;
  {$IFNDEF FPC}
  // a published method with the script signature is called directly;
  // Rtti checks the signature first so other published methods go through Invoke
  if (Kind = mkGet) and (Name <> '') then
  begin
    var Ctx := TRttiContext.Create;
    var M := Ctx.GetType(FObject.ClassType).GetMethod(Name);
    if (M <> nil) and (M.Visibility = mvPublished) and (Length(M.GetParameters) = 1) and
       (pfArray in M.GetParameters[0].Flags) and
       ((M.GetParameters[0].ParamType = nil) or
        (M.GetParameters[0].ParamType.Handle = TypeInfo(Variant))) and
       TryScriptMethod(Name, Args, Result) then
      Exit;
  end;
  if TryRttiProp(Name, Kind, Args, Result) then Exit;
  if (Kind = mkGet) and TryRttiMethod(Name, Args, Result) then Exit;
  {$ELSE}
  if (Kind = mkGet) and TryScriptMethod(Name, Args, Result) then Exit;
  {$ENDIF}
  MemberNotFound(Name);
end;

end.
