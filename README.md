# VBS-Engine

Since VBS will be removed from Windows, this is a scripting engine for VBScript written in
pure Delphi. `TVBSEngine` is a drop-in replacement for Microsoft's `TScriptControl`
(`MSScriptControl.ScriptControl`), so existing host code keeps working.

- File I/O: native `Scripting.FileSystemObject` (+ File, Folder, Drive, TextStream)
- Inject any `IDispatch` object (`TAutoObject`, COM objects, ...) with `AddObject`
- Simple: no dependencies besides the RTL, no `vbscript.dll`
- Returns error messages: error number, description, source, line, column and source line
- Same API as `TScriptControl`

## Usage

```pascal
uses VBS.Engine;

var
  VBS: TVBSEngine;
begin
  VBS := TVBSEngine.Create;
  try
    VBS.AddObject('App', MyAutoObject, False);          // inject an object
    VBS.AddCode('Function Add(a, b) : Add = a + b : End Function');
    ShowMessage(VarToStr(VBS.Run('Add', [1, 2])));       // 3
    ShowMessage(VarToStr(VBS.Eval('Add(3, 4) * 2')));    // 14
    VBS.ExecuteStatement('App.Caption = "Hello"');
  except
    on E: EVBSError do
      ShowMessage(Format('%s (%d) at %d:%d', [E.Message, E.Number, E.Line, E.Column]));
  end;
  VBS.Free;
end;
```

| `TScriptControl`                  | `TVBSEngine`                                   |
|-----------------------------------|------------------------------------------------|
| `Language`                        | `Language` (only `VBScript`)                   |
| `Timeout`, `AllowUI`, `UseSafeSubset`, `SitehWnd`, `State` | same                      |
| `Error` (Number, Source, Description, HelpFile, HelpContext, Text, Line, Column, `Clear`) | `Error` |
| `Procedures`, `Modules`           | `Procedures`, `Modules` (`Add`, `Item`, `Global`) |
| `AddCode`, `AddObject`, `Eval`, `ExecuteStatement`, `Run`, `Reset` | same |
| events `Error`, `Timeout`         | `OnError`, `OnTimeout`                         |

Extras: `AddValue`, `RegisterProgID` (your own `CreateObject("My.Thing")` classes in Delphi),
`ExecuteFile`, `RaiseErrors` (set to `False` to poll `Error` instead of catching `EVBSError`),
`MaxCallDepth`, `Arguments` (`WScript.Arguments`), `ExitCode` (`WScript.Quit`) and the events
`OnEcho` (`WScript.Echo`/`StdOut`), `OnMsgBox`, `OnInputBox`.

## Drop-in for MSScriptControl_TLB

Code written against the unit generated from `msscript.ocx` only needs another unit name:

```pascal
uses VBS.ScriptControl;   // was: MSScriptControl_TLB

SC := TScriptControl.Create(nil);
SC.Language := 'VBScript';
SC.AddObject('App', MyAutoObject, False);
SC.AddCode('Function Add(a, b) : Add = a + b : End Function');
V := SC.Eval('Add(1, 2)');
```

`TScriptControl`, `Run(Name, var Parameters: PSafeArray)`, `Error`, `Modules`, `Procedures`,
`CodeObject`, `OnError`/`OnTimeout` and the `IScript*` interfaces have the signatures of the
generated unit. Script errors are raised as `EOleException` with `ErrorCode = $800A0000 + number`.
`TScriptControl` is a `TComponent` (create it in code, it cannot be dropped on a form); the
`TOleServer` proxies and `Co*` classes are not provided. `TVBSEngine` stays available as
`SC.Engine` for the extras. `tests/compattest.dpr` exercises this unit.

## Language support

Everything people actually write in `.vbs` files: `Dim/ReDim [Preserve]/Const/Erase`,
`If/ElseIf/Else` (block and single-line), `For/For Each/Do/While`, `Select Case`,
`Sub/Function` (`ByVal`/`ByRef`), `Class` with `Property Get/Let/Set`, `Default`, `Public/Private`,
`With`, `On Error Resume Next/GoTo 0`, `Err` (`Raise`, `Clear`, ...), `Option Explicit`,
`Eval/Execute/ExecuteGlobal`, `Set`, `New`, `Me`, line continuation `_`, `:`, `Rem`, date literals,
`&H` hex, VBScript's integer/long/double promotion rules and Variant semantics (`Empty`, `Null`,
`Nothing`, binary string compare, banker's rounding ...). About 96 built-in functions and the
`vb*` constants.

Built-in objects for `CreateObject`: `Scripting.FileSystemObject`, `Scripting.Dictionary`,
`VBScript.RegExp`, and the global `WScript` object. Any other ProgID (`WScript.Shell`,
`ADODB.Stream`, `MSXML2.XMLHTTP`, `Excel.Application`, ...) goes through real COM.
With `UseSafeSubset = True` only Dictionary and RegExp can be created.

Not supported (yet): `Class_Terminate`, `GetRef`, `Option Compare Text` (parsed, ignored) and
ByRef arguments through `obj.Method(x)` calls on script classes.

## Notes

- Source: `src/`. Units: `VBS.Core` (value semantics, COM late binding), `VBS.Lexer`,
  `VBS.Parser`, `VBS.Interp` (syntax tree + interpreter), `VBS.Lib` (built-in functions),
  `VBS.Objects` (FSO, Dictionary, RegExp, WScript), `VBS.Engine` (the `TVBSEngine` class).
- Number/date to string conversions follow the system locale like VBScript does
  (`VBS.Core.VFS` holds the `TFormatSettings`).
- Recursion is limited by `MaxCallDepth` (default 300) and raises error 28 *Out of stack space*.
  Raise it only if the host thread has a bigger stack than the default 1 MB.
- `Timeout` (default 10000 ms, `-1` = unlimited) aborts runaway loops with error `VBE_TIMEOUT` (5100).

## Tests

`examples/vbsrun.dpr` runs a `.vbs` file, `tests/apitest.dpr` checks the Delphi API and
`tests/*.vbs` are script tests. The sources compile with Delphi and with Free Pascal/Lazarus:

```
fpc -Mdelphi -Fusrc -FUbuild -FEbuild -obuild/vbsrun.exe examples/vbsrun.dpr
build\vbsrun.exe tests\t2_advanced.vbs
```
