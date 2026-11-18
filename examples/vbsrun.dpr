program vbsrun;

{ Runs a .vbs file with VBS-Engine:   vbsrun script.vbs [arguments] }

{$IFDEF FPC}
  {$MODE DELPHI}
  {$H+}
{$ENDIF}
{$APPTYPE CONSOLE}

uses
  SysUtils, Classes,
  VBS.Core in '..\src\VBS.Core.pas',
  VBS.Lexer in '..\src\VBS.Lexer.pas',
  VBS.Interp in '..\src\VBS.Interp.pas',
  VBS.Parser in '..\src\VBS.Parser.pas',
  VBS.Lib in '..\src\VBS.Lib.pas',
  VBS.Objects in '..\src\VBS.Objects.pas',
  VBS.Engine in '..\src\VBS.Engine.pas';

var
  Engine: TVBSEngine;
  I: Integer;
begin
  if ParamCount < 1 then
  begin
    Writeln('usage: vbsrun script.vbs [arguments]');
    Halt(2);
  end;
  Engine := TVBSEngine.Create;
  try
    Engine.Timeout := 60000;
    for I := 2 to ParamCount do
      Engine.Arguments.Add(ParamStr(I));
    try
      Engine.ExecuteFile(ParamStr(1));
      Halt(Engine.ExitCode);
    except
      on E: EVBSError do
      begin
        Writeln(ErrOutput, Format('%s(%d, %d) %s: %s (%d)',
          [ParamStr(1), E.Line, E.Column, E.Source, E.Message, E.Number]));
        if E.SourceText <> '' then
          Writeln(ErrOutput, '  ', E.SourceText);
        Halt(1);
      end;
    end;
  finally
    Engine.Free;
  end;
end.
