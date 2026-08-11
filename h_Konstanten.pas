unit h_Konstanten;

interface

Const
  Buchstaben: Set of Char = ['A' .. 'Z', 'Ä', 'Ö', 'Ü', 'a' .. 'z', 'ä', 'ö', 'ü', 'ß']; // erweitert um deutsche Vokale und ß am 30.8.11
  Zahlen: Set of Char = ['0' .. '9'];
  ValidZeichen: Set of Char = ['A' .. 'Z', 'a' .. 'z', '0' .. '9', '_'];
  DatumLeer = -999999;

Var
  sysIniName: String = '$$$System.ini';
  Datendatei: String = 'Schuster';
  ArchivDateiUeberschreiben: Boolean = FALSE;

  Servername, Passwort,
    Provider, Benutzer: String;

function GetLocalComputerName: WideString;
procedure CheckVerzeichnis(aVerzeichnis: String);
function ProgrammPfad: String;
function IniPfad: String;
function RechnerIniPfad: String;
function DruckJobPfad: String;
function eMailJobPfad: String;
function ArchivPfad: String;

implementation

USes
  WinApi.Windows,SysUtils;

procedure StrResetLength(var S: WideString);
var
  I: Integer;
begin
  for I := 0 to Length(S) - 1 do
    if S[I + 1] = #0 then
    begin
      SetLength(S, I);
      Exit;
    end;
end;

function GetLocalComputerName: WideString;
var
  Count: DWORD;
begin
  Count := MAX_COMPUTERNAME_LENGTH + 1;
  // set buffer size to MAX_COMPUTERNAME_LENGTH + 2 characters for safety
  { TODO : Win2k solution }
  SetLength(Result, Count);
  if GetComputerName(PChar(Result), Count) then
    StrResetLength(Result)
  else
    Result := '';
end;

procedure CheckVerzeichnis(aVerzeichnis: String);
begin
  if not ForceDirectories(aVerzeichnis) then
    raise Exception.Create('Kann Verzeichnis ' + aVerzeichnis + ' nicht erzeugen!');
end;

function ProgrammPfad: String;
var
  szFileName: array [0 .. MAX_PATH] of Char;
begin
  GetModuleFileName(hInstance, szFileName, MAX_PATH);
  Result := ExtractFilePath(szFileName);
end;

function IniPfad: String;
begin
  Result := ProgrammPfad + '..\Ini\';
end;

function RechnerIniPfad: String;
begin
  Result := IniPfad + GetLocalComputerName + '\';
end;

function DruckJobPfad: String;
begin
  Result := RechnerIniPfad + 'DruckJobs\';
end;

function eMailJobPfad: String;
begin
  Result := RechnerIniPfad + 'eMailJobs\';
end;

function ArchivPfad: String;
begin
  Result:=ProgrammPfad + '..\Archiv\';
end;

end.
