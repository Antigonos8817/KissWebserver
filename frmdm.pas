unit frmdm;

interface

uses
  System.SysUtils, System.Classes, Data.DB, MemDS, DBAccess, MSAccess, IniFiles, Data.Win.ADODB;

type
  tDMfrm = class(tDataModule)
    ADOConnection: TADOConnection;
    ADOCommand: TADOCommand;
    procedure DataModuleCreate(Sender: TObject);
  private
    { Private-Deklarationen }
    fDatenbank: String;
    FProvider: String;
    fPasswort: String;
    fBenutzerName: String;
    FServer: String;
    fConnectionTimeout: Integer;
    fCommandTimeout: Integer;
  public
    { Public-Deklarationen }
    function GetIstGeoeffnet: Boolean;

    function ADOInit(aQuery: String): tADOQuery;
    function ADOExec(aQry: tADOQuery): tDataset;
    procedure ADOAddParams(aParams: tParameters; aWerte: array of Const);

    function ExecSQL(aQuery: String): tDataset; overload;
    function ExecSQL(Const aQuery: String; aWerte: Array of Const): tDataset; overload;

    function ExecSkalar(aQuery: String): Variant; overload;
    function ExecSkalar(aQuery: String; aWerte: Array of Const): Variant; overload;

    function ExecSkalarStr(aQuery: String): String; overload;
    function ExecSkalarStr(aQuery: String; aWerte: array of Const): String; overload;

    function ExecSQLCmd(aQuery: String): Boolean; overload;
    function ExecSQLCmd(Const aQuery: String; aWerte: Array of Const): Boolean; overload;
  published
    property istGeoeffnet: Boolean read GetIstGeoeffnet;
    property Server: String read FServer write FServer;
    property BenutzerName: String read fBenutzerName write fBenutzerName;
    property Passwort: String read fPasswort write fPasswort;
    property CommandTimeout: Integer read fCommandTimeout write fCommandTimeout;
    property ConnectionTimeout: Integer read fConnectionTimeout write fConnectionTimeout;
  end;

function IsNull(aV: Variant; aVorgabe: Variant): Variant;
function Variant2SQL(aWert: Variant): String;

var
  DP: tDMfrm;

implementation

{%CLASSGROUP 'Vcl.Controls.TControl'}

{$R *.dfm}


Uses
  Variants, Strutils, h_Konstanten;

function IsNull(aV: Variant; aVorgabe: Variant): Variant;
begin
  If VarIsNull(aV) then
    Result := aVorgabe
  else
    Result := aV;
end;

function Variant2SQL(aWert: Variant): String;
Var
  O: TObject;
  MS: tMemorystream;
  S: String;
  b: Byte;
begin
  If VarIsNull(aWert) then
    Result := 'null'
  else
    Case VarType(aWert) and VarTypeMask of
      varOleStr, 273, varUString, varString:
        begin
          Result := '''' + AnsiReplaceStr(aWert, '''', '''''') + '''';
          // Hochkommata als Zeichen müssen verdoppelt werden
          { if Pos('"',Result) > 0 then  // in 2 Hochkommata umwandeln
            Result:=AnsiReplaceStr(Result,'"','''''''''');
            if Pos('`',Result) > 0 then  // mit Hochkomma ersetzen, gibt sonst Fehler von der ADO-Komponente
            Result:=AnsiReplaceStr(Result,'`',''''''); }
        end;
      varBoolean:
        If aWert then
          Result := '1'
        else
          Result := '0';
      varByte, varWord, varLongWord, varInt64, varSmallInt, varShortInt, varInteger:
        Result := IntToStr(aWert);
      varCurrency, varSingle, varDouble:
        Result := AnsiReplaceStr(FloatToStr(aWert), ',', '.');
      // für SQL muss bei Zahlen das amerikanische Format verwendet werden!
      varDate:
        If VarIsNull(aWert) or (aWert = DatumLeer) or (aWert = -700000) then
          Result := 'null'
        else If Frac(aWert) > 0 then // ist die Zeit mit drin
          Result := '''' + DateTimeToStr(aWert) + ''''
        else
          Result := '''' + DateToStr(aWert) + '''';
      275, 276:
        begin // = varObject, kommt nicht vor
          Result := 'null';
        end;
    end { Case };
end;

function tDMfrm.GetIstGeoeffnet: Boolean;
begin
  Result := ADOConnection.Connected;
end;

function tDMfrm.ExecSQL(aQuery: String): tDataset;
begin
  Try
    Result := ADOExec(ADOInit(aQuery));
  except
    on E: Exception do
    begin
      Writeln(E.Message);
      Result := nil;
    end;
  end;
end;

function tDMfrm.ExecSQL(const aQuery: String; aWerte: array of Const): tDataset;
Var
  qryADO: tADOQuery;
begin
  qryADO := ADOInit(aQuery);
  If Assigned(qryADO) then
    If High(aWerte) >= 0 then
      ADOAddParams(qryADO.Parameters, aWerte);

  Result := ADOExec(qryADO);
end;

function tDMfrm.ExecSkalar(aQuery: String): Variant;
Var
  ds: tDataset;
begin
  ds := ExecSQL(aQuery);
  If Assigned(ds) and (ds.RecordCount > 0) and (ds.FieldCount > 0) then
    Result := ds.Fields[0].AsVariant
  else
    Result := null;
  ds.Free;
end;

procedure tDMfrm.ADOAddParams(aParams: tParameters; aWerte: array of Const);
Var
  i: Integer;
begin
  If aParams.Count <> High(aWerte) + 1 then
    Raise Exception.Create('Anzahl der Parameternamen und deren Werte sind unterschiedlich!');

  for i := 0 to High(aWerte) do
    with aWerte[i], aParams[i] do
      case VType of
        vtInteger:
          begin
            DataType := ftInteger;
            Value := VInteger;
          end;
        vtBoolean:
          begin
            DataType := ftBoolean;
            Value := VBoolean;
          end;
        vtChar:
          begin
            DataType := ftString;
            Value := VChar;
          end;
        vtWideChar:
          begin
            DataType := ftString;
            Value := VWideChar;
          end;
        vtExtended:
          begin
            DataType := ftFloat;
            Value := VExtended^;
          end;
        vtString:
          begin
            DataType := ftString;
            Value := VString^;
          end;
        vtAnsiString:
          begin
            DataType := ftString;
            Value := AnsiString(VAnsiString);
          end;
        vtWideString:
          begin
            DataType := ftString;
            Value := WideString(VWideString);
          end;
        vtUnicodeString:
          begin
            DataType := ftString;
            Value := String(VUnicodeString);
          end;
        vtCurrency:
          begin
            DataType := ftCurrency;
            Value := VCurrency^;
          end;
        vtInt64:
          begin
            DataType := ftLargeInt;
            Value := VInt64^;
          end;
        vtVariant:
          Writeln('Varianten als Parameter sind nicht erlaubt!');
      end { Case };
end;

function tDMfrm.ADOExec(aQry: tADOQuery): tDataset;
begin
  Result := nil; // ist sonst bei einer Exception unbesetzt
  If Assigned(aQry) then
  begin
    Try
      aQry.Open;
      Result := aQry;
    except
      On E: Exception do
      begin
        // MainFrm.ExceptionAufgetreten := TRUE;
        Writeln(E.Message);
        Writeln('Bei Ausführung der Anweisung: ' + aQry.SQL.Text);
      end;
    end;
  end;
end;

function tDMfrm.ADOInit(aQuery: String): tADOQuery;
Var
  qry: tADOQuery;
begin
  Result := nil;
  If aQuery <> '' then
  begin
    qry := tADOQuery.Create(Nil);
    qry.Connection := ADOConnection;
    qry.CommandTimeout := ADOConnection.CommandTimeout;
    qry.LockType := ltOptimistic; // Geschwindigkeit * 3 !!!
    qry.SQL.Add(aQuery);

    Result := qry;
  end;
end;

procedure tDMfrm.DataModuleCreate(Sender: TObject);
Var
  i: Integer;
  IniF: tIniFile;
  Srv, Provider, DB: String;
begin
  IniF := tIniFile.Create(ExtractFilepath(ParamStr(0)) + '..\ini\$$$System.ini');
  BenutzerName := IniF.ReadString('ADOConnection', 'Benutzername', 'KissSQL');
  Passwort := IniF.ReadString('ADOConnection', 'Passwort', 'KissSQL');
  ConnectionTimeout := IniF.ReadInteger('ADOConnection', 'ConnectionTimeout', 30);
  CommandTimeout := IniF.ReadInteger('ADOConnection', 'CommandTimeout', 30);
  Server := IniF.ReadString('ADOConnection', 'Server', '');
{$IFDEF Debug}
  DB := 'SchusterTEST'; // vorerst
{$ELSE}
  DB := IniF.ReadString('ADOConnection', 'Datenbank', 'schuster');
{$ENDIF}
  Provider := IniF.ReadString('ADOConnection', 'Provider', 'SQLOLEDB.1');

  Repeat
    Try
      ADOConnection.DefaultDatabase := DB;
      ADOConnection.ConnectionString := 'Provider=' + Provider + ';Persist Security Info=true;Current Language=German;Initial Catalog=schuster';

      If BenutzerName = '' then // Windows-Authentifizierung
        ADOConnection.ConnectionString := ADOConnection.ConnectionString + ';Trusted_Connection=Yes;Integrated Security=SSPI'
      else
        ADOConnection.ConnectionString := ADOConnection.ConnectionString + ';User ID=' + BenutzerName + ';Password=' + Passwort;
      ADOConnection.ConnectionString := ADOConnection.ConnectionString + ';Data Source=' + Server;

      ADOConnection.ConnectionTimeout := ConnectionTimeout;
      ADOConnection.CommandTimeout := CommandTimeout;
      ADOConnection.Connected := TRUE;

      Break;
    except
      On E: Exception do
      begin
        Writeln('Fehler beim Verbinden aufgetreten: '#13#10 + E.Message);
        Exit;
      end { Try };
    end;
  until FALSE;
  IniF.Free;
end;

function tDMfrm.ExecSkalar(aQuery: String; aWerte: array of Const): Variant;
Var
  ds: tDataset;
begin
  ds := ExecSQL(aQuery, aWerte);
  If Assigned(ds) and (ds.FieldCount > 0) then
    Result := ds.Fields[0].AsVariant
  else
    Result := null;
  ds.Free;
end;

function tDMfrm.ExecSkalarStr(aQuery: String): String;
Var
  V: Variant;
begin
  V := ExecSkalar(aQuery);
  If VarIsNull(V) then
    Result := ''
  else
    Case VarType(V) of
      varOleStr,
        varUString,
        varString:
        Result := V;
      varByte, varWord, varLongWord,
        varInt64, varSmallInt, varShortInt,
        varInteger:
        Result := IntToStr(V);
      varCurrency,
        varSingle,
        varDouble:
        Result := FloatToStr(V);
      varDate:
        Result := DateToStr(V);
      varBoolean:
        Result := BoolToStr(V, TRUE);
    else
      Result := '<undefinierter Typ>';
    end;
end;

function tDMfrm.ExecSkalarStr(aQuery: String; aWerte: array of Const): String;
Var
  V: Variant;
begin
  V := ExecSkalar(aQuery, aWerte);
  If VarIsNull(V) then
    Result := ''
  else
    Case VarType(V) of
      varOleStr,
        varUString,
        varString:
        Result := V;
      varByte, varWord, varLongWord,
        varInt64, varSmallInt, varShortInt,
        varInteger:
        Result := IntToStr(V);
      varCurrency,
        varSingle,
        varDouble:
        Result := FloatToStr(V);
      varDate:
        Result := DateToStr(V);
      varBoolean:
        Result := BoolToStr(V, TRUE);
    else
      Result := '<undefinierter Typ>';
    end;
end;

function tDMfrm.ExecSQLCmd(const aQuery: String; aWerte: array of Const): Boolean;
begin
  ADOCommand.Parameters.Clear;
  ADOCommand.CommandText := aQuery;
  ADOCommand.CommandTimeout := ADOConnection.CommandTimeout;
  ADOAddParams(ADOCommand.Parameters, aWerte);
  ADOCommand.Execute;
  Result := TRUE;
end;

function tDMfrm.ExecSQLCmd(aQuery: String): Boolean;
begin
  ADOCommand.CommandText := aQuery;
  ADOCommand.CommandTimeout := ADOConnection.CommandTimeout;
  ADOCommand.Execute;
  Result := TRUE;
end;


end.
