unit ServerConst;

interface

resourcestring
  sPortInUse = '- Fehler: Port %s wird bereits benutzt';
  sPortSet = '- Port set to %s';
  sServerRunning = '- Server bereits gestartet';
  sStartingServer = '- Starte HTTP Server auf Port %d';
  sStoppingServer = '- Stoppe Server';
  sServerStopped = '- Server angehalten';
  sServerNotRunning = '- Server laeuft nicht';
  sInvalidCommand = '- Fehler: Unbekannter Befehl';
  sIndyVersion = '- Indy Version: ';
  sActive = '- Akiv: ';
  sPort = '- Port: ';
  sSessionID = '- Session ID CookieName: ';
  sCommands = 'Verfuegbare Kommandos: ' + slineBreak +
    '   - "start" Server starten'+ slineBreak +
    '   - "stop" Server anhalten'+ slineBreak +
    '   - "set port" Port aendern'+ slineBreak +
    '   - "status" Server-Status'+ slineBreak +
    '   - "help" Kommandes zeigen'+ slineBreak +
    '   - "exit" Server beenden';

const
  cArrow = '->';
  cCommandStart = 'start';
  cCommandStop = 'stop';
  cCommandStatus = 'status';
  cCommandHelp = 'help';
  cCommandSetPort = 'set port';
  cCommandExit = 'exit';

implementation

end.
