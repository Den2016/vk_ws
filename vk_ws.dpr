library vk_ws;

uses
  ComServ,
  AddInLib in 'AddInLib.pas',
  AddInObj in 'AddInObj.pas',
  IdWebSocketSimpleClient in 'IdWebSocketSimpleClient.pas';

{$E dll}

exports
  DllGetClassObject,
  DllCanUnloadNow,
  DllRegisterServer,
  DllUnregisterServer;

{$R *.RES}

begin
end.
