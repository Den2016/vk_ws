unit AddInObj;

interface

{ *
  Внешнеяя компонента для использования вебсокетов в 1С
  Предоставляет серверную и клиентскую часть.
  Сервер - запускает сервер на заданном порту,
  вызывает событие в 1С при получении данных, 1С может отреагировать
  вызовом метода ServerSend
  Свойство ServerStatus предоставляет статус подключения
  Клиент - подключается к серверу на указанный в параметрах адрес и порт.
  Вызывает события в 1С при успешном подключении, при отключении, при получении
  данных от сервера, можно отправить данные на сервер методом ClientSend
  Свойство ClientStatus предоставляет статус подключения
  * }
uses {Какие библиотеки используем}
  ComServ, ComObj, ActiveX, SysUtils, Windows, AddInLib, Classes,
  IdWebSocketSimpleClient, SyncObjs; // Добавлен SyncObjs для TEvent

const
  c_AddinName = 'vk_ws'; // Имя внешней компоненты

  // Количество свойств
const
  c_PropCount = 5;

  // Идентификаторы свойств
type
  TProperties = (
    propWSPort,
    propServerStatus,
    propClientStatus,
    propClientName,
    propClientReconnectTimeout
  );

  // Имена свойств, видимые из 1С
  // Порядок соблюдайте точно такой же, что и в TProperties
const
  c_PropNames: Array [0 .. c_PropCount - 1, 0 .. 1] of WideString =
    (
    ('WSPort', 'ВСПорт'),
    ('ServerStatus', 'СерверСтатус'),
    ('ClientStatus', 'КлиентСтатус'),
    ('ClientName', 'ИмяКлиента'),
    ('ClientReconnectTimeout', 'КлиентТаймаутПереподключения')
    );

  // Количество методов
const
  c_MethCount = 6;

  // Идентификаторы методов.
type
  TMethods = (methServerStart, methServerStop, methServerSend,
    methClientConnect, methClientDisconnect, methClientSend);

  // Имена методов, видимые из 1С
  // Порядок соблюдайте точно такой же, что и в TMethods
const
  c_MethNames: Array [0 .. c_MethCount - 1, 0 .. 1] of WideString =
    (('ServerStart', 'СерверСтарт'), ('ServerStop', 'СерверСтоп'),
    ('ServerSend', 'СерверОтправить'), ('ClientConnect', 'КлиентПодключить'),
    ('ClientDisconnect', 'КлиентОтключить'), ('ClientSend', 'КлиентОтправить'));

const
  { Нажмите Ctrl-Shift-G чтобы сгенерировать новый уникальный идентификатор GUID }
  CLSID_AddInObject: TGUID = '{23E56CCD-EDD4-4A52-8ECD-43D5CD21DCB1}';

type
  AddInObject = class(TComObject, IDispatch, IInitDone, ILanguageExtender)
  public
    MyThread: TThread;
    g_ErrorMsg: String;
    g_isOpen: Boolean;
    g_client: TIdSimpleWebSocketClient;
    g_client_name: String;
    // --- NEW: Reconnect related fields ---
    g_reconnectTargetURL: String;
    g_shouldReconnect: Boolean;
    g_reconnectThread: TThread; // Use generic TThread pointer
    g_reconnectIntervalMs: Cardinal; // e.g., 5000 ms
    // --- END NEW ---
    i1cv7: IDispatch;
    iStatus: IStatusLine;
    iExtWindows: IExtWndsSupport;
    iError: IErrorLog;
    iEvent: IAsyncEvent;
  protected
    { These two methods is convenient way to access function
      parameters from SAFEARRAY vector of variants }
    function GetNParam(var pArray: PSafeArray; lIndex: Integer): OleVariant;
    procedure PutNParam(var pArray: PSafeArray; lIndex: Integer;  var varPut: OleVariant);
    { IInitDone implementation }
    function Init(pConnection: IDispatch): HResult; stdcall;
    function Done: HResult; stdcall;
    function GetInfo(var pInfo: PSafeArray): HResult; stdcall;
    { ILanguageExtender implementation }
    function RegisterExtensionAs(var bstrExtensionName: WideString)
      : HResult; stdcall;
    function GetNProps(var plProps: Integer): HResult; stdcall;
    function FindProp(const bstrPropName: WideString; var plPropNum: Integer)
      : HResult; stdcall;
    function GetPropName(lPropNum, lPropAlias: Integer;
      var pbstrPropName: WideString): HResult; stdcall;
    function GetPropVal(lPropNum: Integer; var pvarPropVal: OleVariant)
      : HResult; stdcall;
    function SetPropVal(lPropNum: Integer; var varPropVal: OleVariant)
      : HResult; stdcall;
    function IsPropReadable(lPropNum: Integer; var pboolPropRead: Integer)
      : HResult; stdcall;
    function IsPropWritable(lPropNum: Integer; var pboolPropWrite: Integer)
      : HResult; stdcall;
    function GetNMethods(var plMethods: Integer): HResult; stdcall;
    function FindMethod(const bstrMethodName: WideString;
      var plMethodNum: Integer): HResult; stdcall;
    function GetMethodName(lMethodNum, lMethodAlias: Integer;
      var pbstrMethodName: WideString): HResult; stdcall;
    function GetNParams(lMethodNum: Integer; var plParams: Integer)
      : HResult; stdcall;
    function GetParamDefValue(lMethodNum, lParamNum: Integer;
      var pvarParamDefValue: OleVariant): HResult; stdcall;
    function HasRetVal(lMethodNum: Integer; var pboolRetValue: Integer)
      : HResult; stdcall;
    function CallAsProc(lMethodNum: Integer; var paParams: PSafeArray)
      : HResult; stdcall;
    function CallAsFunc(lMethodNum: Integer; var pvarRetValue: OleVariant;
      var paParams: PSafeArray): HResult; stdcall;
    { IDispatch }
    function GetIDsOfNames(const IID: TGUID; Names: Pointer;
      NameCount, LocaleID: Integer; DispIDs: Pointer): HResult;
      virtual; stdcall;
    function GetTypeInfo(Index, LocaleID: Integer; out TypeInfo): HResult;
      virtual; stdcall;
    function GetTypeInfoCount(out Count: Integer): HResult; virtual; stdcall;
    function Invoke(DispID: Integer; const IID: TGUID; LocaleID: Integer;
      Flags: Word; var Params; VarResult, ExcepInfo, ArgErr: Pointer): HResult;
      virtual; stdcall;
    { Hook }
    { IStatusLine }
    function SetStatusLine(const bstrSource: WideString): HResult; safecall;
    function ResetStatusLine(): HResult; safecall;
    procedure ShowErrorLog(fMessage: WideString);
    procedure Send_WS_Event(source, event, data: WideString);
    // FIXED: Added missing 'data' parameter name and type
    // --- UPDATED: Event handlers ---
    procedure ClientError(Sender: TObject; exception: exception;
      const Text: string; var forceDisconnect); // FIXED: Added 'Boolean' type
    procedure ClientDataEvent(Sender: TObject; const Text: string);
    procedure ClientConnectionDataEvent(Sender: TObject; const Text: string);
    procedure ClientDisconnectionEvent(Sender: TObject);
    // NEW: Handle disconnection
    // --- END UPDATED ---
  end;

  // --- NEW: Forward declaration for the helper thread ---
type
  TReconnectThreadHelper = class(TThread)
  private
    FOwner: AddInObject;
    FURLToConnect: String;
    FReconnectIntervalMs: Cardinal;
    FShouldStop: Boolean;
    FTerminatedInternally: Boolean;
  protected
    procedure Execute; override;
  public
    constructor Create(AOwner: AddInObject; AURL: String;
      AIntervalMs: Cardinal);
    procedure Stop;
    property TerminatedInternally: Boolean read FTerminatedInternally;
  end;
  // --- END NEW ---

implementation

uses DateUtils; // ADDED: For MilliSecondsBetween

//var
//  g_kb_str: String;
//  g_kb_CriticalSection: _RTL_CRITICAL_SECTION;
//  g_kb_counter: Integer;
//  g_sz_barcodes: TStringList;
//  g_kb_CurrentHook: HHook;
  // contains the handle of the currently installed hook
//  g_kb_HookInstalled: Boolean; // true if a hook is installed


// ... (в разделе private или public класса AddInObject, например, перед Init)

// --- NEW: Function to validate EAN8/EAN13 ---
function IsValidEAN(const ACode: string): Boolean;
var
  CheckDigit, CalculatedCheckDigit, TempSum: Integer;
  i: Integer;
  DigitChar: Char;
  ExpectedLength: Integer;
begin
  Result := False;

  // Remove spaces and convert to uppercase for consistency (optional, depends on your input)
  // ACode := Trim(UpperCase(ACode)); // Example preprocessing

  // Determine expected length and prefix validation
  if Length(ACode) = 13 then
    ExpectedLength := 13
  else if Length(ACode) = 8 then
    ExpectedLength := 8
  else
    Exit; // Incorrect length for EAN8 or EAN13

  // Check if all characters are digits
  for i := 1 to Length(ACode) do
  begin
    DigitChar := ACode[i];
    if not CharInSet(DigitChar, ['0'..'9']) then
//    if not (DigitChar in ['0'..'9']) then
      Exit; // Non-digit character found
  end;

  // Calculate check digit
  TempSum := 0;
  for i := 1 to (ExpectedLength - 1) do // Loop through first 7 (for EAN8) or 12 (for EAN13) digits
  begin
    DigitChar := ACode[i];
    if ((ExpectedLength - i) mod 2) = 0 then // Even position from the right (starting index 1)
      TempSum := TempSum + StrToInt(DigitChar) // Add value directly
    else // Odd position from the right
      TempSum := TempSum + 3 * StrToInt(DigitChar); // Multiply by 3 and add
  end;

  CalculatedCheckDigit := (10 - (TempSum mod 10)) mod 10;

  // Get the last digit (check digit) from the input code
  CheckDigit := StrToInt(ACode[ExpectedLength]);

  // Compare calculated and actual check digits
  Result := (CalculatedCheckDigit = CheckDigit);
end;
// --- END NEW ---

  // =======================  General functions  ================================
  /// ////////////////////////////////////////////////////////////////////
function AddInObject.GetNParam(var pArray: PSafeArray; lIndex: Integer)
  : OleVariant;
var
  varGet: OleVariant;
begin
  SafeArrayGetElement(pArray, lIndex, varGet);
  GetNParam := varGet;
end;

/// ////////////////////////////////////////////////////////////////////
procedure AddInObject.PutNParam(var pArray: PSafeArray; lIndex: Integer;
  var varPut: OleVariant);
begin
  SafeArrayPutElement(pArray, lIndex, varPut);
end;

// ======================= IInitDone interface ================================
/// ////////////////////////////////////////////////////////////////////
function AddInObject.Init(pConnection: IDispatch): HResult; stdcall;
// var  wnd: HWND;
begin
  i1cv7 := pConnection;
  iError := nil;
  pConnection.QueryInterface(IID_IErrorLog, iError);
  iStatus := nil;
  pConnection.QueryInterface(IID_IStatusLine, iStatus);
  iEvent := nil;
  pConnection.QueryInterface(IID_IAsyncEvent, iEvent);
  iEvent.SetEventBufferDepth(300); // глубина буфера событий
  // iExtWindows:=nil;
  // pConnection.QueryInterface(IID_IExtWndsSupport,iExtWindows);
  // iExtWindows.GetAppMainFrame(wnd);
  // Application.Handle := wnd;

  // --- NEW: Initialize reconnect variables ---
  g_reconnectTargetURL := '';
  g_shouldReconnect := False;
  g_reconnectThread := nil;
  g_reconnectIntervalMs := 3000; // Default interval
  // --- END NEW ---

  g_client := TIdSimpleWebSocketClient.Create(nil);
  g_client.onDataEvent := ClientDataEvent;
  g_client.onError := ClientError;
  g_client.onConnectionDataEvent := ClientConnectionDataEvent;
  g_client.OnDisconnected := ClientDisconnectionEvent;
  // NEW: Assign disconnect handler
  g_client_name := 'WSClient';
  // g_cp:= T_ComPort.Create;
  MyThread := nil;
  g_isOpen := False;
//  g_kb_str := '';
//  g_sz_barcodes := TStringList.Create;
  Init := S_OK;
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.Done: HResult; stdcall;
begin
  // --- NEW: Ensure reconnect thread is stopped ---
  if Assigned(g_reconnectThread) then
  begin
    TReconnectThreadHelper(g_reconnectThread).Stop; // Cast to helper class
    // Wait for up to 10 seconds for the thread to finish gracefully
    if WaitForSingleObject(g_reconnectThread.Handle, 10000) = WAIT_TIMEOUT then
    begin
      g_reconnectThread.Terminate; // Force terminate if it doesn't stop
      g_reconnectThread.WaitFor; // Wait for it to finish
    end;
    FreeAndNil(g_reconnectThread);
  end;
  // --- END NEW ---

  if (g_client.Connected) then
    g_client.Disconnect;
  FreeAndNil(g_client);

  If (iStatus <> nil) then
    iStatus._Release();
  If (iExtWindows <> nil) then
    iExtWindows._Release();
  If (iError <> nil) then
    iError._Release();
  if (iEvent <> nil) then
    iEvent._Release();
  if (MyThread <> nil) then
  begin
    MyThread.Terminate; // завершаем поток
    MyThread.WaitFor; // ждем, когда поток закончит свое выполнение
    // g_cp.ClosePort();
    if Assigned(MyThread) then
      FreeAndNil(MyThread);
  end;
  // if Assigned(g_cp) then FreeAndNil(g_cp);
//  if Assigned(g_sz_barcodes) then
//    FreeAndNil(g_sz_barcodes);
  // if g_kb_HookInstalled then begin
  // UnhookWindowsHookEx(g_kb_CurrentHook);
  // g_kb_HookInstalled:=false;
  // end;
  Done := S_OK;
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.GetInfo(var pInfo: PSafeArray { (OleVariant) } )
  : HResult; stdcall;
var
  varInfo: OleVariant;
begin
  varInfo := '2000';
  PutNParam(pInfo, 0, varInfo);
  GetInfo := S_OK;
end;

// ======================= IStatusLine Interface ==============================
/// ////////////////////////////////////////////////////////////////////
function AddInObject.SetStatusLine(const bstrSource: WideString)
  : HResult; safecall;
begin
  SetStatusLine := S_OK;
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.ResetStatusLine(): HResult; safecall;
begin
  // ResetStatusLine: = S_OK;
end;

// ======================= ILanguageExtender Interface ========================
/// ////////////////////////////////////////////////////////////////////
function AddInObject.RegisterExtensionAs(var bstrExtensionName: WideString)
  : HResult; stdcall;
begin
  bstrExtensionName := c_AddinName;
  RegisterExtensionAs := S_OK;
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.GetNProps(var plProps: Integer): HResult; stdcall;
begin
  plProps := Integer(c_PropCount);
  GetNProps := S_OK;
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.FindProp(const bstrPropName: WideString;
  var plPropNum: Integer): HResult; stdcall;
var
  NewPropName: WideString;
  i: Integer;
begin
  plPropNum := -1;
  NewPropName := bstrPropName;
  for i := 0 to c_PropCount - 1 do
  begin
    if (NewPropName = c_PropNames[i, 0]) or (NewPropName = c_PropNames[i, 1])
    then
    begin
      plPropNum := i;
      break;
    end;
  end;
  if (plPropNum = -1) then
  begin
    FindProp := S_FALSE;
    Exit;
  end;
  FindProp := S_OK;
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.GetPropName(lPropNum, lPropAlias: Integer;
  var pbstrPropName: WideString): HResult; stdcall;
begin
  pbstrPropName := '';
  if (lPropAlias <> 0) and (lPropAlias <> 1) then
  begin
    GetPropName := S_FALSE;
    Exit;
  end;
  if (lPropNum < 0) or (lPropNum >= c_PropCount) then
  begin
    GetPropName := S_FALSE;
    Exit;
  end;
  pbstrPropName := c_PropNames[lPropNum, lPropAlias];
  GetPropName := S_OK;
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.GetPropVal(lPropNum: Integer; var pvarPropVal: OleVariant)
  : HResult; stdcall;
// Здесь 1С читает значения свойств
begin
  VarClear(pvarPropVal);
  try
    case TProperties(lPropNum) of
      propClientName: pvarPropVal := g_client_name;
      propClientReconnectTimeout: pvarPropVal := g_reconnectIntervalMs;
    // propErrorMsg:
    // begin
    // pvarPropVal := g_ErrorMsg;
    // end;
    // propEOL:
    // begin
    // pvarPropVal := g_cp.p_EOL;
    // end;
    // propBaudRate:
    // begin
    // pvarPropVal := g_cp.p_BaudRate;
    // end;
    // propByteSize:
    // begin
    // pvarPropVal := g_cp.p_ByteSize;
    // end;
    // propParity:
    // begin
    // pvarPropVal := g_cp.p_Parity;
    // end;
    // propStopBits:
    // begin
    // pvarPropVal := g_cp.p_StopBits;
    // end;
     else
     GetPropVal := S_FALSE;
     Exit;
    end;
  except
    on E: exception do
    begin
      g_ErrorMsg := E.Message;
      ShowErrorLog(g_ErrorMsg);
    end;
  end; // try
  GetPropVal := S_OK;
end;

procedure AddInObject.Send_WS_Event(source, event, data: WideString);
begin
  iEvent.ExternalEvent(source, event, data);
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.SetPropVal(lPropNum: Integer; var varPropVal: OleVariant)
  : HResult; stdcall;
// Здесь 1С устанавливает значения свойств
begin
  try
     case TProperties(lPropNum) of
      propClientName: g_client_name := varPropVal;
      propClientReconnectTimeout: begin
        if varPropVal=-1 then begin
          g_shouldReconnect:=false;
          g_reconnectIntervalMs:=varPropVal;
        end else begin
          g_reconnectIntervalMs:=varPropVal;
          g_shouldReconnect:=true;
        end;
      end;
    // propEOL:
    // begin
    // g_cp.p_EOL:=varPropVal;
    // end;
    // propBaudRate:
    // begin
    // g_cp.p_BaudRate:=varPropVal;
    // end;
    // propByteSize:
    // begin
    // g_cp.p_ByteSize:=varPropVal;
    // end;
    // propParity:
    // begin
    // g_cp.p_Parity:=varPropVal;
    // end;
    // propStopBits:
    // begin
    // g_cp.p_StopBits:=varPropVal;
    // end;
     else
     SetPropVal := S_FALSE;
     Exit;
     end;
  except
    on E: exception do
    begin
      g_ErrorMsg := E.Message;
      ShowErrorLog(g_ErrorMsg);
    end;
  end; // try
  SetPropVal := S_OK;
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.IsPropReadable(lPropNum: Integer;
  var pboolPropRead: Integer): HResult; stdcall;
{ Здесь 1С узнает, можно ли читать свойства }
begin
  case TProperties(lPropNum) of
    propWSPort:
      pboolPropRead := 1; { 1=можно читать свойство, 0=нет }
    propServerStatus:
      pboolPropRead := 1; { 1=можно читать свойство, 0=нет }
    propClientStatus:
      pboolPropRead := 1; { 1=можно читать свойство, 0=нет }
    propClientName:
      pboolPropRead := 1; { 1=можно читать свойство, 0=нет }
    propClientReconnectTimeout:
      pboolPropRead := 1; { 1=можно читать свойство, 0=нет }

  else
    IsPropReadable := S_FALSE;
    Exit;
  end;
  IsPropReadable := S_OK;
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.IsPropWritable(lPropNum: Integer;
  var pboolPropWrite: Integer): HResult; stdcall;
// Здесь 1С узнает, можно ли изменять свойство
begin
  case TProperties(lPropNum) of
    propWSPort:
      pboolPropWrite := 1; { 1=можно записывать свойство, 0=нет }
    propServerStatus:
      pboolPropWrite := 0; { 1=можно записывать свойство, 0=нет }
    propClientStatus:
      pboolPropWrite := 0; { 1=можно записывать свойство, 0=нет }
    propClientName:
      pboolPropWrite := 1; { 1=можно записывать свойство, 0=нет }
    propClientReconnectTimeout:
      pboolPropWrite := 1; { 1=можно записывать свойство, 0=нет }
  else
    IsPropWritable := S_FALSE;
    Exit;
  end;
  IsPropWritable := S_OK;
end;

// --- NEW: Client Disconnection Event Handler ---
procedure AddInObject.ClientDisconnectionEvent(Sender: TObject);
begin
  // This happens when connection is lost unexpectedly or close handshake finishes from server side
  Send_WS_Event(g_client_name, 'отключение', 'Соединение потеряно');
  // Or a more specific message

  // Check if reconnection was requested by the user
  if g_shouldReconnect then
  begin
    Send_WS_Event(g_client_name, 'реконнект_начат',
      'Попытка переподключения...'); // Optional log event
    // Start the reconnect process if not already running
    if not Assigned(g_reconnectThread) then
    begin
      g_reconnectThread := TReconnectThreadHelper.Create(Self,
        g_reconnectTargetURL, g_reconnectIntervalMs);
    end;
  end;
end;
// --- END NEW ---

procedure AddInObject.ClientConnectionDataEvent(Sender: TObject;
  const Text: string);
begin
  Send_WS_Event(g_client_name, 'подключение', Text);
end;

// --- UPDATED: Client Data Event Handler ---
procedure AddInObject.ClientDataEvent(Sender: TObject; const Text: string);
var
  EventType: WideString;
  ProcessedText: WideString; // Для передачи в Send_WS_Event
begin
  // Удаляем символы окончания строки из полученного текста
  ProcessedText := Trim(Text);
  ProcessedText := StringReplace(ProcessedText, #13, '', [rfReplaceAll]);
  ProcessedText := StringReplace(ProcessedText, #10, '', [rfReplaceAll]);
  ProcessedText := Trim(ProcessedText); // На всякий случай, снова убираем лишнее, если CRLF были по краям

  // Проверяем, является ли очищенный текст действительным EAN
  if IsValidEAN(ProcessedText) then
    EventType := 'BarCodeValue'
  else
    EventType := 'сообщение'; // Или любой другой тип события для не-EAN данных

  // Отправляем событие в 1С с очищенным текстом
  Send_WS_Event(g_client_name, EventType, ProcessedText);
end;
// --- END UPDATED ---

// --- FINAL: Client Error Event Handler ---
// Просто используем сигнатуру, как она определена в IdWebSocketSimpleClient.pas
// НЕ проверяем forceDisconnect для принятия решения о реконнекте.
// Реконнект запускается, если g_shouldReconnect = True.
// forceDisconnect используется TIdSimpleWebSocketClient для определения, нужно ли ему отключаться после ошибки.
// Если он хочет отключиться (forceDisconnect = True по умолчанию), и g_shouldReconnect = True,
// мы запускаем реконнект после отключения.
procedure AddInObject.ClientError(Sender: TObject; exception: exception;
  const Text: string; var forceDisconnect);
begin
  // Log the error first
  Send_WS_Event(g_client_name, 'ошибка', Text);

  // Проверяем только g_shouldReconnect.
  // Если пользователь командой отключился или компонента уничтожается, g_shouldReconnect будет False.
  // Если пользователь хочет быть подключенным, g_shouldReconnect будет True.
  // В случае ошибки, независимо от значения forceDisconnect (от TIdSimpleWebSocketClient),
  // если g_shouldReconnect = True, мы хотим попробовать реконнектиться.
  if g_shouldReconnect then
  begin
    Send_WS_Event(g_client_name, 'реконнект_ошибка',
      'Ошибка вызвала попытку переподключения...'); // Optional log event
    // Start the reconnect process if not already running
    if not Assigned(g_reconnectThread) then
    begin
      // Use the stored target URL
      g_reconnectThread := TReconnectThreadHelper.Create(Self,
        g_reconnectTargetURL, g_reconnectIntervalMs);
    end;
  end
  else
  begin
    // g_shouldReconnect = False, пользователь отключился или компонента уничтожается, не пытаемся реконнектиться.
    Send_WS_Event(g_client_name, 'реконнект_отменен',
      'Реконнект отменен: команда отключения активна или компонента завершается.');
  end;
end;
// --- END FINAL ---

/// ////////////////////////////////////////////////////////////////////

function AddInObject.GetNMethods(var plMethods: Integer): HResult; stdcall;
begin
  plMethods := c_MethCount;
  GetNMethods := S_OK;
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.FindMethod(const bstrMethodName: WideString;
  var plMethodNum: Integer): HResult; stdcall;
var
  NewMethodName: WideString;
var
  i: Integer;
begin
  NewMethodName := bstrMethodName;
  plMethodNum := -1;
  for i := 0 to c_MethCount - 1 do
  begin
    if (NewMethodName = c_MethNames[i, 0]) or (NewMethodName = c_MethNames[i, 1])
    then
    begin
      plMethodNum := i;
      break;
    end;
  end;
  if (plMethodNum = -1) then
  begin
    FindMethod := S_FALSE;
    Exit;
  end;
  FindMethod := S_OK;
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.GetMethodName(lMethodNum, lMethodAlias: Integer;
  var pbstrMethodName: WideString): HResult; stdcall;
begin
  pbstrMethodName := '';
  if (lMethodAlias <> 0) and (lMethodAlias <> 1) then
  begin
    Result := S_FALSE;
    Exit;
  end;
  if (lMethodNum < 0) or (lMethodNum >= c_MethCount) then
  begin
    Result := S_FALSE;
    Exit;
  end;
  pbstrMethodName := c_MethNames[lMethodNum, lMethodAlias];
  GetMethodName := S_OK;
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.GetNParams(lMethodNum: Integer; var plParams: Integer)
  : HResult; stdcall;
// Здесь 1С узнает количество параметров у методов
begin
  plParams := 0;
  case TMethods(lMethodNum) of
    methServerStart:
      plParams := 1; { 1 параметр }
    methServerStop:
      plParams := 0; { 1 параметр }
    methServerSend:
      plParams := 1; { 1 параметр }
    methClientConnect:
      plParams := 1; { 1 параметр }
    methClientDisconnect:
      plParams := 0; { 0 параметр }
    methClientSend:
      plParams := 1; { 1 параметр }
  else
    begin
      GetNParams := S_FALSE;
      Exit;
    end;
  end;
  GetNParams := S_OK;
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.GetParamDefValue(lMethodNum, lParamNum: Integer;
  var pvarParamDefValue: OleVariant): HResult; stdcall;
begin
  { Ther is no default value for any parameter }
  VarClear(pvarParamDefValue);
  GetParamDefValue := S_OK;
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.HasRetVal(lMethodNum: Integer; var pboolRetValue: Integer)
  : HResult; stdcall;
// Здесь 1С узнает, какие методы работают как функции
begin
  pboolRetValue := 1; // Все методы возвращают значение
  HasRetVal := S_OK;
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.CallAsProc(lMethodNum: Integer;
  var paParams: PSafeArray { (OleVariant) } ): HResult; stdcall;
// Здесь 1С выполняет код процедур
begin
  CallAsProc := S_FALSE;
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.CallAsFunc(lMethodNum: Integer;
  var pvarRetValue: OleVariant; var paParams: PSafeArray): HResult; stdcall;
{ Здесь 1С выполняет код функций }
var
  PortName: String;
var
  str: String;
//var
//  isHook: Integer;
begin
  pvarRetValue := 0;
  try
    case TMethods(lMethodNum) of
      methServerStart:
        begin
          PortName := trim(GetNParam(paParams, 0)); // Имя COM-порта
          // if g_isOpen then
          // Raise Exception.Create('Порт уже открыт');
          //
          //
          // g_cp.OpenPort(PortName);
          //
          // //MessageBox(0, 'порт открыт', '*debug',0);
          //
          // if MyThread<>Nil then
          // Raise Exception.Create('Поток уже инициализирован.');
          //
          // //MessageBox(0, pchar('создание потока'+PortName), '*debug',0);
          // MyThread := TMyThread.Create(Self);
          // g_isOpen:=True;
        end;
      methServerStop:
        begin
          // if g_isOpen=False then
          // Raise Exception.Create('Порт не был открыт');
          // MyThread.Terminate; //завершаем поток
          // MyThread.WaitFor; //ждем, когда поток закончит свое выполнение
          // MyThread.Destroy;
          // MyThread:=nil;
          // g_cp.ClosePort();
          // g_isOpen:=False;
        end;
      methServerSend:
        begin
          // if g_isOpen=False then
          // Raise Exception.Create('Порт не был открыт');
          //
          // str:=GetNParam(paParams,0);//Строка для записи в COM-порт
          //
          // //MessageBox(0, pchar(str), '-1', 0);
          //
          // g_cp.WriteString(str);
          // //MessageBox(0, pchar(str), '-10', 0);
        end;
      methClientConnect:
        begin
          str := GetNParam(paParams, 0);
          // Строка для подключения вида ws://localhost:12345

          // Store the target URL and set the flag
          g_reconnectTargetURL := str;
          g_shouldReconnect := True;

          // Stop any existing reconnect thread before starting a new one or attempting direct connect
          if Assigned(g_reconnectThread) then
          begin
            TReconnectThreadHelper(g_reconnectThread).Stop;
            // Cast to helper class
            // Don't wait here as it might block the call from 1C if the thread is busy connecting
            // The thread will finish and set g_reconnectThread to nil eventually or be replaced below.
            // A safer way is to wait, but only if the thread isn't the one trying to connect right now.
            // For simplicity, we'll just free the old one if it's finished, otherwise let it finish.
            if not TReconnectThreadHelper(g_reconnectThread).TerminatedInternally
            then
            begin // If it didn't finish due to success/failure
              g_reconnectThread.WaitFor;
              // Wait for it to finish its current cycle if possible
            end;
            FreeAndNil(g_reconnectThread);
          end;

          // Attempt initial connection directly
          try
            if not g_client.Connected then g_client.Connect(str);
            // If successful, the OnUpgrade or similar event would fire, indicating connection status
            // No need to start reconnect thread here yet, only if it fails or gets disconnected later
          except
            on E: exception do
            begin
              Send_WS_Event(g_client_name, 'Ошибка_коннект', E.Message);
              // Different event name for connect error
              // Since the initial connect failed and g_shouldReconnect is True,
              // we should start the reconnect thread.
              if not Assigned(g_reconnectThread) then
              begin
                g_reconnectThread := TReconnectThreadHelper.Create(Self, str, g_reconnectIntervalMs);
              end;
            end;
          end;
        end;
      methClientDisconnect:
        begin
          // Set the flag to False to prevent reconnection attempts
          g_shouldReconnect := False;

          // Stop any existing reconnect thread
          if Assigned(g_reconnectThread) then
          begin
            TReconnectThreadHelper(g_reconnectThread).Stop;
            // Cast to helper class
            if not TReconnectThreadHelper(g_reconnectThread).TerminatedInternally
            then
            begin
              g_reconnectThread.WaitFor;
              // Wait for it to finish its current cycle if possible
            end;
            FreeAndNil(g_reconnectThread);
          end;

          // Disconnect the active client connection if it exists
          if (g_client.Connected) then
            g_client.Disconnect;
          Send_WS_Event(g_client_name, 'отключение', 'Отключено по команде');
          // Indicate manual disconnect
        end;
      methClientSend:
        begin
          str := GetNParam(paParams, 0); // Get message to send
          if g_client.Connected then begin
            g_client.writeText(str);
          end else begin
            // Optionally raise an error or send an event indicating failure
            Send_WS_Event(g_client_name, 'ошибка_отправки',
              'Невозможно отправить: не подключено');
            // Or raise an exception if desired by 1C logic
            // Raise Exception.Create('Cannot send: Not connected');
          end;
        end;
    else
      begin
        CallAsFunc := S_FALSE;
        Exit;
      end;
    end; // case
  except
    on E: exception do
    begin
      g_ErrorMsg := E.Message;
      ShowErrorLog(g_ErrorMsg);
    end;
  end; // try
  CallAsFunc := S_OK;
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.GetIDsOfNames(const IID: TGUID; Names: Pointer;
  NameCount, LocaleID: Integer; DispIDs: Pointer): HResult;
begin
  Result := E_NOTIMPL;
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.GetTypeInfo(Index, LocaleID: Integer;
  out TypeInfo): HResult;
begin
  Result := E_NOTIMPL;
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.GetTypeInfoCount(out Count: Integer): HResult;
begin
  Result := E_NOTIMPL;
end;

/// ////////////////////////////////////////////////////////////////////
function AddInObject.Invoke(DispID: Integer; const IID: TGUID;
  LocaleID: Integer; Flags: Word; var Params;
  VarResult, ExcepInfo, ArgErr: Pointer): HResult;
begin
  Result := E_NOTIMPL;
end;

/// ////////////////////////////////////////////////////////////////////
procedure AddInObject.ShowErrorLog(fMessage: WideString);
var
  ErrInfo: PExcepInfo;
begin
  If trim(fMessage) = '' then
    Exit;
  New(ErrInfo);
  ErrInfo^.bstrSource := c_AddinName;
  ErrInfo^.bstrDescription := fMessage;
  ErrInfo^.wCode := 1006;
  ErrInfo^.sCode := E_FAIL; // генерация исключения в 1С
  iError.AddError(nil, ErrInfo);
end;
/// ////////////////////////////////////////////////////////////////////
// Процедура потока
// ... (TMyThread code remains unchanged if used for other purposes)

// --- NEW: TReconnectThreadHelper Implementation ---
constructor TReconnectThreadHelper.Create(AOwner: AddInObject; AURL: String;
  AIntervalMs: Cardinal);
begin
  inherited Create(False); // Create started, because Resume deprecated
  FOwner := AOwner;
  FURLToConnect := AURL;
  FReconnectIntervalMs := AIntervalMs;
  FShouldStop := False;
  FTerminatedInternally := False;
  FreeOnTerminate := False; // We manage the lifecycle manually
  //Resume; // Start the thread
end;

procedure TReconnectThreadHelper.Stop;
begin
  FShouldStop := True;
end;

procedure TReconnectThreadHelper.Execute;
var
  Success: Boolean;
  LastAttemptTime: TDateTime;
  //CurrentThreadHandle: THandle;
begin
//  CurrentThreadHandle := Self.Handle;
  // Store the handle of this specific thread instance
  LastAttemptTime := 0;
  while not FShouldStop do
  begin
    Sleep(100);
    // Small delay to prevent tight loop if FShouldStop becomes true quickly after a failure
    if FShouldStop then
      break; // Check again after sleep

    // Check the time elapsed since last attempt
    if MilliSecondsBetween(Now, LastAttemptTime) < FReconnectIntervalMs then
    begin
      Continue; // Wait for the interval to pass
    end;

    // Check if owner still wants to reconnect
    if not FOwner.g_shouldReconnect then
    begin
      FTerminatedInternally := True; // Indicate why we are stopping
      break; // User changed their mind, exit gracefully
    end;

    LastAttemptTime := Now;

    Success := False;
    try
      // Only attempt connect if not already connected
      if not FOwner.g_client.Connected then
      begin
        FOwner.g_client.Connect(FURLToConnect);
        Success := True; // If no exception, connection was successful
        FOwner.Send_WS_Event(FOwner.g_client_name, 'подключение',
          'Переподключено успешно'); // Indicate successful reconnect
      end
      else
      begin
        Success := True; // Already connected, treat as success
        FOwner.Send_WS_Event(FOwner.g_client_name, 'реконнект_пропущен',
          'Уже подключено'); // Optional log
      end;
    except
      on E: exception do
      begin
        FOwner.Send_WS_Event(FOwner.g_client_name, 'реконнект_ошибка',
          'Ошибка переподключения: ' + E.Message);
        // Stay in loop to try again, unless FShouldStop was set
      end;
    end;

    if Success then
    begin
      // Connection was successful. The normal OnDisconnect handler will take care
      // of initiating the next reconnect cycle if needed.
      // Stop this reconnect thread as its job is done until next disconnect/error.
      FOwner.g_reconnectThread := nil; // Clear reference in owner
      FTerminatedInternally := True; // Indicate successful completion
      break; // Exit the thread loop
    end;

    // If connection failed, the loop continues, waiting for the interval before next attempt
  end;
  // The thread naturally terminates here. The owner's Done/ClientDisconnect
  // waits for this handle specifically.
end;
// --- END NEW ---

initialization

ComServer.SetServerName('AddIn');
TComObjectFactory.Create(ComServer, AddInObject, CLSID_AddInObject, c_AddinName,
  'V7 AddIn 2.0', ciMultiInstance);
//InitializeCriticalSection(g_kb_CriticalSection);

finalization

//DeleteCriticalSection(g_kb_CriticalSection);

end.
