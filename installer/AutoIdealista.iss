; =============================================================================
; Inno Setup 6 — Instalador 100 % offline de Auto-Idealista para Windows x64
; Incluye:
;   - Python 3.12 portable firmado por Python Software Foundation (sin falsos
;     positivos de antivirus) + Tkinter + RapidOCR + Google GenAI + openpyxl
;   - llama_cpp_bin/ y models/ (GLM-OCR Q8_0 GGUF)
;   - Plantilla base del Excel en {app}\plantilla\
;   - Asistente de configuración: GEMINI_API_KEY + selector de Excel (o copia)
; =============================================================================

#define MyAppName "Auto-Idealista"
#define MyAppVersion "1.5.0"
#define MyAppPublisher "Auto-Idealista"
#define MyExcelFilename "PLURIFAMILIARES - ESTUDIO DE MERCADO 2025.xlsx"
#define MyPromosFolderName "promociones auto-idealista"
#define MyGuidePdf "Guia_AutoIdealista.pdf"

[Setup]
AppId={{8D6B4F1C-2A7E-4B9E-9A3C-5E4B2F91D701}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
; Instala por usuario (sin permisos de administrador) para permitir escritura en Excel y html_entrada
PrivilegesRequired=lowest
DefaultDirName={localappdata}\AutoIdealista
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=output
OutputBaseFilename=Setup_AutoIdealista
Compression=lzma2/fast
SolidCompression=no
WizardStyle=modern
UninstallDisplayIcon={app}\python\pythonw.exe

[Languages]
Name: "spanish"; MessagesFile: "compiler:Languages\Spanish.isl"

[Tasks]
Name: "desktopicon"; Description: "Crear un acceso directo en el Escritorio"; GroupDescription: "Accesos directos:"

[Dirs]
Name: "{app}\logs"
Name: "{app}\plantilla"

[Files]
; Guía de instalación y uso en PDF (primera entrada para extracción instantánea al abrir el instalador)
Source: "..\{#MyGuidePdf}"; DestDir: "{app}"; Flags: ignoreversion

; Scripts de la aplicación Auto-Idealista
Source: "..\app_paths.py"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\actualizador_git.py"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\procesar_html.py"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\interfaz_promociones.py"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\extraer_planos_glm.py"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\estructurar_vivienda_gemini.py"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\procesar_plano_solo.py"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\exportar_estudio_mercado.py"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\.env.example"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\requirements.txt"; DestDir: "{app}"; Flags: ignoreversion

; Runtime portable de Python 3.12 (firmado por PSF + Tkinter + dependencias limpias)
Source: "..\build\portable_python\*"; DestDir: "{app}\python"; Flags: ignoreversion recursesubdirs createallsubdirs

; Binarios CPU locales de llama.cpp (llama-server.exe y DLLs)
Source: "..\llama_cpp_bin\*"; DestDir: "{app}\llama_cpp_bin"; Flags: ignoreversion recursesubdirs createallsubdirs

; Pesos cuantizados GLM-OCR (sin recomprimir para compilar e instalar mucho más rápido)
Source: "..\models\GLM-OCR-Q8_0.gguf"; DestDir: "{app}\models"; Flags: ignoreversion nocompression
Source: "..\models\mmproj-GLM-OCR-Q8_0.gguf"; DestDir: "{app}\models"; Flags: ignoreversion nocompression

; Plantilla base del Excel de estudio de mercado (siempre disponible para crear copias por defecto)
Source: "..\{#MyExcelFilename}"; DestDir: "{app}\plantilla"; Flags: ignoreversion

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\python\pythonw.exe"; Parameters: """{app}\procesar_html.py"""; WorkingDir: "{app}"; Comment: "Selector gráfico y procesador de promociones Idealista"
Name: "{group}\Guía de uso de {#MyAppName} (PDF)"; Filename: "{app}\{#MyGuidePdf}"; Comment: "Manual paso a paso de instalación y uso de Auto-Idealista"
Name: "{group}\Desinstalar {#MyAppName}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\python\pythonw.exe"; Parameters: """{app}\procesar_html.py"""; WorkingDir: "{app}"; Comment: "Selector gráfico y procesador de promociones Idealista"; Tasks: desktopicon

[Run]
Filename: "{app}\python\pythonw.exe"; Parameters: """{app}\procesar_html.py"" --sync-only"; WorkingDir: "{app}"; StatusMsg: "Creando las carpetas de zonas y promociones en la ubicación seleccionada..."; Flags: runhidden
Filename: "{app}\python\pythonw.exe"; Parameters: """{app}\procesar_html.py"""; Description: "Ejecutar {#MyAppName} ahora"; WorkingDir: "{app}"; Flags: nowait postinstall skipifsilent
Filename: "{app}\{#MyGuidePdf}"; Description: "Abrir la Guía de instalación y uso (PDF)"; Flags: shellexec nowait postinstall skipifsilent

[Code]
var
  ApiKeyPage: TInputQueryWizardPage;
  ExcelPage: TInputFileWizardPage;
  PromosDirPage: TInputDirWizardPage;
  GuideButton: TNewButton;
  TempGuidePath: String;

procedure OpenGuideClick(Sender: TObject);
var
  ErrorCode: Integer;
begin
  if not FileExists(TempGuidePath) then
  begin
    try
      ExtractTemporaryFile('{#MyGuidePdf}');
    except
    end;
  end;

  if FileExists(TempGuidePath) then
  begin
    if not ShellExec('open', TempGuidePath, '', '', SW_SHOWNORMAL, ewNoWait, ErrorCode) then
    begin
      MsgBox(
        'No se pudo abrir automáticamente la guía PDF.' + #13#10 +
        'Puedes abrirla manualmente tras instalar desde el Menú Inicio.',
        mbError, MB_OK
      );
    end;
  end
  else
  begin
    MsgBox('No se pudo extraer la guía PDF temporal.', mbError, MB_OK);
  end;
end;

function JsonEscape(const S: String): String;
var
  I: Integer;
  Ch: Char;
begin
  Result := '';
  for I := 1 to Length(S) do
  begin
    Ch := S[I];
    if Ch = '\' then
      Result := Result + '\\'
    else if Ch = '"' then
      Result := Result + '\"'
    else
      Result := Result + Ch;
  end;
end;

procedure InitializeWizard;
begin
  // Extraer la guía PDF al iniciar el asistente para poder abrirla desde la primera pantalla
  TempGuidePath := ExpandConstant('{tmp}\{#MyGuidePdf}');
  try
    ExtractTemporaryFile('{#MyGuidePdf}');
  except
  end;

  GuideButton := TNewButton.Create(WizardForm);
  GuideButton.Parent := WizardForm;
  GuideButton.Caption := 'Abrir Guía (PDF)';
  GuideButton.Left := ScaleX(16);
  GuideButton.Top := WizardForm.CancelButton.Top;
  GuideButton.Width := ScaleX(132);
  GuideButton.Height := WizardForm.CancelButton.Height;
  GuideButton.Anchors := [akLeft, akBottom];
  GuideButton.OnClick := @OpenGuideClick;

  WizardForm.WelcomeLabel2.Caption :=
    WizardForm.WelcomeLabel2.Caption + #13#10#13#10 +
    '¿Es tu primera vez? Pulsa "Abrir Guía (PDF)" abajo a la izquierda en cualquier momento ' +
    'para ver cómo obtener tu clave API, descargar los HTML de Idealista y usar el programa paso a paso.';

  ApiKeyPage := CreateInputQueryPage(
    wpSelectTasks,
    'Configuración de Google Gemini API',
    'Introduce tu clave API de Google AI Studio (GEMINI_API_KEY).',
    'Esta clave se guardará únicamente en el archivo local .env dentro de la carpeta de instalación ' +
    'y se utiliza para estructurar los datos extraídos de los planos.' + #13#10 +
    'Puedes obtenerla en: https://aistudio.google.com/apikey' + #13#10#13#10 +
    '(Si actualizas una instalación existente y dejas este campo vacío, se conservará tu clave actual).'
  );
  ApiKeyPage.Add('GEMINI_API_KEY:', False);

  ExcelPage := CreateInputFilePage(
    ApiKeyPage.ID,
    'Archivo Excel de Estudio de Mercado',
    'Busca y selecciona tu hoja Excel (.xlsx) o déjalo vacío para crear una copia.',
    'Si ya tienes tu archivo "' + '{#MyExcelFilename}' + '" en este ordenador, pulsa "Examinar..." ' +
    'para seleccionarlo y que Auto-Idealista trabaje directamente sobre él.' + #13#10#13#10 +
    'Si lo dejas vacío, se creará automáticamente una copia por defecto dentro de la carpeta de instalación.'
  );
  ExcelPage.Add(
    'Ruta del archivo Excel (opcional; vacío = crear copia):',
    'Archivos de Excel (*.xlsx)|*.xlsx|Todos los archivos (*.*)|*.*',
    '.xlsx'
  );

  PromosDirPage := CreateInputDirPage(
    ExcelPage.ID,
    'Carpeta de promociones (Zonas y Promociones)',
    'Elige en qué lugar de tu equipo quieres guardar las carpetas de las promociones.',
    'Dentro de esta carpeta se crearán automáticamente las subcarpetas de cada Zona y Promoción ' +
    'donde guardarás los archivos .html de Idealista.' + #13#10#13#10 +
    'Puedes dejar la ruta por defecto o pulsar "Examinar..." para elegir cualquier otra carpeta ' +
    '(también podrás cambiarla fácilmente en cualquier momento desde Auto-Idealista).',
    False,
    '{#MyPromosFolderName}'
  );
  PromosDirPage.Add('Ubicación de la carpeta de promociones:');
  PromosDirPage.Values[0] := ExpandConstant('{userdesktop}\{#MyPromosFolderName}');
end;

function NextButtonClick(CurPageID: Integer): Boolean;
var
  EnteredKey: String;
  ExistingEnv: String;
  ChosenExcel: String;
begin
  Result := True;

  if CurPageID = ApiKeyPage.ID then
  begin
    EnteredKey := Trim(ApiKeyPage.Values[0]);
    ExistingEnv := ExpandConstant('{app}\.env');
    if (EnteredKey = '') and (not FileExists(ExistingEnv)) then
    begin
      if MsgBox(
        'No has introducido ninguna GEMINI_API_KEY.' + #13#10#13#10 +
        '¿Quieres continuar de todas formas y configurarla la primera vez que abras Auto-Idealista?',
        mbConfirmation, MB_YESNO
      ) = IDNO then
      begin
        Result := False;
      end;
    end;
  end
  else if CurPageID = ExcelPage.ID then
  begin
    ChosenExcel := Trim(ExcelPage.Values[0]);
    if ChosenExcel <> '' then
    begin
      if not FileExists(ChosenExcel) then
      begin
        MsgBox('El archivo Excel seleccionado no existe:' + #13#10 + ChosenExcel, mbError, MB_OK);
        Result := False;
      end
      else if LowerCase(ExtractFileExt(ChosenExcel)) <> '.xlsx' then
      begin
        MsgBox('El archivo seleccionado debe tener extensión .xlsx.', mbError, MB_OK);
        Result := False;
      end;
    end;
  end;
end;

procedure CurStepChanged(CurStep: TSetupStep);
var
  EnteredKey: String;
  EnvPath: String;
  EnvContent: String;
  ChosenExcel: String;
  ChosenPromosDir: String;
  DefaultExcel: String;
  TemplateExcel: String;
  TargetExcel: String;
  ConfigPath: String;
  ConfigJson: String;
begin
  if CurStep = ssPostInstall then
  begin
    // 1. Guardar GEMINI_API_KEY en .env
    EnteredKey := Trim(ApiKeyPage.Values[0]);
    EnvPath := ExpandConstant('{app}\.env');
    if EnteredKey <> '' then
    begin
      EnvContent := 'GEMINI_API_KEY=' + EnteredKey + #13#10;
      SaveStringToFile(EnvPath, EnvContent, False);
    end;

    // 2. Configurar Excel elegido (o crear copia desde {app}\plantilla\) y carpeta
    //    de promociones seleccionada por el usuario
    ChosenExcel := Trim(ExcelPage.Values[0]);
    ChosenPromosDir := Trim(PromosDirPage.Values[0]);
    if ChosenPromosDir = '' then
      ChosenPromosDir := ExpandConstant('{userdesktop}\{#MyPromosFolderName}');

    DefaultExcel := ExpandConstant('{app}\{#MyExcelFilename}');
    TemplateExcel := ExpandConstant('{app}\plantilla\{#MyExcelFilename}');
    ConfigPath := ExpandConstant('{app}\config.json');

    ForceDirectories(ChosenPromosDir);

    if ChosenExcel <> '' then
    begin
      TargetExcel := ChosenExcel;
      ConfigJson := '{' + #13#10 +
        '  "excel_path": "' + JsonEscape(TargetExcel) + '",' + #13#10 +
        '  "input_dir": "' + JsonEscape(ChosenPromosDir) + '"' + #13#10 +
        '}' + #13#10;
      SaveStringToFile(ConfigPath, ConfigJson, False);
    end
    else if not FileExists(ConfigPath) then
    begin
      TargetExcel := DefaultExcel;
      if (not FileExists(DefaultExcel)) and FileExists(TemplateExcel) then
      begin
        CopyFile(TemplateExcel, DefaultExcel, False);
      end;
      ConfigJson := '{' + #13#10 +
        '  "excel_path": "' + JsonEscape(TargetExcel) + '",' + #13#10 +
        '  "input_dir": "' + JsonEscape(ChosenPromosDir) + '"' + #13#10 +
        '}' + #13#10;
      SaveStringToFile(ConfigPath, ConfigJson, False);
    end;
  end;
end;
