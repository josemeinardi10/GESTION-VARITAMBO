; Script de instalador profesional para Gestion Varitambo
; Generado para PRO_16_FIX_V119VD2_INSTALADOR_ICONO_ACCESOS_FIX
; Requiere Inno Setup 6 instalado.
; Antes de compilar este instalador, generar el EXE con 02_GENERAR_EXE_CON_ICONO.bat.

#define MyAppName "Gestion Varitambo"
#define MyAppVersion "V119VD2"
#define MyAppVersionNum "1.0.119.4"
#define MyAppPublisher "VARITAMBO"
#define MyAppExeName "GestionVaritambo.exe"

[Setup]
AppId={{1E7BC9E7-6C66-4D1C-8D0A-07F8B3D8C2F1}
AppName={#MyAppName}
AppVersion={#MyAppVersionNum}
AppVerName={#MyAppName} {#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\Gestion Varitambo
DefaultGroupName=Gestion Varitambo
DisableProgramGroupPage=yes
OutputDir=INSTALADOR_GENERADO
OutputBaseFilename=Instalador_GestionVaritambo_{#MyAppVersion}
SetupIconFile=GestionVaritambo.ico
UninstallDisplayIcon={app}\GestionVaritambo.ico
Compression=lzma
SolidCompression=yes
WizardStyle=modern
PrivilegesRequired=admin
ArchitecturesInstallIn64BitMode=x64
LicenseFile=TERMINOS_Y_CONDICIONES_GESTION_VARITAMBO.txt
VersionInfoVersion={#MyAppVersionNum}
VersionInfoCompany={#MyAppPublisher}
VersionInfoDescription=Instalador de Gestion Varitambo
VersionInfoProductName={#MyAppName}
VersionInfoProductVersion={#MyAppVersionNum}

[Languages]
Name: "spanish"; MessagesFile: "compiler:Languages\Spanish.isl"

[Tasks]
Name: "desktopicon"; Description: "Crear acceso directo en el Escritorio"; GroupDescription: "Accesos directos:"; Flags: checkedonce

[Files]
; V119VD2: copiar el icono a la carpeta instalada.
; El instalador V119VC2 usaba {app}\GestionVaritambo.ico para los accesos directos,
; pero ese archivo no se copiaba dentro de {app}; por eso Windows podia mostrar icono generico.
Source: "GestionVaritambo.ico"; DestDir: "{app}"; Flags: ignoreversion
Source: "dist\GestionVaritambo\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Gestion Varitambo"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"; IconFilename: "{app}\GestionVaritambo.ico"; IconIndex: 0
Name: "{group}\Desinstalar Gestion Varitambo"; Filename: "{uninstallexe}"
Name: "{autodesktop}\Gestion Varitambo"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"; IconFilename: "{app}\GestionVaritambo.ico"; IconIndex: 0; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Ejecutar Gestion Varitambo"; Flags: nowait postinstall skipifsilent

[UninstallDelete]
; Solo se limpian archivos temporales propios de la carpeta de instalacion.
; No se eliminan datos reales en AppData, certificados AFIP/ARCA, backups ni bases PostgreSQL.
Type: filesandordirs; Name: "{app}\__pycache__"
Type: files; Name: "{app}\*.tmp"

[Code]
function InitializeSetup(): Boolean;
begin
  Result := True;
end;
