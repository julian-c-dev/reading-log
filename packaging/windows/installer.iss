; Instalador de Windows para Libros Leídos (Inno Setup 6).
; Lo compila packaging/build.py:  ISCC /DAppVersion=1.0.0 /DSourceDir=... /DOutDir=... /DIconFile=... installer.iss
; Se instala solo para el usuario (sin pedir permisos de administrador) en %LOCALAPPDATA%\Programs\Libros Leidos.
; Los libros del usuario van a Documentos\Libros Leidos y NO se borran al desinstalar.

#ifndef AppVersion
  #define AppVersion "1.0.0"
#endif

[Setup]
AppId={{6C1E3B52-6F0B-4C55-9C1A-2B7B5E3D9A41}
AppName=Libros Leídos
AppVersion={#AppVersion}
AppVerName=Libros Leídos {#AppVersion}
AppPublisher=Libros Leídos
DefaultDirName={localappdata}\Programs\Libros Leidos
DefaultGroupName=Libros Leídos
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
OutputDir={#OutDir}
OutputBaseFilename=LibrosLeidos-{#AppVersion}-Windows-Setup
SetupIconFile={#IconFile}
UninstallDisplayIcon={app}\Libros Leidos.exe
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
CloseApplications=yes

[Languages]
Name: "es"; MessagesFile: "compiler:Languages\Spanish.isl"
Name: "en"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
Source: "{#SourceDir}\*"; DestDir: "{app}"; Flags: recursesubdirs ignoreversion

[Icons]
Name: "{autoprograms}\Libros Leídos"; Filename: "{app}\Libros Leidos.exe"
Name: "{autodesktop}\Libros Leídos"; Filename: "{app}\Libros Leidos.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\Libros Leidos.exe"; Description: "{cm:LaunchProgram,Libros Leídos}"; Flags: nowait postinstall skipifsilent
