; Installateur Windows de PILOT-CABINET (Inno Setup 6)
#define NomApp "PILOT-CABINET"
#define Version "1.0.0"
[Setup]
AppId={{B7F5E2A1-6C1D-4E5B-9A43-5A1C0E7D2F10}
AppName={#NomApp}
AppVersion={#Version}
AppPublisher=Cabinet d'ingenierie en batiment
DefaultDirName={autopf}\{#NomApp}
DefaultGroupName={#NomApp}
OutputDir=sortie
OutputBaseFilename=PILOT-CABINET-Installateur
SetupIconFile=icone.ico
UninstallDisplayIcon={app}\PILOT-CABINET.exe
Compression=lzma2
SolidCompression=yes
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
WizardStyle=modern
[Languages]
Name: "french"; MessagesFile: "compiler:Languages\French.isl"
[Tasks]
Name: "bureau"; Description: "Creer une icone sur le bureau"; GroupDescription: "Raccourcis :"
[Files]
Source: "dist\PILOT-CABINET\*"; DestDir: "{app}"; Flags: recursesubdirs createallsubdirs ignoreversion
[Icons]
Name: "{autodesktop}\{#NomApp}"; Filename: "{app}\PILOT-CABINET.exe"; IconFilename: "{app}\PILOT-CABINET.exe"; Tasks: bureau
Name: "{group}\{#NomApp}"; Filename: "{app}\PILOT-CABINET.exe"
Name: "{group}\Desinstaller {#NomApp}"; Filename: "{uninstallexe}"
[Run]
Filename: "{app}\PILOT-CABINET.exe"; Description: "Lancer PILOT-CABINET maintenant"; Flags: nowait postinstall skipifsilent
; Les donnees (%APPDATA%\PILOT-CABINET) ne sont JAMAIS supprimees par la mise a jour ni la desinstallation.
