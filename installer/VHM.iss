; Instalador do VHM Auditor NFS-e (Inno Setup 6). Gere com installer\construir.ps1
#define AppNome "VHM"
#define AppCompleto "VHM Auditor NFS-e"
#define AppVersao "1.1.0"
#define AppAutor "VHM — Vitor H. Cardoso de Moura"

[Setup]
AppId={{0EE461A3-E170-45E1-AB0E-7FE4D216BF59}
AppName={#AppCompleto}
AppVersion={#AppVersao}
AppVerName={#AppCompleto} {#AppVersao}
AppPublisher={#AppAutor}
AppCopyright=© 2026 {#AppAutor}
DefaultDirName={autopf}\{#AppNome}
DefaultGroupName={#AppNome}
UninstallDisplayName={#AppCompleto}
UninstallDisplayIcon={app}\VHM.exe
SetupIconFile=..\recursos\vhm.ico
LicenseFile=licenca_instalador.txt
OutputDir=..\dist
OutputBaseFilename=VHM-Instalador-{#AppVersao}
WizardStyle=modern
Compression=lzma2
SolidCompression=yes
ArchitecturesInstallIn64BitMode=x64compatible
; Instala só para o usuário atual (sem pedir administrador); a tela oferece a opção para todos os usuários.
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
; Permite escolher a pasta e a pasta do Menu Iniciar.
DisableDirPage=no
DisableProgramGroupPage=no
VersionInfoVersion={#AppVersao}.0
VersionInfoCompany=VHM
VersionInfoCopyright=© 2026 {#AppAutor}
VersionInfoDescription={#AppCompleto} — Instalador

[Languages]
Name: "brazilianportuguese"; MessagesFile: "compiler:Languages\BrazilianPortuguese.isl"

[Tasks]
Name: "desktopicon"; Description: "Criar um ícone na Área de Trabalho"; GroupDescription: "Atalhos:"; Flags: unchecked
Name: "startmenuicon"; Description: "Criar atalhos no Menu Iniciar"; GroupDescription: "Atalhos:"

[Files]
Source: "..\dist\VHM.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\LICENSE"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\NOTICES.md"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\README.md"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\docs\*"; DestDir: "{app}\docs"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\exemplos\*"; DestDir: "{app}\exemplos"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\REF.T\LEIA-ME.txt"; DestDir: "{app}\REF.T"; Flags: ignoreversion
Source: "..\REF.T\tabela_reforma_receita.xlsx"; DestDir: "{app}\REF.T"; Flags: ignoreversion

[Icons]
Name: "{group}\{#AppNome}"; Filename: "{app}\VHM.exe"; Tasks: startmenuicon
Name: "{group}\Tutoriais e exemplos"; Filename: "{app}\docs"; Tasks: startmenuicon
Name: "{group}\Desinstalar {#AppNome}"; Filename: "{uninstallexe}"; Tasks: startmenuicon
Name: "{autodesktop}\{#AppNome}"; Filename: "{app}\VHM.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\VHM.exe"; Description: "Abrir o {#AppNome} agora"; Flags: nowait postinstall skipifsilent

[UninstallDelete]
; Só o que o instalador criou. Suas configurações, o mapa de CNAE editado e os PDFs gerados NÃO são apagados.
Type: filesandordirs; Name: "{app}\docs"
Type: filesandordirs; Name: "{app}\exemplos"
