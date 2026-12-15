; Instalador do Sistema Unificado FJ (Inno Setup 6)
; Gerado por Gerar_Instalador.bat: nao precisa abrir este arquivo.

#define AppNome "Sistema Unificado FJ"
#define AppVersao GetDateTimeString('yyyy.mm.dd', '', '')
#define AppExe "Sistema_Unificado_FJ.exe"

[Setup]
AppId={{6F3C2A9E-4B7D-4F51-9C2E-A1B2C3D4E5F6}
AppName={#AppNome}
AppVersion={#AppVersao}
AppPublisher=FJ
; O programa grava em modelos\, saidas\ e programas\ ao lado do .exe,
; por isso instala na pasta do usuario (nao em Arquivos de Programas) e sem pedir admin.
DefaultDirName={localappdata}\Programs\Sistema FJ
DefaultGroupName={#AppNome}
PrivilegesRequired=lowest
DisableProgramGroupPage=yes
OutputDir=..\dist
OutputBaseFilename=Instalar_Sistema_FJ
SetupIconFile=..\icone.ico
UninstallDisplayIcon={app}\{#AppExe}
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
CloseApplications=yes

[Languages]
Name: "ptbr"; MessagesFile: "compiler:Languages\BrazilianPortuguese.isl"

[Tasks]
Name: "desktopicon"; Description: "Criar atalho na Área de Trabalho"; GroupDescription: "Atalhos:"

[Dirs]
Name: "{app}\saidas"

[Files]
; O programa: sempre atualizado ao reinstalar.
Source: "..\dist\{#AppExe}"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\icone.ico"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\LEIA-ME.txt"; DestDir: "{app}"; Flags: ignoreversion isreadme
; Dados e modelos: so copiados na primeira instalacao. Reinstalar/atualizar
; NAO apaga fichas, listas, PGR/PCMSO nem o cadastro de funcionarios.
Source: "..\modelos\*"; DestDir: "{app}\modelos"; Flags: onlyifdoesntexist recursesubdirs createallsubdirs uninsneveruninstall
Source: "..\programas\*"; DestDir: "{app}\programas"; Flags: onlyifdoesntexist recursesubdirs createallsubdirs uninsneveruninstall skipifsourcedoesntexist
Source: "..\funcionarios.xlsx"; DestDir: "{app}"; Flags: onlyifdoesntexist uninsneveruninstall
Source: "..\tema_config.txt"; DestDir: "{app}"; Flags: onlyifdoesntexist uninsneveruninstall skipifsourcedoesntexist

[Icons]
Name: "{group}\{#AppNome}"; Filename: "{app}\{#AppExe}"; WorkingDir: "{app}"; IconFilename: "{app}\icone.ico"
Name: "{group}\Abrir pasta de saídas"; Filename: "{app}\saidas"
Name: "{group}\Desinstalar {#AppNome}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#AppNome}"; Filename: "{app}\{#AppExe}"; WorkingDir: "{app}"; IconFilename: "{app}\icone.ico"; Tasks: desktopicon

[Run]
Filename: "{app}\{#AppExe}"; Description: "Abrir o {#AppNome} agora"; Flags: nowait postinstall skipifsilent
