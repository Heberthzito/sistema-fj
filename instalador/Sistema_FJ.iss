; Instalador do Sistema Unificado (Inno Setup 6)
; Gerado por Gerar_Instalador.bat: nao precisa abrir este arquivo.

#define AppNome "Sistema Unificado"
#define AppVersao GetDateTimeString('yyyy.mm.dd', '', '')
; O nome do .exe fica igual: é o arquivo que a atualização automática procura.
#define AppExe "Sistema_Unificado_FJ.exe"

[Setup]
AppId={{6F3C2A9E-4B7D-4F51-9C2E-A1B2C3D4E5F6}
AppName={#AppNome}
AppVersion={#AppVersao}
AppPublisher=Sistema Unificado
; Instala em D:\Sistema FJ (ou C:\Sistema FJ se nao houver D:): a pasta continua com o
; nome antigo para quem reinstalar nao "perder" os dados que ja estao nela. Pede administrador
; so para criar a pasta e liberar escrita para os usuarios: o programa grava em
; modelos\, saidas\ e programas\ ao lado do .exe e se atualiza sozinho.
DefaultDirName={code:PastaPadrao}
UsePreviousAppDir=no
DefaultGroupName={#AppNome}
PrivilegesRequired=admin
DisableProgramGroupPage=yes
OutputDir=..\dist
OutputBaseFilename=Instalar_Sistema_Unificado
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
Name: "{app}"; Permissions: users-modify
Name: "{app}\saidas"; Permissions: users-modify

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
Filename: "{app}\{#AppExe}"; Description: "Abrir o {#AppNome} agora"; Flags: nowait postinstall skipifsilent runasoriginaluser

[Code]
function PastaPadrao(Param: String): String;
begin
  if DirExists('D:\') then
    Result := 'D:\Sistema FJ'
  else
    Result := ExpandConstant('{sd}\Sistema FJ');
end;
