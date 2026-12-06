; Instalador do Conversor de Arquivos (Inno Setup)
; Instala na pasta do usuario: NAO precisa de senha de administrador.

#define AppNome "Conversor de Arquivos"
#ifndef AppVersao
  #define AppVersao "1.0"
#endif

[Setup]
AppId=ConversorArquivosPessoal
AppName={#AppNome}
AppVersion={#AppVersao}
AppPublisher=Uso pessoal
DefaultDirName={localappdata}\Programs\ConversorArquivos
DefaultGroupName={#AppNome}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
OutputDir=Output
OutputBaseFilename=ConversorArquivos_Setup_v{#AppVersao}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
UninstallDisplayName={#AppNome}
UninstallDisplayIcon={app}\ConversorArquivos.exe

[Languages]
Name: "ptbr"; MessagesFile: "compiler:Languages\BrazilianPortuguese.isl"

[Tasks]
Name: "atalho"; Description: "Criar atalho na Área de Trabalho"; GroupDescription: "Atalhos:"

[Files]
Source: "dist\ConversorArquivos\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\{#AppNome}"; Filename: "{app}\ConversorArquivos.exe"
Name: "{group}\Desinstalar {#AppNome}"; Filename: "{uninstallexe}"
Name: "{userdesktop}\{#AppNome}"; Filename: "{app}\ConversorArquivos.exe"; Tasks: atalho

[Run]
Filename: "{app}\ConversorArquivos.exe"; Description: "Abrir o {#AppNome} agora"; Flags: nowait postinstall skipifsilent
