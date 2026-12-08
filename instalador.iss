[Setup]
AppName=Convertidor de Documentos
AppVersion=1.0
DefaultDirName={autopf}\ConvertidorDocumentos
DefaultGroupName=Convertidor de Documentos
OutputDir=output_installer
OutputBaseFilename=Instalador_Convertidor_v1.0
Compression=lzma
SolidCompression=yes
WizardStyle=modern

[Languages]
Name: "spanish"; MessagesFile: "compiler:Languages\Spanish.isl"

[Tasks]
Name: "desktopicon"; Description: "Crear un acceso directo en el Escritorio"; GroupDescription: "Accesos directos:"

[Files]
Source: "dist\ConvertidorDocumentos\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Convertidor de Documentos"; Filename: "{app}\ConvertidorDocumentos.exe"
Name: "{autodesktop}\Convertidor de Documentos"; Filename: "{app}\ConvertidorDocumentos.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\ConvertidorDocumentos.exe"; Description: "Abrir Convertidor de Documentos"; Flags: nowait postinstall skipifsilent