; Script Inno Setup untuk membuat Installer Windows Setup_RAPOR_SMP_AFGO.exe
[Setup]
AppName=RAPOR SMP AFGO
AppVersion=1.0
AppPublisher=SMP Al Falah Gondanglegi
DefaultDirName={autopf}\RAPOR_SMP_AFGO
DefaultGroupName=RAPOR SMP AFGO
OutputDir=Output_Installer
OutputBaseFilename=Setup_RAPOR_SMP_AFGO
SetupIconFile=icon_afgo.ico
Compression=lzma
SolidCompression=yes
WizardStyle=modern

[Languages]
Name: "indonesian"; MessagesFile: "compiler:Languages\Indonesian.isl"

[Tasks]
Name: "desktopicon"; Description: "Buat ikon pintasan di Desktop"; GroupDescription: "Ikon Tambahan:"

[Files]
Source: "dist\RAPOR_SMP_AFGO.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "icon_afgo.ico"; DestDir: "{app}"; Flags: ignoreversion
Source: "Template_Impor_Excel\*"; DestDir: "{app}\Template_Impor_Excel"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\RAPOR SMP AFGO"; Filename: "{app}\RAPOR_SMP_AFGO.exe"; IconFilename: "{app}\icon_afgo.ico"
Name: "{autodesktop}\RAPOR SMP AFGO"; Filename: "{app}\RAPOR_SMP_AFGO.exe"; IconFilename: "{app}\icon_afgo.ico"; Tasks: desktopicon

[Run]
Filename: "{app}\RAPOR_SMP_AFGO.exe"; Description: "Jalankan RAPOR SMP AFGO sekarang"; Flags: nowait postinstall skipifsilent
