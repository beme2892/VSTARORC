[Setup]
AppName=VSTARORC
AppVersion=1.0.0
AppPublisher=VSTARORC
DefaultDirName={autopf}\VSTARORC
DefaultGroupName=VSTARORC
OutputDir=..\installer_output
OutputBaseFilename=VSTARORC_Setup
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
UninstallDisplayIcon={app}\VSTARORC.exe
MinVersion=10.0

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Types]
Name: "lite"; Description: "Ban Lite (Tesseract + Gemini AI - ~80 MB)"
Name: "full"; Description: "Ban Full (them EasyOCR + PaddleOCR - ~1 GB)"
Name: "custom"; Description: "Tuy chinh"; Flags: iscustom

[Components]
Name: "core"; Description: "Chuong trinh chinh (bat buoc)"; Types: lite full custom; Flags: fixed
Name: "easyocr"; Description: "EasyOCR (anh chup thuc te)"; Types: full custom
Name: "paddleocr"; Description: "PaddleOCR (tai lieu scan)"; Types: full custom

[Files]
Source: "..\dist\VSTARORC\*"; DestDir: "{app}"; Components: core; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\VSTARORC"; Filename: "{app}\VSTARORC.exe"
Name: "{group}\Go cai dat VSTARORC"; Filename: "{uninstallexe}"
Name: "{autodesktop}\VSTARORC"; Filename: "{app}\VSTARORC.exe"; Tasks: desktopicon

[Tasks]
Name: "desktopicon"; Description: "Tao loi tat tren Desktop"; GroupDescription: "Loi tat:"

[Run]
Filename: "{app}\VSTARORC.exe"; Description: "Chay VSTARORC ngay"; Flags: nowait postinstall skipifsilent