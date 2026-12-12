[Setup]
AppName=Shop Sales Ledger
AppVersion=1.0.0
AppPublisher=Abhinav
DefaultDirName={autopf}\ShopSalesLedger
DefaultGroupName=Shop Sales Ledger
OutputDir=installer_output
OutputBaseFilename=ShopSalesLedger_Setup
Compression=lzma2/max
SolidCompression=yes
PrivilegesRequired=lowest
WizardStyle=modern dynamic
DisableProgramGroupPage=yes
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible

[Tasks]
Name: "desktopicon"; Description: "Create a desktop shortcut"; GroupDescription: "Additional shortcuts:"

[Files]
Source: "dist\ShopSalesLedger\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{autoprograms}\Shop Sales Ledger"; Filename: "{app}\ShopSalesLedger.exe"
Name: "{autodesktop}\Shop Sales Ledger"; Filename: "{app}\ShopSalesLedger.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\ShopSalesLedger.exe"; Description: "Launch Shop Sales Ledger"; Flags: nowait postinstall skipifsilent