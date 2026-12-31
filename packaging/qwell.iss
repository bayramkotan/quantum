; Windows installer for the qwell desktop app (Inno Setup 6).
; iscc /DAppVersion=0.0.6 /DSourceDir=dist\qwell /DOutputDir=dist\release /DIconFile=packaging\qwell.ico packaging\qwell.iss

#ifndef AppVersion
  #define AppVersion "0.0.0"
#endif

[Setup]
AppId={{6E4B2F0D-6A43-4C1B-9F1D-2B5A7C9E3D11}
AppName=qwell
AppVersion={#AppVersion}
AppVerName=qwell {#AppVersion}
AppPublisher=Bayram Kotan
AppPublisherURL=https://github.com/bayramkotan/quantum
AppSupportURL=https://github.com/bayramkotan/quantum/issues
AppUpdatesURL=https://github.com/bayramkotan/quantum/releases
DefaultDirName={autopf}\qwell
DefaultGroupName=qwell
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
OutputDir={#OutputDir}
OutputBaseFilename=qwell-{#AppVersion}-windows-x64-setup
SetupIconFile={#IconFile}
UninstallDisplayIcon={app}\qwell.exe
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
LicenseFile=..\LICENSE

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"
Name: "turkish"; MessagesFile: "compiler:Languages\Turkish.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
Source: "{#SourceDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{autoprograms}\qwell"; Filename: "{app}\qwell.exe"
Name: "{autodesktop}\qwell"; Filename: "{app}\qwell.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\qwell.exe"; Description: "{cm:LaunchProgram,qwell}"; Flags: nowait postinstall skipifsilent
